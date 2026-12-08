from __future__ import annotations

import argparse
import os
import re
import sys
import time
from collections import defaultdict
from colorsys import hls_to_rgb
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import urlencode
from zlib import crc32

import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util import Retry


MARKETS = {"STK": "코스피", "KSQ": "코스닥"}
WICS_URL = "https://finance.daum.net/api/sector/wics"
KST = timezone(timedelta(hours=9))
REQUEST_INTERVAL = 0.5


@dataclass(frozen=True)
class Industry:
    code: str
    name: str


@dataclass(frozen=True)
class Sector:
    industry: Industry
    rate: Decimal


@dataclass(frozen=True)
class Quote:
    market: str
    market_cap: Decimal | None
    rate: Decimal | None


Rankings = dict[str, dict[date, list[Sector]]]


def sector_sort_key(sector: Sector) -> tuple[Decimal, str, str]:
    return -sector.rate, sector.industry.name, sector.industry.code


def fetch_wics_rows(session: requests.Session, url: str) -> list[dict]:
    rows = []
    page = 1
    while True:
        query = urlencode({"perPage": 200, "page": page})
        request_url = f"{url}?{query}"
        # print(f"[WICS GET] {request_url}", flush=True)
        response = session.get(request_url, timeout=15)
        response.raise_for_status()
        payload = response.json()
        if payload["code"] != 200 or payload["currentPage"] != page:
            raise ValueError("다음 금융의 WICS 페이지 응답이 올바르지 않습니다.")
        rows.extend(payload["data"])
        if page >= payload["totalPages"]:
            if len(rows) != payload["totalCount"]:
                raise ValueError("다음 금융의 WICS 목록 일부가 누락되었습니다.")
            return rows
        page += 1


def load_wics_members(
    *, excluded_tickers: dict[str, set[str]] | None = None,
) -> tuple[dict[str, Industry], date | None]:
    current_url = WICS_URL
    exclusions = excluded_tickers or {}
    try:
        with requests.Session() as session:
            session.headers.update({"Referer": "https://finance.daum.net/", "User-Agent": "Mozilla/5.0"})
            retries = Retry(total=3, backoff_factor=0.5, status_forcelist=(429, 500, 502, 503, 504))
            session.mount(WICS_URL, HTTPAdapter(max_retries=retries))
            sectors = fetch_wics_rows(session, WICS_URL)
            sectors = [row for row in sectors if re.fullmatch(r"G[0-9]{6}", row["sectorCode"])]
            unknown_sectors = exclusions.keys() - {row["sectorCode"] for row in sectors}
            if unknown_sectors:
                raise ValueError(f"제외 옵션에 지정한 WICS 소분류가 없습니다. ({', '.join(sorted(unknown_sectors))})")
            base_dates = {row.get("baseDate") for row in sectors}
            snapshot_dates = {date.fromisoformat(value) for value in base_dates if value is not None}
            if len(snapshot_dates) > 1:
                raise ValueError("WICS 소분류의 기준일을 확인할 수 없습니다.")
            snapshot_date = snapshot_dates.pop() if snapshot_dates and None not in base_dates else None
            members = {}
            for row in sectors:
                industry = Industry(row["sectorCode"], row["sectorName"].strip())
                current_url = f"{WICS_URL}/{industry.code}/stocks"
                stocks = fetch_wics_rows(session, current_url)
                if not industry.name:
                    raise ValueError("WICS 소분류명이 비어 있습니다.")
                for stock in stocks:
                    symbol = stock["symbolCode"]
                    ticker = symbol[1:]
                    if not re.fullmatch(r"A[0-9A-Z]{6}", symbol) or ticker in members:
                        raise ValueError(f"WICS 종목코드가 잘못되었거나 중복되었습니다. ({symbol})")
                    members[ticker] = industry
                sector_exclusions = exclusions.get(industry.code, ())
                missing_exclusions = {ticker for ticker in sector_exclusions if members.get(ticker) != industry}
                missing_count = row["stockCount"] - len(stocks)
                if missing_count not in (0, len(missing_exclusions)):
                    raise ValueError(
                        f"WICS 구성종목 수가 일치하지 않습니다. "
                        f"(업종 목록 {row['stockCount']}개, 구성종목 응답 {len(stocks)}개)"
                    )
                if missing_count:
                    print(
                        f"WICS {industry.name} 구성종목 수 차이 {missing_count}개를 "
                        f"지정한 제외 종목({', '.join(sorted(missing_exclusions))})으로 처리합니다.",
                        flush=True,
                    )
            for industry_code, tickers in exclusions.items():
                for ticker in tickers:
                    if ticker in members and members[ticker].code == industry_code:
                        del members[ticker]
            if not members:
                raise ValueError("WICS 소분류 구성종목이 없습니다.")
            print(
                f"WICS 소분류 기준일 {snapshot_date or '미제공'}, {len(sectors)}개 업종, {len(members)}개 종목",
                flush=True,
            )
            return members, snapshot_date
    except (requests.RequestException, KeyError, TypeError, ValueError) as exc:
        raise RuntimeError(f"WICS 구성종목 조회 실패 ({current_url}). {exc}") from exc


def parse_krx_number(value: object) -> Decimal | None:
    text = str(value).strip().replace(",", "").replace("−", "-").removesuffix("%")
    if text in {"", "-", "—"}:
        return None
    number = Decimal(text)
    if not number.is_finite():
        raise InvalidOperation
    return number


def fetch_quotes(reader, day: date, members: dict[str, Industry]) -> dict[str, Quote]:
    try:
        frame = reader.fetch(day.strftime("%Y%m%d"), "ALL")
        fields = ["ISU_SRT_CD", "MKT_ID", "MKTCAP", "FLUC_RT"]
        if not set(fields).issubset(frame.columns) or not MARKETS.keys() <= set(frame["MKT_ID"]):
            raise ValueError("코스피·코스닥 종목 시세가 비어 있거나 아직 반영되지 않았습니다.")
        quotes = {}
        for ticker, market, cap, rate in frame[fields].itertuples(index=False, name=None):
            if ticker in members and market in MARKETS:
                if ticker in quotes:
                    raise ValueError(f"종목 시세가 중복되었습니다. ({ticker})")
                quotes[ticker] = Quote(market, parse_krx_number(cap), parse_krx_number(rate))
        return quotes
    except (InvalidOperation, KeyError, ValueError) as exc:
        raise RuntimeError(f"KRX {day} 종목 시세를 처리할 수 없습니다. {exc}") from exc
    except Exception as exc:
        raise RuntimeError(f"KRX {day} 종목 시세 조회 실패 ({type(exc).__name__}). KRX 로그인을 확인하세요.") from exc


def rank_sectors(
    members: dict[str, Industry], previous: dict[str, Quote], current: dict[str, Quote]
) -> dict[str, list[Sector]]:
    weights = defaultdict(Decimal)
    weighted_returns = defaultdict(Decimal)
    for ticker, quote in current.items():
        prior = previous.get(ticker)
        if prior is None or prior.market_cap is None or prior.market_cap <= 0 or quote.rate is None:
            continue
        key = (quote.market, members[ticker])
        weights[key] += prior.market_cap
        weighted_returns[key] += prior.market_cap * quote.rate

    ranks = {market: [] for market in MARKETS}
    for (market, industry), weight in weights.items():
        ranks[market].append(Sector(industry, weighted_returns[(market, industry)] / weight))
    for sectors in ranks.values():
        sectors.sort(key=sector_sort_key)
    return ranks


def collect(
    start: date, end: date, *, excluded_tickers: dict[str, set[str]] | None = None,
) -> tuple[Rankings, date | None]:
    # pykrx는 import 시 로그인 세션을 만들 수 있으므로 .env 로딩 후 가져온다.
    from pykrx import stock
    from pykrx.website.krx.market.core import 전종목시세

    # 첫 순위에도 전 거래일 시가총액이 필요하다.
    calendar_start = date.fromordinal(max(1, start.toordinal() - 31))
    try:
        calendar = stock.get_index_ohlcv(
            calendar_start.strftime("%Y%m%d"), end.strftime("%Y%m%d"), "1001", name_display=False
        )
    except Exception as exc:
        raise RuntimeError(f"거래일 조회 실패 ({type(exc).__name__}). KRX 로그인과 연결을 확인하세요.") from exc
    if calendar.empty or "종가" not in calendar:
        raise RuntimeError("조회된 거래일이 없습니다. 조회 기간과 KRX 로그인을 확인하세요.")
    trading_days = sorted({timestamp.date() for timestamp in calendar.index[calendar["종가"] > 0]})
    days = [day for day in trading_days if start <= day <= end]
    if not days:
        raise RuntimeError("조회 기간에 유효한 거래일이 없습니다.")
    prior_day = max((day for day in trading_days if day < days[0]), default=None)
    if prior_day is None:
        raise RuntimeError(f"{days[0]}의 전 거래일 시가총액을 조회할 수 없습니다.")

    members, snapshot_date = load_wics_members(excluded_tickers=excluded_tickers)
    rankings: Rankings = {market: {} for market in MARKETS.values()}
    # 원본 MKT_ID를 사용해 전 종목 응답에서 양 시장을 구분한다.
    reader = 전종목시세()
    previous = fetch_quotes(reader, prior_day, members)
    print(f"{days[0]} ~ {days[-1]} 거래일 {len(days)}개 KRX 종목 시세 조회", flush=True)
    for day in days:
        time.sleep(REQUEST_INTERVAL)
        current = fetch_quotes(reader, day, members)
        for market, sectors in rank_sectors(members, previous, current).items():
            if not sectors:
                raise RuntimeError(f"{MARKETS[market]} {day}에 WICS 순위를 산출할 수 있는 종목이 없습니다.")
            rankings[MARKETS[market]][day] = sectors
        previous = current
    return rankings, snapshot_date


def format_sheet(sheet, widths: list[int]) -> None:
    sheet.freeze_panes = "B2"
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="243747")
        cell.font = Font(color="FFFFFF", bold=True)
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width


def industry_fills(rankings: Rankings) -> dict[str, PatternFill]:
    codes = {
        sector.industry.code
        for daily in rankings.values()
        for sectors in daily.values()
        for sector in sectors
    }
    tones = [(0.71, 0.73), (0.77, 0.83), (0.83, 0.73), (0.89, 0.83)]
    hues_per_tone = (len(codes) + len(tones) - 1) // len(tones)
    ordered_codes = sorted(codes, key=lambda code: (crc32(code.encode("ascii")), code))
    fills = {}
    for index, code in enumerate(ordered_codes):
        tone_index, hue_index = divmod(index, hues_per_tone)
        lightness, saturation = tones[tone_index]
        hue = ((hue_index + tone_index / len(tones)) / hues_per_tone) % 1
        rgb = hls_to_rgb(hue, lightness, saturation)
        color = "".join(f"{round(channel * 255):02X}" for channel in rgb)
        fills[code] = PatternFill("solid", fgColor=f"FF{color}")
    return fills


def write_workbook(
    rankings: Rankings,
    snapshot_date: date | None,
    output: Path,
    *,
    monthly: bool = False,
    partial_month_end: date | None = None,
) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    fills = industry_fills(rankings)
    date_alignment = Alignment(horizontal="center")
    column_separator = Border(right=Side(style="thin", color="FFFFFFFF"))
    period_format = "yyyy-mm" if monthly else "yyyy-mm-dd"
    partial_month = partial_month_end.replace(day=1) if partial_month_end else None
    catalog = {}
    for market, by_period in rankings.items():
        sheet = workbook.create_sheet(f"{market}_업종순위")
        periods = sorted(by_period)
        rank_count = max(len(entries) for entries in by_period.values())
        sheet.append(["업종 순위", *periods])
        for rank in range(1, rank_count + 1):
            sheet.append([f"{rank}위"])
        for column, period in enumerate(periods, start=2):
            heading = sheet.cell(1, column)
            heading.number_format = period_format
            if period == partial_month and partial_month_end is not None:
                heading.number_format += f' "({partial_month_end:%m-%d}까지)"'
            heading.alignment = date_alignment
            for row, sector in enumerate(by_period[period], start=2):
                rounded = round(sector.rate, 2)
                rate = f"{rounded:+.2f}%" if rounded else "0.00%"
                cell = sheet.cell(row, column, f"{sector.industry.name} {rate}")
                cell.fill = fills[sector.industry.code]
                cell.border = column_separator
                catalog.setdefault((market, sector.industry), []).append(period)
        format_sheet(sheet, [15, *([33] * len(periods))])

    sheet = workbook.create_sheet("업종목록")
    period_headers = ["처음 집계월", "마지막 집계월", "집계 월 수"] if monthly else [
        "처음 집계일", "마지막 집계일", "집계 거래일 수"
    ]
    sheet.append(["시장", "업종명", *period_headers, "WICS 소분류 코드", "WICS 구성 기준일"])
    market_order = list(MARKETS.values())
    for market, industry in sorted(catalog, key=lambda key: (market_order.index(key[0]), key[1].name, key[1].code)):
        periods = catalog[(market, industry)]
        sheet.append([market, industry.name, min(periods), max(periods), len(periods), industry.code, snapshot_date])
        sheet.cell(sheet.max_row, 2).fill = fills[industry.code]
        for column in (3, 4):
            sheet.cell(sheet.max_row, column).number_format = period_format
        sheet.cell(sheet.max_row, 7).number_format = "yyyy-mm-dd"
    format_sheet(sheet, [12, 33, 17, 17, 18, 20, 20])
    sheet.auto_filter.ref = sheet.dimensions

    output.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=output.parent, suffix=".xlsx", delete=False) as file:
        temp = Path(file.name)
    try:
        workbook.save(temp)
        temp.replace(output)
    finally:
        temp.unlink(missing_ok=True)


def input_date(value: str) -> date:
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("날짜를 YYYY-MM-DD 형식으로 입력하세요.") from exc


def load_krx_environment(parser: argparse.ArgumentParser) -> None:
    load_dotenv(Path(__file__).with_name(".env"))
    if bool(os.getenv("KRX_ID")) != bool(os.getenv("KRX_PW")):
        parser.error("KRX_ID와 KRX_PW를 함께 설정하세요.")


def main() -> int:
    today = datetime.now(KST).date()
    parser = argparse.ArgumentParser(description="FnGuide WICS 소분류 기준 코스피·코스닥의 거래일별 업종 등락률 순위")
    parser.add_argument("--start", type=input_date, help="조회 시작일. 기본값은 종료일 포함 최근 30일")
    parser.add_argument("--end", type=input_date, default=today - timedelta(days=1), help="조회 종료일. 기본값은 한국 날짜 기준 어제")
    parser.add_argument("--output", type=Path, default=Path("업종별_일간순위.xlsx"), help="엑셀 출력 경로")
    args = parser.parse_args()
    start = args.start or args.end - timedelta(days=29)
    if not start <= args.end <= today:
        parser.error("시작일 ≤ 종료일 ≤ 오늘(한국 시간)이어야 합니다.")
    if args.output.suffix.lower() != ".xlsx":
        parser.error("출력 파일의 확장자는 .xlsx여야 합니다.")

    load_krx_environment(parser)
    try:
        rankings, snapshot_date = collect(start, args.end)
        write_workbook(rankings, snapshot_date, args.output)
    except (RuntimeError, ImportError, OSError) as exc:
        print(f"오류: {exc}", file=sys.stderr)
        return 1
    print(f"저장 완료: {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
