from __future__ import annotations

import argparse
import re
import sys
from calendar import monthrange
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal
from itertools import groupby
from math import prod
from pathlib import Path

from sector_rank import KST, Rankings, Sector, collect, load_krx_environment, sector_sort_key, write_workbook


def rank_months(daily_rankings: Rankings) -> Rankings:
    rankings: Rankings = {}
    for market, daily in daily_rankings.items():
        rankings[market] = {}
        for month, month_days in groupby(sorted(daily), key=lambda day: day.replace(day=1)):
            days = list(month_days)
            rates_by_industry = defaultdict(list)
            for day in days:
                for sector in daily[day]:
                    rates_by_industry[sector.industry].append(sector.rate)

            sectors = []
            for industry, rates in rates_by_industry.items():
                if len(rates) != len(days):
                    continue
                growth = prod((1 + rate / 100 for rate in rates), start=Decimal(1))
                sectors.append(Sector(industry, (growth - 1) * 100))
            if not sectors:
                raise RuntimeError(f"{market} {month:%Y-%m}의 모든 조회 거래일에 집계된 업종이 없습니다.")
            rankings[market][month] = sorted(sectors, key=sector_sort_key)
    return rankings


def input_month(value: str) -> date:
    try:
        return date.fromisoformat(f"{value}-01")
    except ValueError as exc:
        raise argparse.ArgumentTypeError("월을 YYYY-MM 형식으로 입력하세요.") from exc


def input_excluded_ticker(value: str) -> tuple[str, str]:
    match = re.fullmatch(r"(G[0-9]{6}):([0-9A-Z]{6})", value.upper())
    if match is None:
        raise argparse.ArgumentTypeError("제외 종목을 WICS업종코드:종목코드 형식으로 입력하세요.")
    return match[1], match[2]


def main() -> int:
    today = datetime.now(KST).date()
    current_month = today.replace(day=1)
    last_completed_month = (current_month - timedelta(days=1)).replace(day=1)
    parser = argparse.ArgumentParser(description="FnGuide WICS 소분류 기준 코스피·코스닥 월별 업종 등락률 순위")
    parser.add_argument("--start", type=input_month, help="조회 시작월. 기본값은 종료월 포함 최근 12개월")
    parser.add_argument(
        "--end", type=input_month, default=last_completed_month,
        help="조회 종료월. 기본값은 지난달. 이번 달은 오늘까지 집계",
    )
    parser.add_argument("--output", type=Path, default=Path("업종별_월간순위.xlsx"), help="엑셀 출력 경로")
    parser.add_argument(
        "--exclude-ticker", action="append", type=input_excluded_ticker, default=[],
        metavar="WICS업종코드:종목코드", help="집계에서 제외할 종목. 종목마다 이 옵션을 반복",
    )
    args = parser.parse_args()

    end_month = args.end
    end_month_index = (end_month.year - 1) * 12 + end_month.month - 1
    start_year, start_month = divmod(max(0, end_month_index - 11), 12)
    start = args.start or date(start_year + 1, start_month + 1, 1)
    if not start <= end_month <= current_month:
        parser.error("시작월 ≤ 종료월 ≤ 이번 달(한국 시간)이어야 합니다.")
    if args.output.suffix.lower() != ".xlsx":
        parser.error("출력 파일의 확장자는 .xlsx여야 합니다.")

    month_end = end_month.replace(day=monthrange(end_month.year, end_month.month)[1])
    end = min(month_end, today)

    excluded_tickers = defaultdict(set)
    for industry_code, ticker in args.exclude_ticker:
        excluded_tickers[industry_code].add(ticker)
    load_krx_environment(parser)
    try:
        daily, snapshot_date = collect(start, end, excluded_tickers=excluded_tickers)
        monthly = rank_months(daily)
        completed_through = min(end_month, last_completed_month)
        expected_completed = (completed_through.year - start.year) * 12 + completed_through.month - start.month + 1
        latest_day = max(day for market_days in daily.values() for day in market_days)
        for market, periods in monthly.items():
            if sum(month <= completed_through for month in periods) != max(0, expected_completed):
                raise RuntimeError(f"{market} 조회 기간에 거래일이 없는 완료월이 있습니다.")
        partial_month_end = latest_day if latest_day >= current_month else None
        write_workbook(monthly, snapshot_date, args.output, monthly=True, partial_month_end=partial_month_end)
    except (RuntimeError, ImportError, OSError) as exc:
        print(f"오류: {exc}", file=sys.stderr)
        return 1
    print(f"저장 완료: {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
