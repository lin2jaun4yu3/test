#!/usr/bin/env python3
"""Fetch Yahoo Finance daily open, adjusted open, close, and adjusted close prices for DIA.

Output:
    DIA_open_adj_close_daily.xlsx

Rules:
    - Output start date: 2025-01-01
    - Fetch start date: 2024-11-01 (only used to warm up MA5/MA10/MA20/MA30)
    - End date: automatically detected as today
    - Columns: Date, Open, Adj Open, Close, Adj Close, 复权日收益率,
      5日/30日均线状态, 单日策略次日操作, 双日策略次日操作
    - Sort: Date descending
    - Open: 2 decimal places
    - Adj Open: 2 decimal places
    - Close: 2 decimal places
    - Adj Close: 2 decimal places
    - 最后两列显示单日方案A、双日同向X的次日操作，买卖指令标红
    - 方案A: DIA MA5 > MA30 时均线买入，否则涨幅 > 1.5% 且 <= 4% 时买入
    - 涨幅买入保护6个交易日，第7日收盘恢复死叉卖出，次日开盘执行
    - 无单日跌幅止损，无卖出等待期，均线买入优先且不设保护期
    - 仅完整收盘数据产生次日开盘交易信号，盘中行显示待收盘确认
    - 方案B: VOO MA10 > MA30 时均线买入，否则 DIA 连涨两日合计 > 1.5% 且 <= 4% 时买入
    - 方案B: DIA 连跌两日合计 < -1.5% 时优先卖出，保护期内同样有效
    - 方案B涨幅买入保护6日，第7日收盘恢复 VOO 死叉卖出，次日开盘执行
    - 提示包括继续持仓、继续空仓、次日待买入或次日待卖出及触发原因
    - 仓位仍在内部按次日开盘执行，单日与双日策略分别连续回放
    - 原始复权收盘价用于判断，显示价格保留2位小数，不用于信号比较
    - VOO 仅提供信号，不作为交易标的；缺失已收盘的对应日数据时报错
    - During market hours, the newest row is refreshed from Yahoo 1-minute bars
    - Recent missing Yahoo daily bars are rebuilt from hourly bars
"""

from __future__ import annotations

import json
import sys
import urllib.parse
import urllib.request
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal
from fractions import Fraction
from pathlib import Path
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font


SYMBOL = "DIA"
FETCH_START_DATE = date(2024, 11, 1)
OUTPUT_START_DATE = date(2025, 1, 1)
OUTPUT_FILE_NAME = "DIA_open_adj_close_daily.xlsx"
RECENT_INTRADAY_LOOKBACK_DAYS = 14
REALTIME_LOOKBACK_DAYS = 2
GAP_INTERVAL = "1h"
REALTIME_INTERVAL = "1m"
POSITION_FIELD = "方案A仓位"
POSITION_B_FIELD = "方案B仓位"
ACTION_FIELD = "单日策略次日操作"
ACTION_B_FIELD = "双日策略次日操作"


def to_unix_seconds(day: date) -> int:
    dt = datetime.combine(day, time.min, tzinfo=timezone.utc)
    return int(dt.timestamp())


def fetch_yahoo_chart(
    symbol: str,
    start_date: date,
    end_date: date,
    interval: str = "1d",
) -> dict:
    # Yahoo's period2 is exclusive. Add 2 days so timezone differences and
    # delayed daily bars do not accidentally exclude the newest available day.
    period1 = to_unix_seconds(start_date)
    period2 = to_unix_seconds(end_date + timedelta(days=2))

    params = urllib.parse.urlencode(
        {
            "period1": period1,
            "period2": period2,
            "interval": interval,
            "events": "history",
            "includeAdjustedClose": "true",
        }
    )
    last_error: Exception | None = None
    for host in ("query1.finance.yahoo.com", "query2.finance.yahoo.com"):
        url = (
            f"https://{host}/v8/finance/chart/"
            f"{urllib.parse.quote(symbol)}?{params}"
        )
        request = urllib.request.Request(
            url,
            headers={"User-Agent": "Mozilla/5.0"},
        )
        try:
            with urllib.request.urlopen(request, timeout=30) as response:
                return json.loads(response.read().decode("utf-8"))
        except Exception as exc:
            last_error = exc

    raise RuntimeError(
        f"Yahoo {interval} request failed on both query hosts: {last_error}"
    )


def build_rows(
    payload: dict,
    end_date: date,
    intraday_payload: dict | None = None,
    realtime_payload: dict | None = None,
    *, now: datetime | None = None,
) -> list[dict[str, str]]:
    chart = payload.get("chart", {})
    if chart.get("error"):
        raise RuntimeError(f"Yahoo returned an error: {chart['error']}")

    result = chart.get("result") or []
    if not result:
        raise RuntimeError("Yahoo response did not include any result.")

    data = result[0]
    meta = data.get("meta", {})
    timezone_name = meta.get("exchangeTimezoneName", "UTC")
    try:
        exchange_tz = ZoneInfo(timezone_name)
    except ZoneInfoNotFoundError:
        exchange_tz = timezone.utc

    latest_market_time = meta.get("regularMarketTime")
    latest_market_date = (
        datetime.fromtimestamp(latest_market_time, tz=exchange_tz).date()
        if latest_market_time
        else None
    )
    regular_period = (meta.get("currentTradingPeriod") or {}).get("regular") or {}
    regular_session_start = regular_period.get("start")
    regular_session_end = regular_period.get("end")
    # Last trade may remain at 15:59:59 after the close. Completion follows
    # the exchange-local clock and regular-session metadata.
    current_time = now or datetime.now(timezone.utc)
    if current_time.tzinfo is None:
        raise ValueError('now必须包含时区')
    exchange_now = current_time.astimezone(exchange_tz)

    def session_completed(trade_date: date) -> bool:
        if trade_date != exchange_now.date():
            return trade_date < exchange_now.date()
        if regular_session_end is not None:
            close_at = datetime.fromtimestamp(regular_session_end, exchange_tz)
            if close_at.date() == trade_date:
                return exchange_now >= close_at
        return exchange_now.time() >= time(16)

    latest_session_completed = bool(latest_market_date and session_completed(latest_market_date))
    latest_session_in_progress = bool(
        latest_market_date == exchange_now.date() and not latest_session_completed
        and (
            exchange_now.timestamp() >= regular_session_start
            if regular_session_start is not None
            and datetime.fromtimestamp(regular_session_start, exchange_tz).date() == latest_market_date
            else exchange_now.time() >= time(9, 30)
        )
    )

    timestamps = data.get("timestamp") or []
    quote = (data.get("indicators", {}).get("quote") or [{}])[0]
    opens = quote.get("open") or []
    closes = quote.get("close") or []
    adjclose = (
        (data.get("indicators", {}).get("adjclose") or [{}])[0].get("adjclose")
        or []
    )
    rows: list[dict[str, str]] = []
    adjustment_factors: dict[date, float] = {}
    for index, timestamp in enumerate(timestamps):
        trade_date = datetime.fromtimestamp(timestamp, tz=exchange_tz).date()
        open_price = opens[index] if index < len(opens) else None
        adjusted_close = adjclose[index] if index < len(adjclose) else None
        close = closes[index] if index < len(closes) else None
        adj_close_price = adjusted_close if adjusted_close is not None else close
        if not session_completed(trade_date):
            continue
        if open_price is None or close is None or adj_close_price is None:
            continue
        if close == 0:
            continue

        adj_open_price = open_price * adj_close_price / close
        adjustment_factors[trade_date] = adj_close_price / close

        if trade_date > end_date:
            continue

        rows.append(
            {
                "Date": trade_date.strftime("%Y-%m-%d"),
                "Open": f"{open_price:.2f}",
                "Adj Open": f"{adj_open_price:.2f}",
                "Close": f"{close:.2f}",
                "Adj Close": f"{adj_close_price:.2f}",
                "_adj_close_raw": repr(float(adj_close_price)),
                "_is_completed": "1",
            }
        )

    # Yahoo occasionally returns a timestamped daily record whose OHLC fields
    # are all null. Rebuild such recent gaps from hourly data, but only for
    # completed sessions only, so an in-progress session is never mistaken for
    # a completed daily bar.
    if intraday_payload is not None and rows:
        known_dates = {date.fromisoformat(row["Date"]) for row in rows}
        hourly_rows = aggregate_intraday_rows(intraday_payload, end_date)

        for trade_date, hourly_row in sorted(hourly_rows.items()):
            if trade_date in known_dates:
                continue

            if not session_completed(trade_date):
                continue

            factor = nearest_adjustment_factor(trade_date, adjustment_factors)
            open_price = hourly_row["Open"]
            close = hourly_row["Close"]
            rows.append(
                {
                    "Date": trade_date.strftime("%Y-%m-%d"),
                    "Open": f"{open_price:.2f}",
                    "Adj Open": f"{open_price * factor:.2f}",
                    "Close": f"{close:.2f}",
                    "Adj Close": f"{close * factor:.2f}",
                    "_adj_close_raw": repr(float(close * factor)),
                    "_is_completed": "1",
                }
            )

    # During the regular session, append the current trading day's first Open
    # and latest Close from Yahoo's 1-minute data. Each run refreshes this row;
    # write_xlsx then recalculates adjusted daily return and MA5/MA30 status.
    if (
        realtime_payload is not None
        and latest_market_date is not None
        and latest_session_in_progress
    ):
        minute_rows = aggregate_intraday_rows(realtime_payload, end_date)
        live_row = minute_rows.get(latest_market_date)
        if live_row is not None:
            factor = nearest_adjustment_factor(
                latest_market_date,
                adjustment_factors,
            )
            open_price = live_row["Open"]
            close = live_row["Close"]
            rows = [
                row
                for row in rows
                if date.fromisoformat(row["Date"]) != latest_market_date
            ]
            rows.append(
                {
                    "Date": latest_market_date.strftime("%Y-%m-%d"),
                    "Open": f"{open_price:.2f}",
                    "Adj Open": f"{open_price * factor:.2f}",
                    "Close": f"{close:.2f}",
                    "Adj Close": f"{close * factor:.2f}",
                    "_adj_close_raw": repr(float(close * factor)),
                    "_is_completed": "0",
                }
            )

    return sorted(rows, key=lambda row: row["Date"], reverse=True)


def aggregate_intraday_rows(
    payload: dict,
    end_date: date,
) -> dict[date, dict[str, float]]:
    chart = payload.get("chart", {})
    if chart.get("error"):
        raise RuntimeError(f"Yahoo hourly data returned an error: {chart['error']}")

    result = chart.get("result") or []
    if not result:
        return {}, {}

    data = result[0]
    timezone_name = data.get("meta", {}).get("exchangeTimezoneName", "UTC")
    try:
        exchange_tz = ZoneInfo(timezone_name)
    except ZoneInfoNotFoundError:
        exchange_tz = timezone.utc

    timestamps = data.get("timestamp") or []
    quote = (data.get("indicators", {}).get("quote") or [{}])[0]
    opens = quote.get("open") or []
    closes = quote.get("close") or []
    bars_by_date: dict[date, dict[str, float | int]] = {}

    for index, timestamp in enumerate(timestamps):
        trade_date = datetime.fromtimestamp(timestamp, tz=exchange_tz).date()
        open_price = opens[index] if index < len(opens) else None
        close = closes[index] if index < len(closes) else None
        if (
            open_price is None
            or close is None
            or trade_date < FETCH_START_DATE
            or trade_date > end_date
        ):
            continue

        current = bars_by_date.get(trade_date)
        if current is None:
            bars_by_date[trade_date] = {
                "first_timestamp": timestamp,
                "last_timestamp": timestamp,
                "Open": float(open_price),
                "Close": float(close),
            }
            continue

        if timestamp < current["first_timestamp"]:
            current["first_timestamp"] = timestamp
            current["Open"] = float(open_price)
        if timestamp > current["last_timestamp"]:
            current["last_timestamp"] = timestamp
            current["Close"] = float(close)

    return {
        trade_date: {
            "Open": float(values["Open"]),
            "Close": float(values["Close"]),
        }
        for trade_date, values in bars_by_date.items()
    }


def nearest_adjustment_factor(
    trade_date: date,
    adjustment_factors: dict[date, float],
) -> float:
    if not adjustment_factors:
        return 1.0

    nearest_date = min(
        adjustment_factors,
        key=lambda known_date: abs((known_date - trade_date).days),
    )
    return adjustment_factors[nearest_date]


def _replay_strategy_a(rows: list[dict[str, str]]) -> tuple[dict[str, str], dict[str, str]]:
    """Replay Strategy A from cash before the first 2025 session.

    Warmup rows provide indicators only. Their last completed close can place
    an order for the first output session. Orders execute at the next row's
    open, so a closing signal never changes that same day's displayed position.
    Raw adjusted-close prices drive signals without display rounding.
    Fraction comparisons keep threshold and moving-average comparisons exact.
    """
    chronological_rows = sorted(rows, key=lambda item: item["Date"])
    days = [date.fromisoformat(row["Date"]) for row in chronological_rows]
    if len(days) != len(set(days)):
        raise ValueError("方案A无法计算：行情日期重复。")
    first_output = next(
        (i for i, day in enumerate(days) if day >= OUTPUT_START_DATE),
        len(days),
    )
    if first_output == len(days):
        return {}, {}
    if first_output == 0:
        raise ValueError("方案A需要2025年以前的行情预热，请保留2024-11-01起的取数。")

    holding = False
    pending: str | None = None
    protection_end: int | None = None
    adjusted_closes: list[Fraction] = []
    positions: dict[str, str] = {}
    actions: dict[str, str] = {}
    for index, row in enumerate(chronological_rows):
        if index >= first_output:
            if pending in ("ma_buy", "gain_buy"):
                holding = True
                # Execution day is day 1. Ignore MA exits at closes 1 through 6.
                protection_end = index + 5 if pending == "gain_buy" else None
            elif pending in ("ma_sell", "drop_sell"):
                holding = False
                protection_end = None
            pending = None
            positions[row["Date"]] = "持仓" if holding else "空仓"
            actions[row["Date"]] = "继续持仓" if holding else "继续空仓"

        if row.get("_is_completed", "1") != "1":
            if index != len(chronological_rows) - 1:
                raise ValueError("方案A无法计算：未收盘行情后还有其他交易日。")
            actions[row['Date']] = '待收盘确认（不生成信号）'
            continue

        adjusted_close = Decimal(row.get('_adj_close_raw', row['Adj Close']))
        if not adjusted_close.is_finite() or adjusted_close <= 0:
            raise ValueError(f"方案A无法计算：{row['Date']}复权收盘价无效。")
        previous_close = adjusted_closes[-1] if adjusted_closes else None
        adjusted_close = Fraction(adjusted_close)
        adjusted_closes.append(adjusted_close)
        if index < first_output - 1:
            continue
        if len(adjusted_closes) < 30 or previous_close is None:
            raise ValueError("方案A无法计算：30日均线预热数据不足。")

        golden = sum(adjusted_closes[-5:]) * 6 > sum(adjusted_closes[-30:])
        gain_buy = (
            previous_close * Fraction(1015, 1000) < adjusted_close
            <= previous_close * Fraction(104, 100)
        )
        if holding:
            if (protection_end is None or index > protection_end) and not golden:
                pending = "ma_sell"
        elif golden:
            pending = "ma_buy"
        elif gain_buy:
            pending = "gain_buy"

        if row['Date'] in positions:
            actions[row['Date']] = action_text(pending, holding)
    return positions, actions


def _replay_strategy_b(
    rows: list[dict[str, str]],
    voo_rows: list[dict[str, str]],
) -> tuple[dict[str, str], dict[str, str]]:
    """方案B（同向X），信号在收盘确认，次日开盘执行。

    Fraction 对数据源未四舍五入的复权价格进行精确运算，避免 1.5% 和
    4% 门槛附近的误判。未收盘行仅执行前一日订单，不产生新信号。
    """
    chronological = sorted(rows, key=lambda row: row["Date"])
    days = [date.fromisoformat(row["Date"]) for row in chronological]
    if len(days) != len(set(days)):
        raise ValueError("方案B无法计算：DIA行情日期重复。")
    voo_by_date = {row["Date"]: row for row in voo_rows}
    if len(voo_by_date) != len(voo_rows):
        raise ValueError("方案B无法计算：VOO行情日期重复。")
    first_output = next(
        (i for i, day in enumerate(days) if day >= OUTPUT_START_DATE), len(days)
    )
    if first_output == len(days):
        return {}, {}
    if first_output == 0:
        raise ValueError("方案B需要2025年以前的行情预热，请保留2024-11-01起的取数。")

    holding = False
    pending: str | None = None
    protection_end: int | None = None
    dia_closes: list[Fraction] = []
    voo_closes: list[Fraction] = []
    positions: dict[str, str] = {}
    actions: dict[str, str] = {}
    for i, row in enumerate(chronological):
        if i >= first_output:
            if pending in ("ma_buy", "gain_buy"):
                holding = True
                protection_end = i + 5 if pending == "gain_buy" else None
            elif pending in ("ma_sell", "drop_sell"):
                holding = False
                protection_end = None
            pending = None
            positions[row["Date"]] = "持仓" if holding else "空仓"
            actions[row["Date"]] = "继续持仓" if holding else "继续空仓"

        if row.get("_is_completed", "1") != "1":
            if i != len(chronological) - 1:
                raise ValueError("方案B无法计算：未收盘行情后还有其他交易日。")
            actions[row['Date']] = '待收盘确认（不生成信号）'
            continue
        voo = voo_by_date.get(row["Date"])
        if voo is None or voo.get("_is_completed", "1") != "1":
            raise ValueError(f"方案B无法计算：缺少{row['Date']}的VOO已收盘行情，请重试下载。")
        for symbol, item, closes in (("DIA", row, dia_closes), ("VOO", voo, voo_closes)):
            value = Decimal(item.get("_adj_close_raw", item["Adj Close"]))
            if not value.is_finite() or value <= 0:
                raise ValueError(f"方案B无法计算：{row['Date']}的{symbol}复权收盘价无效。")
            closes.append(Fraction(value))
        if i < first_output - 1:
            continue
        if len(voo_closes) < 30 or len(dia_closes) < 3:
            raise ValueError("方案B无法计算：30日均线或两日涨跌幅预热数据不足。")
        golden = sum(voo_closes[-10:]) * 3 > sum(voo_closes[-30:])
        previous_return = dia_closes[-2] / dia_closes[-3] - 1
        daily_return = dia_closes[-1] / dia_closes[-2] - 1
        two_day_return = previous_return + daily_return
        gain_buy = (
            previous_return > 0 and daily_return > 0
            and Fraction(15, 1000) < two_day_return <= Fraction(4, 100)
        )
        drop_sell = (
            previous_return < 0 and daily_return < 0
            and two_day_return < -Fraction(15, 1000)
        )
        if holding:
            if drop_sell:
                pending = "drop_sell"
            elif (protection_end is None or i > protection_end) and not golden:
                pending = "ma_sell"
        elif golden:
            pending = "ma_buy"
        elif gain_buy:
            pending = "gain_buy"
        if row['Date'] in positions:
            actions[row['Date']] = action_text(pending, holding)
    return positions, actions


def action_text(pending: str | None, holding: bool) -> str:
    return {
        'ma_buy': '次日待买入（均线买入）',
        'gain_buy': '次日待买入（涨幅买入）',
        'ma_sell': '次日待卖出（均线卖出）',
        'drop_sell': '次日待卖出（跌幅卖出）',
    }.get(pending, '继续持仓' if holding else '继续空仓')


def strategy_a_positions(rows: list[dict[str, str]]) -> dict[str, str]:
    return _replay_strategy_a(rows)[0]


def strategy_b_positions(rows, voo_rows) -> dict[str, str]:
    return _replay_strategy_b(rows, voo_rows)[0]


def strategy_a_next_actions(rows: list[dict[str, str]]) -> dict[str, str]:
    return _replay_strategy_a(rows)[1]


def strategy_b_next_actions(rows, voo_rows) -> dict[str, str]:
    return _replay_strategy_b(rows, voo_rows)[1]


def write_xlsx(
    rows: list[dict[str, str]], output_file: Path, voo_rows: list[dict[str, str]]
) -> Path:
    actions = strategy_a_next_actions(rows)
    actions_b = strategy_b_next_actions(rows, voo_rows)
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "DIA"
    worksheet.append(
        [
            "Date",
            "Open",
            "Adj Open",
            "Close",
            "Adj Close",
            "复权日收益率",
            "5日/30日均线状态",
            ACTION_FIELD,
            ACTION_B_FIELD,
        ]
    )

    status_by_date: dict[str, str] = {}
    ma10_ma20_status_by_date: dict[str, str] = {}
    return_by_date: dict[str, float | None] = {}
    chronological_rows = sorted(rows, key=lambda item: item["Date"])
    adjusted_closes: list[float] = []
    for row in chronological_rows:
        adjusted_close = float(row.get("_adj_close_raw", row["Adj Close"]))
        previous_adjusted_close = adjusted_closes[-1] if adjusted_closes else None
        return_by_date[row["Date"]] = (
            (adjusted_close / previous_adjusted_close - 1) * 100
            if previous_adjusted_close
            else None
        )

        adjusted_closes.append(adjusted_close)
        if len(adjusted_closes) < 20:
            ma10_ma20_status = "数据不足"
        else:
            ma10 = sum(adjusted_closes[-10:]) / 10
            ma20 = sum(adjusted_closes[-20:]) / 20
            ma10_ma20_status = "金叉状态" if ma10 > ma20 else "死叉"
        ma10_ma20_status_by_date[row["Date"]] = ma10_ma20_status

        if len(adjusted_closes) < 30:
            status = "数据不足"
        else:
            ma5 = sum(adjusted_closes[-5:]) / 5
            ma30 = sum(adjusted_closes[-30:]) / 30
            status = "金叉状态" if ma5 > ma30 else "死叉"
        status_by_date[row["Date"]] = status

    output_rows = [
        row
        for row in sorted(rows, key=lambda item: item["Date"], reverse=True)
        if date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
    ]

    for row in output_rows:
        worksheet.append(
            [
                date.fromisoformat(row["Date"]),
                float(row["Open"]),
                float(row["Adj Open"]),
                float(row["Close"]),
                float(row["Adj Close"]),
                return_by_date[row["Date"]],
                status_by_date[row["Date"]],
                actions[row["Date"]],
                actions_b[row["Date"]],
            ]
        )
        for status_column in (7,):
            status_cell = worksheet.cell(row=worksheet.max_row, column=status_column)
            if status_cell.value == "死叉":
                status_cell.font = Font(color="FFFF0000")
        for column in (8, 9):
            position_cell = worksheet.cell(row=worksheet.max_row, column=column)
            if "次日待买入" in position_cell.value or "次日待卖出" in position_cell.value:
                position_cell.font = Font(color="FFFF0000")

    for column_letter in (
        "A",
        "B",
        "C",
        "D",
        "E",
        "F",
        "G",
        "H",
        "I",
    ):
        worksheet.column_dimensions[column_letter].width = 15
    for column_letter in ("H", "I"):
        worksheet.column_dimensions[column_letter].width = 36
    for cell in worksheet["A"][1:]:
        cell.number_format = "yyyy-mm-dd"
    for row in worksheet.iter_rows(min_row=2, min_col=2, max_col=5):
        for cell in row:
            cell.number_format = "0.00"
    for cell in worksheet["F"][1:]:
        cell.number_format = "0.00"
    for column_letter in ("G", "H", "I"):
        for cell in worksheet[column_letter][1:]:
            cell.alignment = Alignment(horizontal="right")
    # Do not add an Excel table or AutoFilter.
    try:
        workbook.save(output_file)
        return output_file
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback_file = output_file.with_name(
            f"{output_file.stem}_{timestamp}{output_file.suffix}"
        )
        workbook.save(fallback_file)
        print(
            f"Warning: {output_file} is open or locked. "
            f"Saved to {fallback_file} instead."
        )
        return fallback_file


def main() -> None:
    output_file = Path(__file__).resolve().with_name(OUTPUT_FILE_NAME)
    now = datetime.now(timezone.utc)
    today = now.astimezone(ZoneInfo("America/New_York")).date()

    try:
        payload = fetch_yahoo_chart(SYMBOL, FETCH_START_DATE, today)
        intraday_start = max(
            FETCH_START_DATE,
            today - timedelta(days=RECENT_INTRADAY_LOOKBACK_DAYS),
        )
        try:
            intraday_payload = fetch_yahoo_chart(
                SYMBOL,
                intraday_start,
                today,
                interval=GAP_INTERVAL,
            )
        except Exception as exc:
            intraday_payload = None
            print(f"Warning: recent hourly gap check failed: {exc}", file=sys.stderr)

        realtime_start = max(
            FETCH_START_DATE,
            today - timedelta(days=REALTIME_LOOKBACK_DAYS),
        )
        try:
            realtime_payload = fetch_yahoo_chart(
                SYMBOL,
                realtime_start,
                today,
                interval=REALTIME_INTERVAL,
            )
        except Exception as exc:
            realtime_payload = None
            print(f"Warning: 1-minute realtime update failed: {exc}", file=sys.stderr)

        rows = build_rows(payload, today, intraday_payload, realtime_payload, now=now)
        voo_payload = fetch_yahoo_chart("VOO", FETCH_START_DATE, today)
        try:
            voo_hourly = fetch_yahoo_chart("VOO", intraday_start, today, interval=GAP_INTERVAL)
        except Exception as exc:
            voo_hourly = None
            print(f"Warning: VOO recent hourly gap check failed: {exc}", file=sys.stderr)
        # B needs completed VOO closes only. A live DIA row uses the prior
        # completed close and does not require a same-day live VOO quote.
        voo_rows = build_rows(voo_payload, today, intraday_payload=voo_hourly, now=now)
        saved_file = write_xlsx(rows, output_file, voo_rows)

        output_count = sum(
            1 for row in rows if date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
        )
        print(f"Saved {output_count} rows to {saved_file}")
        print("最后两列为单日策略、双日策略次日操作；次日指下一美股交易日开盘，买卖指令标红。")
        print(f"Output date range: {OUTPUT_START_DATE:%Y-%m-%d} to {today:%Y-%m-%d}")
        if rows:
            print(
                f"Latest row: {rows[0]['Date']}, "
                f"Open {rows[0]['Open']}, Adj Open {rows[0]['Adj Open']}, "
                f"Close {rows[0]['Close']}, "
                f"Adj Close {rows[0]['Adj Close']}"
            )
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        raise


if __name__ == "__main__":
    main()
