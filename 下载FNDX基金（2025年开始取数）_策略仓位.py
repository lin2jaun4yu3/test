#!/usr/bin/env python3
"""Fetch Yahoo Finance daily prices and adjusted moving-average status for FNDX.

Output:
    FNDX_open_adj_close_daily.xlsx

Rules:
    - Output start date: 2025-01-01 (earlier warm-up rows are never exported)
    - Fetch start date: 2024-11-01 (used only to warm up MA5/MA10/MA20/MA30)
    - End date: automatically detected as today
    - Columns: Date, Open, Adj Open, Close, Adj Close, 复权日收益率,
      仓位状态, 收盘信号与次日操作
    - 仓位状态: 当日开盘后的实际仓位，空仓为红字
    - 收盘信号与次日操作: 显示已触发的待买入/待卖出指令及原因
    - “次日”指下一交易日；盘中行标记信号待确认，不发出新指令
    - 2025年首个交易日期初空仓；DIA/VOO行情仅用于信号
    - 收盘信号下一开盘执行，盘中行不产生新信号
    - 距离10日均线距离、距离30日均线距离: Calculated internally but not written to XLSX
    - Sort: Date descending
    - Open: 2 decimal places
    - Adj Open: 2 decimal places
    - Close: 2 decimal places
    - Adj Close: 2 decimal places
    - Adj MA5: 5-day moving average based on Adj Close
    - Adj MA10: 10-day moving average based on Adj Close
    - Adj MA20: 20-day moving average based on Adj Close
    - Adj MA30: 30-day moving average based on Adj Close
    - 复权日收益率: Daily return based on Adj Close, shown as percentage points without the percent sign
    - 离开5日/10日均线的距离: (Adj Close / corresponding adjusted MA - 1) * 100,
      shown as percentage points without the percent sign
    - 10日/20日均线状态: Calculated internally, not written to XLSX
    - 距离10日均线距离: (Adj Close / Adj MA10 - 1) * 100, shown with 2 decimal places
    - 距离30日均线距离: (Adj Close / Adj MA30 - 1) * 100, shown with 2 decimal places
    - 5日/30日均线状态: Golden cross state when Adj MA5 > Adj MA30, death cross state otherwise
    - During market hours, the newest row is refreshed from Yahoo 1-minute bars
    - Recent missing Yahoo daily bars are rebuilt from hourly bars
"""

from __future__ import annotations

import argparse
import json
import sys
import urllib.parse
import urllib.request
import zipfile
from decimal import Decimal
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from xml.sax.saxutils import escape
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


SYMBOL = "FNDX"
# XLSX 从 2025 年开始。此前 61 个自然日仅用于计算年初均线。
OUTPUT_START_DATE = date(2025, 1, 1)
FETCH_START_DATE = OUTPUT_START_DATE - timedelta(days=61)
OUTPUT_FILE_NAME = "FNDX_open_adj_close_daily.xlsx"
RECENT_INTRADAY_LOOKBACK_DAYS = 14
REALTIME_LOOKBACK_DAYS = 2
GAP_INTERVAL = "1h"
REALTIME_INTERVAL = "1m"
POSITION_FIELD = "仓位状态"
SIGNAL_FIELD = "收盘信号与次日操作"
SIGNAL_DESCRIPTIONS = {
    "BUY_MA": "收盘后已触发、次日待买入（均线买入）",
    "BUY_GAIN": "收盘后已触发、次日待买入（涨幅买入）",
    "SELL_MA": "收盘后已触发、次日待卖出（均线卖出）",
    "SELL_DROP": "收盘后已触发、次日待卖出（跌幅卖出）",
}
XLSX_FIELDNAMES = [
    "Date",
    "Open",
    "Adj Open",
    "Close",
    "Adj Close",
    "复权日收益率",
    POSITION_FIELD,
    SIGNAL_FIELD,
]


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
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(symbol)}?{params}"

    request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(request, timeout=30) as response:
        return json.loads(response.read().decode("utf-8"))


def build_rows(
    payload: dict,
    end_date: date,
    intraday_payload: dict | None = None,
    realtime_payload: dict | None = None,
    *,
    include_warmup: bool = False,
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
    latest_session_in_progress = bool(
        latest_market_time
        and (
            (
                regular_session_start is not None
                and regular_session_end is not None
                and regular_session_start <= latest_market_time < regular_session_end
            )
            or (
                (regular_session_start is None or regular_session_end is None)
                and time(9, 30)
                <= datetime.fromtimestamp(latest_market_time, tz=exchange_tz).time()
                < time(16, 0)
            )
        )
    )
    latest_session_completed = bool(
        latest_market_time and not latest_session_in_progress
    )
    now = datetime.now(exchange_tz)
    if latest_market_date is not None:
        close_time = datetime.combine(latest_market_date, time(16), exchange_tz)
        if regular_session_end is not None:
            session_end = datetime.fromtimestamp(regular_session_end, exchange_tz)
            if session_end.date() == latest_market_date:
                close_time = session_end
        latest_session_completed = now >= close_time
        latest_session_in_progress = (
            latest_market_date == now.date()
            and time(9, 30) <= now.time()
            and not latest_session_completed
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
        if trade_date == latest_market_date and not latest_session_completed:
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
                "_adj_close_raw": str(adj_close_price),
            }
        )

    # Yahoo occasionally returns a timestamped daily record whose OHLC fields
    # are all null. Rebuild such recent gaps from hourly data, but only for
    # completed sessions only, so an in-progress session is never mistaken for
    # a completed daily bar.
    if intraday_payload is not None and rows:
        latest_daily_date = max(date.fromisoformat(row["Date"]) for row in rows)
        latest_completed_date = latest_daily_date
        if latest_session_completed and latest_market_date is not None:
            latest_completed_date = max(latest_completed_date, latest_market_date)
        known_dates = {date.fromisoformat(row["Date"]) for row in rows}
        hourly_rows = aggregate_intraday_rows(intraday_payload, end_date)

        for trade_date, hourly_row in sorted(hourly_rows.items()):
            if trade_date in known_dates or trade_date > latest_completed_date:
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
                    "_adj_close_raw": str(close * factor),
                }
            )

    # During the regular session, append the current trading day's first Open
    # and latest Close from Yahoo's 1-minute data. Each run refreshes this row
    # and recalculates the daily return and moving-average fields.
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
                    "_adj_close_raw": str(close * factor),
                }
            )

    rows_with_indicators = add_adjusted_ma_status(
        sorted(rows, key=lambda row: row["Date"])
    )
    for row in rows_with_indicators:
        day = date.fromisoformat(row["Date"])
        close_time = datetime.combine(day, time(16), exchange_tz)
        if regular_session_end is not None:
            session_end = datetime.fromtimestamp(regular_session_end, exchange_tz)
            if session_end.date() == day:
                close_time = session_end
        row["_is_completed"] = "1" if now >= close_time else "0"
    return [
        row
        for row in rows_with_indicators
        if include_warmup or date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
    ]


def aggregate_intraday_rows(
    payload: dict,
    end_date: date,
) -> dict[date, dict[str, float]]:
    chart = payload.get("chart", {})
    if chart.get("error"):
        raise RuntimeError(f"Yahoo hourly data returned an error: {chart['error']}")

    result = chart.get("result") or []
    if not result:
        return {}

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


def add_adjusted_ma_status(rows: list[dict[str, str]]) -> list[dict[str, str]]:
    adjusted_closes = [
        Decimal(row.get("_adj_close_raw", row["Adj Close"])) for row in rows
    ]

    for index, row in enumerate(rows):
        if index == 0:
            row["复权日收益率"] = ""
        else:
            daily_return = adjusted_closes[index] / adjusted_closes[index - 1] - 1
            row["复权日收益率"] = f"{daily_return * 100:.2f}"

        ma5 = moving_average(adjusted_closes, index, 5)
        ma10 = moving_average(adjusted_closes, index, 10)
        ma20 = moving_average(adjusted_closes, index, 20)
        ma30 = moving_average(adjusted_closes, index, 30)
        row["Adj MA5"] = f"{ma5:.2f}" if ma5 is not None else ""
        row["Adj MA10"] = f"{ma10:.2f}" if ma10 is not None else ""
        row["Adj MA20"] = f"{ma20:.2f}" if ma20 is not None else ""
        row["Adj MA30"] = f"{ma30:.2f}" if ma30 is not None else ""

        # Percentage distance (bias) from the adjusted moving average:
        # positive means Adj Close is above the MA; negative means below.
        current_adj_close = adjusted_closes[index]
        row["离开5日均线的距离"] = (
            f"{(current_adj_close / ma5 - 1) * 100:.2f}"
            if ma5 is not None and ma5 != 0
            else ""
        )
        row["距离10日均线距离"] = (
            f"{(current_adj_close / ma10 - 1) * 100:.2f}"
            if ma10 is not None and ma10 != 0
            else ""
        )
        row["距离30日均线距离"] = (
            f"{(current_adj_close / ma30 - 1) * 100:.2f}"
            if ma30 is not None and ma30 != 0
            else ""
        )

        if ma10 is None or ma20 is None:
            row["10日/20日均线状态"] = ""
        elif sum(adjusted_closes[index-9:index+1]) * 20 > sum(adjusted_closes[index-19:index+1]) * 10:
            row["10日/20日均线状态"] = "\u91d1\u53c9\u72b6\u6001"
        else:
            row["10日/20日均线状态"] = "\u6b7b\u53c9"

        if ma5 is None or ma30 is None:
            row["5日/30日均线状态"] = ""
        elif sum(adjusted_closes[index-4:index+1]) * 30 > sum(adjusted_closes[index-29:index+1]) * 5:
            row["5日/30日均线状态"] = "金叉状态"
        else:
            row["5日/30日均线状态"] = "死叉"

    return sorted(rows, key=lambda row: row["Date"], reverse=True)


def moving_average(values: list[Decimal], end_index: int, window: int) -> Decimal | None:
    start_index = end_index - window + 1
    if start_index < 0:
        return None

    window_values = values[start_index : end_index + 1]
    return sum(window_values) / window


def fetch_symbol_rows(symbol: str, today: date) -> list[dict[str, str]]:
    """三只ETF均补查小时线；仅FNDX更新盘中行。预热行留给策略使用。"""
    daily = fetch_yahoo_chart(symbol, FETCH_START_DATE, today)
    start = max(FETCH_START_DATE, today - timedelta(days=RECENT_INTRADAY_LOOKBACK_DAYS))
    try:
        hourly = fetch_yahoo_chart(symbol, start, today, GAP_INTERVAL)
    except Exception as exc:
        hourly = None
        print(f"Warning: {symbol} hourly gap check failed: {exc}", file=sys.stderr)
    minute = None
    if symbol == SYMBOL:
        start = max(FETCH_START_DATE, today - timedelta(days=REALTIME_LOOKBACK_DAYS))
        try:
            minute = fetch_yahoo_chart(symbol, start, today, REALTIME_INTERVAL)
        except Exception as exc:
            print(f"Warning: {symbol} realtime update failed: {exc}", file=sys.stderr)
    return build_rows(daily, today, hourly, minute, include_warmup=True)


def add_strategy_position_status(
    fndx_rows: list[dict[str, str]],
    dia_rows: list[dict[str, str]],
    voo_rows: list[dict[str, str]],
) -> list[dict[str, str]]:
    """从2025年首个交易日期初空仓开始，输出当日开盘后的实际仓位。

    保护/等待期成交日为第1日，至第6日收盘仍有效。收盘产生的
    指令只在下一行开盘生效。单独输出收盘指令，不改变当日仓位。
    盘中行沿用已执行仓位，显示信号待确认，不产生新指令。
    仅使用未先行舍入的复权价格判断门槛和均线。
    """
    sources = {}
    for symbol, records in (("FNDX", fndx_rows), ("DIA", dia_rows), ("VOO", voo_rows)):
        ordered = sorted((dict(r) for r in records), key=lambda r: r["Date"])
        if not ordered:
            raise RuntimeError(f"{symbol}行情为空，不能计算仓位。")
        if len({r["Date"] for r in ordered}) != len(ordered):
            raise RuntimeError(f"{symbol}行情日期重复，不能计算仓位。")
        live_seen = False
        for row in ordered:
            if row.get("_is_completed", "1") != "1":
                if live_seen:
                    raise RuntimeError(f"{symbol}存在多条未收盘记录，请重新下载。")
                live_seen = True
            elif live_seen:
                raise RuntimeError(f"{symbol}历史中存在未收盘记录，请重新下载。")
            price = Decimal(row.get("_adj_close_raw", row["Adj Close"]))
            if not price.is_finite() or price <= 0:
                raise RuntimeError(f"{symbol}复权收盘价必须是正的有限数值。")
        sources[symbol] = {r["Date"]: r for r in ordered}

    completed = {
        symbol: {day for day, row in records.items()
                 if row.get("_is_completed", "1") == "1"}
        for symbol, records in sources.items()
    }
    required = set.union(*completed.values())
    for symbol, days in completed.items():
        missing = sorted(required - days)
        if missing:
            raise RuntimeError(f"{symbol}缺少已收盘行情 {missing[0]}，请补齐三只ETF后重试。")

    dates = sorted(required)
    prices = {
        symbol: [Decimal(records[day].get("_adj_close_raw", records[day]["Adj Close"]))
                 for day in dates]
        for symbol, records in sources.items()
    }
    indices = {day: i for i, day in enumerate(dates)}
    holding = False
    pending = ""
    protected_until = waiting_until = -1
    after_drop = False
    result = []

    def golden(symbol: str, i: int, short: int, long: int) -> bool:
        p = prices[symbol]
        return sum(p[i-short+1:i+1]) * long > sum(p[i-long+1:i+1]) * short

    def above(symbol: str, i: int, bp: int) -> bool:
        p = prices[symbol]
        return (p[i] - p[i-1]) * 10000 > p[i-1] * bp

    def below(symbol: str, i: int, bp: int) -> bool:
        p = prices[symbol]
        return (p[i] - p[i-1]) * 10000 < -p[i-1] * bp

    for day in sorted(sources["FNDX"]):
        if day < OUTPUT_START_DATE.isoformat():
            continue
        row = sources["FNDX"][day]
        session = len(result)
        if pending:
            holding = pending.startswith("BUY")
            if holding:
                protected_until = session + 5 if pending == "BUY_GAIN" else -1
                waiting_until = -1
                after_drop = False
            else:
                protected_until = -1
                after_drop = pending == "SELL_DROP"
                waiting_until = session + 5 if after_drop else -1
            pending = ""
        row[POSITION_FIELD] = "持仓" if holding else "空仓"
        row["_next_open_position"] = row[POSITION_FIELD]
        row[SIGNAL_FIELD] = "未触发买卖信号、继续" + row[POSITION_FIELD]
        result.append(row)
        if row.get("_is_completed", "1") != "1":
            row[SIGNAL_FIELD] = (
                "盘中未收盘、信号待确认（当前" + row[POSITION_FIELD] + "）"
            )
            continue
        i = indices[day]
        if i < 29:
            raise RuntimeError(f"{day}均线预热不足，需要至少30个共同交易日。")
        f = golden("FNDX", i, 10, 20)
        d = golden("DIA", i, 5, 30)
        v = golden("VOO", i, 10, 20)
        gain = (above("DIA", i, 200) or above("FNDX", i, 150)) and not (
            above("DIA", i, 400) or above("FNDX", i, 400))
        drop = below("DIA", i, 200) or below("FNDX", i, 175)
        falling = prices["FNDX"][i] < prices["FNDX"][i-20]
        if holding:
            protected = session <= protected_until
            if drop and (protected or falling):
                pending = "SELL_DROP"
            elif not protected and (not f or not (d or v)):
                pending = "SELL_MA"
        else:
            waiting = after_drop and session <= waiting_until
            trend = f and ((d or v) if after_drop else (d and v))
            if not waiting and trend:
                pending = "BUY_MA"
            elif gain:
                pending = "BUY_GAIN"
        if pending:
            row["_next_open_position"] = "持仓" if pending.startswith("BUY") else "空仓"
            row[SIGNAL_FIELD] = SIGNAL_DESCRIPTIONS[pending]
    if not result:
        raise RuntimeError("2025年起没有可输出的FNDX行情。")
    return sorted(result, key=lambda r: r["Date"], reverse=True)


def write_xlsx(rows: list[dict[str, str]], output_file: Path) -> None:
    sheet_rows = [XLSX_FIELDNAMES] + [
        [row.get(fieldname, "") for fieldname in XLSX_FIELDNAMES]
        for row in rows
        if date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
    ]

    with zipfile.ZipFile(output_file, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", build_content_types_xml())
        archive.writestr("_rels/.rels", build_root_rels_xml())
        archive.writestr("xl/workbook.xml", build_workbook_xml())
        archive.writestr("xl/_rels/workbook.xml.rels", build_workbook_rels_xml())
        archive.writestr("xl/styles.xml", build_styles_xml())
        archive.writestr("xl/worksheets/sheet1.xml", build_sheet_xml(sheet_rows))


def build_content_types_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""


def build_root_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""


def build_workbook_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="FNDX" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""


def build_workbook_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""


def build_styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
    <numFmt numFmtId="165" formatCode="0.00"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><sz val="11"/><name val="Calibri"/><color rgb="FFFF0000"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""


def build_sheet_xml(sheet_rows: list[list[str]]) -> str:
    rows_xml = []
    for row_number, values in enumerate(sheet_rows, start=1):
        cells_xml = []
        for column_index, value in enumerate(values, start=1):
            cell_ref = f"{column_letter(column_index)}{row_number}"
            if row_number > 1 and column_index == 1 and value:
                trade_date = datetime.strptime(value, "%Y-%m-%d").date()
                excel_serial = (trade_date - date(1899, 12, 30)).days
                cells_xml.append(f'<c r="{cell_ref}" s="1"><v>{excel_serial}</v></c>')
            elif (
                row_number > 1
                and XLSX_FIELDNAMES[column_index - 1]
                in {"复权日收益率", "距离10日均线距离", "距离30日均线距离"}
                and value
            ):
                cells_xml.append(f'<c r="{cell_ref}" s="2"><v>{float(value):.2f}</v></c>')
            elif (
                row_number > 1
                and (
                    (XLSX_FIELDNAMES[column_index - 1]
                     in {"10日/20日均线状态", "5日/30日均线状态", POSITION_FIELD}
                     and value in {"死叉", "空仓"})
                    or (XLSX_FIELDNAMES[column_index - 1] == SIGNAL_FIELD
                        and ("次日待卖出" in value or "继续空仓" in value))
                )
            ):
                cells_xml.append(
                    f'<c r="{cell_ref}" s="3" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
                )
            else:
                cells_xml.append(
                    f'<c r="{cell_ref}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
                )
        rows_xml.append(f'<row r="{row_number}">{"".join(cells_xml)}</row>')

    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="{len(XLSX_FIELDNAMES) - 1}" width="14" customWidth="1"/>
    <col min="{len(XLSX_FIELDNAMES)}" max="{len(XLSX_FIELDNAMES)}" width="64" customWidth="1"/>
  </cols>
  <sheetData>
    {"".join(rows_xml)}
  </sheetData>
</worksheet>"""


def column_letter(column_index: int) -> str:
    letters = ""
    while column_index:
        column_index, remainder = divmod(column_index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--no-pause",
        action="store_true",
        help="Exit immediately after running. Useful when called from terminal or scheduler.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    output_file = Path(__file__).resolve().with_name(OUTPUT_FILE_NAME)
    today = date.today()

    try:
        fndx_rows = fetch_symbol_rows(SYMBOL, today)
        dia_rows = fetch_symbol_rows("DIA", today)
        voo_rows = fetch_symbol_rows("VOO", today)
        rows = add_strategy_position_status(fndx_rows, dia_rows, voo_rows)
        write_xlsx(rows, output_file)

        print(f"Saved {len(rows)} rows to {output_file}")
        print("仓位状态为当日开盘后的实际仓位，收盘信号在下一交易日开盘执行。")
        print("最右列展示收盘后已触发、次日待买入/待卖出；次日指下一交易日。")
        print("2025年首个交易日期初空仓，2024年行情仅用于预热。")
        print(f"Output date range: {OUTPUT_START_DATE:%Y-%m-%d} to {today:%Y-%m-%d}")
        if rows:
            print(
                f"Latest row: {rows[0]['Date']}, "
                f"Open {rows[0]['Open']}, Adj Open {rows[0]['Adj Open']}, "
                f"Close {rows[0]['Close']}, "
                f"Adj Close {rows[0]['Adj Close']}, "
                f"仓位状态 {rows[0][POSITION_FIELD]}"
            )
            print(f"{SIGNAL_FIELD}：{rows[0][SIGNAL_FIELD]}")
            print(
                f"下一交易日开盘目标：{rows[0]['_next_open_position']}"
                + ("（盘中暂沿用当前仓位，待收盘确认）"
                   if rows[0].get("_is_completed", "1") != "1" else "")
            )
    except PermissionError as exc:
        print(
            "Error: XLSX file cannot be written. Close it in Excel/WPS, then run again.",
            file=sys.stderr,
        )
        print(f"Output file: {output_file}", file=sys.stderr)
        print(f"Details: {exc}", file=sys.stderr)
        if args.no_pause:
            raise
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        if args.no_pause:
            raise


if __name__ == "__main__":
    main()
