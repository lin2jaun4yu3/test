#!/usr/bin/env python3
"""Fetch Yahoo Finance daily prices and adjusted moving-average status for DGRO.

Output:
    DGRO_open_adj_close_daily.xlsx

Rules:
    - Output start date: 2025-01-01
    - Fetch start date: 2024-11-01 (used only to warm up MA5/MA10/MA20/MA30)
    - End date: automatically detected as today
    - Columns: Date, Open, Adj Open, Close, Adj Close, 复权日收益率,
      5日/20日均线状态, 策略2仓位（次日开盘）
    - 策略2仓位（次日开盘）: 当日收盘确认的次日开盘目标，空仓显示红字
    - 盘中行不触发新交易，沿用最近已确认信号
    - DIA/VOO 同时下载用于信号计算，从2025年第一个交易日期初空仓开始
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
    - 5日/20日均线状态: Golden cross state when Adj MA5 > Adj MA20, death cross state otherwise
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


SYMBOL = "DGRO"
SIGNAL_SYMBOLS = ("DIA", "VOO")
POSITION_FIELD = "策略2仓位（次日开盘）"
# 从2025年第一个交易日空仓开始。此前行情仅用于计算均线。
STRATEGY_START_DATE = date(2025, 1, 1)
FETCH_START_DATE = date(2024, 11, 1)
OUTPUT_START_DATE = date(2025, 1, 1)
OUTPUT_FILE_NAME = "DGRO_open_adj_close_daily.xlsx"
RECENT_INTRADAY_LOOKBACK_DAYS = 14
REALTIME_LOOKBACK_DAYS = 2
GAP_INTERVAL = "1h"
REALTIME_INTERVAL = "1m"
XLSX_FIELDNAMES = [
    "Date",
    "Open",
    "Adj Open",
    "Close",
    "Adj Close",
    "复权日收益率",
    "5日/20日均线状态",
    POSITION_FIELD,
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
                    "_session_complete": False,
                }
            )

    rows_with_indicators = add_adjusted_ma_status(
        sorted(rows, key=lambda row: row["Date"])
    )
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
    adjusted_closes = [float(row["Adj Close"]) for row in rows]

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

        if ma5 is None or ma20 is None:
            row["5日/20日均线状态"] = ""
        elif ma5 > ma20:
            row["5日/20日均线状态"] = "金叉状态"
        else:
            row["5日/20日均线状态"] = "死叉"

        if ma5 is None or ma30 is None:
            row["5日/30日均线状态"] = ""
        elif ma5 > ma30:
            row["5日/30日均线状态"] = "金叉状态"
        else:
            row["5日/30日均线状态"] = "死叉"

    return sorted(rows, key=lambda row: row["Date"], reverse=True)


def moving_average(values: list[float], end_index: int, window: int) -> float | None:
    start_index = end_index - window + 1
    if start_index < 0:
        return None

    window_values = values[start_index : end_index + 1]
    return sum(window_values) / window


def fetch_symbol_rows(symbol: str, today: date) -> list[dict[str, str]]:
    """保留原有小时线补漏与盘中刷新，并保留均线预热行。"""
    payload = fetch_yahoo_chart(symbol, FETCH_START_DATE, today)
    try:
        hourly = fetch_yahoo_chart(
            symbol,
            max(FETCH_START_DATE, today - timedelta(days=RECENT_INTRADAY_LOOKBACK_DAYS)),
            today, interval=GAP_INTERVAL,
        )
    except Exception as exc:
        hourly = None
        print(f"Warning: {symbol} hourly gap check failed: {exc}", file=sys.stderr)
    try:
        minute = fetch_yahoo_chart(
            symbol,
            max(FETCH_START_DATE, today - timedelta(days=REALTIME_LOOKBACK_DAYS)),
            today, interval=REALTIME_INTERVAL,
        )
    except Exception as exc:
        minute = None
        print(f"Warning: {symbol} realtime update failed: {exc}", file=sys.stderr)
    return build_rows(payload, today, hourly, minute, include_warmup=True)


def add_strategy2_positions(
    dgro_rows: list[dict[str, str]],
    dia_rows: list[dict[str, str]],
    voo_rows: list[dict[str, str]],
) -> list[dict[str, str]]:
    """最右列为该日收盘确认的下一交易日开盘目标仓位。

    2025年第一个交易日期初空仓。先执行前日信号，再判断今日信号。
    盘中行沿用最近已确认信号（即当日开盘后的仓位），不生成新交易。
    不读取已四舍五入的收益率或MA文字，使用原表复权收盘价重算。
    """
    tables = {}
    for symbol, rows in (("DGRO", dgro_rows), ("DIA", dia_rows), ("VOO", voo_rows)):
        table = {row["Date"]: dict(row) for row in rows}
        if len(table) != len(rows):
            raise ValueError(f"{symbol} contains duplicate trading dates.")
        if not table:
            raise ValueError(f"{symbol} has no price data.")
        tables[symbol] = table
    dates = sorted(tables["DGRO"])
    if any(set(table) != set(dates) for table in tables.values()):
        raise ValueError(
            "DGRO/DIA/VOO trading dates differ. Retry after all three price "
            "series are complete; position output was not generated."
        )
    prices = {
        symbol: [Decimal(table[day]["Adj Close"]) for day in dates]
        for symbol, table in tables.items()
    }
    if any(not price.is_finite() or price <= 0 for values in prices.values() for price in values):
        raise ValueError("Adjusted closes must be positive finite values.")

    def golden(symbol: str, i: int, short: int, long: int) -> bool:
        values = prices[symbol]
        # 交叉相乘，均线相等时严格为死叉。
        return sum(values[i-short+1:i+1]) * long > sum(values[i-long+1:i+1]) * short

    def exceeds(symbol: str, i: int, amount: str, upward: bool = True) -> bool:
        values = prices[symbol]
        move = values[i] - values[i-1]
        threshold = values[i-1] * Decimal(amount)
        return move > threshold if upward else move < -threshold

    holding = target = False
    protected_until = waiting_until = -1
    after_drop = False
    pending_kind = ""
    for i, day in enumerate(dates):
        row = tables["DGRO"][day]
        if date.fromisoformat(day) < STRATEGY_START_DATE:
            continue
        if i < 29:
            raise ValueError("At least 30 common warm-up sessions are required before strategy output.")
        if pending_kind:
            holding = target
            if holding:
                after_drop = False
                waiting_until = -1
                protected_until = i + 6 if pending_kind == "涨幅买入" else -1
            else:
                protected_until = -1
                after_drop = pending_kind == "跌幅卖出"
                waiting_until = i + 6 if after_drop else -1
        pending_kind = ""

        complete = all(tables[s][day].get("_session_complete", True) for s in tables)
        if not complete:
            if i != len(dates)-1:
                raise ValueError("Only the latest trading session may be incomplete.")
            row[POSITION_FIELD] = "持仓" if holding else "空仓"
            continue

        g = golden("DGRO", i, 5, 20)
        d = golden("DIA", i, 5, 30)
        v = golden("VOO", i, 10, 20)
        surge = (
            exceeds("DIA", i, "0.015") or exceeds("DGRO", i, "0.02")
        ) and not (
            exceeds("DIA", i, "0.04") or exceeds("DGRO", i, "0.04")
        )
        drop = exceeds("DIA", i, "0.02", False) or exceeds("DGRO", i, "0.02", False)
        # MA20今日低于昨日，等价于今日收盘低于20个交易日前收盘。
        declining = prices["DGRO"][i] < prices["DGRO"][i-20]
        target = holding
        if holding:
            protected = i < protected_until
            if drop and (protected or declining):
                target = False
                pending_kind = "跌幅卖出"
            elif not protected and (not g or not (d or v)):
                target = False
                pending_kind = "均线卖出"
        else:
            trend_entry = g and ((d or v) if after_drop else (d and v))
            if i >= waiting_until and trend_entry:
                target = True
                pending_kind = "均线买入"
            elif surge:
                target = True
                pending_kind = "涨幅买入"
        row[POSITION_FIELD] = "持仓" if target else "空仓"
    return sorted(tables["DGRO"].values(), key=lambda row: row["Date"], reverse=True)


def write_xlsx(rows: list[dict[str, str]], output_file: Path) -> None:
    sheet_rows = [XLSX_FIELDNAMES] + [
        [row.get(fieldname, "") for fieldname in XLSX_FIELDNAMES] for row in rows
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
    <sheet name="DGRO" sheetId="1" r:id="rId1"/>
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
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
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
                and XLSX_FIELDNAMES[column_index - 1] in {"复权日收益率", "距离10日均线距离", "距离30日均线距离"}
                and value
            ):
                cells_xml.append(f'<c r="{cell_ref}" s="2"><v>{float(value):.2f}</v></c>')
            elif (
                row_number > 1
                and XLSX_FIELDNAMES[column_index - 1]
                in {"5日/20日均线状态", "5日/30日均线状态", POSITION_FIELD}
                and value in {"死叉", "空仓"}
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
    <col min="1" max="{len(XLSX_FIELDNAMES)}" width="14" customWidth="1"/>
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
        all_rows = {
            symbol: fetch_symbol_rows(symbol, today)
            for symbol in (SYMBOL, *SIGNAL_SYMBOLS)
        }
        rows = add_strategy2_positions(
            all_rows[SYMBOL], all_rows["DIA"], all_rows["VOO"]
        )
        rows = [
            row for row in rows
            if date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
        ]
        write_xlsx(rows, output_file)

        print(f"Saved {len(rows)} rows to {output_file}")
        print("策略2仓位为当日收盘确认后的次日开盘目标；盘中行沿用最近确认仓位。")
        print("策略2从2025年第一个交易日期初空仓开始，DGRO 5/20、DIA 5/30、VOO 10/20。")
        print(f"Output date range: {OUTPUT_START_DATE:%Y-%m-%d} to {today:%Y-%m-%d}")
        if rows:
            print(
                f"Latest row: {rows[0]['Date']}, "
                f"Open {rows[0]['Open']}, Adj Open {rows[0]['Adj Open']}, "
                f"Close {rows[0]['Close']}, "
                f"Adj Close {rows[0]['Adj Close']}"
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
