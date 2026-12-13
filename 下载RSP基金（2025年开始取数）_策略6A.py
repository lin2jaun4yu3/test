#!/usr/bin/env python3
"""Fetch Yahoo Finance daily prices for RSP.US.

新增列“仓位状态”按上传的原版6A计算，显示当日开盘后的实际持仓。
当天收盘确认的买卖信号在下一交易日开盘执行，从下一行日期改变状态。
2025年首个交易日从空仓开始，2024年11月起的行情只用于预热。
盘中未收盘行可显示价格和实际仓位，不用其临时收盘价生成交易信号。
此版本使用PDF中的DIA涨超1.50%、RSP涨超2%、任一下跌超2%的规则。
涨幅买入保护和跌幅卖出等待均为成交日及之后5个交易日共6天。

Output:
    RSP_open_adj_close_daily.xlsx

Rules:
    - Symbol: RSP
    - Output start date: 2025-01-01
    - Fetch start date: 2024-11-01 (only used to warm up MA5/MA10/MA20/MA30)
    - End date: automatically detected as today
    - Columns: Date, Open, Adj Open, Close, Adj Close, 复权日收益率,
      5日/30日均线状态, 仓位状态
    - 距离10日均线距离、距离30日均线距离: Calculated internally but not written to XLSX
    - Sort: Date descending
    - Open: 2 decimal places
    - Adj Open: 2 decimal places
    - Close: 2 decimal places
    - Adj Close: 2 decimal places
    - 5日/30日均线状态: 5日均线 > 30日均线显示“金叉状态”，否则显示“死叉”
    - 10日/20日均线状态: Calculated internally but not written to XLSX
    - 复权日收益率: Daily return based on Adj Close, shown as percentage points without the percent sign
    - 距离10日均线距离: (Adj Close / Adj MA10 - 1) * 100, shown with 2 decimal places
    - 距离30日均线距离: (Adj Close / Adj MA30 - 1) * 100, shown with 2 decimal places
    - During market hours, the newest row is refreshed from Yahoo 1-minute bars
    - Recent missing Yahoo daily bars are rebuilt from hourly bars
    - Fetch DIA and VOO internally for the uploaded original RSP strategy 6A
    - 仓位状态 is the actual position after that day's open (持仓 / 空仓)
    - Start flat on the first trading day on or after 2025-01-01
    - Close-confirmed signals execute at the next trading day's open
    - Partial intraday bars do not generate strategy signals
    - 空仓 is displayed in red
"""

from __future__ import annotations

import argparse
import json
from decimal import Decimal
import sys
import urllib.parse
import urllib.request
import zipfile
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from xml.sax.saxutils import escape
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


# Yahoo Finance 上该基金代码为 RSP，不带“.US”。
SYMBOL = "RSP"
DISPLAY_SYMBOL = "RSP.US"
FETCH_START_DATE = date(2024, 11, 1)
OUTPUT_START_DATE = date(2025, 1, 1)
OUTPUT_FILE_NAME = "RSP_open_adj_close_daily.xlsx"
RECENT_INTRADAY_LOOKBACK_DAYS = 14
REALTIME_LOOKBACK_DAYS = 2
GAP_INTERVAL = "1h"
REALTIME_INTERVAL = "1m"
RETURN_FIELD = "复权日收益率"
POSITION_FIELD = "仓位状态"
MA_POSITION_FIELD = "30日均线位置"
MA_CROSS_FIELD = "5日/30日均线状态"
MA10_MA20_CROSS_FIELD = "10日/20日均线状态"
MA10_DISTANCE_FIELD = "距离10日均线距离"
MA30_DISTANCE_FIELD = "距离30日均线距离"
SHORT_MA_WINDOW = 5
MA10_WINDOW = 10
MA20_WINDOW = 20
MA_WINDOW = 30
XLSX_FIELDNAMES = [
    "Date",
    "Open",
    "Adj Open",
    "Close",
    "Adj Close",
    RETURN_FIELD,
    MA_CROSS_FIELD,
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

    # Rebuild recent completed daily gaps from hourly data.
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

    # While the regular session is open, replace any partial daily bar with the
    # first Open and latest Close from Yahoo's 1-minute data. Running the script
    # again refreshes this snapshot and recalculates all derived fields.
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
                }
            )

    rows_with_indicators = add_adjusted_daily_return(
        sorted(rows, key=lambda row: row["Date"])
    )
    now = datetime.now(tz=exchange_tz)
    for row in rows_with_indicators:
        trade_day = date.fromisoformat(row["Date"])
        close_time = datetime.combine(trade_day, time(16), tzinfo=exchange_tz)
        if regular_session_end is not None:
            session_end = datetime.fromtimestamp(regular_session_end, tz=exchange_tz)
            if session_end.date() == trade_day:
                close_time = session_end
        row["_is_completed"] = "1" if now >= close_time else "0"
    if include_warmup:
        return rows_with_indicators
    return [
        row
        for row in rows_with_indicators
        if date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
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


def add_adjusted_daily_return(rows: list[dict[str, str]]) -> list[dict[str, str]]:
    # rows在此处按日期升序排列，便于计算日收益率和滚动均线。
    adjusted_closes = [float(row["Adj Close"]) for row in rows]
    decimal_closes = [Decimal(row["Adj Close"]) for row in rows]

    for index, row in enumerate(rows):
        if index == 0:
            row[RETURN_FIELD] = ""
            row["_daily_return_raw"] = ""
        else:
            daily_return = decimal_closes[index] / decimal_closes[index - 1] - 1
            row["_daily_return_raw"] = str(daily_return)
            row[RETURN_FIELD] = f"{daily_return * 100:.2f}"

        current_adj_close = adjusted_closes[index]

        # 5日、10日均线距离分别从具备完整交易日数据时开始计算。
        moving_average_5 = (
            sum(adjusted_closes[index - SHORT_MA_WINDOW + 1 : index + 1]) / SHORT_MA_WINDOW
            if index >= SHORT_MA_WINDOW - 1
            else None
        )
        moving_average_10 = (
            sum(adjusted_closes[index - MA10_WINDOW + 1 : index + 1]) / MA10_WINDOW
            if index >= MA10_WINDOW - 1
            else None
        )
        moving_average_20 = (
            sum(adjusted_closes[index - MA20_WINDOW + 1 : index + 1]) / MA20_WINDOW
            if index >= MA20_WINDOW - 1
            else None
        )

        row["离开5日均线的距离"] = (
            f"{(current_adj_close / moving_average_5 - 1) * 100:.2f}"
            if moving_average_5 is not None and moving_average_5 != 0
            else ""
        )
        row[MA10_DISTANCE_FIELD] = (
            f"{(current_adj_close / moving_average_10 - 1) * 100:.2f}"
            if moving_average_10 is not None and moving_average_10 != 0
            else ""
        )
        row[MA10_MA20_CROSS_FIELD] = (
            ""
            if moving_average_10 is None or moving_average_20 is None
            else "金叉状态"
            if sum(decimal_closes[index - 9:index + 1]) * 20 > sum(decimal_closes[index - 19:index + 1]) * 10
            else "死叉"
        )

        if index < MA_WINDOW - 1:
            # 历史交易日不足30个时，无法形成完整30日均线。
            row[MA_POSITION_FIELD] = ""
            row[MA_CROSS_FIELD] = ""
            row[MA30_DISTANCE_FIELD] = ""
            continue

        moving_average_30 = sum(
            adjusted_closes[index - MA_WINDOW + 1 : index + 1]
        ) / MA_WINDOW

        row[MA30_DISTANCE_FIELD] = (
            f"{(current_adj_close / moving_average_30 - 1) * 100:.2f}"
            if moving_average_30 != 0
            else ""
        )

        row[MA_POSITION_FIELD] = (
            "上方" if current_adj_close >= moving_average_30 else "下方"
        )
        row[MA_CROSS_FIELD] = (
            "金叉状态" if sum(decimal_closes[index - 4:index + 1]) * 30 > sum(decimal_closes[index - 29:index + 1]) * 5 else "死叉"
        )

    return sorted(rows, key=lambda row: row["Date"], reverse=True)


def add_strategy_position_status(
    rsp_rows: list[dict[str, str]],
    dia_rows: list[dict[str, str]],
    voo_rows: list[dict[str, str]],
) -> list[dict[str, str]]:
    """原版6A，仓位列为当日开盘后的实际状态，收盘信号次日执行。

    2024年价格仅用于预热，2025年首个交易日空仓起算。
    """
    sources = {}
    for symbol, records in (("RSP", rsp_rows), ("DIA", dia_rows), ("VOO", voo_rows)):
        by_date = {row["Date"]: row for row in records}
        if len(by_date) != len(records):
            raise RuntimeError(f"{symbol}行情存在重复日期，无法计算6A仓位。")
        sources[symbol] = by_date
    if not rsp_rows:
        raise RuntimeError("RSP行情为空。")
    first_day = OUTPUT_START_DATE.isoformat()
    # Missing sessions affect both previous-close returns and six-day counts.
    # Never silently forward-fill a missing historical bar.
    completed_dates = {
        symbol: {day for day, row in records.items()
                 if row.get("_is_completed", "1") == "1"}
        for symbol, records in sources.items()
    }
    relevant = {day for day in set.union(*completed_dates.values()) if day >= first_day}
    for symbol in sources:
        missing = sorted(relevant - completed_dates[symbol])
        if missing:
            raise RuntimeError(f"{symbol}缺少已收盘行情 {missing[0]}，请补齐后重新运行。")
    for day in sorted(set.union(*[set(records) for records in sources.values()])):
        if day < first_day and any(day not in records for records in sources.values()):
            raise RuntimeError(f"预热行情日期不一致 {day}，请重新下载三只ETF。")
    holding = False
    until = -1
    pending = ""
    result = []
    for index, rsp in enumerate(sorted(rsp_rows, key=lambda row: row["Date"])):
        day = rsp["Date"]
        if day < first_day:
            continue
        if pending:
            holding = pending.startswith("BUY")
            until = index + 5 if pending in {"BUY_GAIN", "SELL_DROP"} else -1
            pending = ""
        rsp[POSITION_FIELD] = "持仓" if holding else "空仓"
        result.append(rsp)
        # Display a live row without generating a close-confirmed signal.
        if rsp.get("_is_completed", "1") != "1":
            continue
        dia, voo = sources["DIA"].get(day), sources["VOO"].get(day)
        if dia is None or voo is None:
            raise RuntimeError(f"{day}缺少DIA或VOO，无法判断6A信号。")
        required = [(rsp, MA_CROSS_FIELD), (dia, MA_CROSS_FIELD),
                    (voo, MA10_MA20_CROSS_FIELD)]
        if any(row.get(field) not in {"金叉状态", "死叉"} for row, field in required):
            raise RuntimeError(f"{day}均线预热不足，无法判断6A信号。")
        if not rsp.get("_daily_return_raw") or not dia.get("_daily_return_raw"):
            raise RuntimeError(f"{day}缺少前日复权收盘价，无法判断涨跌幅。")
        rsp_return = Decimal(rsp["_daily_return_raw"])
        dia_return = Decimal(dia["_daily_return_raw"])
        trend = (rsp[MA_CROSS_FIELD] == "金叉状态"
                 and (dia[MA_CROSS_FIELD] == "金叉状态"
                      or voo[MA10_MA20_CROSS_FIELD] == "金叉状态"))
        gain = dia_return > Decimal("0.015") or rsp_return > Decimal("0.02")
        loss = dia_return < Decimal("-0.02") or rsp_return < Decimal("-0.02")
        locked = index <= until
        if holding:
            if loss:
                pending = "SELL_DROP"
            elif not locked and not trend:
                pending = "SELL_MA"
        else:
            if not locked and trend:
                pending = "BUY_MA"
            elif gain:
                pending = "BUY_GAIN"
    return sorted(result, key=lambda row: row["Date"], reverse=True)


def fetch_symbol_rows(symbol: str, today: date) -> list[dict[str, str]]:
    """Reuse original daily/hourly/minute price handling for each ETF."""
    payload = fetch_yahoo_chart(symbol, FETCH_START_DATE, today)
    intraday_start = max(FETCH_START_DATE, today - timedelta(days=RECENT_INTRADAY_LOOKBACK_DAYS))
    try:
        intraday_payload = fetch_yahoo_chart(symbol, intraday_start, today, interval=GAP_INTERVAL)
    except Exception as exc:
        intraday_payload = None
        print(f"Warning: {symbol} recent hourly gap check failed: {exc}", file=sys.stderr)
    realtime_start = max(FETCH_START_DATE, today - timedelta(days=REALTIME_LOOKBACK_DAYS))
    try:
        realtime_payload = fetch_yahoo_chart(symbol, realtime_start, today, interval=REALTIME_INTERVAL)
    except Exception as exc:
        realtime_payload = None
        print(f"Warning: {symbol} 1-minute realtime update failed: {exc}", file=sys.stderr)
    return build_rows(payload, today, intraday_payload, realtime_payload, include_warmup=True)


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
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="RSP" sheetId="1" r:id="rId1"/>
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
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">
      <alignment horizontal="left"/>
    </xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1">
      <alignment horizontal="left"/>
    </xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1">
      <alignment horizontal="left"/>
    </xf>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1">
      <alignment horizontal="left"/>
    </xf>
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
                in {RETURN_FIELD, MA10_DISTANCE_FIELD, MA30_DISTANCE_FIELD}
                and value
            ):
                cells_xml.append(
                    f'<c r="{cell_ref}" s="2"><v>{float(value):.2f}</v></c>'
                )
            elif (
                row_number > 1
                and XLSX_FIELDNAMES[column_index - 1]
                in {MA_CROSS_FIELD, MA10_MA20_CROSS_FIELD, POSITION_FIELD}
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
    <col min="1" max="{len(XLSX_FIELDNAMES)}" width="16" customWidth="1"/>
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
        rsp_rows = fetch_symbol_rows(SYMBOL, today)
        dia_rows = fetch_symbol_rows("DIA", today)
        voo_rows = fetch_symbol_rows("VOO", today)
        rows = add_strategy_position_status(rsp_rows, dia_rows, voo_rows)
        write_xlsx(rows, output_file)

        print(f"Saved {len(rows)} rows to {output_file}")
        print(f"Symbol: {DISPLAY_SYMBOL} / Yahoo: {SYMBOL}")
        print(f"Output date range: {OUTPUT_START_DATE:%Y-%m-%d} to {today:%Y-%m-%d}")
        print("仓位状态按当日开盘后的实际持仓显示，收盘信号于下一交易日开盘执行。")
        print("2025年首个交易日初始空仓，2024年行情仅用于均线和收益率预热。")
        if rows:
            print(
                f"Latest row: {rows[0]['Date']}, "
                f"Open {rows[0]['Open']}, Adj Open {rows[0]['Adj Open']}, "
                f"Close {rows[0]['Close']}, "
                f"Adj Close {rows[0]['Adj Close']}, "
                f"30日均线位置 {rows[0].get(MA_POSITION_FIELD, '')}, "
                f"5日/30日均线状态 {rows[0].get(MA_CROSS_FIELD, '')}, "
                f"仓位状态 {rows[0].get(POSITION_FIELD, '')}"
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
