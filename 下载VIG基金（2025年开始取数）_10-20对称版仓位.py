#!/usr/bin/env python3
"""下载VIG价格并输出D10/20对称版仓位（仅Python标准库，Python 3.10+）。

输出 VIG_open_adj_close_daily.xlsx，日期倒序，范围从2025-01-01至运行日。
内部从2024-11-01下载VIG、DIA、VOO行情供均线预热，2025年首个交易日
从普通空仓开始。保留原7列，最右增加“仓位状态”，空仓为红色字体。
VIG和VOO使用10/20日均线，DIA使用5/30，金叉严格为短均线大于长均线。
涨跌门槛均为2%，涨幅买入要求两只都不超过4%；仅涨幅买入保护6日，
跌幅卖出等待6日，均含成交日。仓位按当日开盘后显示，收盘信号次日执行。
盘中价格仅刷新显示，不作为收盘信号。行情缺失时停止生成文件并报错。
终端运行可加 --no-pause，使下载或数据错误返回非零退出码。
"""

from __future__ import annotations

import argparse
import json
import sys
import urllib.parse
import urllib.request
import zipfile
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal
from pathlib import Path
from xml.sax.saxutils import escape
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


SYMBOL = "VIG"
FETCH_START_DATE = date(2024, 11, 1)
OUTPUT_START_DATE = date(2025, 1, 1)
OUTPUT_FILE_NAME = "VIG_open_adj_close_daily.xlsx"
RECENT_INTRADAY_LOOKBACK_DAYS = 14
REALTIME_LOOKBACK_DAYS = 2
GAP_INTERVAL = "1h"
REALTIME_INTERVAL = "1m"
POSITION_FIELD = "仓位状态"
XLSX_FIELDNAMES = [
    "Date",
    "Open",
    "Adj Open",
    "Close",
    "Adj Close",
    "复权日收益率",
    "10日/20日均线状态",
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
    except ZoneInfoNotFoundError as exc:
        raise RuntimeError("缺少交易所时区数据，请先运行 python -m pip install tzdata 后重试。") from exc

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
                "_adj_close_raw": repr(float(adj_close_price)),
            }
        )

    # Yahoo occasionally returns a timestamped daily record whose OHLC fields
    # are all null. Rebuild such recent gaps from hourly data, but only for
    # completed sessions only, so an in-progress session is never mistaken for
    # a completed daily bar.
    if intraday_payload is not None and rows:
        latest_daily_date = max(
            (date.fromisoformat(row["Date"]) for row in rows
             if not (latest_session_in_progress and row["Date"] == str(latest_market_date))),
            default=FETCH_START_DATE,
        )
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
                    "_adj_close_raw": repr(float(close * factor)),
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
                    "_adj_close_raw": repr(float(close * factor)),
                }
            )

    rows_with_indicators = add_adjusted_ma_status(
        sorted(rows, key=lambda row: row["Date"])
    )
    now = datetime.now(tz=exchange_tz)
    for row in rows_with_indicators:
        day = date.fromisoformat(row["Date"])
        close_at = datetime.combine(day, time(16), tzinfo=exchange_tz)
        if regular_session_end is not None:
            session_end = datetime.fromtimestamp(regular_session_end, tz=exchange_tz)
            if session_end.date() == day:
                close_at = session_end
        complete = now >= close_at
        if day == latest_market_date and latest_session_in_progress:
            complete = False
        row["_is_completed"] = "1" if complete else "0"
    return rows_with_indicators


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
    except ZoneInfoNotFoundError as exc:
        raise RuntimeError("缺少交易所时区数据，请先运行 python -m pip install tzdata 后重试。") from exc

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
    # 指标使用未按Excel显示精度舍入的复权价；等于均线门槛时为死叉。
    values = [Decimal(row.get("_adj_close_raw", row["Adj Close"])) for row in rows]
    for index, row in enumerate(rows):
        if index == 0:
            row["复权日收益率"] = ""
            row["_daily_return_raw"] = ""
        else:
            r = values[index] / values[index - 1] - 1
            row["_daily_return_raw"] = str(r)
            row["复权日收益率"] = f"{r * 100:.2f}"
        avgs = {}
        for window in (5, 10, 20, 30):
            ma = sum(values[index - window + 1:index + 1]) / window if index + 1 >= window else None
            avgs[window] = ma
            row[f"Adj MA{window}"] = f"{ma:.2f}" if ma is not None else ""
        row["_adj_ma20_raw"] = str(avgs[20]) if avgs[20] is not None else ""
        for window, field in (
            (5, "离开5日均线的距离"), (10, "距离10日均线距离"), (30, "距离30日均线距离")
        ):
            ma = avgs[window]
            row[field] = f"{(values[index] / ma - 1) * 100:.2f}" if ma else ""
        for fast, slow in ((10, 20), (5, 30)):
            field = f"{fast}日/{slow}日均线状态"
            row[field] = (
                "" if avgs[slow] is None else
                "金叉状态" if avgs[fast] > avgs[slow] else "死叉"
            )
    return sorted(rows, key=lambda row: row["Date"], reverse=True)

def add_strategy_position_status(
    vig_rows: list[dict[str, str]],
    dia_rows: list[dict[str, str]],
    voo_rows: list[dict[str, str]],
) -> list[dict[str, str]]:
    """D10/20 对称版；本行显示本日开盘后的仓位，收盘信号次日执行。

    2024 年只用于预热，2025 年首个交易日从普通空仓开始。
    行情不完整时停止导出，避免用错误的“持仓／空仓”替代未知状态。
    """
    sources = {}
    for symbol, records in (("VIG", vig_rows), ("DIA", dia_rows), ("VOO", voo_rows)):
        ordered = sorted(records, key=lambda row: row["Date"])
        if not ordered:
            raise RuntimeError(f"{symbol}行情为空，不能计算仓位。")
        if len({r["Date"] for r in ordered}) != len(ordered):
            raise RuntimeError(f"{symbol}行情有重复日期，不能计算仓位。")
        saw_live = False
        for row in ordered:
            if row.get("_is_completed", "1") != "1":
                saw_live = True
            elif saw_live:
                raise RuntimeError(f"{symbol}存在夹在历史中的未收盘记录，请重新下载。")
        sources[symbol] = {row["Date"]: row for row in ordered}

    completed = {
        symbol: {day for day, row in records.items()
                 if row.get("_is_completed", "1") == "1"}
        for symbol, records in sources.items()
    }
    required_days = set.union(*completed.values())
    for symbol, days in completed.items():
        missing = sorted(required_days - days)
        if missing:
            raise RuntimeError(f"{symbol}缺少已收盘行情 {missing[0]}，请重新下载三只ETF后再计算。")

    holding = False
    pending = ""
    protection_end = -1
    waiting_end = -1
    waiting_after_drop = False
    result = []
    all_vig = sorted(vig_rows, key=lambda row: row["Date"])
    for index, vig in enumerate(all_vig):
        day = vig["Date"]
        if day < OUTPUT_START_DATE.isoformat():
            continue
        if pending:
            holding = pending.startswith("BUY")
            if holding:
                protection_end = index + 5 if pending == "BUY_GAIN" else -1
                waiting_after_drop = False
                waiting_end = -1
            else:
                protection_end = -1
                waiting_after_drop = pending == "SELL_DROP"
                waiting_end = index + 5 if waiting_after_drop else -1
            pending = ""

        vig[POSITION_FIELD] = "持仓" if holding else "空仓"
        vig["_next_open_action"] = ""
        result.append(vig)
        # 盘中行仅显示由上一已收盘日决定的仓位，临时价格不生成新信号。
        if vig.get("_is_completed", "1") != "1":
            continue

        dia, voo = sources["DIA"][day], sources["VOO"][day]
        for symbol, row, field in (
            ("VIG", vig, "10日/20日均线状态"),
            ("DIA", dia, "5日/30日均线状态"),
            ("VOO", voo, "10日/20日均线状态"),
        ):
            if row.get(field) not in {"金叉状态", "死叉"}:
                raise RuntimeError(f"{day} {symbol}均线预热不足，请检查取数起点。")
        if not vig.get("_daily_return_raw") or not dia.get("_daily_return_raw"):
            raise RuntimeError(f"{day}缺少前一交易日复权价，不能判断涨跌幅。")
        if index < 1 or not vig.get("_adj_ma20_raw") or not all_vig[index - 1].get("_adj_ma20_raw"):
            raise RuntimeError(f"{day}缺少20日均线方向，不能计算仓位。")

        vr = Decimal(vig["_daily_return_raw"])
        dr = Decimal(dia["_daily_return_raw"])
        gain = (dr > Decimal("0.02") or vr > Decimal("0.02")) and max(dr, vr) <= Decimal("0.04")
        drop = dr < Decimal("-0.02") or vr < Decimal("-0.02")
        falling = Decimal(vig["_adj_ma20_raw"]) < Decimal(all_vig[index - 1]["_adj_ma20_raw"])
        v, d, o = (
            vig["10日/20日均线状态"] == "金叉状态",
            dia["5日/30日均线状态"] == "金叉状态",
            voo["10日/20日均线状态"] == "金叉状态",
        )
        if holding:
            protected = index <= protection_end
            if drop and (protected or falling):
                pending = "SELL_DROP"
            elif not protected and (not v or not (d or o)):
                pending = "SELL_MA"
        else:
            waiting = waiting_after_drop and index <= waiting_end
            ma_buy = v and ((d or o) if waiting_after_drop else (d and o))
            if not waiting and ma_buy:
                pending = "BUY_MA"
            elif gain:
                pending = "BUY_GAIN"
        vig["_next_open_action"] = pending

    if not result:
        raise RuntimeError("2025年起没有可输出的VIG行情。")
    return sorted(result, key=lambda row: row["Date"], reverse=True)


def fetch_symbol_rows(symbol: str, today: date) -> list[dict[str, str]]:
    """三只ETF保留预热数据；小时数据补缺，仅VIG使用分钟数据刷新盘中行。"""
    payload = fetch_yahoo_chart(symbol, FETCH_START_DATE, today)
    recent_start = max(FETCH_START_DATE, today - timedelta(days=RECENT_INTRADAY_LOOKBACK_DAYS))
    try:
        intraday = fetch_yahoo_chart(symbol, recent_start, today, interval=GAP_INTERVAL)
    except Exception as exc:
        intraday = None
        print(f"Warning: {symbol} recent hourly gap check failed: {exc}", file=sys.stderr)
    realtime = None
    if symbol == SYMBOL:
        try:
            minute_start = max(FETCH_START_DATE, today - timedelta(days=REALTIME_LOOKBACK_DAYS))
            realtime = fetch_yahoo_chart(symbol, minute_start, today, interval=REALTIME_INTERVAL)
        except Exception as exc:
            print(f"Warning: {symbol} 1-minute realtime update failed: {exc}", file=sys.stderr)
    return build_rows(payload, today, intraday, realtime)



def moving_average(values: list[float], end_index: int, window: int) -> float | None:
    start_index = end_index - window + 1
    if start_index < 0:
        return None

    window_values = values[start_index : end_index + 1]
    return sum(window_values) / window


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
    <sheet name="VIG" sheetId="1" r:id="rId1"/>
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
                and XLSX_FIELDNAMES[column_index - 1]
                in {"复权日收益率", "距离10日均线距离", "距离30日均线距离"}
                and value
            ):
                cells_xml.append(f'<c r="{cell_ref}" s="2"><v>{float(value):.2f}</v></c>')
            elif (
                row_number > 1
                and (
                    (XLSX_FIELDNAMES[column_index - 1] in {"10日/20日均线状态", "5日/30日均线状态"} and value == "死叉")
                    or (XLSX_FIELDNAMES[column_index - 1] == POSITION_FIELD and value == "空仓")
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
        vig_rows = fetch_symbol_rows(SYMBOL, today)
        dia_rows = fetch_symbol_rows("DIA", today)
        voo_rows = fetch_symbol_rows("VOO", today)
        rows = add_strategy_position_status(vig_rows, dia_rows, voo_rows)
        write_xlsx(rows, output_file)

        print(f"Saved {len(rows)} rows to {output_file}")
        print(f"Output date range: {OUTPUT_START_DATE:%Y-%m-%d} to {today:%Y-%m-%d}")
        print("D10/20对称版：VIG与VOO用10/20，DIA用5/30，涨跌门槛均为2%。")
        print("仓位状态表示当日开盘后的仓位，收盘确认的信号下一交易日开盘执行。")
        if rows:
            print(
                f"Latest row: {rows[0]['Date']}, "
                f"Open {rows[0]['Open']}, Adj Open {rows[0]['Adj Open']}, "
                f"Close {rows[0]['Close']}, "
                f"Adj Close {rows[0]['Adj Close']}, "
                f"仓位状态 {rows[0][POSITION_FIELD]}"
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
