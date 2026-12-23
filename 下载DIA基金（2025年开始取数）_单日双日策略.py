#!/usr/bin/env python3
"""下载DIA日线，独立回放单日方案A与双日同向X，输出Excel。

单日使用DIA 5/30日均线及单日(1.5%,4%]涨幅买入，无跌幅止损。
双日使用VOO 10/30日均线及DIA连续两日同向涨跌的算术和。
涨幅买入成交日起保护6个交易日，仅暂停均线卖出。
双日连续两日下跌且合计<-1.5%时优先卖出，保护期内也有效。
2025年首个交易日开盘前空仓，以上一交易日收盘信号决定首日操作。
全历史每次重放，不在跨年时重置。输出为模拟仓位，不读取券商实际持仓。
所有信号仅由完整收盘数据确认，次一美股交易日开盘执行。
复权价格使用数据源原始精度，比较时不额外四舍五入。
双日策略净值初值1，单边成交费率0.00005，买入时预留手续费，
现金收益为零，不计税费、点差、滑点，未对期末持仓强制平仓。
单日文本未规定费率，因此不计算单日净收益。
依赖Python 3.10+标准库，Windows缺少时区库时安装tzdata。
运行 python 本文件.py --no-pause 。联网需允许query1.finance.yahoo.com。
Excel按日期倒序，价格和收益率保持参考脚本格式，买卖指令为红字。
缺失复权行情会报错，同日基准缺失则标记待核对，不据此生成交易结论。
"""

from __future__ import annotations

from fractions import Fraction

import argparse
import json
import math
import os
import socket
import tempfile
import time as time_module
from concurrent.futures import ThreadPoolExecutor
import sys
import urllib.parse
import urllib.error
import urllib.request
import zipfile
from datetime import date, datetime, time, timedelta, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from xml.sax.saxutils import escape
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


SYMBOL = 'DIA'
VOO_SYMBOL = 'VOO'
FETCH_START_DATE = date(2024, 10, 1)
OUTPUT_START_DATE = date(2025, 1, 1)
OUTPUT_FILE_NAME = 'DIA_单日与双日策略.xlsx'
REQUEST_ATTEMPTS = 3
REQUEST_TIMEOUT = 30
POSITION_FIELD = '单日策略仓位'
SIGNAL_FIELD = '单日策略次日操作'
XLSX_FIELDNAMES = [
    'Date', 'Open', 'Adj Open', 'Close', 'Adj Close', '复权日收益率',
    '单日策略仓位', '单日策略次日操作',
    '双日策略仓位', '双日策略次日操作', '双日策略净值',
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
    for attempt in range(REQUEST_ATTEMPTS):
        try:
            with urllib.request.urlopen(request, timeout=REQUEST_TIMEOUT) as response:
                return json.loads(response.read().decode("utf-8"))
        except urllib.error.HTTPError as exc:
            if exc.code not in {429, 500, 502, 503, 504} or attempt == REQUEST_ATTEMPTS - 1:
                raise
            retry_after = exc.headers.get("Retry-After", "") if exc.headers else ""
            try:
                delay = float(retry_after)
            except ValueError:
                try:
                    retry_time = parsedate_to_datetime(retry_after)
                    if retry_time.tzinfo is None:
                        retry_time = retry_time.replace(tzinfo=timezone.utc)
                    delay = (retry_time - datetime.now(timezone.utc)).total_seconds()
                except (ValueError, TypeError, OverflowError):
                    delay = 2 ** attempt
            # A long server-directed wait is reported to the caller for a later run.
            if not math.isfinite(delay) or delay > 60:
                raise
            delay = max(delay, 2 ** attempt)
        except urllib.error.URLError as exc:
            reason = str(exc.reason)
            if "Tunnel connection failed: 403" in reason:
                raise urllib.error.URLError(
                    f"{symbol} 的 Yahoo 请求被代理拒绝（403），请检查代理对 "
                    "query1.finance.yahoo.com 的访问设置。"
                ) from exc
            if attempt == REQUEST_ATTEMPTS - 1:
                raise
            delay = 2 ** attempt
        except (TimeoutError, socket.timeout):
            if attempt == REQUEST_ATTEMPTS - 1:
                raise
            delay = 2 ** attempt
        print(f"Warning: {symbol} {interval} 暂时获取失败，{delay:g}秒后重试。", file=sys.stderr)
        time_module.sleep(delay)
    raise RuntimeError(f"{symbol} download did not complete")


def build_rows(
    payload: dict,
    end_date: date,
    *,
    now: datetime | None = None,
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
        raise RuntimeError('缺少时区数据，请运行 python -m pip install tzdata') from exc

    latest_market_time = meta.get("regularMarketTime")
    latest_market_date = (
        datetime.fromtimestamp(latest_market_time, tz=exchange_tz).date()
        if latest_market_time
        else None
    )
    regular_period = (meta.get("currentTradingPeriod") or {}).get("regular") or {}
    regular_session_start = regular_period.get("start")
    regular_session_end = regular_period.get("end")
    # regularMarketTime is the last trade timestamp, which may be 15:59:59
    # after the exchange has already closed. Use the current clock to decide
    # whether a session has ended; use the quote timestamp only for its date.
    current_time = now or datetime.now(timezone.utc)
    if current_time.tzinfo is None:
        raise ValueError("now must include a timezone")
    exchange_now = current_time.astimezone(exchange_tz)

    def session_completed(trade_date: date) -> bool:
        if trade_date < exchange_now.date():
            return True
        if trade_date > exchange_now.date():
            return False
        if regular_session_end is not None:
            close_time = datetime.fromtimestamp(regular_session_end, tz=exchange_tz)
            if close_time.date() == trade_date:
                return exchange_now >= close_time
        # Missing or rolled-over session metadata: use the regular US close.
        # The metadata above handles early closes when supplied by Yahoo.
        return exchange_now.time() >= time(16, 0)

    latest_session_completed = bool(
        latest_market_date and session_completed(latest_market_date)
    )
    latest_session_in_progress = bool(
        latest_market_date == exchange_now.date()
        and not latest_session_completed
        and (
            exchange_now.timestamp() >= regular_session_start
            if regular_session_start is not None
            and datetime.fromtimestamp(regular_session_start, tz=exchange_tz).date()
                == latest_market_date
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
    for index, timestamp in enumerate(timestamps):
        trade_date = datetime.fromtimestamp(timestamp, tz=exchange_tz).date()
        open_price = opens[index] if index < len(opens) else None
        adjusted_close = adjclose[index] if index < len(adjclose) else None
        close = closes[index] if index < len(closes) else None
        adj_close_price = adjusted_close
        if not session_completed(trade_date) and not (
            latest_session_in_progress and trade_date == latest_market_date
        ):
            continue
        if open_price is None or close is None or adj_close_price is None:
            raise ValueError(f'{trade_date} 缺少开盘价、收盘价或复权收盘价，请重试行情下载')
        if not all(math.isfinite(float(value)) and float(value) > 0
                   for value in (open_price, close, adj_close_price)):
            raise ValueError(f'{trade_date} 行情包含无效价格')

        adj_open_price = open_price * adj_close_price / close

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
                "_adj_open_raw": repr(float(adj_open_price)),
                "_is_completed": "1" if session_completed(trade_date) else "0",
            }
        )

    rows_with_indicators = add_adjusted_ma_status(
        sorted(rows, key=lambda row: row["Date"])
    )
    return rows_with_indicators



def add_adjusted_ma_status(rows):
    """Display returns only. Strategy decisions use exact unrounded prices."""
    rows = sorted(rows, key=lambda r: r['Date'])
    for i, row in enumerate(rows):
        row['复权日收益率'] = (
            f"{float(price(row) / price(rows[i-1]) - 1) * 100:.2f}" if i else ''
        )
    return list(reversed(rows))


def price(row):
    value = Fraction(str(row.get('_adj_close_raw', row['Adj Close'])))
    if value <= 0:
        raise ValueError('复权价格必须大于零')
    return value


def strategy_signals(dia_rows, voo_rows, double=False, diagnostics=None):
    """Replay completed closes, execute at the next observed session open.

    The last pre-2025 close seeds the first 2025 open. Earlier history only
    warms indicators. A gap invalidates later states until data are repaired.
    Fractions compare source prices without rounding intermediate returns.
    """
    diagnostics = diagnostics if diagnostics is not None else []
    dia = sorted(dia_rows, key=lambda r: r['Date'])
    voo = sorted(voo_rows, key=lambda r: r['Date']) if double else dia
    for symbol, rows in (('DIA', dia), ('VOO', voo)):
        dates = [r['Date'] for r in rows]
        if len(dates) != len(set(dates)):
            raise ValueError(f'{symbol}存在重复交易日')
    by_day = {r['Date']: (i, r) for i, r in enumerate(voo)}
    start = next((i for i, r in enumerate(dia) if r['Date'] >= '2025-01-01'), None)
    if start is None or start < 30:
        raise ValueError('缺少2025年数据或2024年的至少30个交易日预热数据')
    prefix = '双日' if double else '单日'
    action_field = prefix + '策略次日操作'
    position_field = prefix + '策略仓位'
    pending = None
    holding = False
    buy_index = None
    mode = None
    cash, units = 1.0, 0.0
    fee = 0.00005  # Double strategy, each side charged on transaction value.
    uncertain = None
    dia_dates = {r['Date'] for r in dia}
    missing_dia = sorted(r['Date'] for r in voo
                         if r['Date'] >= dia[start-1]['Date'] and r['Date'] not in dia_dates)
    bad_from = missing_dia[0] if missing_dia else None

    def invalidate(row, message):
        nonlocal uncertain
        if uncertain is None:
            uncertain = row['Date']
            diagnostics.append({'Date': uncertain, '提示': prefix + '策略：' + message})
        row[position_field] = row[action_field] = '待核对'
        if double:
            row['双日策略净值'] = ''

    for i in range(start - 1, len(dia)):
        row = dia[i]
        day = row['Date']
        if uncertain or (bad_from and day >= bad_from):
            invalidate(row, '缺少DIA交易日，补齐后重新运行')
            continue
        if pending and i >= start:
            verb, reason = pending
            if double:
                opening = float(row.get('_adj_open_raw', row['Adj Open']))
                if not math.isfinite(opening) or opening <= 0:
                    raise ValueError('缺少有效复权开盘价')
                if verb == '买入':
                    # cash = shares * price * (1 + fee)
                    units, cash = cash / (opening * (1 + fee)), 0.0
                else:
                    cash, units = units * opening * (1 - fee), 0.0
            holding = verb == '买入'
            mode = reason if holding else None
            buy_index = i if holding else None
            row[prefix + '策略开盘成交'] = verb + '（' + reason + '）'
        pending = None
        row[position_field] = '持仓' if holding else '空仓'
        row[action_field] = '继续持仓' if holding else '继续空仓'
        if double:
            row['双日策略净值'] = repr(cash + units * float(price(row)))
        if row.get('_is_completed', '1') != '1':
            if i != len(dia) - 1:
                invalidate(row, '历史数据存在未收盘记录')
            else:
                row[action_field] = '待收盘确认（不生成信号）'
            continue
        match = by_day.get(day)
        if match is None:
            invalidate(row, '缺少同一交易日VOO收盘数据')
            continue
        j, benchmark = match
        if benchmark.get('_is_completed', '1') != '1':
            if i == len(dia)-1:
                row[action_field] = '待VOO收盘确认（不生成信号）'
            else:
                invalidate(row, '缺少VOO完整收盘数据')
            continue
        if j < 29 or i < 2:
            invalidate(row, '预热数据不足')
            continue
        if double and [r['Date'] for r in dia[i-29:i+1]] != [r['Date'] for r in voo[j-29:j+1]]:
            invalidate(row, 'DIA与VOO最近30个交易日不一致')
            continue
        if any(r.get('_is_completed', '1') != '1' for r in voo[j-29:j+1]):
            invalidate(row, '均线窗口包含未完成收盘数据')
            continue
        window = 10 if double else 5
        closes = [price(r) for r in voo[j-29:j+1]]
        golden = sum(closes[-window:]) * 30 > sum(closes) * window
        today_return = price(row) / price(dia[i-1]) - 1
        previous_return = price(dia[i-1]) / price(dia[i-2]) - 1
        gain = today_return + previous_return if double else today_return
        gain_buy = (Fraction(15, 1000) < gain <= Fraction(4, 100)
                    and (not double or (today_return > 0 and previous_return > 0)))
        drop_sell = (double and today_return < 0 and previous_return < 0
                     and gain < -Fraction(15, 1000))
        action = None
        if holding:
            protected = mode == '涨幅买入' and buy_index is not None and i - buy_index < 6
            if drop_sell:
                action = ('卖出', '跌幅卖出')
            elif not protected and not golden:
                action = ('卖出', '均线卖出')
        elif golden:
            action = ('买入', '均线买入')
        elif gain_buy:
            action = ('买入', '涨幅买入')
        if action:
            pending = action
            row[action_field] = f'次日待{action[0]}（{action[1]}）'
    return dia


def add_strategy_position_status(dia_rows, voo_rows, diagnostics=None):
    diagnostics = diagnostics if diagnostics is not None else []
    rows = strategy_signals(dia_rows, voo_rows, False, diagnostics)
    rows = strategy_signals(rows, voo_rows, True, diagnostics)
    return sorted(rows, key=lambda r: r['Date'], reverse=True)



def write_xlsx(
    rows: list[dict[str, str]], output_file: Path,
    diagnostics: list[dict[str, str]] | None = None,
) -> None:
    sheet_rows = [XLSX_FIELDNAMES] + [
        [row.get(fieldname, "") for fieldname in XLSX_FIELDNAMES] for row in rows
    ]

    output_file = Path(output_file)
    has_notes = bool(diagnostics)
    with tempfile.NamedTemporaryFile(
        prefix=f".{output_file.stem}_", suffix=".xlsx",
        dir=output_file.parent, delete=False,
    ) as temporary:
        temporary_file = Path(temporary.name)
    try:
        with zipfile.ZipFile(temporary_file, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            archive.writestr("[Content_Types].xml", build_content_types_xml(has_notes))
            archive.writestr("_rels/.rels", build_root_rels_xml())
            archive.writestr("xl/workbook.xml", build_workbook_xml(has_notes))
            archive.writestr("xl/_rels/workbook.xml.rels", build_workbook_rels_xml(has_notes))
            archive.writestr("xl/styles.xml", build_styles_xml())
            archive.writestr("xl/worksheets/sheet1.xml", build_sheet_xml(sheet_rows))
            if has_notes:
                notes = [["Date", "数据提示"]] + [
                    [item["Date"], item["提示"]] for item in diagnostics
                ]
                archive.writestr("xl/worksheets/sheet2.xml", build_notes_xml(notes))
        os.replace(temporary_file, output_file)
    finally:
        temporary_file.unlink(missing_ok=True)


def build_content_types_xml(has_notes: bool = False) -> str:
    xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""
    if has_notes:
        xml = xml.replace("</Types>", '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    return xml


def build_root_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""


def build_workbook_xml(has_notes: bool = False) -> str:
    xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="DIA" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""
    if has_notes:
        xml = xml.replace("</sheets>", '<sheet name="数据提示" sheetId="2" r:id="rId3"/></sheets>')
    return xml


def build_workbook_rels_xml(has_notes: bool = False) -> str:
    xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
    if has_notes:
        xml = xml.replace("</Relationships>", '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>')
    return xml


def build_styles_xml() -> str:
    # Match the supplied VIG workbook without requiring a template at runtime.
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
            if row_number == 1:
                cells_xml.append(f'<c r="{cell_ref}" t="inlineStr"><is><t>{escape(value)}</t></is></c>')
            elif column_index == 1 and value:
                trade_date = datetime.strptime(value, "%Y-%m-%d").date()
                excel_serial = (trade_date - date(1899, 12, 30)).days
                cells_xml.append(f'<c r="{cell_ref}" s="1"><v>{excel_serial}</v></c>')
            elif XLSX_FIELDNAMES[column_index - 1] == '双日策略净值' and value:
                cells_xml.append(f'<c r="{cell_ref}" t="n"><v>{float(value):.10f}</v></c>')
            elif (
                row_number > 1
                and XLSX_FIELDNAMES[column_index - 1]
                in {"Open", "Adj Open", "Close", "Adj Close", "复权日收益率",
                    "距离10日均线距离", "距离30日均线距离"}
                and value
            ):
                cells_xml.append(f'<c r="{cell_ref}" s="2"><v>{float(value):.2f}</v></c>')
            elif (
                row_number > 1
                and (
                    (
                        XLSX_FIELDNAMES[column_index - 1]
                        in {"10日/20日均线状态", "5日/30日均线状态"}
                        and value == "死叉"
                    )
                    or (
                        XLSX_FIELDNAMES[column_index - 1] == POSITION_FIELD
                        and value in {"空仓", "待核对"}
                    )
                    or (
                        XLSX_FIELDNAMES[column_index - 1] in {'单日策略次日操作', '双日策略次日操作'}
                        and (value == "待核对" or "次日待买入" in value or "次日待卖出" in value)
                    )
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

    signal_column = XLSX_FIELDNAMES.index(SIGNAL_FIELD) + 1
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="{signal_column - 1}" width="16" customWidth="1"/>
    <col min="{signal_column}" max="{signal_column}" width="48" customWidth="1"/>
    <col min="9" max="9" width="16" customWidth="1"/>
    <col min="10" max="10" width="48" customWidth="1"/>
    <col min="11" max="11" width="20" customWidth="1"/>
  </cols>
  <sheetData>
    {"".join(rows_xml)}
  </sheetData>
</worksheet>"""


def build_notes_xml(rows: list[list[str]]) -> str:
    items = []
    for i, values in enumerate(rows, 1):
        cells = "".join(
            f'<c r="{column_letter(j)}{i}" s="0" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
            for j, value in enumerate(values, 1)
        )
        items.append(f'<row r="{i}">{cells}</row>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<cols><col min="1" max="1" width="16" customWidth="1"/>'
            '<col min="2" max="2" width="100" customWidth="1"/></cols>'
            '<sheetData>' + "".join(items) + '</sheetData></worksheet>')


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


def fetch_benchmark_rows(
    symbol: str, end_date: date, *, now: datetime | None = None,
) -> list[dict[str, str]]:
    """Require original daily adjusted prices. No intraday trade signals."""
    payload = fetch_yahoo_chart(symbol, FETCH_START_DATE, end_date)
    return build_rows(payload, end_date, now=now)


def main() -> None:
    args = parse_args()
    output_file = Path(__file__).resolve().with_name(OUTPUT_FILE_NAME)
    # Use one shared clock for both ETFs at the US exchange.
    now = datetime.now(timezone.utc)
    try:
        market_tz = ZoneInfo("America/New_York")
    except ZoneInfoNotFoundError as exc:
        raise RuntimeError('缺少时区数据，请运行 python -m pip install tzdata') from exc
    today = now.astimezone(market_tz).date()

    try:
        symbols = (SYMBOL, VOO_SYMBOL)
        with ThreadPoolExecutor(max_workers=2) as executor:
            futures = {
                symbol: executor.submit(fetch_benchmark_rows, symbol, today, now=now)
                for symbol in symbols
            }
            dia_rows, voo_rows = (
                futures[symbol].result() for symbol in symbols
            )
        if not dia_rows:
            raise RuntimeError("未获取到DIA有效行情，无法生成策略表。")
        diagnostics: list[dict[str, str]] = []
        dia_rows = add_strategy_position_status(dia_rows, voo_rows, diagnostics)
        rows = [
            row for row in dia_rows
            if date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
        ]
        if not rows:
            raise RuntimeError("未获取到2025年起的有效DIA行情，请检查数据源。")
        write_xlsx(rows, output_file, diagnostics)
        if diagnostics:
            print(f"Warning: {len(diagnostics)} data issues; see 数据提示 sheet. 仓位状态中的待核对不可作为确定的交易结论。", file=sys.stderr)

        print("单日、双日策略独立计算；次日指下一美股交易日开盘，买卖指令标红。")
        print("未收盘数据不触发信号；双日净值已扣除单边0.005%手续费。")
        print(f"Saved {len(rows)} rows to {output_file}")
        print(f"Output date range: {OUTPUT_START_DATE:%Y-%m-%d} to {today:%Y-%m-%d}")
        if rows:
            print(
                f"Latest row: {rows[0]['Date']}, "
                f"Open {rows[0]['Open']}, Adj Open {rows[0]['Adj Open']}, "
                f"Close {rows[0]['Close']}, "
                f"Adj Close {rows[0]['Adj Close']}, "
                f"仓位状态 {rows[0].get(POSITION_FIELD, '')}, "
                f"{SIGNAL_FIELD} {rows[0].get(SIGNAL_FIELD, '')}"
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
    try:
        main()
    finally:
        if sys.stdin.isatty() and '--no-pause' not in sys.argv:
            input('按回车键退出……')
