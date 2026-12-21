#!/usr/bin/env python3
"""Fetch VTV prices and calculate the Optimized Strategy 7A position state.

Output:
    VTV_open_adj_close_daily.xlsx

The output contains Date, Open, Adj Open, Close, Adj Close, 复权日收益率,
and "VTV策略7A次日操作". The original G-column position is internal only.
The final column follows RSP: 继续持仓 / 继续空仓 or a next-session buy/sell
with its trigger reason; buy/sell instructions are red. The moving-average status
remains internal to the strategy and is not exported. DIA and VOO daily data are fetched internally
because Strategy 7A uses all three ETFs to determine VTV's position.

Strategy history starts in 2020 so the 2025-onward output has a continuous
simulated position state. Prices from 2019-10-01 warm up the indicators only.
The visible XLSX data still starts on 2025-01-01.

Revision: threshold comparisons use 12 decimal places of fractional returns.
Missing confirmation data marks subsequent positions as 待核对 and is listed
in a 数据提示 worksheet. The XLSX uses Calibri 11 pt, left/center alignment,
plain headers, and a wider final action column.

Close detection uses the current exchange-local clock, not the last trade
timestamp. DIA and VOO also recover recent missing daily records from hourly
bars. Genuinely missing confirmation data still produces 待核对.

Historical signals execute at the next trading day's open. During the regular
session, VTV, DIA and VOO latest prices are treated as hypothetical closes to
calculate next-session actions. Intraday actions may change with prices and are labelled 盘中预估.
Completed close signals show next-session buy/sell actions. Price cells are numeric.
Downloads retry temporary failures and run concurrently across the three ETFs.
The workbook is replaced only after a complete temporary XLSX is written.
"""

from __future__ import annotations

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


SYMBOL = "VTV"
DIA_SYMBOL = "DIA"
VOO_SYMBOL = "VOO"
# Fetch a long history to reconstruct the Strategy 7A position continuously
# before the visible output window begins in 2025.
FETCH_START_DATE = date(2019, 10, 1)  # Preload at least 30 sessions.
STRATEGY_START_DATE = date(2020, 1, 1)
OUTPUT_START_DATE = date(2025, 1, 1)
OUTPUT_FILE_NAME = "VTV_open_adj_close_daily.xlsx"
RECENT_INTRADAY_LOOKBACK_DAYS = 14
REALTIME_LOOKBACK_DAYS = 2
GAP_INTERVAL = "1h"
REALTIME_INTERVAL = "1m"
REQUEST_ATTEMPTS = 3
REQUEST_TIMEOUT = 30
POSITION_FIELD = "仓位状态"
SIGNAL_FIELD = "VTV策略7A次日操作"
XLSX_FIELDNAMES = [
    "Date",
    "Open",
    "Adj Open",
    "Close",
    "Adj Close",
    "复权日收益率",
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
    intraday_payload: dict | None = None,
    realtime_payload: dict | None = None,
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
    adjustment_factors: dict[date, float] = {}
    for index, timestamp in enumerate(timestamps):
        trade_date = datetime.fromtimestamp(timestamp, tz=exchange_tz).date()
        open_price = opens[index] if index < len(opens) else None
        adjusted_close = adjclose[index] if index < len(adjclose) else None
        close = closes[index] if index < len(closes) else None
        adj_close_price = adjusted_close if adjusted_close is not None else close
        if not session_completed(trade_date) and not (
            latest_session_in_progress and trade_date == latest_market_date
        ):
            continue
        if open_price is None or close is None or adj_close_price is None:
            continue
        if not all(math.isfinite(float(value)) and float(value) > 0
                   for value in (open_price, close, adj_close_price)):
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
                "_is_completed": "1" if session_completed(trade_date) else "0",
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
            if (trade_date in known_dates or trade_date > end_date
                    or not session_completed(trade_date)):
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
    # and latest Close from Yahoo's 1-minute data. Keep the current daily
    # snapshot if minute data is unavailable. Recalculate next-session actions
    # using the latest available prices as hypothetical closing prices.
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

    rows_with_indicators = add_adjusted_ma_status(
        sorted(rows, key=lambda row: row["Date"])
    )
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
            or not math.isfinite(float(open_price))
            or not math.isfinite(float(close))
            or float(open_price) <= 0
            or float(close) <= 0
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
        float(row.get("_adj_close_raw", row["Adj Close"])) for row in rows
    ]

    for index, row in enumerate(rows):
        if index == 0:
            row["复权日收益率"] = ""
        else:
            daily_return = adjusted_closes[index] / adjusted_closes[index - 1] - 1
            row["复权日收益率"] = f"{daily_return * 100:.2f}"
            row["_daily_return"] = repr(float(daily_return))
        if index == 0:
            row["_daily_return"] = ""

        ma5 = moving_average(adjusted_closes, index, 5)
        ma10 = moving_average(adjusted_closes, index, 10)
        ma20 = moving_average(adjusted_closes, index, 20)
        ma30 = moving_average(adjusted_closes, index, 30)
        row["Adj MA5"] = f"{ma5:.2f}" if ma5 is not None else ""
        row["Adj MA10"] = f"{ma10:.2f}" if ma10 is not None else ""
        row["Adj MA30"] = f"{ma30:.2f}" if ma30 is not None else ""
        row["_adj_ma20_raw"] = repr(float(ma20)) if ma20 is not None else ""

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
        elif round(ma10 - ma20, 10) > 0:
            row["10日/20日均线状态"] = "\u91d1\u53c9\u72b6\u6001"
        else:
            row["10日/20日均线状态"] = "\u6b7b\u53c9"

        if ma5 is None or ma30 is None:
            row["5日/30日均线状态"] = ""
        elif round(ma5 - ma30, 10) > 0:
            row["5日/30日均线状态"] = "金叉状态"
        else:
            row["5日/30日均线状态"] = "死叉"

    return sorted(rows, key=lambda row: row["Date"], reverse=True)


def _daily_return(row: dict[str, str]) -> float | None:
    value = row.get("_daily_return", "")
    if value in (None, ""):
        return None
    number = float(value)
    return round(number, 12) if math.isfinite(number) else None


def _is_golden(row: dict[str, str], field: str) -> bool:
    return row.get(field) == "金叉状态"


def add_strategy_position_status(
    vtv_rows: list[dict[str, str]],
    dia_rows: list[dict[str, str]],
    voo_rows: list[dict[str, str]],
    diagnostics: list[dict[str, str]] | None = None,
) -> list[dict[str, str]]:
    """Add the Strategy 7A actual position state to each VTV trading date.

    Historical signals use completed closes and execute at the next open.
    The latest live row treats VTV, DIA and VOO prices as hypothetical closes
    to generate a next-session action without changing today's actual position.
    """
    for symbol, rows in (("VTV", vtv_rows), ("DIA", dia_rows), ("VOO", voo_rows)):
        days = [row["Date"] for row in rows]
        if len(days) != len(set(days)):
            raise ValueError(f"{symbol} 行情存在重复交易日，请重新下载。")
    vtv_ascending = sorted(vtv_rows, key=lambda row: row["Date"])
    dia_by_date = {row["Date"]: row for row in dia_rows}
    voo_by_date = {row["Date"]: row for row in voo_rows}
    vtv_by_date = {row["Date"]: row for row in vtv_ascending}
    diagnostics = diagnostics if diagnostics is not None else []
    uncertain_from: str | None = None

    def warn(day: str, message: str) -> None:
        nonlocal uncertain_from
        uncertain_from = min(uncertain_from, day) if uncertain_from else day
        diagnostics.append({"Date": day, "提示": message})
        print(f"Warning: {day} {message}", file=sys.stderr)

    # A missing VTV session also invalidates subsequent session counts.
    benchmark_dates = {
        row["Date"] for row in dia_rows + voo_rows
        if row["Date"] >= STRATEGY_START_DATE.isoformat()
    }
    for day in sorted(benchmark_dates - set(vtv_by_date)):
        warn(day, "缺少VTV交易日数据，后续仓位标记为待核对，请补齐数据后重新运行。")

    holding = False
    holding_mode: str | None = None  # "gain" buys have a six-session protection.
    protection_end_index: int | None = None
    waiting_after_drop = False
    waiting_end_index: int | None = None
    pending_action: tuple[str, str] | None = None  # (BUY/SELL, gain/ma/drop)

    def queue_action(action: str, mode: str) -> None:
        nonlocal pending_action
        if vtv[POSITION_FIELD] == "待核对":
            return
        reason = {"ma": "均线", "gain": "涨幅", "drop": "跌幅"}[mode]
        verb = "买入" if action == "BUY" else "卖出"
        if signal_confirmed:
            pending_action = (action, mode)
            vtv[SIGNAL_FIELD] = f"次日待{verb}（{reason}{verb}）"
        else:
            vtv[SIGNAL_FIELD] = f"盘中预估：若收盘条件维持，次日待{verb}（{reason}{verb}）"

    for index, vtv in enumerate(vtv_ascending):
        if vtv["Date"] < STRATEGY_START_DATE.isoformat():
            vtv[POSITION_FIELD] = "预热"
            vtv[SIGNAL_FIELD] = "预热"
            continue
        # Execute the previous completed day's close signal at today's open.
        if pending_action is not None:
            action, mode = pending_action
            if action == "BUY":
                holding = True
                holding_mode = mode
                protection_end_index = index + 5 if mode == "gain" else None
                waiting_after_drop = False
                waiting_end_index = None
            else:  # SELL
                holding = False
                holding_mode = None
                protection_end_index = None
                if mode == "drop":
                    # Sell day + the following five trading days = six sessions.
                    waiting_after_drop = True
                    waiting_end_index = index + 5
                else:
                    # A moving-average sale has no waiting period.
                    waiting_after_drop = False
                    waiting_end_index = None
            pending_action = None

        # This is the actual position after today's open execution. A signal
        # generated at today's close will only change the state on the next row.
        vtv[POSITION_FIELD] = (
            "待核对" if uncertain_from and vtv["Date"] >= uncertain_from
            else ("持仓" if holding else "空仓")
        )

        vtv[SIGNAL_FIELD] = (
            "待核对" if vtv[POSITION_FIELD] == "待核对"
            else ("继续持仓" if holding else "继续空仓")
        )

        # Only the latest live row may use hypothetical closing prices.
        # Missing same-date benchmark prices still invalidate the result.
        day = vtv["Date"]
        if vtv.get("_is_completed", "1") != "1" and day != vtv_ascending[-1]["Date"]:
            warn(day, "VTV历史中存在未收盘记录，请补齐历史数据。")
            vtv[POSITION_FIELD] = "待核对"
            vtv[SIGNAL_FIELD] = "待核对"
            continue
        missing = []
        for symbol, source in (("DIA", dia_by_date), ("VOO", voo_by_date)):
            if day not in source or (
                source[day].get("_is_completed", "1") != "1"
                and day != vtv_ascending[-1]["Date"]
            ):
                missing.append(symbol)
        if missing:
            warn(day, "缺少同一交易日行情或历史收盘数据：" + "、".join(missing) + "；当天及后续仓位待核对，请补齐后重新运行。")
            vtv[POSITION_FIELD] = "待核对"
            vtv[SIGNAL_FIELD] = "待核对"
            continue

        dia = dia_by_date[day]
        voo = voo_by_date[day]
        required = ((dia, "5日/30日均线状态"),
                    (voo, "10日/20日均线状态"),
                    (vtv, "10日/20日均线状态"))
        if (any(row.get(field) not in ("金叉状态", "死叉") for row, field in required)
                or _daily_return(dia) is None or _daily_return(vtv) is None
                or not vtv.get("_adj_ma20_raw")):
            warn(day, "均线或涨跌幅数据不足；当天及后续仓位待核对，请检查预热和行情完整性。")
            vtv[POSITION_FIELD] = "待核对"
            vtv[SIGNAL_FIELD] = "待核对"
            continue
        signal_confirmed = all(
            row.get("_is_completed", "1") == "1" for row in (vtv, dia, voo)
        )
        vtv["_signal_confirmed"] = "1" if signal_confirmed else "0"
        if not signal_confirmed and vtv[POSITION_FIELD] != "待核对":
            vtv[SIGNAL_FIELD] = f"盘中预估：{vtv[SIGNAL_FIELD]}（待收盘确认）"

        dia_return = _daily_return(dia)
        vtv_return = _daily_return(vtv)

        gain_buy = (
            dia_return is not None
            and vtv_return is not None
            and (dia_return > 0.02 or vtv_return > 0.015)
            and dia_return <= 0.04
            and vtv_return <= 0.04
        )
        sharp_drop = (
            (dia_return is not None and dia_return < -0.02)
            or (vtv_return is not None and vtv_return < -0.0175)
        )

        dia_golden = _is_golden(dia, "5日/30日均线状态")
        voo_golden = _is_golden(voo, "10日/20日均线状态")
        vtv_golden = _is_golden(vtv, "10日/20日均线状态")
        vtv_death = vtv.get("10日/20日均线状态") == "死叉"
        dia_death = dia.get("5日/30日均线状态") == "死叉"
        voo_death = voo.get("10日/20日均线状态") == "死叉"

        # Holding: protection-period decline exits take priority; otherwise,
        # outside protection, decline exits require a falling VTV Adj MA20.
        if holding:
            in_protection = (
                protection_end_index is not None
                and index <= protection_end_index
            )
            if in_protection:
                if sharp_drop:
                    queue_action("SELL", "drop")
                continue

            current_ma20 = vtv.get("_adj_ma20_raw", "")
            previous_ma20 = (
                vtv_ascending[index - 1].get("_adj_ma20_raw", "")
                if index > 0
                else ""
            )
            ma20_falling = bool(
                current_ma20 not in (None, "")
                and previous_ma20 not in (None, "")
                and round(float(current_ma20) - float(previous_ma20), 10) < 0
            )
            if sharp_drop and ma20_falling:
                queue_action("SELL", "drop")
            elif vtv_death or (dia_death and voo_death):
                queue_action("SELL", "ma")
            continue

        # Flat after a decline-based sale: during the six-session wait only a
        # fresh gain signal can re-enter. From session 7, the recovery MA rule
        # is VTV golden AND at least one of DIA/VOO golden.
        if waiting_after_drop:
            if index <= (waiting_end_index if waiting_end_index is not None else -1):
                if gain_buy:
                    queue_action("BUY", "gain")
            else:
                recovery_ma_buy = vtv_golden and (dia_golden or voo_golden)
                if recovery_ma_buy:
                    queue_action("BUY", "ma")
                elif gain_buy:
                    queue_action("BUY", "gain")
            continue

        # Ordinary flat state (including after a moving-average sale): all
        # three golden crosses buy; gain entry is the alternative.
        ordinary_ma_buy = dia_golden and voo_golden and vtv_golden
        if ordinary_ma_buy:
            queue_action("BUY", "ma")
        elif gain_buy:
            queue_action("BUY", "gain")

    return sorted(vtv_ascending, key=lambda row: row["Date"], reverse=True)


def moving_average(values: list[float], end_index: int, window: int) -> float | None:
    start_index = end_index - window + 1
    if start_index < 0:
        return None

    window_values = values[start_index : end_index + 1]
    return math.fsum(window_values) / window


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
    <sheet name="VTV" sheetId="1" r:id="rId1"/>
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
                        XLSX_FIELDNAMES[column_index - 1] == SIGNAL_FIELD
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
    <col min="{signal_column}" max="{signal_column}" width="68" customWidth="1"/>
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
    """Fetch benchmark history, repair gaps and refresh the latest live prices."""
    payload = fetch_yahoo_chart(symbol, FETCH_START_DATE, end_date)
    try:
        hourly = fetch_yahoo_chart(
            symbol,
            max(FETCH_START_DATE, end_date - timedelta(days=RECENT_INTRADAY_LOOKBACK_DAYS)),
            end_date,
            interval=GAP_INTERVAL,
        )
    except Exception as exc:
        hourly = None
        print(f"Warning: {symbol} recent hourly gap check failed: {exc}", file=sys.stderr)
    try:
        minute = fetch_yahoo_chart(
            symbol,
            max(FETCH_START_DATE, end_date - timedelta(days=REALTIME_LOOKBACK_DAYS)),
            end_date,
            interval=REALTIME_INTERVAL,
        )
    except Exception as exc:
        minute = None
        print(f"Warning: {symbol} 1-minute realtime update failed: {exc}", file=sys.stderr)
    return build_rows(
        payload, end_date, intraday_payload=hourly, realtime_payload=minute, now=now,
    )


def main() -> None:
    args = parse_args()
    output_file = Path(__file__).resolve().with_name(OUTPUT_FILE_NAME)
    # Use one shared clock for all three ETFs at the US exchange.
    now = datetime.now(timezone.utc)
    try:
        market_tz = ZoneInfo("America/New_York")
    except ZoneInfoNotFoundError:
        market_tz = timezone.utc
    today = now.astimezone(market_tz).date()

    try:
        symbols = (SYMBOL, DIA_SYMBOL, VOO_SYMBOL)
        with ThreadPoolExecutor(max_workers=3) as executor:
            futures = {
                symbol: executor.submit(fetch_benchmark_rows, symbol, today, now=now)
                for symbol in symbols
            }
            all_vtv_rows, dia_rows, voo_rows = (
                futures[symbol].result() for symbol in symbols
            )
        if not all_vtv_rows:
            raise RuntimeError("未获取到VTV有效行情，无法生成策略表。")
        diagnostics: list[dict[str, str]] = []
        all_vtv_rows = add_strategy_position_status(all_vtv_rows, dia_rows, voo_rows, diagnostics)
        rows = [
            row for row in all_vtv_rows
            if date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
        ]
        if not rows:
            raise RuntimeError("未获取到2025年起的有效VTV行情，请检查数据源。")
        write_xlsx(rows, output_file, diagnostics)
        if diagnostics:
            print(f"Warning: {len(diagnostics)} data issues; see 数据提示 sheet. 仓位状态中的待核对不可作为确定的交易结论。", file=sys.stderr)

        print("最后一列为VTV策略7A次日操作，次日指下一美股交易日开盘；买卖指令标红。")
        print("盘中预估会随行情变化；收盘确认后的买卖提示直接显示次日待买入或次日待卖出。")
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
    main()
