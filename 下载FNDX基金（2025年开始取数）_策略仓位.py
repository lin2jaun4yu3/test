#!/usr/bin/env python3
"""下载FNDX行情，并独立计算单日版、两日版的下一交易日操作。

XLSX参考RSP：Date、Open、Adj Open、Close、Adj Close、复权日收益率、
FNDX单日版次日操作、FNDX两日版次日操作。前六列宽16，操作列宽28。
买卖指令标红，已收盘的继续持仓/继续空仓使用默认字体；盘中无新指令时为棕色提示。
XLSX不添加批注，冻结表头并支持筛选，价格列为数值。
2025年首个交易日期初空仓，2024年11月起的数据仅用于预热；
历史信号于下一交易日开盘执行。盘中将FNDX、DIA、VOO最新可用价
假设为当日收盘价，直接计算次日操作；操作可随盘中价格变化。
单日版依据上传的《FNDX单日版_策略(1).txt》；两日版依据
《FNDX两日版_策略(1).txt》，仅检查FNDX两日涨跌幅。
两日版均线：FNDX 5/30日，DIA 5/30日，VOO 10/20日；
多数确认：三只ETF至少两只金叉。两日涨跌幅按已确认的策略文本，
采用相邻两个交易日涨跌幅直接相加，允许一涨一跌。
盘中操作明确显示“盘中建议”和“待收盘确认”，并提供条件不变时的下一开盘建议。
三只ETF并发下载；网络暂时错误自动重试；XLSX使用临时文件原子替换。
保护期、等待期均从成交日起计6个交易日，不因跨年重置。
脚本回放全历史重建状态，不追踪用户实际成交。不计算回测净收益或手续费。
"""

from __future__ import annotations

import argparse
import json
import os
import socket
import sys
import tempfile
import time as clock
import urllib.parse
import urllib.error
import urllib.request
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from decimal import Decimal
from fractions import Fraction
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
SIGNAL_FIELD = "收盘信号与次日操作"  # 内部单策略引擎使用
SINGLE_ACTION_FIELD = "FNDX单日版次日操作"
TWO_DAY_ACTION_FIELD = "FNDX两日版次日操作"
REQUEST_TIMEOUT = 20
REQUEST_ATTEMPTS = 3
PREVIEW_PREFIX = "盘中建议　"
PREVIEW_SUFFIX = "（待收盘确认）"
SIGNAL_DESCRIPTIONS = {
    "BUY_MA": "次日待买入（均线买入）",
    "BUY_GAIN": "次日待买入（涨幅买入）",
    "SELL_MA": "次日待卖出（均线卖出）",
    "SELL_DROP": "次日待卖出（跌幅卖出）",
}
XLSX_FIELDNAMES = [
    "Date",
    "Open",
    "Adj Open",
    "Close",
    "Adj Close",
    "复权日收益率",
    SINGLE_ACTION_FIELD,
    TWO_DAY_ACTION_FIELD,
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
        delay = min(2 ** attempt, 8)
        try:
            with urllib.request.urlopen(request, timeout=REQUEST_TIMEOUT) as response:
                payload = json.loads(response.read().decode("utf-8"))
            chart = payload.get("chart", {})
            if chart.get("error") or not chart.get("result"):
                raise RuntimeError(f"{symbol} {interval}行情返回错误：{chart.get('error') or '没有数据'}")
            return payload
        except urllib.error.HTTPError as exc:
            retryable = exc.code in {408, 429, 500, 502, 503, 504}
            retry_after = exc.headers.get("Retry-After", "") if exc.headers else ""
            if retry_after.isdigit():
                delay = min(int(retry_after), 8)
            if not retryable or attempt + 1 == REQUEST_ATTEMPTS:
                raise RuntimeError(f"{symbol} {interval}下载失败，HTTP {exc.code}。") from exc
        except (urllib.error.URLError, TimeoutError, socket.timeout) as exc:
            if attempt + 1 == REQUEST_ATTEMPTS:
                raise RuntimeError(f"{symbol} {interval}下载失败，已尝试{REQUEST_ATTEMPTS}次：{exc}") from exc
        print(f"Warning: {symbol} {interval}网络暂时不可用，{delay}秒后重试。", file=sys.stderr)
        clock.sleep(delay)
    raise RuntimeError(f"{symbol} {interval}下载失败。")


def exchange_timezone(meta: dict) -> ZoneInfo:
    """缺失时区库时提供明确提示，避免将美股收盘时间误当成UTC时间。"""
    name = meta.get("exchangeTimezoneName") or "America/New_York"
    try:
        return ZoneInfo(name)
    except ZoneInfoNotFoundError as exc:
        raise RuntimeError(
            f"无法读取交易所时区{name}，请运行 python -m pip install tzdata 后重试。"
        ) from exc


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
    exchange_tz = exchange_timezone(meta)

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
            if trade_date in known_dates:
                continue
            if latest_session_in_progress and latest_market_date is not None:
                if trade_date >= latest_market_date:
                    continue
            elif trade_date > latest_completed_date:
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
    # and latest Close from Yahoo's 1-minute data. Keep the current daily
    # snapshot as fallback if minute data is unavailable. Both strategies use
    # the current prices as hypothetical closing prices for next-session actions.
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
    exchange_tz = exchange_timezone(data.get("meta", {}))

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
    """三只ETF均补查小时线、刷新分钟行情，预热行留给策略使用。"""
    daily = fetch_yahoo_chart(symbol, FETCH_START_DATE, today)
    start = max(FETCH_START_DATE, today - timedelta(days=RECENT_INTRADAY_LOOKBACK_DAYS))
    try:
        hourly = fetch_yahoo_chart(symbol, start, today, GAP_INTERVAL)
    except Exception as exc:
        hourly = None
        print(f"Warning: {symbol} hourly gap check failed: {exc}", file=sys.stderr)
    minute = None
    start = max(FETCH_START_DATE, today - timedelta(days=REALTIME_LOOKBACK_DAYS))
    try:
        minute = fetch_yahoo_chart(symbol, start, today, REALTIME_INTERVAL)
    except Exception as exc:
        print(f"Warning: {symbol} realtime update failed: {exc}", file=sys.stderr)
    return build_rows(daily, today, hourly, minute, include_warmup=True)


@dataclass
class PreparedMarket:
    sources: dict[str, dict[str, dict[str, str]]]
    dates: list[str]
    prices: dict[str, list[Fraction]]
    indices: dict[str, int]
    prefixes: dict[str, list[Fraction]]


def prepare_market(fndx_rows, dia_rows, voo_rows) -> PreparedMarket:
    """只验证与对齐一次行情，保留精确比值和累计和供两套状态机共用。"""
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

    available = {
        symbol: set(records)
        for symbol, records in sources.items()
    }
    required = set.union(*available.values())
    for symbol, days in available.items():
        missing = sorted(required - days)
        if missing:
            raise RuntimeError(f"{symbol}缺少同一交易日行情 {missing[0]}，请补齐三只ETF后重试。")

    dates = sorted(required)
    prices = {
        symbol: [Fraction(Decimal(records[day].get("_adj_close_raw", records[day]["Adj Close"])))
                 for day in dates]
        for symbol, records in sources.items()
    }
    for day in dates:
        if any(sources[symbol][day].get("_is_completed", "1") != "1" for symbol in sources):
            for symbol in sources:
                sources[symbol][day]["_is_completed"] = "0"
    indices = {day: i for i, day in enumerate(dates)}
    prefixes = {}
    for symbol, values in prices.items():
        cumulative = [Fraction(0)]
        for value in values:
            cumulative.append(cumulative[-1] + value)
        prefixes[symbol] = cumulative
    return PreparedMarket(sources, dates, prices, indices, prefixes)



def calculate_strategy_status(
    fndx_rows: list[dict[str, str]],
    dia_rows: list[dict[str, str]],
    voo_rows: list[dict[str, str]],
    *,
    two_day: bool = False,
) -> list[dict[str, str]]:
    return replay_strategy(prepare_market(fndx_rows, dia_rows, voo_rows), two_day=two_day)


def replay_strategy(market: PreparedMarket, *, two_day: bool = False) -> list[dict[str, str]]:
    """独立回放仓位，成交日为保护/等待期第1日，第7日收盘恢复均线判断。

    最新盘中行仅推演次日指令，当前实际仓位仍由前一交易日指令决定。
    每次下载均从完整历史重建状态，盘中推演不会写回历史成交。
    """
    sources, prices, indices = market.sources, market.prices, market.indices
    holding = False
    pending = ""
    protected_until = waiting_until = -1
    after_drop = False
    result = []

    def golden(symbol: str, i: int, short: int, long: int) -> bool:
        p = market.prefixes[symbol]
        return (p[i+1] - p[i-short+1]) * long > (p[i+1] - p[i-long+1]) * short

    def above(symbol: str, i: int, bp: int) -> bool:
        p = prices[symbol]
        return (p[i] - p[i-1]) * 10000 > p[i-1] * bp

    def below(symbol: str, i: int, bp: int) -> bool:
        p = prices[symbol]
        return (p[i] - p[i-1]) * 10000 < -p[i-1] * bp

    for day in sorted(sources["FNDX"]):
        if day < OUTPUT_START_DATE.isoformat():
            continue
        row = dict(sources["FNDX"][day])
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
        row[SIGNAL_FIELD] = "继续" + row[POSITION_FIELD]
        result.append(row)
        i = indices[day]
        if i < 29:
            raise RuntimeError(f"{day}均线预热不足，需要至少30个共同交易日。")
        f = golden("FNDX", i, 5, 30) if two_day else golden("FNDX", i, 10, 20)
        d = golden("DIA", i, 5, 30)
        v = golden("VOO", i, 10, 20)
        if two_day:
            p = prices["FNDX"]
            # 按已确认文本直接相加，使用精确分数比较门槛，不先舍入。
            two_day_return = p[i] / p[i-1] - 1 + p[i-1] / p[i-2] - 1
            gain = Fraction(150, 10000) < two_day_return <= Fraction(400, 10000)
            drop = two_day_return < -Fraction(175, 10000)
        else:
            gain = (above("DIA", i, 200) or above("FNDX", i, 150)) and not (
                above("DIA", i, 400) or above("FNDX", i, 400))
            drop = below("DIA", i, 200) or below("FNDX", i, 175)
        falling = prices["FNDX"][i] < prices["FNDX"][i-20]
        if holding:
            protected = session <= protected_until
            if drop and (protected or falling):
                pending = "SELL_DROP"
            elif not protected and (
                (int(f) + int(d) + int(v) < 2) if two_day else (not f or not (d or v))
            ):
                pending = "SELL_MA"
        else:
            waiting = after_drop and session <= waiting_until
            trend = (int(f) + int(d) + int(v) >= 2) if two_day else (
                f and ((d or v) if after_drop else (d and v))
            )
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


def add_strategy_position_status(
    fndx_rows: list[dict[str, str]],
    dia_rows: list[dict[str, str]],
    voo_rows: list[dict[str, str]],
) -> list[dict[str, str]]:
    """两套独立状态机共享同一行情，内部持仓不写入XLSX。"""
    market = prepare_market(fndx_rows, dia_rows, voo_rows)
    single = replay_strategy(market)
    two_day = replay_strategy(market, two_day=True)
    two_day_by_date = {row["Date"]: row for row in two_day}
    for row in single:
        other = two_day_by_date[row["Date"]]
        row[SINGLE_ACTION_FIELD] = row[SIGNAL_FIELD]
        row[TWO_DAY_ACTION_FIELD] = other[SIGNAL_FIELD]
        if row.get("_is_completed", "1") != "1":
            row[SINGLE_ACTION_FIELD] = PREVIEW_PREFIX + row[SINGLE_ACTION_FIELD] + PREVIEW_SUFFIX
            row[TWO_DAY_ACTION_FIELD] = PREVIEW_PREFIX + row[TWO_DAY_ACTION_FIELD] + PREVIEW_SUFFIX
        row["_two_day_position"] = other[POSITION_FIELD]
        row["_two_day_next_open_position"] = other["_next_open_position"]
    return single


def describe_current_advice(row: dict[str, str], *, two_day: bool = False) -> str:
    """将模拟仓位与盘中条件翻译为可执行的次日建议，不提前改变仓位。"""
    field = TWO_DAY_ACTION_FIELD if two_day else SINGLE_ACTION_FIELD
    holding = row["_two_day_position"] if two_day else row[POSITION_FIELD]
    action = row[field].removeprefix(PREVIEW_PREFIX).removesuffix(PREVIEW_SUFFIX)
    if "待买入" in action:
        advice = "准备买入；如果收盘仍满足条件，下一交易日开盘满仓买入。"
    elif "待卖出" in action:
        advice = "准备清仓；如果收盘仍满足条件，下一交易日开盘卖出全部仓位。"
    elif action == "继续持仓":
        advice = "继续持仓，目前没有新的卖出信号；收盘后再确认。"
    else:
        advice = "继续空仓等待，目前没有新的买入信号；收盘后再确认。"
    return f"策略模拟当前{holding}。{advice}"


def write_xlsx(rows: list[dict[str, str]], output_file: Path) -> None:
    """重新生成8列表格，不写入批注或批注关系文件。"""
    sheet_rows = [XLSX_FIELDNAMES] + [
        [row.get(fieldname, "") for fieldname in XLSX_FIELDNAMES]
        for row in rows
        if date.fromisoformat(row["Date"]) >= OUTPUT_START_DATE
    ]

    output_file = Path(output_file)
    descriptor, temporary_name = tempfile.mkstemp(
        prefix=".fndx_", suffix=".xlsx", dir=output_file.parent
    )
    os.close(descriptor)
    temporary = Path(temporary_name)
    try:
        with zipfile.ZipFile(temporary, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            archive.writestr("[Content_Types].xml", build_content_types_xml())
            archive.writestr("_rels/.rels", build_root_rels_xml())
            archive.writestr("xl/workbook.xml", build_workbook_xml())
            archive.writestr("xl/_rels/workbook.xml.rels", build_workbook_rels_xml())
            archive.writestr("xl/styles.xml", build_styles_xml())
            archive.writestr("xl/worksheets/sheet1.xml", build_sheet_xml(sheet_rows))
        os.replace(temporary, output_file)
    finally:
        temporary.unlink(missing_ok=True)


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
  <fonts count="4">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><sz val="11"/><name val="Calibri"/><color rgb="FFFF0000"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>
    <font><sz val="11"/><name val="Calibri"/><color rgb="FF996600"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF24516C"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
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
                cells_xml.append(
                    f'<c r="{cell_ref}" s="4" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
                )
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
                    (XLSX_FIELDNAMES[column_index - 1]
                     in {"10日/20日均线状态", "5日/30日均线状态", POSITION_FIELD}
                     and value in {"死叉", "空仓"})
                    or (XLSX_FIELDNAMES[column_index - 1] in {SINGLE_ACTION_FIELD, TWO_DAY_ACTION_FIELD}
                        and value.removeprefix(PREVIEW_PREFIX).startswith(tuple(SIGNAL_DESCRIPTIONS.values())))
                )
            ):
                cells_xml.append(
                    f'<c r="{cell_ref}" s="3" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
                )
            elif value.endswith(PREVIEW_SUFFIX):
                cells_xml.append(
                    f'<c r="{cell_ref}" s="5" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
                )
            else:
                cells_xml.append(
                    f'<c r="{cell_ref}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
                )
        height = 32 if row_number == 1 else (58 if any(PREVIEW_SUFFIX in v for v in values) else 22)
        rows_xml.append(f'<row r="{row_number}" ht="{height}" customHeight="1">{"".join(cells_xml)}</row>')

    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <cols>
    <col min="1" max="6" width="16" customWidth="1"/>
    <col min="7" max="8" width="28" customWidth="1"/>
  </cols>
  <sheetData>
    {"".join(rows_xml)}
  </sheetData>
  <autoFilter ref="A1:H{len(sheet_rows)}"/>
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


def main() -> int:
    args = parse_args()
    output_file = Path(__file__).resolve().with_name(OUTPUT_FILE_NAME)
    exit_code = 0

    try:
        today = datetime.now(exchange_timezone({})).date()
        with ThreadPoolExecutor(max_workers=3) as executor:
            futures = {executor.submit(fetch_symbol_rows, symbol, today): symbol
                       for symbol in (SYMBOL, "DIA", "VOO")}
            downloaded = {}
            for future in as_completed(futures):
                symbol = futures[future]
                try:
                    downloaded[symbol] = future.result()
                except Exception as exc:
                    raise RuntimeError(f"{symbol}取数失败：{exc}") from exc
        rows = add_strategy_position_status(
            downloaded[SYMBOL], downloaded["DIA"], downloaded["VOO"]
        )
        write_xlsx(rows, output_file)

        print(f"Saved {len(rows)} rows to {output_file}")
        print("仓位状态为当日开盘后的实际仓位，收盘信号在下一交易日开盘执行。")
        print("最后两列分别展示单日版、两日版的次日操作，次日指下一美股交易日。")
        print("两日涨跌幅为相邻两日涨跌幅直接相加，允许一涨一跌。")
        print("盘中操作标记为预估，须等收盘确认；XLSX无批注。")
        print("2025年首个交易日期初空仓，2024年行情仅用于预热。")
        print(f"实际输出范围：{rows[-1]['Date']} 至 {rows[0]['Date']}")
        if rows:
            print(
                f"Latest row: {rows[0]['Date']}, "
                f"Open {rows[0]['Open']}, Adj Open {rows[0]['Adj Open']}, "
                f"Close {rows[0]['Close']}, "
                f"Adj Close {rows[0]['Adj Close']}, "
                f"单日版仓位 {rows[0][POSITION_FIELD]}，"
                f"两日版仓位 {rows[0]['_two_day_position']}"
            )
            print(f"{SINGLE_ACTION_FIELD}：{rows[0][SINGLE_ACTION_FIELD]}")
            print(f"{TWO_DAY_ACTION_FIELD}：{rows[0][TWO_DAY_ACTION_FIELD]}")
            if rows[0].get("_is_completed", "1") != "1":
                print("盘中建议基于三只ETF最新可用价格，假设收盘维持当前条件。")
                print("单日版建议　" + describe_current_advice(rows[0]))
                print("两日版建议　" + describe_current_advice(rows[0], two_day=True))
                single_target = rows[0]["_next_open_position"]
                two_day_target = rows[0]["_two_day_next_open_position"]
                if single_target != two_day_target:
                    print("两版预估目标仓位不同，请按预先选定的执行方案处理。")
                print("建议随行情变化，请在收盘后重新运行确认；模拟仓位不代表实际成交。")
            print(
                f"下一交易日开盘目标：单日版{rows[0]['_next_open_position']}，"
                f"两日版{rows[0]['_two_day_next_open_position']}"
                + ("（按盘中最新价假设收盘计算）"
                   if rows[0].get("_is_completed", "1") != "1" else "")
            )
    except PermissionError as exc:
        print(
            "Error: XLSX file cannot be written. Close it in Excel/WPS, then run again.",
            file=sys.stderr,
        )
        print(f"Output file: {output_file}", file=sys.stderr)
        print(f"Details: {exc}", file=sys.stderr)
        exit_code = 1
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        exit_code = 1

    if not args.no_pause and sys.stdin is not None and sys.stdin.isatty():
        try:
            input("按回车键退出……")
        except (EOFError, KeyboardInterrupt):
            pass
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
