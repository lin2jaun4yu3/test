"""470010 下载并输出三信号仅跌版的策略1仓位，依赖 requests、openpyxl。

直接运行可下载470010、006961和中证500，生成脚本同目录的 fund_470010.xlsx。
保留原来的前6列，删除原G列均线状态，第7列是当日数据确认后“下一开放日目标”，仅有持仓或空仓，空仓为红字。
策略从2025-01-02初始空仓重演，满30个共同交易日开始判断。
470010采用5/20、中证500采用20/30、006961采用5/10，金叉采用短线严格高于长线。
只保留跌幅卖出，没有涨幅买入或买入保护期。申购确认日为第1天，第7天重新检查，不保留早期卖因。

离线运行（不读取源表旧仓位列）
python 本脚本.py --local-data 行情目录 --output fund_470010_策略1.xlsx
目录内放 fund_470010.xlsx、fund_006961.xlsx、中证500_2021起.xlsx。
两只基金文件也可命名为 fund_470010_2020起.xlsx、fund_006961_2020起.xlsx。
--index-file 可指定指数表，--calendar 可补充下一年度开放日CSV/XLSX（日期或Date列）。
本程序已含2025/2026年交易所休市表，历史确认日优先使用指数实际交易日。
仅输出三份行情齐备的日期。历史中间缺失报错，末尾未更新则截到共同截止日并提示。
数据或网络异常时不写入不完整的新表，错误详情见脚本同目录的 fund_470010_error.log。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import random
import secrets
import time
import urllib.parse
import urllib.request
import uuid
import math
import sys
import traceback
from urllib.parse import urlsplit
from pathlib import Path
from copy import copy
from datetime import datetime, timezone

import re
from datetime import date, timedelta

SCRIPT_DIR = Path(__file__).resolve().parent


def report_error(exc):
    """保留双击运行时可能来不及阅读的完整错误。"""
    details = traceback.format_exc()
    if isinstance(exc, ModuleNotFoundError):
        details += (f"\n请使用运行本脚本的Python安装依赖：\n"
                    f'"{sys.executable}" -m pip install requests openpyxl\n')
    if isinstance(exc, PermissionError):
        details += "\n请检查输出目录是否可写，若XLSX已在Excel中打开，请关闭后重试。\n"
    print(f"生成XLSX失败：{exc}", file=sys.stderr)
    error_file = SCRIPT_DIR / "fund_470010_error.log"
    try:
        error_file.write_text(details, encoding="utf-8")
        print(f"完整错误已保存到 {error_file}", file=sys.stderr)
    except OSError:
        print(details, file=sys.stderr)


try:
    import requests
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
except ModuleNotFoundError as exc:
    report_error(exc)
    raise SystemExit(1)


FUND_CODE = "470010"
FETCH_START_DATE = "2024-11-01"
OUTPUT_START_DATE = "2025-01-01"
CHINA_TIMEZONE = timezone(timedelta(hours=8))
END_DATE = datetime.now(CHINA_TIMEZONE).date().isoformat()
OUT_FILE = SCRIPT_DIR / f"fund_{FUND_CODE}.xlsx"
COLUMN_WIDTH = 18

HEADERS = {
    "Referer": f"https://fundf10.eastmoney.com/jjjz_{FUND_CODE}.html",
    "User-Agent": "Mozilla/5.0",
}


# 仅记录本次运行中已成功直连的行情主机，不修改系统代理设置。
_DIRECT_HOSTS = set()


def get_market_response(url, **kwargs):
    """先使用系统代理，代理连接失败时对同一HTTPS接口尝试直连。"""
    host = urlsplit(url).hostname
    kwargs.setdefault("timeout", (10, 30))
    if host not in _DIRECT_HOSTS:
        try:
            return requests.get(url, **kwargs)
        except requests.exceptions.ProxyError:
            print(f"{host} 代理连接失败，正在尝试直接连接行情服务器……")
    with requests.Session() as session:
        session.trust_env = False
        try:
            response = session.get(url, **kwargs)
            response.raise_for_status()
        except requests.exceptions.RequestException as exc:
            raise RuntimeError(
                f"无法连接行情服务器 {host}：系统代理不可用，直接连接也未成功。"
                "请检查代理或网络连接，完整错误见日志。"
            ) from exc
    _DIRECT_HOSTS.add(host)
    return response


def fetch_fund_nav(fund_code=FUND_CODE):
    all_rows = []

    for page_index in range(1, 201):
        url = (
            "https://api.fund.eastmoney.com/f10/lsjz"
            f"?fundCode={fund_code}"
            f"&pageIndex={page_index}"
            f"&pageSize=20"
            f"&startDate={FETCH_START_DATE}"
            f"&endDate={END_DATE}"
        )

        resp = get_market_response(url, headers={**HEADERS, "Referer": f"https://fundf10.eastmoney.com/jjjz_{fund_code}.html"})
        resp.raise_for_status()
        data = resp.json()

        if data.get("ErrCode") not in (None, 0, "0") or not isinstance(data.get("Data"), dict):
            raise RuntimeError(f"{fund_code} 净值接口异常，未生成仓位")
        rows = data["Data"].get("LSJZList", [])
        if not rows:
            break

        all_rows.extend(rows)
        if len(rows) < 20:
            break

    else:
        raise RuntimeError(f"{fund_code} 净值超过分页上限，请扩大分页范围")
    if not all_rows:
        raise RuntimeError(f"{fund_code} 未取得基金净值数据")

    seen_dates = set()
    result = []

    for row in all_rows:
        nav_date = row.get("FSRQ", "")
        if not (FETCH_START_DATE <= nav_date <= END_DATE):
            continue
        if nav_date in seen_dates:
            continue

        seen_dates.add(nav_date)
        result.append(row)

    result.sort(key=lambda item: item.get("FSRQ", ""), reverse=True)
    return result


def extract_dividend(row):
    """从分红说明中提取每份基金的现金分红金额。"""
    # 接口中的 FHFCZ 已经是“每份分红金额”，例如：
    # FHFCZ="0.025"，FHSP="每10份派现金0.2500元"。
    # 因此应优先直接读取 FHFCZ，不能把它当成分红说明文字做正则匹配。
    dividend_value = row.get("FHFCZ")
    if dividend_value not in (None, ""):
        try:
            return float(dividend_value)
        except (TypeError, ValueError):
            pass

    # FHFCZ 缺失或格式异常时，再从 FHSP 的文字说明中兜底提取。
    dividend_text = str(row.get("FHSP") or "")
    match = re.search(r"(?:每份|每10份).*?([0-9]+(?:\.[0-9]+)?)\s*元", dividend_text)
    if not match:
        return 0.0

    amount = float(match.group(1))
    if "每10份" in dividend_text:
        amount /= 10
    return amount


def adjusted_daily_return(row, previous_row):
    """计算包含当日现金分红的复权日收益率。"""
    if previous_row is None:
        return None

    try:
        current_nav = float(row.get("DWJZ", ""))
        previous_nav = float(previous_row.get("DWJZ", ""))
        if previous_nav == 0:
            return None
        return (current_nav + extract_dividend(row) - previous_nav) / previous_nav * 100
    except (TypeError, ValueError):
        return None


def to_number(value):
    """将接口返回的数字文本转换为 Excel 数字。"""
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def enrich_rows(rows):
    """重算复权日收益，不读取旧策略列。"""
    rows = sorted(rows, key=lambda row: row["FSRQ"], reverse=True)
    enriched = []
    seen = set()
    for i, row in enumerate(rows):
        day = row["FSRQ"]
        date.fromisoformat(day)
        if day in seen:
            raise ValueError(f"基金日期重复 {day}")
        seen.add(day)
        nav = to_number(row.get("DWJZ"))
        if nav is None or not math.isfinite(nav) or nav <= 0:
            raise ValueError(f"{day} 单位净值无效")
        previous = rows[i + 1] if i + 1 < len(rows) else None
        daily = (nav + extract_dividend(row) - float(previous["DWJZ"])) / float(previous["DWJZ"]) * 100 if previous else None
        value = row.get("_local_return", daily)
        if value is not None and (not math.isfinite(float(value)) or float(value) <= -100):
            raise ValueError(f"{day} 复权收益无效")
        enriched.append({**row, "adjusted_return": value})
    return enriched


def calculate_ma_status(rows):
    """按日期正序构造复权净值，并返回MA5/MA30状态。"""
    chronological_rows = sorted(rows, key=lambda item: item.get("FSRQ", ""))
    adjusted_nav_values = []
    ma5_ma30_status_by_date = {}
    adjusted_nav = 1.0

    for index, row in enumerate(chronological_rows):
        previous_row = chronological_rows[index - 1] if index > 0 else None
        daily_return = adjusted_daily_return(row, previous_row)
        if daily_return is not None:
            adjusted_nav *= 1 + daily_return / 100

        adjusted_nav_values.append(adjusted_nav)
        nav_date = row.get("FSRQ", "")

        # 至少需要30个净值日才能同时计算MA5和MA30；不足时留空。
        if len(adjusted_nav_values) < 30:
            ma5_ma30_status_by_date[nav_date] = ""
            continue

        ma5 = sum(adjusted_nav_values[-5:]) / 5
        ma30 = sum(adjusted_nav_values[-30:]) / 30
        ma5_ma30_status_by_date[nav_date] = "金叉状态" if ma5 >= ma30 else "死叉"

    return ma5_ma30_status_by_date

def save_xlsx(rows, index_rows, reference_rows, out_file=None, calendar_days=None):
    rows = sorted(rows, key=lambda row: row["FSRQ"], reverse=True)
    enriched = enrich_rows(rows)
    decisions = strategy_positions(enriched, index_rows, enrich_rows(reference_rows), calendar_days)
    output_rows = [row for row in enriched if row["FSRQ"] in decisions]
    book = Workbook()
    sheet = book.active
    sheet.title = "基金净值"
    sheet.append(["日期", "单位净值", "累计净值", "日增长率(%)", "复权日收益率(%)",
                  "分红送配", POSITION_HEADER])
    for row in output_rows:
        day = row["FSRQ"]
        sheet.append([day, to_number(row.get("DWJZ")), to_number(row.get("LJJZ")),
                      to_number(row.get("JZZZL")), row["adjusted_return"],
                      row.get("FHFCZ") or row.get("FHSP") or "", decisions[day][0]])
        for col, text in [(7, "空仓")]:
            cell = sheet.cell(sheet.max_row, col)
            if cell.value == text:
                font = copy(cell.font)
                font.color = "FFFF0000"
                cell.font = font
    for c in range(1, sheet.max_column + 1):
        sheet.column_dimensions[get_column_letter(c)].width = COLUMN_WIDTH
        for cell in sheet[get_column_letter(c)]:
            cell.alignment = Alignment(horizontal="center")
    for c in ("B", "C", "D", "E"):
        for cell in sheet[c][1:]:
            cell.number_format = "0.00"
    sheet.column_dimensions["G"].width = 34
    destination = Path(out_file or OUT_FILE)
    # 在同目录临时写出，保存完成后再替换，防止异常中断损坏已有结果。
    import tempfile
    with tempfile.NamedTemporaryFile(dir=destination.resolve().parent, suffix=".xlsx", delete=False) as stream:
        temporary = Path(stream.name)
    try:
        book.save(temporary)
        temporary.replace(destination)
    finally:
        book.close()
        temporary.unlink(missing_ok=True)
    return len(output_rows)



POSITION_HEADER = "策略1仓位（下一开放日目标）"


INDEX_SYMBOL = "000905"
TENCENT_HISTORY_DAYS = 1000
USER_AGENTS = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36 Edg/126.0.0.0",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:128.0) "
    "Gecko/20100101 Firefox/128.0",
)


def generate_st_nvi() -> str:
    """生成东方财富认证接口需要的临时浏览器标识。"""
    charset = "useandom-26T198340PX75pxJACKVERYMINDBUSHWOLF_GQZbfghjklqvwyzrict"
    random_text = "".join(secrets.choice(charset) for _ in range(21))
    return random_text + hashlib.sha256(random_text.encode("utf-8")).hexdigest()[:4]


def get_eastmoney_nid(user_agent: str) -> str | None:
    """获取东方财富临时访问令牌；失败时返回None，由普通请求继续尝试。"""
    fingerprint = lambda: hashlib.md5(str(uuid.uuid4()).encode("utf-8")).hexdigest()
    body = json.dumps(
        {
            "osPlatform": "Windows",
            "sourceType": "WEB",
            "osversion": "Windows 10.0",
            "language": "zh-CN",
            "timezone": "Asia/Shanghai",
            "webDeviceInfo": {
                "screenResolution": random.choice(("1920X1080", "2560X1440", "3840X2160")),
                "userAgent": user_agent,
                "canvasKey": fingerprint(),
                "webglKey": fingerprint(),
                "fontKey": fingerprint(),
                "audioKey": fingerprint(),
            },
        },
        ensure_ascii=False,
    ).encode("utf-8")
    request = urllib.request.Request(
        "https://anonflow2.eastmoney.com/backend/api/webreport",
        data=body,
        method="POST",
        headers={
            "User-Agent": user_agent,
            "Cookie": f"st_nvi={generate_st_nvi()}",
            "Content-Type": "application/json",
            "Accept": "application/json,text/plain,*/*",
            "Origin": "https://quote.eastmoney.com",
            "Referer": "https://quote.eastmoney.com/",
        },
    )
    try:
        with urllib.request.urlopen(request, timeout=20) as response:
            payload = json.loads(response.read().decode("utf-8"))
        return (payload.get("data") or {}).get("nid")
    except Exception:
        return None


def fetch_eastmoney_history(
    secid: str, start_date: date, end_date: date, adjustment: int = 0
) -> dict:
    """从东方财富公开行情接口下载中证500日线；指数仅使用不复权(fqt=0)。"""
    params = urllib.parse.urlencode(
        {
            "secid": secid,
            "ut": "fa5fd1943c7b386f172d6893dbfba10b",
            "klt": "101",
            "fqt": str(adjustment),
            "lmt": "100000",
            "beg": start_date.strftime("%Y%m%d"),
            "end": end_date.strftime("%Y%m%d"),
            "fields1": "f1,f2,f3,f4,f5,f6",
            "fields2": "f51,f52,f53,f54,f55,f56,f57,f58,f59,f60,f61",
            "_": str(int(time.time() * 1000)),
        }
    )
    hosts = (
        "push2his.eastmoney.com",
        "91.push2his.eastmoney.com",
        "push2his.eastmoney.com",
        "91.push2his.eastmoney.com",
    )
    last_error: Exception | None = None
    for attempt, host in enumerate(hosts, start=1):
        url = f"https://{host}/api/qt/stock/kline/get?{params}"
        user_agent = random.choice(USER_AGENTS)
        nid = get_eastmoney_nid(user_agent)
        cookie = f"nid18={nid}" if nid else ""
        request = urllib.request.Request(
            url,
            headers={
                "User-Agent": user_agent,
                "Referer": "https://quote.eastmoney.com/",
                "Accept": "application/json,text/plain,*/*",
                "Cookie": cookie,
                "Connection": "close",
            },
        )
        print(f"中证500：尝试东方财富日线 {host}（{attempt}/{len(hosts)}）")
        try:
            with urllib.request.urlopen(request, timeout=30) as response:
                return json.loads(response.read().decode("utf-8"))
        except Exception as exc:
            last_error = exc
            if attempt < len(hosts):
                time.sleep(attempt)

    raise RuntimeError(f"连接行情接口失败：{last_error}") from last_error


def fetch_tencent_klines(
    start_date: date, end_date: date, adjusted: bool
) -> dict[str, str]:
    """下载腾讯指数日线，按日期保存开盘价和收盘价（无复权调整）。"""
    symbol = f"sh{INDEX_SYMBOL}"
    adjustment = ""  # 中证500无需前复权，统一请求原始指数点位。
    klines: dict[str, str] = {}
    while start_date <= end_date:
        chunk_end = min(start_date + timedelta(days=TENCENT_HISTORY_DAYS - 1), end_date)
        params = urllib.parse.urlencode(
            {"param": f"{symbol},day,{start_date},{chunk_end},{TENCENT_HISTORY_DAYS},{adjustment}"}
        )
        request = urllib.request.Request(
            f"https://web.ifzq.gtimg.cn/appstock/app/fqkline/get?{params}",
            headers={
                "User-Agent": USER_AGENTS[0],
                "Referer": "https://gu.qq.com/",
                "Accept": "application/json",
            },
        )
        with urllib.request.urlopen(request, timeout=15) as response:
            payload = json.load(response)
        if payload.get("code") != 0:
            raise RuntimeError(f"腾讯日线接口返回错误：{payload.get('msg') or payload.get('code')}")
        stock = (payload.get("data") or {}).get(symbol) or {}
        series = stock.get("day") or stock.get("qfqday")
        for fields in series or []:
            if len(fields) < 3:
                continue
            trade_date = date.fromisoformat(fields[0])
            if start_date <= trade_date <= chunk_end:
                open_price, close_price = map(float, fields[1:3])
                if math.isfinite(open_price) and math.isfinite(close_price) and open_price > 0 and close_price > 0:
                    klines[fields[0]] = f"{trade_date},{open_price:.4f},{close_price:.4f}"
        start_date = chunk_end + timedelta(days=1)

    if not klines:
        raise RuntimeError(f"腾讯行情没有返回{INDEX_SYMBOL}的指数日线。")
    return klines


def parse_index_closes(klines, required_days=None):
    """读取指数日线收盘点位，盘中日线不参加交易信号。"""
    now = datetime.now(CHINA_TIMEZONE)
    result = {}
    for line in klines:
        fields = line.split(",")
        if len(fields) < 3:
            raise ValueError("中证500日线记录缺少日期或收盘价")
        day, close = fields[0], to_number(fields[2])
        date.fromisoformat(day)
        if not FETCH_START_DATE <= day <= END_DATE:
            continue
        if day == now.date().isoformat() and now.hour < 15:
            continue
        if close is None or not math.isfinite(close) or close <= 0:
            raise ValueError(f"000905 {day} 指数收盘价无效")
        if day in result:
            raise ValueError(f"000905 日期重复 {day}")
        result[day] = close
    if not result:
        raise RuntimeError("000905 无已完成的日线行情")
    if required_days:
        # 尾部尚未更新可按原规则等待，区间内历史缺失则改用下一数据源。
        days = sorted(d for d in required_days if OUTPUT_START_DATE <= d <= END_DATE)
        if not days:
            raise ValueError("基金缺少策略起始日以来的数据")
        if days[0] not in result:
            raise ValueError(f"指数行情缺少策略起始日 {days[0]}")
        last = min(days[-1], max(result))
        missing = [d for d in days if d <= last and d not in result]
        if missing:
            raise ValueError(f"指数日线缺少基金历史日期 {missing[0]}")
    return result


def load_index_file(filename, required_days=None):
    """读取已生成的中证500指数表，只使用原始日期和收盘点位。"""
    from openpyxl import load_workbook
    book = load_workbook(filename, read_only=True, data_only=True)
    try:
        rows = iter(book.active.values)
        columns = next(rows)
        date_col = columns.index("日期") if "日期" in columns else columns.index("Date")
        close_col = columns.index("Close") if "Close" in columns else columns.index("Adj Close")
        lines = []
        for row in rows:
            value = row[date_col]
            if not value:
                continue
            day = value.strftime("%Y-%m-%d") if hasattr(value, "strftime") else str(value)[:10]
            lines.append(f"{day},0,{row[close_col]}")
    finally:
        book.close()
    result = parse_index_closes(lines, required_days)
    print(f"中证500日线数据源：本地文件 {Path(filename).resolve()}，最后日期{max(result)}")
    return result


def fetch_index_prices(required_days=None, index_file=None):
    """按已跑通的指数脚本取数，东方财富失败后改用腾讯sh000905。"""
    if index_file is not None:
        return load_index_file(index_file, required_days)
    start = date.fromisoformat(FETCH_START_DATE)
    end = date.fromisoformat(END_DATE)
    try:
        payload = fetch_eastmoney_history("1.000905", start, end, adjustment=0)
        lines = (payload.get("data") or {}).get("klines")
        if payload.get("rc") != 0 or not lines:
            raise RuntimeError("东方财富未返回有效中证500日线")
        result = parse_index_closes(lines, required_days)
        print(f"中证500日线数据源：东方财富，共{len(result)}日，最后日期{max(result)}")
        return result
    except Exception as eastmoney_error:
        eastmoney_message = str(eastmoney_error)
        print(f"东方财富日线不可用，尝试腾讯行情：{eastmoney_error}")
    try:
        klines = fetch_tencent_klines(start, end, adjusted=False)
        result = parse_index_closes(klines.values(), required_days)
        print(f"中证500日线数据源：腾讯行情，共{len(result)}日，最后日期{max(result)}")
        return result
    except Exception as tencent_error:
        local_index = SCRIPT_DIR / "中证500_2021起.xlsx"
        if local_index.is_file():
            print(f"腾讯日线也不可用：{tencent_error}；尝试读取已生成的中证500指数表。")
            try:
                return load_index_file(local_index, required_days)
            except Exception as local_error:
                raise RuntimeError(
                    f"东方财富、腾讯和本地指数表均未成功。东方财富：{eastmoney_message}；"
                    f"腾讯：{tencent_error}；本地指数表：{local_error}"
                ) from local_error
        raise RuntimeError(
            f"中证500日线均未成功。东方财富：{eastmoney_message}；腾讯：{tencent_error}。"
            "也可将已跑通的指数脚本生成的中证500_2021起.xlsx放到本脚本同目录，"
            "或用--index-file指定该文件。"
        ) from tencent_error


# 上交所2025、2026年工作日休市日期。历史还以实际指数日期为准。
CLOSED_RANGES = {
    2025: (("01-01", "01-01"), ("01-28", "02-04"), ("04-04", "04-04"),
           ("05-01", "05-05"), ("06-02", "06-02"), ("10-01", "10-08")),
    2026: (("01-01", "01-02"), ("02-16", "02-23"), ("04-06", "04-06"),
           ("05-01", "05-05"), ("06-19", "06-19"), ("09-25", "09-25"),
           ("10-01", "10-07")),
}


def read_calendar(filename):
    """只读取日期列，不从未来行情读取价格或信号。"""
    import csv
    if filename.suffix.lower() == ".csv":
        with filename.open(encoding="utf-8-sig", newline="") as stream:
            values = [r.get("日期", r.get("Date", "")) for r in csv.DictReader(stream)]
    else:
        from openpyxl import load_workbook
        book = load_workbook(filename, read_only=True, data_only=True)
        try:
            rows = iter(book.active.values)
            headers = next(rows)
            col = headers.index("日期") if "日期" in headers else headers.index("Date")
            values = [r[col] for r in rows]
        finally:
            book.close()
    return sorted({v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else str(v)[:10]
                   for v in values if v})


def sell_signal(day, confirmation, *, down, falling, fund_gold, ref_gold, below):
    """申购确认日为第1天，第7个自然日起按当日条件检查，不保留早期卖因。"""
    ordinal = (date.fromisoformat(day) - date.fromisoformat(confirmation)).days + 1
    if ordinal < 7:
        return ""
    if down and falling:
        return "跌卖"
    if not fund_gold or not ref_gold or below:
        return "均卖"
    return ""


def strategy_positions(fund_rows, index_prices, reference_rows, calendar_days=None):
    """新版策略1，返回当日数据确认后的下一开放日目标。"""
    from bisect import bisect_right
    def by_date(rows):
        out = {}
        for row in rows:
            day = row["FSRQ"]
            if not OUTPUT_START_DATE <= day <= END_DATE:
                continue
            if day in out:
                raise ValueError(f"日期重复 {day}")
            out[day] = row
        return out

    fund, ref = by_date(fund_rows), by_date(reference_rows)
    common = sorted(set(fund) & set(ref) & set(index_prices))
    if not common:
        raise ValueError("三份数据没有共同日期")
    for name, dates in [("470010", fund), ("000905", index_prices), ("006961", ref)]:
        inside = {d for d in dates if common[0] <= d <= common[-1]}
        if inside != set(common):
            raise ValueError(f"{name} 历史交易日缺失，请补全后计算")
    if min(fund) != common[0]:
        raise ValueError("参考数据缺少基金起始日期，不能重演策略")
    if common[0] != "2025-01-02":
        raise ValueError("策略1需从2025-01-02初始空仓重演，请提供完整历史")
    omitted = sorted(set(fund) - set(common))
    if omitted:
        print(f"提示：截至{common[-1]}三方数据齐备；尾部{len(omitted)}个基金净值日未输出，等待参考数据。")

    sessions = sorted(set(index_prices) | set(common) | set(calendar_days or []))
    def next_session(day):
        i = bisect_right(sessions, day)
        if i < len(sessions):
            return sessions[i]
        current = date.fromisoformat(day)
        for _ in range(40):
            current += timedelta(days=1)
            if current.weekday() >= 5:
                continue
            if current.year not in CLOSED_RANGES:
                raise ValueError(f"{current.year}年开放日历尚未提供，请用--calendar提供未来交易日。")
            md = current.strftime("%m-%d")
            if not any(a <= md <= b for a, b in CLOSED_RANGES[current.year]):
                return current.isoformat()
        raise ValueError("无法确定下一开放日，请检查交易日历")

    result = {}
    series = [[], [], []]
    held = after_drop = False
    until = -1
    pending = ""
    confirmation = None
    for i, day in enumerate(common):
        # 昨日指令按本日净值成交。以后读到的日数据只用于新信号。
        if pending:
            held = pending.endswith("买")
            if held:
                confirmation = next_session(day)
            else:
                confirmation = None
            after_drop = pending == "跌卖"
            until = i + 3 if pending == "跌卖" else -1
            pending = ""
        daily = [fund[day].get("adjusted_return"), None, ref[day].get("adjusted_return")]
        close = to_number(index_prices[day])
        if close is None or not math.isfinite(close) or close <= 0:
            raise ValueError(f"000905 {day} 收盘价无效")
        if i:
            daily[1] = (close / index_prices[common[i-1]] - 1) * 100
        for j, data in [(0, fund), (2, ref)]:
            nav = to_number(data[day].get("DWJZ"))
            if nav is None or not math.isfinite(nav) or nav <= 0:
                raise ValueError(f"{day}基金净值无效")
        for j in range(3):
            if not i:
                series[j].append(1.0)
            else:
                value = to_number(daily[j])
                if value is None or not math.isfinite(value) or value <= -100:
                    raise ValueError(f"{day}第{j+1}份行情缺少有效复权收益")
                daily[j] = value
                series[j].append(series[j][-1] * (1 + value / 100))
        if i < 29:
            result[day] = ("空仓", "不足30个共同交易日，初始空仓。")
            continue

        def mean(j, w):
            return sum(series[j][-w:]) / w
        f, ix, b = [round(mean(j, a) - mean(j, z), 12) > 0
                    for j, (a, z) in enumerate(((5, 20), (20, 30), (5, 10)))]
        ma20 = mean(0, 20)
        below = round(series[0][-1] - ma20, 12) < 0
        previous = sum(series[0][-21:-1]) / 20
        falling = round(ma20 - previous, 12) < 0
        values = [round(v / 100, 12) for v in daily]

        down = sum(v < -lim for v, lim in zip(values, (.005, .02, .001))) >= 2
        timed = i < until
        state = "等待期" if not held and timed else "普通判断"
        if held:
            pending = sell_signal(
                day, confirmation, down=down, falling=falling,
                fund_gold=f, ref_gold=ix or b, below=below,
            )
            if pending:
                # T 日收齐数据后决定，下一开放日赎回，再按预计确认日核对费用。
                redemption_confirm = next_session(next_session(day))
                age = (date.fromisoformat(redemption_confirm)
                       - date.fromisoformat(confirmation)).days
                if age < 7:
                    pending = ""
            review_day = date.fromisoformat(confirmation) + timedelta(days=6)
            if date.fromisoformat(day) < review_day:
                state += f"，最早{review_day}收齐行情后复检，不保留早期卖因"
            else:
                state += "，仅按今日行情复检"
        else:
            if not timed and not below and f and ((ix or b) if after_drop else (ix and b)):
                pending = "恢复买" if after_drop else "均买"
        target = pending.endswith("买") if pending else held
        result[day] = (
            "持仓" if target else "空仓",
            f"当日成交后{'持仓' if held else '空仓'}，{state}，"
            f"下一开放日指令{pending or '无'}。"
        )
    return result


def load_local_data(directory, index_file=None):
    """读取用户同格式的三份原始XLSX，保留已有完整精度复权收益。"""
    from openpyxl import load_workbook

    def records(name):
        workbook = load_workbook(Path(directory) / name, read_only=True, data_only=True)
        try:
            values = iter(workbook.active.values)
            headers = next(values)
            rows = []
            for values_row in values:
                item = dict(zip(headers, values_row))
                raw_day = item.get("日期", item.get("Date"))
                if not raw_day:
                    continue
                day = raw_day.strftime("%Y-%m-%d") if hasattr(raw_day, "strftime") else str(raw_day)[:10]
                if FETCH_START_DATE <= day <= END_DATE:
                    item["_date"] = day
                    rows.append(item)
            return rows
        finally:
            workbook.close()

    def fund_records(name):
        source = (Path(directory) / name).resolve()
        if not source.is_file():
            source = source.with_name(source.stem + "_2020起.xlsx")
        result = []
        for item in records(source):
            row = {
                "FSRQ": item["_date"], "DWJZ": item["单位净值"],
                "LJJZ": item.get("累计净值"), "JZZZL": item.get("日增长率(%)"),
                "FHFCZ": item.get("分红送配") or "",
            }
            value = to_number(item.get("复权日收益率(%)"))
            if value is not None:
                row["_local_return"] = value
            result.append(row)
        return sorted(result, key=lambda row: row["FSRQ"], reverse=True)

    index_prices = {}
    for row in records(index_file or "中证500_2021起.xlsx"):
        value = to_number(row.get("Close", row.get("Adj Close")))
        if value is None or not math.isfinite(value) or value <= 0:
            raise ValueError("本地000905指数收盘价无效")
        if row["_date"] in index_prices:
            raise ValueError("本地000905日期重复")
        index_prices[row["_date"]] = value
    return fund_records("fund_470010.xlsx"), index_prices, fund_records("fund_006961.xlsx")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--local-data", type=Path, help="从同目录的三份原始XLSX离线计算")
    parser.add_argument("--output", type=Path, default=Path(OUT_FILE), help="输出XLSX路径")
    parser.add_argument("--index-file", type=Path, help="指定中证500指数表，可配合在线基金下载或--local-data使用")
    parser.add_argument("--calendar", type=Path, help="额外交易日CSV或XLSX，含日期或Date列，可提供下一年度开放日")
    args = parser.parse_args()
    calendar_days = read_calendar(args.calendar) if args.calendar else None
    if args.local_data:
        nav_rows, index_prices, reference_rows = load_local_data(args.local_data, args.index_file)
    else:
        nav_rows = fetch_fund_nav()
        reference_rows = fetch_fund_nav("006961")
        required_days = {r["FSRQ"] for r in nav_rows} & {r["FSRQ"] for r in reference_rows}
        index_prices = fetch_index_prices(required_days, args.index_file)
    count = save_xlsx(nav_rows, index_prices, reference_rows, args.output, calendar_days)
    print(f"已保存 {args.output}")
    common = ({r["FSRQ"] for r in nav_rows if OUTPUT_START_DATE <= r["FSRQ"] <= END_DATE}
              & {r["FSRQ"] for r in reference_rows} & set(index_prices))
    print(f"实际输出区间 {min(common)} 至 {max(common)}，共 {count} 条记录")
    print("已保留原前6列，原G列均线状态已删除，第7列为策略1下一开放日目标；空仓为红字。仅输出三方数据齐备日期。")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        report_error(exc)
        sys.exit(1)
