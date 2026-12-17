"""000406 下载与新版策略1仓位判断，依赖 requests、openpyxl。

直接运行下载000406、006961和中证500指数（000905），输出到脚本同目录的 fund_000406.xlsx。
运行失败时，完整错误写入脚本同目录的 fund_000406_error.log。
行情接口遇到代理连接错误时自动尝试直连，已成功直连的主机在本次运行中继续使用直连。
前6列保留，删除原20日均线状态和旧策略列，新增第7列“新版策略1仓位（下一交易日目标）”。
结果只有“持仓”或“空仓”，空仓为红色，不添加批注。
新版策略1采用000406的10/20日线、中证500的5/30日线、006961的20/30日线。
三者单日涨跌门槛分别为0.50%、2.00%、0.10%，同方向至少两项严格超过。
保护期和等待期各3个交易日。申购确认日为第1天，第7个自然日收齐行情后重新判断。
更早的卖出信号不保留，第7天起无有效卖出条件就继续持仓，之后逐日检查。
假设申购、赎回均于成交后下一开放日确认，确认日差至少7天免赎回费。
T日数据确认，下一开放日净值成交。初始空仓，2025年第30个共同交易日起判断。

离线运行（用原始数据，不读取任何旧仓位列）
python 本脚本.py --local-data 数据目录 --output fund_000406_策略1.xlsx
目录内放 fund_000406.xlsx、fund_006961.xlsx、中证500_2021起.xlsx。
也可通过 --index-file 指定中证500指数文件。不要使用510500 ETF代替指数。
输出仅含三份数据齐备的日期，尾部不齐会在终端提示。
节假日计算优先使用指数已公布的实际交易日，尾部采用2025/2026年休市表。
之后年度须通过 --calendar 指定包含未来申赎及确认日的实际交易日文件。
"""

import argparse
import math
import sys
import traceback
from urllib.parse import urlsplit
from pathlib import Path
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
    error_file = SCRIPT_DIR / "fund_000406_error.log"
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


FUND_CODE = "000406"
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
    dividend_text = str(row.get("FHFCZ") or row.get("FHSP") or "").strip()
    if re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", dividend_text):
        return float(dividend_text)
    if any(word in dividend_text for word in ("折算", "拆分", "合并")):
        raise ValueError("发现份额折算，请先核对复权数据")
    match = re.search(r"(?:每份|每10份).*?([0-9]+(?:\.[0-9]+)?)\s*元", dividend_text)
    if not match:
        if dividend_text not in ("", "--", "---", "无", "0"):
            raise ValueError(f"无法解析分红信息 {dividend_text!r}，请核对后再计算")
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
    enriched_rows = []

    # 数据按日期倒序排列，因此当前行的下一条记录就是上一交易日。
    for index, row in enumerate(rows):
        previous_row = rows[index + 1] if index + 1 < len(rows) else None
        enriched_row = dict(row)
        enriched_row["adjusted_return"] = row.get("_local_return", adjusted_daily_return(row, previous_row))
        enriched_rows.append(enriched_row)

    chronological_rows = list(reversed(enriched_rows))
    adjusted_nav = 1.0

    for index, row in enumerate(chronological_rows):
        adjusted_return = row.get("adjusted_return")
        if index > 0 and adjusted_return is not None:
            adjusted_nav *= 1 + adjusted_return / 100
        row["adjusted_nav"] = adjusted_nav

    for index, row in enumerate(chronological_rows):
        if index < 19:
            row["ma20_status"] = "数据不足"
        else:
            ma20 = sum(
                item["adjusted_nav"] for item in chronological_rows[index - 19 : index + 1]
            ) / 20
            row["ma20_status"] = (
                "金叉状态" if row["adjusted_nav"] >= ma20 else "死叉"
            )

    return list(reversed(chronological_rows))


def save_xlsx(rows, index_rows, reference_rows, out_file=None, calendar_days=None):
    enriched_rows = enrich_rows(rows)
    # 前6列保留。策略从原始行情重算，不读取源表的旧仓位列。
    decisions = strategy_positions(enriched_rows, index_rows, enrich_rows(reference_rows), calendar_days)
    output_rows = [
        row for row in enriched_rows
        if row.get("FSRQ", "") in decisions
    ]

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "基金净值"
    worksheet.append(
        [
            "日期",
            "单位净值",
            "累计净值",
            "日增长率(%)",
            "复权日收益率(%)",
            "分红送配",
            POSITION_HEADER,
        ]
    )

    for row in output_rows:
        worksheet.append(
            [
                row.get("FSRQ", ""),
                to_number(row.get("DWJZ")),
                to_number(row.get("LJJZ")),
                to_number(row.get("JZZZL")),
                row.get("adjusted_return"),
                row.get("FHFCZ") or row.get("FHSP") or "",
                decisions[row["FSRQ"]][0],
            ]
        )
        target_cell = worksheet.cell(row=worksheet.max_row, column=7)
        if target_cell.value == "空仓":
            target_cell.font = Font(color="FFFF0000")

    for column_index in range(1, worksheet.max_column + 1):
        column_letter = get_column_letter(column_index)
        worksheet.column_dimensions[column_letter].width = COLUMN_WIDTH
        for cell in worksheet[column_letter]:
            cell.alignment = Alignment(horizontal="center")

    for column_letter in ("B", "C", "D", "E"):
        for cell in worksheet[column_letter][1:]:
            cell.number_format = "0.00"

    worksheet.column_dimensions["G"].width = 32
    workbook.save(out_file or OUT_FILE)
    return len(output_rows)



POSITION_HEADER = "新版策略1仓位（下一交易日目标）"


def fetch_index_prices():
    """中证500指数000905的日线收盘价。"""
    response = get_market_response(
        "https://push2his.eastmoney.com/api/qt/stock/kline/get",
        params={
            "secid": "1.000905", "klt": "101", "fqt": "0",
            "beg": FETCH_START_DATE.replace("-", ""),
            "end": END_DATE.replace("-", ""),
            "lmt": "10000", "fields1": "f1,f2,f3,f4,f5,f6",
            "fields2": "f51,f52,f53,f54,f55,f56,f57,f58,f59,f60,f61",
        },
        headers={"User-Agent": HEADERS["User-Agent"], "Referer": "https://quote.eastmoney.com/"},
    )
    response.raise_for_status()
    payload = response.json()
    lines = (payload.get("data") or {}).get("klines")
    if not lines or payload.get("rc") not in (None, 0):
        raise RuntimeError("000905 未取得有效指数行情，未生成仓位")
    now = datetime.now(CHINA_TIMEZONE)
    result = {}
    for line in lines:
        fields = line.split(",")
        day, close = fields[0], to_number(fields[2])
        if not FETCH_START_DATE <= day <= END_DATE:
            continue
        # 当天15点前的指数日线尚未完成，不作为收盘信号。
        if day == now.date().isoformat() and now.hour < 15:
            continue
        if close is None or not math.isfinite(close) or close <= 0:
            raise ValueError(f"000905 {day} 指数收盘价无效")
        if day in result:
            raise ValueError(f"000905 日期重复 {day}")
        result[day] = close
    if not result:
        raise RuntimeError("000905 无已完成的日线行情")
    return result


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


def sell_signal(day, confirmation, *, down, protected, falling, fund_gold, ref_gold, below):
    """申购确认日为第1天，第7个自然日起按当日条件检查，不保留早期卖因。"""
    ordinal = (date.fromisoformat(day) - date.fromisoformat(confirmation)).days + 1
    if ordinal < 7:
        return ""
    if down and (protected or falling):
        return "跌卖"
    if not protected and (not fund_gold or not ref_gold or below):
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
    for name, dates in [("000406", fund), ("000905", index_prices), ("006961", ref)]:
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
            until = i + 3 if pending in ("涨买", "跌卖") else -1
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
                    for j, (a, z) in enumerate(((10, 20), (5, 30), (20, 30)))]
        ma20 = mean(0, 20)
        below = round(series[0][-1] - ma20, 12) < 0
        previous = sum(series[0][-21:-1]) / 20
        falling = round(ma20 - previous, 12) < 0
        values = [round(v / 100, 12) for v in daily]
        up = sum(v > lim for v, lim in zip(values, (.005, .02, .001))) >= 2
        down = sum(v < -lim for v, lim in zip(values, (.005, .02, .001))) >= 2
        timed = i < until
        state = "保护期" if held and timed else "等待期" if timed else "普通判断"
        if held:
            pending = sell_signal(
                day, confirmation, down=down, protected=timed, falling=falling,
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
            elif up:
                pending = "涨买"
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
        result = []
        for item in records(name):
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
        value = to_number(row.get("Adj Close", row.get("Close")))
        if value is None or not math.isfinite(value) or value <= 0:
            raise ValueError("本地000905指数收盘价无效")
        if row["_date"] in index_prices:
            raise ValueError("本地000905日期重复")
        index_prices[row["_date"]] = value
    return fund_records("fund_000406.xlsx"), index_prices, fund_records("fund_006961.xlsx")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--local-data", type=Path, help="从同目录的三份原始XLSX离线计算")
    parser.add_argument("--output", type=Path, default=Path(OUT_FILE), help="输出XLSX路径")
    parser.add_argument("--index-file", type=Path, help="离线中证500指数表，默认数据目录内中证500_2021起.xlsx")
    parser.add_argument("--calendar", type=Path, help="额外交易日CSV或XLSX，含日期或Date列，可提供下一年度开放日")
    args = parser.parse_args()
    calendar_days = read_calendar(args.calendar) if args.calendar else None
    if args.local_data:
        nav_rows, index_prices, reference_rows = load_local_data(args.local_data, args.index_file)
    else:
        nav_rows = fetch_fund_nav()
        reference_rows = fetch_fund_nav("006961")
        index_prices = fetch_index_prices()
    count = save_xlsx(nav_rows, index_prices, reference_rows, args.output, calendar_days)
    print(f"已保存 {args.output}")
    print(f"输出区间 {OUTPUT_START_DATE} 至 {END_DATE}，共 {count} 条记录")
    print("已保留原前6列，第7列为新版策略1的下一交易日目标；空仓为红字。仅输出三方数据齐备日期。")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        report_error(exc)
        sys.exit(1)
