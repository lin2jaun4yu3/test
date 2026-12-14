"""000406 下载与策略仓位判断，依赖 requests、openpyxl。

直接运行自动下载000406、006961及510500，输出 fund_000406.xlsx。
最右列“策略仓位（下一交易日目标）”由当日完整数据判断，空仓红字。
按修改后策略A“20日线双向确认”实现，2025年首日初始空仓，第30个共同交易日起判断。
均线买入和恢复买入须确认000406复权净值不低于自身MA20。
保护期外跌破MA20也可均线卖出，涨幅买入及6日保护、等待规则继续适用。
原有2024年预热仅用于原有20日均线列，不提前触发策略交易。

可离线复算，将三份原始XLSX放在同一目录，然后运行
python 本脚本.py --local-data 数据目录 --output fund_000406_含策略.xlsx
"""

import argparse
import math
from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo

import re
from datetime import date

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter


FUND_CODE = "000406"
FETCH_START_DATE = "2024-11-01"
OUTPUT_START_DATE = "2025-01-01"
END_DATE = date.today().strftime("%Y-%m-%d")
OUT_FILE = f"fund_{FUND_CODE}.xlsx"
COLUMN_WIDTH = 18

HEADERS = {
    "Referer": f"https://fundf10.eastmoney.com/jjjz_{FUND_CODE}.html",
    "User-Agent": "Mozilla/5.0",
}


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

        resp = requests.get(url, headers={**HEADERS, "Referer": f"https://fundf10.eastmoney.com/jjjz_{fund_code}.html"}, timeout=30)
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


def save_xlsx(rows, etf_rows, reference_rows, out_file=None):
    enriched_rows = enrich_rows(rows)
    decisions = strategy_positions(enriched_rows, etf_rows, enrich_rows(reference_rows))
    output_rows = [
        row for row in enriched_rows
        if row.get("FSRQ", "") >= OUTPUT_START_DATE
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
            "20日均线状态",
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
                row.get("ma20_status", ""),
                decisions[row["FSRQ"]][0],
            ]
        )
        target_cell = worksheet.cell(row=worksheet.max_row, column=8)
        if target_cell.value == "空仓":
            target_cell.font = Font(color="FFFF0000")
        target_cell.comment = Comment(decisions[row["FSRQ"]][1], "策略说明")
        status_cell = worksheet.cell(row=worksheet.max_row, column=7)
        if status_cell.value == "死叉":
            status_cell.font = Font(color="FFFF0000")

    for column_index in range(1, worksheet.max_column + 1):
        column_letter = get_column_letter(column_index)
        worksheet.column_dimensions[column_letter].width = COLUMN_WIDTH
        for cell in worksheet[column_letter]:
            cell.alignment = Alignment(horizontal="center")

    for column_letter in ("B", "C", "D", "E"):
        for cell in worksheet[column_letter][1:]:
            cell.number_format = "0.00"

    worksheet["H1"].comment = Comment(
        "当日三份数据公布后判断，下一交易日按000406净值申赎后的目标仓位。"
        "这不是当日已经成交的仓位。前29个共同交易日初始空仓。"
        "采用策略A：均线买入须确认净值≥MA20，保护期外跌破MA20可均线卖出。"
        "数据不齐的行留空，请查看批注。原20日均线状态列不等于策略均线条件。",
        "策略说明",
    )
    worksheet.column_dimensions["H"].width = 32
    workbook.save(out_file or OUT_FILE)
    return len(output_rows)



POSITION_HEADER = "策略仓位（下一交易日目标）"


def fetch_etf_prices():
    """510500 日线前复权收盘价，前复权的相邻比值用于涨跌和均线。"""
    response = requests.get(
        "https://push2his.eastmoney.com/api/qt/stock/kline/get",
        params={
            "secid": "1.510500", "klt": "101", "fqt": "1",
            "beg": FETCH_START_DATE.replace("-", ""),
            "end": END_DATE.replace("-", ""),
            "lmt": "10000", "fields1": "f1,f2,f3,f4,f5,f6",
            "fields2": "f51,f52,f53,f54,f55,f56,f57,f58,f59,f60,f61",
        },
        headers={"User-Agent": HEADERS["User-Agent"], "Referer": "https://quote.eastmoney.com/"},
        timeout=30,
    )
    response.raise_for_status()
    payload = response.json()
    lines = (payload.get("data") or {}).get("klines")
    if not lines or payload.get("rc") not in (None, 0):
        raise RuntimeError("510500 未取得有效复权行情，未生成仓位")
    now = datetime.now(ZoneInfo("Asia/Shanghai"))
    result = {}
    for line in lines:
        fields = line.split(",")
        day, close = fields[0], to_number(fields[2])
        if not FETCH_START_DATE <= day <= END_DATE:
            continue
        # 当天15点前的ETF日线尚未完成，不作为收盘信号。
        if day == now.date().isoformat() and now.hour < 15:
            continue
        if close is None or not math.isfinite(close) or close <= 0:
            raise ValueError(f"510500 {day} 复权价格无效")
        if day in result:
            raise ValueError(f"510500 日期重复 {day}")
        result[day] = close
    if not result:
        raise RuntimeError("510500 无已完成的日线行情")
    return result


def strategy_positions(fund_rows, etf_prices, reference_rows):
    """返回日期到下一交易日目标及批注的映射，不读取未来数据。"""
    def by_date(rows):
        result = {}
        for row in rows:
            day = row["FSRQ"]
            if not OUTPUT_START_DATE <= day <= END_DATE:
                continue
            if day in result:
                raise ValueError(f"日期重复 {day}")
            result[day] = row
        return result

    fund, ref = by_date(fund_rows), by_date(reference_rows)
    common = sorted(set(fund) & set(ref) & set(etf_prices))
    if not common:
        raise ValueError("三只标的没有共同交易日，无法判断策略")
    # 允许尾部等待最新净值，禁止跳过中间缺失日而扭曲计时及涨跌。
    for label, dates in [("000406", fund), ("510500", etf_prices), ("006961", ref)]:
        inside = {d for d in dates if common[0] <= d <= common[-1]}
        if inside != set(common):
            raise ValueError(f"{label} 历史日期与其他标的不一致，请补齐中间缺失数据")
    if min(fund) != common[0]:
        raise ValueError("参考行情缺少起始日，无法从初始空仓重演策略")

    result = {
        d: (None, "当日参考数据尚未齐备，无法更新下一交易日目标，请补齐后重新运行。")
        for d in fund
    }
    index = [[], [], []]
    held = False
    after_drop = False
    until = -1
    pending = ""
    ma20_previous = None
    for i, day in enumerate(common):
        # 前一交易日的信号在本日净值执行，再读取本日数据判断下一交易日。
        if pending:
            held = pending.endswith("买")
            after_drop = pending == "跌卖"
            until = i + 6 if pending in ("涨买", "跌卖") else -1
            pending = ""
        raw = [fund[day].get("adjusted_return"), None, ref[day].get("adjusted_return")]
        if i:
            raw[1] = (etf_prices[day] / etf_prices[common[i - 1]] - 1) * 100
        for j in (0, 2):
            nav = to_number((fund if j == 0 else ref)[day].get("DWJZ"))
            if nav is None or not math.isfinite(nav) or nav <= 0:
                raise ValueError(f"{day} 基金净值无效")
        for j in range(3):
            if i == 0:
                index[j].append(1.0)
            else:
                if raw[j] is None or not math.isfinite(raw[j]) or raw[j] <= -100:
                    raise ValueError(f"{day} 第{j + 1}只标的缺少有效复权收益")
                index[j].append(index[j][-1] * (1 + raw[j] / 100))
        if i < 29:
            result[day] = ("空仓", f"共同交易日第{i + 1}日，未满30日，策略初始空仓。")
            continue

        def mean(j, window):
            return sum(index[j][-window:]) / window

        # 仅消除浮点尾差，使用12位小数比较，不使用Excel显示的两位收益。
        golden = [round(mean(j, fast) - mean(j, slow), 12) > 0
                  for j, (fast, slow) in enumerate(((5, 30), (5, 30), (10, 20)))]
        ma20 = mean(0, 20)
        # 与均线使用相同的复权序列，等于MA20时仍允许均线买入。
        below_ma20 = round(index[0][-1] - ma20, 12) < 0
        if ma20_previous is None:
            ma20_previous = sum(index[0][-21:-1]) / 20
        falling = round(ma20 - ma20_previous, 12) < 0
        ma20_previous = ma20
        daily = [round(v / 100, 12) if v is not None else 0 for v in raw]
        up = sum(v > t for v, t in zip(daily, (.005, .015, .002))) >= 2
        down = sum(v < -t for v, t in zip(daily, (.005, .015, .002))) >= 2
        timed = i < until
        f, e, b = golden
        if held:
            state = f"保护期第{7 - (until - i)}日" if timed else "普通持有"
            if down and (timed or falling):
                pending = "跌卖"
            elif not timed and (not f or not (e or b) or below_ma20):
                pending = "均卖"
        else:
            state = f"等待期第{7 - (until - i)}日" if timed else ("跌卖后等待已结束" if after_drop else "普通空仓")
            if not timed and not below_ma20 and f and ((e or b) if after_drop else (e and b)):
                pending = "恢复买" if after_drop else "均买"
            elif up:
                pending = "涨买"
        target = pending.endswith("买") if pending else held
        result[day] = (
            "持仓" if target else "空仓",
            f"本日净值成交后为{'持仓' if held else '空仓'}。{state}。"
            f"本日数据确认的信号为{pending or '无操作'}。"
            "本格为下一交易日按净值执行后的目标。",
        )
    return result


def load_local_data(directory):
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

    etf = {}
    for row in records("510500_open_adj_close_daily.xlsx"):
        value = to_number(row.get("Adj Close"))
        if value is None or not math.isfinite(value) or value <= 0:
            raise ValueError("本地510500复权收盘价无效")
        if row["_date"] in etf:
            raise ValueError("本地510500日期重复")
        etf[row["_date"]] = value
    return fund_records("fund_000406.xlsx"), etf, fund_records("fund_006961.xlsx")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--local-data", type=Path, help="从同目录的三份原始XLSX离线计算")
    parser.add_argument("--output", type=Path, default=Path(OUT_FILE), help="输出XLSX路径")
    args = parser.parse_args()
    if args.local_data:
        nav_rows, etf_prices, reference_rows = load_local_data(args.local_data)
    else:
        nav_rows = fetch_fund_nav()
        reference_rows = fetch_fund_nav("006961")
        etf_prices = fetch_etf_prices()
    count = save_xlsx(nav_rows, etf_prices, reference_rows, args.output)
    print(f"已保存 {args.output}")
    print(f"输出区间 {OUTPUT_START_DATE} 至 {END_DATE}，共 {count} 条记录")
    print("最右列为当日数据公布后的下一交易日目标，空仓为红字。数据未齐的行留空并附批注。")


if __name__ == "__main__":
    main()
