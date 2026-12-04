import re
from datetime import date

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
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


def fetch_fund_nav():
    all_rows = []

    for page_index in range(1, 201):
        url = (
            "https://api.fund.eastmoney.com/f10/lsjz"
            f"?fundCode={FUND_CODE}"
            f"&pageIndex={page_index}"
            f"&pageSize=20"
            f"&startDate={FETCH_START_DATE}"
            f"&endDate={END_DATE}"
        )

        resp = requests.get(url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        data = resp.json()

        rows = data.get("Data", {}).get("LSJZList", [])
        if not rows:
            break

        all_rows.extend(rows)
        if len(rows) < 20:
            break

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
    dividend_text = str(row.get("FHFCZ") or row.get("FHSP") or "")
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
    enriched_rows = []

    # 数据按日期倒序排列，因此当前行的下一条记录就是上一交易日。
    for index, row in enumerate(rows):
        previous_row = rows[index + 1] if index + 1 < len(rows) else None
        enriched_row = dict(row)
        enriched_row["adjusted_return"] = adjusted_daily_return(row, previous_row)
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
            row["ma20_status"] = "金叉状态" if row["adjusted_nav"] >= ma20 else "死叉"

    return list(reversed(chronological_rows))


def save_xlsx(rows):
    enriched_rows = enrich_rows(rows)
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
            ]
        )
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

    workbook.save(OUT_FILE)
    return len(output_rows)


if __name__ == "__main__":
    nav_rows = fetch_fund_nav()
    output_count = save_xlsx(nav_rows)

    print(f"已保存：{OUT_FILE}")
    print(f"XLSX输出区间：{OUTPUT_START_DATE} 至 {END_DATE}")
    print(f"均线预热取数起始：{FETCH_START_DATE}")
    print(f"输出记录数：{output_count}")

    output_rows = [
        row for row in nav_rows
        if row.get("FSRQ", "") >= OUTPUT_START_DATE
    ]
    if output_rows:
        print(f"最新日期：{output_rows[0].get('FSRQ')}")
        print(f"最早日期：{output_rows[-1].get('FSRQ')}")
