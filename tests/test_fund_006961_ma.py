"""006961 复权均线及 XLSX 最后一列的离线回归测试。"""
import importlib.util
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook


SCRIPT = Path(__file__).resolve().parents[1] / '下载006961（2020年开始取数）.py'
spec = importlib.util.spec_from_file_location('fund_006961', SCRIPT)
fund = importlib.util.module_from_spec(spec)
spec.loader.exec_module(fund)


def make_rows(prices, start=date(2025, 1, 1)):
    rows = [
        {'FSRQ': (start + timedelta(days=i)).isoformat(), 'DWJZ': str(price)}
        for i, price in enumerate(prices)
    ]
    return list(reversed(rows))


class MovingAverageTests(unittest.TestCase):
    def test_short_average_above_long_despite_latest_price_below(self):
        rows = fund.enrich_rows(make_rows([1] * 25 + [2] * 4 + [1]))
        self.assertEqual(rows[0]['ma5_ma30_status'], '金叉状态')
        self.assertTrue(all(row['ma5_ma30_status'] == '数据不足' for row in rows[1:]))

    def test_short_average_below_long_despite_latest_price_above(self):
        rows = fund.enrich_rows(make_rows([2] * 25 + [1] * 4 + [2]))
        self.assertEqual(rows[0]['ma5_ma30_status'], '死叉')

    def test_equal_averages_are_not_bullish(self):
        rows = fund.enrich_rows(make_rows([1] * 30))
        self.assertEqual(rows[0]['ma5_ma30_status'], '死叉')

    def test_cash_dividend_is_included_in_moving_averages(self):
        rows = make_rows([1] * 29 + [0.95])
        rows[0]['FHFCZ'] = '0.10'
        result = fund.enrich_rows(rows)
        self.assertAlmostEqual(result[0]['adjusted_return'], 5)
        self.assertEqual(result[0]['ma5_ma30_status'], '金叉状态')

    def test_export_uses_warmup_rows_and_colors_only_bearish_cells(self):
        bullish = make_rows([1] * 25 + [2] * 4 + [1])
        bearish = make_rows([2] * 25 + [1] * 4 + [2])
        for source, expected in [(bullish, '金叉状态'), (bearish, '死叉')]:
            with self.subTest(expected=expected), tempfile.TemporaryDirectory() as folder:
                target = Path(folder) / 'fund.xlsx'
                with patch.object(fund, 'OUT_FILE', target), patch.object(
                    fund, 'OUTPUT_START_DATE', source[0]['FSRQ']
                ):
                    self.assertEqual(fund.save_xlsx(source), 1)
                workbook = load_workbook(target)
                try:
                    sheet = workbook.active
                    self.assertEqual((sheet.max_row, sheet.max_column), (2, 7))
                    self.assertEqual(sheet['G1'].value, '5日/30日均线状态')
                    self.assertEqual(sheet['G2'].value, expected)
                    self.assertEqual(sheet['A2'].value, source[0]['FSRQ'])
                    self.assertEqual(sheet['B2'].value, float(source[0]['DWJZ']))
                    color = sheet['G2'].font.color
                    is_red = color is not None and color.type == 'rgb' and color.rgb == 'FFFF0000'
                    self.assertEqual(is_red, expected == '死叉')
                finally:
                    workbook.close()


if __name__ == '__main__':
    unittest.main()
