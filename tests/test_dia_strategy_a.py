import importlib.util
from datetime import date, timedelta, datetime
from pathlib import Path
import tempfile
import unittest

from openpyxl import load_workbook

SCRIPT = Path(__file__).resolve().parents[1] / '下载DIA基金（2025年开始取数）_方案A.py'
spec = importlib.util.spec_from_file_location('dia_export', SCRIPT)
dia = importlib.util.module_from_spec(spec)
spec.loader.exec_module(dia)


def make_rows(prices, warmup=None, live=False):
    warmup = warmup if warmup is not None else [120] * 30 + [100] * 5
    days = []
    day = date(2024, 12, 31)
    while len(days) < len(warmup):
        if day.weekday() < 5:
            days.insert(0, day)
        day -= timedelta(days=1)
    day = date(2025, 1, 2)
    for _ in prices:
        while day.weekday() > 4:
            day += timedelta(days=1)
        days.append(day)
        day += timedelta(days=1)
    rows = [dict(Date=day.isoformat(), Open=str(p), Close=str(p),
                 **{'Adj Open': str(p), 'Adj Close': str(p)},
                 _is_completed='1')
            for day, p in zip(days, warmup + prices)]
    if live:
        rows[-1]['_is_completed'] = '0'
    return rows


class StrategyTests(unittest.TestCase):
    def positions(self, rows):
        return list(dia.strategy_a_positions(rows).values())

    def test_strict_lower_limit_and_inclusive_upper_limit(self):
        for price, expected in [(101.5, '空仓'), (101.51, '持仓'),
                                (104, '持仓'), (104.01, '空仓')]:
            with self.subTest(price=price):
                p = self.positions(make_rows([price, price]))
                self.assertEqual(p, ['空仓', expected])

    def test_six_day_protection_no_drop_exit_and_no_reset(self):
        # Buy on day 2. A new +2% close on day 3 must not restart protection.
        rows = make_rows([102, 100, 102, 90, 90, 90, 90, 90, 90, 90])
        self.assertEqual(self.positions(rows),
                         ['空仓'] + ['持仓'] * 7 + ['空仓'] * 2)

    def test_ma_entry_priority_and_immediate_next_close_exit(self):
        # The prior-year close satisfies both MA and +2% gain conditions.
        warm = [100] * 34 + [102]
        p = self.positions(make_rows([90, 90], warmup=warm))
        self.assertEqual(p, ['持仓', '空仓'])

    def test_reentry_without_waiting_period(self):
        # Sell on day 9; its +2% close permits reentry on day 10.
        rows = make_rows([102, 90, 90, 90, 90, 90, 90, 90, 91.8, 90])
        self.assertEqual(self.positions(rows)[-2:], ['空仓', '持仓'])

    def test_intraday_rows_only_execute_previous_close(self):
        self.assertEqual(self.positions(make_rows([102], live=True)), ['空仓'])
        self.assertEqual(self.positions(make_rows([102, 80], live=True)),
                         ['空仓', '持仓'])

    def test_missing_history_and_duplicate_dates_fail(self):
        with self.assertRaisesRegex(ValueError, '预热'):
            dia.strategy_a_positions(make_rows([100], warmup=[]))
        rows = make_rows([100])
        with self.assertRaisesRegex(ValueError, '重复'):
            dia.strategy_a_positions(rows + [rows[-1]])

    def test_workbook_has_one_extra_column_and_red_flat_cells(self):
        rows = make_rows([102, 100, 102, 90, 90, 90, 90, 90, 90, 90])
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / 'new.xlsx'
            dia.write_xlsx(list(reversed(rows)), target)
            new = load_workbook(target)
            try:
                sheet = new.active
                self.assertEqual((sheet.max_row, sheet.max_column), (11, 8))
                self.assertEqual([c.value for c in sheet[1]], [
                    'Date', 'Open', 'Adj Open', 'Close', 'Adj Close',
                    '复权日收益率', '5日/30日均线状态', '方案A仓位',
                ])
                expected_positions = list(reversed(self.positions(rows)))
                self.assertEqual([r[7].value for r in list(sheet)[1:]], expected_positions)
                for cells, source in zip(sheet.iter_rows(min_row=2), reversed(rows[-10:])):
                    self.assertEqual(cells[0].value.date(), date.fromisoformat(source['Date']))
                    self.assertEqual(cells[0].number_format, 'yyyy-mm-dd')
                    for cell in cells[1:6]:
                        self.assertEqual(cell.number_format, '0.00')
                    self.assertEqual([c.value for c in cells[1:5]], [float(source[k]) for k in (
                        'Open', 'Adj Open', 'Close', 'Adj Close')])
                    cell = cells[7]
                    self.assertIn(cell.value, ['持仓', '空仓'])
                    color = cell.font.color
                    red = color is not None and color.type == 'rgb' and color.rgb == 'FFFF0000'
                    self.assertEqual(red, cell.value == '空仓')
            finally:
                new.close()

    def test_build_rows_marks_minute_update_incomplete(self):
        from zoneinfo import ZoneInfo
        tz = ZoneInfo('America/New_York')
        stamp = lambda day, hour: int(datetime(2025, 1, day, hour, tzinfo=tz).timestamp())
        payload = {'chart': {'result': [{
            'meta': {'exchangeTimezoneName': 'America/New_York',
                     'regularMarketTime': stamp(3, 12),
                     'currentTradingPeriod': {'regular': {'start': stamp(3, 9), 'end': stamp(3, 16)}}},
            'timestamp': [stamp(2, 10), stamp(3, 10)],
            'indicators': {'quote': [{'open': [100, 102], 'close': [100, 102]}],
                           'adjclose': [{'adjclose': [100, 102]}]},
        }]}}
        realtime = {'chart': {'result': [{
            'meta': {'exchangeTimezoneName': 'America/New_York'},
            'timestamp': [stamp(3, 10), stamp(3, 12)],
            'indicators': {'quote': [{'open': [102, 103], 'close': [102, 104]}]},
        }]}}
        rows = dia.build_rows(payload, date(2025, 1, 3), realtime_payload=realtime)
        self.assertEqual([(r['Date'], r['_is_completed']) for r in rows],
                         [('2025-01-03', '0'), ('2025-01-02', '1')])


if __name__ == '__main__':
    unittest.main()
