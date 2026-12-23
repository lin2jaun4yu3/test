"""Boundary and execution examples from the two uploaded strategy documents."""
import importlib.util
import unittest
import tempfile
from datetime import date, timedelta
from pathlib import Path
from openpyxl import load_workbook

SCRIPT = Path(__file__).resolve().parents[1] / '下载DIA基金（2025年开始取数）_单日双日策略.py'
spec = importlib.util.spec_from_file_location('dia_single_double', SCRIPT)
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)


def rows(prices, warm=None):
    warm = warm if warm is not None else [120]*30 + [100]*5
    days = []
    day = date(2024, 12, 31)
    while len(days) < len(warm):
        if day.weekday() < 5:
            days.insert(0, day)
        day -= timedelta(days=1)
    day = date(2025, 1, 2)
    for _ in prices:
        while day.weekday() > 4:
            day += timedelta(days=1)
        days.append(day)
        day += timedelta(days=1)
    return [dict(Date=d.isoformat(), Open=str(p), Close=str(p),
                 **{'Adj Open':str(p), 'Adj Close':str(p)}, _is_completed='1')
            for d,p in zip(days,warm+prices)]


def run(prices, double=False, warm=None, voo=None, live=False):
    dia = rows(prices, warm)
    benchmark = rows([100]*len(prices)) if voo is None else voo
    if live:
        dia[-1]['_is_completed'] = '0'
    result = m.strategy_signals(dia, benchmark, double)
    return [r for r in result if r['Date'] >= '2025-01-01']


class SingleDoubleTests(unittest.TestCase):
    def positions(self, prices, **kwargs):
        field = ('双日' if kwargs.get('double') else '单日') + '策略仓位'
        return [r[field] for r in run(prices, **kwargs)]

    def test_single_strict_and_inclusive_boundaries(self):
        for p, expected in [('101.5','空仓'), ('101.500000000001','持仓'),
                            ('104','持仓'), ('104.000000000001','空仓')]:
            with self.subTest(p=p):
                self.assertEqual(self.positions([p,p]), ['空仓',expected])

    def test_single_protection_and_no_restart_or_drop_stop(self):
        self.assertEqual(self.positions([102,100,102,90,90,90,90,90,90,90]),
                         ['空仓']+['持仓']*7+['空仓']*2)

    def test_single_ma_priority_and_prior_year_signal(self):
        self.assertEqual(self.positions([90,90], warm=[100]*34+[102]), ['持仓','空仓'])

    def test_single_reentry_without_wait(self):
        self.assertEqual(self.positions([102,90,90,90,90,90,90,90,91.8,90])[-2:],
                         ['空仓','持仓'])

    def test_two_day_boundaries_and_arithmetic_sum(self):
        cases = [('100.75','101.505625','空仓'),
                 ('100.75','101.505625001','持仓'),
                 ('102','104.04','持仓'), ('102','104.04000001','空仓')]
        for a,b,want in cases:
            with self.subTest(a=a,b=b):
                self.assertEqual(self.positions([a,b,b],double=True)[-1],want)

    def test_two_day_requires_same_direction(self):
        for p in ([102,102,102], [99,102,102]):
            self.assertEqual(self.positions(p,double=True),['空仓']*3)

    def test_double_protection_six_sessions(self):
        # Entry on day 3, protected closes days 3..8. Day 9 signals sale.
        self.assertEqual(self.positions([100.8,101.6064]+[101.6064]*8,double=True),
                         ['空仓']*2+['持仓']*7+['空仓'])

    def test_double_drop_overrides_protection_and_ma_exit(self):
        result=run([100.8,101.6064,100.590336,99.58443264,99],double=True)
        self.assertEqual(result[3]['双日策略次日操作'],'次日待卖出（跌幅卖出）')
        self.assertEqual(result[4]['双日策略仓位'],'空仓')

    def test_drop_boundary_strict_and_window_includes_pre_entry_day(self):
        golden=rows([100]*3,warm=[100]*34+[102])
        for p,want in [('98.505','继续持仓'),('98.504999999','次日待卖出（跌幅卖出）')]:
            result=run([p,p,p],double=True,warm=[100]*34+['99.5'],voo=golden)
            self.assertEqual(result[0]['双日策略次日操作'],want)

    def test_double_sell_no_wait_reentry_on_golden(self):
        result=run([99,98,98,98],double=True,warm=[100]*35,
                   voo=rows([110]*4,warm=[100]*34+[102]))
        self.assertEqual([r['双日策略仓位'] for r in result],['持仓','持仓','空仓','持仓'])

    def test_live_does_not_generate_signal_but_executes_prior_close(self):
        result=run([102,80],live=True)
        self.assertEqual(result[-1]['单日策略仓位'],'持仓')
        self.assertEqual(result[-1]['单日策略次日操作'],'待收盘确认（不生成信号）')

    def test_missing_voo_does_not_corrupt_single(self):
        dia=rows([102,102,102])
        voo=rows([100]*3)
        del voo[-2]
        issues=[]
        result=m.add_strategy_position_status(dia,voo,issues)
        self.assertEqual(result[0]['双日策略仓位'],'待核对')
        self.assertEqual(result[0]['单日策略仓位'],'持仓')
        self.assertTrue(issues)

    def test_double_fee_cash_and_close_valuation(self):
        result=run([99,98,98],double=True,warm=[100]*35,
                   voo=rows([110]*3,warm=[100]*34+[102]))
        expected=98/99/(1+0.00005)*(1-0.00005)
        self.assertAlmostEqual(float(result[-1]['双日策略净值']),expected)
        self.assertEqual(result[-1]['双日策略仓位'],'空仓')

    def test_unrounded_prices_and_workbook(self):
        dia=rows(['101.500000000001','101.500000000001'])
        for row in dia[-2:]:
            row['_adj_close_raw']=row['Adj Close']
            row['Adj Close']='101.50'
        result=m.add_strategy_position_status(dia,rows([100]*2))
        result=m.add_adjusted_ma_status(result)
        self.assertEqual(result[0]['单日策略仓位'],'持仓')
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'DIA.xlsx'
            m.write_xlsx([r for r in result if r['Date']>='2025-01-01'],path)
            book=load_workbook(path)
            try:
                self.assertEqual([c.value for c in book.active[1]],m.XLSX_FIELDNAMES)
                self.assertEqual(book.active['K2'].data_type,'n')
                self.assertEqual(book.active['H3'].font.color.rgb,'FFFF0000')
            finally:
                book.close()

    def test_cross_year_keeps_protection_state(self):
        # A late-December gain entry remains protected into January.
        result=run([100]*258+[100.8,101.6064]+[101.6064]*9,double=True)
        self.assertGreaterEqual(result[-1]['Date'], '2026-01-01')
        self.assertEqual([r['双日策略仓位'] for r in result[-11:]],
                         ['空仓']*2+['持仓']*7+['空仓']*2)

    def test_original_daily_adjusted_prices_required(self):
        from datetime import datetime, timezone
        payload={'chart':{'result':[{
            'meta':{'exchangeTimezoneName':'America/New_York'},
            'timestamp':[1735830000],
            'indicators':{'quote':[{'open':[100], 'close':[101]}]}
        }]}}
        with self.assertRaisesRegex(ValueError,'复权收盘价'):
            m.build_rows(payload,date(2025,1,3),now=datetime(2025,1,4,tzinfo=timezone.utc))
        payload['chart']['result'][0]['indicators']['adjclose']=[{'adjclose':[100.123456789]}]
        built=m.build_rows(payload,date(2025,1,3),now=datetime(2025,1,4,tzinfo=timezone.utc))
        self.assertEqual(built[0]['_adj_close_raw'],'100.123456789')
        self.assertEqual(built[0]['_is_completed'],'1')

    def test_duplicate_and_short_history(self):
        with self.assertRaisesRegex(ValueError,'预热'):
            m.strategy_signals(rows([100],warm=[]),[],False)
        dia=rows([100])
        with self.assertRaisesRegex(ValueError,'重复'):
            m.strategy_signals(dia+[dia[-1]],[],False)


if __name__=='__main__':
    unittest.main()
