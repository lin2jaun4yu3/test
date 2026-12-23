import importlib.util
from pathlib import Path
from datetime import date,timedelta
import unittest
import tempfile
from openpyxl import load_workbook

SCRIPT = Path(__file__).resolve().parents[1] / '下载DIA基金（2025年开始取数）_方案A_B.py'
spec=importlib.util.spec_from_file_location('new_dia',SCRIPT)
dia=importlib.util.module_from_spec(spec);spec.loader.exec_module(dia)

def fixture(prices,voo_warm=None,voo_prices=None,dia_warm=None):
    warm=dia_warm or [100]*35
    vw=voo_warm or [120]*30+[100]*5
    dates=[];day=date(2024,12,31)
    while len(dates)<35:
        if day.weekday()<5:dates.insert(0,day)
        day-=timedelta(days=1)
    day=date(2025,1,2)
    for _ in prices:
        while day.weekday()>4:day+=timedelta(days=1)
        dates.append(day);day+=timedelta(days=1)
    def pack(values):
        return [dict(Date=d.isoformat(),Open=str(v),Close=str(v),_is_completed='1',**{'Adj Open':str(v),'Adj Close':str(v)})for d,v in zip(dates,values)]
    return pack(warm+prices),pack(vw+(voo_prices or [100]*len(prices)))

def positions(a,b):return list(dia.strategy_b_positions(a,b).values())

class StrategyBTests(unittest.TestCase):
    def test_thresholds_and_same_direction(self):
        for prices,expected in [([100.5,101.505,101.505],'空仓'),([100.5,101.506,101.506],'持仓'),([101,104.03,104.03],'持仓'),([101,104.031,104.031],'空仓'),([104,102.96,102.96],'空仓'),([100,102,102],'空仓')]:
            with self.subTest(prices=prices):
                a,b=fixture(prices)
                self.assertEqual(positions(a,b)[-1],expected)
    def test_six_protected_closes_then_exit(self):
        a,b=fixture([101,102.01]+[102.01]*10)
        self.assertEqual(positions(a,b),['空仓']*2+['持仓']*7+['空仓']*3)
    def test_drop_overrides_protection(self):
        a,b=fixture([101,102.01,100,98,98])
        self.assertEqual(positions(a,b),['空仓']*2+['持仓']*2+['空仓'])
    def test_drop_strict_boundary_and_golden_reentry(self):
        for last,expected in [(98.505,'持仓'),(98.504,'空仓')]:
            a,b=fixture([99.5,last,last,last],voo_warm=[100]*34+[102],voo_prices=[102]*4)
            p=positions(a,b)
            self.assertEqual(p[2],expected)
            if expected=='空仓':self.assertEqual(p[3],'持仓')
    def test_ma_priority_has_no_protection(self):
        a,b=fixture([102.01,102.01],voo_warm=[100]*34+[102],voo_prices=[80,80],dia_warm=[100]*33+[101,102.01])
        self.assertEqual(positions(a,b),['持仓','空仓'])
    def test_intraday_uses_only_previous_close(self):
        a,b=fixture([101,102.01,10]);a[-1]['_is_completed']='0'
        self.assertEqual(positions(a,b[:-1]),['空仓','空仓','持仓'])
    def test_missing_duplicate_and_insufficient_history(self):
        a,b=fixture([100,100])
        for x,y in [(a,b[:-1]),(a+a[-1:],b),(a,b+b[-1:]),(a[-2:],b[-2:])]:
            with self.subTest(x=len(x),y=len(y)),self.assertRaises(ValueError):dia.strategy_b_positions(x,y)
    def test_workbook_extra_column_and_colors(self):
        a,b=fixture([101,102.01,100,98,98])
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        file = Path(temp.name) / 'positions.xlsx'
        dia.write_xlsx(list(reversed(a)),file,list(reversed(b)))
        wb=load_workbook(file);ws=wb.active
        self.assertEqual(ws.max_column,9)
        self.assertEqual([c.value for c in ws[1]][-2:],['单日策略次日操作','双日策略次日操作'])
        self.assertEqual([c.value for c in ws['I']][1:],list(reversed(list(dia.strategy_b_next_actions(a,b).values()))))
        for row in ws.iter_rows(min_row=2,min_col=8,max_col=9):
            for c in row:
                red=c.font.color is not None and c.font.color.type=='rgb' and c.font.color.rgb=='FFFF0000'
                self.assertEqual(red,'次日待买入' in c.value or '次日待卖出' in c.value)
        wb.close()

if __name__=='__main__':unittest.main()
