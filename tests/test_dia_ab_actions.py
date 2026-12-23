"""Next-session instructions in the last two columns of the uploaded A/B script."""
import tempfile
import unittest
from pathlib import Path
from datetime import date, datetime, timezone
from openpyxl import load_workbook
from test_dia_strategy_b import dia, fixture


class NextSessionActionTests(unittest.TestCase):
    def test_close_signal_and_next_open_have_separate_dates(self):
        a,b=fixture([101,102.6],dia_warm=[120]*30+[100]*5)
        for actions,positions in [
            (dia.strategy_a_next_actions(a),dia.strategy_a_positions(a)),
            (dia.strategy_b_next_actions(a,b),dia.strategy_b_positions(a,b)),
        ]:
            self.assertEqual(list(positions.values())[-1],'空仓')
            self.assertEqual(list(actions.values())[-1],'次日待买入（涨幅买入）')
        aa,bb=fixture([101,102.6,102.6],dia_warm=[120]*30+[100]*5)
        self.assertEqual(list(dia.strategy_a_positions(aa).values())[-1],'持仓')
        self.assertEqual(list(dia.strategy_b_positions(aa,bb).values())[-1],'持仓')
        # Future observations must not revise historical instructions.
        for short,long in [(dia.strategy_a_next_actions(a),dia.strategy_a_next_actions(aa)),
                           (dia.strategy_b_next_actions(a,b),dia.strategy_b_next_actions(aa,bb))]:
            self.assertEqual(short,{day:long[day] for day in short})

    def test_protection_expiry_and_sell_day_reentry(self):
        a,b=fixture([102,90,90,90,90,90,90,90,91.8,90],dia_warm=[120]*30+[100]*5)
        act=list(dia.strategy_a_next_actions(a).values())
        self.assertEqual(act[1:7],['继续持仓']*6)
        self.assertEqual(act[7],'次日待卖出（均线卖出）')
        self.assertEqual(act[8],'次日待买入（涨幅买入）')
        a,b=fixture([101,102.01]+[102.01]*10)
        act=list(dia.strategy_b_next_actions(a,b).values())
        self.assertEqual(act[2:8],['继续持仓']*6)
        self.assertEqual(act[8],'次日待卖出（均线卖出）')

    def test_double_drop_exit_priority_and_single_has_no_drop_exit(self):
        a,b=fixture([101,102.01,100,98,98],dia_warm=[120]*30+[100]*5)
        self.assertEqual(list(dia.strategy_b_next_actions(a,b).values())[3],
                         '次日待卖出（跌幅卖出）')
        single,_=fixture([102,100,98],dia_warm=[120]*30+[100]*5)
        self.assertEqual(list(dia.strategy_a_next_actions(single).values())[-1],'继续持仓')

    def test_intraday_waits_but_executes_previous_signal(self):
        a,b=fixture([101,102.6,10],dia_warm=[120]*30+[100]*5)
        a[-1]['_is_completed']='0'
        for actions,positions in [
            (dia.strategy_a_next_actions(a),dia.strategy_a_positions(a)),
            (dia.strategy_b_next_actions(a,b[:-1]),dia.strategy_b_positions(a,b[:-1])),
        ]:
            self.assertEqual(list(actions.values())[-1],'待收盘确认（不生成信号）')
            self.assertEqual(list(positions.values())[-1],'持仓')

    def test_ma_entry_priority_and_no_protection(self):
        a,b=fixture([90,90],dia_warm=[100]*34+[102],
                    voo_warm=[100]*34+[102],voo_prices=[80,80])
        self.assertEqual(list(dia.strategy_a_next_actions(a).values())[0],
                         '次日待卖出（均线卖出）')
        self.assertEqual(list(dia.strategy_b_next_actions(a,b).values())[0],
                         '次日待卖出（均线卖出）')

    def test_thresholds_compare_raw_prices(self):
        a,b=fixture([101.5],dia_warm=[120]*30+[100]*5)
        self.assertEqual(list(dia.strategy_a_next_actions(a).values())[-1],'继续空仓')
        a[-1]['_adj_close_raw']='101.500000000001'
        self.assertEqual(list(dia.strategy_a_next_actions(a).values())[-1],
                         '次日待买入（涨幅买入）')
        a,b=fixture([100.75,101.505625])
        self.assertEqual(list(dia.strategy_b_next_actions(a,b).values())[-1],'继续空仓')
        a[-1]['_adj_close_raw']='101.505625000001'
        self.assertEqual(list(dia.strategy_b_next_actions(a,b).values())[-1],
                         '次日待买入（涨幅买入）')

    def test_clock_after_close_with_155959_last_trade(self):
        from zoneinfo import ZoneInfo
        tz=ZoneInfo('America/New_York')
        stamp=lambda h,m,s=0:int(datetime(2025,1,3,h,m,s,tzinfo=tz).timestamp())
        payload={'chart':{'result':[{
            'meta':{'exchangeTimezoneName':'America/New_York',
                    'regularMarketTime':stamp(15,59,59),
                    'currentTradingPeriod':{'regular':{'start':stamp(9,30),'end':stamp(16,0)}}},
            'timestamp':[stamp(9,30)],
            'indicators':{'quote':[{'open':[100],'close':[101]}],
                          'adjclose':[{'adjclose':[100.123456]}]},
        }]}}
        rows=dia.build_rows(payload,date(2025,1,3),now=datetime(2025,1,3,21,1,tzinfo=timezone.utc))
        self.assertEqual(rows[0]['_is_completed'],'1')
        self.assertEqual(rows[0]['_adj_close_raw'],'100.123456')
        self.assertEqual(rows[0]['Adj Close'],'100.12')
        self.assertEqual(dia.build_rows(payload,date(2025,1,3),
                         now=datetime(2025,1,3,20,59,tzinfo=timezone.utc)),[])

    def test_workbook_remains_nine_columns_actions_are_red(self):
        a,b=fixture([101,102.6],dia_warm=[120]*30+[100]*5)
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'DIA.xlsx'
            # Check sorting even when input is ascending.
            dia.write_xlsx(a,path,b)
            book=load_workbook(path)
            try:
                sheet=book.active
                self.assertEqual(sheet.max_column,9)
                self.assertEqual([c.value for c in sheet[1]],[
                    'Date','Open','Adj Open','Close','Adj Close','复权日收益率',
                    '5日/30日均线状态','单日策略次日操作','双日策略次日操作'])
                for col in (8,9):
                    self.assertEqual(sheet.cell(2,col).value,'次日待买入（涨幅买入）')
                    self.assertEqual(sheet.cell(2,col).font.color.rgb,'FFFF0000')
                    self.assertEqual(sheet.cell(3,col).value,'继续空仓')
                self.assertGreater(sheet['A2'].value,sheet['A3'].value)
                self.assertEqual(sheet['B2'].number_format,'0.00')
                self.assertEqual(sheet['A2'].number_format,'yyyy-mm-dd')
                self.assertIsNone(sheet.auto_filter.ref)
            finally:
                book.close()

if __name__=='__main__':
    unittest.main()
