"""离线回归，覆盖策略口径、收盘/盘中、网络恢复与安全导出。"""
import copy, importlib.util, io, json, random, sys, tempfile, time, unittest
from contextlib import redirect_stderr, redirect_stdout
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal
from fractions import Fraction
from pathlib import Path
from unittest.mock import patch
import urllib.error
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parents[1]
def module(name,path):
    spec=importlib.util.spec_from_file_location(name,path)
    m=importlib.util.module_from_spec(spec);sys.modules[name]=m;spec.loader.exec_module(m);return m
m=module('fndx_intraday_export',ROOT/'下载FNDX基金（2025年开始取数）_策略仓位.py')


def records(prices,start=date(2024,11,1)):
    day=start;rows=[]
    for value in prices:
        while day.weekday()>4:day+=timedelta(days=1)
        text=str(value)
        rows.append({'Date':day.isoformat(),'Open':text,'Adj Open':text,'Close':text,'Adj Close':text,
            '_adj_close_raw':text,'_is_completed':'1','复权日收益率':'0.00'})
        day+=timedelta(days=1)
    return rows

def scenario(tail):
    warm=[];d=date(2024,11,1)
    while d<date(2025,1,1):
        if d.weekday()<5:warm.append(d)
        d+=timedelta(days=1)
    n=len(warm)
    f=[Decimal(160)-Decimal(i)/2 for i in range(n)]+[Decimal(str(x)) for x in tail]
    # Last two warm-up prices needed by the first output day's rolling return.
    f[n-2:n]=[Decimal(100),Decimal(102)]
    peers=[Decimal(200)-Decimal(i)/2 for i in range(len(f))]
    return [records(f),records(peers),records(peers)]


def generated(seed,n=900):
    rng=random.Random(seed);out=[]
    for sym in range(3):
        p=Decimal(100);prices=[]
        for i in range(n):
            p=(p*(1+Decimal(rng.randrange(-450,451))/10000)).quantize(Decimal('.000001'))
            prices.append(p)
        out.append(records(prices))
    return out

class StrategyTests(unittest.TestCase):
    def test_exact_four_percent_arithmetic_cap(self):
        data=scenario(['104.04'])
        new=m.calculate_strategy_status(*data,two_day=True)[0]
        self.assertEqual(new[m.SIGNAL_FIELD],m.SIGNAL_DESCRIPTIONS['BUY_GAIN'])
        self.assertGreater(Fraction(10404,10000)-1,Fraction(4,100))
    def test_exact_one_point_five_does_not_buy(self):
        data=scenario(['101.49']) # 2% + (-0.5%) = 1.5%, strict threshold.
        self.assertEqual(m.calculate_strategy_status(*data,two_day=True)[0][m.SIGNAL_FIELD],'继续空仓')
    def test_mixed_sign_two_days_allowed(self):
        data=scenario(['101.592']) # +2%, -0.4% = +1.6%.
        self.assertEqual(m.calculate_strategy_status(*data,two_day=True)[0][m.SIGNAL_FIELD],m.SIGNAL_DESCRIPTIONS['BUY_GAIN'])
    def test_gain_buy_protection_six_sessions(self):
        data=scenario(['104.04','104.04','104.04','104.04','104.04','104.04','104.04','104.04','104.04'])
        rows=sorted(m.calculate_strategy_status(*data,two_day=True),key=lambda r:r['Date'])
        self.assertEqual(rows[0][m.POSITION_FIELD],'空仓')
        for r in rows[1:7]:self.assertEqual(r[m.SIGNAL_FIELD],'继续持仓')
        self.assertEqual(rows[7][m.SIGNAL_FIELD],m.SIGNAL_DESCRIPTIONS['SELL_MA'])
        self.assertEqual(rows[8][m.POSITION_FIELD],'空仓')
    def test_drop_can_sell_inside_protection(self):
        data=scenario(['104.04','100','100'])
        rows=sorted(m.calculate_strategy_status(*data,two_day=True),key=lambda r:r['Date'])
        self.assertEqual(rows[1][m.POSITION_FIELD],'持仓')
        self.assertEqual(rows[1][m.SIGNAL_FIELD],m.SIGNAL_DESCRIPTIONS['SELL_DROP'])
        self.assertEqual(rows[2][m.POSITION_FIELD],'空仓')
    def test_shared_preparation_once_and_inputs_unchanged(self):
        data=generated(99,300);backup=copy.deepcopy(data)
        with patch.object(m,'prepare_market',wraps=m.prepare_market) as prep:
            out=m.add_strategy_position_status(*data)
        self.assertEqual(prep.call_count,1);self.assertEqual(data,backup)
        self.assertTrue(all(m.SINGLE_ACTION_FIELD in r and m.TWO_DAY_ACTION_FIELD in r for r in out))
    def test_live_suffix_and_today_position_only_uses_yesterday(self):
        data=scenario(['104.04','104.04'])
        for r in data:r[-1]['_is_completed']='0'
        out=m.add_strategy_position_status(*data)
        self.assertEqual(out[0]['_two_day_position'],'持仓')
        self.assertTrue(out[0][m.TWO_DAY_ACTION_FIELD].endswith(m.PREVIEW_SUFFIX))
        self.assertFalse(out[1][m.TWO_DAY_ACTION_FIELD].endswith(m.PREVIEW_SUFFIX))
    def test_any_symbol_live_marks_preview(self):
        data=scenario(['104.04'])
        data[1][-1]['_is_completed']='0'
        row=m.add_strategy_position_status(*data)[0]
        self.assertTrue(row[m.SINGLE_ACTION_FIELD].endswith(m.PREVIEW_SUFFIX))
    def test_duplicate_missing_and_invalid_prices_rejected(self):
        for kind in ['duplicate','missing','nan','zero']:
            with self.subTest(kind=kind):
                data=scenario(['104.04'])
                if kind=='duplicate':data[1].append(dict(data[1][-1]))
                if kind=='missing':data[1].pop()
                if kind=='nan':data[0][-1]['_adj_close_raw']='NaN'
                if kind=='zero':data[0][-1]['_adj_close_raw']='0'
                with self.assertRaises(RuntimeError):m.add_strategy_position_status(*data)
    def test_provisional_history_rejected(self):
        data=scenario(['104.04','104.04'])
        data[0][-2]['_is_completed']='0'
        with self.assertRaisesRegex(RuntimeError,'历史中'):m.add_strategy_position_status(*data)
    def test_prefix_does_not_look_ahead(self):
        data=generated(17,300)
        full=m.add_strategy_position_status(*data)
        partial=m.add_strategy_position_status(*[r[:200] for r in data])
        cutoff=partial[0]['Date']
        self.assertEqual([r for r in full if r['Date']<=cutoff],partial)

class NetworkTests(unittest.TestCase):
    def fetch(self):return m.fetch_yahoo_chart('FNDX',date(2025,1,1),date(2025,1,3))
    def payload(self):return io.BytesIO(json.dumps({'chart':{'result':[{}],'error':None}}).encode())
    def test_url_error_retries_then_succeeds(self):
        with patch.object(m.urllib.request,'urlopen',side_effect=[urllib.error.URLError('temporary'),self.payload()]) as req,patch.object(m.clock,'sleep') as sleep,redirect_stderr(io.StringIO()):
            self.fetch();self.assertEqual(req.call_count,2);sleep.assert_called_once()
    def test_rate_limit_retry_after(self):
        error=urllib.error.HTTPError('https://example',429,'limit',{'Retry-After':'0'},None)
        with patch.object(m.urllib.request,'urlopen',side_effect=[error,self.payload()]),patch.object(m.clock,'sleep') as sleep,redirect_stderr(io.StringIO()):
            self.fetch();sleep.assert_called_once_with(0)
    def test_http_403_not_retried(self):
        error=urllib.error.HTTPError('https://example',403,'denied',{},None)
        with patch.object(m.urllib.request,'urlopen',side_effect=error) as req:
            with self.assertRaisesRegex(RuntimeError,'403'):self.fetch()
            self.assertEqual(req.call_count,1)
    def test_maximum_attempts(self):
        with patch.object(m.urllib.request,'urlopen',side_effect=TimeoutError('timeout')) as req,patch.object(m.clock,'sleep'),redirect_stderr(io.StringIO()):
            with self.assertRaisesRegex(RuntimeError,'3次'):self.fetch()
            self.assertEqual(req.call_count,3)
    def test_timezone_missing_produces_actionable_error(self):
        with patch.object(m,'ZoneInfo',side_effect=m.ZoneInfoNotFoundError('missing')):
            with self.assertRaisesRegex(RuntimeError,'tzdata'):m.exchange_timezone({})

class ExportTests(unittest.TestCase):
    def test_real_xlsx_cells_colors_dates_and_preview(self):
        with tempfile.TemporaryDirectory(dir=None) as folder:
            out=Path(folder)/'out.xlsx'
            data=scenario(['104.04']);rows=m.add_strategy_position_status(*data)
            rows[0][m.SINGLE_ACTION_FIELD]='次日待买入（涨幅买入）'+m.PREVIEW_SUFFIX
            rows[0][m.TWO_DAY_ACTION_FIELD]='继续空仓'+m.PREVIEW_SUFFIX
            rows.append(dict(rows[0],Date='2024-12-31'))
            m.write_xlsx(rows,out)
            w=load_workbook(out);s=w.active
            self.assertEqual(s.max_column,8);self.assertEqual(s.max_row,2)
            self.assertEqual(s.freeze_panes,'A2');self.assertIsNone(s.auto_filter.ref)
            for cell in s[2][1:6]:self.assertIsInstance(cell.value,(int,float))
            self.assertEqual(s['G2'].font.color.rgb,'FFFF0000')
            self.assertEqual(s['H2'].font.color.rgb,'FF996600')
            self.assertTrue(s['G2'].alignment.wrap_text)
            self.assertTrue(all(c.comment is None for row in s for c in row));w.close()
            self.assertFalse(list(Path(folder).glob('.fndx_*')))
    def test_failed_write_preserves_old_file(self):
        with tempfile.TemporaryDirectory(dir=None) as folder:
            out=Path(folder)/'out.xlsx';out.write_bytes(b'previous workbook')
            with patch.object(m,'build_sheet_xml',side_effect=RuntimeError('failed')):
                with self.assertRaises(RuntimeError):m.write_xlsx([],out)
            self.assertEqual(out.read_bytes(),b'previous workbook')
            self.assertFalse(list(Path(folder).glob('.fndx_*')))
    def test_replace_permission_error_preserves_old_file(self):
        with tempfile.TemporaryDirectory(dir=None) as folder:
            out=Path(folder)/'out.xlsx';out.write_bytes(b'previous workbook')
            with patch.object(m.os,'replace',side_effect=PermissionError('Excel holds file')):
                with self.assertRaises(PermissionError):m.write_xlsx([],out)
            self.assertEqual(out.read_bytes(),b'previous workbook')
            self.assertFalse(list(Path(folder).glob('.fndx_*')))

class MainTests(unittest.TestCase):
    def test_fetches_three_symbols_and_returns_success(self):
        data=scenario(['104.04']);lookup=dict(zip(['FNDX','DIA','VOO'],data))
        with patch.object(m.sys,'argv',['program']),patch.object(m.sys.stdin,'isatty',return_value=True),patch('builtins.input',side_effect=AssertionError('运行结束不应等待输入')),patch.object(m,'fetch_symbol_rows',side_effect=lambda s,d:lookup[s]) as fetch,patch.object(m,'write_xlsx') as write,redirect_stdout(io.StringIO()):
            self.assertEqual(m.main(),0)
        self.assertEqual({a.args[0] for a in fetch.call_args_list},{'FNDX','DIA','VOO'})
        write.assert_called_once()
    def test_network_error_returns_failure_without_overwriting(self):
        with patch.object(m.sys,'argv',['program']),patch.object(m.sys.stdin,'isatty',return_value=True),patch('builtins.input',side_effect=AssertionError('运行结束不应等待输入')),patch.object(m,'fetch_symbol_rows',side_effect=RuntimeError('network')),patch.object(m,'write_xlsx') as write,redirect_stderr(io.StringIO()):
            self.assertEqual(m.main(),1)
            write.assert_not_called()

class SessionTests(unittest.TestCase):
    def payload(self, live=True, early_close=False):
        from zoneinfo import ZoneInfo
        tz=ZoneInfo('America/New_York')
        ts=lambda hour,minute=0:int(datetime(2025,1,2,hour,minute,tzinfo=tz).timestamp())
        return {'chart':{'result':[{'meta':{'exchangeTimezoneName':'America/New_York','regularMarketTime':ts(12),'currentTradingPeriod':{'regular':{'start':ts(9,30),'end':ts(13 if early_close else 16)}}},'timestamp':[ts(9,30)],'indicators':{'quote':[{'open':[100.0],'close':[101.0]}],'adjclose':[{'adjclose':[101.0]}]}}]}}
    def fake_clock(self,hour):
        class FakeDateTime(datetime):
            @classmethod
            def now(cls,tz=None):return cls(2025,1,2,hour,tzinfo=m.exchange_timezone({})).astimezone(tz)
        return FakeDateTime
    def test_live_daily_bar_is_marked_unconfirmed(self):
        with patch.object(m,'datetime',self.fake_clock(12)):
            r=m.build_rows(self.payload(),date(2025,1,2))
        self.assertEqual(r[0]['_is_completed'],'0')
    def test_completed_bar_is_marked_confirmed(self):
        with patch.object(m,'datetime',self.fake_clock(17)):
            r=m.build_rows(self.payload(),date(2025,1,2))
        self.assertEqual(r[0]['_is_completed'],'1')
    def test_early_close_uses_exchange_session_end(self):
        with patch.object(m,'datetime',self.fake_clock(14)):
            r=m.build_rows(self.payload(early_close=True),date(2025,1,2))
        self.assertEqual(r[0]['_is_completed'],'1')

class AdviceTests(unittest.TestCase):
    def test_all_four_advice_types(self):
        choices=[('BUY_GAIN','准备买入'),('SELL_DROP','准备清仓'),('继续持仓','没有新的卖出信号'),('继续空仓','没有新的买入信号')]
        for action,expected in choices:
            raw=m.SIGNAL_DESCRIPTIONS.get(action,action)
            row={m.SINGLE_ACTION_FIELD:m.PREVIEW_PREFIX+raw+m.PREVIEW_SUFFIX,m.POSITION_FIELD:'空仓',m.TWO_DAY_ACTION_FIELD:m.PREVIEW_PREFIX+raw+m.PREVIEW_SUFFIX,'_two_day_position':'持仓'}
            self.assertIn(expected,m.describe_current_advice(row))
            self.assertIn('模拟当前持仓',m.describe_current_advice(row,two_day=True))
    def test_live_xlsx_prefix_keeps_buy_sell_red(self):
        with tempfile.TemporaryDirectory(dir=None) as folder:
            rows=m.add_strategy_position_status(*scenario(['104.04']))
            rows[0][m.SINGLE_ACTION_FIELD]=m.PREVIEW_PREFIX+m.SIGNAL_DESCRIPTIONS['BUY_GAIN']+m.PREVIEW_SUFFIX
            rows[0][m.TWO_DAY_ACTION_FIELD]=m.PREVIEW_PREFIX+m.SIGNAL_DESCRIPTIONS['SELL_DROP']+m.PREVIEW_SUFFIX
            p=Path(folder)/'out.xlsx';m.write_xlsx(rows,p)
            w=load_workbook(p);s=w.active
            for c in ['G2','H2']:
                self.assertTrue(s[c].value.startswith(m.PREVIEW_PREFIX))
                self.assertEqual(s[c].font.color.rgb,'FFFF0000')
            w.close()
    def test_intraday_main_prints_actionable_suggestions(self):
        data=scenario(['104.04'])
        for r in data:r[-1]['_is_completed']='0'
        lookup=dict(zip(['FNDX','DIA','VOO'],data));output=io.StringIO()
        with patch.object(m.sys,'argv',['program']),patch.object(m.sys.stdin,'isatty',return_value=True),patch('builtins.input',side_effect=AssertionError('运行结束不应等待输入')),patch.object(m,'fetch_symbol_rows',side_effect=lambda s,d:lookup[s]),patch.object(m,'write_xlsx'),redirect_stdout(output):
            self.assertEqual(m.main(),0)
        text=output.getvalue()
        self.assertIn('单日版建议',text);self.assertIn('两日版建议',text)
        self.assertIn('如果收盘仍满足条件',text);self.assertIn('下一交易日开盘满仓买入',text)
        self.assertIn('模拟仓位不代表实际成交',text)

if __name__=='__main__':unittest.main(verbosity=2)
