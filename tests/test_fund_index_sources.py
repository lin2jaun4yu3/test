"""中证500日线接口与本地文件恢复测试，不访问外网。"""
import importlib.util
import io
import json
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch
from urllib.parse import urlsplit, parse_qs
from openpyxl import Workbook

SCRIPT = Path(__file__).resolve().parents[1] / '下载汇添富双利增强债券A（2025年开始取数）_修正版策略仓位.py'
spec = importlib.util.spec_from_file_location('fund_index_export', SCRIPT)
fund = importlib.util.module_from_spec(spec)
spec.loader.exec_module(fund)
LINES = {'2025-01-02': '2025-01-02,100,101', '2025-01-03': '2025-01-03,101,102'}
PAYLOAD = {'rc': 0, 'data': {'klines': list(LINES.values())}}
DAYS = set(LINES)


class IndexSourceTests(unittest.TestCase):
    def make_index(self, folder, lines=LINES):
        file = Path(folder) / '中证500_2021起.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.append(['Date', 'Close', 'Adj Close'])
        for day, line in reversed(list(lines.items())):
            close = float(line.split(',')[2])
            sheet.append([date.fromisoformat(day), close, close])
        book.save(file)
        book.close()
        return file

    def test_eastmoney_success_does_not_request_tencent(self):
        with patch.object(fund, 'fetch_eastmoney_history', return_value=PAYLOAD) as east, \
                patch.object(fund, 'fetch_tencent_klines') as tencent:
            self.assertEqual(fund.fetch_index_prices(DAYS), {'2025-01-02': 101., '2025-01-03': 102.})
        self.assertEqual(east.call_args.args[0], '1.000905')
        self.assertEqual(east.call_args.kwargs['adjustment'], 0)
        tencent.assert_not_called()

    def test_disconnect_switches_to_tencent(self):
        with patch.object(fund, 'fetch_eastmoney_history', side_effect=ConnectionError('RemoteDisconnected')), \
                patch.object(fund, 'fetch_tencent_klines', return_value=LINES) as tencent:
            self.assertEqual(len(fund.fetch_index_prices(DAYS)), 2)
        self.assertFalse(tencent.call_args.kwargs['adjusted'])

    def test_incomplete_eastmoney_history_uses_full_tencent_history(self):
        partial = {'rc': 0, 'data': {'klines': [LINES['2025-01-03']]}}
        with patch.object(fund, 'fetch_eastmoney_history', return_value=partial), \
                patch.object(fund, 'fetch_tencent_klines', return_value=LINES) as tencent:
            self.assertEqual(len(fund.fetch_index_prices(DAYS)), 2)
        tencent.assert_called_once()

    def test_explicit_index_file_does_not_request_network(self):
        with tempfile.TemporaryDirectory() as folder:
            path = self.make_index(folder)
            with patch.object(fund, 'fetch_eastmoney_history') as east:
                self.assertEqual(len(fund.fetch_index_prices(DAYS, path)), 2)
                east.assert_not_called()

    def test_both_sources_fail_loads_default_file(self):
        with tempfile.TemporaryDirectory() as folder:
            self.make_index(folder)
            with patch.object(fund, 'SCRIPT_DIR', Path(folder)), \
                    patch.object(fund, 'fetch_eastmoney_history', side_effect=RuntimeError('east error')), \
                    patch.object(fund, 'fetch_tencent_klines', side_effect=RuntimeError('tencent error')):
                self.assertEqual(len(fund.fetch_index_prices(DAYS)), 2)

    def test_both_sources_and_local_history_failure_remain_errors(self):
        with tempfile.TemporaryDirectory() as folder:
            with patch.object(fund, 'SCRIPT_DIR', Path(folder)), \
                    patch.object(fund, 'fetch_eastmoney_history', side_effect=RuntimeError('east error')), \
                    patch.object(fund, 'fetch_tencent_klines', side_effect=RuntimeError('tencent error')):
                with self.assertRaisesRegex(RuntimeError, 'east error.*tencent error'):
                    fund.fetch_index_prices(DAYS)
                self.make_index(folder, {'2025-01-03': LINES['2025-01-03']})
                with self.assertRaisesRegex(RuntimeError, '本地指数表'):
                    fund.fetch_index_prices(DAYS)

    def test_intraday_index_is_not_a_completed_signal(self):
        with patch.object(fund, 'datetime') as clock:
            clock.now.return_value = datetime(2025, 1, 3, 14, 59)
            self.assertEqual(fund.parse_index_closes(LINES.values()), {'2025-01-02': 101.})
            clock.now.return_value = datetime(2025, 1, 3, 15, 0)
            self.assertEqual(len(fund.parse_index_closes(LINES.values())), 2)

    def test_invalid_or_duplicate_values_are_rejected(self):
        for rows in [['2025-01-02,0,nan'], ['2025-01-02,0,0'],
                     [LINES['2025-01-02'], LINES['2025-01-02']]]:
            with self.subTest(rows=rows):
                with self.assertRaises(ValueError):
                    fund.parse_index_closes(rows)

    def test_tencent_requests_unadjusted_sh000905_and_chunks_dates(self):
        requests = []
        def receive(request, **kwargs):
            requests.append(request)
            query = parse_qs(urlsplit(request.full_url).query)['param'][0].split(',')
            self.assertEqual(query[0:2], ['sh000905', 'day'])
            self.assertEqual(query[-1], '')
            day = query[2]
            payload = {'code': 0, 'data': {'sh000905': {'day': [[day, '100', '101']]}}}
            return io.BytesIO(json.dumps(payload).encode())
        with patch.object(fund.urllib.request, 'urlopen', side_effect=receive):
            data = fund.fetch_tencent_klines(date(2021, 1, 1), date(2026, 12, 15), adjusted=False)
        self.assertEqual(len(requests), 3)
        self.assertEqual(len(data), 3)
        chunks = [parse_qs(urlsplit(r.full_url).query)['param'][0].split(',')[2:4] for r in requests]
        self.assertEqual(chunks[0][0], '2021-01-01')
        self.assertEqual(chunks[-1][1], '2026-12-15')
        for previous, current in zip(chunks, chunks[1:]):
            self.assertEqual((date.fromisoformat(current[0]) - date.fromisoformat(previous[1])).days, 1)

    def test_eastmoney_tries_alternate_host_after_disconnect(self):
        requests = []
        def receive(request, **kwargs):
            requests.append(request)
            if len(requests) == 1:
                raise ConnectionError('RemoteDisconnected')
            return io.BytesIO(json.dumps(PAYLOAD).encode())
        with patch.object(fund, 'get_eastmoney_nid', return_value='test-token'), \
                patch.object(fund.urllib.request, 'urlopen', side_effect=receive), \
                patch.object(fund.time, 'sleep'):
            payload = fund.fetch_eastmoney_history('1.000905', date(2024, 11, 1), date(2026, 12, 15))
        self.assertEqual(payload, PAYLOAD)
        self.assertEqual([urlsplit(r.full_url).hostname for r in requests],
                         ['push2his.eastmoney.com', '91.push2his.eastmoney.com'])
        self.assertEqual(requests[-1].get_header('Cookie'), 'nid18=test-token')
        self.assertEqual(parse_qs(urlsplit(requests[-1].full_url).query)['fqt'], ['0'])


if __name__ == '__main__':
    unittest.main()
