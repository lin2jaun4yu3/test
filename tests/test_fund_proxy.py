"""行情代理故障恢复的回归测试，不访问外网。"""
import importlib.util
import unittest
from http.client import RemoteDisconnected
from pathlib import Path
from unittest.mock import MagicMock, patch

SCRIPT = Path(__file__).resolve().parents[1] / '下载汇添富双利增强债券A（2025年开始取数）_修正版策略仓位.py'
spec = importlib.util.spec_from_file_location('fund_export', SCRIPT)
fund = importlib.util.module_from_spec(spec)
spec.loader.exec_module(fund)
URL = 'https://push2his.eastmoney.com/api/qt/stock/kline/get'


class ProxyRecoveryTests(unittest.TestCase):
    def setUp(self):
        fund._DIRECT_HOSTS.clear()
        self.session = MagicMock()
        self.session.__enter__.return_value = self.session
        self.response = self.session.get.return_value

    def tearDown(self):
        fund._DIRECT_HOSTS.clear()

    def proxy_error(self):
        return fund.requests.exceptions.ProxyError(
            'Unable to connect to proxy',
            RemoteDisconnected('Remote end closed connection without response'),
        )

    def test_working_proxy_is_used(self):
        with patch.object(fund.requests, 'get', return_value=self.response) as get, \
                patch.object(fund.requests, 'Session') as direct:
            self.assertIs(fund.get_market_response(URL), self.response)
            self.assertEqual(get.call_args.kwargs['timeout'], (10, 30))
            direct.assert_not_called()

    def test_proxy_failure_retries_same_request_directly(self):
        params = {'secid': '1.000905'}
        headers = {'Referer': 'https://quote.eastmoney.com/'}
        with patch.object(fund.requests, 'get', side_effect=self.proxy_error()), \
                patch.object(fund.requests, 'Session', return_value=self.session):
            self.assertIs(fund.get_market_response(URL, params=params, headers=headers), self.response)
        self.assertFalse(self.session.trust_env)
        self.session.get.assert_called_once_with(URL, params=params, headers=headers, timeout=(10, 30))
        self.response.raise_for_status.assert_called_once()
        self.session.__exit__.assert_called_once()

    def test_successful_direct_host_is_reused_only_for_that_host(self):
        with patch.object(fund.requests, 'get', side_effect=[self.proxy_error(), self.response]) as get, \
                patch.object(fund.requests, 'Session', return_value=self.session):
            fund.get_market_response(URL)
            fund.get_market_response(URL)
            fund.get_market_response('https://api.fund.eastmoney.com/f10/lsjz')
        self.assertEqual(get.call_count, 2)
        self.assertEqual(self.session.get.call_count, 2)

    def test_direct_failure_reports_both_connection_paths(self):
        self.session.get.side_effect = fund.requests.exceptions.ConnectionError('direct failed')
        with patch.object(fund.requests, 'get', side_effect=self.proxy_error()), \
                patch.object(fund.requests, 'Session', return_value=self.session):
            with self.assertRaisesRegex(RuntimeError, '直接连接也未成功') as raised:
                fund.get_market_response(URL)
        self.assertIsInstance(raised.exception.__cause__, fund.requests.exceptions.ConnectionError)
        self.assertFalse(fund._DIRECT_HOSTS)
        self.session.__exit__.assert_called_once()

    def test_certificate_and_timeout_errors_are_preserved(self):
        for exception in [fund.requests.exceptions.SSLError('certificate'),
                          fund.requests.exceptions.Timeout('timeout')]:
            with self.subTest(exception=type(exception).__name__):
                with patch.object(fund.requests, 'get', side_effect=exception), \
                        patch.object(fund.requests, 'Session') as direct:
                    with self.assertRaises(type(exception)):
                        fund.get_market_response(URL)
                    direct.assert_not_called()

    def test_http_error_does_not_trigger_direct_request(self):
        response = fund.requests.Response()
        response.status_code = 403
        with patch.object(fund.requests, 'get', return_value=response), \
                patch.object(fund.requests, 'Session') as direct:
            with self.assertRaises(fund.requests.exceptions.HTTPError):
                fund.get_market_response(URL).raise_for_status()
            direct.assert_not_called()


if __name__ == '__main__':
    unittest.main()
