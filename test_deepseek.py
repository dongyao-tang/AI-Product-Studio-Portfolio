"""Regression checks for retry and error classification; no paid API requests."""
import io
import json
import ssl
import unittest
import urllib.error
from unittest.mock import patch

from app import deepseek_completion


def response(text='有效建议', reason='stop'):
    return io.BytesIO(json.dumps({'choices':[{'message':{'content':text},'finish_reason':reason}]}).encode())


class DeepSeekRetryTest(unittest.TestCase):
    def run_call(self, responses, expected=None, error=None, calls=1):
        with patch('app.urllib.request.urlopen',side_effect=responses) as url, patch('app.time.sleep') as sleep:
            if error:
                with self.assertRaisesRegex(ValueError,error): deepseek_completion({},'synthetic-key')
            else:
                self.assertEqual(deepseek_completion({},'synthetic-key'),expected)
            self.assertEqual(url.call_count,calls)
            self.assertEqual(sleep.call_count,calls-1)

    def test_tls_eof_retries(self):
        err=urllib.error.URLError(ssl.SSLEOFError(8,'unexpected EOF'))
        self.run_call([err,err,response()],expected='有效建议',calls=3)

    def test_tls_eof_exhausted(self):
        err=urllib.error.URLError(ssl.SSLEOFError(8,'unexpected EOF'))
        self.run_call([err,err,err],error=r'TLS_EOF；已尝试 3 次',calls=3)

    def test_balance_not_retried(self):
        err=urllib.error.HTTPError('https://api.deepseek.com/chat/completions',402,'balance',{},None)
        self.run_call([err],error=r'余额不足（HTTP 402）')

    def test_rate_limit_then_success(self):
        err=urllib.error.HTTPError('https://api.deepseek.com/chat/completions',429,'rate',{},None)
        self.run_call([err,response()],expected='有效建议',calls=2)

    def test_certificate_not_bypassed(self):
        err=urllib.error.URLError(ssl.SSLCertVerificationError(1,'certificate'))
        self.run_call([err],error=r'TLS_CERT')

    def test_blank_and_invalid_response(self):
        self.run_call([io.BytesIO(b'\n\n'),response('   '),response('复核建议')],expected='复核建议',calls=3)

    def test_content_filter_not_retried(self):
        self.run_call([response('', 'content_filter')],error=r'CONTENT_FILTER')


if __name__=='__main__': unittest.main()
