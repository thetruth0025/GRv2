"""Trusting a corporate CA, and explaining a TLS failure to a buyer.

Python 3.13's default SSL context turns on VERIFY_X509_STRICT, which enforces
parts of RFC 5280 that earlier versions let through. TLS-inspection proxies
re-sign every connection with a locally generated certificate, and those
routinely omit the Authority Key Identifier extension — so a machine that
worked on 3.12 starts failing with "missing authority key identifier".
"""

import os
import ssl
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from bomlib import tls  # noqa: E402


def verification_error(message, verify_message=None):
    """An SSLCertVerificationError shaped the way OpenSSL raises one."""
    err = ssl.SSLCertVerificationError(1, message)
    err.reason = 'CERTIFICATE_VERIFY_FAILED'
    err.verify_code = 110
    err.verify_message = verify_message or ''
    return err


class BundleTests(unittest.TestCase):
    def test_our_own_variable_is_preferred(self):
        env = {'SUPPLIER_CA_BUNDLE': '/a.pem', 'SSL_CERT_FILE': '/b.pem'}
        self.assertEqual(tls.ca_bundle(env), ('SUPPLIER_CA_BUNDLE', '/a.pem'))

    def test_the_usual_variables_are_honoured_so_a_set_up_machine_just_works(self):
        for name in ('SSL_CERT_FILE', 'REQUESTS_CA_BUNDLE', 'CURL_CA_BUNDLE'):
            self.assertEqual(tls.ca_bundle({name: '/x.pem'}), (name, '/x.pem'))

    def test_nothing_configured_reads_as_nothing(self):
        self.assertEqual(tls.ca_bundle({}), (None, None))
        self.assertEqual(tls.ca_bundle({'SUPPLIER_CA_BUNDLE': '   '}), (None, None))


class ContextTests(unittest.TestCase):
    def setUp(self):
        handle, self.path = tempfile.mkstemp(suffix='.pem')
        os.close(handle)
        self.addCleanup(lambda: os.path.exists(self.path) and os.unlink(self.path))

    def test_verification_is_always_on(self):
        # The one thing this module must never be talked into.
        for env in ({}, {'SSL_ALLOW_NONCOMPLIANT_CA': '1'}):
            context = tls.build_context(env)
            self.assertEqual(context.verify_mode, ssl.CERT_REQUIRED)
            self.assertTrue(context.check_hostname)

    def test_strict_checking_is_on_unless_it_is_explicitly_relaxed(self):
        self.assertTrue(tls.build_context({}).verify_flags & ssl.VERIFY_X509_STRICT)
        relaxed = tls.build_context({'SSL_ALLOW_NONCOMPLIANT_CA': '1'})
        self.assertFalse(relaxed.verify_flags & ssl.VERIFY_X509_STRICT)
        # And relaxing strictness does not relax anything else.
        self.assertEqual(relaxed.verify_mode, ssl.CERT_REQUIRED)
        self.assertTrue(relaxed.check_hostname)

    def test_a_missing_bundle_is_named_rather_than_ignored(self):
        with self.assertRaises(tls.CertificateProblem) as caught:
            tls.build_context({'SUPPLIER_CA_BUNDLE': '/no/such/file.pem'})
        self.assertIn('/no/such/file.pem', str(caught.exception))
        self.assertIn('does not exist', str(caught.exception))

    def test_a_bundle_that_is_not_a_certificate_says_so(self):
        with open(self.path, 'w', encoding='utf-8') as handle:
            handle.write('this is not a certificate\n')
        with self.assertRaises(tls.CertificateProblem) as caught:
            tls.build_context({'SUPPLIER_CA_BUNDLE': self.path})
        self.assertIn('BEGIN CERTIFICATE', str(caught.exception))

    def test_a_real_bundle_loads(self):
        import subprocess
        subprocess.run(
            ['openssl', 'req', '-x509', '-newkey', 'rsa:2048', '-nodes',
             '-keyout', os.devnull, '-out', self.path, '-days', '1',
             '-subj', '/CN=Test CA'],
            check=True, capture_output=True)
        context = tls.build_context({'SUPPLIER_CA_BUNDLE': self.path})
        self.assertGreaterEqual(len(context.get_ca_certs()), 1)


class MessageTests(unittest.TestCase):
    """What a buyer reads when the handshake fails."""

    def describe(self, verify_message, env=None):
        return tls.describe(
            verification_error('[SSL: CERTIFICATE_VERIFY_FAILED] certificate verify '
                               'failed: %s (_ssl.c:1085)' % verify_message,
                               verify_message),
            'api.digikey.com', env if env is not None else {})

    def test_the_reported_failure_is_explained_not_just_repeated(self):
        text = self.describe('missing authority key identifier')
        self.assertIn('api.digikey.com', text)
        self.assertIn('re-signing HTTPS traffic', text)
        self.assertIn('Python 3.13', text)
        # And the raw text is still there for anyone who wants it.
        self.assertIn('missing authority key identifier', text)

    def test_an_untrusted_issuer_points_at_the_corporate_root(self):
        text = self.describe('unable to get local issuer certificate')
        self.assertIn('does not trust', text)
        self.assertIn('SUPPLIER_CA_BUNDLE', text)

    def test_an_expired_certificate_mentions_the_clock(self):
        self.assertIn('clock', self.describe('certificate has expired'))

    def test_a_hostname_mismatch_is_not_blamed_on_a_proxy(self):
        text = self.describe('Hostname mismatch')
        self.assertIn('different hostname', text)
        self.assertNotIn('re-signing', text)

    def test_a_configured_bundle_that_did_not_help_is_called_out(self):
        text = self.describe('unable to get local issuer certificate',
                             env={'SUPPLIER_CA_BUNDLE': '/corp.pem'})
        self.assertIn('/corp.pem', text)
        self.assertIn('still did not verify', text)

    def test_the_escape_hatch_is_offered_once_and_described_honestly(self):
        text = self.describe('missing authority key identifier')
        self.assertIn('SSL_ALLOW_NONCOMPLIANT_CA=1', text)
        self.assertIn('hostname and the expiry are still verified', text)
        # Not offered again to somebody who already took it.
        taken = self.describe('missing authority key identifier',
                              env={'SSL_ALLOW_NONCOMPLIANT_CA': '1'})
        self.assertNotIn('SSL_ALLOW_NONCOMPLIANT_CA=1', taken)

    def test_nothing_anywhere_suggests_turning_verification_off(self):
        for verify_message in ('missing authority key identifier',
                               'unable to get local issuer certificate',
                               'certificate has expired', 'Hostname mismatch'):
            for env in ({}, {'SUPPLIER_CA_BUNDLE': '/corp.pem'},
                        {'SSL_ALLOW_NONCOMPLIANT_CA': '1'}):
                text = self.describe(verify_message, env=env).lower()
                for phrase in ('verify=false', 'cert_none', 'disable verification',
                               'verify_mode', 'unverified', 'skip verification'):
                    self.assertNotIn(phrase, text)


class RecognitionTests(unittest.TestCase):
    def test_a_verification_failure_is_recognised(self):
        self.assertTrue(tls.is_certificate_error(
            verification_error('[SSL: CERTIFICATE_VERIFY_FAILED] boom', 'boom')))

    def test_so_is_a_plain_ssl_error_carrying_the_same_text(self):
        self.assertTrue(tls.is_certificate_error(
            ssl.SSLError('[SSL: CERTIFICATE_VERIFY_FAILED] certificate verify failed')))

    def test_an_ordinary_failure_is_not(self):
        self.assertFalse(tls.is_certificate_error(TimeoutError('timed out')))
        self.assertFalse(tls.is_certificate_error(ssl.SSLError('record layer failure')))


class HttpClientTests(unittest.TestCase):
    """The client has to explain a certificate failure, and not retry it."""

    def setUp(self):
        from bomlib import http_client
        self.http_client = http_client
        http_client.reset_ssl_context()
        self.addCleanup(http_client.reset_ssl_context)

    def test_a_certificate_failure_is_explained_and_tried_only_once(self):
        import urllib.error
        from bomlib.http_client import HttpError

        attempts = []

        def fail(request, timeout=None, context=None):
            attempts.append(1)
            raise urllib.error.URLError(
                verification_error('[SSL: CERTIFICATE_VERIFY_FAILED] certificate verify '
                                   'failed: missing authority key identifier',
                                   'missing authority key identifier'))

        original = self.http_client.urllib.request.urlopen
        self.http_client.urllib.request.urlopen = fail
        self.addCleanup(lambda: setattr(self.http_client.urllib.request, 'urlopen', original))

        with self.assertRaises(HttpError) as caught:
            self.http_client.request_json('https://api.digikey.com/x', retries=2)
        # Retrying a certificate this machine will not accept spends three
        # times as long arriving at the same answer.
        self.assertEqual(len(attempts), 1)
        self.assertIn('re-signing HTTPS traffic', str(caught.exception))

    def test_an_ordinary_failure_is_still_retried(self):
        from bomlib.http_client import HttpError
        attempts = []

        def fail(request, timeout=None, context=None):
            attempts.append(1)
            raise TimeoutError('timed out')

        original = self.http_client.urllib.request.urlopen
        self.http_client.urllib.request.urlopen = fail
        self.addCleanup(lambda: setattr(self.http_client.urllib.request, 'urlopen', original))

        with self.assertRaises(HttpError):
            self.http_client.request_json('https://api.digikey.com/x', retries=2, base_delay=0)
        self.assertEqual(len(attempts), 3)

    def test_a_broken_bundle_fails_before_any_request_goes_out(self):
        from bomlib.http_client import HttpError
        os.environ['SUPPLIER_CA_BUNDLE'] = '/no/such/bundle.pem'
        self.addCleanup(lambda: os.environ.pop('SUPPLIER_CA_BUNDLE', None))
        self.http_client.reset_ssl_context()
        with self.assertRaises(HttpError) as caught:
            self.http_client.request_json('https://api.digikey.com/x', retries=2)
        self.assertIn('does not exist', str(caught.exception))


if __name__ == '__main__':
    unittest.main()
