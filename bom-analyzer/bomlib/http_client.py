"""HTTP with the retry behaviour the supplier APIs need, on urllib."""

import json
import ssl
import threading
import time
import urllib.error
import urllib.parse
import urllib.request

from . import tls


class HttpError(Exception):
    def __init__(self, message, status=0, body=None):
        super().__init__(message)
        self.status = status
        self.body = body


# One context for the process. Building it reads a CA bundle off disk, and
# every supplier call would otherwise repeat that.
_context = None
_context_lock = threading.Lock()


def ssl_context():
    global _context
    with _context_lock:
        if _context is None:
            _context = tls.build_context()
        return _context


def reset_ssl_context():
    """Forget the cached context, so a changed environment is picked up."""
    global _context
    with _context_lock:
        _context = None


def _host_of(url):
    try:
        return urllib.parse.urlparse(url).netloc or url
    except ValueError:
        return url


def request_json(url, method='GET', headers=None, body=None, timeout=20.0, retries=2, base_delay=0.7):
    """Supplier APIs throttle aggressively on free tiers, so 429 and 5xx get a
    backoff rather than being surfaced as a hard failure on the first try."""
    payload = body.encode('utf-8') if isinstance(body, str) else body
    last_error = None

    for attempt in range(retries + 1):
        request = urllib.request.Request(url, data=payload, method=method)
        for key, value in (headers or {}).items():
            request.add_header(key, value)

        try:
            with urllib.request.urlopen(request, timeout=timeout,
                                        context=ssl_context()) as response:
                text = response.read().decode('utf-8', errors='replace')
                return _decode(response.status, text)
        except urllib.error.HTTPError as err:
            text = ''
            try:
                text = err.read().decode('utf-8', errors='replace')
            except Exception:
                pass
            data = _safe_json(text)
            error = HttpError(
                'HTTP %d from %s' % (err.code, _host_of(url)),
                err.code,
                data if data is not None else _truncate(text, 400),
            )
            retryable = err.code == 429 or err.code >= 500
            if not retryable or attempt == retries:
                raise error
            last_error = error
            time.sleep(_retry_delay(err.headers.get('Retry-After'), base_delay, attempt))
        except tls.CertificateProblem as err:
            # A misconfigured CA bundle is the same on every attempt.
            raise HttpError(str(err), 0, None)
        except Exception as err:  # timeouts, DNS, connection resets
            cause = getattr(err, 'reason', err)
            if tls.is_certificate_error(cause) or tls.is_certificate_error(err):
                # Retrying a certificate this machine will not accept only
                # spends three times as long arriving at the same answer.
                raise HttpError(tls.describe(cause, _host_of(url)), 0, None)
            last_error = HttpError('%s: %s' % (_host_of(url), err), 0, None)
            if attempt == retries:
                raise last_error
            time.sleep(base_delay * (2 ** attempt))

    raise last_error or HttpError('Request failed', 0, None)


def _retry_delay(retry_after, base_delay, attempt):
    try:
        seconds = float(retry_after)
        if seconds > 0:
            return min(seconds, 10.0)
    except (TypeError, ValueError):
        pass
    return base_delay * (2 ** attempt)


def _decode(status, text):
    return {'status': status, 'data': _safe_json(text), 'text': text}


def _safe_json(text):
    if not text:
        return None
    try:
        return json.loads(text)
    except ValueError:
        return None


def _truncate(text, limit):
    if not isinstance(text, str):
        return text
    return text[:limit] + '…' if len(text) > limit else text
