"""TLS trust for the supplier APIs, and a readable answer when it fails.

Two things make this worth its own module.

Python 3.13's default SSL context turns on VERIFY_X509_STRICT, which enforces
parts of RFC 5280 that earlier versions let through. Corporate TLS-inspection
proxies — Zscaler, Netskope, Palo Alto and the rest — re-sign every connection
with a locally generated certificate, and those certificates routinely omit the
Authority Key Identifier extension. On Python 3.12 that verified; on 3.13 it
fails with "missing authority key identifier", which says nothing to a buyer
looking at a BOM.

And a machine behind such a proxy needs its employer's CA trusted before any
supplier call can succeed. There was no supported way to say where that CA
lives, so this reads the usual environment variables.

What this module will not do is turn verification off. These calls carry API
keys and come back with prices a purchase order is raised against; an
unverified connection is the wrong trade at any convenience.
"""

import os
import ssl

# Checked in order. The first is ours; the rest are what a machine that already
# trusts a corporate CA for curl, pip or requests will usually already have set.
CA_BUNDLE_VARS = ('SUPPLIER_CA_BUNDLE', 'SSL_CERT_FILE', 'REQUESTS_CA_BUNDLE', 'CURL_CA_BUNDLE')

# Opt-in, and narrower than it sounds: it drops the RFC 5280 strictness checks
# Python 3.13 added, nothing else. The chain is still built to a trusted root,
# the hostname still has to match, expiry still counts.
RELAX_VAR = 'SSL_ALLOW_NONCOMPLIANT_CA'


class CertificateProblem(Exception):
    """A TLS failure explained in terms of what to do about it."""


def ca_bundle(env=None):
    """The configured CA bundle, or None. Returns (variable, path)."""
    env = env if env is not None else os.environ
    for name in CA_BUNDLE_VARS:
        value = str(env.get(name) or '').strip()
        if value:
            return name, value
    return None, None


def relaxed(env=None):
    env = env if env is not None else os.environ
    return str(env.get(RELAX_VAR, '')).strip().lower() in ('1', 'true', 'yes')


def build_context(env=None):
    """A verifying context, with the corporate CA added if one is configured."""
    env = env if env is not None else os.environ
    context = ssl.create_default_context()

    name, path = ca_bundle(env)
    if path:
        if not os.path.exists(path):
            raise CertificateProblem(
                '%s points at %s, which does not exist. Set it to the .pem or .crt '
                'file holding your organisation\'s root certificate.' % (name, path))
        try:
            if os.path.isdir(path):
                context.load_verify_locations(capath=path)
            else:
                context.load_verify_locations(cafile=path)
        except (ssl.SSLError, OSError) as err:
            raise CertificateProblem(
                '%s points at %s, which could not be read as a certificate bundle: %s. '
                'It should be PEM text — one or more "BEGIN CERTIFICATE" blocks.'
                % (name, path, err))

    if relaxed(env):
        # Only the RFC 5280 strictness checks. Verification itself stays on:
        # the chain, the hostname and the dates are all still checked.
        context.verify_flags &= ~ssl.VERIFY_X509_STRICT

    return context


def is_certificate_error(err):
    return isinstance(err, ssl.SSLCertVerificationError) or (
        isinstance(err, ssl.SSLError) and 'CERTIFICATE_VERIFY_FAILED' in str(err))


def describe(err, host, env=None):
    """What went wrong with the certificate, and the ways out of it.

    Written for somebody holding a bill of materials, not a packet capture.
    """
    env = env if env is not None else os.environ
    text = str(getattr(err, 'verify_message', '') or '').strip()
    if not text:
        text = str(err)
    name, path = ca_bundle(env)

    lines = ['Could not verify the HTTPS certificate for %s.' % host]

    if 'authority key identifier' in text.lower() or 'x509' in text.lower():
        lines.append(
            'The certificate your machine was served is not the supplier\'s own — '
            'something between you and them is re-signing HTTPS traffic, which is '
            'normal on a corporate network. Python 3.13 checks such certificates '
            'more strictly than earlier versions did, and this one does not pass.')
    elif 'unable to get local issuer' in text.lower() or 'self-signed' in text.lower():
        lines.append(
            'The certificate was signed by an authority this machine does not trust. '
            'On a corporate network that is usually the proxy that inspects HTTPS '
            'traffic, and its root certificate has to be trusted here first.')
    elif 'hostname mismatch' in text.lower() or "doesn't match" in text.lower():
        lines.append('The certificate was issued for a different hostname.')
    elif 'expired' in text.lower():
        lines.append('The certificate has expired, or this machine\'s clock is wrong.')

    if path:
        lines.append('%s is set to %s; the certificate still did not verify against it.'
                     % (name, path))
    else:
        lines.append(
            'Export your organisation\'s root certificate to a .pem file and point '
            'SUPPLIER_CA_BUNDLE at it in .env — ask IT for it, or on Windows export '
            'it from certmgr.msc under Trusted Root Certification Authorities.')

    if not relaxed(env):
        lines.append(
            'If the certificate is trusted and still rejected as non-compliant, '
            '%s=1 restores the checks Python used before 3.13. The chain, the '
            'hostname and the expiry are still verified; only the stricter '
            'formatting rules are skipped.' % RELAX_VAR)

    lines.append('Underlying error: %s' % text)
    return ' '.join(lines)


def report(env=None):
    """What this machine is set up to trust, for a diagnostic command."""
    env = env if env is not None else os.environ
    name, path = ca_bundle(env)
    context = ssl.create_default_context()
    return {
        'opensslVersion': ssl.OPENSSL_VERSION,
        'strictByDefault': bool(context.verify_flags & ssl.VERIFY_X509_STRICT),
        'caBundleVariable': name,
        'caBundlePath': path,
        'caBundleExists': bool(path) and os.path.exists(path),
        'relaxed': relaxed(env),
        'defaultPaths': {
            'cafile': ssl.get_default_verify_paths().cafile,
            'capath': ssl.get_default_verify_paths().capath,
        },
    }
