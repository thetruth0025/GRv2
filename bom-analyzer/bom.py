#!/usr/bin/env python3
"""Command-line BOM supplier analysis.

Point it at a bill of materials and it queries DigiKey and Mouser for lead
time, cost, stock and lifecycle status, prints a summary, and writes a
spreadsheet with every supplier column filled in.

    python3 bom.py my-bom.csv -o comparison.xlsx

Standard library only. Credentials come from .env, exactly as the web app.
"""

import argparse
import datetime
import os
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE_DIR)

from bomlib.env import load_env  # noqa: E402

load_env()

from bomlib.cache import PartCache  # noqa: E402
from bomlib.digikey import DigiKeyClient  # noqa: E402
from bomlib.lookup import LookupService, summarize_bom  # noqa: E402
from bomlib.normalize import MATCH_EXACT, MATCH_MODES  # noqa: E402
from bomlib.mouser import MouserClient  # noqa: E402
from bomlib import trustedparts as trustedparts_module  # noqa: E402
from bomlib.trustedparts import TrustedPartsClient  # noqa: E402
from bomlib.report import (  # noqa: E402
    WRITERS,
    Palette,
    format_days,
    integer,
    lead_label,
    money,
    render_table,
    truncate,
)
from bomlib import dmsms as dmsms_module
from bomlib import leadtime as leadtime_module
from bomlib import nexar as nexar_module
from bomlib import tls as tls_module
from bomlib.http_client import HttpError, request_json
from bomlib import report as report_module
from bomlib.prepare import (
    DEFAULT_IGNORE_PREFIXES,
    describe_exclusions,
    parse_prefixes,
    prepare_lines,
)
from bomlib.spreadsheet import (  # noqa: E402
    FIELD_ORDER,
    clean_cell,
    extract_bom,
    line_from_row,
    parse_workbook,
)

EXIT_OK = 0
EXIT_ERROR = 1
EXIT_FAILED_CHECK = 2

FORMAT_BY_EXTENSION = {'.xlsx': 'xlsx', '.csv': 'csv', '.json': 'json'}


def build_parser():
    parser = argparse.ArgumentParser(
        prog='bom.py',
        description='Compare DigiKey and Mouser on price, lead time, stock and lifecycle '
                    'status for every part in a bill of materials.',
        epilog='Credentials are read from .env (see .env.example). Either supplier alone works.',
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        'bom', nargs='?',
        help='BOM file (.csv, .tsv, .xlsx), or - to read part numbers from stdin, '
             'one per line with an optional quantity after a comma. Omit it when '
             'using --part.',
    )
    parser.add_argument(
        '-p', '--part', action='append', metavar='MPN', dest='parts',
        help='Look up a part number directly, without a BOM file. Repeatable. '
             'Add a quantity after a comma: --part "STM32F103C8T6,25".',
    )
    parser.add_argument('-o', '--output', help='Write the full comparison here (.xlsx, .csv or .json).')
    parser.add_argument('-f', '--format', choices=sorted(WRITERS), help='Override the format inferred from --output.')
    parser.add_argument(
        '-b', '--build-quantity', type=int, default=1, metavar='N',
        help='Number of units being built; multiplies every BOM quantity by N (default: 1).',
    )
    parser.add_argument(
        '-s', '--supplier', action='append',
        choices=['digikey', 'mouser', 'trustedparts', 'nexar'],
        help='Query only this supplier. Repeatable.',
    )
    parser.add_argument(
        '--limit', type=int, metavar='N', help='Analyze only the first N parts.',
    )
    parser.add_argument(
        '--match', choices=list(MATCH_MODES), default=None,
        help='How closely a supplier answer must match the part number. "exact" (the '
             'default) accepts only the same number, ignoring case and punctuation. '
             '"relaxed" also accepts the closest thing the search returned.',
    )

    screening = parser.add_argument_group(
        'screening', 'Drop lines that are not worth a supplier lookup. On by default.')
    screening.add_argument(
        '--ignore-prefix', action='append', metavar='PREFIX', dest='ignore_prefixes',
        help='Skip part numbers starting with PREFIX (case-insensitive). Repeatable. '
             'Replaces the default list: %s.' % ', '.join(DEFAULT_IGNORE_PREFIXES),
    )
    screening.add_argument(
        '--no-ignore-prefixes', action='store_true',
        help='Look up in-house part numbers too.',
    )
    screening.add_argument(
        '--no-merge-duplicates', action='store_true',
        help='Keep repeated part numbers as separate lines instead of adding their quantities.',
    )
    screening.add_argument(
        '--ignore-skip-column', action='store_true',
        help="Look up lines the BOM marks YES in a skip-to-production column.",
    )
    screening.add_argument(
        '--no-alternates', action='store_true',
        help="Do not look up the approved alternates named in the BOM's alternates column.",
    )
    screening.add_argument(
        '--show-skipped', action='store_true',
        help='List every skipped line and why it was skipped.',
    )

    columns = parser.add_argument_group('column mapping', 'Override the automatic header detection. '
                                                          'Each takes a header name or a 0-based index.')
    for field in FIELD_ORDER:
        columns.add_argument('--%s-column' % field, metavar='COL', dest='%s_column' % field)
    columns.add_argument(
        '--list-columns', action='store_true',
        help='Print the detected headers and column mapping, then exit.',
    )

    obsolescence = parser.add_argument_group(
        'obsolescence', 'DMSMS case form for the parts whose supply is ending.')
    obsolescence.add_argument(
        '--dmsms', metavar='FILE',
        help='Write a DMSMS case form (.xlsx) covering every at-risk part: obsolete, '
             'discontinued, end of life, last time buy and NRND.',
    )
    obsolescence.add_argument(
        '--program', metavar='NAME',
        help='Program or platform the DMSMS form is for. Required with --dmsms.',
    )
    obsolescence.add_argument(
        '--alternatives', action='store_true',
        help='Ask Nexar what could be used instead of each at-risk part, and put what it '
             'finds in the Suggested Replacement column. Needs NEXAR_CLIENT_ID and '
             'NEXAR_CLIENT_SECRET in .env.',
    )
    obsolescence.add_argument(
        '--tls-check', metavar='HOST', nargs='?', const='api.digikey.com',
        help='Check that this machine can verify a supplier\'s HTTPS certificate, and say '
             'what to do when it cannot. Useful behind a corporate proxy. Nothing else runs.',
    )
    obsolescence.add_argument(
        '--nexar-check', action='store_true',
        help='Test the Nexar credentials on their own and print exactly what the token '
             'endpoint said. Nothing else runs.',
    )
    obsolescence.add_argument(
        '--lead-time', metavar='FILE',
        help='Write a long-lead-times report: every part banded by how soon it can '
             'arrive, with the supplier that can do it soonest and cheapest.',
    )
    obsolescence.add_argument(
        '--dmsms-status', action='append', metavar='STATUS', dest='dmsms_statuses',
        help='Limit the form to these lifecycle statuses, e.g. --dmsms-status Obsolete. '
             'Repeatable. Defaults to every at-risk status.',
    )

    output = parser.add_argument_group('output')
    output.add_argument('--table', dest='table', action='store_true', default=None,
                        help='Always print the per-part table.')
    output.add_argument('--no-table', dest='table', action='store_false',
                        help='Never print the per-part table.')
    output.add_argument('-q', '--quiet', action='store_true', help='Only print errors.')
    output.add_argument('--no-color', action='store_true', help='Disable coloured output.')
    output.add_argument(
        '--fail-on', choices=['never', 'notfound', 'risk'], default='never',
        help='Exit non-zero when parts are missing (notfound) or any line carries a risk flag '
             '(risk). Useful in scripts and CI (default: never).',
    )

    cache = parser.add_argument_group('cache')
    cache.add_argument('--no-cache', action='store_true', help='Ignore cached supplier answers.')
    cache.add_argument('--clear-cache', action='store_true', help='Empty the cache before running.')
    return parser


def main(argv=None):
    args = build_parser().parse_args(argv)
    paint = Palette(_use_color(args))
    log = _make_logger(args.quiet)

    if args.tls_check:
        return check_tls(args.tls_check, paint)

    if args.nexar_check:
        return check_nexar(paint)

    try:
        lines, source = read_bom(args)
    except (OSError, ValueError) as err:
        print('error: %s' % err, file=sys.stderr)
        return EXIT_ERROR

    if args.list_columns:
        return EXIT_OK

    if not lines:
        print('error: no part numbers found in %s. Try --list-columns to see the detected mapping.'
              % source, file=sys.stderr)
        return EXIT_ERROR

    # Validated before the falsy-zero guard below, so -b 0 is refused rather
    # than silently skipped.
    if args.build_quantity < 1:
        print('error: --build-quantity must be 1 or more', file=sys.stderr)
        return EXIT_ERROR
    if args.limit is not None and args.limit < 1:
        print('error: --limit must be 1 or more', file=sys.stderr)
        return EXIT_ERROR
    if args.dmsms and not args.program:
        print('error: --dmsms needs --program to name the form', file=sys.stderr)
        return EXIT_ERROR
    if args.program and not args.dmsms:
        print('error: --program only applies with --dmsms', file=sys.stderr)
        return EXIT_ERROR

    # Screened before --limit so the limit counts parts that will really be
    # looked up, not assembly and cable lines that never reach a supplier.
    # Naming a part on the command line is a direct question about that part,
    # so the in-house prefixes do not answer it with nothing — unless the prefix
    # list was given explicitly, which is somebody asking for it.
    manual = bool(args.parts) and not args.ignore_prefixes
    screened = prepare_lines(
        lines,
        ignore_prefixes=[] if (args.no_ignore_prefixes or manual)
                        else parse_prefixes(args.ignore_prefixes),
        merge_duplicates=not args.no_merge_duplicates,
        honour_skip_flag=not args.ignore_skip_column,
    )
    lines = screened['lines']
    excluded = screened['excluded']
    note = describe_exclusions(excluded)
    if note:
        log(paint(note, 'dim'))
    if args.show_skipped and excluded:
        for entry in excluded:
            log('  %-6s %-28s %s' % (
                entry.get('row') or '', truncate(entry.get('mpn'), 28), entry.get('detail') or ''))
    if not lines:
        print('error: every line in %s was skipped. Use --no-ignore-prefixes to look them up anyway.'
              % source, file=sys.stderr)
        return EXIT_ERROR

    if args.limit:
        lines = lines[:args.limit]
    if args.build_quantity != 1:
        for line in lines:
            line['quantity'] = line['quantity'] * args.build_quantity

    service, cache = build_service(args)
    if not service.clients:
        print('error: no supplier credentials found. Copy .env.example to .env and add your '
              'API keys, or set DIGIKEY_CLIENT_ID / DIGIKEY_CLIENT_SECRET / MOUSER_API_KEY / '
              'TRUSTEDPARTS_API_KEY / NEXAR_CLIENT_ID + NEXAR_CLIENT_SECRET.',
              file=sys.stderr)
        return EXIT_ERROR

    if args.clear_cache and cache is not None:
        cache.clear()

    names = _join_names([c.name for c in service.clients])
    log('Analyzing %s from %s against %s…'
        % (_plural(len(lines), 'part'), source, names))

    progress = _Progress(len(lines) * len(service.clients), enabled=not args.quiet)
    try:
        result = service.lookup_parts(lines, on_progress=progress.update)
    except Exception as err:
        progress.finish()
        print('error: %s' % err, file=sys.stderr)
        return EXIT_ERROR
    finally:
        if cache is not None:
            cache.flush()
    progress.finish()

    result['excluded'] = excluded

    if args.alternatives:
        code = attach_alternatives(result, log, paint)
        if code != EXIT_OK:
            return code

    summary = summarize_bom(result['rows'], result['suppliers'])

    if not args.quiet:
        show_table = args.table if args.table is not None else not args.output
        if show_table:
            print(render_parts_table(result, summary, paint))
            print()
        print(render_summary(result, summary, paint))

    if args.output:
        fmt = args.format or FORMAT_BY_EXTENSION.get(os.path.splitext(args.output)[1].lower())
        if not fmt:
            print('error: cannot tell the output format from %r — pass --format.' % args.output,
                  file=sys.stderr)
            return EXIT_ERROR
        try:
            WRITERS[fmt](args.output, result, summary)
        except OSError as err:
            print('error: could not write %s: %s' % (args.output, err), file=sys.stderr)
            return EXIT_ERROR
        log('\nWrote %s' % paint(args.output, 'bold'))

    if args.lead_time:
        code = write_lead_time_report(args, result, source, log, paint)
        if code != EXIT_OK:
            return code

    if args.dmsms:
        code = write_dmsms_form(args, result, source, log, paint)
        if code != EXIT_OK:
            return code

    return check_exit(args.fail_on, summary)


def check_tls(host, paint):
    """Say whether this machine can verify a supplier's certificate, and why not.

    Worth its own command because a TLS failure reaches a buyer as a red cell
    on every line of a BOM, and the thing that has to change is on their
    machine rather than in the tool.
    """
    report = tls_module.report()
    print('OpenSSL:        %s' % report['opensslVersion'])
    print('Strict X.509:   %s' % (
        'on (Python 3.13 and later)' if report['strictByDefault'] else 'off'))
    if report['caBundleVariable']:
        state = 'found' if report['caBundleExists'] else paint('MISSING', 'red')
        print('CA bundle:      %s=%s (%s)'
              % (report['caBundleVariable'], report['caBundlePath'], state))
    else:
        print('CA bundle:      %s' % paint('(none configured)', 'dim'))
        print('                using this machine\'s own trust store: %s'
              % (report['defaultPaths']['cafile'] or report['defaultPaths']['capath']))
    if report['relaxed']:
        print('Strictness:     %s' % paint(
            'relaxed by %s — chain, hostname and expiry still verified'
            % tls_module.RELAX_VAR, 'yellow'))
    print()

    url = 'https://%s/' % str(host).strip().lstrip('https://').strip('/')
    print('Connecting to %s…' % url)
    try:
        request_json(url, timeout=15, retries=0)
    except HttpError as err:
        message = str(err)
        if 'certificate' in message.lower():
            print(paint('The certificate did not verify.', 'red'))
            print()
            for sentence in _wrap_sentences(message):
                print('  ' + sentence)
            return EXIT_ERROR
        if err.status:
            # A 401 or 404 from a host that does not serve an unauthenticated
            # GET still means the handshake succeeded, which is the question.
            print(paint('The certificate verified.', 'green'),
                  'The request itself returned: %s' % message)
            return EXIT_OK
        print(paint('Could not reach %s.' % host, 'yellow'), message)
        print('  The connection failed before TLS, so this says nothing about the '
              'certificate either way.')
        return EXIT_ERROR
    except Exception as err:
        print(paint('Could not connect.', 'red'), err)
        return EXIT_ERROR

    print(paint('The certificate verified.', 'green'))
    return EXIT_OK


def _wrap_sentences(text, width=86):
    import textwrap
    return textwrap.wrap(text, width)


def check_nexar(paint):
    """Exchange the credentials for a token and say what happened.

    Worth its own command because an alternatives run reaches the token
    endpoint through two layers of UI, and this is the question you actually
    want answered: do these credentials work, and if not, what did Nexar say.
    """
    client = nexar_module.client_from_env()
    print('Token endpoint: %s' % client.token_url)
    print('Client ID:      %s' % (
        (client.client_id[:6] + '…') if client.client_id else paint('(not set)', 'red')))
    print('Secret:         %s' % (
        'set (%d characters)' % len(client.client_secret) if client.client_secret
        else paint('(not set)', 'red')))
    print('Scope asked:    %s' % (client.scope or '(none)'))
    print()

    if not client.configured:
        print('error: set NEXAR_CLIENT_ID and NEXAR_CLIENT_SECRET in .env first',
              file=sys.stderr)
        return EXIT_ERROR

    try:
        token = client.get_token()
    except Exception as err:
        print(paint('Failed.', 'red'), err)
        print()
        print('If the scope is the problem, NEXAR_SCOPE= (empty) asks for none at all.')
        return EXIT_ERROR

    print(paint('Token received.', 'green'), '%d characters, scope %s.' % (
        len(token), client.scope_used or '(none)'))
    if client.scope_used != client.scope:
        print('Note: "%s" was refused, so the token was requested without a scope. '
              'Set NEXAR_SCOPE= in .env to make that the default.' % client.scope)

    # Two queries, checked separately because they fail separately: part search
    # is what puts Nexar in the comparison, and similarParts is an extra that
    # not every plan carries. A plan without the second is still worth having.
    print()
    print('Trying the part search query…')
    try:
        record = client.fetch_records([{'mpn': 'LM358DR', 'quantity': 10}]).get('LM358DR')
    except Exception as err:
        print(paint('Part search failed.', 'red'), err)
        print()
        print('Auth is fine, so this is the GraphQL query rather than the credentials. '
              'NEXAR_SEARCH_QUERY_FILE can point at a corrected one.')
        return EXIT_ERROR

    if isinstance(record, dict):
        print(paint('Part search works.', 'green'), 'Matched %s from %d seller offer(s)%s.' % (
            record.get('manufacturerPartNumber') or '(nothing)',
            len(record.get('variations') or []),
            ', via the per-part query' if client._batch_unsupported else ''))
    else:
        # A miss is a working query with nothing to say, not a broken one.
        print(paint('Part search works.', 'green'),
              'Nexar had no seller for the test part, which is an answer, not a failure.')

    print()
    print('Trying the alternatives query…')
    try:
        found = client.find_alternatives({'mpn': 'LM358'})
    except Exception as err:
        print(paint('Alternatives are not available.', 'yellow'), err)
        print()
        print('Part search above still works, so Nexar will appear as a supplier column; '
              'only Find alternatives is affected. similarParts is not on every Nexar plan. '
              'NEXAR_QUERY_FILE can point at a corrected query if it is the query rather '
              'than the plan.')
        return EXIT_OK

    matched = found.get('matched')
    print(paint('Alternatives work.', 'green'), 'Matched %s, %d alternative(s).' % (
        (matched or {}).get('mpn') or '(nothing)', len(found.get('alternatives') or [])))
    return EXIT_OK


def attach_alternatives(result, log, paint):
    """Ask Nexar about the at-risk parts, and only those.

    A healthy part has nothing to replace, and asking about one spends a
    free-tier call to be told so.
    """
    nexar = nexar_module.client_from_env()
    if not nexar.configured:
        print('error: --alternatives needs NEXAR_CLIENT_ID and NEXAR_CLIENT_SECRET in .env',
              file=sys.stderr)
        return EXIT_ERROR

    rows = dmsms_module.candidate_rows(result)
    if not rows:
        log(paint('No at-risk parts, so nothing to find alternatives for.', 'dim'))
        return EXIT_OK

    log('Asking %s about %s…' % (nexar.name, _plural(len(rows), 'at-risk part')))
    found = 0
    failures = 0
    for row in rows:
        try:
            answer = nexar.find_alternatives(row)
        except Exception as err:
            failures += 1
            log(paint('  %s: %s' % (row.get('mpn'), err), 'dim'))
            continue
        alternatives = answer.get('alternatives') or []
        row['alternatives'] = alternatives
        if alternatives:
            found += 1
            row['suggestedReplacement'] = '; '.join(
                '%s%s' % (a['mpn'], ' (%s)' % a['manufacturer'] if a.get('manufacturer') else '')
                for a in alternatives[:2]
            )

    log('%s of %s have alternatives%s.' % (
        found, _plural(len(rows), 'at-risk part'),
        ', %d lookup failed' % failures if failures else ''))
    return EXIT_OK


def write_dmsms_form(args, result, source, log, paint):
    """Every at-risk part goes on the form; the browser is where you pick."""
    wanted = args.dmsms_statuses
    rows = dmsms_module.candidate_rows(result)
    if wanted:
        allowed = [w.strip().lower() for w in wanted]
        rows = [r for r in rows
                if str(r['comparison'].get('lifecycle') or '').lower() in allowed]

    if not rows:
        print('error: no at-risk parts to put on a DMSMS form.', file=sys.stderr)
        return EXIT_ERROR

    for row in rows:
        row['assembly'] = source

    try:
        dmsms_module.write_form(args.dmsms, rows, {
            'program': args.program,
            'scope': source,
        })
    except OSError as err:
        print('error: could not write %s: %s' % (args.dmsms, err), file=sys.stderr)
        return EXIT_ERROR

    log('Wrote %s — %s on the DMSMS form'
        % (paint(args.dmsms, 'bold'), _plural(len(rows), 'part')))
    return EXIT_OK


# ── Input ───────────────────────────────────────────────────────────────────

def read_bom(args):
    """Return (lines, source-label). Honours any --*-column overrides."""
    if args.parts:
        lines = parse_pasted('\n'.join(args.parts))
        if not lines:
            raise ValueError('no usable part numbers in --part')
        if args.list_columns:
            print('--part takes part numbers directly; column mapping does not apply.')
        return lines, _plural(len(lines), 'part number')

    if args.bom is None:
        raise ValueError('give a BOM file, - to read stdin, or --part to look up a part number')

    if args.bom == '-':
        lines = parse_pasted(sys.stdin.read())
        if args.list_columns:
            print('stdin is read as one part number per line; column mapping does not apply.')
        return lines, 'stdin'

    with open(args.bom, 'rb') as handle:
        data = handle.read()
    grid = parse_workbook(data, args.bom)
    parsed = extract_bom(grid)
    mapping = apply_overrides(parsed['mapping'], parsed['headers'], args)

    if args.list_columns:
        print_columns(parsed, mapping)

    if mapping != parsed['mapping']:
        # Re-derive from the raw grid so overrides take effect.
        start = parsed['headerRow'] + 1
        lines = []
        for index, row in enumerate(grid[start:]):
            if not row or all(not str(cell or '').strip() for cell in row):
                continue
            line = line_from_row(row, mapping, start + index)
            if line['mpn']:
                lines.append(line)
    else:
        lines = parsed['lines']

    return lines, os.path.basename(args.bom)


def apply_overrides(mapping, headers, args):
    resolved = dict(mapping)
    squashed = [str(h or '').strip().lower() for h in headers]

    for field in FIELD_ORDER:
        value = getattr(args, '%s_column' % field, None)
        if value is None:
            continue
        if value == '':
            resolved.pop(field, None)
            continue
        try:
            index = int(value)
        except ValueError:
            try:
                index = squashed.index(str(value).strip().lower())
            except ValueError:
                raise ValueError(
                    'no column named %r. Available: %s'
                    % (value, ', '.join(h for h in headers if h) or '(none detected)')
                )
        if index < 0 or index >= max(len(headers), 1):
            raise ValueError('column index %d is out of range (0-%d)' % (index, len(headers) - 1))
        resolved[field] = index
    return resolved


def print_columns(parsed, mapping):
    print('Header detected on row %d.' % (parsed['headerRow'] + 1))
    print()
    print('  %-4s %-32s %s' % ('IDX', 'HEADER', 'MAPPED TO'))
    reverse = {index: field for field, index in mapping.items()}
    for index, header in enumerate(parsed['headers']):
        print('  %-4d %-32s %s' % (index, truncate(header or '(blank)', 32), reverse.get(index, '')))
    print()
    unmapped = [f for f in FIELD_ORDER if f not in mapping]
    if unmapped:
        print('Not mapped: %s' % ', '.join(unmapped))
    print('Override with e.g. --mpn-column "Mfr. Part #" or --mpn-column 3')


def parse_pasted(text):
    """One part number per line, optional quantity after a comma or tab."""
    lines = []
    for index, raw in enumerate(text.splitlines()):
        stripped = raw.strip()
        if not stripped or stripped.startswith('#'):
            continue
        parts = [clean_cell(p) for p in stripped.replace('\t', ',').split(',')]
        mpn = parts[0]
        if not mpn:
            continue
        quantity = 1
        if len(parts) > 1:
            digits = ''.join(ch for ch in parts[1] if ch.isdigit())
            if digits:
                quantity = max(1, int(digits))
        lines.append({
            'row': index + 1, 'mpn': mpn, 'quantity': quantity,
            'reference': None,
            'manufacturer': parts[2] if len(parts) > 2 and parts[2] else None,
            'description': None,
        })
    return lines


def build_service(args):
    match_mode = args.match or str(
        os.environ.get('MPN_MATCH') or MATCH_EXACT).strip().lower()
    if match_mode not in MATCH_MODES:
        match_mode = MATCH_EXACT

    digikey = DigiKeyClient(
        client_id=os.environ.get('DIGIKEY_CLIENT_ID'),
        client_secret=os.environ.get('DIGIKEY_CLIENT_SECRET'),
        sandbox=str(os.environ.get('DIGIKEY_SANDBOX', '')).strip().lower() in ('1', 'true', 'yes'),
        site=os.environ.get('DIGIKEY_SITE'),
        language=os.environ.get('DIGIKEY_LANGUAGE'),
        currency=os.environ.get('DIGIKEY_CURRENCY'),
        match_mode=match_mode,
    )
    mouser = MouserClient(
        api_key=os.environ.get('MOUSER_API_KEY'),
        currency=os.environ.get('MOUSER_CURRENCY'),
        match_mode=match_mode,
    )

    trustedparts = TrustedPartsClient(
        api_key=os.environ.get('TRUSTEDPARTS_API_KEY'),
        currency=os.environ.get('TRUSTEDPARTS_CURRENCY') or os.environ.get('DIGIKEY_CURRENCY'),
        country=os.environ.get('TRUSTEDPARTS_COUNTRY'),
        language=os.environ.get('TRUSTEDPARTS_LANGUAGE'),
        user_agent=os.environ.get('TRUSTEDPARTS_USER_AGENT'),
        distributors=[d.strip() for d in str(os.environ.get('TRUSTEDPARTS_DISTRIBUTORS') or '').split(',') if d.strip()],
        in_stock_only=str(os.environ.get('TRUSTEDPARTS_IN_STOCK_ONLY', '')).strip().lower() in ('1', 'true', 'yes'),
        use_cached_data=str(os.environ.get('TRUSTEDPARTS_USE_CACHED_DATA', '')).strip().lower() in ('1', 'true', 'yes'),
        # The hour and day windows outlive a single CLI run, so the ledger is
        # kept beside the part cache and follows the same opt-out.
        limiter=trustedparts_module.limiter_from_env(
            default_store=None if os.environ.get('CACHE_FILE') == 'none'
            else os.path.join(BASE_DIR, '.cache', 'trustedparts-rate.json')),
        max_wait=trustedparts_module.max_wait_from_env(),
    )

    # Nexar is both a supplier column and, separately, where --alternatives
    # comes from. Only the first is built here.
    nexar = nexar_module.client_from_env(match_mode=match_mode)

    # Credentials set for --alternatives alone should not silently start
    # spending a metered quota on every line of every BOM.
    if str(os.environ.get('SKIP_NEXAR_SUPPLIER', '')).strip().lower() in ('1', 'true', 'yes'):
        clients = [digikey, mouser, trustedparts]
    else:
        clients = [digikey, mouser, trustedparts, nexar]
    if args.supplier:
        wanted = set(args.supplier)
        clients = [c for c in clients if c.id in wanted]

    cache = None
    if not args.no_cache:
        cache_file = os.environ.get('CACHE_FILE')
        path = None if cache_file == 'none' else (cache_file or os.path.join(BASE_DIR, '.cache', 'parts.json'))
        try:
            ttl = float(os.environ.get('CACHE_TTL_HOURS') or 6)
        except ValueError:
            ttl = 6.0
        cache = PartCache(ttl_seconds=ttl * 3600, path=path)

    try:
        concurrency = int(os.environ.get('LOOKUP_CONCURRENCY') or 3)
    except ValueError:
        concurrency = 3

    return LookupService(
        clients=clients,
        cache=cache,
        concurrency=concurrency,
        include_alternates=not getattr(args, 'no_alternates', False),
    ), cache


# ── Output ──────────────────────────────────────────────────────────────────

class _Progress:
    """A single rewritten line on stderr, so stdout stays pipeable."""

    def __init__(self, total, enabled=True):
        self.total = max(1, total)
        self.enabled = enabled and sys.stderr.isatty()
        self.width = 0

    def update(self, progress):
        if not self.enabled:
            return
        done, total = progress['completed'], progress['total']
        bars = int(24 * done / max(1, total))
        text = '  [%s%s] %d/%d  %s' % (
            '#' * bars, '.' * (24 - bars), done, total,
            truncate(progress.get('mpn') or '', 28),
        )
        self.width = max(self.width, len(text))
        sys.stderr.write('\r' + text.ljust(self.width))
        sys.stderr.flush()

    def finish(self):
        if self.enabled and self.width:
            sys.stderr.write('\r' + ' ' * self.width + '\r')
            sys.stderr.flush()


def render_parts_table(result, summary, paint):
    suppliers = result['suppliers']
    currency = summary.get('currency') or 'USD'

    headers = ['ROW', 'PART', 'QTY']
    aligns = ['right', 'left', 'right']
    for supplier in suppliers:
        headers += ['%s STOCK' % supplier['name'].upper(), 'LEAD', 'EXT']
        aligns += ['right', 'left', 'right']
    headers += ['BEST', 'LIFECYCLE']
    aligns += ['left', 'left']

    rows = []
    for row in result['rows']:
        comparison = row['comparison']
        record = [str(row.get('row')), truncate(row.get('mpn'), 28), integer(row.get('quantity'))]
        for supplier in suppliers:
            offer = row['offers'].get(supplier['id'])
            if not offer or not offer.get('found'):
                dash = paint('—', 'dim')
                record += [dash, dash, dash]
                continue
            stock = integer(offer.get('stock'))
            draw = _draw_from(comparison, supplier['name'])
            if draw is not None:
                stock = '%s %s' % (stock, paint('take %s' % integer(draw['take']), 'cyan'))
            extended = money(offer.get('extendedPrice'), currency)
            if comparison.get('bestPriceSupplier') == supplier['name']:
                extended = paint(extended, 'green')
            record += [stock, lead_label(offer), extended]

        record.append(comparison.get('recommendedSupplier') or paint('—', 'dim'))
        severity = comparison.get('lifecycleSeverity')
        label = comparison.get('lifecycle') or 'Unknown'
        label = {'Not Recommended for New Designs': 'NRND'}.get(label, label)
        colour = {'bad': 'red', 'warn': 'yellow', 'unknown': 'dim'}.get(severity)
        record.append(paint(label, colour) if colour else label)
        rows.append(record)

    return render_table(headers, rows, aligns, paint)


def render_summary(result, summary, paint):
    currency = summary.get('currency') or 'USD'
    out = [paint('Summary', 'bold')]
    out.append('  %-22s %s across %s'
               % ('Lines analyzed', summary['lines'], _plural(summary['totalQuantity'], 'unit')))

    for supplier in result['suppliers']:
        totals = summary['supplierTotals'][supplier['id']]
        note = []
        if totals['linesMissing']:
            note.append('%d not carried' % totals['linesMissing'])
        if totals['linesShort']:
            note.append('%d line%s it cannot cover alone'
                        % (totals['linesShort'], '' if totals['linesShort'] == 1 else 's'))
        suffix = paint('  (%s)' % ', '.join(note), 'yellow') if note else ''
        out.append('  %-22s %s%s' % ('%s cart' % supplier['name'],
                                     money(totals['total'], currency), suffix))

    if len(result['suppliers']) > 1:
        savings = summary.get('mixSavings')
        extra = ''
        if savings is not None and savings > 0:
            extra = paint('  (saves %s vs. single-sourcing)' % money(savings, currency), 'green')
        out.append('  %-22s %s%s' % ('Cheapest per line', money(summary['bestMixTotal'], currency), extra))

    stock_risk = sum(1 for r in result['rows'] if not r['comparison'].get('stockCovers'))
    lifecycle_risk = sum(1 for r in result['rows']
                         if r['comparison'].get('lifecycleSeverity') in ('bad', 'warn'))
    out.append('  %-22s %s' % ('Stock risk',
                               paint(stock_risk, 'red') if stock_risk else paint('0', 'green')))
    splits = [r for r in result['rows']
              if (r['comparison'].get('allocation') or {}).get('splitRequired')
              and r['comparison'].get('stockCovers')]
    if splits:
        out.append('  %-22s %s' % ('Split orders', paint(
            '%d line%s need more than one purchase order'
            % (len(splits), '' if len(splits) == 1 else 's'), 'cyan')))
    out.append('  %-22s %s' % ('Lifecycle risk',
                               paint(lifecycle_risk, 'yellow') if lifecycle_risk else paint('0', 'green')))
    if summary['notFoundLines']:
        out.append('  %-22s %s' % ('Not found', paint(summary['notFoundLines'], 'red')))

    stats = result['stats']
    out.append(paint('  %-22s %d live, %d cached%s'
                     % ('Queries', stats['apiCalls'], stats['cacheHits'],
                        ', %d failed' % stats['errors'] if stats['errors'] else ''), 'dim'))

    risks = summary.get('riskLines') or []
    if risks:
        by_mpn = {row['mpn']: row for row in result['rows']}
        out.append('')
        out.append(paint('Needs attention', 'bold'))
        for risk in risks[:20]:
            flags = '; '.join(f['text'] for f in risk.get('flags') or []) or 'see details'
            worst = max((f.get('level') for f in risk.get('flags') or []), default='info')
            colour = {'bad': 'red', 'warn': 'yellow'}.get(worst)
            marker = paint('•', colour) if colour else '•'
            out.append('  %s %-28s %s' % (marker, truncate(risk['mpn'], 28), truncate(flags, 78)))
            # The BOM already answered this one; say so rather than making
            # somebody open the workbook to find out.
            answer = _alternate_note(by_mpn.get(risk['mpn']))
            if answer:
                out.append(paint('    %s' % truncate(answer, 104), 'dim'))
        if len(risks) > 20:
            out.append(paint('  … and %d more' % (len(risks) - 20), 'dim'))

    return '\n'.join(out)


def _draw_from(comparison, supplier_name):
    """What the split plan takes from one supplier, if the plan covers the line."""
    if not comparison.get('stockCovers'):
        return None
    plan = comparison.get('allocation') or {}
    if not plan.get('splitRequired'):
        return None
    for line in plan.get('lines') or []:
        if line.get('supplier') == supplier_name:
            return line
    return None


def _alternate_note(row):
    """One line about the alternates this BOM named for a part in trouble."""
    entries = [a for a in ((row or {}).get('alternates') or [])
               if isinstance(a, dict) and a.get('mpn')]
    if not entries:
        return None
    usable = [a for a in entries if a.get('usable')]
    if usable:
        return 'approved %s available: %s' % (
            'alternate' if len(usable) == 1 else 'alternates',
            ', '.join(a['mpn'] for a in usable[:3]),
        )
    return 'approved %s (%s) %s not available' % (
        'alternate' if len(entries) == 1 else 'alternates',
        ', '.join(a['mpn'] for a in entries[:3]),
        'is' if len(entries) == 1 else 'are',
    )


def write_lead_time_report(args, result, source, log, paint):
    """Every looked-up part, banded by how soon it can arrive."""
    report = leadtime_module.build_report(result, scope=os.path.basename(source))
    try:
        report_module.write_lead_workbook(args.lead_time, report, {
            'name': os.path.basename(source),
            'generated': datetime.datetime.now().strftime('%Y-%m-%d %H:%M'),
        })
    except OSError as err:
        print('error: could not write %s: %s' % (args.lead_time, err), file=sys.stderr)
        return EXIT_ERROR

    counts = report['counts']
    log('\nWrote %s' % paint(args.lead_time, 'bold'))
    # The two bands worth acting on, said in the order they matter.
    missing = counts.get(leadtime_module.NONE, 0)
    if missing:
        log('  %s' % paint('%d part%s no supplier can provide' % (
            missing, '' if missing == 1 else 's'), 'red'))
    long_lead = counts.get(leadtime_module.LONG, 0)
    if long_lead:
        log('  %s' % paint('%d part%s more than %d weeks out' % (
            long_lead, '' if long_lead == 1 else 's',
            report['thresholds']['longDays'] // 7), 'yellow'))
    return EXIT_OK


def check_exit(fail_on, summary):
    if fail_on == 'notfound' and summary['notFoundLines']:
        return EXIT_FAILED_CHECK
    if fail_on == 'risk' and summary.get('riskLines'):
        return EXIT_FAILED_CHECK
    return EXIT_OK


def _use_color(args):
    if args.no_color or os.environ.get('NO_COLOR'):
        return False
    return sys.stdout.isatty()


def _make_logger(quiet):
    def log(message):
        if not quiet:
            print(message)
    return log


def _join_names(names):
    """"A", "A and B", "A, B and C"."""
    if len(names) <= 1:
        return names[0] if names else ''
    return '%s and %s' % (', '.join(names[:-1]), names[-1])


def _plural(count, noun):
    return '%s %s%s' % (format(int(count), ','), noun, '' if count == 1 else 's')


if __name__ == '__main__':
    sys.exit(main())
