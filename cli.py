#!/usr/bin/env python3
"""
GridTRX CLI — Command line interface for GridTRX accounting.
For AI agents and human accountants. Calls models.py directly.

Three modes:
    python cli.py                         # interactive mode, pick a client
    python cli.py /path/to/books.db       # open specific books
    python cli.py /path/to/books.db tb    # one-shot: run command and exit
"""
import cmd
import sys
import os
import csv
import io
import json
import re
import contextlib
import shlex
import tempfile
import textwrap
from datetime import datetime, timedelta

# Add script directory to path so we can import models
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import models

# v168 — a refusal must reach the shell. One-shot mode exits 1 when any
# command turned the request down, so a script can tell "posted" from
# "refused" without reading the words. Every refusal path calls _refused()
# so one-shot callers can rely on exit code 1 whenever a command refuses.
_REFUSED = False

def _gifi_label(code):
    if not code:
        return '(none yet: set it with  gifi <account> <code>)'
    return f"{code} {models.GIFI_CODES.get(code, '')}"

def _refused():
    """Record that the command refused. Returns None so `return _refused()`
    reads as the plain early return it replaces."""
    global _REFUSED
    _REFUSED = True
    return None

def _check_workspace(path):
    """Enforce GRIDTRX_WORKSPACE boundary. Refuses to operate if unset."""
    ws = os.environ.get('GRIDTRX_WORKSPACE', '')
    if not ws:
        print("  Error: GRIDTRX_WORKSPACE environment variable is not set.")
        print("  Set it to the directory containing your client books, e.g.:")
        print("    export GRIDTRX_WORKSPACE=~/clients")
        _refused()
        return False
    ws = os.path.realpath(os.path.expanduser(ws))
    resolved = os.path.realpath(os.path.expanduser(path))
    if not resolved.startswith(ws + os.sep) and resolved != ws:
        print(f"  Access denied: '{path}' is outside the workspace ({ws}).")
        _refused()
        return False
    return True

# ─── Formatting helpers ──────────────────────────────────────────

def fmt(cents):
    """Format cents as dollars. Negatives in parens."""
    if cents == 0:
        return '—'
    neg = cents < 0
    c = abs(cents)
    s = f"{c // 100:,}.{c % 100:02d}"
    return f"({s})" if neg else s

def fmt_plain(cents):
    """Format cents as plain number (for CSV/piping)."""
    if cents == 0:
        return '0.00'
    neg = cents < 0
    c = abs(cents)
    s = f"{c // 100:,}.{c % 100:02d}"
    return f"-{s}" if neg else s

def parse_amount(s):
    """Parse a dollar string to cents. Handles 1500, 1500.00, 1,500.00, (500), -500, 500-"""
    return models.parse_amount(s)

def _pin_cell(p):
    """A pin, as one column of plain text (v188)."""
    if not p:
        return ''
    if p['status'] == models.PIN_OK:
        return 'PIN ok'
    if p['status'] == models.PIN_GONE:
        return 'PIN line deleted'
    return f"PIN OFF pinned {fmt(p['pinned'])} diff {fmt(p['diff'])}"

def _pin_json(p):
    if not p:
        return None
    return {'pin_id': p['id'], 'account': p['account'], 'line_id': p['line_id'],
            'date': p['date'], 'description': p['description'],
            'pinned_cents': p['pinned'], 'current_cents': p['current'],
            'diff_cents': p['diff'], 'status': p['status'], 'note': p['memo']}

def table(headers, rows, alignments=None):
    """Print a formatted text table. alignments: 'l' left, 'r' right per column."""
    if not rows:
        print("  (no data)")
        return

    # Calculate column widths
    ncols = len(headers)
    widths = [len(h) for h in headers]
    for row in rows:
        for i, cell in enumerate(row):
            if i < ncols:
                widths[i] = max(widths[i], len(str(cell)))

    if not alignments:
        alignments = 'l' * ncols

    # Header
    hdr = ''
    for i, h in enumerate(headers):
        if alignments[i] == 'r':
            hdr += str(h).rjust(widths[i])
        else:
            hdr += str(h).ljust(widths[i])
        if i < ncols - 1:
            hdr += '  '
    print(f"  {hdr}")
    print(f"  {'─' * len(hdr)}")

    # Rows
    for row in rows:
        line = ''
        for i in range(ncols):
            cell = str(row[i]) if i < len(row) else ''
            if alignments[i] == 'r':
                line += cell.rjust(widths[i])
            else:
                line += cell.ljust(widths[i])
            if i < ncols - 1:
                line += '  '
        print(f"  {line}")


def resolve_account(name_or_id):
    """Resolve an account by name (case-insensitive) or by ID number."""
    if not name_or_id or not name_or_id.strip():
        print("  No account specified.")
        print("  Use 'accounts' to list all accounts, or 'find <query>' to search.")
        return _refused()
    name_or_id = name_or_id.strip()
    if name_or_id.isdigit():
        acct = models.get_account(int(name_or_id))
        if acct:
            return acct
    acct = models.get_account_by_name(name_or_id)
    if acct:
        return acct
    # Try partial match
    results = models.search_accounts(name_or_id)
    if len(results) == 1:
        return results[0]
    if len(results) > 1:
        print(f"  Ambiguous account '{name_or_id}'. Matches:")
        for r in results[:10]:
            print(f"    {r['name']:<20} {r['description']}")
        if len(results) > 10:
            print(f"    ... and {len(results) - 10} more")
        print(f"  Use the full account name, or try: find {name_or_id}")
        return _refused()
    print(f"  Account not found: '{name_or_id}'")
    print("  Use 'accounts' to list all accounts, or 'find <query>' to search.")
    return _refused()


# ─── CLI Shell ───────────────────────────────────────────────────

class GridCLI(cmd.Cmd):
    intro = None  # We print our own banner
    prompt = 'Grid> '

    def __init__(self):
        super().__init__()
        self.db_path = None
        self._json = False

    def onecmd(self, line):
        """v184: `--json` anywhere on a command line = this command's answer as
        JSON on stdout (amounts in integer cents, raw sign: + debit, - credit),
        for an agent to read without parsing a table. Taken off the line here,
        so every command sees its usual arguments."""
        global _REFUSED
        # `gifi export ... --json <file>` writes the T2 figures TO a file: there
        # --json takes a value and is that command's own option, not the switch.
        words = (line or '').lower().split()
        own_option = words[:2] == ['gifi', 'export']
        self._json = not own_option and bool(re.search(r'(^|\s)--json(?=\s|$)', line or ''))
        if not self._json:
            return super().onecmd(line)
        line = re.sub(r'(^|\s)--json(?=\s|$)', ' ', line).strip()
        # With --json, stdout is JSON and nothing else: a command's own JSON
        # passes through; a refusal (or a command with no JSON form) is
        # wrapped, so an agent never has to parse prose to learn it was refused.
        prev, _REFUSED = _REFUSED, False
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                r = super().onecmd(line)
        except Exception as e:
            if 'readonly' in str(e).lower():
                _REFUSED = True
                buf.write(f"Read-only mode (--ro): cannot write to these books ({e}).\n")
                r = None
            else:
                raise
        finally:
            self._json = False
            refused = _REFUSED
            _REFUSED = prev or refused
        text = buf.getvalue()
        try:
            json.loads(text)
            print(text, end='')
        except ValueError:
            msg = '\n'.join(l.strip() for l in text.strip().splitlines() if l.strip())
            print(json.dumps({'ok': not refused, ('refused' if refused else 'message'): msg},
                             indent=1))
        return r

    def _out(self, data):
        """Print a command's answer as JSON (the --json switch)."""
        print(json.dumps(data, indent=1, default=str))
        return True

    def set_books(self, path, force=False, read_only=False, _trusted_temp=False):
        """Open a books.db file. force=True takes a stale lock (open --force).
        read_only=True opens SQLite mode=ro with zero writes and no lock file."""
        if not _trusted_temp and not _check_workspace(path):
            return False
        if not os.path.exists(path):
            print(f"  File not found: {path}")
            _refused()
            return False
        if read_only:
            try:
                models.open_readonly(path)
            except ValueError as e:
                print(f"  !! {e}")
                _refused()
                return False
            self.db_path = path
            company = models.get_meta('company_name', 'My Books')
            self.prompt = f'Grid/{company} [RO]> '
            print(f"  Opened (read-only): {company} ({path})")
            return True
        try:
            # gated open: integrity check → daily snapshot → migrate
            models.init_db(path, force_lock=force)
        except models.BooksLocked as e:
            # v130 — a refusal must carry the way out, here as much as on the
            # lock screen. Nobody should have to go and delete a file by hand.
            print(f"\n  !! {e.headline}")
            print(f"     {e.prog} · PID {e.pid} · {e.host} · since {e.started}")
            print(f"     {e.detail}")
            if e.warn:
                print(f"     {e.warn}")
            print(f"\n     {e.door}")
            print(f"     If you are sure, open it anyway:  open {path} --force\n")
            _refused()
            return False
        except ValueError as e:
            print(f"  !! {e}")
            _refused()
            return False
        if force:
            print("  !! lock cleared by the operator")
        for line in models.re_repair_note():
            print(f"  !! {line}")
        st = models.backup_status()
        if st['error']:
            print(f"  !! {st['note']}")
        elif st['note']:
            print(f"  {st['note']}")
        self.db_path = path
        name = models.get_meta('company_name', os.path.basename(os.path.dirname(path)))
        self.prompt = f'Grid/{name}> '
        print(f"  Opened: {name} ({path})")
        return True

    def _require_books(self):
        """Check that a books.db is open."""
        if not self.db_path:
            print("  No books open. Use: open <path/to/books.db>")
            print("  Or create new books: new <folder> [\"Company Name\"]")
            _refused()
            return False
        return True

    def _check_lock_date(self, date_str, verb='post'):
        """Check if a date is on or before the lock date. Returns True if OK.
        verb names what the operator was doing (post, delete) in the refusal."""
        lock = models.get_meta('lock_date', '')
        if lock and date_str <= lock:
            print(f"  Cannot {verb} on {date_str} — the books are locked through {lock}.")
            print(f"  The lock date prevents changes to transactions on or before that date.")
            print(f"  Use 'lock' to view the current lock date.")
            _refused()
            return False
        return True

    def _check_ceiling_date(self, date_str):
        """Check if a date is after the fiscal year end. Returns True if OK to post."""
        ceiling = models.fiscal_ceiling()
        if ceiling and date_str > ceiling:
            print(f"  Cannot post on {date_str} — fiscal year ends {ceiling}.")
            print(f"  Use 'ceiling next' to open the following year.")
            _refused()
            return False
        return True

    def _check_posting_account(self, acct):
        """Check that an account is a posting account. Returns True if OK."""
        if acct['account_type'] != 'posting':
            print(f"  Cannot post to '{acct['name']}' — it is a {acct['account_type']} account.")
            print(f"  You can only post to 'posting' accounts.")
            print(f"  Use 'accounts posting' to see all posting accounts.")
            _refused()
            return False
        return True

    # ─── help ────────────────────────────────────────────────────

    def do_help(self, arg):
        """Show available commands."""
        if arg:
            # Delegate to specific command help
            super().do_help(arg)
            return
        print("""
  Grid CLI — Commands
  ═══════════════════
  All amounts are RAW: positive = Debit, negative (parens) = Credit.
  No normal-balance sign flipping.
  One-shot (cli.py <books> <command> ...) exits 1 when the command refuses.

  NAVIGATION
    open <path>              Open a books.db file
    close                    Close current books
    info                     Show company info and stats
    library [path]           List clients in library folder

  SETUP
    new <folder> ["Company Name"] [MM-DD] [--type services|retail|construction]
      Create new client books with default chart of accounts.
      Example: new ~/clients/acme "Acme Corp" 03-31

    company ["Name"]         Show or set the company name on the statements

    state                    Where the books stand, in one call (add --json for an agent)

    taxcode <CODE> <rate> [--paid A] [--collected A] [--desc t] | taxcode delete <CODE>
      Add, change or delete a tax code (taxcodes lists them).

    postbatch [--file f.json] [--dry-run]
      Post many entries from JSON (file or stdin) as ONE batch, all or nothing.

    Any read command takes --json: check, info, state, tb, balance, ledger,
    accounts, search, rules, reports, taxcodes, reconcile, openings, lock,
    imports, leadsheet, gifi. Amounts are integer cents, + debit / - credit.

    backup | restore [<snapshot>]
      Snapshot the books now / list snapshots, or put one back (the current books
      are set aside in backups/before-restore-<time>/, never deleted).

    version [--json]
      This GridTRX release, book format, and the open books' format stamp.

    openings [<file.csv> [--expect <RE>] | delete]
      Opening balances (conversion); --expect refuses unless RE ties.

    addaccount <name> <D|C> <description> --report <BS|IS> [--after <acct>] [--total <TOTAL>] [--num <n>] [--gifi <code>]
      Add a posting account AND put it on a statement. D = debit-normal, C = credit-normal.
      Give its CRA GIFI code when you know it (gifi find <word>).
      Example: addaccount EX.DUES D "Dues and Memberships" --report IS --after EX.RENT --gifi 8760

    gifi [missing | find <word> | <account> <code|clear> [--else <code>] | load <csv> | export [to] [from] [--json f]]
      GIFI codes: posting accounts only, from the CRA list; the prior-year T2's
      code first (gifi load). --else = the other side of an asset/liability
      pair. The export refuses while an account with a balance is uncoded.

    leadsheet [missing | show [<code>] | <account> <code|clear>]
      Lead sheets (the working-paper letter): with no argument, every account's
      lead sheet beside its GIFI code. Set the two together; each checks the other.

    interco [<account> [as-of] | link <account> <book> <their account> | unlink <account>]
      Due to (from) a related company: checks it against that company's books.

    placeaccount <account> <report> [--after <line>] [--total <TOTAL>] [--indent N]
      Put an existing account, or a total, on a statement (--after inherits the
      neighbour's total; after a heading, line:<id>, name the --total).

    moveaccount <account> <report> [--after <line>] [--total <TOTAL>]
      Move a line already on a statement; it rolls into the neighbour's total,
      or the named one, which may have nothing in it yet.

    reportlines <report>
      Every line on a statement with its id: headings, rules, blanks, totals.

    addline <report> --after <line> [--heading "text"] [--rule single|double]
      Add a heading, a rule, or (neither) a blank line. <line> is an account,
      or line:<id> from reportlines.

    delline <report> <id>
      Remove a heading, a rule or a blank line.

    editline <report> <line> "text"
      Set a line's own text; "" clears it, and it reads the account's description.

    deltotal <total> <report> [--into <TOTAL> | --unlink]
      Take a total off a statement; what rolled into it rolls into --into,
      or (--unlink) simply stops rolling into it, keeping its other totals.

    unlinktotal <report> <line> <total>
      Take one total-to link off a line (any line, a total too); its other
      totals stay. Refused if the line would roll into nothing.

    delreport <report> [--unlink [--apply]]
      Delete a report, its lines, and the accounts left on no report (none may
      have postings). --unlink: also take off every link from other reports
      into accounts that live only on it; shows the plan, --apply does it.

    delaccount <account>
      Remove an EMPTY posting account: its statement line(s), then the account.

    editaccount <name> [--desc "text"] [--num "1000"]
      Edit an account's description or account number.
      Example: editaccount EX.RENT --desc "Office Rent" --num "5200"

  ACCOUNTS
    accounts [posting|total]  List all accounts (optional filter)
    account <name>           Show account details
    find <query>             Search accounts by name

  LEDGER
    ledger <account> [from] [to]    Show account ledger
      Examples: ledger BANK.CHQ
                ledger BANK.CHQ 2025-01-01 2025-03-31

    pin <account> <txn> [balance | =] ["note"]
      Pin the running balance at that entry (raw +Dr/-Cr). <txn> is the Txn
      number the ledger shows (or L<line id>). Blank or = takes the balance as
      it stands now. Pinning a pinned entry updates it. Posts nothing.
    unpin <account> <txn>       Remove a pin
    pins [account] [--off]      Every pin and whether it still ties; --off lists
                                only the ones that don't, and exits 1 if any

  WHO DID WHAT
    whoami                   Who this CLI acts as (GRID_AGENT="Name" names you; else AI)
    users                    Everyone who has worked in these books
    log [n] [--txn id] [--who XX] [--since date] [--action a]
                             The audit log, newest last

  TRANSACTIONS
    post <date> <desc> <amount> <debit_acct> <credit_acct>
      Post a simple 2-line transaction.
      Example: post 2025-03-01 "Rent" 1500.00 EX.RENT BANK.CHQ

    postx <date> <desc>
      Post a multi-line transaction (interactive).

    importcsv <csvfile> <bank_account> --expect <closing balance> | --no-expect [--dry-run] [--json]
      Import a bank CSV, rules decide the accounts. ALL OR NOTHING, and refused
      unless the bank ties to the statement's closing balance (--expect).
      Example: importcsv statements/jan2025.csv BANK.CHQ --expect 12,345.67

    importofx <ofxfile> <bank_account> --expect <closing balance> | --no-expect [--dry-run] [--json]
      The same for an OFX/QBO file (a bank id already in the books is skipped).

    importgl <csvfile> <account> [--expect <balance> | --no-expect] [--dry-run] [--json]
      Import a pre-categorized GL CSV (Date, Description, Amount, CrossAccount).
      No rules applied. All or nothing, one batch.

    imports [<n>] | unimport <batch>
      List recent import batches / remove one whole (the browser's Undo).

    importaje <file> [ref_prefix]
      Import CaseWare AJE export (IIF or Venice format).
      Maps CsW accounts to Grid accounts, posts all entries.
      Example: importaje cwquickb.iif 25AJE

    edit <txn_id>            Show transaction details
    delete <txn_id>          Delete a transaction
    recode <txn_id> <from> <to> [tax]  Change one line's account in place
    search <query> [--all]   Search transactions (first 100, says so; --all = every one)

  REPORTS
    tb [as-of-date]          Trial balance
    report <name>            Run a report (BS, IS, etc.)
    reports                  List all reports
    balance <account>        Show account balance

  EXPORT
    exportcsv <report> [filename] [from_date] [to_date]
      Export a report to CSV file.
      Example: exportcsv IS income_2025.csv 2025-01-01 2025-12-31

    exporttb [filename] [as-of-date]
      Export trial balance to CSV file.
      Example: exporttb trial_balance.csv 2025-12-31

    exportwriteup [filename] [--as-at YYYY-MM-DD]
      The write-up / working-paper handoff JSON. --as-at reads an earlier year
      end of the same book; nothing is written to the book.
      Example: exportwriteup --as-at 2024-07-31

  INVOICING
    contact <account> [--name N] [--email E] [--address A] [--terms D] [--pay-url U] [--json]
      Show or set customer billing contact details on an AR account.

    invoicesettings [--address A] [--email E] [--tax-number T] [--pay-url U] [--note N] [--terms D] [--currency C] [--json]
      Show or set company invoice header and payment defaults.

    invoice <txn_id> [--pay-url U] [--due YYYY-MM-DD] [--note N] [--customer ACCT] [--out FILE] [--json]
      Render a posted AR transaction to a PDF invoice and return an email_draft
      payload for analog attachment or AI agent delivery (Stripe/Gmail/Outlook).

  RULES
    rules                    List import rules
    learnrules [acct]        Mine history for rules (--accept to write them)
    addrule <keyword> <account> [tax_code] [priority]
      Example: addrule NETFLIX EX.COMP G5 10

    editrule <id> <keyword> <account> [tax_code] [priority]
      Edit an existing import rule.
      Example: editrule 5 NETFLIX EX.COMP G5 20

    delrule <id>             Delete an import rule

  FISCAL
    aje [...]                 Adjusting entries — years, entries, post, delete
    fye [YYYY-MM-DD]          Show or set the fiscal year end being worked on
    ceiling [cy|next]         How far past that year-end posting stays open
    validate                  Validate report chain (IS→NI→RE, totals, BS balance)

  OTHER
    reconcile <account> [list [as-of] | clear <tag> <line_id>... | reopen <line_id>...]
                             Bank rec: summary, uncleared lines, mark cleared
    taxcodes                 List tax codes
    lock [date [--reopen | --accept "reason"] | none --reopen | history]
                             Lock date; moving it back needs --reopen and is recorded
    help                     This help
    quit                     Exit
""")

    # ─── open / close ────────────────────────────────────────────

    def do_open(self, arg):
        """Open a books.db file. Usage: open <path/to/books.db> [--force]
        --force takes the books from a stale lock — the same deliberate door
        F3 offers on the web lock screen."""
        arg = arg.strip()
        force = False
        for flag in ('--force', '-f'):
            if arg.endswith(flag):
                arg, force = arg[:-len(flag)].strip(), True
        arg = arg.strip().strip('"').strip("'")
        if not arg:
            print("  Usage: open <path/to/books.db> [--force]")
            print("  You can also point to a folder that contains books.db.")
            return _refused()
        path = os.path.expanduser(arg)
        if not _check_workspace(path):
            return
        if os.path.isdir(path):
            # Check for books.db inside
            db = os.path.join(path, 'books.db')
            if os.path.exists(db):
                path = db
            else:
                print(f"  No books.db found in {path}")
                print(f"  To create new books here: new {arg}")
                return _refused()
        if not os.path.exists(path):
            print(f"  File not found: {path}")
            folder = os.path.dirname(path) or arg
            print(f"  To create new books: new {folder}")
            return _refused()
        self.set_books(path, force=force)

    def do_close(self, arg):
        """Close the current books."""
        models.set_db_path(None)
        self.db_path = None
        self.prompt = 'Grid> '
        print("  Books closed.")

    def do_check(self, arg):
        """Check the books: is anything wrong, is anything outstanding. Usage: check"""
        if not self._require_books():
            return
        r = models.check_books()
        if self._json:
            st = [c['status'] for c in r['checks']]
            return self._out({'ok': 'error' not in st, 'errors': st.count('error'),
                              'attention': st.count('attention'), 'summary': r['summary'],
                              'checks': r['checks']})
        mark = {'ok': '  ok ', 'attention': '  ** ', 'error': ' !!! '}
        print()
        for c in r['checks']:
            print(f"{mark[c['status']]}{c['name']:<40} {c['detail']}")
        print(f"\n  {r['summary']}\n")

    def do_state(self, arg):
        """Where these books stand, in one call (v184). Usage: state [--json]
        Company, working year-end, ceiling, lock date, opening balances, every
        suspense account with money in it, every reconciled account's uncleared
        lines, the last import, and what check_books says is wrong or outstanding.
        An agent reads this before deciding its next move."""
        if not self._require_books():
            return
        st = models.state_snapshot()
        if self._json:
            return self._out(st)
        ck = st['check']
        print(f"  {st['company']}   working YE {st['working_year_end']}   ceiling "
              f"{st['ceiling'] or '(none)'}   lock {st['lock_date'] or '(none)'}")
        print(f"  Openings: {st['openings']}   Transactions: {st['transactions']:,}")
        for n, v in st['suspense'].items():
            print(f"  Suspense {n}: {v['lines']} line(s), {fmt(v['cents'])}")
        for n, v in st['unreconciled'].items():
            print(f"  Uncleared {n}: {v['lines']} line(s), {fmt(v['cents'])}")
        if st['last_import']:
            li = st['last_import']
            print(f"  Last import: {li['batch']} ({li['transactions']} txns, "
                  f"{li['date_from']} to {li['date_to']}, {li['account']})")
        print(f"  Check: {ck['summary']}")
        for c in ck['outstanding']:
            print(f"    {'!!!' if c['status'] == 'error' else ' **'} {c['name']}: {c['detail'][:90]}")

    def do_postbatch(self, arg):
        """Post many entries as ONE batch, all or nothing (v184).
        Usage: postbatch [--file entries.json] [--dry-run] [--json]
        Reads the entries from --file, or from stdin when no file is given:
            [{"date": "2025-03-01", "reference": "R1", "description": "Rent",
              "lines": [{"account": "EX.RENT", "cents": 150000, "tax": "G5"},
                        {"account": "BANK.CHQ", "cents": -150000}]}, ...]
        cents are whole cents, + debit / - credit. Optional "tax" on any line
        splits its gross cents via models.tax_split (to paid_account on purchase
        accounts, collected_account on revenue accounts). Every entry must balance
        and pass the same rules as `post`. One bad entry refuses them all, naming
        it; nothing is posted. The batch can be removed whole with `unimport <batch>`.
        Exit 0 posted (or the dry run passed), 1 refused, nothing changed."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        dry = '--dry-run' in parts
        parts = [p for p in parts if p != '--dry-run']
        opts, rest = _take_flags(parts, ('--file',))
        if opts is None or rest:
            print("  Usage: postbatch [--file entries.json] [--dry-run] [--json]")
            return _refused()
        try:
            if '--file' in opts:
                path = os.path.expanduser(opts['--file'])
                if not _check_workspace(path):
                    return
                with open(path, encoding='utf-8') as f:
                    entries = json.load(f)
            else:
                entries = json.load(sys.stdin)
        except (OSError, ValueError) as e:
            print(f"  Cannot read the entries: {e}")
            return _refused()
        try:
            r = models.post_entries(entries, dry_run=dry)
        except ValueError as e:
            if self._json:
                self._out({'ok': False, 'refused': str(e)})
            else:
                print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out(dict(r, ok=True))
        if r['dry_run']:
            print(f"  DRY RUN: {len(entries)} entries would post as one batch. Nothing posted.")
        else:
            print(f"  ✓ Posted {r['posted']} entries as batch {r['batch']} "
                  f"(txn {r['txn_ids'][0]}..{r['txn_ids'][-1]}). Undo: unimport {r['batch']}")

    def do_version(self, arg):
        """Which Grid this is, what the open books are stamped with, and whether
        the installed parts are the proven set. Usage: version [--json]"""
        pc = models.parts_check()
        book = None
        if self.db_path:
            fmt, rel = models.book_stamp()
            book = {'file': self.db_path, 'book_format': fmt, 'last_opened_by': rel}
        if self._json:
            return self._out({'grid_release': models.GRID_RELEASE,
                              'book_format': models.BOOK_FORMAT, 'books': book,
                              'parts_ok': pc['ok'], 'proven': pc['proven'],
                              'lock_file': pc['lock'],
                              'differs': [{'name': n, 'proven': w, 'installed': h}
                                          for n, w, h in pc['differs']],
                              'missing': [{'name': n, 'proven': w} for n, w in pc['missing']]})
        print(f"  Grid    GridTRX {models.GRID_RELEASE}, writes book format {models.BOOK_FORMAT}")
        if book:
            print(f"  Books   format {book['book_format']}, newest GridTRX to open them: "
                  f"release {book['last_opened_by'] or '(unstamped)'}")
        if not pc['lock']:
            return
        print(f"  Parts   proven {pc['proven'] or '(no date)'}: "
              + ("installed set matches" if pc['ok'] else
                 f"{len(pc['differs'])} DIFFER from the pinned set"))
        for n, w, h in pc['differs']:
            print(f"    !! {n} {h} installed, pinned {w}")
        if pc['missing']:
            print(f"  Not installed ({len(pc['missing'])}; fine unless that door is needed): "
                  + ', '.join(n for n, _ in pc['missing']))

    def do_backup(self, arg):
        """Snapshot the open books to backups/ (checkpointed, verified). Usage: backup"""
        if not self._require_books():
            return
        try:
            path = models.backup_books(force=True)
            snaps = models.list_backups()
            if self._json:
                return self._out({'ok': True, 'path': path, 'snapshots': len(snaps),
                                  'keep': models.BACKUP_KEEP})
            print(f"  Backed up: {path}")
            print(f"  {len(snaps)} snapshot(s) on file (newest {models.BACKUP_KEEP} kept)")
        except Exception as e:
            print(f"  !! Backup failed: {e}")
            _refused()

    def do_restore(self, arg):
        """Put a snapshot back as the books (v182). Usage:
             restore                 list these books' snapshots, newest last
             restore <snapshot>      restore that one (a file name from backups/)

        The current books.db and its -wal/-shm are MOVED to
        backups/before-restore-<time>/ first, so the restore can be undone; the
        snapshot then goes in with nothing beside it. Never copy a snapshot over
        books.db by hand: a leftover books.db-wal is replayed onto the copy, and
        the "restored" books come back with the work you meant to remove.

        Works on books too damaged to open:  cli.py <books.db> restore <snapshot>
        """
        path = models.get_db_path()
        if not path:
            print("  No books open. Usage: cli.py <books.db> restore [<snapshot>]")
            return _refused()
        res = _restore(path, _split_args(arg), as_json=self._json)
        if not models.get_db_path():      # the restore closed them:
            if self._json:
                with contextlib.redirect_stdout(io.StringIO()):
                    self.set_books(path)
            else:
                self.set_books(path)          # carry on in the restored books
        if self._json and res is not None:
            return self._out(res)

    def do_openings(self, arg):
        """Opening balances (conversion). Usage:
             openings                     — where these books stand
             openings <file.csv> [--expect <RE>]  — post a conversion from a CSV
             openings delete              — delete the conversion so it can be redone
             openings decline             — a brand-new client: no history to bring over

        CSV columns: account, description, amount — one row per line of the prior-year
        trial balance. amount is signed as Grid displays: a plain number is a DEBIT,
        (1000.00) or -1000.00 is a CREDIT. A header row (account,...) is skipped.
        Directive lines, anywhere before the data:
            date,YYYY-MM-DD          the conversion date (default: prior fiscal year end)
            expected_re,35065.00     the retained earnings the prior-year statements show,
                                     as a CREDIT — the post is REFUSED unless the computed
                                     residual ties to it (same as --expect)

        Retained earnings is NEVER in the file — Grid computes it as the residual and
        posts it to RE.OB, creates TRX.OPEN, and lands the whole thing atomically.
        """
        arg = _unquote(arg)
        if not self._require_books():
            return
        arg = (arg or '').strip()

        if not arg:
            st = models.openings_state()
            if self._json:
                return self._out(dict(st))
            print(f"  Status: {st['status']}")
            if st['status'] == 'posted':
                ob = models.get_account_by_name(models.OPENING_RE_ACCT)
                re_c = -models.get_account_balance(ob['id']) if ob else 0
                conv = models.get_account_by_name(models.CONVERSION_ACCT)
                print(f"  Converted at {st['conversion_date']} — {st['entry_count']} entries")
                print(f"  Opening retained earnings: {models.fmt_amount_plain(re_c)} CR")
                print(f"  {models.CONVERSION_ACCT}: "
                      f"{models.fmt_amount_plain(models.get_account_balance(conv['id']))} "
                      f"(must be 0.00)")
            elif st['status'] == 'needed':
                print(f"  Nothing posted yet. Default conversion date: {st['default_date']}")
                print(f"  Post one with:  openings <file.csv>")
            elif st['status'] == 'declined':
                print("  Brand-new client — started at zero, no conversion.")
            else:
                print("  These books have activity but no conversion entry.")
            return

        expect = None
        eparts = _split_args(arg)
        if '--expect' in eparts:
            k = eparts.index('--expect')
            if k + 1 >= len(eparts):
                print("  !! --expect needs the retained earnings figure, e.g. --expect 35065.00")
                return _refused()
            expect = eparts[k + 1]
            arg = ' '.join(eparts[:k] + eparts[k + 2:])

        if arg.lower() == 'decline':
            # v187: was browser-only (the agent could not say "no history")
            models.decline_openings()
            print("  Starting from zero: no opening balances. They can still be entered later.")
            return
        if arg.lower() == 'delete':
            try:
                n = models.delete_opening_balances()
                print(f"  Conversion deleted — {n} entries removed.")
            except ValueError as e:
                print(f"  !! {e}")
                _refused()
            return

        csv_path = os.path.expanduser(arg)
        if not _check_workspace(csv_path):
            return
        if not os.path.exists(csv_path):
            print(f"  !! File not found: {csv_path}")
            return _refused()
        date = models.default_conversion_date()
        rows = []
        with open(csv_path, 'r', encoding='utf-8-sig') as f:
            for n, raw in enumerate(csv.reader(f), start=1):
                if not raw or not any(c.strip() for c in raw):
                    continue
                key = raw[0].strip().lower()
                if key == 'date' and not rows:
                    date = raw[1].strip()
                    continue
                if key in ('expected_re', 'expected_retained_earnings') and not rows:
                    if expect is None:
                        expect = raw[1].strip() if len(raw) > 1 else ''
                    continue
                if key in ('account', 'acct'):
                    continue                                    # header, wherever it sits
                acct = raw[0].strip()
                desc = raw[1].strip() if len(raw) > 1 else ''
                amt = raw[2].strip() if len(raw) > 2 else ''
                try:
                    cents = models.parse_amount(amt) if amt else 0
                except ValueError:
                    print(f"  !! line {n} ({acct}): '{amt}' is not an amount")
                    return _refused()
                rows.append({'account': acct, 'description': desc, 'amount': cents})

        expected_cents = None
        if expect is not None and expect.strip():
            try:
                expected_cents = models.parse_amount(expect)
            except ValueError:
                print(f"  !! expected retained earnings '{expect}' is not an amount")
                return _refused()
        v = models.validate_opening_rows(date, rows, expected_cents)
        for r in v['rows']:
            if r['error']:
                print(f"  !! {r['account'] or '(no account)'}: {r['error']}")
            elif r['warning']:
                print(f"   ? {r['account']}: {r['warning']}")
        if not v['ok']:
            for e in v['errors']:
                print(f"  !! {e}")
            print("  Nothing posted.")
            return _refused()
        print(f"  Conversion date  : {date}")
        print(f"  Debits / Credits : {models.fmt_amount_plain(v['debit_cents'])} / "
              f"{models.fmt_amount_plain(v['credit_cents'])}")
        print(f"  Retained earnings: {models.fmt_amount_plain(v['re_credit_cents'])} CR  (computed)")
        print(f"  {v['re_note']}")
        try:
            res = models.post_opening_balances(date, rows, expected_cents)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        conv = models.get_account_by_name(models.CONVERSION_ACCT)
        print(f"  Posted {len(res['txn_ids'])} entries as {res['batch']}.")
        print(f"  {models.CONVERSION_ACCT} is now "
              f"{models.fmt_amount_plain(models.get_account_balance(conv['id']))}")

    def do_info(self, arg):
        """Show company info and database stats."""
        if not self._require_books():
            return
        name = models.get_meta('company_name', '(unnamed)')
        fye = models.get_meta('fiscal_year_end', '')
        fy = models.get_meta('fiscal_year', '')
        lock = models.get_meta('lock_date', '')
        accts = models.get_accounts()
        posting = [a for a in accts if a['account_type'] == 'posting']
        reports = models.get_reports()

        with models.get_db() as db:
            txn_count = db.execute("SELECT COUNT(*) FROM transactions").fetchone()[0]
            line_count = db.execute("SELECT COUNT(*) FROM lines").fetchone()[0]

        ceiling = models.fiscal_ceiling()
        mode = models.get_meta('fy_ceiling_mode', 'cy') or 'cy'
        anchor = models.fiscal_anchor()
        if self._json:
            return self._out({'company': name, 'working_year_end': anchor['cy_end'] if anchor else '',
                              'lock_date': lock, 'ceiling': ceiling or '', 'ceiling_mode': mode,
                              'file': self.db_path, 'size_bytes': os.path.getsize(self.db_path),
                              'posting_accounts': len(posting), 'total_accounts': len(accts) - len(posting),
                              'transactions': txn_count, 'lines': line_count,
                              'reports': [r['name'] for r in reports]})
        print(f"  Company:      {name}")
        print(f"  Working YE:   {anchor['cy_end'] if anchor else (fye + ' ' + fy)}")
        print(f"  Lock date:    {lock or '(none)'}")
        print(f"  FY ceiling:   {ceiling or '(none)'} ({'one year ahead' if mode == 'next' else 'same as working YE'})")
        print(f"  File:         {self.db_path}")
        print(f"  Size:         {os.path.getsize(self.db_path):,} bytes")
        print(f"  Accounts:     {len(posting)} posting, {len(accts) - len(posting)} total")
        print(f"  Transactions: {txn_count:,}")
        print(f"  Lines:        {line_count:,}")
        print(f"  Reports:      {', '.join(r['name'] for r in reports)}")

    def do_library(self, arg):
        """List clients in library folder. Usage: library [path]"""
        arg = arg.strip().strip('"').strip("'")
        config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'grid.json')
        if arg:
            lib_path = os.path.expanduser(arg)
        elif os.path.exists(config_path):
            with open(config_path) as f:
                cfg = json.load(f)
            lib_path = cfg.get('library_path', '')
        else:
            lib_path = ''

        if not lib_path or not os.path.isdir(lib_path):
            print("  No library path set. Usage: library <path>")
            return _refused()
        if not _check_workspace(lib_path):
            return

        if self._json:
            items = []
            for entry in sorted(os.listdir(lib_path)):
                client_dir = os.path.join(lib_path, entry)
                if os.path.isdir(client_dir):
                    db_p = os.path.join(client_dir, 'books.db')
                    has_db = os.path.exists(db_p)
                    items.append({
                        'client': entry,
                        'path': db_p if has_db else '',
                        'has_books': has_db,
                        'size_bytes': os.path.getsize(db_p) if has_db else 0,
                        'modified': datetime.fromtimestamp(os.path.getmtime(db_p)).strftime('%Y-%m-%d') if has_db else '',
                    })
            return self._out({'library': lib_path, 'clients': items})

        print(f"  Library: {lib_path}\n")
        rows = []
        for entry in sorted(os.listdir(lib_path)):
            client_dir = os.path.join(lib_path, entry)
            if os.path.isdir(client_dir):
                db_path = os.path.join(client_dir, 'books.db')
                if os.path.exists(db_path):
                    size = os.path.getsize(db_path)
                    mod = datetime.fromtimestamp(os.path.getmtime(db_path)).strftime('%Y-%m-%d')
                    rows.append((entry, f"{size:,}", mod, db_path))
                else:
                    rows.append((entry, '—', '—', '(no books.db)'))

        if rows:
            table(['Client', 'Size', 'Modified', 'Path'], rows, 'lrll')
        else:
            print("  (no client folders found)")

    # ─── new ──────────────────────────────────────────────────────

    def do_new(self, arg):
        """Create new client books with default chart of accounts.
        Usage: new <folder> ["Company Name"] [MM-DD] [--type services|retail|construction]

        Creates the folder if needed, initializes books.db with the full
        default chart of accounts, reports (BS, IS, AJE, TRX),
        import rules, and tax codes.

        Examples:
          new ~/clients/acme
          new ~/clients/acme "Acme Corp"
          new ~/clients/acme "Acme Corp" 03-31
        """
        opts, parts = _take_flags(_split_args(arg), ('--type',))
        if opts is None:
            return _refused()
        business_type = opts.get('--type', 'services')
        if not parts:
            print("  Usage: new <folder> [\"Company Name\"] [MM-DD] [--type services|retail|construction]")
            print("  Example: new ~/clients/acme \"Acme Corp\" 03-31")
            return _refused()

        folder = os.path.expanduser(parts[0])
        folder = os.path.abspath(folder)

        if not _check_workspace(folder):
            return

        # Company name: use arg or derive from folder name
        if len(parts) > 1:
            company_name = parts[1]
        else:
            company_name = os.path.basename(folder).replace('_', ' ').replace('-', ' ').title()

        # Fiscal year end: default 12-31
        fiscal_ye = '12-31'
        if len(parts) > 2:
            fye = parts[2].strip()
            # Validate MM-DD format
            try:
                datetime.strptime(f"2000-{fye}", '%Y-%m-%d')
                fiscal_ye = fye
            except ValueError:
                print(f"  Invalid fiscal year-end: '{fye}'")
                print("  Use MM-DD format, e.g. 12-31 or 03-31")
                return _refused()

        if business_type.strip().lower() not in models.BUSINESS_TYPES:
            print(f"  Invalid --type '{business_type}'. One of: {', '.join(models.BUSINESS_TYPES)}")
            for k, v in models.BUSINESS_TYPE_NOTE.items():
                print(f"    {k:<13} {v}")
            return _refused()

        db_path = os.path.join(folder, 'books.db')

        # Check if books already exist
        if os.path.exists(db_path):
            print(f"  Books already exist: {db_path}")
            print(f"  Use 'open {folder}' to open them.")
            return _refused()

        # Create folder if needed
        try:
            os.makedirs(folder, exist_ok=True)
        except OSError as e:
            print(f"  Cannot create folder: {folder}")
            print(f"  {e}")
            return _refused()

        # Create the books
        try:
            models.create_starter_books(db_path, company_name, fiscal_ye, business_type)
        except Exception as e:
            print(f"  Error creating books: {e}")
            return _refused()

        ceiling = models.fiscal_ceiling()
        if self._json:
            with contextlib.redirect_stdout(io.StringIO()):
                self.set_books(db_path)
            return self._out({'ok': True, 'company': company_name, 'folder': folder,
                              'db_path': db_path, 'fiscal_year_end': fiscal_ye,
                              'business_type': business_type, 'ceiling': ceiling or ''})
        print(f"  ✓ Created new books: {company_name}")
        print(f"    Folder:     {folder}")
        print(f"    Database:   {db_path}")
        print(f"    Fiscal YE:  {fiscal_ye}")
        print(f"    FY ceiling: {ceiling}")

        # Auto-open the new books
        self.set_books(db_path)

    # ─── accounts ────────────────────────────────────────────────

    def do_accounts(self, arg):
        """List all accounts. Usage: accounts [posting|total]"""
        arg = _unquote(arg)
        if not self._require_books():
            return
        accts = models.get_accounts()
        filter_type = arg.strip().lower() if arg else ''
        if filter_type and filter_type not in ('posting', 'total'):
            print(f"  Unknown filter: '{filter_type}'")
            print("  Usage: accounts [posting|total]")
            return _refused()
        if self._json:
            return self._out([{'account': a['name'], 'description': a['description'] or '',
                               'type': a['account_type'], 'normal_balance': a['normal_balance'],
                               'number': a['account_number'] or '', 'gifi': a['gifi_code'] or '',
                               'leadsheet': a['leadsheet'] or ''}
                              for a in accts if not filter_type or a['account_type'] == filter_type])
        rows = []
        for a in accts:
            if filter_type and a['account_type'] != filter_type:
                continue
            rows.append((
                a['name'],
                a['normal_balance'],
                a['account_type'][0].upper(),
                a['description'],
                a['account_number'] or ''
            ))
        if not rows and filter_type:
            print(f"  No {filter_type} accounts found.")
        else:
            table(['Account', 'N/B', 'T', 'Description', 'Number'], rows, 'llllr')

    def do_account(self, arg):
        """Show account details. Usage: account <name>"""
        arg = _unquote(arg)
        if not self._require_books():
            return
        if not arg.strip():
            print("  Usage: account <name>")
            print("  Example: account BANK.CHQ")
            return _refused()
        acct = resolve_account(arg.strip())
        if not acct:
            return
        raw = models.get_account_balance(acct['id'])
        rpt = models.find_report_for_account(acct['id'])
        if self._json:
            return self._out({
                'id': acct['id'], 'account': acct['name'], 'description': acct['description'] or '',
                'type': acct['account_type'], 'normal_balance': acct['normal_balance'],
                'account_number': acct['account_number'] or '',
                'gifi_code': acct['gifi_code'] or '',
                'gifi_code_else': acct['gifi_code_else'] or '',
                'leadsheet': acct['leadsheet'] or '',
                'cents': raw, 'report': rpt['name'] if rpt else '',
            })

        print(f"  Name:        {acct['name']}")
        print(f"  Description: {acct['description']}")
        print(f"  Type:        {acct['account_type']}")
        print(f"  Normal bal:  {'Debit' if acct['normal_balance'] == 'D' else 'Credit'}")
        print(f"  Number:      {acct['account_number'] or '(none)'}")
        print(f"  Raw balance: {fmt(raw)}  (+Dr / -Cr)")

        # Show which report it's on
        if rpt:
            print(f"  Report:      {rpt['name']}")
        else:
            print(f"  Report:      (not on any report)")

    def do_find(self, arg):
        """Search accounts. Usage: find <query>"""
        arg = _unquote(arg)
        if not self._require_books():
            return
        if not arg.strip():
            print("  Usage: find <query>")
            print("  Searches account names and descriptions.")
            print("  Example: find bank")
            return _refused()
        results = models.search_accounts(arg.strip())
        if self._json:
            return self._out({'query': arg.strip(), 'count': len(results),
                              'accounts': [{'id': a['id'], 'name': a['name'],
                                            'normal_balance': a['normal_balance'],
                                            'type': a['account_type'],
                                            'description': a['description'] or ''} for a in results]})
        if not results:
            print(f"  No accounts matching '{arg.strip()}'.")
            print("  Try a shorter or different search term, or use 'accounts' to list all.")
            return
        rows = [(a['name'], a['normal_balance'], a['description']) for a in results]
        table(['Account', 'N/B', 'Description'], rows)

    # ─── addaccount / editaccount ─────────────────────────────────

    def do_addaccount(self, arg):
        """Add a new account.
        Usage: addaccount <name> <D|C> <description> --report <BS|IS|..>
                          [--after <account>] [--total <TOTAL>] [--num <number>]
                          [--gifi <code>]
               addaccount <name> <D|C> <description> total

        D = debit-normal (assets, expenses)
        C = credit-normal (liabilities, equity, revenue)

        A posting account goes on a statement in the same step, or it is not
        created: its postings would drop off the statements. --after puts it
        directly below a neighbour and rolls it into the neighbour's total;
        --total names the total it rolls into (overrides the neighbour's).
        --gifi is the account's CRA GIFI code (`gifi find <word>`). Give one
        whenever you know it. Without it, the account takes its group's code
        only if every account in the group shares one (a customer list).
        A total takes no code.

        Examples:
          addaccount EX.DUES D "Dues and Memberships" --report IS --after EX.RENT --gifi 8760
          addaccount EX.PARKING D "Parking Expense" --report IS --total TOTEX
          addaccount TOTPARK D "Total Parking" total
        """
        if not self._require_books():
            return

        parts = _split_args(arg)
        opts, parts = _take_flags(parts, ('--report', '--after', '--total', '--num', '--gifi'))
        if opts is None:
            return _refused()
        if len(parts) < 3:
            print('  Usage: addaccount <name> <D|C> <description> --report <BS|IS> '
                  '[--after <account>] [--total <TOTAL>] [--num <number>]')
            print("  D = debit-normal (assets, expenses)")
            print("  C = credit-normal (liabilities, equity, revenue)")
            print('  Example: addaccount EX.PARKING D "Parking Expense" --report IS --after EX.RENT')
            return _refused()

        name = parts[0].upper()
        normal_balance = parts[1].upper()
        description = parts[2]
        account_type = parts[3].lower() if len(parts) > 3 else 'posting'

        # Validate normal balance
        if normal_balance not in ('D', 'C'):
            print(f"  Invalid normal balance: '{parts[1]}'")
            print("  Use D for debit-normal (assets, expenses)")
            print("  Use C for credit-normal (liabilities, equity, revenue)")
            return _refused()

        # Validate account type
        if account_type not in ('posting', 'total'):
            print(f"  Invalid account type: '{parts[3]}'")
            print("  Use 'posting' (you can post transactions to it)")
            print("  Use 'total' (it accumulates from other accounts via reports)")
            return _refused()

        # Check if account already exists
        existing = models.get_account_by_name(name)
        if existing:
            print(f"  Account '{name}' already exists.")
            print(f"  Use 'account {name}' to view it, or 'editaccount {name}' to modify it.")
            return _refused()

        if account_type == 'total':
            if opts.get('--gifi'):
                print("  !! A total account takes no GIFI code: code the accounts that "
                      "roll into it.")
                return _refused()
            try:
                models.add_account(name, normal_balance, description, 'total',
                                   opts.get('--num', ''))
            except Exception as e:
                print(f"  Error adding account: {e}")
                return _refused()
            print(f"  ✓ Total account added: {name} — {description}")
            return

        if not opts.get('--report'):
            print(f"  !! '{name}' was not created: a posting account must go on a statement.")
            print("     Add --report IS (or BS) and --after <neighbour> or --total <TOTAL>.")
            return _refused()
        try:
            r = models.add_account_placed(name, normal_balance, description,
                                          opts['--report'], opts.get('--after', ''),
                                          opts.get('--total', ''), opts.get('--num', ''),
                                          opts.get('--gifi', ''))
        except ValueError as e:
            print(f"  !! {e}")
            print(f"     '{name}' was not created.")
            return _refused()
        if self._json:
            return self._out({'ok': True, 'account': name, 'description': description,
                              'normal_balance': normal_balance, 'report': r['report'],
                              'total_to': r['total_to'], 'gifi_code': r['gifi_code']})
        print(f"  ✓ Account added: {name}")
        print(f"    Description:    {description}")
        print(f"    Normal balance: {'Debit' if normal_balance == 'D' else 'Credit'}")
        print(f"    On report:      {r['report']}, rolls into {r['total_to']}")
        print(f"    GIFI:           {_gifi_label(r['gifi_code'])}")

    def do_gifi(self, arg):
        """CRA GIFI codes on accounts (the codes the T2 is filed on).
        Usage: gifi                          every posting account and its code
               gifi missing                  accounts with a balance and no code
               gifi find <word|code>         search the CRA's list (RC4088)
               gifi <account> <code> [--else <code>]
                                             set an account's code; --else is the
                                             other half of an asset/liability pair
                                             for a balance that can sit on either
                                             side (due to/from related 1403/2860,
                                             shareholder loan 2781/1301, bank in
                                             overdraft 1000/2600): a debit balance
                                             files on the asset code, a credit on
                                             the liability code
               gifi <account> clear          remove both
               gifi load <file.csv>          apply a map: account,code[,else] per
                                             row (account name or account number),
                                             all or nothing
               gifi export [to] [from] [--json <file>]
                                             roll the books up by code for the T2:
                                             balance sheet AT 'to', income for the
                                             year ending 'to' (default: working YE)

        Only real (posting) accounts carry a code; a total takes none.
        PRECEDENCE: if the prior-year T2 is available, use the code it used for
        that account (gifi load). Otherwise the exact CRA item, else the most
        appropriate, else the block's generic item. Never guess: an uncoded
        account is a question, a wrong code files. The export refuses while any
        account with a balance is uncoded.
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        if not parts:
            rows = [a for a in models.get_accounts() if a['account_type'] == 'posting']
            if self._json:
                return self._out([{'account': a['name'], 'gifi_code': a['gifi_code'] or '',
                                   'gifi_code_else': a['gifi_code_else'] or '',
                                   'title': models.GIFI_CODES.get(a['gifi_code'] or '', ''),
                                   'description': a['description'] or ''} for a in rows])
            for a in rows:
                code = a['gifi_code'] or ''
                alt = a['gifi_code_else'] or ''
                print(f"  {a['name']:<14} {code or '----':<5}{('/' + alt) if alt else '':<6}"
                      f"{(models.GIFI_CODES.get(code, '') if code else '')[:40]:<40}  "
                      f"{a['description'] or ''}")
            n = sum(1 for a in rows if not (a['gifi_code'] or ''))
            print(f"\n  {len(rows)} posting accounts, {n} without a code.")
            return
        verb = parts[0].lower()
        if verb == 'missing':
            chk = next((c for c in models.check_books()['checks']
                        if c['name'] == 'GIFI coded'), None)
            print(f"  {chk['detail'] if chk else 'no GIFI check ran'}")
            return
        if verb == 'find':
            q = ' '.join(parts[1:]).strip().lower()
            if not q:
                print("  Usage: gifi find <word|code>")
                return _refused()
            import gifi as _g
            hits = [(k, v) for k, v in sorted(models.GIFI_CODES.items())
                    if q in v.lower() or k.startswith(q)]
            for k, v in hits[:60]:
                tag = ' (CRA total: not for an account)' if k in _g.TOTALS else ''
                gen = _g.generic_of(k)
                gen = f'  [generic {gen}]' if gen and gen != k else ''
                print(f"  {k}  {v}{tag}{gen}")
            print(f"  {len(hits)} match(es)" + (' (first 60 shown)' if len(hits) > 60 else ''))
            return
        if verb == 'export':
            opts, rest = _take_flags(parts[1:], ('--json',))
            if opts is None:
                return _refused()
            date_to = rest[0] if rest else ''
            date_from = rest[1] if len(rest) > 1 else ''
            # v187: a path where a date belongs (the natural guess for an
            # "export") used to come back as a Python error about isoformat.
            bad = [d for d in (date_to, date_from) if d and not models.normalize_date(d)]
            if bad or len(rest) > 2:
                print(f"  '{(bad or rest[2:])[0]}' is not a date.")
                print("  Usage: gifi export [to-date] [from-date] [--json <file>]")
                print("  The dates bound the T2 year (default: the working year-end);")
                print("  --json writes the figures to a file.")
                return _refused()
            try:
                g = models.gifi_export(date_from or None, date_to or None)
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            print(f"  GIFI export, {g['period']}")
            for title, sched in (('S100 balance sheet + retained earnings', g['schedule_100']),
                                 ('S125 income statement', g['schedule_125'])):
                print(f"\n  {title}")
                print(f"    {'':4}  {'':<44} {'ledger':>16}  {'filed':>12}")
                for v in sched:
                    print(f"    {v['gifi']}  {v['description'][:44]:<44} "
                          f"{v['amount']:>16,.2f}  {v['filed']:>12,}  "
                          f"{', '.join(v['accounts'])}"
                          + (f"  (incl. rounding {v['rounding']:+,})" if v['rounding'] else ''))
            for r in g['rounding']:
                print(f"\n  rounding: {r['dollars']:+,} on {r['gifi']} ({r['why']})")
            if not g['rounding']:
                print("\n  rounding: none needed; both schedules foot as rounded")
            if opts.get('--json'):
                out_json = os.path.expanduser(opts['--json'])
                if not _check_workspace(out_json):
                    return
                try:
                    with open(out_json, 'w', encoding='utf-8') as f:
                        json.dump(g['gifi_json'], f, indent=2, sort_keys=True)
                except OSError as e:
                    print(f"  !! Cannot write file: {e}")
                    return _refused()
                print(f"\n  ✓ GIFI JSON written: {out_json}")
            return
        if verb == 'load':
            if len(parts) != 2:
                print("  Usage: gifi load <file.csv>   (account,code[,else] per row)")
                return _refused()
            gifi_csv = os.path.expanduser(parts[1])
            if not _check_workspace(gifi_csv):
                return
            try:
                with open(gifi_csv, newline='', encoding='utf-8-sig') as f:
                    rows = [r for r in csv.reader(f) if any(c.strip() for c in r)]
            except OSError as e:
                print(f"  !! Cannot read file: {e}")
                return _refused()
            if rows and not (len(rows[0]) > 1 and rows[0][1].strip().isdigit()):
                rows = rows[1:]                      # a header row
            try:
                r = models.load_gifi_map(rows)
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            for line in r['accounts']:
                print(f"    {line}")
            print(f"  ✓ GIFI map applied: {r['set']} set, {r['unchanged']} already so.")
            return
        opts, parts = _take_flags(parts, ('--else',))
        if opts is None or len(parts) != 2:
            print("  Usage: gifi <account> <code|clear> [--else <code>]   (see: help gifi)")
            return _refused()
        acct = resolve_account(parts[0])
        if not acct:
            return _refused()
        code = '' if parts[1].lower() == 'clear' else parts[1]
        alt = '' if not code else opts.get('--else')
        try:
            code = models.set_gifi(None, code, account_id=acct['id'], gifi_code_else=alt)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        alt = models.get_account(acct['id'])['gifi_code_else'] or ''
        print(f"  ✓ {acct['name']}: GIFI {_gifi_label(code) if code else 'cleared'}"
              + (f"  /  else {_gifi_label(alt)}" if alt else ''))

    def do_leadsheet(self, arg):
        """Lead sheets on accounts (which working paper an account belongs to).
        Usage: leadsheet                      every posting account with its lead
                                              sheet AND its GIFI code, grouped by
                                              report (the browser's Chart)
               leadsheet missing              accounts with money in them and no
                                              lead sheet (suspense aside: clear it)
               leadsheet show [<code>]        the lead sheets and how many accounts
                                              each has; with a code, that sheet's
                                              accounts with CY / PY / change
               leadsheet <account> <code>     set it: up to 3 characters, a letter
                                              (A, B, V) or a section number (20, 30);
                                              upper-cased
               leadsheet <account> clear      remove it

        The lead sheet and the GIFI code classify the same account twice: the
        letter picks the working paper, the code files the T2. Set them together
        so each checks the other; a letter and a code that disagree mean one of
        them is wrong.
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        if not parts:
            ch = models.chart_classification()
            if self._json:
                return self._out(ch)
            for sec in ch['sections']:
                print(f"\n  {sec['title']}")
                for r in sec['rows']:
                    code = r['gifi_code'] + (('/' + r['gifi_code_else']) if r['gifi_code_else'] else '')
                    print(f"    {r['name']:<14} {r['leadsheet'] or '--':<4} {code or '----':<10}"
                          f"{r['gifi_title'][:34]:<34}  {r['description']}")
            print(f"\n  {ch['accounts']} posting accounts: {ch['no_leadsheet']} without a lead "
                  f"sheet, {ch['uncoded']} without a GIFI code.")
            return
        verb = parts[0].lower()
        if verb == 'missing' and len(parts) == 1:
            rows = [r for s in models.chart_classification()['sections'] for r in s['rows']
                    if r['money'] and not r['suspense'] and not r['leadsheet']]
            for r in rows:
                print(f"  {r['name']:<14} {r['description']}")
            print(f"  {len(rows)} account(s) with money in them and no lead sheet."
                  if rows else "  Every account with money in it has a lead sheet.")
            return
        if verb == 'show' and len(parts) <= 2:
            if len(parts) == 1:
                sheets = models.leadsheet_index()
                for r in sheets:
                    print(f"  {r['code']:<4} {r['n']:>4} account(s)")
                if not sheets:
                    print("  No lead sheets yet: leadsheet <account> <code>")
                return
            d = models.leadsheet_data(parts[1].strip().upper())
            if not d['rows']:
                print(f"  No account carries lead sheet {d['code']}.")
                return _refused()
            print(f"  Lead sheet {d['code']}" + (f"   CY = FY{d['anchor']['fy']}" if d['anchor'] else ''))
            print(f"    {'Account':<14} {'St':<3}{'CY':>15}{'PY':>15}{'Change':>15}")
            for r in d['rows']:
                print(f"    {r['name']:<14} {r['type']:<3}{models.fmt_amount(r['cy']):>15}"
                      f"{models.fmt_amount(r['py']):>15}{models.fmt_amount(r['chg']):>15}"
                      f"  {r['description'] or ''}")
            print(f"    {'Total':<14} {'':<3}{models.fmt_amount(d['cy']):>15}"
                  f"{models.fmt_amount(d['py']):>15}{models.fmt_amount(d['chg']):>15}")
            return
        if len(parts) != 2:
            print("  Usage: leadsheet <account> <code|clear>   (see: help leadsheet)")
            return _refused()
        acct = resolve_account(parts[0])
        if not acct:
            return _refused()
        code = '' if parts[1].lower() == 'clear' else parts[1]
        try:
            models.set_leadsheet(acct['name'], code)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        now = models.get_account(acct['id'])['leadsheet'] or ''
        gifi = models.get_account(acct['id'])['gifi_code'] or ''
        print(f"  ✓ {acct['name']}: lead sheet {now or 'cleared'}"
              + (f"   (GIFI {_gifi_label(gifi)})" if gifi else "   (no GIFI code yet: gifi <account> <code>)"))

    def do_interco(self, arg):
        """Intercompany: a due to (from) a related company must agree with that
        company's own books, equal and opposite.
        Usage: interco                              check every linked account
               interco <account> [as-of]            one account, entry by entry
               interco link <account> <book> <their account>
                                                    <book> = the related company's
                                                    ID (ACME001), its folder or
                                                    its books.db
               interco unlink <account>

        One account per related company, named "Due to (from) <company>".
        Entries are matched to the other side's opposite entry within 7 days;
        what is left is the reconciling list (in transit, or missing on one
        side). The other company's books are only ever READ. A related company
        whose books are not here: reconcile to their confirmation with
        `reconcile <account> clear <date> <ids>`.
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        verb = parts[0].lower() if parts else ''
        if verb == 'link':
            if len(parts) != 4:
                print("  Usage: interco link <account> <book> <their account>")
                return _refused()
            try:
                target_path = models.find_book(parts[2])
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            if not _check_workspace(target_path):
                return
            try:
                r = models.link_interco(parts[1], parts[2], parts[3])
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            if self._json:
                return self._out({'ok': True, 'action': 'link', **r})
            print(f"  ✓ {r['account']} linked to {r['their_account']} in {r['company']}")
            print(f"    Book: {r['book']}  ({r['path']})")
            return
        if verb == 'unlink':
            if len(parts) != 2:
                print("  Usage: interco unlink <account>")
                return _refused()
            try:
                models.unlink_interco(parts[1])
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            if self._json:
                return self._out({'ok': True, 'action': 'unlink', 'account': parts[1].upper()})
            print(f"  ✓ {parts[1].upper()} unlinked.")
            return
        acct_name = parts[0] if parts else None
        as_of = parts[1] if len(parts) > 1 else None
        with models.get_db() as db:
            sql = "SELECT interco_book FROM accounts WHERE COALESCE(interco_book,'') != ''"
            qargs = []
            if acct_name:
                sql += " AND name = ? COLLATE NOCASE"
                qargs.append(acct_name)
            for row in db.execute(sql, qargs).fetchall():
                try:
                    target_path = models.find_book(row['interco_book'])
                except ValueError:
                    continue
                if not _check_workspace(target_path):
                    return
        try:
            res = models.interco_reconcile(acct_name, as_of)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, 'accounts': res})
        if not res:
            print("  No account is linked to a related company. "
                  "(interco link <account> <book> <their account>)")
            return
        for r in res:
            print(f"\n  {r['account']}  {r['description']}  as of {r['as_of']}")
            if r['error']:
                print(f"    !! cannot check against {r['book']}: {r['error']}")
                continue
            print(f"    Ours:   {fmt(r['our_balance']):>16}")
            print(f"    Theirs: {fmt(r['their_balance']):>16}   "
                  f"{r['their_account']} in {r['company']}")
            if r['agrees']:
                print("    ✓ Agrees (equal and opposite).")
            else:
                print(f"    Difference: {fmt(r['difference'])}")
            for side, items in (('Ours, not on theirs', r['unmatched_ours']),
                                ('Theirs, not on ours', r['unmatched_theirs'])):
                if items:
                    print(f"    {side}:")
                    for x in items:
                        print(f"      {x['date']}  {fmt(x['amount']):>14}  "
                              f"{(x['description'] or '')[:50]}")

    def do_placeaccount(self, arg):
        """Put an existing account on a statement.
        Usage: placeaccount <account> <report> [--after <account>] [--total <TOTAL>] [--indent N]

        --after puts it directly below a neighbour and rolls it into the same
        total (and indent) as that neighbour. --total names the total it rolls
        into; on its own the line goes after the last line rolling into it.
        One of the two is required — a line that rolls into nothing is refused.
        A total account goes on as a total line. --after also takes line:<id>
        from reportlines, for a heading; name the --total with it.

        Examples:
          placeaccount EX.PARKING IS --after EX.RENT
          placeaccount EX.PARKING IS --total TOTEX
          placeaccount TOTINV BS --after line:412 --total CA
        """
        if not self._require_books():
            return
        opts, parts = _take_flags(_split_args(arg), ('--after', '--total', '--indent'))
        if opts is None:
            return _refused()
        if len(parts) != 2:
            print("  Usage: placeaccount <account> <report> [--after <account>] "
                  "[--total <TOTAL>] [--indent N]")
            print("  Example: placeaccount EX.PARKING IS --after EX.RENT")
            return _refused()
        indent = None
        if '--indent' in opts:
            if not opts['--indent'].isdigit():
                print(f"  Invalid indent: '{opts['--indent']}' (a whole number)")
                return _refused()
            indent = int(opts['--indent'])
        try:
            r = models.place_account(parts[1], parts[0], opts.get('--after', ''),
                                     opts.get('--total', ''), indent)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, **r})
        print(f"  ✓ {r['account']} placed on {r['report']}, rolls into {r['total_to']}")
        print(f"    GIFI: {_gifi_label(r['gifi_code'])}")
        _print_layout_check(r)

    def do_moveaccount(self, arg):
        """Move an account's line on a statement.
        Usage: moveaccount <account> <report> [--after <line>] [--total <TOTAL>]

        --after: directly below that line, rolling into its total (and indent),
        as placeaccount --after does for a new line. --total names the total,
        which may have nothing in it yet; on its own the line goes after the
        last line rolling into it, or directly above an empty total. <line> is an
        account, or line:<id> from reportlines. Layout only: no posting moves, so
        every balance stays; only the totals it rolled into change.

        Examples:
          moveaccount REV.BOARD IS --after REV.BALES
          moveaccount SEC.RJC BS --total TOTINV
        """
        if not self._require_books():
            return
        opts, parts = _take_flags(_split_args(arg), ('--after', '--total'))
        if opts is None:
            return _refused()
        if len(parts) != 2 or not opts:
            print("  Usage: moveaccount <account> <report> [--after <line>] [--total <TOTAL>]")
            print("  Example: moveaccount REV.BOARD IS --after REV.BALES")
            return _refused()
        try:
            r = models.move_account_line(parts[1], parts[0], opts.get('--after', ''),
                                         opts.get('--total', ''))
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, **r})
        w, n = r['was'], r['now']
        print(f"  ✓ {r['account']} moved on {r['report']}")
        print(f"    was: after {w['after'] or '(top)'}, rolls into {w['total_to'] or '(nothing)'}")
        print(f"    now: after {n['after'] or '(top)'}, rolls into {n['total_to'] or '(nothing)'}")
        _print_layout_check(r)

    def do_reportlines(self, arg):
        """List every line on a statement, with the id the line commands take.
        Usage: reportlines <report>

        Example:
          reportlines BS
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) != 1:
            print("  Usage: reportlines <report>")
            print("  Example: reportlines BS")
            return _refused()
        try:
            r = models.report_lines(parts[0])
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out(r)
        print(f"\n  {r['report']}  {'id':>6}  {'kind':<8} {'account':<12} {'rolls into':<14} text")
        for l in r['lines']:
            text = l['line_text'] or l['account_text'] or (l['style'] if l['kind'] == 'rule' else '')
            print(f"  {'':<{len(r['report'])}}  {l['id']:>6}  {l['kind']:<8} {l['account']:<12} "
                  f"{','.join(l['rolls_into']):<14} {text}".rstrip())

    def do_addline(self, arg):
        """Add a heading, a rule or a blank line to a statement.
        Usage: addline <report> --after <line> [--heading "text"] [--rule single|double]

        <line> is an account, or line:<id> from reportlines. Neither --heading
        nor --rule adds a blank line. Layout only.

        Examples:
          addline BS --after TOTBANK --heading "Investments:"
          addline BS --after SEC.RJS --rule single
        """
        if not self._require_books():
            return
        opts, parts = _take_flags(_split_args(arg), ('--after', '--heading', '--rule'))
        if opts is None:
            return _refused()
        if len(parts) != 1 or '--after' not in opts:
            print('  Usage: addline <report> --after <line> [--heading "text"] [--rule single|double]')
            print('  Example: addline BS --after TOTBANK --heading "Investments:"')
            return _refused()
        try:
            r = models.add_report_line(parts[0], opts['--after'], opts.get('--heading', ''),
                                       opts.get('--rule', ''))
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, **r})
        print(f"  ✓ {r['kind']} added to {r['report']}, line {r['item_id']}")
        _print_layout_check(r)

    def do_delline(self, arg):
        """Remove a heading, a rule or a blank line from a statement.
        Usage: delline <report> <id>

        The id comes from reportlines. An account line is delaccount or
        moveaccount; a total is deltotal. Layout only.

        Example:
          delline IS 142
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) != 2 or not parts[1].isdigit():
            print("  Usage: delline <report> <id>   (the id comes from reportlines)")
            print("  Example: delline IS 142")
            return _refused()
        try:
            r = models.remove_report_line(parts[0], parts[1])
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, **r})
        print(f"  ✓ {r['kind']} removed from {r['report']}" + (f": {r['text']}" if r['text'] else ''))
        _print_layout_check(r)

    def do_editline(self, arg):
        """Set a line's own text on a statement.
        Usage: editline <report> <line> "text"

        <line> is an account or an id from reportlines. "" clears an account or
        total line's own text, and it reads the account's description. Layout only.

        Examples:
          editline BS SEC.4755 ""
          editline BS 412 "Investments:"
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) != 3:
            print('  Usage: editline <report> <line> "text"')
            print('  Example: editline BS SEC.4755 ""')
            return _refused()
        try:
            r = models.edit_report_line(parts[0], parts[1], parts[2])
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, **r})
        print(f"  ✓ line text on {r['report']}: '{r['was']}' -> '{r['now']}'")
        if r['now'] and r['account_text']:
            print(f"    Note: PDF statements print the account's own description, "
                  f"'{r['account_text']}'. Change that with editaccount --desc.")
        _print_layout_check(r)

    def do_deltotal(self, arg):
        """Take a total off a statement.
        Usage: deltotal <total> <report> [--into <TOTAL> | --unlink]

        --into: whatever rolled into it rolls into that total instead.
        --unlink: whatever rolled into it simply stops (that one link comes off
        each line; its other totals stay), refused if a line would be left
        rolling into nothing. Refused, nothing changed, for a system total, one
        on another report too, one with transaction lines, a chain that would
        loop or count a line twice, or a new report-check error. The account
        record goes with it. Rules and headings around it stay: delline removes
        those. Layout only. One audit row.

        Examples:
          deltotal GROSS IS --into OPINC
          deltotal IS.REV FS-IS --unlink
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        unlink = '--unlink' in parts
        parts = [p for p in parts if p != '--unlink']
        opts, parts = _take_flags(parts, ('--into', '--unlink'))
        if opts is None:
            return _refused()
        if len(parts) != 2:
            print("  Usage: deltotal <total> <report> [--into <TOTAL> | --unlink]")
            print("  Example: deltotal GROSS IS --into OPINC")
            return _refused()
        try:
            r = models.remove_total(parts[1], parts[0], opts.get('--into', ''), unlink=unlink)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, **r})
        print(f"  ✓ {r['total']} removed from {r['report']} (it rolled into {r['rolled_into'] or 'nothing'})")
        if r['moved']:
            print(f"    now rolling into {r['into']}: {', '.join(r['moved'])}")
        if r['unlinked']:
            print(f"    no longer rolling into it: {', '.join(r['unlinked'])}")
        _print_layout_check(r)

    def do_unlinktotal(self, arg):
        """Take one total-to link off a line, leaving its other totals.
        Usage: unlinktotal <report> <line> <total>

        <line> is an account (a total line too) or line:<id> from reportlines.
        The line stops rolling into <total>; every other total it rolls into
        stays, packed into slot 1 up. Refused, nothing changed, if it does not
        roll into <total>, if <total> is the only one it rolls into (it would
        roll into nothing: moveaccount --total, deltotal or delreport is the
        door), or on a new report-check error. Layout only. One audit row.

        Examples:
          unlinktotal BS TOTBANK B
          unlinktotal OLD line:298 C.4
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) != 3:
            print("  Usage: unlinktotal <report> <line> <total>")
            print("  Example: unlinktotal BS TOTBANK B")
            return _refused()
        try:
            r = models.unlink_total(parts[0], parts[1], parts[2])
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, **r})
        print(f"  ✓ {r['account']} on {r['report']} (line {r['line_id']}) no longer rolls into {r['unlinked']}")
        print(f"    rolls into: {', '.join(r['now'])}   (was {', '.join(r['was'])})")
        _print_layout_check(r)

    def do_delreport(self, arg):
        """Delete a report and every line on it.
        Usage: delreport <report> [--unlink [--apply]]

        Accounts left on no report go with it; an account also on another
        report keeps its record and its other lines. Plain delreport is refused
        while a line on another report rolls into an account that lives only
        on this one. --unlink lists those links, the accounts and the lines it
        would take, and changes nothing; --unlink --apply takes those links off
        (each line keeps its other totals) and deletes the report.

        Refused, nothing changed: BS, IS, TRX, AJE; an account with postings
        that sits only here (its history would be orphaned); a system, control,
        rule-, tax- or interco-linked account living only here; a line
        elsewhere left rolling into nothing; ANY figure on another report that
        would change; or a new report-check error. Layout only. One audit row.

        Examples:
          delreport FS-IS --unlink
          delreport FS-IS --unlink --apply
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        unlink, apply = '--unlink' in parts, '--apply' in parts
        rest = [p for p in parts if p not in ('--unlink', '--apply')]
        bad = [p for p in rest if p.startswith('--')]
        if bad:
            print(f"  Unknown option: '{bad[0]}'. Options here: --unlink, --apply")
            return _refused()
        if len(rest) != 1 or (apply and not unlink):
            print("  Usage: delreport <report> [--unlink [--apply]]")
            print("  Example: delreport FS-IS --unlink")
            return _refused()
        try:
            r = models.delete_report(rest[0], unlink=unlink, apply=(apply or not unlink))
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out(r)
        lk = ', '.join(f"{v} {k}" for k, v in r['line_kinds'].items())
        acc = r['accounts_removed']
        nt = sum(1 for a in acc if a['type'] == 'total')
        head = "✓ deleted" if r['applied'] else "would delete"
        print(f"  {head} report {r['report']}: {r['lines']} line(s) ({lk})")
        print(f"    accounts {'removed' if r['applied'] else 'to remove'}: {len(acc)} "
              f"({nt} total, {len(acc) - nt} posting; none has an entry)")
        for a in acc:
            print(f"      {a['account']:<12} {a['type']:<8} {a['description']}"
                  + (f"  (GIFI {a['gifi_code']})" if a['gifi_code'] else ''))
        if r['accounts_kept']:
            print(f"    accounts kept (on another report too): {', '.join(r['accounts_kept'])}")
        print(f"    links {'taken off' if r['applied'] else 'to take off'} other reports: "
              f"{len(r['unlinks'])}")
        for u in r['unlinks']:
            print(f"      {u['report']:<6} line {u['line_id']:>5} {u['account']:<12} "
                  f"-x {','.join(u['drop']):<10} keeps {','.join(u['keep'])}")
        if r['applied']:
            _print_layout_check(r)
        else:
            print("    no figure on any other report changes.")
            print(f"    Nothing changed. To do it: delreport {r['report']} --unlink --apply")

    def do_delaccount(self, arg):
        """Remove an EMPTY posting account: its line on every report, then the account.
        Usage: delaccount <account>

        Refused, nothing changed, if it has any entry in any year, is a total
        or anything totals to it, is a system or AR/AP control account, an
        import rule or tax code posts to it, or it has an intercompany link.
        Its GIFI code goes with it.

        Example:
          delaccount REV.OTHER
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) != 1:
            print("  Usage: delaccount <account>")
            print("  Example: delaccount REV.OTHER")
            return _refused()
        try:
            r = models.delete_account(parts[0])
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, **r})
        for ln in r['lines']:
            print(f"  ✓ removed from {ln['report']}: {ln['description'] or r['description'] or r['account']}"
                  f" (rolled into {ln['total_to'] or 'nothing'})")
        if not r['lines']:
            print("    (it was on no report)")
        print(f"  ✓ account {r['account']} removed"
              + (f" (GIFI {r['gifi_code']} with it)" if r['gifi_code'] else ''))
        print("    validate: " + ('clean' if not r['validate'] else
              '; '.join(f"{i['level']}: {i['message']}" for i in r['validate'])))

    def do_setupar(self, arg):
        """Setup a Detailed Accounts Receivable subledger report.
        Usage: setupar

        Creates an AR report with 3 sample client accounts (Gretzky, Lemieux, Orr),
        a total account (ARDET), and links it to the Balance Sheet via AR.DET.

        The sample accounts use the R.XYZABC naming convention:
          R.GREWAY  Gretzky, Wayne
          R.LEMMAR  Lemieux, Mario
          R.ORRBOB  Orr, Bobby

        After setup, add real clients with:
          addaccount R.SMIJOH D "Smith, John" --report AR --total ARDET
        """
        if not self._require_books():
            return
        try:
            result = models.setup_detailed_ar()
            if self._json:
                return self._out({'ok': True, 'message': str(result)})
            print(f"  {result}")
        except ValueError as e:
            print(f"  Error: {e}")
            _refused()
        except Exception as e:
            print(f"  Error setting up AR subledger: {e}")
            _refused()

    def do_setupap(self, arg):
        """Setup a Detailed Accounts Payable subledger report.
        Usage: setupap

        Creates an AP.SUB report with 3 sample vendor accounts (Bauer, CCM, Warrior),
        a total account (APDET), and links it to the Balance Sheet via AP.DET → AP.TOT.

        The sample accounts use the P.XYZABC naming convention:
          P.BAUEQU  Bauer, Equipment
          P.CCMSPO  CCM, Sports
          P.WARHOC  Warrior, Hockey

        After setup, add real vendors with:
          addaccount P.SMISUP C "Smith, Supply" --report AP.SUB --total APDET
        """
        if not self._require_books():
            return
        try:
            result = models.setup_detailed_ap()
            if self._json:
                return self._out({'ok': True, 'message': str(result)})
            print(f"  {result}")
        except ValueError as e:
            print(f"  Error: {e}")
            _refused()
        except Exception as e:
            print(f"  Error setting up AP subledger: {e}")
            _refused()

    def do_editaccount(self, arg):
        """Edit an account's description or account number.
        Usage: editaccount <name> [--desc "text"] [--num "1000"]

        Examples:
          editaccount EX.RENT --desc "Office Rent"
          editaccount BANK.CHQ --num "1000"
          editaccount EX.RENT --desc "Office Rent" --num "5200"
        """
        if not self._require_books():
            return

        parts = _split_args(arg)
        if not parts:
            print('  Usage: editaccount <name> [--desc "text"] [--num "1000"]')
            print('  Example: editaccount EX.RENT --desc "Office Rent" --num "5200"')
            return _refused()

        acct_name = parts[0]
        acct = resolve_account(acct_name)
        if not acct:
            return

        # Parse --desc and --num flags
        new_desc = None
        new_num = None
        i = 1
        while i < len(parts):
            if parts[i] == '--desc' and i + 1 < len(parts):
                new_desc = parts[i + 1]
                i += 2
            elif parts[i] == '--num' and i + 1 < len(parts):
                new_num = parts[i + 1]
                i += 2
            else:
                print(f"  Unknown option: '{parts[i]}'")
                print('  Use --desc "text" to change description')
                print('  Use --num "1000" to change account number')
                return _refused()

        if new_desc is None and new_num is None:
            print("  Nothing to change. Specify --desc and/or --num.")
            print(f"  Current description: {acct['description']}")
            print(f"  Current number:      {acct['account_number'] or '(none)'}")
            return _refused()

        try:
            models.update_account(acct['id'], description=new_desc, account_number=new_num)
            if self._json:
                return self._out({'ok': True, 'account': acct['name'],
                                  'description': new_desc if new_desc is not None else acct['description'],
                                  'account_number': new_num if new_num is not None else (acct['account_number'] or '')})
            print(f"  ✓ Account updated: {acct['name']}")
            if new_desc is not None:
                print(f"    Description: {new_desc}")
            if new_num is not None:
                print(f"    Number:      {new_num}")
        except Exception as e:
            print(f"  Error updating account: {e}")
            _refused()

    # ─── ledger ──────────────────────────────────────────────────

    def do_ledger(self, arg):
        """Show account ledger. Usage: ledger <account> [from_date] [to_date]
        Amounts are raw: positive = debit, negative (parens) = credit."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        if not parts:
            print("  Usage: ledger <account> [from_date] [to_date]")
            print("  Example: ledger BANK.CHQ 2025-01-01 2025-03-31")
            return _refused()

        acct = resolve_account(parts[0])
        if not acct:
            return

        date_from = parts[1] if len(parts) > 1 else None
        date_to = parts[2] if len(parts) > 2 else None

        # Validate dates if provided
        if date_from and not _normalize_date(date_from):
            print(f"  Invalid from-date: '{date_from}'")
            print("  Use YYYY-MM-DD format, e.g. 2025-01-01")
            return _refused()
        if date_to and not _normalize_date(date_to):
            print(f"  Invalid to-date: '{date_to}'")
            print("  Use YYYY-MM-DD format, e.g. 2025-12-31")
            return _refused()
        if date_from:
            date_from = _normalize_date(date_from)
        if date_to:
            date_to = _normalize_date(date_to)

        # Get raw ledger data (bypass normal_balance sign flipping)
        with models.get_db() as db:
            sql = """
                SELECT t.id as txn_id, t.date, t.reference, t.description as txn_desc,
                       l.amount, l.description as line_desc, l.id as line_id, l.reconciled,
                       l.doc_on_file,
                       GROUP_CONCAT(DISTINCT a2.name) as cross_accounts,
                       (SELECT COUNT(*) FROM lines WHERE transaction_id = t.id) as line_count
                FROM lines l
                JOIN transactions t ON l.transaction_id = t.id
                LEFT JOIN lines l2 ON l2.transaction_id = t.id AND l2.account_id != ?
                LEFT JOIN accounts a2 ON l2.account_id = a2.id
                WHERE l.account_id = ?"""
            params = [acct['id'], acct['id']]
            if date_from: sql += " AND t.date >= ?"; params.append(date_from)
            if date_to: sql += " AND t.date <= ?"; params.append(date_to)
            sql += " GROUP BY l.id ORDER BY t.date, t.id, l.sort_order, l.id"
            entries = db.execute(sql, params).fetchall()

        if self._json:
            pins = {p['line_id']: p for p in models.get_pins(acct['id'])}
            opening = (models.get_account_balance(acct['id'], None,
                       (datetime.strptime(date_from, '%Y-%m-%d') - timedelta(days=1)).strftime('%Y-%m-%d'))
                       if date_from else 0)
            run, rows = opening, []
            for e in entries:
                run += e['amount']
                rows.append({'txn_id': e['txn_id'], 'line_id': e['line_id'], 'date': e['date'],
                             'reference': e['reference'] or '',
                             'description': e['line_desc'] or e['txn_desc'] or '',
                             'contra': e['cross_accounts'] or '', 'cents': e['amount'],
                             'balance_cents': run, 'reconciled': e['reconciled'] or '',
                             'doc_on_file': bool(e['doc_on_file']),
                             'pin': _pin_json(pins.get(e['line_id']))})
            return self._out({'account': acct['name'], 'description': acct['description'],
                              'normal_balance': acct['normal_balance'], 'from': date_from or '',
                              'to': date_to or '', 'opening_cents': opening, 'rows': rows,
                              'closing_cents': run, 'count': len(rows)})
        print(f"\n  Ledger: {acct['name']} — {acct['description']}")
        print(f"  Normal balance: {'Debit' if acct['normal_balance'] == 'D' else 'Credit'}")
        print(f"  Display: raw (+Dr / -Cr)")
        if date_from or date_to:
            print(f"  Period: {date_from or 'start'} to {date_to or 'end'}")
        print()

        if not entries:
            print("  (no entries)")
            if date_from or date_to:
                print("  Try a wider date range, or omit dates to see all entries.")
            return

        rows = []
        running = 0
        pins = {p['line_id']: p for p in models.get_pins(acct['id'])}
        for e in entries:
            raw_amt = e['amount']  # Raw: positive=Dr, negative=Cr
            running += raw_amt
            r_flag = '✓' if e['reconciled'] else ''
            d_flag = '◉' if e['doc_on_file'] else ''
            rows.append((
                str(e['txn_id']),
                e['date'],
                (e['reference'] or '')[:8],
                (e['line_desc'] or e['txn_desc'] or '')[:35],
                (e['cross_accounts'] or '')[:20],
                fmt(raw_amt),
                fmt(running),
                r_flag,
                d_flag,
                _pin_cell(pins.get(e['line_id']))
            ))

        table(
            ['Txn', 'Date', 'Ref', 'Description', 'Contra', 'Amount', 'Balance', 'R', 'D', 'Pin'],
            rows,
            'rllllrrlll'
        )

        print(f"\n  Ending balance: {fmt(running)}  |  {len(entries)} entries")
        gone = [p for p in pins.values() if p['status'] == models.PIN_GONE]
        if gone:
            print(f"  !! {len(gone)} pin(s) on deleted lines: "
                  + ', '.join(f"#{p['id']} {p['date']} {p['description'][:25]}" for p in gone)
                  + "  (pins --off)")

    # ─── transactions ────────────────────────────────────────────

    def do_post(self, arg):
        """Post a simple 2-line transaction.
        Usage: post <date> <description> <amount> <debit_acct> <credit_acct>
        Example: post 2025-03-01 "March rent" 1500.00 EX.RENT BANK.CHQ
        """
        if not self._require_books():
            return

        # Parse: handle quoted description
        parts = _split_args(arg)
        if len(parts) < 5:
            print('  Usage: post <date> <description> <amount> <debit_acct> <credit_acct>')
            print('  Example: post 2025-03-01 "March rent" 1500.00 EX.RENT BANK.CHQ')
            return _refused()

        date_str = parts[0]
        desc = parts[1]
        amount_str = parts[2]
        dr_name = parts[3]
        cr_name = parts[4]

        # Validate date
        normalized = _normalize_date(date_str)
        if not normalized:
            print(f"  Invalid date: '{date_str}'")
            print("  Use YYYY-MM-DD format, e.g. 2025-03-01")
            return _refused()
        date_str = normalized

        # Check lock date and ceiling
        if not self._check_lock_date(date_str):
            return
        if not self._check_ceiling_date(date_str):
            return

        # Validate amount
        try:
            cents = parse_amount(amount_str)
        except Exception:
            print(f"  Invalid amount: '{amount_str}'")
            print("  Valid formats: 1500, 1500.00, 1,500.00, (500), -500")
            return _refused()
        if cents <= 0:
            print(f"  Amount must be positive: {amount_str}")
            print("  The debit/credit accounts determine which side gets debited.")
            return _refused()

        # Resolve accounts
        dr_acct = resolve_account(dr_name)
        if not dr_acct:
            return
        cr_acct = resolve_account(cr_name)
        if not cr_acct:
            return

        # Check posting accounts
        if not self._check_posting_account(dr_acct):
            return
        if not self._check_posting_account(cr_acct):
            return

        if not desc or not desc.strip():
            print("  ⚠ Warning: blank description. Transactions should have descriptions for audit trail.")

        try:
            txn_id = models.add_simple_transaction(date_str, '', desc, dr_acct['id'], cr_acct['id'], cents)
            txn, lines = models.get_transaction(txn_id)
            if self._json:
                return self._out({'ok': True, 'txn_id': txn_id, 'date': date_str,
                                  'reference': txn['reference'] or '', 'description': desc,
                                  'debit_account': dr_acct['name'], 'credit_account': cr_acct['name'],
                                  'cents': cents})
            print(f"  ✓ Posted: #{txn_id} {date_str} | {desc} | {fmt(cents)}")
            print(f"    Dr {dr_acct['name']}  {fmt(cents)}")
            print(f"    Cr {cr_acct['name']}  ({fmt(cents)})")
            print(f"    Ref: {txn['reference']}")
        except ValueError as e:
            msg = str(e)
            print(f"  Error: {msg}")
            _refused()
            if 'lock' in msg.lower():
                print("  Use 'lock' to check the current lock date.")
            elif 'balance' in msg.lower():
                print("  Check that your debit and credit amounts are equal.")

    def do_postx(self, arg):
        """Post a multi-line transaction (interactive).
        Usage: postx <date> <description>
        Then enter lines as: <account> <amount>
        Positive = debit, negative = credit. Type 'done' to finish.
        """
        global _REFUSED
        if not self._require_books():
            return

        parts = _split_args(arg)
        if len(parts) < 2:
            print('  Usage: postx <date> <description>')
            print('  Then enter lines. Positive=debit, negative=credit.')
            print('  Example: postx 2025-03-01 "Monthly payroll"')
            return _refused()

        date_str = parts[0]
        desc = parts[1]

        # Validate date
        normalized = _normalize_date(date_str)
        if not normalized:
            print(f"  Invalid date: '{date_str}'")
            print("  Use YYYY-MM-DD format, e.g. 2025-03-01")
            return _refused()
        date_str = normalized

        # Check lock date and ceiling
        if not self._check_lock_date(date_str):
            return
        if not self._check_ceiling_date(date_str):
            return

        if not desc or not desc.strip():
            print("  ⚠ Warning: blank description. Transactions should have descriptions for audit trail.")

        lines = []
        running = 0
        print(f"  Transaction: {date_str} | {desc}")
        print(f"  Enter lines as: <account> <amount>  (positive=Dr, negative=Cr)")
        print(f"  Type 'done' to post, 'cancel' to abort.\n")

        while True:
            remaining = -running
            prompt = f"  [{fmt_plain(running)} off] line> "
            try:
                line_input = input(prompt).strip()
            except (EOFError, KeyboardInterrupt):
                print("\n  Cancelled.")
                return _refused()

            if line_input.lower() == 'cancel':
                print("  Cancelled.")
                return _refused()
            if line_input.lower() == 'done':
                break

            # A bad line at the keyboard is re-keyed; a bad line in a piped
            # script cannot be, so the whole entry is refused rather than
            # posted short of a leg.
            was_refused = _REFUSED
            line_parts = _split_args(line_input)
            bad = False
            if len(line_parts) < 2:
                print("    Format: <account> <amount>")
                print("    Example: EX.RENT 1500  or  BANK.CHQ -1500")
                bad = True
            else:
                acct = resolve_account(line_parts[0])
                if not acct or not self._check_posting_account(acct):
                    bad = True
                else:
                    try:
                        cents = parse_amount(line_parts[1])
                    except Exception:
                        print(f"    Invalid amount: '{line_parts[1]}'")
                        print("    Valid formats: 1500, -1500, 1500.00, (500)")
                        bad = True
            if bad:
                if not sys.stdin.isatty():
                    print("  Transaction not posted.")
                    return _refused()
                _REFUSED = was_refused
                continue

            line_desc = ' '.join(line_parts[2:]) if len(line_parts) > 2 else desc
            lines.append((acct['id'], cents, line_desc))
            running += cents
            side = 'Dr' if cents > 0 else 'Cr'
            print(f"    {side} {acct['name']}  {fmt(abs(cents))}")

        if not lines:
            print("  No lines entered. Cancelled.")
            return _refused()

        # Check balance
        if running != 0:
            print(f"\n  Transaction does not balance.")
            print(f"  Total debits minus credits = {fmt(running)}")
            if running > 0:
                print(f"  You need {fmt(running)} more in credits (negative amounts).")
            else:
                print(f"  You need {fmt(abs(running))} more in debits (positive amounts).")
            print("  Transaction not posted. Try again with 'postx'.")
            return _refused()

        try:
            txn_id = models.add_transaction(date_str, '', desc, lines)
            txn, _ = models.get_transaction(txn_id)
            if self._json:
                return self._out({'ok': True, 'txn_id': txn_id, 'reference': txn['reference'],
                                  'date': date_str, 'description': desc, 'lines': len(lines)})
            print(f"\n  ✓ Posted: #{txn_id} | Ref: {txn['reference']} | {len(lines)} lines")
        except ValueError as e:
            msg = str(e)
            print(f"  Error: {msg}")
            _refused()
            if 'balance' in msg.lower():
                print("  Debits must equal credits. Check your amounts.")

    def do_edit(self, arg):
        """Show transaction details. Usage: edit <txn_id>"""
        arg = _unquote(arg)
        if not self._require_books():
            return
        if not arg.strip():
            print("  Usage: edit <txn_id>")
            print("  Use 'search <query>' to find transaction IDs.")
            return _refused()
        if not arg.strip().isdigit():
            print(f"  Invalid transaction ID: '{arg.strip()}'")
            print("  Transaction IDs are numbers. Use 'search <query>' to find them.")
            return _refused()
        txn, lines = models.get_transaction(int(arg.strip()))
        if not txn:
            print(f"  Transaction #{arg.strip()} not found.")
            print("  Use 'search <query>' to find transactions.")
            return _refused()
        if self._json:
            return self._out({
                'txn_id': txn['id'], 'date': txn['date'], 'reference': txn['reference'] or '',
                'description': txn['description'] or '',
                'lines': [{'line_id': l['id'], 'account': l['account_name'],
                           'cents': l['amount'], 'description': l['description'] or '',
                           'reconciled': l['reconciled'] or 0,
                           'doc_on_file': l['doc_on_file'] or 0} for l in lines],
            })

        print(f"\n  Transaction #{txn['id']}")
        print(f"  Date:   {txn['date']}")
        print(f"  Ref:    {txn['reference']}")
        print(f"  Desc:   {txn['description']}")
        print()

        rows = []
        for l in lines:
            side = 'Dr' if l['amount'] > 0 else 'Cr'
            rows.append((
                side,
                l['account_name'],
                fmt(abs(l['amount'])),
                l['description'] or '',
                '✓' if l['reconciled'] else '',
                '◉' if l['doc_on_file'] else ''
            ))
        table(['D/C', 'Account', 'Amount', 'Description', 'R', 'D'], rows, 'llrlll')

    def do_delete(self, arg):
        """Delete a transaction. Usage: delete <txn_id>"""
        arg = _unquote(arg)
        if not self._require_books():
            return
        if not arg.strip():
            print("  Usage: delete <txn_id>")
            return _refused()
        if not arg.strip().isdigit():
            print(f"  Invalid transaction ID: '{arg.strip()}'")
            print("  Transaction IDs are numbers. Use 'search <query>' to find them.")
            return _refused()
        txn_id = int(arg.strip())
        txn, lines = models.get_transaction(txn_id)
        if not txn:
            print(f"  Transaction #{txn_id} not found.")
            return _refused()

        # Check lock date
        if not self._check_lock_date(txn['date'], verb='delete'):
            return

        try:
            models.delete_transaction(txn_id)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, 'deleted_txn_id': txn_id, 'date': txn['date'],
                              'description': txn['description'] or '', 'lines': len(lines)})
        print(f"  ✓ Deleted #{txn_id}: {txn['date']} | {txn['description']} | {len(lines)} lines")

    def do_recode(self, arg):
        """Change the account on one line of a posted transaction, in place.
        Usage: recode <txn_id> <from account> <to account> [tax_code]

        The transaction keeps its number and its other lines; a reconciled bank
        line keeps its tick. A tax code treats the line as gross and splits out
        the tax, as reclass does. The lock is obeyed.

        Example:
          recode 412 REV.BOARD REV.BALES
          recode 388 EX.SUSP EX.OFFICE G5
          recode 415 REV.SVC REV.SVC G5     (split GST in place on the same account)
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) not in (3, 4) or not parts[0].isdigit():
            print("  Usage: recode <txn_id> <from account> <to account> [tax_code]")
            print("  Example: recode 412 REV.BOARD REV.BALES")
            return _refused()
        try:
            r = models.recode_transaction(int(parts[0]), parts[1], parts[2],
                                          parts[3] if len(parts) > 3 else '')
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out(dict(r, ok=True))
        print(f"  ✓ #{r['txn_id']} ({r['date']}): {r['from']} → {r['to']}  "
              f"${abs(r['amount_cents'])/100:,.2f}")
        if r['tax_code']:
            print(f"    Tax {r['tax_code']}: {r['tax_account']} ${abs(r['tax_cents'])/100:,.2f}"
                  f"  Net: ${abs(r['net_cents'])/100:,.2f}")

    def do_reclass(self, arg):
        """Reclassify a suspense transaction. Usage: reclass <txn_id> <account> [tax_code]"""
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) < 2:
            print("  Usage: reclass <txn_id> <account> [tax_code]")
            print("  Example: reclass 42 EX.OFFICE G5")
            return _refused()
        if not parts[0].isdigit():
            print(f"  Invalid transaction ID: '{parts[0]}'")
            return _refused()
        txn_id = int(parts[0])
        target = parts[1]
        tax_code = parts[2] if len(parts) > 2 else ''
        try:
            r = models.reclassify_suspense(txn_id, target, tax_code)
            if self._json:
                return self._out(dict(r, ok=True, txn_id=txn_id))
            print(f"  ✓ Reclassified #{txn_id}: EX.SUSP → {r['new_account']}  ${r['amount_display']}")
            if r['tax_applied']:
                print(f"    Tax: {r['tax_applied']}  ${r['tax_amount_cents']/100:,.2f}  Net: ${r['net_amount_cents']/100:,.2f}")
            if r['rule_created']:
                print(f"    Auto-rule: '{r['rule_keyword']}' → {r['new_account']}")
            if r['warning']:
                print(f"    ⚠ {r['warning']}")
        except ValueError as e:
            print(f"  Error: {e}")
            _refused()

    def do_search(self, arg):
        """Search transactions, newest first. Usage: search <query> [--all]
        Shows the first 100 and says so when there are more; --all shows every one.
        The ID column is the transaction id that recode and editing need."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        show_all = '--all' in parts
        query = ' '.join(p for p in parts if p != '--all').strip()
        if not query:
            print("  Usage: search <query> [--all]")
            print("  Searches transaction descriptions and references.")
            print("  Example: search rent")
            return _refused()
        arg = query
        results = models.search_transactions(query, limit=None if show_all else 100)
        total = len(results) if show_all else models.search_count(query)
        if self._json:
            return self._out({'query': query, 'total': total, 'shown': len(results),
                              'rows': [{'txn_id': r['txn_id'], 'date': r['date'],
                                        'reference': r['reference'] or '',
                                        'description': r['description'] or '',
                                        'accounts': r['accounts'] or '',
                                        'cents': r['total_amount'] or 0} for r in results]})
        if not results:
            print(f"  No transactions matching '{arg.strip()}'.")
            print("  Try a shorter or different search term.")
            return
        rows = []
        for r in results:
            rows.append((
                str(r['txn_id']),
                r['date'],
                r['reference'] or '',
                (r['description'] or '')[:35],
                r['accounts'][:30] if r['accounts'] else '',
                fmt(r['total_amount'] or 0)
            ))
        table(['ID', 'Date', 'Ref', 'Description', 'Accounts', 'Amount'], rows, 'llllrl')
        if total > len(results):
            print(f"\n  !! {len(results)} of {total} matches shown (newest first). "
                  f"search \"{query}\" --all shows every one.")
        else:
            print(f"\n  {total} match(es)")

    # ─── import ──────────────────────────────────────────────────

    _IMPORT_HELP = """
        Every import is ALL OR NOTHING (v183). The whole file is worked out first;
        one row that cannot post (bad date, locked or past year-end, an account
        or tax account that is not there) refuses the WHOLE file, naming every
        bad row, and nothing is posted. Then it posts as ONE batch: `imports`
        lists batches, `unimport <batch>` removes one whole.

        THE BANK TIE IS THE GATE. --expect <closing balance> is the statement's
        closing balance as the statement shows it (money in the bank; a card's
        balance owing). It is checked as at the file's last date (--as-of
        <date> to say otherwise) before anything is committed. No tie = nothing
        posted, and the rows that match something already in the books (same
        date, description, amount) are listed: duplicates show up as a bank
        that does not tie. A file with no statement behind it says so with
        --no-expect. One of the two is required.

        --dry-run   do all of it, then post nothing: what WOULD happen, tie included
        --json      the result (or the refusal) as JSON on stdout; amounts in cents
        Exit: 0 posted (or dry run passed) · 1 refused, nothing changed."""

    def do_importcsv(self, arg):
        """Import a bank CSV file. Rules decide each row's account.
        Usage: importcsv <csvfile> <bank_account> --expect <closing balance> | --no-expect
                         [--as-of <date>] [--dry-run] [--json]
        Example: importcsv jan2025.csv BANK.CHQ --expect 12,345.67

        CSV: Date, Description, Amount (or Date, Description, Debit, Credit), or a
        multi-column bank export (columns auto-detected; unquoted commas in a
        description repaired). Positive = money in. Unmatched rows go to EX.SUSP.
        """
        self._run_import(arg, 'csv')

    def do_importofx(self, arg):
        """Import a bank OFX/QBO file. Rules decide each row's account.
        Usage: importofx <ofxfile> <bank_account> --expect <closing balance> | --no-expect
                         [--as-of <date>] [--dry-run] [--json]
        Example: importofx downloads/jan2025.qbo BANK.CHQ --expect 12,345.67

        A transaction whose bank id (FITID) is already in the books is skipped:
        that one IS certain, so overlapping downloads need no editing.
        """
        self._run_import(arg, 'ofx')

    def do_importgl(self, arg):
        """Import a pre-categorized general ledger CSV (no rules applied).
        Usage: importgl <csvfile> <account> [--expect <closing balance> | --no-expect]
                        [--as-of <date>] [--dry-run] [--json]
        Example: importgl fy2024_bank_cdn.csv BANK.CDN --no-expect

        CSV: Date, Description, Amount, CrossAccount[, TaxCode]. Positive = debit
        to <account>. Optional 5th column TaxCode splits gross via models.tax_split.
        Every cross-account must already exist. For converting from another
        system (QuickBooks GL, Sage, etc.) where each row's other side is known.
        --expect is optional here (a GL often has no statement behind it).
        """
        self._run_import(arg, 'gl')

    def _run_import(self, arg, kind):
        """The one CLI import door: csv / ofx / gl through models.import_bank_rows."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        flags = {f for f in ('--no-expect', '--dry-run', '--json') if f in parts}
        if self._json:
            flags.add('--json')
        parts = [p for p in parts if p not in flags]
        opts, parts = _take_flags(parts, ('--expect', '--as-of'))
        cmd = {'csv': 'importcsv', 'ofx': 'importofx', 'gl': 'importgl'}[kind]
        if opts is None or len(parts) != 2:
            print(f"  Usage: {cmd} <file> <account> --expect <closing balance> | --no-expect"
                  f" [--as-of <date>] [--dry-run] [--json]   (see: help {cmd})")
            return _refused()
        if '--expect' in opts and '--no-expect' in flags:
            print("  Give --expect OR --no-expect, not both.")
            return _refused()
        if kind != 'gl' and '--expect' not in opts and '--no-expect' not in flags:
            print("  A bank import needs the statement's closing balance:  --expect <amount>")
            print("  It is what proves the file went in once and whole. A file with no")
            print("  statement behind it:  --no-expect")
            return _refused()
        expect = None
        if '--expect' in opts:
            try:
                expect = models.parse_amount(opts['--expect'])
            except ValueError:
                print(f"  --expect {opts['--expect']}: not an amount.")
                return _refused()
        path = os.path.expanduser(parts[0])
        if not _check_workspace(path):
            return
        if not os.path.exists(path):
            print(f"  File not found: {path}")
            return _refused()
        acct = resolve_account(parts[1])
        if not acct:
            return
        if not self._check_posting_account(acct):
            return
        problems, repairs = [], []
        try:
            if kind == 'ofx':
                rows = models.parse_ofx(path)
            else:
                with open(path, 'r', encoding='utf-8-sig') as f:
                    raw = list(csv.reader(f))
                if not raw:
                    print("  Empty CSV file.")
                    return _refused()
                rows, problems, repairs = models.csv_bank_rows(raw, gl=(kind == 'gl'))
        except (ValueError, OSError, UnicodeDecodeError) as e:
            print(f"  Cannot read {path}: {e}")
            return _refused()
        if not rows and not problems:
            print("  No data rows in the file.")
            return _refused()
        try:
            r = models.import_bank_rows(acct['id'], rows, expect=expect,
                                        as_of=opts.get('--as-of'), problems=problems,
                                        dry_run='--dry-run' in flags,
                                        prefix='gl' if kind == 'gl' else 'imp')
        except models.ImportRefused as e:
            if '--json' in flags:
                print(json.dumps({'ok': False, 'refused': str(e), 'problems': e.problems,
                                  'likely_duplicates': e.likely_duplicates,
                                  'difference_cents': e.difference, 'summary': e.summary},
                                 indent=1, default=str))
            else:
                print(f"  !! {e}")
                for p in e.problems[8:20]:
                    print(f"     row {p['row']}: {p['reason']}")
            return _refused()
        except ValueError as e:
            print(f"  !! {e}  Nothing was posted.")
            return _refused()
        r['repairs'] = len(repairs)
        if '--json' in flags:
            print(json.dumps(dict(r, ok=True), indent=1, default=str))
            return
        dry = r['dry_run']
        print(f"\n  {'DRY RUN, nothing posted' if dry else 'Imported'}: {path}")
        print(f"    Rows read:      {r['rows_read']}")
        print(f"    {('Would post' if dry else 'Posted') + ':':<16}{r['posted']}"
              + (f"   batch {r['batch']}" if r['batch'] else ''))
        if r['to_suspense']:
            print(f"    To suspense:    {r['to_suspense']}")
        if r['fitid_skipped']:
            print(f"    Already in:     {r['fitid_skipped']} (same bank id, skipped)")
        if r['zero_skipped']:
            print(f"    Zero rows:      {r['zero_skipped']} (skipped)")
        if repairs:
            print(f"    Repaired:       {len(repairs)} row(s) with unquoted commas")
        if r['tied'] is True:
            print(f"    TIES: {r['account']} at {r['as_of']} = {models.fmt_amount_plain(r['balance'])}, "
                  f"the statement's closing balance")
        elif expect is None:
            print(f"    NOT TIED to a statement (--no-expect). {r['account']} at {r['as_of']}: "
                  f"{models.fmt_amount_plain(r['balance'])}")
        for n in r['notes'][:10]:
            print(f"    Row {n['row']}: {n['reason']}")
        if r['to_suspense']:
            print(f"\n  {r['to_suspense']} row(s) in suspense: ledger EX.SUSP, then addrule.")
        if r['batch']:
            print(f"  Undo the whole import:  unimport {r['batch']}")

    def do_imports(self, arg):
        """List recent import batches (newest first). Usage: imports [<how many>]
        Each line: batch id, transactions, date range, main account, reconciled lines."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        try:
            n = int(parts[0]) if parts else 10
        except ValueError:
            print("  Usage: imports [<how many>]")
            return _refused()
        rows = models.list_import_batches(n)
        if self._json:
            return self._out([dict(b) for b in rows])
        for b in rows:
            print(f"  {b['batch_id']:<26} {b['txn_count']:>6} txns  {b['date_from']} to {b['date_to']}"
                  f"  {b['main_account'] or '':<12}"
                  + (f"  {b['reconciled_count']} reconciled" if b['reconciled_count'] else ''))
        print(f"  {len(rows)} batch(es)." if rows else "  No import batches in these books.")

    def do_unimport(self, arg):
        """Remove a whole import batch: every transaction it posted. Usage: unimport <batch>
        Refused (nothing changed) if any of its lines is reconciled or dated on/before
        the lock date. The browser's batch Undo is the same door (delete_import_batch)."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) != 1:
            print("  Usage: unimport <batch>   (imports lists them)")
            return _refused()
        try:
            n = models.delete_import_batch(parts[0])
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, 'batch': parts[0], 'deleted': n})
        print(f"  ✓ Removed batch {parts[0]}: {n} transaction(s).")

    def do_importaje(self, arg):
        """Import CaseWare AJE export (IIF or Venice format).
        Usage: importaje <file> [ref_prefix]
        Example: importaje cwquickb.iif 25AJE

        Parses entries, maps CsW account names to Grid accounts,
        then posts all AJEs as multi-line transactions.
        """
        if not self._require_books():
            return

        parts = _split_args(arg)
        if len(parts) < 1:
            print("  Usage: importaje <file> [ref_prefix]")
            print("  Example: importaje cwquickb.iif 25AJE")
            print()
            print("  Supported formats:")
            print("    IIF  — QuickBooks export (TRNS/SPL/ENDTRNS)")
            print("    TXT  — Venice/MYOB export (STOP delimited)")
            return _refused()

        file_path = os.path.expanduser(parts[0])
        if not _check_workspace(file_path):
            return
        if not os.path.exists(file_path):
            print(f"  File not found: {file_path}")
            return _refused()

        # Parse file
        try:
            parsed = models.parse_csw_aje(file_path)
        except ValueError as e:
            print(f"  Cannot parse file: {e}")
            return _refused()

        n = len(parsed['entries'])
        if n == 0:
            print("  No entries found in file.")
            return _refused()

        print(f"\n  Parsed {n} entries ({parsed['format'].upper()} format)")
        print(f"  Unique CsW accounts: {len(parsed['csw_accounts'])}")

        # Auto-match accounts
        suggestions = models.auto_match_accounts(parsed['csw_accounts'])

        # Show mapping table
        unmatched = []
        print(f"\n  Account Mapping:")
        print(f"  {'CsW Account':<45} {'CsW #':<6} {'Grid Account'}")
        print(f"  {'─' * 45} {'─' * 5} {'─' * 20}")
        for csw in parsed['csw_accounts']:
            csw_name = csw['name']
            csw_num = csw.get('number', '')
            match = suggestions.get(csw_name)
            if match:
                print(f"  {csw_name:<45} {csw_num:<6} {match['name']}")
            else:
                print(f"  {csw_name:<45} {csw_num:<6} ???")
                unmatched.append(csw)

        # Prompt for unmapped accounts
        account_map = {}
        for csw_name, match in suggestions.items():
            if match:
                account_map[csw_name] = match['id']

        if unmatched:
            print(f"\n  {len(unmatched)} account(s) need manual mapping:")
            for csw in unmatched:
                csw_name = csw['name']
                csw_num = csw.get('number', '')
                hint = f" [{csw_num}]" if csw_num else ""
                while True:
                    try:
                        user_input = input(f"  Grid account for \"{csw_name}\"{hint}: ").strip()
                    except (EOFError, KeyboardInterrupt):
                        print("\n  Import cancelled.")
                        return _refused()
                    if not user_input:
                        print("    Account is required. Type 'accounts' to see list, or Ctrl+C to cancel.")
                        continue
                    acct = resolve_account(user_input)
                    if acct:
                        account_map[csw_name] = acct['id']
                        print(f"    → {acct['name']} ({acct['description']})")
                        break

        # Determine ref prefix
        if len(parts) >= 2:
            ref_prefix = parts[1]
        else:
            fy = models.get_meta('fiscal_year', '')
            default_prefix = f"{fy[-2:]}AJE" if fy else 'AJE'
            try:
                user_prefix = input(f"  AJE ref prefix [{default_prefix}]: ").strip()
            except (EOFError, KeyboardInterrupt):
                print("\n  Import cancelled.")
                return _refused()
            ref_prefix = user_prefix if user_prefix else default_prefix

        # Confirm
        print(f"\n  Ready to post {n} entries with prefix '{ref_prefix}'")
        try:
            confirm = input("  Post all entries? [y/N]: ").strip().lower()
        except (EOFError, KeyboardInterrupt):
            print("\n  Import cancelled.")
            return _refused()
        if confirm != 'y':
            print("  Import cancelled.")
            return _refused()

        # Post entries
        try:
            result = models.import_aje_entries(parsed['entries'], account_map, ref_prefix,
                                               journal_account=ref_prefix)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()

        if result['errors']:
            _refused()
        if self._json:
            return self._out({'ok': not result['errors'], 'posted': result['posted'],
                              'skipped': result['skipped'], 'errors': result['errors'],
                              'journal': ref_prefix})
        print(f"\n  Import complete:")
        print(f"    Posted:   {result['posted']}")
        print(f"    Skipped:  {result['skipped']}")
        if result['errors']:
            print(f"\n  Errors ({len(result['errors'])}):")
            for e in result['errors'][:20]:
                print(f"    {e['entry']}: {e['reason']}")
            if len(result['errors']) > 20:
                print(f"    ... and {len(result['errors']) - 20} more")
        if result['posted']:
            print(f"\n  Verify: tb")

    # ─── reports ─────────────────────────────────────────────────

    def do_tb(self, arg):
        """Trial balance (raw: Dr column = positive, Cr column = negative).
        Usage: tb [as-of-date] [--detail]

        Default: Statement-ordered Control Trial Balance (BS -> RE.OB -> IS),
        collapsing off-statement subledgers (AR, AP.SUB, WIP, etc.) into their
        BS/IS control line with a Subledger Summary Schedule printed below.
        Pass --detail for the flat alphabetical list of every posting account."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        detailed = False
        rest = []
        for p in parts:
            if p == '--detail':
                detailed = True
            else:
                rest.append(p)
        as_of = ' '.join(rest).strip() if rest else None

        if as_of:
            normalized = _normalize_date(as_of)
            if not normalized:
                print(f"  Invalid date: '{as_of}'")
                print("  Use YYYY-MM-DD format, e.g. 2025-12-31")
                return _refused()
            as_of = normalized

        name = models.get_meta('company_name', '')

        if detailed:
            # Flat alphabetical posting trial balance (raw: +Dr / -Cr)
            with models.get_db() as db:
                accounts = db.execute("SELECT * FROM accounts WHERE account_type='posting' ORDER BY name").fetchall()
            if self._json:
                out, dr, cr = [], 0, 0
                for a in accounts:
                    raw = models.get_account_balance(a['id'], date_to=as_of)
                    if raw:
                        out.append({'account': a['name'], 'number': a['account_number'] or '',
                                    'description': a['description'] or '', 'cents': raw})
                        dr += max(raw, 0); cr += max(-raw, 0)
                return self._out({'as_of': as_of or '', 'mode': 'detail', 'rows': out,
                                  'totals': {'debit_cents': dr, 'credit_cents': cr, 'balanced': dr == cr}})
            print(f"\n  Trial Balance (Detailed){' — ' + name if name else ''}")
            if as_of:
                print(f"  As of: {as_of}")
            print(f"  Display: raw (+Dr / -Cr)")
            print()

            rows = []
            total_dr = 0
            total_cr = 0
            for acct in accounts:
                raw = models.get_account_balance(acct['id'], date_to=as_of)
                if raw == 0:
                    continue
                if raw > 0:
                    total_dr += raw
                    rows.append((acct['account_number'] or '', acct['name'], fmt(raw), ''))
                else:
                    total_cr += abs(raw)
                    rows.append((acct['account_number'] or '', acct['name'], '', fmt(abs(raw))))

            if not rows:
                print("  (no balances)")
                return

            table(['No.', 'Account', 'Debit', 'Credit'], rows, 'llrr')
            print(f"  {'─' * 60}")
            print(f"  {'TOTALS':<35} {fmt(total_dr):>12}  {fmt(total_cr):>12}")
            diff = total_dr - total_cr
            if diff != 0:
                print(f"  *** OUT OF BALANCE BY {fmt(abs(diff))} ***")
        else:
            # Default (v204): Statement-ordered Control TB + Subledger Schedules
            tb = models.get_control_trial_balance(as_of)
            if self._json:
                return self._out({
                    'as_of': as_of or '',
                    'mode': 'control',
                    'rows': [
                        {
                            'account': r['name'],
                            'number': r['account_number'],
                            'description': r['description'],
                            'cents': r['raw_cents'],
                            'report': r['report_name'],
                            'section': r['section'],
                            'is_control': r['is_control'],
                            'schedule_label': r['schedule_label'],
                            'leaf_count': r['leaf_count'],
                        }
                        for r in tb['rows']
                    ],
                    'totals': {
                        'debit_cents': tb['total_dr'],
                        'credit_cents': tb['total_cr'],
                        'balanced': tb['balanced'],
                    },
                    'subledgers': [
                        {
                            'control_account': s['control_name'],
                            'control_description': s['control_desc'],
                            'statement': s['statement'],
                            'schedule': s['schedule_label'],
                            'description': s['schedule_desc'],
                            'net_cents': s['net_raw_cents'],
                            'ties': s['ties'],
                            'rows': [
                                {
                                    'account': la['name'],
                                    'number': la['account_number'],
                                    'description': la['description'],
                                    'cents': la['raw_cents'],
                                }
                                for la in s['rows']
                            ],
                        }
                        for s in tb['subledgers']
                    ],
                })

            print(f"\n  Trial Balance{' — ' + name if name else ''}")
            if as_of:
                print(f"  As of: {as_of}")
            print(f"  Display: raw (+Dr / -Cr) · Control TB (use 'tb --detail' for flat list)")
            print()

            if not tb['rows']:
                print("  (no balances)")
                return

            trows = []
            for r in tb['rows']:
                ref = f"See Sched. {r['schedule_label']} ({r['leaf_count']})" if r['is_control'] else r['report_name']
                trows.append((
                    r['account_number'],
                    r['name'],
                    ref,
                    fmt(r['debit']) if r['debit'] else '',
                    fmt(r['credit']) if r['credit'] else '',
                ))
            table(['No.', 'Account', 'Report / Sched.', 'Debit', 'Credit'], trows, 'lllrr')
            print(f"  {'─' * 72}")
            print(f"  {'TOTALS':<45} {fmt(tb['total_dr']):>12}  {fmt(tb['total_cr']):>12}")
            diff = tb['total_dr'] - tb['total_cr']
            if diff != 0:
                print(f"  *** OUT OF BALANCE BY {fmt(abs(diff))} ***")

            for sub in tb['subledgers']:
                print(f"\n  ── Subledger Schedule: {sub['schedule_label']} — {sub['schedule_desc'] or sub['control_desc']} (Control: {sub['control_name']} on {sub['statement']}) ──")
                srows = [
                    (la['account_number'], la['name'], la['description'],
                     fmt(la['debit']) if la['debit'] else '',
                     fmt(la['credit']) if la['credit'] else '')
                    for la in sub['rows']
                ]
                table(['No.', 'Account', 'Description', 'Debit', 'Credit'], srows, 'lllrr')
                print(f"  Schedule {sub['schedule_label']} Net (ties to {sub['control_name']}): "
                      f"{fmt(sub['net_raw_cents'])}")

    def do_reports(self, arg):
        """List all reports."""
        if not self._require_books():
            return
        reports = models.get_reports()
        if self._json:
            return self._out([{'id': r['id'], 'name': r['name'], 'description': r['description'] or ''}
                              for r in reports])
        if not reports:
            print("  No reports defined.")
            return
        rows = [(str(r['id']), r['name'], r['description']) for r in reports]
        table(['ID', 'Name', 'Description'], rows)

    def do_editreport(self, arg):
        """Edit a report's description.
        Usage: editreport <name> --desc "New Description"

        Examples:
          editreport BS --desc "Balance Sheet - TecToc Energy Ltd"
          editreport IS --desc "Income Statement 2026"
        """
        if not self._require_books():
            return

        parts = _split_args(arg)
        if not parts:
            print('  Usage: editreport <name> --desc "New Description"')
            print('  Example: editreport BS --desc "Balance Sheet - TecToc Energy Ltd"')
            return _refused()

        rpt_name = parts[0]
        rpt = models.find_report_by_name(rpt_name)
        if not rpt:
            print(f"  Report not found: '{rpt_name}'")
            reports = models.get_reports()
            if reports:
                print(f"  Available: {', '.join(r['name'] for r in reports)}")
            return _refused()

        # Parse --desc flag
        new_desc = None
        i = 1
        while i < len(parts):
            if parts[i] == '--desc' and i + 1 < len(parts):
                new_desc = parts[i + 1]
                i += 2
            else:
                print(f"  Unknown option: '{parts[i]}'")
                print('  Use --desc "text" to change description')
                return _refused()

        if new_desc is None:
            print("  Nothing to change. Specify --desc.")
            print(f"  Current description: {rpt['description']}")
            return _refused()

        try:
            old_desc = rpt['description']
            models.update_report(rpt['id'], description=new_desc)
            if self._json:
                return self._out({'ok': True, 'report': rpt['name'], 'old_description': old_desc,
                                  'description': new_desc})
            print(f"  Report updated: {rpt['name']}")
            print(f"    Old: {old_desc}")
            print(f"    New: {new_desc}")
        except Exception as e:
            print(f"  Error updating report: {e}")
            _refused()

    def do_report(self, arg):
        """Run a report. Usage: report <name> [from_date] [to_date]"""
        if not self._require_books():
            return
        parts = _split_args(arg)
        if not parts:
            print("  Usage: report <name> [from_date] [to_date]")
            reports = models.get_reports()
            if reports:
                print(f"  Available: {', '.join(r['name'] for r in reports)}")
            return _refused()

        rpt = models.find_report_by_name(parts[0])
        if not rpt:
            print(f"  Report not found: '{parts[0]}'")
            reports = models.get_reports()
            if reports:
                print(f"  Available: {', '.join(r['name'] for r in reports)}")
            return _refused()

        date_from = parts[1] if len(parts) > 1 else rpt.get('period_begin', '')
        date_to = parts[2] if len(parts) > 2 else rpt.get('period_end', '')

        data = models.compute_report_column(rpt['id'], date_from or None, date_to or None)
        if self._json:
            jrows = []
            for item, balance in data:
                itype = item['item_type']
                desc = item['description'] or item.get('acct_desc', '') or ''
                if itype == 'label' and not desc and item.get('sep_style') in ('single', 'double'):
                    itype = 'separator'
                jrows.append({
                    'id': item['id'],
                    'item_type': itype,
                    'account': item.get('acct_name') or '',
                    'description': desc,
                    'indent': item.get('indent', 0) or 0,
                    'cents': balance if itype in ('account', 'total') else None,
                    'computed': item.get('computed') or '',
                })
            return self._out({
                'report': rpt['name'],
                'description': rpt['description'] or '',
                'company': models.get_meta('company_name', ''),
                'date_from': date_from or '',
                'date_to': date_to or '',
                'rows': jrows,
            })

        name = models.get_meta('company_name', '')
        print(f"\n  {rpt['name']} — {rpt['description']}")
        if name:
            print(f"  {name}")
        if date_from or date_to:
            print(f"  Period: {date_from or 'start'} to {date_to or 'end'}")
        print()

        for item, balance in data:
            itype = item['item_type']
            # v169: code AND plain name, so the operator sees what the client sees.
            desc = item['description'] or item.get('acct_desc', '') or ''
            indent = item.get('indent', 0) or 0
            pad = '  ' * indent
            # v174: a blank label styled single/double is a rule, as on screen.
            if itype == 'label' and not desc and item.get('sep_style') in ('single', 'double'):
                itype = 'separator'

            if itype == 'separator':
                style = item.get('sep_style', '')
                if style == 'double':
                    print(f"  {'':<40} {'═' * 14}")
                elif style == 'single':
                    print(f"  {'':<40} {'─' * 14}")
                elif style == 'blank':
                    print()
                else:
                    print()
            elif itype == 'label':
                print(f"  {pad}{desc}")
            else:
                # account or total
                bal_str = fmt(balance) if balance != 0 else '—'
                acct_name = item.get('acct_name', '') or ''
                display = f"{acct_name:<10} {desc}".rstrip() if acct_name else desc
                print(f"  {pad}{display:<40} {bal_str:>14}")

    def do_balance(self, arg):
        """Show account balance (raw: +Dr, -Cr). Usage: balance <account> [from] [to]"""
        if not self._require_books():
            return
        parts = _split_args(arg)
        if not parts:
            print("  Usage: balance <account> [from_date] [to_date]")
            print("  Example: balance BANK.CHQ")
            return _refused()

        acct = resolve_account(parts[0])
        if not acct:
            return

        date_from = parts[1] if len(parts) > 1 else None
        date_to = parts[2] if len(parts) > 2 else None

        for d in (date_from, date_to):
            if d and not _normalize_date(d):
                print(f"  Invalid date: '{d}'")
                return _refused()
        date_from = _normalize_date(date_from) if date_from else None
        date_to = _normalize_date(date_to) if date_to else None
        raw = models.get_account_balance(acct['id'], date_from, date_to)
        if self._json:
            sign = 1 if acct['normal_balance'] == 'D' else -1
            return self._out({'account': acct['name'], 'from': date_from or '', 'to': date_to or '',
                              'cents': raw, 'normal_balance': acct['normal_balance'],
                              'normal_side_cents': raw * sign})
        print(f"  {acct['name']}: {fmt(raw)}")

    # ─── export ──────────────────────────────────────────────────

    def do_exportcsv(self, arg):
        """Export a report to CSV file.
        Usage: exportcsv <report> [filename] [from_date] [to_date]

        Columns: Description, Account, Type, Balance
        If no filename given, defaults to <report_name>.csv

        Examples:
          exportcsv BS
          exportcsv IS income_2025.csv 2025-01-01 2025-12-31
        """
        if not self._require_books():
            return

        parts = _split_args(arg)
        if not parts:
            print("  Usage: exportcsv <report> [filename] [from_date] [to_date]")
            reports = models.get_reports()
            if reports:
                print(f"  Available reports: {', '.join(r['name'] for r in reports)}")
            return _refused()

        rpt = models.find_report_by_name(parts[0])
        if not rpt:
            print(f"  Report not found: '{parts[0]}'")
            reports = models.get_reports()
            if reports:
                print(f"  Available: {', '.join(r['name'] for r in reports)}")
            return _refused()

        # Parse remaining args: [filename] [from_date] [to_date]
        filename = None
        date_from = None
        date_to = None

        remaining = parts[1:]
        if remaining:
            # If first remaining arg looks like a filename (has extension or not a date)
            if remaining[0].endswith('.csv') or (not _normalize_date(remaining[0]) and len(remaining[0]) != 10):
                filename = remaining[0]
                remaining = remaining[1:]

            if remaining:
                date_from = _normalize_date(remaining[0])
                if not date_from:
                    print(f"  Invalid from-date: '{remaining[0]}'")
                    print("  Use YYYY-MM-DD format.")
                    return _refused()
            if len(remaining) > 1:
                date_to = _normalize_date(remaining[1])
                if not date_to:
                    print(f"  Invalid to-date: '{remaining[1]}'")
                    print("  Use YYYY-MM-DD format.")
                    return _refused()

        if not filename:
            filename = f"{rpt['name']}.csv"

        if not _check_workspace(os.path.abspath(filename)):
            return

        if not date_from:
            date_from = rpt.get('period_begin', '') or None
        if not date_to:
            date_to = rpt.get('period_end', '') or None

        data = models.compute_report_column(rpt['id'], date_from, date_to)

        try:
            with open(filename, 'w', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow(['Description', 'Account', 'Type', 'Balance'])

                for item, balance in data:
                    itype = item['item_type']
                    if itype == 'separator':
                        continue

                    desc = item['description'] or item.get('acct_desc', '') or ''
                    acct_name = item.get('acct_name', '') or ''
                    bal_str = fmt_plain(balance) if balance != 0 else '0.00'

                    writer.writerow([desc, acct_name, itype, bal_str])

            row_count = sum(1 for item, _ in data if item['item_type'] != 'separator')
            if self._json:
                return self._out({'ok': True, 'path': os.path.abspath(filename),
                                  'report': rpt['name'], 'description': rpt['description'],
                                  'date_from': date_from or '', 'date_to': date_to or '',
                                  'rows': row_count})
            print(f"  ✓ Exported: {filename}")
            print(f"    Report: {rpt['name']} — {rpt['description']}")
            if date_from or date_to:
                print(f"    Period: {date_from or 'start'} to {date_to or 'end'}")
            print(f"    Rows:   {row_count}")
        except OSError as e:
            print(f"  Cannot write file: {e}")
            _refused()

    def do_exportwriteup(self, arg):
        """Export the write-up / working-paper handoff JSON snapshot.
        Usage: exportwriteup [filename] [--as-at YYYY-MM-DD]

        One JSON: CY + PY fully itemized, five fiscal years of per-account
        comparatives, the chart with leadsheet codes, the statement layouts,
        and the check_books verdict.
        Default filename: <Company>_<FY>_writeup.json beside the books.

        --as-at: read an EARLIER year end of the same book (one of its own
        year ends, not after the working one). Everything is anchored on that
        year; nothing is written to the book (no meta, lock or audit row).
        """
        opts, rest = _take_flags(_split_args(arg), ['--as-at'])
        if opts is None:
            return _refused()
        as_at = opts.get('--as-at')
        if len(rest) > 1:
            print("  One filename only (quote a name with spaces).")
            return _refused()
        if not self._require_books():
            return
        import json as _json
        fname = os.path.expanduser(rest[0]) if rest else ''
        if fname and not _check_workspace(fname):
            return
        try:
            payload = models.export_writeup(as_at=as_at)
        except ValueError as e:
            print(f"  {e}")
            return _refused()
        if not fname:
            safe = payload['meta']['company_name'].replace(' ', '_')[:40]
            fname = os.path.join(
                os.path.dirname(models.get_db_path()),
                f"{safe}_{payload['meta']['fiscal_year']}_writeup.json")
            if not _check_workspace(fname):
                return
        with open(fname, 'w') as f:
            _json.dump(payload, f, indent=1)
        m = payload['meta']
        if self._json:
            return self._out({'ok': True, 'path': fname, 'meta': m,
                              'accounts': len(payload['accounts']),
                              'comparative_years': [c['fiscal_year'] for c in payload['comparatives']]})
        print(f"  Wrote {fname}")
        print(f"  {m['itemized_transactions']} transactions itemized "
              f"({m['py_start']} .. {m['cy_end']}); "
              f"{m['transactions_before_window']} before / "
              f"{m['transactions_after_window']} after the window; "
              f"5 comparative years; {len(payload['accounts'])} accounts.")

    def do_contact(self, arg):
        """Show or set customer contact info on a posting account.
        Usage: contact <account> [--name N] [--email E] [--address A] [--terms D] [--pay-url U] [--json]
        """
        if not self._require_books():
            return
        opts, rest = _take_flags(_split_args(arg),
                                 ['--name', '--email', '--address', '--terms', '--pay-url'])
        if opts is None:
            return _refused()
        if not rest:
            if opts:
                print("  Usage: contact <account> [--name N] [--email E] [--address A] [--terms D] [--pay-url U]")
                return _refused()
            contacts = models.list_contacts()
            if self._json:
                return self._out({'contacts': contacts})
            if not contacts:
                print("  No contacts saved yet. Set one with: contact AR.ACME --email billing@acme.com")
            else:
                for c in contacts:
                    print(f"  {c['account']:<18} {c['name']:<26} {c['email']}")
        elif len(rest) > 1:
            print("  One account name only.")
            return _refused()
        else:
            acct = rest[0]
            try:
                if opts:
                    c = models.set_contact(
                        acct,
                        name=opts.get('--name'),
                        email=opts.get('--email'),
                        address=opts.get('--address'),
                        terms_days=opts.get('--terms'),
                        pay_url=opts.get('--pay-url'),
                    )
                else:
                    c = models.get_contact(acct)
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            if self._json:
                return self._out(c)
            print(f"  {c['account']} — {c['name']}")
            if c['email']:
                print(f"    Email:   {c['email']}")
            if c['address']:
                print(f"    Address: {c['address'].replace(chr(10), ' / ')}")
            if c['terms_days'] is not None:
                print(f"    Terms:   Net {c['terms_days']} days")
            if c['pay_url']:
                print(f"    Pay URL: {c['pay_url']}")

    def do_invoicesettings(self, arg):
        """Show or set company-level invoice header and payment defaults.
        Usage: invoicesettings [--address A] [--email E] [--tax-number T] [--pay-url U] [--note N] [--terms D] [--currency C] [--json]
        """
        if not self._require_books():
            return
        opts, rest = _take_flags(_split_args(arg),
                                 ['--address', '--email', '--tax-number', '--pay-url',
                                  '--note', '--terms', '--currency'])
        if opts is None:
            return _refused()
        if rest:
            print("  invoicesettings takes --flag value pairs only.")
            return _refused()
        try:
            if opts:
                s = models.set_invoice_settings(
                    address=opts.get('--address'),
                    email=opts.get('--email'),
                    tax_number=opts.get('--tax-number'),
                    pay_url=opts.get('--pay-url'),
                    payment_note=opts.get('--note'),
                    terms_days=opts.get('--terms'),
                    currency=opts.get('--currency'),
                )
            else:
                s = models.get_invoice_settings()
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out(s)
        print("  Invoice settings:")
        print(f"    Address:      {s['address'].replace(chr(10), ' / ') or '(blank)'}")
        print(f"    Email:        {s['email'] or '(blank)'}")
        print(f"    Tax #:        {s['tax_number'] or '(blank)'}")
        print(f"    Terms:        Net {s['terms_days']} days" if s['terms_days'] else "    Terms:        Due on receipt")
        print(f"    Currency:     {s['currency'] or '(default)'}")
        print(f"    Pay URL:      {s['pay_url'] or '(none)'}")
        print(f"    Payment note: {s['payment_note'] or '(none)'}")

    def do_invoice(self, arg):
        """Render a posted AR transaction to a PDF invoice + email handoff payload.
        Usage: invoice <txn_id> [--pay-url URL] [--due YYYY-MM-DD] [--note TEXT] [--customer ACCT] [--out FILE] [--json]
        """
        if not self._require_books():
            return
        opts, rest = _take_flags(_split_args(arg),
                                 ['--pay-url', '--due', '--note', '--customer', '--out'])
        if opts is None:
            return _refused()
        if len(rest) != 1 or not rest[0].isdigit():
            print("  Usage: invoice <txn_id> [--pay-url URL] [--due YYYY-MM-DD] [--note TEXT] [--customer ACCT] [--out FILE] [--json]")
            return _refused()
        txn_id = int(rest[0])
        try:
            inv = models.build_invoice_data(
                txn_id,
                pay_url=opts.get('--pay-url'),
                due_date=opts.get('--due'),
                note=opts.get('--note'),
                customer_account=opts.get('--customer'),
            )
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        out_path = os.path.expanduser(opts.get('--out') or models.default_invoice_path(inv['invoice_number']))
        out_abs = os.path.abspath(out_path)
        if not _check_workspace(out_abs):
            return
        import pdf_reports
        pdf_bytes = pdf_reports.invoice_pdf(inv)
        os.makedirs(os.path.dirname(out_abs) or '.', exist_ok=True)
        with open(out_abs, 'wb') as f:
            f.write(pdf_bytes)
        result = {
            **inv,
            'pdf_path': out_abs,
            'bytes': len(pdf_bytes),
        }
        if self._json:
            return self._out(result)
        print(f"  ✓ Invoice {inv['invoice_number']} — {inv['customer']['name']}  {inv['total_formatted']}")
        print(f"    PDF:     {out_abs} ({len(pdf_bytes):,} bytes)")
        print(f"    Due:     {inv['due_date']}")
        if inv['pay_url']:
            print(f"    Pay URL: {inv['pay_url']}")
        if inv['email_draft']['to']:
            print(f"    To:      {inv['email_draft']['to']}")
        print(f"    Subject: {inv['email_draft']['subject']}")

    def do_exporttb(self, arg):
        """Export trial balance to CSV (or PDF when filename ends with .pdf).
        Usage: exporttb [filename] [as-of-date] [--detail]

        Default (v204): Control Trial Balance in statement order + attached
        Subledger Summary Schedules. Pass --detail for flat posting accounts.

        Examples:
          exporttb
          exporttb trial_balance.csv 2025-12-31
          exporttb trial_balance.pdf 2025-12-31
          exporttb trial_balance_full.csv 2025-12-31 --detail
        """
        if not self._require_books():
            return

        parts = _split_args(arg)
        filename = None
        as_of = None
        detailed = False

        for p in parts:
            if p == '--detail':
                detailed = True
            elif p.endswith(('.csv', '.pdf')) or (not _normalize_date(p) and len(p) != 10):
                filename = p
            else:
                normalized = _normalize_date(p)
                if normalized:
                    as_of = normalized
                else:
                    print(f"  Invalid date: '{p}'")
                    print("  Use YYYY-MM-DD format, e.g. 2025-12-31")
                    return _refused()

        if not filename:
            filename = 'trial_balance.csv'

        if not _check_workspace(os.path.abspath(filename)):
            return

        company = models.get_meta('company_name', '')

        try:
            if filename.lower().endswith('.pdf'):
                import pdf_reports
                pdf_bytes = pdf_reports.tb_pdf(company or 'My Books', as_of=as_of, detailed=detailed)
                with open(filename, 'wb') as f:
                    f.write(pdf_bytes)
                if detailed:
                    accts, total_dr, total_cr = models.get_trial_balance(as_of)
                    row_count = len(accts)
                    sub_count = 0
                else:
                    tb = models.get_control_trial_balance(as_of)
                    row_count = len(tb['rows'])
                    total_dr, total_cr = tb['total_dr'], tb['total_cr']
                    sub_count = len(tb['subledgers'])
            elif detailed:
                with models.get_db() as db:
                    accounts = db.execute("SELECT * FROM accounts WHERE account_type='posting' ORDER BY name").fetchall()
                with open(filename, 'w', newline='', encoding='utf-8') as f:
                    writer = csv.writer(f)
                    writer.writerow(['Account Number', 'Name', 'Description', 'Normal Balance', 'Debit', 'Credit', 'Raw Balance'])
                    row_count = 0
                    total_dr = 0
                    total_cr = 0
                    for acct in accounts:
                        raw = models.get_account_balance(acct['id'], date_to=as_of)
                        if raw == 0:
                            continue
                        if raw > 0:
                            dr_str, cr_str = fmt_plain(raw), '0.00'
                            total_dr += raw
                        else:
                            dr_str, cr_str = '0.00', fmt_plain(abs(raw))
                            total_cr += abs(raw)
                        writer.writerow([
                            acct['account_number'] or '', acct['name'], acct['description'],
                            acct['normal_balance'], dr_str, cr_str, fmt_plain(raw)
                        ])
                        row_count += 1
                sub_count = 0
            else:
                tb = models.get_control_trial_balance(as_of)
                with open(filename, 'w', newline='', encoding='utf-8') as f:
                    writer = csv.writer(f)
                    writer.writerow(['Account Number', 'Name', 'Description', 'Report / Schedule', 'Normal Balance', 'Debit', 'Credit', 'Raw Balance'])
                    for r in tb['rows']:
                        ref = f"See Schedule {r['schedule_label']}" if r['is_control'] else r['report_name']
                        writer.writerow([
                            r['account_number'], r['name'], r['description'], ref, r['normal_balance'],
                            fmt_plain(r['debit']) if r['debit'] else '0.00',
                            fmt_plain(r['credit']) if r['credit'] else '0.00',
                            fmt_plain(r['raw_cents']),
                        ])
                    for sub in tb['subledgers']:
                        writer.writerow([])
                        writer.writerow([
                            '', f"SUBLEDGER SCHEDULE: {sub['schedule_label']}",
                            sub['schedule_desc'] or sub['control_desc'],
                            f"Control: {sub['control_name']}", '', '', '', ''
                        ])
                        for la in sub['rows']:
                            writer.writerow([
                                la['account_number'], la['name'], la['description'],
                                sub['schedule_label'], la['normal_balance'],
                                fmt_plain(la['debit']) if la['debit'] else '0.00',
                                fmt_plain(la['credit']) if la['credit'] else '0.00',
                                fmt_plain(la['raw_cents']),
                            ])
                row_count = len(tb['rows'])
                total_dr, total_cr = tb['total_dr'], tb['total_cr']
                sub_count = len(tb['subledgers'])

            diff = total_dr - total_cr
            if self._json:
                import hashlib
                with open(filename, 'rb') as hf:
                    sha256 = hashlib.sha256(hf.read()).hexdigest()
                return self._out({'ok': True, 'path': os.path.abspath(filename),
                                  'company': company, 'as_of': as_of or '',
                                  'mode': 'detail' if detailed else 'control',
                                  'accounts': row_count, 'subledgers': sub_count,
                                  'total_debit_cents': total_dr,
                                  'total_credit_cents': total_cr, 'diff_cents': diff,
                                  'balanced': diff == 0, 'sha256': sha256})
            print(f"  ✓ Exported: {filename}")
            if company:
                print(f"    Company: {company}")
            if as_of:
                print(f"    As of:   {as_of}")
            print(f"    Accounts with balances: {row_count}" + (f" ({sub_count} subledger schedule(s))" if sub_count else ''))
            if diff != 0:
                print(f"    *** OUT OF BALANCE BY {fmt(abs(diff))} ***")
        except OSError as e:
            print(f"  Cannot write file: {e}")
            _refused()

    # ─── rules ───────────────────────────────────────────────────

    def do_learnrules(self, arg):
        """Mine posted history for description->account patterns; propose import rules.

        Usage: learnrules [source_account] [--from YYYY-MM-DD] [--to YYYY-MM-DD]
                          [--min N] [--share 0.8] [--weak] [--accept]

        "Look at what we did last year and copy it." Prints what it found and
        shows its work. Nothing is written unless you pass --accept, and then
        only the ones it calls a rule (never a suggestion).
        """
        if not self._require_books():
            return
        parts = _split_args(arg)
        src, kw = '', {}
        accept = weak = False
        i = 0
        while i < len(parts):
            p = parts[i]
            if p == '--accept': accept = True
            elif p == '--weak': weak = True
            elif p == '--from' and i + 1 < len(parts): kw['date_from'] = parts[i+1]; i += 1
            elif p == '--to' and i + 1 < len(parts): kw['date_to'] = parts[i+1]; i += 1
            elif p == '--min' and i + 1 < len(parts): kw['min_count'] = int(parts[i+1]); i += 1
            elif p == '--share' and i + 1 < len(parts): kw['min_share'] = float(parts[i+1]); i += 1
            elif not p.startswith('--'): src = p
            i += 1

        res = models.learn_rules_from_history(
            source_account=src or None, include_weak=weak, **kw)
        if self._json:
            if accept:
                take = [{'keyword': p['keyword'], 'account': p['account']}
                        for p in res['proposals'] if p['verdict'] == 'rule' and not p['covered_by_existing']]
                wrote = models.create_rules_from_history(take) if take else {'written': [], 'refused': [], 'counts': {'written': 0, 'refused': 0}}
                return self._out(dict(res, accepted=wrote))
            return self._out(res)

        print(f"  Basis: {res['basis']}")
        print(f"  Scanned {res['transactions_scanned']} two-line transactions, "
              f"{res['keywords_found']} keywords.")
        if res['transactions_not_mined']:
            print(f"  NOT mined: {res['transactions_not_mined']} multi-leg transaction(s) "
                  f"— two-line entries only, so the other side is unambiguous.")
        sk = res['skipped']
        print(f"  Skipped: {sk['no_keyword']} no keyword, {sk['ambiguous_side']} ambiguous side, "
              f"{sk['suspense']} suspense, {sk['not_source']} not on the source account.")
        props = res['proposals']
        if not props:
            print("  Nothing met the thresholds. Lower --min or --share, or pass --weak.")
            return
        rows = [(p['keyword'], p['account'], str(p['count']), str(p['seen']),
                 f"{p['share']*100:.0f}%", p['verdict'],
                 'covered' if p['covered_by_existing'] else '',
                 ', '.join(f"{c['account']}x{c['count']}" for c in p['competing']))
                for p in props]
        table(['Keyword', 'Account', 'Hits', 'Seen', 'Share', 'Verdict', '', 'Also went to'],
              rows, 'llrrllll')
        if res['not_listed']:
            print(f"  ({res['not_listed']} more not listed — raise --limit)")
        if not accept:
            print()
            print("  Nothing written. Re-run with --accept to create the 'rule' rows.")
            return
        take = [{'keyword': p['keyword'], 'account': p['account']}
                for p in props if p['verdict'] == 'rule' and not p['covered_by_existing']]
        if not take:
            print("  Nothing to write — every rule-grade keyword is already covered.")
            return
        out = models.create_rules_from_history(take)
        print(f"  Wrote {out['counts']['written']} rule(s); refused {out['counts']['refused']}.")
        for r in out['refused']:
            print(f"    refused {r['keyword']}: {r['reason']}")

    def do_rules(self, arg):
        """List import rules."""
        if not self._require_books():
            return
        rules = models.get_import_rules()
        if self._json:
            return self._out([{'id': r['id'], 'keyword': r['keyword'], 'account': r['account_name'],
                               'tax_code': r['tax_code'] or '', 'priority': r['priority'],
                               'notes': r['notes'] or ''} for r in rules])
        if not rules:
            print("  No import rules defined.")
            print("  Add one: addrule <keyword> <account> [tax_code] [priority]")
            return
        rows = [(str(r['id']), r['keyword'], r['account_name'],
                 r['tax_code'] or '', str(r['priority']), r['notes'] or '') for r in rules]
        table(['ID', 'Keyword', 'Account', 'Tax', 'Pri', 'Notes'], rows, 'llllrl')

    def do_addrule(self, arg):
        """Add an import rule. Usage: addrule <keyword> <account> [tax_code] [priority]
        Example: addrule NETFLIX EX.COMP G5 10"""
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) < 2:
            print("  Usage: addrule <keyword> <account> [tax_code] [priority]")
            print("  Example: addrule NETFLIX EX.COMP G5 10")
            print()
            print("  keyword:  text to match in bank descriptions (case-insensitive)")
            print("  account:  account to post the expense/revenue to")
            print("  tax_code: tax code to apply (use 'taxcodes' to see options)")
            print("  priority: higher number = matched first (default: 0)")
            return _refused()

        keyword = parts[0]
        account = parts[1]
        tax = parts[2] if len(parts) > 2 else ''

        if len(parts) > 3:
            if parts[3].isdigit():
                pri = int(parts[3])
            else:
                print(f"  Invalid priority: '{parts[3]}'")
                print("  Priority must be a number (higher = matched first). Default is 0.")
                return _refused()
        else:
            pri = 0

        try:
            account = models.check_rule_target(account, tax)
        except ValueError as e:
            print(f"  !! {e}")
            print("  Use 'accounts' and 'taxcodes' to see what exists.")
            return _refused()

        models.save_import_rule(None, keyword, account, tax, pri)
        if self._json:
            return self._out({'ok': True, 'keyword': keyword, 'account': account,
                              'tax_code': tax or '', 'priority': pri})
        print(f"  ✓ Rule added: '{keyword}' → {account} (tax: {tax or 'none'}, priority: {pri})")

    def do_editrule(self, arg):
        """Edit an existing import rule.
        Usage: editrule <id> <keyword> <account> [tax_code|none] [priority]
        Example: editrule 5 NETFLIX EX.COMP G5 20

        A tax code or priority left off keeps the rule's current one;
        'none' removes the tax code.
        """
        if not self._require_books():
            return

        parts = _split_args(arg)
        if len(parts) < 3:
            print("  Usage: editrule <id> <keyword> <account> [tax_code] [priority]")
            print("  Example: editrule 5 NETFLIX EX.COMP G5 20")
            print("  Use 'rules' to see rule IDs.")
            return _refused()

        if not parts[0].isdigit():
            print(f"  Invalid rule ID: '{parts[0]}'")
            print("  Use 'rules' to see rule IDs.")
            return _refused()

        rule_id = int(parts[0])
        keyword = parts[1]
        account = parts[2]

        # Verify the rule exists
        rule = next((r for r in models.get_import_rules() if r['id'] == rule_id), None)
        if not rule:
            print(f"  Rule #{rule_id} not found.")
            print("  Use 'rules' to see all rules and their IDs.")
            return _refused()

        # v173: what is left off keeps its value; 'none' clears the tax code.
        tax = parts[3] if len(parts) > 3 else (rule['tax_code'] or '')
        if tax.lower() == 'none':
            tax = ''
        if len(parts) > 4:
            if parts[4].isdigit():
                pri = int(parts[4])
            else:
                print(f"  Invalid priority: '{parts[4]}'")
                print("  Priority must be a number (higher = matched first).")
                return _refused()
        else:
            pri = rule['priority'] or 0

        try:
            account = models.check_rule_target(account, tax)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()

        models.save_import_rule(rule_id, keyword, account, tax, pri,
                                rule['notes'] if 'notes' in rule.keys() else '')
        if self._json:
            return self._out({'ok': True, 'id': rule_id, 'keyword': keyword, 'account': account,
                              'tax_code': tax or '', 'priority': pri})
        print(f"  ✓ Rule #{rule_id} updated: '{keyword}' → {account} (tax: {tax or 'none'}, priority: {pri})")

    def do_delrule(self, arg):
        """Delete an import rule. Usage: delrule <id>"""
        arg = _unquote(arg)
        if not self._require_books():
            return

        arg = arg.strip()
        if not arg:
            print("  Usage: delrule <id>")
            print("  Use 'rules' to see rule IDs.")
            return _refused()

        if not arg.isdigit():
            print(f"  Invalid rule ID: '{arg}'")
            print("  Use 'rules' to see rule IDs.")
            return _refused()

        rule_id = int(arg)

        # Verify the rule exists
        existing_rules = models.get_import_rules()
        rule = None
        for r in existing_rules:
            if r['id'] == rule_id:
                rule = r
                break

        if not rule:
            print(f"  Rule #{rule_id} not found.")
            print("  Use 'rules' to see all rules and their IDs.")
            return _refused()

        models.delete_import_rule(rule_id)
        if self._json:
            return self._out({'ok': True, 'id': rule_id, 'keyword': rule['keyword'],
                              'account': rule['account_name']})
        print(f"  ✓ Rule #{rule_id} deleted: '{rule['keyword']}' → {rule['account_name']}")

    # ─── reconciliation ──────────────────────────────────────────

    def do_reconcile(self, arg):
        """Bank reconciliation (raw: +Dr, -Cr).
        Usage: reconcile <account>                         book / cleared / uncleared
               reconcile <account> list [as-of]            the uncleared lines, with line ids
               reconcile <account> list --cleared [from] [to]
                                                           the CLEARED lines: line id, statement tag
               reconcile <account> clear <tag> <line_id> [line_id ...]
                                                           mark lines cleared on a statement
               reconcile <account> reopen <line_id> [line_id ...]

        <tag> is the statement the lines cleared on (2026-03-31, MAR-2026).
        What cleared is read off the statement; every id must be
        a line on <account> or nothing is marked."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        if not parts:
            print("  Usage: reconcile <account> [list [as-of] | clear <tag> <line_id>... | reopen <line_id>...]")
            print("  Example: reconcile BANK.CHQ clear 2026-03-31 412 415 418")
            return _refused()
        acct = resolve_account(parts[0])
        if not acct:
            return
        sub = parts[1].lower() if len(parts) > 1 else ''

        if sub == 'list' and '--cleared' in parts:
            dates = [p for p in parts[2:] if p != '--cleared']
            if len(dates) > 2:
                print("  Usage: reconcile <account> list --cleared [from] [to]")
                return _refused()
            norm = []
            for d in dates:
                nd = _normalize_date(d)
                if not nd:
                    print(f"  Invalid date: '{d}'")
                    return _refused()
                norm.append(nd)
            if len(norm) == 1:
                norm = [None, norm[0]]
            lo, hi = (norm + [None, None])[:2]
            got = models.cleared_lines(acct['id'], lo, hi)
            if self._json:
                return self._out({'account': acct['name'], 'from': lo or '', 'to': hi or '',
                                  'cleared': [{'line_id': c['line_id'], 'date': c['date'],
                                               'tag': c['tag'] or '', 'description': c['description'] or '',
                                               'cents': c['amount']} for c in got],
                                  'total_cents': sum(c['amount'] for c in got)})
            rows = [(str(c['line_id']), c['date'], c['tag'] or '(no statement)',
                     (c['description'] or '')[:40], fmt(c['amount'])) for c in got]
            print(f"\n  Cleared: {acct['name']}"
                  f"{' from ' + lo if lo else ''}{' to ' + hi if hi else ''}  (raw +Dr / -Cr)")
            table(['Line', 'Date', 'Statement', 'Description', 'Amount'], rows, 'rlllr')
            plain = sum(1 for c in got if not c['tag'])
            print(f"  {len(got)} line(s), total {fmt(sum(c['amount'] for c in got))}"
                  f"{f'; {plain} with no statement date' if plain else ''}")
            return

        if sub == 'list':
            as_of = None
            if len(parts) > 2:
                as_of = _normalize_date(parts[2])
                if not as_of:
                    print(f"  Invalid date: '{parts[2]}'")
                    return _refused()
            rows, total = [], 0
            if self._json:
                un = [e for e in models.get_ledger(acct['id'], date_to=as_of) if not e['reconciled']]
                return self._out({'account': acct['name'], 'as_of': as_of or '',
                                  'uncleared': [{'line_id': e['line_id'], 'date': e['date'],
                                                 'description': e['description'] or '',
                                                 'cents': e['raw_amount']} for e in un],
                                  'total_cents': sum(e['raw_amount'] for e in un)})
            for e in models.get_ledger(acct['id'], date_to=as_of):
                if e['reconciled']:
                    continue
                total += e['raw_amount']
                rows.append((str(e['line_id']), e['date'], (e['description'] or '')[:40],
                             fmt(e['raw_amount'])))
            print(f"\n  Uncleared: {acct['name']}{' as of ' + as_of if as_of else ''}  (raw +Dr / -Cr)")
            table(['Line', 'Date', 'Description', 'Amount'], rows, 'rllr')
            print(f"  {len(rows)} line(s), total {fmt(total)}")
            return

        if sub in ('clear', 'reopen'):
            reopen = sub == 'reopen'
            tag = ''
            ids = parts[2:]
            if not reopen:
                if len(parts) < 4:
                    print("  Usage: reconcile <account> clear <tag> <line_id> [line_id ...]")
                    return _refused()
                tag, ids = parts[2], parts[3:]
            ids = [i for x in ids for i in x.split(',') if i]
            try:
                r = models.reconcile_lines(acct['id'], ids, tag, reopen)
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            if reopen:
                print(f"  ✓ {r['count']} line(s) on {acct['name']} reopened.")
            else:
                print(f"  ✓ {r['count']} line(s) on {acct['name']} cleared"
                      f"{' on ' + str(r['value']) if r['value'] != 1 else ''}.")
        elif sub:
            print(f"  Unknown: '{parts[1]}'. Use list, clear or reopen.")
            return _refused()

        with models.get_db() as db:
            book = db.execute(
                "SELECT COALESCE(SUM(l.amount),0) FROM lines l WHERE l.account_id=?",
                (acct['id'],)).fetchone()[0]
            # v168: REC_SQL, not reconciled=1 — a line cleared with a statement
            # tag stores the TAG, and the old test left it out of "cleared".
            cleared = db.execute(
                f"SELECT COALESCE(SUM(l.amount),0) FROM lines l WHERE l.account_id=? AND {models.REC_SQL}",
                (acct['id'],)).fetchone()[0]

        if self._json:
            return self._out({'account': acct['name'], 'book_cents': book,
                              'cleared_cents': cleared, 'uncleared_cents': book - cleared})
        print(f"\n  Reconciliation: {acct['name']}  (raw +Dr / -Cr)")
        print(f"  Book balance:     {fmt(book)}")
        print(f"  Cleared balance:  {fmt(cleared)}")
        print(f"  Uncleared:        {fmt(book - cleared)}")

    # ─── pinned balances (v188) ──────────────────────────────────

    def _pin_line(self, parts, usage):
        """<account> <txn> -> (account, line id), or None after a refusal."""
        if len(parts) < 2:
            print(f"  Usage: {usage}")
            return _refused()
        acct = resolve_account(parts[0])
        if not acct:
            return None
        try:
            return acct, models.line_for(acct['id'], parts[1])
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()

    def do_pin(self, arg):
        """Pin the running balance at one entry: a sticky note that says what
        the balance there should be. Posts nothing.
        Usage: pin <account> <txn> [balance | =] ["note"]
          txn      the Txn number the ledger shows, or L<line id>
          balance  raw (+Dr / -Cr), like every amount here. Blank or = takes
                   the running balance as it stands now.
          note     free text (the statement it came from, say).
        Pinning an entry that already has a pin updates it. Anything that later
        changes the history up to that entry turns the pin OFF (pins --off)."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        got = self._pin_line(parts, 'pin <account> <txn> [balance | =] ["note"]')
        if not got:
            return
        acct, lid = got
        amount, memo = None, None
        if len(parts) > 2 and parts[2] != '=':
            try:
                amount = models.parse_amount(parts[2])
            except ValueError:
                print(f"  !! '{parts[2]}' is not an amount.")
                return _refused()
        if len(parts) > 3:
            memo = ' '.join(parts[3:])
        try:
            p = models.pin_balance(lid, amount, memo)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out(_pin_json(p))
        print(f"  ✓ Pinned {acct['name']} {p['date']} at {fmt(p['pinned'])}: {_pin_cell(p)}"
              f"{'  ' + p['memo'] if p['memo'] else ''}")

    def do_unpin(self, arg):
        """Remove the pin on one entry.
        Usage: unpin <account> <txn>"""
        if not self._require_books():
            return
        got = self._pin_line(_split_args(arg), 'unpin <account> <txn>')
        if not got:
            return
        acct, lid = got
        try:
            models.unpin(line_id=lid)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        if self._json:
            return self._out({'ok': True, 'account': acct['name'], 'line_id': lid})
        print(f"  ✓ Pin removed ({acct['name']} line {lid}).")

    def do_pins(self, arg):
        """Every pinned balance and whether it still ties.
        Usage: pins [account] [--off]
          --off  only the pins that no longer tie (or whose entry was deleted);
                 exits 1 when there are any, so a script can use it as a check."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        only_off = '--off' in parts
        parts = [p for p in parts if p != '--off']
        aid = None
        if parts:
            acct = resolve_account(parts[0])
            if not acct:
                return
            aid = acct['id']
        got = models.get_pins(aid, only_off=only_off)
        if self._json:
            self._out({'pins': [_pin_json(p) for p in got],
                       'off': sum(1 for p in got if p['status'] != models.PIN_OK)})
            return _refused() if only_off and got else True
        if not got:
            print("  No pins that are off." if only_off else
                  "  No pins. Pin a balance with: pin <account> <txn>")
        else:
            rows = [(str(p['id']), p['account'], p['date'], p['description'][:30],
                     fmt(p['pinned']), _pin_cell(p), p['memo'][:30]) for p in got]
            table(['Pin', 'Account', 'Date', 'Description', 'Pinned', 'Status', 'Note'], rows, 'rlllrll')
            off = sum(1 for p in got if p['status'] != models.PIN_OK)
            print(f"  {len(got)} pin(s), {off} off  (raw +Dr / -Cr)")
            if only_off:
                return _refused()

    # ─── who did what (v189) ─────────────────────────────────────

    def do_whoami(self, arg):
        """Who this CLI acts as in these books. Every change it makes is stamped
        with this user. Name yourself with GRID_AGENT="Name" (an agent; the CLI
        is never a person). Unnamed, you are AI."""
        if not self._require_books():
            return
        try:
            a = models.current_actor()
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        lock, words = models.effective_lock()
        if self._json:
            return self._out({'id': a['id'], 'initials': a['initials'], 'name': a['name'],
                              'role': a['role'], 'door': a['door'],
                              'edit_date': a.get('edit_date') or '',
                              'cannot_write_through': lock})
        print(f"  {a['initials']}  {a['name']}  ({'person' if a['role'] == 'human' else 'agent'}, "
              f"{a['id']}, via {a['door']})")
        print(f"  Cannot write on or before: {words if lock else '(nothing locked)'}")

    def do_users(self, arg):
        """Everyone who has worked in these books. Read-only here: only a person
        changes users (Options > Users in the browser)."""
        if not self._require_books():
            return
        us = models.get_users(include_retired=True)
        if self._json:
            return self._out({'users': [{k: u[k] for k in ('id', 'slot', 'role', 'name', 'initials',
                                                           'edit_date', 'active')} for u in us]})
        rows = [(str(u['slot']), u['initials'], u['name'], 'person' if u['role'] == 'human' else 'agent',
                 u['id'], u['edit_date'] or '', '' if u['active'] else 'retired') for u in us]
        table(['Slot', 'Who', 'Name', 'Role', 'ID', 'Edit date', ''], rows, 'rllllll')

    def do_log(self, arg):
        """The audit log: who did what. The last n changes, oldest first.
        Usage: log [n] [--txn <id>] [--who <initials>] [--since YYYY-MM-DD] [--action <a>]
          n         how many lines (default 30)
          actions   post memo post-batch edit recode move delete delete-aje
                    delete-batch account lock lock-accept pin user delete-report
                    unlink-total delete-total restore start
          account   one line per field changed on an account (description,
                    number, GIFI, lead sheet, normal balance, related company)"""
        if not self._require_books():
            return
        parts = _split_args(arg)
        opts, rest, i = {}, [], 0
        while i < len(parts):
            if parts[i] in ('--txn', '--who', '--since', '--action'):
                if i + 1 >= len(parts):
                    print(f"  Usage: log [n] [--txn <id>] [--who <initials>] [--since date] [--action a]")
                    return _refused()
                opts[parts[i][2:]] = parts[i + 1]
                i += 2
            else:
                rest.append(parts[i]); i += 1
        try:
            n = int(rest[0]) if rest else 30
            txn = int(opts['txn']) if 'txn' in opts else None
        except ValueError:
            print("  !! n and --txn are numbers.")
            return _refused()
        since = opts.get('since')
        if since and not _normalize_date(since):
            print(f"  Invalid date: '{since}'")
            return _refused()
        rows = models.get_audit(limit=n, txn_id=txn, initials=opts.get('who'),
                                since=_normalize_date(since) if since else None,
                                action=opts.get('action'))
        if self._json:
            return self._out({'rows': [{k: r[k] for k in ('at', 'initials', 'user_id', 'role', 'door',
                                                          'action', 'txn_id', 'batch', 'summary')}
                                       for r in rows]})
        if not rows:
            print("  Nothing logged for that.")
        for r in reversed(rows):
            print(f"  {r['at']}  {(r['initials'] or '--'):<3} {r['door']:<6} {r['action']:<12} "
                  f"{r['summary']}")

    # ─── tax codes ───────────────────────────────────────────────

    def do_taxcodes(self, arg):
        """List tax codes."""
        if not self._require_books():
            return
        codes = models.get_tax_codes()
        if self._json:
            return self._out([{'code': c['id'], 'description': c['description'],
                               'rate_percent': c['rate_percent'],
                               'collected_account': c['collected_account'] or '',
                               'paid_account': c['paid_account'] or ''} for c in codes])
        if not codes:
            print("  No tax codes defined.")
            return
        rows = [(c['id'], c['description'], f"{c['rate_percent']}%",
                 c['collected_account'] or '', c['paid_account'] or '') for c in codes]
        table(['Code', 'Description', 'Rate', 'Collected', 'Paid'], rows)

    def do_taxcode(self, arg):
        """Add, change or delete a tax code (v187; it was browser-only).
        Usage: taxcode <CODE> <rate %> [--paid <acct>] [--collected <acct>] [--desc "text"]
               taxcode delete <CODE>
        Example: taxcode H13 13 --paid GST.IN --collected GST.OUT --desc "HST 13% (Ontario)"

        Tax on an import rule's rows is split from its code: tax = gross x rate /
        (100 + rate), to the paid account on a purchase (ITC) and the collected
        account on a sale (blank = GST.IN / GST.OUT). Both must be posting
        accounts in the chart. A code an import rule uses cannot be deleted."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        if len(parts) == 2 and parts[0].lower() == 'delete':
            try:
                models.delete_tax_code(parts[1])
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            print(f"  ✓ Tax code {parts[1].upper()} deleted.")
            return
        create_acct = '--create' in parts
        parts = [p for p in parts if p != '--create']
        opts, rest = _take_flags(parts, ('--paid', '--collected', '--desc'))
        if opts is None or len(rest) != 2:
            print('  Usage: taxcode <CODE> <rate %> [--paid <acct>] [--collected <acct>] [--desc "text"] [--create]')
            print("         taxcode delete <CODE>")
            return _refused()
        try:
            code = models.save_tax_code(rest[0], opts.get('--desc', ''), rest[1].rstrip('%'),
                                        opts.get('--collected', ''), opts.get('--paid', ''),
                                        auto_create=create_acct)
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        tc = models.get_tax_code(code)
        if self._json:
            return self._out({'ok': True, 'code': code, 'rate_percent': tc['rate_percent'],
                              'paid_account': tc['paid_account'] or 'GST.IN',
                              'collected_account': tc['collected_account'] or 'GST.OUT',
                              'description': tc['description'] or ''})
        print(f"  ✓ Tax code {code}: {tc['rate_percent']}%, paid to {tc['paid_account'] or 'GST.IN'}, "
              f"collected to {tc['collected_account'] or 'GST.OUT'}.")

    # ─── lock date ───────────────────────────────────────────────

    def do_lock(self, arg):
        """Show or set the lock date.
        Usage: lock                         show it
               lock YYYY-MM-DD              move it forward
               lock YYYY-MM-DD --reopen     move it BACK (reopens a closed period)
               lock none --reopen           clear it
               lock YYYY-MM-DD --accept "reason"
                                            re-lock and accept a reopened window's change
               lock history                 every change, with the reopened windows

        Moving forward is free. Moving back is refused without --reopen, and is
        recorded; check_books reports the reopened window from then on. A change
        that was meant (a late AJE year) is accepted with --accept and a reason;
        check reads that window as ok until something in it changes again."""
        if not self._require_books():
            return
        parts = _split_args(arg)
        reopen = '--reopen' in parts
        parts = [p for p in parts if p != '--reopen']
        accept = None
        if '--accept' in parts:
            i = parts.index('--accept')
            accept = parts[i + 1] if i + 1 < len(parts) else ''
            parts = parts[:i] + parts[i + 2:]
            if not accept.strip() or accept.startswith('--'):
                print('  !! --accept needs a reason, e.g. lock 2026-09-30 --accept "24AJE posted"')
                return _refused()
        if self._json and (not parts or parts[0].lower() == 'history'):
            return self._out({'lock_date': models.get_meta('lock_date', '') or '',
                              'history': [dict(h) for h in models.lock_history()],
                              'reopened': [dict(r) for r in models.reopened_periods()]})
        if parts and parts[0].lower() == 'history':
            hist = models.lock_history()
            if not hist:
                print("  No lock changes recorded.")
                return
            for h in hist:
                back = h['from_date'] and (not h['to_date'] or h['to_date'] < h['from_date'])
                print(f"  {h['at']}  {h['from_date'] or '(none)':>10} -> {h['to_date'] or '(none)':<10}"
                      f"  {h['via'] or '':<4}{'  REOPENED' if back else ''}")
            for r in models.reopened_periods():
                acc = (f"; accepted {r['accepted_at']}: {r['accepted_note']}" if r['accepted'] else '')
                mark = '!!' if r['changed'] else '  '
                print(f"  {mark} window {r['to_date'] or 'start'}..{r['from_date']} reopened {r['at']}{acc}: "
                      f"{'CHANGED since' if r['changed'] else 'unchanged since'}"
                      f" ({r['accepted_count'] if r['accepted'] else r['txn_count']} then,"
                      f" {r['txn_count_now']} now)")
            return
        if accept is not None and not parts:
            print('  !! --accept needs the lock date, e.g. lock 2026-09-30 --accept "24AJE posted"')
            return _refused()
        if parts:
            date_str = parts[0]
            if date_str.lower() == 'none':
                normalized = ''
            else:
                normalized = _normalize_date(date_str)
                if not normalized:
                    print(f"  Invalid date: '{date_str}'")
                    print("  Use YYYY-MM-DD format, e.g. 2025-12-31")
                    return _refused()
            try:
                res = models.set_fiscal_settings(lock_date=normalized, reopen=reopen, via='cli',
                                                 accept=accept or '')
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            if res.get('accepted'):
                print(f"  ✓ {res['accepted']} reopened window(s) accepted: {accept}")
            if not normalized:
                print("  ✓ Lock cleared (recorded).")
                return
            print(f"  ✓ Lock date set: {normalized}")
            print("  Transactions on or before this date cannot be posted, edited, or deleted.")
            if res.get('pins_off'):
                print(f"  !! {models.pins_off_warning(res['pins_off'])}")
        else:
            lock = models.get_meta('lock_date', '')
            if lock:
                print(f"  Lock date: {lock}")
                print("  Transactions on or before this date are protected.")
            else:
                print("  Lock date: (none)")
                print("  Set one with: lock YYYY-MM-DD")

    def do_company(self, arg):
        """Show or set the company name printed on every statement.
        Usage: company ["New Name Ltd."]"""
        if not self._require_books():
            return
        arg = _unquote(arg)
        if not arg:
            name = models.get_meta('company_name', '')
            if self._json:
                return self._out({'company_name': name})
            print(f"  Company: {name or '(unnamed)'}")
            return
        try:
            models.set_fiscal_settings(company_name=arg, via='cli')
        except ValueError as e:
            print(f"  !! {e}")
            return _refused()
        self.prompt = f'Grid/{arg}> '
        if self._json:
            return self._out({'ok': True, 'company_name': arg})
        print(f"  ✓ Company name: {arg}")

    # ─── Validate ─────────────────────────────────────────────

    def do_validate(self, arg):
        """Validate the report total-to chain.
        Usage: validate

        Checks that the IS chain reaches RE on the BS, that RE.OB totals into RE
        and RE.OPEN/RE.CLOSE are computed display lines, that total report items
        have accounts linked, and that the BS balances (and BS RE == IS Closing RE).
        """
        if not self._require_books():
            return

        issues = models.validate_report_chain()
        errors = [i for i in issues if i['level'] == 'error']
        warnings = [i for i in issues if i['level'] == 'warning']
        ok = [i for i in issues if i['level'] == 'ok']
        if self._json:
            return self._out({'ok': not errors, 'errors': errors, 'warnings': warnings,
                              'issues': issues})

        if ok:
            print(f"\n  {ok[0]['message']}")

        if warnings:
            print(f"\n  Warnings ({len(warnings)}):")
            for w in warnings:
                print(f"    ⚠ {w['message']}")

        if errors:
            print(f"\n  Errors ({len(errors)}):")
            for e in errors:
                print(f"    ✗ {e['message']}")

        if not errors and not warnings:
            print("  All checks passed.")
        elif errors:
            print(f"\n  {len(errors)} error(s) found. The report chain has problems.")
        print()

    def do_trace(self, arg):
        """Trace the accumulation tree for a report account.
        Usage: trace <account> [as-of-date]

        Shows what feeds into the account total, with amounts and sources.
        Useful for understanding why a total shows a particular number.

        Examples:
          trace RE                      # All-time RE accumulation
          trace RE 2025-05-31           # RE as of a specific date
          trace NETEARN 2024-06-01 2025-05-31  # NETEARN for a date range
        """
        if not self._require_books():
            return

        parts = _split_args(arg)
        if not parts:
            print("  Usage: trace <account> [date_to | date_from date_to]")
            return _refused()

        acct_name = parts[0].upper()
        date_from = None
        date_to = None
        if len(parts) == 2:
            date_to = models.normalize_date(parts[1])
        elif len(parts) >= 3:
            date_from = models.normalize_date(parts[1])
            date_to = models.normalize_date(parts[2])

        result = models.trace_account(acct_name, date_from, date_to)
        if self._json:
            return self._out(dict(result, account=acct_name, date_from=date_from or '', date_to=date_to or ''))

        if result['display'] == 0 and not result['contributors']:
            print(f"\n  {acct_name}: not found on any report or has no activity.")
            return

        nb = result['normal_balance']
        period = ""
        if date_from and date_to:
            period = f" ({date_from} to {date_to})"
        elif date_to:
            period = f" (as of {date_to})"

        print(f"\n  {acct_name} ({nb}-normal){period}")
        print(f"  Display: {models.fmt_amount(result['display'])}")
        if result['own_raw'] != 0:
            sign = 1 if nb == 'D' else -1
            print(f"  Own postings: {models.fmt_amount(result['own_raw'] * sign)}")

        if result['feeds_into']:
            print(f"  Feeds into: {', '.join(result['feeds_into'])}")

        if result['contributors']:
            print(f"\n  {'Account':<20s} {'Report':<6s} {'Own':>14s} {'+ Received':>14s} {'= Dumped':>14s}")
            print(f"  {'─'*20} {'─'*6} {'─'*14} {'─'*14} {'─'*14}")
            for c in result['contributors']:
                sign = 1 if nb == 'D' else -1
                own_d = models.fmt_amount(c['own_raw'] * sign) if c['own_raw'] else '—'
                acc_d = models.fmt_amount(c['accumulated'] * sign) if c['accumulated'] else '—'
                val_d = models.fmt_amount(c['display'])
                print(f"  {c['name']:<20s} {c['report']:<6s} {own_d:>14s} {acc_d:>14s} {val_d:>14s}")

            print(f"  {'─'*20} {'─'*6} {'─'*14} {'─'*14} {'─'*14}")
            total_dumped = sum(c['value_dumped'] for c in result['contributors'])
            sign = 1 if nb == 'D' else -1
            print(f"  {'Total':<27s} {'':>14s} {'':>14s} {models.fmt_amount(total_dumped * sign):>14s}")
        print()

    # ─── YE rollover ───────────────────────────────────────────




    def do_aje(self, arg):
        """Adjusting entries. Usage:
             aje                          — the years on file
             aje <journal>                — the adjustments in one year
             aje new [NAME] [description] — set a year up (suggests if omitted)
             aje post <journal> <file.csv>  — post ONE entry from a CSV
             aje del <journal> <ref>      — remove one entry, every leg of it

        The post CSV carries the entry's header on its first lines and then the
        legs — this is one adjustment, not a batch:

            ref,26AJE03
            date,2026-12-31
            description,Rcd 2026 tax provision
            EX.TAX,100.00
            GST.PAY,(80.00)
            AP,(20.00)

        ref and date may be omitted — the next reference in the journal's own
        sequence and the working year-end are used. Amount is signed as Grid
        displays: plain is a DEBIT, brackets or a leading minus is a CREDIT.
        NEVER include the journal account itself; Grid posts that side.
        """
        if not self._require_books():
            return
        parts = _split_args(arg)

        if not parts:
            js = models.aje_journals()
            if self._json:
                return self._out({'journals': [
                    {'name': j['name'], 'description': j['description'] or '',
                     'entries': len(models.aje_groups(j['id'])),
                     'balance_cents': models.get_account_balance(j['id']),
                     'next_ref': models.next_aje_ref(j['id'])}
                    for j in js
                ]})
            if not js:
                print("  No years of adjusting entries yet.")
                print("  Set one up with:  aje new")
                return
            for j in js:
                n = len(models.aje_groups(j['id']))
                bal = models.get_account_balance(j['id'])
                flag = '' if bal == 0 else f"  !! journal is {models.fmt_amount_plain(bal)}, should be 0.00"
                print(f"  {j['name']:<10} {(j['description'] or ''):<28} {n:>3} entr"
                      f"{'y' if n == 1 else 'ies'}   next {models.next_aje_ref(j['id'])}{flag}")
            return

        cmd = parts[0].lower()

        if cmd == 'new':
            sug = models.suggest_aje_batch()
            name = parts[1] if len(parts) > 1 else sug['account']
            desc = ' '.join(parts[2:]) if len(parts) > 2 else sug['description']
            try:
                acct = models.create_aje_batch(name, desc)
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            if self._json:
                return self._out({'ok': True, 'action': 'new', 'journal': acct['name'],
                                  'description': acct['description'] or '',
                                  'next_ref': models.next_aje_ref(acct['id'])})
            print(f"  ✓ {acct['name']} — {acct['description']}")
            print(f"    First entry will be {models.next_aje_ref(acct['id'])}")
            return

        if cmd == 'del':
            if len(parts) < 3:
                print("  Usage: aje del <journal> <ref>")
                return _refused()
            acct = models.get_account_by_name(parts[1])
            if not acct or not models.is_aje_journal(acct['id']):
                print(f"  '{parts[1]}' is not a year of adjusting entries.")
                return _refused()
            try:
                n = models.delete_aje(acct['id'], parts[2])
                if self._json:
                    return self._out({'ok': True, 'action': 'del', 'journal': acct['name'],
                                      'ref': parts[2], 'lines_removed': n})
                print(f"  ✓ {parts[2]} removed ({n} lines).")
            except ValueError as e:
                print(f"  !! {e}")
                _refused()
            return

        if cmd == 'post':
            if len(parts) < 3:
                print("  Usage: aje post <journal> <file.csv>")
                return _refused()
            acct = models.get_account_by_name(parts[1])
            if not acct or not models.is_aje_journal(acct['id']):
                print(f"  '{parts[1]}' is not a year of adjusting entries.")
                return _refused()
            path = os.path.expanduser(' '.join(parts[2:]))
            if not _check_workspace(path):
                return
            if not os.path.exists(path):
                print(f"  File not found: {path}")
                return _refused()
            ref = date_str = desc = ''
            rows = []
            import csv as _csv
            with open(path, newline='', encoding='utf-8-sig') as fh:
                for raw in _csv.reader(fh):
                    if not raw or not (raw[0] or '').strip():
                        continue
                    key = raw[0].strip().lower()
                    val = (raw[1].strip() if len(raw) > 1 else '')
                    if key == 'ref':          ref = val
                    elif key == 'date':       date_str = val
                    elif key == 'description': desc = val
                    else:
                        try:
                            rows.append({'account': raw[0].strip(),
                                         'amount': models.parse_amount(val) if val else 0})
                        except ValueError:
                            print(f"  !! '{val}' is not an amount (line for {raw[0].strip()})")
                            return _refused()
            anchor = models.fiscal_anchor()
            try:
                v = models.post_aje(acct['id'], ref or models.next_aje_ref(acct['id']),
                                    date_str or (anchor['cy_end'] if anchor else ''),
                                    desc, rows)
            except ValueError as e:
                print(f"  !! {e}")
                return _refused()
            if self._json:
                return self._out({'ok': True, 'action': 'post', 'journal': acct['name'],
                                  'ref': v['ref'], 'txn_ids': v['txn_ids'],
                                  'debit_cents': v['debit_cents'], 'credit_cents': v['credit_cents'],
                                  'journal_balance_cents': models.get_account_balance(acct['id']),
                                  'next_ref': models.next_aje_ref(acct['id'])})
            print(f"  ✓ {v['ref']} posted — {len(v['txn_ids'])} legs, "
                  f"Dr {models.fmt_amount_plain(v['debit_cents'])} "
                  f"Cr {models.fmt_amount_plain(v['credit_cents'])}")
            print(f"    {acct['name']} balance: "
                  f"{models.fmt_amount_plain(models.get_account_balance(acct['id']))} (must be 0.00)")
            print(f"    Next reference: {models.next_aje_ref(acct['id'])}")
            return

        acct = models.get_account_by_name(parts[0])
        if not acct or not models.is_aje_journal(acct['id']):
            print(f"  '{parts[0]}' is not a year of adjusting entries. Try:  aje")
            return _refused()
        groups = models.aje_groups(acct['id'])
        if self._json:
            return self._out({'journal': acct['name'], 'description': acct['description'] or '',
                              'entries': groups, 'next_ref': models.next_aje_ref(acct['id'])})
        if not groups:
            print(f"  {acct['name']} has no adjustments yet. First will be "
                  f"{models.next_aje_ref(acct['id'])}.")
            return
        for g in groups:
            flag = '' if g['balanced'] else '   !! out of balance'
            print(f"  {g['date']}  {g['ref']:<10} {g['description']}{flag}")
            for l in g['lines']:
                print(f"      {(l['account'] or '—'):<16} "
                      f"{models.fmt_amount_plain(l['amount']):>14}")
        print(f"  {len(groups)} entr{'y' if len(groups) == 1 else 'ies'}; "
              f"next {models.next_aje_ref(acct['id'])}")

    def do_fye(self, arg):
        """Show or set the fiscal year end being WORKED ON — the year the
        statements report. Usage: fye [YYYY-MM-DD]"""
        arg = _unquote(arg)
        if not self._require_books():
            return
        arg = arg.strip()
        if arg:
            normalized = _normalize_date(arg)
            if not normalized:
                print(f"  Invalid date: '{arg}'")
                print("  Use YYYY-MM-DD format, e.g. 2026-05-31")
                return _refused()
            try:
                r = models.set_fiscal_settings(working_ye=normalized)
            except ValueError as e:
                print(f"  {e}")
                return _refused()
            if self._json:
                return self._out(dict(r, ok=True))
            print(f"  ✓ Working year-end: {r['working_ye']}")
            print(f"    Posting closes after {r['ceiling']}")
        else:
            a = models.fiscal_anchor()
            if self._json:
                return self._out({'anchor': a, 'ceiling': models.fiscal_ceiling() or ''})
            if not a:
                print("  Fiscal year end: (not set)")
                print("  Set one with: fye YYYY-MM-DD")
                return
            print(f"  Working year-end: {a['cy_end']}")
            print(f"  Current period:   {a['cy_start']} to {a['cy_end']}")
            print(f"  Comparative:      {a['py_start']} to {a['py_end']}")
            print(f"  Posting closes:   {models.fiscal_ceiling()}")

    def do_ceiling(self, arg):
        """Show or set how far past the working year-end posting stays open.
        Usage: ceiling [cy|next]   (cy = stop at the working YE, next = one year on)"""
        arg = _unquote(arg)
        if not self._require_books():
            return

        arg = arg.strip().lower()
        if arg:
            if arg not in ('cy', 'next'):
                print(f"  Unknown setting: '{arg}'")
                print("  Use 'ceiling cy' (stop at the working year-end) or")
                print("      'ceiling next' (open the following year).")
                return _refused()
            try:
                r = models.set_fiscal_settings(ceiling_mode=arg)
            except ValueError as e:
                print(f"  {e}")
                return _refused()
            if self._json:
                return self._out(dict(r, ok=True))
            print(f"  ✓ Posting now closes after {r['ceiling']}")
        else:
            mode = models.get_meta('fy_ceiling_mode', 'cy') or 'cy'
            anchor = models.fiscal_anchor()
            if self._json:
                return self._out({'mode': mode, 'working_ye': anchor['cy_end'] if anchor else '',
                                  'ceiling': models.fiscal_ceiling() or ''})
            print(f"  Working year-end:   {anchor['cy_end'] if anchor else '(not set)'}")
            print(f"  Posting closes:     {models.fiscal_ceiling() or '(none)'}"
                  f" ({'one year ahead' if mode == 'next' else 'same as working YE'})")

    # ─── quit ────────────────────────────────────────────────────

    def do_quit(self, arg):
        """Exit Grid CLI."""
        print("  Bye.")
        return True

    do_exit = do_quit
    do_EOF = do_quit  # Ctrl+D

    # ─── default / error handling ────────────────────────────────

    def default(self, line):
        """Handle unknown commands."""
        cmd_word = line.split()[0] if line.split() else line
        print(f"  Unknown command: '{cmd_word}'")
        print("  Type 'help' for available commands.")
        _refused()

    def emptyline(self):
        """Do nothing on empty input."""
        pass


# ─── Argument parsing helper ─────────────────────────────────────

def _normalize_csv(rows_raw):
    """Delegates to models.normalize_csv — ONE csv normalizer for all interfaces
    (content-based header detection, extra-field repair, signed Debit/Credit
    netting on multi-column exports)."""
    return models.normalize_csv(rows_raw)

def _split_args(s):
    """Split command arguments, respecting quoted strings."""
    try:
        return shlex.split(s or '')
    except ValueError:
        return (s or '').split()

def _print_layout_check(r):
    """What a layout door did to the statements: totals that moved, the report check."""
    moved = r.get('totals_moved') or []
    print("    totals moved: " + ('none' if not moved else
          ', '.join(f"{m['account']} {fmt(m['was'])} -> {fmt(m['now'])}" for m in moved)))
    print("    validate: " + ('clean' if not r['validate'] else
          '; '.join(f"{i['level']}: {i['message']}" for i in r['validate'])))

def _take_flags(parts, names):
    """Pull `--flag value` pairs out of a split argument list.
    Returns (dict, remaining parts), or (None, parts) after printing why."""
    opts, rest, i = {}, [], 0
    while i < len(parts):
        p = parts[i]
        if p.startswith('--'):
            if p not in names:
                print(f"  Unknown option: '{p}'. Options here: {', '.join(names)}")
                return None, parts
            if i + 1 >= len(parts):
                print(f"  {p} needs a value.")
                return None, parts
            opts[p] = parts[i + 1]
            i += 2
            continue
        rest.append(p)
        i += 1
    return opts, rest

def _unquote(s):
    """A command that reads its argument as plain text (a search, a path, a
    date) sees it without the quoting one-shot mode adds to keep words
    together: `search "two words"` searches two words."""
    return ' '.join(_split_args(s))

def _normalize_date(s):
    """Try to normalize a date string to YYYY-MM-DD."""
    return models.normalize_date(s)


# ─── Main ────────────────────────────────────────────────────────

def _oneshot_command(argv):
    """Rebuild the command line from argv WITHOUT losing the shell's quoting.

    Previously this was ' '.join(argv): the shell had already removed the quotes,
    so `postx 2025-12-31 "Prelim: vehicle costs"` posted the description
    "Prelim". Each argument now stays one argument (shlex.join).
      - One argument holding the whole command (`cli.py db "tb 2025-12-31"`)
        is taken as the command line itself, as it always was.
      - The old workaround, quotes inside the quotes ('"two words"'), still
        works: an argument wrapped in a matching pair of quotes loses that
        one pair rather than storing the quote marks as text.
    """
    if len(argv) == 1:
        return argv[0]
    out = []
    for a in argv:
        if len(a) >= 2 and a[0] == a[-1] and a[0] in '"\'':
            a = a[1:-1]
        out.append(a)
    return shlex.join(out)


for _n in ('do_importcsv', 'do_importofx', 'do_importgl'):
    getattr(GridCLI, _n).__doc__ += GridCLI._IMPORT_HELP


def _restore(path, parts, as_json=False):
    """The restore door for both the shell and one-shot (models.restore_backup)."""
    if not _check_workspace(path):
        return
    if not parts:
        snaps = models.list_backups(path)
        if as_json:
            return {'ok': True, 'snapshots': [
                {'file': os.path.basename(p), 'path': p, 'size_bytes': os.path.getsize(p)}
                for p in snaps
            ]}
        for p in snaps:
            print(f"  {os.path.basename(p)}   {os.path.getsize(p):>12,} bytes")
        print(f"  {len(snaps)} snapshot(s) in {os.path.join(os.path.dirname(os.path.abspath(path)), 'backups')}"
              if snaps else "  No snapshots of these books yet.")
        return None
    if len(parts) != 1:
        print("  Usage: restore <snapshot>   (see: help restore)")
        return _refused()
    try:
        r = models.restore_backup(path, parts[0])
    except ValueError as e:
        print(f"  !! {e}")
        return _refused()
    if as_json:
        return {'ok': True, **r}
    print(f"  ✓ Restored from {r['from']}")
    print(f"    The books it replaced ({', '.join(r['moved']) or 'nothing was there'}) "
          f"are in {r['set_aside']}")
    return None


def _rehearse_state():
    """Capture posting account balances (raw cents) and txn count for --rehearse diff."""
    with models.get_db() as db:
        rows = db.execute("""
            SELECT a.name, a.description, COALESCE(SUM(l.amount), 0) AS bal
            FROM accounts a
            LEFT JOIN lines l ON l.account_id = a.id
            WHERE a.account_type = 'posting'
            GROUP BY a.id
            ORDER BY a.name
        """).fetchall()
        txn_count = db.execute("SELECT COUNT(*) FROM transactions").fetchone()[0]
    return {
        'balances': {r['name']: (int(r['bal']), r['description'] or '') for r in rows},
        'txn_count': int(txn_count),
    }


def _rehearse_diff(before, after, issues):
    """Compute exact before/after trial-balance and validation diff for --rehearse."""
    b_map = before['balances']
    a_map = after['balances']
    all_names = sorted(set(b_map.keys()) | set(a_map.keys()))
    moved = []
    for name in all_names:
        b_bal, b_desc = b_map.get(name, (0, ''))
        a_bal, a_desc = a_map.get(name, (0, ''))
        if b_bal != a_bal:
            moved.append({
                'account': name,
                'description': a_desc or b_desc,
                'before_cents': b_bal,
                'after_cents': a_bal,
                'delta_cents': a_bal - b_bal,
            })
    errors = [i for i in issues if i.get('level') == 'error']
    warnings = [i for i in issues if i.get('level') == 'warning']
    tb_net = sum(b for b, _ in a_map.values())
    return {
        'moved_accounts': moved,
        'accounts_added': sorted(set(a_map.keys()) - set(b_map.keys())),
        'accounts_removed': sorted(set(b_map.keys()) - set(a_map.keys())),
        'txn_count_before': before['txn_count'],
        'txn_count_after': after['txn_count'],
        'txn_delta': after['txn_count'] - before['txn_count'],
        'tb_balanced_after': tb_net == 0,
        'tb_net_cents': tb_net,
        'validate_errors': errors,
        'validate_warnings': warnings,
    }


def _print_rehearse_diff(diff):
    print("\n  ── Rehearsal diff (live books were NOT modified) ──")
    print(f"  Transactions: {diff['txn_count_before']} -> {diff['txn_count_after']}"
          f" ({diff['txn_delta']:+d})")
    if diff['accounts_added']:
        print(f"  Accounts added: {', '.join(diff['accounts_added'])}")
    if diff['accounts_removed']:
        print(f"  Accounts removed: {', '.join(diff['accounts_removed'])}")
    if diff['moved_accounts']:
        print(f"  Balances moved ({len(diff['moved_accounts'])}):")
        for m in diff['moved_accounts']:
            print(f"    {m['account']:<18} {fmt(m['before_cents']):>14} -> {fmt(m['after_cents']):>14}"
                  f"  (delta {fmt(m['delta_cents'])})")
    else:
        print("  Balances moved: none")
    print(f"  TB balanced: {'yes' if diff['tb_balanced_after'] else 'NO (' + fmt(diff['tb_net_cents']) + ')'}"
          f" · validate: {len(diff['validate_errors'])} error(s), {len(diff['validate_warnings'])} warning(s)")


def _run_one_captured(cli, cmd_line, as_json):
    """Run one CLI command, returning (ok, parsed_result_or_None)."""
    global _REFUSED
    _REFUSED = False
    if as_json:
        words = (cmd_line or '').lower().split()
        own_opt = words[:2] == ['gifi', 'export']
        run_line = cmd_line
        if not own_opt and not re.search(r'(^|\s)--json(?=\s|$)', run_line):
            run_line = f"{run_line} --json"
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                cli.onecmd(run_line)
        except Exception as e:
            if 'readonly' in str(e).lower():
                _REFUSED = True
                return False, {'ok': False, 'refused': f"Read-only mode (--ro): cannot write to these books ({e})."}
            raise
        raw = buf.getvalue().strip()
        try:
            parsed = json.loads(raw) if raw else {'ok': not _REFUSED}
        except ValueError:
            parsed = {'ok': not _REFUSED, ('refused' if _REFUSED else 'message'): raw}
        return (not _REFUSED), parsed
    try:
        cli.onecmd(cmd_line)
    except Exception as e:
        if 'readonly' in str(e).lower():
            _REFUSED = True
            print(f"  !! Read-only mode (--ro): cannot write to these books ({e}).")
            return False, None
        raise
    return (not _REFUSED), None


def _run_batch(cli, raw_lines, as_json=False):
    """v203: Fail-fast batch runner. Skips blanks and '#' comments; stops on first refusal."""
    commands = []
    for lineno, raw in enumerate(raw_lines, 1):
        s = raw.strip()
        if not s or s.startswith('#'):
            continue
        commands.append((lineno, s))

    results = []
    stopped_at = None
    ok = True
    for lineno, cmd_line in commands:
        if not as_json:
            print(f"  [{lineno}] {cmd_line}")
        step_ok, parsed = _run_one_captured(cli, cmd_line, as_json=as_json)
        if as_json:
            results.append({'line': lineno, 'cmd': cmd_line, 'ok': step_ok, 'result': parsed})
        if not step_ok:
            ok = False
            stopped_at = lineno
            if not as_json:
                print(f"  !! Batch stopped at line {lineno} (refused).")
            break

    return {
        'ok': ok,
        'ran': len(results) if as_json else (commands.index((stopped_at, next(c for l, c in commands if l == stopped_at))) + 1 if stopped_at is not None else len(commands)),
        'total': len(commands),
        'stopped_at': stopped_at,
        'results': results,
    }


def main():
    # v189 — the CLI is an AGENT's door, always. It may name itself
    # (GRID_AGENT="Claude"); it can never sign as a person.
    models.act_as(os.environ.get('GRID_AGENT', ''), models.ROLE_AI, 'cli')
    cli = GridCLI()

    args = sys.argv[1:]

    if not args:
        # Interactive mode, no file specified
        print("\n  Grid CLI — Simple. Analog. Robust.")
        print("  Type 'help' for commands, 'open <path>' to load books.\n")
        cli.cmdloop()
        return

    # v183: `cli.py new <folder> ...` makes books in one shot. The first word
    # is otherwise read as the books path, and making the books is the first
    # thing an agent has to do (the outside review hit "File not found: new").
    if args[0].lower() == 'new':
        cli.onecmd(_oneshot_command(args))
        sys.exit(1 if _REFUSED else 0)

    # First arg = db path (optional --force/-f, --ro/--read-only, --rehearse, --batch, --script <file>)
    force = False
    read_only = False
    rehearse = False
    batch = False
    script_path = None
    for flag in ('--force', '-f'):
        if flag in args:
            args = [a for a in args if a != flag]
            force = True
    for flag in ('--ro', '--read-only'):
        if flag in args:
            args = [a for a in args if a != flag]
            read_only = True
    if '--rehearse' in args:
        args = [a for a in args if a != '--rehearse']
        rehearse = True
    if '--batch' in args:
        args = [a for a in args if a != '--batch']
        batch = True
    if '--script' in args:
        idx = args.index('--script')
        if idx + 1 >= len(args):
            print("  --script requires a file path.")
            sys.exit(1)
        script_path = args[idx + 1]
        args = args[:idx] + args[idx + 2:]

    as_json = '--json' in args[1:] and [a.lower() for a in args[1:3]] != ['gifi', 'export']

    def _fail_early(msg):
        if as_json:
            print(json.dumps({'ok': False, 'refused': msg}, indent=1))
        else:
            print(f"  !! {msg}")
        sys.exit(1)

    if not args:
        _fail_early("Missing books.db path.")
    if read_only and rehearse:
        _fail_early("Cannot combine --ro and --rehearse (--rehearse runs against an isolated scratch copy).")
    if batch and script_path:
        _fail_early("Cannot combine --batch (stdin) and --script <file>.")

    db_path = os.path.expanduser(args[0])
    if os.path.isdir(db_path):
        db_path = os.path.join(db_path, 'books.db')

    # v182: restore must work on books too damaged (or too empty) to open, so
    # it runs WITHOUT opening them first.
    if len(args) > 1 and args[1].lower() == 'restore':
        r_parts = [a for a in args[2:] if a != '--json']
        if as_json:
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                res = _restore(db_path, r_parts, as_json=True)
            if res is not None:
                print(json.dumps(res, indent=1, default=str))
            else:
                msg = ' '.join(buf.getvalue().split())
                print(json.dumps({'ok': False, 'refused': msg}, indent=1))
        else:
            _restore(db_path, r_parts)
        sys.exit(1 if _REFUSED else 0)

    is_batch = batch or (script_path is not None)
    if is_batch:
        extra = [a for a in args[1:] if a != '--json']
        if extra:
            _fail_early(f"--batch/--script does not take an inline command ({' '.join(extra)}).")
        if script_path is not None:
            if not os.path.exists(script_path):
                _fail_early(f"Script file not found: '{script_path}'")
            with open(script_path, encoding='utf-8') as sf:
                raw_lines = sf.readlines()
        else:
            raw_lines = sys.stdin.readlines()
    elif rehearse and len(args) == 1:
        _fail_early("--rehearse requires a command, --batch, or --script <file>.")

    # v203: --rehearse snapshots the live book (including live WAL frames) into a
    # throwaway temp directory, runs the command(s) there, and reports the exact
    # before/after TB diff without touching the live file.
    if rehearse:
        if as_json:
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                ok_ws = _check_workspace(db_path)
            if not ok_ws:
                _fail_early(' '.join(buf.getvalue().split()))
        else:
            if not _check_workspace(db_path):
                sys.exit(1)
        if not os.path.exists(db_path):
            _fail_early(f"File not found: {db_path}")
        with tempfile.TemporaryDirectory(prefix='gridtrx_rehearse_') as tmpdir:
            tmp_db = os.path.join(tmpdir, os.path.basename(db_path))
            try:
                models.snapshot_to(db_path, tmp_db)
            except ValueError as e:
                _fail_early(str(e))
            try:
                if as_json:
                    buf = io.StringIO()
                    with contextlib.redirect_stdout(buf):
                        opened = cli.set_books(tmp_db, force=False, read_only=False, _trusted_temp=True)
                    sys.stderr.write(buf.getvalue())
                    if not opened:
                        _fail_early(' '.join(buf.getvalue().split()))
                else:
                    opened = cli.set_books(tmp_db, force=False, read_only=False, _trusted_temp=True)
                    if not opened:
                        sys.exit(1)
                    print("  [REHEARSE] Working on isolated copy — live books will NOT be touched.")

                before = _rehearse_state()
                if is_batch:
                    batch_res = _run_batch(cli, raw_lines, as_json=as_json)
                    ok = batch_res['ok']
                else:
                    cmd_str = _oneshot_command([a for a in args[1:] if a != '--json'])
                    ok, step_res = _run_one_captured(cli, cmd_str, as_json=as_json)
                after = _rehearse_state()
                issues = models.validate_report_chain()
                diff = _rehearse_diff(before, after, issues)
            finally:
                models.set_db_path(None)

        if as_json:
            if is_batch:
                out = dict(batch_res)
                out['rehearsed'] = True
                out['live_path'] = os.path.abspath(db_path)
                out['diff'] = diff
            else:
                out = {
                    'ok': ok,
                    'rehearsed': True,
                    'live_path': os.path.abspath(db_path),
                    'result': step_res,
                    'diff': diff,
                }
            print(json.dumps(out, indent=1, default=str))
        else:
            _print_rehearse_diff(diff)
        sys.exit(0 if ok else 1)

    # With --json the books-opened banner goes to stderr: stdout is the JSON,
    # and books that will not open say so as JSON too.
    if as_json:
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            opened = cli.set_books(db_path, force=force, read_only=read_only)
        sys.stderr.write(buf.getvalue())
        if not opened:
            print(json.dumps({'ok': False, 'refused': ' '.join(buf.getvalue().split())}, indent=1))
    else:
        opened = cli.set_books(db_path, force=force, read_only=read_only)
    if not opened:
        sys.exit(1)

    if is_batch:
        try:
            batch_res = _run_batch(cli, raw_lines, as_json=as_json)
        finally:
            models.set_db_path(None)
        if as_json:
            print(json.dumps(batch_res, indent=1, default=str))
        sys.exit(0 if batch_res['ok'] else 1)

    if len(args) > 1:
        # One-shot mode: run command and exit — non-zero if it refused.
        try:
            cli.onecmd(_oneshot_command(args[1:]))
        except Exception as e:
            if 'readonly' in str(e).lower():
                print(f"  !! Read-only mode (--ro): cannot write to these books ({e}).")
                sys.exit(1)
            raise
        sys.exit(1 if _REFUSED else 0)
    else:
        # Interactive mode with file pre-opened
        print("  Type 'help' for commands.\n")
        cli.cmdloop()


if __name__ == '__main__':
    main()
