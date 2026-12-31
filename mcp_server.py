"""
GridTRX MCP Server — structured AI agent interface to the accounting engine.

Wraps models.py functions as MCP tools. Every tool takes db_path as its first
parameter. The GRIDTRX_WORKSPACE environment variable must be set to the
directory containing client books.db files — the server will refuse to start
without it, and rejects any db_path outside that directory.

Usage:
    pip install mcp
    GRIDTRX_WORKSPACE=~/clients python mcp_server.py
"""
from typing import Optional
import sys, os, csv
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from datetime import datetime, timedelta
from mcp.server.fastmcp import FastMCP
import models

# v189 — this door is an AGENT, always. It may name itself (GRID_AGENT in the
# server's environment, e.g. "Claude"); it can never be a person.
models.act_as(os.environ.get('GRID_AGENT', ''), models.ROLE_AI, 'mcp')

mcp = FastMCP("GridTRX", instructions="""Double-entry accounting engine.

Key account naming conventions:
  BANK.CHQ, BANK.SAV  — bank accounts (debit-normal)
  AR                   — accounts receivable
  AP                   — accounts payable
  SH.LOAN              — shareholder loan (credit-normal = owed TO shareholder)
  CAPITAL              — share capital
  RE                   — retained earnings on the BS (perpetual TOTAL — never post here)
  RE.OB                — opening retained earnings (brought forward, credit-normal)
  REV.SVC, REV.DIV     — revenue accounts (credit-normal)
  EX.SC                — bank charges / service charges (ALWAYS use this for bank fees)
  EX.FEES              — professional fees (accounting, legal)
  EX.OFFICE            — office & general
  EX.SAL               — salaries & wages
  EX.RENT              — rent
  EX.SUSP              — suspense (unclassified — reclassify with reclassify_suspense)
  CLR.TSF              — clearing account for inter-account transfers

Bank charges and service charges: ALWAYS map to EX.SC. This includes monthly fees,
NSF charges, overdraft fees, interest charges, wire fees, and any other bank-imposed costs.

New client setup — THREE QUESTIONS FIRST, then five steps:
  Q1 What KIND of business? 'services' (no cost of sales) / 'retail' (purchases,
     freight, inventory) / 'construction' (materials, subcontract, labour,
     equipment, WIP, holdbacks). It changes the shape of the statements. ASK.
  Q2 What YEAR-END are you working on? The job being completed for the client.
  Q3 Are there opening balances? If the client has a prior year, yes.

  1. create_books(db_path, company_name, business_type, fiscal_year_end)
     — the ONLY way to make a set of books. Every other tool opens EXISTING
       books and refuses a path that does not exist.
  2. Customize: add_account for client-specific accounts (report_name required)
  3. Opening balances: post the PRIOR YEAR CLOSING figures with
     post_opening_balances DATED AT THE PRIOR YEAR-END. For a 2026-05-31 year
     end that is 2025-05-31 — NOT 2025-06-01. A day later puts them in the
     current year and the CY/PY comparative column is wrong. Everything enters
     through the TRX ledger and retained earnings is the computed residual.
  4. Import bank data via import_csv or import_ofx. An import that posts
     NOTHING raises — read the reason, it is usually the posting ceiling.
  5. Reclassify suspense items via reclassify_suspense (auto-learns rules).
     get_ledger('EX.SUSP') gives you the txn_id it wants.
  Run check_books() when you pick up a file and again before reporting done.

Opening balances (existing business onboarding):
  The goal is to post the PRIOR YEAR trial balance so that:
  (a) the balance sheet has correct opening balances, and
  (b) the income statement has PY comparative columns.

  Source data (in priority order):
    1. Formal prior-year trial balance (best — complete, balanced)
    2. PY balance sheet + income statement (from financial statements)
    3. Tax return schedules (CRA S100/S125, US Form 1120, etc.)
    4. Accountant's working papers

  IMPORTANT: Post BOTH balance sheet AND income statement accounts. If you only
  post the BS, your PY comparative on the IS will be blank. Always post the full TB.

  Do NOT use import_tb for this, and do NOT hand-post it with post_transaction.
  There is ONE tool: post_opening_balances(db_path, conversion_date, balances,
  expected_retained_earnings). It creates TRX.OPEN, posts every account against it,
  computes retained earnings and posts it to RE.OB, and leaves TRX.OPEN at zero —
  atomically, so a bad row posts nothing.

    post_opening_balances(db_path, "2024-09-30", [
        {"account": "BANK.CHQ", "description": "Chequing",    "amount": "33268.00"},
        {"account": "AP",       "description": "Payables",    "amount": "(1000.00)"},
        {"account": "REV",      "description": "Sales",       "amount": "(84000.00)"},
    ], expected_retained_earnings="35065.00")

  amount is a DOLLAR string signed the way Grid displays: plain = DEBIT,
  "(1000.00)" or "-1000.00" = CREDIT. One row per line of the PY trial balance.

  NEVER pass retained earnings in the list — it is COMPUTED as the residual and
  posted for you. RE, RE.OB, RE.OPEN, RE.CLOSE and EX.SUSP are all refused, as is
  any account missing from the chart (add it first). Never park a conversion in
  EX.SUSP and clear it down — suspense is for transactions you cannot identify.

  Pass expected_retained_earnings whenever you can read RE off the prior-year
  statements: the post then REFUSES unless the residual ties, which is the check
  that catches a transposed or missing number.

  Which RE figure comes out depends on what you post:
    balance sheet only        -> retained earnings BROUGHT FORWARD (closing RE).
    full TB incl. IS accounts -> retained earnings at the START of that year
                                 (T2 line 3660, NOT 3600). Post the full TB when
                                 you want the IS to have a prior-year comparative;
                                 PY net income then reaches closing RE by itself.
    Post DIVPAID (line 3701) too if dividends were paid in that year.

  Check with opening_balances_status(db_path). Wrong? delete_opening_balances(db_path)
  and post it again — Grid does not adjust a bad conversion, it redoes it.
  TRX.OPEN lives on the TRX report; open it to see every opening balance loaded.

import_csv date handling: the importer auto-detects date format but may misread DD-MM-YYYY
as MM-DD-YYYY when the day is <= 12. Verify dates after import if the bank uses DD-MM format.

Reports: BS and IS are created by create_starter_books. Always use list_reports to get
report names (they are short codes like 'BS', 'IS', not full names like 'Balance Sheet').
""")

_initialized_db = None
_workspace = None

def _get_workspace():
    """Return the resolved workspace path. Raises if GRIDTRX_WORKSPACE is not set."""
    global _workspace
    if _workspace is None:
        ws = os.environ.get("GRIDTRX_WORKSPACE", "")
        if not ws:
            raise RuntimeError(
                "GRIDTRX_WORKSPACE environment variable is not set. "
                "Set it to the directory containing client books.db files. "
                "Example: GRIDTRX_WORKSPACE=~/clients python mcp_server.py"
            )
        _workspace = os.path.realpath(os.path.expanduser(ws))
    return _workspace

def _check_path(file_path: str, label: str = "path"):
    """Enforce workspace boundary on any file path (imports, exports, etc.)."""
    resolved = os.path.realpath(os.path.expanduser(file_path))
    ws = _get_workspace()
    if not resolved.startswith(ws + os.sep) and resolved != ws:
        raise ValueError(
            f"Access denied: {label} '{file_path}' is outside the workspace ({ws})."
        )
    return resolved

def _init(db_path: str, create: bool = False):
    """Open a set of books. Enforces the workspace boundary.

    create=False (everything except create_books) REFUSES a path that does not
    exist. Opening and creating are different acts: asking a question about a
    file must never bring one into being. That used to happen — get_info on a
    mistyped path silently produced a half-built set of books with no chart of
    accounts, and every call after it failed for reasons that had nothing to do
    with the typo."""
    global _initialized_db
    resolved = os.path.realpath(os.path.expanduser(db_path))
    ws = _get_workspace()
    if not resolved.startswith(ws + os.sep) and resolved != ws:
        raise ValueError(
            f"Access denied: '{db_path}' is outside the workspace ({ws}). "
            f"Set GRIDTRX_WORKSPACE to change the allowed directory."
        )
    if not create and not os.path.exists(resolved):
        raise ValueError(
            f"No books at '{db_path}'. This tool opens EXISTING books and will "
            f"not create them. If this client is new, call "
            f"create_books(db_path, company_name, business_type, fiscal_year_end) "
            f"— it builds the chart of accounts and the statements. If the client "
            f"already exists, check the path."
        )
    if _initialized_db != resolved:
        try:
            models.init_db(resolved)
            _repair = models.re_repair_note()
            if _repair:
                # Not an exception — the books ARE open and correct now. But an
                # agent that never mentions this to the operator has hidden a
                # change to retained earnings, so it is put where every tool
                # call will trip over it.
                sys.stderr.write('GridTRX: ' + ' '.join(_repair) + '\n')
        except models.BooksLocked as e:
            # v130 — an agent is refused for the same reason a person is, and
            # gets the same door: the tool that clears it, named right here.
            raise ValueError(
                f"{e} "
                f"Do not guess: ask the operator whether anyone is in these books. "
                f"If they confirm nobody is, call clear_lock(db_path, "
                f"confirm='nobody is in these books') and open again."
            )
        _initialized_db = resolved


def _row_to_dict(row):
    """Convert a sqlite3.Row to a plain dict."""
    if row is None:
        return None
    return dict(row)


def _rows_to_dicts(rows):
    """Convert a list of sqlite3.Row to a list of plain dicts."""
    return [dict(r) for r in rows]


# ═══════════════════════════════════════════════════════════════════
# READ-ONLY TOOLS
# ═══════════════════════════════════════════════════════════════════

@mcp.tool()
def list_procedures(db_path: str) -> list[dict]:
    """The whole jobs this program knows how to do end to end.

    A procedure is an assembly the firm does often enough to have written down —
    the same reports, the same order, every time. Prefer one over composing the
    steps yourself: it is what the operator expects to receive, and it cannot
    drift from run to run. Judgement is NOT in here; deciding what a suspense
    row is remains a person's work."""
    _init(db_path)
    import app as _app
    return [{"name": p["key"], "title": p["title"], "note": p["note"],
             "asks_for": p["prompt"],
             "report_choice": bool(p.get("report_choice"))} for p in _app.PROCEDURES]


@mcp.tool()
def run_procedure(db_path: str, name: str, as_of: str, output_path: str,
                  report_name: str = "IS") -> dict:
    """Run one procedure and write its PDF to output_path.

    as_of        REQUIRED. The year-end (or last month) to report — never
                 assumed. Ask the operator which year they want if it is not
                 already clear; do not silently print the current one.
    report_name  only for procedures whose `report_choice` is true.
    """
    _init(db_path)
    import app as _app
    proc = _app._procedure(name)
    if not proc:
        raise ValueError(f"No procedure '{name}'. Use list_procedures to see them.")
    as_of = _normalize_date(as_of)
    if not as_of:
        raise ValueError("as_of must be a date, e.g. 2026-12-31.")
    resolved = _check_path(output_path, "output_path")
    if proc.get("report_choice"):
        pdf, filename, note = proc["run"](as_of, report_name)
    else:
        pdf, filename, note = proc["run"](as_of)
    with open(resolved, "wb") as fh:
        fh.write(pdf)
    return {"procedure": proc["title"], "as_of": as_of, "path": resolved,
            "bytes": len(pdf), "suggested_name": filename, "contains": note}


@mcp.tool()
def create_books(db_path: str, company_name: str, business_type: str,
                 fiscal_year_end: str) -> dict:
    """Create a NEW set of books: chart of accounts, balance sheet, income
    statement, adjusting entries. This is the FIRST call for a new client —
    nothing else will create a file.

    Three questions, and they are the three an accountant asks:

    business_type    what the business DOES, which decides the top of the
                     income statement:
                       'services'      no cost of sales at all
                       'retail'        purchases / freight-in / inventory
                                       adjustment, and Inventory on the BS
                       'construction'  materials / subcontract / labour /
                                       equipment, with Work in Progress and
                                       holdbacks on the BS
                     Ask the operator if you do not know. Do NOT guess: it
                     changes the shape of the statements.

    fiscal_year_end  the year-end being WORKED ON, YYYY-MM-DD — the job you are
                     completing for this client. Posting stops there.

    Then opening balances. If the client has a prior year, post the PRIOR YEAR
    CLOSING figures dated at the PRIOR YEAR-END — for a 2026-05-31 year-end
    that is 2026-05-31 minus one year = 2025-05-31, NOT 2025-06-01. Dating them
    a day later puts them in the current year and the CY/PY comparative breaks.
    Use post_opening_balances: it enters everything through the TRX ledger and
    populates retained earnings as the computed residual. Never hand-post a
    conversion.
    """
    resolved = _check_path(db_path, "books")
    if os.path.exists(resolved):
        raise ValueError(
            f"'{db_path}' already exists — refusing to build over a set of books. "
            f"Open it instead, or choose a different folder.")
    fye = _normalize_date(fiscal_year_end)
    if not fye:
        raise ValueError("fiscal_year_end must be the year-end being worked on, "
                         "as YYYY-MM-DD (e.g. 2026-05-31).")
    bt = (business_type or "").strip().lower()
    if bt not in models.BUSINESS_TYPES:
        raise ValueError(
            "business_type must be one of: " +
            "; ".join(f"'{k}' — {v}" for k, v in models.BUSINESS_TYPE_NOTE.items()) +
            ". Ask the operator which one this client is.")
    os.makedirs(os.path.dirname(resolved), exist_ok=True)
    models.create_starter_books(resolved, company_name, fye[5:], business_type=bt)
    models.set_fiscal_settings(working_ye=fye)
    global _initialized_db
    _initialized_db = resolved
    anchor = models.fiscal_anchor()
    return {
        "created": resolved,
        "company_name": company_name,
        "business_type": bt,
        "business_type_note": models.BUSINESS_TYPE_NOTE[bt],
        "working_year_end": anchor["cy_end"],
        "comparative_year_end": anchor["py_end"],
        "accounts": len(models.get_accounts()),
        "reports": [r["name"] for r in models.get_reports()],
        "next_step": (
            f"If this client has a prior year, post its CLOSING trial balance with "
            f"post_opening_balances dated {anchor['py_end']} (the PRIOR year-end — "
            f"not the day after, or the comparative column will be wrong). "
            f"If it is a brand-new business with nothing brought forward, skip it "
            f"and import the bank data."),
    }


@mcp.tool()
def export_writeup(db_path: str, out_path: str = "", as_at: str = "") -> dict:
    """Export a write-up / working-paper handoff JSON snapshot.

    Writes ONE JSON file: current + prior fiscal year fully itemized (so a
    working-paper tool or agent can compare this year's postings against last
    year's), FIVE fiscal years of per-account comparatives (balance at each
    year-end + activity within each year), the chart with its leadsheet letters
    and GIFI codes, the statement layouts, and the check_books verdict.
    Requires the fiscal year to be set.

    out_path: where to write (must be inside GRIDTRX_WORKSPACE); default
    <Company>_<FY>_writeup.json beside the books. Returns the meta block +
    where it was written.

    as_at: 'YYYY-MM-DD', one of the book's own year ends on or before its
    working year end. Reads that EARLIER year of the same perpetual book:
    window, comparatives and printed figures all anchor on it. Read-only;
    meta.fiscal_year is the year exported, meta.working_fiscal_year the
    book's own, meta.lock_date the book's real lock. Refused otherwise.
    """
    import json as _json
    _init(db_path)
    if out_path:
        out_path = _check_path(out_path, "out_path")
    payload = models.export_writeup(as_at=as_at or None)
    if not out_path:
        safe = payload['meta']['company_name'].replace(' ', '_')[:40]
        out_path = _check_path(
            os.path.join(
                os.path.dirname(models.get_db_path()),
                f"{safe}_{payload['meta']['fiscal_year']}_writeup.json"),
            "out_path")
    with open(out_path, 'w') as f:
        _json.dump(payload, f, indent=1)
    return {"written": out_path, "meta": payload['meta'],
            "accounts": len(payload['accounts']),
            "comparative_years": [c['fiscal_year']
                                  for c in payload['comparatives']]}


@mcp.tool()
def check_books(db_path: str) -> dict:
    """Is this set of books sound, and what is outstanding in it? Read-only.

    Run this FIRST when you pick up a file, and again before you report work as
    finished. One call replaces guessing: file integrity, the trial balance,
    whether every transaction balances, whether the report chain holds and the
    balance sheet balances, what is parked in Suspense, rows dated past the
    year-end, opening balances, reconciliation continuity, accounts that appear
    on no statement, and today's snapshot.

    Each check is 'ok', 'attention' (real work outstanding — not a fault) or
    'error' (the books are WRONG; fix before doing anything else). Report
    errors to the operator rather than working around them.
    """
    _init(db_path)
    return models.check_books()


@mcp.tool()
def lock_status(db_path: str) -> dict:
    """Who currently holds these books, if anyone. Read-only — never opens them.
    Use this when an open was refused, to report the holder to the operator."""
    resolved = _check_path(db_path, "books")
    info = models.books_lock_info(resolved)
    if not info:
        return {"locked": False}
    return {"locked": True, "pid": info.get("pid", "?"), "host": info.get("host", "?"),
            "prog": info.get("prog", "?"), "since": info.get("started", "?"),
            "lock_file": models._lock_path_for(resolved)}


@mcp.tool()
def clear_lock(db_path: str, confirm: str) -> dict:
    """Clear a leftover lock on a set of books so they can be opened.

    THE OPERATOR'S CALL, NEVER YOURS. A lock means someone may be in the file;
    clearing it while they are gives two sessions the same books. Only call this
    after a human has told you nobody is in them, and pass their confirmation as
    `confirm` (must say 'nobody'). Check lock_status first and report the holder.
    """
    if 'nobody' not in (confirm or '').lower():
        raise ValueError(
            "clear_lock needs the operator's confirmation that nobody is in these "
            "books — pass confirm='nobody is in these books'. Ask them first; report "
            "what lock_status says about who holds the file."
        )
    resolved = _check_path(db_path, "books")
    info = models.books_lock_info(resolved)
    if not info:
        return {"cleared": False, "note": "These books were not locked."}
    models.clear_books_lock(resolved)
    return {"cleared": True, "was_held_by": {
        "pid": info.get("pid", "?"), "host": info.get("host", "?"),
        "prog": info.get("prog", "?"), "since": info.get("started", "?")}}


@mcp.tool()
def restore_backup(db_path: str, snapshot: str = "", confirm: str = "") -> dict:
    """List these books' snapshots (no snapshot given), or put one back.

    THE OPERATOR'S CALL, NEVER YOURS. Restoring throws the books back to the
    snapshot's moment: everything after it leaves the books (it is kept, moved
    to backups/before-restore-<time>/ with its -wal/-shm, never deleted). Only
    restore after a human has said to, and pass their words as `confirm` (must
    say 'restore'). Works on books too damaged to open. Never copy a snapshot
    over books.db yourself: a leftover books.db-wal is replayed onto the copy."""
    resolved = _check_path(db_path, "books")
    if not snapshot.strip():
        return {"snapshots": [os.path.basename(p) for p in models.list_backups(resolved)]}
    if 'restore' not in (confirm or '').lower():
        raise ValueError(
            "restore_backup needs the operator's go-ahead — pass "
            "confirm='restore it'. Ask them first, and say which snapshot and "
            "what it would undo.")
    r = models.restore_backup(resolved, snapshot.strip())
    global _initialized_db
    _initialized_db = None          # the next call opens the restored books
    return {"restored_from": r["from"], "replaced_books_kept_in": r["set_aside"],
            "moved": r["moved"]}


@mcp.tool()
def list_accounts(db_path: str, query: str = "") -> list[dict]:
    """List all accounts in the chart of accounts. Optionally filter by name/description with query."""
    _init(db_path)
    if query:
        rows = models.search_accounts(query)
    else:
        rows = models.get_accounts()
    return [
        {
            "id": r["id"],
            "name": r["name"],
            "description": r["description"],
            "normal_balance": r["normal_balance"],
            "type": r["account_type"],
        }
        for r in rows
    ]


@mcp.tool()
def set_gifi(db_path: str, account_name: str, gifi_code: str,
             gifi_code_else: Optional[str] = None) -> dict:
    """Set the CRA GIFI code on a POSTING account (a total takes none: its
    figure is the sum of the codes under it). The code must be on the CRA's
    list (RC4088, all 766 items; list_gifi_codes searches it) and not a CRA
    total such as 2599 or 9368. PRECEDENCE: if the prior-year T2 is available,
    use the code it used for the account (load_gifi_map). Otherwise the exact
    item, else the most appropriate, else the block's generic item; if unsure
    leave it uncoded and ask: an uncoded account is a question, a wrong code
    files. Empty clears (both codes).

    gifi_code_else: the other half of an asset/liability pair, for a balance
    that can sit on either side: due to (from) a related company 1403/2860,
    shareholder loan 2781/1301, bank in overdraft 1000/2600. The export files
    a debit balance on the asset code, a credit on the liability code.
    Omit it to leave it unchanged; "" removes it."""
    _init(db_path)
    code = models.set_gifi(account_name, gifi_code,
                           gifi_code_else=None if not gifi_code else gifi_code_else)
    acct = models.get_account_by_name(account_name)
    alt = (acct['gifi_code_else'] or '') if acct else ''
    desc = models.GIFI_CODES.get(code, '') if code else ''
    return {"account": account_name, "gifi_code": code, "gifi_description": desc,
            "gifi_code_else": alt}


@mcp.tool()
def load_gifi_map(db_path: str, rows: list[list[str]]) -> dict:
    """Apply a GIFI mapping in one step, all or nothing — normally the
    prior-year T2's codes, which take precedence over a fresh choice.
    rows: [account, code] or [account, code, else_code]; account is the name,
    or the account_number when no name matches. One bad row refuses the whole
    map and names every problem. A row with no else code keeps the account's
    existing pair."""
    _init(db_path)
    return models.load_gifi_map(rows)


@mcp.tool()
def interco_link(db_path: str, account_name: str, book: str, their_account: str) -> dict:
    """Link a due to (from) a related company to the matching account in that
    company's books. book = its client ID (e.g. ACME001, found in the
    library by a folder named "... (ID)"), its folder, or its books.db. The
    other books are only ever read (and must reside inside GRIDTRX_WORKSPACE).
    Convention: one account per related company, described
    "Due to (from) <company>"."""
    _init(db_path)
    target_path = models.find_book(book)
    _check_path(target_path, "interco book")
    return models.link_interco(account_name, book, their_account)


@mcp.tool()
def interco_reconcile(db_path: str, account_name: str = "", as_of: str = "") -> list[dict]:
    """Check linked intercompany accounts against the related company's books:
    the two balances must be equal and opposite. Entries matched to the
    opposite entry within 7 days; unmatched_ours / unmatched_theirs are the
    reconciling items (in transit, or missing on one side). Amounts in cents,
    debit positive."""
    _init(db_path)
    with models.get_db() as db:
        sql = "SELECT interco_book FROM accounts WHERE COALESCE(interco_book,'') != ''"
        args = []
        if account_name:
            sql += " AND name = ? COLLATE NOCASE"
            args.append(account_name)
        for row in db.execute(sql, args).fetchall():
            try:
                p = models.find_book(row["interco_book"])
            except ValueError:
                continue
            _check_path(p, "interco book")
    return models.interco_reconcile(account_name or None, as_of or None)


@mcp.tool()
def list_gifi_codes(db_path: str, query: str = "") -> list[dict]:
    """Search the CRA's GIFI list (RC4088 Rev. 23, all 766 items) by code or
    words. Each hit says whether it is a CRA total (never for an account) and
    the generic item of its block — the safe choice when nothing more
    specific is an honest match."""
    import gifi as _g
    _init(db_path)
    results = []
    for code, desc in sorted(models.GIFI_CODES.items()):
        if query:
            q = query.lower()
            if q not in code and q not in desc.lower():
                continue
        results.append({"code": code, "description": desc,
                        "cra_total": code in _g.TOTALS,
                        "generic": _g.generic_of(code) or ""})
    return results


@mcp.tool()
def get_gifi_map(db_path: str) -> list[dict]:
    """Show all accounts with GIFI codes assigned."""
    _init(db_path)
    rows = models.get_gifi_map()
    return [{"account": r["name"], "description": r["description"],
             "gifi_code": r["gifi_code"],
             "gifi_description": models.GIFI_CODES.get(r["gifi_code"], '')}
            for r in rows]


@mcp.tool()
def gifi_export(db_path: str, date_from: str = "", date_to: str = "",
                output_path: str = "") -> dict:
    """Export GL balances rolled up by GIFI code for T2 S100/S125.

    Balance sheet items are balances AT date_to; income items are the period
    date_from..date_to (defaults: the fiscal year ending date_to, and the
    working year-end). Retained earnings (3600, and 3660/3680/3849) is
    computed. REFUSED, naming each account, while any account with a balance
    has no usable code — fix with set_gifi and run again.

    Returns schedule_100 (balance sheet), schedule_125 (income statement),
    gifi_json (whole-dollar {gifi_code: dollars} map), and rounding. Whole dollars
    (each entry's 'filed') are anchored on retained earnings: 3849 = 3600 =
    the book's RE rounded once, 3680 = 3849 - 3660 - schedule items; every
    other item rounds once, half up. The plugs that make both schedules foot
    are in 'rounding' ({gifi, dollars, why}): S125 to service charges (8710,
    else 8715, else 9805), S100 to the biggest cash line. Money in a suspense
    account refuses the export, coded or not.

    If output_path is provided, writes the gifi_json map as a JSON file
    ready for downstream T2/GIFI filing tools.
    """
    _init(db_path)
    result = models.gifi_export(date_from or None, date_to or None)

    if output_path:
        import json
        output_path = _check_path(output_path, "output_path")
        company = models.get_meta('company_name', '')
        t2_data = dict(result['gifi_json'])
        t2_data['_comment'] = f'{company} - {result["period"]}'
        with open(output_path, 'w') as f:
            json.dump(t2_data, f, indent=2)
        result['file_written'] = output_path

    return result


@mcp.tool()
def get_balance(
    db_path: str,
    account_name: str,
    date_from: str = "",
    date_to: str = "",
) -> dict:
    """Get the balance of a single account, optionally within a date range (YYYY-MM-DD)."""
    _init(db_path)
    acct = models.get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")
    raw = models.get_account_balance(
        acct["id"],
        date_from=date_from or None,
        date_to=date_to or None,
    )
    sign = 1 if acct["normal_balance"] == "D" else -1
    balance = raw * sign
    return {
        "account": acct["name"],
        "balance_cents": balance,
        "formatted": models.fmt_amount(balance),
    }


@mcp.tool()
def get_ledger(
    db_path: str,
    account_name: str,
    date_from: str = "",
    date_to: str = "",
) -> list[dict]:
    """Get the full ledger for an account with running balance. Optionally filter by date range."""
    _init(db_path)
    acct = models.get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")
    entries = models.get_ledger(
        acct["id"],
        date_from=date_from or None,
        date_to=date_to or None,
    )
    pins = {p["line_id"]: p for p in models.get_pins(acct["id"])}
    return [
        {
            "txn_id": e["txn_id"],
            "line_id": e["line_id"],
            "date": e["date"],
            "reference": e["reference"],
            "description": e["description"],
            "amount_cents": e["amount"],
            "amount_formatted": models.fmt_amount(e["amount"]),
            "running_balance_cents": e["running_balance"],
            "running_balance_formatted": models.fmt_amount(e["running_balance"]),
            "cross_accounts": e["cross_accounts"],
            "reconciled": bool(e["reconciled"]),
            "reconciled_tag": "" if e["reconciled"] in (0, 1, None, "") else str(e["reconciled"]),
            "pin": _pin_out(pins[e["line_id"]]) if e["line_id"] in pins else None,
        }
        for e in entries
    ]


@mcp.tool()
def trial_balance(db_path: str, as_of_date: str = "", detailed: bool = False) -> dict:
    """Get the trial balance split into Dr/Cr columns.

    detailed=False (default, v204): Statement-ordered Control TB (BS -> RE.OB -> IS),
    collapsing off-statement subledgers (AR, AP.SUB, WIP, etc.) into their BS/IS
    control account with matching Subledger Summary Schedules in `subledgers`.
    detailed=True: Flat alphabetical list of every non-zero posting account."""
    _init(db_path)
    if detailed:
        accounts, total_dr, total_cr = models.get_trial_balance(
            as_of_date=as_of_date or None,
        )
        return {
            "mode": "detail",
            "accounts": [
                {
                    "name": a["name"],
                    "description": a["description"],
                    "normal_balance": a["normal_balance"],
                    "debit_cents": a["debit"],
                    "debit_formatted": models.fmt_amount(a["debit"]) if a["debit"] else "",
                    "credit_cents": a["credit"],
                    "credit_formatted": models.fmt_amount(a["credit"]) if a["credit"] else "",
                }
                for a in accounts
            ],
            "total_debit_cents": total_dr,
            "total_debit_formatted": models.fmt_amount(total_dr),
            "total_credit_cents": total_cr,
            "total_credit_formatted": models.fmt_amount(total_cr),
            "subledgers": [],
        }
    tb = models.get_control_trial_balance(as_of_date=as_of_date or None)
    return {
        "mode": "control",
        "accounts": [
            {
                "name": a["name"],
                "description": a["description"],
                "normal_balance": a["normal_balance"],
                "report": a["report_name"],
                "is_control": a["is_control"],
                "schedule_label": a["schedule_label"],
                "leaf_count": a["leaf_count"],
                "debit_cents": a["debit"],
                "debit_formatted": models.fmt_amount(a["debit"]) if a["debit"] else "",
                "credit_cents": a["credit"],
                "credit_formatted": models.fmt_amount(a["credit"]) if a["credit"] else "",
            }
            for a in tb["rows"]
        ],
        "total_debit_cents": tb["total_dr"],
        "total_debit_formatted": models.fmt_amount(tb["total_dr"]),
        "total_credit_cents": tb["total_cr"],
        "total_credit_formatted": models.fmt_amount(tb["total_cr"]),
        "subledgers": [
            {
                "control_account": s["control_name"],
                "control_description": s["control_desc"],
                "statement": s["statement"],
                "schedule": s["schedule_label"],
                "description": s["schedule_desc"],
                "net_cents": s["net_raw_cents"],
                "net_formatted": models.fmt_amount(s["net_raw_cents"]),
                "ties": s["ties"],
                "accounts": [
                    {
                        "name": la["name"],
                        "description": la["description"],
                        "debit_cents": la["debit"],
                        "credit_cents": la["credit"],
                    }
                    for la in s["rows"]
                ],
            }
            for s in tb["subledgers"]
        ],
    }


@mcp.tool()
def generate_report(
    db_path: str,
    report_name: str,
    date_from: str = "",
    date_to: str = "",
    side: str = "",
) -> list[dict]:
    """Generate a financial report (BS, IS, AJE, etc.) with computed balances. Returns line items.

    side  ''  the net balance — an ordinary statement column.
          'D' DEBITS ONLY, 'C' CREDITS ONLY — the FLOWS through each account
              rather than the net. This is how you answer questions a netted
              report cannot: the debit side of a detailed AR is SALES BY
              CUSTOMER, the credit side of a detailed AP is PURCHASES BY
              SUPPLIER, the debit side of inventory is purchases and the credit
              side is cost of sales. Do not sum ledgers by hand to get these.
              Partial-payment boomerangs are excluded so flows are not inflated.
    """
    _init(db_path)
    report = models.find_report_by_name(report_name)
    if not report:
        raise ValueError(f"Report not found: {report_name}")
    side = (side or "").upper() or None
    if side not in (None, "D", "C"):
        raise ValueError(f"side must be '', 'D' or 'C' — got {side!r}")
    items = models.compute_report_column(
        report["id"],
        date_from=date_from or None,
        date_to=date_to or None,
        side=side,
    )
    result = []
    for item_dict, amount in items:
        entry = {
            "description": item_dict.get("description") or item_dict.get("acct_desc") or "",
            "item_type": item_dict.get("item_type", ""),
            "indent": item_dict.get("indent", 0),
            "amount_cents": amount,
            "amount_formatted": models.fmt_amount(amount),
        }
        if item_dict.get("acct_name"):
            entry["account_name"] = item_dict["acct_name"]
        if item_dict.get("sep_style"):
            entry["separator_style"] = item_dict["sep_style"]
        result.append(entry)
    return result


@mcp.tool()
def get_transaction(db_path: str, txn_id: int) -> dict:
    """Get a single transaction by ID, including all its journal lines."""
    _init(db_path)
    txn, lines = models.get_transaction(txn_id)
    if not txn:
        raise ValueError(f"Transaction not found: {txn_id}")
    return {
        "id": txn["id"],
        "date": txn["date"],
        "description": txn["description"],
        "reference": txn["reference"],
        "lines": [
            {
                "account_name": l["account_name"],
                "amount_cents": l["amount"],
                "amount_formatted": models.fmt_amount(l["amount"]),
                "description": l["description"],
                "reconciled": bool(l["reconciled"]),
            }
            for l in lines
        ],
        "authors": models.txn_authors(txn_id),
    }


@mcp.tool()
def search_transactions(
    db_path: str, query: str, limit: int = 100
) -> list[dict]:
    """Search transactions by description, reference, or account name, newest
    first. limit 0 = every match. Capped at `limit` (default 100): when the
    list comes back exactly `limit` long, call again with limit 0 to be sure."""
    _init(db_path)
    rows = models.search_transactions(query, limit=limit)
    return [
        {
            "txn_id": r["txn_id"],
            "date": r["date"],
            "reference": r["reference"],
            "description": r["description"],
            "accounts": r["accounts"],
            "total_amount_cents": r["total_amount"] or 0,
            "total_amount_formatted": models.fmt_amount(r["total_amount"] or 0),
        }
        for r in rows
    ]


@mcp.tool()
def list_reports(db_path: str) -> list[dict]:
    """List all available reports (BS, IS, AJE, etc.)."""
    _init(db_path)
    rows = models.get_reports()
    return [
        {
            "id": r["id"],
            "name": r["name"],
            "description": r["description"],
        }
        for r in rows
    ]


@mcp.tool()
def update_report(db_path: str, report_name: str, description: str) -> dict:
    """Update a report's description."""
    _init(db_path)
    rpt = models.find_report_by_name(report_name)
    if not rpt:
        raise ValueError(f"Report not found: {report_name}")
    return models.update_report(rpt['id'], description=description)


@mcp.tool()
def list_rules(db_path: str) -> list[dict]:
    """List all import rules for CSV auto-categorization."""
    _init(db_path)
    rows = models.get_import_rules()
    return [
        {
            "id": r["id"],
            "keyword": r["keyword"],
            "account": r["account_name"],
            "tax_code": r["tax_code"],
            "priority": r["priority"],
        }
        for r in rows
    ]


@mcp.tool()
def get_info(db_path: str) -> dict:
    """Get company metadata: name, the fiscal year end being worked on, the
    posting ceiling and the lock date."""
    _init(db_path)
    anchor = models.fiscal_anchor()
    return {
        "company_name": models.get_meta("company_name", ""),
        "fiscal_year_end": models.get_meta("fiscal_year_end", ""),
        "working_year_end": anchor["cy_end"] if anchor else "",
        "period_start": anchor["cy_start"] if anchor else "",
        "fy_ceiling": models.fiscal_ceiling(),
        "fy_ceiling_mode": models.get_meta("fy_ceiling_mode", "cy") or "cy",
        "lock_date": models.get_meta("lock_date", ""),
        "latest_transaction": models.latest_transaction_date(),
    }


@mcp.tool()
def set_fiscal_settings(db_path: str, working_year_end: str = "", ceiling_mode: str = "",
                        lock_date: str = "", company_name: str = "",
                        reopen_confirm: str = "") -> dict:
    """Set the book's fiscal dates. Omitted/blank arguments keep their current value.

    working_year_end  YYYY-MM-DD — the year-end being WORKED ON (what the
                      statements report). Its year and month-day drive the
                      current and comparative periods.
    ceiling_mode      'cy'   posting stops at that year-end
                      'next' posting stays open one year past it, for a file
                             that needs following-year transactions while this
                             year-end is still being worked on.
    lock_date         YYYY-MM-DD, or the string 'none' to clear it. Moving it
                      FORWARD is free. Moving it BACK or clearing it reopens a
                      closed period — THE OPERATOR'S CALL, NEVER YOURS: it is
                      refused unless reopen_confirm carries their go-ahead
                      (must say 'reopen'), and it is recorded; check_books
                      reports the reopened window from then on.
    company_name      the name printed on every statement.

    The ceiling is DERIVED from these — it is never keyed directly. It will not
    be set behind postings that already exist; the call is refused instead."""
    _init(db_path)
    lock = None if not lock_date else ("" if lock_date.strip().lower() == "none" else lock_date)
    return models.set_fiscal_settings(
        company_name=company_name or None,
        working_ye=working_year_end or None,
        ceiling_mode=ceiling_mode or None,
        lock_date=lock, reopen=_reopen_ok(reopen_confirm), via='mcp')


def _reopen_ok(confirm):
    """The operator's go-ahead to move the lock back, relayed by the agent."""
    return 'reopen' in (confirm or '').lower()


@mcp.tool()
def new_aje_year(db_path: str, account_name: str = "", description: str = "") -> dict:
    """Set up a year of adjusting entries — the journal account this year's AJEs
    post against, placed on the AJE report.

    Both arguments are optional: left blank, Grid suggests them from the fiscal
    year being worked on (26AJE / "2026 Adjusting Entries"). Pass either to
    override. Call this ONCE per year; posting an AJE needs the journal to exist."""
    _init(db_path)
    sug = models.suggest_aje_batch()
    acct = models.create_aje_batch(account_name or sug['account'],
                                   description or sug['description'])
    return {"account": acct["name"], "description": acct["description"],
            "account_id": acct["id"], "next_ref": models.next_aje_ref(acct["id"])}


@mcp.tool()
def list_aje_years(db_path: str) -> list:
    """The years of adjusting entries on file, newest reference first."""
    _init(db_path)
    out = []
    for j in models.aje_journals():
        out.append({"account": j["name"], "description": j["description"],
                    "entries": len(models.aje_groups(j["id"])),
                    "next_ref": models.next_aje_ref(j["id"]),
                    "journal_balance_cents": models.get_account_balance(j["id"])})
    return out


@mcp.tool()
def list_aje(db_path: str, journal: str) -> list:
    """Every adjustment in one year, grouped as an accountant reads them:
    one block per reference, carrying its legs. `journal` is the account name
    (e.g. '26AJE')."""
    _init(db_path)
    acct = models.get_account_by_name(journal)
    if not acct or not models.is_aje_journal(acct["id"]):
        raise ValueError(f"'{journal}' is not a year of adjusting entries. "
                         f"Use list_aje_years to see what is on file.")
    out = []
    for g in models.aje_groups(acct["id"]):
        out.append({"ref": g["ref"], "date": g["date"], "description": g["description"],
                    "balanced": g["balanced"],
                    "lines": [{"account": l["account"],
                               "amount": models.fmt_amount_plain(l["amount"]),
                               "amount_cents": l["amount"]} for l in g["lines"]]})
    return out


@mcp.tool()
def post_aje(db_path: str, journal: str, description: str, lines: list[dict],
             entry_date: str = "", ref: str = "", replace_ref: str = "") -> dict:
    """Post ONE adjusting entry — the only supported way to enter an AJE.
    Do not hand-build one with post_transaction.

    Each leg becomes its own 2-line transaction: the account being adjusted, and
    the year journal on the other side. All legs share the reference, the date and
    the description, so the journal nets to zero and the ledger and reports read
    it as ordinary postings — which is what it is.

    Args:
        journal: the year's journal account (e.g. '26AJE'). new_aje_year makes it.
        description: what the adjustment IS. It prints on EVERY leg, so it is
            capped at 50 characters — "Rcd 2026 tax provision", not a paragraph.
        lines: [{"account": "EX.TAX", "amount": "100.00"},
                {"account": "GST.PAY", "amount": "(80.00)"}, ...]
            amount is a DOLLAR string signed the way Grid displays: a plain number
            is a DEBIT, "(80.00)" or "-80.00" is a CREDIT. Must balance.
            NEVER include the journal account itself — Grid posts that side.
        entry_date: defaults to the fiscal year end being worked on.
        ref: defaults to the next in this journal's sequence (26AJE01, 26AJE02, …).
        replace_ref: an existing reference to re-post over, atomically. Use this
            to EDIT an entry — the old legs and the new ones swap in one step.
    """
    _init(db_path)
    acct = models.get_account_by_name(journal)
    if not acct or not models.is_aje_journal(acct["id"]):
        raise ValueError(f"'{journal}' is not a year of adjusting entries. "
                         f"Create it with new_aje_year, or list_aje_years to see what exists.")
    rows = []
    for i, l in enumerate(lines, start=1):
        if not isinstance(l, dict):
            raise ValueError(f"lines[{i}] must be an object with account/amount")
        amt = str(l.get("amount", "")).strip()
        try:
            cents = models.parse_amount(amt) if amt else 0
        except ValueError:
            raise ValueError(f"lines[{i}] ({l.get('account')}): '{amt}' is not an amount")
        rows.append({"account": str(l.get("account", "")).strip(), "amount": cents})

    anchor = models.fiscal_anchor()
    d = entry_date or (anchor["cy_end"] if anchor else "")
    v = models.post_aje(acct["id"], ref or models.next_aje_ref(acct["id"]), d,
                        description, rows, replace_ref=replace_ref or None)
    return {"ref": v["ref"], "date": d, "description": v["description"],
            "legs_posted": len(v["txn_ids"]), "batch": v["batch"],
            "replaced_lines": v["replaced"],
            "debits": models.fmt_amount_plain(v["debit_cents"]),
            "credits": models.fmt_amount_plain(v["credit_cents"]),
            "journal_balance_cents": models.get_account_balance(acct["id"]),
            "next_ref": models.next_aje_ref(acct["id"])}


@mcp.tool()
def delete_aje(db_path: str, journal: str, ref: str) -> dict:
    """Remove one adjustment entirely — every leg of it, or none."""
    _init(db_path)
    acct = models.get_account_by_name(journal)
    if not acct or not models.is_aje_journal(acct["id"]):
        raise ValueError(f"'{journal}' is not a year of adjusting entries.")
    n = models.delete_aje(acct["id"], ref)
    return {"ref": ref, "lines_removed": n,
            "journal_balance_cents": models.get_account_balance(acct["id"])}


@mcp.tool()
def set_ref_mark(db_path: str, report_name: str, account_name: str, mark: str) -> dict:
    """Set/clear the working-paper index mark (the red pencil: E-1, B-2.1) shown
    beside a line on a report. Empty mark removes it. The line is located by
    report name (e.g. 'BS') + account name."""
    _init(db_path)
    rpt = models.find_report_by_name(report_name)
    if not rpt:
        raise ValueError(f"Report not found: {report_name}")
    acct = models.get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")
    with models.get_db() as db:
        row = db.execute("SELECT id FROM report_items WHERE report_id=? AND account_id=?",
                         (rpt["id"], acct["id"])).fetchone()
    if not row:
        raise ValueError(f"{account_name} is not a line on {report_name}")
    models.set_ref_mark(row["id"], mark)
    return {"report": report_name, "account": account_name, "mark": (mark or "").strip()}


@mcp.tool()
def set_leadsheet(db_path: str, account_name: str, code: str) -> dict:
    """Assign an account to a working-paper lead sheet (codes like A, B-1, E-1;
    empty clears). Mirrors GIFI mapping — a practice-convention grouping."""
    _init(db_path)
    models.set_leadsheet(account_name, code)
    # What was SAVED (upper-cased), not what was typed.
    return {"account": account_name,
            "leadsheet": models.get_account_by_name(account_name)["leadsheet"] or ""}


@mcp.tool()
def chart_classification(db_path: str) -> dict:
    """Every posting account with its two classifications side by side: the
    lead-sheet letter (which working paper) and the GIFI code (which T2 line),
    grouped by the first report each account is on, then the accounts no
    report places (the browser's Chart, the CLI's `leadsheet`). Set them
    together with set_leadsheet / set_gifi so each checks the other.
    balance = dollars as the statement shows it (BS at the working year-end, IS
    for the working year). needs_code = money in it, no GIFI code, not
    suspense (check_books' rule; gifi_export refuses until it is coded);
    bad_code = a code the T2 cannot use."""
    _init(db_path)
    ch = models.chart_classification()
    return {"sections": [{"title": s["title"], "report": s["report"],
                          "accounts": [{"account": r["name"], "description": r["description"],
                                        "statement": r["type"], "balance": r["balance"] / 100,
                                        "leadsheet": r["leadsheet"], "gifi_code": r["gifi_code"],
                                        "gifi_code_else": r["gifi_code_else"],
                                        "gifi_title": r["gifi_title"],
                                        "needs_code": r["need"], "bad_code": r["bad"]}
                                       for r in s["rows"]]}
                         for s in ch["sections"]],
            "accounts": ch["accounts"], "needs_code": ch["need"], "bad_code": ch["bad"],
            "without_gifi": ch["uncoded"], "without_leadsheet": ch["no_leadsheet"]}


@mcp.tool()
def leadsheet_report(db_path: str, code: str = "") -> dict:
    """Lead-sheet data. With code: that sheet's accounts with CY/PY/$chg/%chg
    (BS accounts = closing balances, IS accounts = fiscal-year activity; dollars).
    Without code: the index of all lead-sheet codes with account counts."""
    _init(db_path)
    if not code.strip():
        return {"sheets": [{"code": r["code"], "accounts": r["n"]}
                           for r in models.leadsheet_index()]}
    d = models.leadsheet_data(code.strip())
    return {"code": d["code"],
            "rows": [{"account": r["name"], "description": r["description"],
                      "statement": r["type"], "cy": r["cy"] / 100, "py": r["py"] / 100,
                      "chg": r["chg"] / 100,
                      "pct": round(r["pct"], 1) if r["pct"] is not None else None}
                     for r in d["rows"]],
            "total_cy": d["cy"] / 100, "total_py": d["py"] / 100,
            "total_chg": d["chg"] / 100}


@mcp.tool()
def add_workpaper(db_path: str, ref: str, description: str = "",
                  path: str = "", fy: str = "", folder: str = "") -> dict:
    """Add a working paper to the index: ref (E-1, B-2.1), description, and an
    optional path RELATIVE to the client folder (e.g. 'WPFdocs/E-1.0.pdf').
    Blank path = placeholder to be linked later. `folder` = folder NAME in the
    Engagement File tree (Assets / Liabilities and Equity / Income Statement /
    custom); blank or unknown → the Engagement File root. Grid stores links
    only — the document itself stays in the client folder."""
    _init(db_path)
    if path.strip():
        _check_path(models.wp_resolve(path), "workpaper path")
    fid = None
    if folder.strip():
        for f in models.list_wp_folders():
            if f["name"].strip().lower() == folder.strip().lower():
                fid = f["id"]
                break
    wp_id = models.add_workpaper(ref, description, path, fy or None, fid)
    return {"id": wp_id, "ref": ref.strip(), "fy": models.wp_fy(fy or None),
            "folder": folder.strip() or "Engagement File"}


@mcp.tool()
def sign_workpaper(db_path: str, ref: str, role: str, initials: str,
                   fy: str = "") -> dict:
    """Stamp a working paper: role 'prep' (preparer) or 'rev' (reviewer),
    with the signer's initials — e.g. an agent signs prep as its own name.
    Stamps '<INITIALS> <today>'. Empty initials raises."""
    _init(db_path)
    if role not in ("prep", "rev"):
        raise ValueError("role must be 'prep' or 'rev'")
    if not initials.strip():
        raise ValueError("initials required")
    fy = models.wp_fy(fy or None)
    with models.get_db() as db:
        row = db.execute("SELECT id FROM workpapers WHERE fy=? AND ref=? COLLATE NOCASE",
                         (fy, ref.strip())).fetchone()
    if not row:
        raise ValueError(f"Working paper {ref} not found for FY{fy}")
    stamp = f"{initials.strip().upper()} {datetime.now().strftime('%Y-%m-%d')}"
    models.update_workpaper(row["id"], "prep_by" if role == "prep" else "rev_by", stamp)
    return {"ref": ref.strip(), "role": role, "stamp": stamp}


@mcp.tool()
def workpaper_index(db_path: str, fy: str = "") -> dict:
    """The working-paper file: all papers for the year (ref, description, path,
    file_exists, prep/rev stamps, to_print) PLUS the completeness check —
    statement marks without a paper, papers without a present file, unindexed
    document files in the client folder, unprepared papers. An empty check =
    the file is tied together, old-school style."""
    _init(db_path)
    papers = models.list_workpapers(fy or None)
    return {"fy": models.wp_fy(fy or None),
            "papers": [{k: p[k] for k in ("ref", "description", "path",
                        "file_exists", "prep_by", "rev_by", "to_print")} for p in papers],
            "check": models.verify_workpapers(fy or None)}


@mcp.tool()
def backup_books(db_path: str) -> dict:
    """Snapshot the books to backups/<name>.<stamp>.db — a checkpointed,
    integrity-verified, single-file copy (restore = open or copy back a
    snapshot). A daily snapshot also happens automatically at every open;
    call this before risky bulk operations for an extra restore point."""
    _init(db_path)
    path = models.backup_books(force=True)
    snaps = models.list_backups()
    return {"backup": path, "snapshots_on_file": len(snaps),
            "keep_newest": models.BACKUP_KEEP}


@mcp.tool()
def reconcile_summary(db_path: str, account_name: str) -> dict:
    """Reconciliation position for one account — the three figures a bank rec turns on.

    book_balance is what the books say. cleared_balance is the total of lines
    marked reconciled. uncleared is the difference — the outstanding items that
    must explain the gap between the book balance and the statement balance.

    A rec is DONE when: statement balance + outstanding deposits - outstanding
    cheques = book balance. This tool gives you the book side; the statement is
    source data you read from the document."""
    _init(db_path)
    acct = models.get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")
    s = models.get_reconcile_summary(acct["id"])
    return {
        "account": acct["name"],
        "description": acct["description"],
        "book_balance_cents": s["book_balance"],
        "book_balance_formatted": models.fmt_amount(s["book_balance"]),
        "cleared_balance_cents": s["cleared_balance"],
        "cleared_balance_formatted": models.fmt_amount(s["cleared_balance"]),
        "uncleared_cents": s["uncleared"],
        "uncleared_formatted": models.fmt_amount(s["uncleared"]),
    }


@mcp.tool()
def cleared_items(db_path: str, account_name: str, date_from: str = "",
                  date_to: str = "") -> dict:
    """The CLEARED list — every line on this account marked reconciled, each
    with its line_id and tag (the statement date it cleared on; '' = a plain
    tick with no statement). Feed the ids to reconcile_lines(reopen=True) to
    take ticks off."""
    _init(db_path)
    acct = models.get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")
    rows = models.cleared_lines(acct["id"], date_from or None, date_to or None)
    return {"account": acct["name"], "count": len(rows),
            "total_cents": sum(r["amount"] for r in rows),
            "untagged": sum(1 for r in rows if not r["tag"]), "items": rows}


@mcp.tool()
def uncleared_items(db_path: str, account_name: str, as_of_date: str = "") -> dict:
    """The outstanding list — every line on this account NOT marked reconciled.

    This is the body of the bank reconciliation working paper: what the books
    show that the statement does not. Feed it the year end (or statement date)
    as as_of_date. Each row carries its line_id, which is what reconcile_lines
    takes once you have matched it to the statement."""
    _init(db_path)
    acct = models.get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")
    entries = models.get_ledger(acct["id"], date_to=as_of_date or None)
    out, total = [], 0
    for e in entries:
        if e["reconciled"]:
            continue
        total += e["amount"]
        out.append({
            "line_id": e["line_id"],
            "txn_id": e["txn_id"],
            "date": e["date"],
            "reference": e["reference"],
            "description": e["description"],
            "amount_cents": e["amount"],
            "amount_formatted": models.fmt_amount(e["amount"]),
            "cross_accounts": e["cross_accounts"],
        })
    return {
        "account": acct["name"],
        "as_of": as_of_date or "(all dates)",
        "count": len(out),
        "total_cents": total,
        "total_formatted": models.fmt_amount(total),
        "items": out,
    }


@mcp.tool()
def learn_rules_from_history(db_path: str, source_account: str = "",
                             date_from: str = "", date_to: str = "",
                             min_count: int = 3, min_share: float = 0.80,
                             limit: int = 200, include_weak: bool = False) -> dict:
    """Mine posted history for description -> account patterns and PROPOSE import rules.

    "Look at what we did last year and copy it." If PETROCAN always went to
    EX.FUEL, that is a rule. Run this on a converted book or a previous
    accountant's GL BEFORE importing a new year — it is what turns a fresh CSV
    into posted books instead of four hundred suspense rows.

    source_account: a bank account — mine its transactions, the target is the
    other side. Omitted, the target is whichever side is on the income
    statement. Two-line transactions only; anything ambiguous is skipped and
    counted, never guessed at.

    THIS WRITES NOTHING. Every proposal carries its count, its share, and the
    COMPETING accounts it also went to. Show the operator the ones that matter,
    let them accept, then call create_rules_from_history with what they approved.
    A proposal marked covered_by_existing is already handled — do not re-add it."""
    _init(db_path)
    return models.learn_rules_from_history(
        source_account=source_account.strip() or None,
        date_from=date_from.strip() or None,
        date_to=date_to.strip() or None,
        min_count=min_count, min_share=min_share, limit=limit,
        include_weak=include_weak)


@mcp.tool()
def save_tax_code(db_path: str, code: str, rate_percent: float, paid_account: str = "",
                  collected_account: str = "", description: str = "",
                  auto_create: bool = False) -> dict:
    """Add or change a tax code (G5, H13, TX, VAT, E). Tax on a rule's rows is
    split from its code: tax = gross x rate / (100 + rate), to paid_account on a
    purchase and collected_account on a sale. Pass auto_create=True to
    automatically create any new tax liability account on the Balance Sheet."""
    _init(db_path)
    c = models.save_tax_code(code, description, rate_percent, collected_account, paid_account,
                             auto_create=auto_create)
    tc = models.get_tax_code(c)
    return {"code": c, "rate_percent": tc["rate_percent"],
            "paid_account": tc["paid_account"] or "GST.IN",
            "collected_account": tc["collected_account"] or "GST.OUT"}


@mcp.tool()
def delete_tax_code(db_path: str, code: str) -> dict:
    """Delete a tax code. Refused while an import rule uses it."""
    _init(db_path)
    models.delete_tax_code(code)
    return {"deleted": code.upper()}


@mcp.tool()
def decline_openings(db_path: str) -> dict:
    """A brand-new client with no history: record that there are no opening
    balances, so check_books stops asking for them. They can still be posted
    later with post_opening_balances."""
    _init(db_path)
    models.decline_openings()
    return {"openings": models.openings_state()["status"]}


@mcp.tool()
def get_state(db_path: str) -> dict:
    """Where these books stand, in ONE call: company, working year-end, ceiling,
    lock date, opening balances, every suspense account with money in it, every
    reconciled account's uncleared lines, the last import, and check_books'
    errors and outstanding items (check.ok is False while any error stands).
    Read this before deciding your next move; amounts are cents (+ debit)."""
    _init(db_path)
    return models.state_snapshot()


@mcp.tool()
def post_batch(db_path: str, entries: list[dict], dry_run: bool = False) -> dict:
    """Post many entries in ONE transaction, tagged as one batch: all or nothing.
    Use this instead of calling post_transaction in a loop.

    entries: [{"date": "2025-03-01", "reference": "R1", "description": "Rent",
               "lines": [{"account": "EX.RENT", "cents": 150000, "tax": "G5"},
                         {"account": "BANK.CHQ", "cents": -150000}]}, ...]
    cents are whole cents, + debit / - credit. Optional "tax" on any line splits
    its gross cents via models.tax_split (to paid_account on purchase accounts,
    collected_account on revenue accounts). Every entry must balance and pass
    the same rules as post_transaction (lock, ceiling, no total accounts). One
    bad entry refuses them all, naming it; nothing is posted. dry_run = check
    everything, post nothing. delete_import_batch removes the batch whole.
    Returns {batch, txn_ids, posted, dry_run}."""
    _init(db_path)
    return models.post_entries(entries, dry_run=dry_run)


@mcp.tool()
def list_import_batches(db_path: str, limit: int = 10) -> list[dict]:
    """Recent import batches, newest first — enough context to recognize one before undoing it.

    Every import is tagged as a single batch so it can be removed whole. Read
    this before delete_import_batch and report the match to the operator: an
    import is identified by its date span, transaction count and main account,
    never by a guessed id."""
    _init(db_path)
    return [
        {
            "batch_id": b["batch_id"],
            "txn_count": b["txn_count"],
            "date_from": b["date_from"],
            "date_to": b["date_to"],
            "imported_at": b["imported_at"],
            "main_account": b["main_account"],
            "reconciled_count": b["reconciled_count"],
        }
        for b in models.list_import_batches(limit=limit)
    ]


# ═══════════════════════════════════════════════════════════════════
# WRITE TOOLS
# ═══════════════════════════════════════════════════════════════════

@mcp.tool()
def post_transaction(
    db_path: str,
    date: str,
    description: str,
    amount: str,
    debit_account: str,
    credit_account: str,
    reference: str = "",
) -> dict:
    """Post a simple 2-line transaction. Amount is in dollars (e.g. '1500.00'). Date is YYYY-MM-DD.
    Optional reference (e.g. 'OPEN' for opening balances). Auto-generated if blank."""
    _init(db_path)
    dr_acct = models.get_account_by_name(debit_account)
    if not dr_acct:
        raise ValueError(f"Debit account not found: {debit_account}")
    cr_acct = models.get_account_by_name(credit_account)
    if not cr_acct:
        raise ValueError(f"Credit account not found: {credit_account}")
    amount_cents = models.parse_amount(amount)
    if amount_cents <= 0:
        raise ValueError(f"Amount must be positive: {amount}")
    ref = reference if reference else models.generate_ref()
    txn_id = models.add_simple_transaction(
        date, ref, description, dr_acct["id"], cr_acct["id"], amount_cents
    )
    return {"txn_id": txn_id, "reference": ref}


@mcp.tool()
def delete_transaction(db_path: str, txn_id: int) -> dict:
    """Delete a transaction by ID. Respects lock date."""
    _init(db_path)
    models.delete_transaction(txn_id)
    return {"deleted": True, "txn_id": txn_id}


@mcp.tool()
def add_account(
    db_path: str,
    name: str,
    normal_balance: str,
    description: str = "",
    report_name: str = "",
    after_account: str = "",
    total_to: str = "",
    account_number: str = "",
    gifi_code: str = "",
) -> dict:
    """Add a new posting account AND place it on a report, in one step.

    normal_balance is 'D' (debit-normal) or 'C' (credit-normal). report_name is
    required ('BS', 'IS', ...). Place it with after_account (it rolls into the
    same total as that neighbour unless total_to says otherwise) and/or total_to
    (the total account it rolls into). A placement that would roll into nothing
    is refused, and then the account is not created either.
    account_number carries the source chart's number (optional).

    gifi_code: the CRA GIFI code the T2 files this account on. Best practice
    is to give one at creation (list_gifi_codes to search): the exact item,
    else the most appropriate, else the block's generic item — never a guess.
    Left blank, the account takes its group's code only when every account in
    that group shares one (a customer sub-ledger); otherwise it stays uncoded
    and check_books names it. The returned gifi_code is what it ended up with.
    """
    _init(db_path)
    r = models.add_account_placed(name, normal_balance, description, report_name,
                                  after_account, total_to, account_number, gifi_code)
    return {"account_id": r["account_id"], "name": r["name"],
            "report_item_id": r["report_item_id"], "report": r["report"],
            "total_to": r["total_to"], "gifi_code": r["gifi_code"]}


@mcp.tool()
def add_to_report(
    db_path: str,
    report_name: str,
    account_name: str,
    after_account: str = "",
    total_to: str = "",
    indent: Optional[int] = None,
    description: str = "",
) -> dict:
    """Place an existing account on a report (BS, IS, etc.).

    Positioning:
      1. after_account — directly below this account (or line:<id> from
         report_lines); rolls into the SAME total as that neighbour (and takes
         its indent) unless total_to / indent are given
      2. total_to only — after the last line already rolling into that total,
         or directly above it if it has nothing in it yet
      3. Neither — refused: a line must say where it rolls

    A total account goes on as a total line, on one report only.

    Args:
        report_name: Report name ('BS', 'IS', etc.) — exact
        account_name: Account to place on the report
        after_account: Insert after this account on the report
        total_to: Total account this line rolls up into (sets total_to_1)
        indent: Indentation level (default: the neighbour's, else 2)
        description: Override display text (default: uses account description)
    """
    _init(db_path)
    return models.place_account(report_name, account_name, after_account, total_to,
                                indent, description)


@mcp.tool()
def move_on_report(db_path: str, report_name: str, account_name: str,
                   after_account: str = "", total_to: str = "") -> dict:
    """Move an account's EXISTING line on a report to sit directly after
    another line (an account, or line:<id> from report_lines), rolling into that
    neighbour's total (and indent), or into total_to, which may be empty so far.

    Layout only: no posting moves, every balance stays; only the totals the
    line rolls into change. Refused, nothing changed, when either account is
    not on the report, the line is a total, it also rolls into a second
    total, or the move would leave a new report-chain error.

    Returns: account, report, was/now ({total_to, after, indent}), validate
    (new report-check items; empty = clean), totals_moved.
    """
    _init(db_path)
    return models.move_account_line(report_name, account_name, after_account, total_to)


@mcp.tool()
def report_lines(db_path: str, report_name: str) -> dict:
    """Every line on a report, in order, with the id the line tools take: kind
    (heading, rule, blank, account, total), account, text, rolls_into."""
    _init(db_path)
    return models.report_lines(report_name)


@mcp.tool()
def add_report_line(db_path: str, report_name: str, after: str, text: str = "",
                    rule: str = "") -> dict:
    """Add a heading (text), a rule ('single'/'double') or a blank line (neither)
    directly after a line: an account, or line:<id> from report_lines. Layout only.

    Returns: report, item_id, kind, validate, totals_moved."""
    _init(db_path)
    return models.add_report_line(report_name, after, text, rule)


@mcp.tool()
def remove_report_line(db_path: str, report_name: str, line_id: int) -> dict:
    """Remove a heading, rule or blank line by id. Account lines: delete_account or
    move_on_report; totals: remove_total. Layout only.

    Returns: report, kind, text, validate, totals_moved."""
    _init(db_path)
    return models.remove_report_line(report_name, line_id)


@mcp.tool()
def edit_report_line(db_path: str, report_name: str, line: str, text: str) -> dict:
    """Set a line's own text: line is an account or an id. Blank clears an account
    or total line's text, so it reads the account's description. PDF statements
    print the account's description over this text. Layout only.

    Returns: report, kind, account, was, now, validate, totals_moved."""
    _init(db_path)
    return models.edit_report_line(report_name, line, text)


@mcp.tool()
def remove_total(db_path: str, report_name: str, total: str, into: str = "",
                 unlink: bool = False) -> dict:
    """Take a total off a report, and the account record goes. With `into`,
    whatever rolled into it rolls into `into` instead, on every report. With
    unlink=True, whatever rolled into it simply stops (that one link comes off
    each line, its other totals stay); refused if a line would be left rolling
    into nothing. Refused, nothing changed, for a system total, one on another
    report too, one with transaction lines, a chain that would loop or count a
    line twice, or a new report-check error. Layout only. One audit row.

    Returns: report, total, into, rolled_into, moved, unlinked, validate,
    totals_moved."""
    _init(db_path)
    return models.remove_total(report_name, total, into, unlink=unlink)


@mcp.tool()
def unlink_total(db_path: str, report_name: str, line: str, total: str) -> dict:
    """Take ONE total-to link off a line (any line, a total line too): it stops
    rolling into `total` and keeps every other total it rolls into. `line` is
    an account or line:<id> from report_lines. Refused, nothing changed, if the
    line does not roll into `total`, if `total` is the only total it rolls into
    (it would roll into nothing), or on a new report-check error. Layout only.
    One audit row.

    Returns: report, account, line_id, unlinked, was, now, validate, totals_moved."""
    _init(db_path)
    return models.unlink_total(report_name, line, total)


@mcp.tool()
def delete_report(db_path: str, report_name: str, unlink: bool = False,
                  apply: bool = False) -> dict:
    """Delete a report and every line on it; accounts left on no report go with
    it (none may have postings); an account also on another report keeps its
    record. unlink=False: deletes at once, refused while a line on another
    report rolls into an account that lives only on this one. unlink=True: also
    takes those links off (each line keeps its other totals); NOTHING changes
    unless apply=True, and the answer is the plan.

    Refused, nothing changed: BS, IS, TRX, AJE; an account with postings that
    sits only here; a system, control, rule-, tax- or interco-linked account
    living only here; a line elsewhere left rolling into nothing; ANY figure on
    another report that would change; a new report-check error. Layout only.
    One audit row.

    Returns: report, lines, line_kinds, accounts_removed ({account, type,
    description, gifi_code}), accounts_kept, unlinks ({report, line_id,
    account, drop, keep}), applied; when applied also validate, totals_moved."""
    _init(db_path)
    return models.delete_report(report_name, unlink=unlink, apply=(apply or not unlink))


@mcp.tool()
def delete_account(db_path: str, account_name: str) -> dict:
    """Remove an EMPTY posting account: its line on every report, then the
    account record (its GIFI code goes with it).

    Refused, nothing changed, when it has any transaction line in any year,
    is a total or anything totals to it, is a system account or the AR/AP
    control, an import rule or tax code posts to it, or it carries an
    intercompany link.

    Returns: account, description, gifi_code, lines (each {report,
    description, total_to}), validate (new report-check items; empty = clean).
    """
    _init(db_path)
    return models.delete_account(account_name)


@mcp.tool()
def bulk_report_layout(
    db_path: str,
    report_name: str,
    items: list[dict],
    after_account: str = "",
    mode: str = "append",
) -> dict:
    """Place a batch of items on a report in one call, with correct ordering guaranteed.

    Use this after importing a trial balance to lay out 20-60 accounts on the BS/IS
    in the correct sections with proper positioning, indentation, and total_to wiring.

    Args:
        report_name: Target report (BS, IS, etc.)
        items: Ordered list of items. Each dict can have:
            - account_name (required for account/total items)
            - item_type: "account" (default), "total", "label", "separator"
            - indent: indentation level (default 2)
            - total_to: account name this item rolls up into (sets total_to_1)
            - description: override display text
            - sep_style: for separators — "single", "double", "blank"
        after_account: Anchor — insert the batch after this account on the report.
            If empty, appends to end (or starts at 10 for replace mode).
        mode: "append" (default) adds to existing items;
            "replace" clears all existing items first then inserts.
    """
    _init(db_path)
    if mode not in ("append", "replace"):
        raise ValueError(f"Invalid mode: '{mode}'. Must be 'append' or 'replace'.")

    report = models.find_report_by_name(report_name)
    if not report:
        raise ValueError(f"Report not found: {report_name}")
    report_id = report["id"]

    # Replace mode: save cross-report chain links before wiping
    saved_chain = {}  # {account_name: total_to_1}
    if mode == "replace":
        existing = models.get_report_items(report_id)
        for item in existing:
            if item["acct_name"] and item["total_to_1"]:
                saved_chain[item["acct_name"]] = str(item["total_to_1"])
        models.clear_report_items(report_id)

    # Determine starting position
    if after_account:
        existing = models.get_report_items(report_id)
        anchor_pos = None
        for item in existing:
            if item["acct_name"] == after_account:
                anchor_pos = item["position"]
                break
        if anchor_pos is None:
            raise ValueError(
                f"after_account '{after_account}' not found on report {report_name}")
        position = anchor_pos + 5
    elif mode == "replace":
        position = 10
    else:
        # Append: start after current max
        existing = models.get_report_items(report_id)
        max_pos = max((item["position"] for item in existing), default=0)
        position = max_pos + 10

    placed = 0
    skipped = 0
    errors = []
    # Track which accounts the caller explicitly provided total_to for
    caller_specified_tt = set()

    def _resolve_total_to(val):
        """Ensure total_to is always an account name string, never an integer ID."""
        if not val:
            return ""
        val = str(val)
        # If it looks like a bare integer, resolve it to an account name
        if val.isdigit():
            with models.get_db() as lookup_db:
                row = lookup_db.execute(
                    "SELECT name FROM accounts WHERE id=?", (int(val),)
                ).fetchone()
                if row:
                    return row["name"]
        return val

    with models.get_db() as db:
        for idx, spec in enumerate(items):
            item_type = spec.get("item_type", "account")
            indent = spec.get("indent", 2)
            total_to_1 = _resolve_total_to(spec.get("total_to", ""))
            description = spec.get("description", "")
            sep_style = spec.get("sep_style", "")
            account_name = spec.get("account_name", "")

            # Validate item_type
            if item_type not in ("account", "total", "label", "separator"):
                errors.append({"index": idx, "reason": f"Invalid item_type: '{item_type}'"})
                skipped += 1
                continue

            # Labels and separators don't need an account
            if item_type in ("label", "separator"):
                db.execute(
                    "INSERT INTO report_items(report_id, position, item_type, description, "
                    "account_id, indent, total_to_1, sep_style) VALUES(?,?,?,?,?,?,?,?)",
                    (report_id, position, item_type, description, None, indent,
                     total_to_1, sep_style))
                position += 10
                placed += 1
                continue

            # Account and total types require account_name
            if not account_name:
                errors.append({"index": idx, "reason": f"Missing account_name for {item_type} item"})
                skipped += 1
                continue

            acct = models.get_account_by_name(account_name)
            if not acct:
                errors.append({"index": idx, "reason": f"Account not found: {account_name}"})
                skipped += 1
                continue

            if total_to_1:
                caller_specified_tt.add(account_name)

            db.execute(
                "INSERT INTO report_items(report_id, position, item_type, description, "
                "account_id, indent, total_to_1, sep_style) VALUES(?,?,?,?,?,?,?,?)",
                (report_id, position, item_type, description, acct["id"], indent,
                 total_to_1, sep_style))
            position += 10
            placed += 1

        # Restore cross-report chain links that the caller didn't explicitly provide.
        # This prevents replace mode from silently breaking links like
        # NETINC→NI or NI→RE that wire the IS net income to the BS.
        if mode == "replace" and saved_chain:
            for acct_name, old_tt in saved_chain.items():
                if acct_name in caller_specified_tt:
                    continue  # caller explicitly set this one, don't override
                old_tt = _resolve_total_to(old_tt)
                if old_tt:
                    db.execute(
                        "UPDATE report_items SET total_to_1=? "
                        "WHERE report_id=? AND account_id=(SELECT id FROM accounts WHERE name=?) "
                        "AND (total_to_1 IS NULL OR total_to_1='')",
                        (old_tt, report_id, acct_name))

        # Resequence once at the end
        models._resequence(db, report_id)

    return {
        "report": report_name,
        "placed": placed,
        "skipped": skipped,
        "errors": errors,
        "mode": mode,
    }


@mcp.tool()
def add_rule(
    db_path: str,
    keyword: str,
    account_name: str,
    tax_code: str = "",
    priority: int = 0,
) -> dict:
    """Add a CSV import rule. Transactions matching keyword are auto-posted to account_name."""
    _init(db_path)
    account_name = models.check_rule_target(account_name, tax_code)
    models.save_import_rule(None, keyword, account_name, tax_code, priority)
    # Retrieve the newly created rule to get its ID
    rules = models.get_import_rules()
    rule_id = None
    for r in rules:
        if r["keyword"] == keyword and r["account_name"] == account_name:
            rule_id = r["id"]
            break
    return {"rule_id": rule_id}


@mcp.tool()
def delete_rule(db_path: str, rule_id: int) -> dict:
    """Delete an import rule by ID."""
    _init(db_path)
    models.delete_import_rule(rule_id)
    return {"deleted": True, "rule_id": rule_id}



@mcp.tool()
def post_opening_balances(
    db_path: str,
    conversion_date: str,
    balances: list[dict],
    expected_retained_earnings: str = "",
) -> dict:
    """Post a client's opening balances — the ONLY supported way to convert a set
    of books onto Grid. Do not hand-post a conversion with post_transaction.

    Give it the trial balance and it does the rest: creates TRX.OPEN on the TRX
    report, posts one 2-line entry per account against it (same date, reference
    OPEN), works out retained earnings as the residual and posts it to RE.OB, and
    leaves TRX.OPEN at zero. The whole conversion lands as ONE atomic batch — any
    bad row and nothing posts at all.

    NEVER put retained earnings in `balances`. It is COMPUTED. RE, RE.OB, RE.OPEN,
    RE.CLOSE and EX.SUSP are all refused, and so is any account not in the chart.

    Args:
        conversion_date: the balances are as at this date — normally the prior
            fiscal year end (YYYY-MM-DD).
        balances: [{"account": "BANK.CHQ", "description": "Chequing",
                    "amount": "33268.00"}, ...]
            amount is a DOLLAR string, signed the way Grid displays: a plain
            number is a DEBIT, "(1000.00)" or "-1000.00" is a CREDIT.
        expected_retained_earnings: optional check figure in dollars, as a credit
            (the normal case). Given it, the post REFUSES unless the computed
            residual ties to it — use it whenever the prior-year statements are
            in front of you.

    Balance sheet only  → the residual is retained earnings BROUGHT FORWARD.
    Full trial balance (income-statement accounts included, which is what gives
    the IS its prior-year comparative) → the residual is retained earnings at the
    START of that year (T2 line 3660, not 3600). Either is correct; the return
    value says which one you just posted.
    """
    _init(db_path)
    rows = []
    for i, b in enumerate(balances, start=1):
        if not isinstance(b, dict):
            raise ValueError(f"balances[{i}] must be an object with account/description/amount")
        amt = str(b.get("amount", "")).strip()
        try:
            cents = models.parse_amount(amt) if amt else 0
        except ValueError:
            raise ValueError(f"balances[{i}] ({b.get('account')}): '{amt}' is not an amount")
        rows.append({"account": str(b.get("account", "")).strip(),
                     "description": str(b.get("description", "")).strip(),
                     "amount": cents})
    expected = None
    if str(expected_retained_earnings).strip():
        expected = models.parse_amount(expected_retained_earnings)

    res = models.post_opening_balances(conversion_date, rows, expected)
    return {
        "batch": res["batch"],
        "entries_posted": len(res["txn_ids"]),
        "conversion_date": conversion_date,
        "debits": models.fmt_amount_plain(res["debit_cents"]),
        "credits": models.fmt_amount_plain(res["credit_cents"]),
        "retained_earnings_credit": models.fmt_amount_plain(res["re_credit_cents"]),
        "what_that_figure_is": res["re_note"],
        "conversion_account_balance": models.fmt_amount_plain(
            models.get_account_balance(models.get_account_by_name(models.CONVERSION_ACCT)["id"])),
    }


@mcp.tool()
def opening_balances_status(db_path: str) -> dict:
    """Where a set of books stands on opening balances: needed (nothing posted at
    all), posted, declined (brand-new client starting at zero), or later. Check
    this before converting — Grid refuses to layer a second conversion on a first."""
    _init(db_path)
    st = models.openings_state()
    if st["status"] == "posted":
        ob = models.get_account_by_name(models.OPENING_RE_ACCT)
        st["retained_earnings_credit"] = models.fmt_amount_plain(
            -models.get_account_balance(ob["id"]) if ob else 0)
    return st


@mcp.tool()
def delete_opening_balances(db_path: str) -> dict:
    """Delete an entire conversion so it can be re-entered. Grid does not adjust a
    wrong conversion — it deletes and redoes it."""
    _init(db_path)
    n = models.delete_opening_balances()
    return {"deleted": n, "status": models.openings_state()["status"]}

@mcp.tool()
def import_tb(db_path: str, csv_path: str, date: str = "2025-01-01") -> dict:
    """Import a trial balance CSV and post as one compound journal entry.

    CSV format: Account, Description, Debit, Credit.
    For each row, creates the account if it doesn't already exist
    (debit-balance accounts get normal_balance='D', credit get 'C').
    Posts one balanced compound journal entry dated as of the date parameter.
    The entry must balance — raises an error if total debits != total credits.

    NOTE: For opening balances (PY closing TB), do NOT use this tool.
    Use post_opening_balances — it creates TRX.OPEN, computes retained earnings,
    and posts the whole conversion atomically.
    """
    _init(db_path)
    csv_path = _check_path(csv_path, "csv_path")
    if not os.path.exists(csv_path):
        raise ValueError(f"File not found: {csv_path}")

    date = _normalize_date(date)
    if not date:
        raise ValueError("Invalid date. Use YYYY-MM-DD format.")

    with open(csv_path, "r", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        rows_raw = list(reader)

    if not rows_raw:
        raise ValueError("Empty CSV file")

    # Detect header row
    header = [h.strip().lower() for h in rows_raw[0]]
    has_header = "account" in header or "description" in header
    start = 1 if has_header else 0

    accounts_created = []
    lines = []

    for row in rows_raw[start:]:
        if len(row) < 4:
            continue

        acct_name = row[0].strip()
        description = row[1].strip()
        dr_str = row[2].strip()
        cr_str = row[3].strip()

        if not acct_name or not description:
            continue
        # Skip total rows
        if acct_name.upper() in ("TOTALS", "TOTAL"):
            continue
        if description.upper() in ("TOTALS", "TOTAL"):
            continue

        dr_cents = models.parse_amount(dr_str) if dr_str else 0
        cr_cents = models.parse_amount(cr_str) if cr_str else 0

        if dr_cents == 0 and cr_cents == 0:
            continue

        # Determine normal balance and line amount
        if dr_cents > 0:
            normal = "D"
            amount_cents = dr_cents       # positive = debit
        else:
            normal = "C"
            amount_cents = -cr_cents      # negative = credit

        # Find or create account
        acct = models.get_account_by_name(acct_name)
        if not acct:
            acct_id = models.add_account(acct_name, normal, description)
            accounts_created.append(acct_name)
        else:
            acct_id = acct["id"]

        lines.append((acct_id, amount_cents, description))

    if not lines:
        raise ValueError("No valid data rows found in CSV")

    # Verify the entry balances
    total = sum(l[1] for l in lines)
    if total != 0:
        raise ValueError(
            f"Trial balance does not balance: off by {total / 100:.2f}"
        )

    ref = models.generate_ref()
    txn_id = models.add_transaction(date, ref, "Opening balances", lines)

    return {
        "txn_id": txn_id,
        "reference": ref,
        "date": date,
        "lines_posted": len(lines),
        "accounts_created": len(accounts_created),
        "new_accounts": accounts_created,
    }


_IMPORT_DOC = """
    ALL OR NOTHING (v183). The whole file is worked out first; one row that
    cannot post (bad date, locked or past year-end, a missing account or tax
    account) refuses the WHOLE file, naming every bad row: nothing is posted.
    Then it posts as ONE batch (list_import_batches / delete_import_batch).

    THE BANK TIE IS THE GATE. expect = the statement's closing balance as the
    statement shows it ("12,345.67"; money in the bank, or a card's balance
    owing), checked as at the file's last date (as_of to say otherwise) before
    anything is committed. No tie = nothing posted, and the error lists the rows
    that match something already in the books (same date, description, amount):
    that is how a duplicate shows up. A file with no statement behind it: pass
    no_expect=True. A bank import needs one of the two.

    dry_run=True does all of it and posts nothing: what WOULD happen, tie included.
    Returns the summary (amounts in cents): posted, batch, to_suspense,
    fitid_skipped, zero_skipped, notes, balance, expected, tied, as_of."""


def _with_import_doc(f):
    """Add the shared gate notes BEFORE the tool decorator reads the docstring."""
    f.__doc__ = (f.__doc__ or '') + _IMPORT_DOC
    return f


def _import_file(db_path, path, account, kind, expect, no_expect, as_of, dry_run):
    """The one MCP import door: csv / ofx / gl through models.import_bank_rows."""
    _init(db_path)
    path = _check_path(path, "file")
    if not os.path.exists(path):
        raise ValueError(f"File not found: {path}")
    acct = models.get_account_by_name(account)
    if not acct:
        raise ValueError(f"Account not found: {account}")
    if expect and no_expect:
        raise ValueError("Give expect OR no_expect=True, not both.")
    if kind != 'gl' and not expect and not no_expect:
        raise ValueError(
            "A bank import needs the statement's closing balance: expect='12,345.67'. "
            "It is what proves the file went in once and whole. For a file with no "
            "statement behind it, pass no_expect=True.")
    problems = []
    if kind == 'ofx':
        rows = models.parse_ofx(path)
    else:
        with open(path, "r", encoding="utf-8-sig") as f:
            raw = list(csv.reader(f))
        if not raw:
            raise ValueError("Empty CSV file")
        rows, problems, _ = models.csv_bank_rows(raw, gl=(kind == 'gl'))
    try:
        return models.import_bank_rows(
            acct['id'], rows, expect=models.parse_amount(expect) if expect else None,
            as_of=as_of or None, dry_run=dry_run, problems=problems,
            prefix='gl' if kind == 'gl' else 'imp')
    except models.ImportRefused as e:
        if any('After fiscal year end' in p['reason'] for p in e.problems):
            raise models.ImportRefused(
                f"{e} These rows are dated AFTER the year-end this file is working on. "
                f"Check get_info()['working_year_end']: if you are meant to be doing a "
                f"later year, move it with set_fiscal_settings(working_year_end=...) and "
                f"import again. Do not silently drop the rows.", e.problems, e.likely_duplicates,
                e.difference, e.summary) from None
        raise


@mcp.tool()
@_with_import_doc
def import_csv(db_path: str, csv_path: str, bank_account: str, expect: str = "",
               no_expect: bool = False, as_of: str = "", dry_run: bool = False) -> dict:
    """Import a bank CSV file. Import rules decide each row's account; an
    unmatched row goes to EX.SUSP (review with get_ledger('EX.SUSP')).

    CSV: Date, Description, Amount (or Date, Description, Debit, Credit), or a
    multi-column bank export (columns auto-detected). Positive = money in.
    """
    return _import_file(db_path, csv_path, bank_account, 'csv', expect, no_expect,
                        as_of, dry_run)


@mcp.tool()
@_with_import_doc
def import_ofx(db_path: str, ofx_path: str, bank_account: str, expect: str = "",
               no_expect: bool = False, as_of: str = "", dry_run: bool = False) -> dict:
    """Import a bank OFX/QBO file. Import rules decide each row's account. A
    transaction whose bank id (FITID) is already in the books is skipped: that
    match is certain, so overlapping downloads need no editing.
    """
    return _import_file(db_path, ofx_path, bank_account, 'ofx', expect, no_expect,
                        as_of, dry_run)


@mcp.tool()
@_with_import_doc
def import_gl(db_path: str, csv_path: str, bank_account: str, expect: str = "",
              no_expect: bool = False, as_of: str = "", dry_run: bool = False) -> dict:
    """Import a pre-categorized general ledger CSV: Date, Description, Amount,
    CrossAccount[, TaxCode]. No rules: each row names its other side, which must
    already exist. Optional 5th column TaxCode splits gross via models.tax_split.
    For converting from another system (QuickBooks GL, Sage, etc.).
    Positive = debit to the primary account. expect is optional here.
    """
    return _import_file(db_path, csv_path, bank_account, 'gl', expect, no_expect,
                        as_of, dry_run)


@mcp.tool()
def recode_transaction(db_path: str, txn_id: int, from_account: str, to_account: str,
                       tax_code: str = '') -> dict:
    """Change the account on ONE line of a posted transaction, in place.

    The transaction keeps its number, date and other lines; a reconciled bank
    line keeps its tick. Refused when the period is locked, the entry is the
    opening conversion, the line being changed is itself reconciled, the
    transaction has no line (or several lines) on from_account, or to_account
    is a total.

    tax_code: treat the line as gross and split out the tax (as reclass does).
    Works on the SAME account (`from_account == to_account`) to split tax in
    place. Refused if the transaction already has a line on that tax account.
    """
    _init(db_path)
    return models.recode_transaction(txn_id, from_account, to_account, tax_code)


@mcp.tool()
def reclassify_suspense(db_path: str, txn_id: int, target_account: str, tax_code: str = '') -> dict:
    """Reclassify a suspense (EX.SUSP) transaction to the correct expense/revenue account.

    Swaps the EX.SUSP line for the target account in-place. If a tax_code is
    provided (e.g. 'G5'), splits the amount into net + tax components.
    Automatically learns an import rule from the transaction description
    if the vendor name is specific enough and no matching rule exists.

    txn_id: the transaction to reclassify (must have an EX.SUSP line).
    target_account: account name to reclassify to (e.g. 'EX.OFFICE').
    tax_code: optional tax code to apply (e.g. 'G5', 'H13'). Empty = no tax.
    """
    _init(db_path)
    return models.reclassify_suspense(txn_id, target_account, tax_code)




@mcp.tool()
def trace_account(db_path: str, account_name: str,
                  date_from: str = "", date_to: str = "") -> dict:
    """Trace the full accumulation tree for a report account.

    Shows what feeds into the account total, with amounts and sources.
    Useful for understanding why a total shows a particular number.

    Args:
        account_name: Account name to trace (e.g. RE, NETEARN, TOTREV)
        date_from: Optional start date (YYYY-MM-DD) for date range
        date_to: Optional end date (YYYY-MM-DD) for as-of or range

    Returns dict with: name, display, contributors list, feeds_into list.
    """
    _init(db_path)
    df = _normalize_date(date_from) if date_from else None
    dt = _normalize_date(date_to) if date_to else None
    return models.trace_account(account_name, df, dt)


@mcp.tool()
def set_lock_date(db_path: str, lock_date: str = "", reopen_confirm: str = "",
                  accept_reason: str = "") -> dict:
    """Show or set the lock date. Transactions on or before the lock date cannot be posted, edited, or deleted.

    If lock_date is provided (YYYY-MM-DD), sets it. If omitted, returns the current lock date.
    Moving the lock BACK reopens a closed period: refused unless reopen_confirm
    carries the operator's go-ahead (must say 'reopen'), and recorded.
    accept_reason: on a re-lock (at or past the current lock), accept every
    reopened window it covers that has CHANGED, with this reason (e.g. "24AJE
    posted"). check_books then reads it as ok until it changes again. Refused
    when nothing is there to accept.
    """
    _init(db_path)

    if lock_date:
        normalized = _normalize_date(lock_date)
        if not normalized:
            raise ValueError(f"Invalid date: '{lock_date}'. Use YYYY-MM-DD format.")
        res = models.set_fiscal_settings(lock_date=normalized,   # guarded: ceiling + backwards
                                         reopen=_reopen_ok(reopen_confirm), via='mcp',
                                         accept=accept_reason)
        out = {"lock_date": normalized, "message": f"Lock date set to {normalized}",
               "accepted": res.get('accepted', 0)}
        if res.get('pins_off'):
            # v188 — red pins in the locked period: a warning, never a refusal.
            out["warning"] = models.pins_off_warning(res['pins_off'])
        return out
    else:
        current = models.get_meta("lock_date", "")
        return {"lock_date": current or None}


@mcp.tool()
def setup_detailed_ar(db_path: str) -> dict:
    """Setup a Detailed Accounts Receivable subledger report.

    Creates an AR report on the home screen with 3 sample client accounts
    (Gretzky, Lemieux, Orr), a total account (ARDET), and links it to the
    Balance Sheet via AR.DET. The cross-report total chain flows:
    R. client accounts → ARDET → AR.DET (on BS) → AR.TOT → CA → TA.

    Run once per set of books. Returns an error if the AR report already exists.
    After setup, add real clients with add_account (e.g. R.SMIJOH, D, "Smith, John")
    and place them on the AR report with total_to_1 set to ARDET.
    """
    _init(db_path)
    result = models.setup_detailed_ar()
    return {"success": True, "message": result}


@mcp.tool()
def setup_detailed_ap(db_path: str) -> dict:
    """Setup a Detailed Accounts Payable subledger report.

    Creates an AP.SUB report on the home screen with 3 sample vendor accounts
    (Bauer, CCM, Warrior), a total account (APDET), and links it to the
    Balance Sheet via AP.DET → AP.TOT. Also restructures the BS to add an
    AP.TOT subtotal for all payable accounts. The cross-report total chain flows:
    P. vendor accounts → APDET → AP.DET (on BS) → AP.TOT → CL → TL.

    Run once per set of books. Returns an error if the AP.SUB report already exists.
    After setup, add real vendors with add_account (e.g. P.SMISUP, C, "Smith, Supply")
    and place them on the AP.SUB report with total_to_1 set to APDET.
    """
    _init(db_path)
    result = models.setup_detailed_ap()
    return {"success": True, "message": result}


@mcp.tool()
def create_rules_from_history(db_path: str, accepted: list[dict],
                              priority: int = 5) -> dict:
    """Write the rules a PERSON accepted from learn_rules_from_history.

    accepted: [{"keyword": "PETROCAN", "account": "EX.FUEL", "tax_code": "G5"}, ...]

    Deliberately separate from the mining call: finding a pattern is arithmetic,
    accepting it is judgement. Do not pass the whole proposal list back
    unreviewed — show the operator what you found and post what they approve.
    Refuses an unknown account, a total account, and a keyword an existing rule
    already covers, naming each refusal rather than dropping it."""
    _init(db_path)
    return models.create_rules_from_history(accepted, priority=priority)


def _audit_out(r):
    return {"at": r["at"], "initials": r["initials"], "user_id": r["user_id"], "role": r["role"],
            "door": r["door"], "action": r["action"], "txn_id": r["txn_id"], "batch": r["batch"],
            "summary": r["summary"]}


@mcp.tool()
def whoami(db_path: str) -> dict:
    """Who this server acts as in these books: every change it makes is stamped
    with this user. Agents name themselves with GRID_AGENT in the server's
    environment; unnamed, you are 'AI'. edit_date: you cannot add, change or
    delete anything dated on or before it (nor before the lock date)."""
    _init(db_path)
    a = models.current_actor()
    lock, words = models.effective_lock()
    return {"id": a["id"], "initials": a["initials"], "name": a["name"], "role": a["role"],
            "door": a["door"], "edit_date": a.get("edit_date") or "",
            "cannot_write_through": lock, "because": words if lock else ""}


@mcp.tool()
def list_users(db_path: str) -> dict:
    """Everyone who has worked in these books: id, initials, name, role
    ('human' or 'ai'), edit date, active. Read-only: only a person changes users,
    in the browser."""
    _init(db_path)
    return {"users": [{k: u[k] for k in ("id", "slot", "role", "name", "initials", "edit_date", "active")}
                      for u in models.get_users(include_retired=True)]}


@mcp.tool()
def read_audit_log(db_path: str, limit: int = 50, txn_id: int = 0, initials: str = "",
                   since: str = "", action: str = "") -> dict:
    """The audit log, newest first: who did what, through which door.
    Filter by one transaction (txn_id), one user (initials), on/after a date
    (since, YYYY-MM-DD), or one action (post, memo, edit, recode, move, delete,
    post-batch, delete-batch, delete-aje, account, lock, lock-accept, pin, user,
    delete-report, unlink-total, delete-total, restore, start). 'account' = one
    row per field changed on an account (description, number, GIFI, lead sheet,
    normal balance, related company), before and after in the summary.
    Also txn_authors on a single entry: get_transaction shows them."""
    _init(db_path)
    rows = models.get_audit(limit=limit, txn_id=txn_id or None, initials=initials or None,
                            since=since or None, action=action or None)
    return {"rows": [_audit_out(r) for r in rows], "count": len(rows)}


def _pin_sign(account_id):
    a = models.get_account(account_id)
    return 1 if not a or a["normal_balance"] == "D" else -1


def _pin_out(p):
    """A pin in get_ledger's sign (credit-normal accounts read positive), so
    pinned_cents compares directly with get_ledger's running_balance_cents."""
    s = _pin_sign(p["account_id"])
    flip = lambda c: None if c is None else c * s
    return {"pin_id": p["id"], "account": p["account"], "line_id": p["line_id"],
            "date": p["date"], "description": p["description"],
            "pinned_cents": flip(p["pinned"]), "current_cents": flip(p["current"]),
            "diff_cents": flip(p["diff"]), "status": p["status"], "note": p["memo"]}


@mcp.tool()
def pin_balance(db_path: str, line_id: int, balance: str = "", note: str = "") -> dict:
    """Pin the running balance at one ledger line: a sticky note saying what the
    balance there should be. Posts nothing.

    line_id comes from get_ledger. balance is in get_ledger's sign: the
    running_balance it shows on that line (a credit-normal account reads
    positive); blank = take the running balance as it stands now. note is free text (which statement, say).
    Pinning a line that already has a pin updates it.

    Use it as you key: pin each statement's closing balance at the last entry of
    that statement. Anything that later changes the history up to that line
    (yours or anyone's) turns the pin 'off' — list_pins(only_off=True) is the
    one-call check that past figures still stand."""
    _init(db_path)
    amount = None
    if (balance or "").strip():
        with models.get_db() as db:
            ln = db.execute("SELECT account_id FROM lines WHERE id=?", (line_id,)).fetchone()
        if not ln:
            raise ValueError(f"No line {line_id}. Read get_ledger for line ids.")
        amount = models.parse_amount(balance) * _pin_sign(ln["account_id"])
    return _pin_out(models.pin_balance(line_id, amount, note if note else None))


@mcp.tool()
def unpin_balance(db_path: str, pin_id: int) -> dict:
    """Remove a pin (pin_id from list_pins or pin_balance)."""
    _init(db_path)
    models.unpin(pin_id)
    return {"removed": pin_id}


@mcp.tool()
def list_pins(db_path: str, account_name: str = "", only_off: bool = False) -> dict:
    """Every pinned balance and whether it still ties. status 'ok' = the running
    balance at that line equals the pin; 'off' = it moved (diff_cents = current -
    pinned); 'gone' = the pinned line was deleted or moved to another account.
    only_off lists just the off and gone ones. Report what is off; do not
    re-pin a figure to make it tie unless the operator says the change was meant."""
    _init(db_path)
    aid = None
    if account_name:
        acct = models.get_account_by_name(account_name)
        if not acct:
            raise ValueError(f"Account not found: {account_name}")
        aid = acct["id"]
    got = models.get_pins(aid, only_off=only_off)
    return {"pins": [_pin_out(p) for p in got],
            "off": sum(1 for p in got if p["status"] != models.PIN_OK)}


@mcp.tool()
def reconcile_lines(db_path: str, line_ids: list[int], statement_tag: str = "",
                    reopen: bool = False, account_name: str = "") -> dict:
    """Mark lines cleared against a statement, or reopen them.

    line_ids come from uncleared_items or get_ledger. statement_tag stamps the
    statement it cleared on (a date, 'FEB-2026', a payment reference) so the
    items group by statement instead of being an undifferentiated tick; leave it
    blank for a plain mark. Pass reopen=True to un-clear.

    WHAT cleared is read off the bank statement — source data. Do not infer a
    line cleared because it looks like it should have.

    account_name (recommended): every line_id must then be a line on that
    account, or nothing is marked — a mistyped id is refused, not applied to
    some other account's line."""
    if not line_ids:
        raise ValueError("No line_ids given. Read uncleared_items first and match to the statement.")
    _init(db_path)
    if account_name:
        acct = models.get_account_by_name(account_name)
        if not acct:
            raise ValueError(f"Account not found: {account_name}")
        models.reconcile_lines(acct["id"], line_ids, statement_tag, reopen)
    else:
        models.batch_reconcile(line_ids, 0 if reopen else (statement_tag.strip() or 1))
    return {
        "reopened" if reopen else "cleared": len(line_ids),
        "line_ids": line_ids,
        "statement_tag": "" if reopen else (statement_tag.strip() or ""),
    }


@mcp.tool()
def delete_import_batch(db_path: str, batch_id: str, confirm: str) -> dict:
    """Remove every transaction in one import, atomically — the undo half of delete-and-redo.

    THE OPERATOR'S CALL, NEVER YOURS. The fix for a bad import is to correct the
    file or the rules, wipe the batch, and import again — but wiping is
    destructive, so a human says which batch and that they mean it. Pass their
    confirmation as `confirm` (must say 'delete'). List the batches first and
    tell them what you matched.

    Refuses on its own if any line in the batch is reconciled or any date is on
    or before the lock — at that point it is no longer just an import."""
    if 'delete' not in (confirm or '').lower():
        raise ValueError(
            "delete_import_batch needs the operator's confirmation — pass "
            "confirm='delete this batch'. Show them list_import_batches first "
            "and name the batch you matched (dates, count, account)."
        )
    _init(db_path)
    before = {b["batch_id"]: b for b in models.list_import_batches(limit=50)}
    if batch_id not in before:
        raise ValueError(
            f"No import batch '{batch_id}'. Call list_import_batches and use a "
            f"batch_id from it — do not guess."
        )
    b = before[batch_id]
    models.delete_import_batch(batch_id)
    return {
        "deleted": True,
        "batch_id": batch_id,
        "txn_count_removed": b["txn_count"],
        "date_from": b["date_from"],
        "date_to": b["date_to"],
        "main_account": b["main_account"],
    }


# ═══════════════════════════════════════════════════════════════════
# HELPERS (CSV import)
# ═══════════════════════════════════════════════════════════════════

def _normalize_date(s):
    """Try to normalize a date string to YYYY-MM-DD."""
    return models.normalize_date(s)


# ═══════════════════════════════════════════════════════════════════
# EXPORT / PDF TOOLS
# ═══════════════════════════════════════════════════════════════════

@mcp.tool()
def export_report_pdf(db_path: str, report_name: str, output_path: str,
                      date_from: str = "", date_to: str = "",
                      compare_date_from: str = "", compare_date_to: str = "",
                      hide_zero: bool = False) -> dict:
    """Export a report (BS, IS, etc.) to PDF. Optionally comparative with $chg and %chg."""
    import pdf_reports

    _init(db_path)
    resolved = _check_path(output_path, "output_path")
    report = models.find_report_by_name(report_name)
    if not report:
        raise ValueError(f"Report not found: {report_name}")
    company = models.get_meta("company_name", "My Books")

    items = models.get_report_items(report["id"])
    all_items = models.get_all_report_items()

    df = _normalize_date(date_from) if date_from else None
    dt = _normalize_date(date_to) if date_to else None

    # Current period column
    cur_data = models.compute_report_column(
        report["id"], date_from=df, date_to=dt,
        _display_items=items, _all_items=all_items)

    columns = [{"type": "actual", "label": dt or "Current", "data": cur_data}]

    # Comparative column (if requested)
    if compare_date_to:
        cdf = _normalize_date(compare_date_from) if compare_date_from else None
        cdt = _normalize_date(compare_date_to)
        prior_data = models.compute_report_column(
            report["id"], date_from=cdf, date_to=cdt,
            _display_items=items, _all_items=all_items)
        # Current year furthest LEFT, prior beside it — the order the screen
        # uses and the order the year-end package prints. This used to insert
        # the prior year in front, so the same books read one way on screen and
        # the other way in a PDF.
        columns.append({"type": "actual", "label": cdt, "data": prior_data})

        # $chg column
        change_data = []
        for j in range(len(prior_data)):
            item_p, bal_p = prior_data[j]
            _, bal_c = cur_data[j] if j < len(cur_data) else (None, 0)
            change_data.append((item_p, bal_c - bal_p))
        columns.append({"type": "change", "label": "$ chg", "data": change_data})

        # %chg column
        pct_data = []
        for j in range(len(prior_data)):
            item_p, bal_p = prior_data[j]
            _, bal_c = cur_data[j] if j < len(cur_data) else (None, 0)
            if bal_p != 0:
                pct = round((bal_c - bal_p) * 10000 / abs(bal_p))
            else:
                pct = 0
            pct_data.append((item_p, pct))
        columns.append({"type": "pct_change", "label": "% chg", "data": pct_data})

    # Build rows
    base_items = columns[0]["data"]
    rows = []
    for idx, (item, _) in enumerate(base_items):
        bals = []
        for col in columns:
            if col.get("data") and idx < len(col["data"]):
                bals.append(col["data"][idx][1])
            else:
                bals.append(0)
        if hide_zero and item.get("item_type") in ("account",) and all(b == 0 for b in bals):
            continue
        rows.append((item, bals))

    col_labels = [c["label"] for c in columns]
    col_types = [c["type"] for c in columns]

    pdf_bytes = pdf_reports.report_pdf(company, report_name, col_labels, col_types, rows, hide_zero)
    os.makedirs(os.path.dirname(resolved) or ".", exist_ok=True)
    with open(resolved, "wb") as f:
        f.write(pdf_bytes)

    return {
        "output_path": resolved,
        "bytes": len(pdf_bytes),
        "rows": len(rows),
        "columns": col_labels,
    }


@mcp.tool()
def export_gl_pdf(db_path: str, output_path: str,
                  date_from: str = "", date_to: str = "",
                  dr_cr_filter: str = "all") -> dict:
    """Export the full General Ledger to PDF (BS -> TRX -> IS with in-place
    Subledger Control summaries and automatic trailing Subledger GL Schedules)."""
    import pdf_reports

    _init(db_path)
    resolved = _check_path(output_path, "output_path")
    company = models.get_meta("company_name", "My Books")

    accounts, subledgers, bs_ids = pdf_reports.build_gl_plan()

    df = _normalize_date(date_from) if date_from else ""
    dt = _normalize_date(date_to) if date_to else ""

    pdf_bytes = pdf_reports.gl_pdf(company, accounts, bs_ids, df, dt, dr_cr_filter,
                                   subledgers=subledgers)
    os.makedirs(os.path.dirname(resolved) or ".", exist_ok=True)
    with open(resolved, "wb") as f:
        f.write(pdf_bytes)

    return {
        "output_path": resolved,
        "bytes": len(pdf_bytes),
        "accounts": len(accounts),
        "subledgers": [s["schedule_label"] for s in subledgers],
    }


@mcp.tool()
def export_aje_pdf(db_path: str, account_name: str, output_path: str,
                   date_from: str = "", date_to: str = "") -> dict:
    """Export an Adjusting Journal Entry report for one account to PDF."""
    import pdf_reports

    _init(db_path)
    resolved = _check_path(output_path, "output_path")
    company = models.get_meta("company_name", "My Books")

    acct = models.get_account_by_name(account_name)
    if not acct:
        raise ValueError(f"Account not found: {account_name}")

    df = _normalize_date(date_from) if date_from else ""
    dt = _normalize_date(date_to) if date_to else ""

    pdf_bytes = pdf_reports.aje_pdf(company, acct["id"], acct["name"],
                                    acct["description"] or "", df, dt)
    os.makedirs(os.path.dirname(resolved) or ".", exist_ok=True)
    with open(resolved, "wb") as f:
        f.write(pdf_bytes)

    return {
        "output_path": resolved,
        "bytes": len(pdf_bytes),
        "account": acct["name"],
    }






@mcp.tool()
def import_aje(db_path: str, file_path: str, ref_prefix: str,
               journal_account: str = "", ye_date: str = "") -> dict:
    """Import adjusting journal entries from a native AJE export file.

    Supports native formats (QuickBooks IIF `.iif`, Venice/MYOB `.txt` / `.ven`)
    directly and locally via parse_csw_aje() — no external API calls. For PDF,
    image, or Excel AJE schedules, have your AI agent read the document locally
    and post via post_aje / post_transaction.

    Auto-matches CaseWare account names to GridTRX accounts. (Retained earnings is
    computed off-book — there is no roll to undo/redo; AJEs just post.)

    file_path: path to the native AJE file (.iif, .txt, .ven).
    ref_prefix: reference prefix for posted transactions (e.g. 'AJE').
    journal_account: account name for journal routing (defaults to ref_prefix).
    ye_date: accepted for compatibility; optional.
    """
    _init(db_path)

    resolved = _check_path(file_path, "file_path")

    jrnl = journal_account.strip() if journal_account.strip() else None
    yed = _normalize_date(ye_date) if ye_date.strip() else None

    result = models.process_aje_file(resolved, ref_prefix, jrnl, yed)
    return result


# ═══════════════════════════════════════════════════════════════════
# INVOICING TOOLS (posted AR entry -> PDF + handoff)
# ═══════════════════════════════════════════════════════════════════

@mcp.tool()
def get_contact(db_path: str, account_name: str) -> dict:
    """Get billing contact details (name, email, address, terms, default pay_url)
    for a customer/vendor account (e.g. AR.ACME)."""
    _init(db_path)
    return models.get_contact(account_name)


@mcp.tool()
def set_contact(
    db_path: str,
    account_name: str,
    name: Optional[str] = None,
    email: Optional[str] = None,
    address: Optional[str] = None,
    terms_days: Optional[str] = None,
    pay_url: Optional[str] = None,
) -> dict:
    """Save billing contact details on a posting account (e.g. AR.ACME).
    Omitted/None fields stay unchanged. Pass terms_days='' to inherit the
    company default."""
    _init(db_path)
    return models.set_contact(
        account_name,
        name=name,
        email=email,
        address=address,
        terms_days=terms_days,
        pay_url=pay_url,
    )


@mcp.tool()
def set_invoice_settings(
    db_path: str,
    address: Optional[str] = None,
    email: Optional[str] = None,
    tax_number: Optional[str] = None,
    pay_url: Optional[str] = None,
    payment_note: Optional[str] = None,
    terms_days: Optional[int] = None,
    currency: Optional[str] = None,
) -> dict:
    """Set company-level invoice header and payment defaults (stored in meta).
    Omitted/None fields stay unchanged. Call with no optional args to read."""
    _init(db_path)
    if all(v is None for v in (address, email, tax_number, pay_url,
                               payment_note, terms_days, currency)):
        return models.get_invoice_settings()
    return models.set_invoice_settings(
        address=address,
        email=email,
        tax_number=tax_number,
        pay_url=pay_url,
        payment_note=payment_note,
        terms_days=terms_days,
        currency=currency,
    )


@mcp.tool()
def generate_invoice(
    db_path: str,
    txn_id: int,
    pay_url: str = "",
    output_path: str = "",
    due_date: str = "",
    note: str = "",
    customer_account: str = "",
) -> dict:
    """Render a posted AR transaction to a clean PDF invoice and return a
    structured handoff payload (including email_draft: to/subject/body and
    pdf_path) for analog attachment or agent delivery via Gmail/Outlook MCP.

    Recommended agent workflow for online payment links:
      1. Post the AR transaction in GridTRX (GridTRX assigns invoice # and tax).
      2. (Optional) Create a payment link via the user's Stripe/PayPal MCP for
         total_cents + invoice_number, getting pay_url.
      3. Call generate_invoice(..., pay_url=pay_url) to stamp the PDF with a
         clickable Pay Online box and get pdf_path + email_draft.
      4. Send or draft the email via the user's Gmail/Outlook MCP (or attach
         pdf_path manually).
    """
    import pdf_reports

    _init(db_path)
    inv = models.build_invoice_data(
        txn_id,
        pay_url=pay_url or None,
        due_date=due_date or None,
        note=note or None,
        customer_account=customer_account or None,
    )
    target = output_path.strip() if output_path and output_path.strip() else models.default_invoice_path(inv["invoice_number"])
    resolved = _check_path(target, "output_path")
    pdf_bytes = pdf_reports.invoice_pdf(inv)
    os.makedirs(os.path.dirname(resolved) or ".", exist_ok=True)
    with open(resolved, "wb") as f:
        f.write(pdf_bytes)
    return {
        **inv,
        "pdf_path": resolved,
        "bytes": len(pdf_bytes),
    }


@mcp.tool()
def create_invoice(
    db_path: str,
    items: list[dict],
    customer_account: str = "",
    new_customer_name: str = "",
    new_customer_email: str = "",
    new_customer_address: str = "",
    date: str = "",
    reference: str = "",
    pay_url: str = "",
    due_date: str = "",
    note: str = "",
    output_path: str = "",
) -> dict:
    """Create and post a balanced AR customer invoice AND render its PDF in one
    call. Either pass customer_account (e.g. 'AR.ACME') or new_customer_name
    (auto-creates AR.<CODE> on the AR subledger + saves billing contact).

    items: list of dicts with description, amount_cents (pre-tax integer cents),
      optional account (default 'REV.SVC'), optional tax_code (e.g. 'G5', 'TX').
    Tax is calculated tax-exclusively and posted to the tax code's collected_account.
    Returns invoice data, pdf_path, bytes, and email_draft for agent delivery.
    """
    import pdf_reports

    _init(db_path)
    explicit_out = _check_path(output_path.strip(), "output_path") if (output_path and output_path.strip()) else None
    inv = models.create_invoice(
        customer_account=customer_account or None,
        new_customer_name=new_customer_name or None,
        new_customer_email=new_customer_email or None,
        new_customer_address=new_customer_address or None,
        date_str=date or None,
        items=items,
        reference=reference or None,
        pay_url=pay_url or None,
        due_date=due_date or None,
        note=note or None,
    )
    resolved = explicit_out or _check_path(models.default_invoice_path(inv["invoice_number"]), "output_path")
    pdf_bytes = pdf_reports.invoice_pdf(inv)
    os.makedirs(os.path.dirname(resolved) or ".", exist_ok=True)
    with open(resolved, "wb") as f:
        f.write(pdf_bytes)
    return {
        **inv,
        "pdf_path": resolved,
        "bytes": len(pdf_bytes),
    }


if __name__ == "__main__":
    # stdout is the agent's channel, so any package warning goes to stderr.
    _pw = models.parts_warning()
    if _pw:
        print(f"GridTRX: {_pw}", file=sys.stderr)
    mcp.run()
