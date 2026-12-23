---
name: gridtrx
description: Double-entry, full-cycle accounting suite built for AI agents. Converts bank CSVs, OFX, and QBO files into balanced, auditable books — balance sheet, income statement, general ledger, trial balance. All data stays in a single local SQLite file.
homepage: https://github.com/737999/GridTRX
requires_tools:
  - exec
  - read
  - write
requires_env:
  - GRIDTRX_WORKSPACE
---

# Skill: GridTRX Accounting

## What it does

Use this skill when the user asks you to "do the books," "categorize expenses," "import bank transactions," "run a balance sheet," or any bookkeeping task. GridTRX is a full-cycle double-entry accounting engine. You prompt in plain English, and the agent completes the books correctly. Every transaction balances. Every amount is deterministic. All data is local — no cloud services, no external APIs.

GridTRX produces a full set of auditable books: balance sheet, income statement, general ledger, trial balance, adjusting journal entries, and a perpetual retained-earnings statement. Reports are exportable to CSV and PDF for any time period.

## Architecture

GridTRX has three interfaces to the same engine (`models.py` → `books.db`):

1. **MCP Server (preferred for agents)** — Structured JSON tools. 97 tools wrapping `models.py` directly. No text parsing, typed parameters, deterministic output.
2. **CLI (fallback for agents, power users)** — One-shot shell commands via `python cli.py`. Zero dependencies beyond Python 3.7+ standard library. Any terminal-based agent can drive it via subprocess.
3. **Browser UI (for humans)** — Flask web interface at `localhost:5000` via `python run.py`. Ledger browsing, report viewer with drill-down, comparative reports up to 13 columns, bank import with rule preview, reconciliation marking, dark mode.

All three hit the same `models.py` data layer. Nothing is out of sync. Use MCP when available. Fall back to CLI otherwise. The browser UI is for human review.

**Driving the CLI as an agent:**
- `--json` on any read command (check, info, state, tb, balance, ledger, accounts, search, rules, reports, taxcodes, reconcile, openings, lock, imports, leadsheet, gifi) prints the answer as JSON: amounts in integer cents, + debit / - credit. Never parse the tables.
- `state --json` first: year-end, ceiling, lock, openings, suspense, uncleared lines, last import, and what `check` says is wrong, in one call.
- `postbatch --file entries.json` (or stdin) posts many entries as one all-or-nothing batch; never loop `post`.
- `new <folder> "Name"` works in one shot: `python cli.py new <folder> "Name" 12-31 --type services`.
- Exit status contract:

| Exit | Means | What to do |
|---|---|---|
| 0 | Done (or the `--dry-run` passed) | Carry on |
| 1 | Refused. For importcsv / importofx / importgl, postbatch, restore, unimport, gifi load, reconcile clear, openings: NOTHING changed | Read the reason (with `--json`: `"refused"`), fix the input, run it again |
| 1 | `pins --off` only: a pinned balance no longer ties (nothing was changed) | Read the list; find what moved the history ahead of that pin |

  There is no "partly done" exit: every multi-row door is all or nothing.
- Browser-only (the operator's, not an agent's): see "Doors an agent does not have" in ai.txt. Hand back as soon as a job needs one, not at the end.

### Prerequisites

Install dependencies before first use (one-time setup):

```bash
pip install -r requirements.txt
```

Or install only what you run: `pip install mcp` (MCP server), `pip install flask` (browser UI), `pip install reportlab pypdf` (PDF output), `pip install openpyxl xlrd` (Excel imports). The CLI has no dependencies beyond the Python 3.9+ standard library.

**No packages are installed at runtime.** All dependencies must be pre-installed.

### MCP Setup

Add to the agent's MCP config with `GRIDTRX_WORKSPACE` set to the user's client folder:
```json
{
  "command": "python",
  "args": ["/path/to/mcp_server.py"],
  "env": {"GRIDTRX_WORKSPACE": "/path/to/clients"}
}
```

Name the agent with `GRID_AGENT` in the same `env` block (e.g. `"GRID_AGENT": "Claude"`): every change it makes is stamped with that name's initials in the audit log. Without it the agent is stamped `AI`. An agent is ALWAYS an agent: a name whose initials belong to a person in the books (e.g. "Jane Doe" when JD exists) is refused, and nothing is posted.

`GRIDTRX_WORKSPACE` is mandatory — the MCP server will refuse to start without it. Any `db_path` outside the workspace is rejected at runtime. Every MCP tool takes `db_path` as its first parameter, which must resolve to a `books.db` file inside the workspace.

### CLI Usage

```
GRIDTRX_WORKSPACE=/path/to/clients python cli.py /path/to/clients/acme/books.db <command>
```

Runs one command, prints plain text to stdout, exits. When `GRIDTRX_WORKSPACE` is set, the CLI enforces the same workspace boundary as the MCP server — paths outside the workspace are rejected.

## Inputs needed

- The absolute path to the client's books (`books.db` file or its parent folder).
- The absolute path to the bank file (`.csv`, `.ofx`, or `.qbo`).
- The bank account name to post against (typically `BANK.CHQ` for chequing).

## Core concepts

- **Double-entry:** Every transaction is a balanced zero-sum entry. Debits = Credits. Always.
- **Sign convention:** Positive = Debit. Parentheses `(1,500.00)` = Credit. `—` = Zero.
- **Amounts:** Stored as integer cents internally. Displayed as dollars with two decimals.
- **Account names:** Case-insensitive, UPPER by convention. Common prefixes: `BANK.` `EX.` `REV.` `AR.` `AP.` `GST.` `RE.` `SHL.` — When importing a trial balance or creating accounts, ALWAYS use GridTRX naming. Never use numeric account codes. If the source data has numeric codes (1010, 5800, etc.), ignore the codes and map by description to the nearest GridTRX account name. If no match exists, create the account using the `EX.` or `REV.` prefix convention. Always call `list_accounts` first before creating anything.
- **Code vs plain name:** The account name above is a CODE for the operator. Every posting account also needs a plain-English description ("Office Rent") because that is what client statements print; they never print the code, and an account with no description prints blank (`check_books` flags it once it has postings). A total may stay unnamed: it prints as a number under a rule.
- **GIFI codes:** every real account gets the CRA GIFI code the T2 files it on, at creation (`addaccount ... --gifi 8910` / `add_account(gifi_code=...)`). **If the prior-year T2 is available, use its code for each account** (`gifi load map.csv` / `load_gifi_map`) and don't second-guess it. Otherwise pick from the CRA list (`gifi find rent` / `list_gifi_codes`): exact item, else the block's generic; if unsure leave it blank and ask the user, never guess. Totals take no code. Posting is never blocked, but `check_books` lists uncoded accounts with balances and the GIFI export refuses until they are coded.
- **Intercompany:** one account per related company, both directions, described "Due to (from) <Company>", coded as a pair (`gifi IC.X 1403 --else 2860`; a debit files as the asset, a credit as the liability). Link it to the matching account in the related company's books (`interco link IC.X <their ID> <their account>`); `interco` and `check_books` then show whether the two agree, equal and opposite, with the reconciling items.
- **EX.SUSP (Suspense):** Where unrecognized transactions land. This is the triage queue. Tell the AI what the suspense items are and it will clear them. Or clear them yourself through the GUI.
- **Import rules:** Keyword → account mappings. Case-insensitive match, highest priority wins. Optional tax code splits the amount into net + tax automatically.
- **Lock date:** Prevents changes to closed periods. Check before importing historical data.
- **Architecture:** Each client is one SQLite file. Copy it, back it up, email it. One data layer (`models.py`) — CLI, MCP server, and browser UI all call the same functions.

## Workflow

### Step 1: Initialize (if no books exist)

**MCP:** `create_books(db_path, company_name, business_type, fiscal_year_end)` (`business_type` = `'services'`, `'retail'`, or `'construction'`).
**CLI:** `python cli.py new /path/to/folder "Company Name" 12-31 --type services`

This creates `books.db` with a full chart of accounts (~60 posting accounts), four reports (BS, IS, AJE, TRX), sample import rules, and four tax codes. **Always use starter books as the base** — they include the critical perpetual retained earnings chain (IS → NI → RE on the BS, with `RE.OB` holding opening retained earnings; `RE.OPEN`/`RE.CLOSE` are computed Statement-of-RE display lines). Never build reports from scratch without this chain. The fiscal year end is set to the most recent one that has PASSED — the year-end being worked on — and posting stops there until you open the next (`set_fiscal_settings(ceiling_mode='next')`).

After setup, run `validate` to confirm the report chain is intact:
**CLI:** `python cli.py /path/to/books.db validate`

### Step 1b: Import Prior-Year Balances (Existing Business)

For existing businesses, you need the prior-year trial balance to set up opening balances AND prior-year comparatives. Source data (in priority order):

1. Formal prior-year trial balance (best — complete, balanced)
2. PY balance sheet + income statement (from financial statements)
3. Tax return schedules (CRA S100/S125, US Form 1120, etc.)
4. Accountant's working papers

**IMPORTANT:** Post **both** balance sheet AND income statement accounts. If you only post BS accounts, your PY comparative on the IS will be blank.

**Process:**

1. Create starter books (Step 1 above).
2. Post the whole conversion with **one call** — `post_opening_balances`. It creates
   `TRX.OPEN` on the TRX report, posts a 2-line entry per account against it (same date,
   reference `OPEN`), computes retained earnings as the residual and posts it to `RE.OB`,
   and leaves `TRX.OPEN` at 0.00. Atomic: a bad row posts nothing.

   ```
   post_opening_balances(db_path, "2024-12-31", [
       {"account": "BANK.CHQ", "description": "Chequing", "amount": "33268.00"},
       {"account": "AP",       "description": "Payables", "amount": "(1000.00)"},
       {"account": "REV",      "description": "Sales",    "amount": "(84000.00)"},
   ], expected_retained_earnings="35065.00")
   ```

   `amount` is a dollar string signed the way Grid displays: plain = **debit**,
   `(1000.00)` or `-1000.00` = **credit**. One row per line of the PY trial balance.

3. **Never pass retained earnings.** It is computed and posted for you. `RE`, `RE.OB`,
   `RE.OPEN`, `RE.CLOSE` and `EX.SUSP` are refused, as is any account not in the chart
   (add it first). Never park a conversion in `EX.SUSP` and clear it down.

4. Pass `expected_retained_earnings` whenever the prior-year statements are to hand — the
   post then **refuses** unless the computed residual ties to it. That is the check that
   catches a transposed or missing figure.

5. Which RE figure comes out depends on what you posted:
   - **Balance sheet only** → retained earnings **brought forward** (closing RE).
   - **Full TB including IS accounts** → retained earnings at the **start** of that year
     (T2 line 3660, *not* 3600); PY net income reaches closing RE through the IS chain on
     its own. Post the full TB when you want a prior-year comparative on the IS, and post
     `DIVPAID` (line 3701) too if dividends were paid.

6. Check with `opening_balances_status(db_path)`. Wrong? `delete_opening_balances(db_path)`
   and post it again — Grid does not adjust a bad conversion, it redoes it. `TRX.OPEN` lives
   on the TRX report; open it to see every opening balance that was loaded.

7. Proceed to Step 2 (import current-year bank data).

Humans do exactly the same thing through the browser: Grid notices a set of books with
nothing posted and offers **Enter opening balances**, which opens a 25-line grid over the
TRX ledger with the retained-earnings figure computed live at the bottom. Same model code,
same guards, same atomic batch.

### Step 2: Import data

#### Bulk import decision rule

| Data source | Tool | Notes |
|---|---|---|
| Bank CSV (3-col: Date, Description, Amount) | `import_csv` | Rule-based categorization, unmatched → EX.SUSP. Needs the statement's closing balance (`expect`) |
| Bank OFX/QBO | `import_ofx` | Rule-based categorization, FITID dedup. Needs `expect` |
| GL export / system conversion (4-col: Date, Description, Amount, CrossAccount) | `import_gl` | Cross-account specified per row, no rules needed. `expect` optional |
| CaseWare AJE (IIF or Venice) | `import_aje` | Routes through journal account |
| Single manual entry | `post_transaction` | One at a time only |

Never call `post_transaction` in a loop to import bank data. Use the appropriate bulk tool. For many hand-made entries (an agent's journal, a reclass list) use `post_batch` (CLI `postbatch`): one batch, all or nothing.

#### Bank CSV / OFX import

**Every import is ALL OR NOTHING, and the bank tie is the gate.** The whole
file is worked out first: one row that cannot post (bad date, locked or past
year-end, a missing account or tax account) refuses the WHOLE file and names every
bad row. Nothing is posted. Then the file posts as ONE batch, and the account's
balance at the file's last date must equal the statement's closing balance before
anything is committed. If it does not tie, nothing is posted, and the rows that
match something already in the books (same date, description and amount) are
listed. That is how a duplicate shows up. Take them out of the file and run it
again. Never post around a tie that fails.

**MCP (preferred):**
- CSV: `import_csv(db_path, csv_path, "BANK.CHQ", expect="12,345.67")`
- OFX/QBO: `import_ofx(db_path, ofx_path, "BANK.CHQ", expect="12,345.67")`
- No statement behind the file: `no_expect=True` instead (say so to the user).
- `dry_run=True`: everything, tie included, then nothing posted.

**CLI:**
- `python cli.py /path/to/books.db importcsv /path/to/file.csv BANK.CHQ --expect 12,345.67`
- `python cli.py /path/to/books.db importofx /path/to/file.qbo BANK.CHQ --expect 12,345.67`
- `--no-expect` · `--as-of <date>` (statement closes after the last row) · `--dry-run` · `--json`
- Exit 0 = posted (or the dry run passed). Exit 1 = refused, NOTHING changed.

`expect` is the closing balance as the statement shows it: money in the bank is
positive; a credit card's balance owing is positive too (a card account is
credit-normal). **CSV format:** Date, Description, Amount (deposits positive) or a
multi-column bank export. Header optional. Check the summary: `posted`, `batch`,
`to_suspense`, `tied`.

#### General ledger import (system conversion)

**MCP:** `import_gl(db_path, csv_path, "BANK.CHQ")` · **CLI:** `importgl <file> <account> --no-expect` (or `--expect`). All or nothing, one batch.

**CSV format required:** 4 columns — Date, Description, Amount, CrossAccount. Positive = debit to the primary account, negative = credit. All cross-accounts must already exist in the chart of accounts. No import rules are applied — the cross-account column is used directly.

Use this when converting from another accounting system (QuickBooks GL, Sage, etc.) where every transaction already has its cross-account known. Prepare one CSV per primary account (bank, credit card, etc.) per fiscal year.

#### CaseWare AJE import

- MCP: `import_aje(db_path, file_path, ref_prefix)`
- CLI: `python cli.py /path/to/books.db importaje /path/to/aje_export.iif 25AJE`
- Supports native QuickBooks IIF (`.iif`) and Venice/MYOB text (`.txt`, `.ven`) formats directly and locally with zero external API calls. For PDF, image, or Excel AJE schedules, read the document yourself and post via `post_aje` or `post_transaction`.

### Step 3: Audit suspense

**MCP:** `get_ledger(db_path, "EX.SUSP")`
**CLI:** `python cli.py /path/to/books.db ledger EX.SUSP`

Every entry here is an unrecognized transaction. Note the description and transaction ID for each.

### Step 4: Resolve suspense with the user

Present each suspense item to the user. Ask: *"What category is this?"*

Do NOT guess. If the description is ambiguous (e.g., "AMAZON", "BEST BUY", "TRANSFER"), ask the user for business context before categorizing.

Once the user answers, add a rule so future imports are automatic:

**MCP:** `add_rule(db_path, "AMAZON", "EX.OFFICE", "G5", 0)`
**CLI:** `python cli.py /path/to/books.db addrule AMAZON EX.OFFICE G5 0`

Tax code is optional. Common codes: `G5` (GST 5%), `H13` (HST 13%), `H15` (HST 15%), `E` (exempt).

### Step 5: Remove the import and run it again

Once the rules are in, take the whole import out and import the file again, so
every row goes through the new rules (the same delete-and-redo as the browser):

**MCP:** `delete_import_batch(db_path, batch_id, confirm)`, then `import_csv(...)` / `import_ofx(...)` again with the same `expect`.
**CLI:** `python cli.py /path/to/books.db unimport <batch>`, then re-run the import (`imports` lists batches).

Do NOT delete only the suspense rows and re-run the file: the other rows would
post twice, and the tie refuses that. For one or two rows, `reclassify_suspense`
(CLI `recode`) moves a suspense row to its account without a re-import.

Repeat Steps 3-5 until suspense is empty.

### Step 6: Verify and report

**MCP:**
- `trial_balance(db_path)` — debits must equal credits
- `generate_report(db_path, "BS")` — Balance Sheet
- `generate_report(db_path, "IS")` — Income Statement

**CLI:**
- `python cli.py /path/to/books.db tb`
- `python cli.py /path/to/books.db report BS`
- `python cli.py /path/to/books.db report IS`

### Step 7: Moving into the next fiscal year

There is **no year-end close and no rollforward** — retained earnings is perpetual and the IS
Opening/Closing RE lines (`RE.OPEN`/`RE.CLOSE`) are computed automatically as the perpetual RE
balance at the period start/end. To move into the next year:

1. (Optional) Lock the finished year: set `lock_date` to the fiscal year-end so it can't be edited.
2. Move the working year-end forward: `set_fiscal_settings(working_year_end=...)` so post-YE
   dates can be posted.

Opening retained earnings for the new year is simply the perpetual RE as of the prior year-end,
re-derived on every report — no journal entry. Then repeat from Step 2 for the next fiscal year.
Prior-period adjustments are ordinary dated postings; they re-derive opening and closing RE on their own.

## Multi-year backfill protocol

When importing multiple fiscal years of historical data (perpetual RE — **no rollforward** between years):

1. **Check the ceiling:** `get_info(db_path)` — note `fy_ceiling`. It must be ≥ your LATEST row date. Set `working_year_end` to the newest year-end you are loading (`set_fiscal_settings`, CLI `fye`, or Options → Global Options) so no rows get blocked. Older years all fall below it.
2. **Prepare per-FY CSVs:** One CSV per primary account per fiscal year, each containing only that FY's date range.
3. **Import oldest → newest:** Use `import_gl` (4-col) or `import_csv`/`import_ofx` for each account, earliest fiscal year first. Every date is ≤ the ceiling, so nothing is skipped. RE accumulates perpetually as you go — opening/closing RE for each year are re-derived automatically.
4. (Optional) **Lock finalized years:** `set_lock_date(db_path, "YYYY-MM-DD")` on each completed prior year so it can't be edited.

**Example (3-year backfill, Dec 31 FY, working year-end already 2024-12-31):**
```
# FY2022
import_gl(db, "fy2022_bank_cdn.csv", "BANK.CDN")
import_gl(db, "fy2022_cc_visa.csv", "CC.VISA")

# FY2023
import_gl(db, "fy2023_bank_cdn.csv", "BANK.CDN")
import_gl(db, "fy2023_cc_visa.csv", "CC.VISA")

# FY2024 — current year, use rules
import_csv(db, "fy2024_bank_cdn.csv", "BANK.CDN")
import_csv(db, "fy2024_cc_visa.csv", "CC.VISA")
```
No rollforward — RE is perpetual and re-derives opening/closing for every year.

## Recovery: Undoing a bad import

If the user uploaded the wrong file or you imported against the wrong account:

1. **Find the batch:** CLI `imports` or MCP `list_import_batches(db_path)`.
2. **Remove it whole:** CLI `unimport <batch>` or MCP `delete_import_batch(db_path, batch_id, confirm)`. Refused (nothing changed) if a line in it is reconciled or dated on/before the lock date.
3. **Re-import** the correct file, with `expect`.

A single stray transaction: `delete_transaction(db_path, txn_id)` or CLI `delete <txn_id>` (`ledger <acct>` shows the id in its Txn column).

## MCP tools reference (selected)

### Read tools
| Tool | Purpose |
|------|---------|
| `list_accounts(db_path, query?)` | List/search chart of accounts |
| `get_balance(db_path, account_name, date_from?, date_to?)` | Single account balance |
| `get_ledger(db_path, account_name, date_from?, date_to?)` | Account ledger with running balance |
| `trial_balance(db_path, as_of_date?)` | Trial balance — all accounts, Dr/Cr columns |
| `generate_report(db_path, report_name, date_from?, date_to?, side?)` | Run a report (BS, IS, AJE, etc.). `side='D'/'C'` gives the FLOWS — debit side of AR = sales by customer, credit side of AP = purchases by supplier |
| `get_transaction(db_path, txn_id)` | Single transaction with all journal lines |
| `search_transactions(db_path, query, limit?)` | Search by description/reference |
| `list_reports(db_path)` | List available reports |
| `list_rules(db_path)` | List import rules |
| `get_info(db_path)` | Company name, fiscal year, lock date |
| `create_books(db_path, company_name, business_type, fiscal_year_end)` | Make a NEW set of books. The only tool that creates one. business_type: services / retail / construction — ASK, it changes the statements |
| `lock_status(db_path)` | Who currently holds these books, if anyone. Opens nothing |
| `restore_backup(db_path, snapshot?, confirm?)` | No snapshot: list them. With one: put it back — the OPERATOR'S call, pass their words as `confirm` (must say 'restore'). The current books are set aside in backups/before-restore-<time>/, never deleted. Never copy a snapshot over books.db yourself |
| `get_state(db_path)` | Where the books stand in ONE call: year-end, ceiling, lock, openings, suspense, uncleared lines, last import, check_books errors/outstanding. Read it before deciding the next move |
| `save_tax_code(db_path, code, rate_percent, paid_account?, collected_account?, description?, auto_create?)` / `delete_tax_code(db_path, code)` | Add or change any sales-tax / VAT / GST code (pass `auto_create=True` to create a new tax liability account on BS automatically) / delete one (refused while a rule uses it) |
| `decline_openings(db_path)` | A brand-new client with no history: no opening balances, so check stops asking |
| `post_batch(db_path, entries, dry_run?)` | Post many entries as ONE batch, all or nothing (entries: date, reference, description, lines [{account, cents}]). Never loop post_transaction |
| `list_procedures(db_path)` | The whole jobs this program can do end to end (YE package, 13-column report) |
| `run_procedure(db_path, name, as_of, output_path, report_name?)` | Run one and write its PDF. `as_of` is REQUIRED — ask the operator which year, never assume the current one |
| `check_books(db_path)` | Is anything WRONG with these books, is anything outstanding. Run it first, and again before reporting work done |
| `reconcile_summary(db_path, account_name)` | Book / cleared / uncleared for one account — the three figures a bank rec turns on |
| `uncleared_items(db_path, account_name, as_of_date?)` | The outstanding list: every line NOT marked reconciled, each with its `line_id` |
| `cleared_items(db_path, account_name, date_from?, date_to?)` | The CLEARED list: every reconciled line with its `line_id` and `tag` (statement date; empty = a plain tick). Feed ids to `reconcile_lines(..., reopen=True)` |
| `list_import_batches(db_path, limit?)` | Recent imports with date span, count and main account — read this BEFORE undoing one |
| `learn_rules_from_history(db_path, source_account?, date_from?, date_to?, min_count?, min_share?, include_weak?)` | Mine posted history for description→account patterns and PROPOSE import rules. Writes nothing. Run it BEFORE importing a new year — it is what turns a fresh CSV into posted books instead of a pile of suspense |

### Write tools
| Tool | Purpose |
|------|---------|
| `post_transaction(db_path, date, description, amount, debit_account, credit_account)` | Post a simple 2-line entry |
| `delete_transaction(db_path, txn_id)` | Delete a transaction (respects lock date) |
| `recode_transaction(db_path, txn_id, from_account, to_account, tax_code?)` | Change the account on ONE line of a posted entry in place: same number, the bank line keeps its reconciliation tick, lock obeyed; a tax code splits the line as gross (refused if the entry already has that tax line) |
| `add_account(db_path, name, normal_balance, description?, report_name, after_account?, total_to?, account_number?, gifi_code?)` | Add a posting account AND place it on a report in one transaction. `after_account` alone inherits that neighbour's total; a placement that rolls into nothing is refused and nothing is created. Give `gifi_code`; without it the account takes its group's code only if the whole group shares one |
| `set_gifi(db_path, account_name, gifi_code, gifi_code_else?)` / `list_gifi_codes(db_path, query)` | Set a posting account's CRA GIFI code, optionally an asset/liability pair (totals refused; must be on the CRA list) / search the list, with each item's generic |
| `set_leadsheet(db_path, account_name, code)` / `chart_classification(db_path)` | Set an account's lead sheet (up to 3 characters, upper-cased; empty clears) / every posting account's lead sheet + GIFI code side by side, grouped by report, with what still needs a code |
| `load_gifi_map(db_path, rows)` | Apply a GIFI map (normally the PY T2's codes) all or nothing: `[account, code(, else)]` per row |
| `interco_link(db_path, account_name, book, their_account)` / `interco_reconcile(db_path, account_name?, as_of?)` | Pair a due to (from) with the related company's account (book = its client ID); check they agree, equal and opposite, with reconciling items |
| `gifi_export(db_path, date_from?, date_to?, output_path?)` | Roll the books up by GIFI for the T2: BS at year-end, IS for the year, RE computed. Refuses while an account with a balance is uncoded, or any suspense account holds money (coded or not). Whole dollars foot as filed, anchored on retained earnings (3849 = book RE rounded once; 3680 = 3849 − 3660 − schedule); plugs in `rounding`: S125 → service charges (8710, else 8715, else 9805), S100 → biggest cash line |
| `add_rule(db_path, keyword, account_name, tax_code?, priority?)` | Add an import rule |
| `delete_rule(db_path, rule_id)` | Delete an import rule |
| `import_csv(db_path, csv_path, bank_account, expect \| no_expect, as_of?, dry_run?)` | Import bank CSV (rule-based). All or nothing; refused unless the bank ties to `expect` |
| `import_ofx(db_path, ofx_path, bank_account, expect \| no_expect, as_of?, dry_run?)` | Import bank OFX/QBO (rule-based), same gate |
| `import_gl(db_path, csv_path, bank_account, expect?, no_expect?, as_of?, dry_run?)` | Import GL CSV (4-col, cross-account per row). All or nothing |
| `import_aje(db_path, file_path, ref_prefix)` | Import CaseWare AJE export (IIF or Venice) |
| `set_lock_date(db_path, lock_date?, reopen_confirm?, accept_reason?)` | Show or set the lock date. Moving it BACK is refused unless `reopen_confirm` carries the operator's go-ahead (must say "reopen"); it is recorded and check_books reports the reopened window. On the re-lock, `accept_reason` (e.g. "24AJE posted") accepts a changed window that was meant; check reads it ok until it changes again |
| `clear_lock(db_path, confirm)` | Clear a leftover books lock. THE OPERATOR'S CALL — refuses without their confirmation |
| `set_fiscal_settings(db_path, working_year_end?, ceiling_mode?, lock_date?, company_name?, reopen_confirm?)` | Set the fiscal dates. Ceiling is derived: `cy` or `next`. Lock back = operator's go-ahead in `reopen_confirm` |
| `new_aje_year(db_path, account_name?, description?)` | Set up a year of adjusting entries (suggests 26AJE / "2026 Adjusting Entries") |
| `post_aje(db_path, journal, description, lines, entry_date?, ref?, replace_ref?)` | Post ONE adjusting entry in the house shape. The only supported way |
| `list_aje_years(db_path)` / `list_aje(db_path, journal)` | The years on file / one year's entries, grouped |
| `delete_aje(db_path, journal, ref)` | Remove one adjustment, every leg of it |
| `move_on_report(db_path, report_name, account_name, after_account)` | Move an account's EXISTING line to sit after another account, rolling into that neighbour's total. Layout only, balances unchanged; refused (nothing changed) for a total, a line with a second total, or a move that breaks the report chain |
| `report_lines(db_path, report_name)` | Every line on a report with its id: heading, rule, blank, account, total, what it rolls into |
| `add_report_line(db_path, report_name, after, text, rule)` | Add a heading, a rule or a blank line after a line (an account or `line:<id>`). Layout only |
| `remove_report_line(db_path, report_name, line_id)` | Remove a heading, rule or blank line. Layout only |
| `edit_report_line(db_path, report_name, line, text)` | Set a line's own text; blank clears it. PDFs print the account's description over it |
| `remove_total(db_path, report_name, total, into, unlink)` | Take a total off a report; what rolled into it rolls into `into`, or (unlink) stops rolling into it, keeping its other totals. Refused for a system total, a double count, a loop, a line left rolling into nothing or a new report-check error |
| `unlink_total(db_path, report_name, line, total)` | Take one total-to link off a line (a total line too); its other totals stay. Refused if it is the line's only total |
| `delete_report(db_path, report_name, unlink, apply)` | Delete a report, its lines and the accounts left on no report (none with postings). unlink also takes off links from other reports into accounts living only on it; with unlink nothing changes unless apply. Refused for BS/IS/TRX/AJE, orphaned postings, or any figure on another report that would change |
| `delete_account(db_path, account_name)` | Remove an EMPTY posting account: its line on every report, then the account (GIFI goes with it). Refused (nothing changed) for any entry in any year, a total or anything totalling to it, a system or AR/AP control account, an import rule or tax code posting to it, or an intercompany link |
| `bulk_report_layout(db_path, report_name, items, after_account?, mode?)` | Batch-place items on a report (accounts, totals, labels, separators) |
| `whoami(db_path)` | Who this server acts as (initials, id, role, door) and the date it cannot write on or before (lock date, or its own edit date) |
| `read_audit_log(db_path, limit?, txn_id?, initials?, since?, action?)` / `list_users(db_path)` | Who did what, newest first (`action='account'`: each change to an account's description, number, GIFI, lead sheet, normal balance or related-company link, before and after); everyone who has worked in the books. Read-only: only a person changes users, in the browser. `get_transaction` also carries `authors` (posted by / last changed by) |
| `pin_balance(db_path, line_id, balance?, note?)` | Pin the running balance at a line (get_ledger's sign; blank = as it stands now). A sticky note: posts nothing. Pin each statement's closing balance at its last entry as you key |
| `list_pins(db_path, account_name?, only_off?)` / `unpin_balance(db_path, pin_id)` | Every pin with status ok / off (diff_cents = current - pinned) / gone (line deleted). `only_off=True` is the one-call check that past figures still stand. Report what is off; re-pin only when the operator says the change was meant |
| `reconcile_lines(db_path, line_ids, statement_tag?, reopen?, account_name?)` | Mark lines cleared against a statement (tag = statement date or reference), or reopen them. With `account_name`, every id must be a line on that account or nothing is marked |
| `delete_import_batch(db_path, batch_id, confirm)` | Remove one import whole. THE OPERATOR'S CALL — refuses without confirmation, a guessed id, a reconciled line, or the lock date |
| `create_rules_from_history(db_path, accepted, priority?)` | Write the proposals a PERSON approved. Separate call on purpose: finding a pattern is arithmetic, accepting it is judgement |
| `get_contact(db_path, account_name)` / `set_contact(db_path, account_name, ...)` | Read or save customer billing contact details (name, email, address, terms, default `pay_url`) on a posting account |
| `set_invoice_settings(db_path, ...)` | Set (or read, with no optional args) company invoice header, tax #, terms, currency, and default payment URL/note |
| `create_invoice(db_path, items, customer_account?, new_customer_name?, new_customer_email?, new_customer_address?, date?, reference?, pay_url?, due_date?, note?, output_path?)` | Create & post a balanced AR customer invoice (auto-creating `AR.<CODE>` if `new_customer_name` is passed) and render its PDF + `email_draft` in one call |
| `generate_invoice(db_path, txn_id, pay_url?, output_path?, due_date?, note?, customer_account?)` | Render an existing posted AR transaction to a clean PDF invoice (with optional clickable Pay Online box) and return `pdf_path` + structured `email_draft` |

## Guardrails

- **NEVER GUESS CATEGORIES.** If a transaction description is ambiguous, let it go to `EX.SUSP` and ask the user. Do not assume "AMAZON" is office supplies — it could be inventory, personal, or cost of sales.
- **NEVER MODIFY books.db DIRECTLY.** All writes go through `cli.py` commands or MCP tools. Never use file tools to read or write the SQLite database. A direct write also skips the audit log, which is how it would be noticed.
- **SIGN AS YOURSELF.** Set `GRID_AGENT` to your own name. Never a person's name: it is refused. If your edit date or the lock date refuses a change, report it; only a person moves either. Changing your name does not help: the strictest agent edit date holds every agent.
- **STAY IN THE WORKSPACE.** Only operate on `books.db` files within the user's GridTRX workspace. Both the MCP server and CLI enforce this when `GRIDTRX_WORKSPACE` is set — the MCP server will not start without it, and both interfaces reject any path outside the workspace.
- **NO OUTBOUND NETWORK REQUESTS.** GridTRX processes data locally. It does not phone home, call APIs, or transmit data. Do not attempt to "verify" transactions against external services.
- **RESPECT THE POSTING WINDOW.** Before importing, check the lock date and FY ceiling with `get_info()`. You cannot post on or before the lock date, or after the FY ceiling. The ceiling is DERIVED from the working year-end — move that forward, or set `ceiling_mode='next'` to run one year ahead of it. It is never keyed as a free date and never moves behind postings that already exist. No rollforward.
- **PRESERVE RAW OUTPUT.** When presenting financial data to the user, use the exact numbers from GridTRX. Do not round, reformat, or flip signs. Positive = Debit. Parentheses = Credit.
- **TRIAL BALANCE MUST BALANCE.** After any operation, if the trial balance shows unequal debits and credits, something is wrong. Stop and investigate before proceeding.
- **LIMIT EXEC SCOPE.** When using exec, only run `python cli.py` commands against books within the workspace. Do not run arbitrary shell commands, install packages, start background processes, or execute scripts other than `cli.py`. The MCP server is the preferred interface — use CLI only when MCP is unavailable.

## Invoicing (Analog PDF or Agent-Automated)

GridTRX keeps invoicing 100% local with zero stored email passwords or payment API keys. An invoice is a posted AR transaction rendered to PDF with a structured `email_draft` handoff:

- **One-time setup:** Save company header defaults with `set_invoice_settings(db_path, address=..., email=..., tax_number=..., pay_url=..., payment_note=..., terms_days=30, currency=...)` and customer billing details with `set_contact(db_path, "AR.ACME", name=..., email=..., address=...)` (CLI: `invoicesettings`, `contact`).
- **3-step invoice workflow:**
  1. **Post & render in one call (or two):** Call `create_invoice(db_path, items=[...], customer_account="AR.ACME", pay_url=...)` (or pass `new_customer_name` to auto-create the customer AR account + contact). Or post first with `post_transaction` / `post_batch` and render with `generate_invoice(db_path, txn_id, pay_url=...)` (CLI: `invoice <txn_id> [--pay-url URL] --json`). GridTRX owns the invoice number (`reference` / `next_ref`) and tax math.
  2. **(Optional) Dynamic payment link:** If the user has a Stripe/PayPal/Square MCP or CLI connected, create a payment link for `total_cents` and the invoice number, then pass `pay_url` so GridTRX stamps a clickable Pay Online box on the PDF inside `GRIDTRX_WORKSPACE` and returns `{pdf_path, total_formatted, pay_url, email_draft: {to, subject, body}}`.
  3. **Deliver:** Analog users attach `pdf_path` manually (or use the `/invoices` GUI page); automated agents pass `email_draft` + `pdf_path` directly to the user's Gmail or Outlook MCP.
