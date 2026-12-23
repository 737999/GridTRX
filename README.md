# GridTRX

**[Watch the demo: Full accounting cycle in 15 minutes](https://youtu.be/9mmHbgEB3PQ)**

**Built specifically for agent use as a double-entry, full-cycle accounting suite and reporting framework. You prompt in plain english -> agent completes the books correctly.**

GridTRX is a bookkeeping system primarily built for AI agents first, and human accountants second. Feed it a bank statement or an Excel file, and the system produces a full set of auditable books: balance sheet, income statement, general ledger, trial balance. No subscriptions, no cloud, full privacy and security. Full GUI for humans, and CLI for agents.

## Built by a CPA

GridTRX was built by a cross-border tax CPA practitioner who does dual-citizen and international tax returns for a living. Not a developer who read an accounting textbook. A real accountant who got tired of watching the industry bolt chatbots onto QuickBooks and call it AI. The chart of accounts, the import rules, the report structures, and the suspense workflow all comes from doing real client work, not from a product spec.

## What You Get

**Financial Statements**
- Balance Sheet with opening balances, closing balances, $ change, % change
- Income Statement with period comparisons, up to 13 comparative columns
- General Ledger with running balances and cross-account references
- Pinned balances: pin the running balance at any entry (a statement closing balance, say). It shows green while the books agree and red the moment anything earlier changes it, so a fat-fingered date never hides
- Trial Balance — always ties, debits equal credits
- Adjusting Journal Entry report
- Retained Earnings statement (perpetual — computed opening/closing, no year-end close)
- Sales tax reporting
- All reports exportable to CSV and PDF. For any time period. Just ask your agent for the report, and GridTRX can produce it.

**Full Accounting Cycle**
- Import bank data from CSV, OFX, and QBO files with auto-categorization
- customizable import rules match vendors to accounts automatically
- Unrecognized transactions land in Suspense (EX.SUSP) for human review and clearing. Tell the AI what the suspense items are and it will clear them. Or clear them yourself through the GUI.
- Perpetual retained earnings — no year-end close; move forward by advancing the working year-end
- editable lock date enforcement for closed periods.
- Reconciliation tracking
- Sales tax code support (GST, HST with automatic net + tax splitting)
- Lean invoicing: render any posted AR transaction to a clean PDF invoice with a clickable Pay Online link and structured email handoff — zero stored email passwords or payment API keys

**Who Did What**
- Every change is stamped with who made it and through which door: the browser is the person at the machine, the CLI and MCP are agents (named with `GRID_AGENT`, or `AI`). An agent can never sign as a person.
- Audit log: every post, edit (before and after), delete, import batch, AJE, lock change, pin and user change, and every change to an account's description, number, GIFI code, lead sheet, normal balance or related-company link (before and after), append-only, in the books file itself. A restore rewinds the books, never the log.
- Up to 3 people and 3 agents per set of books, each with an edit date that keeps them out of closed periods; the lock date applies to everyone.
- The honest limit: this guards GridTRX's doors, not the file. Anyone who can write the books file directly can go around it. Protecting the file is the operating system's job (run agents as their own user if that matters to you).

**Architecture**
- Each client is one SQLite file. Copy it, back it up. Treat it as what it is — confidential financial records. Don't transmit it over channels the client hasn't approved.
- Amounts stored as integers (cents). No floating-point rounding.
- Every transaction balances. Sum of all lines = 0. Always.
- One data layer (`models.py`) — CLI, MCP server, and browser UI all call the same functions.
- 100% local — no cloud services, no external APIs, no telemetry.

## How It Works

An AI agent operates GridTRX on behalf of a human. The human never touches the software.

```
Human: "Here's my bank statement. Can you do my books?"
  ↓
Agent: Creates books → Imports bank data → Applies rules
  ↓
Agent: "I couldn't categorize 3 transactions. What's the Amazon charge for?"
  ↓
Human: "Office supplies."
  ↓
Agent: Adds rule → Deletes old entry → Re-imports → Trial balance ties
  ↓
Agent: "Books are done. Here's your balance sheet and income statement."
```

No clicking. No menus. No login. Just a conversation.

## No Year-End Close

Most accounting systems make you run a closing ritual: sweep revenue and expenses
into retained earnings, roll the year forward, hope nothing needs restating.
GridTRX has no such step, and this is the one piece of the design worth
explaining in detail — because the usual reaction is that it can't be right.

**There is no retained earnings balance stored anywhere in the file.**

`RE` is not a number GridTRX keeps. It is a node in an accumulator graph,
re-derived from raw postings every time a report is drawn. Every line on every
report can name up to six accumulators it feeds (`total_to_1..6`). Revenue and
expense accounts feed net income; net income and dividends feed `RE`; `RE` is a
total account you cannot post to. Drawing a report pulls raw balances in one
query and iterates that graph to convergence.

The trick is the **date window**, not the arithmetic. The balance sheet is drawn
with no start date — perpetual, since inception. The income statement is drawn
with the fiscal year as its window. Same graph, two windows. So:

```
RE  =  opening b/f  +  Σ(all revenue)  −  Σ(all expenses)  −  Σ(all dividends)
                          ... over every posting in the file, all years
```

Retained earnings is not maintained. It is observed.

**Why closing entries exist at all:** a closing entry converts a flow into a
stock, because in a classical ledger the retained-earnings stock is a number
somebody writes down and keeps. If the stock is derived on read, there is
nothing to convert. Closing entries are a storage workaround from an era when
you couldn't afford to re-sum decades of postings on every screen draw. You can
now.

**Prove it in thirty seconds.** Post an ordinary transaction dated into a closed
prior year, then redraw the statements. Opening retained earnings moves, closing
retained earnings moves, the balance sheet still balances — and you re-ran
nothing. No rollforward, no re-close, no undo. Then run `check_books`, which
asserts the wiring rather than trusting it: that the income chain actually
reaches `RE`, that assets equal liabilities plus equity, and that balance-sheet
RE equals income-statement closing RE. Those last two figures are computed by
independent routes and must agree or the gate fails.

This is also why the model suits agent operation. An agent posts data and never
touches retained earnings. The statements cannot drift out of agreement with the
postings, because they *are* the postings.

**A consequence worth noting:** the engine has no privileged node. It does not
know what equity is — "retained earnings" is one configuration of a generic
accumulator, not a concept welded into the code. The reporting framework is a
directed graph of totals, and the financial statements are one way to wire it.

## Three Interfaces, One Engine

**MCP Server (preferred for agents)** — Structured JSON tools for AI agents. 97 tools wrapping `models.py` directly. No text parsing, typed parameters, deterministic output.

**CLI (fallback for agents, power users)** — One-shot shell commands. Zero dependencies beyond Python 3.7+. Any terminal-based agent can drive it via subprocess. Humans can use it too.

**Browser UI (for humans)** — Flask web interface at `localhost:5000`. Ledger browsing, report viewer with drill-down, comparative reports up to 13 columns, bank import with rule preview, reconciliation marking, dark mode. Same database, same data.

All three hit the same `models.py` data layer. Nothing is out of sync. MCP and CLI enforce a workspace boundary when `GRIDTRX_WORKSPACE` is set.

## Quick Start (Desktop App or Python)

### Option A: 1-Click Desktop App (No Python Needed)

Download the pre-built desktop bundle for Windows (`GridTRX-windows.zip`), macOS (`GridTRX-macos.zip`), or Linux (`GridTRX-linux.tar.gz`) from **GitHub Releases**, unzip it, and launch `GridTRX`.

- Click **Try Demo Books** on the Library screen to explore a sample company with live statements, ledgers, and printable PDF invoices in 5 seconds.
- When creating your own company, choose your sales-tax setup right in the form (**No Sales Tax / US**, **Custom Tax Rate** such as `TX` `8.25%` `SALES.TAX`, or **Canada GST/HST**).
- Create and print customer invoices manually from the **Invoices** tab (`/invoices`) with one-click PDF download and email copy.
- Ready to connect an AI agent? Open **Connect Your AI (Claude Desktop / MCP)** on the Library or Settings screen and click **Copy MCP Config**.

### Option B: Run from Python Source

```bash
pip install -r requirements.txt
```

Or install only the packages for the interfaces you use: `pip install mcp` (MCP server), `pip install flask` (browser UI), `pip install reportlab pypdf` (PDF statements and working-paper tools), `pip install openpyxl xlrd` (Excel bank exports). The CLI has no dependencies beyond the Python 3.9+ standard library. **No packages are installed at runtime.**

### MCP Server (for Claude Desktop / Claude Code)

Add to `claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "gridtrx": {
      "command": "python",
      "args": ["/path/to/mcp_server.py"],
      "env": {"GRIDTRX_WORKSPACE": "/path/to/clients"}
    }
  }
}
```

Set `GRIDTRX_WORKSPACE` to restrict database access to a specific directory. The MCP server rejects any path outside the workspace.

### CLI

```bash
# Create new books
python cli.py
Grid> new ~/clients/acme "Acme Corp"

# Post a transaction
Grid/Acme Corp> post 2025-01-15 "Office supplies" 84.00 EX.OFFICE BANK.CHQ

# Import a bank statement
Grid/Acme Corp> importcsv ~/downloads/jan2025.csv BANK.CHQ --expect 12,345.67

# Import OFX/QBO from your bank (all or nothing; refused unless the bank ties)
Grid/Acme Corp> importofx ~/downloads/jan2025.qbo BANK.CHQ --expect 12,345.67

# Trial balance
Grid/Acme Corp> tb

# Balance sheet
Grid/Acme Corp> report BS

# Income statement for a period
Grid/Acme Corp> report IS 2025-01-01 2025-12-31
```

One-shot mode for agents:

```bash
python cli.py ~/clients/acme tb
python cli.py ~/clients/acme report BS
python cli.py ~/clients/acme importcsv ~/downloads/jan2025.csv BANK.CHQ --expect 12,345.67
```

## CLI Commands

| Command | Description |
|---------|-------------|
| `new <folder> ["Name"] [MM-DD]` | Create new books with full chart of accounts |
| `open <path>` | Open existing books |
| `post <date> <desc> <amt> <dr> <cr>` | Post a 2-line transaction |
| `postx <date> <desc>` | Post a multi-line (compound) transaction |
| `tb [date]` | Trial balance |
| `report <name> [from] [to]` | Run a report (BS, IS, AJE, TRX) |
| `ledger <acct> [from] [to]` | Account ledger with running balance |
| `balance <acct> [from] [to]` | Single account balance |
| `importcsv <file> <acct> --expect <bal>` | Import bank CSV with auto-categorization; all or nothing, must tie |
| `importofx <file> <acct> --expect <bal>` | Import bank OFX/QBO, same gate |
| `imports` / `unimport <batch>` | List import batches / remove one whole |
| `accounts [posting\|total]` | List chart of accounts |
| `find <query>` | Search accounts by name/description |
| `search <query>` | Search transactions by description/reference |
| `rules` | List import rules |
| `addrule <kw> <acct> [tax] [pri]` | Add an import rule |
| `fye [YYYY-MM-DD]` | Show or set the working fiscal year-end |
| `ceiling [cy\|next]` | Show or set the posting ceiling (`cy` or one year ahead) |
| `lock [date]` | Show or set lock date |
| `exportcsv <report> [file]` | Export report to CSV |
| `exporttb [file] [date]` | Export trial balance to CSV |
| `reconcile <acct>` | Reconciliation summary |
| `pin <acct> <txn> [balance\|=] ["note"]` | Pin the running balance at an entry |
| `pins [acct] [--off]` | Every pin and whether it still ties (`--off` exits 1 if any don't) |
| `whoami` / `users` | Who this CLI acts as (`GRID_AGENT`); everyone who has worked in the books |
| `log [n] [--txn id] [--who XX] [--action a]` | The audit log (`--action account`: every account field changed, before and after) |
| `taxcodes` | List tax codes |
| `contact <acct> [--name ... --email ...]` | Show or set customer billing contact details |
| `invoicesettings [--address ... --tax-number ...]` | Show or set company invoice header and payment defaults |
| `invoice <txn_id> [--pay-url U] [--out FILE]` | Render a posted AR transaction to a PDF invoice + email handoff |

Full CLI reference: `python cli.py help`, and `help <command>` for each one.

## MCP Tools (selected; SKILL.md lists them all)

### Read Tools
| Tool | Purpose |
|------|---------|
| `list_accounts(db_path, query?)` | List/search chart of accounts |
| `get_balance(db_path, account_name, date_from?, date_to?)` | Single account balance |
| `get_ledger(db_path, account_name, date_from?, date_to?)` | Account ledger with running balance |
| `trial_balance(db_path, as_of_date?)` | Trial balance — all accounts, Dr/Cr columns |
| `generate_report(db_path, report_name, date_from?, date_to?)` | Run a report (BS, IS, AJE, etc.) |
| `get_transaction(db_path, txn_id)` | Single transaction with all journal lines |
| `search_transactions(db_path, query, limit?)` | Search by description/reference |
| `list_reports(db_path)` | List available reports |
| `list_rules(db_path)` | List import rules |
| `get_info(db_path)` | Company name, fiscal year, lock date |

### Write Tools
| Tool | Purpose |
|------|---------|
| `post_transaction(db_path, date, description, amount, debit_account, credit_account)` | Post a simple 2-line entry |
| `delete_transaction(db_path, txn_id)` | Delete a transaction (respects lock date) |
| `add_account(db_path, name, normal_balance, description?)` | Add a posting account |
| `add_rule(db_path, keyword, account_name, tax_code?, priority?)` | Add an import rule |
| `delete_rule(db_path, rule_id)` | Delete an import rule |
| `import_csv(db_path, csv_path, bank_account, expect)` | Import bank CSV (all or nothing; must tie to `expect`) |
| `import_ofx(db_path, ofx_path, bank_account, expect)` | Import bank OFX/QBO (same gate) |
| `set_lock_date(db_path, lock_date?)` | Show or set the lock date |
| `add_to_report(db_path, report_name, account_name, ...)` | Place one account on a report |
| `bulk_report_layout(db_path, report_name, items, ...)` | Batch-place items on a report |
| `get_contact` / `set_contact(db_path, account_name, ...)` | Read or save customer billing contact (name, email, address, terms, pay URL) |
| `set_invoice_settings(db_path, ...)` | Set company invoice header, tax #, default payment URL/note |
| `create_invoice(db_path, items, customer_account?, new_customer_name?, ...)` | Post a balanced AR invoice (with tax) and render its PDF + `email_draft` in one call |
| `generate_invoice(db_path, txn_id, pay_url?, output_path?)` | Render an existing posted AR entry to PDF + structured `email_draft` handoff |
| `save_tax_code(db_path, code, rate_percent, ..., auto_create?)` | Save any custom sales-tax / VAT code (pass `auto_create=True` to create the BS tax account automatically) |

## Invoicing (Analog PDF or Agent-Automated)

An invoice in GridTRX is **not** a separate database that can drift out of sync with your ledger — it is a posted AR transaction rendered straight to PDF, with zero Gmail passwords or Stripe SDKs inside GridTRX.

- **Manual GUI path:** Open **Invoices** (`/invoices`) in the browser UI to create an invoice (existing or new customer, line items, any tax code), download the PDF, or copy the ready-to-send email text in one click.
- **Analog CLI path:** Set your company header (`invoicesettings`) and customer contact (`contact AR.ACME --email billing@acme.com`) once, post the AR entry, and run `invoice <txn_id>`. Attach the generated PDF to any email or print it.
- **Agent-automated path (3 steps):**
  1. **Post in GridTRX:** Call `create_invoice(...)` (or post with `post_transaction` / `post_batch` and render with `generate_invoice`). GridTRX owns the invoice number (`reference` / `next_ref`) and tax math.
  2. **(Optional) Attach a payment link:** Have your agent create a Stripe/PayPal/Square payment link for the posted `total_cents` + invoice number via your own payment MCP/CLI, then pass it as `pay_url` to `create_invoice` or `generate_invoice` (or save a static default `pay_url` once). GridTRX stamps a clickable **Pay Online** box on the PDF and prints the URL underneath for paper copies.
  3. **Send or draft:** Both tools return `{pdf_path, total_formatted, pay_url, email_draft: {to, subject, body}}`. Your agent hands `email_draft` + `pdf_path` straight to your Gmail or Outlook MCP — or you attach `pdf_path` manually.

## Phone-First & Safe Cloud Backups

Solo consultants and small-business owners often drive GridTRX from their phone by messaging an AI agent running on a home machine or VPS (over Telegram, Slack, Claude, etc.) that talks to GridTRX via MCP or CLI — sending a photo of a receipt, asking for a monthly P&L, or issuing a client invoice while on the road.

**Important backup rule:** **Do NOT sync a live SQLite `.db` folder directly in Google Drive, Dropbox, or OneDrive.** Cloud sync engines can copy `books.db` out of phase with its `-wal`/`-shm` sidecars while the file is open, risking database corruption or conflicted copies. Instead:
- Keep your live client folder (`books.db`) on **local disk**.
- Sync or back up the client's **`backups/`** folder (GridTRX automatically writes verified, self-contained `VACUUM INTO` daily snapshots there on open, plus on-demand via `backup`) and **`invoices/`** folder (rendered PDFs) to your cloud drive.

## Display Format

```
 1,500.00      ← $1,500 debit
(1,500.00)     ← $1,500 credit
    —          ← zero
```

Positive = debit. Parentheses = credit. No sign-flipping. What you see is what's stored.

## Account Naming

GridTRX uses descriptive account names, not numeric codes. When importing a trial balance or creating accounts, always use GridTRX naming conventions. If source data has numeric codes (1010, 5800, etc.), ignore them and map by description.

| Prefix | Type | Examples |
|--------|------|----------|
| `BANK.xxx` | Bank accounts | `BANK.CDN`, `BANK.US`, `BANK.CHQ` |
| `REV.xxx` | Revenue | `REV`, `REV.SVC`, `REV.FOREIGN` |
| `EX.xxx` | Expenses | `EX.PHONE`, `EX.OFFICE`, `EX.VEHICLE`, `EX.WAGES` |
| `GST.xxx` | Tax accounts | `GST.IN`, `GST.OUT`, `GST.CLR` |
| `AR.xxx` | Accounts receivable | `AR` |
| `AP.xxx` | Accounts payable | `AP`, `AP.CC` |
| `SHL.xxx` | Shareholder loans | `SHL.DANA` |
| `RE.xxx` | Retained earnings | `RE` (BS total), `RE.OB` (opening — posted for you by the opening-balances module), `RE.OPEN`/`RE.CLOSE` (computed IS lines) |

If no existing account matches, create one using the `EX.` or `REV.` prefix convention.

## Browser UI

For visual work, start the web interface:

```bash
python run.py
```

Opens at `http://localhost:5000`. Same database, same data.

### Opening balances

Converting a client onto Grid is one screen, not a procedure. Open a set of books with
nothing posted and Grid says so, and offers to take the client's closing balances from
last year. You get a 25-line grid over the TRX ledger: description, account, amount. Grid
computes **opening retained earnings as the residual** — it is never typed — and shows it
live at the bottom so you can tie it to the prior-year statements before anything is
posted. Enter the figure from those statements and Grid refuses to post unless it ties.

Posting creates `TRX.OPEN`, writes one entry per account against it (all dated the
conversion date, referenced `OPEN`), and posts the residual to `RE.OB`, leaving
`TRX.OPEN` at zero. It lands as one atomic batch, so a wrong conversion is deleted and
re-entered rather than adjusted. `RE`, `RE.OB`, `RE.OPEN`, `RE.CLOSE` and `EX.SUSP` are
refused in the grid — retained earnings is computed, and suspense is not a conversion
account. Conversion entries carry a soft lock afterwards: editing one asks first.

Brand-new client with no history? Say so once and Grid stops asking.

The conversion lands on the **TRX report — the Transactions Ledger**, whose head is fixed:
the heading, then `TRX.OPEN` (Opening conversion balances), then `RE.OB` (System Opening RE). Those three cannot be moved, renamed or deleted, and a file written by
an older version is corrected the moment it is opened. Everything below them is yours: TRX
is the off-statement workings ledger for anything that belongs on no statement and in no
subledger — recurring postings like `25.SHTRX` "Expenses Paid By SH - 2025", holding
accounts, workings. It is not the conversion's report; the conversion just lives at the top.

`TRX.OPEN` and `RE.OB` are **system accounts** — Grid creates and posts to them itself.
They read muted with a "system" tag and explain themselves when you open them. They are not
locked, because reading them is exactly what you should be able to do; but post to one by
hand and you break what it represents.

Agents get the identical path through MCP: `post_opening_balances`.

Grid opens in its **own application window** — no tabs, no address bar. There is
ONE close control: the red **✕ Close to Library** button, top right. It folds the
WAL into the `.db`, releases the single-instance lock, and lands you back at the
library to pick another client. Shutting the window does the same close and stops
Grid ~6s later, so the books can never be left half-open; Grid then tells you it
has stopped instead of leaving a dead page.

Launching Grid a second time does not scold you — it opens a window on the instance
already running. A Grid whose window never appeared at all shuts itself down after
90 seconds rather than squatting on the books lock. Books never switch out from
under an open window: to change clients you Close to Library first, and a window
left showing a different client cannot write into the books that are open now.

Environment overrides: `GRID_PORT` (default 5000), `GRID_NO_WINDOW=1` (print the URL
instead of opening a window), `GRID_CONFIG` (path to an alternate `grid.json`).

- Account ledgers with inline editing
- Report viewer with drill-down
- Multi-column comparative reports (up to 13 columns)
- Bank CSV import with rule matching preview
- Print-ready report output
- Reconciliation marking
- Dark mode

## Requirements

**CLI only:** Python 3.9+ (standard library only — no pip install needed)

**MCP Server:** Python 3.9+ and `pip install mcp`

**Browser UI:** Python 3.9+ and `pip install flask`

All dependencies are declared in `requirements.txt` (`flask`, `mcp`, `reportlab`, `pypdf`, `openpyxl`, `xlrd`). Install before first use — nothing is installed at runtime.

See [SKILL.md](SKILL.md) for the complete AI agent operating manual.

## License

AGPLv3 — see [LICENSE](LICENSE)
