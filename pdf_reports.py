"""
pdf_reports — shared PDF generators for GridTRX.

Zero Flask dependencies.  All functions operate on models.py directly
and return raw bytes (or helper data).  Used by both app.py (web UI)
and mcp_server.py (MCP tools).
"""
import io
import os
import hashlib
from datetime import datetime, timedelta
from collections import OrderedDict

import models


# ═══════════════════════════════════════════════════════════════════
# SHARED HELPERS
# ═══════════════════════════════════════════════════════════════════

def _setup_fonts():
    """Register the best available monospace TTF font.
    Returns (font_name, font_bold_name) for use with reportlab Canvas.
    Falls back to Courier / Courier-Bold if nothing else found.
    """
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    font = 'Courier'
    font_b = 'Courier-Bold'
    candidates = [
        ('LiberationMono', '/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf',
                           '/usr/share/fonts/truetype/liberation/LiberationMono-Bold.ttf'),
        ('DejaVuMono',     '/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf',
                           '/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf'),
        ('Consolas',       'C:/Windows/Fonts/consola.ttf',
                           'C:/Windows/Fonts/consolab.ttf'),
        ('CourierNew',     'C:/Windows/Fonts/cour.ttf',
                           'C:/Windows/Fonts/courbd.ttf'),
        ('Menlo',          '/System/Library/Fonts/Menlo.ttc',
                           '/System/Library/Fonts/Menlo.ttc'),
    ]
    for name, regular, bold in candidates:
        if os.path.exists(regular) and os.path.exists(bold):
            try:
                try:
                    pdfmetrics.getFont(name)
                except KeyError:
                    pdfmetrics.registerFont(TTFont(name, regular))
                    pdfmetrics.registerFont(TTFont(name + '-Bold', bold))
                font = name
                font_b = name + '-Bold'
                break
            except Exception:
                continue
    return font, font_b


def _fmt_money(cents):
    """Format cents as dollar string. No normal-balance. Debits positive."""
    if cents == 0:
        return '\u2014'
    neg = cents < 0
    val = abs(cents) / 100.0
    s = f'{val:,.2f}'
    return f'({s})' if neg else s


def _short_date(d):
    """Format YYYY-MM-DD as dd-Mon-yy."""
    if not d:
        return ''
    try:
        dt = datetime.strptime(d[:10], '%Y-%m-%d')
        return dt.strftime('%d-%b-%y')
    except Exception:
        return d[:10]


def _get_bs_account_ids():
    """Return set of account_ids that appear in the BS report."""
    reports = models.get_reports()
    bs = next((r for r in reports if r['name'] == 'BS'), None)
    if not bs:
        return set()
    items = models.get_report_items(bs['id'])
    return {i['account_id'] for i in items if i['account_id']}


def _get_report_account_order(report_name):
    """Return ordered list of (account_id, acct_name, acct_desc) from a report."""
    reports = models.get_reports()
    rpt = next((r for r in reports if r['name'] == report_name), None)
    if not rpt:
        return []
    items = models.get_report_items(rpt['id'])
    seen = set()
    result = []
    for item in items:
        aid = item['account_id']
        atype = item['account_type'] or ''
        if aid and aid not in seen and atype == 'posting':
            seen.add(aid)
            result.append((aid, item['acct_name'] or '', item['acct_desc'] or ''))
    return result


def _build_account_detail(account_id, acct_name, acct_desc, begin, end, is_bs, dr_cr_filter='all'):
    """Build GL detail rows for one account.
    Returns (opening, rows, closing).
    Debits positive, credits negative. No normal-balance flipping.
    """
    rows = []

    # Opening balance
    if is_bs:
        if begin:
            d = datetime.strptime(begin, '%Y-%m-%d') - timedelta(days=1)
            opening = models.get_account_balance(account_id, date_to=d.strftime('%Y-%m-%d'))
        else:
            opening = 0
    else:
        opening = 0

    # Get transactions in period
    with models.get_db() as db:
        sql = """
            SELECT t.id as txn_id, t.date, t.reference, t.description as txn_desc,
                   l.amount, l.description as line_desc, l.id as line_id,
                   GROUP_CONCAT(DISTINCT a2.name) as cross_accounts
            FROM lines l
            JOIN transactions t ON l.transaction_id = t.id
            LEFT JOIN lines l2 ON l2.transaction_id = t.id AND l2.account_id != ?
            LEFT JOIN accounts a2 ON l2.account_id = a2.id
            WHERE l.account_id = ?"""
        params = [account_id, account_id]
        if begin:
            sql += " AND t.date >= ?"
            params.append(begin)
        if end:
            sql += " AND t.date <= ?"
            params.append(end)
        sql += " GROUP BY l.id ORDER BY t.date, t.id, l.sort_order"
        txns = db.execute(sql, params).fetchall()

    balance = opening

    for txn in txns:
        amt = txn['amount']
        debit = amt if amt > 0 else 0
        credit = -amt if amt < 0 else 0

        if dr_cr_filter == 'debit' and amt <= 0:
            continue
        if dr_cr_filter == 'credit' and amt >= 0:
            continue

        balance += amt
        cross_raw = txn['cross_accounts'] or ''
        cross = '-split-' if ',' in cross_raw else cross_raw

        rows.append({
            'type': 'txn',
            'date': txn['date'],
            'ref': txn['reference'] or '',
            'desc': txn['line_desc'] or txn['txn_desc'] or '',
            'debit': debit,
            'credit': credit,
            'balance': balance,
            'cross': cross,
        })

    closing = balance
    return opening, rows, closing


# ═══════════════════════════════════════════════════════════════════
# PDF GENERATORS — all return bytes
# ═══════════════════════════════════════════════════════════════════

def report_pdf(company, report_name, col_labels, col_types, rows, hide_zero=False,
               footer=None):
    """Generate a portrait PDF for a single-column or comparative report (2-6 columns).

    Args:
        company: Company name string.
        report_name: Report name (e.g. "BS", "IS").
        col_labels: List of column header labels.
        col_types: List of 'actual'|'change'|'pct_change'|'pct_acct'|'spacer' per column.
        rows: List of (item_dict, values_list). values_list is a list of ints
              (cents for amounts, basis-points for pct).
        hide_zero: If True, skip account rows where all values are zero.
        footer: Optional one line printed at the foot of EVERY page, below the
                body. Shrinks to fit the page width, never cut. None prints none.

    Returns:
        bytes — the PDF content.
    """
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfbase.pdfmetrics import stringWidth
    from reportlab.pdfgen import canvas

    font, font_b = _setup_fonts()

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter)
    pw, ph = letter  # 612, 792
    margin = 36
    right_edge = pw - margin
    usable_w = pw - 2 * margin

    fs = 8
    line_h = 10
    ncols = len(col_labels)

    # Adapt column width based on column count
    if ncols <= 3:
        col_w = 90
    elif ncols <= 5:
        col_w = 75
    else:
        col_w = 65

    desc_w = usable_w - ncols * col_w
    if desc_w < 120:
        desc_w = 120
        col_w = max(50, (usable_w - desc_w) // ncols)

    max_desc_chars = int(desc_w / (fs * 0.52))

    # Column right-edge positions (amounts are right-aligned)
    col_rights = []
    x = margin + desc_w
    for i in range(ncols):
        col_rights.append(x + col_w - 4)
        x += col_w

    y = ph - margin
    page_num = 1

    def fmt_val(v, ctype):
        if v is None:
            return ''
        if ctype in ('pct_change', 'pct_acct'):
            if v == 0:
                return '\u2014'
            return f'{v / 100:.1f}%'
        if ctype == 'spacer':
            return ''
        return _fmt_money(v)

    def header():
        nonlocal y
        c.setFont(font_b, 10)
        c.drawCentredString(pw / 2, ph - margin + 5, company)
        c.setFont(font_b, 8)
        c.drawCentredString(pw / 2, ph - margin - 7, report_name)
        c.setFont(font, 6)
        c.drawRightString(right_edge, ph - margin + 5, f'Page {page_num}')
        y = ph - margin - 18
        if footer:   # header() runs once per page, so the footer does too
            size = min(6, 6 * usable_w / stringWidth(footer, font, 6))
            c.setFont(font, size)
            c.drawString(margin, margin - 16, footer)

    def col_header():
        nonlocal y
        c.setFont(font_b, fs - 1)
        c.drawString(margin, y, 'Description')
        for i, label in enumerate(col_labels):
            ct = col_types[i] if i < len(col_types) else 'actual'
            if ct != 'spacer':
                c.drawRightString(col_rights[i], y, label)
        y -= 2
        c.setLineWidth(0.5)
        c.line(margin, y, right_edge, y)
        y -= line_h

    def check_page(need=2):
        nonlocal y, page_num
        if y < margin + need * line_h:
            c.showPage()
            page_num += 1
            header()
            col_header()

    header()
    col_header()

    for item, bals in rows:
        itype = item.get('item_type', 'account')
        indent = item.get('indent', 0) or 0
        # A blank label styled single/double is a rule, as the screen draws
        # it — not an empty row.
        if itype == 'label' and not (item.get('description') or '') \
                and item.get('sep_style') in ('single', 'double'):
            itype = 'separator'

        if itype == 'separator':
            check_page()
            style = item.get('sep_style', 'single')
            if style == 'double':
                c.setLineWidth(0.5)
                line_y = y + line_h * 0.4
                c.line(margin + desc_w, line_y, right_edge, line_y)
                c.line(margin + desc_w, line_y - 2.5, right_edge, line_y - 2.5)
            elif style == 'blank':
                pass
            else:
                c.setLineWidth(0.3)
                c.line(margin + desc_w, y + line_h * 0.4, right_edge, y + line_h * 0.4)
            y -= line_h
            continue

        if itype == 'label':
            check_page()
            desc = item.get('description') or ''
            if desc:
                c.setFont(font_b, fs)
                display = '  ' * indent + desc
                c.drawString(margin, y, display[:max_desc_chars])
            y -= line_h
            continue

        # account or total
        if itype in ('account', 'total'):
            if hide_zero and itype == 'account':
                if isinstance(bals, list) and all((b is None or b == 0) for b in bals):
                    continue

            check_page()
            # Description. v169: a line with no plain-English name prints blank,
            # never the account code: codes are operator shorthand, not for clients.
            if item.get('acct_desc'):
                desc = item['acct_desc']
            else:
                desc = item.get('description') or item.get('acct_desc') or ''
            is_total = itype == 'total'
            fn = font_b if is_total else font
            c.setFont(fn, fs)
            display = '  ' * indent + desc
            c.drawString(margin, y, display[:max_desc_chars])

            # Values
            if isinstance(bals, list):
                for i, v in enumerate(bals):
                    ct = col_types[i] if i < len(col_types) else 'actual'
                    if ct == 'spacer':
                        continue
                    c.setFont(fn, fs)
                    c.drawRightString(col_rights[i], y, fmt_val(v, ct))
            else:
                # Single value (backward compat)
                c.setFont(fn, fs)
                c.drawRightString(col_rights[0], y, fmt_val(bals, 'actual'))

            y -= line_h

    c.save()
    buf.seek(0)
    return buf.read()


def gl_pdf(company, accounts, bs_ids, begin, end, dr_cr_filter='all'):
    """Generate General Ledger as monospaced PDF.

    Args:
        company: Company name.
        accounts: List of (account_id, acct_name, acct_desc).
        bs_ids: Set of account_ids on the Balance Sheet.
        begin: Start date (YYYY-MM-DD) or ''.
        end: End date (YYYY-MM-DD) or ''.
        dr_cr_filter: 'all', 'debit', or 'credit'.

    Returns:
        bytes — the PDF content.
    """
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas

    font, font_b = _setup_fonts()

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter)
    pw, ph = letter
    margin = 36
    right_edge = pw - margin

    fs = 6.5
    line_h = 8.5

    col_date = margin
    col_ref = margin + 40
    col_desc = margin + 66
    col_debit = margin + 310
    col_credit = margin + 375
    col_balance = margin + 440
    col_cross = margin + 510
    desc_max = 62

    y = ph - margin
    page_num = 1

    begin_s = _short_date(begin) if begin else 'Start'
    end_s = _short_date(end) if end else 'Current'

    def header():
        nonlocal y
        c.setFont(font_b, 8)
        c.drawString(margin, ph - margin + 5, f'{company} \u2014 General Ledger')
        c.setFont(font, 6)
        c.drawString(margin, ph - margin - 4, f'{begin_s} to {end_s}')
        c.drawRightString(right_edge, ph - margin + 5, f'Page {page_num}')
        y = ph - margin - 12

    def col_header():
        nonlocal y
        c.setFont(font_b, fs)
        c.drawString(col_date, y, 'Date')
        c.drawString(col_ref, y, 'Ref')
        c.drawString(col_desc, y, 'Description')
        c.drawRightString(col_debit + 58, y, 'Debit')
        c.drawRightString(col_credit + 58, y, 'Credit')
        c.drawRightString(col_balance + 58, y, 'Balance')
        c.drawString(col_cross, y, 'Acct')
        y -= 2
        c.setLineWidth(0.4)
        c.line(margin, y, right_edge, y)
        y -= line_h

    def check_page(need=2):
        nonlocal y, page_num
        if y < margin + need * line_h:
            c.showPage()
            page_num += 1
            header()
            col_header()

    def draw_row(date_s, ref_s, desc_s, debit, credit, balance, cross='', bold=False):
        nonlocal y
        check_page()
        fn = font_b if bold else font
        c.setFont(fn, fs)
        c.drawString(col_date, y, date_s)
        c.drawString(col_ref, y, (ref_s or '')[:6])
        c.drawString(col_desc, y, (desc_s or '')[:desc_max])
        if debit:
            c.drawRightString(col_debit + 58, y, _fmt_money(debit))
        if credit:
            c.drawRightString(col_credit + 58, y, _fmt_money(-credit))
        if balance is not None:
            c.drawRightString(col_balance + 58, y, _fmt_money(balance))
        if cross:
            c.drawString(col_cross, y, cross[:12])
        y -= line_h

    header()

    for idx, (aid, aname, adesc) in enumerate(accounts):
        is_bs = aid in bs_ids
        opening, rows, closing = _build_account_detail(aid, aname, adesc, begin, end, is_bs, dr_cr_filter)

        if not rows and opening == 0:
            continue

        check_page(5)

        c.setFont(font_b, 8)
        c.drawString(margin, y, f'{aname}  {adesc}')
        y -= line_h
        col_header()

        draw_row(begin_s, '', 'Opening Balance', 0, 0, opening, bold=True)

        total_dr, total_cr = 0, 0
        for r in rows:
            total_dr += r['debit']
            total_cr += r['credit']
            draw_row(_short_date(r['date']), r['ref'], r['desc'],
                     r['debit'], r['credit'], r['balance'], r['cross'])

        check_page()
        c.setLineWidth(0.3)
        c.line(col_debit, y + line_h - 2, col_balance + 68, y + line_h - 2)

        draw_row(end_s, '', 'Closing Balance', total_dr, total_cr, closing, bold=True)

        c.setLineWidth(0.4)
        c.line(col_balance, y + line_h - 2, col_balance + 68, y + line_h - 2)
        c.line(col_balance, y + line_h - 5, col_balance + 68, y + line_h - 5)
        y -= line_h * 0.5

    c.save()
    buf.seek(0)
    return buf.read()


def account_ledger_pdf(company, account_id, acct_name, acct_desc, begin, end, is_bs=False):
    """Generate a single-account ledger PDF with Dr/Cr columns and running balance.

    Same layout as the GL report but for one account only.
    """
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas

    font, font_b = _setup_fonts()

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter)
    pw, ph = letter
    margin = 36
    right_edge = pw - margin

    fs = 6.5
    line_h = 8.5

    col_date = margin
    col_ref = margin + 40
    col_desc = margin + 66
    col_debit = margin + 310
    col_credit = margin + 375
    col_balance = margin + 440
    col_cross = margin + 510
    desc_max = 62

    y = ph - margin
    page_num = 1

    begin_s = _short_date(begin) if begin else 'Start'
    end_s = _short_date(end) if end else 'Current'

    def header():
        nonlocal y
        c.setFont(font_b, 10)
        c.drawCentredString(pw / 2, ph - margin + 5, company)
        c.setFont(font_b, 8)
        c.drawCentredString(pw / 2, ph - margin - 7, f'{acct_name}  {acct_desc}')
        c.setFont(font, 6)
        c.drawString(margin, ph - margin - 16, f'{begin_s} to {end_s}')
        c.drawRightString(right_edge, ph - margin + 5, f'Page {page_num}')
        y = ph - margin - 24

    def col_header():
        nonlocal y
        c.setFont(font_b, fs)
        c.drawString(col_date, y, 'Date')
        c.drawString(col_ref, y, 'Ref')
        c.drawString(col_desc, y, 'Description')
        c.drawRightString(col_debit + 58, y, 'Debit')
        c.drawRightString(col_credit + 58, y, 'Credit')
        c.drawRightString(col_balance + 58, y, 'Balance')
        c.drawString(col_cross, y, 'Acct')
        y -= 2
        c.setLineWidth(0.4)
        c.line(margin, y, right_edge, y)
        y -= line_h

    def check_page(need=2):
        nonlocal y, page_num
        if y < margin + need * line_h:
            c.showPage()
            page_num += 1
            header()
            col_header()

    def draw_row(date_s, ref_s, desc_s, debit, credit, balance, cross='', bold=False):
        nonlocal y
        check_page()
        fn = font_b if bold else font
        c.setFont(fn, fs)
        c.drawString(col_date, y, date_s)
        c.drawString(col_ref, y, (ref_s or '')[:6])
        c.drawString(col_desc, y, (desc_s or '')[:desc_max])
        if debit:
            c.drawRightString(col_debit + 58, y, _fmt_money(debit))
        if credit:
            c.drawRightString(col_credit + 58, y, _fmt_money(-credit))
        if balance is not None:
            c.drawRightString(col_balance + 58, y, _fmt_money(balance))
        if cross:
            c.drawString(col_cross, y, cross[:12])
        y -= line_h

    header()
    col_header()

    opening, rows, closing = _build_account_detail(account_id, acct_name, acct_desc, begin, end, is_bs)

    draw_row(begin_s, '', 'Opening Balance', 0, 0, opening, bold=True)

    total_dr, total_cr = 0, 0
    for r in rows:
        total_dr += r['debit']
        total_cr += r['credit']
        draw_row(_short_date(r['date']), r['ref'], r['desc'],
                 r['debit'], r['credit'], r['balance'], r['cross'])

    check_page()
    c.setLineWidth(0.3)
    c.line(col_debit, y + line_h - 2, col_balance + 68, y + line_h - 2)

    draw_row(end_s, '', 'Closing Balance', total_dr, total_cr, closing, bold=True)

    c.setLineWidth(0.4)
    c.line(col_balance, y + line_h - 2, col_balance + 68, y + line_h - 2)
    c.line(col_balance, y + line_h - 5, col_balance + 68, y + line_h - 5)

    c.save()
    buf.seek(0)
    return buf.read()


def aje_pdf(company, account_id, acct_name, acct_desc, begin, end):
    """Generate AJE report for one account as PDF, grouped by reference.

    Args:
        company: Company name.
        account_id: The account's database ID.
        acct_name: Account name (e.g. 'EX.OFFICE').
        acct_desc: Account description.
        begin: Start date (YYYY-MM-DD) or ''.
        end: End date (YYYY-MM-DD) or ''.

    Returns:
        bytes — the PDF content.
    """
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas

    font, font_b = _setup_fonts()

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter)
    pw, ph = letter
    margin = 36
    right_edge = pw - margin

    fs = 7
    line_h = 9

    col_ref = margin
    col_date = margin + 68
    col_desc = margin + 130
    amt_r = right_edge - 68
    col_acct = right_edge - 60

    y = ph - margin
    page_num = 1

    begin_s = _short_date(begin) if begin else 'Start'
    end_s = _short_date(end) if end else 'Current'

    def page_header():
        nonlocal y
        c.setFont(font_b, 9)
        c.drawString(margin, ph - margin + 5, company)
        c.setFont(font_b, 8)
        c.drawString(margin, ph - margin - 6, f'{acct_name} \u2014 {acct_desc}')
        c.setFont(font, 6.5)
        c.drawString(margin, ph - margin - 15, f'{begin_s} to {end_s}')
        c.drawRightString(right_edge, ph - margin + 5, f'Page {page_num}')
        y = ph - margin - 24

    def col_headers():
        nonlocal y
        c.setFont(font_b, fs)
        c.drawString(col_ref, y, 'Ref')
        c.drawString(col_date, y, 'Date')
        c.drawString(col_desc, y, 'Description')
        c.drawRightString(amt_r, y, 'Amount')
        c.drawString(col_acct, y, 'Account')
        y -= 2
        c.setLineWidth(0.4)
        c.line(margin, y, right_edge, y)
        y -= line_h

    def check_page(need=2):
        nonlocal y, page_num
        if y < margin + need * line_h:
            c.showPage()
            page_num += 1
            page_header()
            col_headers()

    # Query: all transaction lines touching this account
    with models.get_db() as db:
        sql = """
            SELECT t.id as txn_id, t.date, t.reference, t.description as txn_desc,
                   l.amount, l.description as line_desc,
                   GROUP_CONCAT(DISTINCT a2.name) as cross_accounts
            FROM lines l
            JOIN transactions t ON l.transaction_id = t.id
            LEFT JOIN lines l2 ON l2.transaction_id = t.id AND l2.account_id != ?
            LEFT JOIN accounts a2 ON l2.account_id = a2.id
            WHERE l.account_id = ?
        """
        params = [account_id, account_id]
        if begin:
            sql += " AND t.date >= ?"
            params.append(begin)
        if end:
            sql += " AND t.date <= ?"
            params.append(end)
        sql += " GROUP BY l.id ORDER BY t.reference, t.date, t.id, l.sort_order"
        txn_rows = db.execute(sql, params).fetchall()

    # Group by reference
    groups = OrderedDict()
    for row in txn_rows:
        ref = row['reference'] or '(no ref)'
        if ref not in groups:
            groups[ref] = []
        groups[ref].append(row)

    # Draw PDF
    page_header()
    col_headers()

    group_keys = list(groups.keys())
    for gi, ref in enumerate(group_keys):
        lines = groups[ref]
        check_page(min(len(lines) + 1, 5))

        for row in lines:
            check_page()
            c.setFont(font, fs)
            c.drawString(col_ref, y, (row['reference'] or '')[:10])
            c.drawString(col_date, y, _short_date(row['date']))
            c.drawString(col_desc, y, (row['line_desc'] or row['txn_desc'] or '')[:42])
            c.drawRightString(amt_r, y, _fmt_money(row['amount']))
            cross = row['cross_accounts'] or ''
            cross = '-split-' if ',' in cross else cross
            c.drawString(col_acct, y, cross[:10])
            y -= line_h

        if gi < len(group_keys) - 1:
            y -= line_h * 2

    c.save()
    buf.seek(0)
    return buf.read()


def monthly_columns_pdf(company, report_id, report_name, end_date, months=12, mode='periodic',
                        hide_zero=True, font_size=None):
    """The 13-column report: one column per month, ending at `end_date`, + a total.

    Takes ANY end date and counts back twelve months — an off-fiscal-year
    twelve-month span is an ordinary request here.

    mode='periodic'    each column is that MONTH'S ACTIVITY, plus a total column.
                       This is the income statement: activity is what it reports,
                       and the twelve months add up to the year.
    mode='cumulative'  each column is the balance AS AT that month-end, from date
                       zero. This is the balance sheet: it is perpetual, it has no
                       opening date, and there is NOTHING TO TOTAL — twelve
                       month-end balances do not add up to anything, so the total
                       column is omitted rather than printed as nonsense.

    hide_zero=True     an account row that is zero in every column does not print.
                       False keeps it. Headings and totals print either way.
    font_size=None     the standing layout: 5.5pt, names cut at 40 characters.
                       A number sets that type size, scales the row height and
                       the headings with it, and measures each name in the real
                       font: it runs until it would reach that row's first amount,
                       so a dash leaves it room and a big figure cuts it. Amounts
                       are not fitted: a wide amount at a big size can touch its
                       neighbour. See ai.txt.

    Landscape. Returns PDF bytes.
    """
    if font_size is not None and font_size <= 0:
        raise ValueError(f'font_size must be above zero, not {font_size}.')
    from reportlab.lib.pagesizes import letter, landscape
    from reportlab.pdfbase.pdfmetrics import stringWidth
    from reportlab.pdfgen import canvas
    from calendar import monthrange

    font, font_b = _setup_fonts()

    buf = io.BytesIO()
    pw, ph = landscape(letter)  # 792 x 612
    c = canvas.Canvas(buf, pagesize=landscape(letter))
    margin = 28
    right_edge = pw - margin
    usable_w = pw - 2 * margin

    fs = 5.5 if font_size is None else font_size
    line_h = fs * 8 / 5.5
    periodic = (mode != 'cumulative')
    ncols = months + (1 if periodic else 0)   # no total on month-end balances

    # Layout: description column + 13 amount columns
    desc_w = 110
    col_w = (usable_w - desc_w) // ncols
    max_desc_chars = int(desc_w / (fs * 0.5))

    def name_text(text, font_name, first_amount=''):
        if font_size is None:
            return text[:max_desc_chars]
        room = desc_w + col_w - 2     # the first amount's right edge
        if first_amount:
            room -= stringWidth(first_amount, font_name, fs) + fs / 2
        while text and stringWidth(text, font_name, fs) > room:
            text = text[:-1]
        return text

    # Column right-edge positions
    col_rights = []
    x = margin + desc_w
    for i in range(ncols):
        col_rights.append(x + col_w - 2)
        x += col_w

    MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']

    # The months, counted BACK from the end date so the last column IS that date.
    end_y, end_m = int(end_date[:4]), int(end_date[5:7])
    spans = []
    for i in range(months - 1, -1, -1):
        total = (end_y * 12 + (end_m - 1)) - i
        y_, m_ = total // 12, total % 12 + 1
        last = monthrange(y_, m_)[1]
        d_to = f'{y_:04d}-{m_:02d}-{last:02d}'
        d_from = None if not periodic else f'{y_:04d}-{m_:02d}-01'
        label = MON[m_ - 1] if months <= 12 else f'{MON[m_-1]} {str(y_)[2:]}'
        spans.append((d_from, d_to, label))

    month_names = [lbl for _, _, lbl in spans]
    if periodic:
        month_names.append('Total')

    display_items = models.get_report_items(report_id)
    all_items = models.get_all_report_items()

    month_columns = [
        models.compute_report_column(report_id, d_from, d_to,
                                     _display_items=display_items, _all_items=all_items)
        for d_from, d_to, _ in spans]

    if periodic:
        # The total is the WHOLE SPAN computed once, never the sum of the columns:
        # the total-to chain is not distributive over arbitrary date windows and
        # adding up printed figures is how a rounding drift becomes a statement.
        month_columns.append(models.compute_report_column(
            report_id, spans[0][0], spans[-1][1],
            _display_items=display_items, _all_items=all_items))

    base = month_columns[-1]
    rows = []
    for idx, (item, _) in enumerate(base):
        vals = [(mc[idx][1] if idx < len(mc) else 0) for mc in month_columns]
        rows.append((item, vals))

    y = ph - margin
    page_num = 1

    def header():
        nonlocal y
        c.setFont(font_b, max(8, fs + 1))
        c.drawCentredString(pw / 2, ph - margin + 5, company)
        c.setFont(font_b, max(6, fs))
        span = ('As at each month-end through ' if not periodic
                else 'Monthly activity through ') + _short_date(end_date)
        c.drawCentredString(pw / 2, ph - margin - 5, f'{report_name} — {span}')
        c.setFont(font, 5)
        c.drawRightString(right_edge, ph - margin + 5, f'Page {page_num}')
        y = ph - margin - 12 - max(0, line_h - 8)

    def col_header():
        nonlocal y
        c.setFont(font_b, fs - 0.5)
        c.drawString(margin, y, 'Description')
        for i, label in enumerate(month_names):
            c.drawRightString(col_rights[i], y, label)
        y -= 2
        c.setLineWidth(0.4)
        c.line(margin, y, right_edge, y)
        y -= line_h

    def check_page(need=2):
        nonlocal y, page_num
        if y < margin + need * line_h:
            c.showPage()
            page_num += 1
            header()
            col_header()

    header()
    col_header()

    for item, vals in rows:
        itype = item.get('item_type', 'account')
        indent = item.get('indent', 0) or 0
        # A blank label styled single/double is a rule, as the screen draws
        # it — not an empty row.
        if itype == 'label' and not (item.get('description') or '') \
                and item.get('sep_style') in ('single', 'double'):
            itype = 'separator'

        if itype == 'separator':
            check_page()
            style = item.get('sep_style', 'single')
            if style == 'double':
                c.setLineWidth(0.4)
                ly = y + line_h * 0.4
                c.line(margin + desc_w, ly, right_edge, ly)
                c.line(margin + desc_w, ly - 2, right_edge, ly - 2)
            elif style != 'blank':
                c.setLineWidth(0.2)
                c.line(margin + desc_w, y + line_h * 0.4, right_edge, y + line_h * 0.4)
            y -= line_h
            continue

        if itype == 'label':
            check_page()
            desc = item.get('description') or ''
            if desc:
                c.setFont(font_b, fs)
                c.drawString(margin, y, name_text('  ' * indent + desc, font_b))
            y -= line_h
            continue

        if itype in ('account', 'total'):
            if hide_zero and itype == 'account' and all((v is None or v == 0) for v in vals):
                continue

            check_page()
            if item.get('acct_desc'):
                desc = item['acct_desc']
            else:
                desc = item.get('description') or item.get('acct_desc') or ''
            is_total = itype == 'total'
            fn = font_b if is_total else font
            c.setFont(fn, fs)
            first = '' if vals[0] is None else _fmt_money(vals[0])
            c.drawString(margin, y, name_text('  ' * indent + desc, fn, first))

            for i, v in enumerate(vals):
                if v is None:
                    continue
                c.setFont(fn, fs)
                c.drawRightString(col_rights[i], y, _fmt_money(v))
            y -= line_h

    c.save()
    buf.seek(0)
    return buf.read()




# ─── Procedures: the whole job, printed as one document ────────────
# Assembles BS -> IS -> AJE in one consistent order into a single PDF,
# with the year-end asked for explicitly rather than assumed, so an earlier
# year can be reprinted without editing anything.


def _package_columns(report_id, ye_date, income_style):
    """The four columns a year-end statement carries: the year, the year before
    it, the dollar change and the percentage change — in that order, current
    furthest LEFT, matching what the screen already shows.

    income_style: activity for the year (income statement) rather than the
    balance as at the year-end (balance sheet, perpetual — no opening date)."""
    y = int(ye_date[:4])
    md = ye_date[4:]
    prior_end = f'{y - 1}{md}'
    cur_begin = _fy_begin(ye_date) if income_style else None
    pri_begin = _fy_begin(prior_end) if income_style else None

    items = models.get_report_items(report_id)
    all_items = models.get_all_report_items()
    cur = models.compute_report_column(report_id, cur_begin, ye_date,
                                       _display_items=items, _all_items=all_items)
    pri = models.compute_report_column(report_id, pri_begin, prior_end,
                                       _display_items=items, _all_items=all_items)

    chg, pct = [], []
    for j, (item, c) in enumerate(cur):
        p = pri[j][1] if j < len(pri) else 0
        chg.append((item, c - p))
        pct.append((item, round((c - p) * 10000 / abs(p)) if p else 0))

    labels = [str(y), str(y - 1), '$ chg', '% chg']
    types = ['actual', 'actual', 'change', 'pct_change']
    rows = []
    for idx, (item, _) in enumerate(cur):
        rows.append((item, [cur[idx][1], pri[idx][1] if idx < len(pri) else 0,
                            chg[idx][1], pct[idx][1]]))
    return labels, types, rows


def _fy_begin(ye_date):
    """The first day of the fiscal year that ENDS on this date — the day after
    the same date a year earlier. Works for any year-end, not just 31 December."""
    from datetime import date as _d, timedelta as _td
    y, m, d = (int(x) for x in ye_date.split('-'))
    end = _d(y, m, d)
    try:
        prev = end.replace(year=y - 1)
    except ValueError:               # 29 February -> 28 February
        prev = end.replace(year=y - 1, day=28)
    return (prev + _td(days=1)).isoformat()


def ye_package_pdf(company, ye_date):
    """Balance sheet, income statement, adjusting entries — one PDF, one job.

    Returns (pdf_bytes, [section names included])."""
    from pypdf import PdfWriter, PdfReader

    parts, included = [], []

    for name, title, income_style in (('BS', 'Balance Sheet', False),
                                      ('IS', 'Income Statement', True)):
        rep = models.find_report_by_name(name)
        if not rep:
            continue
        labels, types, rows = _package_columns(rep['id'], ye_date, income_style)
        heading = (f'{title} — As at {_short_date(ye_date)}' if not income_style
                   else f'{title} — Year ended {_short_date(ye_date)}')
        parts.append(report_pdf(company, heading, labels, types, rows))
        included.append(title)

    # The adjusting entries for that year — every journal on the AJE report.
    aje = models.aje_report()
    if aje:
        for it in models.get_report_items(aje['id']):
            if it['item_type'] != 'account' or not it['account_id']:
                continue
            body = aje_pdf(company, it['account_id'], it['acct_name'],
                           it['acct_desc'] or it['description'],
                           _fy_begin(ye_date), ye_date)
            if body:
                parts.append(body)
                included.append(it['acct_desc'] or it['acct_name'])

    writer = PdfWriter()
    for part in parts:
        for page in PdfReader(io.BytesIO(part)).pages:
            writer.add_page(page)
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue(), included


def _wrap_text(text, font_name, font_size, max_width):
    """Simple word-wrap using reportlab stringWidth (respects explicit newlines)."""
    from reportlab.pdfbase.pdfmetrics import stringWidth
    out = []
    for para in str(text or '').splitlines():
        words = para.split()
        if not words:
            out.append('')
            continue
        cur = words[0]
        for w in words[1:]:
            cand = cur + ' ' + w
            if stringWidth(cand, font_name, font_size) <= max_width:
                cur = cand
            else:
                out.append(cur)
                cur = w
        out.append(cur)
    return out or ['']


def invoice_pdf(inv):
    """Render a clean, analog-modern PDF invoice from models.build_invoice_data().

    Zero external APIs or templates. Clickable Pay Online link when inv['pay_url']
    is set (with the plain URL printed underneath for paper copies). Returns bytes.
    """
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.colors import HexColor
    from reportlab.pdfgen import canvas

    mono, mono_b = _setup_fonts()
    sans, sans_b = 'Helvetica', 'Helvetica-Bold'

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter)
    pw, ph = letter  # 612 x 792
    margin = 48
    right = pw - margin
    usable_w = pw - 2 * margin

    ink = HexColor('#1b1d1f')
    muted = HexColor('#5f6670')
    rule = HexColor('#d4d8de')
    accent = HexColor('#1d4ed8')
    box_bg = HexColor('#f5f7fa')

    def fmt_dollars(cents):
        neg = cents < 0
        s = f"${abs(cents) / 100:,.2f}"
        return f"-{s}" if neg else s

    comp = inv['company']
    cust = inv['customer']
    currency = inv.get('currency') or ''
    terms = inv.get('terms_days', 30)
    terms_label = f"Net {terms} days" if terms else "Due on receipt"

    # ── Header block ──
    y_left = ph - margin
    c.setFillColor(ink)
    c.setFont(sans_b, 16)
    c.drawString(margin, y_left, comp['name'])
    y_left -= 16
    c.setFont(sans, 9)
    c.setFillColor(muted)
    if comp.get('address'):
        for ln in comp['address'].splitlines():
            if ln.strip():
                c.drawString(margin, y_left, ln.strip())
                y_left -= 12
    if comp.get('email'):
        c.drawString(margin, y_left, comp['email'])
        y_left -= 12
    if comp.get('tax_number'):
        c.drawString(margin, y_left, f"Tax #: {comp['tax_number']}")
        y_left -= 12

    y_right = ph - margin
    c.setFillColor(ink)
    c.setFont(sans_b, 20)
    c.drawRightString(right, y_right - 2, "INVOICE")
    y_right -= 22
    meta_rows = [
        ("Invoice #", inv['invoice_number']),
        ("Date", _short_date(inv['date'])),
        ("Due Date", _short_date(inv['due_date'])),
        ("Terms", terms_label),
    ]
    for lbl, val in meta_rows:
        c.setFont(sans, 9)
        c.setFillColor(muted)
        c.drawRightString(right - 95, y_right, lbl)
        c.setFont(sans_b, 9)
        c.setFillColor(ink)
        c.drawRightString(right, y_right, str(val))
        y_right -= 13

    y = min(y_left, y_right) - 14
    c.setStrokeColor(rule)
    c.setLineWidth(0.75)
    c.line(margin, y, right, y)
    y -= 20

    # ── Bill To block ──
    c.setFont(sans_b, 8)
    c.setFillColor(muted)
    c.drawString(margin, y, "BILL TO")
    y -= 14
    c.setFont(sans_b, 11)
    c.setFillColor(ink)
    c.drawString(margin, y, cust['name'])
    y -= 14
    c.setFont(sans, 9.5)
    c.setFillColor(muted)
    if cust.get('address'):
        for ln in cust['address'].splitlines():
            if ln.strip():
                c.drawString(margin, y, ln.strip())
                y -= 12.5
    if cust.get('email'):
        c.drawString(margin, y, cust['email'])
        y -= 12.5

    y -= 18

    # ── Line items table ──
    amt_col_w = 110
    desc_w = usable_w - amt_col_w - 12

    def draw_table_header(y_pos):
        c.setFillColor(box_bg)
        c.rect(margin, y_pos - 6, usable_w, 20, fill=1, stroke=0)
        c.setFillColor(muted)
        c.setFont(sans_b, 8.5)
        c.drawString(margin + 6, y_pos, "DESCRIPTION")
        c.drawRightString(right - 6, y_pos, f"AMOUNT ({currency})" if currency else "AMOUNT")
        c.setStrokeColor(rule)
        c.setLineWidth(0.6)
        c.line(margin, y_pos - 6, right, y_pos - 6)
        return y_pos - 22

    y = draw_table_header(y)

    for item in inv['line_items']:
        wrapped = _wrap_text(item['description'], sans, 9.5, desc_w)
        row_h = max(18, len(wrapped) * 13 + 6)
        if y - row_h < 130:
            c.showPage()
            y = ph - margin
            y = draw_table_header(y)
        c.setFont(sans, 9.5)
        c.setFillColor(ink)
        for idx, wline in enumerate(wrapped):
            c.drawString(margin + 6, y - idx * 13, wline)
        c.setFont(mono, 9.5)
        c.drawRightString(right - 6, y, fmt_dollars(item['amount_cents']))
        y -= row_h
        c.setStrokeColor(rule)
        c.setLineWidth(0.35)
        c.line(margin, y + 6, right, y + 6)

    # ── Totals block ──
    totals_needed = 70 + 16 * len(inv['tax_lines'])
    if y - totals_needed < 80:
        c.showPage()
        y = ph - margin

    y -= 8
    tot_label_x = right - amt_col_w - 12

    if inv['tax_lines']:
        c.setFont(sans, 9.5)
        c.setFillColor(muted)
        c.drawRightString(tot_label_x, y, "Subtotal")
        c.setFont(mono, 9.5)
        c.setFillColor(ink)
        c.drawRightString(right - 6, y, fmt_dollars(inv['subtotal_cents']))
        y -= 15
        for tl in inv['tax_lines']:
            c.setFont(sans, 9.5)
            c.setFillColor(muted)
            c.drawRightString(tot_label_x, y, tl['label'])
            c.setFont(mono, 9.5)
            c.setFillColor(ink)
            c.drawRightString(right - 6, y, fmt_dollars(tl['amount_cents']))
            y -= 15

    c.setStrokeColor(ink)
    c.setLineWidth(0.9)
    c.line(tot_label_x - 60, y + 8, right, y + 8)
    y -= 6
    c.setFont(sans_b, 11)
    c.setFillColor(ink)
    c.drawRightString(tot_label_x, y, "Total Due")
    c.setFont(mono_b, 11.5)
    total_str = fmt_dollars(inv['total_cents']) + (f" {currency}" if currency else "")
    c.drawRightString(right - 6, y, total_str)
    y -= 28

    # ── Payment callout (Pay Online URL + note) ──
    pay_url = inv.get('pay_url') or ''
    if pay_url:
        url_lines = _wrap_text(pay_url, mono, 8, usable_w - 24)
        box_h = 34 + len(url_lines) * 11
        if y - box_h < 60:
            c.showPage()
            y = ph - margin
        c.setFillColor(box_bg)
        c.setStrokeColor(accent)
        c.setLineWidth(0.8)
        c.roundRect(margin, y - box_h + 12, usable_w, box_h, 4, fill=1, stroke=1)
        c.setFont(sans_b, 10)
        c.setFillColor(accent)
        c.drawString(margin + 12, y - 4, "Pay Online by Credit Card / Bank Transfer  ->")
        c.setFont(mono, 8)
        c.setFillColor(ink)
        for idx, uln in enumerate(url_lines):
            c.drawString(margin + 12, y - 19 - idx * 11, uln)
        c.linkURL(pay_url, (margin, y - box_h + 12, right, y + 12), relative=0)
        y -= (box_h + 14)

    for text_block in (inv.get('payment_note'), inv.get('note')):
        if text_block:
            wrapped = _wrap_text(text_block, sans, 9, usable_w)
            if y - len(wrapped) * 12 < 50:
                c.showPage()
                y = ph - margin
            c.setFont(sans, 9)
            c.setFillColor(muted)
            for wln in wrapped:
                c.drawString(margin, y, wln)
                y -= 12
            y -= 8

    # ── Footer ──
    c.setFont(sans, 8)
    c.setFillColor(muted)
    c.drawString(margin, 28, f"{comp['name']}  ·  Invoice {inv['invoice_number']}")
    c.drawRightString(right, 28, "Thank you for your business.")

    c.save()
    return buf.getvalue()

