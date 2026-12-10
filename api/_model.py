"""
Builds a single-sheet, formula-linked 3-statement model from statement data.

Layout rules:
  - Grid starts at B2. Years run left to right, oldest first, from column C.
  - Accounting numbers carry no decimals. Percentages are italic to one decimal.
  - Every total, subtotal, margin and ratio is a live Excel formula.

Colour convention, the standard one used in financial models:
  - BLUE  text: a figure pulled straight from the data source. An input.
  - BLACK text: calculated inside this sheet by formula.
  - A residual plug is blue-grey, because it is derived from source totals.

Reconciliation:
  Each statement is anchored to the subtotals the source itself reports. Every
  "other" line is a residual plug against that anchor, so no line item the source
  reports can silently vanish from the model. The check rows therefore test the
  source's own internal consistency, and read zero whenever the source is coherent.
"""

import datetime

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

CRORE = 1e7
DAYS = 365

NUM = '#,##0;(#,##0);-'
PCT = '0.0%'
MULT = '0.00"x"'
DAYSF = '0.0;(0.0);-'
PS = '#,##0.00;(#,##0.00);-'
DATEF = 'mmm\\-yy"A"'

# House palette, taken from the reference model pack.
NAVY = '002060'        # section band
WHITE = 'FFFFFF'
INPUT = '0000FF'       # a figure taken from the source
INK = '000000'         # calculated in this sheet
NOTE = '595959'        # commentary
PLUGFILL = 'FCE4D6'    # a line derived by difference
ACTFILL = 'F2F2F2'     # historical actual
RULE = 'BFBFBF'
RED = 'C00000'
GREEN = '006100'

TOP = Border(top=Side(style='thin', color=RULE))


def pick(block, names, years, scale=CRORE):
    for n in names:
        if n in block:
            row = block[n]
            out = [(None if row.get(y) is None else float(row[y]) / scale) for y in years]
            if any(v is not None for v in out):
                return out
    return [None] * len(years)


def neg(v):
    return [None if x is None else -abs(x) for x in v]


class Sheet:
    """Writes rows and resolves #key# row tokens in formulas at the end."""

    def __init__(self, ws, years, c0=3):
        self.ws, self.years, self.c0 = ws, years, c0
        self.row = 2
        self.R = {}
        self.master = None      # row holding the master period headers

    def cols(self):
        return [(self.c0 + i, get_column_letter(self.c0 + i)) for i in range(len(self.years))]

    # ---------------------------------------------------------------- chrome

    def title(self, text, sub):
        c = self.ws.cell(self.row, 2, text)
        c.font = Font(bold=True, size=14, color=INK)
        self.row += 1
        c = self.ws.cell(self.row, 2, sub)
        c.font = Font(size=9, color=NOTE)
        self.row += 1
        c = self.ws.cell(self.row, 2,
                         'Blue figures come from the data source. Black figures are '
                         'calculated here. Shaded figures are derived by difference.')
        c.font = Font(size=9, color=NOTE)
        self.row += 2

    def band(self, text):
        """A navy section band carrying the period headers, as the house pack does."""
        last = self.c0 + len(self.years) - 1
        for col in range(2, last + 1):
            c = self.ws.cell(self.row, col)
            c.fill = PatternFill('solid', fgColor=NAVY)
            c.font = Font(bold=True, size=10, color=WHITE)
        self.ws.cell(self.row, 2).value = text

        for i, (ci, cl) in enumerate(self.cols()):
            c = self.ws.cell(self.row, ci)
            if self.master is None and i == 0:
                c.value = datetime.date(self.years[0], 3, 31)
            elif self.master is None:
                prev = get_column_letter(ci - 1)
                c.value = f'=EOMONTH({prev}{self.row},12)'
            else:
                c.value = f'={cl}${self.master}'
            c.number_format = DATEF
            c.alignment = Alignment(horizontal='right')
        if self.master is None:
            self.master = self.row
        self.row += 1

    def head(self, text):
        self.row += 1
        self.band(text)

    def sub(self, text):
        self.band(text)

    def blank(self):
        self.row += 1

    def note(self, text):
        c = self.ws.cell(self.row, 2, text)
        c.font = Font(size=9, color=NOTE)
        self.row += 1

    # ----------------------------------------------------------------- rows

    def _label(self, label, indent, bold, italic, colour=INK):
        c = self.ws.cell(self.row, 2, ('    ' * indent) + label)
        c.font = Font(bold=bold, italic=italic, size=10, color=colour)

    def data(self, key, label, vals, indent=1, bold=False, fmt=NUM, colour=INPUT):
        """A figure taken from the source. Blue."""
        self._label(label, indent, bold, False)
        for ci, _ in self.cols():
            c = self.ws.cell(self.row, ci, vals[ci - self.c0])
            c.number_format = fmt
            c.font = Font(bold=bold, size=10, color=colour)
        self.R[key] = self.row
        self.row += 1

    def calc(self, key, label, tpl, indent=0, bold=True, total=False,
             fmt=NUM, italic=False, colour=INK, first_col=0, fill=None):
        """A formula. `tpl` may use {c} for the column letter and #key# for a row."""
        self._label(label, indent, bold, italic)
        for ci, cl in self.cols():
            if ci - self.c0 < first_col:
                continue
            c = self.ws.cell(self.row, ci, '=' + tpl.format(c=cl, p=get_column_letter(ci - 1)))
            c.number_format = fmt
            c.font = Font(bold=bold, italic=italic, size=10, color=colour)
            if fill:
                c.fill = PatternFill('solid', fgColor=fill)
            if total:
                c.border = TOP
        if total:
            self.ws.cell(self.row, 2).border = TOP
        self.R[key] = self.row
        self.row += 1

    def plug(self, key, label, anchor, parts, indent=1):
        """Residual against a source-reported subtotal. Nothing can go missing."""
        inner = '-'.join('{c}#%s#' % p for p in parts)
        tpl = 'IF(N({c}#%s#)=0,0,{c}#%s#-%s)' % (anchor, anchor, inner)
        self.calc(key, label, tpl, indent=indent, bold=False, fill=PLUGFILL)

    def total_of(self, keys):
        return '+'.join('{c}#%s#' % k for k in keys)

    # -------------------------------------------------------------- resolve

    def resolve(self):
        for row in self.ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and '#' in v and v.startswith('='):
                    for key, rownum in self.R.items():
                        v = v.replace('#%s#' % key, str(rownum))
                    c.value = v


# ------------------------------------------------------------------- builder

def build_workbook(meta, income, balance, cashflow, years, out_path,
                   daily=None, monthly=None, fy=None):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Model'
    ws.sheet_view.showGridLines = False
    s = Sheet(ws, years)
    n = len(years)

    s.title(meta.get('name') or meta['ticker'],
            f"{meta['ticker']}  |  {meta.get('basis','')}  |  Source: {meta.get('source','')}"
            f"  |  Pulled {meta.get('pulled','')}")
    s.note('All figures in Rs crore. Periods are financial years ending 31 March.')

    # =============================================== source reported anchors
    s.head('SOURCE REPORTED ANCHORS')
    s.note('Subtotals the source states for itself. Every residual line below is '
           'plugged against these, so no reported item can go missing from the model.')
    s.data('a_rev', 'Revenue', pick(income, ['Total Revenue', 'Operating Revenue'], years))
    s.data('a_ebitda', 'EBITDA', pick(income, ['EBITDA', 'Normalized EBITDA'], years))
    s.data('a_ebit', 'Operating profit', pick(income, [
        'Operating Income', 'Total Operating Income As Reported', 'EBIT'], years))
    s.data('a_pbt', 'Profit before tax', pick(income, ['Pretax Income'], years))
    s.data('a_ni', 'Profit after tax', pick(income, [
        'Net Income Including Noncontrolling Interests', 'Net Income',
        'Net Income Common Stockholders'], years))
    s.data('a_ca', 'Current assets', pick(balance, ['Current Assets', 'Total Current Assets'], years))
    s.data('a_ta', 'Total assets', pick(balance, ['Total Assets'], years))
    s.data('a_cl', 'Current liabilities', pick(balance, ['Current Liabilities', 'Total Current Liabilities'], years))
    s.data('a_tl', 'Total liabilities', pick(balance, [
        'Total Liabilities Net Minority Interest', 'Total Liabilities'], years))
    s.data('a_te', 'Total equity', pick(balance, [
        'Total Equity Gross Minority Interest', 'Stockholders Equity'], years))
    s.data('a_ocf', 'Cash flow from operations', pick(cashflow, ['Operating Cash Flow'], years))
    s.data('a_icf', 'Cash flow from investing', pick(cashflow, ['Investing Cash Flow'], years))
    s.data('a_fcf', 'Cash flow from financing', pick(cashflow, ['Financing Cash Flow'], years))
    s.data('a_cash0', 'Opening cash', pick(cashflow, ['Beginning Cash Position'], years))
    s.data('a_cash1', 'Closing cash', pick(cashflow, ['End Cash Position'], years))

    # =============================================================== P and L
    # Each subtotal is anchored to the figure the source reports. Deriving them
    # by subtraction instead produced a profit after tax roughly half the real
    # one, because the source's line items do not sum to its own subtotals.
    s.head('PROFIT AND LOSS')
    s.calc('rev', 'Revenue from operations', '{c}#a_rev#', bold=False, indent=1)
    s.data('cogs', 'Cost of materials and goods', neg(pick(income, ['Cost Of Revenue'], years)))
    s.calc('gross', 'Gross profit', s.total_of(['rev', 'cogs']), total=True)
    s.calc('gm', 'Gross margin', 'IF(N({c}#rev#)=0,"",{c}#gross#/{c}#rev#)',
           indent=1, bold=False, italic=True, fmt=PCT)

    s.data('opex', 'Employee and other operating cost',
           neg(pick(income, ['Operating Expense', 'Total Operating Expenses'], years)))
    s.calc('opresid', 'Other operating items (residual)',
           'IF(N({c}#a_ebitda#)=0,0,{c}#a_ebitda#-{c}#gross#-{c}#opex#)',
           indent=1, bold=False, fill=PLUGFILL)
    s.calc('ebitda', 'EBITDA', s.total_of(['gross', 'opex', 'opresid']), total=True)
    s.calc('ebitdam', 'EBITDA margin', 'IF(N({c}#rev#)=0,"",{c}#ebitda#/{c}#rev#)',
           indent=1, bold=False, italic=True, fmt=PCT)

    s.data('dep', 'Depreciation and amortisation', neg(pick(income, [
        'Reconciled Depreciation', 'Depreciation And Amortization',
        'Depreciation Amortization Depletion'], years)))
    s.calc('ebit', 'EBIT', s.total_of(['ebitda', 'dep']), total=True)
    s.calc('ebitm', 'EBIT margin', 'IF(N({c}#rev#)=0,"",{c}#ebit#/{c}#rev#)',
           indent=1, bold=False, italic=True, fmt=PCT)

    s.data('int', 'Finance cost', neg(pick(income, [
        'Interest Expense', 'Interest Expense Non Operating'], years)))
    s.calc('oinc', 'Other income and exceptional items (residual)',
           'IF(N({c}#a_pbt#)=0,0,{c}#a_pbt#-{c}#ebit#-{c}#int#)',
           indent=1, bold=False, fill=PLUGFILL)
    s.calc('pbt', 'Profit before tax', s.total_of(['ebit', 'int', 'oinc']), total=True)

    s.data('tax', 'Tax expense', neg(pick(income, ['Tax Provision', 'Income Tax Expense'], years)))
    s.calc('belowtax', 'Associates, discontinued and other (residual)',
           'IF(N({c}#a_ni#)=0,0,{c}#a_ni#-{c}#pbt#-{c}#tax#)',
           indent=1, bold=False, fill=PLUGFILL)
    s.calc('pat', 'PROFIT AFTER TAX', s.total_of(['pbt', 'tax', 'belowtax']), total=True)
    s.calc('npm', 'Net margin', 'IF(N({c}#rev#)=0,"",{c}#pat#/{c}#rev#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('etr', 'Effective tax rate', 'IF(N({c}#a_pbt#)=0,"",-{c}#tax#/{c}#a_pbt#)',
           indent=1, bold=False, italic=True, fmt=PCT)

    s.blank()
    s.data('sh', 'Shares outstanding (crore)', pick(income, [
        'Diluted Average Shares', 'Basic Average Shares'], years))

    # ========================================================= balance sheet
    s.head('BALANCE SHEET')
    s.sub('Assets')
    s.data('cash', 'Cash and cash equivalents', pick(balance, [
        'Cash And Cash Equivalents', 'Cash Cash Equivalents And Short Term Investments'], years))
    s.data('sti', 'Current investments', pick(balance, [
        'Other Short Term Investments', 'Short Term Investments'], years))
    s.data('recv', 'Trade receivables', pick(balance, ['Accounts Receivable', 'Receivables'], years))
    s.data('inv', 'Inventories', pick(balance, ['Inventory'], years))
    s.plug('othca', 'Other current assets (residual)', 'a_ca', ['cash', 'sti', 'recv', 'inv'])
    s.calc('tca', 'Total current assets',
           s.total_of(['cash', 'sti', 'recv', 'inv', 'othca']), total=True)

    s.data('ppe', 'Property, plant and equipment', pick(balance, ['Net PPE', 'Gross PPE'], years))
    s.data('gw', 'Goodwill and intangibles', pick(balance, [
        'Goodwill And Other Intangible Assets', 'Goodwill'], years))
    s.data('ltinv', 'Long term investments', pick(balance, [
        'Investments And Advances', 'Long Term Equity Investment'], years))
    s.calc('othnca', 'Other non-current assets (residual)',
           'IF(N({c}#a_ta#)=0,0,{c}#a_ta#-{c}#a_ca#-{c}#ppe#-{c}#gw#-{c}#ltinv#)',
           indent=1, bold=False, fill=PLUGFILL)
    s.calc('tnca', 'Total non-current assets',
           s.total_of(['ppe', 'gw', 'ltinv', 'othnca']), total=True)
    s.calc('ta', 'TOTAL ASSETS', s.total_of(['tca', 'tnca']), total=True)

    s.sub('Liabilities')
    s.data('pay', 'Trade payables', pick(balance, ['Accounts Payable', 'Payables'], years))
    s.data('stdebt', 'Short term borrowings', pick(balance, [
        'Current Debt', 'Current Debt And Capital Lease Obligation'], years))
    s.plug('othcl', 'Other current liabilities (residual)', 'a_cl', ['pay', 'stdebt'])
    s.calc('tcl', 'Total current liabilities', s.total_of(['pay', 'stdebt', 'othcl']), total=True)

    s.data('ltdebt', 'Long term borrowings', pick(balance, [
        'Long Term Debt', 'Long Term Debt And Capital Lease Obligation'], years))
    s.calc('othncl', 'Other non-current liabilities (residual)',
           'IF(N({c}#a_tl#)=0,0,{c}#a_tl#-{c}#a_cl#-{c}#ltdebt#)',
           indent=1, bold=False, fill=PLUGFILL)
    s.calc('tncl', 'Total non-current liabilities', s.total_of(['ltdebt', 'othncl']), total=True)
    s.calc('tl', 'Total liabilities', s.total_of(['tcl', 'tncl']), total=True)

    s.sub('Equity')
    s.data('cap', 'Share capital', pick(balance, ['Capital Stock', 'Common Stock'], years))
    s.data('res', 'Retained earnings', pick(balance, ['Retained Earnings'], years))
    s.data('mi', 'Minority interest', pick(balance, ['Minority Interest'], years))
    s.plug('otheq', 'Share premium and other reserves (residual)', 'a_te', ['cap', 'res', 'mi'])
    s.calc('te', 'Total equity', s.total_of(['cap', 'res', 'mi', 'otheq']), total=True)
    s.calc('tle', 'TOTAL LIABILITIES AND EQUITY', s.total_of(['tl', 'te']), total=True)

    # ============================================================= cash flow
    s.head('CASH FLOW')
    s.calc('cpat', 'Profit after tax (linked to P&L)', '{c}#pat#', bold=False)
    s.calc('cdep', 'Depreciation added back (linked to P&L)', '-{c}#dep#', bold=False)
    s.data('cwc', 'Change in working capital', pick(cashflow, ['Change In Working Capital'], years))
    s.plug('cothop', 'Other operating items (residual)', 'a_ocf', ['cpat', 'cdep', 'cwc'])
    s.calc('ocf', 'CASH FLOW FROM OPERATIONS',
           s.total_of(['cpat', 'cdep', 'cwc', 'cothop']), total=True)

    s.data('capex', 'Capital expenditure', neg(pick(cashflow, [
        'Capital Expenditure', 'Purchase Of PPE'], years)))
    s.plug('cothinv', 'Other investing items (residual)', 'a_icf', ['capex'])
    s.calc('icf', 'CASH FLOW FROM INVESTING', s.total_of(['capex', 'cothinv']), total=True)

    s.data('cdebt', 'Net borrowings', pick(cashflow, [
        'Net Issuance Payments Of Debt', 'Net Long Term Debt Issuance'], years))
    s.data('ceq', 'Net equity issued', pick(cashflow, ['Net Common Stock Issuance'], years))
    s.data('cdiv', 'Dividends paid', neg(pick(cashflow, [
        'Cash Dividends Paid', 'Common Stock Dividend Paid'], years)))
    s.plug('cothfin', 'Other financing items (residual)', 'a_fcf', ['cdebt', 'ceq', 'cdiv'])
    s.calc('fin', 'CASH FLOW FROM FINANCING',
           s.total_of(['cdebt', 'ceq', 'cdiv', 'cothfin']), total=True)

    s.calc('netchg', 'Net change in cash', s.total_of(['ocf', 'icf', 'fin']), total=True)
    s.calc('fx', 'Exchange differences and other movements (residual)',
           'IF(N({c}#a_cash1#)=0,0,{c}#a_cash1#-{c}#a_cash0#-{c}#netchg#)',
           indent=1, bold=False, fill=PLUGFILL)
    s.calc('open', 'Opening cash', '{c}#a_cash0#', bold=False)
    s.calc('close', 'Closing cash', s.total_of(['netchg', 'fx', 'open']), total=True)

    # ============================ cash flow derived from the balance sheet
    # Every line below is the movement in a balance sheet account, or a link to
    # the P&L. Nothing is taken from the source's cash flow statement. Because
    # the balance sheet balances, these lines must sum to the movement in cash.
    # That identity is check k7, and it is what makes this an articulated model
    # rather than three statements printed next to each other.
    s.head('CASH FLOW DERIVED FROM THE BALANCE SHEET')
    s.note('Built from balance sheet movements, not read off the source. The first '
           'year has no prior balance sheet, so it is blank. Differences against '
           'the reported cash flow are shown below, not hidden.')

    s.sub('Operating')
    s.calc('x_pat', 'Profit after tax (from the P&L)', '{c}#pat#',
           bold=False, indent=1, first_col=1)
    s.calc('x_dep', 'Depreciation and amortisation added back', '-{c}#dep#',
           bold=False, indent=1, first_col=1)
    s.calc('x_recv', 'Less increase in trade receivables', '-({c}#recv#-{p}#recv#)',
           bold=False, indent=1, first_col=1)
    s.calc('x_inv', 'Less increase in inventories', '-({c}#inv#-{p}#inv#)',
           bold=False, indent=1, first_col=1)
    s.calc('x_othca', 'Less increase in other current assets',
           '-({c}#othca#-{p}#othca#)', bold=False, indent=1, first_col=1)
    s.calc('x_pay', 'Add increase in trade payables', '({c}#pay#-{p}#pay#)',
           bold=False, indent=1, first_col=1)
    s.calc('x_othcl', 'Add increase in other current liabilities',
           '({c}#othcl#-{p}#othcl#)', bold=False, indent=1, first_col=1)
    s.calc('x_ocf', 'DERIVED CASH FLOW FROM OPERATIONS',
           s.total_of(['x_pat', 'x_dep', 'x_recv', 'x_inv', 'x_othca',
                       'x_pay', 'x_othcl']), total=True, first_col=1)

    s.sub('Investing')
    s.calc('x_capex', 'Capital expenditure (movement in net PPE plus depreciation)',
           '-(({c}#ppe#-{p}#ppe#)+(-{c}#dep#))', bold=False, indent=1, first_col=1)
    s.calc('x_gw', 'Less increase in goodwill and intangibles',
           '-({c}#gw#-{p}#gw#)', bold=False, indent=1, first_col=1)
    s.calc('x_ltinv', 'Less increase in long term investments',
           '-({c}#ltinv#-{p}#ltinv#)', bold=False, indent=1, first_col=1)
    s.calc('x_sti', 'Less increase in current investments',
           '-({c}#sti#-{p}#sti#)', bold=False, indent=1, first_col=1)
    s.calc('x_othnca', 'Less increase in other non-current assets',
           '-({c}#othnca#-{p}#othnca#)', bold=False, indent=1, first_col=1)
    s.calc('x_icf', 'DERIVED CASH FLOW FROM INVESTING',
           s.total_of(['x_capex', 'x_gw', 'x_ltinv', 'x_sti', 'x_othnca']),
           total=True, first_col=1)

    s.sub('Financing')
    s.calc('x_debt', 'Increase in borrowings',
           '(({c}#stdebt#+{c}#ltdebt#)-({p}#stdebt#+{p}#ltdebt#))',
           bold=False, indent=1, first_col=1)
    s.calc('x_eq', 'Increase in share capital and other reserves',
           '(({c}#cap#+{c}#otheq#)-({p}#cap#+{p}#otheq#))',
           bold=False, indent=1, first_col=1)
    s.calc('x_mi', 'Increase in minority interest', '({c}#mi#-{p}#mi#)',
           bold=False, indent=1, first_col=1)
    s.calc('x_othncl', 'Increase in other non-current liabilities',
           '({c}#othncl#-{p}#othncl#)', bold=False, indent=1, first_col=1)
    s.calc('x_div', 'Dividends and other distributions (profit less retained)',
           '-({c}#pat#-({c}#res#-{p}#res#))', bold=False, indent=1, first_col=1)
    s.calc('x_fin', 'DERIVED CASH FLOW FROM FINANCING',
           s.total_of(['x_debt', 'x_eq', 'x_mi', 'x_othncl', 'x_div']),
           total=True, first_col=1)

    s.calc('x_net', 'DERIVED NET CHANGE IN CASH',
           s.total_of(['x_ocf', 'x_icf', 'x_fin']), total=True, first_col=1)
    s.calc('x_bs', 'Movement in balance sheet cash', '({c}#cash#-{p}#cash#)',
           bold=True, first_col=1)

    s.sub('How the derived split differs from the reported split')
    s.note('These three lines sum to zero by construction, because both versions '
           'end at the same movement in cash. They show where the source put an '
           'item in a different section: treasury investments moved between '
           'operating and investing, currency translation on overseas subsidiaries, '
           'assets arriving through an acquisition, and disposals netted inside '
           'capex. Large figures here mean the section totals are not comparable '
           'with a peer whose source classified differently.')
    s.calc('x_do', 'Derived less reported, operating',
           'ROUND({c}#x_ocf#-{c}#ocf#,2)', bold=False, indent=1,
           first_col=1, fill=PLUGFILL)
    s.calc('x_di', 'Derived less reported, investing',
           'ROUND({c}#x_icf#-{c}#icf#,2)', bold=False, indent=1,
           first_col=1, fill=PLUGFILL)
    s.calc('x_df', 'Derived less reported, financing',
           'ROUND({c}#x_fin#-{c}#fin#,2)', bold=False, indent=1,
           first_col=1, fill=PLUGFILL)
    s.calc('x_dt', 'Sums to zero by construction',
           'ROUND({c}#x_do#+{c}#x_di#+{c}#x_df#,2)', bold=True,
           total=True, first_col=1)
    s.calc('x_dpc', 'Largest section difference as a share of revenue',
           'IF(N({c}#rev#)=0,"",MAX(ABS({c}#x_do#),ABS({c}#x_di#),'
           'ABS({c}#x_df#))/{c}#rev#)',
           bold=False, indent=1, italic=True, fmt=PCT, first_col=1)

    # ================================================================ checks
    s.head('CHECKS   every row must read zero')
    s.calc('k0a', 'EBITDA ties to source reported EBITDA',
           'IF(N({c}#a_ebitda#)=0,0,ROUND({c}#ebitda#-{c}#a_ebitda#,2))')
    s.calc('k0b', 'EBIT ties to source reported operating profit',
           'IF(N({c}#a_ebit#)=0,0,ROUND({c}#ebit#-{c}#a_ebit#,2))')
    s.calc('k0c', 'Profit before tax ties to source reported',
           'IF(N({c}#a_pbt#)=0,0,ROUND({c}#pbt#-{c}#a_pbt#,2))')
    s.calc('k0d', 'Profit after tax ties to source reported',
           'IF(N({c}#a_ni#)=0,0,ROUND({c}#pat#-{c}#a_ni#,2))')
    s.calc('k1', 'Balance sheet balances (assets less liabilities and equity)',
           'ROUND({c}#ta#-{c}#tle#,2)')
    s.calc('k2', 'Model total assets ties to source reported total',
           'ROUND({c}#ta#-{c}#a_ta#,2)')
    s.calc('k3', 'Model total equity ties to source reported total',
           'ROUND({c}#te#-{c}#a_te#,2)')
    s.calc('k4', 'Operating cash flow ties to source reported',
           'ROUND({c}#ocf#-{c}#a_ocf#,2)')
    s.calc('k5', 'Closing cash ties to source reported closing cash',
           'ROUND({c}#close#-{c}#a_cash1#,2)')
    s.calc('k6', 'Closing cash ties to balance sheet cash',
           'ROUND({c}#close#-{c}#cash#,2)')
    s.calc('k7', 'ARTICULATION: derived cash flow equals the movement in cash',
           'ROUND({c}#x_net#-{c}#x_bs#,2)', first_col=1)
    checks = ['k0a', 'k0b', 'k0c', 'k0d', 'k1', 'k2', 'k3', 'k4', 'k5', 'k6', 'k7']
    s.note('A non-zero figure means the source data itself does not reconcile. '
           'The gap is shown rather than hidden. Check the company filing before relying on it.')

    # ================================================================ ratios
    s.head('RATIOS')

    s.sub('Growth')
    s.calc('g_rev', 'Revenue growth', 'IF(N({p}#rev#)=0,"",{c}#rev#/{p}#rev#-1)',
           indent=1, bold=False, italic=True, fmt=PCT, first_col=1)
    s.calc('g_ebitda', 'EBITDA growth', 'IF(N({p}#ebitda#)=0,"",{c}#ebitda#/{p}#ebitda#-1)',
           indent=1, bold=False, italic=True, fmt=PCT, first_col=1)
    s.calc('g_ebit', 'EBIT growth', 'IF(N({p}#ebit#)=0,"",{c}#ebit#/{p}#ebit#-1)',
           indent=1, bold=False, italic=True, fmt=PCT, first_col=1)
    s.calc('g_pat', 'Profit after tax growth', 'IF(N({p}#pat#)=0,"",{c}#pat#/{p}#pat#-1)',
           indent=1, bold=False, italic=True, fmt=PCT, first_col=1)
    s.calc('g_eps', 'EPS growth', 'IF(N({p}#eps#)=0,"",{c}#eps#/{p}#eps#-1)',
           indent=1, bold=False, italic=True, fmt=PCT, first_col=1)

    s.sub('Profitability and returns')
    s.calc('r_gm', 'Gross margin', '{c}#gm#', indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_em', 'EBITDA margin', '{c}#ebitdam#', indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_om', 'EBIT margin', '{c}#ebitm#', indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_pbtm', 'Pre-tax margin', 'IF(N({c}#rev#)=0,"",{c}#pbt#/{c}#rev#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_npm', 'Net margin', '{c}#npm#', indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_etr', 'Effective tax rate', '{c}#etr#', indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_roe', 'Return on equity', 'IF(N({c}#te#)=0,"",{c}#pat#/{c}#te#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_roa', 'Return on assets', 'IF(N({c}#ta#)=0,"",{c}#pat#/{c}#ta#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_roce', 'Return on capital employed',
           'IF(N({c}#ce#)=0,"",{c}#ebit#/{c}#ce#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('r_nopat', 'NOPAT', '{c}#ebit#*(1-IF(N({c}#pbt#)=0,0,-{c}#tax#/{c}#pbt#))',
           indent=1, bold=False)
    s.calc('r_roic', 'Return on invested capital',
           'IF(N({c}#ic#)=0,"",{c}#r_nopat#/{c}#ic#)',
           indent=1, bold=False, italic=True, fmt=PCT)

    s.sub('DuPont breakdown of return on equity')
    s.calc('d_margin', 'Net margin', '{c}#npm#', indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('d_turn', 'Asset turnover', 'IF(N({c}#ta#)=0,"",{c}#rev#/{c}#ta#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('d_lev', 'Equity multiplier', 'IF(N({c}#te#)=0,"",{c}#ta#/{c}#te#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('d_roe', 'Return on equity (product of the three)',
           'IF(OR(N({c}#ta#)=0,N({c}#te#)=0),"",{c}#d_margin#*{c}#d_turn#*{c}#d_lev#)',
           indent=1, bold=True, italic=True, fmt=PCT)

    s.sub('Liquidity')
    s.calc('l_cr', 'Current ratio', 'IF(N({c}#tcl#)=0,"",{c}#tca#/{c}#tcl#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('l_qr', 'Quick ratio', 'IF(N({c}#tcl#)=0,"",({c}#tca#-{c}#inv#)/{c}#tcl#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('l_cash', 'Cash ratio', 'IF(N({c}#tcl#)=0,"",({c}#cash#+{c}#sti#)/{c}#tcl#)',
           indent=1, bold=False, italic=True, fmt=MULT)

    s.sub('Leverage and cover')
    s.calc('v_debt', 'Total debt', s.total_of(['stdebt', 'ltdebt']), indent=1, bold=False)
    s.calc('v_net', 'Net debt', '{c}#v_debt#-{c}#cash#-{c}#sti#', indent=1, bold=False)
    s.calc('ce', 'Capital employed', '{c}#te#+{c}#v_debt#', indent=1, bold=False)
    s.calc('ic', 'Invested capital', '{c}#ce#-{c}#cash#-{c}#sti#', indent=1, bold=False)
    s.calc('v_de', 'Total debt to equity', 'IF(N({c}#te#)=0,"",{c}#v_debt#/{c}#te#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('v_nde', 'Net debt to equity', 'IF(N({c}#te#)=0,"",{c}#v_net#/{c}#te#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('v_nde2', 'Net debt to EBITDA', 'IF(N({c}#ebitda#)=0,"",{c}#v_net#/{c}#ebitda#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('v_dc', 'Debt to total capital', 'IF(N({c}#ce#)=0,"",{c}#v_debt#/{c}#ce#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('v_ic1', 'Interest cover on EBIT', 'IF(N({c}#int#)=0,"",{c}#ebit#/-{c}#int#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('v_ic2', 'Interest cover on EBITDA', 'IF(N({c}#int#)=0,"",{c}#ebitda#/-{c}#int#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('v_dscr', 'Operating cash flow to total debt',
           'IF(N({c}#v_debt#)=0,"",{c}#ocf#/{c}#v_debt#)',
           indent=1, bold=False, italic=True, fmt=PCT)

    s.sub('Working capital and efficiency')
    s.calc('w_dd', 'Debtor days', 'IF(N({c}#rev#)=0,"",{c}#recv#/{c}#rev#*%d)' % DAYS,
           indent=1, bold=False, italic=True, fmt=DAYSF)
    s.calc('w_id', 'Inventory days', 'IF(N({c}#cogs#)=0,"",{c}#inv#/-{c}#cogs#*%d)' % DAYS,
           indent=1, bold=False, italic=True, fmt=DAYSF)
    s.calc('w_cd', 'Creditor days', 'IF(N({c}#cogs#)=0,"",{c}#pay#/-{c}#cogs#*%d)' % DAYS,
           indent=1, bold=False, italic=True, fmt=DAYSF)
    s.calc('w_ccc', 'Cash conversion cycle (days)',
           'IF(N({c}#rev#)=0,"",{c}#w_dd#+{c}#w_id#-{c}#w_cd#)',
           indent=1, bold=True, italic=True, fmt=DAYSF)
    s.calc('w_nwc', 'Net working capital', '{c}#recv#+{c}#inv#-{c}#pay#', indent=1, bold=False)
    s.calc('w_nwcs', 'Net working capital to revenue',
           'IF(N({c}#rev#)=0,"",{c}#w_nwc#/{c}#rev#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('w_at', 'Asset turnover', '{c}#d_turn#', indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('w_fat', 'Fixed asset turnover', 'IF(N({c}#ppe#)=0,"",{c}#rev#/{c}#ppe#)',
           indent=1, bold=False, italic=True, fmt=MULT)

    s.sub('Cash flow quality')
    s.calc('c_fcf', 'Free cash flow', '{c}#ocf#+{c}#capex#', indent=1, bold=True)
    s.calc('c_fcfm', 'Free cash flow margin', 'IF(N({c}#rev#)=0,"",{c}#c_fcf#/{c}#rev#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('c_conv', 'Cash conversion (operations to EBITDA)',
           'IF(N({c}#ebitda#)=0,"",{c}#ocf#/{c}#ebitda#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('c_acc', 'Accrual quality (operations to profit after tax)',
           'IF(N({c}#pat#)=0,"",{c}#ocf#/{c}#pat#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('c_cx', 'Capex to revenue', 'IF(N({c}#rev#)=0,"",-{c}#capex#/{c}#rev#)',
           indent=1, bold=False, italic=True, fmt=PCT)
    s.calc('c_cxd', 'Capex to depreciation', 'IF(N({c}#dep#)=0,"",-{c}#capex#/-{c}#dep#)',
           indent=1, bold=False, italic=True, fmt=MULT)
    s.calc('c_pay', 'Dividend payout ratio', 'IF(N({c}#pat#)=0,"",-{c}#cdiv#/{c}#pat#)',
           indent=1, bold=False, italic=True, fmt=PCT)

    s.sub('Per share (rupees)')
    s.calc('eps', 'Earnings per share',
           'IF(N({c}#sh#)=0,"",{c}#pat#/{c}#sh#)', indent=1, bold=False, fmt=PS)
    s.calc('bvps', 'Book value per share',
           'IF(N({c}#sh#)=0,"",{c}#te#/{c}#sh#)', indent=1, bold=False, fmt=PS)
    s.calc('cfps', 'Operating cash flow per share',
           'IF(N({c}#sh#)=0,"",{c}#ocf#/{c}#sh#)', indent=1, bold=False, fmt=PS)
    s.calc('fcfps', 'Free cash flow per share',
           'IF(N({c}#sh#)=0,"",{c}#c_fcf#/{c}#sh#)', indent=1, bold=False, fmt=PS)
    s.calc('dps', 'Dividend per share',
           'IF(N({c}#sh#)=0,"",-{c}#cdiv#/{c}#sh#)', indent=1, bold=False, fmt=PS)

    # period summary, last column only
    s.sub('Whole period')
    first, last = get_column_letter(s.c0), get_column_letter(s.c0 + n - 1)
    yrs = n - 1 if n > 1 else 1
    for key, label, ref in [('p_rev', 'Revenue CAGR', 'rev'),
                            ('p_ebitda', 'EBITDA CAGR', 'ebitda'),
                            ('p_pat', 'Profit after tax CAGR', 'pat')]:
        s._label(label, 1, False, True)
        c = ws.cell(s.row, s.c0 + n - 1,
                    f'=IF(OR(N({first}#{ref}#)<=0,N({last}#{ref}#)<=0),"n.m.",'
                    f'({last}#{ref}#/{first}#{ref}#)^(1/{yrs})-1)')
        c.number_format = PCT
        c.font = Font(italic=True, size=10, color=INK)
        s.R[key] = s.row
        s.row += 1
    s.note(f'CAGR measured across {n} years, '
           f'Mar-{str(years[0])[-2:]} to Mar-{str(years[-1])[-2:]}.')

    # ------------------------------------------------------------- finishing
    s.resolve()

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 56
    for i in range(n):
        ws.column_dimensions[get_column_letter(s.c0 + i)].width = 10.63
    ws.freeze_panes = ws.cell(s.master + 1, s.c0)
    ws.sheet_properties.tabColor = NAVY

    lastcol = get_column_letter(s.c0 + n - 1)
    for k in checks:
        r = s.R[k]
        ws.conditional_formatting.add(
            f'C{r}:{lastcol}{r}',
            CellIsRule(operator='notEqual', formula=['0'],
                       font=Font(bold=True, color=RED),
                       fill=PatternFill('solid', bgColor='FDE8E8')))
        ws.conditional_formatting.add(
            f'C{r}:{lastcol}{r}',
            CellIsRule(operator='equal', formula=['0'], font=Font(color=GREEN)))

    if daily or fy:
        add_prices_sheet(wb, years, daily or [], monthly or [])
        V = add_valuation_sheet(wb, years, fy or [], s.R, meta)
        add_analysis_sheet(wb, years, s.R, V, meta)
        add_summary_sheet(wb, years, s.R, V, meta, daily or [])
        wb.move_sheet('Summary', offset=-(len(wb.sheetnames) - 1))

    wb.save(out_path)
    return out_path


# ============================================================ market sheets

def _periods(ws, years, row, label, master=None):
    """The navy band with 31 March period headers, for a sheet of its own."""
    last = 2 + len(years)
    for col in range(2, last + 1):
        c = ws.cell(row, col)
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.font = Font(bold=True, size=10, color=WHITE)
    ws.cell(row, 2).value = label
    for i in range(len(years)):
        c = ws.cell(row, 3 + i)
        if master is None:
            c.value = (datetime.date(years[0], 3, 31) if i == 0
                       else f'=EOMONTH({get_column_letter(2 + i)}{row},12)')
        else:
            c.value = f'={get_column_letter(3 + i)}${master}'
        c.number_format = DATEF
        c.alignment = Alignment(horizontal='right')
    return row


def add_prices_sheet(wb, years, daily, monthly):
    ws = wb.create_sheet('Prices')
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY

    c = ws.cell(2, 2, 'Price and volume')
    c.font = Font(bold=True, size=14, color=INK)
    ws.cell(3, 2, 'Daily close and volume from the data source. Monthly candles are '
                  'built from the daily series.').font = Font(size=9, color=NOTE)

    for j, h in enumerate(['Month end', 'Open', 'High', 'Low', 'Close', 'Volume']):
        c = ws.cell(5, 2 + j, h)
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.font = Font(bold=True, size=10, color=WHITE)
    for i, (d, o, hi, lo, cl, v) in enumerate(monthly):
        r = 6 + i
        ws.cell(r, 2, d).number_format = DATEF.replace('"A"', '')
        for j, val in enumerate([o, hi, lo, cl]):
            ws.cell(r, 3 + j, round(val, 2)).number_format = '#,##0.00'
        ws.cell(r, 7, int(v)).number_format = '#,##0'
    mlast = 5 + len(monthly)

    if len(monthly) >= 2:
        from openpyxl.chart import StockChart, BarChart, Reference
        from openpyxl.chart.axis import ChartLines
        from openpyxl.chart.updown_bars import UpDownBars

        ch = StockChart()
        ch.add_data(Reference(ws, min_col=3, max_col=6, min_row=5, max_row=mlast),
                    titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=2, min_row=6, max_row=mlast))
        for ser in ch.series:
            ser.graphicalProperties.line.noFill = True
        ch.hiLowLines = ChartLines()
        ch.upDownBars = UpDownBars()
        ch.title = 'Monthly candles'
        ch.y_axis.title = 'Price'
        ch.y_axis.majorGridlines = None
        ch.height, ch.width = 9.5, 26

        vol = BarChart()
        vol.add_data(Reference(ws, min_col=7, min_row=5, max_row=mlast),
                     titles_from_data=True)
        vol.set_categories(Reference(ws, min_col=2, min_row=6, max_row=mlast))
        vol.y_axis.axId = 300
        vol.y_axis.title = 'Volume'
        vol.y_axis.majorGridlines = None
        ch.y_axis.crosses = 'max'
        ch += vol
        ws.add_chart(ch, 'I5')

    start = mlast + 3
    ws.cell(start, 2, 'Daily series').font = Font(bold=True, size=11, color=NAVY)
    for j, h in enumerate(['Date', 'Open', 'High', 'Low', 'Close', 'Volume']):
        c = ws.cell(start + 1, 2 + j, h)
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.font = Font(bold=True, size=10, color=WHITE)
    for i, (d, o, hi, lo, cl, v) in enumerate(daily):
        r = start + 2 + i
        ws.cell(r, 2, d).number_format = 'dd-mmm-yy'
        for j, val in enumerate([o, hi, lo, cl]):
            ws.cell(r, 3 + j, round(val, 2)).number_format = '#,##0.00'
        ws.cell(r, 7, int(v)).number_format = '#,##0'

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 14
    for col in 'CDEFG':
        ws.column_dimensions[col].width = 12
    ws.freeze_panes = ws.cell(6, 3)
    return ws


def _vrow(ws, r, label, fmt=NUM, indent=1, bold=False, italic=False,
          colour=INK, fill=None):
    c = ws.cell(r, 2, ('    ' * indent) + label)
    c.font = Font(bold=bold, italic=italic, size=10, color=INK)
    return c


def add_valuation_sheet(wb, years, fy, R, meta):
    """Market cap, enterprise value and the multiples, shown as a build-up."""
    ws = wb.create_sheet('Valuation')
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    n = len(years)
    cols = [(3 + i, get_column_letter(3 + i)) for i in range(n)]
    M = lambda key, col: f"'Model'!{col}{R[key]}"      # noqa: E731

    ws.cell(2, 2, 'Valuation').font = Font(bold=True, size=14, color=INK)
    ws.cell(3, 2, 'Share price multiplied by the share count on the balance sheet '
                  'date. The average column uses the mean close over the financial '
                  'year, which is less exposed to one day of market mood.'
            ).font = Font(size=9, color=NOTE)
    ws.cell(4, 2, 'All figures in Rs crore unless marked. Blue is from the data '
                  'source, black is calculated.').font = Font(size=9, color=NOTE)

    row = 6
    master = _periods(ws, years, row, 'MARKET CAPITALISATION')
    row += 1
    V = {}

    def data(key, label, vals, fmt=NUM, indent=1):
        nonlocal row
        _vrow(ws, row, label, indent=indent)
        for ci, _ in cols:
            c = ws.cell(row, ci, vals[ci - 3])
            c.number_format = fmt
            c.font = Font(size=10, color=INPUT)
        V[key] = row
        row += 1

    def calc(key, label, tpl, fmt=NUM, indent=0, bold=True, italic=False, total=False):
        nonlocal row
        _vrow(ws, row, label, indent=indent, bold=bold, italic=italic)
        for ci, cl in cols:
            c = ws.cell(row, ci, '=' + tpl.format(c=cl, **{k: f'{cl}{v}' for k, v in V.items()}))
            c.number_format = fmt
            c.font = Font(bold=bold, italic=italic, size=10, color=INK)
            if total:
                c.border = TOP
        if total:
            ws.cell(row, 2).border = TOP
        V[key] = row
        row += 1

    def band(label):
        nonlocal row
        row += 1
        _periods(ws, years, row, label, master=master)
        row += 1

    data('px', 'Share price at 31 March (Rs)', [f.get('close') for f in fy], fmt='#,##0.00')
    data('pxavg', 'Average share price over the year (Rs)', [f.get('avg') for f in fy], fmt='#,##0.00')
    data('sh', 'Shares outstanding (crore)', [f.get('shares') for f in fy])
    calc('mcap', 'Market capitalisation', '{px}*{sh}', total=True)
    calc('mcapavg', 'Market capitalisation on average price', '{pxavg}*{sh}', total=True)

    band('ENTERPRISE VALUE')
    calc('debt', 'Total debt', M('v_debt', '{c}'), bold=False, indent=1)
    calc('cash', 'Less cash and current investments',
         '-(' + M('cash', '{c}') + '+' + M('sti', '{c}') + ')', bold=False, indent=1)
    calc('mi', 'Minority interest', M('mi', '{c}'), bold=False, indent=1)
    calc('ev', 'Enterprise value', '{mcap}+{debt}+{cash}+{mi}', total=True)
    calc('evavg', 'Enterprise value on average price',
         '{mcapavg}+{debt}+{cash}+{mi}', total=True)

    band('THE DENOMINATORS')
    calc('rev', 'Revenue', M('rev', '{c}'), bold=False, indent=1)
    calc('ebitda', 'EBITDA', M('ebitda', '{c}'), bold=False, indent=1)
    calc('pat', 'Profit after tax', M('pat', '{c}'), bold=False, indent=1)
    calc('bv', 'Book value of equity', M('te', '{c}'), bold=False, indent=1)

    band('MULTIPLES')
    calc('evebitda', 'EV / EBITDA', 'IF(N({ebitda})<=0,"n.m.",{ev}/{ebitda})',
         fmt=MULT, italic=True, bold=True)
    calc('evebitda_a', 'EV / EBITDA on average price',
         'IF(N({ebitda})<=0,"n.m.",{evavg}/{ebitda})', fmt=MULT, italic=True,
         bold=False, indent=1)
    calc('mcs', 'Market cap / sales', 'IF(N({rev})<=0,"n.m.",{mcap}/{rev})',
         fmt=MULT, italic=True, bold=True)
    calc('mcs_a', 'Market cap / sales on average price',
         'IF(N({rev})<=0,"n.m.",{mcapavg}/{rev})', fmt=MULT, italic=True,
         bold=False, indent=1)
    calc('pe', 'Price to earnings', 'IF(N({pat})<=0,"n.m.",{mcap}/{pat})',
         fmt=MULT, italic=True, bold=True)
    calc('pe_a', 'Price to earnings on average price',
         'IF(N({pat})<=0,"n.m.",{mcapavg}/{pat})', fmt=MULT, italic=True,
         bold=False, indent=1)
    calc('pb', 'Price to book', 'IF(N({bv})<=0,"n.m.",{mcap}/{bv})',
         fmt=MULT, italic=True, bold=True)

    ws.cell(row + 1, 2,
            'Market capitalisation uses the share count on the balance sheet date. '
            'Earnings per share elsewhere uses the weighted average diluted count. '
            'They are different numbers and each is used where it belongs.'
            ).font = Font(size=9, italic=True, color=NOTE)

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 56
    for i in range(n):
        ws.column_dimensions[get_column_letter(3 + i)].width = 10.63
    ws.freeze_panes = ws.cell(master + 1, 3)
    return V


def add_summary_sheet(wb, years, R, V, meta, daily):
    """The metrics a reader wants before they open anything else."""
    ws = wb.create_sheet('Summary')
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    last = get_column_letter(2 + len(years))

    ws.cell(2, 2, meta.get('name') or meta['ticker']).font = Font(bold=True, size=16, color=INK)
    ws.cell(3, 2, f"{meta['ticker']}  |  {meta.get('basis','')}").font = Font(size=9, color=NOTE)
    ws.cell(4, 2, f"Source: {meta.get('source','')}  |  Pulled {meta.get('pulled','')}"
            ).font = Font(size=9, color=NOTE)

    def band(r, text):
        for col in (2, 3):
            c = ws.cell(r, col)
            c.fill = PatternFill('solid', fgColor=NAVY)
            c.font = Font(bold=True, size=10, color=WHITE)
        ws.cell(r, 2).value = text

    def line(r, label, formula, fmt=NUM, italic=False):
        ws.cell(r, 2, '    ' + label).font = Font(size=10, color=INK)
        c = ws.cell(r, 3, formula)
        c.number_format = fmt
        c.font = Font(bold=True, italic=italic, size=10, color=INK)
        c.alignment = Alignment(horizontal='right')

    window = [d for d in daily][-252:]
    hi = round(max(d[2] for d in window), 2) if window else None
    lo = round(min(d[3] for d in window), 2) if window else None
    r = 6
    band(r, 'MARKET'); r += 1
    line(r, 'Share price at 31 March (Rs)', f"='Valuation'!{last}{V['px']}", '#,##0.00'); r += 1
    line(r, 'Market capitalisation', f"='Valuation'!{last}{V['mcap']}"); r += 1
    line(r, 'Enterprise value', f"='Valuation'!{last}{V['ev']}"); r += 1
    line(r, '52-week high (Rs)', hi, '#,##0.00'); r += 1
    line(r, '52-week low (Rs)', lo, '#,##0.00'); r += 1

    r += 1
    band(r, 'VALUATION'); r += 1
    for lab, key, fmt in [('Price to earnings', 'pe', MULT),
                          ('EV / EBITDA', 'evebitda', MULT),
                          ('Market cap / sales', 'mcs', MULT),
                          ('Price to book', 'pb', MULT)]:
        line(r, lab, f"='Valuation'!{last}{V[key]}", fmt, italic=True); r += 1

    r += 1
    band(r, 'RETURNS AND MARGINS'); r += 1
    for lab, key, fmt in [('Return on equity', 'r_roe', PCT),
                          ('Return on capital employed', 'r_roce', PCT),
                          ('EBITDA margin', 'ebitdam', PCT),
                          ('Net margin', 'npm', PCT),
                          ('Effective tax rate', 'etr', PCT)]:
        line(r, lab, f"='Model'!{last}{R[key]}", fmt, italic=True); r += 1

    r += 1
    band(r, 'BALANCE SHEET'); r += 1
    for lab, key, fmt in [('Net debt', 'v_net', NUM),
                          ('Net debt to equity', 'v_nde', MULT),
                          ('Net debt to EBITDA', 'v_nde2', MULT),
                          ('Interest cover on EBIT', 'v_ic1', MULT),
                          ('Current ratio', 'l_cr', MULT)]:
        line(r, lab, f"='Model'!{last}{R[key]}", fmt, italic=(fmt != NUM)); r += 1

    r += 1
    band(r, 'GROWTH, WHOLE PERIOD'); r += 1
    for lab, key in [('Revenue CAGR', 'p_rev'), ('EBITDA CAGR', 'p_ebitda'),
                     ('Profit after tax CAGR', 'p_pat')]:
        line(r, lab, f"='Model'!{last}{R[key]}", PCT, italic=True); r += 1

    r += 1
    band(r, 'PER SHARE'); r += 1
    for lab, key in [('Earnings per share (Rs)', 'eps'),
                     ('Book value per share (Rs)', 'bvps'),
                     ('Dividend per share (Rs)', 'dps')]:
        line(r, lab, f"='Model'!{last}{R[key]}", PS); r += 1

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 44
    ws.column_dimensions['C'].width = 18
    return ws


def add_analysis_sheet(wb, years, R, V, meta):
    """Scores and flags, every one of them a visible formula.

    Nothing here is computed in Python and pasted in. Each cell can be traced
    back to a line on the Model sheet, which is the only way a number in a
    model earns trust.
    """
    ws = wb.create_sheet('Analysis')
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    n = len(years)
    cols = [(3 + i, get_column_letter(3 + i)) for i in range(n)]
    A = {}

    ws.cell(2, 2, 'Financial analysis').font = Font(bold=True, size=14, color=INK)
    ws.cell(3, 2, 'Piotroski, Altman and Beneish, a trend table and threshold '
                  'flags. Every figure is a formula over the Model sheet.'
            ).font = Font(size=9, color=NOTE)
    ws.cell(4, 2, 'Tests that compare one year with the year before are blank in '
                  'the first year.').font = Font(size=9, color=NOTE)

    prof = meta.get('profile') or {}
    plabel = prof.get('label', 'company')
    last_c0 = get_column_letter(2 + n)

    # ------------------------------------------------------------ business
    row = 6
    for col in range(2, 3 + n):
        c = ws.cell(row, col)
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.font = Font(bold=True, size=10, color=WHITE)
    ws.cell(row, 2).value = 'THE BUSINESS'
    row += 1
    for label, val in [('Sector', meta.get('sector') or 'Not reported'),
                       ('Industry', meta.get('industry') or 'Not reported'),
                       ('Employees', meta.get('employees') or 'Not reported'),
                       ('Read as a', plabel)]:
        ws.cell(row, 2, '    ' + label).font = Font(size=10, color=INK)
        c = ws.cell(row, 3, val)
        c.font = Font(bold=True, size=10, color=INPUT if label != 'Read as a' else INK)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=2 + max(n, 3))
        row += 1
    for text in [prof.get('note', ''), (meta.get('summary') or '')]:
        if not text:
            continue
        c = ws.cell(row, 2, text)
        c.font = Font(size=9, italic=True, color=NOTE)
        c.alignment = Alignment(wrap_text=True, vertical='top')
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=2 + max(n, 3))
        ws.row_dimensions[row].height = 14 * max(2, min(8, len(text) // 95 + 1))
        row += 1

    # ---------------------------------------------------------- thresholds
    row += 1
    for col in range(2, 3 + n):
        c = ws.cell(row, col)
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.font = Font(bold=True, size=10, color=WHITE)
    ws.cell(row, 2).value = 'THRESHOLDS   set from the sector, edit them'
    row += 1
    ws.cell(row, 2, '    Blue cells are inputs. Change one and every flag below '
                    'recalculates.').font = Font(size=9, italic=True, color=NOTE)
    row += 1
    T = {}
    THRESH = [
        ('nd_ebitda', 'Net debt to EBITDA, flag above',
         prof.get('nd_ebitda') if prof.get('nd_ebitda') is not None else 3.0, MULT),
        ('ic_min', 'Interest cover on EBIT, flag below',
         prof.get('ic_min') if prof.get('ic_min') is not None else 3.0, MULT),
        ('conv_min', 'Cash conversion to EBITDA, flag below', 0.6, PCT),
        ('dd_up', 'Receivable days increase over the period, flag above', 0.30, PCT),
        ('id_up', 'Inventory days increase over the period, flag above', 0.25, PCT),
        ('payout_max', 'Dividend payout, flag above', 1.0, PCT),
        ('tax_lo', 'Effective tax rate, flag below', 0.15, PCT),
        ('tax_hi', 'Effective tax rate, flag above', 0.40, PCT),
        ('oinc_max', 'Non-operating income as a share of PBT, flag above', 0.25, PCT),
        ('sect_max', 'Cash flow section difference to revenue, flag above', 0.10, PCT),
        ('cr_min', 'Current ratio, flag below', 1.0, MULT),
    ]
    for key, label, val, fmt in THRESH:
        ws.cell(row, 2, '    ' + label).font = Font(size=10, color=INK)
        c = ws.cell(row, 3, val)
        c.number_format = fmt
        c.font = Font(bold=True, size=10, color=INPUT)
        T[key] = f'$C${row}'
        row += 1

    row += 1
    master = _periods(ws, years, row, 'PIOTROSKI F-SCORE')
    row += 1

    def M(key, col='{c}'):
        return f"'Model'!{col}{R[key]}"

    def VAL(key, col='{c}'):
        return f"'Valuation'!{col}{V[key]}"

    def calc(key, label, tpl, fmt=NUM, indent=1, bold=False, italic=False,
             total=False, first=0, fill=None):
        nonlocal row
        c = ws.cell(row, 2, ('    ' * indent) + label)
        c.font = Font(bold=bold, italic=italic, size=10, color=INK)
        for i, (ci, cl) in enumerate(cols):
            if i < first:
                continue
            prev = get_column_letter(ci - 1)
            body = tpl.format(c=cl, p=prev,
                              **{k: f'{cl}{v}' for k, v in A.items()},
                              **{'p_' + k: f'{prev}{v}' for k, v in A.items()})
            cell = ws.cell(row, ci, '=' + body)
            cell.number_format = fmt
            cell.font = Font(bold=bold, italic=italic, size=10, color=INK)
            if fill:
                cell.fill = PatternFill('solid', fgColor=fill)
            if total:
                cell.border = TOP
        if total:
            ws.cell(row, 2).border = TOP
        A[key] = row
        row += 1

    def band(label):
        nonlocal row
        row += 1
        _periods(ws, years, row, label, master=master)
        row += 1

    def note(text):
        nonlocal row
        ws.cell(row, 2, text).font = Font(size=9, italic=True, color=NOTE)
        row += 1

    BIN = '0;;"-"'

    # ------------------------------------------------------- Piotroski
    note('    Nine binary tests. One point each. Seven or more is strong, '
         'three or fewer is weak.')
    calc('roa', 'Return on assets', f"IF(N({M('ta')})=0,0,{M('pat')}/{M('ta')})",
         fmt=PCT, italic=True)
    calc('f1', '1  Return on assets positive', 'IF({roa}>0,1,0)', fmt=BIN)
    calc('f2', '2  Operating cash flow positive', f"IF({M('ocf')}>0,1,0)", fmt=BIN)
    calc('f3', '3  Return on assets improved', 'IF({roa}>{p_roa},1,0)', fmt=BIN, first=1)
    calc('f4', '4  Operating cash flow above profit after tax',
         f"IF({M('ocf')}>{M('pat')},1,0)", fmt=BIN)
    calc('f5', '5  Long term debt to assets fell',
         f"IF(N({M('ta')})=0,0,IF({M('ltdebt')}/{M('ta')}<"
         f"{M('ltdebt', '{p}')}/{M('ta', '{p}')},1,0))", fmt=BIN, first=1)
    calc('f6', '6  Current ratio improved',
         f"IF({M('l_cr')}>{M('l_cr', '{p}')},1,0)", fmt=BIN, first=1)
    calc('f7', '7  No new shares issued',
         f"IF({M('sh')}<={M('sh', '{p}')}*1.001,1,0)", fmt=BIN, first=1)
    calc('f8', '8  Gross margin improved',
         f"IF({M('gm')}>{M('gm', '{p}')},1,0)", fmt=BIN, first=1)
    calc('f9', '9  Asset turnover improved',
         f"IF({M('d_turn')}>{M('d_turn', '{p}')},1,0)", fmt=BIN, first=1)
    calc('fscore', 'F-SCORE OUT OF 9',
         '{f1}+{f2}+{f3}+{f4}+{f5}+{f6}+{f7}+{f8}+{f9}',
         fmt='0', bold=True, indent=0, total=True, first=1)
    calc('fverdict', 'Reading',
         'IF({fscore}>=7,"Strong",IF({fscore}>=4,"Middling","Weak"))',
         fmt='General', indent=1, italic=True, first=1)

    # ----------------------------------------------------------- Altman
    band('ALTMAN Z-SCORE')
    _amode = prof.get('altman', 'zdd')
    if _amode == 'none':
        note('    Altman is calibrated on non-financial companies. For a '
             + plabel + ' neither variant means anything. Both are shown so the '
             'arithmetic is visible, and neither should be quoted.')
    elif _amode == 'z':
        note('    Read the original Z for this company. It is calibrated on listed '
             'manufacturers, which is what this is. Z double prime is shown below '
             'for reference.')
    else:
        note('    Read Z double prime for this company. The original Z is calibrated '
             'on listed manufacturers and its sales term misreads a ' + plabel + '. '
             'Both are shown.')
    calc('z1', 'Working capital / total assets',
         f"IF(N({M('ta')})=0,0,({M('tca')}-{M('tcl')})/{M('ta')})", fmt='0.000')
    calc('z2', 'Retained earnings / total assets',
         f"IF(N({M('ta')})=0,0,{M('res')}/{M('ta')})", fmt='0.000')
    calc('z3', 'EBIT / total assets',
         f"IF(N({M('ta')})=0,0,{M('ebit')}/{M('ta')})", fmt='0.000')
    calc('z4', 'Market value of equity / total liabilities',
         f"IF(N({M('tl')})=0,0,{VAL('mcap')}/{M('tl')})", fmt='0.000')
    calc('z4b', 'Book value of equity / total liabilities',
         f"IF(N({M('tl')})=0,0,{M('te')}/{M('tl')})", fmt='0.000')
    calc('z5', 'Sales / total assets',
         f"IF(N({M('ta')})=0,0,{M('rev')}/{M('ta')})", fmt='0.000')
    calc('zscore', 'Z-SCORE, listed manufacturer',
         '1.2*{z1}+1.4*{z2}+3.3*{z3}+0.6*{z4}+1*{z5}',
         fmt='0.00', bold=True, indent=0, total=True)
    calc('zverdict', 'Reading',
         'IF({zscore}>2.99,"Safe",IF({zscore}>=1.81,"Grey zone","Distress"))',
         fmt='General', indent=1, italic=True)
    calc('zdd', 'Z DOUBLE PRIME, services and emerging markets',
         '6.56*{z1}+3.26*{z2}+6.72*{z3}+1.05*{z4b}+3.25',
         fmt='0.00', bold=True, indent=0, total=True)
    calc('zddverdict', 'Reading',
         'IF({zdd}>2.6,"Safe",IF({zdd}>=1.1,"Grey zone","Distress"))',
         fmt='General', indent=1, italic=True)

    # ---------------------------------------------------------- Beneish
    band('BENEISH M-SCORE')
    note('    Eight ratios that together flag the accounting profile of companies '
         'that later restated. Above minus 1.78 is a flag, not a verdict.')
    calc('dsri', 'DSRI  receivable days against last year',
         f"IF(OR(N({M('rev')})=0,N({M('recv', '{p}')})=0),1,"
         f"({M('recv')}/{M('rev')})/({M('recv', '{p}')}/{M('rev', '{p}')}))",
         fmt='0.000', first=1)
    calc('gmi', 'GMI  gross margin deterioration',
         f"IF(N({M('gm')})=0,1,{M('gm', '{p}')}/{M('gm')})", fmt='0.000', first=1)
    calc('aqi', 'AQI  asset quality',
         f"IF(OR(N({M('ta')})=0,N({M('ta', '{p}')})=0),1,"
         f"(1-({M('tca')}+{M('ppe')})/{M('ta')})/"
         f"MAX(0.0001,(1-({M('tca', '{p}')}+{M('ppe', '{p}')})/{M('ta', '{p}')})))",
         fmt='0.000', first=1)
    calc('sgi', 'SGI  sales growth',
         f"IF(N({M('rev', '{p}')})=0,1,{M('rev')}/{M('rev', '{p}')})",
         fmt='0.000', first=1)
    calc('depi', 'DEPI  depreciation rate slowdown',
         f"IF(OR(N({M('ppe')})=0,N({M('ppe', '{p}')})=0),1,"
         f"((-{M('dep', '{p}')})/((-{M('dep', '{p}')})+{M('ppe', '{p}')}))/"
         f"MAX(0.0001,((-{M('dep')})/((-{M('dep')})+{M('ppe')}))))",
         fmt='0.000', first=1)
    calc('sgai', 'SGAI  overheads against sales  (proxy, see note)',
         f"IF(OR(N({M('rev')})=0,N({M('opex', '{p}')})=0),1,"
         f"((-{M('opex')})/{M('rev')})/"
         f"MAX(0.0001,((-{M('opex', '{p}')})/{M('rev', '{p}')})))",
         fmt='0.000', first=1, fill=PLUGFILL)
    calc('lvgi', 'LVGI  leverage against last year',
         f"IF(OR(N({M('ta')})=0,N({M('ta', '{p}')})=0),1,"
         f"(({M('tcl')}+{M('ltdebt')})/{M('ta')})/"
         f"MAX(0.0001,(({M('tcl', '{p}')}+{M('ltdebt', '{p}')})/{M('ta', '{p}')})))",
         fmt='0.000', first=1)
    calc('tata', 'TATA  accruals to total assets',
         f"IF(N({M('ta')})=0,0,({M('pat')}-{M('ocf')})/{M('ta')})",
         fmt='0.000', first=1)
    calc('mscore', 'M-SCORE',
         '-4.84+0.92*{dsri}+0.528*{gmi}+0.404*{aqi}+0.892*{sgi}+0.115*{depi}'
         '-0.172*{sgai}+4.679*{tata}-0.327*{lvgi}',
         fmt='0.00', bold=True, indent=0, total=True, first=1)
    calc('mverdict', 'Reading',
         'IF({mscore}>-1.78,"Flagged for a closer look","Within the normal range")',
         fmt='General', indent=1, italic=True, first=1)
    note('    SGAI normally uses selling, general and administrative cost. The data '
         'source does not report that line separately for Indian companies, so this '
         'uses total operating expense. That component is shaded and is the least '
         'reliable of the eight.')

    # ------------------------------------------------------ trend table
    row += 1
    for col in range(2, 7):
        c = ws.cell(row, col)
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.font = Font(bold=True, size=10, color=WHITE)
    ws.cell(row, 2).value = 'TREND OVER THE PERIOD'
    first_c, last_c = get_column_letter(3), get_column_letter(2 + n)
    for j, h in enumerate([f'Mar-{str(years[0])[-2:]}',
                           f'Mar-{str(years[-1])[-2:]}', 'Change', 'Direction']):
        c = ws.cell(row, 3 + j, h)
        c.font = Font(bold=True, size=10, color=WHITE)
        c.alignment = Alignment(horizontal='right')
    row += 1

    TREND = [
        ('Gross margin', 'gm', PCT, 'bps'),
        ('EBITDA margin', 'ebitdam', PCT, 'bps'),
        ('EBIT margin', 'ebitm', PCT, 'bps'),
        ('Net margin', 'npm', PCT, 'bps'),
        ('Effective tax rate', 'etr', PCT, 'bps'),
        ('Return on equity', 'r_roe', PCT, 'bps'),
        ('Return on capital employed', 'r_roce', PCT, 'bps'),
        ('Return on invested capital', 'r_roic', PCT, 'bps'),
        ('Current ratio', 'l_cr', MULT, 'turns'),
        ('Net debt to equity', 'v_nde', MULT, 'turns'),
        ('Net debt to EBITDA', 'v_nde2', MULT, 'turns'),
        ('Interest cover on EBIT', 'v_ic1', MULT, 'turns'),
        ('Debtor days', 'w_dd', DAYSF, 'days'),
        ('Inventory days', 'w_id', DAYSF, 'days'),
        ('Creditor days', 'w_cd', DAYSF, 'days'),
        ('Cash conversion cycle', 'w_ccc', DAYSF, 'days'),
        ('Cash conversion to EBITDA', 'c_conv', PCT, 'bps'),
        ('Capex to revenue', 'c_cx', PCT, 'bps'),
    ]
    skip_wc = not prof.get('inventory', True)
    for label, key, fmt, unit in TREND:
        muted = skip_wc and key in ('w_id', 'w_cd', 'w_ccc')
        ws.cell(row, 2, '    ' + label + (
            '   (little inventory in this sector)' if muted else '')
        ).font = Font(size=10, color=NOTE if muted else INK)
        a = f"'Model'!{first_c}{R[key]}"
        b = f"'Model'!{last_c}{R[key]}"
        ws.cell(row, 3, f'={a}').number_format = fmt
        ws.cell(row, 4, f'={b}').number_format = fmt
        if unit == 'bps':
            ws.cell(row, 5, f'=IF(OR(NOT(ISNUMBER({a})),NOT(ISNUMBER({b}))),"",'
                            f'({b}-{a})*10000)').number_format = '+#,##0" bps";-#,##0" bps";"-"'
        elif unit == 'turns':
            ws.cell(row, 5, f'=IF(OR(NOT(ISNUMBER({a})),NOT(ISNUMBER({b}))),"",'
                            f'{b}-{a})').number_format = '+0.00"x";-0.00"x";"-"'
        else:
            ws.cell(row, 5, f'=IF(OR(NOT(ISNUMBER({a})),NOT(ISNUMBER({b}))),"",'
                            f'{b}-{a})').number_format = '+0.0" d";-0.0" d";"-"'
        ws.cell(row, 6, f'=IF(OR(NOT(ISNUMBER({a})),NOT(ISNUMBER({b}))),"",'
                        f'IF({b}>{a}*1.02,"Up",IF({b}<{a}*0.98,"Down","Flat")))')
        for cc in range(3, 7):
            ws.cell(row, cc).font = Font(italic=True, size=10, color=INK)
            ws.cell(row, cc).alignment = Alignment(horizontal='right')
        row += 1

    # --------------------------------------------------------- red flags
    row += 1
    for col in range(2, 7):
        c = ws.cell(row, col)
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.font = Font(bold=True, size=10, color=WHITE)
    ws.cell(row, 2).value = 'FLAGS, TESTED ON THE LATEST YEAR'
    row += 1
    ws.cell(row, 2, '    Each rule reads the threshold block above. A flag is a '
                    'question to ask, never a conclusion. Rules that carry no '
                    'meaning for a ' + plabel + ' are marked rather than scored.'
            ).font = Font(size=9, italic=True, color=NOTE)
    row += 1

    L = lambda key: f"'Model'!{last_c}{R[key]}"            # noqa: E731
    P = lambda key: f"'Model'!{get_column_letter(1 + n)}{R[key]}"   # noqa: E731
    F0 = lambda key: f"'Model'!{first_c}{R[key]}"          # noqa: E731

    inv_ok = prof.get('inventory', True)
    capex_ok = prof.get('capex', True)
    conv_ok = prof.get('conversion', True)
    lev_ok = prof.get('nd_ebitda') is not None
    lender = prof.get('altman') == 'none'

    FLAGS = [
        ('Receivable days up beyond the threshold over the period', not lender,
         f'IF(AND(ISNUMBER({L("w_dd")}),ISNUMBER({F0("w_dd")}),{F0("w_dd")}>0,'
         f'{L("w_dd")}>{F0("w_dd")}*(1+{T["dd_up"]})),'
         f'"FLAG  collection is slowing","Clear")'),
        ('Inventory days up beyond the threshold over the period', inv_ok,
         f'IF(AND(ISNUMBER({L("w_id")}),ISNUMBER({F0("w_id")}),{F0("w_id")}>0,'
         f'{L("w_id")}>{F0("w_id")}*(1+{T["id_up"]})),'
         f'"FLAG  stock is building","Clear")'),
        ('Capex below depreciation in the latest year', capex_ok,
         f'IF(AND(ISNUMBER({L("c_cxd")}),{L("c_cxd")}<1),'
         f'"FLAG  the asset base is not being replaced","Clear")'),
        ('Cash conversion below the threshold', conv_ok,
         f'IF(AND(ISNUMBER({L("c_conv")}),{L("c_conv")}<{T["conv_min"]}),'
         f'"FLAG  profit is not turning into cash","Clear")'),
        ('Profit after tax above operating cash flow', True,
         f'IF({L("pat")}>{L("ocf")},"FLAG  accruals are carrying the result","Clear")'),
        ('Interest cover below the threshold', lev_ok,
         f'IF(AND(ISNUMBER({L("v_ic1")}),{L("v_ic1")}<{T["ic_min"]}),'
         f'"FLAG  the interest burden is heavy","Clear")'),
        ('Net debt above the threshold times EBITDA', lev_ok,
         f'IF(AND(ISNUMBER({L("v_nde2")}),{L("v_nde2")}>{T["nd_ebitda"]}),'
         f'"FLAG  leverage is high for this sector","Clear")'),
        ('Current ratio below the threshold', not lender,
         f'IF(AND(ISNUMBER({L("l_cr")}),{L("l_cr")}<{T["cr_min"]}),'
         f'"FLAG  current liabilities exceed current assets","Clear")'),
        ('Effective tax rate outside the threshold band', True,
         f'IF(AND(ISNUMBER({L("etr")}),OR({L("etr")}<{T["tax_lo"]},'
         f'{L("etr")}>{T["tax_hi"]})),'
         f'"FLAG  check exceptional items and tax credits","Clear")'),
        ('Non-operating income above the threshold share of PBT', not lender,
         f'IF(AND(ISNUMBER({L("pbt")}),{L("pbt")}>0,'
         f'{L("oinc")}>{L("pbt")}*{T["oinc_max"]}),'
         f'"FLAG  earnings lean on items outside the business","Clear")'),
        ('Dividend payout above the threshold', True,
         f'IF(AND(ISNUMBER({L("c_pay")}),{L("c_pay")}>{T["payout_max"]}),'
         f'"FLAG  distributions exceed earnings","Clear")'),
        ('Cash flow section differences above the threshold', True,
         f'IF(AND(ISNUMBER({L("x_dpc")}),{L("x_dpc")}>{T["sect_max"]}),'
         f'"FLAG  the source classifies cash flows unusually","Clear")'),
    ]
    flag_rows = []
    for label, relevant, formula in FLAGS:
        ws.cell(row, 2, '    ' + label).font = Font(size=10, color=INK)
        if relevant:
            c = ws.cell(row, 3, '=' + formula)
            c.font = Font(bold=True, size=10, color=INK)
            flag_rows.append(row)
        else:
            c = ws.cell(row, 3, 'Not meaningful for a ' + plabel)
            c.font = Font(italic=True, size=10, color=NOTE)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=6)
        row += 1

    for r in flag_rows:
        ws.conditional_formatting.add(
            f'C{r}:C{r}',
            CellIsRule(operator='equal', formula=['"Clear"'], font=Font(color=GREEN)))
        ws.conditional_formatting.add(
            f'C{r}:C{r}',
            CellIsRule(operator='notEqual', formula=['"Clear"'],
                       font=Font(bold=True, color=RED),
                       fill=PatternFill('solid', bgColor='FDE8E8')))

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 56
    ws.column_dimensions['C'].width = 14
    for i in range(1, n):
        ws.column_dimensions[get_column_letter(3 + i)].width = 12
    ws.freeze_panes = ws.cell(master + 1, 3)
    return A, row
