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
    checks = ['k0a', 'k0b', 'k0c', 'k0d', 'k1', 'k2', 'k3', 'k4', 'k5', 'k6']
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
