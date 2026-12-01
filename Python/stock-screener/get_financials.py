"""
Download a company's annual financial statements from Yahoo Finance and save
them to an Excel file formatted like the statements in an annual report.

Run it with:  python get_financials.py
"""

import pandas as pd                                   # tables of numbers
import yfinance as yf                                 # downloads data from Yahoo Finance
from openpyxl import Workbook                         # builds the Excel file
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter          # turns 2 into "B", 3 into "C", ...

# ===========================================================================
# SETTINGS: Earnings Quality flag thresholds. Change these to make the checks
# stricter or looser. Percentages are written as decimals (0.10 = 10%).
# ===========================================================================

# Flag if cash from operations is less than 80% of net income.
CFO_TO_NET_INCOME_MIN = 0.80

# Flag if receivables grow more than 10 percentage points faster than revenue
# (e.g. receivables +30% vs revenue +10% is a 20-point gap -> flagged).
RECEIVABLES_GROWTH_GAP = 0.10

# Flag if inventory days rise by more than 20% compared with the year before
# (e.g. 50 days -> 61 days is a 22% rise -> flagged).
INVENTORY_DAYS_RISE_MAX = 0.20

# Flag if unusual items (one-off gains or losses) are more than 10% of net
# income, in either direction.
UNUSUAL_ITEMS_MAX = 0.10

# Flag if the effective tax rate is below 15% or above 35%. (Combined
# statutory rates are roughly 26.5% in Canada and 21-27% in the US.)
TAX_RATE_MIN = 0.15
TAX_RATE_MAX = 0.35

# ---------------------------------------------------------------------------
# LAYOUTS: what each statement shows, in order.
#
# Each line is (style, yahoo_row_name, label_to_show). Styles:
#   "section"  - a bold heading like "Operating expenses" (no numbers)
#   "item"     - a normal line item, indented under its heading
#   "line"     - a normal line item that is NOT under a heading (not indented)
#   "subtotal" - bold, with a thin line above the numbers
#   "total"    - bold, thin line above AND a double underline (the big totals)
#
# If a company doesn't have a row (e.g. a bank has no "Gross Profit"), it is
# simply skipped. Every Yahoo row NOT listed here goes in "Other data" at the
# bottom of the sheet, so no data is lost.
# ---------------------------------------------------------------------------

INCOME_STATEMENT = [
    ("line", "Total Revenue", "Revenue"),
    ("line", "Cost Of Revenue", "Cost of revenue"),
    ("subtotal", "Gross Profit", "Gross profit"),
    ("section", None, "Operating expenses"),
    ("item", "Research And Development", "Research and development"),
    ("item", "Selling General And Administration", "Selling, general and administrative"),
    ("item", "Depreciation And Amortization In Income Statement", "Depreciation and amortization"),
    ("item", "Other Operating Expenses", "Other operating expenses"),
    ("subtotal", "Operating Expense", "Total operating expenses"),
    ("subtotal", "Operating Income", "Operating income"),
    ("section", None, "Non-operating items"),
    ("item", "Net Non Operating Interest Income Expense", "Net interest income (expense)"),
    ("item", "Other Non Operating Income Expenses", "Other income (expense)"),
    ("subtotal", "Pretax Income", "Income before income taxes"),
    ("line", "Tax Provision", "Income tax expense"),
    ("line", "Minority Interests", "Non-controlling interests"),
    ("total", "Net Income", "Net income"),
    ("section", None, "Per share"),
    ("item", "Basic EPS", "Basic EPS ($)"),
    ("item", "Diluted EPS", "Diluted EPS ($)"),
    ("item", "Basic Average Shares", "Basic shares outstanding (millions)"),
    ("item", "Diluted Average Shares", "Diluted shares outstanding (millions)"),
]

BALANCE_SHEET = [
    ("section", None, "Current assets"),
    ("item", "Cash And Cash Equivalents", "Cash and cash equivalents"),
    ("item", "Other Short Term Investments", "Short-term investments"),
    ("item", "Receivables", "Receivables"),
    ("item", "Inventory", "Inventory"),
    ("item", "Other Current Assets", "Other current assets"),
    ("subtotal", "Current Assets", "Total current assets"),
    ("section", None, "Non-current assets"),
    ("item", "Net Loan", "Loans, net"),
    ("item", "Net PPE", "Property, plant and equipment, net"),
    ("item", "Goodwill And Other Intangible Assets", "Goodwill and intangible assets"),
    ("item", "Investments And Advances", "Investments"),
    ("item", "Investment Properties", "Investment properties"),
    ("item", "Non Current Deferred Assets", "Deferred tax and other deferred assets"),
    ("item", "Other Non Current Assets", "Other non-current assets"),
    ("subtotal", "Total Non Current Assets", "Total non-current assets"),
    ("total", "Total Assets", "Total assets"),
    ("section", None, "Current liabilities"),
    ("item", "Payables And Accrued Expenses", "Accounts payable and accrued liabilities"),
    ("item", "Current Debt And Capital Lease Obligation", "Current portion of debt and leases"),
    ("item", "Current Deferred Liabilities", "Deferred revenue"),
    ("item", "Other Current Liabilities", "Other current liabilities"),
    ("subtotal", "Current Liabilities", "Total current liabilities"),
    ("section", None, "Non-current liabilities"),
    ("item", "Long Term Debt And Capital Lease Obligation", "Long-term debt and leases"),
    ("item", "Non Current Deferred Liabilities", "Deferred tax and other deferred liabilities"),
    ("item", "Employee Benefits", "Employee benefit obligations"),
    ("item", "Tradeand Other Payables Non Current", "Non-current payables"),
    ("item", "Other Non Current Liabilities", "Other non-current liabilities"),
    ("subtotal", "Total Non Current Liabilities Net Minority Interest", "Total non-current liabilities"),
    ("subtotal", "Total Liabilities Net Minority Interest", "Total liabilities"),
    ("section", None, "Shareholders' equity"),
    ("item", "Capital Stock", "Share capital"),
    ("item", "Additional Paid In Capital", "Contributed surplus"),
    ("item", "Retained Earnings", "Retained earnings"),
    ("item", "Treasury Stock", "Treasury stock"),
    ("item", "Gains Losses Not Affecting Retained Earnings", "Accumulated other comprehensive income"),
    ("item", "Other Equity Interest", "Other equity"),
    ("subtotal", "Stockholders Equity", "Total shareholders' equity"),
    ("item", "Minority Interest", "Non-controlling interests"),
    ("subtotal", "Total Equity Gross Minority Interest", "Total equity"),
]

CASH_FLOW = [
    ("section", None, "Operating activities"),
    ("item", "Net Income From Continuing Operations", "Net income"),
    ("item", "Depreciation Amortization Depletion", "Depreciation and amortization"),
    ("item", "Deferred Tax", "Deferred income taxes"),
    ("item", "Stock Based Compensation", "Stock-based compensation"),
    ("item", "Asset Impairment Charge", "Impairment charges"),
    ("item", "Operating Gains Losses", "(Gains) losses"),
    ("item", "Other Non Cash Items", "Other non-cash items"),
    ("item", "Change In Working Capital", "Changes in working capital"),
    ("item", "Interest Paid Cfo", "Interest paid"),
    ("item", "Taxes Refund Paid", "Income taxes paid"),
    ("subtotal", "Operating Cash Flow", "Cash from operating activities"),
    ("section", None, "Investing activities"),
    ("item", "Capital Expenditure", "Capital expenditures"),
    ("item", "Net Business Purchase And Sale", "Acquisitions, net"),
    ("item", "Net Investment Purchase And Sale", "Investments purchased and sold, net"),
    ("item", "Net Other Investing Changes", "Other investing activities"),
    ("subtotal", "Investing Cash Flow", "Cash from investing activities"),
    ("section", None, "Financing activities"),
    ("item", "Net Issuance Payments Of Debt", "Debt issued (repaid), net"),
    ("item", "Net Common Stock Issuance", "Shares issued (repurchased), net"),
    ("item", "Net Preferred Stock Issuance", "Preferred shares issued (redeemed), net"),
    ("item", "Cash Dividends Paid", "Dividends paid"),
    ("item", "Net Other Financing Charges", "Other financing activities"),
    ("subtotal", "Financing Cash Flow", "Cash from financing activities"),
    ("line", "Effect Of Exchange Rate Changes", "Effect of exchange rate changes"),
    ("subtotal", "Changes In Cash", "Net change in cash"),
    ("line", "Beginning Cash Position", "Cash, beginning of year"),
    ("subtotal", "End Cash Position", "Cash, end of year"),
]

# Margin rows added under the income statement: (label, top row, bottom row).
# Each becomes an Excel formula, e.g. =Gross profit / Revenue.
MARGINS = [
    ("Gross margin", "Gross Profit", "Total Revenue"),
    ("Operating margin", "Operating Income", "Total Revenue"),
    ("Net margin", "Net Income", "Total Revenue"),
]

# ---------------------------------------------------------------------------
# STYLES
# ---------------------------------------------------------------------------

# Excel number formats. Sections are: positive ; negative ; zero.
# "_)" adds a little space on the right so positive numbers line up with
# negatives in brackets. Zero shows as "–".
MILLIONS_FORMAT = '#,##0_);(#,##0);"–"_)'        # 52,977   (1,234)
PER_SHARE_FORMAT = '0.00_);(0.00);"–"_)'         # 11.08    (0.45)
SHARES_FORMAT = '#,##0.0_);(#,##0.0);"–"_)'      # 1,403.7
PERCENT_FORMAT = '0.0%_);(0.0%);"–"_)'           # 21.0%    (3.5%)

THIN = Side(style="thin")
DOUBLE = Side(style="double")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")   # dark blue
OTHER_FILL = PatternFill("solid", fgColor="D9D9D9")    # light grey
NUMBER_COLUMN_WIDTH = 12

# Yahoo reports these as positive numbers, but they reduce the total they sit
# in, so we show them as negatives (in brackets) like a real statement does.
ALWAYS_NEGATIVE = {"Treasury Stock"}
FIRST_DATA_ROW = 6        # rows 1-3 are the title, row 5 is the year header


def row_type(yahoo_name):
    """Decide what kind of number a row holds, so we can format it correctly."""
    if "EPS" in yahoo_name:
        return "per_share"
    if "Shares" in yahoo_name or yahoo_name == "Share Issued":
        return "shares"
    if yahoo_name == "Tax Rate For Calcs":
        return "percent"
    return "money"


NUMBER_FORMATS = {
    "money": MILLIONS_FORMAT,
    "per_share": PER_SHARE_FORMAT,
    "shares": SHARES_FORMAT,
    "percent": PERCENT_FORMAT,
}


def usable_years(table):
    """
    The table's year columns, oldest first. Yahoo sometimes adds an extra old
    year with only a few stray numbers, so we drop any year that has less than
    half as many numbers as the fullest year.
    """
    counts = table.notna().sum()
    return sorted(year for year in table.columns if counts[year] >= counts.max() / 2)


def has_data(table, yahoo_name):
    """True if this row exists and has at least one number in it."""
    return yahoo_name in table.index and table.loc[yahoo_name].notna().any()


def plan_rows(table, layout):
    """
    Turn a layout into the list of rows to actually write, skipping lines the
    company doesn't have. A section heading is only shown if at least one
    item under it is shown.
    """
    rows = []
    waiting_heading = None
    for style, yahoo_name, label in layout:
        if style == "section":
            waiting_heading = label           # hold it until an item needs it
            continue
        if not has_data(table, yahoo_name):
            continue
        if style == "item" and waiting_heading:
            rows.append(("section", None, waiting_heading))
        if style != "item" or waiting_heading:
            waiting_heading = None
        rows.append((style, yahoo_name, label))
    return rows


def write_statement(sheet, table, layout, company_name, statement_name, currency):
    """Write one statement to one sheet, styled like an annual report."""
    years = usable_years(table)
    last_col = 1 + len(years)

    # --- Title (rows 1-3) ---
    year_end_month = years[-1].strftime("%B")            # e.g. "October"
    units = f"{currency} $ millions" if currency else "$ millions"
    sheet["A1"] = company_name
    sheet["A1"].font = Font(bold=True, size=14)
    sheet["A2"] = statement_name
    sheet["A2"].font = Font(bold=True, size=12)
    sheet["A3"] = f"({units}, fiscal years ending {year_end_month})"
    sheet["A3"].font = Font(italic=True)

    # --- Year header (row 5): bold white text on a dark blue fill ---
    header_row = FIRST_DATA_ROW - 1
    for col in range(1, last_col + 1):
        cell = sheet.cell(row=header_row, column=col)
        cell.fill = HEADER_FILL
        cell.font = Font(bold=True, color="FFFFFF")
    for col, year in enumerate(years, start=2):
        cell = sheet.cell(row=header_row, column=col, value=str(year.year))
        cell.alignment = Alignment(horizontal="right")

    # --- Main statement, then "Other data" ---
    row = FIRST_DATA_ROW
    row_of = {}           # remembers which Excel row each Yahoo line went to
    for style, yahoo_name, label in plan_rows(table, layout):
        write_line(sheet, row, style, label, table, yahoo_name, years)
        row_of[yahoo_name] = row
        row += 1

    # Margins (income statement only): Excel formulas like =B8/B6
    if statement_name == "Income Statement":
        margin_rows = [m for m in MARGINS if m[1] in row_of and m[2] in row_of]
        if margin_rows:
            row += 1                                          # blank spacer row
        for label, top, bottom in margin_rows:
            sheet.cell(row=row, column=1, value=label).font = Font(italic=True)
            sheet.cell(row=row, column=1).alignment = Alignment(indent=1)
            for col in range(2, last_col + 1):
                letter = get_column_letter(col)
                formula = f'=IFERROR({letter}{row_of[top]}/{letter}{row_of[bottom]},"–")'
                cell = sheet.cell(row=row, column=col, value=formula)
                cell.number_format = PERCENT_FORMAT
                cell.font = Font(italic=True)
                cell.alignment = Alignment(horizontal="right")
            row += 1

    # Everything Yahoo gave us that isn't in the main statement.
    leftovers = [name for name in table.index
                 if name not in row_of and table.loc[name].notna().any()]
    if leftovers:
        row += 1                                              # blank spacer row
        for col in range(1, last_col + 1):
            sheet.cell(row=row, column=col).fill = OTHER_FILL
        heading = sheet.cell(row=row, column=1, value="Other data (as reported by Yahoo Finance)")
        heading.font = Font(bold=True)
        row += 1
        for name in leftovers:
            write_line(sheet, row, "item", name, table, name, years)
            row += 1

    # --- Freeze the title, year header and label column; set column widths ---
    sheet.freeze_panes = sheet.cell(row=FIRST_DATA_ROW, column=2)
    labels = [sheet.cell(row=r, column=1).value for r in range(header_row, row)]
    sheet.column_dimensions["A"].width = max(len(str(v)) for v in labels if v) + 4
    for col in range(2, last_col + 1):
        sheet.column_dimensions[get_column_letter(col)].width = NUMBER_COLUMN_WIDTH

    # Tell the Summary sheet where things are: which row each line is on,
    # and which column letter each fiscal year is in (e.g. {2025: "E"}).
    column_of_year = {year.year: get_column_letter(col) for col, year in enumerate(years, start=2)}
    return row_of, column_of_year


# ---------------------------------------------------------------------------
# SUMMARY SHEET
# ---------------------------------------------------------------------------

PRICE_FORMAT = '#,##0.00'
MULTIPLE_FORMAT = '0.0"x"'                # e.g. 14.2x

NOTES = {
    "Revenue growth": "Revenue this year ÷ revenue last year − 1. How fast sales are growing.",
    "Net margin": "Net income ÷ revenue. Cents of profit kept from each $1 of sales.",
    "Return on equity (ROE)": "Net income ÷ shareholders' equity at year end. Profit on the owners' money.",
    "Share price": "Latest price from Yahoo Finance (may be delayed about 15 minutes).",
    "Diluted EPS (last 12 months)": "Profit per share over the last 4 reported quarters (from Yahoo Finance).",
    "P/E (last 12 months)": "Price ÷ last-12-months EPS: years of current profit you pay for. 'n/m' if EPS ≤ 0.",
    "Diluted EPS (latest fiscal year)": "Profit per share for the latest fiscal year (from the Income Statement).",
    "P/E (latest fiscal year)": "Price ÷ fiscal-year EPS. Far from the line above = profit changed since year end.",
    "Dividends per share (last 12 months)": "Total dividends per share paid over the past 12 months.",
    "Dividend yield": "Dividends per share ÷ share price. Yearly cash return from dividends at today's price.",
}


def get_market_data(company, info):
    """Return (share price, last-12-months diluted EPS, dividends per share in the last 12 months)."""
    price = info.get("currentPrice") or info.get("regularMarketPrice")
    if price is None:
        try:
            price = float(company.history(period="5d")["Close"].iloc[-1])
        except Exception:
            price = None

    try:
        dividends = company.dividends                       # every dividend ever paid, by date
        one_year_ago = pd.Timestamp.now(tz=dividends.index.tz) - pd.DateOffset(years=1)
        dividends_ttm = float(dividends[dividends.index > one_year_ago].sum())
    except Exception:
        dividends_ttm = None

    # Last-12-months EPS. Yahoo usually provides it; if not, add up the last
    # 4 quarters' diluted EPS ourselves.
    eps_ttm = info.get("trailingEps")
    if eps_ttm is None:
        try:
            quarterly_eps = company.quarterly_income_stmt.loc["Diluted EPS"].iloc[:4]
            if quarterly_eps.notna().sum() == 4:
                eps_ttm = float(quarterly_eps.sum())
        except Exception:
            eps_ttm = None
    return price, eps_ttm, dividends_ttm


def write_summary(sheet, company_name, info, positions, price, eps_ttm, dividends_ttm):
    """
    Write the Summary sheet. Ratios are Excel formulas that point at the
    statement sheets, so you can click a cell and see exactly where it comes from.
    positions = {"Income Statement": (row_of, column_of_year), ...}
    """
    def ref(statement, yahoo_name, year):
        """Excel address like 'Income Statement'!E6, or None if it doesn't exist."""
        if statement not in positions:
            return None
        row_of, column_of_year = positions[statement]
        if yahoo_name not in row_of or year not in column_of_year:
            return None
        return f"'{statement}'!{column_of_year[year]}{row_of[yahoo_name]}"

    # Use the income statement's years (or the balance sheet's if it's missing).
    main = positions.get("Income Statement") or positions.get("Balance Sheet")
    years = sorted(main[1]) if main else []
    notes_col = len(years) + 2                              # notes go right of the years
    last_col = notes_col

    # --- Title ---
    currency = info.get("financialCurrency")
    sheet["A1"] = company_name
    sheet["A1"].font = Font(bold=True, size=14)
    sheet["A2"] = "Summary – Key Ratios"
    sheet["A2"].font = Font(bold=True, size=12)
    today = pd.Timestamp.now().strftime("%B %-d, %Y")
    sheet["A3"] = f"(price data as of {today}; ratios calculated from the statement sheets)"
    sheet["A3"].font = Font(italic=True)

    # --- Header row ---
    header_row = FIRST_DATA_ROW - 1
    for col in range(1, last_col + 1):
        cell = sheet.cell(row=header_row, column=col)
        cell.fill = HEADER_FILL
        cell.font = Font(bold=True, color="FFFFFF")
    for col, year in enumerate(years, start=2):
        sheet.cell(row=header_row, column=col, value=str(year)).alignment = Alignment(horizontal="right")
    sheet.cell(row=header_row, column=notes_col, value="How it's calculated")

    row = FIRST_DATA_ROW

    def heading(text):
        nonlocal row
        sheet.cell(row=row, column=1, value=text).font = Font(bold=True)
        row += 1

    def ratio_line(label, formula_for_year, number_format):
        """One row with a formula per year. formula_for_year(year) returns a formula or None."""
        nonlocal row
        sheet.cell(row=row, column=1, value=label).alignment = Alignment(indent=1)
        for col, year in enumerate(years, start=2):
            cell = sheet.cell(row=row, column=col, value=formula_for_year(year) or "–")
            cell.number_format = number_format
            cell.alignment = Alignment(horizontal="right")
        note = sheet.cell(row=row, column=notes_col, value=NOTES[label])
        note.font = Font(italic=True, color="595959")
        row += 1

    def single_line(label, value, number_format):
        """One row with a single value in the first number column."""
        nonlocal row
        sheet.cell(row=row, column=1, value=label).alignment = Alignment(indent=1)
        cell = sheet.cell(row=row, column=2, value="–" if value is None else value)
        cell.number_format = number_format
        cell.alignment = Alignment(horizontal="right")
        note = sheet.cell(row=row, column=notes_col, value=NOTES[label])
        note.font = Font(italic=True, color="595959")
        address = f"B{row}"
        row += 1
        return address

    # --- Growth and profitability (one value per year) ---
    def growth(year):
        this_year = ref("Income Statement", "Total Revenue", year)
        last_year = ref("Income Statement", "Total Revenue", year - 1)
        return this_year and last_year and f'=IFERROR({this_year}/{last_year}-1,"–")'

    def net_margin(year):
        income = ref("Income Statement", "Net Income", year)
        revenue = ref("Income Statement", "Total Revenue", year)
        return income and revenue and f'=IFERROR({income}/{revenue},"–")'

    def roe(year):
        income = ref("Income Statement", "Net Income", year)
        equity = ref("Balance Sheet", "Stockholders Equity", year)
        return income and equity and f'=IFERROR({income}/{equity},"–")'

    heading("Growth and profitability")
    ratio_line("Revenue growth", growth, PERCENT_FORMAT)
    ratio_line("Net margin", net_margin, PERCENT_FORMAT)
    ratio_line("Return on equity (ROE)", roe, PERCENT_FORMAT)
    row += 1

    # --- Valuation (one value, at today's price) ---
    price_currency = info.get("currency")
    heading(f"Valuation at current price ({price_currency or '$'} per share)")
    def pe_formula(eps_cell):
        """Price ÷ EPS, but 'n/m' if EPS is zero/negative and '–' if a number is missing."""
        return (f'=IF(AND(ISNUMBER({eps_cell}),ISNUMBER({price_cell})),'
                f'IF({eps_cell}>0,{price_cell}/{eps_cell},"n/m"),"–")')

    price_cell = single_line("Share price", price, PRICE_FORMAT)
    ttm_eps_cell = single_line("Diluted EPS (last 12 months)", eps_ttm, PRICE_FORMAT)
    single_line("P/E (last 12 months)", pe_formula(ttm_eps_cell), MULTIPLE_FORMAT)
    latest_eps = ref("Income Statement", "Diluted EPS", years[-1]) if years else None
    fy_eps_cell = single_line("Diluted EPS (latest fiscal year)",
                              f"={latest_eps}" if latest_eps else None, PRICE_FORMAT)
    single_line("P/E (latest fiscal year)", pe_formula(fy_eps_cell), MULTIPLE_FORMAT)
    dividend_cell = single_line("Dividends per share (last 12 months)", dividends_ttm, PRICE_FORMAT)
    single_line("Dividend yield",
                f'=IFERROR({dividend_cell}/{price_cell},"–")',
                PERCENT_FORMAT)

    # Warn if the share price and the financial statements use different currencies
    # (e.g. a TSX-listed company that reports in US dollars) -- P/E would be off.
    if price_currency and currency and price_currency != currency:
        row += 1
        warning = sheet.cell(row=row, column=1,
                             value=f"Note: the share price is in {price_currency} but the statements are in "
                                   f"{currency}, so P/E mixes two currencies. Convert before relying on it.")
        warning.font = Font(bold=True, color="C00000")
        row += 1

    # --- Freeze panes and column widths ---
    sheet.freeze_panes = sheet.cell(row=FIRST_DATA_ROW, column=2)
    labels = [sheet.cell(row=r, column=1).value for r in range(header_row, row)]
    sheet.column_dimensions["A"].width = max(len(str(v)) for v in labels if v and not str(v).startswith("Note")) + 4
    for col in range(2, notes_col):
        sheet.column_dimensions[get_column_letter(col)].width = NUMBER_COLUMN_WIDTH
    sheet.column_dimensions[get_column_letter(notes_col)].width = max(len(n) for n in NOTES.values()) + 2


def write_line(sheet, row, style, label, table, yahoo_name, years):
    """Write one row: the label in column A, then one number per year."""
    label_cell = sheet.cell(row=row, column=1, value=label)
    bold = style in ("section", "subtotal", "total")
    label_cell.font = Font(bold=bold)
    if style == "item":
        label_cell.alignment = Alignment(indent=1)
    if style == "section":
        return                                                # headings have no numbers

    kind = row_type(yahoo_name)
    for col, year in enumerate(years, start=2):
        value = table.loc[yahoo_name, year]
        if pd.isna(value):
            value = "–"                                       # blank -> dash
        elif kind in ("money", "shares"):
            value = float(value) / 1_000_000                  # convert to millions
        else:
            value = float(value)
        if yahoo_name in ALWAYS_NEGATIVE and isinstance(value, float):
            value = -abs(value)
        cell = sheet.cell(row=row, column=col, value=value)
        cell.number_format = NUMBER_FORMATS[kind]
        cell.alignment = Alignment(horizontal="right")
        cell.font = Font(bold=bold)
        if style == "subtotal":
            cell.border = Border(top=THIN)                    # line above
        elif style == "total":
            cell.border = Border(top=THIN, bottom=DOUBLE)     # line above + double underline


# ---------------------------------------------------------------------------
# EARNINGS QUALITY SHEET
# ---------------------------------------------------------------------------

FLAG_FILL = PatternFill("solid", fgColor="F8CBAD")      # light red: a flagged number
NA_FONT = Font(color="808080")                         # grey "N/A"
DAYS_FORMAT = '#,##0'
TIMES_FORMAT = '0.00"x"'
FLAG_LINE_LENGTH = 90                                  # characters per line in the Flag column

# Shown under the table: what each check measures.
EARNINGS_QUALITY_NOTES = [
    ("Cash from operations ÷ net income",
     "Profit should turn into cash. Well below 1.0x for years can mean aggressive accounting."),
    ("Receivables growth vs revenue growth",
     "Customers owing much more than sales grew can mean sales booked early or not being collected."),
    ("Inventory days",
     "Inventory ÷ cost of revenue × 365. Rising days can mean slow-selling or obsolete stock."),
    ("Unusual items % of net income",
     "One-off gains/losses. A big share means 'normal' profit is quite different from reported profit."),
    ("Effective tax rate",
     "Tax expense ÷ pretax income. Far from normal rates is worth explaining; may not repeat."),
]


def statement_value(tables, statement, yahoo_name, year):
    """
    Look up one number, e.g. ("Income Statement", "Net Income", 2025).
    Returns None (shown as N/A) if the statement, row or year is missing or blank.
    """
    table = tables.get(statement)
    if table is None or yahoo_name not in table.index:
        return None
    for column in usable_years(table):
        if column.year == year:
            value = table.loc[yahoo_name, column]
            return None if pd.isna(value) else float(value)
    return None


def safe_divide(top, bottom):
    """top ÷ bottom, or None if either is missing or the bottom is zero."""
    if top is None or bottom is None or bottom == 0:
        return None
    return top / bottom


def growth(this_year, last_year):
    """Year-over-year growth, or None if it can't be calculated."""
    if this_year is None or last_year is None or last_year <= 0:
        return None
    return this_year / last_year - 1


def run_earnings_quality_checks(tables, years):
    """
    Calculate every check for every year. Returns a list of rows:
    (label, {year: value}, number_format, {year: warning text})
    """
    def get(statement, name, year):
        return statement_value(tables, statement, name, year)

    cash_conversion, receivables_growth, revenue_growth = {}, {}, {}
    inventory_days, unusual_share, tax_rate = {}, {}, {}
    flags = {name: {} for name in ("cash", "receivables", "inventory", "unusual", "tax")}

    for year in years:
        net_income = get("Income Statement", "Net Income", year)
        revenue = get("Income Statement", "Total Revenue", year)

        # 1. Cash from operations ÷ net income (not meaningful for a net loss)
        cfo = get("Cash Flow", "Operating Cash Flow", year)
        ratio = safe_divide(cfo, net_income) if net_income and net_income > 0 else None
        cash_conversion[year] = ratio
        if ratio is not None and ratio < CFO_TO_NET_INCOME_MIN:
            flags["cash"][year] = (f"{year}: Cash from operations was only {ratio:.2f}x net income "
                                   f"(flag below {CFO_TO_NET_INCOME_MIN:.2f}x) – profit isn't turning into cash")

        # 2. Receivables growth vs revenue growth
        rec_growth = growth(get("Balance Sheet", "Receivables", year),
                            get("Balance Sheet", "Receivables", year - 1))
        rev_growth = growth(revenue, get("Income Statement", "Total Revenue", year - 1))
        receivables_growth[year], revenue_growth[year] = rec_growth, rev_growth
        if (rec_growth is not None and rev_growth is not None
                and rec_growth - rev_growth > RECEIVABLES_GROWTH_GAP):
            flags["receivables"][year] = (f"{year}: Receivables grew {rec_growth:.0%} vs revenue "
                                          f"{rev_growth:.0%} – check revenue recognition and collections")

        # 3. Inventory days = inventory ÷ cost of revenue × 365
        days = safe_divide(get("Balance Sheet", "Inventory", year),
                           get("Income Statement", "Cost Of Revenue", year))
        days = days * 365 if days else None                 # zero inventory -> N/A
        inventory_days[year] = days
        last_days = inventory_days.get(year - 1)
        if days is not None and last_days and days / last_days - 1 > INVENTORY_DAYS_RISE_MAX:
            flags["inventory"][year] = (f"{year}: Inventory days rose from {last_days:.0f} to {days:.0f} "
                                        f"– check for slow-selling or obsolete stock")

        # 4. Unusual items as % of net income
        unusual = get("Income Statement", "Total Unusual Items", year)
        share = safe_divide(unusual, abs(net_income)) if net_income else None
        unusual_share[year] = share
        if share is not None and abs(share) > UNUSUAL_ITEMS_MAX:
            direction = "boosted" if share > 0 else "reduced"
            flags["unusual"][year] = (f"{year}: One-off items {direction} net income by {abs(share):.0%} "
                                      f"– look at profit without them")

        # 5. Effective tax rate (not meaningful if pretax income is zero or a loss)
        pretax = get("Income Statement", "Pretax Income", year)
        rate = safe_divide(get("Income Statement", "Tax Provision", year), pretax) \
            if pretax and pretax > 0 else None
        tax_rate[year] = rate
        if rate is not None and not TAX_RATE_MIN <= rate <= TAX_RATE_MAX:
            flags["tax"][year] = (f"{year}: Effective tax rate {rate:.1%} is outside the normal "
                                  f"{TAX_RATE_MIN:.0%}–{TAX_RATE_MAX:.0%} range – find out why")

    return [
        ("Cash from operations ÷ net income", cash_conversion, TIMES_FORMAT, flags["cash"]),
        ("Receivables growth", receivables_growth, PERCENT_FORMAT, flags["receivables"]),
        ("Revenue growth", revenue_growth, PERCENT_FORMAT, {}),
        ("Inventory days", inventory_days, DAYS_FORMAT, flags["inventory"]),
        ("Unusual items % of net income", unusual_share, PERCENT_FORMAT, flags["unusual"]),
        ("Effective tax rate", tax_rate, PERCENT_FORMAT, flags["tax"]),
    ]


def write_earnings_quality(sheet, company_name, tables):
    """Write the Earnings Quality sheet: one row per check, one column per year, plus a Flag column."""
    reference = tables.get("Income Statement")
    if reference is None:
        reference = next(iter(tables.values()))
    years = [column.year for column in usable_years(reference)]
    flag_col = len(years) + 2
    checks = run_earnings_quality_checks(tables, years)

    # --- Title ---
    sheet["A1"] = company_name
    sheet["A1"].font = Font(bold=True, size=14)
    sheet["A2"] = "Earnings Quality"
    sheet["A2"].font = Font(bold=True, size=12)
    sheet["A3"] = "(red cells are flagged; change the thresholds in the SETTINGS section of get_financials.py)"
    sheet["A3"].font = Font(italic=True)

    # --- Header row ---
    header_row = FIRST_DATA_ROW - 1
    for col in range(1, flag_col + 1):
        cell = sheet.cell(row=header_row, column=col)
        cell.fill = HEADER_FILL
        cell.font = Font(bold=True, color="FFFFFF")
    for col, year in enumerate(years, start=2):
        sheet.cell(row=header_row, column=col, value=str(year)).alignment = Alignment(horizontal="right")
    sheet.cell(row=header_row, column=flag_col, value="Flag")

    # --- One row per check ---
    row = FIRST_DATA_ROW
    for label, values, number_format, row_flags in checks:
        sheet.cell(row=row, column=1, value=label)
        for col, year in enumerate(years, start=2):
            value = values.get(year)
            cell = sheet.cell(row=row, column=col, value="N/A" if value is None else value)
            cell.alignment = Alignment(horizontal="right")
            if value is None:
                cell.font = NA_FONT
            else:
                cell.number_format = number_format
            if year in row_flags:
                cell.fill = FLAG_FILL

        # Flag column: newest year's warning first. "Revenue growth" is only
        # there for comparison, so it gets no flag of its own.
        if label == "Revenue growth":
            text, font = "", Font()
        elif row_flags:
            text = "\n".join(row_flags[year] for year in sorted(row_flags, reverse=True))
            font = Font(bold=True, color="C00000")
        elif all(values.get(year) is None for year in years):
            text, font = "N/A – not enough data", NA_FONT
        else:
            text, font = "OK", Font(color="2E7D32")
        flag_cell = sheet.cell(row=row, column=flag_col, value=text)
        flag_cell.font = font
        flag_cell.alignment = Alignment(wrap_text=True, vertical="top")
        for col in range(1, flag_col):
            sheet.cell(row=row, column=col).alignment = Alignment(
                horizontal="right" if col > 1 else None, vertical="top")
        # Make the row tall enough for every warning (long ones wrap onto 2 lines).
        lines = sum(1 + len(message) // FLAG_LINE_LENGTH for message in row_flags.values())
        if lines > 1:
            sheet.row_dimensions[row].height = 15 * lines
        row += 1

    # --- What each check means ---
    row += 1
    for col in range(1, flag_col + 1):
        sheet.cell(row=row, column=col).fill = OTHER_FILL
    sheet.cell(row=row, column=1, value="What each check means").font = Font(bold=True)
    row += 1
    for label, note in EARNINGS_QUALITY_NOTES:
        sheet.cell(row=row, column=1, value=label).alignment = Alignment(indent=1)
        note_cell = sheet.cell(row=row, column=2, value=note)       # spills across the year columns
        note_cell.font = Font(italic=True, color="595959")
        row += 1

    # --- Freeze panes and column widths ---
    sheet.freeze_panes = sheet.cell(row=FIRST_DATA_ROW, column=2)
    sheet.column_dimensions["A"].width = max(len(label) for label, *_ in checks) + 6
    for col in range(2, flag_col):
        sheet.column_dimensions[get_column_letter(col)].width = NUMBER_COLUMN_WIDTH
    sheet.column_dimensions[get_column_letter(flag_col)].width = FLAG_LINE_LENGTH + 5


def get_company_info(company):
    """Return Yahoo's company details (name, currency, price, ...) or {} if unavailable."""
    try:
        return company.info or {}
    except Exception:
        return {}


def main():
    # 1. Ask for a ticker. strip() removes stray spaces; upper() makes "ry.to" -> "RY.TO".
    ticker = input("Enter a stock ticker (e.g. RY.TO, CPKR.TO, AAPL): ").strip().upper()
    if not ticker:
        print("You didn't type a ticker. Please run the script again.")
        return

    print(f"Downloading annual statements for {ticker}...")

    # 2. Fetch the three annual statements. Each one comes back as a table
    #    (a pandas DataFrame): rows are line items, columns are fiscal years.
    try:
        company = yf.Ticker(ticker)
        statements = {
            "Income Statement": (company.income_stmt, INCOME_STATEMENT),
            "Balance Sheet": (company.balance_sheet, BALANCE_SHEET),
            "Cash Flow": (company.cashflow, CASH_FLOW),
        }
    except Exception as error:
        # Network problems or Yahoo hiccups end up here instead of crashing.
        print(f"Could not download data for {ticker}: {error}")
        return

    # 3. A wrong ticker doesn't raise an error -- Yahoo just returns empty tables.
    #    So we keep only the tables that actually have data.
    statements = {name: (table, layout) for name, (table, layout) in statements.items()
                  if table is not None and not table.empty}

    if not statements:
        print(f"No financial data found for '{ticker}'.\n"
              "  - Check the spelling (Canadian stocks need .TO, e.g. RY.TO).\n"
              "  - Check your internet connection, or wait a minute and try again\n"
              "    (Yahoo sometimes blocks too many requests in a row).")
        return

    info = get_company_info(company)
    company_name = info.get("longName") or ticker
    currency = info.get("financialCurrency")
    price, eps_ttm, dividends_ttm = get_market_data(company, info)

    # 4. Build the workbook: one formatted sheet per statement.
    workbook = Workbook()
    workbook.remove(workbook.active)                          # drop the empty default sheet
    positions = {}                                            # where each number landed
    for name, (table, layout) in statements.items():
        sheet = workbook.create_sheet(title=name)
        sheet.sheet_view.showGridLines = False                # cleaner, report-style look
        positions[name] = write_statement(sheet, table, layout, company_name, name, currency)

    # 5. Add the Summary sheet as the first tab (it needs the statements written first).
    summary = workbook.create_sheet(title="Summary", index=0)
    summary.sheet_view.showGridLines = False
    write_summary(summary, company_name, info, positions, price, eps_ttm, dividends_ttm)

    # 6. Add the Earnings Quality sheet as the second tab.
    quality = workbook.create_sheet(title="Earnings Quality", index=1)
    quality.sheet_view.showGridLines = False
    tables = {name: table_and_layout[0] for name, table_and_layout in statements.items()}
    write_earnings_quality(quality, company_name, tables)

    filename = f"{ticker}_financials.xlsx"
    try:
        workbook.save(filename)
    except PermissionError:
        print(f"Couldn't save {filename}. Is it open in Excel? Close it and try again.")
        return

    print(f"Saved {filename} with sheets: {', '.join(workbook.sheetnames)}")


if __name__ == "__main__":
    main()
