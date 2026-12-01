"""
make_fake_data.py
-----------------
Creates a FAKE budget-vs-actual Excel file for a made-up mid-size retailer
("Northwind Home Goods", fiscal year 2025).

Output: budget_vs_actual_FY2025.xlsx with two sheets
  1. "Budget vs Actual"  - one row per month per account (12 x 25 = 300 rows)
  2. "GL Transactions"   - the individual journal lines that add up to each Actual

Run it with:   python3 make_fake_data.py
"""

import random
from datetime import date
import calendar

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# A "seed" makes the random numbers the same every time you run the script,
# so you always get the identical file. Change 42 to anything for new data.
random.seed(42)

FISCAL_YEAR = 2025
OUTPUT_FILE = "budget_vs_actual_FY2025.xlsx"

# ---------------------------------------------------------------------------
# 1. The chart of accounts: (account #, name, department, monthly budget,
#    is_seasonal, list of typical vendors)
#    "Seasonal" accounts get a bigger budget in Nov/Dec (holiday shopping).
# ---------------------------------------------------------------------------
ACCOUNTS = [
    # --- Store Operations ---
    (6100, "Store Wages",              "Store Operations", 1_200_000, True,  ["ADP Payroll"]),
    (6110, "Overtime",                 "Store Operations",    60_000, True,  ["ADP Payroll"]),
    (6120, "Store Rent",               "Store Operations",   450_000, False, ["Simon Property Group", "Brixmor Property", "Kimco Realty"]),
    (6130, "Utilities",                "Store Operations",    95_000, False, ["Duke Energy", "City Water Dept", "Con Edison"]),
    (6140, "Repairs & Maintenance",    "Store Operations",    70_000, False, ["ServiceMaster", "ABM Industries", "Local HVAC Co"]),
    (6150, "Store Supplies",           "Store Operations",    40_000, True,  ["Uline", "Staples Business", "Grainger"]),
    (6160, "Security",                 "Store Operations",    35_000, False, ["Allied Universal", "ADT Commercial"]),
    (6170, "Freight Out",              "Store Operations",   120_000, True,  ["FedEx Freight", "UPS", "XPO Logistics"]),
    # --- Marketing ---
    (6200, "Digital Advertising",      "Marketing",          180_000, True,  ["Google Ads", "Meta Ads", "TikTok Ads"]),
    (6210, "Print & Direct Mail",      "Marketing",           45_000, True,  ["Quad Graphics", "USPS Marketing Mail"]),
    (6220, "Promotions & Events",      "Marketing",           30_000, True,  ["Eventbrite", "Party City Events", "Local Venue LLC"]),
    (6230, "Agency Fees",              "Marketing",           25_000, False, ["Bright Spark Agency"]),
    (6240, "Loyalty Program",          "Marketing",           20_000, False, ["Yotpo", "Annex Cloud"]),
    (6250, "Marketing Salaries",       "Marketing",          110_000, False, ["ADP Payroll"]),
    # --- IT ---
    (6300, "Software Subscriptions",   "IT",                  65_000, False, ["Microsoft", "Salesforce", "Shopify Plus", "Oracle NetSuite"]),
    (6310, "Computer Hardware",        "IT",                  25_000, False, ["CDW", "Dell Technologies"]),
    (6320, "IT Consulting",            "IT",                  30_000, False, ["Accenture", "Slalom"]),
    (6330, "Telecom & Internet",       "IT",                  18_000, False, ["AT&T Business", "Verizon Business"]),
    (6340, "IT Salaries",              "IT",                 140_000, False, ["ADP Payroll"]),
    # --- General & Administrative ---
    (6400, "Corporate Salaries",       "G&A",                260_000, False, ["ADP Payroll"]),
    (6410, "Legal Fees",               "G&A",                 20_000, False, ["Baker & Partners LLP", "Smith Legal Group"]),
    (6420, "Audit & Accounting",       "G&A",                 12_000, False, ["Grant & Co CPAs"]),
    (6430, "Insurance",                "G&A",                 40_000, False, ["Travelers", "Chubb"]),
    (6440, "Travel & Entertainment",   "G&A",                 12_000, False, ["Delta Air Lines", "Marriott", "Amex Corporate"]),
    (6450, "Office Supplies",          "G&A",                  6_000, False, ["Staples Business", "Amazon Business"]),
]

# Holiday-heavy retail seasonality (1.0 = a normal month)
SEASONALITY = {1: 0.85, 2: 0.85, 3: 0.95, 4: 0.95, 5: 1.00, 6: 1.00,
               7: 1.00, 8: 1.05, 9: 0.95, 10: 1.00, 11: 1.30, 12: 1.50}

# ---------------------------------------------------------------------------
# 2. "Events" = the realistic big surprises we plant in the actuals.
#    Key = (month, account #). Value = (extra $ vs budget, GL description)
#    Positive = overspent, negative = underspent.
# ---------------------------------------------------------------------------
EVENTS = {
    (3, 6300):  ( 48_000, "Oracle NetSuite annual license renewal - paid upfront, budgeted monthly"),
    (4, 6220):  (-24_000, "Spring Home Show cancelled - deposit refunded"),
    (5, 6450):  (  4_500, "Ergonomic chairs for HQ (large %, small $ - should NOT be flagged)"),
    (6, 6410):  ( 85_000, "Settlement - former employee wage claim"),
    (7, 6140):  ( 62_000, "Emergency rooftop HVAC replacement - Store #14 (Phoenix)"),
    (9, 6310):  (-18_000, "POS terminal refresh delayed to Q1 2026"),
    (10, 6170): ( 31_000, "Expedited freight - port congestion delayed holiday inventory"),
    (11, 6200): ( 95_000, "Black Friday campaign - extended paid social & search push"),
    (12, 6110): ( 38_000, "Holiday staffing shortage - extra overtime shifts"),
    (12, 6100): ( 55_000, "Holiday seasonal hires (large $, small % - should NOT be flagged)"),
}

# The audit happens in March, so the BUDGET also expects it there.
AUDIT_BUDGET_BUMP = {3: 30_000}


def monthly_budget(base, seasonal, month, acct_num):
    """Return the budget for one account in one month, rounded to $100."""
    amount = base * SEASONALITY[month] if seasonal else base
    if acct_num == 6420:
        amount += AUDIT_BUDGET_BUMP.get(month, 0)
    return round(amount / 100) * 100


def split_into_transactions(total_cents, n):
    """Split a total (in cents) into n random positive pieces that add up exactly."""
    weights = [random.uniform(0.5, 1.5) for _ in range(n)]
    pieces = [int(total_cents * w / sum(weights)) for w in weights]
    pieces[-1] += total_cents - sum(pieces)  # fix rounding so the sum is exact
    return pieces


# ---------------------------------------------------------------------------
# 3. Build both tables
# ---------------------------------------------------------------------------
bva_rows = []   # Budget vs Actual rows
gl_rows = []    # GL transaction rows
je_number = 10000

for month in range(1, 13):
    days_in_month = calendar.monthrange(FISCAL_YEAR, month)[1]

    for acct_num, acct_name, dept, base, seasonal, vendors in ACCOUNTS:
        budget = monthly_budget(base, seasonal, month, acct_num)

        # Normal months land within +/- 4% of budget (never a big variance).
        routine_actual = budget * random.uniform(0.96, 1.04)

        event = EVENTS.get((month, acct_num))
        event_amount = event[0] if event else 0

        # Positive events become their own GL line so you can "drill down" to them.
        # Negative events (underspends) just shrink the routine spending.
        if event_amount < 0:
            routine_actual += event_amount

        routine_cents = round(routine_actual * 100)
        event_cents = round(event_amount * 100) if event_amount > 0 else 0
        actual = (routine_cents + event_cents) / 100

        bva_rows.append({
            "Fiscal Year": FISCAL_YEAR,
            "Month": month,
            "Month Name": calendar.month_abbr[month],
            "Department": dept,
            "Account": acct_num,
            "Account Name": acct_name,
            "Budget": budget,
            "Actual": actual,
        })

        # --- GL detail behind this actual ---
        if vendors == ["ADP Payroll"]:
            n_lines = 2                         # two payroll runs a month
        elif acct_name == "Store Rent":
            n_lines = 3                         # one rent payment per landlord
        else:
            n_lines = random.randint(3, 8)

        for piece in split_into_transactions(routine_cents, n_lines):
            je_number += 1
            vendor = random.choice(vendors)
            desc = (f"Payroll - {acct_name}" if vendor == "ADP Payroll"
                    else f"{vendor} - {acct_name.lower()}")
            gl_rows.append({
                "JE Number": f"JE-{je_number}",
                "Posting Date": date(FISCAL_YEAR, month, random.randint(1, days_in_month)),
                "Month": month,
                "Department": dept,
                "Account": acct_num,
                "Account Name": acct_name,
                "Vendor": vendor,
                "Description": desc,
                "Amount": piece / 100,
            })

        if event_cents:
            je_number += 1
            gl_rows.append({
                "JE Number": f"JE-{je_number}",
                "Posting Date": date(FISCAL_YEAR, month, random.randint(10, days_in_month)),
                "Month": month,
                "Department": dept,
                "Account": acct_num,
                "Account Name": acct_name,
                "Vendor": random.choice(vendors),
                "Description": event[1],
                "Amount": event_cents / 100,
            })

bva = pd.DataFrame(bva_rows)
gl = pd.DataFrame(gl_rows).sort_values(["Posting Date", "JE Number"]).reset_index(drop=True)

# ---------------------------------------------------------------------------
# 4. Save to Excel, then make it look nice with openpyxl
# ---------------------------------------------------------------------------
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    bva.to_excel(writer, sheet_name="Budget vs Actual", index=False)
    gl.to_excel(writer, sheet_name="GL Transactions", index=False)

wb = load_workbook(OUTPUT_FILE)
header_fill = PatternFill("solid", start_color="1F3864")
money_cols = {"Budget vs Actual": ["G", "H"], "GL Transactions": ["I"]}
col_widths = {
    "Budget vs Actual": [11, 8, 11, 18, 10, 24, 14, 14],
    "GL Transactions":  [12, 13, 8, 18, 10, 24, 22, 70, 14],
}

for ws in wb.worksheets:
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Arial")
    for col in money_cols[ws.title]:
        for cell in ws[col][1:]:
            cell.number_format = "$#,##0.00;($#,##0.00);-"
    for i, width in enumerate(col_widths[ws.title]):
        ws.column_dimensions[chr(65 + i)].width = width
    ws.freeze_panes = "A2"           # header stays visible when scrolling
    ws.auto_filter.ref = ws.dimensions  # filter drop-downs on the header

for cell in wb["GL Transactions"]["B"][1:]:
    cell.number_format = "yyyy-mm-dd"

# A short note so anyone opening the file knows it's fake.
note = wb["Budget vs Actual"]
note["J1"] = "Note"
note["J1"].font = Font(name="Arial", bold=True)
note["J2"] = "FAKE data for learning. Actual = sum of 'GL Transactions' for that Month + Account."
note["J2"].font = Font(name="Arial", italic=True, color="808080")

wb.save(OUTPUT_FILE)

print(f"Created {OUTPUT_FILE}")
print(f"  Budget vs Actual: {len(bva)} rows ({bva['Account'].nunique()} accounts x 12 months)")
print(f"  GL Transactions:  {len(gl)} rows")
