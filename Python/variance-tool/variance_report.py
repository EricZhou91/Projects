"""
variance_report.py
------------------
Reads budget_vs_actual_FY2025.xlsx, calculates budget-vs-actual variances for
ONE month you choose, flags the big ones, and saves a new Excel report.

A line is FLAGGED when BOTH are true:
    |$ variance| > $10,000   AND   |% variance| > 10%
(The "|...|" means we look at the size of the variance, so big UNDER-spends
 get flagged too, not just over-spends.)

How to run (from this folder, in Terminal):
    python3 variance_report.py 11        <- month as a number (1-12)
    python3 variance_report.py Nov       <- or as a name
    python3 variance_report.py           <- or just run it and it will ask you
"""

import sys
import calendar

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ---------------------------------------------------------------------------
# Settings - change these if you want different rules
# ---------------------------------------------------------------------------
INPUT_FILE = "budget_vs_actual_FY2025.xlsx"
DOLLAR_THRESHOLD = 10_000   # flag if the variance is bigger than $10K...
PERCENT_THRESHOLD = 0.10    # ...AND bigger than 10% (0.10 = 10%)


def ask_for_month():
    """Figure out which month the user wants (1-12)."""
    # sys.argv is the list of words typed after "python3".
    # sys.argv[0] is the script name, sys.argv[1] would be the month.
    if len(sys.argv) > 1:
        text = sys.argv[1]
    else:
        text = input("Which month? (1-12 or Jan-Dec): ")

    text = text.strip().lower()[:3]          # "November" -> "nov"
    if text.isdigit() and 1 <= int(text) <= 12:
        return int(text)
    month_names = [m.lower() for m in calendar.month_abbr]   # ['', 'jan', 'feb', ...]
    if text in month_names:
        return month_names.index(text)

    print(f"Sorry, I don't understand '{text}'. Use 1-12 or a month name like Mar.")
    sys.exit(1)


def main():
    month = ask_for_month()
    month_name = calendar.month_abbr[month]

    # -----------------------------------------------------------------------
    # Step 1: Read both sheets from the Excel file into pandas "DataFrames"
    #         (a DataFrame is just a table, like a sheet in Excel).
    # -----------------------------------------------------------------------
    columns = ["Fiscal Year", "Month", "Department", "Account", "Account Name", "Budget", "Actual"]
    bva = pd.read_excel(INPUT_FILE, sheet_name="Budget vs Actual", usecols=columns)
    gl = pd.read_excel(INPUT_FILE, sheet_name="GL Transactions")
    year = int(bva["Fiscal Year"].iloc[0])

    # Keep only the rows for the chosen month (like an Excel filter).
    report = bva[bva["Month"] == month].copy()
    gl_month = gl[gl["Month"] == month]

    # -----------------------------------------------------------------------
    # Step 2: Tie-out check - does each Actual equal its GL transactions?
    #         Accountants always check this before trusting the numbers.
    # -----------------------------------------------------------------------
    gl_totals = gl_month.groupby("Account")["Amount"].sum()   # like a SUMIF by account
    report["GL Total"] = report["Account"].map(gl_totals).fillna(0)
    report["Tie-out Diff"] = (report["Actual"] - report["GL Total"]).round(2)
    out_of_balance = report[report["Tie-out Diff"] != 0]
    if out_of_balance.empty:
        print("Tie-out check: OK - every Actual matches the GL transactions.")
    else:
        print(f"WARNING: {len(out_of_balance)} account(s) don't tie to the GL:")
        print(out_of_balance[["Account", "Account Name", "Actual", "GL Total"]].to_string(index=False))

    # -----------------------------------------------------------------------
    # Step 3: Calculate variances.
    #   For EXPENSES: Actual - Budget > 0 means we spent MORE than planned
    #   (Unfavorable). Negative means we spent less (Favorable).
    # -----------------------------------------------------------------------
    report["$ Variance"] = (report["Actual"] - report["Budget"]).round(2)
    # Divide by budget; if a budget were 0 we'd get "inf", so we blank those out.
    report["% Variance"] = (report["$ Variance"] / report["Budget"]).where(report["Budget"] != 0)
    report["Fav / Unfav"] = report["$ Variance"].apply(
        lambda v: "Unfavorable" if v > 0 else ("Favorable" if v < 0 else "On Budget"))

    is_big_dollar = report["$ Variance"].abs() > DOLLAR_THRESHOLD
    is_big_percent = report["% Variance"].abs() > PERCENT_THRESHOLD
    report["Flag"] = (is_big_dollar & is_big_percent).map({True: "FLAG", False: ""})

    # Tidy up: choose column order, sort by department then account.
    report = report[["Department", "Account", "Account Name", "Budget", "Actual",
                     "$ Variance", "% Variance", "Fav / Unfav", "Flag"]]
    report = report.sort_values(["Department", "Account"]).reset_index(drop=True)

    # Add a TOTAL row at the bottom.
    total_budget = report["Budget"].sum()
    total_actual = report["Actual"].sum()
    total_row = pd.DataFrame([{
        "Department": "TOTAL", "Account": None, "Account Name": "",
        "Budget": total_budget, "Actual": total_actual,
        "$ Variance": total_actual - total_budget,
        "% Variance": (total_actual - total_budget) / total_budget,
        "Fav / Unfav": "", "Flag": "",
    }])
    report_with_total = pd.concat([report, total_row], ignore_index=True)

    # Flagged lines only, plus the GL transactions behind them (for explanations).
    flagged = report[report["Flag"] == "FLAG"]
    flagged_gl = (gl_month[gl_month["Account"].isin(flagged["Account"])]
                  .sort_values(["Account", "Amount"], ascending=[True, False]))

    # -----------------------------------------------------------------------
    # Step 4: Save to a new Excel file with 3 sheets.
    # -----------------------------------------------------------------------
    output_file = f"variance_report_{year}_{month:02d}_{month_name}.xlsx"
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        report_with_total.to_excel(writer, sheet_name="Variance Report", index=False, startrow=3)
        flagged.to_excel(writer, sheet_name="Flagged Lines", index=False, startrow=3)
        flagged_gl.to_excel(writer, sheet_name="Flagged GL Detail", index=False, startrow=3)

    format_workbook(output_file, f"{month_name} {year}", len(report_with_total))

    # -----------------------------------------------------------------------
    # Step 5: Print a short summary in the Terminal.
    # -----------------------------------------------------------------------
    print(f"\nVariance report for {month_name} {year}")
    print(f"  Total budget: ${total_budget:,.0f}   Total actual: ${total_actual:,.0f}")
    print(f"  {len(flagged)} line(s) flagged (over ${DOLLAR_THRESHOLD:,} AND over {PERCENT_THRESHOLD:.0%}):")
    for _, row in flagged.iterrows():
        print(f"    {row['Account']} {row['Account Name']:<24} "
              f"${row['$ Variance']:>12,.0f}  {row['% Variance']:>7.1%}  {row['Fav / Unfav']}")
    print(f"\nSaved: {output_file}")


def format_workbook(path, period_label, n_report_rows):
    """Make the output look professional: titles, $ and % formats, highlights."""
    wb = load_workbook(path)
    header_fill = PatternFill("solid", start_color="1F3864")
    flag_fill = PatternFill("solid", start_color="FCE4D6")   # light red/orange
    money = "$#,##0;($#,##0);-"
    titles = {
        "Variance Report": f"Budget vs Actual - {period_label}",
        "Flagged Lines": f"Flagged Variances - {period_label}",
        "Flagged GL Detail": f"GL Transactions Behind Flagged Lines - {period_label}",
    }
    rule = (f"Flag rule: |$ variance| > ${DOLLAR_THRESHOLD:,} AND |% variance| > "
            f"{PERCENT_THRESHOLD:.0%}. Positive variance = spent more than budget (Unfavorable).")

    for ws in wb.worksheets:
        ws["A1"] = titles[ws.title]
        ws["A1"].font = Font(name="Arial", bold=True, size=14)
        ws["A2"] = rule
        ws["A2"].font = Font(name="Arial", italic=True, color="808080")

        headers = [c.value for c in ws[4]]
        for cell in ws[4]:
            cell.font = Font(name="Arial", bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")

        for row in ws.iter_rows(min_row=5):
            for cell in row:
                name = headers[cell.column - 1]
                cell.font = Font(name="Arial")
                if name in ("Budget", "Actual", "$ Variance", "Amount"):
                    cell.number_format = money
                elif name == "% Variance":
                    cell.number_format = "0.0%;(0.0%);-"
                elif name == "Posting Date":
                    cell.number_format = "yyyy-mm-dd"
            # Highlight flagged rows
            if "Flag" in headers and row[headers.index("Flag")].value == "FLAG":
                for cell in row:
                    cell.fill = flag_fill
                    cell.font = Font(name="Arial", bold=True)

        # Column widths: wide enough for the longest value in each column
        for col_cells in ws.iter_cols(min_row=4):
            longest = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = min(max(longest + 3, 10), 70)
        ws.freeze_panes = "A5"

    # Bold the TOTAL row on the main sheet
    ws = wb["Variance Report"]
    for cell in ws[4 + n_report_rows]:
        cell.font = Font(name="Arial", bold=True)

    wb.save(path)


# This line means: only run main() when you run this file directly.
if __name__ == "__main__":
    main()
