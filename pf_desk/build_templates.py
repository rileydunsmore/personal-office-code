"""Create the empty desk workbooks: ledger, budget and net worth.

    py build_templates.py "<path to 40_Personal Finance>" [year]

Never overwrites an existing workbook.
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from taxonomy import BUCKETS, LEDGER_COLUMNS, MONTHS, SUBCATEGORIES, TRANSFERS, all_rows

HEAD = PatternFill("solid", fgColor="1F3A5F")
HEAD_FONT = Font(bold=True, color="FFFFFF")
BUCKET_FILL = PatternFill("solid", fgColor="E8EEF6")
INPUT_FILL = PatternFill("solid", fgColor="FFF8E1")
THIN = Side(style="thin", color="C2C2C2")
MONEY = '#,##0.00;(#,##0.00);"-"'
MONEY0 = '#,##0;(#,##0);"-"'


def header(ws, row, values, widths=None):
    for i, v in enumerate(values, 1):
        c = ws.cell(row=row, column=i, value=v)
        c.fill, c.font = HEAD, HEAD_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w


def notes_sheet(wb, title, lines):
    ws = wb.create_sheet("About", 0)
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=14)
    for i, line in enumerate(lines, 3):
        ws.cell(row=i, column=1, value=line)
    ws.column_dimensions["A"].width = 110


def lists_sheet(wb):
    ws = wb.create_sheet("Lists")
    header(ws, 1, ["Bucket", "Subcategory"], [26, 32])
    rows = all_rows(include_transfers=True)
    for r, (b, s) in enumerate(rows, 2):
        ws.cell(row=r, column=1, value=b)
        ws.cell(row=r, column=2, value=s)
    ws.cell(row=1, column=4, value="Buckets").font = Font(bold=True)
    for r, b in enumerate(BUCKETS + [TRANSFERS], 2):
        ws.cell(row=r, column=4, value=b)
    ws.column_dimensions["D"].width = 26
    ws.sheet_state = "visible"
    return len(rows) + 1, len(BUCKETS) + 2


def build_ledger(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Transactions"
    header(ws, 1, LEDGER_COLUMNS, [16, 12, 22, 44, 14, 22, 26, 22, 30, 40])
    ws.freeze_panes = "A2"
    # one blank row so the table exists; the desk appends below
    last = 2
    tab = Table(displayName="Ledger", ref=f"A1:J{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tab)
    for col in "B":
        for r in range(2, 5001):
            ws[f"{col}{r}"].number_format = "yyyy-mm-dd"
    for r in range(2, 5001):
        ws[f"E{r}"].number_format = MONEY
    sub_end, bucket_end = lists_sheet(wb)
    dv_b = DataValidation(type="list", formula1=f"=Lists!$D$2:$D${bucket_end}", allow_blank=True)
    dv_s = DataValidation(type="list", formula1=f"=Lists!$B$2:$B${sub_end}", allow_blank=True)
    ws.add_data_validation(dv_b)
    ws.add_data_validation(dv_s)
    dv_b.add("F2:F5000")
    dv_s.add("G2:G5000")
    ws.conditional_formatting.add(
        "A2:J5000", FormulaRule(formula=['LEN($H2)>0'], fill=PatternFill("solid", fgColor="FDECEA")))

    acc = wb.create_sheet("Accounts")
    header(acc, 1, ["Account (as used in ledger)", "Institution", "Last 4", "Type", "Owner", "Notes"],
           [30, 20, 10, 18, 14, 40])
    dv_t = DataValidation(type="list", formula1='"Chequing,Savings,Credit card,Line of credit,Loan,Mortgage,Investment"')
    acc.add_data_validation(dv_t)
    dv_t.add("D2:D200")

    notes_sheet(wb, "Household Ledger", [
        "Every transaction from every bank and credit card account, one row each. Cash basis, CAD.",
        "Amount: positive = money in, negative = money out.",
        "Bucket / Subcategory: from the Lists tab. Transfers (between own accounts, credit card payments) stay here but are excluded from all totals.",
        "Flag: anything the desk is unsure of (e.g. 'Check category', 'Possible duplicate'). Clear it once resolved; flagged rows are shaded.",
        "You can edit Bucket/Subcategory on any row. The desk turns repeat overrides into rules in 90_Desk\\category_rules.csv.",
        "Investment account activity is NOT entered here: contributions show up as outflows from the bank (Savings & Investments); balances go to 60_Net Worth.",
        "Source file: the filed original in 10_Statements, for tie-outs.",
    ])
    wb.save(path)


def build_budget(path, year):
    wb = Workbook()
    plan = wb.active
    plan.title = "Plan"
    rows = all_rows()

    def grid(ws, title, fill_inputs):
        ws["A1"] = f"{title} {year} (CAD, cash basis)"
        ws["A1"].font = Font(bold=True, size=13)
        header(ws, 3, ["Bucket", "Subcategory"] + MONTHS + ["Annual"], [24, 30] + [11] * 12 + [13])
        for r, (b, s) in enumerate(rows, 4):
            ws.cell(row=r, column=1, value=b)
            ws.cell(row=r, column=2, value=s)
            for m in range(3, 15):
                c = ws.cell(row=r, column=m)
                c.number_format = MONEY0
                if fill_inputs:
                    c.fill = INPUT_FILL
                    c.value = 0
            ws.cell(row=r, column=15, value=f"=SUM(C{r}:N{r})").number_format = MONEY0
        ws.freeze_panes = "C4"
        return 4, 3 + len(rows)

    first, last = grid(plan, "Budget plan", True)
    act = wb.create_sheet("Actuals")
    grid(act, "Actuals", False)
    act["A2"] = "Filled in by the desk from the ledger on every refresh. Do not edit."
    act["A2"].font = Font(italic=True, color="666666")

    bva = wb.create_sheet("Budget vs Actual", 0)
    bva["A1"] = f"Budget vs actual {year}"
    bva["A1"].font = Font(bold=True, size=14)
    bva["A2"] = "Month (1-12):"
    bva["B2"] = 1
    bva["B2"].fill = INPUT_FILL
    bva["C2"] = '=INDEX({"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"},B2)'
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="12")
    bva.add_data_validation(dv)
    dv.add("B2")
    cols = ["Bucket", "Subcategory", "Month plan", "Month actual", "Month fav/(unfav)",
            "YTD plan", "YTD actual", "YTD fav/(unfav)", "YTD % of plan", "Annual plan"]
    header(bva, 4, cols, [24, 30, 13, 13, 15, 13, 13, 15, 12, 13])
    # bucket summary first
    r = 5
    bva.cell(row=r, column=1, value="Summary by bucket").font = Font(bold=True)
    r += 1
    summary_rows = {}
    for b in BUCKETS:
        summary_rows[b] = r
        bva.cell(row=r, column=1, value=b).font = Font(bold=True)
        r += 1
    net_row = r
    bva.cell(row=r, column=1, value="Net cash flow (income less all buckets)").font = Font(bold=True)
    r += 2
    bva.cell(row=r, column=1, value="Detail by sub-category").font = Font(bold=True)
    r += 1
    detail_first = r
    for i, (b, s) in enumerate(rows):
        pr = first + i
        bva.cell(row=r, column=1, value=b)
        bva.cell(row=r, column=2, value=s)
        bva.cell(row=r, column=3, value=f"=INDEX(Plan!C{pr}:N{pr},$B$2)")
        bva.cell(row=r, column=4, value=f"=INDEX(Actuals!C{pr}:N{pr},$B$2)")
        bva.cell(row=r, column=6, value=f"=SUM(OFFSET(Plan!C{pr},0,0,1,$B$2))")
        bva.cell(row=r, column=7, value=f"=SUM(OFFSET(Actuals!C{pr},0,0,1,$B$2))")
        bva.cell(row=r, column=10, value=f"=Plan!O{pr}")
        r += 1
    detail_last = r - 1
    for rr in range(detail_first, detail_last + 1):
        bva.cell(row=rr, column=5, value=f'=IF(OR($A{rr}="Income",$A{rr}="Savings & Investments",$A{rr}="Debt Reduction"),D{rr}-C{rr},C{rr}-D{rr})')
        bva.cell(row=rr, column=8, value=f'=IF(OR($A{rr}="Income",$A{rr}="Savings & Investments",$A{rr}="Debt Reduction"),G{rr}-F{rr},F{rr}-G{rr})')
        bva.cell(row=rr, column=9, value=f'=IF(F{rr}=0,"",G{rr}/F{rr})')
    rng = f"$A${detail_first}:$A${detail_last}"
    for b, rr in summary_rows.items():
        for col in (3, 4, 5, 6, 7, 8, 10):
            L = get_column_letter(col)
            bva.cell(row=rr, column=col, value=f"=SUMIF({rng},$A{rr},{L}${detail_first}:{L}${detail_last})")
        bva.cell(row=rr, column=9, value=f'=IF(F{rr}=0,"",G{rr}/F{rr})')
        for col in range(1, 11):
            bva.cell(row=rr, column=col).fill = BUCKET_FILL
    inc = summary_rows["Income"]
    outs = [summary_rows[b] for b in BUCKETS[1:]]
    for col in (3, 4, 6, 7, 10):
        L = get_column_letter(col)
        bva.cell(row=net_row, column=col, value=f"={L}{inc}-" + "-".join(f"{L}{o}" for o in outs))
    bva.cell(row=net_row, column=5, value=f"=D{net_row}-C{net_row}")
    bva.cell(row=net_row, column=8, value=f"=G{net_row}-F{net_row}")
    for rr in list(summary_rows.values()) + [net_row] + list(range(detail_first, detail_last + 1)):
        for col in (3, 4, 5, 6, 7, 8, 10):
            bva.cell(row=rr, column=col).number_format = MONEY0
        bva.cell(row=rr, column=9).number_format = "0%"
    for c in range(1, 11):
        bva.cell(row=net_row, column=c).border = Border(top=THIN, bottom=Side(style="double", color="191919"))
    red = Font(color="C62828")
    for L in "EH":
        bva.conditional_formatting.add(f"{L}6:{L}{detail_last}",
                                       CellIsRule(operator="lessThan", formula=["0"], font=red))
    bva.freeze_panes = "C5"

    notes_sheet(wb, f"Household Budget {year}", [
        "Cash basis, CAD, calendar year. All amounts positive (income and outflows alike).",
        "Plan tab: enter the monthly plan in the yellow cells. Annual totals add up automatically.",
        "Actuals tab: written by the desk from the ledger (Transfers excluded). Do not edit.",
        "Budget vs Actual tab: pick a month in B2. Fav/(unfav): income, savings and debt paydown above plan are favourable; Fixed Essentials and Discretionary Living below plan are favourable.",
        "Budget changes are proposed by the desk and only applied once Riley approves.",
    ])
    wb.save(path)


NW_COLUMNS = ["Month end", "Owner", "Account", "Institution", "Type", "Asset / Liability",
              "Balance", "Book cost", "Source file"]
SNAP_COLUMNS = ["Snapshot", "As of", "Owner", "Group", "Account", "Market value",
                "Net contributions", "Source"]


def build_net_worth(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Balances"
    header(ws, 1, NW_COLUMNS, [12, 10, 30, 18, 16, 16, 14, 14, 44])
    tab = Table(displayName="Balances", ref="A1:I2")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tab)
    for r in range(2, 3001):
        ws[f"A{r}"].number_format = "yyyy-mm-dd"
        ws[f"G{r}"].number_format = MONEY
        ws[f"H{r}"].number_format = MONEY
    dv = DataValidation(type="list", formula1='"Asset,Liability"')
    ws.add_data_validation(dv)
    dv.add("F2:F3000")
    ws.freeze_panes = "A2"
    sn = wb.create_sheet("Snapshots")
    header(sn, 1, SNAP_COLUMNS, [14, 12, 10, 14, 24, 14, 16, 40])
    for r in range(2, 501):
        sn[f"B{r}"].number_format = "yyyy-mm-dd"
        sn[f"F{r}"].number_format = MONEY
        sn[f"G{r}"].number_format = MONEY
    notes_sheet(wb, "Net Worth", [
        "Balances: one row per account per statement date, from bank, credit card, loan and investment statements. CAD.",
        "Balance: always a positive number. Liabilities (cards, loans, mortgage) are what is owed. Book cost: investments only.",
        "Snapshots: household savings and investments by person at review dates (e.g. End-2025, Mid-2026), including accounts",
        "the desk has no statements for (e.g. Sophie's). Net contributions = money put in less withdrawals; gains = market less that.",
    ])
    wb.save(path)


def add_transfer_plan(path, rows):
    """rows: [(month_name, household, questrade, hanna)]. Adds/replaces a 'Transfer Plan' sheet in a budget workbook."""
    from openpyxl import load_workbook
    wb = load_workbook(path)
    if "Transfer Plan" in wb.sheetnames:
        del wb["Transfer Plan"]
    ws = wb.create_sheet("Transfer Plan")
    ws["A1"] = "Household transfer plan (from finRev 2026-mid.xlsx, overview tab)"
    ws["A1"].font = Font(bold=True, size=13)
    header(ws, 3, ["Month", "Household dollars", "Questrade", "Hanna fund"], [14, 18, 14, 14])
    for i, r in enumerate(rows, 4):
        for c, v in enumerate(r, 1):
            cell = ws.cell(row=i, column=c, value=v)
            if c > 1:
                cell.number_format = MONEY0
                cell.fill = INPUT_FILL
    t = 4 + len(rows)
    ws.cell(row=t, column=1, value="Total").font = Font(bold=True)
    for c in (2, 3, 4):
        L = get_column_letter(c)
        ws.cell(row=t, column=c, value=f"=SUM({L}4:{L}{t-1})").number_format = MONEY0
    wb.save(path)


def main():
    root = Path(sys.argv[1])
    year = int(sys.argv[2]) if len(sys.argv) > 2 else 2027
    targets = {
        root / "20_Ledger" / "Household_Ledger.xlsx": lambda p: build_ledger(p),
        root / "30_Budget" / f"Household_Budget_{year}.xlsx": lambda p: build_budget(p, year),
        root / "60_Net Worth" / "Net_Worth.xlsx": lambda p: build_net_worth(p),
    }
    for path, fn in targets.items():
        if path.exists():
            print(f"skip (exists): {path}")
            continue
        path.parent.mkdir(parents=True, exist_ok=True)
        fn(path)
        print(f"created: {path}")


if __name__ == "__main__":
    main()
