"""Fill a scratch copy of the desk with FAKE sample data, to preview the dashboard.

    py sample_data.py "<scratch folder>"

Never run this against the real 40_Personal Finance folder.
"""
import datetime as dt
import random
import shutil
import sys
from pathlib import Path

from openpyxl import load_workbook

import build_templates
import desk

random.seed(7)
root = Path(sys.argv[1])
if (root / "10_Statements").exists():
    sys.exit("Refusing: this looks like the real desk folder.")
for p in ["20_Ledger", "30_Budget", "60_Net Worth", "90_Desk"]:
    (root / p).mkdir(parents=True, exist_ok=True)
build_templates.build_ledger(root / "20_Ledger" / "Household_Ledger.xlsx")
build_templates.build_budget(root / "30_Budget" / "Household_Budget_2026.xlsx", 2026)
build_templates.build_net_worth(root / "60_Net Worth" / "Net_Worth.xlsx")
shutil.copy(Path(__file__).with_name("category_rules.starter.csv"), root / desk.RULES)

plan = {
    ("Income", "Net pay - Riley"): 4800, ("Income", "Net pay - Partner"): 4200,
    ("Fixed Essentials", "Mortgage / rent"): 2650, ("Fixed Essentials", "Utilities"): 260,
    ("Fixed Essentials", "Phone & internet"): 190, ("Fixed Essentials", "Auto insurance"): 210,
    ("Fixed Essentials", "Property tax"): 330,
    ("Discretionary Living", "Groceries"): 1100, ("Discretionary Living", "Gas & transit"): 320,
    ("Discretionary Living", "Dining out & coffee"): 450, ("Discretionary Living", "Subscriptions"): 75,
    ("Discretionary Living", "Shopping & clothing"): 300, ("Discretionary Living", "Household & home"): 150,
    ("Discretionary Living", "Entertainment"): 120, ("Discretionary Living", "Health & pharmacy"): 90,
    ("Savings & Investments", "TFSA"): 1000, ("Savings & Investments", "RRSP"): 800,
    ("Debt Reduction", "Car loan"): 520, ("Debt Reduction", "Interest & fees"): 0,
}
wb = load_workbook(root / "30_Budget" / "Household_Budget_2026.xlsx")
ws = wb["Plan"]
for r in range(4, ws.max_row + 1):
    k = (ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value)
    for m in range(3, 15):
        ws.cell(row=r, column=m, value=plan.get(k, 0))
wb.save(root / "30_Budget" / "Household_Budget_2026.xlsx")

rows = []
def add(d, acct, desc, amt, src="SAMPLE"):
    rows.append({"Date": d, "Account": acct, "Description": desc, "Amount": amt, "Source file": src})

for m in range(1, 12):
    d0 = dt.date(2026, m, 1)
    for day in (15, 28):
        add(d0.replace(day=day), "Chequing", "PAYROLL CITY DEPOSIT", 2400 + random.randint(-20, 20))
        add(d0.replace(day=day), "Chequing", "PAYROLL PARTNER EMPLOYER", 2100, )
    rows[-1]["Bucket"], rows[-1]["Subcategory"] = "Income", "Net pay - Partner"
    rows[-3]["Bucket"], rows[-3]["Subcategory"] = "Income", "Net pay - Partner"
    add(d0.replace(day=1), "Chequing", "MORTGAGE PMT", -2650)
    add(d0.replace(day=3), "Chequing", "FORTISBC GAS", -round(90 + 60 * (m in (1, 2, 11, 12)), 2))
    add(d0.replace(day=4), "Chequing", "BC HYDRO", -round(140 + random.random() * 40, 2))
    add(d0.replace(day=5), "Visa", "TELUS MOBILITY", -188.40)
    add(d0.replace(day=6), "Chequing", "ICBC AUTOPLAN", -212.00)
    add(d0.replace(day=7), "Chequing", "CITY OF KELOWNA PROPERTY TAX", -330)
    add(d0.replace(day=10), "Chequing", "LOAN PMT AUTO", -520)
    rows[-1]["Bucket"], rows[-1]["Subcategory"] = "Debt Reduction", "Car loan"
    add(d0.replace(day=16), "Chequing", "TFSA CONTRIBUTION", -1000)
    add(d0.replace(day=16), "Chequing", "RRSP CONTRIBUTION", -(800 if m % 3 else 400))
    for _ in range(9):
        add(d0.replace(day=random.randint(1, 28)), "Visa",
            random.choice(["SAVE ON FOODS #932", "COSTCO WHOLESALE W539", "SUPERSTORE 1517", "URBAN FARE"]),
            -round(random.uniform(60, 190), 2))
    for _ in range(4):
        add(d0.replace(day=random.randint(1, 28)), "Visa", random.choice(["PETRO-CANADA 4471", "SHELL C08812"]),
            -round(random.uniform(55, 95), 2))
    for _ in range(random.randint(7, 13)):
        add(d0.replace(day=random.randint(1, 28)), "Visa",
            random.choice(["STARBUCKS 0193", "SKIP THE DISHES", "OLD VINES RESTAURANT", "TIM HORTONS 2201", "KELOWNA BREWING PUB"]),
            -round(random.uniform(8, 95), 2))
    for desc, amt in [("NETFLIX.COM", -20.99), ("SPOTIFY P1", -12.99), ("APPLE.COM/BILL", -4.99), ("CRAVE", -21.99)]:
        add(d0.replace(day=12), "Visa", desc, amt)
    for _ in range(random.randint(1, 4)):
        add(d0.replace(day=random.randint(1, 28)), "Visa", random.choice(["AMAZON.CA", "WINNERS 223", "SPORT CHEK"]),
            -round(random.uniform(25, 160), 2))
    add(d0.replace(day=random.randint(1, 28)), "Visa", "HOME DEPOT 7012", -round(random.uniform(30, 220), 2))
    add(d0.replace(day=random.randint(1, 28)), "Visa", "CINEPLEX", -38.50)
    add(d0.replace(day=random.randint(1, 28)), "Visa", "SHOPPERS DRUG MART", -round(random.uniform(15, 80), 2))
    if m == 7:
        add(d0.replace(day=8), "Visa", "WESTJET AIR", -1240.00)
        add(d0.replace(day=9), "Visa", "AIRBNB", -860.00)
    if m == 11:
        add(d0.replace(day=20), "Visa", "BEST BUY 0921", -649.99)
    add(d0.replace(day=25), "Chequing", "VISA PAYMENT", -3000)
    add(d0.replace(day=25), "Visa", "PAYMENT - THANK YOU", 3000)
    add(d0.replace(day=27), "Chequing", "TRANSFER TO SAVINGS 8842", -300)
    add(d0.replace(day=27), "Savings", "TRANSFER FROM CHEQUING", 300)
desk.append_transactions(root, rows)

wb = load_workbook(root / desk.NET_WORTH)
ws = wb["Balances"]
r = 2
for m in range(1, 12):
    me = (dt.date(2026, m + 1, 1) - dt.timedelta(days=1))
    for acct, inst, typ, al, bal in [
        ("Home (est. value)", "Manual", "Property", "Asset", 720000),
        ("Chequing", "Sample Bank", "Chequing", "Asset", 4200 + 150 * m),
        ("Savings", "Sample Bank", "Savings", "Asset", 12000 + 300 * m),
        ("TFSA", "Sample Broker", "Investment", "Asset", 41000 + 1150 * m),
        ("RRSP", "Sample Broker", "Investment", "Asset", 63000 + 900 * m),
        ("Visa", "Sample Bank", "Credit card", "Liability", 2600 + random.randint(-400, 400)),
        ("Car loan", "Sample Credit Union", "Loan", "Liability", 18500 - 440 * m),
        ("Mortgage", "Sample Bank", "Mortgage", "Liability", 412000 - 1050 * m),
    ]:
        for c, v in enumerate([me, acct, inst, typ, al, bal, "SAMPLE"], 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
ws.tables["Balances"].ref = f"A1:G{r - 1}"
wb.save(root / desk.NET_WORTH)
out, issues = desk.refresh(root, sample=True)
print(out, len(issues), "issues")
for i in issues[:10]:
    print(" -", i)
