"""Personal finance review desk engine.

    py desk.py refresh "<path to 40_Personal Finance>"     rebuild budget actuals + dashboard data
    py desk.py check   "<path to 40_Personal Finance>"     QA report on the ledger

Used by the office agents when they process statements, and by Riley after hand edits.
"""
import csv
import datetime as dt
import hashlib
import json
import re
import sys
from collections import defaultdict
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

from taxonomy import BUCKETS, LEDGER_COLUMNS, OUTFLOW_BUCKETS, SUBCATEGORIES, TRANSFERS, all_rows

LEDGER = Path("20_Ledger") / "Household_Ledger.xlsx"
NET_WORTH = Path("60_Net Worth") / "Net_Worth.xlsx"
RULES = Path("90_Desk") / "category_rules.csv"
DASH_DATA = Path("40_Dashboard") / "data.js"
VALID = {(b, s) for b in SUBCATEGORIES for s in SUBCATEGORIES[b]}


def now_pt():
    """Pacific time, so cloud runs and PC runs stamp the same way."""
    try:
        return dt.datetime.now(ZoneInfo("America/Vancouver")).strftime("%Y-%m-%d %H:%M PT")
    except Exception:  # Windows without tzdata
        return dt.datetime.now().strftime("%Y-%m-%d %H:%M")


# ---------- rules ----------
def load_rules(root):
    p = Path(root) / RULES
    if not p.exists():
        return []
    with open(p, newline="", encoding="utf-8-sig") as f:
        return [r for r in csv.DictReader(f) if r.get("pattern")]


def categorize(description, rules):
    """First matching rule wins. Patterns are case-insensitive substrings,
    or regular expressions when wrapped in /slashes/."""
    d = description.upper()
    for r in rules:
        pat = r["pattern"].strip()
        if pat.startswith("/") and pat.endswith("/") and len(pat) > 2:
            hit = re.search(pat[1:-1], description, re.I)
        else:
            hit = pat.upper() in d
        if hit:
            return r["bucket"].strip(), r["subcategory"].strip()
    return None


PROVINCES = r"(?:BC|AB|SK|MB|ON|QC|NB|NS|PE|NL|YT|NT|NU|WA|CA|NY)"
CITIES = r"(?:WEST KELOWNA|KELOWNA|LAKE COUNTRY|WINFIELD|WESTBANK|PENTICTON|VERNON|VANCOUVER|RICHMOND|VICTORIA|COMOX|COURTENAY|LADYSMITH|CHEMAINUS|HOPE|CALGARY|EDMONTON|TORONTO|MONTREAL|HALIFAX|MISSISSAUGA|SASKATOON|CHERRYVILLE|SAINT JOHN|STOCKHOLM|AMSTERDAM|HONG KONG)"


def merchant(description):
    """Readable merchant name: drop processor prefixes, store numbers, phones, city and province."""
    d = description.upper().replace("'", "")
    d = re.sub(r"^(INTL VISA DEB RETAIL PURCHASE|PREAUTHORIZED DEBIT|RETAIL PURCHASE|INTERNET CARD PAYMENT|E-TRANSFER)\s+(\d+\s+)?", "", d)
    d = re.sub(r"\s+[\d.]+ (CAD|USD) @ [\d.]+$", "", d)
    d = re.sub(r"^(SQ \*|SP |TST-|IN \*|PAYPAL \*|TAB\*)", "", d)
    d = re.split(r"[*/]", d)[0] if re.match(r"^[A-Z .'&-]{3,}[*/]", d) else d
    d = re.sub(r"\s+" + PROVINCES + r"$", "", d.strip())
    d = re.sub(r"\s*\b" + CITIES + r"$", "", d)
    d = re.sub(CITIES + r"$", "", d)  # city glued to the name, e.g. 'COFFEE CKELOWNA'
    d = re.sub(r"#\S*|\S*\d\S*", " ", d)
    d = re.sub(r"\b(POS|PURCHASE|PAYMENT|DEBIT|VISA|INTERAC|E-TRANSFER|QPS)\b", " ", d)
    d = re.sub(r"\s+", " ", d).strip(" -.")
    return d.title()[:40] or description[:40]


# ---------- ledger ----------
def txn_id(account, date, amount, description, seq=0):
    raw = f"{account}|{date:%Y-%m-%d}|{amount:.2f}|{description.strip().upper()}|{seq}"
    return "T" + hashlib.sha1(raw.encode()).hexdigest()[:10].upper()


def read_ledger(root):
    wb = load_workbook(Path(root) / LEDGER, data_only=True)
    ws = wb["Transactions"]
    head = [c.value for c in ws[1]]
    rows = []
    for vals in ws.iter_rows(min_row=2, values_only=True):
        if not any(v not in (None, "") for v in vals):
            continue
        r = dict(zip(head, vals))
        d = r["Date"]
        if isinstance(d, str):
            d = dt.date.fromisoformat(d[:10])
        elif isinstance(d, dt.datetime):
            d = d.date()
        r["Date"] = d
        r["Amount"] = float(r["Amount"] or 0)
        rows.append(r)
    return rows


def append_transactions(root, new_rows):
    """Append rows (dicts with Date, Account, Description, Amount, optional Bucket/
    Subcategory/Flag/Notes/Source file). Skips exact duplicates by Txn ID.
    Returns (added, skipped)."""
    path = Path(root) / LEDGER
    wb = load_workbook(path)
    ws = wb["Transactions"]
    existing = {ws.cell(row=r, column=1).value for r in range(2, ws.max_row + 1)}
    last = max((r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value), default=1)
    rules = load_rules(root)
    seen = defaultdict(int)
    added = skipped = 0
    for row in new_rows:
        key = (row["Account"], row["Date"], round(row["Amount"], 2), row["Description"].strip().upper())
        seq = seen[key]
        seen[key] += 1
        tid = txn_id(row["Account"], row["Date"], row["Amount"], row["Description"], seq)
        if tid in existing:
            skipped += 1
            continue
        b, s = row.get("Bucket"), row.get("Subcategory")
        flag = row.get("Flag") or ""
        if not b:
            hit = categorize(row["Description"], rules)
            if hit:
                b, s = hit
            else:
                flag = flag or "Check category"
        if b and (b, s) not in VALID:
            flag = flag or "Unknown bucket/subcategory"
        last += 1
        vals = [tid, row["Date"], row["Account"], row["Description"], round(row["Amount"], 2),
                b, s, flag, row.get("Notes"), row.get("Source file")]
        for c, v in enumerate(vals, 1):
            ws.cell(row=last, column=c, value=v)
        existing.add(tid)
        added += 1
    ws.tables["Ledger"].ref = f"A1:J{max(last, 2)}"
    wb.save(path)
    return added, skipped


# ---------- QA ----------
def check(root):
    rows = read_ledger(root)
    issues = []
    ids = defaultdict(int)
    for r in rows:
        ids[r["Txn ID"]] += 1
        if (r["Bucket"], r["Subcategory"]) not in VALID:
            issues.append(f"{r['Txn ID']}: bucket/subcategory not valid ({r['Bucket']} / {r['Subcategory']})")
        if r.get("Flag"):
            issues.append(f"{r['Txn ID']}: flagged '{r['Flag']}' {r['Date']} {r['Description']} {r['Amount']:.2f}")
    issues += [f"{k}: duplicate Txn ID x{v}" for k, v in ids.items() if v > 1]
    tr = sum(r["Amount"] for r in rows if r["Bucket"] == TRANSFERS and r["Subcategory"] == "Between own accounts")
    if abs(tr) > 0.005:
        issues.append(f"Between-account transfers do not net to zero: {tr:,.2f} (one side may be missing)")
    return rows, issues


# ---------- refresh ----------
def ym(d):
    return f"{d.year}-{d.month:02d}"


def actuals(rows):
    """{(year, month, bucket, sub): positive amount}. Income = inflows; outflow buckets = net outflow."""
    out = defaultdict(float)
    for r in rows:
        b, s = r["Bucket"], r["Subcategory"]
        if b not in BUCKETS:
            continue
        amt = r["Amount"] if b == "Income" else -r["Amount"]
        out[(r["Date"].year, r["Date"].month, b, s)] += amt
    return out


def write_budget_actuals(root, year, act):
    path = Path(root) / "30_Budget" / f"Household_Budget_{year}.xlsx"
    if not path.exists():
        return None, {}
    wb = load_workbook(path)
    ws = wb["Actuals"]
    for r in range(4, ws.max_row + 1):
        b, s = ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value
        if not b:
            continue
        for m in range(1, 13):
            v = round(act.get((year, m, b, s), 0.0), 2)
            ws.cell(row=r, column=2 + m, value=v if v else 0)
    ws["A2"] = f"Filled in by the desk from the ledger on every refresh ({now_pt()}). Do not edit."
    wb.save(path)
    have = {(ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value) for r in range(4, ws.max_row + 1)}
    missing = sorted({(b, s) for (y, m, b, s) in act if y == year} - have)
    if missing:
        print(f"WARNING: {path.name} has no row for {missing}; those actuals are not in the workbook")
    plan = {}
    wp = load_workbook(path, data_only=False)["Plan"]
    for r in range(4, wp.max_row + 1):
        b, s = wp.cell(row=r, column=1).value, wp.cell(row=r, column=2).value
        if b:
            for m in range(1, 13):
                plan[(year, m, b, s)] = float(wp.cell(row=r, column=2 + m).value or 0)
    return path, plan


def net_worth(root):
    p = Path(root) / NET_WORTH
    if not p.exists():
        return []
    ws = load_workbook(p, data_only=True)["Balances"]
    by = defaultdict(lambda: [0.0, 0.0])
    for vals in ws.iter_rows(min_row=2, values_only=True):
        if not vals[0] or vals[5] is None:
            continue
        d = vals[0].date() if isinstance(vals[0], dt.datetime) else vals[0]
        i = 1 if (vals[4] or "").lower().startswith("liab") else 0
        by[ym(d)][i] += float(vals[5])
    return [{"month": k, "assets": round(a, 2), "liabilities": round(l, 2), "net": round(a - l, 2)}
            for k, (a, l) in sorted(by.items())]


def refresh(root, sample=False):
    root = Path(root)
    rows, issues = check(root)
    act = actuals(rows)
    years = sorted({r["Date"].year for r in rows}) or [dt.date.today().year]
    plan = {}
    for y in years:
        _, p = write_budget_actuals(root, y, act)
        plan.update(p)
    months = sorted({ym(r["Date"]) for r in rows})
    if not months:
        months = [ym(dt.date.today())]
    data = {
        "generated": now_pt(),
        "sample": sample,
        "currency": "CAD",
        "basis": "Cash basis, calendar year",
        "buckets": BUCKETS,
        "outflowBuckets": OUTFLOW_BUCKETS,
        "months": months,
        "byMonth": {},
        "netWorth": net_worth(root),
        "openFlags": [],
        "transactionCount": len(rows),
        "accounts": sorted({r["Account"] for r in rows if r.get("Account")}),
        "coverage": ({"from": f"{min(r['Date'] for r in rows):%Y-%m-%d}", "to": f"{max(r['Date'] for r in rows):%Y-%m-%d}"} if rows else None),
    }
    for mo in months:
        y, m = map(int, mo.split("-"))
        subs = []
        for b, s in all_rows():
            a, pl = act.get((y, m, b, s), 0.0), plan.get((y, m, b, s), 0.0)
            if a or pl:
                subs.append({"bucket": b, "sub": s, "actual": round(a, 2), "plan": round(pl, 2)})
        merch = defaultdict(lambda: [0.0, 0])
        for r in rows:
            if ym(r["Date"]) == mo and r["Bucket"] == "Discretionary Living" and r["Amount"] < 0:
                k = merchant(r["Description"])
                merch[k][0] += -r["Amount"]
                merch[k][1] += 1
        data["byMonth"][mo] = {
            "actual": {b: round(sum(x["actual"] for x in subs if x["bucket"] == b), 2) for b in BUCKETS},
            "plan": {b: round(sum(x["plan"] for x in subs if x["bucket"] == b), 2) for b in BUCKETS},
            "subs": subs,
            "topMerchants": [{"name": k, "amount": round(v[0], 2), "count": v[1]}
                             for k, v in sorted(merch.items(), key=lambda kv: -kv[1][0])[:8]],
        }
    data["openFlags"] = [{"date": f"{r['Date']:%Y-%m-%d}", "description": r["Description"],
                          "amount": r["Amount"], "flag": r["Flag"], "account": r["Account"]}
                         for r in rows if r.get("Flag")][:50]
    out = root / DASH_DATA
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("// Generated by desk.py refresh. Do not edit by hand.\nwindow.DESK_DATA = "
                   + json.dumps(data, indent=1) + ";\n", encoding="utf-8")
    return out, issues


def main():
    if len(sys.argv) < 3 or sys.argv[1] not in {"refresh", "check"}:
        print(__doc__)
        sys.exit(1)
    cmd, root = sys.argv[1], sys.argv[2]
    if cmd == "check":
        rows, issues = check(root)
        print(f"{len(rows)} transactions; {len(issues)} issue(s)")
    else:
        out, issues = refresh(root, sample="--sample" in sys.argv)
        print(f"Dashboard data written: {out}")
    for i in issues:
        print("  -", i)


if __name__ == "__main__":
    main()
