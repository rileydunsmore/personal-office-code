"""Household budget taxonomy: buckets and sub-categories (Riley, 2026-12-11).

Cash basis, CAD, calendar year. Amounts in the ledger are signed:
positive = money in, negative = money out. Budget and actuals are positive numbers.
"""

BUCKETS = [
    "Income",
    "Fixed Essentials",
    "Discretionary Living",
    "Savings & Investments",
    "Debt Reduction",
]
TRANSFERS = "Transfers"  # kept in the ledger, excluded from every total
OUTFLOW_BUCKETS = BUCKETS[1:]

SUBCATEGORIES = {
    "Income": [
        "Net pay - Riley", "Net pay - Partner", "Consulting / side income",
        "Interest", "Government benefits", "Refunds & rebates", "Gifts & other income",
    ],
    "Fixed Essentials": [
        "Mortgage / rent", "Property tax", "Strata fees", "Home insurance",
        "Utilities", "Phone & internet", "Auto insurance", "Life & health insurance",
        "Childcare",
    ],
    "Discretionary Living": [
        "Groceries", "Gas & transit", "Vehicle upkeep & parking", "Health & pharmacy",
        "Personal care", "Household & home", "Dining out & coffee", "Entertainment",
        "Subscriptions", "Shopping & clothing", "Travel", "Hobbies & recreation",
        "Gifts & donations", "Pets", "Education & professional", "Cash withdrawals", "Other card (not itemized)", "Bank fees & misc",
    ],
    "Savings & Investments": [
        "TFSA", "RRSP", "FHSA", "RESP", "Non-registered investing", "GIC / term deposit", "Emergency fund",
    ],
    "Debt Reduction": [
        "Car loan", "Line of credit", "Student loan", "Other loan", "Interest & fees",
    ],
    TRANSFERS: ["Between own accounts", "Between partners", "Credit card payment", "Reimbursed / pass-through"],
}

LEDGER_COLUMNS = [
    "Txn ID", "Date", "Account", "Description", "Amount", "Bucket",
    "Subcategory", "Flag", "Notes", "Source file",
]

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def all_rows(include_transfers=False):
    """(bucket, subcategory) pairs in display order."""
    names = BUCKETS + ([TRANSFERS] if include_transfers else [])
    return [(b, s) for b in names for s in SUBCATEGORIES[b]]
