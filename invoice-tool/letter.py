"""Read a signed Dunsmore Consulting engagement letter (PDF).

Everything that can't be read with confidence goes into `problems`, which
stops an invoice from being issued. `warnings` are for a person to look at.
"""
import re
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import pdfplumber

CONSULTANT = "Riley Dunsmore"
DEFAULT_TERMS_DAYS = 7  # net 7, as on Riley's invoice draft
MONEY = re.compile(r"\$\s?(\d[\d,]*(?:\.\d{2})?)")
LETTER_NUMBER = re.compile(r"EL\d{4}(?:-\d{2})?(?!\d)")  # EL1001, or EL1001-01 for a revision
BULLETS = ("•", "\uf0b7", "▪", "◦")


def money(text):
    return Decimal(text.replace(",", "")).quantize(Decimal("0.01"))


def text_lines(page):
    """Words grouped into visual lines, top to bottom."""
    lines = []
    for w in sorted(page.extract_words(), key=lambda w: (round(w["bottom"]), w["x0"])):
        if lines and abs(lines[-1][0]["bottom"] - w["bottom"]) < 3:
            lines[-1].append(w)
        else:
            lines.append([w])
    return [sorted(line, key=lambda w: w["x0"]) for line in lines]


def read_number(text, problems):
    """The letter's own number. It sits beside "Private and confidential" (or on the "Re:" line);
    elsewhere a letter may mention the one it replaces."""
    own = re.findall(r"^(?:Private and confidential|Re:).*$", text, re.M | re.I)
    for place in ("\n".join(own), text):
        numbers = sorted(set(LETTER_NUMBER.findall(place)))
        if len(numbers) == 1:
            return numbers[0]
        if numbers:
            problems.append("The letter mentions more than one letter number: " + ", ".join(numbers))
            return ""
    problems.append("The letter has no letter number (such as EL1001).")
    return ""


def read_client(text, problems):
    client = {"company": "", "contact": "", "bill_to": []}
    block = re.search(r"Private and confidential[^\n]*\n(.*?)\nRe:", text, re.S | re.I)
    if not block:
        problems.append("Couldn't find the client's address block.")
        return client
    lines = [re.sub(r"\s+", " ", l).strip() for l in block[1].split("\n") if l.strip()]
    lines[0] = re.sub(r"^(Mr|Mrs|Ms|Mx|Dr)\.?\s+", "", lines[0])
    client.update(contact=lines[0], bill_to=lines)
    named = re.search(r"\bto ([^()]{2,150}?) \([\"“]Client[\"”]\)", re.sub(r"\s+", " ", text))
    if named:
        client["company"] = next((l for l in lines if l in named[1]), "")
    if not client["company"]:
        problems.append("The client named in the letter doesn't match the address block.")
    return client


def read_fee_rows(pages, problems):
    """Rows of the Item / Fee / Payment schedule table, found by column position."""
    for page in pages:
        lines = text_lines(page)
        for i, line in enumerate(lines):
            words = [w["text"].lower() for w in line]
            if words[:3] != ["item", "fee", "payment"]:
                continue
            fee_x, pay_x = line[1]["x0"] - 3, line[2]["x0"] - 3
            rows, prev = [], line[0]["top"]
            for body in lines[i + 1:]:
                cells = [
                    " ".join(w["text"] for w in body if lo <= w["x0"] < hi)
                    for lo, hi in ((0, fee_x), (fee_x, pay_x), (pay_x, 9999))
                ]
                height = body[0]["bottom"] - body[0]["top"]
                if body[0]["text"].startswith(BULLETS):
                    return rows
                if not rows or body[0]["top"] - prev > 1.5 * height:
                    if not all(cells):
                        return rows
                    rows.append(cells)
                else:
                    rows[-1] = [f"{a} {b}".strip() for a, b in zip(rows[-1], cells)]
                prev = body[0]["top"]
            problems.append("The fee table reaches the end of a page, so rows may be missing.")
            return rows
    problems.append("Couldn't find the fee table (Item, Fee, Payment schedule).")
    return []


def split_schedule(item, fee_text, schedule, when, problems):
    """Return (amounts due at `when`, description of anything not billed now)."""
    fee = MONEY.search(fee_text)
    clauses = [c.strip() for c in schedule.split(";") if c.strip()]
    if not fee:
        if any(when in c.lower() for c in clauses):
            problems.append(f"'{item}' is due at {when} but has no dollar fee: '{fee_text}'.")
        return [], [f"{item}: {fee_text}, {schedule}"]
    fee = money(fee[1])
    if fee <= 0:
        problems.append(f"The fee for '{item}' is zero.")
    now, later, total = [], [], Decimal(0)
    for clause in clauses:
        part, percent = MONEY.search(clause), re.search(r"(\d+(?:\.\d+)?)\s?%", clause)
        if part:
            amount = money(part[1])
        elif percent:
            amount = (fee * Decimal(percent[1]) / 100).quantize(Decimal("0.01"), ROUND_HALF_UP)
        elif len(clauses) == 1:
            amount = fee
        else:
            problems.append(f"Couldn't tell how much of '{item}' is due: '{clause}'.")
            continue
        total += amount
        if when in clause.lower():
            label = "flat fee" if amount == fee else f"portion due on {when}"
            now.append({"description": f"{item} ({label})", "amount": f"{amount:.2f}"})
        else:
            later.append(f"{item}: ${amount:,.2f}, {clause}")
    if total != fee:
        problems.append(f"The payments for '{item}' add to ${total:,.2f}, but the fee is ${fee:,.2f}.")
    return now, later


def has_ink(page, line):
    """True if anything is drawn, typed or stamped on the 'Signature: ____' line."""
    label = line[0]
    date = next((w for w in line if w["text"].startswith("Date")), None)
    x0, x1 = label["x1"] + 2, (date["x0"] - 2 if date else page.width - 72)
    label_chars = [c for c in page.chars
                   if abs(c["bottom"] - label["bottom"]) < 2 and label["x0"] - 1 <= c["x0"] < label["x1"]]
    baseline = page.height - label_chars[0]["matrix"][5]
    top, bottom = baseline - 20, baseline - 1.5  # above the underscores
    res = 144
    scale = res / 72
    img = page.to_image(resolution=res).original.convert("L")
    # Blank out neighbouring lines of text that reach into the band.
    for c in page.chars:
        if abs(c["bottom"] - label["bottom"]) > 4:
            img.paste(255, tuple(int(v * scale) for v in (c["x0"] - 1, c["top"], c["x1"] + 1, c["bottom"])))
    crop = img.crop(tuple(int(v * scale) for v in (x0, top, x1, bottom)))
    return sum(crop.histogram()[:215]) >= 60


def read_signatures(pages, problems, warnings):
    found = []
    for page in pages:
        lines = text_lines(page)
        for i, line in enumerate(lines):
            if line[0]["text"].startswith("Signature"):
                below = " ".join(w["text"] for w in lines[i + 1]) if i + 1 < len(lines) else ""
                found.append((CONSULTANT in below, has_ink(page, line)))
    client = [ink for ours, ink in found if not ours]
    ours = [ink for ours, ink in found if ours]
    if len(client) != 1:
        problems.append("Couldn't find the client's signature line.")
    elif not client[0]:
        problems.append("The client's signature is missing.")
    if ours != [True]:
        warnings.append("Riley's own signature is missing.")


def read_letter(path, when="signing"):
    problems, warnings = [], []
    with pdfplumber.open(path) as pdf:
        text = "\n".join(p.extract_text() or "" for p in pdf.pages)
        result = {"letter": Path(path).name, "due_at": when}
        if len(text) < 500:
            problems.append("This PDF is a scan with no readable text. Enter the details by hand.")
            return {**result, "number": "", "client": {"company": "", "contact": "", "bill_to": []}, "terms_days": DEFAULT_TERMS_DAYS,
                    "lines": [], "not_billed_now": [], "problems": problems, "warnings": warnings}
        blanks = re.findall(r"\[[^\]]{3,}\]", text)
        if blanks:
            problems.append("The letter still has blanks to fill in: " + ", ".join(sorted(set(blanks))))
        number = read_number(text, problems)
        client = read_client(text, problems)
        lines, later = [], []
        for item, fee, schedule in read_fee_rows(pdf.pages, problems):
            now, rest = split_schedule(item, fee, schedule, when, problems)
            lines += now
            later += rest
        if not lines:
            problems.append(f"No fee is due at {when}.")
        read_signatures(pdf.pages, problems, warnings)
    terms = re.search(r"within (\d+) days of (?:the )?invoice", re.sub(r"\s+", " ", text))
    if not terms:
        warnings.append(f"The letter doesn't give invoice payment terms, so net {DEFAULT_TERMS_DAYS} is used.")
    return {**result, "number": number, "client": client, "terms_days": int(terms[1]) if terms else DEFAULT_TERMS_DAYS,
            "lines": lines, "not_billed_now": later, "problems": problems, "warnings": warnings}
