#!/usr/bin/env python3
"""Turn a signed engagement letter into an invoice. See README.md.

    invoice.py read LETTER.pdf --details details.json
    invoice.py issue details.json --register R.xlsx --template T.docx --out FOLDER
"""
import argparse
import copy
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal
from email.message import EmailMessage
from pathlib import Path

import docx
import pdfplumber

from letter import LETTER_NUMBER, read_letter
from register import Register

BC = timezone(timedelta(hours=-7))  # BC time, UTC-7 all year


class Stop(Exception):
    """A reason not to issue the invoice."""


def long_date(d):
    return f"{d:%B} {d.day}, {d.year}"


def fill(paragraph, values):
    for run in paragraph.runs:
        for key, value in values.items():
            if key in run.text:
                run.text = run.text.replace(key, value)  # a newline becomes a line break


def make_docx(template, path, values, lines):
    doc = docx.Document(template)
    for table in doc.tables:
        for row in list(table.rows):
            if "{{ITEM}}" not in "".join(c.text for c in row.cells):
                continue
            for i, line in enumerate(lines):
                tr = copy.deepcopy(row._tr)
                row._tr.addprevious(tr)
                last = i == len(lines) - 1
                for cell in docx.table._Row(tr, table).cells:
                    for p in cell.paragraphs:
                        amount = "{{AMOUNT}}" in p.text
                        fill(p, {"{{ITEM}}": line["description"], "{{AMOUNT}}": f"{Decimal(line['amount']):,.2f}"})
                        if amount and last:
                            for run in p.runs:
                                run.underline = True
            row._tr.getparent().remove(row._tr)
    paragraphs = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                paragraphs += cell.paragraphs
    for p in paragraphs:
        fill(p, values)
    left = re.findall(r"\{\{.*?\}\}", "\n".join(p.text for p in paragraphs))
    if left:
        raise Stop(f"The template has fields this tool doesn't know: {', '.join(set(left))}")
    doc.core_properties.title = f"Invoice {values['{{NUMBER}}']}"
    doc.save(path)


def to_pdf(path):
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(path.parent), str(path)],
                   check=True, capture_output=True, timeout=180)
    return path.with_suffix(".pdf")


def check_pdf(path, expected):
    """Read the finished PDF back and make sure the figures are on it."""
    with pdfplumber.open(path) as pdf:
        text = re.sub(r"\s+", " ", " ".join(p.extract_text() or "" for p in pdf.pages))
    missing = [e for e in expected if e not in text]
    if missing:
        raise Stop(f"The finished PDF is missing: {', '.join(missing)}")


def make_email(to, details, number, total, due, pdf):
    msg = EmailMessage()
    msg["Subject"] = f"Invoice {number} from Dunsmore Consulting"
    if to:
        msg["To"] = to
    msg["X-Unsent"] = "1"  # Outlook opens it as a draft
    msg.set_content(
        f"Hi {details['client']['contact'].split()[0]},\n\n"
        + (f"Thank you for signing engagement letter {details['number']}. " if details["due_at"] == "signing" else "")
        + f"Invoice {number} for ${total:,.2f} is attached, "
        f"due {long_date(due)}. Payment details are on the invoice.\n\n"
        "Please let me know if you have any questions.\n\n"
        "Riley Dunsmore\nDunsmore Consulting\n")
    msg.add_attachment(pdf.read_bytes(), maintype="application", subtype="pdf", filename=pdf.name)
    return msg.as_bytes()


def issue(details, register_path, template, out, day, email=None):
    if details["problems"]:
        raise Stop("The letter has open problems:\n- " + "\n- ".join(details["problems"]))
    client, lines = details["client"], details["lines"]
    if not (client["company"] and client["contact"] and client["bill_to"] and lines):
        raise Stop("The client details or invoice lines are missing.")
    amounts = [Decimal(l["amount"]) for l in lines]
    if min(amounts) <= 0:
        raise Stop("Every invoice line needs an amount above zero.")
    total = sum(amounts)
    reg = Register(register_path)
    if reg.gst_rate:
        raise Stop("The register's GST rate isn't zero, and this version can't show GST on an invoice.")
    if not LETTER_NUMBER.fullmatch(details["number"]):
        raise Stop("The letter number is missing.")
    note = f"Engagement letter {details['number']}, due on {details['due_at']}"
    if reg.has_note(note):
        raise Stop(f"This was already invoiced as {reg.has_note(note)}. Void that invoice first to redo it.")
    number = reg.next_number()
    due = day + timedelta(days=details["terms_days"])
    email = email or reg.client_email(client["company"])

    safe = re.sub(r'[<>:"/\\|?*]', "", client["company"]).strip(" .")
    folder = Path(out) / str(day.year)
    pdf_path = folder / f"{number} - {safe}.pdf"
    eml_path = folder / f"{number} - {safe} - email draft.eml"
    if pdf_path.exists() or eml_path.exists():
        raise Stop(f"{pdf_path.name} or its email draft already exists.")

    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / f"{number} - {safe}.docx"
        make_docx(template, work, {
            "{{BILL_TO}}": "\n".join(client["bill_to"]), "{{DATE}}": long_date(day), "{{NUMBER}}": str(number),
            "{{DUE_DATE}}": long_date(due), "{{TOTAL}}": f"{total:,.2f}", "{{TERMS}}": str(details["terms_days"]),
            "{{LETTER}}": details["number"],
        }, lines)
        pdf = to_pdf(work)
        check_pdf(pdf, [str(number), details["number"], client["company"], long_date(day), long_date(due), f"{total:,.2f}"]
                  + [f"{a:,.2f}" for a in amounts])
        reg.add_invoice(number, day, client["company"], "; ".join(l["description"] for l in lines),
                        total, details["terms_days"], note)
        reg.add_client(client["company"], client["contact"], email)
        new_register = Path(str(register_path) + ".new")
        folder.mkdir(parents=True, exist_ok=True)
        # The register is replaced last, so a failure never leaves a row without its PDF.
        try:
            shutil.copyfile(pdf, pdf_path)
            eml_path.write_bytes(make_email(email, details, number, total, due, pdf))
            reg.save(new_register)
            os.replace(new_register, register_path)
        except BaseException:
            for p in (pdf_path, eml_path, new_register):
                p.unlink(missing_ok=True)
            raise
    return {"number": number, "total": total, "due": due, "pdf": pdf_path, "email": eml_path, "to": email}


def show(d):
    print(f"Letter:   {d['number'] or 'NO NUMBER'} ({d['letter']})")
    print(f"Client:   {d['client']['company']} ({d['client']['contact']})")
    for l in d["lines"]:
        print(f"Bill now: {l['description']}: ${Decimal(l['amount']):,.2f}")
    print(f"Total:    ${sum(Decimal(l['amount']) for l in d['lines']):,.2f}, net {d['terms_days']}")
    for name, title in (("not_billed_now", "Not now"), ("warnings", "Warning"), ("problems", "PROBLEM")):
        for x in d[name]:
            print(f"{title + ':':<9} {x}")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="command", required=True)
    r = sub.add_parser("read", help="read a signed letter and write the details to check")
    r.add_argument("letter")
    r.add_argument("--details", required=True)
    r.add_argument("--when", default="signing", help="which payments to bill: signing (default) or delivery")
    i = sub.add_parser("issue", help="make the PDF, register row and email draft")
    i.add_argument("details")
    i.add_argument("--register", required=True)
    i.add_argument("--template", required=True)
    i.add_argument("--out", required=True, help="Invoices folder; the PDF goes in its year subfolder")
    i.add_argument("--email", help="client's address, if it isn't on the register's Clients tab")
    i.add_argument("--date", type=date.fromisoformat, default=datetime.now(BC).date())
    a = ap.parse_args()
    try:
        if a.command == "read":
            d = read_letter(a.letter, a.when.lower())
            Path(a.details).write_text(json.dumps(d, indent=2, ensure_ascii=False), encoding="utf-8")
            show(d)
            return 1 if d["problems"] else 0
        d = json.loads(Path(a.details).read_text(encoding="utf-8"))
        res = issue(d, a.register, a.template, a.out, a.date, a.email)
    except Stop as e:
        print(f"Stopped, nothing was issued. {e}")
        return 1
    print(f"Invoice {res['number']} for ${res['total']:,.2f}, due {long_date(res['due'])}")
    print(f"PDF:   {res['pdf']}\nEmail: {res['email']} (to {res['to'] or 'NO ADDRESS'}, not sent)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
