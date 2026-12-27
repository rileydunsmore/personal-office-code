"""End-to-end tests with a made-up client. Run: python3 -m pytest (needs LibreOffice)."""
import email
import subprocess
from datetime import date
from pathlib import Path

import docx
import openpyxl
import pdfplumber
import pytest

from invoice import Stop, issue
from letter import read_letter

FEES = [("Setup and Training", "$1,200", "$600 due upon signing; $600 due upon delivery"),
        ("Records Assessment", "$450", "Due in full upon signing")]
DAY = date(2027, 1, 4)


def make_letter(folder, fees=FEES, client_signs="Jordan Sample", company="Maple Lane Bakery", extra="",
                number="EL9001"):
    d = docx.Document()
    d.add_paragraph(f"Private and confidential\t{number}")
    d.add_paragraph("Ms. Jordan Sample\nOwner\nMaple Lane Bakery\n123 Example Street\nKelowna, BC  V1Y 0A0")
    d.add_paragraph("Re: Engagement Letter")
    d.add_paragraph('Dunsmore Consulting ("Consultant") will provide the services described below '
                    f'to {company} ("Client"). {extra}' + "Filler text about the services. " * 15)
    table = d.add_table(rows=1, cols=3)
    for cell, text in zip(table.rows[0].cells, ("Item", "Fee", "Payment Schedule")):
        cell.text = text
    for fee in fees:
        for cell, text in zip(table.add_row().cells, fee):
            cell.text = text
    d.add_paragraph("Fees are due for payment within 10 days of invoice.", style="List Bullet")
    for name, signed in (("Riley Dunsmore, Principal", "R Dunsmore"), ("Jordan Sample, Owner", client_signs)):
        p = d.add_paragraph("Signature: ")
        p.add_run(signed or "_" * 23).underline = bool(signed)
        p.add_run("   Date: ____________")
        d.add_paragraph(name)
    path = folder / "letter.docx"
    d.save(path)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(folder), str(path)],
                   check=True, capture_output=True)
    return path.with_suffix(".pdf")


@pytest.fixture
def office(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Invoice Register"
    ws.append(["Invoice #", "Service Line", "Invoice Date", "Client", "Description", "Tax Year / Period", "Subtotal",
               "GST Rate", "GST", "Total", "Due Date", "Status", "Date Paid", "Amount Paid", "Balance Owing",
               "Days Past Due", "Check", "Payment Method", "PDF Filed?", "Notes"])
    ws["A2"], ws["B2"] = 10100, "Tax"
    for r in range(2, 8):
        ws[f"H{r}"] = f'=IF(G{r}="","",Settings!$B$6)'
        ws[f"I{r}"] = f'=IF(G{r}="","",ROUND(G{r}*H{r},2))'
        ws[f"J{r}"] = f'=IF(G{r}="","",G{r}+I{r})'
        ws[f"K{r}"] = f'=IF(C{r}="","",C{r}+Settings!$B$7)'
        ws[f"O{r}"] = f'=IF(J{r}="","",J{r}-N(N{r}))'
    settings = wb.create_sheet("Settings")
    settings["B6"], settings["B7"], settings["B9"] = 0, 30, 20100
    clients = wb.create_sheet("Clients")
    clients.append(["Client", "Service Line", "Contact Name", "Email", "Phone", "Active?", "Notes"])
    wb.save(tmp_path / "register.xlsx")

    t = docx.Document()
    t.add_paragraph("Bill To: {{BILL_TO}}")
    t.add_paragraph("Per engagement letter {{LETTER}}")
    t.add_paragraph("Date: {{DATE}} No: {{NUMBER}} Due: {{DUE_DATE}} net {{TERMS}}")
    row = t.add_table(rows=1, cols=2).rows[0].cells
    row[0].text, row[1].text = "{{ITEM}}", "${{AMOUNT}}"
    t.add_paragraph("Amount payable ${{TOTAL}}")
    t.save(tmp_path / "template.docx")
    return tmp_path


def run(office, details, **kw):
    return issue(details, office / "register.xlsx", office / "template.docx", office / "out", DAY, **kw)


def rows(office):
    ws = openpyxl.load_workbook(office / "register.xlsx", data_only=True)["Invoice Register"]
    return [[c.value for c in r] for r in ws.iter_rows(min_row=3) if r[0].value]


def test_signed_letter_makes_matching_pdf_row_and_email(office):
    details = read_letter(make_letter(office))
    assert details["problems"] == []
    res = run(office, details, email="jordan@example.com")
    assert (res["number"], str(res["total"]), res["due"]) == (20100, "1050.00", date(2027, 1, 14))
    [row] = rows(office)
    assert row[0] == 20100 and row[3] == "Maple Lane Bakery" and row[9] == 1050 and row[11] == "Draft"
    assert row[2] == 46391 and row[10] == 46401  # Excel serial dates
    with pdfplumber.open(res["pdf"]) as pdf:
        text = pdf.pages[0].extract_text()
    assert "20100" in text and "EL9001" in text and "1,050.00" in text and "January 14, 2027" in text and "GST" not in text
    msg = email.message_from_bytes(res["email"].read_bytes())
    assert msg["To"] == "jordan@example.com" and msg["X-Unsent"] == "1"
    assert [p.get_filename() for p in msg.walk()][-1] == "20100 - Maple Lane Bakery.pdf"


def test_revised_letter_number_and_replaced_letter(office):
    details = read_letter(make_letter(office, number="EL9001-01", extra="It replaces letter EL9001. "))
    assert details["problems"] == [] and details["number"] == "EL9001-01"


def test_delivery_invoice_takes_next_number_and_saved_email(office):
    letter = make_letter(office)
    run(office, read_letter(letter), email="jordan@example.com")
    res = run(office, read_letter(letter, "delivery"))
    assert (res["number"], str(res["total"]), res["to"]) == (20101, "600.00", "jordan@example.com")


def test_same_letter_is_not_invoiced_twice(office):
    details = read_letter(make_letter(office))
    run(office, details)
    with pytest.raises(Stop, match="already invoiced as 20100"):
        run(office, details)
    assert len(rows(office)) == 1


@pytest.mark.parametrize("change, problem", [
    ({"client_signs": ""}, "signature is missing"),
    ({"fees": [("Setup", "TBD", "Due upon signing")]}, "no dollar fee"),
    ({"fees": [("Setup", "$900", "$400 due upon signing; $400 due upon delivery")]}, "add to"),
    ({"fees": [("Setup", "$900", "Due upon delivery")]}, "No fee is due"),
    ({"company": "Another Bakery"}, "doesn't match the address"),
    ({"number": ""}, "no letter number"),
    ({"extra": "[legal name of the business] "}, "blanks"),
])
def test_unclear_letters_stop(office, change, problem):
    details = read_letter(make_letter(office, **change))
    assert problem in " ".join(details["problems"])
    before = (office / "register.xlsx").read_bytes()
    with pytest.raises(Stop):
        run(office, details)
    assert (office / "register.xlsx").read_bytes() == before and not (office / "out").exists()


def test_gst_registration_stops(office):
    wb = openpyxl.load_workbook(office / "register.xlsx")
    wb["Settings"]["B6"] = 0.05
    wb.save(office / "register.xlsx")
    with pytest.raises(Stop, match="GST"):
        run(office, read_letter(make_letter(office)))
