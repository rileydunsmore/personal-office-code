#!/usr/bin/env python3
"""Turn Riley's Word invoice draft into a template with {{FIELDS}}.

    make_template.py "Invoice Draft.docx" invoice_template.docx

Only needed when the draft's layout changes.
"""
import copy
import sys

import docx
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Twips


def set_runs(paragraph, *parts):
    """Rewrite a paragraph as (text, formatted-like-run) pairs."""
    parts = [(text, copy.deepcopy(run._r.rPr)) for text, run in parts]
    for child in list(paragraph._p):
        if child is not paragraph._p.pPr:
            paragraph._p.remove(child)
    for text, rpr in parts:
        run = paragraph.add_run(text)
        if run._r.rPr is not None:
            run._r.remove(run._r.rPr)
        run._r.insert(0, rpr)


def find(paragraph, text):
    return next(r for r in paragraph.runs if text in r.text)


def main(source, target):
    doc = docx.Document(source)
    head, body = doc.tables
    bill, meta = (c.paragraphs[0] for c in head.rows[0].cells)
    plain = next(r for r in bill.runs if r.bold is False)
    set_runs(bill, ("Bill To:", bill.runs[0]), (" {{BILL_TO}}", plain))
    set_runs(meta, ("Date: {{DATE}}\nInvoice No: {{NUMBER}}\n", find(meta, "Date:")),
             ("Due Date: {{DUE_DATE}}", find(meta, "Due")))

    # One row for the heading, then one row that the tool repeats for each fee.
    row = body.rows[0]
    item_row = copy.deepcopy(row._tr)
    row._tr.addnext(item_row)
    title, blank = (c.paragraphs[0] for c in row.cells)
    set_runs(title, ("Professional services per engagement letter {{LETTER}}:", title.runs[0]))
    set_runs(blank)
    item, amount = (c.paragraphs[0] for c in body.rows[1].cells)
    for cell in body.rows[1].cells:
        borders = cell._tc.tcPr.find(qn("w:tcBorders"))
        cell._tc.tcPr.remove(borders)
    set_runs(item, ("{{ITEM}}", item.runs[2]))
    set_runs(amount, ("$\t{{AMOUNT}}", amount.runs[0]))
    total = body.rows[2].cells[1].paragraphs[0]
    set_runs(total, ("$\t{{TOTAL}}", total.runs[0]))
    for p in (amount, total):
        p.paragraph_format.tab_stops.add_tab_stop(Twips(1300), WD_TAB_ALIGNMENT.RIGHT)
    title.paragraph_format.space_after = blank.paragraph_format.space_after = 0
    for p in (item, amount):
        p.paragraph_format.space_before = p.paragraph_format.space_after = 0

    terms = body.rows[3].cells[0].paragraphs[0]
    net = find(terms, "net 7")
    net.text = net.text.replace("net 7", "net {{TERMS}}")
    due = next(p for p in doc.paragraphs if p.text.startswith("Due Date:"))
    find(due, "due ").text = "${{TOTAL}} due {{DUE_DATE}}"
    doc.save(target)


if __name__ == "__main__":
    main(*sys.argv[1:3])
