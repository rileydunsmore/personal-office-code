# Invoice tool

Turns a signed engagement letter into an invoice PDF, a row in the invoice register and an email draft. It never sends anything.

**Status: test version.** It has only been run with a made-up client on a copy of the register.

## Using it
Give Claude the signed letter and ask for the invoice. Claude runs two steps:

1. **Read.** Shows the client, the fees due now, the fees due later and anything that looks wrong. Check this before going on.

       python3 invoice.py read "signed letter.pdf" --details details.json

2. **Issue.** Fills the template, saves `<number> - <client>.pdf` and an email draft in the year folder, and adds the register row with the next consulting number.

       python3 invoice.py issue details.json --register "Invoice Register.xlsx" --template invoice_template.docx --out Invoices --email client@example.com

For a payment due on delivery, run step 1 again with `--when delivery`. The email address is saved on the register's Clients tab, so it is only needed once.

## When it stops
Nothing is issued if:
- the client's signature, the letter number or a fee is missing, or the payments don't add up to the fee
- the client named in the letter doesn't match the address block, or the letter still has `[blanks]`
- the same letter and payment were already invoiced (void the first invoice to redo it)
- the register's GST rate isn't zero: the invoice has no GST lines yet
- the letter is a scan with no readable text

It checks that something is on the signature line, not who signed. Look at the signature yourself.

## Good to know
- Put the letter number across from "Private and confidential", such as `EL1001` (the "Re:" line also works). Revisions are `EL1001-01`. The number is printed on the invoice and in the register's Notes.
- The due date follows the letter ("within 7 days of invoice"), or net 7 if the letter is silent. If the register's default is different, that row gets its own due date.
- New rows have status Draft. Change it to Sent after sending the email.
- Close the register in Excel before running the tool.
- The template is made from the Word invoice draft with `make_template.py`. It is kept in the office folder, not in Git.

## Setup and tests
Needs Python 3, LibreOffice and `pip install -r requirements.txt`. Tests use made-up data: `python3 -m pytest`.
