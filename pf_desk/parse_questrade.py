"""Questrade monthly statement summary extractor: balance, book cost, contributions."""
import re, sys, datetime as dt
import pdfplumber
AMT=r"-?[\d,]+\.\d{2}"
def f(s): return float(s.replace(",",""))
def parse(path):
    pdf=pdfplumber.open(path)
    t="\n".join((p.extract_text() or "") for p in pdf.pages[:6])
    h={}
    m=re.search(r"Current month balance: \$("+AMT+r")",t); h["balance"]=f(m.group(1))
    m=re.search(r"Current month: ([A-Z][a-z]+ \d{1,2}, \d{4})",t); h["date"]=dt.datetime.strptime(m.group(1),"%B %d, %Y").date()
    m=re.search(r"Last month balance: \$("+AMT+")",t); h["prev"]=f(m.group(1)) if m else None
    m=re.search(r"Account #: (\d+)",t); h["acct"]=m.group(1)
    m=re.search(r"Type: Individual ([^\n]+?) Account opened",t) or re.search(r"Type: ([^\n]+)",t); h["type"]=m.group(1).strip()
    m=re.search(r"Total ("+AMT+") ("+AMT+r") Total ("+AMT+") ("+AMT+")",t)
    h["book"]=f(m.group(3)) if m else None
    m=re.search(r"Contributions\S* ("+AMT+")",t); h["ytd_contrib"]=f(m.group(1)) if m else None
    m=re.search(r"Withdrawals ("+AMT+"|-)",t); h["ytd_wd"]=(0.0 if not m or m.group(1)=='-' else f(m.group(1)))
    m=re.search(r"Borrowed[^\n]*\n",t)
    return h,t
if __name__=="__main__":
    for p in sys.argv[1:]:
        h,_=parse(p); print(p.split('/')[-1][:30],h)
