"""CIBC Visa PDF statement parser. parse(path) -> (header dict, transactions). Purchases negative, payments positive.
Run with paths to print a tie-out (opening + activity = closing) per statement."""
import re, sys, json, datetime as dt
import pdfplumber
MON={m:i for i,m in enumerate(["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"],1)}
CATS=["Personal and Household Expenses","Retail and Grocery","Transportation","Hotel, Entertainment and Recreation",
 "Restaurants","Home and Office Improvement","Health and Education","Foreign Currency Transactions",
 "Professional and Financial Services","Other Transactions"]
LINE=re.compile(r"^(?:Ý\s*)?([A-Z][a-z]{2}) (\d{2}) ([A-Z][a-z]{2}) (\d{2}) (.+?) (-?[\d,]+\.\d{2})$")
def money(s): return float(s.replace("$","").replace(",","").replace(" ",""))
def parse(path):
    pdf=pdfplumber.open(path); pages=[p.extract_text() or "" for p in pdf.pages]; text="\n".join(pages)
    hdr={}
    m=re.search(r"Statement Date\s*\n([A-Z][a-z]+ \d{1,2}, \d{4})",text); hdr["statement_date"]=dt.datetime.strptime(m.group(1),"%B %d, %Y").date()
    m=re.search(r"([A-Z][a-z]+ \d{1,2}) ?to ([A-Z][a-z]+ \d{1,2}, \d{4})",text)
    end=dt.datetime.strptime(m.group(2),"%B %d, %Y").date()
    start=dt.datetime.strptime(m.group(1)+f", {end.year}","%B %d, %Y").date()
    if start>end: start=start.replace(year=end.year-1)
    hdr["start"],hdr["end"]=start,end
    for k,pat in [("previous","Previous balance"),("payments","Payments"),("other_credits","Other credits"),("purchases","Purchases"),
                  ("cash_adv","Cash advances"),("interest","Interest"),("fees","Fees"),("total","Total balance =")]:
        mm=re.search(re.escape(pat)+r"\s*\+?\s*-?\s*\$?(-?[\d,]+\.\d{2})",text); hdr[k]=money(mm.group(1)) if mm else None
    txns=[]; section=None
    lines=[l.strip() for l in text.split("\n")]
    START=re.compile(r"^(?:Ý\s*)?[A-Z][a-z]{2} \d{2} [A-Z][a-z]{2} \d{2} ")
    merged=[];i=0
    while i<len(lines):
        l=lines[i]
        if START.match(l) and not LINE.match(l) and i+1<len(lines) and LINE.match(l+" "+lines[i+1]):
            l=l+" "+lines[i+1]; i+=1
        merged.append(l); i+=1
    for line in merged:
        if line.startswith("Your payments"): section="pay"
        elif line.startswith("Your interest"): section="int"
        elif line.startswith("Your fees"): section="fee"
        elif line.startswith("Your new charges"): section="chg"
        elif line.startswith("Information about your") or line.startswith("CIBC CreditSmart"): section=None
        if not section: continue
        mm=LINE.match(line)
        if not mm: continue
        tm,td,pm,pd,desc,amt=mm.groups()
        y=end.year if MON[tm]<=end.month else end.year-1
        d=dt.date(y,MON[tm],int(td))
        cat=""
        for c in CATS:
            if desc.endswith(" "+c): cat=c; desc=desc[:-len(c)-1]; break
        a=money(amt)
        # card ledger sign: purchases reduce cash (negative), payments/credits positive
        signed = a if section=="pay" else -a
        if section=="int": desc="CIBC INTEREST CHARGE - "+re.sub(r"\s*[\d.]+%$","",desc); cat="Interest"
        if section=="fee": desc="CIBC FEE - "+desc; cat="Fees"
        txns.append({"date":d.isoformat(),"desc":desc.strip(),"cibc_cat":cat,"amount":signed,"section":section})
    return hdr,txns
if __name__=="__main__":
    for f in sys.argv[1:]:
        h,t=parse(f)
        pay=sum(x["amount"] for x in t if x["section"]=="pay"); chg=-sum(x["amount"] for x in t if x["section"]!="pay")
        calc=round(h["previous"]-pay+chg,2)
        print(f.split("/")[-1], h["start"],h["end"],"prev",h["previous"],"pay",h["payments"],round(pay,2),"chg net",round(chg,2),
              "purch",h["purchases"],"int",h["interest"],"fees",h["fees"],"oc",h["other_credits"],"total",h["total"],"calc",calc,"OK" if abs(calc-(h["total"] or 0))<0.01 else "MISMATCH", len(t))
