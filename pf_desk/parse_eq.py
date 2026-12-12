"""EQ Bank PDF statement parser. Amounts carry explicit signs; tie-out uses the summary totals."""
import re, sys, datetime as dt
import pdfplumber
MON={m:i for i,m in enumerate(["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"],1)}
AMT=r"-?\$[\d,]+\.\d{2}"
def f(s): return float(s.replace("$","").replace(",",""))
TX=re.compile(rf"^([A-Z][a-z]{{2}}) (\d{{2}}) (.+?) ({AMT}) ({AMT})$")
def parse(path):
    t="\n".join((p.extract_text() or "") for p in pdfplumber.open(path).pages)
    t=re.sub("[\ue000-\uf8ff]","",t)
    m=re.search(r"Account # (\d+) ([A-Z][a-z]+ \d{2}, \d{4}) to ([A-Z][a-z]+ \d{2}, \d{4})",t)
    h={"acct":m.group(1),"start":dt.datetime.strptime(m.group(2),"%B %d, %Y").date(),"end":dt.datetime.strptime(m.group(3),"%B %d, %Y").date()}
    for k,pat in [("opening",r"Opening balance (\$[\d,]+\.\d{2})"),("deposits",r"Total deposits \+ (\$[\d,]+\.\d{2})"),
                  ("withdrawals",r"Total withdrawals - (\$[\d,]+\.\d{2})"),("closing",r"Closing balance = (\$[\d,]+\.\d{2})")]:
        h[k]=f(re.search(pat,t).group(1))
    tx=[]; seen=set()
    for line in t.split("\n"):
        mm=TX.match(line.strip())
        if not mm: continue
        mon,day,desc,amt,bal=mm.groups()
        y=h["end"].year if MON[mon]<=h["end"].month else h["end"].year-1
        tx.append({"date":dt.date(y,MON[mon],int(day)).isoformat(),"desc":desc.strip(),"amount":f(amt)})
    return h,tx
if __name__=="__main__":
    for p in sys.argv[1:]:
        h,t=parse(p); d=sum(x["amount"] for x in t if x["amount"]>0); w=-sum(x["amount"] for x in t if x["amount"]<0)
        ok=abs(d-h["deposits"])<.01 and abs(w-h["withdrawals"])<.01 and abs(h["opening"]+d-w-h["closing"])<.01
        print(p.split("/")[-1],h["start"],h["end"],h["opening"],round(d,2),round(w,2),h["closing"],"OK" if ok else "MISMATCH",len(t))
