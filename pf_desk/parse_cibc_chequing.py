"""CIBC chequing PDF statement parser. parse(path) -> (header, transactions); sign from the running balance.
Run with paths to print a tie-out per statement."""
"""CIBC chequing PDF statement parser. Sign comes from the running balance."""
import re, sys, datetime as dt
import pdfplumber
MON={m:i for i,m in enumerate(["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"],1)}
AMT=r"[\d,]+\.\d{2}"
TX=re.compile(rf"^(?:([A-Z][a-z]{{2}}) (\d{{1,2}}) )?(.+?) ({AMT}) ({AMT})$")
SKIP=re.compile(r"^(Date Description|Transaction details|CIBC Account Statement|Account number|Branch transit|\(continued|10774E|Closing balance \$|Important:)")
def m2f(s): return float(s.replace(",","").replace("$",""))
def parse(path):
    text="\n".join((p.extract_text() or "") for p in pdfplumber.open(path).pages)
    m=re.search(r"For ([A-Z][a-z]{2}) (\d{1,2}) to ([A-Z][a-z]{2}) (\d{1,2}), (\d{4})",text)
    y=int(m.group(5)); end=dt.date(y,MON[m.group(3)],int(m.group(4)))
    start=dt.date(y if MON[m.group(1)]<=end.month else y-1,MON[m.group(1)],int(m.group(2)))
    h={"start":start,"end":end,
       "opening":m2f(re.search(rf"Opening balance on .*?\$({AMT})",text).group(1)),
       "withdrawals":m2f(re.search(rf"Withdrawals - ({AMT})",text).group(1)),
       "deposits":m2f(re.search(rf"Deposits \+ ({AMT})",text).group(1)),
       "closing":m2f(re.search(rf"Closing balance on .*?\$(-?{AMT})",text).group(1))}
    body=text[text.index("Transaction details"):]
    body=body[:body.index("Important:")] if "Important:" in body else body
    txns=[];bal=None;cur=None;date=None
    for line in body.split("\n"):
        line=line.strip()
        if not line or SKIP.match(line): continue
        if re.search(r"Opening balance \$",line):
            bal=m2f(re.search(AMT,line.split("balance")[1]).group(0)); 
            mm=re.match(r"([A-Z][a-z]{2}) (\d{1,2})",line); date=dt.date(start.year if MON[mm.group(1)]>=start.month else end.year,MON[mm.group(1)],int(mm.group(2))); continue
        if "Balance forward" in line:
            mm=re.match(r"([A-Z][a-z]{2}) (\d{1,2})",line)
            if mm: date=dt.date(end.year if MON[mm.group(1)]<=end.month else end.year-1,MON[mm.group(1)],int(mm.group(2)))
            continue
        mm=TX.match(line)
        if mm and not re.search(r"@ [\d.]+$",line):
            mon,day,desc,amt,newbal=mm.groups()
            if mon: date=dt.date(end.year if MON[mon]<=end.month else end.year-1,MON[mon],int(day))
            a=m2f(amt);nb=m2f(newbal)
            sign=1 if round(nb-bal,2)==round(a,2) else -1
            if round(bal+sign*a,2)!=round(nb,2): raise ValueError(f"balance break {path} {line}")
            bal=nb
            cur={"date":date.isoformat(),"desc":desc.strip(),"detail":[],"amount":sign*a}
            txns.append(cur); continue
        if cur is not None: cur["detail"].append(line)
    for t in txns:
        t["detail"]=" ".join(d for d in t["detail"] if not re.match(r"^RECORD-KEEPING|^CAPPED MONTHLY",d))
    return h,txns
if __name__=="__main__":
    for f in sys.argv[1:]:
        h,t=parse(f)
        w=-sum(x["amount"] for x in t if x["amount"]<0); d=sum(x["amount"] for x in t if x["amount"]>0)
        ok=abs(h["opening"]-w+d-h["closing"])<0.01 and abs(w-h["withdrawals"])<0.01 and abs(d-h["deposits"])<0.01
        print(f.split("/")[-1],h["start"],h["end"],h["opening"],round(w,2),round(d,2),h["closing"],"OK" if ok else "MISMATCH",len(t))
