import json, os, re, csv, datetime as dt, calendar
D=os.path.dirname(os.path.abspath(__file__))
data=json.load(open(os.path.join(D,"data.json"),encoding="utf8"))
extra=json.load(open(os.path.join(D,"extra.json"),encoding="utf8"))
fx={dt.date.fromisoformat(k):v for k,v in extra["_fx"].items()}
def pdate(s):
    m=re.match(r'([A-Za-z]+, [A-Za-z]+ \d{2}, \d{4})',s.strip())
    return dt.datetime.strptime(m.group(1),"%A, %B %d, %Y").date()
def series(hist):
    out={}
    for d,v in hist:
        try: out[pdate(d)]=float(v.replace(",",""))
        except: pass
    return dict(sorted(out.items()))
precise=json.load(open(os.path.join(D,"precise.json"),encoding="utf8"))
def pseries(key):
    return dict(sorted((dt.date.fromisoformat(d),float(v)) for d,v in precise[key] if v is not None))
def fx_on(d):
    for k in range(8):
        x=fx.get(d-dt.timedelta(days=k))
        if x: return x
    return None
def to_eur(s):
    return {d:v/fx_on(d) for d,v in s.items() if fx_on(d)}
def month_ends(s):
    me={}
    for d,v in s.items(): me[(d.year,d.month)]=(d,v)
    return me
def mret(s):
    me=month_ends(s); ks=sorted(me); out={}
    for i in range(1,len(ks)):
        a,b=ks[i-1],ks[i]
        if (a[0]*12+a[1])+1==(b[0]*12+b[1]): out[b]=me[b][1]/me[a][1]-1
    return out
if __name__=="__main__":
    # method validation on pairs USD -> EUR unhedged
    for usd,eur in [("LU0073232471","LU2295319565"),("LU0552385295","LU2308174304"),("LU1378878430","LU2295319219")]:
        a=mret(to_eur(series(data[usd]["hist"]))); b=mret(series(data[eur]["hist"]))
        common=[k for k in b if k in a and k>=(2021,6)]
        errs=[abs(a[k]-b[k])*100 for k in common]
        print(usd,eur,len(common),"max err pp",round(max(errs),3),"mean",round(sum(errs)/len(errs),3))
        # annual
        for y in (2022,2023,2024,2025):
            pa=1;pb=1
            for m in range(1,13): pa*=1+a[(y,m)]; pb*=1+b[(y,m)]
            print("  ",y,round((pa-1)*100,2),round((pb-1)*100,2))
