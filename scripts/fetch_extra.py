import requests, re, html, json, csv, os, time
H={"User-Agent":"Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131 Safari/537.36"}
D=os.path.dirname(os.path.abspath(__file__))
S=requests.Session(); S.headers.update(H)
out={}
# sister classes on FT
sis={"LU1162516477":"LU0784385840:USD","LU1378994690":"LU1378994856:USD","LU2400291972":"LU1861215975:USD","LU0171305526":"LU0055631609:USD"}
def plain(t): return re.sub(r'\s+',' ',re.sub(r'<[^>]+>','|',t))
def get(url,timeout=40,intentos=4):
    """GET con reintentos: FT corta a veces la conexión desde servidores en la nube."""
    for t in range(intentos):
        try:
            r=S.get(url,timeout=timeout); r.raise_for_status(); return r
        except Exception as e:
            if t==intentos-1: raise
            print("  reintento",t+1,url[:80],type(e).__name__,flush=True); time.sleep(5+5*t)
try: old=json.load(open(os.path.join(D,"extra.json"),encoding="utf8"))
except Exception: old={}
fallos=[]
for isin,sym in sis.items():
  try:
    r=get(f"https://markets.ft.com/data/funds/tearsheet/performance?s={sym}")
    xid=(re.search(r'xid&quot;:&quot;(\d+)',r.text) or re.search(r'"xid":"(\d+)"',r.text)).group(1)
    m=re.search(r'<h1[^>]*mod-tearsheet-overview__header__name[^>]*>(.*?)</h1>',r.text,re.S)
    rec={"symbol":sym,"xid":xid,"ft_name":html.unescape(re.sub(r'<[^>]+>','',m.group(1))).strip() if m else None}
    s=get(f"https://markets.ft.com/data/funds/tearsheet/summary?s={sym}"); p=plain(s.text)
    j=p.find("|Objective|")
    if j>0: rec["objective"]=html.unescape(p[j+11:j+3000].split("More ▼")[0].replace("|","")).strip()
    h=get(f"https://markets.ft.com/data/equities/ajax/get-historical-prices?startDate=2019/12/01&endDate={time.strftime('%Y/%m/%d')}&symbol={xid}",timeout=60).json()["html"]
    hist=[]
    for row in re.findall(r'<tr>(.*?)</tr>',h,re.S):
        cells=[html.unescape(re.sub(r'<[^>]+>','',c)).strip() for c in re.findall(r'<td[^>]*>(.*?)</td>',row,re.S)]
        if len(cells)>=5: hist.append([cells[0],cells[4]])
    if not hist: raise ValueError("histórico vacío")
    rec["hist"]=hist; out[isin]=rec; print(isin,sym,rec["ft_name"],len(hist),flush=True)
  except Exception as e:
    if isin in old: out[isin]=old[isin]
    fallos.append(isin); print(isin,"ERR",type(e).__name__,e,"- se mantiene el dato anterior",flush=True)
# ECB EURUSD
try:
    r=get("https://data-api.ecb.europa.eu/service/data/EXR/D.USD.EUR.SP00.A?startPeriod=2019-11-25&format=csvdata",timeout=60)
    fx={}
    for row in csv.DictReader(r.text.splitlines()):
        if row.get("OBS_VALUE"): fx[row["TIME_PERIOD"]]=float(row["OBS_VALUE"])
    print("fx",len(fx),max(fx))
except Exception as e:
    fx=old.get("_fx",{}); fallos.append("BCE"); print("BCE ERR",e,"- se mantiene el dato anterior",flush=True)
out["_fx"]=fx
# quefondos for all
funds=list(csv.DictReader(open(os.path.join(D,"funds.csv"),encoding="utf8"),delimiter=";"))
old_qf={}
try: old_qf=json.load(open(os.path.join(D,"extra.json"),encoding="utf8")).get("_qf",{})
except Exception: pass
qf={}
for f in funds:
  isin=f["isin"]
  for attempt in range(3):
    try:
        r=S.get(f"https://www.quefondos.com/es/fondos/ficha/index.html?isin={isin}",timeout=40)
        t=html.unescape(plain(r.text))
        rec={}
        m=re.search(r'Rentabilidades anuales.*?\|\|\|(\d{4})\|\|(\d{4})\|\|(\d{4})\|\|(\d{4})\|\|(\d{4}).*?Fondo\|\|([^|]*)\|\|([^|]*)\|\|([^|]*)\|\|([^|]*)\|\|([^|]*)\|',t)
        if m: rec["anual"]=dict(zip(m.groups()[:5],m.groups()[5:]))
        m=re.search(r'Rentabilidades acumuladas.*?Fondo\|\|([^|]*)\|\|([^|]*)\|\|([^|]*)\|\|([^|]*)\|\|([^|]*)\|',t)
        if m: rec["acum"]=dict(zip(["1m","3m","1a","3a","5a"],m.groups()))
        m=re.search(r'Valor liquidativo[^|]*\|+([^|]+)\|+([^|]+)\|',t); rec["vl"]=m.groups() if m else None
        m=re.search(r'Fecha[^|]*\|+(\d{2}/\d{2}/\d{4})',t); rec["fecha"]=m.group(1) if m else None
        m=re.search(r'Nombre[^|]*\|+([^|]+)\|',t);
        m2=re.search(r'<h2[^>]*>(.*?)</h2>',r.text,re.S)
        rec["nombre"]=html.unescape(re.sub(r'<[^>]+>','',m2.group(1))).strip() if m2 else None
        qf[isin]=rec; print(isin,rec.get("nombre"),rec.get("fecha"),rec.get("anual"),rec.get("acum"),flush=True)
    except Exception as e: print(isin,"ERR",e)
    time.sleep(1.5)
    if qf.get(isin,{}).get("anual"): break
    time.sleep(6*(attempt+1))
  if not qf.get(isin,{}).get("anual") and old_qf.get(isin,{}).get("anual"):
    qf[isin]=old_qf[isin]; print(isin,"usa dato anterior")
out["_qf"]=qf
json.dump(out,open(os.path.join(D,"extra.json"),"w",encoding="utf8"),ensure_ascii=False)
print("DONE")
if fallos:
    print("FALLOS:",", ".join(fallos)); raise SystemExit(2)   # el proceso en la nube lo avisa en el correo

