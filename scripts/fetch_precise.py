import requests, json, os, time, datetime
H={"User-Agent":"Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131 Safari/537.36","Content-Type":"application/json"}
D=os.path.dirname(os.path.abspath(__file__))
data=json.load(open(os.path.join(D,"data.json"),encoding="utf8"))
extra=json.load(open(os.path.join(D,"extra.json"),encoding="utf8"))
xids={k:v["xid"] for k,v in data.items() if v.get("xid")}
for k in ["LU1162516477","LU1378994690","LU2400291972","LU0171305526"]: xids["SIS_"+k]=extra[k]["xid"]
out={}; FRESH=True
LIMITE=time.time()+float(os.environ.get("FETCH_LIMITE_S","1080"))   # tope global (18 min por defecto)
p=os.path.join(D,"precise.json")
if os.path.exists(p): out=json.load(open(p,encoding="utf8"))
S=requests.Session(); S.headers.update(H)
fallos=[]
for n,(k,x) in enumerate(xids.items(),1):
    if k in out and not FRESH: continue
    if time.time()>LIMITE:
        fallos.append(k); print(n,k,"sin tiempo: se mantiene el dato anterior",flush=True); continue
    body={"days":(datetime.date.today()-datetime.date(2019,11,1)).days,"dataNormalized":False,"dataPeriod":"Day","dataInterval":1,"realtime":False,"yFormat":"0.######","timeServiceFormat":"JSON","returnDateType":"ISO8601","elements":[{"Type":"price","Symbol":x,"OverlayIndicators":[],"Params":{}}]}
    ok=False
    for t in range(4):
        try:
            r=S.post("https://markets.ft.com/data/chartapi/series",data=json.dumps(body),timeout=(10,45))
            j=r.json(); dates=j["Dates"]; close=[c for c in j["Elements"][0]["ComponentSeries"] if c["Type"]=="Close"][0]["Values"]
            new={d[:10]:v for d,v in zip(dates,close) if v is not None}
            if not new: raise ValueError("vacío")
            merged={d:v for d,v in out.get(k,[])}   # conserva histórico previo si FT devuelve menos días
            merged.update(new)
            out[k]=sorted([[d,v] for d,v in merged.items()])
            ok=True; break
        except Exception as e:
            print("  reintento",t+1,k,type(e).__name__,flush=True)
            time.sleep(3+3*t)
    if not ok: fallos.append(k)
    print(n,k,len(out.get(k,[])),out.get(k,[[None,None]])[-1],"" if ok else "FALLO (dato anterior)",flush=True)
    with open(p+".tmp","w",encoding="utf8") as fh: json.dump(out,fh)
    os.replace(p+".tmp",p)   # escritura atómica: nunca queda un precise.json a medias
    time.sleep(0.5)
print("DONE")
if fallos:
    print("FALLOS:",", ".join(fallos)); raise SystemExit(2)
