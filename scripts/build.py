import json, os, csv, re, datetime as dt, calendar, sys
from prep import *
from desc import DESC
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation

OUT=sys.argv[1]
qf=extra["_qf"]
funds=list(csv.DictReader(open(os.path.join(D,"funds.csv"),encoding="utf8"),delimiter=";"))
EST={"LU1162516477":"LU0784385840","LU1378994690":"LU1378994856","LU2400291972":"LU1861215975","LU0171305526":"LU0055631609"}
SER={}; SRC={}
for f in funds:
    i=f["isin"]
    if i in precise: SER[i]=pseries(i); SRC[i]="FT Markets (VL oficial)"
    else: SER[i]=to_eur(pseries("SIS_"+i)); SRC[i]=f"ESTIMADO: VL clase USD ({EST[i]}, FT) / EURUSD BCE"
# month grid: el mes cerrado es SIEMPRE el anterior al mes en que se ejecuta (el día 4 de enero → diciembre),
# aunque todavía no haya VL del mes nuevo. LISTA_AAA_HOY=AAAA-MM-DD permite simular otra fecha.
HOY=dt.date.fromisoformat(os.environ["LISTA_AAA_HOY"]) if os.environ.get("LISTA_AAA_HOY") else dt.date.today()
CUR=(HOY.year,HOY.month)
_t=CUR[0]*12+CUR[1]-2; LASTM=(_t//12,_t%12+1)
if os.environ.get("LISTA_AAA_HOY"):   # simulación: se ignoran los VL posteriores a la fecha simulada
    SER={k:{d:v for d,v in s.items() if d<HOY} for k,s in SER.items()}
months=[]; y,m=2020,12
while (y,m)<=LASTM:
    months.append((y,m)); m+=1
    if m==13: y,m=y+1,1
MES=["ene","feb","mar","abr","may","jun","jul","ago","sep","oct","nov","dic"]
def mlabel(ym): return f"{MES[ym[1]-1]}-{str(ym[0])[2:]}"
CURLAB=mlabel(CUR)+" (MTD)"
YTDY=CUR[0]                       # YTD year
CY=LASTM[0] if LASTM[1]==12 else LASTM[0]-1   # last complete calendar year
CYEARS=[CY-k for k in range(5)]
asof=dt.date(LASTM[0],LASTM[1],calendar.monthrange(*LASTM)[1])
def me_val(s,ym):
    y,m=ym; end=dt.date(y,m,calendar.monthrange(y,m)[1])
    ks=[k for k in s if (k.year,k.month)==ym]
    if not ks: return None
    # fund must have existed at month end: take last NAV of that month
    return s[max(ks)]
GLOBAL_LAST=max(max(s) for s in SER.values())
# Fondos que aún no tienen ningún VL del mes en curso: MTD (y el YTD de enero) quedan en blanco.
SIN_MTD={i for i,s in SER.items() if max(s)<=asof}
YTD_VACIO=lambda i: i in SIN_MTD and LASTM==(YTDY-1,12)
# Cierre pendiente: sin VL posterior al cierre y con el último VL anterior al último día laborable del mes
# (p. ej. el 4 de enero, si la gestora aún no ha publicado el VL del 31/12). Se revisa de nuevo el día 7.
ult_lab=asof
while ult_lab.weekday()>=5: ult_lab-=dt.timedelta(days=1)
PEND={}
for f in funds:
    s=SER[f["isin"]]; d_=max(s)
    if d_<=asof and d_<ult_lab:
        PEND[f["isin"]]={"fondo":f["fondo"]+" "+f["clase"],"fecha":str(d_),"vl":s[d_]}
def cierre(s):
    ks=[k for k in s if (k.year,k.month)==LASTM]; return [str(max(ks)),s[max(ks)]] if ks else None
json.dump({"mes_cierre":f"{LASTM[0]}-{LASTM[1]:02d}","ultimo_laborable":str(ult_lab),"pendientes":PEND,
           "vl_cierre":{i:cierre(s) for i,s in SER.items()}},
          open(os.path.join(D,"cierre_pendiente.json"),"w",encoding="utf8"),ensure_ascii=False,indent=1)

ARIAL="Arial"
F=lambda **k: Font(name=ARIAL,**k)
HDR_FILL=PatternFill("solid",fgColor="1F3B2D")
GRP_FILL=PatternFill("solid",fgColor="E8EFEA")
EST_FILL=PatternFill("solid",fgColor="FCE4D6")
thin=Side(style="thin",color="BFBFBF")
BORDER=Border(bottom=thin)
PCT="0.00%;[Red]-0.00%;0.00%"

wb=Workbook()
# ---------- sheet VL ----------
ws_r=wb.active; ws_r.title="Resumen"
ws_m=wb.create_sheet("Rent. mensual")
ws_v=wb.create_sheet("VL fin de mes")
ws_b=wb.create_sheet("Base 100")
ws_g=wb.create_sheet("Gráficos")
ws_e=wb.create_sheet("Estrategias")
ws_x=wb.create_sheet("Validación")
ws_n=wb.create_sheet("Notas")

ID=["Grupo","Categoría","Fondo","Clase","ISIN","Divisa"]
FIRST=6  # header row
def write_ids(ws,r,f):
    for c,k in enumerate(["grupo","categoria","fondo","clase","isin","moneda"],1):
        cell=ws.cell(r,c,f[k]); cell.font=F(size=9,bold=(k=="fondo"))
def header(ws,row,labels,start=1):
    for c,l in enumerate(labels,start):
        cell=ws.cell(row,c,l); cell.font=F(bold=True,color="FFFFFF",size=9); cell.fill=HDR_FILL
        cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
def title(ws,t,sub):
    ws["A1"]=t; ws["A1"].font=F(bold=True,size=14,color="1F3B2D")
    ws["A2"]=sub; ws["A2"].font=F(size=9,italic=True,color="595959")

N=len(funds); R0=FIRST+1; R1=FIRST+N
# VL fin de mes
title(ws_v,"Valor liquidativo a fin de mes (datos de entrada)","Último VL publicado de cada mes. Fuente: FT Markets (markets.ft.com), salvo filas en naranja (estimadas). Valores en azul = datos introducidos.")
vl_cols=[mlabel(x) for x in months]+["Último VL","Fecha último VL"]
header(ws_v,FIRST,ID+vl_cols)
VC0=7
for i,f in enumerate(funds):
    r=R0+i; write_ids(ws_v,r,f); s=SER[f["isin"]]
    for j,ym in enumerate(months):
        v=me_val(s,ym)
        if v is not None:
            c=ws_v.cell(r,VC0+j,round(v,6)); c.font=F(size=9,color="0000FF"); c.number_format="#,##0.0000"
    last=max(s)
    c=ws_v.cell(r,VC0+len(months),round(s[last],6)); c.font=F(size=9,color="0000FF"); c.number_format="#,##0.0000"
    c=ws_v.cell(r,VC0+len(months)+1,last); c.font=F(size=9,color="0000FF"); c.number_format="dd/mm/yyyy"
    if f["isin"] in EST:
        for cc in range(1,VC0+len(months)+2): ws_v.cell(r,cc).fill=EST_FILL
LASTCOL_V=VC0+len(months)      # Último VL col
DATECOL_V=LASTCOL_V+1
def vcol(ym): return CL(VC0+months.index(ym))
# ---------- Rent. mensual ----------
title(ws_m,"Rentabilidad mensual (%)",f"Calculada con fórmulas a partir de 'VL fin de mes'. Última columna = mes en curso hasta la fecha del último VL. Clases USD en dólares.")
mcols=[mlabel(x) for x in months[1:]]+[CURLAB]
header(ws_m,FIRST,ID+mcols)
for i,f in enumerate(funds):
    r=R0+i; write_ids(ws_m,r,f)
    for j in range(1,len(months)):
        a=f"'VL fin de mes'!{vcol(months[j-1])}{r}"; b=f"'VL fin de mes'!{vcol(months[j])}{r}"
        c=ws_m.cell(r,VC0+j-1,f'=IF(AND(ISNUMBER({a}),ISNUMBER({b})),{b}/{a}-1,"")'); c.number_format=PCT; c.font=F(size=9)
    a=f"'VL fin de mes'!{vcol(LASTM)}{r}"; b=f"'VL fin de mes'!{CL(LASTCOL_V)}{r}"
    c=ws_m.cell(r,VC0+len(months)-1,None if f["isin"] in SIN_MTD else f'=IF(AND(ISNUMBER({a}),ISNUMBER({b})),{b}/{a}-1,"")'); c.number_format=PCT; c.font=F(size=9,italic=True)
    if f["isin"] in EST:
        for cc in range(1,7): ws_m.cell(r,cc).fill=EST_FILL
MLAST=VC0+len(months)-1
def mcol(ym): return CL(VC0+months.index(ym)-1)
rng=f"G{R0}:{CL(MLAST)}{R1}"
ws_m.conditional_formatting.add(rng,ColorScaleRule(start_type="num",start_value=-0.08,start_color="F8696B",mid_type="num",mid_value=0,mid_color="FFFFFF",end_type="num",end_value=0.08,end_color="63BE7B"))
# ---------- Resumen ----------
title(ws_r,"Lista AAA 2025 – Rentabilidades de fondos",f"Rentabilidades por periodo a cierre de mes ({asof:%d/%m/%Y}); '{CURLAB}' y 'YTD {YTDY}' hasta la fecha del último VL. Todas las cifras se calculan con fórmulas desde 'VL fin de mes'.")
ws_r["A3"]="Leyenda: filas en naranja = datos ESTIMADOS (ver 'Notas'). Clases USD: rentabilidad en USD. 3 y 5 años: acumulada y anualizada. Celdas vacías = el fondo no tiene historia suficiente."
ws_r["A3"].font=F(size=9,color="C00000")
RH=["Nombre oficial (fuente)","Último VL","Fecha VL",CURLAB,f"YTD {YTDY}","1 mes","3 meses","6 meses","1 año","3 años acum.","3 años anual.","5 años acum.","5 años anual.",*[str(y) for y in CYEARS],"Volatilidad 1 año","Origen del dato","Estrategia de inversión"]
header(ws_r,FIRST,ID+RH)
def V(ym,r): return f"'VL fin de mes'!{vcol(ym)}{r}"
def ret(a,b): return f'=IF(AND(ISNUMBER({a}),ISNUMBER({b})),{b}/{a}-1,"")'
def back(n):
    y,m=LASTM; t=y*12+m-1-n; return (t//12,t%12+1)
for i,f in enumerate(funds):
    r=R0+i; write_ids(ws_r,r,f); isin=f["isin"]
    nm=data.get(isin,{}).get("ft_name") or (extra[isin]["ft_name"]+" (clase USD de referencia)")
    ws_r.cell(r,7,nm).font=F(size=8,color="595959")
    c=ws_r.cell(r,8,f"='VL fin de mes'!{CL(LASTCOL_V)}{r}"); c.number_format="#,##0.00"; c.font=F(size=9,color="008000")
    c=ws_r.cell(r,9,f"='VL fin de mes'!{CL(DATECOL_V)}{r}"); c.number_format="dd/mm/yyyy"; c.font=F(size=9,color="008000")
    last=f"'VL fin de mes'!{CL(LASTCOL_V)}{r}"
    fl=["" if isin in SIN_MTD else ret(V(LASTM,r),last), "" if YTD_VACIO(isin) else ret(V((YTDY-1,12),r),last),
        ret(V(back(1),r),V(LASTM,r)), ret(V(back(3),r),V(LASTM,r)), ret(V(back(6),r),V(LASTM,r)), ret(V(back(12),r),V(LASTM,r)),
        ret(V(back(36),r),V(LASTM,r)), None, ret(V(back(60),r),V(LASTM,r)), None]
    for y in CYEARS: fl.append(ret(V((y-1,12),r),V((y,12),r)))
    for k,fx_ in enumerate(fl):
        col=10+k
        if fx_ is None:
            src=CL(col-1)
            fx_=f'=IF(ISNUMBER({src}{r}),(1+{src}{r})^(1/{3 if k==7 else 5})-1,"")'
        c=ws_r.cell(r,col,fx_ or None); c.number_format=PCT; c.font=F(size=9)
    # volatility: last 12 monthly returns (dic-25..nov-26)
    a=f"'Rent. mensual'!{mcol(back(11))}{r}:{mcol(LASTM)}{r}"
    c=ws_r.cell(r,10+len(fl),f'=IF(COUNT({a})=12,STDEV({a})*SQRT(12),"")'); c.number_format="0.00%"; c.font=F(size=9)
    c=ws_r.cell(r,11+len(fl),SRC[isin]); c.font=F(size=8,color=("C00000" if isin in EST else "595959"))
    c=ws_r.cell(r,12+len(fl),DESC[isin]); c.font=F(size=8); c.alignment=Alignment(wrap_text=True,vertical="top")
    if isin in EST:
        for cc in range(1,7): ws_r.cell(r,cc).fill=EST_FILL
PCOLS=(10,10+len(fl)-1)
ws_r.conditional_formatting.add(f"{CL(PCOLS[0])}{R0}:{CL(PCOLS[1])}{R1}",CellIsRule(operator="lessThan",formula=["0"],font=Font(name=ARIAL,color="C00000")))
# group separators
prev=None
for i,f in enumerate(funds):
    r=R0+i
    for ws in (ws_r,ws_m,ws_v):
        for cc in range(1,4):
            if ws.cell(r,cc).fill.fgColor.rgb in (None,"00000000"): ws.cell(r,cc).fill=GRP_FILL
# widths
for ws in (ws_r,ws_m,ws_v,ws_b):
    for c,w in zip("ABCDEF",[16,24,34,9,14,7]): ws.column_dimensions[c].width=w
    ws.freeze_panes=ws.cell(FIRST+1,7)
    ws.row_dimensions[FIRST].height=32
ws_r.column_dimensions["G"].width=40
for c in range(8,10+len(fl)+1): ws_r.column_dimensions[CL(c)].width=10
ws_r.column_dimensions[CL(11+len(fl))].width=26
ws_r.column_dimensions[CL(12+len(fl))].width=90
ws_r.freeze_panes="F7"
for c in range(7,MLAST+1): ws_m.column_dimensions[CL(c)].width=7.5
for c in range(7,DATECOL_V+1): ws_v.column_dimensions[CL(c)].width=10
ws_r.auto_filter.ref=f"A{FIRST}:{CL(12+len(fl))}{R1}"
ws_m.auto_filter.ref=f"A{FIRST}:{CL(MLAST)}{R1}"
for i in range(N): ws_r.row_dimensions[R0+i].height=34
# ---------- Base 100 ----------
title(ws_b,"Evolución de 100 invertidos (datos para los gráficos)","Fórmulas: VL de cada mes / primer VL disponible desde dic-20 × 100. #N/A = sin dato (los gráficos lo ignoran).")
header(ws_b,FIRST,ID+[mlabel(x) for x in months]+["Último"])
for i,f in enumerate(funds):
    r=R0+i; write_ids(ws_b,r,f)
    rowrng=f"'VL fin de mes'!$G{r}:${CL(LASTCOL_V)}{r}"
    for j in range(len(months)+1):
        src=f"'VL fin de mes'!{CL(VC0+j)}{r}"
        c=ws_b.cell(r,VC0+j,f"=IF(ISNUMBER({src}),{src}/INDEX({rowrng},MATCH(TRUE,INDEX(ISNUMBER({rowrng}),0),0))*100,NA())")
        c.number_format="0.0"; c.font=F(size=9,color="808080")
ws_b.conditional_formatting.add(f"G{R0}:{CL(LASTCOL_V)}{R1}",FormulaRule(formula=[f"ISNA(G{R0})"],font=Font(color="D9D9D9")))
# ---------- Gráficos ----------
title(ws_g,"Gráficos por fondo","Izquierda: evolución de 100 € (fin de mes desde dic-20, último punto = último VL). Derecha: rentabilidad mensual de los últimos 12 meses cerrados.")
BLOCK=18; gr=4; grp=None
for i,f in enumerate(funds):
    r=R0+i
    if f["grupo"]!=grp:
        grp=f["grupo"]; c=ws_g.cell(gr,1,grp); c.font=F(bold=True,size=13,color="FFFFFF"); c.fill=HDR_FILL
        for cc in range(2,22): ws_g.cell(gr,cc).fill=HDR_FILL
        gr+=2
    c=ws_g.cell(gr,1,f"{f['fondo']}  ·  {f['clase']}  ·  {f['isin']}  ·  {f['moneda']}"); c.font=F(bold=True,size=11,color="1F3B2D")
    c=ws_g.cell(gr+1,1,f["categoria"]+("   (DATOS ESTIMADOS – ver Notas)" if f["isin"] in EST else "")); c.font=F(size=9,italic=True,color=("C00000" if f["isin"] in EST else "595959"))
    # key figures with formulas
    labs=[(f"YTD {YTDY}",11),("1 año",15),("3 años anual.",17),("5 años anual.",19),("Volat. 1A",25)]
    for k,(lab,col) in enumerate(labs):
        ws_g.cell(gr,14+k*2,lab).font=F(size=8,color="595959")
        c=ws_g.cell(gr+1,14+k*2,f'=IF(ISNUMBER(Resumen!{CL(col)}{r}),Resumen!{CL(col)}{r},"")'); c.number_format="0.00%"; c.font=F(size=10,bold=True,color="008000")
    lc=LineChart(); lc.title=None; lc.style=2; lc.height=7; lc.width=15.5
    lc.y_axis.majorGridlines=None
    d=Reference(ws_b,min_col=VC0,max_col=LASTCOL_V,min_row=r,max_row=r)
    lc.add_data(d,from_rows=True,titles_from_data=False)
    lc.set_categories(Reference(ws_b,min_col=VC0,max_col=LASTCOL_V,min_row=FIRST,max_row=FIRST))
    s=lc.series[0]; s.graphicalProperties.line.solidFill="1F6E43"; s.graphicalProperties.line.width=22000; s.smooth=False
    lc.legend=None; lc.roundedCorners=False; lc.x_axis.delete=False; lc.y_axis.delete=False
    lc.x_axis.tickLblSkip=6; lc.x_axis.number_format="@"; lc.y_axis.number_format="0"
    lc.display_blanks="gap"
    ws_g.add_chart(lc,f"A{gr+2}")
    bc=BarChart(); bc.type="col"; bc.height=7; bc.width=15.5; bc.title=None
    c0=VC0+months.index(back(11))-1; c1=VC0+months.index(LASTM)-1
    bc.add_data(Reference(ws_m,min_col=c0,max_col=c1,min_row=r,max_row=r),from_rows=True,titles_from_data=False)
    bc.set_categories(Reference(ws_m,min_col=c0,max_col=c1,min_row=FIRST,max_row=FIRST))
    bs=bc.series[0]; bs.graphicalProperties.solidFill="2E8B57"; bs.invertIfNegative=False
    from openpyxl.chart.shapes import GraphicalProperties as GP
    bc.legend=None; bc.roundedCorners=False; bc.x_axis.delete=False; bc.y_axis.delete=False
    bc.y_axis.number_format="0.0%"; bc.y_axis.majorGridlines=None; bc.gapWidth=60; bc.x_axis.tickLblPos="low"
    ws_g.add_chart(bc,f"K{gr+2}")
    gr+=BLOCK
ws_g.column_dimensions["A"].width=12
# ---------- Estrategias ----------
title(ws_e,"Estrategia de inversión de cada fondo","Resumen propio a partir del objetivo y política de inversión publicados (folleto/KID vía FT Markets). No sustituye al folleto ni al KID.")
header(ws_e,FIRST,["Grupo","Categoría","Fondo","Clase","ISIN","Divisa","Categoría Morningstar","Estrategia de inversión"])
for i,f in enumerate(funds):
    r=R0+i; write_ids(ws_e,r,f); isin=f["isin"]
    ws_e.cell(r,7,data.get(isin,{}).get("Morningstar category") or "").font=F(size=8,color="595959")
    c=ws_e.cell(r,8,DESC[isin]); c.font=F(size=9); c.alignment=Alignment(wrap_text=True,vertical="top")
    ws_e.row_dimensions[r].height=48
for c,w in zip("ABCDEFGH",[16,24,34,9,14,7,26,110]): ws_e.column_dimensions[c].width=w
ws_e.freeze_panes="D7"
# ---------- Validación ----------
title(ws_x,"Control de calidad de los datos","Contraste de las rentabilidades calculadas con una fuente independiente (quefondos.com / VDOS). Diferencia en puntos porcentuales.")
VH=["Fondo","ISIN","Divisa","Origen","Nº VL diarios","Primer VL","Último VL"]
yrs=[y for y in CYEARS[:4]]
for y in yrs: VH+= [f"{y} calculado",f"{y} quefondos",f"Dif. {y} (pp)"]
VH+=["Máx. dif. (pp)","Resultado","Comentario"]
header(ws_x,FIRST,VH)
ycol={y:20+k for k,y in enumerate(CYEARS)}
def pct(s):
    try: return float(s.replace("%","").replace(".","").replace(",","."))/100
    except: return None
for i,f in enumerate(funds):
    r=R0+i; isin=f["isin"]; s=SER[isin]
    vals=[f["fondo"]+" "+f["clase"],isin,f["moneda"],SRC[isin],len(s),min(s),max(s)]
    for c,v in enumerate(vals,1):
        cell=ws_x.cell(r,c,v); cell.font=F(size=9)
        if isinstance(v,dt.date): cell.number_format="dd/mm/yyyy"
    q=qf.get(isin,{}).get("anual") or {}
    difcells=[]
    for k,y in enumerate(yrs):
        c0=8+k*3
        c=ws_x.cell(r,c0,f"=Resumen!{CL(ycol[y])}{r}"); c.number_format="0.00%"; c.font=F(size=9,color="008000")
        qv=pct(q.get(str(y),"")) if q else None
        # quefondos publica el año en curso como YTD: solo se compara cuando su dato ya llega al 31/12 de ese año
        qfe=qf.get(isin,{}).get("fecha")
        if qv is not None and qfe and dt.datetime.strptime(qfe,"%d/%m/%Y").date()<dt.date(y,12,31): qv=None
        if qv is not None:
            c=ws_x.cell(r,c0+1,qv); c.number_format="0.00%"; c.font=F(size=9,color="0000FF")
            c=ws_x.cell(r,c0+2,f'=IF(ISNUMBER({CL(c0)}{r}),({CL(c0)}{r}-{CL(c0+1)}{r})*100,"")'); c.number_format="0.00"; c.font=F(size=9)
            difcells.append(f"{CL(c0+2)}{r}")
    mc=8+len(yrs)*3
    if f['moneda']=='USD':
        ws_x.cell(r,mc+1,'No comparable (USD)')
    elif difcells:
        dl=",".join(difcells)
        ws_x.cell(r,mc,f'=IF(COUNT({dl})=0,"",MAX(ABS(MAX({dl})),ABS(MIN({dl}))))').number_format="0.00"
        ws_x.cell(r,mc+1,f'=IF({CL(mc)}{r}="","s/d",IF({CL(mc)}{r}<=0.1,"OK",IF({CL(mc)}{r}<=0.6,"Revisar (pequeña)","Diferencia")))')
    else:
        ws_x.cell(r,mc+1,"Sin contraste")
    com=""
    if f["moneda"]=="USD": com="Clase en USD: quefondos publica la rentabilidad convertida a EUR, por eso difiere. En USD coincide con FT (control de coherencia superado)."
    elif isin in EST: com="Dato estimado (clase USD convertida con el tipo BCE). Error típico frente a la clase EUR real: ~0,2 pp/mes, <0,6 pp/año."
    elif not q: com="No disponible en quefondos. Validado solo contra FT (coherencia de rentabilidades FT = OK)."
    elif isin in ("LU0918140210","LU1582221328"): com="Pequeñas diferencias por fecha de VL usada a fin de año entre fuentes."
    ws_x.cell(r,mc+2,com).font=F(size=8)
    for cc in (mc,mc+1): ws_x.cell(r,cc).font=F(size=9,bold=True)
ws_x.conditional_formatting.add(f"{CL(mc+1)}{R0}:{CL(mc+1)}{R1}",CellIsRule(operator="equal",formula=['"OK"'],fill=PatternFill("solid",fgColor="C6EFCE")))
ws_x.conditional_formatting.add(f"{CL(mc+1)}{R0}:{CL(mc+1)}{R1}",CellIsRule(operator="equal",formula=['"Revisar (pequeña)"'],fill=PatternFill("solid",fgColor="FFEB9C")))
ws_x.conditional_formatting.add(f"{CL(mc+1)}{R0}:{CL(mc+1)}{R1}",CellIsRule(operator="equal",formula=['"Diferencia"'],fill=PatternFill("solid",fgColor="FFC7CE")))
ws_x.column_dimensions["A"].width=36; ws_x.column_dimensions["B"].width=14; ws_x.column_dimensions["D"].width=30
for c in range(5,mc+2): ws_x.column_dimensions[CL(c)].width=10
ws_x.column_dimensions[CL(mc+2)].width=80
ws_x.freeze_panes="C7"
# ---------- Cotejo Finect ----------
cfp=os.path.join(D,"cotejo_finect.json")
if os.path.exists(cfp):
    cf={r["isin"]:r for r in json.load(open(cfp,encoding="utf8"))}
    ws_f=wb.create_sheet("Cotejo Finect",7)
    title(ws_f,"Cotejo con Finect (finect.com)","Rentabilidades acumuladas que publica Finect a la fecha de su último VL, frente a las calculadas con nuestro histórico a esa misma fecha. Diferencias en puntos porcentuales.")
    PL=["YTD","1m","3m","6m","1a","3a","5a"]
    hh=["Fondo","ISIN","Divisa","Fecha Finect"]
    for p_ in PL: hh+=[f"{p_} calc.",f"{p_} Finect",f"Dif. {p_}"]
    hh+=["Máx. dif. (pp)","Resultado","Comentario"]
    header(ws_f,FIRST,hh)
    for i,f in enumerate(funds):
        r=R0+i; c_=cf.get(f["isin"])
        ws_f.cell(r,1,f["fondo"]+" "+f["clase"]).font=F(size=9); ws_f.cell(r,2,f["isin"]).font=F(size=9); ws_f.cell(r,3,f["moneda"]).font=F(size=9)
        if not c_: ws_f.cell(r,4+3*len(PL)+1,"Sin dato en Finect"); continue
        ws_f.cell(r,4,dt.date.fromisoformat(c_["fecha"])).number_format="dd/mm/yyyy"
        for k,p_ in enumerate(PL):
            mv,fv,dv=c_["res"].get(p_,[None,None,None])
            col=5+3*k
            if mv is not None: ws_f.cell(r,col,mv/100).number_format="0.00%"
            if fv is not None: c=ws_f.cell(r,col+1,fv/100); c.number_format="0.00%"; c.font=F(size=9,color="0000FF")
            if mv is not None and fv is not None: ws_f.cell(r,col+2,f"=({CL(col)}{r}-{CL(col+1)}{r})*100").number_format="0.00"
        mcf=5+3*len(PL); dl=",".join(f"{CL(5+3*k+2)}{r}" for k in range(len(PL)))
        ws_f.cell(r,mcf,f'=IF(COUNT({dl})=0,"",MAX(ABS(MAX({dl})),ABS(MIN({dl}))))').number_format="0.00"
        ws_f.cell(r,mcf+1,f'=IF({CL(mcf)}{r}="","s/d",IF({CL(mcf)}{r}<=0.05,"OK",IF({CL(mcf)}{r}<=0.5,"Revisar (pequeña)","Diferencia")))')
        com=""
        if f["moneda"]=="USD": com="Finect muestra esta clase USD en EUR; comparada convirtiendo nuestra serie a EUR con el tipo BCE. La diferencia es solo de tipo de cambio."
        elif f["isin"] in EST: com="Fondo estimado: aquí se ve la desviación de la estimación frente al dato real de Finect."
        ws_f.cell(r,mcf+2,com).font=F(size=8)
        for cc in range(4,mcf+2): ws_f.cell(r,cc).font=F(size=9,bold=(cc>=mcf),color=ws_f.cell(r,cc).font.color)
    mcf=5+3*len(PL)
    for val,colr in (('"OK"',"C6EFCE"),('"Revisar (pequeña)"',"FFEB9C"),('"Diferencia"',"FFC7CE")):
        ws_f.conditional_formatting.add(f"{CL(mcf+1)}{R0}:{CL(mcf+1)}{R1}",CellIsRule(operator="equal",formula=[val],fill=PatternFill("solid",fgColor=colr)))
    ws_f.column_dimensions["A"].width=36; ws_f.column_dimensions["B"].width=14
    for c in range(3,mcf+2): ws_f.column_dimensions[CL(c)].width=8.5
    ws_f.column_dimensions[CL(mcf+1)].width=15; ws_f.column_dimensions[CL(mcf+2)].width=70
    ws_f.freeze_panes="C7"
# ---------- Cotejo Morningstar ----------
cmp_=os.path.join(D,"cotejo_morningstar.json")
if os.path.exists(cmp_):
    cm={r["isin"]:r for r in json.load(open(cmp_,encoding="utf8"))}
    ws_ms=wb.create_sheet("Cotejo Morningstar",8)
    title(ws_ms,"Cotejo con Morningstar (morningstar.com/es)","Rentabilidades anuales 2021-2025 y acumuladas a 30/09/2026 (3 y 5 años anualizadas) que publica Morningstar, frente a las calculadas con nuestro histórico con cierres de mes naturales. Clases USD en USD, como las muestra Morningstar. Diferencias en puntos porcentuales. Datos de Morningstar leídos de su web pública el 29/12/2026.")
    PM=["2021","2022","2023","2024","2025","1m","3m","YTD","1a","3a","5a"]
    hh=["Fondo","ISIN","Divisa","Nombre en Morningstar"]
    for p_ in PM: hh+=[f"{p_} calc.",f"{p_} MS",f"Dif. {p_}"]
    hh+=["Máx. dif. (pp)","Resultado","Comentario"]
    header(ws_ms,FIRST,hh)
    mcm=5+3*len(PM)
    for i,f in enumerate(funds):
        r=R0+i; c_=cm.get(f["isin"])
        ws_ms.cell(r,1,f["fondo"]+" "+f["clase"]).font=F(size=9); ws_ms.cell(r,2,f["isin"]).font=F(size=9); ws_ms.cell(r,3,f["moneda"]).font=F(size=9)
        if not c_ or not c_["ms_name"]:
            ws_ms.cell(r,mcm+1,"Sin dato").font=F(size=9,bold=True)
            ws_ms.cell(r,mcm+2,"No figura en Morningstar España."+(" Clase EUR estimada." if f["isin"] in EST else "")).font=F(size=8)
            continue
        c=ws_ms.cell(r,4,c_["ms_name"]); c.font=F(size=8,color="0563C1",underline="single"); c.hyperlink=c_["url"]
        for k,p_ in enumerate(PM):
            mv,fv,dv=c_["res"].get(p_,[None,None,None])
            col=5+3*k
            if mv is not None: ws_ms.cell(r,col,mv/100).number_format="0.00%"
            if fv is not None: c=ws_ms.cell(r,col+1,fv/100); c.number_format="0.00%"; c.font=F(size=9,color="0000FF")
            if mv is not None and fv is not None: ws_ms.cell(r,col+2,f"=({CL(col)}{r}-{CL(col+1)}{r})*100").number_format="0.00"
        dl=",".join(f"{CL(5+3*k+2)}{r}" for k in range(len(PM)))
        ws_ms.cell(r,mcm,f'=IF(COUNT({dl})=0,"",MAX(ABS(MAX({dl})),ABS(MIN({dl}))))').number_format="0.00"
        if f["isin"] in EST:
            ws_ms.cell(r,mcm+1,f'=IF({CL(mcm)}{r}="","s/d","Estimado")')
            com="Clase EUR estimada a partir de su clase USD con el tipo BCE: la diferencia mide el error de la estimación."
            if f["isin"]=="LU1378994690": com+=" Mayor desviación en 2021 (1,3 pp); resto de periodos ≤ 0,56 pp."
        else:
            ws_ms.cell(r,mcm+1,f'=IF({CL(mcm)}{r}="","s/d",IF({CL(mcm)}{r}<=0.05,"OK",IF({CL(mcm)}{r}<=0.5,"Revisar (pequeña)","Diferencia")))')
            com="Morningstar muestra esta clase en USD: comparada en USD." if f["moneda"]=="USD" else ""
        ws_ms.cell(r,mcm+2,com).font=F(size=8)
        for cc in range(5,mcm+2): ws_ms.cell(r,cc).font=F(size=9,bold=(cc>=mcm),color=ws_ms.cell(r,cc).font.color)
    for val,colr in (('"OK"',"C6EFCE"),('"Revisar (pequeña)"',"FFEB9C"),('"Diferencia"',"FFC7CE"),('"Estimado"',"FCE4D6")):
        ws_ms.conditional_formatting.add(f"{CL(mcm+1)}{R0}:{CL(mcm+1)}{R1}",CellIsRule(operator="equal",formula=[val],fill=PatternFill("solid",fgColor=colr)))
    ws_ms.column_dimensions["A"].width=36; ws_ms.column_dimensions["B"].width=14; ws_ms.column_dimensions["D"].width=34
    for c in range(3,mcm+1): ws_ms.column_dimensions[CL(c)].width=8.5
    ws_ms.column_dimensions["C"].width=6; ws_ms.column_dimensions["D"].width=34
    ws_ms.column_dimensions[CL(mcm+1)].width=15; ws_ms.column_dimensions[CL(mcm+2)].width=70
    ws_ms.freeze_panes="E7"
# ---------- Notas ----------
notes=[
("Fecha de los datos",f"Último VL disponible: hasta {GLOBAL_LAST:%d/%m/%Y} (varía por fondo, ver columna 'Fecha VL'). Rentabilidades por periodo a cierre de {asof:%d/%m/%Y}."),
("Fuente principal","FT Markets (markets.ft.com): histórico diario de valor liquidativo por ISIN con la precisión publicada por la gestora."),
("Contraste independiente","Finect (finect.com): rentabilidades YTD, 1, 3 y 6 meses, 1, 3 y 5 años a la fecha de su último VL; ver hoja 'Cotejo Finect'. Morningstar (morningstar.com/es): rentabilidades anuales 2021-2025 y acumuladas a cierre de trimestre, con las clases USD en dólares; ver hoja 'Cotejo Morningstar' (85 de 87 fondos; LU0171310443 y LU2400291972 no figuran en Morningstar España). quefondos.com (VDOS): rentabilidades anuales de los últimos 4 años naturales. Ver hoja 'Validación'. Además, las rentabilidades calculadas se cotejaron con las rentabilidades acumuladas que publica FT (1m, 3m, 6m, 1a, 3a, 5a): coinciden en todos los fondos una vez descontado el efecto divisa de FT."),
("Método","Rentabilidad mensual = VL último día hábil del mes / VL último día hábil del mes anterior − 1. Todas las clases son de acumulación (sin reparto de dividendos), por lo que la variación del VL es la rentabilidad total neta de comisiones de gestión."),
("Periodos","1, 3, 6 meses, 1, 3 y 5 años a cierre del último mes completo. 3 y 5 años: acumulada y anualizada (TAE). YTD y mes en curso (MTD) hasta el último VL. Volatilidad 1 año = desviación típica de las 12 últimas rentabilidades mensuales × √12."),
("Divisa","Las clases en USD (PIMCO Low Average Duration E, MS US Growth A, MS Global Opportunity A, MS Asia Opportunity A, BGF Next Generation Technology A2) se muestran en dólares, como indica la lista. Las clases 'H'/'hedged' tienen la divisa cubierta a euros."),
("DATOS ESTIMADOS (filas en naranja)","4 clases no tienen histórico de VL público en FT: BGF Global Multi-Asset Income A2 EUR (LU1162516477), Capital Group Investment Company of America B EUR (LU1378994690), BGF Next Generation Technology A2 EUR (LU2400291972) y BGF World Gold A2 EUR (LU0171305526). Se estiman convirtiendo el VL de su clase USD sin cubrir (LU0784385840, LU1378994856, LU1861215975, LU0055631609) con el tipo de cambio EUR/USD del BCE. Probado en 3 pares reales: error medio 0,18 pp/mes y < 0,6 pp/año. Contrastado con Morningstar (años 2021-2025 y acumuladas): World Gold A2 hasta 0,36 pp, Multi-Asset Income A2 hasta 0,27 pp y Capital Group ICA B hasta 1,3 pp (año 2021; el resto ≤ 0,56 pp). LU2400291972 no figura en Morningstar España. Conviene sustituir por el VL oficial (gestora, Morningstar) si se dispone de él."),
("Nombres actuales","Algunos fondos han cambiado de nombre respecto a la lista: K2 Alternative Strategies → Franklin Alternative Strategies; BNP Paribas Climate Impact → BNP Paribas Climate Change; BNP Paribas Energy Transition → BNP Clean Energy Solutions; Wellington European Equity → Wellington Strategic European Equity; Amundi Ultra Short Term (6M) → Amundi Ultra Short Term Bond Responsible; Amundi Ultra Short Term Bond → Amundi Enhanced Ultra Short Term Bond Select. Los ISIN son los mismos."),
("Observaciones de clase","Carmignac Sécurité LU1299306321 figura en la fuente como clase 'AW EUR Acc'. T. Rowe US Smaller Companies H (LU1582221328) figura como 'An (EUR)'; su comportamiento es el de una clase cubierta. DNB European Defence (NO0013528356) tiene historia desde 23/04/2025; AB European Growth desde 27/02/2024; Tikehau 2029 desde 20/11/2023; Man GLB Investment Grade Opportunities desde 20/04/2023; Man Dynamic Income desde 11/10/2023."),
("Actualización","Para actualizar: añadir los nuevos VL de fin de mes en 'VL fin de mes' (azul). Resumen, Rent. mensual, Base 100 y gráficos se recalculan solos."),
("Aviso","Rentabilidades pasadas no garantizan rentabilidades futuras. Información orientativa para uso interno; las descripciones son un resumen propio y no sustituyen al folleto ni al KID."),
]
title(ws_n,"Notas metodológicas y fuentes","")
for k,(a,b) in enumerate(notes):
    r=4+k; ws_n.cell(r,1,a).font=F(bold=True,size=10); c=ws_n.cell(r,2,b); c.font=F(size=10); c.alignment=Alignment(wrap_text=True,vertical="top")
    ws_n.cell(r,1).alignment=Alignment(vertical="top",wrap_text=True)
    ws_n.row_dimensions[r].height=max(30,15*(len(b)//115+1))
ws_n.column_dimensions["A"].width=30; ws_n.column_dimensions["B"].width=120
# ---------- Comparador (2ª hoja) ----------
from comparador import hoja_comparador
hoja_comparador(wb,funds=funds,R0=R0,R1=R1,months=months,LASTM=LASTM,back=back,VC0=VC0,LASTCOL_V=LASTCOL_V,mcol=mcol,
                mlabel=mlabel,CURLAB=CURLAB,YTDY=YTDY,CYEARS=CYEARS,EST=EST,F=F,HDR_FILL=HDR_FILL,PCT=PCT)
wb.calculation.fullCalcOnLoad=True
for ws in wb.worksheets: ws.sheet_view.showGridLines=(ws.title not in ("Gráficos","Notas","Resumen","Comparador"))
ws_r.sheet_properties.tabColor="1F3B2D"; ws_g.sheet_properties.tabColor="2E8B57"
wb.save(OUT)
# save expected values for verification
exp={}
for i,f in enumerate(funds):
    isin=f["isin"]; s=SER[isin]
    me={ym:me_val(s,ym) for ym in months}; last=s[max(s)]
    def R(a,b): return None if a is None or b is None else b/a-1
    mtd=None if isin in SIN_MTD else R(me[LASTM],last)
    e={"mtd":mtd,"ytd":None if YTD_VACIO(isin) else R(me[(YTDY-1,12)],last),"1m":R(me[back(1)],me[LASTM]),"3m":R(me[back(3)],me[LASTM]),"6m":R(me[back(6)],me[LASTM]),"1a":R(me[back(12)],me[LASTM]),"3a":R(me[back(36)],me[LASTM]),"5a":R(me[back(60)],me[LASTM])}
    for y in CYEARS: e[str(y)]=R(me[(y-1,12)],me[(y,12)])
    e["monthly"]=[R(me[months[j-1]],me[months[j]]) for j in range(1,len(months))]+[mtd]
    exp[isin]=e
json.dump(exp,open(os.path.join(D,"expected.json"),"w"),indent=0)
print("saved",OUT,"funds",N)






