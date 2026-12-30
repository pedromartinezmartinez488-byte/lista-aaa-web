"""Hoja 'Comparador': hasta 4 fondos lado a lado (desplegables), con gráficos.
Todo con fórmulas sobre Resumen / VL fin de mes / Rent. mensual, así que se recalcula solo.
Los datos de los gráficos van en la hoja oculta 'Datos comparador' (sus #N/A son intencionados)."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

COLORES = ["1F6E43", "2F75B5", "C55A11", "7030A0"]
NSLOT = 4


def hoja_comparador(wb, *, funds, R0, R1, months, LASTM, back, VC0, LASTCOL_V, mcol, mlabel,
                    CURLAB, YTDY, CYEARS, EST, F, HDR_FILL, PCT, etiquetas=None):
    ws = wb.create_sheet("Comparador", 1)
    dz = wb.create_sheet("Datos comparador")
    dz.sheet_state = "hidden"
    DZ = "'Datos comparador'"
    SL = [CL(3 + j) for j in range(NSLOT)]          # C..F en Comparador
    SEL, IDX = 4, 5                                  # fila del desplegable / fila (oculta) con la posición del fondo

    # ---------- lista de fondos (para el desplegable) ----------
    dz["A6"] = "Lista de fondos"
    etiquetas = etiquetas or [f"{f['fondo']} · {f['clase']} · {f['isin']}" for f in funds]
    for i, e in enumerate(etiquetas):
        dz.cell(R0 + i, 1, e)
    LISTA = f"{DZ}!$A${R0}:$A${R1}"

    # ---------- cabecera ----------
    ws["A1"] = "Comparador de fondos"; ws["A1"].font = F(bold=True, size=14, color="1F3B2D")
    ws["A2"] = ("Elige hasta 4 fondos en las celdas amarillas (flecha del desplegable; también puedes escribir el ISIN "
                "y elegirlo). Para dejar un hueco, borra la celda. En verde, el mejor valor de cada fila.")
    ws["A2"].font = F(size=9, italic=True, color="595959")
    hdr = F(bold=True, color="FFFFFF", size=10)
    ws.cell(3, 2, "").fill = HDR_FILL
    for j, c in enumerate(SL):
        x = ws[f"{c}3"]; x.value = f"Fondo {j + 1}"; x.font = hdr; x.fill = PatternFill("solid", fgColor=COLORES[j])
        x.alignment = Alignment(horizontal="center")
    ws.cell(SEL, 2, "Fondo ▼").font = F(bold=True, size=10)
    from openpyxl.workbook.defined_name import DefinedName
    dn = DefinedName("ListaFondos", attr_text=LISTA)
    try: wb.defined_names["ListaFondos"] = dn          # openpyxl >= 3.1
    except TypeError: wb.defined_names.append(dn)      # openpyxl 3.0
    dv = DataValidation(type="list", formula1="=ListaFondos", allow_blank=True, showDropDown=False)
    dv.error = "Elige un fondo de la lista."; dv.errorTitle = "Fondo no válido"
    dv.prompt = "Elige un fondo de la Lista AAA"; dv.promptTitle = "Comparador"
    ws.add_data_validation(dv)
    # por defecto: los 4 primeros fondos de la lista (mismo grupo)
    for j, c in enumerate(SL):
        x = ws[f"{c}{SEL}"]; x.value = dz.cell(R0 + j, 1).value
        x.font = F(size=9, bold=True, color="0000FF"); x.fill = PatternFill("solid", fgColor="FFF2CC")
        x.alignment = Alignment(wrap_text=True, vertical="center")
        dv.add(x)
        ws[f"{c}{IDX}"] = f'=IF({c}{SEL}="","",IFERROR(MATCH({c}{SEL},{LISTA},0),""))'
        ws[f"{c}{IDX}"].font = F(size=8, color="808080")
    ws.row_dimensions[SEL].height = 40
    ws.cell(IDX, 2, "Nº en la lista").font = F(size=8, color="808080")
    ws.row_dimensions[IDX].hidden = True

    def res(col):        # valor de la columna 'col' de Resumen para el fondo del slot
        rg = f"Resumen!${CL(col)}${R0}:${CL(col)}${R1}"
        return lambda c: f'=IF({c}${IDX}="","",IF(INDEX({rg},{c}${IDX})="","",INDEX({rg},{c}${IDX})))'

    # Rent. mensual: últimos 36 meses cerrados
    RM = f"'Rent. mensual'!${mcol(back(35))}${R0}:${mcol(LASTM)}${R1}"
    def m36(fn):
        return lambda c: (f'=IF({c}${IDX}="","",IF(COUNT(INDEX({RM},{c}${IDX},0))<36,"",'
                          f'{fn.format(f"INDEX({RM},{c}${IDX},0)")}))')

    ROWS = [  # (etiqueta, fórmula(c), formato, mejor: max/min/None)
        ("Fondo", lambda c: f'=IF({c}${IDX}="","",INDEX(Resumen!$C${R0}:$C${R1},{c}${IDX})&" "&INDEX(Resumen!$D${R0}:$D${R1},{c}${IDX}))', None, None),
        ("ISIN", res(5), None, None),
        ("Grupo", res(1), None, None),
        ("Categoría", res(2), None, None),
        ("Divisa", res(6), None, None),
        ("Último VL", res(8), "#,##0.00", None),
        ("Fecha último VL", res(9), "dd/mm/yyyy", None),
        ("RENTABILIDAD", None, None, None),
        (CURLAB, res(10), PCT, "max"),
        (f"YTD {YTDY}", res(11), PCT, "max"),
        ("1 mes", res(12), PCT, "max"),
        ("3 meses", res(13), PCT, "max"),
        ("6 meses", res(14), PCT, "max"),
        ("1 año", res(15), PCT, "max"),
        ("3 años (anualizada)", res(17), PCT, "max"),
        ("5 años (anualizada)", res(19), PCT, "max"),
        *[(str(y), res(20 + k), PCT, "max") for k, y in enumerate(CYEARS)],
        ("RIESGO", None, None, None),
        ("Volatilidad 1 año", res(25), "0.00%", "min"),
        ("Rentabilidad / volatilidad 1 año",
         lambda c: f'=IF(OR({c}{{r1a}}="",{c}{{rvol}}="",N({c}{{rvol}})=0),"",{c}{{r1a}}/{c}{{rvol}})', "0.00", "max"),
        ("Máx. caída (cierres mensuales, ventana del gráfico de 5 años)", None, PCT, "max"),   # se rellena abajo
        ("Peor mes (36 meses)", m36("MIN({})"), PCT, "max"),
        ("Mejor mes (36 meses)", m36("MAX({})"), PCT, "max"),
        ("Meses en positivo (36 meses)", m36('COUNTIF({},">0")/36'), "0%", "max"),
        ("Correlación con el Fondo 1 (36 meses)",
         lambda c: (f'=IF(OR($C${IDX}="",{c}${IDX}=""),"",IF(OR(COUNT(INDEX({RM},$C${IDX},0))<36,COUNT(INDEX({RM},{c}${IDX},0))<36),"",'
                    f'CORREL(INDEX({RM},$C${IDX},0),INDEX({RM},{c}${IDX},0))))'), "0.00", None),
        ("ESTRATEGIA", None, None, None),
        ("Estrategia de inversión", res(27), None, None),
        ("Origen del dato", res(26), None, None),
    ]
    r0 = 6
    pos = {lab: r0 + k for k, (lab, *_) in enumerate(ROWS)}
    r1a, rvol, rdd = pos["1 año"], pos["Volatilidad 1 año"], pos["Máx. caída (cierres mensuales, ventana del gráfico de 5 años)"]
    sec_fill = PatternFill("solid", fgColor="E8EFEA")
    line = Border(bottom=Side(style="thin", color="D9D9D9"))
    for k, (lab, fx, fmt, best) in enumerate(ROWS):
        r = r0 + k
        a = ws.cell(r, 2, lab); a.font = F(size=9, bold=(fx is None and lab.isupper()))
        a.alignment = Alignment(wrap_text=True, vertical="top")
        if fx is None and lab.isupper():
            for cc in range(2, 3 + NSLOT): ws.cell(r, cc).fill = sec_fill
            a.font = F(size=9, bold=True, color="1F3B2D"); continue
        for j, c in enumerate(SL):
            if lab.startswith("Máx. caída"):
                v = f'=IF({c}${IDX}="","",IF(COUNT({DZ}!{CL(17 + j)}$7:{CL(17 + j)}$67)=0,"",MIN({DZ}!{CL(17 + j)}$7:{CL(17 + j)}$67)))'
            else:
                v = fx(c).replace("{r1a}", str(r1a)).replace("{rvol}", str(rvol))
            x = ws[f"{c}{r}"]; x.value = v; x.font = F(size=9, bold=(lab == "Fondo"))
            x.alignment = Alignment(horizontal="left" if fmt is None else "center", vertical="top", wrap_text=(fmt is None))
            x.border = line
            if fmt: x.number_format = fmt
        if best:
            rng = f"$C{r}:${SL[-1]}{r}"
            fn = "MAX" if best == "max" else "MIN"
            ws.conditional_formatting.add(f"C{r}:{SL[-1]}{r}", FormulaRule(
                formula=[f"AND(ISNUMBER(C{r}),COUNT({rng})>1,C{r}={fn}({rng}))"],
                fill=PatternFill("solid", fgColor="C6EFCE"), font=Font(name="Arial", bold=True, color="006100")))
    ws.row_dimensions[pos["Estrategia de inversión"]].height = 95
    ws.row_dimensions[pos["Fondo"]].height = 30
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 30
    for c in SL: ws.column_dimensions[c].width = 34
    ws.freeze_panes = "C6"
    nota = pos["Origen del dato"] + 1
    ws.cell(nota, 2, "Notas: clases USD en dólares (no comparables directamente con las de euros). Celdas vacías = sin historia "
                     "suficiente. La correlación usa las rentabilidades mensuales de los 36 últimos meses cerrados. "
                     "Rentabilidades pasadas no garantizan rentabilidades futuras.").font = F(size=8, italic=True, color="595959")

    # ---------- datos para los gráficos (hoja oculta) ----------
    win = [back(60 - k) for k in range(61)]           # 61 cierres de mes: 5 años
    WR0, WR1 = 7, 7 + len(win) - 1
    VLR = f"'VL fin de mes'!$A${R0}:${CL(LASTCOL_V)}${R1}"
    dz["C6"] = "Mes"; dz["D6"] = "Col. VL"
    dz["C3"] = "Inicio común (fila de la ventana)"
    for j, c in enumerate(SL):
        vlc, b5, mx, dd = CL(5 + j), CL(9 + j), CL(13 + j), CL(17 + j)
        dz[f"{vlc}6"] = f"VL {j + 1}"
        dz[f"{b5}6"] = f"=IF(Comparador!{c}${pos['Fondo']}=\"\",\"Fondo {j + 1}\",Comparador!{c}${pos['Fondo']})"
        dz[f"{mx}6"] = f"Máx {j + 1}"; dz[f"{dd}6"] = f"Caída {j + 1}"
        dz[f"{vlc}4"] = f'=IFERROR(MATCH(TRUE,INDEX(ISNUMBER({vlc}{WR0}:{vlc}{WR1}),0),0),"")'
    dz["E3"] = f'=IF(COUNT(E4:H4)=0,"",MAX(E4:H4))'
    for k, ym in enumerate(win):
        r = WR0 + k
        dz.cell(r, 3, mlabel(ym)); dz.cell(r, 4, VC0 + months.index(ym))
        for j, c in enumerate(SL):
            vlc, b5, mx, dd = CL(5 + j), CL(9 + j), CL(13 + j), CL(17 + j)
            ix = f"Comparador!{c}${IDX}"
            dz[f"{vlc}{r}"] = f'=IF({ix}="",NA(),IF(ISNUMBER(INDEX({VLR},{ix},$D{r})),INDEX({VLR},{ix},$D{r}),NA()))'
            dz[f"{b5}{r}"] = (f'=IF(AND(ISNUMBER({vlc}{r}),$E$3<>""),IF({k + 1}>=$E$3,'
                              f'{vlc}{r}/INDEX({vlc}${WR0}:{vlc}${WR1},$E$3)*100,NA()),NA())')
            prev = f"IF(ISNUMBER({mx}{r - 1}),{mx}{r - 1},0)" if k else "0"
            dz[f"{mx}{r}"] = f"=IF(ISNUMBER({b5}{r}),MAX({b5}{r},{prev}),NA())"
            dz[f"{dd}{r}"] = f'=IF(ISNUMBER({b5}{r}),{b5}{r}/{mx}{r}-1,"")'
    # últimos 12 meses (base 100 en el cierre de hace un año)
    T0 = WR1 - 12
    dz["Z6"] = "Mes"
    for j in range(NSLOT):
        col = CL(27 + j); dz[f"{col}6"] = f"={CL(9 + j)}6"
        for k in range(13):
            r = 7 + k; src = f"{CL(5 + j)}{T0 + k}"
            if j == 0: dz.cell(r, 26, f"=C{T0 + k}")
            dz[f"{col}{r}"] = f"=IF(AND(ISNUMBER({src}),ISNUMBER({CL(5 + j)}${T0})),{src}/{CL(5 + j)}${T0}*100,NA())"
    # rentabilidades por periodo (gráfico de barras)
    PER = ["1 año", "3 años (anualizada)", "5 años (anualizada)", *[str(y) for y in CYEARS[:3]]]
    dz["AF6"] = "Periodo"
    for j, c in enumerate(SL):
        col = CL(33 + j); dz[f"{col}6"] = f"={CL(9 + j)}6"
        for k, p in enumerate(PER):
            r = 7 + k
            if j == 0: dz.cell(r, 32, p)
            dz[f"{col}{r}"] = f"=IF(ISNUMBER(Comparador!{c}{pos[p]}),Comparador!{c}{pos[p]},NA())"

    def linea(titulo, c0, r0_, r1_, cats, skip, yfmt="0"):
        ch = LineChart(); ch.title = titulo; ch.style = 2; ch.height = 8.5; ch.width = 17
        for j in range(NSLOT):
            ch.add_data(Reference(dz, min_col=c0 + j, min_row=6, max_row=r1_), titles_from_data=True)
            s = ch.series[j]; s.graphicalProperties.line.solidFill = COLORES[j]
            s.graphicalProperties.line.width = 22000; s.smooth = False
        ch.set_categories(Reference(dz, min_col=cats, min_row=r0_, max_row=r1_))
        ch.y_axis.majorGridlines = None; ch.y_axis.number_format = yfmt
        ch.x_axis.tickLblSkip = skip; ch.x_axis.number_format = "@"
        ch.legend.position = "b"; ch.legend.overlay = False
        ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.title.overlay = False; ch.display_blanks = "gap"; ch.visible_cells_only = False
        return ch

    gtop = nota + 2
    ws.cell(gtop, 2, "GRÁFICOS").font = F(size=9, bold=True, color="1F3B2D")
    for cc in range(2, 3 + NSLOT): ws.cell(gtop, cc).fill = sec_fill
    ws.add_chart(linea("Evolución de 100 € – 5 años (desde el inicio común)", 9, WR0, WR1, 3, 6), f"B{gtop + 1}")
    ws.add_chart(linea("Evolución de 100 € – últimos 12 meses", 27, 7, 19, 26, 1, "0.0"), f"E{gtop + 1}")
    bc = BarChart(); bc.type = "col"; bc.title = "Rentabilidad por periodo"; bc.height = 8.5; bc.width = 17
    for j in range(NSLOT):
        bc.add_data(Reference(dz, min_col=33 + j, min_row=6, max_row=6 + len(PER)), titles_from_data=True)
        bc.series[j].graphicalProperties.solidFill = COLORES[j]; bc.series[j].invertIfNegative = False
    bc.set_categories(Reference(dz, min_col=32, min_row=7, max_row=6 + len(PER)))
    bc.y_axis.number_format = "0%"; bc.y_axis.majorGridlines = None; bc.x_axis.tickLblPos = "low"
    bc.legend.position = "b"; bc.legend.overlay = False; bc.title.overlay = False
    bc.roundedCorners = False; bc.x_axis.delete = False; bc.y_axis.delete = False; bc.visible_cells_only = False
    ws.add_chart(bc, f"B{gtop + 19}")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "FFC000"
    return ws
