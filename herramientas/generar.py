import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment

import json
OUT = sys.argv[1]
# Estado opcional (lo escribe actualizar.py con los datos que ya tiene el Excel)
STATE = json.load(open(sys.argv[2], encoding="utf-8")) if len(sys.argv) > 2 else None
def _d(v):
    if isinstance(v, str) and len(v) == 10 and v[4] == "-" and v[7] == "-":
        return dt.date.fromisoformat(v)
    return v
F0, F1 = 5, 504            # filas de datos en Postulaciones
R = lambda col: f"Postulaciones!${col}${F0}:${col}${F1}"

NAVY, GRAY, LIGHT, YELLOW = "1F3864", "7F7F7F", "F2F2F2", "FFF2CC"
WHITE = "FFFFFF"
thin = Side(style="thin", color="D0D0D0")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def font(**k):
    k.setdefault("name", "Arial"); k.setdefault("size", 10)
    return Font(**k)

def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)

wb = Workbook()
wb._named_styles["Normal"].font = font()

# ---------------------------------------------------------------- Ajustes
aj = wb.active; aj.title = "Ajustes"
aj["A1"] = "Ajustes"; aj["A1"].font = font(size=14, bold=True, color=NAVY)
aj["A2"] = "Las celdas amarillas las puedes cambiar. Las listas de abajo alimentan los desplegables de «Postulaciones»."
aj["A2"].font = font(italic=True, color=GRAY)
params = [
    ("Meta de postulaciones por semana", 10, "0"),
    ("Días sin respuesta para hacer seguimiento", 7, "0"),
    ("Días sin respuesta para darla por perdida", 21, "0"),
    ("Mínimo de postulaciones para confiar en un %", 5, "0"),
    ("Fecha en que empezó la búsqueda", dt.date.today(), "dd/mm/yyyy"),
]
if STATE:
    params = [(lab, _d(STATE["params"][i]), fmt) for i, (lab, _, fmt) in enumerate(params)]
for i, (lab, val, fmt) in enumerate(params):
    r = 4 + i
    aj.cell(r, 1, lab).font = font(bold=True)
    c = aj.cell(r, 2, val); c.fill = fill(YELLOW); c.number_format = fmt; c.border = BORDER
    c.font = font(color="0000FF")
aj["C4"] = "Sugerencia: 10 por semana (2 por día laborable)."
aj["C7"] = "Con menos de esto, el % de un grupo es casualidad."
for a in ("C4", "C7"): aj[a].font = font(italic=True, color=GRAY)

LISTS = {  # columna: (título, valores, cupos)
    "A": ("Portal", ["LinkedIn – solicitud sencilla", "LinkedIn → web de la empresa", "Computrabajo",
                     "TopTrabajos", "Get on Board", "Web de la empresa", "Referido",
                     "Reclutador me escribió", "Otro"], 12),
    "B": ("Modalidad", ["Remoto", "Híbrido", "Presencial"], 3),
    "C": ("Stack principal", [".NET / C#", "Full Stack .NET + React", "React / Frontend",
                              "Full Stack JS (React + Node)", "Otro"], 8),
    "D": ("Nivel que piden", ["Práctica / Trainee", "Junior", "Semi senior", "Senior", "No lo dice"], 5),
    "E": ("Inglés que piden", ["No lo pide", "Básico (A2)", "Intermedio (B1)", "Intermedio alto (B2)",
                               "Avanzado (C1+)"], 5),
    "F": ("Versión del CV", ["v1 – español", "v1 – inglés"], 6),
    "G": ("Etapa", ["1 · Enviada", "2 · CV visto", "3 · Me contactaron", "4 · Entrevista",
                    "5 · Prueba técnica", "6 · Oferta"], 6),
    "H": ("Resultado", ["En proceso", "Rechazado", "Sin respuesta", "Oferta aceptada",
                        "Oferta rechazada", "Me retiré"], 6),
    "I": ("Sí / No", ["Sí", "No"], 2),
}
if STATE:
    for col, vals in STATE["lists"].items():
        tit, _, slots = LISTS[col]
        LISTS[col] = (tit, vals[:slots], slots)
LH = 11  # fila de títulos de las listas
for col, (tit, vals, slots) in LISTS.items():
    h = aj[f"{col}{LH}"]; h.value = tit
    h.font = font(bold=True, color=WHITE); h.fill = fill(NAVY); h.alignment = Alignment(wrap_text=True)
    for k in range(slots):
        c = aj[f"{col}{LH + 1 + k}"]
        c.value = vals[k] if k < len(vals) else None
        c.border = BORDER
        if col in ("A", "C", "F"):
            c.fill = fill(YELLOW)
aj[f"A{LH-1}"] = "Listas (en amarillo puedes agregar opciones en los espacios vacíos):"
aj[f"A{LH-1}"].font = font(bold=True)
aj.column_dimensions["A"].width = 46
for col in "BCDEFGHI":
    aj.column_dimensions[col].width = 24
aj.column_dimensions["B"].width = 16
def lrange(col):
    return f"Ajustes!${col}${LH+1}:${col}${LH+LISTS[col][2]}"
P = {"meta": "Ajustes!$B$4", "seg": "Ajustes!$B$5", "perd": "Ajustes!$B$6",
     "min": "Ajustes!$B$7", "ini": "Ajustes!$B$8"}

# ---------------------------------------------------------- Postulaciones
po = wb.create_sheet("Postulaciones", 0)
COLS = [  # letra, título, ancho, auto?, lista
    ("A", "N.º", 5, True, None),
    ("B", "Fecha de postulación", 12, False, None),
    ("C", "Empresa", 20, False, None),
    ("D", "Puesto", 34, False, None),
    ("E", "Etapa máxima alcanzada", 18, False, "G"),
    ("F", "Resultado", 14, False, "H"),
    ("G", "Fecha de la 1.ª respuesta", 12, False, None),
    ("H", "Alerta", 22, True, None),
    ("I", "Portal", 26, False, "A"),
    ("J", "Modalidad", 11, False, "B"),
    ("K", "Ubicación / país", 18, False, None),
    ("L", "Stack principal", 24, False, "C"),
    ("M", "Nivel que piden", 14, False, "D"),
    ("N", "Años que piden (mínimo)", 10, False, None),
    ("O", "Inglés que piden", 18, False, "E"),
    ("P", "Salario publicado", 16, False, None),
    ("Q", "Versión del CV", 20, False, "F"),
    ("R", "¿Mensaje o carta personalizada?", 13, False, "I"),
    ("S", "¿Contacté a alguien de la empresa?", 13, False, "I"),
    ("T", "¿Postulé en las primeras 48 h?", 13, False, "I"),
    ("U", "Candidatos (aprox.)", 11, False, None),
    ("V", "Encaje (1–5)", 9, False, None),
    ("W", "Enlace", 30, False, None),
    ("X", "Notas", 46, False, None),
    ("Y", "Etapa (n.º)", 8, True, None),
    ("Z", "Me llamaron (1/0)", 9, True, None),
    ("AA", "Entrevista (1/0)", 9, True, None),
    ("AB", "Respondieron (1/0)", 10, True, None),
    ("AC", "Días hasta la respuesta", 10, True, None),
    ("AD", "Días desde que postulé", 10, True, None),
    ("AE", "Semana (lunes)", 12, True, None),
]
po["A1"] = "Mis postulaciones"; po["A1"].font = font(size=16, bold=True, color=NAVY)
po["A2"] = ("Llena las columnas de encabezado azul. Las de encabezado gris se calculan solas: no las toques. "
            "Los desplegables salen de la hoja «Ajustes».")
po["A2"].font = font(italic=True, color=GRAY)
HR = 4
for letter, tit, w, auto, lst in COLS:
    c = po[f"{letter}{HR}"]; c.value = tit
    c.font = font(bold=True, color=WHITE)
    c.fill = fill(GRAY if auto else NAVY)
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    c.border = BORDER
    po.column_dimensions[letter].width = w
po.row_dimensions[HR].height = 54
po[f"V{HR}"].comment = Comment("Qué tanto encajas, del 1 al 5: 5 = piden lo que tienes (junior, 0–2 años, "
                               "tu stack, inglés hasta B1); 1 = piden mucho más.", "Claude")
po[f"E{HR}"].comment = Comment("La etapa MÁS ALTA a la que llegaste. Si te entrevistaron y luego te "
                               "rechazaron, deja «4 · Entrevista» y pon «Rechazado» en Resultado.", "Claude")
po[f"N{HR}"].comment = Comment("Los años mínimos que pide la oferta. Si dice «0–2 años», pon 0. "
                               "Si no lo dice, déjalo vacío.", "Claude")

AUTO = {
    "A":  "=IF(C{r}=\"\",\"\",ROW()-" + str(HR) + ")",
    "H":  ("=IF(C{r}=\"\",\"\",IF(OR(AB{r}=1,AND(F{r}<>\"\",F{r}<>\"En proceso\")),\"\","
           "IF(N(AD{r})>=" + P["perd"] + ",\"Márcala «Sin respuesta»\","
           "IF(N(AD{r})>=" + P["seg"] + ",\"Haz seguimiento\",\"\"))))"),
    "Y":  "=IF(E{r}=\"\",\"\",VALUE(LEFT(E{r},1)))",
    "Z":  "=IF(C{r}=\"\",\"\",IF(N(Y{r})>=3,1,0))",
    "AA": "=IF(C{r}=\"\",\"\",IF(N(Y{r})>=4,1,0))",
    "AB": ("=IF(C{r}=\"\",\"\",IF(OR(G{r}<>\"\",N(Y{r})>=3,F{r}=\"Rechazado\","
           "F{r}=\"Oferta aceptada\",F{r}=\"Oferta rechazada\"),1,0))"),
    "AC": "=IF(OR(B{r}=\"\",G{r}=\"\"),\"\",G{r}-B{r})",
    "AD": "=IF(B{r}=\"\",\"\",TODAY()-B{r})",
    "AE": "=IF(B{r}=\"\",\"\",B{r}-WEEKDAY(B{r},2)+1)",
}
FMT = {"B": "dd/mm/yyyy", "G": "dd/mm/yyyy", "AE": "dd/mm/yyyy", "AC": "0", "AD": "0", "N": "0", "U": "#,##0"}
auto_letters = {l for l, _, _, a, _ in COLS if a}
for r in range(F0, F1 + 1):
    for letter, _, _, auto, _ in COLS:
        c = po[f"{letter}{r}"]
        c.border = BORDER
        if letter in AUTO:
            c.value = AUTO[letter].format(r=r)
        if auto:
            c.fill = fill(LIGHT); c.font = font(color="404040")
        if letter in FMT:
            c.number_format = FMT[letter]
        if letter in ("D", "X", "K"):
            c.alignment = Alignment(wrap_text=True, vertical="top")
        else:
            c.alignment = Alignment(vertical="top")

# El libro nuevo empieza vacío; actualizar.py le pasa las filas que ya tiene
DATA = []
if STATE:
    DATA = [{k: _d(v) for k, v in row.items()} for row in STATE["rows"]]
for i, row in enumerate(DATA):
    for k, v in row.items():
        if v is None or v == "":
            continue
        po[f"{k}{F0 + i}"] = v
        po[f"{k}{F0 + i}"].font = font()

# Desplegables
for letter, _, _, auto, lst in COLS:
    if lst:
        dv = DataValidation(type="list", formula1="=" + lrange(lst), allow_blank=True,
                            showErrorMessage=True, errorTitle="Elige de la lista",
                            error="Elige una opción de la lista. Para agregar opciones, edítalas en la hoja «Ajustes».")
        po.add_data_validation(dv); dv.add(f"{letter}{F0}:{letter}{F1}")
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True,
                    showErrorMessage=True, errorTitle="Del 1 al 5", error="Pon un número del 1 al 5.")
po.add_data_validation(dv); dv.add(f"V{F0}:V{F1}")
dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="30", allow_blank=True,
                    showErrorMessage=True, errorTitle="Años", error="Pon los años mínimos que pide la oferta (0 a 30).")
po.add_data_validation(dv); dv.add(f"N{F0}:N{F1}")

# Colores por estado
rng = f"A{F0}:X{F1}"
po.conditional_formatting.add(f"E{F0}:E{F1}", FormulaRule(formula=[f"N($Y{F0})>=6"], fill=fill("FFD966"), font=font(bold=True)))
po.conditional_formatting.add(f"E{F0}:E{F1}", FormulaRule(formula=[f"N($Y{F0})>=4"], fill=fill("A9D08E"), font=font(bold=True)))
po.conditional_formatting.add(f"E{F0}:E{F1}", FormulaRule(formula=[f"N($Y{F0})=3"], fill=fill("C6EFCE")))
po.conditional_formatting.add(f"E{F0}:E{F1}", FormulaRule(formula=[f"N($Y{F0})=2"], fill=fill("DDEBF7")))
po.conditional_formatting.add(f"F{F0}:F{F1}", FormulaRule(formula=[f'$F{F0}="Rechazado"'], fill=fill("F8CBAD")))
po.conditional_formatting.add(f"F{F0}:F{F1}", FormulaRule(formula=[f'$F{F0}="Sin respuesta"'], fill=fill("D9D9D9")))
po.conditional_formatting.add(f"F{F0}:F{F1}", FormulaRule(formula=[f'$F{F0}="Oferta aceptada"'], fill=fill("A9D08E"), font=font(bold=True)))
po.conditional_formatting.add(f"H{F0}:H{F1}", FormulaRule(formula=[f'$H{F0}="Haz seguimiento"'], fill=fill("FCE4D6"), font=font(bold=True, color="C65911")))
po.conditional_formatting.add(f"H{F0}:H{F1}", FormulaRule(formula=[f'LEFT($H{F0},7)="Márcala"'], fill=fill("F8CBAD"), font=font(bold=True, color="C00000")))
po.freeze_panes = f"D{F0}"
po.auto_filter.ref = f"A{HR}:AE{F1}"

# ------------------------------------------------------------ Estadísticas
es = wb.create_sheet("Estadísticas", 1)
es.column_dimensions["A"].width = 38
for col, w in zip("BCDEFGH", (14, 13, 13, 13, 13, 22, 9)):
    es.column_dimensions[col].width = w
es["A1"] = "Estadísticas"; es["A1"].font = font(size=16, bold=True, color=NAVY)
es["A2"] = "Todo se calcula solo con lo que pongas en «Postulaciones». Revísala una vez por semana."
es["A2"].font = font(italic=True, color=GRAY)

def section(r, title, sub=None):
    c = es[f"A{r}"]; c.value = title; c.font = font(size=12, bold=True, color=WHITE); c.fill = fill(NAVY)
    for col in "BCDEFG":
        es[f"{col}{r}"].fill = fill(NAVY)
    if sub:
        es[f"A{r+1}"] = sub; es[f"A{r+1}"].font = font(italic=True, color=GRAY)

def hdr(r, labels, start="A"):
    for i, lab in enumerate(labels):
        c = es.cell(r, ord(start) - 64 + i, lab)
        c.font = font(bold=True); c.fill = fill("D9E1F2"); c.border = BORDER
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    es.row_dimensions[r].height = 30

# --- Resumen
section(4, "Resumen")
hdr(5, ["", "Cantidad", "% del total", "Qué significa"])
TOT = "$B$6"
KPI = [
    ("Postulaciones enviadas", f"=COUNTA({R('C')})", None, "Todas las filas con empresa."),
    ("Esta semana (desde el lunes)", f"=COUNTIFS({R('B')},\">=\"&(TODAY()-WEEKDAY(TODAY(),2)+1))",
     f"=IF({P['meta']}=0,\"\",B7/{P['meta']})", "El % es contra tu meta semanal (hoja «Ajustes»)."),
    ("Promedio por semana", f"=IF({TOT}=0,\"\",{TOT}/MAX(1,ROUNDUP((TODAY()-{P['ini']}+1)/7,0)))", None,
     "Desde la fecha en que empezó la búsqueda."),
    ("Me respondieron (aunque sea un «no»)", f"=SUM({R('AB')})", f"=IF({TOT}=0,\"\",B9/{TOT})",
     "Cualquier respuesta de una persona, incluido un rechazo."),
    ("Me llamaron o escribieron", f"=SUM({R('Z')})", f"=IF({TOT}=0,\"\",B10/{TOT})",
     "Llegaron a «3 · Me contactaron» o más. Este es el número que queremos subir."),
    ("Entrevistas", f"=SUM({R('AA')})", f"=IF({TOT}=0,\"\",B11/{TOT})", "Llegaron a «4 · Entrevista» o más."),
    ("Ofertas", f"=COUNTIF({R('Y')},\">=6\")", f"=IF({TOT}=0,\"\",B12/{TOT})", ""),
    ("Días promedio hasta la 1.ª respuesta", f"=IFERROR(AVERAGE({R('AC')}),\"—\")", None,
     "Cuánto tardan en contestar las que sí contestan."),
    ("Para hacer seguimiento hoy", f"=COUNTIF({R('H')},\"Haz seguimiento\")", None,
     "Sin respuesta después de los días de «Ajustes»: escríbeles."),
    ("Para marcar «Sin respuesta»", f"=COUNTIF({R('H')},\"Márcala*\")", None, "Ya pasó demasiado tiempo."),
]
for i, (lab, f, pct, note) in enumerate(KPI):
    r = 6 + i
    es[f"A{r}"] = lab; es[f"A{r}"].font = font(bold=True)
    es[f"B{r}"] = f; es[f"B{r}"].number_format = "0.0" if "Promedio" in lab or "promedio" in lab else "0"
    if pct:
        es[f"C{r}"] = pct; es[f"C{r}"].number_format = "0%"
    es[f"D{r}"] = note; es[f"D{r}"].font = font(italic=True, color=GRAY)
    for col in "ABC":
        es[f"{col}{r}"].border = BORDER
    es[f"B{r}"].alignment = Alignment(horizontal="center"); es[f"C{r}"].alignment = Alignment(horizontal="center")
es["B10"].font = font(bold=True, size=12, color="375623"); es["C10"].font = font(bold=True, size=12, color="375623")

# --- Embudo
EMB = 26
section(EMB, "Embudo: hasta dónde llegan tus postulaciones")
hdr(EMB + 1, ["Etapa", "Llegaron", "% del total", "% de la etapa anterior"])
for k in range(6):
    r = EMB + 2 + k
    es[f"A{r}"] = f"=Ajustes!$G${LH+1+k}"
    es[f"B{r}"] = f"=COUNTIF({R('Y')},\">={k+1}\")"
    es[f"C{r}"] = f"=IF({TOT}=0,\"\",B{r}/{TOT})"; es[f"C{r}"].number_format = "0%"
    if k > 0:
        es[f"D{r}"] = f"=IF(B{r-1}=0,\"\",B{r}/B{r-1})"; es[f"D{r}"].number_format = "0%"
    for col in "ABCD":
        es[f"{col}{r}"].border = BORDER
    for col in "BCD":
        es[f"{col}{r}"].alignment = Alignment(horizontal="center")
ch = BarChart(); ch.type = "bar"; ch.style = 10
ch.title = "Embudo"; ch.y_axis.title = None; ch.x_axis.title = None
ch.add_data(Reference(es, min_col=2, min_row=EMB + 1, max_row=EMB + 7), titles_from_data=True)
ch.set_categories(Reference(es, min_col=1, min_row=EMB + 2, max_row=EMB + 7))
ch.x_axis.scaling.orientation = "maxMin"
ch.legend = None; ch.height = 8; ch.width = 14
ch.roundedCorners = False; ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False
ch.y_axis.majorGridlines = None
es.add_chart(ch, "J17")

# --- Por semana
WK0, NW = 37, 16
section(WK0 - 2, "Por semana", "Semanas desde que empezó la búsqueda (lunes a domingo).")
hdr(WK0, ["Semana (lunes)", "Postulaciones", "Meta", "% de la meta", "Me llamaron", "Entrevistas"])
for k in range(NW):
    r = WK0 + 1 + k
    es[f"A{r}"] = (f"={P['ini']}-WEEKDAY({P['ini']},2)+1" if k == 0 else f"=A{r-1}+7")
    es[f"A{r}"].number_format = "dd/mm/yyyy"; es[f"A{r}"].alignment = Alignment(horizontal="left")
    crit = f"{R('B')},\">=\"&A{r},{R('B')},\"<\"&(A{r}+7)"
    es[f"B{r}"] = f"=COUNTIFS({crit})"
    es[f"C{r}"] = f"={P['meta']}"
    es[f"D{r}"] = f"=IF(OR(A{r}>TODAY(),C{r}=0),\"\",B{r}/C{r})"; es[f"D{r}"].number_format = "0%"
    es[f"E{r}"] = f"=SUMIFS({R('Z')},{crit})"
    es[f"F{r}"] = f"=SUMIFS({R('AA')},{crit})"
    for col in "ABCDEF":
        es[f"{col}{r}"].border = BORDER
    for col in "BCDEF":
        es[f"{col}{r}"].alignment = Alignment(horizontal="center")
WKN = WK0 + NW
es.conditional_formatting.add(f"D{WK0+1}:D{WKN}", FormulaRule(formula=[f'AND(D{WK0+1}<>"",D{WK0+1}>=1)'], fill=fill("C6EFCE")))
es.conditional_formatting.add(f"D{WK0+1}:D{WKN}", FormulaRule(formula=[f'AND(D{WK0+1}<>"",D{WK0+1}<0.5)'], fill=fill("F8CBAD")))
bar = BarChart(); bar.type = "col"; bar.style = 10; bar.title = "Postulaciones por semana vs. meta"
bar.add_data(Reference(es, min_col=2, min_row=WK0, max_row=WKN), titles_from_data=True)
bar.add_data(Reference(es, min_col=5, min_row=WK0, max_row=WKN), titles_from_data=True)
cats = Reference(es, min_col=1, min_row=WK0 + 1, max_row=WKN)
bar.set_categories(cats)
line = LineChart()
line.add_data(Reference(es, min_col=3, min_row=WK0, max_row=WKN), titles_from_data=True)
line.set_categories(cats)
line.series[0].graphicalProperties.line.solidFill = "C65911"
line.series[0].graphicalProperties.line.width = 28575
line.series[0].smooth = False
bar.x_axis.number_format = "dd/mm"
bar += line
bar.height = 8; bar.width = 18
bar.roundedCorners = False; bar.title.overlay = False
bar.legend.position = "b"; bar.legend.overlay = False
bar.x_axis.delete = False; bar.y_axis.delete = False
es.add_chart(bar, f"J{WK0-2}")

# --- Comparaciones
MIN_TXT = P["min"]
blocks = []
def breakdown(r0, title, sub, labels, crit_col=None, custom=None):
    """labels: lista de fórmulas/valores para la columna A. custom: lista de criterios COUNTIFS por fila."""
    section(r0, title, sub)
    hdr(r0 + 2, ["Grupo", "Postulaciones", "Me respondieron", "Me llamaron", "% que me llamó",
                 "Entrevistas", "¿Ya se puede confiar?", "aux"])
    es[f"H{r0+2}"].font = font(size=8, color=GRAY)
    first = r0 + 3
    for k, lab in enumerate(labels):
        r = first + k
        es[f"A{r}"] = lab
        crit = custom[k] if custom else f"{R(crit_col)},$A{r}"
        guard = f"$A{r}=\"\""
        es[f"B{r}"] = f"=IF({guard},\"\",COUNTIFS({crit}))"
        es[f"C{r}"] = f"=IF({guard},\"\",SUMIFS({R('AB')},{crit}))"
        es[f"D{r}"] = f"=IF({guard},\"\",SUMIFS({R('Z')},{crit}))"
        es[f"E{r}"] = f"=IF(OR({guard},N(B{r})=0),\"\",D{r}/B{r})"; es[f"E{r}"].number_format = "0%"
        es[f"F{r}"] = f"=IF({guard},\"\",SUMIFS({R('AA')},{crit}))"
        es[f"G{r}"] = (f"=IF(OR({guard},N(B{r})=0),\"\",IF(B{r}>={MIN_TXT},\"Sí\","
                       f"\"Aún no (\"&B{r}&\" de \"&{MIN_TXT}&\")\"))")
        es[f"H{r}"] = f"=IF(OR({guard},N(B{r})=0),\"\",IF(B{r}>={MIN_TXT},E{r},-1))"
        es[f"H{r}"].font = font(size=8, color="A6A6A6"); es[f"H{r}"].number_format = "0%"
        for col in "ABCDEFG":
            es[f"{col}{r}"].border = BORDER
        for col in "BCDEFG":
            es[f"{col}{r}"].alignment = Alignment(horizontal="center")
    last = first + len(labels) - 1
    es.conditional_formatting.add(f"E{first}:E{last}",
                                  DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="63BE7B"))
    blocks.append((title, first, last))
    return last + 2

def list_labels(col):
    n = LISTS[col][2]
    return [f"=IF(Ajustes!${col}${LH+1+k}=\"\",\"\",Ajustes!${col}${LH+1+k})" for k in range(n)]

r = WKN + 3
CMP0 = r
section(r, "¿Qué hace que te llamen más?",
        "Cada tabla compara el % que te llamó según una sola cosa. Fíjate solo en los grupos con «Sí» en la última columna.")
r += 3
specs = [
    ("Por portal", "¿Dónde te llaman más?", list_labels("A"), "I"),
    ("Por versión del CV", "Prueba un CV nuevo y compara.", list_labels("F"), "Q"),
    ("¿Mandé mensaje o carta personalizada?", None, list_labels("I"), "R"),
    ("¿Contacté a alguien de la empresa?", "Reclutador o alguien del equipo, por LinkedIn o correo.", list_labels("I"), "S"),
    ("¿Postulé en las primeras 48 horas?", "Las ofertas nuevas tienen menos candidatos.", list_labels("I"), "T"),
    ("Por nivel que piden", None, list_labels("D"), "M"),
    ("Por inglés que piden", None, list_labels("E"), "O"),
    ("Por modalidad", None, list_labels("B"), "J"),
    ("Por stack principal", None, list_labels("C"), "L"),
    ("Por encaje (1–5)", "Tu nota de qué tanto encajas con la oferta.", [1, 2, 3, 4, 5], "V"),
]
INS = {}
for title, sub, labels, col in specs:
    first = r + 3
    r = breakdown(r, title, sub, labels, crit_col=col)
    INS[title] = (first, first + len(labels) - 1)
# Años que piden: criterios numéricos
yl = ["0–1 años", "2 años", "3 o más años", "No lo dice"]
N_ = R("N")
ycrit = [f"{N_},\">=0\",{N_},\"<=1\"", f"{N_},\">1\",{N_},\"<3\"", f"{N_},\">=3\"", f"{R('C')},\"<>\",{N_},\"\""]
first = r + 3
r = breakdown(r, "Por años de experiencia que piden", None, yl, custom=ycrit)
INS["Por años de experiencia que piden"] = (first, first + 3)

# --- Lo que dicen tus datos (debajo del resumen)
section(17, "Lo que dicen tus datos")
es["A17"].fill = fill("375623")
for col in "BCDEFG":
    es[f"{col}17"].fill = fill("375623")
ins_rows = [
    ("Mejor portal", "Por portal"),
    ("Mejor versión del CV", "Por versión del CV"),
    ("Mensaje personalizado", "¿Mandé mensaje o carta personalizada?"),
    ("Contactar a alguien", "¿Contacté a alguien de la empresa?"),
    ("Postular rápido", "¿Postulé en las primeras 48 horas?"),
    ("Nivel que más te llama", "Por nivel que piden"),
    ("Años que más te llaman", "Por años de experiencia que piden"),
]
for i, (lab, key) in enumerate(ins_rows):
    rr = 18 + i
    a, b = INS[key]
    A_, H_ = f"$A${a}:$A${b}", f"$H${a}:$H${b}"
    es[f"A{rr}"] = lab; es[f"A{rr}"].font = font(bold=True); es[f"A{rr}"].border = BORDER
    es[f"B{rr}"] = (f"=IF(COUNT({H_})=0,\"Todavía sin datos\",IF(MAX({H_})<0,\"Faltan datos: necesitas \"&{MIN_TXT}&\" postulaciones por grupo para comparar\","
                    f"IF(MAX({H_})=0,\"Ningún grupo con datos suficientes te ha llamado todavía\",INDEX({A_},MATCH(MAX({H_}),{H_},0))&\" — te llama el \"&TEXT(MAX({H_}),\"0%\"))))")
    es[f"B{rr}"].font = font(color="375623", bold=True)
es.freeze_panes = "A4"

# ------------------------------------------------------------ Plan de mejora
pl = wb.create_sheet("Plan de mejora", 2)
pl["A1"] = "Plan para que te llamen más"; pl["A1"].font = font(size=16, bold=True, color=NAVY)
pl["A2"] = ("Regla: cambia UNA cosa a la vez y no saques conclusiones con menos de 5 postulaciones por grupo "
            "(mejor 10). Las tablas de «Estadísticas» te dicen si funcionó.")
pl["A2"].font = font(italic=True, color=GRAY)
heads = ["N.º", "Qué probar", "Por qué", "Dónde se mide", "Estado"]
for i, h in enumerate(heads):
    c = pl.cell(4, i + 1, h); c.font = font(bold=True, color=WHITE); c.fill = fill(NAVY); c.border = BORDER
    c.alignment = Alignment(wrap_text=True, vertical="center")
plan = [
    ("CV corto de 1 o 2 páginas, sin anexos, hecho para cada tipo de puesto (.NET, React, Full Stack).",
     "Quien filtra mira el CV unos segundos: lo más fuerte tiene que verse arriba en la primera página.",
     "Tabla «Por versión del CV» (columna «Versión del CV»)."),
    ("Postular en las primeras 48 horas de publicada la oferta.",
     "Las ofertas viejas ya tienen cientos de candidatos. LinkedIn marca las nuevas con «Adelántate a solicitar».",
     "Tabla «¿Postulé en las primeras 48 horas?»."),
    ("Después de postular, escribir un mensaje corto al reclutador o a alguien del equipo por LinkedIn.",
     "Un mensaje de una persona hace que tu CV salga del montón.",
     "Tabla «¿Contacté a alguien de la empresa?»."),
    ("Agregar unas líneas personalizadas cuando el formulario lo permita (por qué esa empresa, qué hiciste parecido).",
     "Muestra interés real y que leíste la oferta.",
     "Tabla «¿Mandé mensaje o carta personalizada?»."),
    ("Darle prioridad a las ofertas con encaje 4 o 5: junior, 0–2 años, tu stack, inglés hasta B1.",
     "En las que piden 3+ años o inglés avanzado casi nunca pasas el primer filtro.",
     "Tablas «Por encaje», «Por nivel», «Por años» y «Por inglés»."),
    ("Mantener la meta semanal (10 por semana).",
     "Con pocas postulaciones no hay llamadas ni datos para comparar.",
     "Sección «Por semana»."),
    ("Mejorar el perfil de LinkedIn (titular con .NET + React, «Open to work» solo para reclutadores, proyectos reales).",
     "Así son los reclutadores los que te escriben.",
     "Portal «Reclutador me escribió» en la tabla «Por portal»."),
]
# Si el Excel ya tiene su propio plan (con estrategias agregadas después), ese manda
if STATE and STATE.get("plan_rows"):
    plan = [(p["que"], p["por_que"] or "", p["donde"] or "") for p in STATE["plan_rows"]]
for i, (what, why, where) in enumerate(plan):
    r = 5 + i
    if STATE and STATE.get("plan_rows"):
        est = STATE["plan_rows"][i]["estado"] or "Por probar"
    else:
        est = STATE["plan"][i] if STATE and i < len(STATE["plan"]) and STATE["plan"][i] else "Por probar"
    vals = [i + 1, what, why, where, est]
    for j, v in enumerate(vals):
        c = pl.cell(r, j + 1, v); c.border = BORDER
        c.alignment = Alignment(wrap_text=True, vertical="top")
    pl.cell(r, 5).fill = fill(YELLOW)
dv = DataValidation(type="list", formula1='"Por probar,Probando,Funciona,No funciona"', allow_blank=True)
pl.add_data_validation(dv); dv.add("E5:E20")
for col, w in zip("ABCDE", (5, 48, 52, 34, 14)):
    pl.column_dimensions[col].width = w

# ------------------------------------------------------------ Cómo usar
cu = wb.create_sheet("Cómo usar", 0)
cu.column_dimensions["A"].width = 4; cu.column_dimensions["B"].width = 110
cu["B1"] = "Cómo usar este Excel"; cu["B1"].font = font(size=16, bold=True, color=NAVY)
steps = [
    "1. Cada vez que te postules, llena una fila nueva en «Postulaciones». Llenas las columnas de encabezado AZUL; las de encabezado GRIS se calculan solas.",
    "2. Cuando pase algo (te ven el CV, te llaman, te rechazan), actualiza «Etapa máxima alcanzada», «Resultado» y «Fecha de la 1.ª respuesta». "
    "La etapa es la más alta a la que llegaste: si te entrevistaron y después te rechazaron, deja «4 · Entrevista» y pon «Rechazado».",
    "3. La columna «Alerta» te dice cuándo hacer seguimiento (7 días sin respuesta) y cuándo darla por perdida (21 días). Puedes cambiar esos días en «Ajustes».",
    "4. Una vez por semana mira «Estadísticas»: el resumen, el embudo, tu meta semanal y qué te trae más llamadas (portal, versión del CV, mensaje, etc.).",
    "5. En «Plan de mejora» están las pruebas para que te llamen más. Cambia una cosa a la vez y deja que los números digan si funcionó.",
    "6. Los desplegables salen de «Ajustes»: ahí puedes agregar portales, stacks o versiones nuevas del CV en las celdas amarillas vacías.",
]
for i, s in enumerate(steps):
    c = cu[f"B{3+i}"]; c.value = s; c.alignment = Alignment(wrap_text=True, vertical="top")
    cu.row_dimensions[3 + i].height = 44 if len(s) > 200 else 30
cu["B10"] = "Leyenda"; cu["B10"].font = font(bold=True, size=12)
leg = [("Encabezado azul: lo llenas tú.", NAVY, WHITE), ("Encabezado gris: automático, no lo toques.", GRAY, WHITE),
       ("Celda amarilla: un ajuste que puedes cambiar.", YELLOW, "000000")]
for i, (t, bg, fg) in enumerate(leg):
    c = cu[f"B{11+i}"]; c.value = t; c.fill = fill(bg); c.font = font(color=fg, bold=True)
cu["B15"] = ("Las filas que llenó Claude traen un «Encaje» estimado: corrígelo si piensas distinto. "
             "Claude revisa los estados cada día y marca «Sin respuesta» las que pasan de los días de «Ajustes».")
cu["B15"].alignment = Alignment(wrap_text=True); cu.row_dimensions[15].height = 30
cu["B15"].font = font(italic=True)

# Arial en todas las celdas (también las vacías donde vas a escribir)
from copy import copy
for ws in wb.worksheets:
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for c in row:
            if c.font is None or c.font.name != "Arial":
                f = copy(c.font); f.name = "Arial"
                if not f.size or f.size == 11:
                    f.size = 10
                c.font = f

wb.active = 0
# Que Excel, LibreOffice o Google Sheets recalculen todo al abrirlo (por si no se pudo recalcular antes)
from openpyxl.workbook.properties import CalcProperties
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb.save(OUT)
print("ok", OUT)
