"""Actualiza Seguimiento-postulaciones.xlsx sin perder las gráficas.

openpyxl borra las gráficas si abre y guarda un Excel, así que este script:
  1. lee los datos que ya tiene el Excel (filas, ajustes, listas y plan),
  2. les aplica los cambios de un JSON,
  3. vuelve a generar el libro completo con generar.py,
  4. lo recalcula con LibreOffice o, en una Mac sin LibreOffice, con Microsoft Excel.
     Si no hay ninguno de los dos, no lo recalcula: el libro se recalcula solo al abrirlo.
  5. reemplaza el original y guarda un respaldo en la carpeta «respaldos», junto al Excel.

Uso:  python -I actualizar.py <ruta.xlsx> [cambios.json]
Sin cambios.json solo muestra el estado actual.

cambios.json:
{
  "add":    [{"B": "AAAA-MM-DD", "C": "Empresa", "D": "Puesto", ...}],          # se salta si ya existe C+D
  "update": [{"match": {"C": "Empresa"}, "set": {"E": "2 · CV visto", "G": "AAAA-MM-DD"}, "nota": "texto"}],
  "lists":  {"F": ["v1 – español", "v2 – inglés corto"]},                  # reemplaza la lista
  "plan":   {"1": "Probando"},                                               # estado de la estrategia N
  "plan_add": [{"que": "Qué probar", "por_que": "Por qué", "donde": "Dónde se mide"}],  # estrategia nueva (máx. 16)
  "sin_respuesta": true    # marca «Sin respuesta» las que pasan de los días de Ajustes!B6 sin respuesta
}
"""
import sys, os, json, shutil, subprocess, warnings, datetime as dt
warnings.filterwarnings("ignore", module="openpyxl")
sys.stdout.reconfigure(encoding="utf-8")
from openpyxl import load_workbook

AQUI = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.abspath(sys.argv[1])
CAMBIOS = json.load(open(sys.argv[2], encoding="utf-8")) if len(sys.argv) > 2 else None
INPUT = ["B", "C", "D", "E", "F", "G", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X"]
LISTCOLS = {"A": 12, "B": 3, "C": 8, "D": 5, "E": 5, "F": 6, "G": 6, "H": 6, "I": 2}
LH = 11
HOY = dt.date.today()


def norm(v):
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    return v


def fecha(v):
    return dt.date.fromisoformat(v) if isinstance(v, str) and len(v) == 10 and v[4] == "-" else None


wb = load_workbook(XLSX)
po, aj, pl = wb["Postulaciones"], wb["Ajustes"], wb["Plan de mejora"]
state = {
    "params": [norm(aj[f"B{r}"].value) for r in range(4, 9)],
    "lists": {c: [aj[f"{c}{LH + 1 + k}"].value for k in range(n)] for c, n in LISTCOLS.items()},
    "rows": [],
    "plan": [pl[f"E{r}"].value for r in range(5, 12)],
    "plan_rows": [{"que": pl[f"B{r}"].value, "por_que": pl[f"C{r}"].value, "donde": pl[f"D{r}"].value, "estado": pl[f"E{r}"].value}
                  for r in range(5, 21) if pl[f"B{r}"].value],
}
for r in range(5, 505):
    if po[f"C{r}"].value in (None, ""):
        continue
    state["rows"].append({c: norm(po[f"{c}{r}"].value) for c in INPUT})

hechos = []
if CAMBIOS:
    for c, vals in CAMBIOS.get("lists", {}).items():
        state["lists"][c] = vals + [None] * (LISTCOLS[c] - len(vals))
        hechos.append(f"Lista {c} → {', '.join(vals)}")
    for a in CAMBIOS.get("plan_add", []):
        if any((p["que"] or "").lower() == a["que"].lower() for p in state["plan_rows"]):
            hechos.append(f"Ya estaba en el plan: {a['que'][:60]}")
        elif len(state["plan_rows"]) >= 16:
            hechos.append(f"!! el plan ya tiene 16 estrategias, no se agregó: {a['que'][:60]}")
        else:
            state["plan_rows"].append({"que": a["que"], "por_que": a.get("por_que", ""), "donde": a.get("donde", ""), "estado": a.get("estado", "Por probar")})
            hechos.append(f"Plan de mejora #{len(state['plan_rows'])} nueva: {a['que'][:60]}")
    for n, est in CAMBIOS.get("plan", {}).items():
        if not 1 <= int(n) <= len(state["plan_rows"]):
            hechos.append(f"!! plan #{n}: no existe, no se cambió nada")
            continue
        state["plan_rows"][int(n) - 1]["estado"] = est
        if int(n) <= len(state["plan"]):
            state["plan"][int(n) - 1] = est
        hechos.append(f"Plan de mejora #{n} → {est}")
    for u in CAMBIOS.get("update", []):
        hits = [row for row in state["rows"] if all(str(row.get(k) or "").lower() == str(v).lower() for k, v in u["match"].items())]
        if len(hits) != 1:
            hechos.append(f"!! update {u['match']}: {len(hits)} filas coinciden, no se cambió nada")
            continue
        row = hits[0]
        row.update(u.get("set", {}))
        if u.get("nota"):
            row["X"] = ((row.get("X") or "") + " " + u["nota"]).strip()
        hechos.append(f"Actualizada: {row['C']} — {u.get('set', {})}")
    for a in CAMBIOS.get("add", []):
        if any((row["C"] or "").lower() == a["C"].lower() and (row["D"] or "").lower() == a["D"].lower() for row in state["rows"]):
            hechos.append(f"Ya estaba: {a['C']} — {a['D']}")
            continue
        state["rows"].append({c: a.get(c) for c in INPUT})
        hechos.append(f"Agregada: {a['C']} — {a['D']}")
    if CAMBIOS.get("sin_respuesta"):
        dias = int(state["params"][2] or 21)
        for row in state["rows"]:
            f = fecha(row["B"])
            etapa = int(str(row["E"] or "1")[0]) if str(row["E"] or "1")[0].isdigit() else 1
            if f and (row["F"] in (None, "", "En proceso")) and not row["G"] and etapa < 3 and (HOY - f).days >= dias:
                row["F"] = "Sin respuesta"
                row["X"] = ((row.get("X") or "") + f" Marcada «Sin respuesta» el {HOY:%d-%m-%Y} ({(HOY - f).days} días).").strip()
                hechos.append(f"Sin respuesta: {row['C']} ({(HOY - f).days} días)")

# Resumen
print(f"{len(state['rows'])} postulaciones")
for row in state["rows"]:
    f = fecha(row["B"])
    d = (HOY - f).days if f else "?"
    print(f"  {row['B']}  {row['C'][:28]:28}  {row['E'] or '':18} {row['F'] or '':14} {d} días  CV: {row['Q'] or ''}")
print("Plan de mejora:", " · ".join(f"#{i} {p['estado'] or 'Por probar'}" for i, p in enumerate(state["plan_rows"], 1)))
for h in hechos:
    print("·", h)
if not CAMBIOS:
    sys.exit(0)

# Regenerar, recalcular y reemplazar
tmpdir = os.path.join(AQUI, "tmp"); os.makedirs(tmpdir, exist_ok=True)
sj = os.path.join(tmpdir, "estado.json"); json.dump(state, open(sj, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
nuevo = os.path.join(tmpdir, "nuevo.xlsx")
subprocess.run([sys.executable, "-I", os.path.join(AQUI, "generar.py"), nuevo, sj], check=True)
env = dict(os.environ)
# Dónde está soffice: SOFFICE_DIR manda; si no, la ruta de LibreOffice según el sistema
lo_dirs = [os.environ.get("SOFFICE_DIR", ""),
           "/Applications/LibreOffice.app/Contents/MacOS",      # Mac
           r"C:\Program Files\LibreOffice\program",          # Windows
           os.path.expanduser("~/.local/libreoffice/program")]
env["PATH"] = os.pathsep.join(d for d in lo_dirs if d and os.path.isdir(d)) + os.pathsep + env["PATH"]
env.pop("PYTHONPATH", None)

EXCEL_MAC = "/Applications/Microsoft Excel.app"


def osascript(script):
    r = subprocess.run(["osascript", "-"], input=script, capture_output=True, text=True, encoding="utf-8")
    return r.returncode, r.stdout.strip(), r.stderr.strip()


def recalc_con_excel(ruta):
    """Mac sin LibreOffice: Excel abre el libro, lo recalcula y lo guarda (conserva gráficas y desplegables)."""
    code, _, err = osascript(f'''with timeout of 150 seconds
tell application "Microsoft Excel"
  open (POSIX file "{ruta}")
  delay 2
  set wb to active workbook
  calculate full
  save wb
  close wb saving no
end tell
end timeout''')
    if code != 0:
        return None, err
    # Contar fórmulas y errores: solo se lee, nunca se guarda con openpyxl
    con_formulas, con_valores = load_workbook(ruta), load_workbook(ruta, data_only=True)
    total = errores = 0
    for ws in con_formulas.worksheets:
        for fila in ws.iter_rows():
            for c in fila:
                if isinstance(c.value, str) and c.value.startswith("="):
                    total += 1
                    v = con_valores[ws.title][c.coordinate].value
                    errores += isinstance(v, str) and v.startswith("#")
    return {"status": "success" if not errores else "errors_found",
            "total_formulas": total, "total_errors": errores}, ""


if sys.platform == "darwin" and not shutil.which("soffice", path=env["PATH"]) and os.path.isdir(EXCEL_MAC):
    # En la Mac no hay bloqueo de archivos: si Excel tiene abierto el original, no se toca
    _, abiertos, _ = osascript('if application "Microsoft Excel" is running then\n'
                               'tell application "Microsoft Excel" to set n to name of every workbook\n'
                               'set AppleScript\'s text item delimiters to linefeed\nreturn n as text\nend if')
    if os.path.basename(XLSX) in abiertos.splitlines():
        sys.exit("No se reemplazó: el Excel está abierto en Microsoft Excel. Ciérralo y vuelve a correr el script.")
    res, err = recalc_con_excel(nuevo)
    if res is None:
        sys.exit("No se reemplazó el Excel: el recálculo con Microsoft Excel falló.\n" + err)
elif not shutil.which("soffice", path=env["PATH"]):
    print("recalc: no hay LibreOffice ni Microsoft Excel (Mac); el libro se recalcula solo al abrirlo")
    res = {"status": "success", "total_formulas": "?", "total_errors": "?"}
else:
    out = subprocess.run([sys.executable, os.path.join(AQUI, "recalc", "recalc.py"), nuevo, "150"],
                         env=env, capture_output=True, text=True, encoding="utf-8")
    try:
        res = json.loads(out.stdout[out.stdout.find("{"):])
    except ValueError:
        sys.exit("No se reemplazó el Excel: el recálculo falló.\n" + out.stdout + out.stderr)
print("recalc:", res.get("status"), res.get("total_formulas"), "fórmulas,", res.get("total_errors"), "errores")
if res.get("status") != "success":
    sys.exit("No se reemplazó el Excel: el recálculo falló.")
try:
    open(XLSX, "r+b").close()
except PermissionError:
    sys.exit("No se reemplazó: el Excel está abierto. El nuevo quedó en " + nuevo)
resp = os.path.join(os.path.dirname(XLSX), "respaldos"); os.makedirs(resp, exist_ok=True)
shutil.copy2(XLSX, os.path.join(resp, f"Seguimiento-{dt.datetime.now():%Y%m%d-%H%M%S}.xlsx"))
shutil.copy2(nuevo, XLSX)
print("ok:", XLSX)
