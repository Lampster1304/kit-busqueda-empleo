"""Resumen de la búsqueda para decidir estrategias. Solo LEE el Excel; nunca lo guarda.

Uso:  python -I analizar.py ../Seguimiento-postulaciones.xlsx

Usa las mismas reglas que las fórmulas del Excel:
- «Me llamaron» = etapa 3 o más.
- «Respondieron» = tiene fecha de 1.ª respuesta, o etapa 3 o más, o rechazo u oferta.
- Un grupo con menos postulaciones que Ajustes!B7 no alcanza para sacar conclusiones.
"""
import sys, warnings, datetime as dt
from collections import defaultdict
warnings.filterwarnings("ignore", module="openpyxl")
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
HOY = dt.date.today()
wb = load_workbook(sys.argv[1], read_only=True)
aj, pl = wb["Ajustes"], wb["Plan de mejora"]
META, SEG, PERD, MINIMO = (int(aj[f"B{r}"].value or d) for r, d in ((4, 10), (5, 7), (6, 21), (7, 5)))


def fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    try:
        return dt.date.fromisoformat(str(v)[:10])
    except ValueError:
        return None


filas = []
for r in wb["Postulaciones"].iter_rows(min_row=5, max_row=504, min_col=2, max_col=24, values_only=True):
    B, C, D, E, F, G, _, I, J, K, L, M, N, O, P, Q, R, S, T, U, V, W, X = r
    if not C:
        continue
    etapa = int(str(E)[0]) if E and str(E)[0].isdigit() else 1
    filas.append({"fecha": fecha(B), "empresa": C, "puesto": D, "etapa": etapa, "resultado": F or "En proceso",
                  "respuesta": fecha(G), "portal": I, "modalidad": J, "stack": L, "nivel": M, "ingles": O, "cv": Q,
                  "personalizado": R, "contacto": S, "rapido": T, "encaje": V,
                  "llamaron": etapa >= 3, "entrevista": etapa >= 4,
                  "respondieron": bool(G) or etapa >= 3 or F in ("Rechazado", "Oferta aceptada", "Oferta rechazada")})

n = len(filas)
if not n:
    sys.exit("Todavía no hay postulaciones en el Excel.")
pct = lambda a, b: f"{a / b:.0%}" if b else "—"
print(f"{n} postulaciones desde {min(f['fecha'] for f in filas):%d-%m} · respondieron {sum(f['respondieron'] for f in filas)} ({pct(sum(f['respondieron'] for f in filas), n)})"
      f" · me llamaron {sum(f['llamaron'] for f in filas)} · entrevistas {sum(f['entrevista'] for f in filas)}"
      f" · rechazos {sum(f['resultado'] == 'Rechazado' for f in filas)} · sin respuesta {sum(f['resultado'] == 'Sin respuesta' for f in filas)}")

# Por semana contra la meta
sem = defaultdict(int)
for f in filas:
    sem[f["fecha"] - dt.timedelta(days=f["fecha"].weekday())] += 1
lunes = HOY - dt.timedelta(days=HOY.weekday())
print(f"\nPor semana (meta {META}):", " · ".join(f"{k:%d-%m}: {v}" for k, v in sorted(sem.items())),
      f"\nEsta semana van {sem.get(lunes, 0)} de {META}; faltan {max(0, META - sem.get(lunes, 0))}.")

# Qué funciona: % de «me llamaron» y de «respondieron» por grupo
print(f"\nPor grupo (n = postulaciones; «pocos» = menos de {MINIMO}, todavía no sirve para concluir):")
for etiqueta, campo in (("Portal", "portal"), ("Versión del CV", "cv"), ("Stack", "stack"), ("Nivel que piden", "nivel"),
                        ("Inglés que piden", "ingles"), ("Encaje", "encaje"), ("Mensaje personalizado", "personalizado"),
                        ("Contacté a alguien", "contacto"), ("Postulé en 48 h", "rapido")):
    g = defaultdict(list)
    for f in filas:
        g[f[campo] if f[campo] not in (None, "") else "(vacío)"].append(f)
    partes = []
    for k, fs in sorted(g.items(), key=lambda x: -len(x[1])):
        partes.append(f"{k}: n={len(fs)}, llamaron {pct(sum(x['llamaron'] for x in fs), len(fs))}, respondieron {pct(sum(x['respondieron'] for x in fs), len(fs))}"
                      + (" (pocos)" if len(fs) < MINIMO else ""))
    print(f"- {etiqueta}: " + " | ".join(partes))

# Seguimiento
print(f"\nSeguimiento ({SEG}–{PERD - 1} días sin respuesta, sin descartar):")
for f in filas:
    d = (HOY - f["fecha"]).days
    if f["resultado"] == "En proceso" and not f["respondieron"] and SEG <= d < PERD:
        print(f"  {f['empresa']} — {f['puesto'][:50]} · {d} días · contacté a alguien: {f['contacto'] or 'No'}")
print(f"Ya respondieron y siguen en proceso: " + (", ".join(sorted({f['empresa'] for f in filas if f['respondieron'] and f['resultado'] == 'En proceso'})) or "ninguna"))

# Plan de mejora
print("\nPlan de mejora:")
for r in range(5, 21):
    que, est = pl[f"B{r}"].value, pl[f"E{r}"].value
    if que:
        print(f"  #{r - 4} [{est or 'Por probar'}] {que[:110]}")
