"""Busca ofertas nuevas en todas las fuentes de una vez y deja solo las que valen la pena revisar.

Uso:  python -I busqueda/buscar.py [--dias 2] [--guardar]

- Baja LinkedIn (API pública sin sesión), Get on Board, Computrabajo (del país que pongas), Remotive y Jobicy
  a herramientas/tmp/busqueda/AAAA-MM-DD/ (esa carpeta no se sube a git).
- Qué buscar (palabras, países, filtros) sale de busqueda.json.
- Quita lo que ya está en datos/vistas.json y lo que no encaja por el título
  (senior, otro stack, ventas…) o por el lugar (Get on Board: ni remoto ni en tu país).
- Imprime las candidatas y las guarda en candidatas.json, en esa misma carpeta.
- Con --guardar agrega a vistas.json TODO lo que se bajó hoy, para no repasarlo mañana.
  Úsalo cuando ya revisaste la lista.
"""
import sys, os, re, json, time, html, glob, argparse, warnings, datetime as dt, urllib.request, urllib.parse
warnings.filterwarnings("ignore", module="openpyxl")

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(AQUI)
VISTAS = os.path.join(RAIZ, "datos", "vistas.json")
EXCEL = os.path.join(RAIZ, "datos", "Seguimiento-postulaciones.xlsx")
UA = ["Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36",
      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0 Safari/537.36"]

# Qué buscar sale de busqueda.json, en la raíz del kit (instalar.sh lo crea desde busqueda.ejemplo.json)
_cfg_path = next((p for p in (os.path.join(RAIZ, "busqueda.json"), os.path.join(RAIZ, "busqueda.ejemplo.json")) if os.path.exists(p)), None)
CFG = json.load(open(_cfg_path, encoding="utf-8")) if _cfg_path else {}
LI = CFG.get("linkedin", {})
LI_KW = LI.get("palabras", ["Developer"])
LI_LOC = [(l["lugar"], l.get("solo_remoto", False)) for l in LI.get("lugares", [{"lugar": "Latin America", "solo_remoto": True}])]
LI_NIVELES = LI.get("niveles", "1,2")  # 1 = prácticas, 2 = junior, 3 = asociado, 4 = semi senior
GOB_Q = CFG.get("getonboard", {}).get("palabras", [])
CT = CFG.get("computrabajo", {})
CT_DOM, CT_PAGES = CT.get("dominio", ""), CT.get("paginas", [])
MI_PAIS = re.compile(CFG.get("pais", "Dominican|República Dominicana"), re.I)
USAR_REMOTIVE, USAR_JOBICY = CFG.get("remotive", True), CFG.get("jobicy", True)

# Títulos que no te sirven (senior, otro stack, ventas…). Se edita en busqueda.json → "excluir_titulo".
MALO = re.compile(CFG.get("excluir_titulo", r"senior|\bsr\.?\b|\blead\b|principal|staff|manager|gerente|architect|director|sales|ventas|soporte|support"), re.I)
TECH = re.compile(CFG.get("titulo_debe_tener", r"desarroll|programad|developer|software|full ?stack|front ?end|back ?end|engineer|web"), re.I)
JUNIOR = re.compile(r"junior|\bjr\b|entry|trainee|intern|pasant|graduate|associate", re.I)


def get(url, dest, intentos=3):
    """Baja una URL a un archivo. LinkedIn a veces responde vacío (24633 bytes): se reintenta con otro navegador."""
    for i in range(intentos):
        if i:
            time.sleep(4 * i)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA[i % len(UA)], "Accept-Language": "es-ES,es;q=0.9,en;q=0.8"})
            data = urllib.request.urlopen(req, timeout=30).read()
        except Exception as e:
            data = b""
            err = e
        if data and len(data) != 24633:
            open(dest, "wb").write(data)
            return True
        time.sleep(2)
    print(f"  ! no se pudo bajar {url[:90]} ({len(data)} bytes)", file=sys.stderr)
    return False


def limpio(s):
    return html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", s or ""))).strip()


def bajar(carpeta, dias):
    os.makedirs(carpeta, exist_ok=True)
    n = 0
    for kw in LI_KW:
        for loc, remoto in LI_LOC:
            n += 1
            q = {"keywords": kw, "location": loc, "f_TPR": f"r{dias * 86400}", "f_E": LI_NIVELES, "start": 0}
            if remoto:
                q["f_WT"] = 2
            get("https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search?" + urllib.parse.urlencode(q),
                os.path.join(carpeta, f"li_{n}.html"))
            time.sleep(0.7)
    for q in GOB_Q:
        get(f"https://www.getonbrd.com/api/v0/search/jobs?query={urllib.parse.quote(q)}&per_page=100",
            os.path.join(carpeta, f"gob_{re.sub(r'[^a-z]', '', q) or 'x'}{len(q)}.json"))
        time.sleep(0.5)
    for p in CT_PAGES if CT_DOM else []:
        get(f"https://{CT_DOM}/{p}", os.path.join(carpeta, f"ct_{p}.html"))
        time.sleep(0.7)
    if USAR_REMOTIVE:
        get("https://remotive.com/api/remote-jobs?category=software-dev&limit=300", os.path.join(carpeta, "remotive.json"))
    if USAR_JOBICY:
        get("https://jobicy.com/api/v2/remote-jobs?count=100&tag=developer", os.path.join(carpeta, "jobicy.json"))


def leer(carpeta, dias):
    """Devuelve {fuente: {id: oferta}} con todo lo bajado."""
    todo = {"linkedin": {}, "getonboard": {}, "computrabajo": {}, "remotive": {}, "jobicy": {}}
    for p in glob.glob(os.path.join(carpeta, "li_*.html")):
        t = open(p, encoding="utf-8", errors="ignore").read()
        for card in t.split("<li>")[1:]:
            m = re.search(r"jobPosting:(\d+)", card)
            if not m:
                continue
            g = lambda rx: limpio((re.search(rx, card, re.S) or [None, ""])[1])
            w = re.search(r'datetime="([^"]+)"', card)
            todo["linkedin"][m.group(1)] = {
                "fecha": w.group(1) if w else "", "titulo": g(r'base-search-card__title[^>]*>(.*?)</h3>'),
                "empresa": g(r'base-search-card__subtitle[^>]*>(.*?)</h4>'), "lugar": g(r'job-search-card__location[^>]*>(.*?)</span>'),
                "url": f"https://www.linkedin.com/jobs/view/{m.group(1)}/"}
    ahora = time.time()
    for p in glob.glob(os.path.join(carpeta, "gob_*.json")):
        try:
            data = json.load(open(p, encoding="utf-8")).get("data", [])
        except ValueError:
            continue
        for j in data:
            a = j["attributes"]
            sen = (a.get("seniority") or {}).get("data", {}).get("id")
            todo["getonboard"][j["id"]] = {
                "fecha": dt.datetime.fromtimestamp(a.get("published_at") or 0).date().isoformat(), "titulo": a.get("title", ""),
                "empresa": ((a.get("company") or {}).get("data") or {}).get("attributes", {}).get("name", "") if isinstance(a.get("company"), dict) else "",
                "lugar": a.get("remote_modality") or "", "nivel": int(sen) if sen else None,
                "rd": any(MI_PAIS.search(str(c)) for c in (a.get("countries") or [])),
                "salario": f"{a.get('min_salary')}-{a.get('max_salary')} USD" if a.get("min_salary") else "",
                "url": f"https://www.getonbrd.com/jobs/{j['id']}"}
    for p in glob.glob(os.path.join(carpeta, "ct_*.html")):
        t = open(p, encoding="utf-8", errors="ignore").read()
        for m in re.finditer(r"<article class=\"box_offer[^\"]*\"[^>]*data-id=\"?'?([0-9A-F]+)", t):
            seg = t[m.start(): m.start() + 6000]
            ti = re.search(r'<a[^>]*class="js-o-link[^"]*"[^>]*href="([^"]+)"[^>]*>\s*(.*?)\s*</a>', seg, re.S)
            co = re.search(r'<a[^>]*offerlist_company[^>]*>\s*(.*?)\s*</a>|<p class="dFlex[^"]*fs16[^"]*"[^>]*>\s*(.*?)</p>', seg, re.S)
            loc = re.search(r'<span class="mr10">\s*(.*?)\s*</span>', seg, re.S)
            when = re.search(r'<p class="fs13 fc_aux[^"]*"[^>]*>\s*(.*?)\s*</p>', seg, re.S)
            todo["computrabajo"][m.group(1)] = {
                "fecha": limpio(when.group(1)) if when else "", "titulo": limpio(ti.group(2)) if ti else "?",
                "empresa": limpio((co.group(1) or co.group(2)) if co else ""), "lugar": limpio(loc.group(1)) if loc else "",
                "url": f"https://{CT_DOM}" + ti.group(1).split("#")[0] if ti else ""}
    # Remotive y Jobicy publican poco: se mira una semana (vistas.json evita repetirlas)
    desde = (dt.date.today() - dt.timedelta(days=max(dias, 7))).isoformat()
    for fuente, arch, lista, campos in (("remotive", "remotive.json", "jobs", ("publication_date", "title", "company_name", "candidate_required_location", "url")),
                                        ("jobicy", "jobicy.json", "jobs", ("pubDate", "jobTitle", "companyName", "jobGeo", "url"))):
        try:
            data = json.load(open(os.path.join(carpeta, arch), encoding="utf-8")).get(lista, [])
        except (OSError, ValueError):
            continue
        for j in data:
            f, ti, co, lu, u = (str(j.get(c) or "") for c in campos)
            if f[:10] >= desde:
                todo[fuente][str(j.get("id"))] = {"fecha": f[:10], "titulo": ti, "empresa": co, "lugar": lu, "url": u,
                                                  "nivel": j.get("jobLevel", "")}
    return todo


def sirve(fuente, o):
    """¿Vale la pena que Claude la mire? Devuelve el motivo si NO sirve, o "" si sirve."""
    t = o["titulo"]
    if MALO.search(t):
        return "título"
    if fuente == "getonboard":
        if o["nivel"] and o["nivel"] > 3:
            return "nivel"
        if o["lugar"] != "fully_remote" and not o["rd"]:
            return "lugar"
    elif fuente == "computrabajo":
        if not TECH.search(t):
            return "no es programación"
    elif fuente in ("remotive", "jobicy"):
        if not JUNIOR.search(t) and "junior" not in str(o.get("nivel", "")).lower() and "entry" not in str(o.get("nivel", "")).lower():
            return "no es junior"
        if re.search(r"\b(USA?|United States|US only|Canada|Europe|UK|EMEA|APAC|India)\b", o["lugar"]) and not (re.search(r"LATAM|Latin|Americas|Anywhere|Worldwide", o["lugar"], re.I) or MI_PAIS.search(o["lugar"])):
            return "lugar"
    elif fuente == "linkedin":
        if not TECH.search(t):
            return "no es programación"
    return ""


def empresas_aplicadas():
    """Empresas que ya están en el Excel (solo lectura), para marcar las ofertas repetidas."""
    try:
        from openpyxl import load_workbook
        ws = load_workbook(EXCEL, read_only=True)["Postulaciones"]
        return {str(r[0]).strip().lower() for r in ws.iter_rows(min_row=5, max_row=504, min_col=3, max_col=3, values_only=True) if r[0]}
    except Exception:
        return set()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dias", type=int, default=2, help="antigüedad máxima de las ofertas en LinkedIn/Remotive/Jobicy")
    ap.add_argument("--guardar", action="store_true", help="agregar todo lo de hoy a vistas.json")
    ap.add_argument("--sin-bajar", action="store_true", help="usar lo que ya se bajó hoy")
    a = ap.parse_args()
    carpeta = os.path.join(RAIZ, "herramientas", "tmp", "busqueda", dt.date.today().isoformat())
    if not a.sin_bajar:
        print("Bajando ofertas a", carpeta, "…", file=sys.stderr)
        bajar(carpeta, a.dias)
    todo = leer(carpeta, a.dias)
    vistas = json.load(open(VISTAS, encoding="utf-8"))
    cand, resumen = [], []
    aplicadas = empresas_aplicadas()
    for fuente, ofertas in todo.items():
        ya = set(map(str, vistas.get(fuente, [])))
        nuevas = {k: o for k, o in ofertas.items() if k not in ya}
        buenas = [(k, o) for k, o in nuevas.items() if not sirve(fuente, o)]
        resumen.append(f"{fuente}: {len(ofertas)} bajadas, {len(nuevas)} nuevas, {len(buenas)} para revisar")
        for k, o in buenas:
            ya_ahi = any(e and (e in o["empresa"].lower() or o["empresa"].lower() in e) for e in aplicadas) if o["empresa"] else False
            cand.append({"fuente": fuente, "id": k, "ya_aplico_en_la_empresa": ya_ahi, **o})
    orden = list(todo)
    cand.sort(key=lambda c: c["fecha"], reverse=True)
    cand.sort(key=lambda c: orden.index(c["fuente"]))
    json.dump(cand, open(os.path.join(carpeta, "candidatas.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("\n".join(resumen))
    print(f"\n{len(cand)} candidatas (detalle de LinkedIn: python -I busqueda/detalle.py <id> …)\n")
    for c in cand:
        extra = " · ".join(x for x in (c.get("salario"), c.get("lugar")) if x)
        marca = " (YA APLICÓ AHÍ)" if c["ya_aplico_en_la_empresa"] else ""
        print(f"[{c['fuente'][:2]}] {c['fecha'][:10]} | {c['titulo'][:70]}{marca} | {c['empresa'][:30]} | {extra[:50]} | {c['id']}")
    if a.guardar:
        antes = {k: len(vistas.get(k, [])) for k in todo}
        for fuente, ofertas in todo.items():
            vistas[fuente] = sorted(set(map(str, vistas.get(fuente, []))) | set(ofertas))
        hoy = dt.date.today()
        mes = "ene feb mar abr may jun jul ago sep oct nov dic".split()[hoy.month - 1]
        vistas["nota"] = re.sub(r"hasta el [^ ]+", f"hasta el {hoy.day}-{mes}-{hoy.year}", vistas.get("nota", "IDs de ofertas ya revisadas hasta el X"))
        json.dump(vistas, open(VISTAS, "w", encoding="utf-8"), ensure_ascii=False, indent=0)
        print("\nvistas.json:", ", ".join(f"{k} {antes[k]}→{len(vistas[k])}" for k in todo))


if __name__ == "__main__":
    main()
