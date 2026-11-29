"""Resume ofertas de LinkedIn por su ID (API pública, sin sesión).

Uso:  python -I busqueda/detalle.py <id> [<id> …] [--texto]

Por cada oferta imprime: título, empresa, lugar, candidatos, si sigue abierta, nivel,
y las frases con años, inglés y modalidad. Con --texto agrega los requisitos (1500 caracteres).
Guarda el HTML en herramientas/tmp/busqueda/AAAA-MM-DD/det/.
"""
import sys, os, re, html, time, datetime as dt
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from buscar import get, RAIZ

sys.stdout.reconfigure(encoding="utf-8")


def frases(rx, texto, n):
    return sorted(set(m.strip() for m in re.findall(rx, texto, re.I)))[:n]


def resumir(ruta, con_texto):
    t = open(ruta, encoding="utf-8", errors="ignore").read()
    g = lambda rx: (lambda m: html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", m.group(1)))).strip() if m else "")(re.search(rx, t, re.S))
    titulo = g(r"top-card-layout__title[^>]*>(.*?)</h2>")
    empresa = g(r"topcard__org-name-link[^>]*>(.*?)</a>") or g(r"topcard__flavor[^>]*>(.*?)</span>")
    lugar = g(r"topcard__flavor topcard__flavor--bullet[^>]*>(.*?)</span>")
    cand = g(r"num-applicants__caption[^>]*>(.*?)<") or g(r"num-applicants__figure[^>]*>(.*?)</")
    crit = {html.unescape(a.strip()): html.unescape(re.sub(r"\s+", " ", b)).strip()
            for a, b in re.findall(r"description__job-criteria-subheader[^>]*>(.*?)</h3>\s*<span[^>]*>(.*?)</span>", t, re.S)}
    m = re.search(r"show-more-less-html__markup[^>]*>(.*?)</div>", t, re.S)
    desc = html.unescape(re.sub(r"<(br|/li|/p)[^>]*>", "\n", m.group(1))) if m else ""
    desc = re.sub(r"[ \t]+", " ", re.sub(r"<[^>]+>", " ", desc))
    desc = re.sub(r"\n\s*\n+", "\n", desc)
    cerrada = "No longer accepting" in t or "Ya no se aceptan" in t
    nivel = crit.get("Seniority level") or crit.get("Nivel de antigüedad") or ""
    print("=" * 8, os.path.basename(ruta)[:-5], "|", titulo, "|", empresa, "|", lugar, "|", cand, "|", "CERRADA" if cerrada else "abierta")
    print("   nivel:", nivel, "/", crit.get("Employment type") or crit.get("Tipo de empleo") or "")
    for etiqueta, rx in (("años", r"([^.;:\n]{0,60}\b\d\+?\s*(?:-\s*\d+\s*)?(?:years?|años|anos)[^.;:\n]{0,50})"),
                         ("inglés", r"([^.;:\n]{0,40}(?:English|inglés|ingles)[^.;:\n]{0,50})"),
                         ("modalidad", r"([^.;:\n]{0,50}(?:remote|remoto|LATAM|Latin America|Latinoam|Dominican|República Dominicana|on-?site|híbrido|hybrid|presencial|work authorization|authorized to work)[^.;:\n]{0,50})")):
        for x in frases(rx, desc, 4):
            print(f"    {etiqueta}: {x[:150]}")
    if con_texto:
        i = min([x for x in (desc.find(k) for k in ("Requirements", "Requisitos", "Qualifications", "What we", "Qué buscamos", "Responsibilities", "Responsabilidades")) if x >= 0] or [0])
        print(desc[i:i + 1500].strip())
    print()


def main():
    ids = [a for a in sys.argv[1:] if a.isdigit()]
    if not ids:
        sys.exit(__doc__)
    carpeta = os.path.join(RAIZ, "herramientas", "tmp", "busqueda", dt.date.today().isoformat(), "det")
    os.makedirs(carpeta, exist_ok=True)
    for i in ids:
        ruta = os.path.join(carpeta, f"{i}.html")
        if not os.path.exists(ruta):
            get(f"https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/{i}", ruta)
            time.sleep(0.8)
        if os.path.exists(ruta):
            resumir(ruta, "--texto" in sys.argv)


if __name__ == "__main__":
    main()
