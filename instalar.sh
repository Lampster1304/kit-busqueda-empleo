#!/bin/bash
# Prepara el kit en esta computadora (macOS o Linux). Se puede correr más de una vez: no pisa tus datos.
set -e
cd "$(dirname "$0")"
KIT="$(pwd -P)"

PY="${PYTHON:-python3}"
"$PY" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)' \
  || { echo "Necesitas Python 3.10 o más nuevo (el tuyo: $("$PY" --version 2>&1)). Usa PYTHON=/ruta/a/python3.12 ./instalar.sh"; exit 1; }

[ -d .venv ] || "$PY" -m venv .venv
.venv/bin/pip install -q -r requirements.txt

[ -f perfil.md ] || { cp perfil.ejemplo.md perfil.md; echo "· Creado perfil.md: llénalo con tus datos."; }
[ -f busqueda.json ] || { cp busqueda.ejemplo.json busqueda.json; echo "· Creado busqueda.json: ajusta palabras, país y filtros."; }
mkdir -p datos/cv datos/respaldos
[ -f datos/vistas.json ] || echo '{"nota": "IDs de ofertas ya revisadas", "linkedin": [], "getonboard": [], "computrabajo": [], "remotive": [], "jobicy": []}' > datos/vistas.json
[ -f datos/Seguimiento-postulaciones.xlsx ] || { .venv/bin/python -I herramientas/generar.py datos/Seguimiento-postulaciones.xlsx >/dev/null; echo "· Creado datos/Seguimiento-postulaciones.xlsx (vacío)."; }

mkdir -p ~/.claude/skills
DEST=~/.claude/skills/busqueda-empleo
if [ -e "$DEST" ] && [ ! -L "$DEST" ]; then
  echo "! Ya tienes una carpeta $DEST que no es de este kit; no la toqué."
elif [ -L "$DEST" ] && [ "$(cd -P "$DEST" && pwd)" != "$KIT/skill" ]; then
  echo "! $DEST ya apunta a otra skill ($(readlink "$DEST")); no la toqué."
else
  ln -sfn "$KIT/skill" ~/.claude/skills/busqueda-empleo
  echo "· Skill enlazada: ~/.claude/skills/busqueda-empleo → $KIT/skill"
fi

echo
echo "Listo. Falta:"
echo "  1. Llenar perfil.md y poner tus CV en datos/cv/ (CV-es.pdf y CV-en.pdf)."
echo "  2. Abrir Claude Code y escribir: /busqueda-empleo"
