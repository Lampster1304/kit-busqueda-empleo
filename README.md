# Kit de búsqueda de empleo con Claude Code

Claude busca ofertas todos los días, te prepara las postulaciones, les da seguimiento y lleva un Excel con estadísticas para saber qué te funciona. **Nunca envía nada sin tu OK.**

Lo armó José Reyes para su propia búsqueda, y aquí va sin sus datos para que lo uses con los tuyos.

## Qué hace

| Cada día | Cómo |
|---|---|
| **Seguimiento** | Revisa tu registro de LinkedIn, tus mensajes y tu Gmail, y pasa al Excel quién vio tu CV, quién te escribió y quién te rechazó. A los 21 días sin respuesta, la marca «Sin respuesta». |
| **Buscar** | `buscar.py` revisa LinkedIn, Get on Board, Computrabajo, Remotive y Jobicy. Quita lo que ya viste y lo que no te sirve (senior, otro stack…), y a cada oferta le pone un **encaje del 1 al 5** según tu perfil. |
| **Aplicar** | Te deja el formulario lleno y te pregunta «¿La envío?». Con tu sí, lo envía y lo anota en el Excel. |
| **Seguimiento a los 7 días** | Te propone un mensaje para el reclutador. Lo manda solo si le das el OK. |
| **Estrategias** (cada lunes) | `analizar.py` saca qué portal, versión del CV o tipo de oferta te responde más. Claude te propone una o dos estrategias y las anota en el «Plan de mejora» del Excel. |

## Qué necesitas

- **[Claude Code](https://claude.com/claude-code)** y la extensión **Claude in Chrome**, con tu sesión iniciada en LinkedIn y en el Gmail donde te llegan las respuestas.
- **Python 3.10 o más nuevo.** En la Mac, el de fábrica es 3.9: instala uno nuevo con `brew install python@3.12` o desde python.org.
- **Para el Excel:** Microsoft Excel (en Mac lo usa para recalcular) o LibreOffice. Si no tienes ninguno, también funciona: el libro se recalcula solo al abrirlo, en Excel, LibreOffice o Google Sheets.

## Instalar (una vez)

1. **Haz tu copia.** En GitHub pulsa **«Use this template» → «Create a new repository»** y créalo **privado**. Si no usas GitHub, descarga el ZIP.
2. **Clónala y corre el instalador:**
   ```bash
   git clone https://github.com/<tu-usuario>/<tu-copia>.git ~/busqueda-empleo
   cd ~/busqueda-empleo && ./instalar.sh
   ```
   Si tu Python no es 3.10+, indícale cuál usar: `PYTHON=python3.12 ./instalar.sh`. El instalador:
   - crea el entorno de Python;
   - crea `perfil.md` y `busqueda.json` a partir de los ejemplos;
   - crea un Excel vacío en `datos/`;
   - enlaza la skill en `~/.claude/skills/busqueda-empleo`.
3. **Llena `perfil.md`** con la verdad: tu stack, tu experiencia, tu inglés, lo que **no** tienes, el salario que pides y tus cuentas. De ahí sale todo lo que Claude contesta en los formularios.
4. **Pon tus CV** en `datos/cv/`, como `CV-es.pdf` y `CV-en.pdf`, o con los nombres que pongas en `perfil.md`.
5. **Ajusta `busqueda.json`:** las palabras que buscar, tu país, tu Computrabajo (`do`, `co`, `mx`…) y qué títulos descartar. Si programas en Python o Java, quítalos de `excluir_titulo`.

**Windows:** usa WSL y sigue los pasos de arriba. Sin WSL tendrías que hacer a mano lo de `instalar.sh` (el venv es `.venv\Scripts\python`, y la skill se enlaza con `mklink /D`).

## Usarlo

En Claude Code, escribe:

- `/busqueda-empleo`: la rutina completa del día.
- «Busca ofertas nuevas», «¿Cómo van mis postulaciones?», «Aplica a la de X» o «¿Qué estrategia pruebo?».
- **Para que corra solo cada mañana:** «Programa la rutina diaria a las 9». Ojo: solo corre mientras esa sesión de Claude esté abierta, y caduca a los 30 días.

## Tus datos no se suben

`perfil.md`, `busqueda.json` y la carpeta `datos/` (el Excel, tus CV y las ofertas vistas) están en `.gitignore`.

- Si trabajas en tu propia copia privada y quieres respaldarlos en GitHub, quita esas líneas del `.gitignore` **en tu copia**.
- **Nunca** hagas un pull request con tus datos a este repo.

## Qué hay aquí

| Ruta | Qué es |
|---|---|
| `skill/SKILL.md` | Las instrucciones que sigue Claude: reglas, rutina diaria, estrategias y cómo aplicar en cada portal. |
| `busqueda/buscar.py` | Baja y filtra las ofertas de todas las fuentes. `--sin-bajar --guardar` las marca como vistas. |
| `busqueda/detalle.py` | Resume ofertas de LinkedIn por su ID: años, inglés, modalidad y candidatos. |
| `herramientas/actualizar.py` | La **única** forma de cambiar el Excel: aplica un `cambios.json`, regenera el libro sin perder las gráficas y deja un respaldo en `datos/respaldos/`. |
| `herramientas/generar.py` | Crea el Excel desde cero (5 hojas: Cómo usar, Postulaciones, Estadísticas, Plan de mejora y Ajustes). |
| `herramientas/analizar.py` | Solo lee el Excel. Saca el % de respuesta por grupo, el avance contra la meta y los seguimientos pendientes. |
| `herramientas/recalc/` | Recalcula las fórmulas con LibreOffice. Viene de la skill `xlsx` de Anthropic, con licencia Apache 2.0 (ver `LICENSE.txt`). |
| `perfil.ejemplo.md` / `busqueda.ejemplo.json` | Las plantillas de tu perfil y de tu búsqueda. |

## Reglas que trae

- Claude no envía postulaciones, no manda mensajes y no crea cuentas sin tu OK.
- Las contraseñas, los códigos y los CAPTCHA los pones tú.
- En los formularios solo va lo que dice tu `perfil.md`. Si falta un dato, te pregunta.
- El Excel solo se cambia con `actualizar.py`, porque abrirlo y guardarlo con openpyxl borra las gráficas.
