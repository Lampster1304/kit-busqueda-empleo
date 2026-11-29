---
name: busqueda-empleo
description: Búsqueda de empleo diaria con Claude Code. Busca ofertas nuevas, prepara y envía postulaciones con el OK del usuario, da seguimiento a las enviadas (LinkedIn, Gmail y portales) y lleva el Excel datos/Seguimiento-postulaciones.xlsx con estadísticas y estrategias. Úsala cuando el usuario pida buscar empleo, aplicar a ofertas, revisar sus postulaciones, la revisión diaria, cómo va la búsqueda o nuevas estrategias, y cuando un cron diga «rutina diaria de búsqueda de empleo».
---

# Búsqueda de empleo

## Antes de empezar

1. **Encuentra el kit.** Es la carpeta padre de la carpeta real de esta skill:
   ```
   KIT="$(cd -P ~/.claude/skills/busqueda-empleo/.. && pwd)"; cd "$KIT"
   ```
   - `PY` = `.venv/bin/python -I` (en Windows: `.venv\Scripts\python -I`).
   - Todos los comandos se corren desde `$KIT`.
2. **Lee `perfil.md` entero.** Ahí están los datos del usuario: experiencia, inglés, salario, qué no tiene, sus cuentas, sus CV y sus reglas.
   - Si no existe o está a medio llenar, pídele que lo llene antes de aplicar a nada. Buscar sí se puede.
   - Si `.venv` no existe, dile que corra `./instalar.sh`.
3. **El navegador es Claude in Chrome**, siempre en una pestaña nueva; ciérrala al terminar.
   - El usuario tiene que tener la sesión iniciada en LinkedIn y en el Gmail de `perfil.md`.

## Reglas que no se rompen

1. **Con el OK del usuario, en el chat y para eso en concreto:** enviar una postulación, crear una cuenta o mandar un mensaje o correo.
   - Antes enséñale el texto exacto o el resumen del formulario.
   - Un OK vale para lo que le enseñaste, no para lo siguiente.
   - Un cron o esta skill nunca cuentan como OK.
2. **Lo pone el usuario:** contraseñas, códigos de verificación y CAPTCHA.
   - No repitas en el chat usuarios, PIN ni códigos que lleguen por correo.
   - Si una sesión se cerró, dale el enlace y espera a que diga «Listo».
3. **Honestidad:** en los formularios va lo que dice `perfil.md`.
   - Si una pregunta no está cubierta (años de algo concreto, salario, viajar, visa…), pregúntale; no inventes.
   - Lo que esté en «Lo que NO tengo» nunca se marca como que sí.
4. **No apliques** a lo que `perfil.md` pone en «No aplicar a».
5. **El Excel** solo se cambia con `herramientas/actualizar.py`. Si lo abres y guardas con openpyxl, se pierden las gráficas.
   - Si el repo de datos del usuario usa git, haz commit + push después de cada cambio, con sus reglas de commits.
   - Si el recálculo falla, avísale y no toques el Excel a mano.
6. **Contéstale en el idioma y con el trato** que pida `perfil.md`.

## Rutina diaria

Sigue los pasos en este orden. Si el usuario pide solo una parte, haz solo esa.

### 1. Seguimiento de las enviadas

1. **El estado:** `cd herramientas && PY actualizar.py ../datos/Seguimiento-postulaciones.xlsx`.
2. **LinkedIn:**
   - el registro de empleos, `https://www.linkedin.com/jobs-tracker/?stage=applied`: fíjate en «Visto», «Ya no acepta solicitudes» y «No seleccionado»;
   - la mensajería, `https://www.linkedin.com/messaging/`.
3. **Gmail** (los de `perfil.md`):
   - Abre `#inbox` y lee las filas `tr.zA` con JavaScript: remitente, asunto y fecha. La vista de búsqueda a veces se queda en «Cargando».
   - Abre solo los correos de empresas, portales y ATS (Greenhouse, Ashby, Lever, Computrabajo…).
   - En el Gmail de LinkedIn busca «Ha habido un problema con tu solicitud»: significa que una solicitud sencilla no llegó.
4. **Pasa los cambios al Excel.** Escribe `herramientas/tmp/cambios.json`:
   ```json
   {"update": [{"match": {"C": "Empresa", "D": "Puesto"}, "set": {"E": "2 · CV visto"}, "nota": "LinkedIn: CV visto el 23-11."}],
    "sin_respuesta": true}
   ```
   - **Etapas:** `1 · Enviada`, `2 · CV visto`, `3 · Me contactaron`, `4 · Entrevista`, `5 · Prueba técnica`, `6 · Oferta`. Pon siempre la más alta a la que llegó.
   - **Resultado:** `En proceso`, `Rechazado`, `Sin respuesta`, `Oferta aceptada`, `Oferta rechazada`, `Me retiré`.
   - **`"G": "AAAA-MM-DD"`:** la primera vez que la empresa responde de verdad. Un «CV visto» automático no cuenta.
   - **`"sin_respuesta": true` va siempre.** Marca «Sin respuesta» las que pasan de los días de Ajustes!B6 (21).
   - Aplícalo con `PY actualizar.py ../datos/Seguimiento-postulaciones.xlsx tmp/cambios.json`.
   - Después mueve `tmp/cambios.json` a `tmp/aplicados-AAAA-MM-DD.json`. Si no, las notas se duplican la próxima vez.

### 2. Buscar ofertas nuevas

```
PY busqueda/buscar.py                 # baja todo, quita lo ya visto y lo que no encaja, imprime las candidatas
PY busqueda/detalle.py <id> …         # resumen de una oferta de LinkedIn: años, inglés, modalidad, candidatos, si sigue abierta
PY busqueda/detalle.py <id> --texto   # además, los requisitos
PY busqueda/buscar.py --sin-bajar --guardar   # al terminar de revisar: pasa lo de hoy a datos/vistas.json
```

- Qué se busca (palabras, país, filtros) está en `busqueda.json`. Si salen muchas ofertas que no le sirven, propón agregar palabras a `excluir_titulo`.
- «(YA APLICÓ AHÍ)» marca las empresas que ya están en el Excel.

Pasa todas las candidatas que no sean obvias por `detalle.py` y clasifícalas con esta tabla de **encaje**, comparándolas con `perfil.md`. El encaje también va a la columna V del Excel.

| Encaje | Cuándo |
|---|---|
| 5 | Nivel, años, stack, modalidad e inglés encajan con el perfil |
| 4 | Le falta una cosa (un poco más de inglés o de años, o el stack encaja a medias) |
| 3 | Le faltan dos cosas |
| 1–2 | No se aplica: díselo en una línea, sin proponerla |

### 3. Aplicar

- **Meta:** la de Ajustes!B4, por semana. `herramientas/analizar.py` dice cuántas faltan esta semana.
- La calidad manda: si no hay ninguna con encaje 3 o más, ese día no se aplica, y se lo dices.
- **Prioridad:**
  1. Encaje 5 y 4.
  2. Publicadas hace 48 h o menos, con pocos candidatos.
  3. El portal que mejor le está respondiendo, según `analizar.py`.

Por cada una:
1. **Prepárala sin enviar:**
   - El CV es el de `perfil.md`, en el idioma de la oferta.
   - Llena el formulario.
   - Si el formulario lo permite, escribe unas líneas personalizadas.
2. **Enséñale al usuario:** empresa, puesto, enlace, encaje y por qué. Agrega las respuestas que elegiste tú y el texto libre. Termina con: «¿La envío?»
3. **Con su OK:**
   - Envíala y comprueba la confirmación: página, correo o respuesta de la API.
   - Agrégala al Excel con `"add"`, columnas B–X (ver abajo).

### 4. Seguimiento a los 7 días

- **Entre 7 y 20 días sin respuesta** (lista en `analizar.py`): propón un mensaje corto al reclutador por LinkedIn, o una respuesta al correo de la postulación. Enséñale el texto y espera su OK. Cuando se envíe, pon `"S": "Sí"` y una nota.
- **A los 21 días** `actualizar.py` las marca «Sin respuesta» solo.

### 5. Resumen

Es corto, con títulos en negrita. Lleva:
- qué cambió;
- quién respondió;
- qué apliqué hoy;
- qué propongo aplicar, con enlace y encaje, terminado en «¿La envío?»;
- seguimientos pendientes;
- descartadas.

## Estrategias (cada lunes, o cuando pregunte cómo va)

1. `cd herramientas && PY analizar.py ../datos/Seguimiento-postulaciones.xlsx`. Muestra el % de «me llamaron» y «respondieron» por portal, CV, stack, nivel, inglés, encaje, mensaje personalizado, contacto y rapidez, más el avance contra la meta semanal.
2. Saca conclusiones solo de los grupos con n ≥ Ajustes!B7 (5). Los marcados «(pocos)» son pistas, no pruebas.
3. Propón **una o dos** estrategias como mucho, porque el plan cambia una cosa a la vez:
   - qué probar;
   - por qué (con el dato);
   - dónde se mide.
4. Con su OK, pásalas al Excel:
   ```json
   {"plan_add": [{"que": "Qué probar", "por_que": "El dato que lo justifica", "donde": "Tabla o columna donde se mide"}],
    "plan": {"2": "Probando", "1": "Funciona"},
    "sin_respuesta": true}
   ```
   - Estados posibles: `Por probar`, `Probando`, `Funciona`, `No funciona`.
   - Caben 16 estrategias.
   - Nunca borres una: si no funcionó, márcala «No funciona».

## Columnas de una postulación nueva (`"add"`)

| Col. | Valor |
|---|---|
| B | Fecha `AAAA-MM-DD` |
| C / D | Empresa / puesto (nombre exacto de la oferta) |
| E / F | `1 · Enviada` / `En proceso` |
| I | Portal, de la lista de la hoja Ajustes: `LinkedIn – solicitud sencilla`, `LinkedIn → web de la empresa`, `Computrabajo`, `Get on Board`, `Web de la empresa`, `Referido`, `Reclutador me escribió`, `Otro`… |
| J / K | `Remoto`, `Híbrido` o `Presencial` / ubicación |
| L | Stack, de la lista de Ajustes |
| M / N | Nivel: `Práctica / Trainee`, `Junior`, `Semi senior`, `Senior`, `No lo dice` / años mínimos (número) |
| O | Inglés: `No lo pide`, `Básico (A2)`, `Intermedio (B1)`, `Intermedio alto (B2)`, `Avanzado (C1+)` |
| P | Salario publicado o `No lo publican` |
| Q | Versión del CV, de la lista de Ajustes |
| R / S / T | `Sí` / `No`: ¿mensaje personalizado? / ¿contacté a alguien? / ¿la oferta tenía 48 h o menos? |
| U / V | Candidatos (número) / encaje 1–5 |
| W / X | Enlace / notas (ID de la oferta, qué se respondió, riesgos) |

- Llena **todas**. Una columna vacía saca a la postulación de las estadísticas de ese grupo.
- Para cambiar las listas (stacks, versiones del CV, portales) usa `{"lists": {"C": [...]}}`. Las letras de esas listas son las de la hoja Ajustes.

## Portales: lo que ya se aprendió

- **LinkedIn, solicitud sencilla:** desde la oferta, con su sesión.
- **LinkedIn → web de la empresa:** el enlace externo no viene en la API pública. Ábrelo desde la oferta, en Chrome, o búscalo en el HTML de la página.
- **BairesDev** (`applicants.bairesdev.com/job/N/M/apply`):
  - Si la página muestra «Ingresar», el usuario tiene que entrar él.
  - Una sola solicitud cubre todas sus vacantes.
  - Para confirmar el envío, revisa con un hook de fetch que `POST /api/JobApply` respondió 200.
- **Greenhouse, Ashby y Lever:** formulario sin cuenta. El CV se sube con `file_upload`.
- **FullStack Connect** (`talent.fullstack.com`):
  - No pide cuenta.
  - Los nombres van sin tildes.
  - El texto libre tiene un máximo de 1000 caracteres.
  - Los combos son MUI: se eligen por el texto de la opción. Si Chrome traduce la página, las etiquetas salen traducidas.
- **Computrabajo:** puede que la extensión no tenga permiso en el sitio del candidato. Si es así, que aplique el usuario o que dé el permiso.
- **TopTrabajos:** formulario sin cuenta. «Confirma tu correo» activa una cuenta: pide OK antes de pulsarlo.
- **Trucos de Chrome:**
  - La herramienta de JavaScript bloquea las respuestas que parecen correos o tokens: devuelve booleanos o dominios.
  - No dispares `alert` ni `confirm`.
  - No resuelvas CAPTCHA.

## Programarla todos los días

Solo vive mientras la sesión de Claude esté abierta, y caduca a los 30 días.

```
CronCreate  cron: "13 9 * * *"
prompt: "Rutina diaria de búsqueda de empleo: usa la skill busqueda-empleo y haz los pasos 1 a 5. No envíes postulaciones, mensajes ni cuentas sin mi OK; déjalas preparadas y pregúntame."
```
