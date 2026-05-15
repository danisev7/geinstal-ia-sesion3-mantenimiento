# Tarea 3 — Actualización mensual del Excel «Obra en curso» (v1.0)

> Plan de trabajo para preparar la sesión 3 de **Mantenimiento** con GEINSTAL.
> Documento vivo: cada fase se ejecuta en un chat limpio del proyecto, se valida con un caso real y se refina aquí mismo.
>
> **Versión 1.0** — Borrador inicial. Estructura calcada de la `tarea1.md` del proyecto de Estudios (que ya validó el flujo "documento + chats limpios + iteración"). Las fases son hipótesis, se irán ajustando con cada Test.

---

## 0. Contexto (resumen)

El departamento de Mantenimiento de GEINSTAL mantiene un Excel maestro **`Ejemplo obra en curso.xlsx`** que es el cuadro de mando mensual de todas las obras en curso. Cada fila es un proyecto (Nº OT) y cada cierre de mes el departamento cruza ese Excel con **cuatro fuentes distintas**:

| Fuente | Datos que aporta | Periodicidad |
|---|---|---|
| `Planning facturación.xlsx` | Altas de proyectos nuevos: Nº OT, fecha, cliente | Mensual |
| `OT's.xlsx` | Rentabilidad presupuestada (`K-F16`) por OT | Mensual (al alta) |
| ERP **SAGE** | Coste y facturación reales del año en curso | Mensual |
| PDFs «Aceptación de Recursos» | Rentabilidad real esperada (`K REAL`) por OT | Cuando llegan |

A día de hoy todo se hace **manualmente**: copia/pega entre archivos cruzando por Nº OT y reescritura de celdas conservando las fórmulas alrededor. El objetivo es preparar una **skill `actualizar-obra-en-curso`** que reciba las cuatro fuentes y devuelva el Excel maestro actualizado **preservando todas las fórmulas y formato del archivo** (mismo principio que `certificacion-gim-plantilla` o `dividir-presupuesto-proveedores`).

### Materiales de partida en esta carpeta

- `Ejemplo obra en curso.xlsx` — el **maestro**. Hoja `Ejemplo Obra en curso` con cabeceras agrupadas en fila 7 y cabeceras de columna en fila 8. Cada fila de datos arranca en la 9. Contiene 28 columnas — la mayoría fórmulas. Es el archivo a actualizar.
- `Planning facturación.xlsx` — listado de proyectos dados de alta. Cabeceras en fila 2. Es la **fuente de altas**.
- `OT's.xlsx` — catálogo completo de OTs del ERP, con la **rentabilidad presupuestada** (`K-F16`) por OT. Cabeceras en fila 4.
- `doc10695620260511113731.pdf` — ejemplo de PDF «Aceptación de Recursos» (OT 17371). Es **escaneado** (1 JPEG dentro, rotado 270°) y trae el **K REAL** del proyecto en el cuadro VENTA inferior derecho.

---

## 1. Anatomía del Excel maestro

Mapeo completo de columnas relevantes. Solo las celdas marcadas en **negrita** se escriben desde fuera; el resto son fórmulas que la skill debe respetar.

| Letra | Grupo (fila 7) | Cabecera (fila 8) | Contenido | Origen del dato |
|---|---|---|---|---|
| **A** | — | FECHA | Fecha del alta | `Planning facturación!C` |
| **B** | — | DPT | Departamento | `Planning facturación!D` |
| **C** | — | PROY | Nº OT | `Planning facturación!E` (PRY) |
| D | PRESUPUESTO | Coste | `=E/F` | — |
| **E** | PRESUPUESTO | Facturación | Importe presup. | `Planning facturación!G` (o `OT's!L`, validar) |
| **F** | PRESUPUESTO | **K** | Rentab. presup. (KF16) | `OT's!K` (cabecera `K-F16`) ← **esto es la «columna K» del enunciado** |
| G | PRESUPUESTO | Margen | `=E-D` | — |
| H | PRESUPUESTO | % | `=G/E` | — |
| **I** | CONTABILIZADO | — | Cliente + descripción | `Planning facturación!A` + `" "` + `!B` |
| **J** | CONTABILIZADO | T. | Técnico | `Planning facturación!F` |
| K | CONTABILIZADO | (1) Coste anterior | Arrastre años previos | SAGE histórico (no mensual) |
| **L** | CONTABILIZADO | **(2) Coste 2026** | Coste devengado año | **SAGE** |
| M | CONTABILIZADO | (1)+(2) Total | `=SUM(K:L)` | — |
| O | CONTABILIZADO | (3) Fact. anterior | Arrastre años previos | SAGE histórico (no mensual) |
| **P** | CONTABILIZADO | **(4) Facturac. 2026** | Facturación año | **SAGE** |
| Q | CONTABILIZADO | (3)+(4) Total | `=SUM(O:P)` | — |
| R | CONTABILIZADO | Margen | `=Q-M` | — |
| **S** | PROVISION | **Coste Pdte.** | Provisión coste | **PDF K REAL** (o fórmula default `=(Q/F)-M`) |
| **T** | PROVISION | **Fact. Pdte.** | Provisión facturación | **PDF K REAL** (o fórmula default `=(M·F)-Q`) |
| U | TOTALES | COSTE | `=M+S` | — |
| V | TOTALES | FACTUR. | `=Q+T` | — |
| W | TOTALES | MARGEN | `=V-U` | — |
| X | TOTALES | % | `=W/V` | — |
| Y | TOTALES | K | `=V/U` ← K real calculada | — |
| AA, AC, AD, AE, AG | varios | varios | Indicadores de control | Todas fórmulas |

### Lógica de las provisiones (S y T)

Las dos columnas de provisión están vinculadas a la K presupuestada (col F):

- `T = (M·F) - Q` → provisiona facturación pendiente asumiendo que la facturación final será `coste_contabilizado · K`.
- `S = (Q/F) - M` → provisiona coste pendiente asumiendo que el coste final será `facturación_contabilizada / K`.

En las filas históricas se usa **una u otra** según el caso (lo elige el técnico al provisionar). Cuando llega un PDF con un `K REAL` distinto de `F`, la lógica equivalente es:

```
Caso A (confiamos en la facturación esperada Q+T)
  → S_nuevo = (Q+T) / K_REAL - M

Caso B (confiamos en el coste esperado M+S)
  → T_nuevo = (M+S) · K_REAL - Q
```

La regla de negocio para elegir entre Caso A y Caso B es la pregunta más importante a cerrar antes de programar (ver Fase 1, P1.2).

---

## 2. Fases del trabajo

### Fase 1 — Preguntas abiertas a cerrar

**Objetivo.** Cerrar cuatro preguntas que condicionan el diseño de la skill. Es una conversación, no requiere Claude.

**Estado.** ⏳ Pendiente. Esta sección 2 (la bitácora 1.5) se actualizará con las respuestas durante la sesión.

#### 1.1 Mapeo de la «columna K» del enunciado

**Pregunta:** el enunciado de la duda dice «columna K» — ¿se refiere a la **columna F** del maestro (cabecera "K", la rentabilidad presupuestada) o a la **letra K literal** (cuya cabecera es "(1) Coste anterior")?

**Hipótesis nuestra:** Columna F. La fuente origen también se llama `K-F16` (un ratio, no un coste) y la copia natural por significado es columna F → columna K-F16 de OT's.

**Pendiente:** confirmación formal en la sesión.

#### 1.2 ¿Cuándo se ajusta `Coste Pdte. (S)` y cuándo `Fact. Pdte. (T)`?

**Pregunta:** Mirando las filas históricas, en algunas se rellena S y en otras T — el técnico elige. ¿Cuál es el criterio?

**Hipótesis nuestra (a contrastar):**

- Si la obra **factura por hitos** (administración pública, certificaciones rígidas), la facturación es la variable «fiable» → ajustamos S (Coste Pdte.).
- Si la obra es a **precio cerrado** y los hitos de coste son los que se controlan, ajustamos T (Fact. Pdte.).
- Hipótesis alternativa más simple: «si la K real **sube** respecto al presupuesto, ajusto facturación (T); si **baja**, ajusto coste (S)».

**Pregunta abierta:** sin esta respuesta, la fase 4 no se puede automatizar. Es la pregunta más crítica.

#### 1.3 Conexión con SAGE: ¿qué exportable existe hoy?

**Pregunta:** ¿cómo llegan hoy los datos de SAGE? ¿Hay un export estandarizado mensual? ¿Se puede generar uno con `Nº OT | Coste 2026 | Facturación 2026`?

**Plan dual:**

- **Plan A (default):** exportar mensualmente de SAGE un Excel/CSV con coste y facturación 2026 por OT y pasarlo a Cowork junto con el resto de archivos. La skill cruza por Nº OT y rellena L y P.
- **Plan B (a explorar en sesión):** comprobar en vivo si hay un MCP de SAGE en el registro de Cowork (`search_mcp_registry` con `["sage", "erp", "contabilidad"]`). Si existe, anotar como mejora futura. Si no, queda descartado.

**Pendiente:** confirmar formato exportable (Excel vs CSV), nombres exactos de columna en el export y si IT puede preparar un export limpio si el actual no sirve.

#### 1.4 ¿Cómo se identifica un «proyecto nuevo» en el Planning?

**Pregunta:** La regla candidata es: si el `Nº PRY` del `Planning facturación` **no aparece** todavía como `PROY` en el `Ejemplo Obra en curso`, es nuevo y hay que darlo de alta. ¿Hay excepciones?

**Observación de los datos de muestra:** el `Planning facturación` lista OTs (`E`) que **no** están todavía en el `Ejemplo Obra` (las OTs del Planning son 11988, 14550, 15173, 15992, 15994, 16466; el Ejemplo Obra empieza en 16955). Hay que confirmar si ese desfase es real (¿proyectos antiguos que nunca subieron al cuadro?) o solo casualidad de la muestra.

**Pendiente:**

- ¿Hay tipos de proyecto que aparecen en el Planning pero no entran nunca en el «Obra en curso» (p. ej. adicionales, proyectos descartados, mantenimiento puro)?
- ¿Hay proyectos en el «Obra en curso» que **no** vienen del Planning facturación (alta directa por SAGE, p.ej.)?
- Cuando se cierra una obra, ¿se elimina del «Obra en curso» o se marca de algún modo?

#### 1.5 Bitácora de respuestas pendientes

> **Workflow durante la sesión:**
>
> 1. Cuando se responda a una pregunta, **sustituir la respuesta hipotética** y quitar la marca `[HIPÓTESIS]`.
> 2. Antes de ejecutar cada prompt de las fases 2/3/4, **buscar en el prompt los placeholders `[REGLA P1.x]`** y sustituirlos por las respuestas.
> 3. Si al ir a ejecutar un prompt detectamos que falta una respuesta, **parar y preguntarla** antes de seguir.
> 4. Al terminar la sesión, las respuestas pasarán a `reglas.md` dentro de la skill (Fase 5).

| # | Pregunta resumida | Respuesta | Aplicada en prompt |
|---|---|---|---|
| 1.1 | «columna K» = columna F del maestro | Sí. `[HIPÓTESIS]` formalizar en sesión | Test 2.1 |
| 1.2 | ¿S o T se ajusta tras K REAL? | `[PENDIENTE]` — necesaria para Test 4.1 | Test 4.1 |
| 1.3 | Formato exportable SAGE | `[PENDIENTE]` — Plan A asumido (export Excel manual con Nº OT/Coste 2026/Facturac. 2026) | Test 3.1 |
| 1.4 | Regla de alta de nuevos proyectos | `[HIPÓTESIS]` — si PRY del Planning no está en PROY del Maestro → alta | Test 2.1 |

---

### Fase 2 — Skill v1: alta de proyectos nuevos + K presupuestada

**Objetivo del Test 2.1.** Que Claude, dado el maestro + `Planning facturación` + `OT's`, genere una copia del maestro con las **filas nuevas dadas de alta** y la **columna F (K) rellena** desde `OT's`, **preservando todas las fórmulas existentes** y propagándolas a las nuevas filas.

**Estado.** ⏳ Pendiente — se lanza en chat limpio una vez resuelta la Fase 1.

**Esquema de las filas nuevas:**

| Columna del maestro | Valor |
|---|---|
| A (FECHA) | `Planning!C` |
| B (DPT) | `Planning!D` |
| C (PROY) | `Planning!E` |
| E (Facturación presup.) | `Planning!G` |
| F (K) | `OT's!K` cruzado por Nº OT |
| I (Cliente+Descripción) | `Planning!A` + " " + `Planning!B` |
| J (Téc.) | `Planning!F` |
| D, G, H, M, Q, R, U, V, W, X, Y, AA, AC, AD, AE, AG | Fórmula copiada de la última fila existente, con referencias ajustadas |
| K, L, O, P, S, T | Vacío (se rellenan en Fases 3 y 4) |

#### 2.1 — Prompt inicial (Test 2.1)

```
Soy del departamento de Mantenimiento de GEINSTAL. Necesito automatizar
la actualización mensual de un Excel maestro llamado "Ejemplo obra en curso"
que recoge todos los proyectos en curso del departamento.

En esta carpeta tienes 3 archivos:

1) "Ejemplo obra en curso.xlsx" → es el MAESTRO. Hoja "Ejemplo Obra en curso".
   Cabeceras agrupadas en fila 7 y cabeceras de columna en fila 8. Cada fila
   a partir de la 9 es un proyecto (Nº OT en columna C). IMPORTANTE: muchas
   columnas contienen fórmulas que NO se deben tocar (D, G, H, M, Q, R, U,
   V, W, X, Y, AA, AC, AD, AE, AG, y según fila T o S). Solo se escriben
   datos en A, B, C, E, F, I, J (en altas) y K, L, O, P (mensual desde SAGE).

2) "Planning facturación.xlsx" → altas de proyectos nuevos del mes. Cabeceras
   en fila 2. Columnas: A=Cliente, B=Referencia (descripción), C=Fecha,
   D=DP., E=PRY (= Nº OT), F=Téc., G=Presupuesto.

3) "OT's.xlsx" → catálogo de todas las OTs. Cabeceras en fila 4. Columnas:
   A=DPTO., E=Nº O.T., F=Sección, G=Fecha, H=Pto/Nº, I=Cliente,
   J=Descripción, K=K-F16 (rentabilidad presupuestada).

Tarea:

a) Identifica los proyectos del "Planning facturación" cuyo Nº PRY (col E)
   NO aparece todavía como PROY (col C) en el maestro. Esos son las altas
   del mes. [REGLA P1.4 si se han aclarado excepciones]

b) Para cada alta, añade una fila nueva al maestro al final del bloque de
   proyectos, rellenando SOLO estas columnas:
     A ← Planning!C
     B ← Planning!D
     C ← Planning!E
     E ← Planning!G
     F ← OT's!K cruzando por Nº OT (OT's!E == Planning!E).
         Si la OT no aparece en OT's, deja F vacío y márcalo en el log.
     I ← Planning!A + " " + Planning!B
     J ← Planning!F

c) Propaga las fórmulas existentes para D, G, H, M, Q, R, U, V, W, X, Y,
   AA, AC, AD, AE, AG copiándolas de la última fila preexistente y
   ajustando las referencias a la nueva fila. K, L, O, P, S, T se dejan
   vacías (se rellenan en fases posteriores).

d) Guarda el resultado en "Ejemplo obra en curso - ACTUALIZADO.xlsx" (en
   esta misma carpeta) y devuelve un log con:
     - cuántas filas se han añadido
     - Nº OT de cada nueva fila
     - cualquier OT que no se encontró en OT's

NO ejecutes el paso de SAGE ni el de PDFs en este chat — son fases
posteriores.
```

**Criterio de éxito del Test 2.1.**

- Las filas nuevas aparecen al final con A, B, C, E, F, I, J rellenas correctamente.
- Las fórmulas en D, G, H, M, Q, R, U, V, W, X, Y, AA, AC, AD, AE, AG se han copiado y referencian la fila correcta.
- Al abrir el archivo en Excel/LibreOffice no aparece ningún `#REF!` ni recalculo incorrecto.
- El log lista altas y huérfanos de forma legible.

---

### Fase 3 — Carga mensual de coste y facturación reales desde SAGE

**Objetivo del Test 3.1.** Cruzar el maestro actualizado con un export de SAGE y rellenar **L (Coste 2026)** y **P (Facturac. 2026)** en todas las filas que matcheen por Nº OT.

**Estado.** ⏳ Pendiente — requiere el export real de SAGE (Plan A) o verificar el MCP en sesión (Plan B).

#### 3.1 — Prompt (continuación del chat de Fase 2)

```
Continuamos. Te dejo un cuarto archivo: "SAGE - costes facturacion 2026.xlsx"
(o el formato que sea el export). Tiene como mínimo tres columnas:
Nº OT, Coste 2026, Facturación 2026. [REGLA P1.3: formato concreto del export]

Tarea:

a) Para cada fila del maestro "Ejemplo obra en curso - ACTUALIZADO.xlsx",
   busca su Nº OT en el export de SAGE.

b) Si encuentras match, sobreescribe L (Coste 2026) y P (Facturac. 2026)
   con los valores de SAGE.

c) Si no hay match (proyecto en el maestro pero no en SAGE), deja L y P
   tal como estaban y márcalo en el log.

d) Si SAGE trae OTs que NO están en el maestro, NO las añadas — solo
   loguéalo (probablemente son obras cerradas o de otro departamento).

e) Guarda el resultado machacando el mismo
   "Ejemplo obra en curso - ACTUALIZADO.xlsx" y devuélveme el log.
```

**Plan B en directo.** Antes o después del Test 3.1, llamar a `search_mcp_registry` con `["sage", "erp", "contabilidad"]` en la propia sesión para ver si hay conector. Si existe, anotar como mejora futura en este documento y abrir tarea de verificación.

**Criterio de éxito del Test 3.1.**

- L y P actualizadas en todas las OTs matcheadas.
- Las fórmulas dependientes (M, Q, R, U, V, W, X, Y) recalculan correctamente al abrir el archivo.
- El log explica los descuadres entre maestro y export sin ambigüedad.

---

### Fase 4 — Ajuste de provisiones por PDFs «Aceptación de Recursos»

**Objetivo del Test 4.1.** Que la skill lea uno o varios PDFs del tipo `doc10695620260511113731.pdf`, extraiga **Nº OT** y **K REAL** (campo MARGEN del cuadro VENTA, inferior derecha), y ajuste **S (Coste Pdte.)** o **T (Fact. Pdte.)** según la regla acordada en P1.2 para que la K final calculada (col Y) cuadre con el K REAL del PDF.

**Estado.** ⏳ Pendiente — requiere haber cerrado P1.2.

**Reto técnico.** Los PDFs son **escaneados** (el de muestra es un único JPEG dentro de un PDF rotado 270°). Hay que pasar por OCR / lectura visual. Dos opciones:

- **Opción A (recomendada para v1):** renderizar a PNG con `pdftoppm` y dejar que Claude lo lea como imagen. Validado en pruebas previas con el PDF de muestra — Nº OT y campo MARGEN se leen sin error.
- **Opción B (escalable):** OCR con `tesseract` o similar para texto plano. Más automatizable si el lote mensual es grande, pero requiere instalar paquetería.

Empezar con A. Migrar a B sólo si el lote supera la decena de PDFs/mes.

#### 4.1 — Prompt (continuación del chat de Fase 3)

```
Última fase. Te dejo en la subcarpeta "pdfs_mes/" uno o varios PDFs de
"Aceptación de Recursos". Cada PDF tiene:

  - Nº O.T. en la cabecera superior izquierda.
  - Una tabla central con costes inicial / objetivo / real.
  - En la parte inferior derecha, un cuadro VENTA con:
        Venta Inicial (€), Venta Real (€), MARGEN (= K REAL).

Tarea por cada PDF:

a) Identifica el Nº OT y el K REAL (campo MARGEN).
b) Busca esa OT en el maestro "Ejemplo obra en curso - ACTUALIZADO.xlsx".
c) Calcula y aplica el ajuste de provisión según la regla [REGLA P1.2]:
      - Si la regla es "siempre ajusta T":
          T_nuevo = (M+S) · K_REAL - Q
      - Si la regla es "siempre ajusta S":
          S_nuevo = (Q+T) / K_REAL - M
      - Si la regla es condicional (p.ej. K sube/baja, hitos),
        aplicarla según las condiciones de la regla.
d) Sobreescribe la celda correspondiente (S o T) en el maestro.
e) Loguea para cada OT: K_presup (col F), K_REAL (PDF), columna ajustada
   y nuevo valor.
f) Guarda el resultado machacando "Ejemplo obra en curso - ACTUALIZADO.xlsx"
   y dame el log.

Si algún PDF no se puede leer con confianza alta (OCR dudoso),
NO inventes valores: márcalo en el log y déjalo para revisión manual.
```

**Criterio de éxito del Test 4.1.**

- Cada PDF se procesa correctamente: Nº OT y K REAL extraídos sin error.
- Al abrir el maestro, la K calculada en col Y de las OTs ajustadas coincide con la K REAL del PDF (± una décima).
- El log es legible y se puede verificar a mano.

---

### Fase 5 — Empaquetado como skill `actualizar-obra-en-curso`

**Objetivo.** Una vez las fases 2/3/4 funcionan en chats sueltos, refactorizar en una skill con la misma estructura que `dividir-presupuesto-proveedores` o `certificacion-gim-plantilla`:

- `SKILL.md` con frontmatter (`name`, `description` con triggers en lenguaje natural: «actualiza la obra en curso», «cierre mensual de obra en curso», etc.).
- `reglas.md` con el detalle de los pasos a–f, las fórmulas y la regla de negocio P1.2 (S vs T).
- Scripts auxiliares Python para leer/escribir Excel preservando fórmulas (reutilizar helpers de `certificacion-gim-plantilla`).
- Plantilla limpia del maestro como referencia.

**Criterio de éxito de la Fase 5.** Se arrastran a Cowork los cinco archivos del mes (maestro del mes anterior, Planning, OT's, export SAGE y PDFs) y se dice «cierre del mes» — la skill encadena Test 2.1, Test 3.1 y Test 4.1 y devuelve un solo `Ejemplo obra en curso - <mes>.xlsx` con log adjunto.

---

## 3. Bitácora cronológica

### 2026-05-11 — Análisis preliminar

- Recibidos los archivos en esta carpeta: `DUDAS MANTENIMIENTO.docx`, `Ejemplo obra en curso.xlsx`, `Planning facturación.xlsx`, `OT's.xlsx`, `doc10695620260511113731.pdf`.
- Inspeccionado el maestro: 28 columnas, fórmulas en D, G, H, M, Q, R, T/S, U, V, W, X, Y, AA, AC, AD, AE, AG.
- Confirmado mapeo: «columna K» del enunciado = columna F del maestro (cabecera "K"). La fuente es `OT's!K` (cabecera `K-F16`), cruzando por Nº OT.
- Confirmado que el PDF de muestra es **escaneado** (1 JPEG dentro, rotado 270°) → la skill tendrá que pasar por OCR o usar lectura visual. Validada la lectura visual sobre el PDF de muestra (Nº OT y campo MARGEN se extraen sin error).
- Identificadas 4 preguntas a cerrar (Fase 1, sección 1.1–1.4) y bitácora (1.5).
- Decisión SAGE: Plan A export manual default + Plan B explorar MCP en sesión.
- Decisión PDFs: Opción A (renderizar y leer visualmente) para v1.
- Pendiente: arrancar Test 2.1 cuando se cierren P1.2 y P1.4.
