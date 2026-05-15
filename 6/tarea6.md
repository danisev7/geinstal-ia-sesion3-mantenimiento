# Tarea 6 — Certificados de mantenimiento: carga masiva con firma (v1.0)

> Mi plan de trabajo para preparar la tarea 6 de la sesión 3 con Mantenimiento.
> Documento vivo: cada fase la ejecuto en un chat limpio del proyecto, valido con los archivos dummy de esta carpeta y refino aquí.
>
> **Versión 1.0** — Borrador inicial. Sigo el mismo patrón que en `tarea-miriam.md` y en las tareas de Estudios (`1/tarea1.md`, `6/tarea6.md`): prompts primero en chats limpios y empaquetado como skill al final si funciona. La duda original de Jordi es muy abierta — "exemple de càrrega massiva de dades. Signatures en informes" — así que reconstruyo un caso de uso plausible con dummies y dejo claros los puntos donde necesito que Jordi aporte material real para cerrarlo del todo.

---

## 0. Contexto

El departamento de Mantenimiento emite recurrentemente certificados de mantenimiento de instalaciones — climatización (RITE), gas, eléctrica (REBT), protección contra incendios, etc. Cada visita de un técnico genera un certificado para el cliente: cabecera de empresa, datos del cliente, datos de la instalación, operaciones realizadas, observaciones, próxima revisión y firma del técnico.

La queja que me trasladó Jordi: hacerlos uno a uno copiando datos de un Excel a una plantilla Word es lento, propenso a errores y especialmente pesado en campañas con 20–50 mantenimientos en una semana. La pregunta tal cual la dejó él:

> Exemple de càrrega massiva de dades. Signatures en informes.

Lo que pide es un **mail-merge documental** con dos giros respecto al mail-merge clásico de Word:

1. La tabla de operaciones del certificado tiene **N filas variables** por instalación (entre 4 y 8 operaciones típicamente). El mail-merge nativo de Word no resuelve bien una relación 1-a-muchos así.
2. La **firma del técnico aparece como imagen al final**, no como texto, y puede haber **varios técnicos firmando** distintos certificados del mismo lote (Joan Vilà firma los suyos, Marc Puig los suyos).

Esos dos giros son justo lo que justifica usar Claude + script en vez de mail-merge nativo: Claude entiende la relación 1-a-N y mete la imagen donde le diga.

### Material que tengo de Jordi a día de hoy

Cero. Sigue marcado como "pendiente de aportar" en `DUDAS-MANTENIMIENTO.md` § 6 — ni plantilla, ni Excel, ni firma reales. Para no llegar a la sesión con las manos vacías he montado **un caso dummy realista** que cubre los tres retos técnicos. Si Jordi aparece con su material el día de la sesión, sustituyo los dummies sin tocar el resto del flujo: tanto el prompt como la skill son agnósticos del contenido concreto.

### Lo que tengo en esta carpeta `6/`

| Archivo | Qué es | Cómo lo generé |
|---|---|---|
| `plantilla_certificado.docx` | Plantilla del Certificado de Mantenimiento Periódico de climatización (RITE). Lleva placeholders `{{cliente}}`, `{{n_instalacion}}`, etc., más dos marcadores especiales: `{{TABLA_OPERACIONES}}` y `{{IMAGEN_FIRMA}}`. | Dummy con `python-docx` (script `generar_plantilla.py` en `outputs/`). |
| `instalaciones.xlsx` | 8 instalaciones dummies (clientes, direcciones, técnicos, observaciones) en la hoja `Instalaciones` y 45 operaciones realizadas (relación 1-a-N por `n_certificado`) en la hoja `Operaciones`. | Dummy con `openpyxl` (script `generar_excel.py`). |
| `firma_tecnico.png` | Firma escaneada del técnico "Joan Vilà Serra" — PNG con fondo de papel y trazo manuscrito azul. 900×360 px. | Dummy con PIL (script `generar_firma.py`). |
| `ejemplo_certificado_muestra.pdf` | Certificado ya generado para la primera instalación (Hospital Clínic Maternitat) con el flujo de validación. Lo dejo como **referencia visual** del aspecto esperado. | Generado por `validar_flujo.py` al preparar la tarea. |

> **Por qué elegí climatización RITE como dummy.** Cubre los giros técnicos sin ambigüedad (operaciones variables, refrigerante, potencia, observaciones libres). El flujo es idéntico para gas, REBT o PCI — solo cambian cabeceras de tabla y normativa citada. Si Jordi aparece con una plantilla distinta, sustituyo solo `plantilla_certificado.docx`.

### Estructura de `instalaciones.xlsx`

**Hoja `Instalaciones`** (8 filas) — una columna por placeholder de la plantilla. Los nombres de columna del Excel coinciden literalmente con los placeholders sin las llaves, para que la lógica de la skill sea robusta a cambios:

```
n_certificado | fecha_certificado | cliente | cif_cliente |
direccion_instalacion | poblacion | contacto_cliente |
n_instalacion | tipo_instalacion | potencia_kw | refrigerante |
fecha_puesta_servicio | observaciones | proxima_revision |
tecnico_nombre | tecnico_carnet | firma_archivo
```

**Hoja `Operaciones`** (45 filas) — relación 1-a-N por `n_certificado`:

```
n_certificado | n_orden | operacion | resultado
```

El valor de `resultado` es `OK`, `OBSERVADO`, `SUSTITUIDA` o `INCIDENCIA` y se renderiza en color en el certificado (verde / naranja / naranja / rojo).

### Los tres retos técnicos que cubro con este dummy

1. **Mail-merge sobre `.docx` preservando estilo.** Tablas, fuentes, colores y márgenes tienen que quedar intactos — un `replace()` ingenuo rompe el estilo si los placeholders están partidos entre runs de OOXML. El script tiene que iterar los `<w:p>` y mantener el formato del primer run.
2. **Tabla de operaciones de longitud variable.** El marcador `{{TABLA_OPERACIONES}}` señala la posición debajo de la cabecera de la tabla; el script añade una fila por cada operación de la hoja `Operaciones` que case con el `n_certificado` actual.
3. **Imagen de firma al pie.** El marcador `{{IMAGEN_FIRMA}}` se sustituye por la imagen indicada en `firma_archivo`. Como puede haber dos técnicos en un lote, esa columna se respeta fila a fila — en el dummy todos firman con `firma_tecnico.png` para simplificar, pero la lógica ya está preparada para múltiples firmas.

---

## 1. Fases del trabajo

### Fase 1 — Cuatro preguntas que tengo que cerrar con Jordi

**Objetivo.** Antes de la sesión o al arrancarla, cerrar cuatro cosas con Jordi que condicionan el alcance de la skill final. Si no me responde alguna, levanto una hipótesis y sigo — la fase posterior funciona igual con el dummy.

**Estado.** ⏳ Pendiente. Esta sección la actualizo con las respuestas según las consiga.

#### 1.1 Plantilla real vs dummy

Lo que tengo que preguntarle: ¿cuántas plantillas de certificado distintas usáis en el departamento? (climatización, gas, REBT, PCI, otras). ¿Vamos con la plantilla genérica del dummy o me traes la tuya?

**Mi hipótesis:** probablemente hay **una plantilla por tipo de mantenimiento** y se elige según la instalación. La skill final debe aceptar la plantilla como input igual que acepta el Excel — la lógica de mail-merge es la misma sea cual sea la plantilla mientras siga la convención de placeholders.

**Plan dual:**
- Si Jordi me trae plantilla real → sustituyo `plantilla_certificado.docx` y reviso qué placeholders nuevos hacen falta.
- Si no → sigo con el dummy y dejo documentado en la skill cómo añadir/cambiar plantillas.

#### 1.2 Origen real del Excel masivo

Lo que tengo que preguntarle: hoy, ¿de dónde sale el listado de instalaciones a certificar? ¿Lo exporta el ERP (SAP/SAGE)? ¿Lo lleva el técnico en una hoja a mano? ¿Lo monta Mantenimiento desde el planning?

**Mi hipótesis:** lo más probable es que sea una **mezcla** — el ERP exporta clientes e instalaciones, pero observaciones y operaciones las añade el técnico a mano post-visita. El Excel input de la skill será el resultado de cruzar las dos fuentes.

**Pregunta abierta:** ¿hay un export estándar mensual del ERP del que pueda partir, o cada técnico monta el suyo? Esto cambia el alcance: si hay export estándar, la skill puede asumir esa estructura; si no, tiene que ser más flexible y aceptar el Excel con un mapeo declarativo de columnas.

#### 1.3 Firma — ¿una o varias?

Lo que tengo que preguntarle: ¿cuántos técnicos firman estos certificados? ¿La firma está ya digitalizada (PNG) o es siempre manual sobre papel impreso?

**Mi hipótesis:** entre 3 y 6 técnicos por departamento, cada uno con su firma escaneada como PNG. La skill guarda las firmas en `6/firmas/` con un nombre por técnico (`firma_joan_vila.png`, `firma_marc_puig.png`, etc.) y el Excel referencia la firma por nombre de archivo.

**Pregunta abierta importante:** ¿prefieren **firma digital con certificado X.509** (FNMT, idCAT) o **imagen escaneada**? La diferencia es legal — un PDF con firma criptográfica tiene validez jurídica plena, una imagen escaneada es una "presunción de firma" pero no es vinculante si la otra parte lo impugna. Para mantenimiento RITE habitualmente basta la imagen escaneada, pero administración pública o clientes grandes pueden pedir firma digital. Si Jordi necesita firma digital criptográfica, no es lo mismo que insertar una imagen — requiere un paso adicional con el certificado del firmante y no se puede automatizar sin tocar el certificado del técnico. En esta sesión cubro solo la ruta imagen escaneada; la digital la dejo documentada como mejora.

#### 1.4 Volumen y periodicidad

Lo que tengo que preguntarle: ¿cuántos certificados al mes emitís? ¿Es un goteo (1–2 por día) o llegan en lotes (50 al cerrar campaña)?

**Mi hipótesis:** lotes de 20–50 cada cierre de mes / cierre de campaña. Esto importa para decidir si la skill se invoca sobre el lote completo o instalación a instalación.

**Pregunta abierta:** si el volumen es alto, conviene también pensar en distribución — ¿quién manda los PDFs al cliente? ¿Mantenimiento, comercial, el propio técnico? La skill solo cubre la generación, no el envío, pero a Jordi le interesará saber dónde quedan los archivos.

#### 1.5 Bitácora de respuestas pendientes

> **Cómo voy a usar esto durante la sesión:**
>
> 1. Cuando Jordi conteste una pregunta, **sustituyo la respuesta hipotética** y quito la marca `[HIPÓTESIS]`.
> 2. Antes de lanzar cada prompt de las fases 2/3/4, **busco los placeholders `[REGLA P1.x]`** y los sustituyo por las respuestas.
> 3. Si al ir a lanzar un prompt me falta una respuesta, **paro y la pregunto** antes de seguir.
> 4. Al cerrar la sesión, las respuestas pasan a `reglas.md` dentro de la skill (Fase 5).

| # | Pregunta resumida | Respuesta | Aplicada en prompt |
|---|---|---|---|
| 1.1 | ¿Plantilla real o dummy? | `[HIPÓTESIS]` dummy — sustituible | Test 2.1 / 3.1 |
| 1.2 | Origen del Excel masivo | `[PENDIENTE]` — asumo Excel mixto ERP+técnico | Test 2.1 |
| 1.3 | Firma: imagen vs digital | `[HIPÓTESIS]` imagen PNG escaneada | Test 3.1 |
| 1.4 | Volumen mensual | `[PENDIENTE]` — asumo lotes 20–50/mes | Fase 5 |

---

### Fase 2 — Prompt v1: generar UN certificado de muestra

**Objetivo del Test 2.1.** Que Claude, dado la plantilla docx + el Excel + la firma, genere **un único certificado** correctamente rellenado para la primera instalación (Hospital Clínic Maternitat, `CMP-2026-0142`) y me devuelva el `.docx` y el `.pdf`. Empezar por uno solo me permite cazar los problemas de mail-merge (placeholders partidos, formato perdido, tabla, firma) antes de meterme en el batch.

**Estado.** ✅ Validado el 2026-05-14 en el chat `tarea 6M.1`. Sin iteraciones — el prompt funcionó al primer intento.

**Por qué empiezo con uno y no con los 8.** Si lanzo directamente el batch y algo falla, no puedo distinguir si el fallo es del mail-merge o de la iteración. Empezando con uno, los problemas que aparezcan son del mail-merge — los críticos. Una vez validado el caso unitario, el salto al batch es trivial.

#### 2.1 — Prompt inicial (Test 2.1)

```
Soy del departamento de Mantenimiento de GEINSTAL. Necesito generar
certificados de mantenimiento periódico de instalaciones de climatización
de forma automatizada. Esta carpeta contiene 3 archivos de entrada y un
ejemplo del aspecto esperado del output:

1) plantilla_certificado.docx → plantilla Word del certificado, con
   placeholders {{xxx}} donde van los datos variables. Hay dos marcadores
   especiales:
     - {{TABLA_OPERACIONES}} marca la posición DENTRO de la tabla de
       operaciones (que ya tiene cabecera), debajo de la cabecera. Hay que
       insertar una fila nueva en esa tabla por cada operación del Excel.
       Después borrar el párrafo del marcador.
     - {{IMAGEN_FIRMA}} marca dónde insertar la imagen de firma del técnico
       (al pie del bloque 5). Se sustituye el párrafo entero por la imagen.

2) instalaciones.xlsx → tiene 2 hojas:
     - "Instalaciones" → 8 filas, cabeceras en fila 1, una columna por cada
       placeholder de la plantilla (los nombres de columna coinciden
       literalmente con los placeholders sin las llaves).
     - "Operaciones" → 45 filas con columnas n_certificado, n_orden,
       operacion, resultado. Relación 1-a-N con Instalaciones por
       n_certificado.

3) firma_tecnico.png → firma escaneada del técnico, PNG con fondo de
   papel. Se inserta a 5cm de ancho. El nombre del archivo está en la
   columna firma_archivo de la hoja Instalaciones (en este lote todos
   firman con el mismo PNG pero la lógica debe leer la columna fila a fila).

4) ejemplo_certificado_muestra.pdf → cómo debe quedar el output final.
   Es exactamente el certificado de la primera instalación, ya generado
   en una validación previa. Úsalo solo como REFERENCIA VISUAL para
   ver qué aspecto debe tener tu output — no como plantilla ni como input.

TAREA — solo la primera instalación:

a) Lee la hoja "Instalaciones" y quédate con la PRIMERA fila de datos
   (Hospital Clínic Maternitat, n_certificado CMP-2026-0142).

b) Lee las operaciones de la hoja "Operaciones" cuya n_certificado coincida
   con CMP-2026-0142. Ordénalas por n_orden ascendente.

c) Carga plantilla_certificado.docx y sustituye TODOS los placeholders
   {{xxx}} por los valores correspondientes de la fila. Los placeholders
   están tanto en párrafos sueltos como dentro de celdas de tabla.
   Las fechas que vengan como datetime se formatean dd/mm/yyyy.

d) Para la tabla de operaciones: localiza la fila de cabecera ("#",
   "Operación realizada", "Resultado") y, debajo de ella, añade una fila
   nueva por cada operación. Después borra el párrafo del marcador
   {{TABLA_OPERACIONES}} y el párrafo de la nota explicativa que está
   debajo del marcador (ese párrafo empieza por "Nota: La skill insertará
   automáticamente"). El resultado del mantenimiento debe ir en color
   en la celda de "Resultado":
     - OK → verde oscuro (#2E7D32)
     - OBSERVADO o SUSTITUIDA → naranja (#EF6C00)
     - INCIDENCIA → rojo (#C62828)
   Y en negrita.

e) Para la firma: localiza el párrafo que contiene {{IMAGEN_FIRMA}} y
   sustituye el texto por la imagen del archivo indicado en la columna
   firma_archivo (firma_tecnico.png en este caso), insertada a 5cm de
   ancho. Borra también el párrafo de la nota explicativa que está
   debajo (empieza por "Nota: La skill sustituirá").

f) Guarda el resultado como
       "certificado-CMP-2026-0142-Hospital_Clinic_Maternitat.docx"
   en esta misma carpeta y conviértelo a PDF con el mismo nombre.

g) Devuélveme un log con:
     - número de placeholders sustituidos
     - número de filas añadidas a la tabla de operaciones
     - cualquier placeholder {{xxx}} que haya quedado sin sustituir
     - confirmación de que la imagen de firma se insertó
     - rutas finales del .docx y el .pdf

REGLAS DURAS:

- NO cambies estilos, fuentes, colores ni márgenes de la plantilla.
- NO inventes datos — si una celda del Excel está vacía, deja el
  placeholder vacío y márcalo en el log.
- Los placeholders pueden estar PARTIDOS entre varios runs de OOXML
  (los <w:r>); reconstruye el texto del párrafo antes de buscar el
  placeholder.
- Si el .docx generado no se puede convertir a PDF, devuelve el .docx
  y reporta el error de conversión — no inventes el PDF.
```

#### 2.2 — Cómo lo lanzo en la sesión

- Chat nuevo del proyecto `sesion3-mantenimiento`, nombre sugerido: `tarea 6.1 - certificado unitario`.
- Adjunto la carpeta `6/` completa (los 4 archivos).
- Pego el prompt de 2.1 sin tocar.
- Reviso el `.docx` y el `.pdf` generados contra el `ejemplo_certificado_muestra.pdf` que está en la carpeta — debería quedar prácticamente idéntico.

#### 2.3 — Iteraciones que espero

Cosas que es probable que fallen en el primer intento y cómo lo corrijo en el prompt:

- **Placeholders partidos entre runs.** Si Claude usa `python-docx` y hace `paragraph.text.replace()` sobre el texto agregado pero no reescribe bien los runs, se pierde el formato o el placeholder no se reemplaza. Solución: insistir en "reconstruye el párrafo manteniendo el formato del primer run y descartando el resto" — la misma técnica de `validar_flujo.py`.
- **Tabla de operaciones añadida en el sitio equivocado.** Si Claude no localiza la tabla correcta (la plantilla tiene 3), puede meter filas en la tabla de datos del cliente. Solución: precisar en el prompt "la tabla cuya cabecera contiene '#', 'Operación realizada', 'Resultado'".
- **Imagen de firma demasiado grande / mal posicionada.** Si Claude inserta la firma a tamaño natural (900px), aparece enorme. Decir explícitamente "5cm de ancho, manteniendo proporción".
- **Conversión a PDF rota por LibreOffice no disponible.** Claude debería probar `libreoffice --headless --convert-to pdf`. Si no lo tiene, usar `docx2pdf` o entregar solo el docx y avisar.
- **Acentos / caracteres especiales perdidos.** Si Claude escribe el docx sin UTF-8 puede romper "à", "í". Lo valido con la palabra "Vilà" del nombre del técnico — si sale "Vil�", encoding mal.

#### 2.4 — Criterio de cierre

Cierro el Test 2.1 cuando:

1. El `.docx` generado abre en LibreOffice / Word sin avisos y se ve idéntico al `ejemplo_certificado_muestra.pdf` (tipografía, colores, alineación, tabla, firma).
2. Las 7 operaciones del Hospital Clínic aparecen en la tabla con los colores correctos en la columna Resultado.
3. La firma aparece al pie del bloque 5 a 5cm.
4. No hay ningún `{{...}}` sin sustituir.
5. El PDF correspondiente también se genera.

---

### Fase 3 — Prompt v2: batch sobre las 8 instalaciones

**Objetivo del Test 3.1.** Una vez validado el caso unitario, repetir el flujo para las 8 instalaciones del Excel y obtener 8 pares `.docx` + `.pdf` en una subcarpeta `salida/`.

**Estado.** ✅ Validado el 2026-05-14 en el mismo chat `tarea 6M.1`, continuación del Test 2.1. Los 8 certificados quedaron generados en `salida/` con sus PDFs.

#### 3.1 — Prompt (continuación del chat de Fase 2)

```
Perfecto. Ahora aplica exactamente el mismo flujo a TODAS las 8
instalaciones de la hoja "Instalaciones" del Excel.

Para cada fila:

a) Repite los pasos a)–f) del prompt anterior, pero usando los datos de
   la fila correspondiente y las operaciones de "Operaciones" que casen
   por n_certificado.

b) El nombre de archivo para cada certificado debe ser:
       certificado-<n_certificado>-<cliente_simplificado>.docx
   y .pdf, donde <cliente_simplificado> es el nombre del cliente
   con espacios sustituidos por guion bajo y caracteres especiales
   eliminados (sin acentos, sin "·").

c) Mete TODOS los archivos generados en una subcarpeta nueva
   "6/salida/" (créala si no existe).

Al final devuélveme un log único con una línea por certificado:
   <n_certificado> | <cliente> | <técnico> | docx OK / FAIL | pdf OK / FAIL
y, si hay alguna instalación con problemas (placeholder sin sustituir,
operaciones no encontradas, firma no localizada, conversión PDF
fallida), lista las que requieren revisión a mano.

REGLAS DURAS adicionales:

- Si una instalación no tiene ninguna operación en la hoja "Operaciones"
  (la búsqueda por n_certificado da 0 filas), genera el certificado
  igual pero deja la tabla de operaciones vacía debajo de la cabecera
  y marca esa instalación en el log para revisión.
- Si la columna firma_archivo apunta a un PNG que no existe en la
  carpeta, NO falles el lote — genera el certificado sin firma, deja
  el bloque "Firma del técnico responsable:" tal cual con un hueco
  vacío, y márcalo en el log.
- No detengas el batch si una instalación falla — anótala en el log y
  sigue con la siguiente.
```

#### 3.2 — Iteraciones que espero

- **Tiempo de conversión a PDF.** LibreOffice tarda unos segundos por documento. Con 8 instalaciones es manejable (~30 s total), pero conviene mostrarle a Jordi cómo cambia con 50 — extrapolar a 4–5 minutos no es dramático.
- **Memoria del modelo si el lote es grande.** Si Jordi en producción tiene 50 instalaciones, conviene que la skill empaquete la generación por chunks de 10 o que el chat genere un script Python autosuficiente y lo ejecute en loop — la lógica es la misma, pero no me interesa meter las 50 plantillas en contexto a la vez.
- **Nombres de archivo con caracteres conflictivos.** Hospital Clínic Maternitat → tilde y espacios. Restaurant Can Manel → con apóstrofes en algunos casos. La normalización del nombre tiene que ser robusta — `unicodedata.normalize('NFKD')` + filtrado de no-alfanuméricos.

#### 3.3 — Criterio de cierre

- 8 pares docx+pdf en `salida/`.
- Los 8 PDFs abren sin avisos.
- El log lista las 8 instalaciones con docx OK / pdf OK.
- Spot-check de 2 instalaciones aleatorias (no la primera) muestra datos correctos vs el Excel.

---

### Fase 4 — Casos límite y endurecimiento del prompt

**Objetivo.** Antes de empaquetar como skill, probar 3 escenarios límite con variaciones del Excel para asegurarme de que el prompt no es solo válido para el caso feliz.

**Estado.** ⏳ Pendiente — opcional, lo dejo para si queda tiempo en la sesión o como deberes después.

#### Casos que quiero probar

1. **Una instalación sin operaciones.** Borrar todas las operaciones del `n_certificado` `CMP-2026-0148` en una copia del Excel y volver a lanzar. Esperado: el certificado se genera con tabla de operaciones vacía y aviso en el log.

2. **Una firma que no existe.** Cambiar la columna `firma_archivo` de una fila a `firma_inexistente.png` y volver a lanzar. Esperado: el certificado se genera sin imagen, hueco vacío, aviso en el log. NO falla el batch.

3. **Una instalación con observaciones muy largas.** Sustituir el campo `observaciones` por un texto de 400 caracteres con saltos de línea. Esperado: el texto se mete bien, el certificado se ajusta a una segunda página si hace falta sin reventar márgenes.

Cada caso límite que aparezca durante estas pruebas y no esté cubierto en el prompt original lo incorporo antes del empaquetado.

---

### Fase 5 — Empaquetado como skill `certificados-mantenimiento`

**Objetivo.** Convertir el prompt afinado en Fases 2–3 en una skill reutilizable con la misma estructura que `dividir-presupuesto-proveedores` o `certificacion-gim-plantilla`.

**Estado.** ⏳ Pendiente — la lanzo en chat limpio una vez los Tests 2.1 y 3.1 están validados (ya lo están).

#### 5.1 — Prompt de empaquetado

```
Ahora quiero empaquetar el flujo que acabamos de validar como skill
reutilizable `certificados-mantenimiento` para distribuirla al equipo
de Mantenimiento.

Materiales validados (los tienes ya en este chat):

  6/plantilla_certificado.docx        → plantilla con placeholders {{xxx}}
                                        y dos marcadores especiales
                                        {{TABLA_OPERACIONES}} y
                                        {{IMAGEN_FIRMA}}.
  6/instalaciones.xlsx                → hoja "Instalaciones" (1 fila por
                                        certificado, columnas = nombres
                                        de placeholders sin llaves) y
                                        hoja "Operaciones" (relación
                                        1-a-N por n_certificado).
  6/firma_tecnico.png                 → firma escaneada PNG (900×360).
  6/ejemplo_certificado_muestra.pdf   → aspecto esperado del output.
  6/salida/*.docx, *.pdf              → los 8 certificados que generamos
                                        en el Test 3.1.
  6/tarea6.md                         → el plan completo del trabajo,
                                        con el detalle del flujo. ÚSALO
                                        COMO FUENTE PRINCIPAL de qué
                                        tiene que hacer la skill.

TAREA — construir la skill y entregar el .skill empaquetado:

a) Crea la siguiente estructura dentro de una carpeta temporal de trabajo
   en outputs (NO la metas en 6/):

       certificados-mantenimiento/
         SKILL.md
         references/
           reglas_mail_merge.md
           convencion_excel.md
           gestion_firmas.md
         plantillas/
           certificado_climatizacion_rite.docx   ← copia de la dummy
         firmas/
           README.md                              ← convención de naming
           firma_tecnico.png                      ← la dummy (ejemplo)
         scripts/
           generar_certificados.py
           requirements.txt
         ejemplos/
           instalaciones.xlsx                     ← copia del dummy
           ejemplo_certificado_muestra.pdf        ← copia del dummy
           README.md                              ← cómo correr el ejemplo

b) Redacta SKILL.md. El frontmatter DEBE tener:

       name: certificados-mantenimiento
       description: una descripción rica con triggers en lenguaje natural
         tipo "actívala cuando el usuario hable de certificados de
         mantenimiento, mail-merge de certificados, generación masiva de
         certificados, certificados RITE/gas/REBT/PCI con firma; cuando
         adjunte un Excel de instalaciones y pida los certificados;
         cuando hable de campaña/cierre de mantenimiento y certificados",
         más una indicación de cuándo NO usarla (cuando piden factura,
         cuando piden firma digital criptográfica X.509 — esta skill
         solo cubre firma como imagen escaneada).

   El cuerpo de SKILL.md debe cubrir:

     1. Filosofía: respetar la plantilla del cliente (no reconstruirla,
        rellenar placeholders), cero invenciones (si el Excel no tiene
        el dato, no se rellena), un docx + un PDF por certificado, no
        parar el batch por una instalación con problema.

     2. Entradas que espera la skill:
        - Una plantilla .docx con placeholders {{xxx}} y los dos
          marcadores especiales {{TABLA_OPERACIONES}} (dentro de una
          tabla de 3 columnas: #, Operación, Resultado) y
          {{IMAGEN_FIRMA}} (en un párrafo suelto).
        - Un Excel con hoja "Instalaciones" (columnas = nombres de
          placeholders sin llaves) y hoja "Operaciones" (relación
          1-a-N por n_certificado, con columnas n_certificado,
          n_orden, operacion, resultado).
        - Una o varias firmas PNG en firmas/ con convención
          firma_<nombre>_<apellido>.png. La columna firma_archivo del
          Excel referencia el archivo a usar fila a fila — esto cubre
          el caso multi-técnico SIN cambiar el flujo (validado: Joan
          Vilà firma sus certificados, Marc Puig los suyos).

     3. Flujo de trabajo paso a paso (basado en lo que ya validamos):
        clasificar inputs → confirmar plantilla y firmas con el
        usuario → invocar scripts/generar_certificados.py con los tres
        argumentos (plantilla, excel, carpeta_firmas) → entregar al
        usuario la carpeta de salida + el log.

     4. Reglas de cálculo / mapping: la convención clave es que los
        nombres de columna del Excel coinciden literalmente con los
        placeholders sin llaves. Eso hace que añadir un placeholder
        nuevo a la plantilla = añadir la columna correspondiente al
        Excel, sin tocar la skill.

     5. Colores del resultado en la tabla de operaciones:
        OK → #2E7D32 (verde), OBSERVADO/SUSTITUIDA → #EF6C00 (naranja),
        INCIDENCIA → #C62828 (rojo). En negrita.

     6. Gestión de errores que NO deben parar el batch:
        - Placeholder sin valor en el Excel → se deja vacío, se loguea.
        - n_certificado sin operaciones en la hoja Operaciones →
          tabla vacía debajo de la cabecera, se loguea.
        - firma_archivo apunta a un PNG que no existe → certificado
          sin imagen, hueco vacío, se loguea.

     7. Errores comunes que el modelo debe evitar (placeholders
        partidos entre runs de OOXML, no inventar datos, normalización
        de nombres de archivo con `unicodedata.NFKD`, conservar
        encoding UTF-8 para acentos, no convertir a PDF si LibreOffice
        no está sino entregar solo docx con aviso).

     8. Cuándo NO usar la skill (factura, firma digital criptográfica,
        certificados que requieren OCA / firma de director técnico
        adicional — caso B multi-firma — porque la plantilla actual
        solo tiene un bloque de firma).

c) Redacta scripts/generar_certificados.py como un script Python
   autosuficiente con esta CLI:

       python3 generar_certificados.py \
         --plantilla <ruta.docx> \
         --excel <ruta.xlsx> \
         --firmas <carpeta_firmas> \
         --salida <carpeta_salida>

   El script:
   - Lee la hoja "Instalaciones" del Excel.
   - Para cada fila, busca sus operaciones en la hoja "Operaciones"
     por n_certificado.
   - Carga la plantilla, sustituye placeholders preservando runs
     (usa el método de reconstruir el texto del párrafo manteniendo
     formato del primer run; ESTO ES CRÍTICO — un replace() ingenuo
     rompe el estilo si el placeholder está partido entre runs).
   - Inserta filas en la tabla de operaciones (la identifica por su
     cabecera "#", "Operación realizada", "Resultado") y borra los
     dos párrafos del marcador {{TABLA_OPERACIONES}} y su nota.
   - Sustituye el párrafo de {{IMAGEN_FIRMA}} por la imagen
     <firmas>/<firma_archivo> insertada a 5cm de ancho, y borra el
     párrafo de su nota.
   - Guarda el .docx en <salida>/certificado-<n_cert>-<cliente>.docx
     con el cliente normalizado (sin acentos, sin "·", sin espacios).
   - Convierte a PDF con `libreoffice --headless --convert-to pdf`.
     Si LibreOffice no está disponible, entrega solo el .docx y
     marca el aviso en el log — no falla el lote.
   - Devuelve por stdout un log estructurado con una línea por
     certificado: n_certificado | cliente | técnico | docx OK/FAIL |
     pdf OK/FAIL/SKIP, y al final una sección con las instalaciones
     que requieren revisión a mano.

   El script NO debe parar el batch por una instalación con problema.
   Debe ser idempotente — si lo lanzas dos veces, machaca el output.

d) requirements.txt: python-docx, openpyxl, Pillow.

e) Redacta los 3 references/*.md cortos:
   - reglas_mail_merge.md: técnica de sustitución preservando runs
     con ejemplo de código de cómo NO hacerlo vs cómo SÍ.
   - convencion_excel.md: la regla "columna del Excel = nombre del
     placeholder sin llaves" y cómo añadir placeholders nuevos.
   - gestion_firmas.md: convención de naming de los PNG en firmas/,
     cómo se referencia por la columna firma_archivo del Excel,
     ejemplo del caso multi-técnico (Joan Vilà + Marc Puig en el
     mismo lote), y la nota de que la firma digital criptográfica
     X.509 NO está cubierta.

f) Redacta firmas/README.md y ejemplos/README.md cortos: el primero
   explica que cada técnico del departamento mete su firma escaneada
   ahí siguiendo la convención firma_<nombre>_<apellido>.png; el
   segundo explica cómo lanzar el ejemplo del Hospital Clínic con un
   comando concreto y comparar el output con
   ejemplo_certificado_muestra.pdf.

g) Empaqueta toda la carpeta como un único archivo
   `certificados-mantenimiento.skill` listo para distribuir.
   Verifica que el .skill no incluye archivos basura (.DS_Store,
   __pycache__, ~$lockfiles).

h) Prueba la skill empaquetada lanzando el script Python sobre el
   caso de ejemplo (ejemplos/instalaciones.xlsx + plantilla del
   directorio plantillas/ + firma de firmas/) y verifica que el
   output coincide en estructura con los certificados de 6/salida/
   que ya generamos en el Test 3.1. Si no coincide, ajusta el script
   y vuelve a probar.

i) Entrégame:
   - La ruta del .skill final.
   - Un resumen de lo que contiene (árbol).
   - El log de la prueba de validación de h).
   - Cualquier desviación respecto a 6/tarea6.md que hayas detectado
     mientras lo construías y que conviene refinar en la siguiente
     versión.

REGLAS DURAS:

- No metas la skill construida en 6/ — esa carpeta es del proyecto, no
  de la skill. Usa una carpeta temporal de outputs.
- El SKILL.md cubre los 8 puntos del cuerpo (filosofía, entradas, flujo
  paso a paso, mapping, colores, gestión de errores, errores a evitar,
  cuándo NO usarla) — no te saltes ninguno.
- El script Python tiene que ser autosuficiente — si openpyxl o
  python-docx no están instalados, debe intentar `pip install
  --break-system-packages` antes de fallar.
- Cero invenciones de datos en SKILL.md ni en el script: si una decisión
  no está cubierta en 6/tarea6.md, pregúntame antes de inventarla.
```

#### 5.2 — Cómo lo lanzo

- En el mismo chat `tarea 6M.1` donde ya pasaron los Tests 2.1 y 3.1 (la carpeta `6/` y los outputs en `6/salida/` ya están en contexto).
- Pego el prompt de 5.1 sin tocar.
- Verifico que el `.skill` final pasa la prueba de h) — los outputs deben coincidir con los de `6/salida/`.

#### 5.3 — Iteraciones que espero

- **Triggers de activación demasiado genéricos.** Si la `description` del frontmatter no incluye los términos que el equipo de Mantenimiento usa de verdad ("campaña", "cierre de mes", "certificado RITE", "lote de certificados"), la skill no se activará sola. Tras la primera versión conviene probarla con frases reales del equipo y refinar la description hasta que dispare bien.
- **Script demasiado acoplado a la plantilla dummy.** El script tiene que funcionar con cualquier plantilla que siga la convención de placeholders. Si Claude codifica algo específico de `certificado_climatizacion_rite.docx` (por ejemplo localizar la tabla por orden y no por su cabecera), hay que generalizarlo.
- **Falta de fallback a Word para conversión PDF.** Si Mantenimiento trabaja sobre Windows con Office instalado, `docx2pdf` puede ser más fiel que LibreOffice. Documentarlo como alternativa en `reglas_mail_merge.md` aunque el default sea LibreOffice.
- **Convención de firmas sin establecer.** Hasta que Jordi conteste P1.3, la convención `firma_<nombre>_<apellido>.png` es propuesta nuestra. Si el departamento ya tiene firmas escaneadas con otra nomenclatura, la skill debe absorberlas.

#### 5.4 — Criterio de cierre

Cierro la Fase 5 cuando:

1. `certificados-mantenimiento.skill` está empaquetado, sin basura dentro, y se puede arrastrar a Cowork e instalar.
2. El script lanzado en el directorio de ejemplos produce 8 certificados estructuralmente idénticos a los de `6/salida/` (mismas tablas, mismos colores, misma firma, mismos placeholders sustituidos).
3. Las descripciones de los triggers en SKILL.md disparan la skill con al menos 3 frases reales que el equipo de Mantenimiento podría escribir.
4. Probado el caso A multi-técnico: si cambio `firma_archivo` a `firma_marc_puig.png` en una fila del Excel y meto ese PNG en `firmas/`, el script lo respeta sin tocar nada más.

#### 5.5 — Frases de activación que deben disparar la skill

Las pongo aquí para validarlas en el Test 5.1:

- "Genérame los certificados de mantenimiento de este lote."
- "Hazme los certificados de las instalaciones del Excel adjunto."
- "Necesito 30 certificados RITE con firma — aquí tienes el listado."
- "Cierre de campaña: certificados de mantenimiento de mayo."
- "Tengo el Excel y la plantilla, sácame los PDFs firmados."

---

## 2. Pendiente de pedirle a Jordi antes de o durante la sesión

| Qué | A quién | Para qué |
|---|---|---|
| Plantilla(s) real(es) de certificado | Jordi | Sustituir el dummy en Fase 2. Si no llega, sigo con el dummy. |
| Excel real con un lote reciente | Jordi | Validar con caso real. Si no llega, sigo con `instalaciones.xlsx`. |
| Firmas PNG de los técnicos | Jordi | Validar el caso multi-técnico. Si no llegan, todos usan `firma_tecnico.png`. |
| Respuesta P1.3 — ¿firma digital o escaneada? | Jordi | Decidir si la skill cubre firma digital criptográfica o solo imagen. La sesión solo cubre imagen — la digital la dejo documentada como mejora. |
| Respuesta P1.4 — volumen mensual | Jordi | Dimensionar si la skill se invoca por lote o por instalación. |

Si Jordi llega sin nada, **la sesión funciona igual** con los archivos dummy.

---

## 3. Bitácora de iteraciones

> Aquí voy anotando, fase a fase, qué pruebo, qué falla y qué cambio.

| Fecha | Fase | Qué probé | Resultado | Cambios al plan |
|---|---|---|---|---|
| 2026-05-14 | Preparación | Diseño del dummy: plantilla docx con 17 placeholders + 2 marcadores especiales, Excel con 8 instalaciones y 45 operaciones, firma PNG generada con PIL. Validación end-to-end manual de un certificado completo (Hospital Clínic) con mail-merge, inserción de filas en la tabla de operaciones, imagen de firma y conversión a PDF. | ✅ El flujo funciona limpio. El PDF resultante es legible, las tablas mantienen estilo, la firma aparece al pie y los colores por estado se renderizan bien. | v1.0: prompts de Fase 2 y Fase 3 redactados con el conocimiento de los pasos exactos del script de validación. Decisión de empezar por uno y luego batch para aislar los errores de mail-merge. |
| 2026-05-14 | Fase 2 / Fase 3 | Lancé los prompts 2.1 (1 certificado, Hospital Clínic) y 3.1 (batch 8 certificados) en el chat `tarea 6M.1`. | ✅ Ambos pasaron al primer intento sin necesidad de iterar. Los 8 certificados quedaron en `6/salida/` con sus .docx y .pdf correctos. | Avanzo a Fase 5 (empaquetado). Anoto que el caso A multi-técnico (varios técnicos firmando certificados distintos del mismo lote) está cubierto sin tocar nada — la columna `firma_archivo` ya se lee fila a fila; solo hace falta meter los PNG con los nombres correctos en el Excel y en la carpeta. El caso B (varias firmas en el mismo certificado) NO está cubierto y queda como mejora posterior. |
| 2026-05-14 | Fase 5 | Redacté el prompt 5.1 de empaquetado autocontenido — sin referencia a skills externas que el equipo de Mantenimiento no conoce — describiendo en el propio prompt la estructura completa (frontmatter, 8 puntos del SKILL.md, scripts/, references/, ejemplos/) y el criterio de validación. El prompt entrega un `.skill` empaquetado y autoverificado contra los 8 certificados de `6/salida/` como baseline. | ⏳ Pendiente de lanzarlo en el mismo chat `tarea 6M.1`. | — |
