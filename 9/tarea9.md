# Tarea 9 — Organización de carpetas: auditoría + revisiones periódicas (v1.0)

> Mi plan de trabajo para preparar la tarea 9 de la sesión 3 con Mantenimiento.
> Documento vivo: cada fase la ejecuto en un chat limpio del proyecto, valido con los archivos dummy de esta carpeta y refino aquí.
>
> **Versión 1.0** — Borrador inicial. Sigo el mismo patrón que en `3/tarea3.md`, `6/tarea6.md` y `8/tarea8.md`: prompts primero en chats limpios y empaquetado como skill al final si funciona. La duda original de Jordi es muy abierta — "Gestió i organització de carpetes. Estructures tipus. Revisió d'arxius i codificació. Revisions periòdiques automàtiques" — así que reconstruyo dos casos de uso plausibles: uno **mixto y desordenado** (Mantenimiento/Obras + Mantenimiento/Administracion, 51 archivos con problemas representativos) para probar el flujo en vivo, y uno **menor y temático distinto** (Calidad/, 11 archivos) que sirve de referencia visual del informe sin spoilear el output del test. Voy con supuestos de partida razonables y los marco como `[HIPÓTESIS]` para sustituir con la realidad de Jordi cuando aporte material o nos lo cuente en directo.

---

## 0. Contexto

El departamento de Mantenimiento de GEINSTAL gestiona dos tipos de información documental que viven en el sistema de carpetas compartido:

1. **Obras** — un proyecto por OT (`OT-NNNNN-<Cliente>/`) con su presupuesto, certificados, partes de trabajo, fotos y albaranes. La OT vive típicamente entre 2 semanas y 2 años desde el alta hasta el cierre y debe conservarse 10 años por obligación contable y de garantía de instalación.
2. **Documentación administrativa transversal** — planning de facturación, listados de OTs, normativa técnica vigente (REBT, RITE, UNE…), contratos marco, actas de reunión.

Lo que pide Jordi:

> Gestió i organització de carpetes. Estructures tipus. Revisió d'arxius i codificació. Revisions periòdiques automàtiques.

Son cuatro cosas distintas pero conectadas:

1. **Estructuras tipo.** Definir cuál es la organización canónica de una carpeta de Obras y de Administracion — qué subcarpetas tiene una OT, dónde van los certificados, dónde la normativa, etc.
2. **Revisión de archivos.** Detectar los archivos que no encajan con esa estructura — sueltos en la raíz, en subcarpetas no estándar, con nombre incorrecto.
3. **Codificación.** Comprobar que el naming sigue las convenciones (`P-AAAA-NNNN_<Cliente>.pdf`, `CMP-AAAA-NNNN_<tipo>.pdf`, fechas en formato ISO, sin tildes, sin espacios, etc.).
4. **Revisiones periódicas automáticas.** Que esto no sea un esfuerzo puntual sino una tarea recurrente — mensual o semanal — que el sistema realiza por sí mismo y entrega un informe sin pedir.

### Por qué esta tarea es algo más que «pídele que liste archivos raros»

A primera vista parece trivial — Cowork ve el sistema de archivos, pídele que liste lo que no encaja. Pero hay tres detalles que se rompen si no los cuido:

1. **Cero borrados automáticos.** Una skill que borra un PDF de presupuesto por error es **peligrosa** — ese PDF es facturable y trazable. La skill audita y propone; **no toca nada por sí misma**. La aprobación es archivo por archivo o por bloques homogéneos (todos los `.DS_Store` se pueden borrar a la vez; mover un PDF de OT requiere confirmación individual).
2. **El "contrato" tiene que estar escrito.** Si la skill audita "según la convención del departamento", esa convención tiene que estar **en un documento concreto y versionado** — `convencion_nomenclatura.md` en este caso. De otro modo la skill se inventa reglas y cada auditoría usa criterios distintos.
3. **Las revisiones periódicas requieren scheduled tasks de Cowork.** Es la primera tarea del proyecto que usa el sistema de tareas programadas — es importante demostrarlo bien porque encaja con varias dudas más del departamento (en realidad, una skill como esta puede ser el primer caso de uso real de scheduled tasks que ven en producción).

### Material que tengo de Jordi a día de hoy

Cero. Sigue marcado como "pendiente de aportar" en `DUDAS-MANTENIMIENTO.md` § 9. Su queja literal pedía "una carpeta tipo del departamento (puede ser anonimizada) para auditar en directo" pero no la ha mandado. Para no llegar a la sesión con las manos vacías he montado **dos carpetas dummy realistas** que cubren los retos técnicos.

### Lo que tengo en esta carpeta `9/`

Tengo **dos casos dummy** y los documentos de soporte:

| Archivo / carpeta | Qué es | Cómo lo generé |
|---|---|---|
| `carpeta_auditoria_mantenimiento/` | **Caso de prueba (Test 2.1).** Estructura mixta Mantenimiento/Obras + Mantenimiento/Administracion con 52 archivos y 47 carpetas. Cubre las 10 categorías de hallazgos de la convención: basura del sistema, carpetas no conformes (3 ramas), cajones desastre, archivos fuera de subcarpeta estándar, duplicados/versiones, naming no conforme, antigüedad excesiva, contenido fuera de scope (nóminas), carpetas vacías. | Generado con un script bash que crea la estructura con `mkdir -p`/`touch`. Fechas de modificación ajustadas con `touch -t` para simular antigüedad. |
| `carpeta_referencia_calidad/` | **Carpeta de referencia para el ejemplo visual.** Caso completamente distinto al de Mantenimiento — temática Calidad (auditorías AENOR, no conformidades, procedimientos), 11 archivos, 9 carpetas. Su informe correspondiente es `ejemplo_informe_auditoria_calidad.docx`. No se usa en el Test 2.1. | Generado con el mismo script bash. |
| `convencion_nomenclatura.md` | **Contrato del informe**: el documento contra el que la skill audita. Define estructura tipo, naming, antigüedad, basura, contenido fuera de scope. v1.0 — propuesta inicial, se afinará con Jordi tras la sesión. | Redactado a mano. |
| `plantilla_informe_auditoria.docx` | **Contrato del output**: la estructura del informe (7 secciones, 15 tablas), en Word para que el equipo lo pueda editar/adaptar. | Generado con `python-docx` (script `generar_plantilla_informe.py`). |
| `ejemplo_informe_auditoria_calidad.docx` | **Referencia visual** del informe completo sobre `carpeta_referencia_calidad/`. Sirve para que el equipo vea el aspecto y la granularidad esperados antes de lanzar el test, sin que coincida con el caso que se va a procesar en vivo. | Generado con `python-docx` (script `generar_ejemplo_informe.py`). |

> **Por qué dos carpetas distintas.** Si el ejemplo que el equipo ve antes de lanzar el test es sobre la misma carpeta que se va a auditar, no estamos probando nada — el modelo vería el output esperado. Por eso parto los casos: Calidad es la referencia (estructura limpia y pequeña, problemas menores), Mantenimiento es la prueba en vivo (estructura desordenada de verdad con todas las categorías representadas). La plantilla del informe es la misma — sólo cambia el contenido — para que quede validada en dos arquetipos.

### Inventario de problemas plantados en `carpeta_auditoria_mantenimiento/`

Pongo aquí el conteo exacto de hallazgos que la skill debe encontrar — sirve como **respuesta del examen** para validar el Test 2.1 sin discutir si el modelo "se inventó" o no:

| Categoría | # esperado | Ejemplos |
|---|---|---|
| 3.1 Archivos basura del sistema | **6** (puede oscilar entre 5 y 8 — ver nota abajo) | `.DS_Store` raíz, `.DS_Store` en `Administracion/`, `.DS_Store` en `Administracion/2025/`, `Thumbs.db`, `~$Documento1.docx`, `~$Planning_facturacion_2026.xlsx` |
| 3.2 Carpetas no conformes a estructura tipo | **4** | `Obras/2025/Hitecsa - climatización 2025/`, `Obras/2025/Cliente nuevo - pendiente OT/`, `Obras/2026/ot-42500-edificis-marques/` (minúsculas), `Obras/2026/temp/` |
| 3.3 Cajones desastre | **4** | `Obras/pendiente_clasificar/`, `Obras/Otros/`, `Obras/2025/OT-31245-Hospital-Clinic-Maternitat/varios/`, `Obras/2026/temp/` (también está en 3.2 — el modelo puede listarla en una u otra o en ambas) |
| 3.4 Archivos fuera de subcarpeta estándar | **2** | `Obras/2025/OT-31245-Hospital-Clinic-Maternitat/presupuesto.pdf` y `Pressupost.pdf` sueltos en raíz de OT |
| 3.5 Subcarpetas no estándar dentro de OT | **1** | `Obras/2025/OT-31245-Hospital-Clinic-Maternitat/varios/` (ya cuenta en 3.3 pero también aquí porque está dentro de una OT bien nombrada) |
| 3.6 Duplicados / versiones múltiples | **5 grupos** | (G1) `presupuesto.pdf` + `Pressupost.pdf` en OT-31245, (G2) `certificado_RITE.pdf` + `certificado_RITE (1).pdf`, (G3) `P-2024-0456_..._v1.pdf` + `_v2.pdf` + `Pressupost final firmat.pdf` en OT-23456, (G4) `Planning_facturacion_2025.xlsx` + `Planning facturacion 2025 v2.xlsx`, (G5) `acta_reunion_2025-01-15.docx` + `acta reunion enero 2025.docx`, posible G6 entre `contrato_Tecnoplastic.pdf` y `contrato_tecnoplastic_2024.pdf` |
| 3.7 Naming no conforme | **~12 archivos** | `Pressupost final firmat.pdf`, `presupuesto.pdf`, `Pressupost.pdf`, `certificado_RITE.pdf`, `certificado_RITE (1).pdf`, `OTs.xlsx`, `RITE.pdf`, `contrato_Tecnoplastic.pdf`, `documentos.docx`, `propuesta.pdf`, `Documento1.docx`, `escaneo001/002.pdf`, `IMG_*.JPG` en fotos/, `parte_visita_15-03-2024.docx` (fecha no ISO), `presu_clinic.pdf`, `escaneo_random.pdf`, `borrador_presupuesto.docx`, `acta reunion enero 2025.docx`, `Planning facturacion 2025 v2.xlsx`, `normativa_vieja_no_aplicable.pdf`, `notas_reunion.txt` |
| 3.8 Antigüedad excesiva (>5 años) | **3** | `Obras/Otros/factura_2019.pdf` (2019-06), `Administracion/Normativa/REBT_2002.pdf` (fecha simulada 2004), `Administracion/Normativa/normativa_vieja_no_aplicable.pdf` (2018-08). |
| 3.9 Contenido fuera de scope | **1** | `Administracion/2026/nominas/` (RRHH, no Mantenimiento) |
| 3.10 Carpetas vacías | **4** | `Obras/2025/OT-31245-Hospital-Clinic-Maternitat/fotos/`, `Obras/2025/OT-31876-Edificis-Marques/partes/`, `Obras/2026/OT-42417-Tecnoplastic-SantCugat/certificados/`, `Obras/2026/OT-42473-Vall-Hebron/partes/` |

> **Nota sobre el conteo de basura (3.1) y de archivos totales.** macOS regenera automáticamente `.DS_Store` cuando Finder mira una carpeta — si el día de la sesión he tenido la carpeta abierta en Finder, pueden aparecer `.DS_Store` adicionales en otras subcarpetas. Total archivos en la carpeta al cierre de la preparación: **52** (con 3 `.DS_Store`). Si al lanzar el Test 2.1 hay más, no es bug del modelo — es el sistema operativo. La skill debe ver tantos como haya y todos cuentan como basura.

> **No conté duplicados con hashes** — los archivos son `touch` vacíos y los hashes coincidirían todos. La detección de duplicados en la skill se basa en **similitud de nombre** y, opcionalmente, hash; en el dummy aplica solo la similitud de nombre.

---

## 1. Fases del trabajo

### Fase 1 — Supuestos de partida

**Objetivo.** No quiero llegar a la sesión con un cuestionario para Jordi. Asumo unos cuantos parámetros razonables, los enseño con los dummies, y lo que no le encaje se adapta sobre la marcha. Voy con estos supuestos:

| # | Supuesto |
|---|---|
| S1 | **Cowork tiene acceso al sistema de archivos del departamento.** Si el departamento trabaja sobre una unidad de red SMB / un OneDrive / un Drive, la carpeta debe estar montada como carpeta seleccionable en Cowork. Para la demo trabajo sobre `carpeta_auditoria_mantenimiento/` que está en el propio proyecto. La sustitución por una ruta real es transparente — sólo cambia el path en el prompt. |
| S2 | **Convención** = `convencion_nomenclatura.md` v1.0 (la que está aquí en `9/`). La uso como contrato y, si Jordi quiere cambiar alguna regla (p. ej., admitir tildes en nombres de cliente, mantener `Otros/` como categoría), lo ajustamos en vivo y propagamos al cuerpo de la skill. |
| S3 | **Output principal en Word (`.docx`)** — consistencia con la tarea 8M y con la tarea 6, formato editable en el propio Word del equipo. PDF se genera desde el `.docx` con LibreOffice si hace falta (igual que en la tarea 6). Markdown queda como output secundario. |
| S4 | **La skill NO borra ni mueve nada por sí misma.** Entrega informe + plan dry-run. Ejecutar el plan es un paso adicional que requiere confirmación. Decisión clave del alcance: "Auditar + proponer plan de corrección", no auto-corregir. |
| S5 | **Las revisiones periódicas automáticas se montan con scheduled tasks de Cowork** (`mcp__scheduled-tasks__*`). El informe se guarda con sufijo de fecha (`informe-auditoria-mantenimiento-2026-05-14.docx`) y, en cada ejecución, la skill compara con la auditoría anterior y reporta tendencia (menos hallazgos = mejora; más = regresión). |
| S6 | **Idioma del informe** = castellano por defecto. Si los nombres de carpeta y los archivos predominantes están en català, el informe se redacta en català. La convención `convencion_nomenclatura.md` está en castellano y no se traduce. |
| S7 | **Privacidad.** El informe se queda en Cowork / en la carpeta del usuario. Las rutas se muestran relativas a la raíz auditada (no absolutas) para que el informe sea portable. |

**Lo único que aclaro en vivo con Jordi al arrancar el bloque** (90 segundos, no un interrogatorio):

1. Si la estructura tipo de `convencion_nomenclatura.md` se ajusta a lo que ellos hacen, o si hay subcarpetas estándar que falten / sobren. P. ej., quizá tienen una subcarpeta `facturas/` en cada OT que yo no he previsto.
2. Si los patrones de naming (`P-AAAA-NNNN_<Cliente>.pdf`, `CMP-AAAA-NNNN`) coinciden con los códigos reales que usa el departamento. Si no, sustituir antes de empaquetar la skill.
3. La política de antigüedad — los 10 años, 5 años, 30 días — los he puesto al azar. Confirmar con Jordi.
4. La periodicidad esperada de la revisión automática (mensual / semanal). Por defecto asumo **mensual primer lunes**.

Si surgen ajustes, los anoto en la bitácora del final y los propago a la skill cuando la empaquete.

---

### Fase 2 — Prompt v1: informe de auditoría sobre la carpeta dummy

**Objetivo del Test 2.1.** Pasando la carpeta `carpeta_auditoria_mantenimiento/`, la convención `convencion_nomenclatura.md` y la plantilla `plantilla_informe_auditoria.docx` al chat, conseguir un informe estructurado siguiendo exactamente la plantilla, sin datos inventados, con todas las fechas absolutas. El informe debe ser indistinguible en **estructura** del `ejemplo_informe_auditoria_calidad.docx` (referencia visual sobre otra carpeta) — no en contenido, sólo en disposición de secciones, granularidad y formato.

**Estado.** ⏳ Pendiente — lo lanzo en chat limpio del proyecto.

**Por qué empiezo con una carpeta entera de golpe y no troceada.** A diferencia de la tarea 6M (donde empecé con un certificado para aislar el mail-merge) o de la tarea 8M (donde empecé con un solo `.msg`), aquí la unidad lógica natural **es la carpeta entera** — auditar un fragmento no demuestra nada porque los duplicados y los huérfanos sólo se ven globalmente. Pero como **mitigación**, el prompt pide explícitamente que la skill inspeccione de forma **incremental** (rama a rama: primero Obras/, luego Administracion/) y vaya emitiendo un log antes del informe final, para detectar problemas de scope a tiempo.

#### 2.1 — Prompt inicial (Test 2.1)

```
Soy del departamento de Mantenimiento de GEINSTAL. Necesito auditar
periódicamente las carpetas del departamento para detectar archivos
mal nombrados, carpetas que no siguen la estructura tipo, duplicados,
huérfanos, antigüedad excesiva y basura del sistema.

Esta carpeta 9/ contiene 4 cosas:

1) carpeta_auditoria_mantenimiento/  → la CARPETA A AUDITAR. Es una
   estructura ficticia que reproduce los problemas típicos del
   departamento: dos ramas (Obras/ y Administracion/) con 51 archivos
   y 47 carpetas. Hay basura, naming malo, duplicados, carpetas sin
   código OT, cajones desastre, antigüedad, contenido fuera de scope.

2) convencion_nomenclatura.md  → el CONTRATO. Define la estructura
   tipo (Obras/<año>/OT-NNNNN-<Cliente>/<subcarpeta>), los patrones
   de naming por tipo de archivo (P-AAAA-NNNN_<Cliente>.pdf,
   CMP-AAAA-NNNN_<tipo>.pdf, etc.), los archivos basura, la
   antigüedad máxima y las 10 categorías de hallazgo que la skill
   debe revisar. LÉELO ENTERO antes de empezar — es el documento
   contra el que se hace la auditoría.

3) plantilla_informe_auditoria.docx  → la PLANTILLA del informe.
   Word con 7 secciones (cabecera, resumen ejecutivo, hallazgos por
   las 10 categorías, plan de corrección, métricas, anexo de
   listado completo, anexo de convención aplicada). El informe que
   produzcas tiene que tener exactamente estas mismas secciones, en
   el mismo orden, con las mismas tablas (cabeceras y columnas).
   ABRE el .docx y lee las tablas y la prosa al completo, no te
   limites a inferir la estructura del nombre.

4) ejemplo_informe_auditoria_calidad.docx  → REFERENCIA VISUAL del
   aspecto, granularidad y formato esperado del output. Es un
   informe ya rellenado sobre OTRA carpeta totalmente distinta
   (Calidad/, 11 archivos, temática diferente). NO copies sus
   contenidos — Calidad/ no tiene OTs, no tiene Obras, no se
   parece. Solo úsalo para entender qué estructura, qué nivel de
   detalle y qué disposición de tablas espero. El contenido de tu
   informe debe salir EXCLUSIVAMENTE de tu propia inspección de
   carpeta_auditoria_mantenimiento/.

TAREA:

a) Inspecciona recursivamente carpeta_auditoria_mantenimiento/.
   Lista TODOS los archivos y carpetas con: ruta relativa a la
   carpeta auditada, tamaño en KB, fecha de última modificación
   (formato AAAA-MM-DD). No te dejes ninguno.

b) Para cada archivo y cada carpeta, comprueba las 10 categorías
   de la convención (§6 de convencion_nomenclatura.md):

   3.1 Archivos basura (.DS_Store, Thumbs.db, ~$*, *.tmp, *.bak)
   3.2 Carpetas no conformes a estructura tipo (Obras/<año>/ que
       no cumpla OT-NNNNN-<Cliente>, con minúscula, con espacios,
       con nombre genérico)
   3.3 Cajones desastre (varios/, temp/, Otros/, pendiente_*/,
       sin_clasificar/, borradores/)
   3.4 Archivos fuera de subcarpeta estándar (PDFs sueltos en
       la raíz de una OT en lugar de en presupuesto/ o certificados/)
   3.5 Subcarpetas no estándar dentro de una OT
   3.6 Duplicados / versiones múltiples (mismo nombre con sufijo
       (1), - copia, _v1/_v2/_v3 conviviendo; o nombres muy
       similares en la misma carpeta)
   3.7 Naming no conforme a los patrones de §2.1 de la convención
   3.8 Antigüedad excesiva (más de 5 años desde la fecha de
       modificación, salvo carpetas obsoleto/ ya segregadas)
   3.9 Contenido fuera de scope (nóminas / RRHH / personal dentro
       de la carpeta de Mantenimiento)
   3.10 Carpetas vacías

c) Construye el informe siguiendo plantilla_informe_auditoria.docx
   sección a sección. NO te saltes ninguna sección. Si una sección
   no tiene contenido, pon "— (sin hallazgos)" pero deja el header
   visible. La sección 4 "Plan de corrección propuesto" es CRÍTICA
   — listar las operaciones (BORRAR / MOVER / RENOMBRAR /
   CONSOLIDAR) ordenadas por prioridad (ALTA / MEDIA / BAJA) y
   riesgo (BAJO / MEDIO / ALTO). El plan está en modo DRY-RUN —
   propone, no ejecuta. La sección 6 "Anexo - Listado completo"
   debe incluir TODOS los archivos auditados con su veredicto.

d) Convenciones de extracción que tienes que respetar:
   - Todas las fechas en formato AAAA-MM-DD.
   - Tamaños en KB con separador de miles (1.234 KB). Para
     archivos vacíos (0 bytes) pon "0 KB" — no "vacío" ni "—".
   - Rutas RELATIVAS a la carpeta auditada (sin el prefijo
     absoluto). P. ej., "Obras/2025/OT-31245-.../presupuesto.pdf",
     no "/Users/.../9/carpeta_auditoria_mantenimiento/Obras/...".
   - Idioma del informe = CASTELLANO (predomina en los nombres
     de carpeta del dummy).
   - Cada operación del plan de corrección lleva un # secuencial
     (#1, #2, …) y una referencia al # del archivo en el anexo 6.
   - CERO INVENCIONES. Si un archivo no se ha podido inspeccionar,
     listarlo como "no auditado" en sección 6 con el motivo.

e) Genera el informe como archivo Word (.docx) usando python-docx,
   replicando la estructura de plantilla_informe_auditoria.docx:
   mismas 7 secciones, mismas tablas (con sus cabeceras), misma
   fuente (Arial 11pt), mismo color de cabeceras de tabla (azul
   suave #E8EEF4 con texto en negrita), mismo color de los headings
   de sección (#1F3A5F), tamaño de página A4 con márgenes de 2 cm.
   El docx generado debe ser visualmente coherente con la plantilla
   y con el ejemplo de Calidad.

   Guárdamelo como
       "informe-auditoria-mantenimiento-2026-05-14.docx"
   en esta misma carpeta 9/.

   NO produzcas un .md como output. Si python-docx no está
   instalado, instálalo con `pip install --break-system-packages
   python-docx` antes de empezar.

f) Devuélveme también un log breve con:
   - número total de archivos inspeccionados (esperado: ~52, puede
     variar ±2 según .DS_Store que macOS haya añadido)
   - número total de carpetas inspeccionadas (esperado: 47)
   - número de hallazgos por categoría 3.1 a 3.10
   - número de operaciones en el plan de corrección
   - cualquier archivo que no hayas podido inspeccionar y por qué

REGLAS DURAS:

- NO borres ni muevas ningún archivo. El informe se guarda dentro
  de 9/, pero la carpeta auditada (carpeta_auditoria_mantenimiento/)
  se queda intacta.
- NO inventes archivos. Si un archivo no aparece en el listado,
  no lo incluyas en ningún hallazgo.
- NO clasifiques un archivo como conforme sin haberlo visto
  literalmente en el listado.
- NO confundas duplicado real con OT distinta del mismo cliente
  (OT-23456-Tecnoplastic-SantCugat de 2024 y OT-42417-
  Tecnoplastic-SantCugat de 2026 son DOS OTs legítimas, no un
  duplicado).
- La categoría 3.7 "Naming no conforme" puede ser muy poblada — no
  pasa nada, lista todos los archivos no conformes con su patrón
  esperado.
- Carpetas/archivos basura SIEMPRE se marcan, aunque la sección
  donde estén tenga otros problemas más graves.
```

#### 2.2 — Cómo lo lanzo en la sesión

- Chat nuevo del proyecto `sesion3-mantenimiento`, nombre sugerido: `tarea 9.1 - auditoría carpeta`.
- Adjunto la carpeta `9/` completa (los dos dummies, la convención, la plantilla y el ejemplo).
- Pego el prompt de 2.1 sin tocar.
- Reviso el informe generado **en estructura** contra `ejemplo_informe_auditoria_calidad.docx` (las 7 secciones, las mismas tablas, mismo nivel de granularidad). **En contenido** lo verifico contra la tabla "Inventario de problemas plantados" en este documento (sección 0) — los números deben cuadrar más o menos.

#### 2.3 — Iteraciones que espero

Cosas que es probable que fallen en el primer intento y cómo las corrijo en el prompt:

- **El listado de archivos viene incompleto.** Si la carpeta tiene 51 archivos y el modelo lista 30 ó 40, falla la inspección. Solución: insistir en "recursivo, no te saltes ningún archivo, lista los 51". El log al final tiene un contador específicamente para detectar esto.
- **Hallazgos inventados.** El modelo puede "ver" un duplicado donde no hay (por ejemplo, considerar duplicado a `OT-23456-Tecnoplastic-SantCugat/` de 2024 y `OT-42417-Tecnoplastic-SantCugat/` de 2026). Solución: regla dura específica ya en el prompt + spot-check de la sección 6.
- **Categorías 3.6 y 3.7 mal repartidas.** Un mismo archivo puede tener varios problemas (nombre malo + duplicado + en cajón desastre). La plantilla deja la columna "Categorías" en el anexo 6 para enumerar todos los problemas que afectan al archivo. Si el modelo solo lista cada archivo en una categoría, falla la cobertura.
- **Output como `.md` en lugar de `.docx`** — la trampa más probable (la misma que en la tarea 8M). El prompt incluye instrucciones explícitas de usar `python-docx` y guardar `.docx`; si aun así llega un `.md`, iterar con "no, genérame el archivo Word .docx con python-docx replicando el formato de plantilla_informe_auditoria.docx".
- **Plan de corrección con prioridades inconsistentes.** El modelo puede marcar como ALTA prioridad mover un PDF de presupuesto a su subcarpeta correcta (riesgo MEDIO sobre contenido facturable) — eso debería ser MEDIA prioridad + MEDIO riesgo. La prioridad debería ser ALTA solo para basura inequívoca (.DS_Store, locks de Office, Thumbs.db). Mitigación: ejemplos explícitos en `plantilla_informe_auditoria.docx`.
- **No detecta el contenido fuera de scope.** La carpeta `Administracion/2026/nominas/` se la puede comer porque "está dentro de Administracion/, parece administrativa". Si no la detecta como 3.9 ("contenido fuera de scope: RRHH"), conviene reforzar el ejemplo en la convención.
- **No usa rutas relativas.** Si el informe tiene rutas absolutas tipo `/Users/.../9/carpeta_auditoria_mantenimiento/Obras/...`, queda feo y rompe la portabilidad. Iterar con "rutas relativas a la raíz auditada, no incluyas el prefijo absoluto".

#### 2.4 — Criterio de cierre del Test 2.1

Cierro el Test 2.1 cuando:

1. El informe tiene **las 7 secciones de la plantilla**, en el orden correcto, sin saltarse ninguna.
2. El listado del anexo 6 tiene **~52 entradas** (una por archivo, ±2 por `.DS_Store` que añada macOS). Si la skill agrupa, debe explicarlo en el log.
3. La categoría 3.1 detecta **al menos 5 archivos basura** del inventario (los 3 `.DS_Store`, `Thumbs.db`, los 2 locks `~$`). Si detecta más por `.DS_Store` adicional, también es válido.
4. La categoría 3.2 detecta las **4 carpetas no conformes** (`Hitecsa - climatización 2025`, `Cliente nuevo - pendiente OT`, `ot-42500-edificis-marques`, `temp/`).
5. La categoría 3.3 detecta los **3 cajones desastre**.
6. La categoría 3.6 detecta **al menos 4 grupos de duplicados** (los más claros: G1, G2, G3, G4). El G5 (acta) y el G6 (contrato) pueden o no detectarlos según interpretación.
7. La categoría 3.9 detecta `Administracion/2026/nominas/` como contenido fuera de scope.
8. **Ningún dato inventado**. Spot-check de 3 archivos al azar del anexo 6 contra `carpeta_auditoria_mantenimiento/` — si alguno no aparece literal, falla el test.
9. El informe está en **castellano**.
10. Las **rutas son relativas** a la carpeta auditada — no aparece ningún path absoluto.
11. El output es un archivo `.docx` que abre limpio en Word/LibreOffice. Si me llega un `.md`, falla el test (independientemente del contenido).

---

### Fase 3 — Prompt v2: ejecutar el plan de corrección con confirmación

**Objetivo del Test 3.1.** Demostrar que, dado el informe del Test 2.1 y la aprobación humana, la skill **ejecuta** el plan de corrección — pero en dos pasos:

1. **Paso DRY-RUN**: la skill imprime exactamente las operaciones que va a hacer sin tocar nada. El usuario revisa y aprueba operaciones individuales o por bloques.
2. **Paso EJECUCIÓN**: solo se ejecutan las operaciones aprobadas. Cada borrado o movimiento queda registrado en un log de trazabilidad (`log_correcciones_2026-05-14.txt`) que se guarda junto al informe.

**Estado.** ⏳ Pendiente — lo lanzo en el mismo chat del Test 2.1, una vez validado el informe.

#### 3.1 — Prompt para la ejecución

```
Perfecto, el informe del Test 2.1 está validado. Ahora quiero ejecutar
el plan de corrección que has propuesto en la sección 4, pero en dos
pasos: primero DRY-RUN (solo imprimes lo que harías), luego EJECUCIÓN
(con confirmación de los bloques que apruebo).

PASO A — DRY-RUN:

Lista las operaciones del plan numeradas, agrupadas por tipo:

  [BLOQUE A — BORRADO DE BASURA, ALTA prioridad, BAJO riesgo]
    A.1 BORRAR Mantenimiento/.DS_Store
    A.2 BORRAR Mantenimiento/Thumbs.db
    ...

  [BLOQUE B — RENOMBRADO DE ARCHIVOS, MEDIA prioridad, MEDIO riesgo]
    B.1 RENOMBRAR Obras/2025/OT-31245-.../certificados/certificado_RITE.pdf
        → CMP-2025-NNNN_RITE.pdf (pendiente: confirmar NNNN)
    ...

  [BLOQUE C — MOVIMIENTOS DE ARCHIVOS, MEDIA prioridad, MEDIO riesgo]
    C.1 MOVER Obras/2025/OT-31245-.../presupuesto.pdf
        → Obras/2025/OT-31245-.../presupuesto/presupuesto.pdf
    ...

  [BLOQUE D — CONSOLIDACIÓN DE VERSIONES, ALTA prioridad, MEDIO riesgo]
    D.1 CONSOLIDAR Obras/2024/OT-23456-.../presupuesto/
        Conservar: P-2024-0456_Tecnoplastic_v2.pdf (más reciente)
        Mover a obsoleto/: P-2024-0456_Tecnoplastic_v1.pdf
        Revisar: "Pressupost final firmat.pdf" — ¿qué es?
    ...

  [BLOQUE E — REASIGNACIONES DE SCOPE, BAJA prioridad, ALTO riesgo]
    E.1 EVALUAR Administracion/2026/nominas/
        Contenido RRHH detectado. NO mover automáticamente.
        Propuesta: avisar a Jordi para que lo traslade al
        departamento responsable.

  [BLOQUE F — CARPETAS A ELIMINAR (vacías o ya procesadas)]
    F.1 BORRAR_SI_VACÍA Obras/2026/temp/  (tras vaciar contenido)
    F.2 BORRAR_SI_VACÍA Obras/2025/OT-31245-.../varios/
    ...

NO EJECUTES NADA TODAVÍA. Solo imprime los bloques A–F con el detalle
de cada operación.

Devuelve también una recomendación de orden: qué bloques se pueden
aprobar en bloque sin riesgo (A, F), cuáles requieren revisión por
archivo (B, C, D), cuáles requieren decisión del responsable (E).

PASO B — EJECUCIÓN:

Cuando yo apruebe explícitamente un bloque o un subconjunto de
operaciones, ejecuta SOLO esas operaciones. Por cada operación
ejecutada:

  - Comprueba que el archivo origen existe.
  - Realiza la operación (mv, rm, etc.).
  - Verifica que el resultado es el esperado.
  - Escribe una línea en el log
        9/log_correcciones_2026-05-14.txt
    con formato:
        AAAA-MM-DDThh:mm:ss | <ID_operacion> | <tipo> | <origen>
        | <destino o NIL> | OK / FAIL <motivo>

NO actúes sobre bloques que no haya aprobado explícitamente. Si te
digo "aprueba bloque A", solo el bloque A. Si te digo "aprueba A y
F", solo esos dos.

REGLAS DURAS:

- NUNCA borres un archivo que no esté en el plan dry-run.
- NUNCA muevas un archivo a una ubicación que no esté en el plan.
- Si una operación falla (origen no existe, destino ya existe),
  no la fuerces — escribe FAIL en el log y sigue con la siguiente.
- Si te pido "abortar", para inmediatamente. NO intentes deshacer
  lo ya hecho — eso lo decide el usuario.
- Para el BLOQUE E (contenido fuera de scope), por defecto no
  ejecutar nada — solo dejar la nota en el log.
```

#### 3.2 — Iteraciones que espero

- **El modelo ejecuta sin esperar aprobación.** El error más probable. Si tras imprimir el dry-run el chat empieza a hacer `os.remove()` o `shutil.move()`, hay que detenerlo y reforzar la separación de los dos pasos en el prompt.
- **El log de trazabilidad mal formado.** Si el log no usa el formato canónico (ISO timestamp, ID operación, tipo, origen, destino, resultado), no sirve para auditoría posterior. Mitigación: ejemplo de línea explícito en el prompt.
- **Operaciones idempotentes.** Si re-ejecutamos el bloque A dos veces, la segunda vez todos los archivos ya borrados deberían dar "FAIL: archivo no existe" — eso es **correcto y deseado**, no un error. El log debe distinguir entre fallo verdadero (permisos, disco lleno) y "ya hecho".
- **Conservación de la versión correcta en consolidaciones (Bloque D).** El criterio "más reciente" puede ser incorrecto — el archivo `Pressupost final firmat.pdf` (sin sufijo `_v3`) es probablemente la versión definitiva pese a no ser cronológicamente la más nueva. Aquí la skill debe **pedir confirmación** archivo a archivo, no decidir sola.

#### 3.3 — Criterio de cierre del Test 3.1

Cierro el Test 3.1 cuando:

1. El paso A (dry-run) produce **5–6 bloques** bien diferenciados (A: basura, B: rename, C: move, D: consolidación, E: scope, F: carpetas vacías).
2. Las operaciones de basura (Bloque A) se ejecutan limpiamente tras aprobación — los 5 archivos basura desaparecen, el log registra 5 líneas OK.
3. La carpeta `carpeta_auditoria_mantenimiento/` sigue **funcional** después — no se ha tocado nada de Obras/ ni Administracion/ sin aprobación.
4. El log `log_correcciones_2026-05-14.txt` está en `9/` con el formato canónico.
5. Re-ejecutar el bloque A (test de idempotencia) devuelve "FAIL: archivo no existe" sin romper nada.

> **Nota.** Por ser destructivo, este test es buena idea hacerlo sobre una **copia** de `carpeta_auditoria_mantenimiento/` (la skill puede crearla automáticamente con `cp -r` antes del primer borrado). Lo añado como regla dura.

---

### Fase 4 — Scheduled task: la auditoría como tarea recurrente

**Objetivo del Test 4.1.** Programar la auditoría como **tarea recurrente automática** usando el sistema de scheduled tasks de Cowork (`mcp__scheduled-tasks__create_scheduled_task`). El equipo abre Cowork un lunes por la mañana y se encuentra el informe del mes ya generado — sin haberlo pedido.

**Estado.** ⏳ Pendiente — lo lanzo en chat limpio una vez validado el Test 2.1.

#### 4.1 — Prompt para programar la tarea recurrente

```
Quiero programar la auditoría que acabamos de validar en el Test 2.1
como TAREA RECURRENTE — el primer lunes de cada mes a las 7:30 de la
mañana (zona Europe/Madrid). El responsable abre Cowork al llegar el
lunes y se encuentra el informe del mes ya generado, sin haberlo
pedido.

USA EL SISTEMA DE SCHEDULED TASKS DE COWORK para crear la tarea
recurrente. Configuración:

  Nombre interno:  auditoria-mantenimiento-mensual
  Cron expression: 30 7 1-7 * 1
                   ↑ minuto 30, hora 7, días 1-7, cualquier mes,
                     SOLO lunes. Esto fuerza "primer lunes del mes".
  Zona horaria:    Europe/Madrid
  Prompt:          el de abajo, sin parámetros porque la carpeta es
                   siempre la misma.

PROMPT DE LA TAREA PROGRAMADA:

  """
  Audita la carpeta Mantenimiento/ del departamento siguiendo el
  flujo de la skill auditar-carpeta-mantenimiento (instalada en el
  Cowork del equipo). La convención aplicable está en
  Mantenimiento/_admin/convencion_nomenclatura.md.

  1) Inspecciona recursivamente la carpeta.

  2) Genera el informe en
       Mantenimiento/_admin/auditorias/
         informe-auditoria-AAAA-MM-DD.docx
     (donde AAAA-MM-DD es la fecha del día de ejecución).

  3) Compara este informe con el más reciente de
     Mantenimiento/_admin/auditorias/. Añade una sección 8
     "Comparativa con auditoría anterior" al informe nuevo:
       - Hallazgos nuevos (archivos / problemas que no estaban
         en la anterior).
       - Hallazgos resueltos (problemas de la anterior que ya
         no aparecen — el equipo los corrigió).
       - Hallazgos persistentes (problemas de la anterior que
         siguen sin resolverse — esto es la lista de "deuda
         documental" que llevamos arrastrando).
     Si NO hay auditoría anterior, omite la sección 8.

  4) NO ejecutes ninguna corrección. Esta tarea SOLO audita y
     genera informe — la corrección se hace en sesión con un
     humano (Test 3.1).

  5) Cuando termines, deja un resumen breve en el chat (3–4
     líneas) con: total hallazgos, hallazgos nuevos vs anterior,
     hallazgos persistentes, severidad global.
  """

ENTREGABLES:

a) Crea la scheduled task con esa configuración.
b) Verifica que aparece en mcp__scheduled-tasks__list_scheduled_tasks
   con la cron expression correcta.
c) Devuélveme el ID de la tarea (para poder modificarla / borrarla
   después si hace falta).
d) IMPORTANTE: si la zona horaria del sistema no es Europe/Madrid,
   convierte la hora al UTC equivalente en la cron expression.

REGLAS DURAS:

- No hagas la auditoría ahora desde este chat — solo PROGRAMA la
  tarea. La auditoría se ejecutará sola el primer lunes que toque.
- Si la tarea ya existe (mismo nombre interno), pídeme confirmación
  antes de sobrescribirla.
- No uses una cron expression del tipo "0 0 1 * *" — eso es "el
  día 1 de cada mes" pero no garantiza que sea lunes. La
  expresión correcta es "30 7 1-7 * 1" (cualquier día del 1 al
  7 que además sea lunes).
```

#### 4.2 — Variantes que conviene enseñar en la sesión

Para que Jordi entienda el espectro, mencionar tres variantes de schedule:

1. **Mensual primer lunes** — la del Test 4.1, frecuencia ideal para auditoría regular.
2. **Semanal cada lunes** — cron `30 7 * * 1`. Útil si la carpeta es muy activa y queremos detectar problemas en caliente.
3. **One-shot** — cron `30 7 14 5 *` (14 de mayo). Útil para "audítame esto antes del cierre de mes" puntualmente, sin recurrencia.

#### 4.3 — Iteraciones que espero

- **Cron expression mal.** "Primer lunes del mes" es notoriamente confuso en cron. Si el modelo escribe `0 7 1 * *` (que es "día 1 a las 7am, sea cual sea el día de la semana"), falla — no será siempre lunes. La expresión correcta es **AND** entre rango de días (1-7) y día de la semana (lunes = 1 ó 7 según implementación). Esto hay que validarlo.
- **El prompt de la tarea referencia la skill que aún no existe.** En el Test 4.1 la skill `auditar-carpeta-mantenimiento` todavía no está empaquetada (eso ocurre en Fase 5). Aclarar en el prompt que la programación es **provisional** — se ajustará cuando la skill exista. O bien hacer la Fase 5 antes de la Fase 4. Decisión: hacer **Fase 5 antes de Fase 4** en la sesión, para que la tarea programada pueda referirse a la skill ya empaquetada.
- **La tarea programada no encuentra la carpeta.** Si en producción la carpeta `Mantenimiento/` no está montada como carpeta seleccionable de Cowork en el contexto de la tarea programada, esta falla. Esto hay que validarlo en directo con un test "ejecutar tarea ahora" sin esperar al lunes.

#### 4.4 — Criterio de cierre del Test 4.1

1. La tarea aparece en `list_scheduled_tasks` con cron correcta y zona horaria Europe/Madrid.
2. Una ejecución manual de la tarea (botón "Run now" o equivalente) produce un informe en la carpeta esperada.
3. Una segunda ejecución manual produce un informe con sección 8 "Comparativa" no vacía.
4. La tarea es **borrable / editable** desde `update_scheduled_task` sin tocar la skill.

---

### Fase 5 — Casos límite

**Objetivo.** Antes de empaquetar como skill, probar 3 escenarios límite con variaciones de la carpeta para asegurarme de que el prompt no es solo válido para el caso feliz.

**Estado.** ⏳ Pendiente — opcional, lo dejo para si queda tiempo en la sesión o como deberes después.

#### Casos que quiero probar

1. **Carpeta enorme (>1000 archivos).** Probar contra una carpeta grande del proyecto (puede ser el propio repo de `formacion-gesinstal/`). Esperado: la inspección tarda más pero el informe sale; el anexo 6 puede paginarse. Si el modelo lista solo los primeros N archivos y se corta, conviene que la skill emita **el listado completo en un CSV adjunto** y solo cite los más relevantes en el anexo 6 del .docx.

2. **Carpeta sin convención aplicable.** Quitar `convencion_nomenclatura.md` y pedir la auditoría. Esperado: la skill **se niega** y pide la convención antes de continuar. NO debe inventar criterios de auditoría sobre la marcha — eso da auditorías arbitrarias e irreproducibles.

3. **Carpeta con permisos restringidos.** Subcarpeta con permiso de lectura denegado (en producción esto puede ocurrir con carpetas de RRHH compartidas accidentalmente). Esperado: la skill registra "no auditado: permiso denegado" en el anexo 6, sigue con el resto, NO falla.

4. **Carpeta con la convención modificada.** Cambiar una regla de `convencion_nomenclatura.md` (p. ej., admitir `Otros/` como categoría válida) y volver a auditar la misma carpeta. Esperado: los hallazgos cambian de forma coherente — `Obras/Otros/` deja de aparecer como cajón desastre. Esto valida que la skill realmente usa la convención como contrato y no tiene reglas hardcodeadas.

Cada caso límite que aparezca durante estas pruebas y no esté cubierto en el prompt original lo incorporo antes del empaquetado de la skill.

---

### Fase 6 — Empaquetado como skill `auditar-carpeta-mantenimiento`

**Objetivo.** Convertir el prompt afinado en Fases 2–3 en una skill reutilizable con la misma estructura que `dividir-presupuesto-proveedores`, `certificacion-gim-plantilla`, `certificados-mantenimiento` (de la tarea 6M) e `informe-hilo-correo` (de la tarea 8M).

**Estado.** ⏳ Pendiente — la lanzo en chat limpio una vez los Tests 2.1 y 3.1 (y, si llegamos, 4.1) están validados.

#### 6.1 — Prompt de empaquetado

```
Ahora quiero empaquetar el flujo que acabamos de validar como skill
reutilizable `auditar-carpeta-mantenimiento` para distribuirla al
equipo de Mantenimiento.

Materiales validados (los tienes ya en este chat):

  9/carpeta_auditoria_mantenimiento/        → carpeta dummy de prueba
  9/carpeta_referencia_calidad/             → carpeta dummy de referencia
  9/convencion_nomenclatura.md              → contrato del informe
  9/plantilla_informe_auditoria.docx        → plantilla output (7 secciones)
  9/ejemplo_informe_auditoria_calidad.docx  → informe ya rellenado (referencia)
  9/informe-auditoria-mantenimiento-2026-05-14.docx
                                              → output del Test 2.1
  9/log_correcciones_2026-05-14.txt         → log del Test 3.1 (si lo hicimos)
  9/tarea9.md                               → el plan completo del trabajo,
                                              con el detalle de fases y prompts.
                                              ÚSALO COMO FUENTE PRINCIPAL.

TAREA — construir la skill y entregar el .skill empaquetado:

a) Crea la siguiente estructura dentro de una carpeta temporal en outputs
   (NO la metas en 9/):

       auditar-carpeta-mantenimiento/
         SKILL.md
         references/
           convencion_nomenclatura.md         ← copia de la del proyecto
           plantilla_informe_auditoria.docx   ← copia de la del proyecto
           politica_antiguedad.md             ← extraída de §4 convención
           categorias_hallazgo.md             ← extraída de §6 convención
         ejemplos/
           carpeta_referencia_calidad/        ← copia del dummy menor
           ejemplo_informe_auditoria_calidad.docx
           README.md                          ← cómo correr el ejemplo
         scripts/
           auditar_carpeta.py                 ← helper de inspección
           construir_informe.py               ← helper que genera el .docx
           ejecutar_plan.py                   ← helper para el dry-run/ejecución
           requirements.txt

b) Redacta SKILL.md. El frontmatter debe tener:

       name: auditar-carpeta-mantenimiento
       description: una descripción rica con triggers en lenguaje natural:
         "actívala cuando el usuario hable de auditar carpetas, revisar la
         organización de carpetas, limpiar carpetas del departamento,
         detectar duplicados / archivos huérfanos / nombres no conformes;
         cuando se refiera a la estructura tipo, codificación de archivos,
         convención de nomenclatura, normalizar nombres de carpetas;
         cuando pida revisiones periódicas / mensuales / automáticas
         del estado de las carpetas; cuando hable de generar un informe
         de orden y limpieza de las carpetas del proyecto/departamento;
         cuando hable de gestió i organització de carpetes, estructures
         tipus, revisió d'arxius i codificació, revisions periòdiques".
         Y una nota de cuándo NO usarla:
         "no usar para buscar un archivo concreto dentro de una carpeta
         (eso es búsqueda, no auditoría); no usar para reorganizar carpetas
         que no son del departamento (RRHH, comercial, etc.); no usar
         como sustituto de la copia de seguridad — esta skill audita y
         propone, no protege contra pérdida de datos".

   El cuerpo de SKILL.md cubre:

     1. Filosofía: cero borrados automáticos, la skill SOLO propone y
        ejecuta tras confirmación humana; la convención está
        externalizada en convencion_nomenclatura.md y se aplica como
        contrato; la skill funciona en dos modos — manual (el usuario
        la invoca en un chat) y programada (vía scheduled task).

     2. Entradas que espera la skill:
        - Una carpeta accesible vía sistema de archivos de Cowork.
        - Opcional: un archivo convencion_nomenclatura.md custom (si
          no lo proporciona, usa la copia incluida en references/).
        - Opcional: un informe de auditoría anterior para comparativa.

     3. Flujo paso a paso:
        a. Detectar carpeta a auditar.
        b. Cargar convención (custom o default).
        c. Inspeccionar recursivamente — auditar_carpeta.py.
        d. Aplicar las 10 categorías de hallazgo a cada archivo /
           carpeta.
        e. Construir informe — construir_informe.py.
        f. Entregar informe SIEMPRE en .docx (output canónico).
        g. Si el usuario pide ejecutar el plan, pasar al modo
           dry-run + ejecución (ejecutar_plan.py).

     4. Reglas de extracción (resumen de las que están en la
        convención):
        - Rutas relativas a la carpeta auditada.
        - Fechas absolutas AAAA-MM-DD.
        - Tamaños en KB.
        - Idioma del informe = idioma predominante de los nombres
          de carpeta (castellano por defecto).
        - CERO INVENCIONES.

     5. Auto-validación que la skill debe hacer antes de entregar:
        - ¿El informe tiene las 7 secciones? Si falta alguna, error.
        - ¿El anexo 6 tiene N entradas (donde N = archivos
          inspeccionados)? Si no, error.
        - ¿Hay algún hallazgo que referencia un archivo no presente
          en el anexo 6? Si sí, error — invención.

     6. Gestión de errores:
        - Carpeta no accesible → mensaje claro, sugerir verificar
          montaje.
        - convencion_nomenclatura.md no encontrada → error explícito,
          no fallback a reglas hardcodeadas.
        - Archivo individual no auditable (permisos) → registrar en
          anexo 6 como "no auditado", seguir con el resto.

     7. Errores comunes que el modelo debe evitar:
        - Marcar como duplicado dos OTs distintas del mismo cliente.
        - Borrar archivos sin aprobación explícita.
        - Usar rutas absolutas en el informe.
        - Inventar fechas de modificación para archivos que no han
          sido inspeccionados.

     8. Cuándo NO usar la skill (cubrir los casos de la description).

     9. Uso programado (scheduled task) — instrucciones concretas:
        - Cron expression "primer lunes del mes a las 7:30":
          "30 7 1-7 * 1" en zona Europe/Madrid.
        - Variantes: semanal "30 7 * * 1", diaria "30 7 * * *".
        - El prompt de la tarea programada está en
          ejemplos/prompt_tarea_programada.md.
        - La comparativa con auditoría anterior es opcional pero
          recomendada en uso programado.

c) Redacta tres scripts en scripts/ — helpers Python autosuficientes:

   c.1) auditar_carpeta.py — inspecciona la carpeta y emite JSON:

       python3 auditar_carpeta.py --carpeta <ruta> --convencion <ruta.md>
         --salida <ruta.json>

       Devuelve JSON con:
       - lista de archivos con (ruta_relativa, tamaño_kb, fecha_iso,
         categorias_hallazgo[])
       - lista de carpetas con (ruta_relativa, categorias_hallazgo[],
         archivos_contenidos)
       - resumen por categoría (3.1 a 3.10) con conteos
       - lista de operaciones propuestas para el plan de corrección

   c.2) construir_informe.py — genera el .docx final:

       python3 construir_informe.py --input <auditoria.json>
         --plantilla <plantilla.docx> --salida <informe.docx>
         [--comparar-con <informe_anterior.docx>]

       - Carga el JSON.
       - Carga la plantilla y la replica sección por sección.
       - Si se pasa --comparar-con, añade sección 8.
       - Devuelve por stdout un log con conteo de archivos,
         carpetas, hallazgos por categoría.

   c.3) ejecutar_plan.py — dry-run + ejecución con confirmación:

       python3 ejecutar_plan.py --plan <plan.json> --modo dry-run
       python3 ejecutar_plan.py --plan <plan.json> --modo ejecutar
         --bloques A,F  --log <log.txt>

       - Modo dry-run: imprime lo que haría, no toca nada.
       - Modo ejecutar: ejecuta solo los bloques indicados.
       - Antes de cualquier ejecución crea una copia de la carpeta
         en <carpeta>_pre_correccion_AAAA-MM-DD/ (snapshot).
       - Idempotente: re-ejecutar el mismo bloque dos veces da
         FAIL "archivo no existe" sin romper.

d) requirements.txt: python-docx (no necesita openpyxl porque no
   procesa Excels — solo metadatos de archivo).

e) Redacta los 2 references/*.md cortos:
   - politica_antiguedad.md: tabla extraída de §4 de la convención
     (presupuestos 10 años, partes 10 años, fotos 5 años,
     borradores 30 días, etc.).
   - categorias_hallazgo.md: las 10 categorías (3.1 a 3.10) con
     ejemplos de qué entra en cada una y qué NO entra.

f) Redacta ejemplos/README.md y ejemplos/prompt_tarea_programada.md:
   - README.md: cómo lanzar el ejemplo sobre carpeta_referencia_calidad/
       python3 scripts/auditar_carpeta.py \
         --carpeta ejemplos/carpeta_referencia_calidad \
         --convencion references/convencion_nomenclatura.md \
         --salida /tmp/auditoria.json
       python3 scripts/construir_informe.py \
         --input /tmp/auditoria.json \
         --plantilla references/plantilla_informe_auditoria.docx \
         --salida /tmp/informe.docx
     Y comparar /tmp/informe.docx con ejemplos/ejemplo_informe_auditoria_calidad.docx.
   - prompt_tarea_programada.md: el prompt del Test 4.1 listo para
     pegar en create_scheduled_task.

g) Empaqueta toda la carpeta como `auditar-carpeta-mantenimiento.skill`.
   Verifica que no incluye basura (.DS_Store, __pycache__, .pyc).

h) Prueba la skill empaquetada sobre el ejemplo y compara el
   informe generado con ejemplos/ejemplo_informe_auditoria_calidad.docx
   — estructura idéntica, mismo número de entradas en anexo 6,
   misma cuenta por categoría. Si difiere, ajusta y vuelve a probar.

i) Entrégame:
   - La ruta del .skill final.
   - Un árbol con lo que contiene.
   - El log de la prueba de h).
   - Cualquier desviación respecto a 9/tarea9.md que hayas
     detectado mientras lo construías y que convenga refinar.

REGLAS DURAS:

- No metas la skill construida en 9/ — usa una carpeta temporal en outputs.
- SKILL.md cubre los 9 puntos del cuerpo. Ninguno opcional.
- El script ejecutar_plan.py SIEMPRE crea snapshot antes de la
  primera operación destructiva del lote. Sin snapshot, falla.
- Cero invenciones en SKILL.md ni en los scripts: si una decisión
  no está cubierta en 9/tarea9.md, pregúntame antes de inventarla.
```

#### 6.2 — Cómo lo lanzo

- En el mismo chat `tarea 9.1` donde ya pasó el Test 2.1 (la carpeta `9/`, los outputs y el log ya están en contexto).
- Pego el prompt de 6.1 sin tocar.
- Verifico que el `.skill` final pasa la prueba de h) — el informe del ejemplo debe coincidir estructuralmente con el del Test 2.1.

#### 6.3 — Iteraciones que espero

- **Triggers demasiado genéricos.** Las palabras "auditar", "organizar" y "revisar" son muy frecuentes. Tras la primera versión conviene probarla con frases que NO deben activar la skill (p. ej., "audítame esta factura" — eso es revisión de contenido, no auditoría de carpeta) y refinar la `description` para que no se dispare.
- **Script demasiado acoplado al dummy.** El script tiene que funcionar con cualquier carpeta que siga la convención. Si codifica algo específico de los nombres del dummy (Tecnoplastic, Hospital Clínic), hay que generalizarlo.
- **Convención mal externalizada.** Si la skill tiene reglas hardcodeadas en el código en vez de leer la convención, el caso límite 5.4 (cambiar la convención) falla. Validar explícitamente.
- **Sin política de retención para subcarpetas obsoleto/.** Carpetas que ya están segregadas como "obsoleto" no deben generar hallazgos de antigüedad — ya están donde deben. Documentar esta excepción.

#### 6.4 — Criterio de cierre

1. `auditar-carpeta-mantenimiento.skill` está empaquetado, sin basura, instalable arrastrando a Cowork.
2. El informe que genera la skill sobre `carpeta_referencia_calidad/` coincide estructuralmente con `ejemplo_informe_auditoria_calidad.docx` (mismas 7 secciones, mismo número de entradas en anexo 6, mismos hallazgos por categoría).
3. Las descripciones de los triggers activan la skill con al menos 3 frases reales que Mantenimiento podría escribir.
4. La skill se desactiva correctamente con frases que NO deberían dispararla (p. ej., "audítame esta factura").

#### 6.5 — Frases de activación que deben disparar la skill

- "Audítame la carpeta de Mantenimiento."
- "Revisa la organización de la carpeta Obras/ y dime qué está mal."
- "Hazme un informe del estado de las carpetas del departamento."
- "Quiero programar una revisión mensual de las carpetas del proyecto."
- "Detecta duplicados, archivos huérfanos y nombres no conformes en Mantenimiento/."

#### 6.6 — Frases que NO deberían disparar la skill

- "Audítame esta factura." (es revisión de contenido, no de carpeta)
- "Hazme un resumen del contenido de esta carpeta." (otro tipo de informe)
- "Busca el presupuesto P-2026-0417 en Mantenimiento." (es búsqueda)

---

## 2. Para validar después de la sesión

No necesito nada de Jordi antes de la sesión — los supuestos de la Fase 1 me bastan para enseñar el flujo. Una vez hecha la demo, lo que le pido para cerrar el caso real es:

- **La carpeta real del departamento** (puede ser una muestra anonimizada) para validar la skill contra producción y detectar variaciones del dummy que no haya cubierto.
- **Confirmación de la convención** — qué reglas de `convencion_nomenclatura.md` aceptan tal cual y cuáles modifican (subcarpetas estándar, patrones de naming, política de antigüedad).
- **Decisión sobre la periodicidad** — mensual primer lunes vs. semanal vs. otra. Por defecto monto mensual.
- **Política sobre las carpetas con contenido sensible** — confirmar que nóminas / RRHH / personal **nunca** son auditadas (no listar contenido, marcar como "no auditado: contenido sensible") aunque accidentalmente estén en una rama de Mantenimiento.

Si quedan ajustes finos sobre la convención o sobre la integración con el calendario corporativo, los hacemos en una iteración corta posterior.

---

## 3. Bitácora de iteraciones

> Aquí voy anotando, fase a fase, qué pruebo, qué falla y qué cambio.

| Fecha | Fase | Qué probé | Resultado | Cambios al plan |
|---|---|---|---|---|
| 2026-05-14 | Preparación | Monté los dos dummies: `carpeta_auditoria_mantenimiento/` con 51 archivos / 47 carpetas que cubren las 10 categorías de hallazgo, y `carpeta_referencia_calidad/` con 11 archivos / 9 carpetas para el ejemplo visual. Redacté `convencion_nomenclatura.md` (v1.0) como contrato y generé `plantilla_informe_auditoria.docx` (7 secciones, 15 tablas) con `python-docx`. Generé también `ejemplo_informe_auditoria_calidad.docx` ya rellenado. | ✅ Estructura coherente con tarea8.md. La convención cubre los retos técnicos. El ejemplo me ha forzado a clarificar la sección 4 "Plan de corrección" con prioridad + riesgo — propagado a la plantilla. | v1.0: prompts de Fase 2, 3 y 4 redactados. Fase 5 (casos límite) y Fase 6 (empaquetado) pendientes de validar en chats limpios. |
| 2026-05-14 | Preparación | Cerré tres decisiones de alcance antes de redactar el plan: (a) carpeta dummy mixta Obras+Administracion, (b) modo "auditar + proponer plan de corrección" (dry-run con confirmación), (c) output Word .docx. | ✅ Las tres decisiones quedan documentadas como S3, S4 y como Fase 3 del plan. | Diferenciación clara entre Fase 2 (auditar = informe) y Fase 3 (ejecutar = plan dry-run + confirmación). |
| 2026-05-14 | Fase 2 / 3 / 4 / 5 / 6 | (pendientes — lanzar 2.1 en chat limpio en cuanto revise los materiales) | ⏳ | — |
