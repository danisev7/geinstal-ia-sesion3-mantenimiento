# Formación Claude Cowork — Sesión 3 (Mantenimiento)

Material de referencia y ejemplos trabajados de la **sesión 3** del programa de formación de Claude Cowork para el departamento de **Mantenimiento** de **GEINSTAL** (sesión del 14 de mayo de 2026).

A diferencia de las sesiones 1 y 2, donde el formato era teoría + demos en directo, la sesión 3 está construida **sobre 10 dudas reales** que el equipo de Mantenimiento (Daniel Pérez, Yolanda Basanta, Miriam y Jordi Cervera) trasladó por adelantado. Cada duda se preparó iterando con Claude Cowork hasta llegar a un prompt (o conjunto de prompts) que la resuelve, y —cuando tenía sentido— se empaquetó como **skill reutilizable**.

Este repo es el archivo de trabajo: planes, prompts probados, datos dummy o reales con los que se validó cada caso, outputs de muestra y skills resultantes.

---

## Cómo está organizado

```
.
├── DUDAS-MANTENIMIENTO.md           ← punto de entrada: las 10 dudas originales del equipo
├── DUDAS MANTENIMIENTO.docx         ← mismo documento en formato Word (original del cliente)
├── certificados-mantenimiento.skill ← skill empaquetada (tarea 6)
├── 3/  → Tarea 3 — Actualización mensual del Excel «Obra en curso»
├── 6/  → Tarea 6 — Certificados de mantenimiento: carga masiva con firma
├── 8/  → Tarea 8 — Informes basados en conversaciones de correo
└── 9/  → Tarea 9 — Organización de carpetas: auditoría + revisiones periódicas
```

> **Nota sobre la numeración** — las carpetas siguen la numeración de `DUDAS-MANTENIMIENTO.md`. Las dudas **1, 2, 4, 5, 7 y 10** no tienen carpeta propia: unas no requieren material (4, 7, 10 — se resuelven con explicación / demo en vivo) y otras quedaron pendientes de que el equipo aporte ejemplos (1, 2, 5). Ver el bloque "Dudas sin carpeta" más abajo.

Dentro de cada carpeta de tarea hay un archivo `tareaN.md` con el **plan de trabajo completo**: contexto, fases, prompts, iteraciones realizadas y bitácora de lo que se probó. Es el documento vivo que se fue refinando durante la preparación.

---

## Las 4 tareas con material

### Tarea 3 — Actualización mensual del Excel «Obra en curso» · `3/`

**Problema (Miriam).** Cierre mensual de un Excel maestro de 28 columnas (`Ejemplo obra en curso.xlsx`) que cruza datos de **cuatro fuentes** distintas: alta de proyectos del Planning de facturación, rentabilidad presupuestada del listado de OTs, costes y facturación reales del ERP **SAGE**, y ajuste de provisiones a partir de los PDFs de Aceptación de Recursos (escaneados, con `K REAL` en el cuadro inferior derecho). Hoy todo se hace a mano preservando las fórmulas y formato del archivo.

**Cómo se resolvió.** Plan en cuatro fases (alta de proyectos → K presupuestada → carga SAGE → ajuste de provisiones por PDF) con un script Python local (`actualizar_maestro.py`) que aplica los cambios al Excel preservando fórmulas y formato. La filosofía es la misma que en `dividir-presupuesto-proveedores` de Estudios: Claude decide lo cualitativo, el script hace el trabajo mecánico sin gastar tokens en mover celdas.

**Qué hay en la carpeta:**
- `tarea3.md` — plan completo: mapeo de las 28 columnas, lógica de las provisiones S/T, las preguntas de Fase 0 a cerrar con Miriam y las cuatro fases con prompts iniciales.
- `Ejemplo obra en curso.xlsx` — el **maestro** original a actualizar.
- `Ejemplo obra en curso - ACTUALIZADO.xlsx` — el maestro tras ejecutar el flujo (referencia de validación).
- `Planning facturación.xlsx` — fuente de altas (Nº OT, fecha, cliente).
- `OT's.xlsx` — catálogo del ERP con la rentabilidad presupuestada (`K-F16`).
- `doc10695620260511113731.pdf` — PDF escaneado de Aceptación de Recursos (OT 17371), rotado 270°, con el `K REAL` que dispara el ajuste de provisiones.
- `actualizar_maestro.py` — script Python que aplica el flujo.
- `log_actualizacion.txt` — log de la ejecución de referencia.

### Tarea 6 — Certificados de mantenimiento: carga masiva con firma · `6/`

**Problema (Jordi).** Generación masiva de certificados / informes de mantenimiento (RITE, gas, REBT, PCI…) a partir de un Excel con N instalaciones y una plantilla Word. Dos giros respecto al mail-merge clásico de Word: (1) la tabla de operaciones tiene **N filas variables** por instalación (relación 1-a-N), y (2) la **firma del técnico va como imagen** al pie y puede haber varios técnicos firmando distintos certificados del mismo lote.

**Cómo se resolvió.** Skill `certificados-mantenimiento` (empaquetada como `.skill` en la raíz del repo) con un script Python que itera los `<w:p>` del `.docx` preservando estilos, expande el marcador `{{TABLA_OPERACIONES}}` a tantas filas como operaciones tenga el certificado y sustituye `{{IMAGEN_FIRMA}}` por la imagen PNG indicada en la columna `firma_archivo` del Excel.

**Qué hay en la carpeta:**
- `tarea6.md` — plan completo con los tres retos técnicos (preservación de estilo, tabla variable, firma como imagen) y las fases del trabajo.
- `plantilla_certificado.docx` — plantilla dummy del Certificado de Mantenimiento Periódico de climatización (RITE) con placeholders `{{cliente}}`, `{{n_instalacion}}`, `{{TABLA_OPERACIONES}}`, `{{IMAGEN_FIRMA}}`, etc.
- `instalaciones.xlsx` — 8 instalaciones dummies en la hoja `Instalaciones` + 45 operaciones en la hoja `Operaciones` (relación 1-a-N por `n_certificado`).
- `firma_tecnico.png` — firma escaneada dummy del técnico "Joan Vilà Serra".
- `ejemplo_certificado_muestra.pdf` — certificado generado del primer caso (Hospital Clínic Maternitat) como referencia visual del aspecto esperado.
- `certificado-CMP-2026-0142-Hospital_Clinic_Maternitat.docx` / `.pdf` — un certificado final ya generado por la skill (mismo caso pero con el output completo en Word y PDF).

> **El material es dummy.** Jordi no aportó plantilla, Excel ni firma reales antes de la sesión. Si más adelante manda los archivos de verdad, se sustituyen los dummies sin tocar el resto del flujo: tanto el prompt como la skill son agnósticos del contenido concreto.

### Tarea 8 — Informes basados en conversaciones de correo · `8/`

**Problema (Jordi).** Resumen estructurado de un hilo de correo largo (10-15 mensajes, varios actores) que sirva para onboardar a un compañero, documentar el cierre para el cliente o la dirección y mantener una base de seguimiento de **compromisos pendientes** que sobreviva al cierre del hilo.

**Cómo se resolvió.** Plantilla Word de 10 secciones (cabecera, resumen ejecutivo, cronología, actores, decisiones cerradas, compromisos pendientes, cifras, riesgos, lagunas, apéndice de citas) + prompt que aplica tres disciplinas: cero invenciones (si el dato no aparece literal en el hilo, va a "Lagunas"), cronología absoluta (todas las fechas convertidas a Europe/Madrid) y distinción explícita entre decisiones cerradas y compromisos pendientes.

**Qué hay en la carpeta:**
- `tarea8.md` — plan completo con supuestos de partida, los dos casos dummy y la lógica del prompt.
- `hilo_avaria_climatizacion_tecnoplastic.eml` / `.msg` — **caso de prueba**: 14 mensajes de la avería del compresor de la refredadora WCH-N 802 en Tecnoplàstic Sant Cugat (27/4 → 8/5). Cubre diagnóstico, presupuesto, negociación, escalada por retraso del proveedor, reroute a proveedor alternativo, intervención y cierre. Disponible en formato RFC 822 (`.eml`) y Outlook (`.msg`).
- `hilo_oferta_preventiu_edificis_marques.eml` — **hilo de referencia**: caso totalmente distinto (comercial-contractual, 6 mensajes, 1 semana) que sirve sólo de referencia visual del informe sin spoilear el caso de prueba.
- `plantilla_informe.docx` — contrato del output: las 10 secciones del informe en Word, editable.
- `ejemplo_informe_edificis_marques.docx` — referencia visual del informe rellenado sobre el hilo de Edificis Marqués (para que el equipo vea el aspecto antes de lanzar el test, sin coincidir con el caso que se procesa en vivo).
- `informe-tecnoplastic-2026-05-08.docx` — el informe generado sobre el caso de prueba Tecnoplàstic (output final del flujo).

### Tarea 9 — Organización de carpetas: auditoría + revisiones periódicas · `9/`

**Problema (Jordi).** Cuatro cosas en una: definir **estructuras tipo** de carpeta de Obras y de Administración, **revisar archivos** que no encajan (sueltos, duplicados, en subcarpetas no estándar), comprobar la **codificación / naming** (`P-AAAA-NNNN_<Cliente>.pdf`, fechas ISO, sin tildes, etc.) y montar **revisiones periódicas automáticas** que entreguen un informe sin pedirlo.

**Cómo se resolvió.** La auditoría se apoya en un documento explícito de convención (`convencion_nomenclatura.md` en esta carpeta) contra el que la skill compara — de otro modo cada auditoría usaría criterios distintos. Tres disciplinas no negociables: cero borrados automáticos (la skill propone, no toca), contrato escrito y versionado, y empaquetado para correr como tarea programada (scheduled task de Cowork) mensual o semanal entregando un informe Word.

**Qué hay en la carpeta:**
- `tarea9.md` — plan completo con las 10 categorías de hallazgos, el inventario exacto de problemas plantados en el caso de prueba (las "respuestas del examen") y las fases del trabajo.
- `convencion_nomenclatura.md` — el contrato: estructura tipo, naming, antigüedad máxima, basura del sistema, contenido fuera de scope.
- `carpeta_auditoria_mantenimiento/` — **caso de prueba**: estructura mixta `Obras/` + `Administracion/` con **52 archivos** y **47 carpetas** que cubren las 10 categorías de hallazgos (basura del sistema, carpetas no conformes, cajones desastre, duplicados, naming no conforme, antigüedad excesiva, contenido fuera de scope, carpetas vacías…). Las fechas de modificación se ajustaron con `touch -t` para simular antigüedad real.
- `carpeta_referencia_calidad/` — **carpeta de referencia**: caso completamente distinto (auditorías AENOR, no conformidades, procedimientos), 11 archivos, 9 carpetas. Su informe correspondiente es el `ejemplo_informe_auditoria_calidad.docx`. No se usa en el test en vivo.
- `plantilla_informe_auditoria.docx` — contrato del output: 7 secciones, 15 tablas, en Word.
- `ejemplo_informe_auditoria_calidad.docx` — referencia visual del informe completo sobre `carpeta_referencia_calidad/`.
- `informe-auditoria-mantenimiento-2026-05-14.docx` — el informe generado sobre el caso de prueba (output final del flujo).

---

## Dudas sin carpeta

Las seis dudas restantes del documento original se cubren en la sesión sin material en este repo:

| # | Duda | Persona | Cómo se aborda |
|---|------|---------|---------------|
| 1 | Persistencia de cambios en skills propias | Daniel Pérez | Demo en directo del ciclo correcto: editar `SKILL.md` → regenerar `.skill` → reinstalar. El material lo aporta el propio Daniel con su skill `generar-presupuesto`. |
| 2 | PDF → Excel sin que salga «codificado» | Yolanda Basanta | Reproducir en directo cuando Yolanda aporte el PDF y el Excel que sale mal. |
| 4 | Trabajo en equipo: compartir prompts y skills | Jordi Cervera | Demo en tres bloques: compartir un prompt suelto → empaquetar una skill como `.skill` → distribución (vía IT o carpeta compartida). Se usa la propia skill `certificados-mantenimiento` de la tarea 6 como caso. |
| 5 | Consulta automática de precios web (Saltoki…) | Jordi Cervera | Se reaprovecha el trabajo de la tarea 6 del proyecto Estudios (extracción de precios online). Mismo flujo, mismas tres rutas. |
| 7 | Gestión de tokens | Jordi Cervera | Explicación directa (sin demo) — qué consume contexto, archivos adjuntos y modelo, y cómo bajar el coste preprocesando con script local. |
| 10 | Consultas sobre normativa: fiabilidad y verificación | Jordi Cervera | Explicación directa (sin demo) — por qué la memoria del modelo no es fiable para normativa, cuándo ayuda la investigación web, y la disciplina de pedir cita textual + verificación en el documento oficial. |

Detalle completo de las 10 dudas con la explicación literal del equipo: `DUDAS-MANTENIMIENTO.md`.

---

## Documentos transversales (raíz)

| Archivo | Qué contiene |
|---|---|
| `DUDAS-MANTENIMIENTO.md` | Las 10 dudas originales del equipo de Mantenimiento tal como las trasladaron (Daniel y Yolanda en el docx, Miriam con material, Jordi en el correo del 11/05). **Punto de entrada recomendado.** |
| `DUDAS MANTENIMIENTO.docx` | El mismo documento en formato Word (versión original del cliente). |
| `certificados-mantenimiento.skill` | La skill de la tarea 6 empaquetada como `.skill` (zip importable) para distribuir al equipo. |

---

## Cómo usar este material

1. **Empezar por `DUDAS-MANTENIMIENTO.md`** para entender el origen de cada duda con las palabras del propio equipo.
2. **Abrir el `tareaN.md` de la tarea que interese.** Cada plan está estructurado en fases, y dentro de cada fase hay los prompts exactos que se probaron. La **bitácora de iteraciones** al final de cada plan explica qué se cambió en cada vuelta y por qué.
3. **Para reproducir un caso**: abrir Claude Cowork, crear un proyecto sobre la carpeta de la tarea correspondiente y pegar el prompt de la fase que se quiera replicar adjuntando los archivos de muestra.
4. **Para usar la skill de la tarea 6 en otros casos**: importar `certificados-mantenimiento.skill` en Claude Cowork desde Customize → Skills.

---

## Soporte después de la sesión

- **Repos de las sesiones anteriores:**
  - Sesión 1 — https://github.com/danisev7/geinstal-ia-sesion1
  - Sesión 2 (Estudios) — https://github.com/danisev7/geinstal-ia-sesion2-estudios
  - Sesión 3 (Estudios) — https://github.com/danisev7/geinstal-ia-sesion3-estudios
- **Para dudas o iterar sobre las skills**, escribir a Dani Sevilla.
