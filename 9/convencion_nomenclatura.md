# Convención de organización y nomenclatura — Departamento de Mantenimiento

> Documento base de referencia (v1.0 — propuesta inicial). Define la estructura tipo de carpetas, la nomenclatura de archivos y las reglas que la skill `auditar-carpeta-mantenimiento` usa como **contrato** al revisar una carpeta del departamento.
>
> Esta convención **debe revisarse con Jordi y el departamento** antes de elevarla a estándar oficial. Lo redactado aquí son los supuestos iniciales basados en la información disponible y en lo que vemos en las otras tareas (3, 6, 8) del proyecto — clientes con OTs, presupuestos codificados P-AAAA-NNNN, certificados CMP-AAAA-NNNN, etc.

---

## 1. Estructura tipo de carpetas

La raíz `Mantenimiento/` se organiza en **dos ramas principales** que reflejan los dos modos de trabajo del departamento:

```
Mantenimiento/
├── Obras/                     ← Trabajo facturable por OT (proyecto)
│   ├── 2024/
│   │   └── OT-NNNNN-<Cliente>/
│   │       ├── presupuesto/
│   │       ├── albaranes/
│   │       ├── certificados/
│   │       ├── partes/
│   │       └── fotos/
│   ├── 2025/
│   └── 2026/
└── Administracion/            ← Documentación transversal del departamento
    ├── 2025/                  ← Documentos administrativos por año
    ├── 2026/
    ├── Normativa/             ← Normativa técnica vigente
    └── Contratos/             ← Contratos marco con clientes / proveedores
```

### 1.1 Subcarpetas estándar dentro de una OT

Cada `OT-NNNNN-<Cliente>/` contiene únicamente estas subcarpetas (todas opcionales — solo se crean si hay contenido):

| Subcarpeta | Qué contiene |
|---|---|
| `presupuesto/` | El o los PDFs de presupuesto emitidos al cliente (`P-AAAA-NNNN_<Cliente>.pdf`) |
| `albaranes/` | Albaranes de proveedor recibidos para la OT |
| `certificados/` | Certificados emitidos (RITE, gas, REBT, PCI…) con código `CMP-AAAA-NNNN_<tipo>.pdf` |
| `partes/` | Partes de trabajo del técnico, en `.docx` o `.pdf` |
| `fotos/` | Fotografías de la instalación, antes/después, equipos |

> Cualquier otra subcarpeta dentro de una OT (`varios/`, `temp/`, `borrador/`, `pendiente/`…) **no es conforme** — su contenido debe reclasificarse en una de las cinco anteriores o sacarse de la OT.

### 1.2 No conformes que la auditoría debe marcar

- Carpetas de obra **fuera de `Obras/<año>/`** (sueltas en la raíz, en `Otros/`, en `pendiente_clasificar/`, etc.).
- Carpetas dentro de `Obras/<año>/` que no cumplen el patrón `OT-NNNNN-<Cliente>` (sin código OT, en minúsculas, con espacios, etc.).
- Cualquier carpeta llamada `temp/`, `tmp/`, `borrador/`, `varios/`, `Otros/`, `pendiente_clasificar/`, `Cliente nuevo*/`, `sin clasificar*/`. Estas carpetas son síntoma de inventario sin procesar — no son una categoría de archivo.
- Subcarpetas no estándar dentro de una OT (cualquier nombre que no esté en la tabla 1.1).
- Archivos sueltos en la raíz de una OT (deben estar en su subcarpeta correspondiente).
- Carpetas con contenido **fuera del scope de Mantenimiento** (nóminas, datos personales, RRHH…) — el departamento de Mantenimiento no es el custodio.

---

## 2. Nomenclatura de archivos

### 2.1 Patrones obligatorios por tipo

| Tipo | Patrón | Ejemplo conforme | Ejemplo NO conforme |
|---|---|---|---|
| Presupuesto | `P-AAAA-NNNN_<Cliente>.pdf` | `P-2026-0417_Tecnoplastic.pdf` | `presupuesto.pdf`, `Pressupost.pdf` |
| Certificado de mantenimiento | `CMP-AAAA-NNNN_<tipo>.pdf` | `CMP-2026-0417_RITE.pdf` | `certificado.pdf`, `cert (1).pdf` |
| Parte de trabajo | `parte_<motivo>_<dd-mm-aaaa>.docx` | `parte_avaria_27-04-2026.docx` | `parte.docx` |
| Albarán proveedor | `albaran_<proveedor>_<NNN>.pdf` | `albaran_friodirecte_456.pdf` | `albaran.pdf` |
| Planning facturación anual | `Planning_facturacion_AAAA.xlsx` | `Planning_facturacion_2026.xlsx` | `Planning facturacion 2025 v2.xlsx` |
| Listado de OTs | `OTs_AAAA.xlsx` | `OTs_2026.xlsx` | `OTs.xlsx` |
| Acta de reunión | `acta_reunion_AAAA-MM-DD.docx` | `acta_reunion_2026-01-15.docx` | `acta reunion enero 2026.docx` |
| Normativa | `<NORMA>_<AAAA>.pdf` (versión inicial) o `<NORMA>_modificacion_AAAA.pdf` (revisiones) | `RITE_2007.pdf`, `RITE_modificacion_2021.pdf` | `RITE.pdf`, `normativa_vieja_no_aplicable.pdf` |
| Contrato marco | `contrato_<cliente>_AAAA.pdf` | `contrato_tecnoplastic_2024.pdf` | `contrato_Tecnoplastic.pdf` (sin año) |

### 2.2 Reglas generales

1. **Sin espacios.** Sustituir espacios por `_` o `-`. Espacios obligan a entrecomillar en scripts y rompen la búsqueda.
2. **Sin tildes ni caracteres especiales.** Esto vale tanto para nombres de carpeta como de archivo. `Hospital_Clinic_Maternitat`, no `Hospital Clínic Maternitat`. La normalización es `unicodedata.NFKD`.
3. **Minúsculas para subcarpetas estándar** (`presupuesto/`, `certificados/`). Mayúscula inicial para entidades (clientes, normas).
4. **Fechas siempre en formato ISO** (`AAAA-MM-DD`) en los nombres de archivo. Nunca `15-03-2024` ambiguo (¿mes 15? ¿día 15?), nunca `enero 2026` literal.
5. **Cliente en el nombre de la OT en CamelCase sin espacios** (`Tecnoplastic-SantCugat`, no `Tecnoplastic Sant Cugat`).
6. **Versiones.** Las versiones se distinguen con `_v1`, `_v2`, … y la **versión final** lleva sufijo `_final` o **se queda sin sufijo** (no se duplica el archivo). Tener `archivo.pdf` + `archivo (1).pdf` + `archivo - copia.pdf` es síntoma de duplicado real, no de versiones.

---

## 3. Archivos prohibidos (basura)

Estos archivos **siempre** se marcan para borrado:

- `.DS_Store` (macOS Finder)
- `Thumbs.db`, `desktop.ini` (Windows Explorer)
- `~$<algo>` (lock de Word/Excel cuando un usuario tiene el archivo abierto y se quedó la huella; si nadie lo tiene abierto, sobra)
- Archivos `<algo> (1).pdf`, `<algo> - copia.docx` (duplicados por arrastre accidental)
- Archivos terminados en `.tmp`, `.bak` que no estén dentro de una carpeta `_backups/` explícita

---

## 4. Antigüedad

| Tipo | Período de retención sugerido |
|---|---|
| Documentación de OT cerrada (presupuesto, partes, certificados, albaranes) | **10 años** desde el cierre de la OT — obligación contable y de garantía de instalación |
| Fotos de OT | **5 años** — útiles para reclamaciones, garantías; pasados los 5 años, archivar comprimidas |
| Normativa técnica derogada | **5 años** desde la derogación oficial; después, archivar en `Administracion/Normativa/derogadas/` |
| Borradores, escaneos sin clasificar, `pendiente_clasificar/` | **30 días máximo** — si pasados 30 días el documento sigue sin clasificarse, hay un problema de proceso |
| Actas de reunión | **3 años** |

La skill marca como **revisar** cualquier archivo con fecha de modificación anterior a estos umbrales calculados desde el día de la auditoría.

---

## 5. Codificación de OTs

El código OT sigue el patrón `OT-NNNNN-<Cliente>` donde:

- `NNNNN` son **5 dígitos**, alineado con la numeración del ERP (SAGE).
- `<Cliente>` es el nombre comercial corto del cliente sin espacios ni acentos, en CamelCase, separado por guiones si tiene varias palabras (p. ej., `Vall-Hebron`, `Hospital-Clinic-Maternitat`, `Tecnoplastic-SantCugat`).
- Se admite sufijo opcional `_<año-campaña>` solo si el mismo cliente tiene múltiples OTs cronológicas (caso raro).

> Hay un problema **conocido pero no resuelto** con la duplicación del cliente entre años: un mismo cliente (p. ej., Tecnoplàstic) puede tener `OT-23456-Tecnoplastic-SantCugat` en 2024 y `OT-42417-Tecnoplastic-SantCugat` en 2026 — son dos OTs distintas legítimamente, no un duplicado. La skill **no debe marcar esto como duplicado** — solo cuando el código `NNNNN` coincide o cuando dos carpetas comparten el mismo nombre completo.

---

## 6. Reglas de auditoría — resumen para la skill

La skill `auditar-carpeta-mantenimiento` debe revisar y reportar:

| # | Categoría | Qué busca | Acción |
|---|---|---|---|
| 1 | **Basura** | Archivos `.DS_Store`, `Thumbs.db`, lock `~$*` | Proponer borrado |
| 2 | **Carpetas no conformes a estructura tipo** | Carpetas en `Obras/<año>/` que no cumplen `OT-NNNNN-<Cliente>` | Listar y proponer renombrado o reasignación |
| 3 | **Cajones desastre** | `Otros/`, `varios/`, `temp/`, `pendiente_clasificar/`, etc. | Listar; recomendar revisión manual del contenido |
| 4 | **Archivos fuera de subcarpeta estándar** | Archivos sueltos en la raíz de una OT | Proponer mover a la subcarpeta correspondiente según tipo |
| 5 | **Subcarpetas no estándar dentro de OT** | Cualquier subcarpeta dentro de una OT que no esté en la tabla 1.1 | Listar |
| 6 | **Duplicados o versiones múltiples** | Archivos con nombres muy similares o sufijo ` (1)`, ` - copia`, `_v1`/`_v2`/`_v3` conviviendo | Listar grupos; proponer conservar el más reciente o el `_final` |
| 7 | **Naming no conforme** | Archivos cuyo nombre no cumple los patrones de §2.1 | Proponer renombrado al patrón |
| 8 | **Antigüedad excesiva** | Archivos antiguos según §4 | Listar; proponer archivado/borrado según política |
| 9 | **Contenido fuera de scope** | Carpetas con datos que no son de Mantenimiento (nóminas, RRHH, datos personales) | Listar; recomendar traslado al departamento responsable |
| 10 | **Carpetas vacías** | Subcarpetas sin contenido | Proponer borrado |

---

## 7. Lo que la skill NO hace

- **No borra ni mueve ningún archivo por sí misma.** El output es un **informe** + un **plan de corrección propuesto**. La ejecución real del plan requiere confirmación del responsable, archivo por archivo o por bloques.
- **No abre el contenido de los archivos** para juzgarlos. Audita por **estructura, nombre, fecha y tamaño**, no por contenido semántico. (Excepción: para detectar duplicados puede comparar hashes MD5/SHA1 si dos nombres parecidos podrían ser el mismo contenido).
- **No reorganiza por sí misma una carpeta entera.** Si una OT tiene 30 archivos en `varios/`, la skill lista los 30 — la decisión de cada uno es del técnico.
