# DUDAS MANTENIMIENTO

Recopilación de las dudas y tareas iniciales trasladadas desde el Departamento de Mantenimiento de GEINSTAL para preparar la sesión 3 de formación de Claude Cowork. Cada duda está numerada para facilitar la referencia; las dudas que tienen material de ejemplo asociado conviven con sus archivos en esta misma carpeta.

Fuentes de las dudas:

- `DUDAS MANTENIMIENTO.docx` aportado por el departamento (dudas de **Daniel** y **Yolanda**).
- Duda complementaria aportada por **Miriam** con material de ejemplo (`Ejemplo obra en curso.xlsx`, `Planning facturación.xlsx`, `OT's.xlsx` y un PDF de Aceptación de Recursos).
- Correo del 2026-05-11 de **Jordi Cervera** a Natalia Farre con 7 puntos adicionales para incidir durante la formación.

---

## Listado de dudas / tareas a automatizar

### 1. Persistencia de cambios en skills propias (Daniel Pérez)

- **Descripción:** Una skill propia cambia de comportamiento entre sesiones — los ajustes que se le piden a Claude en una sesión no se mantienen al día siguiente.
- **Fuente de datos:** Skill propia (`generar-presupuesto`) + ejemplos MD de presupuesto que produce.
- **Explicación:**

  > He creado una skill (generar-presupuesto) para elaborar presupuestos (adjunto skill.md). Me funciona bastante bien excepto una cosa. Al elaborar la hoja de costes del presupuesto me genera un archivo MD donde los totales me los pone en una sola línea concatenada (TOTAL COSTES … Margen aplicado … TOTAL PRESUPUESTO …).
  >
  > Le pido que me modifique la habilidad para que los ponga en líneas separadas y añada un campo `PP max: … (subtotal mano de obra / 1,38)`. Los siguientes presupuestos que hago en la misma sesión me los hace bien, pero cuando cierro sesión y vuelvo al día siguiente me vuelve a hacerlo mal, y vuelta a cambiar.

- **Hipótesis a verificar:** el cambio se está pidiendo **en conversación** y Claude lo aplica dentro del contexto, pero el archivo `SKILL.md` instalado no se actualiza. Al abrir una sesión nueva, la skill carga su versión original. El plan es resolverlo en directo mostrando el ciclo correcto: editar el `SKILL.md`, regenerar el `.skill` y reinstalar.
- **Carpeta de ejemplos:** *(pendiente — hace falta el `skill.md` actual y un ejemplo del MD que produce).* Las dos capturas del docx muestran el formato malo (totales en una línea, OT 42417) y el formato bueno (líneas separadas + `PP max`, OT 42473).

### 2. Conversión de PDF a Excel sin que salga «codificado» (Yolanda Basanta)

- **Descripción:** Al intentar pasar un PDF a Excel, Claude devuelve un Excel ilegible («codificado»).
- **Fuente de datos:** PDF → Excel.
- **Explicación:**

  > Llevo un rato intentando que me pase un pdf a Excel; no lo hace bien, crea un Excel codificado.

- **Hipótesis a verificar:** los síntomas («codificado») admiten varias causas — PDF escaneado y volcado como base64 / OCR sin estructurar; encoding raro de caracteres; tablas complejas que pierden cuadrícula; instrucción ambigua. Sin ejemplos no se puede reproducir.
- **Carpeta de ejemplos:** *(pendiente)* — para reproducirlo en sesión hace falta el PDF de origen y el Excel que sale mal.

### 3. Actualización mensual del Excel «Obra en curso» (Miriam)

- **Descripción:** Cierre mensual de un Excel maestro que cruza datos de cuatro fuentes distintas (alta de proyectos, rentabilidad presupuestada, costes/facturación reales desde SAGE, ajuste de provisiones por PDFs de aceptación de recursos), preservando todas las fórmulas y formato del archivo.
- **Fuente de datos:** Excel maestro + Excel «Planning facturación» + Excel «OT's» + export de ERP **SAGE** + PDFs «Aceptación de Recursos».
- **Explicación:**

  > Este es un archivo Excel que debemos actualizar mensualmente. Adjuntamos ejemplo de las fórmulas que tenemos en las celdas de cada una de las columnas para que la IA actualice mensualmente el archivo con los nuevos datos con las mismas columnas y formulaciones.
  >
  > 1. Cada mes, incluir manualmente en el archivo «Ejemplo obra en curso» los nuevos proyectos dados de alta según el archivo «Planning facturación»; de ahí sacamos Nº OT, fecha y cliente.
  > 2. Cada mes, incluir en cada uno de los nuevos proyectos, en la columna «K» (rentabilidad presupuestada), el valor que aparece en la columna «K-F16» del archivo «OT's».
  > 3. Cada mes, actualizar «(2) Coste 2026» y «(4) Facturac. 2026» según datos de nuestro ERP **SAGE**. ¿Es posible que lo conectemos con la IA?
  > 4. Cada mes nos entregan PDFs en los que se refleja la rentabilidad actual esperada («K REAL») a medida que el proyecto se ejecuta, para que actualicemos los datos de las columnas PROVISIÓN: «Coste Pdte.» y «Fact. Pdte.». ¿Podemos darle a la IA mensualmente los diferentes PDFs con las rentabilidades actualizadas para que ella misma considere si debe ajustar coste o facturación según la K que debe obtener cada proyecto?

- **Plan detallado:** [`tarea-miriam.md`](./tarea-miriam.md) — mapeo completo de las 28 columnas del maestro, lógica de las provisiones S/T, las cuatro preguntas de Fase 0 a cerrar con Miriam, y las cuatro fases (alta de proyectos, K presupuestada, carga SAGE, ajuste de provisiones por PDF) con prompts iniciales para cada Test.
- **Carpeta de ejemplos:** raíz de [esta carpeta](./) — contiene `Ejemplo obra en curso.xlsx`, `Planning facturación.xlsx`, `OT's.xlsx` y `doc10695620260511113731.pdf` (PDF escaneado de Aceptación de Recursos, rotado 270°).

### 4. Trabajo en equipo: compartir prompts, skills y biblioteca común (Jordi Cervera)

- **Descripción:** Establecer el procedimiento por el que los prompts y skills que crea un miembro del equipo pueden compartirse con los compañeros de departamento.
- **Fuente de datos:** Cowork (prompts del proyecto + skills empaquetadas).
- **Explicación:**

  > Explicar pas a pas com s'ha de treballar per tal que els meus prompts o skills puguin ser compartits amb els meus companys. Quina és la forma correcta de compartir-los? Com crear biblioteca comuna? Visibilitat dins l'organització.

- **Plan para la sesión:** demostración en vivo en tres bloques:

  1. **Compartir un prompt suelto.** Texto a texto: copiar el prompt que funciona y enviarlo por el canal habitual (correo / carpeta compartida) para que el compañero lo pegue en su Cowork.
  2. **Empaquetar una skill como `.skill`.** Mostrar cómo el propio Cowork genera el archivo `.skill` a partir del directorio de la skill (`SKILL.md`, scripts, plantillas) — es lo que ya hacemos con `dividir-presupuesto-proveedores`. Mostrar también el ciclo de **actualización**: cambiar el `SKILL.md`, regenerar el `.skill`, distribuir la nueva versión (engancha con la duda #1 — esa skill no persiste cambios porque se edita en conversación en vez de regenerar el `.skill`).
  3. **Compartir la skill con el departamento.** Dos rutas prácticas:
     - Pasarle el `.skill` a **IT** para que lo cuelgue en el espacio compartido de empresa y todo el equipo lo instale desde allí.
     - **Carpeta compartida** (red interna o nube) con la última versión del `.skill` — cada compañero lo arrastra a Cowork para instalarlo y reemplaza al actualizar.

- **Carpeta de ejemplos:** no requiere — se usa la propia skill de Daniel (#1) o `dividir-presupuesto-proveedores` (del proyecto Estudios) como caso de demostración.

### 5. Consulta automática de precios en webs de proveedores (Jordi Cervera)

- **Descripción:** Conectar Claude con las webs de proveedores habituales (Saltoki como ejemplo) para consultar precios y cargarlos automáticamente en un presupuesto en elaboración.
- **Fuente de datos:** Web (catálogos online de proveedores con cuenta corporativa).
- **Explicación:**

  > Exemple consulta automàtica de preus a webs de proveïdors i càrrega en pressupostos. Ex Saltoki.

- **Solapamiento con Estudios:** esta duda coincide casi literalmente con la tarea 6 del proyecto Estudios (extracción de precios online — Saltoki, Muntaner, etc.). El plan es **reaprovechar el trabajo** que se haga para Estudios — la misma skill / flujo sirve a ambos departamentos. Conviene cerrar la decisión técnica en una sola sesión (Cowork-in-Chrome navegando autenticado vs. API si los proveedores la ofrecen).
- **Carpeta de ejemplos:** *(pendiente)* — para reproducirlo en sesión hace falta una o dos referencias concretas (código de artículo Saltoki + presupuesto donde cargarlo).

### 6. Certificados de mantenimiento: carga masiva de datos y firmas en informes (Jordi Cervera)

- **Descripción:** Generación masiva de certificados / informes de mantenimiento con datos cargados desde una fuente estructurada (Excel, base de datos) y firma incluida en el documento final.
- **Fuente de datos:** Excel / BBDD + plantilla del certificado + imagen de firma escaneada.
- **Explicación:**

  > Exemple de càrrega massiva de dades. Signatures en informes.

- **Plan para la sesión:** demostración con caso real — partiendo de un Excel con N instalaciones y una plantilla de certificado (docx o PDF), generar los N certificados rellenados y firmados. Cubrir: mail-merge avanzado con Claude, inserción de firma como imagen al final del documento, exportación batch a PDF. Con plantilla real se demuestra mejor; si no hay, montamos un dummy en la sesión.
- **Carpeta de ejemplos:** *(pendiente)* — hace falta la plantilla de certificado actual, el Excel con los datos a cargar y la firma escaneada.

### 7. Gestión de tokens: qué consume y cómo gastar menos (Jordi Cervera)

- **Descripción:** Entender qué operaciones consumen más tokens y técnicas para optimizar el gasto (preprocesado externo, troceado, uso de modelos más baratos, etc.).
- **Fuente de datos:** Métricas de uso de Cowork + buenas prácticas.
- **Explicación:**

  > Què empra molts tokens? Com gastar-ne menys? Crear un programa extern?

- **Respuesta:**

  El consumo principal viene de tres cosas:

  1. **El contexto de la conversación.** Cada vez que mandas un mensaje, Claude vuelve a leer todo lo anterior — el prompt del sistema del proyecto, los archivos que has cargado y todos los turnos previos del chat. Cuanto más larga la conversación, más caro cada turno. Por eso conviene **empezar chat nuevo** cuando cambias de tema y no acumular conversaciones de horas sobre asuntos distintos.
  2. **Los archivos adjuntos.** PDFs grandes, Excels con muchas pestañas o imágenes en alta resolución entran enteros al contexto. Si solo necesitas una pestaña de un Excel de 50 MB o tres páginas de un PDF de 200, recortar antes de subir es la palanca más rentable.
  3. **El modelo.** Opus es el más caro, Sonnet el equilibrado y Haiku el más barato. Para tareas simples (resumir un correo, reformatear una tabla, contestar una pregunta corta) Haiku basta; reserva Opus para razonamientos largos o tareas con muchos pasos.

  Sobre lo de «crear un programa externo»: en las skills donde el trabajo pesado lo hace un script Python local (leer un Excel, recortar un PDF, cruzar datos) y Claude solo decide lo cualitativo, el coste en tokens baja muchísimo. Es la filosofía con la que están hechas `dividir-presupuesto-proveedores` y `certificacion-gim-plantilla`.

- **Carpeta de ejemplos:** no requiere.

### 8. Informes basados en conversaciones de correo (Jordi Cervera)

- **Descripción:** Generar informes sintetizados a partir de hilos de correo (resumen de comunicaciones, extracción de decisiones, cronología de eventos).
- **Fuente de datos:** Correo (Outlook / Gmail conectado vía MCP) — hilos completos.
- **Explicación:**

  > Elaboració d'informes en base a converses de correo.

- **Plan para la sesión:** demostración con el MCP de correo (Gmail / Outlook según el conector activo) — seleccionar un hilo real, pedir un informe estructurado (decisiones tomadas, compromisos pendientes, cronología). Cubrir las dos rutas: (a) arrastrar / pegar los correos al chat, (b) usar el conector para que Claude busque el hilo. Si el departamento usa Outlook, verificar que hay MCP disponible o documentar la ruta alternativa (exportar correos como `.msg` / `.eml` y subirlos).
- **Carpeta de ejemplos:** *(pendiente)* — hace falta un hilo real (puede servir el propio correo del 11/05 con estas dudas) y un ejemplo de la estructura de informe esperada.

### 9. Organización de carpetas: estructuras tipo y revisiones periódicas automáticas (Jordi Cervera)

- **Descripción:** Gestión y organización del sistema de carpetas del departamento. Definir estructuras estándar, revisar nomenclatura y codificación de archivos, y montar revisiones periódicas automáticas.
- **Fuente de datos:** Sistema de archivos del departamento.
- **Explicación:**

  > Gestió i organització de carpetes. Estructures tipus. Revisió d'arxius i codificació. Revisions periòdiques automàtiques.

- **Plan para la sesión:** demostración del acceso de Cowork al sistema de ficheros — auditoría sobre una carpeta real del departamento: nombres no conformes con la convención, duplicados, archivos huérfanos, antigüedad. Mostrar cómo definir una estructura estándar como skill (`auditar-carpeta-mantenimiento`) y cómo programarla como tarea recurrente (mensual / semanal) con el sistema de scheduled tasks de Cowork.
- **Carpeta de ejemplos:** *(pendiente)* — hace falta una carpeta tipo del departamento (puede ser anonimizada) para auditar en directo.

### 10. Consultas sobre normativa (Jordi Cervera)

- **Descripción:** Uso de Claude para resolver consultas sobre normativa técnica (REBT, RITE, UNE, etc.). Evaluar fiabilidad de respuestas, si mejoran con función investigación / modelos más potentes, y cómo verificar.
- **Fuente de datos:** Web + documentos PDF de normativa.
- **Explicación:**

  > Són fiables? Millora amb funció investigació o motor més potent? Com verificar? Iteracions serveixen?

- **Respuesta:**

  Las respuestas «de memoria» **no son fiables** para normativa por dos motivos: el modelo tiene una fecha de corte de conocimiento y la normativa cambia (revisiones, derogaciones, instrucciones técnicas complementarias nuevas); además, aunque la versión sea la correcta, el modelo puede confundir un artículo con otro o inventarse un número de apartado que no existe.

  La función de **investigación / búsqueda web sí mejora claramente la fiabilidad** cuando la consulta depende de la versión vigente, porque Claude consulta el texto actual y lo cita. Un modelo más potente (Opus en vez de Sonnet) ayuda en razonamientos largos sobre la norma, pero no soluciona el problema de la fecha de corte: si la información no está disponible al modelo, ningún tamaño de modelo la inventa correctamente.

  Para verificar: pedir siempre **cita textual** del artículo o apartado concreto y comprobarla en el documento oficial (BOE, web del organismo, PDF de la norma). Si Claude cita un artículo, hay que ir al texto y leerlo — no fiarse del resumen.

  Las iteraciones sirven cuando aportan información (más contexto, recortar el alcance, dar el PDF de la norma); no sirven para insistir cuando el modelo claramente no tiene el dato — en ese caso solo lleva a respuestas más seguras pero igual de inventadas.

- **Carpeta de ejemplos:** no requiere.

---

## Resumen rápido de dudas

| # | Duda | Persona | Cómo se aborda | Material |
|---|------|---------|---------------|----------|
| 1 | Persistencia de cambios en skills propias | Daniel Pérez | Demo en directo del ciclo correcto: editar `SKILL.md` → regenerar `.skill` → reinstalar | Pendiente (sólo capturas en docx) |
| 2 | PDF → Excel sin que salga «codificado» | Yolanda Basanta | Reproducir en sesión si aporta los archivos | Pendiente |
| 3 | Actualización mensual del Excel «Obra en curso» | Miriam | Plan detallado en [`tarea-miriam.md`](./tarea-miriam.md): 4 fases con prompts | Disponible (4 archivos en esta carpeta) |
| 4 | Trabajo en equipo: compartir prompts y skills | Jordi Cervera | Demo en tres bloques: prompt suelto → empaquetar `.skill` → distribuir (IT o carpeta compartida) | No requiere |
| 5 | Consulta automática de precios web (Saltoki…) | Jordi Cervera | Reaprovechar el trabajo de la tarea 6 del proyecto Estudios | Pendiente (solapa con Estudios) |
| 6 | Certificados mantenimiento: carga masiva + firmas | Jordi Cervera | Demo con caso real (plantilla + Excel + firma); dummy si Jordi no aporta | Pendiente |
| 7 | Gestión de tokens | Jordi Cervera | Explicación directa (sin demo) — respuesta detallada en el bloque arriba | No requiere |
| 8 | Informes basados en conversaciones de correo | Jordi Cervera | Demo con el MCP de correo sobre un hilo real | Pendiente |
| 9 | Organización de carpetas + auditorías recurrentes | Jordi Cervera | Demo de auditoría sobre carpeta real + empaquetado como skill + scheduled task | Pendiente |
| 10 | Consultas sobre normativa: fiabilidad y verificación | Jordi Cervera | Explicación directa (sin demo) — respuesta detallada en el bloque arriba | No requiere |
