# Tarea 8 — Informes basados en conversaciones de correo (v1.0)

> Mi plan de trabajo para preparar la tarea 8 de la sesión 3 con Mantenimiento.
> Documento vivo: cada fase la ejecuto en un chat limpio del proyecto, valido con los archivos dummy de esta carpeta y refino aquí.
>
> **Versión 1.0** — Borrador inicial. Sigo el mismo patrón que en `3/tarea3.md` y `6/tarea6.md`: prompts primero en chats limpios y empaquetado como skill al final si funciona. La duda original de Jordi es muy abierta — "Elaboració d'informes en base a converses de correo" — así que reconstruyo dos casos de uso plausibles: uno **largo y técnico** (Tecnoplàstic, 14 mensajes, 12 días) para probar el flujo en vivo, y uno **corto y comercial** (Edificis Marqués, 6 mensajes, 1 semana) que sirve de referencia visual del informe sin spoilear el output del test. Voy con supuestos de partida razonables; lo que no encaje con la realidad de Mantenimiento, lo ajustamos en vivo y se propaga a la skill empaquetada.

---

## 0. Contexto

El departamento de Mantenimiento de GEINSTAL gestiona incidencias con clientes que típicamente generan hilos de correo largos — diagnóstico, presupuesto, negociación, coordinación con proveedores, intervención, cierre. Al cabo de dos o tres semanas, un hilo puede tener 10-15 mensajes con varios actores (cliente facility, cliente producción, técnico GEINSTAL, Estudios, proveedor original, proveedor alternativo). La duda que me trasladó Jordi:

> Elaboració d'informes en base a converses de correo.

Lo que pide es **un resumen estructurado de un hilo de correo** que sirva para:

1. Onboardar a un compañero que entra al caso a media incidencia sin tenérselo que leer entero.
2. Documentar el cierre para el cliente / la dirección sin reescribir el hilo a mano.
3. Tener una base de seguimiento de **compromisos pendientes** que sobreviva al cierre del hilo (¿quién prometió enviar qué, cuándo?).
4. Reusar el material para una factura, una reclamación a tercero o una mejora de proceso.

### Por qué esta tarea es algo más que «pídele un resumen al chat»

A primera vista parece trivial — copio el hilo en el chat y pido un resumen. Pero hay tres pequeñas cosas que se rompen si no las cuido y que justifican preparar la tarea bien:

1. **Cero invenciones.** Un informe que suena bien pero pone fechas o importes que no estaban en el hilo es **peligroso** — pasa por bueno y se difunde. La disciplina es: si el dato no aparece literal en el hilo, no se incluye. La plantilla del informe deja una sección «Lagunas» justo para eso.
2. **Cronología absoluta.** «Ayer» y «la semana pasada» no sirven cuando el informe se lee dos meses después. Convertir todas las referencias temporales a fechas absolutas en zona Europe/Madrid.
3. **Distinguir decisiones cerradas de compromisos pendientes.** Son dos secciones distintas porque sirven para cosas distintas: las decisiones cierran discusión, los compromisos hay que perseguirlos.

### Material que tengo de Jordi a día de hoy

Cero. Como pasa en la tarea 6, sigue marcado como "pendiente de aportar" en `DUDAS-MANTENIMIENTO.md` § 8. Su queja literal pedía "un hilo real (puede ser el propio correo en el que ha mandado estas dudas)" pero ese correo es corto y no representa el caso interesante. Para no llegar a la sesión con las manos vacías he montado **un caso dummy realista** que cubre los retos técnicos del informe.

### Lo que tengo en esta carpeta `8/`

Tengo **dos casos dummy** en la carpeta — uno para usar de prueba en vivo y otro distinto que sirve sólo de referencia visual del aspecto del informe (así no spoileo el output del test):

| Archivo | Qué es | Cómo lo generé |
|---|---|---|
| `hilo_avaria_climatizacion_tecnoplastic.eml` | **Caso de prueba (Test 2.1).** Hilo de 14 mensajes — avería del compressor de la refredadora WCH-N 802 a Tecnoplàstic Sant Cugat (27/4 → 8/5). Cubre diagnóstico, presupuesto, negociación cliente, escalada por retraso del proveedor, reroute a proveedor alternativo, intervención y cierre. Formato RFC 822 estándar — abre en Gmail, Mail.app, Thunderbird, Outlook. | Generado a partir de un script Python. El cuerpo del último mensaje incluye los 13 anteriores citados al estilo Outlook. |
| `hilo_avaria_climatizacion_tecnoplastic.msg` | Mismo hilo Tecnoplàstic en formato Outlook (OLE2 / CFBF) — listo para arrastrarlo desde el Explorer a Cowork como un correo exportado. | Generado vía script Python que escribe el contenedor CFB. Validado con `extract_msg` y `oxmsg`. |
| `hilo_oferta_preventiu_edificis_marques.eml` | **Hilo de referencia para el ejemplo.** Caso totalmente distinto al de Tecnoplàstic — 6 mensajes, tema comercial-contractual (contratación del preventivo anual de 4 salas de calderas de Edificis Marqués SL, con negociación de descuento por pago a 30 días). Una semana, 4 actores, sin proveedores ni urgencias. Su informe correspondiente es el `ejemplo_informe_*.docx`. No se usa en el Test 2.1. | Generado con script Python análogo al de Tecnoplàstic. |
| `plantilla_informe.docx` | **Contrato del output**: la estructura exacta del informe esperado, en Word para que el equipo lo pueda editar/adaptar. 10 secciones — cabecera, resumen ejecutivo, cronología, actores, decisiones, compromisos, cifras, riesgos, lagunas, apéndice de citas. | Redactado y maquetado a mano. |
| `ejemplo_informe_edificis_marques.docx` | **Referencia visual** del informe sobre el hilo de Edificis Marqués. Sirve para que el equipo vea el aspecto y la granularidad esperados antes de lanzar el test, sin que coincida con el caso que se va a procesar en vivo. | Redactado a mano. |

> **Por qué dos casos distintos.** Si el ejemplo que el equipo ve antes de lanzar el test es sobre el mismo hilo que se va a procesar, no estamos probando nada — el modelo vería el output esperado en la propia carpeta. Por eso parto los casos: Edificis Marqués es la referencia (un caso comercial corto, decisión + condiciones de pago + cronograma), Tecnoplàstic es la prueba en vivo (un caso técnico largo con escalada, proveedor alternativo y sub-tema de reclamación). Estructura idéntica del informe en ambos — sólo cambia el contenido — para que la plantilla quede validada en dos arquetipos distintos.

### Por qué llevo también el `.msg` pese a que el `.eml` ya funciona

Tres motivos:

1. **El Outlook de la empresa exporta .msg** cuando arrastras un correo del buzón al Explorer. Si la skill final tiene que digerir lo que la gente le da, tiene que digerir `.msg` igual de bien que `.eml`.
2. **Cowork lee `.msg` correctamente** — OLE2 / CFBF se abre sin problema con `extract_msg`. No es un formato hostil.
3. **Es la prueba ácida** del flujo. Si el prompt funciona contra un `.msg` bien exportado, el caso `.eml` es trivial.

El `.eml` queda como **fallback** para entornos donde no haya Outlook (cliente de correo en Mac/Linux, etc.) y como formato intermedio si más adelante integramos un MCP de Gmail.

---

## 1. Fases del trabajo

### Fase 1 — Supuestos de partida

**Objetivo.** No quiero llegar a la sesión con un cuestionario para Jordi. Asumo unos cuantos parámetros razonables, los enseño con el dummy, y lo que no le encaje se adapta sobre la marcha. Voy con estos supuestos:

| # | Supuesto |
|---|---|
| S1 | **Outlook M365 con el conector MCP ya activado en Cowork.** El equipo arrastra el `.msg` al chat (ruta A) o pide en el chat que busque el hilo directamente en el buzón (ruta B). Las dos rutas valen y enseño las dos en la sesión. |
| S2 | **Plantilla del informe** = `plantilla_informe.docx` (10 secciones). La uso como base y, si Jordi quiere quitar o añadir algún apartado, lo ajustamos en vivo. |
| S3 | **Output principal en Word (`.docx`)** para mantener consistencia con la plantilla y para que el informe sea directamente anexable al expediente del cliente o a una factura. PDF se genera desde el `.docx` con la misma técnica que la tarea 6 si hace falta. Markdown queda como output secundario (útil para copy/paste rápido en chat / correo, pero el formato canónico es Word). |
| S4 | **Confidencialidad**: los hilos pueden contener datos personales y precios. El procesamiento se queda en Cowork y la cabecera del informe marca explícitamente «Confidencialidad detectada» con lo que aparezca. |
| S5 | **Idioma del informe** = idioma predominante del hilo. Las citas literales del apéndice se quedan en el idioma original. |

**Lo único que aclaro en vivo con Jordi al arrancar el bloque** (90 segundos, no un interrogatorio):

1. Si la plantilla le encaja tal cual o quiere mover/añadir alguna sección (p. ej., un campo «tipo de incidencia P1/P2/preventiu»).
2. Si para los hilos reales que ellos usan hay algún caso particular que el dummy no representa (un proveedor especial, un formato de factura, un anexo crítico).

Si surgen ajustes, los anoto en la bitácora de iteraciones del final del documento y los propago a la skill cuando la empaquete.

---

### Fase 2 — Prompt v1: informe de UN hilo (`.eml` o `.msg`)

**Objetivo del Test 2.1.** Pasando el archivo `hilo_avaria_climatizacion_tecnoplastic.msg` y la plantilla `plantilla_informe.docx` al chat, conseguir un informe estructurado **siguiendo exactamente la plantilla**, sin datos inventados y con todas las fechas absolutas. El informe generado debe ser indistinguible **en estructura** del `ejemplo_informe_edificis_marques.docx` (referencia visual sobre otro caso) — no en contenido, sólo en disposición de secciones, granularidad y formato.

**Estado.** ⏳ Pendiente — lo lanzo en chat limpio del proyecto.

**Por qué empiezo con UN hilo y por qué con el `.msg`.** El `.msg` es el caso más exigente (binario OLE2 — si funciona, el `.eml` es trivial). Empezando con uno solo aíslo los problemas de extracción y de adherencia a la plantilla; cualquier fallo aquí me alerta antes de meterme en batch / skill.

#### 2.1 — Prompt inicial (Test 2.1)

```
Soy del departamento de Mantenimiento de GEINSTAL. Necesito generar
informes estructurados a partir de hilos de correo (típicamente
incidencias con clientes que generan 10-15 mensajes en 2-3 semanas
entre varios actores: cliente, técnico GEINSTAL, Estudios y proveedor).

Esta carpeta contiene 3 archivos:

1) hilo_avaria_climatizacion_tecnoplastic.msg → el hilo de correo,
   exportado de Outlook en formato .msg (OLE2). Tiene 14 mensajes,
   del 27/4/2026 al 8/5/2026, sobre una avería de climatización
   en un cliente industrial (Tecnoplàstic Catalunya SL, Sant Cugat).
   El último mensaje incluye los 13 anteriores citados en el cuerpo
   al estilo Outlook ("________________________________________ De:
   ... Enviado: ... Para: ... Asunto: ... <texto>").

2) plantilla_informe.docx → documento Word con la estructura EXACTA
   que tiene que tener el informe que produzcas. Son 10 secciones:
   cabecera, resumen ejecutivo, cronología, actores, decisiones
   tomadas, compromisos pendientes, cifras y datos clave, riesgos,
   lagunas y apéndice de citas. El documento incluye las
   convenciones de extracción al final — léelas antes de empezar.
   ABRE el .docx y lee las tablas y la prosa al completo, no te
   limites a inferir la estructura del nombre del archivo.

3) ejemplo_informe_edificis_marques.docx → un informe en Word ya
   rellenado por mí sobre OTRO hilo distinto (contratación de
   preventivo de calderas, 6 mensajes). Es la REFERENCIA VISUAL
   del aspecto, granularidad y formato que tiene que tener tu
   output. NO es el mismo caso que el .msg — no copies sus
   contenidos, no compares datos. Sólo úsalo para entender qué
   estructura, qué nivel de detalle y qué disposición de tablas
   espero. El contenido de tu informe debe salir EXCLUSIVAMENTE
   de tu propia lectura del .msg de Tecnoplàstic.

TAREA:

a) Lee el .msg y extrae los 14 mensajes individuales. Para cada uno
   identifica: fecha + hora (Europe/Madrid), remitente (nombre +
   email), destinatarios To/Cc, asunto, cuerpo. Si tienes que parsear
   el bloque "________________________________________ De: ... Enviado:
   ... Para: ... Asunto: ..." del cuerpo del último mensaje para
   recuperar los 13 anteriores, hazlo.

b) Construye el informe siguiendo plantilla_informe.docx sección a
   sección. NO te saltes ninguna sección. Si una sección no tiene
   contenido (p. ej., no hay "lagunas"), pon "—" pero deja el header
   visible.

c) Convenciones de extracción que tienes que respetar (vienen de la
   plantilla):
   - Todas las fechas en formato YYYY-MM-DD. Las horas solo cuando
     son relevantes para una decisión o escalada.
   - Idioma del informe = idioma predominante del hilo. Este hilo es
     mixto pero predomina el català — redacta el informe en català.
     Las citas literales del apéndice se quedan en su idioma original.
   - Importes con moneda explícita y "+ IVA" / "sin IVA" según
     aparezca literal.
   - Cada decisión y cada compromiso lleva una referencia "#N" al
     número de mensaje en la cronología.
   - CERO INVENCIONES. Si un dato no aparece literal en el hilo, no
     lo incluyas. Si crees que falta algo relevante, lo registras en
     la sección 9 "Lagunas y preguntas abiertas".

d) Genera el informe como archivo Word (.docx) usando python-docx,
   replicando la estructura de plantilla_informe.docx: mismas 10
   secciones, mismas tablas (con sus cabeceras), misma fuente
   (Arial 11pt), mismo color de cabeceras de tabla (azul suave
   #E8EEF4 con texto en negrita), mismo color de los headings de
   sección (#1F3A5F), tamaño de página A4 con márgenes de 2 cm.
   El docx generado debe ser visualmente coherente con la plantilla
   y con el ejemplo de Edificis Marqués.

   Guárdamelo como
       "informe-tecnoplastic-2026-05-08.docx"
   en esta misma carpeta.

   NO produzcas un .md como output. Si python-docx no está instalado
   en tu entorno, instálalo con `pip install --break-system-packages
   python-docx` antes de empezar.

e) Devuélveme también un log con:
   - número de mensajes extraídos (debería ser 14)
   - número de decisiones identificadas
   - número de compromisos pendientes identificados
   - número de actores
   - cualquier mensaje que no hayas podido parsear y por qué
   - cualquier dato que hayas marcado como "laguna" y por qué

REGLAS DURAS:

- NO inventes datos. Si una decisión no es explícita en el hilo,
  no la incluyas como decisión — como mucho como "tema discutido
  sin cierre" en la sección 9.
- NO conviertas "ayer" en una fecha basándote en el contexto general
  — usa solo fechas que aparezcan literales en los mensajes (sus
  cabeceras o el cuerpo).
- NO traduzcas las citas literales del apéndice. Si el mensaje
  original está en català, la cita queda en català aunque el cuerpo
  del informe esté en castellà.
- NO mezcles "decisiones" con "compromisos". Decisión = algo que ya
  se aprobó/rechazó. Compromiso = algo que alguien tiene que hacer
  a futuro. Un mismo mensaje puede generar las dos cosas y va en las
  dos secciones.
- Cifras: respeta los importes literales del hilo. Si en un mensaje
  aparece "6.844,20 €" y en otro "6.844 €", reporta el más preciso
  (el de Estudios — quien emite el pressupost).
```

#### 2.2 — Cómo lo lanzo en la sesión

- Chat nuevo del proyecto `sesion3-mantenimiento`, nombre sugerido: `tarea 8.1 - informe hilo .msg`.
- Adjunto la carpeta `8/` completa (los 4 archivos).
- Pego el prompt de 2.1 sin tocar.
- Reviso el informe generado **en estructura** contra `ejemplo_informe_edificis_marques.docx` (las 10 secciones, las mismas tablas, mismo nivel de granularidad en la cronología). **En contenido** lo verifico a mano contra el `.msg`: ~7 actores, ~6-8 decisiones, ~4 compromisos, los 3 importes (6.844 → 7.084 → 7.224 €), idioma català.

#### 2.3 — Iteraciones que espero

Cosas que es probable que fallen en el primer intento y cómo las corrijo en el prompt:

- **El `.msg` se parsea a medias** y solo aparece el último mensaje, sin extraer los 13 anteriores del cuerpo citado. Solución: insistir en «el cuerpo del último mensaje contiene los 13 anteriores en formato Outlook reply; hay que parsearlos con un regex sobre los headers `De:` / `Enviado:` / `Para:` / `Asunto:`».
- **Decisiones o compromisos inventados** que suenan a verdad pero no aparecen literales. P. ej., poner como «compromiso» el envío del PDF del certificado ATC del 18/12 — pero Marta solo dice «lo tinc en pdf, te'l passo si fa falta», lo cual no es un compromiso firme. Solución: reforzar la regla «cero invenciones» y pedir cita literal al lado de cada compromiso.
- **Fechas relativas mal convertidas**. P. ej., Carla dice «El següent disponible per a nosaltres és el lot del 18/5» — si no se fija que ese 18/5 es 2026-05-18 (el mensaje es de 2026-05-04), puede confundirse. Mitigación: el prompt ya dice «solo fechas que aparezcan literales en los mensajes», pero conviene chequearlo.
- **Cifras desordenadas**. Hay 3 importes diferentes (6.844 → 7.084 → 7.224 €). Si el informe pone solo uno, está mal. La sección 7 los tiene que listar los tres con su contexto.
- **Actores incompletos**. Ramon Aliaga (Friodirecte) NO escribe ningún correo — solo lo cita Jordi. Si se omite de la lista de actores, está mal: aparece y influye en la decisión. La fila correspondiente debe marcarlo como «mencionado, no participa directamente».
- **Idioma del informe mal elegido**. El hilo es 100% català. El informe debe salir en català. Si sale en castellano, hay que recordarlo en una iteración.
- **Output como `.md` en lugar de `.docx`** — la trampa más probable. Por inercia el modelo tira a Markdown porque es lo que sabe escribir directamente. El prompt incluye instrucciones explícitas de usar `python-docx` y guardar `.docx`; aun así, si llega un `.md`, iterar con "no, genérame el archivo Word .docx con python-docx replicando el formato de plantilla_informe.docx, no un Markdown".

#### 2.4 — Criterio de cierre del Test 2.1

Cierro el Test 2.1 cuando:

1. El informe tiene **las 10 secciones de la plantilla**, en el orden correcto, sin saltarse ninguna.
2. La cronología (sección 3) tiene **exactamente 14 entradas** — una por mensaje. Si el chat agrupó dos mensajes triviales en uno, también vale, pero el conteo en el log lo debe explicar.
3. La sección de actores (sección 4) tiene al menos **7 personas** identificadas (las 6 que escriben + Ramon Aliaga que solo se menciona).
4. La sección de decisiones (sección 5) tiene **al menos 6 decisiones** con su referencia `#N`. Si tiene más es aceptable; si tiene menos, falta granularidad.
5. La sección de compromisos pendientes (sección 6) identifica **el informe ampliado** (A1), **la factura** (A2) y **el preventivo de juliol** (A3) como mínimo.
6. La sección de cifras (sección 7) lista los **tres importes** del presupuesto (6.844, 7.084, 7.224 €) cada uno con su contexto.
7. **Ningún dato inventado**. Spot-check de tres datos al azar contra el hilo — si alguno no aparece literal, falla el test.
8. El informe está en **català**.
9. Las citas del apéndice mantienen su idioma original.
10. El output es un archivo `.docx` que abre limpio en Word/LibreOffice. Si me llega un `.md`, falla el test (independientemente del contenido) — hay que iterar el prompt para forzar el formato Word.

---

### Fase 3 — Prompt v2: ruta MCP de correo (sin archivo adjunto)

**Objetivo del Test 3.1.** Demostrar la **ruta B** — el chat busca el hilo directamente en el buzón vía MCP de Outlook (ya conectado, supuesto S1), sin necesidad de exportar el `.msg` a la carpeta. Es la ruta más cómoda en el día a día y también la que más se nota en demo.

**Estado.** ⏳ Pendiente — lo lanzo en chat limpio después del Test 2.1.

#### 3.1 — Prompt para la ruta MCP

```
Mismo encargo que el chat anterior (informe estructurado a partir de un
hilo de correo, siguiendo plantilla_informe.docx), pero esta vez NO te
adjunto el hilo: lo tienes que buscar en mi buzón con el MCP de Outlook
que tengo conectado.

INSTRUCCIONES:

a) Busca el hilo cuyo asunto contiene la palabra "Tecnoplàstic" y el
   primer mensaje es del 27 de abril de 2026 hacia las 8:43 horas.
   Si encuentras varios candidatos, lístame los asuntos + fecha del
   primer mensaje y pregúntame cuál de ellos antes de seguir.

b) Una vez identificado el hilo, recupera TODOS los mensajes del hilo
   en orden ascendente. Algunos correos pueden estar en carpetas
   distintas (enviados / recibidos) — comprueba ambas.

c) Para cada mensaje, extrae: fecha + hora (Europe/Madrid), remitente,
   destinatarios To/Cc, asunto, cuerpo (sin la firma corporativa).

d) Construye el informe siguiendo plantilla_informe.docx (los criterios
   son IDÉNTICOS al chat anterior — léete las "convenciones de extracción"
   al final de la plantilla).

e) Genera el informe como archivo Word (.docx) con python-docx,
   replicando exactamente el formato de plantilla_informe.docx (mismas
   10 secciones, mismas tablas, Arial 11pt, A4, cabeceras de tabla
   azul suave). Guárdalo como
       "informe-tecnoplastic-2026-05-08-via-mcp.docx"
   en esta carpeta. NO me devuelvas Markdown.

f) Devuélveme el log igual que en el caso anterior, más una línea
   adicional: "vía MCP - tiempo de búsqueda <segundos>".

REGLAS DURAS:

- NO inventes correos. Si un mensaje no lo encuentras, lo reportas
  en el log y sigues con los que sí encontraste, anotando el gap en
  la sección 9 del informe.
- NO descargues el hilo a un archivo intermedio que se quede después
  en la carpeta. El .msg en disco no es parte del flujo de la ruta B.
- Si el MCP devuelve los cuerpos de los mensajes con HTML, conviertelos
  a texto plano antes de procesarlos para que el informe no incluya
  artefactos tipo "&nbsp;" o "<br>".
```

#### 3.2 — Demos comparativas para la sesión

Si conseguimos hacer los Tests 2.1 y 3.1 con el mismo hilo, dejamos en la sesión los dos informes lado a lado y comentamos:

- **Tiempo total**: la ruta A (arrastrar `.msg`) es más rápida en clicks (1 click para arrastrar + 1 prompt). La ruta B es más rápida en "no salir de Cowork" (1 prompt) — pero requiere conector configurado.
- **Robustez**: la ruta A funciona aunque el conector falle. La ruta B se cae si el MCP se desautentica.
- **Repetibilidad**: la ruta A te deja el `.msg` archivado en disco — útil para auditoría posterior. La ruta B no.
- **Búsqueda fuzzy**: la ruta B permite frases tipo "el hilo de Tecnoplàstic de la semana pasada" — la ruta A requiere que ya hayas localizado y exportado el correo.

#### 3.3 — Criterio de cierre del Test 3.1

El informe vía MCP es **estructuralmente equivalente** al informe vía `.msg`. Spot-check de 3 entradas de la cronología contra el `.msg`: deben coincidir. Si difieren, falla. Si el MCP devuelve mensajes en orden distinto, el script tiene que ordenarlos por fecha antes de redactar la cronología.

---

### Fase 4 — Casos límite

**Objetivo.** Antes de empaquetar como skill, probar 3 escenarios límite con variaciones del hilo para asegurarme de que el prompt no es solo válido para el caso feliz.

**Estado.** ⏳ Pendiente — opcional, lo dejo para si queda tiempo en la sesión o como deberes después.

#### Casos que quiero probar

1. **Hilo corto (2-3 mensajes).** Generar un hilo dummy adicional de 3 mensajes (pregunta → respuesta → gracias) y pedir el informe. Esperado: el informe se genera igual pero la sección «compromisos pendientes» queda vacía con «—» y la sección «riesgos» también. El test es que **el formato no se rompa por contenido escaso**.

2. **Hilo con un adjunto.** Modificar el `.eml` para añadir un PDF adjunto (el «pressupost P-2026-0418»). Esperado: el informe detecta el adjunto, lo lista en la cabecera («Adjuntos: 1 — pressupost_P-2026-0418.pdf») y, si el contenido del PDF es relevante para la cronología, lo cita por referencia (`Ver adjunto del mensaje #6`). El PDF no se abre por defecto a menos que se pida explícitamente.

3. **Hilo con un mensaje en idioma "outsider".** Inyectar un mensaje del proveedor en inglés ("we regret to inform you...") en mitad del hilo. Esperado: el informe sigue en català y la cita literal en inglés se respeta en el apéndice. La fila de cronología queda resumida en català con un «(en anglès)» entre paréntesis.

Cada caso límite que aparezca durante estas pruebas y no esté cubierto en el prompt original lo incorporo antes del empaquetado de la skill.

---

### Fase 5 — Empaquetado como skill `informe-hilo-correo`

**Objetivo.** Convertir el prompt afinado en Fases 2–3 en una skill reutilizable con la misma estructura que `dividir-presupuesto-proveedores`, `certificacion-gim-plantilla` o `certificados-mantenimiento`.

**Estado.** ⏳ Pendiente — la lanzo en chat limpio una vez los Tests 2.1 y, si llegamos, 3.1 están validados.

#### 5.1 — Prompt de empaquetado

```
Ahora quiero empaquetar el flujo que acabamos de validar como skill
reutilizable `informe-hilo-correo` para distribuirla al equipo de
Mantenimiento.

Materiales validados (los tienes ya en este chat):

  8/hilo_avaria_climatizacion_tecnoplastic.eml      → hilo dummy formato RFC 822 (caso de prueba Test 2.1)
  8/hilo_avaria_climatizacion_tecnoplastic.msg      → mismo hilo en formato Outlook
  8/hilo_oferta_preventiu_edificis_marques.eml      → segundo hilo dummy (caso comercial corto) usado de referencia
  8/plantilla_informe.docx                          → contrato del output (10 secciones)
  8/ejemplo_informe_edificis_marques.docx           → informe del segundo hilo, ya rellenado, como referencia visual
  8/informe-tecnoplastic-2026-05-08.docx            → informe del Test 2.1 (output generado en Word)
  8/tarea8.md                                       → el plan completo del trabajo, con el detalle de fases y prompts.
                                                      ÚSALO COMO FUENTE PRINCIPAL.

TAREA — construir la skill y entregar el .skill empaquetado:

a) Crea la siguiente estructura dentro de una carpeta temporal en outputs
   (NO la metas en 8/):

       informe-hilo-correo/
         SKILL.md
         references/
           plantilla_informe.docx          ← copia de la del proyecto
           convenciones_extraccion.md    ← extraídas de la plantilla
           rutas_de_acceso.md            ← .eml / .msg / MCP
         ejemplos/
           hilo_dummy.eml                ← copia del dummy
           informe_dummy.docx              ← copia del ejemplo
           README.md                     ← cómo correr el ejemplo
         scripts/
           parse_email.py                ← helper para extraer mensajes de .eml/.msg
           requirements.txt

b) Redacta SKILL.md. El frontmatter debe tener:

       name: informe-hilo-correo
       description: una descripción rica con triggers en lenguaje natural —
         "actívala cuando el usuario adjunte un .eml o .msg y pida un
         informe, resumen, síntesis, recopilación, acta o seguimiento;
         cuando hable de hilo de correo / conversa de correu / cadena
         de mails; cuando le diga 'resume este hilo' o 'qué quedó
         pendiente en este intercambio'; cuando le pida cronología o
         compromisos pendientes de un correo". Más una indicación de
         cuándo NO usarla: para un único correo aislado (basta resumir
         sin estructura), para hilos sin valor de seguimiento
         (newsletter, spam), para casos donde el usuario solo quiere
         redactar la respuesta (eso es otra skill).

   El cuerpo de SKILL.md cubre:

     1. Filosofía: respetar exactamente la plantilla, cero invenciones,
        idioma del informe = idioma del hilo, fechas siempre absolutas,
        decisiones ≠ compromisos.

     2. Entradas que espera la skill:
        - Un archivo .eml o .msg, o
        - Una referencia a un hilo accesible vía MCP de correo
          (Outlook M365 / Gmail).

     3. Flujo paso a paso:
        a. Detectar formato (.eml / .msg / MCP).
        b. Parsear los mensajes individuales (atención: el cuerpo del
           último mensaje en exportaciones de Outlook contiene los
           anteriores citados — hay que extraerlos también).
        c. Para cada mensaje, normalizar fecha/hora a Europe/Madrid.
        d. Aplicar plantilla_informe.docx sección a sección.
        e. Validar (ver punto 5).
        f. Entregar informe SIEMPRE en .docx (output canónico),
           generado con python-docx replicando el formato de
           plantilla_informe.docx. Si además el usuario lo pide,
           devolver una copia secundaria en .md para copy/paste rápido.
           Nunca devolver solo .md.

     4. Reglas de extracción (resumen de las que están en
        convenciones_extraccion.md):
        - Fechas absolutas YYYY-MM-DD.
        - Importes con moneda + IVA explícito.
        - Cada decisión y compromiso con su referencia #N.
        - Cero invenciones.

     5. Auto-validación que la skill debe hacer antes de entregar:
        - ¿El informe tiene las 10 secciones? Si falta alguna, error.
        - ¿La cronología tiene N entradas (donde N = mensajes
          parseados)? Si no, error.
        - ¿Hay alguna fecha relativa ("ayer", "la semana pasada") en
          el cuerpo? Si sí, error — convertir a absoluta.
        - ¿Hay alguna decisión sin referencia #N? Si sí, error.

     6. Gestión de errores:
        - Archivo .msg corrupto / parser falla → entregar mensaje
          claro al usuario explicando el problema, sugerir exportar
          el correo como .eml.
        - Hilo de menos de 2 mensajes → preguntar al usuario si quiere
          un informe estructurado o un resumen plano.
        - MCP no responde → fallback a "adjúntame el .eml / .msg".

     7. Errores comunes que el modelo debe evitar:
        - Confundir el cuerpo de la cita (los mensajes anteriores en
          el cuerpo del último) con texto nuevo.
        - Sumar importes que aparecen literales en el hilo en cifras
          totales que no aparecen literales (eso es invento).
        - Mezclar Cc con To.

     8. Cuándo NO usar la skill (cubrir los casos de la description).

c) Redacta dos scripts en scripts/ — helpers Python autosuficientes:

   c.1) parse_email.py — extrae los mensajes del hilo:

       python3 parse_email.py --input <ruta.eml|.msg> --output <ruta.json>

       - Detecta formato por magic bytes (`d0cf11e0` = .msg; else .eml).
       - Para .msg usa extract_msg.
       - Para .eml usa email.parser de la stdlib.
       - Devuelve JSON con array de mensajes ordenados ascendentemente,
         cada uno con: index, date_iso, sender_name, sender_email, to,
         cc, subject, body_plaintext.
       - Si el cuerpo del último mensaje contiene mensajes citados
         ("________________________________________ De: ... Enviado:
         ... Para: ... Asunto: ... <texto>"), los parsea y los añade
         al array, eliminando duplicados por (subject normalizado, fecha).

   c.2) build_informe.py — construye el informe .docx final:

       python3 build_informe.py --input <hilo.json> --plantilla <plantilla.docx> --output <informe.docx>

       - Carga el JSON de parse_email.py.
       - Genera el .docx con python-docx, replicando el formato de la
         plantilla (Arial 11pt, A4, headings #1F3A5F, cabeceras de
         tabla #E8EEF4, mismas 10 secciones, mismas tablas).
       - El idioma del informe lo decide a partir del idioma
         predominante de los cuerpos.
       - Devuelve por stdout un log con conteo de mensajes, decisiones,
         compromisos, actores y lagunas.

d) requirements.txt: extract_msg, python-docx.

e) Redacta los 3 references/*.md cortos:
   - plantilla_informe.docx: la plantilla literal (copia).
   - convenciones_extraccion.md: las convenciones extraídas de la
     plantilla.
   - rutas_de_acceso.md: las dos rutas (archivo .eml/.msg y MCP),
     cuándo usar cada una.

f) Redacta ejemplos/README.md: cómo lanzar el ejemplo:
       python3 scripts/parse_email.py \
         --input ejemplos/hilo_dummy.eml \
         --output /tmp/hilo.json
   y luego pedir en el chat que genere el informe a partir del JSON.

g) Empaqueta toda la carpeta como `informe-hilo-correo.skill`.
   Verifica que no incluye basura (.DS_Store, __pycache__).

h) Prueba la skill empaquetada sobre el ejemplo y compara el
   informe generado con `ejemplos/informe_dummy.docx` — estructura
   idéntica, mismo número de entradas en cronología, misma cuenta
   de actores / decisiones / compromisos. Si difiere, ajusta y
   vuelve a probar.

i) Entrégame:
   - La ruta del .skill final.
   - Un árbol con lo que contiene.
   - El log de la prueba de h).
   - Cualquier desviación respecto a 8/tarea8.md que hayas
     detectado mientras lo construías y que convenga refinar.

REGLAS DURAS:

- No metas la skill construida en 8/ — usa una carpeta temporal en outputs.
- SKILL.md cubre los 8 puntos del cuerpo. Ninguno opcional.
- El script parse_email.py es autosuficiente — si extract_msg no está
  instalado, intenta `pip install --break-system-packages extract_msg`
  antes de fallar.
- Cero invenciones en SKILL.md ni en el script: si una decisión no está
  cubierta en 8/tarea8.md, pregúntame antes de inventarla.
```

#### 5.2 — Cómo lo lanzo

- En el mismo chat `tarea 8.1` donde ya pasó el Test 2.1 (la carpeta `8/` y el informe generado ya están en contexto).
- Pego el prompt de 5.1 sin tocar.
- Verifico que el `.skill` final pasa la prueba de h) — el informe del ejemplo debe coincidir estructuralmente con el del Test 2.1.

#### 5.3 — Iteraciones que espero

- **Triggers de activación demasiado genéricos** — la palabra "informe" es muy frecuente. Tras la primera versión conviene probarla con frases que NO deben activar la skill (p. ej., "hazme un informe de la facturación del mes") y refinar la `description` para que no se dispare.
- **El script no maneja bien hilos exportados de Gmail** — el formato "On Mon, ... wrote:" del quoted text de Gmail es distinto al de Outlook. Si nuestro `.msg` y `.eml` funcionan, no garantiza que el formato Gmail funcione. Anotarlo como mejora.
- **Falta de fallback para hilos mixtos `.eml` + adjuntos `.pdf`**. Por ahora la skill ignora los adjuntos. Si Jordi reporta que en hilos reales los adjuntos son críticos (presupuestos en PDF que reemplazan el cuerpo), añadir un paso opcional de OCR / extracción del PDF que se referencie en la cronología.

#### 5.4 — Criterio de cierre

Cierro la Fase 5 cuando:

1. `informe-hilo-correo.skill` está empaquetado, sin basura, instalable arrastrando a Cowork.
2. El informe que genera la skill sobre `hilo_dummy.eml` coincide estructuralmente con `informe_dummy.docx` (mismas 10 secciones, mismo número de entradas en cronología, mismos actores).
3. Las descripciones de los triggers activan la skill con al menos 3 frases reales que Mantenimiento podría escribir.
4. La skill se desactiva correctamente con frases que NO deberían dispararla (p. ej., "redacta una respuesta a este correo" — eso no es generar un informe).

#### 5.5 — Frases de activación que deben disparar la skill

- "Hazme un informe de este hilo de Tecnoplàstic."
- "Resume la cadena de correos con el cliente Vall d'Hebron y dime qué quedó pendiente."
- "Necesito el seguimiento del intercambio con Hitecsa de la semana pasada."
- "Genérame el acta de la conversación de correo del expediente E-1224."
- "Síntesis del thread de correo con [cliente]."

#### 5.6 — Frases que NO deberían disparar la skill

- "Redacta una respuesta a este correo de Tecnoplàstic." (es otra skill)
- "Informe de facturación de mayo." (no es un hilo de correo)
- "Resume este PDF." (otro formato, otra skill)

---

## 2. Para validar después de la sesión

No necesito nada de Jordi antes de la sesión — los supuestos de la Fase 1 me bastan para enseñar el flujo. Una vez hecha la demo, lo único que le pido para cerrar el caso real es:

- **1-2 hilos reales** del departamento (anonimizados si hace falta) para validar la skill contra producción y detectar variaciones del dummy que no haya cubierto.

Si quedan ajustes finos sobre la plantilla o sobre la integración con el `.docx` del expediente del cliente, los hacemos a partir de esos hilos reales en una iteración corta posterior.

---

## 3. Bitácora de iteraciones

> Aquí voy anotando, fase a fase, qué pruebo, qué falla y qué cambio.

| Fecha | Fase | Qué probé | Resultado | Cambios al plan |
|---|---|---|---|---|
| 2026-05-14 | Preparación | Monté el dummy: hilo de 14 mensajes (Tecnoplàstic) con 7 actores, escalada de proveedor, 3 importes de presupuesto y un sub-tema de reclamación a tercero. Generé el `.eml` con `email.message.EmailMessage` y el `.msg` escribiendo el contenedor CFB a mano. Validé el `.msg` con `extract_msg` y `oxmsg`: subject, sender, recipients, body y los 14 mensajes citados se leen correctamente. Redacté la plantilla y el ejemplo de informe. | ✅ Los dos formatos parsean limpios. La plantilla cubre los 4 casos de uso que tenía en mente. El ejemplo me ha forzado a clarificar la diferencia entre «decisiones» y «compromisos» — ajustada la plantilla en consecuencia. | v1.0: prompts de Fase 2 y Fase 3 redactados. Fase 4 (casos límite) y Fase 5 (empaquetado) pendientes de validar en chats limpios. |
| 2026-05-14 | Preparación | Pasé la plantilla y el ejemplo de informe de Markdown a Word (`plantilla_informe.docx`, en su día `ejemplo_informe_tecnoplastic.docx`). Maquetado con tablas, cabeceras con sombreado suave, fuente Arial 11pt, A4. | ✅ Ambos archivos validados sin errores. El cambio facilita que el equipo edite/adapte la plantilla en su propio Word sin tener que tocar Markdown. | Propagado al prompt del Test 2.1, al criterio de cierre y al árbol de la skill empaquetada (sus copias también en `.docx`). |
| 2026-05-14 | Preparación | Sustituí `ejemplo_informe_tecnoplastic.docx` por `ejemplo_informe_edificis_marques.docx` y añadí su hilo origen `hilo_oferta_preventiu_edificis_marques.eml` (6 mensajes, contratación de preventivo de calderas). El ejemplo anterior se generaba sobre el MISMO hilo que el del Test 2.1, lo que dejaba el output esperado a la vista del modelo y hacía la demo trivial. | ✅ Caso totalmente distinto al de Tecnoplàstic (comercial vs técnico, 6 vs 14 mensajes, sin proveedores, sin escaladas). Sirve de referencia visual sin condicionar el resultado del test. | Tabla de archivos, prompt del Test 2.1 (sección "REFERENCIA — no copies sus contenidos"), criterio de cierre (estructura ≡, contenido diferente) y prompt de empaquetado actualizados en consecuencia. |
| 2026-05-14 | Fase 2 | Primera pasada del prompt 2.1 en chat limpio. El output llegó en `.md` en lugar de `.docx` — el prompt original decía "Guárdame el informe como informe-tecnoplastic-2026-05-08.md", así que el modelo obedeció literalmente. | ❌ Output en formato incorrecto. | Cambios al prompt: (a) supuesto S3 invertido — output canónico ahora es `.docx`, `.md` queda como secundario; (b) prompt 2.1 paso d) reescrito con instrucciones explícitas de usar python-docx, especificando fuente, color de cabeceras y tamaño de página; (c) regla dura nueva exigiendo `.docx`; (d) criterio de cierre 10 nuevo ("si llega .md, falla el test"); (e) iteración esperada documentada en 2.3 como la trampa más probable. Mismo cambio propagado al prompt 3.1 (ruta MCP) y al prompt de empaquetado de la skill (Fase 5) — el flujo de la skill ahora exige `.docx` siempre y `.md` solo si el usuario lo pide explícitamente. |
| 2026-05-14 | Fase 2 / Fase 3 / Fase 5 | (pendientes — relanzar 2.1 con el prompt actualizado) | ⏳ | — |
