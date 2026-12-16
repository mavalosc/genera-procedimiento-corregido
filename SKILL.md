---
name: genera-procedimiento-corregido
description: "Genera una propuesta corregida (.docx) de un procedimiento de trabajo a partir del original y del informe de /revision-procedimientos, respetando el formato, encabezado y pie del original (edita el Word del contratista si existe, o lo reproduce desde el PDF): incorpora cada observación OBS-NN, marca en amarillo [FALTA INFORMACIÓN] lo que el contratista debe completar, deja trazabilidad OBS → sección y propone la revisión siguiente. Usar cuando el usuario pida 'genera el procedimiento corregido', 'genera el documento con las correcciones', 'genera la Rev. C' o similar, después de una revisión."
license: MIT
---

# Generación de procedimiento corregido

Genera un documento `.docx` con la **propuesta de corrección** de un procedimiento revisado. Parte del PDF original y del informe de revisión de `/revision-procedimientos`, integra cada observación y marca lo que falta para que el contratista lo complete y lo reemita como su siguiente revisión.

El documento es del contratista: el mandante solo propone. Por eso se marca como propuesta, no válida para ejecutar, y no lleva firmas ni fechas de aprobación.

Triggers: `/genera-procedimiento-corregido`, "genera el procedimiento corregido", "genera el documento con las correcciones", "genera la Rev. C".

## Requisitos

1. **Procedimiento original.** Preferir el **Word (.docx) del contratista**: se edita una copia y se conservan estilos, encabezados, pies, numeración y tablas tal como están. Si solo existe el PDF (el mismo que se revisó), el formato se reproduce desde él (Paso 2). Preguntar siempre si hay un .docx antes de usar el PDF.
2. **Informe de revisión** de `/revision-procedimientos` (v1.4 o posterior), en `.md` (o su versión `.txt`), con observaciones `OBS-NN`.
3. **No usar la nota interna** de la revisión: es solo para el mandante.
4. Python 3 con `python-docx`, `pymupdf` y `Pillow` (`pip install python-docx pymupdf Pillow`).

Sin informe de revisión la skill no opera: pedirlo o sugerir ejecutar antes `/revision-procedimientos`.

## Flujo de trabajo

### Paso 1: Recepción y confirmación

1. Identificar el PDF original y el informe de revisión. Comprobar que el código y la revisión del informe coinciden con los del PDF. Si no coinciden, detenerse y avisar.
2. Leer del informe la **recomendación al cliente** y la **revisión siguiente** (sección "Resumen y recomendación"):
   - Rechazado con comentarios → siguiente letra (B → C, C → D).
   - Aprobado con comentarios → Rev. 0 (apto para su uso).
   - Documento en revisión con número (Rev. 1 o más) → número siguiente.
   - Rechazado (sin comentarios) → no generar propuesta: el documento debe rehacerse. Avisar al usuario.
3. Confirmar al usuario, y esperar su respuesta antes de seguir:
   - Documento: código, título, revisión actual y revisión propuesta.
   - Cantidad de observaciones que se incorporarán (todas las OBS que el informe envía al contratista).
   - Archivo de salida: `[código] Rev [nueva] - propuesta corregida.docx`, en la carpeta del PDF o en la que indique el usuario.
   - Carpeta de trabajo para la extracción: `_trabajo/[código]/` junto al PDF.
   - Método: **A** (edición de una copia del .docx original) o **B** (reconstrucción desde el PDF). Si es B, avisar que el formato será una reproducción aproximada y que conviene pedir el Word al contratista.

### Paso 2: Extracción del PDF original

```bash
python -I "<skill_dir>/scripts/extract_pdf.py" "<ruta_pdf>" "<carpeta_trabajo>"
```

Salida:
- `full_text.txt`: texto de todas las páginas, separado por página.
- `images/`: cada imagen distinta una sola vez (`pNN_imgNN.ext`, con la página donde aparece primero).
- `image_inventory.txt`: página, dimensiones, cuántas veces se repite y una clasificación sugerida.
- `layout.json`: formato del original: tamaño de página (carta u oficio, no suponer A4), orientación y páginas horizontales, márgenes laterales aproximados, fuente y tamaño del cuerpo, líneas repetidas del encabezado y del pie, e imagen del encabezado (logo).

Leer `full_text.txt` completo antes de escribir. Aunque se use el método A, extraer igual el PDF: sirve para comparar.

Además, **mirar la página 2 o 3 del PDF** (renderizarla con pymupdf y abrirla con Read) para ver cómo es el encabezado: orden de las columnas (código, fecha, revisión, título, logo, página), bordes y fuente. `layout.json` da los textos, la imagen da la disposición.

### Paso 3: Imágenes

La clasificación del script es orientativa (depende del documento):

| Tipo | Pista | Uso |
|---|---|---|
| Encabezado o pie repetido | Se repite en muchas páginas | Encabezado de página |
| Logo | Ancho y bajo, en carátula | Carátula |
| Diagrama o esquema | Grande, aparece una vez | Figura en su sección |
| Flujograma | Mediano o grande, en emergencias o medio ambiente | Su sección |

Mostrar al usuario las imágenes de contenido (con Read) y confirmar dónde va cada una. Si el informe pidió reemplazar un esquema genérico por uno específico, mantener la imagen original y agregar debajo `[FALTA INFORMACIÓN] Reemplazar por el plano o esquema aprobado del tramo`.

### Paso 4: Lectura del informe

Extraer:
- Cada observación: número, sección o página, qué se observa y qué se pide (y la severidad, si está).
- Parámetros técnicos verificados (valores, tolerancias, respaldo).
- Cruce controles ↔ procedimiento (controles huérfanos que hay que agregar).
- Control de cambios verificado.
- Árbol de relacionamiento (documentos que hay que citar o corregir).
- Condiciones del sitio usadas. No suponer otras.

### Paso 5: Generación del .docx

**Regla principal: respetar el formato del original.** Tamaño de página, orientación, márgenes, fuentes, encabezado (logo, código, fecha, revisión, título, "Página X de Y"), pie, numeración de secciones, estilo de tablas y carátula deben verse como en el original. Lo único que cambia de aspecto es lo que la propuesta agrega: la línea de propuesta en el encabezado, el texto azul y las marcas amarillas.

**Método A — con el .docx original (preferido):**
1. Copiar el .docx a la carpeta de salida con el nombre final; nunca modificar el original.
2. Abrir la copia con python-docx y editar en su lugar: agregar párrafos o filas en azul donde corresponda, sin borrar ni rehacer encabezados, pies, estilos ni secciones.
3. Actualizar la revisión en todo el documento con `replace_text_everywhere(doc, "REV.: B", "REV.: C")` (cubre cuerpo, tablas, encabezados y pies). Probar las variantes que use el original ("Rev. B", "REV.: B", "Revisión B").
4. `add_proposal_header(doc)` agrega la línea de propuesta **antes** del encabezado existente, sin tocarlo.

**Método B — solo PDF:**
1. `doc = setup_document_from_layout(layout)` con el `layout.json`: tamaño, orientación, márgenes laterales y fuente del original.
2. `add_header_footer(doc, logo, titulo, codigo, revision, fecha, orden=..., pagina_en=...)`: tabla de encabezado con el mismo orden de columnas que el PDF, logo del encabezado, revisión propuesta y campos de página reales. Pie con las líneas que tenga el original (`pie_lineas_repetidas`).
3. `add_proposal_header(doc)` después de armar el encabezado.
4. Para las páginas horizontales del original (típico en el ARO), `add_landscape_section(doc)` y luego `add_portrait_section(doc)`: las secciones nuevas heredan encabezado y pie.

En ambos métodos, escribir un script de generación en la carpeta de trabajo (no en la carpeta de la skill) que importe los auxiliares. Como `python -I` no agrega la carpeta del script al `sys.path`, agregarla a mano:

```python
import sys
sys.path.insert(0, r"<skill_dir>/scripts")
from docx_helpers import *
from insert_images import insert_images_batch
```

**El contenido de cada sección lo redacta Claude** leyendo el texto original y aplicando las observaciones. Principios:

1. **No eliminar información.** Todo lo del original queda en la propuesta. Si algo se repite, dejarlo completo en una sección y en las otras escribir "ver sección X". Si una observación pide eliminar algo (ej. una nota de edición olvidada), eliminarlo y registrarlo en la trazabilidad.
2. **Mismo orden y numeración de secciones que el original.** Las secciones nuevas se agregan con numeración que no rompa la existente (ej. 7.13 a continuación de 7.12). Los números de sección se pasan como parámetro a los auxiliares (no se suponen).
3. **Cambios visibles para el contratista:**
   - Texto nuevo o modificado en **azul** (`add_added_text`), seguido de la referencia `[OBS-NN]`.
   - Lo que el contratista debe completar, en **amarillo** con `[FALTA INFORMACIÓN]` y una indicación breve de qué falta (ej. `[FALTA INFORMACIÓN] Presión de prueba en psi confirmada por ingeniería`).
   - El texto original sin cambios queda en negro.
4. **No inventar valores técnicos.** Presiones, tolerancias, tiempos, distancias, torques, códigos de documentos y normas solo se escriben si están en el original o en el informe. Si el informe pide definir un valor que nadie ha dado, va `[FALTA INFORMACIÓN]`. El mandante no fija parámetros de ingeniería en nombre del contratista.
5. **ARO original intacto.** La tabla ARO conserva exactamente sus columnas, etapas, formato y contenido; **no se le agregan columnas**. Lo que el informe pida dentro de una etapa existente (un control, energía cero, zona de exclusión) se agrega como texto azul con `[OBS-NN]` en la celda que corresponde.
   - Si el informe pide **valorar el riesgo** (probabilidad P, consecuencia C, riesgo puro RP, jerarquía de controles, controles críticos, riesgo residual RR), se agrega **una tabla aparte justo debajo del ARO** con `add_valoracion_riesgo(doc, etapas, "OBS-NN", after_table=tabla_aro)`: título y nota en azul, una fila por etapa del ARO y todas las celdas en amarillo `[FALTA INFORMACIÓN]`. La valoración la hace el contratista con su propia escala; el mandante nunca pone esos números.
6. **Medio ambiente completo:** todos los aspectos del original más los que agregue el informe.
7. **Imágenes del original incluidas** con `insert_images.py` o `add_image_with_caption`.
8. **Personas y organizaciones:**
   - Nombres del contratista: se mantienen los del original, sin agregar otros.
   - Personas del mandante: solo cargos genéricos ("ITO del mandante", "Administrador de Contrato del mandante").
   - No copiar nombres, clientes, contratos ni faenas de otros documentos.
   - Si el informe detectó restos de otro proyecto (nombres o clientes que no corresponden), reemplazarlos por `[FALTA INFORMACIÓN] Confirmar [cargo/dato]`.
9. **Revisión propuesta en todo el documento:** carátula, encabezados, pie, hoja de firmas y tabla de control de cambios. La fecha del encabezado queda `[FALTA INFORMACIÓN]` (la pone el contratista al emitir).
10. **Marca de propuesta:** primera línea del encabezado de cada página con `PROPUESTA DEL MANDANTE — NO VÁLIDO PARA EJECUTAR` (`add_proposal_header`), sobre el encabezado original, que se conserva. Las firmas (elaboró, revisó, aprobó) quedan con nombre y cargo del original, sin fecha ni firma.
11. **Control de cambios:** agregar la fila de la revisión propuesta, con la descripción "Incorpora observaciones del mandante a la Rev. [actual]: OBS-01 a OBS-NN" y una lista numerada de los cambios por sección. Autor y aprobador quedan `[FALTA INFORMACIÓN]` (los completa el contratista). Columna de descripción ancha (~9.5 cm).
12. **Árbol de relacionamiento:** si el informe pidió citar un prerrequisito u otro documento, agregarlo en Referencias o Alcance, en azul, con su código; si el código no se conoce, `[FALTA INFORMACIÓN]`.
13. **Formato:** el del original (ver regla principal). Nunca imponer una fuente, tamaño de página o márgenes estándar; solo si `layout.json` no trae un dato se usan los valores por omisión de `setup_document`.

### Paso 6: Anexo de trazabilidad

Al final del documento, agregar el anexo **"Trazabilidad de observaciones"** (`add_trazabilidad`), con una fila por cada OBS del informe:

| OBS | Sección del documento | Acción | Detalle |
|---|---|---|---|
| OBS-01 | 7.2 Carpeta de prueba | Incorporada | Se agregan protocolos previos a la CP |
| OBS-14 | 7.8 Presurización | Falta información | Presión de prueba en psi: la debe confirmar ingeniería |
| OBS-26 | Índice | Incorporada | Se elimina la nota de edición |

Acciones posibles: **Incorporada**, **Falta información** (quedó marcada en amarillo), **Incorporada parcialmente** (parte escrita y parte en amarillo), **No aplica** (explicar por qué). Ninguna OBS puede quedar sin fila.

### Paso 7: Verificación

Con un script, abrir el `.docx` y comprobar:
1. Que estén todas las secciones del original (comparar los títulos con `full_text.txt`).
2. Que todas las OBS del informe aparezcan en el anexo de trazabilidad, y cada `[OBS-NN]` citado en el texto exista en el informe.
3. Que la revisión propuesta sea la misma en carátula, encabezado, pie y control de cambios, y que no quede la revisión anterior como vigente.
4. Que no aparezcan nombres de clientes, contratos o personas distintos de los del original.
5. Cantidad de tablas, imágenes, marcas `[FALTA INFORMACIÓN]` y referencias `[OBS-NN]`.
6. **Formato:** cada sección tiene encabezado (no vacío, con la línea de propuesta una sola vez, el logo y los campos PAGE y NUMPAGES) y pie si el original lo tenía; tamaño de página, orientación y fuente del cuerpo iguales a `layout.json`.
7. **Comparación visual:** si hay Word o LibreOffice, convertir la propuesta a PDF, renderizar la página 2 o 3 de ambos documentos y mirarlas con Read. El encabezado y el aspecto general deben coincidir.

Informar al usuario: ruta del archivo, tamaño, secciones, tablas, imágenes, marcas amarillas, y cuántas OBS quedaron incorporadas, parcialmente, con falta de información o no aplicables.

### Paso 8: Commit

Si la carpeta es un repositorio Git, hacer commit del `.docx` y del script de generación (no de `_trabajo/images/` si pesa mucho; en ese caso agregarlo a `.gitignore`).

## Scripts auxiliares

En `<skill_dir>/scripts/`:

| Script | Función |
|---|---|
| `extract_pdf.py` | Extrae texto por página, imágenes únicas con inventario y el formato del original (`layout.json`) |
| `docx_helpers.py` | Formato desde `layout.json`, encabezado y pie con campos de página, secciones horizontales, reemplazo de revisión en todo el .docx, texto azul de cambios, `[FALTA INFORMACIÓN]` en amarillo, tablas, carátula, línea de propuesta, valoración del riesgo bajo el ARO, control de cambios, trazabilidad, revisión siguiente |
| `insert_images.py` | Inserta imágenes en un `.docx` después de un título |

## Relación con `/revision-procedimientos`

```
PDF original
    │
    ▼
/revision-procedimientos ──► Informe (.md/.txt) + nota interna
    │
    ▼
/genera-procedimiento-corregido ──► Propuesta corregida (.docx) con trazabilidad OBS
    │
    ▼
Contratista completa lo amarillo, firma y emite la revisión siguiente
```

## Notas

- Un documento a la vez. No generar el siguiente hasta que el usuario apruebe el actual.
- La propuesta no es definitiva: el contratista completa lo marcado en amarillo, revisa lo azul, firma y emite.
- Si el usuario pide cambios a la propuesta, editar el `.docx` puntualmente con python-docx, sin regenerarlo completo, y actualizar la fila de trazabilidad que corresponda.
