# genera-procedimiento-corregido

Skill para Claude que genera, desde el lado del mandante, una **propuesta corregida** (.docx) de un procedimiento de trabajo ya revisado. Toma el documento original del contratista y el informe de [revision-procedimientos](https://github.com/mavalosc/revision-procedimientos), incorpora cada observación OBS-NN y deja marcado lo que el contratista debe completar antes de emitir la revisión siguiente.

## Qué hace

| Aspecto | Cómo lo resuelve |
|---|---|
| **Formato del original** | Si existe el Word del contratista, edita una copia y conserva estilos, encabezados, pies y tablas. Si solo hay PDF, reproduce tamaño de página, orientación, márgenes, fuente, encabezado (logo, código, fecha, revisión, título, página X de Y) y pie |
| **Cambios visibles** | Texto nuevo o modificado en azul con su referencia `[OBS-NN]`; lo que falta, en amarillo con `[FALTA INFORMACIÓN]` y qué falta |
| **Sin pérdida de información** | Mantiene todas las secciones, el orden y la numeración del original, el ARO original sin columnas agregadas (la valoración del riesgo que pida el informe va en una tabla aparte, debajo) y las imágenes |
| **Sin valores inventados** | Presiones, tolerancias, tiempos, códigos y normas solo si están en el original o en el informe |
| **Revisión siguiente** | La calcula según la recomendación del informe (rechazado con comentarios → letra siguiente; aprobado con comentarios → 0; revisiones numéricas → número siguiente) y la actualiza en carátula, encabezado, pie y control de cambios |
| **Marca de propuesta** | Primera línea del encabezado: "PROPUESTA DEL MANDANTE — NO VÁLIDO PARA EJECUTAR"; firmas sin fecha |
| **Trazabilidad** | Anexo con una fila por cada OBS: sección, acción (incorporada, parcialmente, falta información, no aplica) y detalle |
| **Verificación** | Secciones contra el original, cobertura de OBS, revisión única, nombres ajenos, encabezado y pie presentes, comparación visual de páginas |

## Requisitos

- Procedimiento original: el `.docx` del contratista (preferido) o el PDF revisado.
- Informe de revisión de `revision-procedimientos` v1.4 o posterior (`.md` o `.txt`).
- Python 3 con `python-docx`, `pymupdf` y `Pillow`:

```bash
pip install python-docx pymupdf Pillow
```

## Scripts

| Script | Función |
|---|---|
| `scripts/extract_pdf.py` | Texto por página, imágenes únicas con inventario y formato del original (`layout.json`) |
| `scripts/docx_helpers.py` | Formato desde `layout.json`, encabezado y pie, secciones horizontales, reemplazo de revisión, texto azul, marcas amarillas, control de cambios, trazabilidad y revisión siguiente |
| `scripts/insert_images.py` | Inserta imágenes después de un título en un `.docx` existente |

## Instalación

**Claude Code (personal):**
```bash
cp -r genera-procedimiento-corregido ~/.claude/skills/genera-procedimiento-corregido/
```

**Claude Code (proyecto):**
```bash
cp -r genera-procedimiento-corregido .claude/skills/genera-procedimiento-corregido/
```

**claude.ai web:**
Comprimir la carpeta en un `.zip` y subirla en **Customize → Skills**.

Se activa con `/genera-procedimiento-corregido` o pidiendo "genera el procedimiento corregido", "genera la Rev. C".

## Historial de versiones

- **1.2 (2026-12-16):** el ARO original no se modifica: la valoración del riesgo (P, C, RP, jerarquía, controles críticos, RR) va en una tabla aparte bajo el ARO, en amarillo para que la complete el contratista. Las tablas nuevas toman el estilo del original (antes, encabezado azul y Calibri fijos). Se retira la referencia al resumen de comentarios de `revision-procedimientos`.
- **1.1 (2026-12-16):** respeta el formato del original: edita una copia del Word del contratista cuando existe, y si solo hay PDF reproduce página, márgenes, fuente, encabezado con logo y campos de página, pie y secciones horizontales (`layout.json`). La línea de propuesta se agrega sobre el encabezado sin borrarlo. Texto de cambios en azul con `[OBS-NN]`, anexo de trazabilidad, revisión siguiente según la nomenclatura de `revision-procedimientos`, imágenes sin duplicados y verificación final.
- **1.0 (2026-12-16):** versión inicial: extracción del PDF, reconstrucción del documento con marcas `[FALTA INFORMACIÓN]`, carátula, control de cambios, hoja de recepción y evaluación.

## Licencia

[MIT](LICENSE)
