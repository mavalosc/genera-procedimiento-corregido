# Generación de procedimiento corregido

Skill para generar un documento .docx corregido a partir de un procedimiento original (PDF) y su informe de revisión (generado por `/revision-procedimientos`). Produce un documento listo para devolver al contratista, con todas las correcciones integradas y las secciones donde falta información marcadas en amarillo con `[FALTA INFORMACIÓN]`.

Triggers: `/genera-procedimiento-corregido`, "genera el procedimiento corregido", "genera el documento con las correcciones", "genera el Rev C".

## Requisitos previos

1. **Procedimiento original** en PDF (el que fue revisado).
2. **Informe de revisión** en formato .md (generado por `/revision-procedimientos`), con hallazgos numerados OBS-01 a OBS-NN.
3. **python-docx** instalado (`pip install python-docx`).
4. **PyMuPDF** instalado (`pip install pymupdf`) para extraer texto e imágenes del PDF.
5. **Pillow** instalado (`pip install Pillow`) para procesar imágenes.

## Flujo de trabajo

### Paso 1: Recepción y confirmación

Al recibir la solicitud:
1. Identificar el PDF original y el informe de revisión.
2. Confirmar al usuario:
   - Qué documento se va a generar (título, código, revisión nueva).
   - Cuántos hallazgos tiene el informe.
   - Formato de salida (.docx).
3. Esperar confirmación antes de continuar.

### Paso 2: Extracción del PDF original

Ejecutar `scripts/extract_pdf.py` para obtener:
- **Texto completo** de cada página → archivo `.txt`.
- **Imágenes** (logos, diagramas, flujogramas) → carpeta de imágenes.
- **Inventario de imágenes** con página, tamaño y descripción.

```bash
python -I "<skill_dir>/scripts/extract_pdf.py" "<ruta_pdf>" "<carpeta_salida>"
```

Salida:
- `<carpeta_salida>/full_text.txt` — texto de todas las páginas.
- `<carpeta_salida>/images/` — imágenes extraídas.
- `<carpeta_salida>/image_inventory.txt` — inventario con página y dimensiones.

### Paso 3: Identificación de imágenes clave

Revisar las imágenes extraídas y clasificarlas:

| Tipo | Criterio de identificación | Uso en el documento |
|---|---|---|
| Logo del mandante | Aparece en p.1, tamaño pequeño (~200x60) | Carátula / encabezado |
| Logo del contratista | Aparece en p.2, tamaño mediano (~800x300) | Carátula |
| Encabezado repetido | Mismo tamaño en todas las páginas (~310x137) | Encabezado de página |
| Diagrama técnico | Imagen grande (>1000px ancho), aparece una vez | Figura del procedimiento |
| Flujograma de emergencia | Imagen mediana, aparece en secciones 10-11 | Sección de emergencias |
| Flujograma ambiental | Imagen mediana, aparece en sección 9 | Sección de medio ambiente |

Mostrar las imágenes al usuario (con Read) para confirmar su clasificación.

### Paso 4: Lectura del informe de revisión

Leer el informe de revisión .md y extraer:
- Lista de hallazgos con número, severidad, dimensión, sección y recomendación.
- Parámetros técnicos verificados.
- Tabla de cruce controles ↔ procedimiento.
- Control de cambios verificado.

### Paso 5: Generación del documento .docx

Ejecutar `scripts/generate_docx.py` como base, pero **el contenido de cada sección lo escribe Claude directamente** leyendo el texto original y aplicando las correcciones. El script provee las funciones auxiliares.

**Principios de generación:**

1. **No eliminar información.** Todo lo que estaba en el original debe estar en el nuevo. Si hay redundancia, dejar el contenido completo en una sección y en las demás referenciar con "ver sección X".

2. **Imágenes del original incluidas.** Usar `scripts/insert_images.py` para insertar las imágenes extraídas del PDF.

3. **ARO completo.** La tabla de Análisis de Riesgo Operacional debe contener TODAS las etapas del original, con todas las columnas: etapa, actividad, peligros, consecuencias, controles. Las correcciones del informe (evaluación de riesgo, jerarquía de controles, controles críticos) se agregan como columnas o filas adicionales.

4. **Medio Ambiente completo.** Las tablas ambientales deben contener todos los aspectos del original, más los que agregue el informe.

5. **Formato legible:**
   - Fuente: Calibri 11 pt para cuerpo, 14 pt para Heading 1, 12 pt para Heading 2.
   - Interlineado: 1.15.
   - Márgenes: 2.5 cm superior/inferior, 2 cm laterales.
   - Tablas: fuente 9-10 pt, bordes visibles.

6. **Nombres del mandante:** no incluir nombres propios de personas del mandante. Usar cargos genéricos ("ITO del mandante", "Administrador de Contrato del mandante"). Los nombres del contratista sí se incluyen (son los autores del documento).

7. **Marcado de información faltante:** usar resaltado amarillo con texto `[FALTA INFORMACIÓN]`. Aplicar donde:
   - El informe indica que falta un valor (presión, tolerancia, código de documento, etc.).
   - El original dejaba un campo vacío o con "por completar".
   - El informe recomienda agregar algo que no existe en el original ni se puede inferir.

8. **Control de cambios:** actualizar la tabla con la nueva revisión, indicando qué observaciones se incorporaron, en formato de ítems numerados. Columna de descripción ancha (~9.5 cm).

9. **Revisión del documento:** la revisión nueva es la siguiente letra (B→C, C→D, etc.). En todo el documento, actualizar la revisión en encabezados, carátula, pie y tabla de control de cambios.

### Paso 6: Verificación

Después de generar:
1. Abrir el .docx con python-docx y contar párrafos, tablas, imágenes.
2. Verificar que las secciones del original están todas presentes.
3. Informar al usuario el resultado: tamaño del archivo, número de secciones, tablas, imágenes y marcas `[FALTA INFORMACIÓN]`.

### Paso 7: Commit

Hacer commit del archivo generado con mensaje descriptivo.

## Scripts auxiliares

Los scripts están en `<skill_dir>/scripts/`:

| Script | Función |
|---|---|
| `extract_pdf.py` | Extrae texto e imágenes de un PDF |
| `docx_helpers.py` | Funciones auxiliares para python-docx (estilos, resaltado, tablas) |
| `insert_images.py` | Inserta imágenes en un .docx existente |

## Interacción con `/revision-procedimientos`

Esta skill se usa DESPUÉS de `/revision-procedimientos`. El flujo completo es:

```
PDF original
    │
    ▼
/revision-procedimientos  →  Informe de revisión (.md)
    │                              │
    ▼                              ▼
/genera-procedimiento-corregido  →  Documento corregido (.docx)
```

El informe de revisión es el input principal. Sin él, la skill no puede operar.

## Notas

- Trabajar un documento a la vez. No generar el siguiente hasta que el usuario apruebe el actual.
- El documento generado NO es definitivo: es una propuesta para que el contratista lo complete (donde dice `[FALTA INFORMACIÓN]`) y lo devuelva como la siguiente revisión.
- Si el usuario pide cambios al documento generado, aplicarlos directamente al .docx con python-docx (edición puntual, no regeneración completa).
