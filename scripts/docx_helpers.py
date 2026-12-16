#!/usr/bin/env python3
"""
docx_helpers.py — Funciones auxiliares reutilizables para generar documentos
.docx de procedimientos de trabajo con python-docx.

Provee:
- Configuración de página y estilos
- Funciones para agregar texto con resaltado amarillo [FALTA INFORMACIÓN]
- Funciones para crear tablas con formato profesional
- Encabezados y pies de página
- Control de cambios

Dependencias: python-docx, Pillow
"""

from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import re


# ============================================================
# CONFIGURACIÓN DE PÁGINA
# ============================================================

def setup_document(
    title: str = "",
    font_name: str = "Calibri",
    font_size: int = 11,
    line_spacing: float = 1.15,
    margin_top: float = 2.5,
    margin_bottom: float = 2.5,
    margin_left: float = 2.0,
    margin_right: float = 2.0,
) -> Document:
    """Crea un Document con la configuración de página estándar."""
    doc = Document()

    # Estilo Normal
    style = doc.styles["Normal"]
    font = style.font
    font.name = font_name
    font.size = Pt(font_size)
    pf = style.paragraph_format
    pf.space_after = Pt(6)
    pf.line_spacing = line_spacing

    # Estilos de encabezado
    for level, size, bold in [(1, 14, True), (2, 12, True), (3, 11, True)]:
        h_style = doc.styles[f"Heading {level}"]
        h_style.font.name = font_name
        h_style.font.size = Pt(size)
        h_style.font.bold = bold
        h_style.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
        h_style.paragraph_format.space_before = Pt(12)
        h_style.paragraph_format.space_after = Pt(6)

    # Márgenes
    section = doc.sections[0]
    section.top_margin = Cm(margin_top)
    section.bottom_margin = Cm(margin_bottom)
    section.left_margin = Cm(margin_left)
    section.right_margin = Cm(margin_right)

    return doc


# ============================================================
# RESALTADO AMARILLO — [FALTA INFORMACIÓN]
# ============================================================

FALTA_INFO = "[FALTA INFORMACIÓN]"


def add_run_highlighted(paragraph, text: str, highlight_color: str = "yellow",
                        bold: bool = False, font_size: int = None,
                        font_name: str = None):
    """Agrega un run con resaltado de color al párrafo."""
    run = paragraph.add_run(text)
    rPr = run._r.get_or_add_rPr()
    highlight = OxmlElement("w:highlight")
    highlight.set(qn("w:val"), highlight_color)
    rPr.append(highlight)
    if bold:
        run.bold = True
    if font_size:
        run.font.size = Pt(font_size)
    if font_name:
        run.font.name = font_name
    return run


def add_text_with_placeholders(paragraph, text: str, bold: bool = False,
                               font_size: int = None):
    """
    Agrega texto a un párrafo. Si contiene [FALTA INFORMACIÓN], esas partes
    se resaltan en amarillo automáticamente. El resto va como texto normal.
    """
    parts = text.split(FALTA_INFO)
    for i, part in enumerate(parts):
        if part:
            run = paragraph.add_run(part)
            if bold:
                run.bold = True
            if font_size:
                run.font.size = Pt(font_size)
        if i < len(parts) - 1:
            add_run_highlighted(paragraph, FALTA_INFO, bold=bold, font_size=font_size)


def add_paragraph_with_placeholders(doc_or_parent, text: str, style: str = None,
                                    bold: bool = False, alignment=None):
    """Agrega un párrafo completo con resaltado automático de [FALTA INFORMACIÓN]."""
    p = doc_or_parent.add_paragraph(style=style)
    if alignment:
        p.alignment = alignment
    add_text_with_placeholders(p, text, bold=bold)
    return p


# ============================================================
# TEXTO NUEVO O MODIFICADO (AZUL) CON REFERENCIA [OBS-NN]
# ============================================================

COLOR_CAMBIO = RGBColor(0x1F, 0x4E, 0xB4)


def add_added_text(paragraph, text: str, obs: str = None, bold: bool = False,
                   font_size: int = None):
    """
    Agrega texto nuevo o modificado en azul. Si se indica obs (ej. "OBS-19" o
    "OBS-19, OBS-21"), agrega al final la referencia [OBS-NN] en azul.
    Las partes [FALTA INFORMACIÓN] quedan resaltadas en amarillo.
    """
    parts = text.split(FALTA_INFO)
    for i, part in enumerate(parts):
        if part:
            run = paragraph.add_run(part)
            run.font.color.rgb = COLOR_CAMBIO
            run.bold = bold
            if font_size:
                run.font.size = Pt(font_size)
        if i < len(parts) - 1:
            add_run_highlighted(paragraph, FALTA_INFO, bold=bold, font_size=font_size)
    if obs:
        run = paragraph.add_run(f" [{obs}]")
        run.font.color.rgb = COLOR_CAMBIO
        run.bold = True
        if font_size:
            run.font.size = Pt(font_size)
    return paragraph


def add_added_paragraph(doc_or_parent, text: str, obs: str = None,
                        style: str = None):
    """Párrafo completo nuevo o modificado, en azul, con referencia [OBS-NN]."""
    p = doc_or_parent.add_paragraph(style=style)
    add_added_text(p, text, obs=obs)
    return p


# ============================================================
# ENCABEZADO DE PROPUESTA
# ============================================================

PROPUESTA = "PROPUESTA DEL MANDANTE — NO VÁLIDO PARA EJECUTAR"


def add_proposal_header(doc):
    """
    Agrega la marca de propuesta como PRIMERA línea del encabezado de cada
    sección, sin borrar ni modificar el encabezado existente (logo, tabla,
    código, revisión, página). Idempotente: no la duplica.
    """
    for section in doc.sections:
        for header in (section.header, section.first_page_header):
            if header.is_linked_to_previous and section is not doc.sections[0]:
                continue
            if any(PROPUESTA in p.text for p in header.paragraphs):
                continue
            new_p = OxmlElement("w:p")
            body = header._element
            body.insert(0, new_p)
            from docx.text.paragraph import Paragraph
            p = Paragraph(new_p, header)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(PROPUESTA)
            run.bold = True
            run.font.size = Pt(8)
            run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)


# ============================================================
# FORMATO TOMADO DEL ORIGINAL
# ============================================================

def setup_document_from_layout(layout: dict, margin_top: float = 2.5,
                               margin_bottom: float = 2.0) -> Document:
    """
    Crea un Document con el tamaño, orientación, márgenes laterales y fuente
    del original, según layout.json de extract_pdf.py. Usar solo cuando NO
    existe el .docx original del contratista.
    """
    font = layout.get("fuente_cuerpo") or "Calibri"
    # Los PDF suelen nombrar la fuente con sufijos (ej. "Arial-BoldMT", "ABCDEF+Calibri")
    font = re.sub(r"^[A-Z]{6}\+", "", font)
    font = re.split(r"[-,]", font)[0]
    font = re.sub(r"(MT|PS)$", "", font) or "Calibri"
    doc = setup_document(
        font_name=font,
        font_size=int(layout.get("tamano_cuerpo_pt") or 11),
        margin_top=margin_top,
        margin_bottom=margin_bottom,
        margin_left=layout.get("margen_izquierdo_cm_aprox") or 2.0,
        margin_right=layout.get("margen_derecho_cm_aprox") or 2.0,
    )
    size = layout.get("page_size_cm")
    section = doc.sections[0]
    if size:
        corto, largo = sorted(size)
        if layout.get("orientation_predominante") == "horizontal":
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width, section.page_height = Cm(largo), Cm(corto)
        else:
            section.page_width, section.page_height = Cm(corto), Cm(largo)
    return doc


def add_landscape_section(doc):
    """Inicia una sección horizontal (ej. para el ARO) que conserva encabezado y pie."""
    from docx.enum.section import WD_SECTION
    prev = doc.sections[-1]
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = max(prev.page_width, prev.page_height), \
        min(prev.page_width, prev.page_height)
    return sec


def add_portrait_section(doc):
    """Vuelve a orientación vertical después de una sección horizontal."""
    from docx.enum.section import WD_SECTION
    prev = doc.sections[-1]
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = min(prev.page_width, prev.page_height), \
        max(prev.page_width, prev.page_height)
    return sec


def _add_field(paragraph, instr: str, font_size: int = None,
               bold: bool = False, font_name: str = None):
    """Inserta un campo de Word (PAGE, NUMPAGES) en el párrafo."""
    run = paragraph.add_run()
    run.bold = bold
    if font_size:
        run.font.size = Pt(font_size)
    if font_name:
        run.font.name = font_name
    for tag, attr in (("w:fldChar", "begin"), ("w:instrText", instr),
                      ("w:fldChar", "separate"), ("w:t", "1"),
                      ("w:fldChar", "end")):
        el = OxmlElement(tag)
        if tag == "w:fldChar":
            el.set(qn("w:fldCharType"), attr)
        else:
            el.set(qn("xml:space"), "preserve")
            el.text = f" {attr} " if tag == "w:instrText" else attr
        run._r.append(el)


def add_header_footer(doc, logo_path: str = None, titulo: str = "",
                      codigo: str = "", revision: str = "", fecha: str = "",
                      footer_text: str = "", font_size: int = 8,
                      orden: tuple = ("datos", "titulo", "logo"),
                      pagina_en: str = "logo",
                      col_widths_cm: tuple = (4.5, 8, 4.5),
                      font_name: str = "Arial"):
    """
    Reconstruye el encabezado del original como tabla de 3 columnas y el pie,
    en todas las secciones. Usar solo cuando NO existe el .docx original.

    orden: posición de las columnas, combinando "datos" (código, fecha,
      revisión, una fila cada uno), "titulo" y "logo". Copiar el orden que se
      ve en la página 2 o 3 del PDF.
    pagina_en: columna donde va "PÁGINA X DE Y" ("datos" o "logo").
    """
    import os
    section = doc.sections[0]
    header = section.header
    header.is_linked_to_previous = False
    for p in list(header.paragraphs):
        p._element.getparent().remove(p._element)

    usable = section.page_width - section.left_margin - section.right_margin
    table = header.add_table(rows=3, cols=3, width=usable)
    set_table_borders(table)
    for row in table.rows:
        for c, w in zip(row.cells, col_widths_cm):
            c.width = Cm(w)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    def runf(p, text, bold=True, size=font_size):
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        r.font.name = font_name
        return r

    def put_page(p):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        runf(p, "PÁGINA ")
        _add_field(p, "PAGE", font_size, True, font_name)
        runf(p, " DE ")
        _add_field(p, "NUMPAGES", font_size, True, font_name)

    for col, kind in enumerate(orden):
        cells = [table.cell(r, col) for r in range(3)]
        if kind == "datos":
            filas = [codigo, f"FECHA: {fecha}" if fecha else "FECHA: " + FALTA_INFO,
                     f"REV.: {revision}"]
            for c, texto in zip(cells, filas):
                p = c.paragraphs[0]
                if FALTA_INFO in texto:
                    runf(p, texto.replace(FALTA_INFO, ""))
                    add_run_highlighted(p, FALTA_INFO, bold=True, font_size=font_size)
                else:
                    runf(p, texto)
            if pagina_en == "datos":
                put_page(cells[2].add_paragraph())
        elif kind == "titulo":
            m = cells[0].merge(cells[2])
            p = m.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            runf(p, titulo, size=font_size + 2)
        elif kind == "logo":
            if pagina_en == "logo":
                m = cells[0].merge(cells[1])
                put_page(cells[2].paragraphs[0])
            else:
                m = cells[0].merge(cells[2])
            p = m.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if logo_path and os.path.exists(logo_path):
                p.add_run().add_picture(logo_path, width=Cm(col_widths_cm[col] - 0.8))
            else:
                add_run_highlighted(p, "[LOGO: " + FALTA_INFO + "]", font_size=font_size)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if footer_text:
        add_text_with_placeholders(fp, footer_text, font_size=font_size)

    # Las demás secciones heredan encabezado y pie
    for sec in doc.sections[1:]:
        sec.header.is_linked_to_previous = True
        sec.footer.is_linked_to_previous = True


# ============================================================
# EDICIÓN DEL .DOCX ORIGINAL (método preferido)
# ============================================================

def iter_all_paragraphs(doc):
    """Todos los párrafos: cuerpo, tablas (anidadas), encabezados y pies."""
    def from_container(container):
        for p in container.paragraphs:
            yield p
        for t in container.tables:
            for row in t.rows:
                for cell in row.cells:
                    yield from from_container(cell)
    yield from from_container(doc)
    for sec in doc.sections:
        for part in (sec.header, sec.footer, sec.first_page_header,
                     sec.first_page_footer, sec.even_page_header,
                     sec.even_page_footer):
            if not part.is_linked_to_previous:
                yield from from_container(part)


def replace_text_everywhere(doc, old: str, new: str) -> int:
    """
    Reemplaza texto en todo el documento (cuerpo, tablas, encabezados y pies)
    conservando el formato del primer run afectado. Útil para actualizar la
    revisión ("Rev. B" → "Rev. C") en el .docx original. Retorna cuántos
    párrafos cambió.
    """
    changed = 0
    for p in iter_all_paragraphs(doc):
        if old not in p.text:
            continue
        # Caso simple: el texto está dentro de un solo run
        done = False
        for run in p.runs:
            if old in run.text:
                run.text = run.text.replace(old, new)
                done = True
        if not done and p.runs:
            # El texto está repartido en varios runs: juntar en el primero
            full = p.text.replace(old, new)
            for run in p.runs[1:]:
                run.text = ""
            p.runs[0].text = full
        changed += 1
    return changed


# ============================================================
# TABLAS
# ============================================================

def create_table(doc, headers: list, rows: list, col_widths: list = None,
                 header_color: str = "D9D9D9", font_size: int = 9,
                 autofit: bool = True, font_name: str = None,
                 header_font_color: RGBColor = None) -> "Table":
    """
    Crea una tabla con encabezado sombreado y bordes. Por omisión usa la
    fuente del estilo Normal y encabezado gris con texto negro; ajustar
    header_color y font_name para que coincida con las tablas del original.

    headers: lista de strings para la fila de encabezado.
    rows: lista de listas de strings (cada sublista es una fila).
    col_widths: lista de anchos en Cm (opcional).
    header_color: color hex del fondo del encabezado.
    """
    n_cols = len(headers)
    table = doc.add_table(rows=1 + len(rows), cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Bordes
    set_table_borders(table)

    # Encabezado
    hdr_row = table.rows[0]
    for i, header_text in enumerate(headers):
        cell = hdr_row.cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(header_text)
        run.bold = True
        run.font.size = Pt(font_size)
        if header_font_color is not None:
            run.font.color.rgb = header_font_color
        if font_name:
            run.font.name = font_name
        set_cell_shading(cell, header_color)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Filas de datos
    for row_idx, row_data in enumerate(rows):
        row = table.rows[row_idx + 1]
        for col_idx, cell_text in enumerate(row_data):
            if col_idx >= n_cols:
                break
            cell = row.cells[col_idx]
            cell.text = ""
            p = cell.paragraphs[0]
            # Manejar [FALTA INFORMACIÓN]
            if FALTA_INFO in str(cell_text):
                add_text_with_placeholders(p, str(cell_text), font_size=font_size)
            else:
                run = p.add_run(str(cell_text))
                run.font.size = Pt(font_size)
                if font_name:
                    run.font.name = font_name

    # Anchos de columna (Word respeta el ancho de la grilla, no solo el de la celda)
    if col_widths:
        table.autofit = False
        grid = table._tbl.tblGrid
        for i, width in enumerate(col_widths):
            if i < len(grid.gridCol_lst):
                grid.gridCol_lst[i].w = Cm(width)
            for row in table.rows:
                row.cells[i].width = Cm(width)
    elif not autofit:
        table.autofit = False

    return table


def set_table_borders(table, color: str = "000000", size: str = "4"):
    """Aplica bordes visibles a toda la tabla."""
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    borders = OxmlElement("w:tblBorders")
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), size)
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), color)
        borders.append(border)
    tblPr.append(borders)
    if tbl.tblPr is None:
        tbl.append(tblPr)


def set_cell_shading(cell, color: str):
    """Aplica color de fondo a una celda."""
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), color)
    cell._tc.get_or_add_tcPr().append(shading)


def add_cell_with_placeholders(cell, text: str, font_size: int = 9,
                               bold: bool = False):
    """Reemplaza el contenido de una celda, resaltando [FALTA INFORMACIÓN]."""
    cell.text = ""
    p = cell.paragraphs[0]
    add_text_with_placeholders(p, text, bold=bold, font_size=font_size)



# ============================================================
# VALORACIÓN DEL RIESGO (tabla aparte, bajo el ARO original)
# ============================================================

COLUMNAS_VALORACION = ["Etapa", "P", "C", "RP", "Jerarquía de controles",
                       "Controles críticos (verificador y frecuencia)", "RR"]


def add_valoracion_riesgo(doc, etapas: list, obs: str, after_table=None,
                          titulo: str = "Valoración del riesgo",
                          header_color: str = "D9D9D9", font_size: int = 9,
                          col_widths: list = (3.6, 2.0, 2.0, 2.0, 2.6, 3.4, 2.0)):
    """
    Agrega, DEBAJO del ARO original y sin modificarlo, una tabla aparte con la
    valoración del riesgo que pidió el informe: P (probabilidad), C
    (consecuencia), RP (riesgo puro), jerarquía de controles, controles
    críticos y RR (riesgo residual). Una fila por etapa del ARO original.

    etapas: nombres de las etapas, tal como están en el ARO ("1. Planificación…").
    obs: observación que lo pide ("OBS-17").
    after_table: la tabla ARO del documento (método A). Si se da, el título,
      una nota y la tabla se insertan justo después de ella, con su mismo
      estilo de tabla; si no, se agregan al final del documento.

    El título y la nota van en azul con [OBS-NN]; las celdas de valoración, en
    amarillo con [FALTA INFORMACIÓN]: el contratista las completa con su
    propia escala. El mandante no asigna estos valores.
    """
    from docx.text.paragraph import Paragraph
    p_tit = doc.add_paragraph()
    p_tit.paragraph_format.space_before = Pt(12)
    add_added_text(p_tit, titulo, obs=obs, bold=True)
    p_nota = doc.add_paragraph()
    add_added_text(p_nota, "Completar con la matriz de valoración del contratista "
                   "(escala de P y C, cálculo de RP y RR). Por cada etapa del "
                   "ARO: valoración antes y después de los controles, tipo de "
                   "control según la jerarquía (eliminación, sustitución, "
                   "ingeniería, administrativo, EPP) y controles críticos con "
                   "verificador y frecuencia.", obs=obs, font_size=font_size)
    filas = [[e] + [FALTA_INFO] * (len(COLUMNAS_VALORACION) - 1) for e in etapas]
    table = create_table(doc, COLUMNAS_VALORACION, filas, col_widths=list(col_widths),
                         header_color=header_color, font_size=font_size)
    # Encabezados en azul: son columnas nuevas propuestas
    for cell in table.rows[0].cells:
        for r in cell.paragraphs[0].runs:
            r.font.color.rgb = COLOR_CAMBIO
    if after_table is not None:
        import copy
        style = after_table._tbl.tblPr.find(qn("w:tblStyle"))
        if style is not None:
            table._tbl.tblPr.insert(0, copy.deepcopy(style))
        anchor = after_table._tbl
        for el in (p_tit._p, p_nota._p, table._tbl):
            anchor.addnext(el)
            anchor = el
    return table

# ============================================================
# CARÁTULA Y ENCABEZADOS
# ============================================================

def add_caratula(doc, logo_contratista: str = None, logo_mandante: str = None,
                 titulo: str = "", codigo: str = "", revision: str = "",
                 fecha: str = "", contratista: str = "", proyecto: str = "",
                 contrato: str = "", faena: str = "",
                 firmas: list = None):
    """
    Agrega una página de carátula estándar.

    firmas: lista de dicts con keys: rol, nombre, cargo, fecha
    """
    # Logo mandante
    if logo_mandante and __import__("os").path.exists(logo_mandante):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(logo_mandante, width=Cm(5))

    # Logo contratista
    if logo_contratista and __import__("os").path.exists(logo_contratista):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(logo_contratista, width=Cm(8))

    # Título
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("PROCEDIMIENTO DE TRABAJO SEGURO")
    run.bold = True
    run.font.size = Pt(14)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f'"{titulo}"')
    run.bold = True
    run.font.size = Pt(14)

    # Metadata
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"{contratista} — {fecha}")
    run.font.size = Pt(11)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f'PROYECTO "{proyecto}"')
    run.font.size = Pt(11)

    if contrato:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f"Contrato N.º {contrato} — {faena}")
        run.font.size = Pt(11)

    # Código y revisión
    info_table = create_table(
        doc,
        headers=["Campo", "Detalle"],
        rows=[
            ["Código", codigo],
            ["Revisión", revision],
            ["Fecha", fecha],
        ],
        col_widths=[4, 12],
    )

    # Tabla de firmas
    if firmas:
        doc.add_paragraph()
        firma_headers = ["", "Nombre", "Cargo", "Fecha", "Firma"]
        firma_rows = []
        for f in firmas:
            firma_rows.append([
                f.get("rol", ""),
                f.get("nombre", ""),
                f.get("cargo", ""),
                f.get("fecha", ""),
                "",
            ])
        create_table(doc, headers=firma_headers, rows=firma_rows, col_widths=[3, 4, 3, 2, 3])

    # Salto de página
    doc.add_page_break()


# ============================================================
# CONTROL DE CAMBIOS
# ============================================================

def add_control_de_cambios(doc, revisiones: list, numero_seccion: str = "",
                           titulo: str = "Control de Cambios"):
    """
    Agrega la tabla de control de cambios.

    revisiones: lista de dicts con keys: rev, fecha, autor, descripcion, aprobador
    numero_seccion: número que tiene la sección en el original (ej. "12").
    """
    doc.add_heading(f"{numero_seccion}. {titulo}" if numero_seccion else titulo,
                    level=1)

    headers = ["Rev.", "Fecha", "Autor", "Descripción del cambio", "Aprobador"]
    rows = []
    for r in revisiones:
        rows.append([
            r.get("rev", ""),
            r.get("fecha", ""),
            r.get("autor", FALTA_INFO),
            r.get("descripcion", ""),
            r.get("aprobador", FALTA_INFO),
        ])

    create_table(doc, headers=headers, rows=rows,
                 col_widths=[1.2, 2.5, 2.5, 9.5, 2.5], font_size=9)


# ============================================================
# SECCIONES ESTÁNDAR FINALES
# ============================================================

def add_recepcion(doc, titulo_procedimiento: str = "", max_personas: int = 15,
                  numero_seccion: str = ""):
    """Agrega la sección de Recepción del Procedimiento con tabla de firmas."""
    titulo = "Recepción del Procedimiento"
    doc.add_heading(f"{numero_seccion}. {titulo}" if numero_seccion else titulo,
                    level=1)
    p = doc.add_paragraph()
    add_text_with_placeholders(
        p,
        f'Declaro haber recibido, leído y comprendido el contenido del procedimiento '
        f'"{titulo_procedimiento}". Me comprometo a cumplir las instrucciones, '
        f'controles y medidas de seguridad establecidas.'
    )

    headers = ["N°", "Nombre completo", "RUT", "Cargo", "Firma", "Fecha"]
    rows = [[str(i), "", "", "", "", ""] for i in range(1, max_personas + 1)]
    create_table(doc, headers=headers, rows=rows,
                 col_widths=[1, 4, 2.5, 3, 3, 2], font_size=9)


def add_evaluacion(doc, preguntas: list = None, numero_seccion: str = ""):
    """
    Agrega la sección de Evaluación del Procedimiento.

    preguntas: lista de strings. Si no se dan, se ponen preguntas genéricas.
    Las preguntas deben reflejar los controles críticos del procedimiento
    corregido; las genéricas son solo un punto de partida.
    """
    titulo = "Evaluación del Procedimiento"
    doc.add_heading(f"{numero_seccion}. {titulo}" if numero_seccion else titulo,
                    level=1)
    p = doc.add_paragraph()
    p.add_run(
        "Responda las siguientes preguntas para verificar la comprensión del procedimiento."
    )

    if not preguntas:
        preguntas = [
            "¿Cuál es el objetivo principal de este procedimiento?",
            "¿Cuáles son los principales riesgos asociados a esta actividad?",
            "¿Qué debe hacer ante una emergencia durante la ejecución?",
            "¿Qué EPP es obligatorio para esta actividad?",
            "¿Quién es el Responsable de la prueba y cuáles son sus funciones?",
        ]

    headers = ["N°", "Pregunta", "Respuesta"]
    rows = [[str(i + 1), q, ""] for i, q in enumerate(preguntas)]
    create_table(doc, headers=headers, rows=rows,
                 col_widths=[1, 10, 5], font_size=9)


# ============================================================
# UTILIDADES
# ============================================================

def add_numbered_list(doc, items: list, start: int = 1, style: str = "List Number"):
    """Agrega una lista numerada al documento."""
    for i, item in enumerate(items):
        p = doc.add_paragraph(style=style)
        add_text_with_placeholders(p, item)


def add_bullet_list(doc, items: list, style: str = "List Bullet"):
    """Agrega una lista con viñetas al documento."""
    for item in items:
        p = doc.add_paragraph(style=style)
        add_text_with_placeholders(p, item)


def add_image_with_caption(doc, image_path: str, caption: str = "",
                           width: float = 15.0):
    """Inserta una imagen centrada con un pie de figura."""
    import os
    if not os.path.exists(image_path):
        p = doc.add_paragraph()
        add_run_highlighted(p, f"[Imagen no encontrada: {os.path.basename(image_path)}]")
        return

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(image_path, width=Cm(width))

    if caption:
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = cap.add_run(caption)
        run.italic = True
        run.font.size = Pt(9)


def next_revision(current: str, aprobado: bool = False) -> str:
    """
    Calcula la revisión siguiente según la nomenclatura de control documental:
      A (interna) → B (revisión del cliente) → C, D… (tras rechazo con
      comentarios) → 0 (apto para su uso, tras aprobación o aprobación con
      comentarios) → 1, 2, 3… (revisión anual o cambio de método o controles).

    current: revisión actual ("B", "Rev. C", "0", "Rev 2"...).
    aprobado: True si el cliente aprobó o aprobó con comentarios una revisión
              con letra (entonces pasa a 0).
    """
    if not current or not current.strip():
        return "A"
    rev = re.sub(r"(?i)^\s*rev\.?\s*", "", current).strip().upper()
    if rev.isdigit():
        return str(int(rev) + 1)
    if len(rev) == 1 and rev.isalpha():
        if aprobado:
            return "0"
        if rev == "Z":
            raise ValueError("No hay letra después de Z: revisar la secuencia")
        return chr(ord(rev) + 1)
    raise ValueError(f"Revisión no reconocida: {current!r}")


# ============================================================
# ANEXO DE TRAZABILIDAD
# ============================================================

ACCIONES_TRAZABILIDAD = ("Incorporada", "Incorporada parcialmente",
                         "Falta información", "No aplica")


def add_trazabilidad(doc, filas: list, titulo: str = "Anexo: Trazabilidad de observaciones"):
    """
    Agrega el anexo de trazabilidad OBS → sección → acción.

    filas: lista de dicts con keys: obs, seccion, accion, detalle.
           accion debe ser una de ACCIONES_TRAZABILIDAD.
    """
    for f in filas:
        if f.get("accion") not in ACCIONES_TRAZABILIDAD:
            raise ValueError(f"Acción no válida en {f.get('obs')}: {f.get('accion')!r}")
    doc.add_page_break()
    doc.add_heading(titulo, level=1)
    doc.add_paragraph(
        "Cada observación del mandante y dónde se atendió en esta propuesta. "
        "El texto en azul es nuevo o modificado; lo resaltado en amarillo lo "
        "debe completar el contratista."
    )
    rows = []
    for f in filas:
        detalle = f.get("detalle", "")
        if f["accion"] in ("Falta información", "Incorporada parcialmente") \
                and FALTA_INFO not in detalle:
            detalle = f"{FALTA_INFO} {detalle}".strip()
        rows.append([f["obs"], f.get("seccion", ""), f["accion"], detalle])
    create_table(doc, headers=["OBS", "Sección", "Acción", "Detalle"],
                 rows=rows, col_widths=[1.8, 4, 3, 8.2], font_size=9)
