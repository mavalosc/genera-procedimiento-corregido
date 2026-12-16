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
# TABLAS
# ============================================================

def create_table(doc, headers: list, rows: list, col_widths: list = None,
                 header_color: str = "1F497D", font_size: int = 9,
                 autofit: bool = True) -> "Table":
    """
    Crea una tabla con encabezado coloreado y bordes.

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
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.name = "Calibri"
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
                run.font.name = "Calibri"

    # Anchos de columna
    if col_widths:
        for i, width in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(width)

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

def add_control_de_cambios(doc, revisiones: list, obs_description: str = ""):
    """
    Agrega la tabla de control de cambios.

    revisiones: lista de dicts con keys: rev, fecha, autor, descripcion, aprobador
    """
    doc.add_heading("12. Control de Cambios", level=1)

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

def add_recepcion(doc, titulo_procedimiento: str = "", max_personas: int = 15):
    """Agrega la sección de Recepción del Procedimiento con tabla de firmas."""
    doc.add_heading("13. Recepción del Procedimiento", level=1)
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


def add_evaluacion(doc, preguntas: list = None):
    """
    Agrega la sección de Evaluación del Procedimiento.

    preguntas: lista de strings. Si no se dan, se ponen preguntas genéricas.
    """
    doc.add_heading("14. Evaluación del Procedimiento", level=1)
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


def next_revision(current: str) -> str:
    """Calcula la siguiente revisión (B→C, C→D, etc.)."""
    if not current:
        return "A"
    last_char = current.strip().upper()[-1]
    if last_char.isalpha() and last_char < "Z":
        return chr(ord(last_char) + 1)
    return current + ".1"
