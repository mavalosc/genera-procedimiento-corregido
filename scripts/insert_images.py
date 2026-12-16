#!/usr/bin/env python3
"""
insert_images.py — Inserta imágenes extraídas de un PDF en un documento .docx.

Uso como módulo:
    from insert_images import insert_image_at_heading, insert_images_batch

Uso como script:
    python -I insert_images.py <docx_path> <heading_text> <image_path> [width_cm]

Dependencias: python-docx, Pillow
"""

import sys
import os
from docx import Document
from docx.shared import Cm, Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def insert_image_after_paragraph(doc: Document, target_paragraph, image_path: str,
                                  width_cm: float = 15.0, caption: str = "") -> bool:
    """
    Inserta una imagen inmediatamente después de un párrafo específico.
    Retorna True si se insertó correctamente.
    """
    if not os.path.exists(image_path):
        print(f"  Advertencia: imagen no encontrada: {image_path}")
        return False

    # Crear un nuevo párrafo después del target
    new_p = OxmlElement("w:p")
    # Centrar
    pPr = OxmlElement("w:pPr")
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    pPr.append(jc)
    new_p.append(pPr)
    target_paragraph._p.addnext(new_p)

    # Insertar la imagen usando un enfoque más directo
    from docx.oxml import parse_xml
    from docx.shared import Emu
    from PIL import Image

    img = Image.open(image_path)
    img_w, img_h = img.size
    img.close()

    # Calcular dimensiones manteniendo proporción
    target_width = Cm(width_cm)
    ratio = img_h / img_w
    target_height = int(target_width * ratio)

    # Usar el mecanismo estándar de python-docx
    # Necesitamos crear un párrafo real del documento
    from docx.text.paragraph import Paragraph
    para = Paragraph(new_p, doc)

    run = para.add_run()
    run.add_picture(image_path, width=Cm(width_cm))

    # Agregar caption si se proporciona
    if caption:
        cap_p = OxmlElement("w:p")
        cap_pPr = OxmlElement("w:pPr")
        cap_jc = OxmlElement("w:jc")
        cap_jc.set(qn("w:val"), "center")
        cap_pPr.append(cap_jc)
        cap_p.append(cap_pPr)

        cap_r = OxmlElement("w:r")
        cap_rPr = OxmlElement("w:rPr")
        cap_i = OxmlElement("w:i")
        cap_rPr.append(cap_i)
        cap_sz = OxmlElement("w:sz")
        cap_sz.set(qn("w:val"), "18")  # 9pt
        cap_rPr.append(cap_sz)
        cap_r.append(cap_rPr)
        cap_t = OxmlElement("w:t")
        cap_t.set(qn("xml:space"), "preserve")
        cap_t.text = caption
        cap_r.append(cap_t)
        cap_p.append(cap_r)

        new_p.addnext(cap_p)

    return True


def find_paragraph_by_text(doc: Document, search_text: str,
                           heading_only: bool = False):
    """
    Busca un párrafo que contenga el texto indicado.
    Si heading_only=True, solo busca en párrafos con estilo Heading.
    Retorna el párrafo o None.
    """
    for p in doc.paragraphs:
        if heading_only and not p.style.name.startswith("Heading"):
            continue
        if search_text.lower() in p.text.lower():
            return p
    return None


def insert_image_at_heading(doc: Document, heading_text: str, image_path: str,
                             width_cm: float = 15.0, caption: str = "",
                             after_heading: bool = True) -> bool:
    """
    Inserta una imagen después (o antes) del heading que contiene heading_text.
    """
    target = find_paragraph_by_text(doc, heading_text, heading_only=True)
    if target is None:
        # Buscar en todos los párrafos
        target = find_paragraph_by_text(doc, heading_text, heading_only=False)

    if target is None:
        print(f"  No se encontró el heading '{heading_text}'")
        return False

    return insert_image_after_paragraph(doc, target, image_path, width_cm, caption)


def insert_images_batch(doc: Document, image_specs: list) -> dict:
    """
    Inserta múltiples imágenes en un documento.

    image_specs: lista de dicts con keys:
        - heading: texto del heading después del cual insertar
        - image_path: ruta a la imagen
        - width_cm: ancho en cm (default 15)
        - caption: pie de figura (default "")

    Retorna un dict con contadores: inserted, not_found, missing_file
    """
    results = {"inserted": 0, "not_found": 0, "missing_file": 0}

    for spec in image_specs:
        heading = spec.get("heading", "")
        image_path = spec.get("image_path", "")
        width_cm = spec.get("width_cm", 15.0)
        caption = spec.get("caption", "")

        if not os.path.exists(image_path):
            print(f"  Archivo no encontrado: {image_path}")
            results["missing_file"] += 1
            continue

        success = insert_image_at_heading(doc, heading, image_path, width_cm, caption)
        if success:
            results["inserted"] += 1
            print(f"  Insertada: {os.path.basename(image_path)} después de '{heading}'")
        else:
            results["not_found"] += 1

    return results


if __name__ == "__main__":
    if len(sys.argv) < 4:
        print("Uso: python -I insert_images.py <docx_path> <heading_text> <image_path> [width_cm]")
        sys.exit(1)

    docx_path = sys.argv[1]
    heading_text = sys.argv[2]
    image_path = sys.argv[3]
    width_cm = float(sys.argv[4]) if len(sys.argv) > 4 else 15.0

    if not os.path.exists(docx_path):
        print(f"Error: no se encuentra {docx_path}")
        sys.exit(1)

    doc = Document(docx_path)
    success = insert_image_at_heading(doc, heading_text, image_path, width_cm)

    if success:
        doc.save(docx_path)
        print(f"Imagen insertada y documento guardado: {docx_path}")
    else:
        print("No se pudo insertar la imagen.")
        sys.exit(1)
