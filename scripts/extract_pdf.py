#!/usr/bin/env python3
"""
extract_pdf.py — Extrae texto completo e imágenes de un PDF de procedimiento.

Uso:
    python -I extract_pdf.py <ruta_pdf> <carpeta_salida>

Salida:
    <carpeta_salida>/full_text.txt        — Texto de cada página con separadores
    <carpeta_salida>/images/              — Imágenes extraídas (pNN_imgNN.ext)
    <carpeta_salida>/image_inventory.txt  — Inventario de imágenes con metadata

Dependencias: pymupdf, Pillow
"""

import sys
import os
import re

def extract_pdf(pdf_path: str, output_dir: str) -> dict:
    """Extrae texto e imágenes de un PDF. Retorna un dict con estadísticas."""
    import pymupdf

    os.makedirs(output_dir, exist_ok=True)
    img_dir = os.path.join(output_dir, "images")
    os.makedirs(img_dir, exist_ok=True)

    doc = pymupdf.open(pdf_path)
    stats = {
        "pages": len(doc),
        "images": 0,
        "text_size_kb": 0,
        "unique_images": {},
        "header_image": None,
        "content_images": [],
    }

    # --- Texto ---
    text_path = os.path.join(output_dir, "full_text.txt")
    with open(text_path, "w", encoding="utf-8") as f:
        for i in range(len(doc)):
            page = doc[i]
            text = page.get_text("text")
            f.write(f"\n{'='*60}\n")
            f.write(f"PÁGINA {i+1}\n")
            f.write(f"{'='*60}\n")
            f.write(text)

    stats["text_size_kb"] = round(os.path.getsize(text_path) / 1024, 1)

    # --- Imágenes ---
    # Primera pasada: en qué páginas aparece cada imagen (por xref). Una misma
    # imagen usada en varias páginas (encabezado, logo) se guarda una sola vez.
    occurrences = {}  # xref -> {"pages": [...], "first_idx": n}
    for page_num in range(len(doc)):
        for img_idx, img in enumerate(doc[page_num].get_images(full=True)):
            xref = img[0]
            entry = occurrences.setdefault(xref, {"pages": [], "first_idx": img_idx + 1})
            if page_num + 1 not in entry["pages"]:
                entry["pages"].append(page_num + 1)

    total_pages = len(doc)
    inventory_lines = []
    for xref, entry in sorted(occurrences.items(), key=lambda kv: kv[1]["pages"][0]):
        try:
            base_image = doc.extract_image(xref)
        except Exception:
            continue
        ext = base_image["ext"]
        w = base_image["width"]
        h = base_image["height"]
        data = base_image["image"]
        size_kb = round(len(data) / 1024, 1)
        first_page = entry["pages"][0]
        n_pages = len(entry["pages"])
        fname = f"p{first_page}_img{entry['first_idx']}.{ext}"
        with open(os.path.join(img_dir, fname), "wb") as f:
            f.write(data)
        stats["images"] += 1

        # Clasificación orientativa: depende de cada documento, confirmar con el usuario.
        size_key = f"{w}x{h}"
        if n_pages >= max(3, total_pages // 3):
            classification = "encabezado/pie (repetida)"
            if stats["header_image"] is None:
                stats["header_image"] = fname
        elif w > 1000:
            classification = "diagrama técnico (grande)"
            stats["content_images"].append({"file": fname, "page": first_page, "size": size_key, "type": "diagrama"})
        elif w > 400 and h > 400:
            classification = "flujograma o diagrama"
            stats["content_images"].append({"file": fname, "page": first_page, "size": size_key, "type": "flujograma"})
        elif w > 500 and h < 300:
            classification = "logo o banner"
            stats["content_images"].append({"file": fname, "page": first_page, "size": size_key, "type": "logo"})
        else:
            classification = "imagen pequeña"

        pages_txt = ",".join(str(p) for p in entry["pages"][:10])
        if n_pages > 10:
            pages_txt += ",…"
        inventory_lines.append(
            f"| p.{pages_txt} | {fname} | {w}x{h} | {size_kb} KB | {n_pages} | {classification} |"
        )

    # Escribir inventario
    inventory_path = os.path.join(output_dir, "image_inventory.txt")
    with open(inventory_path, "w", encoding="utf-8") as f:
        f.write("| Páginas | Archivo | Dimensiones | Tamaño | N.º páginas | Clasificación sugerida |\n")
        f.write("|---|---|---|---|---|---|\n")
        for line in inventory_lines:
            f.write(line + "\n")
        f.write(f"\n## Resumen\n")
        f.write(f"- Imágenes distintas: {stats['images']}\n")
        f.write(f"- Imágenes de contenido (no repetidas): {len(stats['content_images'])}\n")
        f.write(f"- Encabezado identificado: {stats['header_image'] or 'ninguno'}\n")
        f.write(f"\n## Imágenes de contenido\n")
        for img in stats["content_images"]:
            f.write(f"- {img['file']} (p.{img['page']}, {img['size']}, {img['type']})\n")

    # --- Diseño de página, encabezado y pie ---
    layout = extract_layout(doc, occurrences)
    import json
    with open(os.path.join(output_dir, "layout.json"), "w", encoding="utf-8") as f:
        json.dump(layout, f, ensure_ascii=False, indent=2)
    stats["layout"] = layout

    doc.close()
    return stats


def extract_layout(doc, occurrences: dict, header_frac: float = 0.13,
                   footer_frac: float = 0.08) -> dict:
    """
    Obtiene lo necesario para reproducir el formato del original:
    tamaño y orientación de página, márgenes aproximados, fuente y tamaño
    dominantes del cuerpo, texto del encabezado y del pie (franjas superior e
    inferior que se repiten), e imágenes que están dentro del encabezado.
    """
    from collections import Counter

    pt_to_cm = 2.54 / 72
    pages = []
    fonts = Counter()
    header_lines = Counter()
    footer_lines = Counter()
    header_imgs = Counter()
    lefts, rights = [], []

    for i, page in enumerate(doc):
        r = page.rect
        orient = "horizontal" if r.width > r.height else "vertical"
        pages.append({"page": i + 1, "width_cm": round(r.width * pt_to_cm, 2),
                      "height_cm": round(r.height * pt_to_cm, 2), "orientation": orient})
        top_limit = r.height * header_frac
        bottom_limit = r.height * (1 - footer_frac)

        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                text = "".join(s["text"] for s in line["spans"]).strip()
                if not text:
                    continue
                y0, y1 = line["bbox"][1], line["bbox"][3]
                # Normalizar números de página para detectar líneas repetidas
                key = re.sub(r"\d+", "#", text)
                if y1 <= top_limit:
                    header_lines[key] += 1
                elif y0 >= bottom_limit:
                    footer_lines[key] += 1
                else:
                    lefts.append(line["bbox"][0])
                    rights.append(r.width - line["bbox"][2])
                    for s in line["spans"]:
                        fonts[(s["font"], round(s["size"]))] += len(s["text"])

        for img in page.get_images(full=True):
            for rect in page.get_image_rects(img[0]):
                if rect.y1 <= top_limit * 1.2:
                    header_imgs[img[0]] += 1

    n = len(doc)
    min_rep = max(2, n // 3)

    def repeated(counter):
        return [k for k, c in counter.most_common() if c >= min_rep]

    def first_name(xref):
        e = occurrences.get(xref)
        return f"p{e['pages'][0]}_img{e['first_idx']}" if e else None

    dominant = fonts.most_common(1)[0][0] if fonts else ("", 11)
    lefts.sort(); rights.sort()
    margin_l = lefts[len(lefts) // 20] * pt_to_cm if lefts else 2.0
    margin_r = rights[len(rights) // 20] * pt_to_cm if rights else 2.0
    orientations = Counter(p["orientation"] for p in pages)

    return {
        "page_size_cm": [pages[0]["width_cm"], pages[0]["height_cm"]] if pages else None,
        "orientation_predominante": orientations.most_common(1)[0][0] if pages else None,
        "paginas_horizontales": [p["page"] for p in pages if p["orientation"] == "horizontal"],
        "margen_izquierdo_cm_aprox": round(margin_l, 2),
        "margen_derecho_cm_aprox": round(margin_r, 2),
        "fuente_cuerpo": dominant[0],
        "tamano_cuerpo_pt": dominant[1],
        "encabezado_lineas_repetidas": repeated(header_lines),
        "pie_lineas_repetidas": repeated(footer_lines),
        "encabezado_imagenes": [first_name(x) for x in repeated(header_imgs)],
        "nota": "En las líneas, '#' reemplaza números (página, revisión, fecha). "
                "Valores aproximados: confirmarlos mirando la página 2 o 3 del PDF.",
    }


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Uso: python -I extract_pdf.py <ruta_pdf> <carpeta_salida>")
        sys.exit(1)

    pdf_path = sys.argv[1]
    output_dir = sys.argv[2]

    if not os.path.exists(pdf_path):
        print(f"Error: no se encuentra el archivo {pdf_path}")
        sys.exit(1)

    print(f"Extrayendo de: {pdf_path}")
    print(f"Salida en: {output_dir}")

    stats = extract_pdf(pdf_path, output_dir)

    print(f"\nResultado:")
    print(f"  Páginas: {stats['pages']}")
    print(f"  Texto: {stats['text_size_kb']} KB")
    print(f"  Imágenes totales: {stats['images']}")
    print(f"  Imágenes de contenido: {len(stats['content_images'])}")
    for img in stats["content_images"]:
        print(f"    - {img['file']} (p.{img['page']}, {img['type']})")
    print(f"  Encabezado: {stats['header_image'] or 'no identificado'}")
    lay = stats["layout"]
    print(f"  Página: {lay['page_size_cm']} cm, {lay['orientation_predominante']}"
          f" (horizontales: {lay['paginas_horizontales'] or 'ninguna'})")
    print(f"  Fuente del cuerpo: {lay['fuente_cuerpo']} {lay['tamano_cuerpo_pt']} pt")
    print(f"  Encabezado (líneas repetidas): {lay['encabezado_lineas_repetidas']}")
    print(f"  Pie (líneas repetidas): {lay['pie_lineas_repetidas']}")
    print(f"  Detalle en layout.json")
