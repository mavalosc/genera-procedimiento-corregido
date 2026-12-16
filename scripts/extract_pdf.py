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
    inventory_lines = ["# Inventario de imágenes extraídas", ""]
    seen_sizes = {}

    for page_num in range(len(doc)):
        page = doc[page_num]
        images = page.get_images(full=True)
        for img_idx, img in enumerate(images):
            xref = img[0]
            try:
                base_image = doc.extract_image(xref)
            except Exception:
                continue

            ext = base_image["ext"]
            w = base_image["width"]
            h = base_image["height"]
            data = base_image["image"]
            size_kb = round(len(data) / 1024, 1)
            fname = f"p{page_num+1}_img{img_idx+1}.{ext}"
            fpath = os.path.join(img_dir, fname)

            with open(fpath, "wb") as f:
                f.write(data)

            stats["images"] += 1

            # Clasificar la imagen
            size_key = f"{w}x{h}"
            if size_key not in seen_sizes:
                seen_sizes[size_key] = {"count": 0, "first_file": fname, "first_page": page_num + 1}
            seen_sizes[size_key]["count"] += 1

            # Heurística de clasificación
            classification = "desconocida"
            if seen_sizes[size_key]["count"] > 5:
                classification = "encabezado/pie (repetida)"
                if stats["header_image"] is None:
                    stats["header_image"] = fname
            elif w > 1000:
                classification = "diagrama técnico (grande)"
                stats["content_images"].append({"file": fname, "page": page_num + 1, "size": size_key, "type": "diagrama"})
            elif w > 400 and h > 400:
                classification = "flujograma o diagrama"
                stats["content_images"].append({"file": fname, "page": page_num + 1, "size": size_key, "type": "flujograma"})
            elif w > 500 and h < 300:
                classification = "logo o banner"
                stats["content_images"].append({"file": fname, "page": page_num + 1, "size": size_key, "type": "logo"})
            else:
                classification = "imagen pequeña"

            inventory_lines.append(
                f"| p.{page_num+1} | {fname} | {w}x{h} | {size_kb} KB | {classification} |"
            )

    # Escribir inventario
    inventory_path = os.path.join(output_dir, "image_inventory.txt")
    with open(inventory_path, "w", encoding="utf-8") as f:
        f.write("| Página | Archivo | Dimensiones | Tamaño | Clasificación |\n")
        f.write("|---|---|---|---|---|\n")
        for line in inventory_lines[2:]:
            f.write(line + "\n")
        f.write(f"\n## Resumen\n")
        f.write(f"- Total de imágenes: {stats['images']}\n")
        f.write(f"- Imágenes de contenido (no repetidas): {len(stats['content_images'])}\n")
        f.write(f"- Encabezado identificado: {stats['header_image'] or 'ninguno'}\n")
        f.write(f"\n## Imágenes de contenido\n")
        for img in stats["content_images"]:
            f.write(f"- {img['file']} (p.{img['page']}, {img['size']}, {img['type']})\n")

    doc.close()
    return stats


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
