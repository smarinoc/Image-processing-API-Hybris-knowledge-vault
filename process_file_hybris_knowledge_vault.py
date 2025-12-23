from docx import Document
import fitz
import os
from io import BytesIO
import base64
from flask import g
import unicodedata
import re

def normalize_filename(name: str) -> str:
    normalized = unicodedata.normalize('NFD', name)
    without_accents = ''.join(
        c for c in normalized if unicodedata.category(c) != 'Mn'
    )
    sanitized = re.sub(r'[^a-zA-Z0-9-_]', '_', without_accents)
    return sanitized


def save_image_to_memory(image, counter, base_name, ext=None):
    base_name = normalize_filename(base_name)
    if hasattr(image, "content_type") and hasattr(image, "blob"):
        content_type = image.content_type
        if content_type == "image/jpeg":
            ext = "jpg"
        elif content_type == "image/gif":
            ext = "gif"
        elif content_type == "image/png":
            ext = "png"
        else:
            ext = ext or "png"
        image_bytes = image.blob

    else:
        image_bytes = image if isinstance(image, (bytes, bytearray)) else b""
        ext = ext or "png"

    image_id = f"{base_name}_img{counter}"
    image_name = f"{image_id}.{ext}"
    image_data = base64.b64encode(image_bytes).decode("utf-8")

    g.images.append({
        "id": image_id,
        "filename": image_name,
        "data": image_data
    })

    return image_id




def extract_docx_with_inline_images(file_stream, filename):

    if isinstance(file_stream, (bytes, bytearray)):
        file_stream = BytesIO(file_stream)
    doc = Document(file_stream)
    base_name = os.path.splitext(os.path.basename(filename))[0]
    image_counter = 1
    all_text = []


    for block in doc.element.body:
        if block.tag.endswith("p"):
            paragraph = next(
                (p for p in doc.paragraphs if p._p is block), None
            )
            if not paragraph:
                continue

            para_text = []
            for run in paragraph.runs:
                drawing_elements = run.element.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")
                if drawing_elements:
                    for blip in drawing_elements:
                        rel_id = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                        if rel_id in doc.part.related_parts:
                            image_part = doc.part.related_parts[rel_id]
                            image_name = save_image_to_memory(image_part, image_counter, base_name)
                            image_counter += 1
                            para_text.append(f"[IMAGE: {image_name}]")
                else:
                    para_text.append(run.text)
            all_text.append("".join(para_text))

        elif block.tag.endswith("tbl"):
            table = next((t for t in doc.tables if t._tbl is block), None)
            if not table:
                continue
            for row in table.rows:
                row_text = []
                for cell in row.cells:
                    cell_content = []
                    for p in cell.paragraphs:
                        p_text = []
                        for run in p.runs:
                            drawing_elements = run.element.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")
                            if drawing_elements:
                                for blip in drawing_elements:
                                    rel_id = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                                    if rel_id in doc.part.related_parts:
                                        image_part = doc.part.related_parts[rel_id]
                                        image_name = save_image_to_memory(image_part, image_counter, base_name)
                                        image_counter += 1
                                        p_text.append(f"[IMAGE: {image_name}]")
                            else:
                                p_text.append(run.text)
                        cell_content.append("".join(p_text))
                    row_text.append(" ".join(cell_content))
                all_text.append("\t".join(row_text))


    return "\n".join(all_text)




def extract_pdf_with_inline_images(file_stream, filename):
    pdf = fitz.open(stream=file_stream, filetype="pdf")
    all_text = []
    base_name = os.path.splitext(os.path.basename(filename))[0]
    image_counter = 1
    for page_index in range(len(pdf)):
        page = pdf.load_page(page_index)
        blocks = page.get_text("dict")["blocks"]
        blocks.sort(key=lambda b: b["bbox"][1])

        page_text = []

        for block in blocks:
            if "lines" in block:
                for line in block["lines"]:
                    line_text = " ".join(span["text"] for span in line["spans"])
                    page_text.append(line_text)


            elif "image" in block:
                image_data = block["image"]

                try:
                    if isinstance(image_data, int):
                        base_image = pdf.extract_image(image_data)
                        image_bytes = base_image["image"]
                        ext = base_image.get("ext", "png")
                        image_name = save_image_to_memory(image_bytes, image_counter, base_name, ext)
                        page_text.append(f"[IMAGE: {image_name}]")

                    elif isinstance(image_data, (bytes, bytearray)):
                        image_bytes = image_data
                        image_name = save_image_to_memory(image_bytes, image_counter, base_name)
                        page_text.append(f"[IMAGE: {image_name}]")
                    else:
                        continue
                    image_counter += 1

                except Exception as e:
                    print(f"⚠️ Error extrayendo imagen en página {page_index + 1}: {e}")

        page_text = "\n".join(page_text)
        all_text.append(page_text)

    pdf.close()
    return "\n".join(all_text)