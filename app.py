import os
import io
import json
import csv
import xml.etree.ElementTree as ET
import xml.dom.minidom
import zipfile
import tempfile
import shutil
from pathlib import Path
from flask import Flask, request, jsonify, send_file, render_template, send_from_directory

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB limit

UPLOAD_FOLDER = tempfile.mkdtemp()
OUTPUT_FOLDER = tempfile.mkdtemp()

# ─────────────────────────────────────────────────────────────────
# CONVERSION REGISTRY
# Maps (source_ext, target_ext) → handler function
# ─────────────────────────────────────────────────────────────────

SUPPORTED_CONVERSIONS = {
    # Images
    ("jpg",  "png"):  "image_convert",
    ("jpg",  "webp"): "image_convert",
    ("jpg",  "bmp"):  "image_convert",
    ("jpg",  "tiff"): "image_convert",
    ("jpg",  "gif"):  "image_convert",
    ("jpeg", "png"):  "image_convert",
    ("jpeg", "webp"): "image_convert",
    ("jpeg", "bmp"):  "image_convert",
    ("jpeg", "tiff"): "image_convert",
    ("png",  "jpg"):  "image_convert",
    ("png",  "jpeg"): "image_convert",
    ("png",  "webp"): "image_convert",
    ("png",  "bmp"):  "image_convert",
    ("png",  "tiff"): "image_convert",
    ("png",  "gif"):  "image_convert",
    ("webp", "png"):  "image_convert",
    ("webp", "jpg"):  "image_convert",
    ("webp", "bmp"):  "image_convert",
    ("bmp",  "png"):  "image_convert",
    ("bmp",  "jpg"):  "image_convert",
    ("bmp",  "webp"): "image_convert",
    ("tiff", "png"):  "image_convert",
    ("tiff", "jpg"):  "image_convert",
    ("tiff", "webp"): "image_convert",
    ("gif",  "png"):  "image_convert",
    ("gif",  "jpg"):  "image_convert",
    # Image → PDF
    ("jpg",  "pdf"):  "image_to_pdf",
    ("jpeg", "pdf"):  "image_to_pdf",
    ("png",  "pdf"):  "image_to_pdf",
    ("bmp",  "pdf"):  "image_to_pdf",
    ("tiff", "pdf"):  "image_to_pdf",
    ("webp", "pdf"):  "image_to_pdf",
    # PDF → Image
    ("pdf",  "png"):  "pdf_to_image",
    ("pdf",  "jpg"):  "pdf_to_image",
    ("pdf",  "jpeg"): "pdf_to_image",
    # Documents
    ("pdf",  "docx"): "pdf_to_docx",
    ("docx", "pdf"):  "docx_to_pdf",
    ("docx", "txt"):  "docx_to_txt",
    ("txt",  "pdf"):  "txt_to_pdf",
    ("txt",  "docx"): "txt_to_docx",
    ("txt",  "html"): "txt_to_html",
    # Spreadsheets
    ("csv",  "xlsx"): "csv_to_xlsx",
    ("xlsx", "csv"):  "xlsx_to_csv",
    ("csv",  "json"): "csv_to_json",
    ("json", "csv"):  "json_to_csv",
    ("xlsx", "json"): "xlsx_to_json",
    ("json", "xlsx"): "json_to_xlsx",
    ("csv",  "xml"):  "csv_to_xml",
    ("xlsx", "xml"):  "xlsx_to_xml",
    # Data formats
    ("xml",  "json"): "xml_to_json",
    ("json", "xml"):  "json_to_xml",
    ("xml",  "csv"):  "xml_to_csv",
    # Markdown
    ("md",   "html"): "md_to_html",
    ("md",   "pdf"):  "md_to_pdf",
    ("md",   "txt"):  "md_to_txt",
    ("html", "pdf"):  "html_to_pdf",
    ("html", "txt"):  "html_to_txt",
    ("html", "md"):   "html_to_md",
}

def get_ext(filename: str) -> str:
    return Path(filename).suffix.lstrip(".").lower()


# ─────────────────────────────────────────────────────────────────
# IMAGE CONVERSIONS
# ─────────────────────────────────────────────────────────────────

def image_convert(src_path, target_ext, out_path):
    from PIL import Image
    img = Image.open(src_path)
    fmt_map = {"jpg": "JPEG", "jpeg": "JPEG", "png": "PNG", "bmp": "BMP",
               "webp": "WEBP", "tiff": "TIFF", "gif": "GIF"}
    fmt = fmt_map.get(target_ext, target_ext.upper())
    if fmt == "JPEG" and img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.save(out_path, format=fmt)

def image_to_pdf(src_path, target_ext, out_path):
    import img2pdf
    with open(src_path, "rb") as f:
        img_bytes = f.read()
    # Convert any image to RGB JPEG first for compatibility
    from PIL import Image
    img = Image.open(src_path)
    if img.mode in ("RGBA", "P", "LA"):
        img = img.convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=95)
    buf.seek(0)
    pdf_bytes = img2pdf.convert(buf.read())
    with open(out_path, "wb") as f:
        f.write(pdf_bytes)

def pdf_to_image(src_path, target_ext, out_path):
    from pdf2image import convert_from_path
    pages = convert_from_path(src_path, dpi=150)
    if len(pages) == 1:
        fmt = "JPEG" if target_ext in ("jpg", "jpeg") else "PNG"
        pages[0].save(out_path, format=fmt)
    else:
        # Multiple pages → zip them
        base = Path(out_path).stem
        parent = Path(out_path).parent
        zip_path = str(parent / f"{base}_pages.zip")
        with zipfile.ZipFile(zip_path, "w") as zf:
            for i, page in enumerate(pages):
                buf = io.BytesIO()
                fmt = "JPEG" if target_ext in ("jpg", "jpeg") else "PNG"
                page.save(buf, format=fmt)
                zf.writestr(f"page_{i+1}.{target_ext}", buf.getvalue())
        shutil.move(zip_path, out_path.replace(f".{target_ext}", ".zip"))
        return out_path.replace(f".{target_ext}", ".zip")
    return out_path


# ─────────────────────────────────────────────────────────────────
# DOCUMENT CONVERSIONS
# ─────────────────────────────────────────────────────────────────

def pdf_to_docx(src_path, target_ext, out_path):
    from pdf2docx import Converter
    cv = Converter(src_path)
    cv.convert(out_path, start=0, end=None)
    cv.close()

def docx_to_pdf(src_path, target_ext, out_path):
    """Convert DOCX to PDF using reportlab + python-docx as fallback."""
    try:
        # Try LibreOffice first (best quality)
        import subprocess
        out_dir = str(Path(out_path).parent)
        result = subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "pdf",
             "--outdir", out_dir, src_path],
            capture_output=True, timeout=30
        )
        expected = Path(out_dir) / (Path(src_path).stem + ".pdf")
        if expected.exists():
            shutil.move(str(expected), out_path)
            return
    except Exception:
        pass

    # Fallback: extract text and build PDF with reportlab
    from docx import Document
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.units import cm

    doc = Document(src_path)
    pdf_doc = SimpleDocTemplate(out_path, pagesize=A4,
                                leftMargin=2*cm, rightMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    story = []
    for para in doc.paragraphs:
        if para.text.strip():
            style = styles["Heading1"] if para.style.name.startswith("Heading 1") else styles["Normal"]
            story.append(Paragraph(para.text, style))
            story.append(Spacer(1, 6))
    pdf_doc.build(story)

def docx_to_txt(src_path, target_ext, out_path):
    from docx import Document
    doc = Document(src_path)
    lines = [p.text for p in doc.paragraphs]
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

def txt_to_pdf(src_path, target_ext, out_path):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.units import cm

    with open(src_path, "r", encoding="utf-8", errors="replace") as f:
        text = f.read()

    pdf_doc = SimpleDocTemplate(out_path, pagesize=A4,
                                leftMargin=2*cm, rightMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    story = []
    for line in text.split("\n"):
        story.append(Paragraph(line if line.strip() else "&nbsp;", styles["Normal"]))
        story.append(Spacer(1, 3))
    pdf_doc.build(story)

def txt_to_docx(src_path, target_ext, out_path):
    from docx import Document
    with open(src_path, "r", encoding="utf-8", errors="replace") as f:
        text = f.read()
    doc = Document()
    for line in text.split("\n"):
        doc.add_paragraph(line)
    doc.save(out_path)

def txt_to_html(src_path, target_ext, out_path):
    with open(src_path, "r", encoding="utf-8", errors="replace") as f:
        text = f.read()
    lines = text.split("\n")
    body = "\n".join(f"<p>{line if line.strip() else '&nbsp;'}</p>" for line in lines)
    html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8">
<style>body{{font-family:Arial,sans-serif;max-width:800px;margin:40px auto;line-height:1.6}}</style>
</head><body>{body}</body></html>"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)


# ─────────────────────────────────────────────────────────────────
# SPREADSHEET CONVERSIONS
# ─────────────────────────────────────────────────────────────────

def csv_to_xlsx(src_path, target_ext, out_path):
    import pandas as pd
    df = pd.read_csv(src_path)
    df.to_excel(out_path, index=False)

def xlsx_to_csv(src_path, target_ext, out_path):
    import pandas as pd
    df = pd.read_excel(src_path)
    df.to_csv(out_path, index=False)

def csv_to_json(src_path, target_ext, out_path):
    import pandas as pd
    df = pd.read_csv(src_path)
    df.to_json(out_path, orient="records", indent=2)

def json_to_csv(src_path, target_ext, out_path):
    import pandas as pd
    with open(src_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    if isinstance(data, list):
        df = pd.DataFrame(data)
    else:
        df = pd.DataFrame([data])
    df.to_csv(out_path, index=False)

def xlsx_to_json(src_path, target_ext, out_path):
    import pandas as pd
    df = pd.read_excel(src_path)
    df.to_json(out_path, orient="records", indent=2)

def json_to_xlsx(src_path, target_ext, out_path):
    import pandas as pd
    with open(src_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    if isinstance(data, list):
        df = pd.DataFrame(data)
    else:
        df = pd.DataFrame([data])
    df.to_excel(out_path, index=False)

def csv_to_xml(src_path, target_ext, out_path):
    import pandas as pd
    df = pd.read_csv(src_path)
    root = ET.Element("data")
    for _, row in df.iterrows():
        item = ET.SubElement(root, "row")
        for col, val in row.items():
            child = ET.SubElement(item, str(col).replace(" ", "_"))
            child.text = str(val)
    pretty = xml.dom.minidom.parseString(ET.tostring(root)).toprettyxml(indent="  ")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(pretty)

def xlsx_to_xml(src_path, target_ext, out_path):
    import pandas as pd
    df = pd.read_excel(src_path)
    root = ET.Element("data")
    for _, row in df.iterrows():
        item = ET.SubElement(root, "row")
        for col, val in row.items():
            child = ET.SubElement(item, str(col).replace(" ", "_"))
            child.text = str(val)
    pretty = xml.dom.minidom.parseString(ET.tostring(root)).toprettyxml(indent="  ")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(pretty)


# ─────────────────────────────────────────────────────────────────
# DATA FORMAT CONVERSIONS
# ─────────────────────────────────────────────────────────────────

def _xml_to_dict(element):
    result = {}
    for child in element:
        tag = child.tag
        value = _xml_to_dict(child) if len(child) else (child.text or "")
        if tag in result:
            if not isinstance(result[tag], list):
                result[tag] = [result[tag]]
            result[tag].append(value)
        else:
            result[tag] = value
    return result

def xml_to_json(src_path, target_ext, out_path):
    tree = ET.parse(src_path)
    root = tree.getroot()
    data = {root.tag: _xml_to_dict(root)}
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)

def json_to_xml(src_path, target_ext, out_path):
    with open(src_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    def _dict_to_xml(d, parent):
        if isinstance(d, dict):
            for k, v in d.items():
                child = ET.SubElement(parent, str(k).replace(" ", "_"))
                _dict_to_xml(v, child)
        elif isinstance(d, list):
            for item in d:
                child = ET.SubElement(parent, "item")
                _dict_to_xml(item, child)
        else:
            parent.text = str(d)

    root_key = list(data.keys())[0] if isinstance(data, dict) else "root"
    root = ET.Element(root_key)
    _dict_to_xml(data[root_key] if isinstance(data, dict) else data, root)
    pretty = xml.dom.minidom.parseString(ET.tostring(root)).toprettyxml(indent="  ")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(pretty)

def xml_to_csv(src_path, target_ext, out_path):
    import pandas as pd
    tree = ET.parse(src_path)
    root = tree.getroot()
    rows = []
    for child in root:
        row = {sub.tag: sub.text for sub in child}
        rows.append(row)
    df = pd.DataFrame(rows)
    df.to_csv(out_path, index=False)


# ─────────────────────────────────────────────────────────────────
# MARKDOWN / HTML CONVERSIONS
# ─────────────────────────────────────────────────────────────────

def md_to_html(src_path, target_ext, out_path):
    import markdown
    with open(src_path, "r", encoding="utf-8") as f:
        text = f.read()
    body = markdown.markdown(text, extensions=["tables", "fenced_code"])
    html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8">
<style>body{{font-family:Georgia,serif;max-width:820px;margin:40px auto;line-height:1.7}}
code{{background:#f4f4f4;padding:2px 6px;border-radius:3px}}
pre{{background:#f4f4f4;padding:16px;border-radius:6px;overflow-x:auto}}</style>
</head><body>{body}</body></html>"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)

def md_to_pdf(src_path, target_ext, out_path):
    import markdown
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.units import cm

    with open(src_path, "r", encoding="utf-8") as f:
        text = f.read()

    pdf_doc = SimpleDocTemplate(out_path, pagesize=A4,
                                leftMargin=2*cm, rightMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    story = []
    for line in text.split("\n"):
        if line.startswith("# "):
            story.append(Paragraph(line[2:], styles["Heading1"]))
        elif line.startswith("## "):
            story.append(Paragraph(line[3:], styles["Heading2"]))
        elif line.startswith("### "):
            story.append(Paragraph(line[4:], styles["Heading3"]))
        elif line.strip():
            story.append(Paragraph(line, styles["Normal"]))
        story.append(Spacer(1, 4))
    pdf_doc.build(story)

def md_to_txt(src_path, target_ext, out_path):
    import re
    with open(src_path, "r", encoding="utf-8") as f:
        text = f.read()
    text = re.sub(r"#{1,6}\s*", "", text)
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"\*(.+?)\*", r"\1", text)
    text = re.sub(r"\[(.+?)\]\(.+?\)", r"\1", text)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(text)

def html_to_pdf(src_path, target_ext, out_path):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.units import cm
    import re

    with open(src_path, "r", encoding="utf-8", errors="replace") as f:
        html = f.read()

    text = re.sub(r"<style[^>]*>.*?</style>", "", html, flags=re.DOTALL)
    text = re.sub(r"<script[^>]*>.*?</script>", "", text, flags=re.DOTALL)
    text = re.sub(r"<[^>]+>", " ", text)
    text = re.sub(r"\s+", " ", text).strip()

    pdf_doc = SimpleDocTemplate(out_path, pagesize=A4,
                                leftMargin=2*cm, rightMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    story = []
    for chunk in text.split(". "):
        if chunk.strip():
            story.append(Paragraph(chunk.strip() + ".", styles["Normal"]))
            story.append(Spacer(1, 4))
    pdf_doc.build(story)

def html_to_txt(src_path, target_ext, out_path):
    import re
    with open(src_path, "r", encoding="utf-8", errors="replace") as f:
        html = f.read()
    text = re.sub(r"<style[^>]*>.*?</style>", "", html, flags=re.DOTALL)
    text = re.sub(r"<script[^>]*>.*?</script>", "", text, flags=re.DOTALL)
    text = re.sub(r"<br\s*/?>", "\n", text)
    text = re.sub(r"<p[^>]*>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(text)

def html_to_md(src_path, target_ext, out_path):
    import markdownify
    with open(src_path, "r", encoding="utf-8", errors="replace") as f:
        html = f.read()
    md = markdownify.markdownify(html, heading_style="ATX")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(md)


# ─────────────────────────────────────────────────────────────────
# DISPATCHER
# ─────────────────────────────────────────────────────────────────

HANDLERS = {
    "image_convert": image_convert,
    "image_to_pdf":  image_to_pdf,
    "pdf_to_image":  pdf_to_image,
    "pdf_to_docx":   pdf_to_docx,
    "docx_to_pdf":   docx_to_pdf,
    "docx_to_txt":   docx_to_txt,
    "txt_to_pdf":    txt_to_pdf,
    "txt_to_docx":   txt_to_docx,
    "txt_to_html":   txt_to_html,
    "csv_to_xlsx":   csv_to_xlsx,
    "xlsx_to_csv":   xlsx_to_csv,
    "csv_to_json":   csv_to_json,
    "json_to_csv":   json_to_csv,
    "xlsx_to_json":  xlsx_to_json,
    "json_to_xlsx":  json_to_xlsx,
    "csv_to_xml":    csv_to_xml,
    "xlsx_to_xml":   xlsx_to_xml,
    "xml_to_json":   xml_to_json,
    "json_to_xml":   json_to_xml,
    "xml_to_csv":    xml_to_csv,
    "md_to_html":    md_to_html,
    "md_to_pdf":     md_to_pdf,
    "md_to_txt":     md_to_txt,
    "html_to_pdf":   html_to_pdf,
    "html_to_txt":   html_to_txt,
    "html_to_md":    html_to_md,
}


# ─────────────────────────────────────────────────────────────────
# FLASK ROUTES
# ─────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return send_from_directory(".", "index.html")

@app.route("/api/formats", methods=["GET"])
def get_formats():
    """Return all supported conversions."""
    result = []
    for (src, tgt) in SUPPORTED_CONVERSIONS.keys():
        result.append({"from": src, "to": tgt})
    return jsonify(result)

@app.route("/api/targets", methods=["GET"])
def get_targets():
    """Return possible target formats for a given source extension."""
    src = request.args.get("ext", "").lower().lstrip(".")
    targets = [tgt for (s, tgt) in SUPPORTED_CONVERSIONS.keys() if s == src]
    return jsonify(sorted(set(targets)))

@app.route("/api/convert", methods=["POST"])
def convert():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    file = request.files["file"]
    target_ext = request.form.get("target", "").lower().lstrip(".")

    if not file.filename:
        return jsonify({"error": "Empty filename"}), 400

    src_ext = get_ext(file.filename)

    handler_name = SUPPORTED_CONVERSIONS.get((src_ext, target_ext))
    if not handler_name:
        return jsonify({
            "error": f"Conversion from .{src_ext} to .{target_ext} is not supported."
        }), 400

    # Save uploaded file
    src_path = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(src_path)

    stem = Path(file.filename).stem
    out_filename = f"{stem}_converted.{target_ext}"
    out_path = os.path.join(OUTPUT_FOLDER, out_filename)

    try:
        handler = HANDLERS[handler_name]
        result = handler(src_path, target_ext, out_path)
        # Some handlers return alternate paths (e.g., zip for multi-page PDFs)
        final_path = result if (result and os.path.exists(str(result))) else out_path
        final_filename = Path(final_path).name

        return send_file(
            final_path,
            as_attachment=True,
            download_name=final_filename
        )
    except Exception as e:
        import traceback
        return jsonify({"error": str(e), "detail": traceback.format_exc()}), 500
    finally:
        # Cleanup
        try:
            os.remove(src_path)
        except Exception:
            pass


if __name__ == "__main__":
    print("🔄 OmniConvert is running at http://127.0.0.1:5050")
    app.run(debug=True, host="0.0.0.0", port=5050)
