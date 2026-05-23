#!/usr/bin/env python3
"""doc2md — Web app para convertir documentos a Markdown."""

import uuid
from pathlib import Path
from flask import Flask, request, jsonify, send_file, render_template

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB

UPLOAD_DIR = Path("uploads")
OUTPUT_DIR = Path("outputs")
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

SUPPORTED = {".pdf", ".docx", ".pptx", ".xlsx", ".xls", ".odt", ".ods", ".odp"}


# ─── Helpers ─────────────────────────────────────────────────────────────────

def _table_texts(tables) -> set[str]:
    """Extrae todos los fragmentos de texto que ya están en tablas."""
    seen = set()
    for table in (tables or []):
        for row in (table or []):
            for cell in (row or []):
                if cell:
                    for token in str(cell).split():
                        seen.add(token.strip())
    return seen


def _is_table_duplicate(line: str, table_tokens: set[str]) -> bool:
    """True si la línea está compuesta casi en su totalidad por tokens de tablas."""
    tokens = line.split()
    if not tokens:
        return False
    matches = sum(1 for t in tokens if t in table_tokens)
    return matches / len(tokens) > 0.75


# ─── Conversores ─────────────────────────────────────────────────────────────

def pdf_to_md(path: Path) -> str:
    import pdfplumber
    lines = []
    with pdfplumber.open(path) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            lines.append(f"\n---\n<!-- Página {i} -->\n")
            tables = page.extract_tables()
            table_tokens = _table_texts(tables)

            # Tablas primero
            for table in (tables or []):
                if not table:
                    continue
                header = table[0]
                lines.append("| " + " | ".join(str(c or "") for c in header) + " |")
                lines.append("| " + " | ".join("---" for _ in header) + " |")
                for row in table[1:]:
                    lines.append("| " + " | ".join(str(c or "").replace("\n", " ") for c in row) + " |")
                lines.append("")

            # Texto — saltando líneas que ya están cubiertas por las tablas
            text = page.extract_text(x_tolerance=3, y_tolerance=3)
            if text:
                filtered = [
                    ln for ln in text.splitlines()
                    if not _is_table_duplicate(ln, table_tokens)
                ]
                clean = "\n".join(filtered).strip()
                if clean:
                    lines.append(clean)

    return "\n".join(lines)


def docx_to_md(path: Path) -> str:
    import mammoth
    with open(path, "rb") as f:
        result = mammoth.convert_to_markdown(f)
    return result.value


def pptx_to_md(path: Path) -> str:
    from pptx import Presentation
    prs = Presentation(path)
    lines = []
    for i, slide in enumerate(prs.slides, 1):
        lines.append(f"\n---\n## Diapositiva {i}\n")
        title_shape = next(
            (s for s in slide.shapes if "title" in s.name.lower() and s.has_text_frame), None
        )
        if title_shape:
            t = title_shape.text_frame.text.strip()
            if t:
                lines.append(f"### {t}\n")
        for shape in slide.shapes:
            if shape == title_shape:
                continue
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if text:
                        lines.append("  " * para.level + f"- {text}")
            elif hasattr(shape, "table"):
                rows = [[c.text.strip() for c in r.cells] for r in shape.table.rows]
                if rows:
                    lines.append("| " + " | ".join(rows[0]) + " |")
                    lines.append("| " + " | ".join("---" for _ in rows[0]) + " |")
                    for row in rows[1:]:
                        lines.append("| " + " | ".join(row) + " |")
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                lines.append(f"\n> **Notas:** {notes}")
    return "\n".join(lines)


def xlsx_to_md(path: Path) -> str:
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    lines = []
    for name in wb.sheetnames:
        ws = wb[name]
        lines.append(f"\n---\n## Hoja: {name}\n")
        rows = [r for r in ws.iter_rows(values_only=True) if any(c is not None for c in r)]
        if not rows:
            lines.append("*(vacía)*")
            continue
        header = [str(c) if c is not None else "" for c in rows[0]]
        lines.append("| " + " | ".join(header) + " |")
        lines.append("| " + " | ".join("---" for _ in header) + " |")
        for row in rows[1:]:
            cells = [str(c) if c is not None else "" for c in row]
            while len(cells) < len(header):
                cells.append("")
            lines.append("| " + " | ".join(cells) + " |")
    wb.close()
    return "\n".join(lines)


# ─── Conversores ODF (LibreOffice) ───────────────────────────────────────────

def odt_to_md(path: Path) -> str:
    """Documento de texto .odt → Markdown."""
    from odf.opendocument import load
    from odf.text import P, H, List, ListItem
    from odf.table import Table, TableRow, TableCell
    from odf import teletype

    doc = load(str(path))
    lines = []

    def get_text(node):
        return teletype.extractText(node).strip()

    def heading_level(node):
        try:
            return int(node.getAttribute("outlinelevel") or 1)
        except Exception:
            return 1

    for node in doc.text.childNodes:
        tag = node.qname[1] if hasattr(node, "qname") else ""

        if tag == "h":
            lvl = heading_level(node)
            txt = get_text(node)
            if txt:
                lines.append("#" * min(lvl + 1, 6) + " " + txt)

        elif tag == "p":
            txt = get_text(node)
            if txt:
                lines.append(txt)
            else:
                lines.append("")

        elif tag == "list":
            for item in node.childNodes:
                if hasattr(item, "qname") and item.qname[1] == "list-item":
                    for p in item.childNodes:
                        txt = get_text(p)
                        if txt:
                            lines.append(f"- {txt}")

        elif tag == "table":
            rows_out = []
            for row in node.childNodes:
                if not hasattr(row, "qname") or row.qname[1] != "table-row":
                    continue
                cells = []
                for cell in row.childNodes:
                    if hasattr(cell, "qname") and cell.qname[1] == "table-cell":
                        cells.append(get_text(cell))
                if any(cells):
                    rows_out.append(cells)
            if rows_out:
                max_cols = max(len(r) for r in rows_out)
                for r in rows_out:
                    while len(r) < max_cols:
                        r.append("")
                lines.append("| " + " | ".join(rows_out[0]) + " |")
                lines.append("| " + " | ".join("---" for _ in rows_out[0]) + " |")
                for row in rows_out[1:]:
                    lines.append("| " + " | ".join(row) + " |")
                lines.append("")

    return "\n".join(lines)


def ods_to_md(path: Path) -> str:
    """Hoja de cálculo .ods → Markdown."""
    from odf.opendocument import load
    from odf.table import Table, TableRow, TableCell
    from odf import teletype

    doc = load(str(path))
    lines = []

    for sheet in doc.spreadsheet.childNodes:
        if not hasattr(sheet, "qname") or sheet.qname[1] != "table":
            continue
        sheet_name = sheet.getAttribute("name") or "Hoja"
        lines.append(f"\n---\n## Hoja: {sheet_name}\n")

        rows_out = []
        for row in sheet.childNodes:
            if not hasattr(row, "qname") or row.qname[1] != "table-row":
                continue
            cells = []
            for cell in row.childNodes:
                if hasattr(cell, "qname") and cell.qname[1] == "table-cell":
                    cells.append(teletype.extractText(cell).strip())
            if any(cells):
                rows_out.append(cells)

        if not rows_out:
            lines.append("*(vacía)*")
            continue

        max_cols = max(len(r) for r in rows_out)
        for r in rows_out:
            while len(r) < max_cols:
                r.append("")

        lines.append("| " + " | ".join(rows_out[0]) + " |")
        lines.append("| " + " | ".join("---" for _ in rows_out[0]) + " |")
        for row in rows_out[1:]:
            lines.append("| " + " | ".join(row) + " |")

    return "\n".join(lines)


def odp_to_md(path: Path) -> str:
    """Presentación .odp → Markdown."""
    from odf.opendocument import load
    from odf.draw import Page
    from odf import teletype

    doc = load(str(path))
    lines = []

    for i, page in enumerate(doc.presentation.childNodes, 1):
        if not hasattr(page, "qname") or page.qname[1] != "page":
            continue
        slide_name = page.getAttribute("name") or f"Diapositiva {i}"
        lines.append(f"\n---\n## {slide_name}\n")

        for frame in page.childNodes:
            if not hasattr(frame, "qname"):
                continue
            txt = teletype.extractText(frame).strip()
            if txt:
                for line in txt.splitlines():
                    line = line.strip()
                    if line:
                        lines.append(f"- {line}")

    return "\n".join(lines)


# ─── Dispatcher ──────────────────────────────────────────────────────────────

CONVERTERS = {
    ".pdf":  pdf_to_md,
    ".docx": docx_to_md,
    ".pptx": pptx_to_md,
    ".xlsx": xlsx_to_md,
    ".xls":  xlsx_to_md,
    ".odt":  odt_to_md,
    ".ods":  ods_to_md,
    ".odp":  odp_to_md,
}


# ─── Rutas ───────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/convert", methods=["POST"])
def convert():
    if "file" not in request.files:
        return jsonify({"error": "No se recibió ningún archivo"}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"error": "Nombre de archivo vacío"}), 400

    ext = Path(file.filename).suffix.lower()
    if ext not in SUPPORTED:
        return jsonify({"error": f"Formato '{ext}' no soportado. Usa: {', '.join(sorted(SUPPORTED))}"}), 400

    uid = uuid.uuid4().hex[:8]
    input_path = UPLOAD_DIR / f"{uid}{ext}"
    output_path = OUTPUT_DIR / f"{uid}.md"

    file.save(input_path)

    try:
        md_content = CONVERTERS[ext](input_path)
        header = f"<!-- Convertido de: {file.filename} | doc2md -->\n\n"
        full = header + md_content.strip() + "\n"
        output_path.write_text(full, encoding="utf-8")

        char_count = len(full)
        line_count = full.count("\n")
        token_estimate = char_count // 4

        return jsonify({
            "success": True,
            "filename": Path(file.filename).stem + ".md",
            "uid": uid,
            "preview": full[:3000],
            "stats": {
                "chars": char_count,
                "lines": line_count,
                "tokens_approx": token_estimate,
            }
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        if input_path.exists():
            input_path.unlink()


@app.route("/download/<uid>")
def download(uid):
    uid = uid.replace("/", "").replace(".", "")[:16]
    path = OUTPUT_DIR / f"{uid}.md"
    fname = request.args.get("name", "output.md")
    if not path.exists():
        return "Archivo no encontrado", 404
    return send_file(path, as_attachment=True, download_name=fname)


if __name__ == "__main__":
    print("\n  doc2md corriendo en → http://localhost:5000\n")
    app.run(debug=True, port=5000)
