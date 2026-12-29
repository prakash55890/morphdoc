"""
Universal Document Converter Engine.

Supports high-fidelity conversions across:
- PDF <-> PPTX, XLSX, DOCX, CSV, TXT, PNG/JPG, JSON, HTML
- PPTX <-> PDF, XLSX, DOCX, TXT, PNG, JSON, HTML
- XLSX <-> PDF, PPTX, DOCX, CSV, TXT, JSON, HTML
- CSV <-> XLSX, PDF, PPTX, DOCX, JSON, TXT, HTML
- DOCX <-> PDF, PPTX, XLSX, TXT, HTML, JSON
- TXT / MD <-> PDF, PPTX, DOCX, XLSX, HTML, JSON
- JSON <-> XLSX, CSV, PDF, PPTX, HTML, TXT
- Images (PNG/JPG/WEBP) <-> PDF, PPTX, PNG/JPG/WEBP
- PDF Tools: Merge multiple PDFs, Split/Extract PDF pages
"""

from __future__ import annotations

import csv
import html
import io
import json
import os
import re
import zipfile
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF
import pdfplumber
from docx import Document as DocxDocument
from docx.shared import Inches as DocxInches, Pt as DocxPt, RGBColor as DocxRGBColor
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape, letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import (
    Image as RLImage,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# ---------------------------------------------------------------------------
# Format Registry
# ---------------------------------------------------------------------------

SUPPORTED_OUTPUTS: Dict[str, List[str]] = {
    "pdf": ["pptx", "xlsx", "docx", "csv", "txt", "png", "jpg", "html", "json"],
    "pptx": ["pdf", "xlsx", "docx", "txt", "png", "html", "json"],
    "xlsx": ["pdf", "pptx", "docx", "csv", "txt", "html", "json"],
    "xls": ["pdf", "pptx", "docx", "csv", "txt", "html", "json"],
    "csv": ["xlsx", "pdf", "pptx", "docx", "txt", "html", "json"],
    "docx": ["pdf", "pptx", "xlsx", "txt", "html", "json"],
    "txt": ["pdf", "pptx", "docx", "xlsx", "csv", "html", "json"],
    "md": ["pdf", "pptx", "docx", "xlsx", "html", "json"],
    "json": ["xlsx", "csv", "pdf", "pptx", "docx", "txt", "html"],
    "png": ["pdf", "pptx", "jpg", "webp"],
    "jpg": ["pdf", "pptx", "png", "webp"],
    "jpeg": ["pdf", "pptx", "png", "webp"],
    "webp": ["pdf", "pptx", "png", "jpg"],
}

MIME_TYPES: Dict[str, str] = {
    "pdf": "application/pdf",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "csv": "text/csv; charset=utf-8",
    "txt": "text/plain; charset=utf-8",
    "html": "text/html; charset=utf-8",
    "json": "application/json; charset=utf-8",
    "png": "image/png",
    "jpg": "image/jpeg",
    "webp": "image/webp",
    "zip": "application/zip",
}

THEMES: Dict[str, Dict[str, Tuple[int, int, int]]] = {
    "slate": {
        "bg": (250, 250, 252),
        "primary": (30, 41, 59),
        "accent": (37, 99, 235),
        "muted": (100, 116, 139),
        "surface": (241, 245, 249),
        "text": (15, 23, 42),
    },
    "ocean": {
        "bg": (248, 251, 255),
        "primary": (12, 74, 110),
        "accent": (2, 132, 199),
        "muted": (71, 85, 105),
        "surface": (224, 242, 254),
        "text": (15, 23, 42),
    },
    "forest": {
        "bg": (248, 252, 249),
        "primary": (20, 83, 45),
        "accent": (22, 163, 74),
        "muted": (75, 85, 99),
        "surface": (220, 252, 231),
        "text": (20, 30, 24),
    },
    "ink": {
        "bg": (255, 255, 255),
        "primary": (24, 24, 27),
        "accent": (180, 83, 9),
        "muted": (113, 113, 122),
        "surface": (244, 244, 245),
        "text": (24, 24, 27),
    },
}


def _get_theme(name: str = "slate") -> Dict[str, Tuple[int, int, int]]:
    return THEMES.get(name, THEMES["slate"])


def _hex(rgb: Tuple[int, int, int]) -> str:
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _rl_color(rgb: Tuple[int, int, int]) -> colors.Color:
    return colors.Color(rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0)


def _decode_bytes(data: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


MAX_PDF_PAGES = 50
MAX_IMAGE_PAGES = 30
MAX_ROWS = 5000


def parse_page_range(spec: Optional[str], total_pages: int) -> List[int]:
    """Parse 1-based page range string like '1-3,5,7-' into 0-based indices."""
    if not spec or not spec.strip():
        return list(range(total_pages))
    indices: List[int] = []
    seen = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start_s, end_s = part.split("-", 1)
            start = int(start_s.strip()) if start_s.strip() else 1
            end = int(end_s.strip()) if end_s.strip() else total_pages
            if start > end:
                start, end = end, start
            for p in range(max(1, start), min(total_pages, end) + 1):
                if p - 1 not in seen:
                    seen.add(p - 1)
                    indices.append(p - 1)
        else:
            p = int(part)
            if 1 <= p <= total_pages and (p - 1) not in seen:
                seen.add(p - 1)
                indices.append(p - 1)
    if not indices:
        raise ValueError(f"No valid pages matched range '{spec}' (total pages: {total_pages}).")
    return indices


def _try_numeric(val: Any) -> Any:
    if val is None or isinstance(val, (int, float, bool)):
        return val
    s = str(val).strip()
    if not s:
        return ""
    cleaned = s.replace(",", "")
    if re.fullmatch(r"-?\d+", cleaned):
        try:
            return int(cleaned)
        except ValueError:
            return s
    if re.fullmatch(r"-?\d+\.\d+", cleaned):
        try:
            return float(cleaned)
        except ValueError:
            return s
    return s


def _safe_sheet_name(name: str, existing: set) -> str:
    clean = re.sub(r"[\\/*?:\[\]]", "_", str(name).strip()) or "Sheet"
    clean = clean[:31]
    candidate = clean
    i = 2
    while candidate in existing:
        suffix = f"_{i}"
        candidate = clean[: 31 - len(suffix)] + suffix
        i += 1
    existing.add(candidate)
    return candidate


def _xml_escape(text: str) -> str:
    return html.escape(str(text or ""), quote=True)


# ---------------------------------------------------------------------------
# Extractors
# ---------------------------------------------------------------------------

def extract_pdf(data: bytes, page_range: Optional[str] = None, with_tables: bool = True) -> Dict[str, Any]:
    doc = fitz.open(stream=data, filetype="pdf")
    total = len(doc)
    indices = parse_page_range(page_range, total)
    if len(indices) > MAX_PDF_PAGES:
        doc.close()
        raise ValueError(f"Max {MAX_PDF_PAGES} pages at a time. Use a page range.")
    pages: List[Dict[str, Any]] = []

    with pdfplumber.open(io.BytesIO(data)) as plumber:
        for idx in indices:
            fitz_page = doc[idx]
            text = fitz_page.get_text("text") or ""
            lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
            tables: List[List[List[str]]] = []
            try:
                raw_tables = (plumber.pages[idx].extract_tables() or []) if with_tables else []
                for tbl in raw_tables:
                    cleaned_tbl = [
                        [(cell or "").replace("\n", " ").strip() for cell in row]
                        for row in tbl
                        if any((c or "").strip() for c in row)
                    ]
                    if cleaned_tbl:
                        tables.append(cleaned_tbl)
            except Exception:
                pass
            plumber.pages[idx].close()  # free this page's cache
            pages.append({
                "index": idx + 1,
                "text": text.strip(),
                "lines": lines,
                "tables": tables,
                "width": fitz_page.rect.width,
                "height": fitz_page.rect.height,
            })
    doc.close()
    return {"type": "pdf", "total_pages": total, "pages": pages}


def extract_pptx(data: bytes) -> Dict[str, Any]:
    prs = Presentation(io.BytesIO(data))
    slides: List[Dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        title = ""
        bullets: List[str] = []
        tables: List[List[List[str]]] = []
        images: List[bytes] = []
        notes = ""

        if slide.shapes.title and slide.shapes.title.text:
            title = slide.shapes.title.text.strip()

        for shape in slide.shapes:
            if shape.has_table:
                tbl = []
                for row in shape.table.rows:
                    tbl.append([cell.text.replace("\n", " ").strip() for cell in row.cells])
                if tbl:
                    tables.append(tbl)
            elif shape.has_text_frame:
                if slide.shapes.title and shape == slide.shapes.title:
                    continue
                for p in shape.text_frame.paragraphs:
                    t = p.text.strip()
                    if t:
                        bullets.append(t)
            elif shape.shape_type == 13:  # PICTURE
                try:
                    images.append(shape.image.blob)
                except Exception:
                    pass

        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass

        slides.append({
            "index": idx,
            "title": title or f"Slide {idx}",
            "bullets": bullets,
            "tables": tables,
            "images": images,
            "notes": notes,
        })
    return {
        "type": "pptx",
        "width_in": prs.slide_width / 914400.0,
        "height_in": prs.slide_height / 914400.0,
        "slides": slides,
    }


def extract_xlsx(data: bytes) -> Dict[str, Any]:
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    sheets: List[Dict[str, Any]] = []
    total = 0
    try:
        for ws in wb.worksheets:
            ws.reset_dimensions()  # some files store wrong sheet sizes
            rows: List[List[Any]] = []
            for row in ws.iter_rows(values_only=True):
                vals = ["" if v is None else v for v in row]
                if any(str(v).strip() for v in vals):
                    rows.append(vals)
                    total += 1
                    if total > MAX_ROWS:
                        raise ValueError(f"Max {MAX_ROWS} rows per file.")
            width = max((len(r) for r in rows), default=0)
            rows = [r + [""] * (width - len(r)) for r in rows]
            sheets.append({"name": ws.title, "rows": rows})
    finally:
        wb.close()
    return {"type": "xlsx", "sheets": sheets}


def extract_csv(data: bytes) -> Dict[str, Any]:
    text = _decode_bytes(data)
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    rows: List[List[str]] = []
    for row in csv.reader(io.StringIO(text), dialect):
        if any(cell.strip() for cell in row):
            rows.append(row)
            if len(rows) > MAX_ROWS:
                raise ValueError(f"Max {MAX_ROWS} rows per file.")
    return {"type": "csv", "sheets": [{"name": "Data", "rows": rows}]}


def extract_docx(data: bytes) -> Dict[str, Any]:
    doc = DocxDocument(io.BytesIO(data))
    sections: List[Dict[str, Any]] = []
    current_title = "Document"
    current_lines: List[str] = []

    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        style_name = (p.style.name or "").lower() if p.style else ""
        if "heading" in style_name or style_name == "title":
            if current_lines:
                sections.append({"title": current_title, "lines": current_lines})
                current_lines = []
            current_title = t
        else:
            current_lines.append(t)

    if current_lines or not sections:
        sections.append({"title": current_title, "lines": current_lines})

    tables: List[List[List[str]]] = []
    for tbl in doc.tables:
        rows = [[cell.text.replace("\n", " ").strip() for cell in row.cells] for row in tbl.rows]
        if rows:
            tables.append(rows)

    return {"type": "docx", "sections": sections, "tables": tables}


def extract_txt(data: bytes, is_markdown: bool = False) -> Dict[str, Any]:
    text = _decode_bytes(data)
    sections: List[Dict[str, Any]] = []
    if is_markdown:
        cur_title = "Overview"
        cur_lines: List[str] = []
        for raw in text.splitlines():
            s = raw.strip()
            if s.startswith("#"):
                if cur_lines:
                    sections.append({"title": cur_title, "lines": cur_lines})
                    cur_lines = []
                cur_title = s.lstrip("#").strip() or cur_title
            elif s:
                cur_lines.append(s.lstrip("-*• ").strip() if s.startswith(("- ", "* ", "• ")) else s)
        if cur_lines or not sections:
            sections.append({"title": cur_title, "lines": cur_lines})
    else:
        paragraphs = [blk.strip() for blk in re.split(r"\n\s*\n", text) if blk.strip()]
        if not paragraphs and text.strip():
            paragraphs = [text.strip()]
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        sections.append({"title": "Document Content", "lines": lines or paragraphs})
    return {"type": "txt", "text": text, "sections": sections}


def extract_json(data: bytes) -> Dict[str, Any]:
    parsed = json.loads(_decode_bytes(data))
    rows: List[List[Any]] = []
    if isinstance(parsed, list) and parsed and all(isinstance(x, dict) for x in parsed):
        keys: List[str] = []
        seen = set()
        for item in parsed:
            for k in item.keys():
                if k not in seen:
                    seen.add(k)
                    keys.append(str(k))
        rows.append(keys)
        for item in parsed:
            rows.append([
                json.dumps(item[k], ensure_ascii=False)
                if isinstance(item.get(k), (dict, list))
                else item.get(k, "")
                for k in keys
            ])
    elif isinstance(parsed, list):
        rows.append(["Index", "Value"])
        for i, v in enumerate(parsed, start=1):
            rows.append([i, json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else v])
    elif isinstance(parsed, dict):
        rows.append(["Key", "Value"])
        for k, v in parsed.items():
            rows.append([str(k), json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else v])
    else:
        rows.append(["Value"])
        rows.append([str(parsed)])
    return {"type": "json", "parsed": parsed, "sheets": [{"name": "JSON Data", "rows": rows}]}


# ---------------------------------------------------------------------------
# Generic Writers
# ---------------------------------------------------------------------------

def _style_worksheet(ws, rows: List[List[Any]], theme_name: str = "slate") -> None:
    th = _get_theme(theme_name)
    header_fill = PatternFill(start_color=_hex(th["primary"]), end_color=_hex(th["primary"]), fill_type="solid")
    zebra_fill = PatternFill(start_color=_hex(th["surface"]), end_color=_hex(th["surface"]), fill_type="solid")
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    max_cols = max((len(r) for r in rows), default=0)
    col_widths = [12] * max_cols

    for r_idx, row in enumerate(rows, start=1):
        for c_idx in range(max_cols):
            val = row[c_idx] if c_idx < len(row) else ""
            if r_idx > 1:
                val = _try_numeric(val)
            cell = ws.cell(row=r_idx, column=c_idx + 1, value=val)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if r_idx == 1:
                cell.font = Font(bold=True, color="FFFFFF", size=11)
                cell.fill = header_fill
            else:
                cell.font = Font(color="1E293B", size=10)
                if r_idx % 2 == 1:
                    cell.fill = zebra_fill
            length = len(str(val))
            if length + 3 > col_widths[c_idx]:
                col_widths[c_idx] = min(48, length + 3)

    for c_idx, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = max(10, w)
    if rows:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(max(1, max_cols))}{len(rows)}"


def build_xlsx(sheets: List[Tuple[str, List[List[Any]]]], theme: str = "slate") -> bytes:
    wb = Workbook()
    default_ws = wb.active
    used: set = set()
    first = True
    for name, rows in sheets:
        safe = _safe_sheet_name(name, used)
        ws = default_ws if first else wb.create_sheet(title=safe)
        ws.title = safe
        first = False
        _style_worksheet(ws, rows or [["Empty"]], theme)
    if first:
        ws = default_ws
        ws.title = "Sheet1"
        ws.append(["No tabular content found"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_csv(rows: List[List[Any]]) -> bytes:
    buf = io.StringIO()
    writer = csv.writer(buf)
    for r in rows:
        writer.writerow(["" if v is None else v for v in r])
    return buf.getvalue().encode("utf-8-sig")


def build_pptx(
    slides_data: List[Dict[str, Any]],
    doc_title: str = "Converted Presentation",
    theme: str = "slate",
) -> bytes:
    th = _get_theme(theme)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def set_bg(slide, rgb):
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(*rgb)

    def add_bar(slide):
        bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor(*th["accent"])
        bar.line.fill.background()

    def add_footer(slide, page_num: int):
        tb = slide.shapes.add_textbox(Inches(0.6), Inches(7.0), Inches(12.1), Inches(0.35))
        tf = tb.text_frame
        p = tf.paragraphs[0]
        p.text = f"{doc_title}   •   {page_num}"
        p.font.size = Pt(10)
        p.font.color.rgb = RGBColor(*th["muted"])
        p.alignment = PP_ALIGN.RIGHT

    slide_num = 0
    for item in slides_data:
        slide_num += 1
        slide = prs.slides.add_slide(blank)
        set_bg(slide, th["bg"])
        add_bar(slide)

        # Title
        title_text = str(item.get("title") or f"Slide {slide_num}")[:140]
        title_box = slide.shapes.add_textbox(Inches(0.65), Inches(0.45), Inches(12.0), Inches(0.85))
        tf_t = title_box.text_frame
        tf_t.word_wrap = True
        p_t = tf_t.paragraphs[0]
        p_t.text = title_text
        p_t.font.size = Pt(28)
        p_t.font.bold = True
        p_t.font.color.rgb = RGBColor(*th["primary"])

        y_cursor = 1.4
        bullets = item.get("bullets") or []
        tables = item.get("tables") or []
        image_bytes = item.get("image_bytes")

        if image_bytes:
            try:
                pil_img = Image.open(io.BytesIO(image_bytes))
                iw, ih = pil_img.size
                max_w, max_h = 11.8, 5.2
                scale = min(max_w / max(iw, 1), max_h / max(ih, 1))
                w_in, h_in = iw * scale, ih * scale
                left = (13.333 - w_in) / 2.0
                top = y_cursor + (max_h - h_in) / 2.0
                slide.shapes.add_picture(io.BytesIO(image_bytes), Inches(left), Inches(top), width=Inches(w_in), height=Inches(h_in))
            except Exception:
                pass
        else:
            if bullets:
                body_h = 2.2 if tables else 5.2
                tb = slide.shapes.add_textbox(Inches(0.7), Inches(y_cursor), Inches(11.9), Inches(body_h))
                tf = tb.text_frame
                tf.word_wrap = True
                max_items = 10 if tables else 16
                for i, b in enumerate(bullets[:max_items]):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    p.text = f"•  {str(b)[:260]}"
                    p.font.size = Pt(15 if not tables else 13)
                    p.font.color.rgb = RGBColor(*th["text"])
                    p.space_after = Pt(8)
                y_cursor += body_h + 0.15

            if tables:
                tbl_rows = tables[0][:14]
                n_rows = len(tbl_rows)
                n_cols = min(10, max((len(r) for r in tbl_rows), default=1))
                if n_rows > 0 and n_cols > 0:
                    tbl_h = min(4.8, max(1.2, 0.42 * n_rows))
                    shape = slide.shapes.add_table(n_rows, n_cols, Inches(0.65), Inches(y_cursor), Inches(12.0), Inches(tbl_h))
                    t = shape.table
                    for r_i, row in enumerate(tbl_rows):
                        for c_i in range(n_cols):
                            cell = t.cell(r_i, c_i)
                            val = str(row[c_i])[:120] if c_i < len(row) else ""
                            cell.text = val
                            cell.fill.solid()
                            if r_i == 0:
                                cell.fill.fore_color.rgb = RGBColor(*th["primary"])
                                for p in cell.text_frame.paragraphs:
                                    p.font.bold = True
                                    p.font.size = Pt(11)
                                    p.font.color.rgb = RGBColor(255, 255, 255)
                            else:
                                cell.fill.fore_color.rgb = RGBColor(*(th["surface"] if r_i % 2 == 1 else (255, 255, 255)))
                                for p in cell.text_frame.paragraphs:
                                    p.font.size = Pt(10)
                                    p.font.color.rgb = RGBColor(*th["text"])

        add_footer(slide, slide_num)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def build_docx(
    sections: List[Dict[str, Any]],
    doc_title: str = "Converted Document",
    theme: str = "slate",
) -> bytes:
    th = _get_theme(theme)
    doc = DocxDocument()
    heading = doc.add_heading(doc_title, level=0)
    for run in heading.runs:
        run.font.color.rgb = DocxRGBColor(*th["primary"])

    for idx, sec in enumerate(sections):
        title = sec.get("title")
        if title:
            h = doc.add_heading(str(title), level=1)
            for run in h.runs:
                run.font.color.rgb = DocxRGBColor(*th["accent"])
        for line in sec.get("lines") or []:
            p = doc.add_paragraph(str(line))
            for run in p.runs:
                run.font.size = DocxPt(10.5)
        for tbl_rows in sec.get("tables") or []:
            if not tbl_rows:
                continue
            n_cols = max(len(r) for r in tbl_rows)
            if n_cols == 0:
                continue
            table = doc.add_table(rows=len(tbl_rows), cols=n_cols)
            table.style = "Light Grid Accent 1"
            for r_i, row in enumerate(tbl_rows):
                for c_i in range(n_cols):
                    val = str(row[c_i]) if c_i < len(row) else ""
                    cell = table.cell(r_i, c_i)
                    cell.text = val
                    if r_i == 0:
                        for p in cell.paragraphs:
                            for run in p.runs:
                                run.bold = True
            doc.add_paragraph("")
        if idx < len(sections) - 1 and sec.get("page_break"):
            doc.add_page_break()

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _build_rl_table(rows: List[List[Any]], usable_width: float, th: Dict[str, Tuple[int, int, int]]) -> Table:
    max_cols = min(14, max((len(r) for r in rows), default=1))
    cell_style = ParagraphStyle(
        "Cell", fontName="Helvetica", fontSize=7.8 if max_cols > 7 else 8.6, leading=10.5,
        textColor=_rl_color(th["text"]),
    )
    head_style = ParagraphStyle(
        "Head", fontName="Helvetica-Bold", fontSize=8.0 if max_cols > 7 else 8.8, leading=10.8,
        textColor=colors.white,
    )
    data = []
    for r_i, row in enumerate(rows):
        styled_row = []
        for c_i in range(max_cols):
            val = str(row[c_i]) if c_i < len(row) else ""
            styled_row.append(Paragraph(_xml_escape(val[:300]), head_style if r_i == 0 else cell_style))
        data.append(styled_row)

    col_w = usable_width / max(1, max_cols)
    tbl = Table(data, colWidths=[col_w] * max_cols, repeatRows=1)
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), _rl_color(th["primary"])),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, _rl_color(th["surface"])]),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return tbl


def build_pdf_from_sections(
    sections: List[Dict[str, Any]],
    doc_title: str = "Converted Document",
    orientation: str = "portrait",
    theme: str = "slate",
) -> bytes:
    th = _get_theme(theme)
    pagesize = landscape(A4) if orientation == "landscape" else A4
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=pagesize,
        leftMargin=0.6 * inch,
        rightMargin=0.6 * inch,
        topMargin=0.65 * inch,
        bottomMargin=0.65 * inch,
        title=doc_title,
    )
    usable_w = pagesize[0] - 1.2 * inch

    styles = getSampleStyleSheet()
    title_st = ParagraphStyle("DocTitle", parent=styles["Title"], textColor=_rl_color(th["primary"]), fontSize=20, spaceAfter=14, alignment=0)
    h1_st = ParagraphStyle("SecH1", parent=styles["Heading2"], textColor=_rl_color(th["accent"]), fontSize=13, spaceBefore=12, spaceAfter=6)
    body_st = ParagraphStyle("Body", parent=styles["BodyText"], textColor=_rl_color(th["text"]), fontSize=9.8, leading=14, spaceAfter=4)

    story: List[Any] = [Paragraph(_xml_escape(doc_title), title_st), Spacer(1, 6)]

    for idx, sec in enumerate(sections):
        if sec.get("title"):
            story.append(Paragraph(_xml_escape(str(sec["title"])), h1_st))
        for line in sec.get("lines") or []:
            story.append(Paragraph(_xml_escape(str(line)), body_st))
        for tbl_rows in sec.get("tables") or []:
            if tbl_rows:
                story.append(Spacer(1, 6))
                story.append(_build_rl_table(tbl_rows, usable_w, th))
                story.append(Spacer(1, 10))
        if idx < len(sections) - 1 and sec.get("page_break"):
            story.append(PageBreak())

    def draw_footer(c, d):
        c.saveState()
        c.setFont("Helvetica", 8)
        c.setFillColor(_rl_color(th["muted"]))
        c.drawRightString(pagesize[0] - 0.6 * inch, 0.35 * inch, f"Page {d.page}")
        c.drawString(0.6 * inch, 0.35 * inch, doc_title[:65])
        c.restoreState()

    doc.build(story, onFirstPage=draw_footer, onLaterPages=draw_footer)
    return buf.getvalue()


def build_pdf_from_slides(slides: List[Dict[str, Any]], doc_title: str = "Presentation", theme: str = "slate") -> bytes:
    """Render PPTX slides onto crisp 16:9 landscape PDF pages."""
    th = _get_theme(theme)
    page_w, page_h = 13.333 * inch, 7.5 * inch
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=(page_w, page_h))
    c.setTitle(doc_title)

    for s_idx, s in enumerate(slides, start=1):
        # Background
        c.setFillColor(_rl_color(th["bg"]))
        c.rect(0, 0, page_w, page_h, fill=1, stroke=0)
        # Top accent bar
        c.setFillColor(_rl_color(th["accent"]))
        c.rect(0, page_h - 0.12 * inch, page_w, 0.12 * inch, fill=1, stroke=0)

        # Slide title
        c.setFillColor(_rl_color(th["primary"]))
        c.setFont("Helvetica-Bold", 24)
        c.drawString(0.65 * inch, page_h - 0.9 * inch, str(s.get("title") or f"Slide {s_idx}")[:95])

        y = page_h - 1.55 * inch

        # Embedded images
        imgs = s.get("images") or []
        if imgs and not s.get("bullets") and not s.get("tables"):
            try:
                pil_img = Image.open(io.BytesIO(imgs[0]))
                iw, ih = pil_img.size
                scale = min((11.8 * inch) / max(iw, 1), (5.0 * inch) / max(ih, 1))
                dw, dh = iw * scale, ih * scale
                c.drawImage(ImageReader(io.BytesIO(imgs[0])), (page_w - dw) / 2, 0.9 * inch + (5.0 * inch - dh) / 2, dw, dh)
            except Exception:
                pass
        else:
            # Bullets
            bullet_style = ParagraphStyle("B", fontName="Helvetica", fontSize=14, leading=19, textColor=_rl_color(th["text"]))
            for b in (s.get("bullets") or [])[:12]:
                p = Paragraph(f"•  {_xml_escape(str(b)[:320])}", bullet_style)
                _, ph = p.wrap(11.9 * inch, y - 0.9 * inch)
                if y - ph < 0.85 * inch:
                    break
                p.drawOn(c, 0.7 * inch, y - ph)
                y -= ph + 10

            # Tables
            for tbl_rows in (s.get("tables") or [])[:1]:
                if tbl_rows and y > 1.8 * inch:
                    rl_tbl = _build_rl_table(tbl_rows[:12], 12.0 * inch, th)
                    _, th_h = rl_tbl.wrap(12.0 * inch, y - 0.85 * inch)
                    if y - th_h > 0.45 * inch:
                        rl_tbl.drawOn(c, 0.65 * inch, y - th_h)

        # Footer
        c.setFont("Helvetica", 9.5)
        c.setFillColor(_rl_color(th["muted"]))
        c.drawString(0.65 * inch, 0.32 * inch, doc_title[:70])
        c.drawRightString(page_w - 0.65 * inch, 0.32 * inch, f"{s_idx} / {len(slides)}")
        c.showPage()

    c.save()
    return buf.getvalue()


def build_html(
    sections: List[Dict[str, Any]],
    doc_title: str = "Converted Document",
    theme: str = "slate",
) -> bytes:
    th = _get_theme(theme)
    primary = f"rgb{th['primary']}"
    accent = f"rgb{th['accent']}"
    surface = f"rgb{th['surface']}"
    parts = [
        "<!doctype html><html lang='en'><head><meta charset='utf-8'>",
        f"<title>{_xml_escape(doc_title)}</title>",
        "<meta name='viewport' content='width=device-width,initial-scale=1'>",
        f"<style>body{{font-family:system-ui,-apple-system,sans-serif;max-width:960px;margin:2rem auto;padding:0 1.25rem;color:#1e293b;line-height:1.6}}"
        f"h1{{color:{primary};border-bottom:2px solid {accent};padding-bottom:.4rem}}h2{{color:{accent};margin-top:2rem}}"
        f"table{{width:100%;border-collapse:collapse;margin:1rem 0;font-size:.9rem}}th{{background:{primary};color:#fff;text-align:left;padding:.55rem .7rem}}"
        f"td{{border:1px solid #cbd5e1;padding:.5rem .7rem}}tr:nth-child(even) td{{background:{surface}}}"
        f"section{{margin-bottom:2rem}}</style></head><body>",
        f"<h1>{_xml_escape(doc_title)}</h1>",
    ]
    for sec in sections:
        parts.append("<section>")
        if sec.get("title"):
            parts.append(f"<h2>{_xml_escape(str(sec['title']))}</h2>")
        for line in sec.get("lines") or []:
            parts.append(f"<p>{_xml_escape(str(line))}</p>")
        for tbl in sec.get("tables") or []:
            if not tbl:
                continue
            parts.append("<table><thead><tr>")
            for cell in tbl[0]:
                parts.append(f"<th>{_xml_escape(str(cell))}</th>")
            parts.append("</tr></thead><tbody>")
            for row in tbl[1:]:
                parts.append("<tr>")
                for cell in row:
                    parts.append(f"<td>{_xml_escape(str(cell))}</td>")
                parts.append("</tr>")
            parts.append("</tbody></table>")
        parts.append("</section>")
    parts.append("</body></html>")
    return "\n".join(parts).encode("utf-8")


def build_pdf_from_images(images: List[Tuple[str, bytes]], orientation: str = "auto") -> bytes:
    buf = io.BytesIO()
    first_pil = Image.open(io.BytesIO(images[0][1]))
    default_ps = landscape(A4) if (orientation == "landscape" or (orientation == "auto" and first_pil.width > first_pil.height)) else A4
    c = rl_canvas.Canvas(buf, pagesize=default_ps)
    for _, img_bytes in images:
        pil = Image.open(io.BytesIO(img_bytes))
        if pil.mode not in ("RGB", "L"):
            bg = Image.new("RGB", pil.size, (255, 255, 255))
            if pil.mode == "RGBA":
                bg.paste(pil, mask=pil.split()[3])
            else:
                bg.paste(pil.convert("RGB"))
            pil = bg
        out = io.BytesIO()
        pil.save(out, format="JPEG", quality=92)
        out.seek(0)
        if orientation == "auto":
            ps = landscape(A4) if pil.width > pil.height else A4
        elif orientation == "landscape":
            ps = landscape(A4)
        else:
            ps = A4
        c.setPageSize(ps)
        pw, ph = ps
        margin = 0.35 * inch
        scale = min((pw - 2 * margin) / pil.width, (ph - 2 * margin) / pil.height)
        dw, dh = pil.width * scale, pil.height * scale
        c.drawImage(ImageReader(out), (pw - dw) / 2, (ph - dh) / 2, dw, dh)
        c.showPage()
    c.save()
    return buf.getvalue()


def render_pdf_to_images(data: bytes, fmt: str = "png", dpi: int = 150, page_range: Optional[str] = None) -> Tuple[bytes, str, int]:
    ext = "jpg" if fmt == "jpg" else "png"
    with fitz.open(stream=data, filetype="pdf") as doc:
        indices = parse_page_range(page_range, len(doc))
        if len(indices) > MAX_IMAGE_PAGES:
            raise ValueError(f"Max {MAX_IMAGE_PAGES} pages at a time. Use a page range.")

        def render(idx: int) -> bytes:
            page = doc[idx]
            area = max(1.0, page.rect.width * page.rect.height)
            zoom = min(dpi / 72.0, (4_000_000 / area) ** 0.5)  # about 4 megapixels max
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            return pix.tobytes(ext, jpg_quality=90)

        if len(indices) == 1:
            return render(indices[0]), ext, 1

        # one page in memory at a time; images are already compressed
        zbuf = io.BytesIO()
        with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_STORED) as zf:
            for idx in indices:
                zf.writestr(f"page_{idx + 1}.{ext}", render(idx))
        return zbuf.getvalue(), "zip", len(indices)


# ---------------------------------------------------------------------------
# Main Conversion Dispatcher
# ---------------------------------------------------------------------------

def convert_document(
    data: bytes,
    filename: str,
    target_fmt: str,
    options: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Convert a single file to `target_fmt`.

    Returns dict:
        {
            "bytes": bytes,
            "filename": str,
            "ext": str,
            "mime": str,
            "meta": str,   # short human summary (e.g. "4 pages converted")
        }
    """
    options = options or {}
    stem = os.path.splitext(filename)[0] or "converted"
    src_ext = os.path.splitext(filename)[1].lower().lstrip(".")
    tgt = target_fmt.lower().lstrip(".")
    if src_ext == "jpeg":
        src_ext = "jpg"
    if tgt == "jpeg":
        tgt = "jpg"

    theme = options.get("theme", "slate")
    orientation = options.get("orientation", "portrait")
    page_range = options.get("page_range") or None
    dpi = int(options.get("dpi") or 150)

    # ---------- Image -> Image / PDF / PPTX ----------
    if src_ext in ("png", "jpg", "webp"):
        if tgt == "pdf":
            out = build_pdf_from_images([(filename, data)], orientation=orientation if orientation != "portrait" else "auto")
            return _result(out, f"{stem}.pdf", "pdf", "1 image → PDF")
        if tgt == "pptx":
            out = build_pptx([{"title": stem, "image_bytes": data}], doc_title=stem, theme=theme)
            return _result(out, f"{stem}.pptx", "pptx", "1 image → 1 slide")
        if tgt in ("png", "jpg", "webp"):
            img = Image.open(io.BytesIO(data))
            if tgt == "jpg" and img.mode in ("RGBA", "LA", "P"):
                bg = Image.new("RGB", img.size, (255, 255, 255))
                bg.paste(img.convert("RGBA"), mask=img.convert("RGBA").split()[3] if img.mode == "RGBA" else None)
                img = bg
            out_buf = io.BytesIO()
            fmt_name = {"png": "PNG", "jpg": "JPEG", "webp": "WEBP"}[tgt]
            img.save(out_buf, format=fmt_name, quality=92)
            return _result(out_buf.getvalue(), f"{stem}.{tgt}", tgt, f"{img.width}×{img.height}px → {tgt.upper()}")

    # ---------- PDF -> * ----------
    if src_ext == "pdf":
        if tgt in ("png", "jpg"):
            out, out_ext, count = render_pdf_to_images(data, fmt=tgt, dpi=dpi, page_range=page_range)
            out_name = f"{stem}.{tgt}" if out_ext != "zip" else f"{stem}_pages.zip"
            return _result(out, out_name, out_ext, f"{count} page{'s' if count != 1 else ''} rendered at {dpi} DPI")

        parsed = extract_pdf(data, page_range=page_range, with_tables=tgt not in ("pptx", "txt"))
        pages = parsed["pages"]
        n_pages = len(pages)

        if tgt == "pptx":
            slides = []
            for p in pages:
                slides.append({
                    "title": (p["lines"][0][:90] if p["lines"] else f"Page {p['index']}"),
                    "bullets": p["lines"][1:] if len(p["lines"]) > 1 else p["lines"],
                    "tables": p["tables"],
                })
            out = build_pptx(slides, doc_title=stem, theme=theme)
            return _result(out, f"{stem}.pptx", "pptx", f"{n_pages} page{'s' if n_pages != 1 else ''} → {len(slides)} slides")

        if tgt == "xlsx":
            sheets: List[Tuple[str, List[List[Any]]]] = []
            tbl_count = 0
            for p in pages:
                for t_i, tbl in enumerate(p["tables"], start=1):
                    tbl_count += 1
                    sheets.append((f"P{p['index']}_Table{t_i}", tbl))
            if not sheets:
                text_rows = [["Page", "Line", "Content"]]
                for p in pages:
                    for l_i, ln in enumerate(p["lines"], start=1):
                        text_rows.append([p["index"], l_i, ln])
                sheets.append(("Extracted Text", text_rows))
                meta = f"{n_pages} pages → text sheet (no tables detected)"
            else:
                meta = f"{tbl_count} table{'s' if tbl_count != 1 else ''} extracted from {n_pages} pages"
            out = build_xlsx(sheets, theme=theme)
            return _result(out, f"{stem}.xlsx", "xlsx", meta)

        if tgt == "csv":
            rows: List[List[Any]] = []
            for p in pages:
                if p["tables"]:
                    for tbl in p["tables"]:
                        rows.extend(tbl)
                else:
                    for ln in p["lines"]:
                        rows.append([p["index"], ln])
            if not rows:
                rows = [["Page", "Content"]]
            return _result(build_csv(rows), f"{stem}.csv", "csv", f"{len(rows)} rows exported")

        if tgt == "docx":
            secs = [{"title": f"Page {p['index']}", "lines": p["lines"], "tables": p["tables"], "page_break": True} for p in pages]
            return _result(build_docx(secs, doc_title=stem, theme=theme), f"{stem}.docx", "docx", f"{n_pages} pages → Word")

        if tgt == "txt":
            txt = "\n\n".join(f"--- Page {p['index']} ---\n{p['text']}" for p in pages)
            return _result(txt.encode("utf-8"), f"{stem}.txt", "txt", f"{n_pages} pages → plain text")

        if tgt == "html":
            secs = [{"title": f"Page {p['index']}", "lines": p["lines"], "tables": p["tables"]} for p in pages]
            return _result(build_html(secs, doc_title=stem, theme=theme), f"{stem}.html", "html", f"{n_pages} pages → HTML")

        if tgt == "json":
            return _result(json.dumps(parsed, indent=2, ensure_ascii=False).encode("utf-8"), f"{stem}.json", "json", f"{n_pages} pages → JSON")

    # ---------- PPTX -> * ----------
    if src_ext == "pptx":
        parsed = extract_pptx(data)
        slides = parsed["slides"]
        n_slides = len(slides)

        if tgt == "pdf":
            out = build_pdf_from_slides(slides, doc_title=stem, theme=theme)
            return _result(out, f"{stem}.pdf", "pdf", f"{n_slides} slides → PDF")

        if tgt == "png":
            pdf_bytes = build_pdf_from_slides(slides, doc_title=stem, theme=theme)
            out, out_ext, count = render_pdf_to_images(pdf_bytes, fmt="png", dpi=dpi, page_range=page_range)
            out_name = f"{stem}.png" if out_ext != "zip" else f"{stem}_slides.zip"
            return _result(out, out_name, out_ext, f"{count} slide{'s' if count != 1 else ''} rendered as PNG")

        if tgt == "xlsx":
            rows = [["Slide", "Title", "Content", "Notes"]]
            sheets: List[Tuple[str, List[List[Any]]]] = []
            for s in slides:
                rows.append([s["index"], s["title"], " | ".join(s["bullets"]), s["notes"]])
                for t_i, tbl in enumerate(s["tables"], start=1):
                    sheets.append((f"S{s['index']}_Table{t_i}", tbl))
            sheets.insert(0, ("Slides Overview", rows))
            return _result(build_xlsx(sheets, theme=theme), f"{stem}.xlsx", "xlsx", f"{n_slides} slides → {len(sheets)} sheet(s)")

        if tgt == "docx":
            secs = [{"title": f"Slide {s['index']}: {s['title']}", "lines": s["bullets"] + ([f"Notes: {s['notes']}"] if s["notes"] else []), "tables": s["tables"], "page_break": True} for s in slides]
            return _result(build_docx(secs, doc_title=stem, theme=theme), f"{stem}.docx", "docx", f"{n_slides} slides → Word")

        if tgt == "txt":
            parts = []
            for s in slides:
                block = [f"=== Slide {s['index']}: {s['title']} ==="] + s["bullets"]
                if s["notes"]:
                    block.append(f"[Notes] {s['notes']}")
                parts.append("\n".join(block))
            return _result("\n\n".join(parts).encode("utf-8"), f"{stem}.txt", "txt", f"{n_slides} slides → text")

        if tgt == "html":
            secs = [{"title": f"Slide {s['index']}: {s['title']}", "lines": s["bullets"], "tables": s["tables"]} for s in slides]
            return _result(build_html(secs, doc_title=stem, theme=theme), f"{stem}.html", "html", f"{n_slides} slides → HTML")

        if tgt == "json":
            clean_slides = [{k: v for k, v in s.items() if k != "images"} for s in slides]
            return _result(json.dumps({"slides": clean_slides}, indent=2, ensure_ascii=False).encode("utf-8"), f"{stem}.json", "json", f"{n_slides} slides → JSON")

    # ---------- XLSX / CSV / JSON -> * ----------
    if src_ext in ("xlsx", "xls", "csv", "json"):
        if src_ext in ("xlsx", "xls"):
            parsed = extract_xlsx(data)
        elif src_ext == "csv":
            parsed = extract_csv(data)
        else:
            parsed = extract_json(data)

        sheets = parsed["sheets"]
        total_rows = sum(len(s["rows"]) for s in sheets)

        if tgt == "xlsx":
            out = build_xlsx([(s["name"], s["rows"]) for s in sheets], theme=theme)
            return _result(out, f"{stem}.xlsx", "xlsx", f"{len(sheets)} sheet(s), {total_rows} rows")

        if tgt == "csv":
            rows = sheets[0]["rows"] if sheets else []
            return _result(build_csv(rows), f"{stem}.csv", "csv", f"{len(rows)} rows → CSV")

        if tgt == "pdf":
            secs = [{"title": s["name"], "tables": [s["rows"]], "page_break": True} for s in sheets if s["rows"]]
            orient = "landscape" if (orientation == "landscape" or (sheets and sheets[0]["rows"] and max(len(r) for r in sheets[0]["rows"]) > 5)) else "portrait"
            return _result(build_pdf_from_sections(secs, doc_title=stem, orientation=orient, theme=theme), f"{stem}.pdf", "pdf", f"{len(sheets)} sheet(s), {total_rows} rows → PDF")

        if tgt == "pptx":
            slides = []
            for s in sheets:
                rows = s["rows"]
                if not rows:
                    continue
                chunk_size = 12
                header = rows[0]
                body = rows[1:] if len(rows) > 1 else []
                if not body:
                    slides.append({"title": s["name"], "tables": [rows]})
                else:
                    for i in range(0, len(body), chunk_size):
                        chunk = [header] + body[i : i + chunk_size]
                        label = s["name"] if i == 0 else f"{s['name']} (cont.)"
                        slides.append({"title": label, "tables": [chunk]})
            return _result(build_pptx(slides or [{"title": stem, "bullets": ["No data found"]}], doc_title=stem, theme=theme), f"{stem}.pptx", "pptx", f"{total_rows} rows → {len(slides)} slide(s)")

        if tgt == "docx":
            secs = [{"title": s["name"], "tables": [s["rows"]], "page_break": True} for s in sheets if s["rows"]]
            return _result(build_docx(secs, doc_title=stem, theme=theme), f"{stem}.docx", "docx", f"{len(sheets)} sheet(s) → Word")

        if tgt == "txt":
            parts = []
            for s in sheets:
                lines = ["\t".join(str(c) for c in r) for r in s["rows"]]
                parts.append(f"=== {s['name']} ===\n" + "\n".join(lines))
            return _result("\n\n".join(parts).encode("utf-8"), f"{stem}.txt", "txt", f"{total_rows} rows → text")

        if tgt == "html":
            secs = [{"title": s["name"], "tables": [s["rows"]]} for s in sheets if s["rows"]]
            return _result(build_html(secs, doc_title=stem, theme=theme), f"{stem}.html", "html", f"{total_rows} rows → HTML")

        if tgt == "json":
            out_obj: Dict[str, Any] = {}
            for s in sheets:
                rows = s["rows"]
                if len(rows) >= 2:
                    headers = [str(h or f"col_{i}") for i, h in enumerate(rows[0])]
                    out_obj[s["name"]] = [
                        {headers[i]: (r[i] if i < len(r) else "") for i in range(len(headers))}
                        for r in rows[1:]
                    ]
                else:
                    out_obj[s["name"]] = rows
            payload = out_obj[sheets[0]["name"]] if len(sheets) == 1 else out_obj
            return _result(json.dumps(payload, indent=2, ensure_ascii=False).encode("utf-8"), f"{stem}.json", "json", f"{total_rows} rows → JSON")

    # ---------- DOCX / TXT / MD -> * ----------
    if src_ext in ("docx", "txt", "md"):
        if src_ext == "docx":
            parsed = extract_docx(data)
            secs = parsed["sections"]
            tables = parsed["tables"]
            if tables and secs:
                secs[0] = {**secs[0], "tables": tables}
        else:
            parsed = extract_txt(data, is_markdown=(src_ext == "md"))
            secs = parsed["sections"]
            tables = []

        if tgt == "pdf":
            return _result(build_pdf_from_sections(secs, doc_title=stem, orientation=orientation, theme=theme), f"{stem}.pdf", "pdf", f"{len(secs)} section(s) → PDF")

        if tgt == "pptx":
            slides = []
            for s in secs:
                lines = s.get("lines") or []
                for i in range(0, max(1, len(lines)), 12):
                    slides.append({
                        "title": s.get("title") if i == 0 else f"{s.get('title')} (cont.)",
                        "bullets": lines[i : i + 12],
                        "tables": s.get("tables", []) if i == 0 else [],
                    })
            return _result(build_pptx(slides, doc_title=stem, theme=theme), f"{stem}.pptx", "pptx", f"{len(slides)} slide(s) created")

        if tgt == "xlsx":
            sheets_out: List[Tuple[str, List[List[Any]]]] = []
            for t_i, tbl in enumerate(tables, start=1):
                sheets_out.append((f"Table_{t_i}", tbl))
            rows = [["Section", "Content"]]
            for s in secs:
                for ln in s.get("lines") or []:
                    rows.append([s.get("title", ""), ln])
            sheets_out.insert(0, ("Document Text", rows))
            return _result(build_xlsx(sheets_out, theme=theme), f"{stem}.xlsx", "xlsx", f"{len(sheets_out)} sheet(s) created")

        if tgt == "csv":
            rows = [["Section", "Content"]]
            for s in secs:
                for ln in s.get("lines") or []:
                    rows.append([s.get("title", ""), ln])
            return _result(build_csv(rows), f"{stem}.csv", "csv", f"{len(rows) - 1} rows exported")

        if tgt == "docx":
            return _result(build_docx(secs, doc_title=stem, theme=theme), f"{stem}.docx", "docx", f"{len(secs)} section(s) → Word")

        if tgt == "txt":
            txt = "\n\n".join(f"{s['title']}\n" + "\n".join(s.get("lines") or []) for s in secs)
            return _result(txt.encode("utf-8"), f"{stem}.txt", "txt", "Exported plain text")

        if tgt == "html":
            return _result(build_html(secs, doc_title=stem, theme=theme), f"{stem}.html", "html", f"{len(secs)} section(s) → HTML")

        if tgt == "json":
            return _result(json.dumps({"title": stem, "sections": secs, "tables": tables}, indent=2, ensure_ascii=False).encode("utf-8"), f"{stem}.json", "json", "Exported JSON")

    raise ValueError(f"Unsupported conversion: .{src_ext} → .{tgt}")


def _result(data: bytes, filename: str, ext: str, meta: str) -> Dict[str, Any]:
    return {
        "bytes": data,
        "filename": filename,
        "ext": ext,
        "mime": MIME_TYPES.get(ext, "application/octet-stream"),
        "meta": meta,
    }


# ---------------------------------------------------------------------------
# Multi-file & PDF Tools
# ---------------------------------------------------------------------------

def merge_pdfs(files: List[Tuple[str, bytes]]) -> Dict[str, Any]:
    out_doc = fitz.open()
    total_pages = 0
    for _, fbytes in files:
        src = fitz.open(stream=fbytes, filetype="pdf")
        out_doc.insert_pdf(src)
        total_pages += len(src)
        src.close()
    buf = out_doc.tobytes(deflate=True)
    out_doc.close()
    return _result(buf, "merged_document.pdf", "pdf", f"Merged {len(files)} PDFs ({total_pages} pages)")


def split_pdf(data: bytes, filename: str, page_range: Optional[str] = None, mode: str = "single") -> Dict[str, Any]:
    stem = os.path.splitext(filename)[0] or "document"
    src = fitz.open(stream=data, filetype="pdf")
    indices = parse_page_range(page_range, len(src))

    if mode == "range":
        out = fitz.open()
        for idx in indices:
            out.insert_pdf(src, from_page=idx, to_page=idx)
        buf = out.tobytes(deflate=True)
        out.close()
        src.close()
        return _result(buf, f"{stem}_extracted.pdf", "pdf", f"Extracted {len(indices)} page(s)")

    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx in indices:
            single = fitz.open()
            single.insert_pdf(src, from_page=idx, to_page=idx)
            zf.writestr(f"{stem}_page_{idx + 1}.pdf", single.tobytes(deflate=True))
            single.close()
    src.close()
    return _result(zbuf.getvalue(), f"{stem}_split_pages.zip", "zip", f"Split into {len(indices)} PDF files")


def combine_images_to_pdf(files: List[Tuple[str, bytes]], orientation: str = "auto") -> Dict[str, Any]:
    out = build_pdf_from_images(files, orientation=orientation)
    return _result(out, "images_combined.pdf", "pdf", f"Combined {len(files)} images into PDF")


def combine_images_to_pptx(files: List[Tuple[str, bytes]], theme: str = "slate") -> Dict[str, Any]:
    slides = [{"title": os.path.splitext(name)[0], "image_bytes": fbytes} for name, fbytes in files]
    out = build_pptx(slides, doc_title="Image Presentation", theme=theme)
    return _result(out, "images_presentation.pptx", "pptx", f"Created {len(files)}-slide presentation")