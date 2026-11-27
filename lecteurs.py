"""Lecture des documents PDF, Word et Excel (sans interface)."""
import base64
import os

# PDF : PyMuPDF (rendu des pages en image) si disponible, sinon pypdf (texte seul)
try:
    import pymupdf as fitz
    HAS_MUPDF = True
except Exception:
    try:
        import fitz  # anciennes versions
        HAS_MUPDF = True
    except Exception:
        HAS_MUPDF = False

EXT_PDF = {".pdf"}
EXT_WORD = {".docx"}
EXT_EXCEL = {".xlsx", ".xlsm", ".xls"}
SUPPORTED = EXT_PDF | EXT_WORD | EXT_EXCEL


def kind_of(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in EXT_PDF:
        return "pdf"
    if ext in EXT_WORD:
        return "word"
    if ext in EXT_EXCEL:
        return "excel"
    if ext in (".doc", ".ppt", ".pptx", ".pub"):
        return "unsupported_old"
    return None


# ------------------------------------------------------------------ PDF
class PdfDoc:
    def __init__(self, path):
        self.path = path
        if HAS_MUPDF:
            self.doc = fitz.open(path)
            self.count = self.doc.page_count
        else:
            from pypdf import PdfReader
            self.doc = PdfReader(path)
            self.count = len(self.doc.pages)

    @property
    def can_render(self):
        return HAS_MUPDF

    def page_png_b64(self, index, zoom=1.6):
        page = self.doc.load_page(index)
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        return base64.b64encode(pix.tobytes("png")).decode()

    def page_text(self, index):
        if HAS_MUPDF:
            return self.doc.load_page(index).get_text()
        return self.doc.pages[index].extract_text() or ""

    def search(self, text):
        """Renvoie la liste des numéros de pages (0-based) contenant le texte."""
        t = text.lower()
        return [i for i in range(self.count) if t in self.page_text(i).lower()]

    def close(self):
        try:
            if HAS_MUPDF:
                self.doc.close()
        except Exception:
            pass


# ------------------------------------------------------------------ Word
def read_word(path):
    """Renvoie une liste de blocs : ('h1'|'h2'|'h3'|'p'|'li', texte, gras) ou ('table', lignes)
    ou ('image', base64)."""
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    d = docx.Document(path)
    blocks = []
    body = d.element.body
    for child in body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            p = Paragraph(child, d)
            # images dans le paragraphe
            for blip in child.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
                rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                try:
                    part = d.part.related_parts[rid]
                    blocks.append(("image", base64.b64encode(part.blob).decode()))
                except Exception:
                    pass
            text = p.text.strip()
            if not text:
                continue
            style = (p.style.name or "").lower() if p.style is not None else ""
            bold = any(r.bold for r in p.runs if r.text.strip())
            if "title" in style or "titre 1" in style or "heading 1" in style or style == "titre":
                blocks.append(("h1", text, True))
            elif "heading 2" in style or "titre 2" in style:
                blocks.append(("h2", text, True))
            elif "heading" in style or "titre" in style:
                blocks.append(("h3", text, True))
            elif "list" in style or "liste" in style:
                blocks.append(("li", text, bold))
            else:
                blocks.append(("p", text, bold))
        elif tag == "tbl":
            t = Table(child, d)
            rows = []
            for r in t.rows:
                cells = []
                for c in r.cells:
                    cells.append(c.text.strip())
                rows.append(cells)
            if rows:
                blocks.append(("table", rows))
    return blocks


# ------------------------------------------------------------------ Excel
def read_excel(path, max_rows=1000, max_cols=40):
    """Renvoie {nom_feuille: [[valeurs...], ...]}"""
    ext = os.path.splitext(path)[1].lower()
    sheets = {}
    if ext == ".xls":
        import xlrd
        wb = xlrd.open_workbook(path)
        for sh in wb.sheets():
            rows = []
            for r in range(min(sh.nrows, max_rows)):
                rows.append([fmt(v) for v in sh.row_values(r)[:max_cols]])
            sheets[sh.name] = trim(rows)
        return sheets
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= max_rows:
                break
            rows.append([fmt(v) for v in row[:max_cols]])
        sheets[ws.title] = trim(rows)
    wb.close()
    return sheets


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return f"{v:.4g}" if abs(v) < 1e-3 else f"{round(v, 4)}"
    if hasattr(v, "strftime"):
        try:
            return v.strftime("%d/%m/%Y %H:%M").replace(" 00:00", "")
        except Exception:
            pass
    return str(v)


def trim(rows):
    """Supprime les lignes et colonnes vides en fin de tableau."""
    while rows and not any(rows[-1]):
        rows.pop()
    if not rows:
        return rows
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    while width and not any(r[width - 1] for r in rows):
        width -= 1
    return [r[:width] for r in rows]
