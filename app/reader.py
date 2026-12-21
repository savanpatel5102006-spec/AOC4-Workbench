"""Reads PDF, Word, Excel and image files into pages of text. OCR runs only when needed."""
import os, re, time
from dataclasses import dataclass, field

IMAGE_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}
EXCEL_EXT = {".xlsx", ".xlsm"}

@dataclass
class Line:
    text: str
    confidence: float

@dataclass
class Page:
    number: int
    lines: list
    method: str
    @property
    def text(self):
        return "\n".join(l.text for l in self.lines)

@dataclass
class Doc:
    path: str
    category: str
    kind: str
    pages: list = field(default_factory=list)
    @property
    def name(self):
        return os.path.basename(self.path)
    @property
    def text(self):
        return "\n".join(p.text for p in self.pages)

MAX_SIDE = 3200   # pictures larger than this are shrunk before reading, to protect memory

def _ocr(img):
    import io, ocrworker
    if max(img.size) > MAX_SIDE:
        f = MAX_SIDE / max(img.size); img = img.resize((int(img.width * f), int(img.height * f)))
    buf = io.BytesIO(); img.convert("RGB").save(buf, "PNG")
    items = ocrworker.get().run(buf.getvalue())
    items.sort(key=lambda i: i[1])
    rows = []                      # join boxes on the same visual row, so table labels stay with their figures
    for it in items:
        if rows and abs(rows[-1][-1][1] - it[1]) < 0.5 * max(it[2], 1):
            rows[-1].append(it)
        else:
            rows.append([it])
    out = []
    for row in rows:
        row.sort()
        out.append(Line("   ".join(i[3] for i in row), min(i[4] for i in row)))
    return out

def read(path, category, ocr_mode="Auto", progress=lambda msg: None):
    ext = os.path.splitext(path)[1].lower()
    if ext in EXCEL_EXT:
        import openpyxl, warnings
        warnings.filterwarnings("ignore", module="openpyxl")
        wb = openpyxl.load_workbook(path, data_only=True)
        d = Doc(path, category, "excel")
        for n, ws in enumerate(wb, 1):
            lines = []
            for row in ws.iter_rows(values_only=True):
                vals = [str(v) for v in row if v is not None and str(v).strip()]
                if vals:
                    lines.append(Line("   ".join(vals), 1.0))
            d.pages.append(Page(n, lines, f"Excel sheet '{ws.title}'"))
        wb.close()
        return d
    if ext == ".docx":
        from docx import Document
        from PIL import Image
        import io
        w = Document(path)
        lines = [Line(p.text, 1.0) for p in w.paragraphs if p.text.strip()]
        for t in w.tables:
            for r in t.rows:
                lines.append(Line("   ".join(c.text for c in r.cells), 1.0))
        d = Doc(path, category, "word", [Page(1, lines, "Word text")])
        if ocr_mode != "Off" and (ocr_mode == "Force" or sum(len(l.text) for l in lines) < 80):
            for rel in w.part.rels.values():
                if "image" in rel.reltype and not rel.is_external:
                    progress("OCR on a picture inside the Word file")
                    d.pages.append(Page(len(d.pages) + 1, _ocr(Image.open(io.BytesIO(rel.target_part.blob))), "OCR"))
        return d
    if ext == ".pdf":
        import pymupdf
        from PIL import Image
        d = Doc(path, category, "pdf")
        with pymupdf.open(path) as pdf:
            if pdf.needs_pass:
                raise ValueError("This PDF is password protected. Save an unlocked copy and upload that.")
            total = len(pdf); t0 = time.time(); done = 0
            if total > 150: raise ValueError(f"This PDF has {total} pages, which is too many for one go. Split it and upload the parts that matter.")
            for i, pg in enumerate(pdf, 1):
                native = pg.get_text("text", sort=True).strip()
                need = ocr_mode == "Force" or (ocr_mode == "Auto" and len(re.sub(r"\s", "", native)) < 40)
                if need:
                    left = sum(1 for q in range(i, total + 1)) 
                    eta = f" - about {max(1, round((time.time() - t0) / done * left / 60))} min left" if done >= 2 else (f" - large file, this will take roughly {max(1, round(total * 6 / 60))} min" if total >= 8 else "")
                    progress(f"OCR page {i} of {total}{eta}")
                    scale = min(1.0, 3000 / max(pg.rect.width, pg.rect.height) * 72 / 200)
                    px = pg.get_pixmap(dpi=int(200 * scale) if scale < 1 else 200)
                    img = Image.frombytes("RGB", (px.width, px.height), px.samples)
                    d.pages.append(Page(i, _ocr(img), "OCR")); done += 1
                else:
                    d.pages.append(Page(i, [Line(l, 1.0) for l in native.splitlines() if l.strip()], "PDF text"))
        return d
    if ext in IMAGE_EXT:
        from PIL import Image
        if ocr_mode == "Off":
            raise ValueError("This is a picture, so it cannot be read with OCR set to Off.")
        d = Doc(path, category, "image")
        im = Image.open(path)
        for i in range(getattr(im, "n_frames", 1)):
            im.seek(i)
            progress(f"OCR image page {i + 1}")
            d.pages.append(Page(i + 1, _ocr(im.copy()), "OCR"))
        return d
    if ext in {".doc", ".xls"}:
        raise ValueError(f"This is an old {ext} file. Open it in Office, use Save As {ext}x, and upload the new file.")
    raise ValueError(f"File type {ext} is not supported.")
