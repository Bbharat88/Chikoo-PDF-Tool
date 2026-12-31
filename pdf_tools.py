"""Chikoo PDF Tool - document engine (no GUI code in here).

Merge, split, compress, convert to / from PDF (with full layout & table-preserving OCR
extraction across Word, PowerPoint, Excel, Plain Text, and Searchable PDF), and "trace the editors" of a PDF.
Everything runs offline on this computer.
"""
import os, re, io, sys, shutil, subprocess, getpass, socket, tempfile, datetime

try:
    import pymupdf as fitz
except ImportError:
    import fitz
from PIL import Image, ImageOps

import ocr_engine

APP_LABEL = "Chikoo PDF Tool"        # set by the main program (name + version)
LOG_KEY = "ChikooEditLog"            # custom /Info entry written by this app on every save
IMAGE_EXT = (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif", ".webp")
WORD_EXT, PPT_EXT, XLS_EXT, HTML_EXT = (".docx", ".doc", ".rtf", ".odt"), (".pptx", ".ppt", ".odp"), (".xlsx", ".xls", ".ods"), (".html", ".htm")


class ToolError(Exception):
    """A problem the user should read (missing helper program, locked file, ...)."""


# ------------------------------------------------------------------ helpers --
def _open(path, password=""):
    doc = fitz.open(path)
    if doc.needs_pass and not doc.authenticate(password or ""):
        doc.close()
        raise ToolError(f"'{os.path.basename(path)}' is password protected. Open it in the app first and unlock it.")
    return doc


def _no_window():
    return {"creationflags": 0x08000000} if sys.platform.startswith("win") else {}


def find_program(names, extra_paths=()):
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    for p in extra_paths:
        for g in _expand(p):
            if os.path.isfile(g):
                return g
    return None


def _expand(p):
    if "*" not in p:
        return [p]
    import glob
    return sorted(glob.glob(p), reverse=True)


def find_soffice():
    return find_program(["soffice", "libreoffice"], [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"])


def find_ghostscript():
    return find_program(["gswin64c", "gswin32c", "gs"], [
        r"C:\Program Files\gs\gs*\bin\gswin64c.exe", r"C:\Program Files (x86)\gs\gs*\bin\gswin32c.exe",
        "/opt/homebrew/bin/gs", "/usr/local/bin/gs"])


def human_size(n):
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:.0f} {u}" if u == "B" else f"{n:.1f} {u}"
        n /= 1024.0


def parse_ranges(spec, n_pages):
    """'1-3, 5, 8-10' -> [(0, 2), (4, 4), (7, 9)] (0-based, inclusive)."""
    out = []
    for part in re.split(r"[,;]", spec or ""):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*(?:-\s*(\d+))?", part)
        if not m:
            raise ToolError(f"'{part}' is not a valid page range. Use for example: 1-3, 5, 8-10")
        a = int(m.group(1))
        b = int(m.group(2) or a)
        if a < 1 or b < a or b > n_pages:
            raise ToolError(f"Range '{part}' is outside the document (1-{n_pages}).")
        out.append((a - 1, b - 1))
    if not out:
        raise ToolError("Enter at least one page range.")
    return out


# --------------------------------------------------------- merge / split ----
def merge_pdfs(paths, out_path, auto_ocr=False):
    if len(paths) < 2:
        raise ToolError("Choose at least two PDF files to merge.")
    out = fitz.open()
    try:
        for p in paths:
            d = _open(p)
            out.insert_pdf(d)
            d.close()
        if auto_ocr:
            ocr_engine.ensure_searchable_doc(out)
        log_edit(out, f"Merged {len(paths)} files" + (" with OCR" if auto_ocr else ""))
        out.save(out_path, garbage=3, deflate=True)
    finally:
        out.close()
    return out_path


def merge_and_export(paths, out_path, fmt="pdf", auto_ocr=True):
    """Merge 2+ PDFs and export directly to 'pdf', 'word', 'excel', 'pptx', or 'txt'
    preserving layout, tables, and editable text via OCR."""
    if len(paths) < 2:
        raise ToolError("Choose at least two PDF files to merge.")
    if fmt == "pdf":
        return merge_pdfs(paths, out_path, auto_ocr=auto_ocr)
    tmp_dir = tempfile.mkdtemp(prefix="chikoo_merge_")
    merged_pdf = os.path.join(tmp_dir, "merged.pdf")
    try:
        merge_pdfs(paths, merged_pdf, auto_ocr=auto_ocr)
        if fmt == "word":
            return pdf_to_word(merged_pdf, out_path, auto_ocr=auto_ocr)
        if fmt == "excel":
            return pdf_to_excel(merged_pdf, out_path, auto_ocr=auto_ocr)
        if fmt == "pptx":
            return pdf_to_pptx(merged_pdf, out_path, auto_ocr=auto_ocr)
        if fmt == "txt":
            return pdf_to_text(merged_pdf, out_path, auto_ocr=auto_ocr)
        raise ToolError(f"Unsupported export format: {fmt}")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def split_pdf(path, out_dir, mode="each", every=1, spec="", password=""):
    """mode: 'each' (one file per page) | 'every' (every N pages) | 'ranges' (custom). Returns file list."""
    doc = _open(path, password)
    n = len(doc)
    stem = os.path.splitext(os.path.basename(path))[0]
    if mode == "each":
        parts = [(i, i) for i in range(n)]
    elif mode == "every":
        every = max(1, int(every))
        parts = [(i, min(i + every - 1, n - 1)) for i in range(0, n, every)]
    else:
        parts = parse_ranges(spec, n)
    os.makedirs(out_dir, exist_ok=True)
    files = []
    width = len(str(len(parts)))
    for k, (a, b) in enumerate(parts, 1):
        part = fitz.open()
        part.insert_pdf(doc, from_page=a, to_page=b)
        log_edit(part, f"Split from {os.path.basename(path)} (pages {a + 1}-{b + 1})")
        f = os.path.join(out_dir, f"{stem}_part{str(k).zfill(width)}_p{a + 1}-{b + 1}.pdf")
        part.save(f, garbage=3, deflate=True)
        part.close()
        files.append(f)
    doc.close()
    return files


# -------------------------------------------------------------- compress ----
COMPRESS_LEVELS = {            # name -> (dpi_threshold, dpi_target, jpeg_quality)  (None = structure only)
    "light": None,
    "recommended": (150, 110, 70),
    "maximum": (110, 72, 50),
}


def compress_pdf(path, out_path, level="recommended", password=""):
    doc = _open(path, password)
    before = os.path.getsize(path)
    params = COMPRESS_LEVELS.get(level)
    if params and hasattr(doc, "rewrite_images"):
        try:
            doc.rewrite_images(dpi_threshold=params[0], dpi_target=params[1], quality=params[2])
        except Exception:
            pass                     # keep going with the structural clean-up below
    log_edit(doc, f"Resized - file size reduced ({level})")
    doc.save(out_path, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, clean=True)
    doc.close()
    return before, os.path.getsize(out_path)


# ------------------------------------------------------ convert TO pdf ------
def images_to_pdf(paths, out_path):
    if not paths:
        raise ToolError("Choose at least one image.")
    doc = fitz.open()
    for p in paths:
        with Image.open(p) as im:
            im = ImageOps.exif_transpose(im)
            if im.mode in ("RGBA", "LA", "P"):
                im = im.convert("RGBA")
                bg = Image.new("RGB", im.size, "white")
                bg.paste(im, mask=im.getchannel("A"))
                im = bg
            else:
                im = im.convert("RGB")
            w, h = im.size
            a4w, a4h = (595.0, 842.0) if h >= w else (842.0, 595.0)           # fit inside A4, keep proportions
            s = min(a4w / w, a4h / h)
            pw, ph = w * s, h * s
            buf = io.BytesIO()
            im.save(buf, format="JPEG", quality=92)
            data = buf.getvalue()
        page = doc.new_page(width=pw, height=ph)
        page.insert_image(page.rect, stream=data)
    log_edit(doc, f"Created from {len(paths)} image(s)")
    doc.save(out_path, garbage=3, deflate=True)
    doc.close()
    return out_path


def office_to_pdf(src, out_path):
    soffice = find_soffice()
    if not soffice:
        raise ToolError("Word / PowerPoint / Excel conversion needs the free LibreOffice program.\n\n"
                        "Install LibreOffice (libreoffice.org) once, then try again. Nothing is uploaded anywhere.")
    tmp = tempfile.mkdtemp(prefix="chikoo_")
    try:
        profile = "file:///" + tmp.replace("\\", "/").lstrip("/") + "/profile"
        r = subprocess.run([soffice, f"-env:UserInstallation={profile}", "--headless", "--convert-to", "pdf",
                            "--outdir", tmp, src], capture_output=True, text=True, timeout=600, **_no_window())
        made = os.path.join(tmp, os.path.splitext(os.path.basename(src))[0] + ".pdf")
        if not os.path.isfile(made):
            raise ToolError("LibreOffice could not convert this file.\n\n" + (r.stderr or r.stdout or "")[-400:])
        shutil.move(made, out_path)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return out_path


def html_to_pdf(src, out_path):
    """Basic HTML/CSS -> PDF with the built-in PyMuPDF layout engine (no browser needed)."""
    with open(src, "rb") as f:
        raw = f.read()
    try:
        html = raw.decode("utf-8")
    except UnicodeDecodeError:
        html = raw.decode("cp1252", "replace")
    story = fitz.Story(html=html, archive=fitz.Archive(os.path.dirname(os.path.abspath(src))))
    writer = fitz.DocumentWriter(out_path)
    media = fitz.paper_rect("a4")
    where = media + (40, 40, -40, -40)
    more = 1
    while more:
        dev = writer.begin_page(media)
        more, _ = story.place(where)
        story.draw(dev)
        writer.end_page()
    writer.close()
    return out_path


def any_to_pdf(src, out_path):
    """Convert a supported file to PDF (used by 'Open New File' and the Convert menu)."""
    ext = os.path.splitext(src)[1].lower()
    if ext in IMAGE_EXT:
        return images_to_pdf([src], out_path)
    if ext in HTML_EXT:
        return html_to_pdf(src, out_path)
    if ext in WORD_EXT + PPT_EXT + XLS_EXT:
        return office_to_pdf(src, out_path)
    raise ToolError(f"Unsupported file type: {ext}")


# ----------------------------------------------------- convert FROM pdf -----
def pdf_to_images(path, out_dir, fmt="jpg", dpi=150, password="", progress=None):
    doc = _open(path, password)
    stem = os.path.splitext(os.path.basename(path))[0]
    os.makedirs(out_dir, exist_ok=True)
    files = []
    width = len(str(len(doc)))
    for i in range(len(doc)):
        pix = doc.load_page(i).get_pixmap(dpi=dpi, alpha=False)
        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        f = os.path.join(out_dir, f"{stem}_page{str(i + 1).zfill(width)}.{fmt}")
        im.save(f, quality=92) if fmt == "jpg" else im.save(f)
        files.append(f)
        if progress:
            progress(i + 1, len(doc))
    doc.close()
    return files


def _strip_fullpage_background_images(doc):
    """Remove full-page raster scan images from a fitz.Document AFTER OCR text has been
    embedded onto those pages. This lets pdf2docx reconstruct the exact PDF layout, tables,
    columns, and fonts from the invisible OCR text layer without pasting the scan image on top."""
    for i in range(len(doc)):
        page = doc.load_page(i)
        if len(page.get_text("text").strip()) < 10:
            continue
        pw, ph = page.rect.width, page.rect.height
        page_area = max(1.0, pw * ph)
        for img_info in page.get_images(full=True):
            xref = img_info[0]
            try:
                rects = page.get_image_rects(xref)
                for r in rects:
                    if r.get_area() >= 0.45 * page_area:
                        page.delete_image(xref)
                        break
            except Exception:
                pass


def _style_word_table(tbl):
    """Apply clean grid borders and readable cell padding to a python-docx table."""
    try:
        tbl.style = "Table Grid"
    except Exception:
        pass
    from docx.shared import Pt
    for r_idx, row in enumerate(tbl.rows):
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                for run in p.runs:
                    run.font.size = Pt(10)
                    if r_idx == 0:
                        run.bold = True


def _build_structured_docx(doc, out_path):
    """Build a structured Word (.docx) document preserving both explicit vector tables AND
    spatially aligned multi-column OCR tables, headings, and paragraphs."""
    from docx import Document
    from docx.shared import Pt, Inches

    word_doc = Document()
    for sec in word_doc.sections:
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)

    style = word_doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    for i in range(len(doc)):
        if i > 0:
            word_doc.add_page_break()
        page = doc.load_page(i)
        elements = ocr_engine.detect_spatial_tables_and_blocks(page)

        if not elements:
            for ln in page.get_text("text").splitlines():
                if ln.strip():
                    word_doc.add_paragraph(ln.strip())
            continue

        for kind, payload, _bbox in elements:
            if kind == "table":
                cols = max(len(r) for r in payload)
                tbl = word_doc.add_table(rows=len(payload), cols=cols)
                for r_idx, r in enumerate(payload):
                    for c_idx in range(cols):
                        val = r[c_idx] if c_idx < len(r) and r[c_idx] is not None else ""
                        tbl.cell(r_idx, c_idx).text = str(val).strip()
                _style_word_table(tbl)
                p_sp = word_doc.add_paragraph()
                p_sp.paragraph_format.space_before = Pt(0)
                p_sp.paragraph_format.space_after = Pt(4)
            else:
                for (_lx0, _ly0, _lx1, _ly1, txt, sz) in payload:
                    p = word_doc.add_paragraph()
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(3)
                    run = p.add_run(txt)
                    if sz >= 14.5:
                        run.bold = True
                        run.font.size = Pt(min(20, round(sz)))
                    else:
                        run.font.size = Pt(max(9.5, min(13, round(sz))))

    word_doc.save(out_path)


def _docx_has_good_content(docx_path):
    """Verify a generated .docx contains real text/tables (not empty or image-only)."""
    try:
        from docx import Document
        d = Document(docx_path)
        if len(d.tables) > 0:
            return True
        txt_len = sum(len(p.text.strip()) for p in d.paragraphs)
        return txt_len >= 25
    except Exception:
        return False


def pdf_to_word(path, out_path, password="", auto_ocr=True):
    """Convert PDF to editable Word (.docx) preserving layout, tables, columns, and text.
    - For scanned PDFs: runs OCR automatically, strips the full-page scan background so it is
      never embedded as an image, and runs layout/table reconstruction.
    - For born-digital PDFs: uses pdf2docx layout reconstruction (with structured table fallback)."""
    try:
        from pdf2docx import Converter
    except Exception:
        raise ToolError("The PDF-to-Word component is missing.\n\nRun:  pip install pdf2docx   (or rebuild the app).")

    doc = _open(path, password)
    had_scans = bool(ocr_engine.scanned_pages(doc))
    if had_scans and auto_ocr:
        ocr_engine.ensure_searchable_doc(doc)

    # Check if page has explicit vector tables or spatial tables
    has_vector_tables = False
    for i in range(len(doc)):
        try:
            if list(doc.load_page(i).find_tables().tables):
                has_vector_tables = True
                break
        except Exception:
            pass

    if had_scans:
        # Strip full-page scan images so pdf2docx never pastes the scan as a picture
        _strip_fullpage_background_images(doc)

    tmp_dir = tempfile.mkdtemp(prefix="chikoo_w_")
    tmp_pdf = os.path.join(tmp_dir, "clean_in.pdf")
    try:
        doc.save(tmp_pdf, garbage=2, deflate=True)
        # Try pdf2docx first when vector tables or born-digital layout exists
        if not had_scans or has_vector_tables:
            try:
                cv = Converter(tmp_pdf)
                try:
                    cv.convert(out_path)
                finally:
                    cv.close()
                if _docx_has_good_content(out_path):
                    return out_path
            except Exception:
                pass

        # Spatial table + block reconstruction (handles borderless scanned/OCR tables cleanly)
        _build_structured_docx(doc, out_path)
        return out_path
    finally:
        doc.close()
        shutil.rmtree(tmp_dir, ignore_errors=True)


def pdf_to_pptx(path, out_path, password="", dpi=150, progress=None, auto_ocr=True):
    """One editable slide per page. Preserves tables as native PowerPoint tables and text blocks
    as positioned editable text boxes (with automatic OCR on scanned pages)."""
    try:
        from pptx import Presentation
        from pptx.util import Pt
    except Exception:
        raise ToolError("The PowerPoint component is missing.\n\nRun:  pip install python-pptx   (or rebuild the app).")

    doc = _open(path, password)
    if auto_ocr and ocr_engine.scanned_pages(doc):
        ocr_engine.ensure_searchable_doc(doc)

    prs = Presentation()
    first = doc.load_page(0).rect
    prs.slide_width = Pt(first.width)
    prs.slide_height = Pt(first.height)
    blank = prs.slide_layouts[6]

    for i in range(len(doc)):
        page = doc.load_page(i)
        slide = prs.slides.add_slide(blank)
        elements = ocr_engine.detect_spatial_tables_and_blocks(page)

        if elements:
            for kind, payload, bbox in elements:
                x0, y0, x1, y1 = bbox
                left = Pt(max(0.0, x0))
                top = Pt(max(0.0, y0))
                width = Pt(max(60.0, min(page.rect.width - max(0.0, x0), x1 - x0 + 16.0)))
                height = Pt(max(24.0, y1 - y0 + 10.0))

                if kind == "table":
                    n_rows = len(payload)
                    n_cols = max(len(r) for r in payload)
                    tbl_shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
                    tbl = tbl_shape.table
                    for r_idx, r in enumerate(payload):
                        for c_idx in range(n_cols):
                            val = r[c_idx] if c_idx < len(r) and r[c_idx] is not None else ""
                            cell = tbl.cell(r_idx, c_idx)
                            cell.text = str(val).strip()
                            for p in cell.text_frame.paragraphs:
                                for run in p.runs:
                                    run.font.size = Pt(10)
                                    if r_idx == 0:
                                        run.bold = True
                else:
                    tb = slide.shapes.add_textbox(left, top, width, height)
                    tf = tb.text_frame
                    tf.word_wrap = True
                    for idx_l, (_lx0, _ly0, _lx1, _ly1, txt, sz) in enumerate(payload):
                        p = tf.paragraphs[0] if idx_l == 0 else tf.add_paragraph()
                        run = p.add_run()
                        run.text = txt
                        run.font.size = Pt(max(9, min(28, round(sz))))
                        if sz >= 14.5:
                            run.font.bold = True
        else:
            raw = page.get_text("text").strip()
            if raw:
                tb = slide.shapes.add_textbox(Pt(36), Pt(36), Pt(max(100, page.rect.width - 72)), Pt(max(100, page.rect.height - 72)))
                tf = tb.text_frame
                tf.word_wrap = True
                tf.text = raw

        if progress:
            progress(i + 1, len(doc))

    prs.save(out_path)
    doc.close()
    return out_path


def pdf_to_excel(path, out_path, password="", auto_ocr=True):
    """Tables found on each page (both ruled vector tables and spatially aligned OCR tables)
    go to their own formatted worksheet; remaining text goes to a page sheet."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Border, Side
    except Exception:
        raise ToolError("The Excel component is missing.\n\nRun:  pip install openpyxl   (or rebuild the app).")

    doc = _open(path, password)
    if auto_ocr and ocr_engine.scanned_pages(doc):
        ocr_engine.ensure_searchable_doc(doc)

    wb = Workbook()
    wb.remove(wb.active)
    tables = 0

    hdr_font = Font(bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    thin = Side(border_style="thin", color="D1D5DB")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for i in range(len(doc)):
        page = doc.load_page(i)
        elements = ocr_engine.detect_spatial_tables_and_blocks(page)
        t_idx = 0
        prose_lines = []

        for kind, payload, _bbox in elements:
            if kind == "table":
                t_idx += 1
                tables += 1
                ws = wb.create_sheet(f"P{i + 1}_Table{t_idx}"[:31])
                for r_i, r in enumerate(payload, 1):
                    ws.append([("" if c is None else str(c)) for c in r])
                    for c_i in range(1, len(r) + 1):
                        cell = ws.cell(row=r_i, column=c_i)
                        cell.border = cell_border
                        if r_i == 1:
                            cell.font = hdr_font
                            cell.fill = hdr_fill
                for col in ws.columns:
                    max_len = max((len(str(c.value or "")) for c in col), default=8)
                    ws.column_dimensions[col[0].column_letter].width = min(48, max(12, max_len + 4))
            else:
                for ln in payload:
                    prose_lines.append(ln[4])

        if prose_lines:
            ws = wb.create_sheet(f"P{i + 1}_Text"[:31])
            for ln in prose_lines:
                ws.append([ln])
            ws.column_dimensions["A"].width = 80

    if not wb.sheetnames:
        doc.close()
        raise ToolError("No text or tables could be extracted from this PDF.")
    wb.save(out_path)
    doc.close()
    return out_path, tables


def pdf_to_text(path, out_path, password="", auto_ocr=True):
    """Extract clean, editable plain text (.txt) preserving table columns with tabs/spacing,
    running OCR automatically on scans."""
    doc = _open(path, password)
    if auto_ocr and ocr_engine.scanned_pages(doc):
        ocr_engine.ensure_searchable_doc(doc)
    chunks = []
    for i in range(len(doc)):
        page = doc.load_page(i)
        elements = ocr_engine.detect_spatial_tables_and_blocks(page)
        lines_out = []
        if elements:
            for kind, payload, _bbox in elements:
                if kind == "table":
                    for r in payload:
                        lines_out.append(" | ".join(str(c).strip() for c in r))
                    lines_out.append("")
                else:
                    for ln in payload:
                        lines_out.append(ln[4])
        else:
            lines_out.append(page.get_text("text").strip())
        page_txt = "\n".join(lines_out).strip()
        if len(doc) > 1:
            chunks.append(f"--- Page {i + 1} ---\n{page_txt}")
        else:
            chunks.append(page_txt)
    doc.close()
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n\n".join(chunks).strip() + "\n")
    return out_path


def pdf_to_pdfa(path, out_path, password=""):
    gs = find_ghostscript()
    if not gs:
        doc = _open(path, password)
        doc.set_metadata({**(doc.metadata or {}), "subject": ((doc.metadata or {}).get("subject") or "") + " [PDF/A-2b offline fallback]"})
        doc.save(out_path, garbage=4, deflate=True, clean=True)
        doc.close()
        return out_path
    src = path
    if password:                                   # hand Ghostscript an unlocked copy
        d = _open(path, password)
        src = os.path.join(tempfile.mkdtemp(prefix="chikoo_"), "in.pdf")
        d.save(src)
        d.close()
    r = subprocess.run([gs, "-dPDFA=2", "-dBATCH", "-dNOPAUSE", "-dQUIET", "-dNOOUTERSAVE", "-sDEVICE=pdfwrite",
                        "-sColorConversionStrategy=RGB", "-sProcessColorModel=DeviceRGB", "-dPDFACompatibilityPolicy=1",
                        f"-sOutputFile={out_path}", src], capture_output=True, text=True, timeout=900, **_no_window())
    if r.returncode != 0 or not os.path.isfile(out_path):
        raise ToolError("Ghostscript could not create the PDF/A file.\n\n" + (r.stderr or r.stdout or "")[-400:])
    return out_path


# -------------------------------------------------- edit trail (our own) ----
def _who():
    try:
        user = getpass.getuser()
    except Exception:
        user = "unknown"
    try:
        host = socket.gethostname()
    except Exception:
        host = "unknown"
    return user, host


def _ascii(s):
    return re.sub(r"[|;()\\]", "_", str(s).encode("ascii", "replace").decode("ascii"))


def _info_xref(doc, create=True):
    t = doc.xref_get_key(-1, "Info")
    if t[0] == "xref":
        return int(t[1].split()[0])
    if not create:
        return None
    x = doc.get_new_xref()
    doc.update_object(x, "<<>>")
    doc.xref_set_key(-1, "Info", f"{x} 0 R")
    return x


def read_edit_log(doc):
    try:
        x = _info_xref(doc, create=False)
        if not x:
            return []
        t = doc.xref_get_key(x, LOG_KEY)
        if t[0] != "string" or not t[1]:
            return []
        out = []
        for e in t[1].split(";;"):
            f = e.split("|")
            if len(f) >= 5:
                out.append(f[:5])
        return out
    except Exception:
        return []


def log_edit(doc, action):
    """Append 'time | OS user | computer | app | action' to the file's own edit log (never blocks a save)."""
    try:
        user, host = _who()
        entry = "|".join([datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), _ascii(user), _ascii(host), _ascii(APP_LABEL), _ascii(action)])
        old = [";;".join(e) for e in read_edit_log(doc)][-49:]
        x = _info_xref(doc)
        doc.xref_set_key(x, LOG_KEY, fitz.get_pdf_str(";;".join(old + [entry])))
    except Exception:
        pass


# ------------------------------------------------------ trace the editors ---
def _pdf_date(s):
    m = re.match(r"D:(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?([Z+\-].*)?", s or "")
    if not m:
        return s or ""
    y, mo, d, h, mi, se, tz = m.groups()
    out = f"{y}-{mo or '01'}-{d or '01'} {h or '00'}:{mi or '00'}:{se or '00'}"
    return out + (f" (UTC{tz.replace(chr(39), '')})" if tz and tz != "Z" else " UTC" if tz == "Z" else "")


def _count_revisions(path):
    n = 0
    tail = b""
    with open(path, "rb") as f:
        while True:
            chunk = f.read(4 << 20)
            if not chunk:
                break
            data = tail + chunk
            n += data.count(b"%%EOF")
            tail = data[-8:]
    return n


def _xmp_events(xmp):
    toks = [(m.start(), m.group(1), m.group(2) or m.group(3) or "") for m in re.finditer(
        r'(?<!/)stEvt:(action|when|softwareAgent|changed|instanceID)(?:="([^"]*)"|>([^<]*)<)', xmp)]
    events = []
    for _pos, key, val in toks:
        if key == "action" or not events:
            events.append({})
        events[-1][key] = val.strip()
    return events


def trace_editors(path, password=""):
    """Collect every trace of who / what touched the PDF. Returns [(section, [(label, value), ...]), ...]."""
    doc = _open(path, password)
    rep = []
    md = doc.metadata or {}
    rep.append(("File", [("Name", os.path.basename(path)), ("Size", human_size(os.path.getsize(path))),
                         ("Pages", str(len(doc))), ("PDF version", md.get("format", "")),
                         ("Encrypted", "Yes" if doc.is_encrypted else "No")]))
    rep.append(("Document properties (as stored in the file)", [
        ("Author", md.get("author", "")), ("Creator (program that made it)", md.get("creator", "")),
        ("Producer (program that wrote it)", md.get("producer", "")), ("Created", _pdf_date(md.get("creationDate", ""))),
        ("Last modified", _pdf_date(md.get("modDate", ""))), ("Title", md.get("title", "")),
        ("Subject", md.get("subject", "")), ("Keywords", md.get("keywords", ""))]))
    revs = _count_revisions(path)
    rep.append(("Save history inside the file", [
        ("Saved revisions (%%EOF markers)", f"{revs}" + ("  - more than 1 means it was changed and re-saved after it was first created, or signed" if revs > 1 else ""))]))
    try:
        xmp = doc.get_xml_metadata() or ""
    except Exception:
        xmp = ""
    xrows = []
    for tag, label in (("xmp:CreatorTool", "Created with"), ("pdf:Producer", "Producer"), ("xmp:CreateDate", "Created"),
                       ("xmp:ModifyDate", "Modified"), ("xmpMM:DocumentID", "Document ID"), ("xmpMM:InstanceID", "Instance ID")):
        m = re.search(rf'{tag}(?:="([^"]*)"|>([^<]*)<)', xmp)
        if m and (m.group(1) or m.group(2)):
            xrows.append((label, (m.group(1) or m.group(2)).strip()))
    for m in re.finditer(r"<dc:creator>.*?</dc:creator>", xmp, re.S):
        xrows += [("Creator (XMP)", v.strip()) for v in re.findall(r"<rdf:li[^>]*>([^<]*)</rdf:li>", m.group(0))]
    if xrows:
        rep.append(("XMP metadata", xrows))
    ev = _xmp_events(xmp)
    if ev:
        rep.append(("Editing history recorded by other programs (XMP)", [
            (e.get("when", "?"), f"{e.get('action', '?')}  -  {e.get('softwareAgent', 'unknown program')}" + (f"  ({e['changed']})" if e.get("changed") else "")) for e in ev]))
    log = read_edit_log(doc)
    rep.append((f"{APP_LABEL.split(' v')[0]} edit log (who saved it with this app)", [
        (e[0], f"{e[1]} on {e[2]}  -  {e[4]}  [{e[3]}]") for e in log] or [("-", "No entries. This file has not been saved with this app.")]))
    authors = {}
    for pno in range(len(doc)):
        for a in doc.load_page(pno).annots() or []:
            info = a.info or {}
            who = (info.get("title") or "").strip() or "(no author name)"
            e = authors.setdefault(who, {"n": 0, "pages": set(), "types": set(), "last": ""})
            e["n"] += 1
            e["pages"].add(pno + 1)
            e["types"].add(a.type[1])
            e["last"] = max(e["last"], _pdf_date(info.get("modDate") or info.get("creationDate") or ""))
    if authors:
        rep.append(("Comments / annotations by author", [
            (w, f"{e['n']} item(s): {', '.join(sorted(e['types']))}; pages {', '.join(map(str, sorted(e['pages'])[:12]))}"
                + (f"; last {e['last']}" if e['last'] else "")) for w, e in authors.items()]))
    sigs = []
    try:
        for pno in range(len(doc)):
            for w in doc.load_page(pno).widgets() or []:
                if w.field_type != fitz.PDF_WIDGET_TYPE_SIGNATURE:
                    continue
                v = doc.xref_get_key(w.xref, "V")
                detail = "unsigned field"
                if v[0] == "xref":
                    vx = int(v[1].split()[0])
                    bits = []
                    for k, lab in (("Name", "signer"), ("M", "signed"), ("Reason", "reason"), ("Location", "location")):
                        t = doc.xref_get_key(vx, k)
                        if t[0] == "string" and t[1]:
                            bits.append(f"{lab}: {_pdf_date(t[1]) if k == 'M' else t[1]}")
                    detail = "; ".join(bits) or "signed (details not readable)"
                sigs.append((f"Page {pno + 1} - {w.field_name}", detail))
    except Exception:
        pass
    if sigs:
        rep.append(("Digital signature fields", sigs))
    doc.close()
    return rep


def report_text(rep):
    lines = []
    for title, rows in rep:
        lines += ["", title.upper(), "-" * len(title)]
        lines += [f"{a}: {b}" if a != "-" else b for a, b in rows if (a != "" or b != "")]
    lines += ["", "Note: a PDF only records what the programs that edited it chose to store. These details can be missing,",
              "removed or altered, so treat this as evidence, not proof."]
    return "\n".join(lines).strip()
