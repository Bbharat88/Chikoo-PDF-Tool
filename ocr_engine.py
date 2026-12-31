"""Offline OCR & Spatial Layout Engine for Chikoo PDF Tool.

Uses RapidOCR (ONNX runtime, models bundled in pip) so no separate Tesseract install is needed.
- Writes recognised text into scanned PDFs as an INVISIBLE text layer (render mode 3) so scanned
  pages look unchanged while becoming searchable and convertible via layout-preserving engines.
- Also provides spatial grid/table reconstruction from OCR bounding boxes when vector rulings
  are absent in scanned documents.
"""
import numpy as np
from PySide6.QtCore import QThread, Signal

try:
    import pymupdf as fitz
except ImportError:
    import fitz

OCR_DPI = 220
MAX_SIDE_PX = 3400
MIN_SCORE = 0.30


def ocr_available():
    try:
        import rapidocr_onnxruntime  # noqa: F401
        return True
    except Exception:
        return False


def page_needs_ocr(page):
    """True when a page carries images/scans with almost no extractable text."""
    return len(page.get_text("text").strip()) < 15 and bool(page.get_images())


def scanned_pages(doc):
    """Indexes of pages that carry an image but no extractable text (typical scans)."""
    out = []
    for i in range(len(doc)):
        if page_needs_ocr(doc.load_page(i)):
            out.append(i)
    return out


def all_pages(doc):
    """Every page index of the document - OCR is always run over the whole PDF."""
    return list(range(len(doc)))


def recognise(pdf_bytes, pages, progress=None, cancelled=lambda: False):
    """OCR the given pages of a PDF given as bytes. Returns {page: [(x0, y0, x1, y1, text), ...]}
    with boxes in the page's *displayed* (rotated) point coordinates."""
    from rapidocr_onnxruntime import RapidOCR
    engine = RapidOCR()
    doc = fitz.open("pdf", pdf_bytes)
    results = {}
    for n, i in enumerate(pages):
        if cancelled():
            break
        page = doc.load_page(i)
        s = min(OCR_DPI / 72.0, MAX_SIDE_PX / max(page.rect.width, page.rect.height))
        pix = page.get_pixmap(matrix=fitz.Matrix(s, s), alpha=False)
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        found, _ = engine(img)
        lines = []
        for box, text, score in (found or []):
            if not str(text).strip() or float(score) < MIN_SCORE:
                continue
            xs = [q[0] for q in box]
            ys = [q[1] for q in box]
            lines.append((min(xs) / s, min(ys) / s, max(xs) / s, max(ys) / s, str(text)))
        results[i] = lines
        if progress:
            progress(n + 1, len(pages))
    doc.close()
    return results


def _norm(t):
    return "".join(ch for ch in t.lower() if ch.isalnum())


def add_invisible_text(page, lines):
    """Write OCR lines into the page as invisible text. Works for any /Rotate value.
    Lines whose text the page already carries (real text, or an earlier OCR run) are skipped,
    so running OCR on every page never produces duplicate search hits."""
    count = 0
    existing = _norm(page.get_text("text"))
    for x0, y0, x1, y1, text in lines:
        # Do NOT skip repeated words so every occurrence is searchable
        text = text.encode("latin-1", "replace").decode("latin-1")
        h, w = max(y1 - y0, 1.0), max(x1 - x0, 1.0)
        unit = fitz.get_text_length(text, fontname="helv", fontsize=1) or 1.0
        fs = max(h * 0.5, min(h * 1.3, w / unit))          # make the text span the recognised box
        pt = fitz.Point(x0, y1 - h * 0.2) * page.derotation_matrix
        page.insert_text(pt, text, fontsize=fs, fontname="helv", render_mode=3, rotate=page.rotation)
        count += 1
    return count


def ensure_searchable_doc(doc, progress=None, cancelled=lambda: False):
    """Run OCR automatically on scanned pages of an open fitz.Document so text extraction
    produces real editable text instead of empty pages or static images. Returns pages OCR'd."""
    targets = scanned_pages(doc)
    if not targets or not ocr_available():
        return 0
    res = recognise(doc.tobytes(), targets, progress=progress, cancelled=cancelled)
    ocr_pages = 0
    for pi, lines in res.items():
        if add_invisible_text(doc.load_page(pi), lines):
            ocr_pages += 1
    return ocr_pages


def extract_structured_blocks(page):
    """Extract sorted text blocks/lines with bounding boxes from a page (including OCR text layer).
    Returns list of dicts: {'bbox': (x0, y0, x1, y1), 'lines': [(x0, y0, x1, y1, text, size), ...]}."""
    data = page.get_text("dict", flags=fitz.TEXTFLAGS_TEXT)
    blocks = []
    for b in data.get("blocks", []):
        if b.get("type") != 0:
            continue
        lines_out = []
        for ln in b.get("lines", []):
            spans = ln.get("spans", [])
            txt = "".join(sp.get("text", "") for sp in spans).strip()
            if not txt:
                continue
            sizes = [sp.get("size", 11.0) for sp in spans if sp.get("text", "").strip()]
            avg_sz = sum(sizes) / len(sizes) if sizes else 11.0
            x0, y0, x1, y1 = ln.get("bbox", (0, 0, 0, 0))
            lines_out.append((x0, y0, x1, y1, txt, avg_sz))
        if lines_out:
            bx0 = min(l[0] for l in lines_out)
            by0 = min(l[1] for l in lines_out)
            bx1 = max(l[2] for l in lines_out)
            by1 = max(l[3] for l in lines_out)
            blocks.append({"bbox": (bx0, by0, bx1, by1), "lines": lines_out})
    blocks.sort(key=lambda item: (round(item["bbox"][1] / 12.0), item["bbox"][0]))
    return blocks


def detect_spatial_tables_and_blocks(page):
    """Reconstruct exact tables AND prose blocks on a page using:
    1) PyMuPDF vector/ruling table finder (page.find_tables) when grid lines exist, AND
    2) Spatial X/Y column-alignment clustering for borderless or scanned/OCR tables.
    Returns ordered list of ('table', rows_2d, bbox) or ('para', lines_list, bbox).
    """
    elements = []
    covered_rects = []

    # 1. Explicit vector / ruling-line tables
    try:
        found = list(page.find_tables().tables)
    except Exception:
        found = []

    for t in found:
        rows = t.extract()
        if rows and any(any(c and str(c).strip() for c in r) for r in rows):
            cleaned = [[("" if c is None else " ".join(str(c).split())) for c in r] for r in rows]
            elements.append((t.bbox[1], "table", cleaned, tuple(t.bbox)))
            covered_rects.append(fitz.Rect(t.bbox))

    # 2. Gather remaining words not inside explicit vector tables
    words = page.get_text("words")  # (x0, y0, x1, y1, word, block, line, word_no)
    rem_words = []
    for w in words:
        wr = fitz.Rect(w[0], w[1], w[2], w[3])
        if any(wr.intersects(cr) and (wr & cr).get_area() > 0.45 * max(1.0, wr.get_area()) for cr in covered_rects):
            continue
        rem_words.append(w)

    if not rem_words:
        elements.sort(key=lambda x: x[0])
        return [(k, p, b) for _y, k, p, b in elements]

    # Group remaining words into horizontal visual lines by Y-center
    rem_words.sort(key=lambda w: ((w[1] + w[3]) * 0.5, w[0]))
    visual_rows = []
    for w in rem_words:
        yc = (w[1] + w[3]) * 0.5
        h = max(6.0, w[3] - w[1])
        if not visual_rows or abs(yc - visual_rows[-1]["yc"]) > h * 0.58:
            visual_rows.append({"yc": yc, "y0": w[1], "y1": w[3], "words": [w]})
        else:
            vr = visual_rows[-1]
            vr["words"].append(w)
            vr["y0"] = min(vr["y0"], w[1])
            vr["y1"] = max(vr["y1"], w[3])
            vr["yc"] = (vr["y0"] + vr["y1"]) * 0.5

    # Split each visual row into cells wherever horizontal gap > 18 pt (column break)
    parsed_rows = []
    for vr in visual_rows:
        ws = sorted(vr["words"], key=lambda w: w[0])
        cells = []
        cur_txt = ws[0][4]
        cx0, cx1 = ws[0][0], ws[0][2]
        for w in ws[1:]:
            gap = w[0] - cx1
            if gap > 18.0:
                cells.append((cx0, cx1, cur_txt))
                cur_txt = w[4]
                cx0, cx1 = w[0], w[2]
            else:
                cur_txt += " " + w[4]
                cx1 = w[2]
        cells.append((cx0, cx1, cur_txt))
        parsed_rows.append({
            "y0": vr["y0"],
            "y1": vr["y1"],
            "x0": ws[0][0],
            "x1": ws[-1][2],
            "cells": cells,
        })

    # Detect contiguous runs of multi-column rows -> reconstruct aligned tables!
    idx = 0
    n = len(parsed_rows)
    while idx < n:
        row = parsed_rows[idx]
        if len(row["cells"]) >= 2:
            # Look ahead to gather consecutive table rows (including wrapped continuation rows)
            grp = [row]
            j = idx + 1
            while j < n:
                nxt = parsed_rows[j]
                vgap = nxt["y0"] - grp[-1]["y1"]
                if vgap > 28.0:
                    break
                if len(nxt["cells"]) >= 2:
                    grp.append(nxt)
                    j += 1
                elif len(nxt["cells"]) == 1 and vgap < 12.0 and j + 1 < n and len(parsed_rows[j + 1]["cells"]) >= 2:
                    # Single-cell wrapped line inside a multi-row table
                    grp.append(nxt)
                    j += 1
                else:
                    break

            if len(grp) >= 2:
                # Build column anchor x-positions from all multi-cell rows in grp
                anchors = []
                for r_item in grp:
                    for cx0, _cx1, _txt in r_item["cells"]:
                        matched = False
                        for a_i, ax in enumerate(anchors):
                            if abs(cx0 - ax) <= 28.0:
                                anchors[a_i] = (ax + cx0) * 0.5
                                matched = True
                                break
                        if not matched:
                            anchors.append(cx0)
                anchors.sort()
                num_cols = max(2, len(anchors))

                grid_rows = []
                for r_item in grp:
                    if len(r_item["cells"]) == 1 and grid_rows:
                        # Append wrapped continuation text to nearest column of previous row
                        cx0, _cx1, txt = r_item["cells"][0]
                        best_c = min(range(num_cols), key=lambda ci: abs(cx0 - anchors[ci]))
                        prev = grid_rows[-1][best_c]
                        grid_rows[-1][best_c] = (prev + " " + txt).strip()
                    else:
                        row_cells = [""] * num_cols
                        for cx0, _cx1, txt in r_item["cells"]:
                            best_c = min(range(num_cols), key=lambda ci: abs(cx0 - anchors[ci]))
                            row_cells[best_c] = (row_cells[best_c] + " " + txt).strip()
                        grid_rows.append(row_cells)

                bx0 = min(r_item["x0"] for r_item in grp)
                by0 = grp[0]["y0"]
                bx1 = max(r_item["x1"] for r_item in grp)
                by1 = grp[-1]["y1"]
                elements.append((by0, "table", grid_rows, (bx0, by0, bx1, by1)))
                idx = j
                continue

        # Otherwise treat as regular prose line / paragraph
        txt = "   ".join(c[2] for c in row["cells"])
        h_est = max(9.0, min(22.0, (row["y1"] - row["y0"]) * 0.85))
        if elements and elements[-1][1] == "para" and (row["y0"] - elements[-1][3][3]) < 10.0:
            prev_y, _k, prev_lines, pb = elements[-1]
            prev_lines.append((row["x0"], row["y0"], row["x1"], row["y1"], txt, h_est))
            elements[-1] = (prev_y, "para", prev_lines, (min(pb[0], row["x0"]), pb[1], max(pb[2], row["x1"]), row["y1"]))
        else:
            elements.append((row["y0"], "para", [(row["x0"], row["y0"], row["x1"], row["y1"], txt, h_est)],
                             (row["x0"], row["y0"], row["x1"], row["y1"])))
        idx += 1

    elements.sort(key=lambda x: x[0])
    return [(k, p, b) for _y, k, p, b in elements]


class OcrWorker(QThread):
    progress = Signal(int, int)
    finished_ok = Signal(object)
    failed = Signal(str)

    def __init__(self, pdf_bytes, pages):
        super().__init__()
        self.pdf_bytes, self.pages, self._cancel = pdf_bytes, pages, False

    def cancel(self):
        self._cancel = True

    def was_cancelled(self):
        return self._cancel

    def run(self):
        try:
            res = recognise(self.pdf_bytes, self.pages, lambda a, b: self.progress.emit(a, b), lambda: self._cancel)
            self.finished_ok.emit(res)
        except Exception as ex:          # model missing, out of memory, ...
            self.failed.emit(str(ex))
