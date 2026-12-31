"""Chikoo PDF Tool - sign, rotate, OCR, merge, split, resize, convert and trace PDFs. Offline. Windows and macOS."""
import sys, io, math, os, shutil, tempfile, html as htmllib
from pathlib import Path

import numpy as np

try:
    import pymupdf as fitz
except ImportError:  # older PyMuPDF
    import fitz
from PIL import Image
from PySide6.QtCore import Qt, QPointF, QPoint, QRectF, QLineF, QEvent, QTimer, QSize, QSignalBlocker, QByteArray, QThread, Signal
from PySide6.QtGui import (QPixmap, QImage, QIcon, QColor, QPainter, QPen, QBrush, QFont, QBitmap,
                           QKeySequence, QShortcut, QPainterPath, QLinearGradient, QCursor, QTextCursor, QTextBlockFormat)
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QFileDialog, QMessageBox, QVBoxLayout,
    QHBoxLayout, QPushButton, QLabel, QGraphicsView, QGraphicsScene,
    QGraphicsPixmapItem, QGraphicsRectItem, QStatusBar, QDialog, QDialogButtonBox,
    QFrame, QCheckBox, QSpinBox, QInputDialog, QLineEdit, QProgressDialog, QColorDialog, QMenu,
    QListWidget, QListWidgetItem, QComboBox, QTextBrowser, QFormLayout, QScrollArea, QGridLayout,
    QGraphicsDropShadowEffect, QGraphicsTextItem, QPlainTextEdit)

import ocr_engine
import pdf_tools

APP_NAME = "Chikoo PDF Tool"
APP_VERSION = "3.0.0"
pdf_tools.APP_LABEL = f"{APP_NAME} v{APP_VERSION}"
MAX_HISTORY = 100
TEXT_FONTS = [
    "Helvetica", "Arial", "Calibri", "Segoe UI", "SF Pro Text", "Roboto",
    "Times-Roman", "Times New Roman", "Georgia", "Garamond", "Palatino",
    "Courier", "Courier New", "Consolas", "Monaco", "Verdana", "Tahoma",
    "Trebuchet MS", "Century Gothic", "Book Antiqua", "Cambria", "Candara", "Impact",
]
TEXT_COLOURS = [("Black", "#111111"), ("Navy Blue", "#0B3D91"), ("Red", "#D0021B"), ("Forest Green", "#1B7F3B"), ("Dark Grey", "#4B5563")]
TEXT_PLACEHOLDER = "Your text here 1"
TEXT_PAD = 6.0                                    # inner padding of a text box, in PDF points



def _hex_to_rgb01(hex_val, default=(0.067, 0.067, 0.067)):
    if not hex_val:
        return default
    s = str(hex_val).strip()
    if s.startswith("#"):
        s = s[1:]
    if len(s) == 8:
        s = s[:6]
    if len(s) != 6:
        qc = QColor(hex_val)
        return tuple(qc.getRgbF()[:3]) if qc.isValid() else default
    try:
        r = int(s[0:2], 16) / 255.0
        g = int(s[2:4], 16) / 255.0
        b = int(s[4:6], 16) / 255.0
        return (r, g, b)
    except Exception:
        qc = QColor(hex_val)
        return tuple(qc.getRgbF()[:3]) if qc.isValid() else default


def pdf_font_name(family, bold=False, italic=False):
    """Built-in PDF font that the saved text uses (the on-screen preview is drawn to match it)."""
    low = (family or "").lower()
    base = "tiro" if ("times" in low or "georgia" in low) else "cour" if ("courier" in low or "mono" in low) else "helv"
    if bold and italic: return {"helv": "hebi", "tiro": "tibi", "cour": "cobi"}[base]
    if bold: return {"helv": "hebo", "tiro": "tibo", "cour": "cobo"}[base]
    if italic: return {"helv": "heit", "tiro": "tiit", "cour": "coit"}[base]
    return base


def qt_family(family):
    return {"Times-Roman": "Times New Roman", "Georgia": "Times New Roman", "Courier": "Courier New"}.get(family, family or "Helvetica")


_MORPH_SIGN = None


def morph_sign():
    """+1 if fitz.Matrix(+deg) turns inserted text clockwise on the page, -1 if counter-clockwise.
    Measured once on a scratch page, so the saved rotation always matches the on-screen rotation."""
    global _MORPH_SIGN
    if _MORPH_SIGN is None:
        _MORPH_SIGN = 1
        try:
            d = fitz.open()
            pg = d.new_page(width=200, height=200)
            pg.insert_text(fitz.Point(100, 100), "HHHH", fontsize=20, morph=(fitz.Point(100, 100), fitz.Matrix(90)))
            for blk in pg.get_text("dict")["blocks"]:
                for ln in blk.get("lines", []):
                    _MORPH_SIGN = 1 if ln["dir"][1] > 0 else -1          # 90 deg clockwise runs the text downwards
                    break
            d.close()
        except Exception:
            _MORPH_SIGN = 1
    return _MORPH_SIGN


def wrap_text(text, fontname, fs, width):
    """Word-wrap with the PDF font's own metrics, so the page preview and the saved PDF break lines identically."""
    def width_of(t):
        try: return fitz.get_text_length(t, fontname=fontname, fontsize=fs)
        except Exception: return len(t) * fs * 0.5
    out = []
    for para in (text or "").split("\n"):
        cur = ""
        for word in para.split(" "):
            trial = word if not cur else cur + " " + word
            if cur and width_of(trial) > width: out.append(cur); cur = word
            else: cur = trial
            while len(cur) > 1 and " " not in cur and width_of(cur) > width:      # one very long word
                k = 1
                while k < len(cur) and width_of(cur[:k + 1]) <= width: k += 1
                out.append(cur[:k]); cur = cur[k:]
        out.append(cur)
    return out
SUPPORTED_EXT = (".pdf",) + pdf_tools.IMAGE_EXT + pdf_tools.WORD_EXT + pdf_tools.PPT_EXT + pdf_tools.XLS_EXT + pdf_tools.HTML_EXT
_IMG_PAT = "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.gif *.webp"
OPEN_FILTER = ("All supported files (*.pdf " + _IMG_PAT + " *.docx *.doc *.rtf *.odt *.pptx *.ppt *.odp *.xlsx *.xls *.ods *.html *.htm);;"
               "PDF documents (*.pdf);;Images (" + _IMG_PAT + ");;Word / PowerPoint / Excel (*.docx *.doc *.rtf *.odt *.pptx *.ppt *.odp *.xlsx *.xls *.ods);;HTML (*.html *.htm)")
RED = "#E5322D"
SIG_COLOURS = [("Original colour", None), ("Black", "#000000"), ("Blue", "#0B3D91"), ("Red", "#D0021B"), ("Green", "#1B7F3B")]
DEFAULT_WIDTH_MM = 45          # initial signature width; resize on the page afterwards
PAGE_GAP = 28.0                # vertical spacing (in points) between stacked pages in continuous scroll view
IS_MAC = sys.platform == "darwin"
if IS_MAC:   # Apple devices: system font first
    FONT_FAMILIES = [".AppleSystemUIFont", "SF Pro Text", "Helvetica Neue", "Arial"]
else:        # Windows / other
    FONT_FAMILIES = ["Segoe UI Variable Text", "Segoe UI", "SF Pro Text", "Helvetica Neue", "Arial"]


def kt(text):
    """Show shortcut hints in the platform's own wording (Qt maps Ctrl to the Command key on a Mac)."""
    return text.replace("Ctrl", "\u2318") if IS_MAC else text


# iOS-style palettes (light / dark). CUR is updated in place when the theme changes.
THEMES = {
    False: dict(bg="#F2F2F7", card="#FFFFFF", sep="#E5E5EA", text="#1C1C1E", sub="#8E8E93", accent="#007AFF",
                accent_h="#0A84FF", accent_p="#0062CC", canvas="#E3E3E8", field="#E9E9EE", hover="#F2F2F7",
                dis="#C7C7CC", track="#E9E9EA", shadow=18, merge_red="#E5322D", merge_red_h="#CC2925",
                merge_bg="#F5F6FA", card_border="#E2E4EC"),
    True:  dict(bg="#000000", card="#1C1C1E", sep="#38383A", text="#FFFFFF", sub="#98989D", accent="#0A84FF",
                accent_h="#409CFF", accent_p="#0064D1", canvas="#0B0B0D", field="#2C2C2E", hover="#2C2C2E",
                dis="#48484A", track="#39393D", shadow=60, merge_red="#FF453A", merge_red_h="#FF6961",
                merge_bg="#121214", card_border="#2C2C2E"),
}
CUR = dict(THEMES[False])

# ----------------------------------------------------------------- icons ----
_SVG = {   # 24x24 line glyphs (stroke only), drawn crisp at any size
    "open":   '<path d="M3 7.5h6l2 2h10v9.5H3z"/>',
    "import": '<path d="M3.5 15.5c2-7 4-8 5-4s2.5 6 4.5 1 3.5-4 5-1.5"/><path d="M3.5 20h17"/>',
    "ocr":    '<path d="M4 8V5h3M17 5h3v3M20 16v3h-3M7 19H4v-3"/><path d="M8 10h8M8 14h5"/>',
    "trash":  '<path d="M4.5 7h15M9.5 7V4.5h5V7M6.5 7l.8 12.5h9.4L17.5 7M10 11v5M14 11v5"/>',
    "undo":   '<path d="M8.5 5 4.5 9l4 4"/><path d="M4.5 9h9a5.5 5.5 0 0 1 0 11H9"/>',
    "redo":   '<path d="M15.5 5l4 4-4 4"/><path d="M19.5 9h-9a5.5 5.5 0 0 0 0 11H15"/>',
    "save":   '<path d="M12 4v11M7.5 10.5 12 15l4.5-4.5M5 19.5h14"/>',
    "search": '<circle cx="10.5" cy="10.5" r="6"/><path d="M15 15l5 5"/>',
    "plus":   '<path d="M12 5v14M5 12h14"/>',
    "minus":  '<path d="M5 12h14"/>',
    "fitw":   '<path d="M3 12h18M7 8l-4 4 4 4M17 8l4 4-4 4"/>',
    "fitp":   '<path d="M4 9V4h5M15 4h5v5M20 15v5h-5M9 20H4v-5"/>',
    "up":     '<path d="M6 15l6-6 6 6"/>',
    "down":   '<path d="M6 9l6 6 6-6"/>',
    "left":   '<path d="M15 6l-6 6 6 6"/>',
    "right":  '<path d="M9 6l6 6-6 6"/>',
    "close":  '<path d="M6 6l12 12M18 6 6 18"/>',
    "pen":    '<path d="M4 20l1-4L16.5 4.5l3 3L8 19z"/><path d="M14 7l3 3"/>',
    "text_add": '<path d="M5 6h14M12 6v14M8.5 20h7"/>',
    "f_img":  '<rect x="4" y="5" width="16" height="14" rx="2"/><circle cx="9" cy="10" r="1.3"/><path d="M4.5 17l4.5-4.5 3.5 3.5 2.5-2.5 5 4.5"/>',
    "f_doc":  '<path d="M7 3.5h7l4 4v13H7z"/><path d="M14 3.5v4h4M9.5 12h6M9.5 15.5h6"/>',
    "f_ppt":  '<path d="M4 5h16"/><path d="M5.5 5v10h13V5"/><path d="M12 15v4M8.5 19.5h7"/>',
    "f_xls":  '<rect x="4" y="5" width="16" height="14" rx="2"/><path d="M4 10h16M4 14.5h16M10 5v14"/>',
    "f_txt":  '<path d="M7 3.5h7l4 4v13H7z"/><path d="M14 3.5v4h4M9.5 11h5M9.5 14h6M9.5 17h4"/>',
    "f_html": '<path d="M9 8l-4 4 4 4M15 8l4 4-4 4M13.5 6.5l-3 11"/>',
    "f_pdfa": '<path d="M4 8h16v3H4z"/><path d="M5.5 11v7.5h13V11M10 14.5h4"/>',
    "rotl":   '<path d="M4 5v5h5"/><path d="M5.5 14a7 7 0 1 0 1.8-7.3L4 10"/>',
    "rotr":   '<path d="M20 5v5h-5"/><path d="M18.5 14a7 7 0 1 1-1.8-7.3L20 10"/>',
    "palette": '<path d="M12 4a8 8 0 1 0 0 16c1.4 0 2-1 1.5-2-.6-1.2.2-2.5 1.6-2.5H17a3 3 0 0 0 3-3C20 7.5 16.5 4 12 4z"/><circle cx="8" cy="11" r="1"/><circle cx="11" cy="7.8" r="1"/><circle cx="15.5" cy="8.8" r="1"/>',
    "eye":    '<path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z"/><circle cx="12" cy="12" r="2.8"/>',
    "sort_az": '<path d="M6 4v16M3 17l3 3 3-3"/><path d="M13 10l2.5-6 2.5 6M13.8 8.3h3.4"/><path d="M13 14h5l-5 6h5"/>',
    "merge":  '<path d="M7 5v5c0 2 2 3 5 3s5-1 5-3V5"/><path d="M12 13v6M9 16l3 3 3-3"/>',
}


def glyph_pixmap(kind, color, size, tile=None, dpr=2):
    px = int(size * dpr)
    pm = QPixmap(px, px)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    inset = 0
    if tile:
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(tile))
        p.drawRoundedRect(QRectF(0, 0, px, px), px * 0.26, px * 0.26)
        inset = px * 0.2
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="{color}" '
           f'stroke-width="2" stroke-linecap="round" stroke-linejoin="round">{_SVG[kind]}</svg>')
    QSvgRenderer(QByteArray(svg.encode())).render(p, QRectF(inset, inset, px - 2 * inset, px - 2 * inset))
    p.end()
    pm.setDevicePixelRatio(dpr)
    return pm


def make_icon(kind, color, size=24, tile=None):
    ic = QIcon(glyph_pixmap(kind, color, size, tile))
    ic.addPixmap(glyph_pixmap(kind, "#FFFFFF" if tile else CUR["dis"], size, CUR["dis"] if tile else None), QIcon.Mode.Disabled)
    return ic


def tint_png(png, color):
    """Re-colour an ink signature: keep its shape (alpha), replace the colour. None = original."""
    if not color:
        return png
    a = np.array(Image.open(io.BytesIO(png)).convert("RGBA"))
    alpha = a[..., 3]
    if alpha.min() == 255:                              # solid background: take the ink from darkness
        dark = 255 - a[..., :3].min(axis=2).astype(np.int32)
        alpha = np.where(dark < 25, 0, np.minimum(255, (dark - 25) * 255 // 130)).astype(np.uint8)
    c = QColor(color)
    a[..., 0], a[..., 1], a[..., 2], a[..., 3] = c.red(), c.green(), c.blue(), alpha
    out = io.BytesIO()
    Image.fromarray(a).save(out, format="PNG")
    return out.getvalue()


def swatch_icon(color):
    pm = QPixmap(32, 32)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    if color:
        p.setBrush(QColor(color))
        p.setPen(QPen(QColor(0, 0, 0, 60), 1.5))
    else:
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.setPen(QPen(QColor("#8E8E93"), 2, Qt.PenStyle.DashLine))
    p.drawEllipse(QRectF(4, 4, 24, 24))
    p.end()
    return QIcon(pm)


def conv_icon(glyph, color, size=36):
    """Same look as the left-panel icons: a coloured rounded tile with a white line glyph."""
    return QIcon(glyph_pixmap(glyph, "#FFFFFF", size, tile=color))


def make_logo_icon():
    candidates = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        candidates.append(Path(sys._MEIPASS) / "assets" / "chikoo_icon.png")
    candidates.extend([
        Path(__file__).resolve().parent / "assets" / "chikoo_icon.png",
        Path.cwd() / "assets" / "chikoo_icon.png",
    ])
    for cp in candidates:
        if cp.is_file():
            pm = QPixmap(str(cp))
            if not pm.isNull():
                return QIcon(pm)
    pm = QPixmap(128, 128)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    # Warm chikoo fruit & green leaf fallback
    leaf = QPainterPath()
    leaf.moveTo(22, 84)
    leaf.cubicTo(16, 44, 52, 20, 78, 34)
    leaf.cubicTo(62, 62, 42, 78, 22, 84)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor("#7CB342"))
    p.drawPath(leaf)
    body = QPainterPath()
    body.moveTo(46, 48)
    body.cubicTo(78, 32, 112, 56, 108, 92)
    body.cubicTo(104, 114, 68, 118, 50, 98)
    body.cubicTo(38, 84, 38, 62, 46, 48)
    p.setBrush(QColor("#D98A3C"))
    p.drawPath(body)
    p.end()
    return QIcon(pm)


class SwitchCheck(QCheckBox):
    """iOS-style toggle switch with a text label."""
    def __init__(self, text, accent="#34C759"):
        super().__init__(text)
        self._accent = accent
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumHeight(30)

    def set_accent(self, color):
        self._accent = color
        self.update()

    def sizeHint(self):
        return QSize(self.fontMetrics().horizontalAdvance(self.text()) + 62, 30)

    def hitButton(self, pos):
        return True

    def paintEvent(self, e):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        h = 26
        y = (self.height() - h) / 2
        on = self.isChecked()
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(self._accent if on else CUR["track"]))
        p.drawRoundedRect(QRectF(0, y, 44, h), h / 2, h / 2)
        p.setBrush(QColor(0, 0, 0, 40))
        p.drawEllipse(QRectF(2.5 + (18 if on else 0), y + 3, 21, 21))
        p.setBrush(QColor("white"))
        p.drawEllipse(QRectF(2 + (18 if on else 0), y + 2, 22, 22))
        p.setPen(QColor(CUR["text"] if self.isEnabled() else CUR["dis"]))
        p.drawText(QRectF(54, 0, self.width() - 54, self.height()),
                   Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, self.text())


class FindEdit(QLineEdit):
    """Search box: Enter = next match, Shift+Enter = previous, Esc = close."""
    def __init__(self, on_next, on_prev, on_close):
        super().__init__()
        self._n, self._p, self._c = on_next, on_prev, on_close

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            (self._p if e.modifiers() & Qt.KeyboardModifier.ShiftModifier else self._n)()
            return
        if e.key() == Qt.Key.Key_Escape:
            self._c()
            return
        super().keyPressEvent(e)


class SignatureItem(QGraphicsPixmapItem):
    """Movable signature. When selected it shows
       * four corner handles  - drag to stretch (enlarge / shrink) around the centre, proportions kept
       * a round knob on a stick above the top edge - drag to rotate (Shift = 15 degree steps)."""
    HANDLE_PX, STICK_PX, KNOB_PX = 12, 32, 7       # sizes on screen, in pixels
    sx = 1.0
    sy = 1.0                                       # extra stretch of width / height (pull & push the side handles)
    min_dim, max_dim = 14.0, 10000.0               # allowed width / height in points

    def __init__(self, pixmap, pid, on_press, on_release):
        super().__init__(pixmap)
        self.pid, self.on_press, self.on_release = pid, on_press, on_release
        F = QGraphicsPixmapItem.GraphicsItemFlag
        self.setFlags(F.ItemIsMovable | F.ItemIsSelectable)
        self.setAcceptHoverEvents(True)
        self.setZValue(10)
        self.setTransformOriginPoint(self.image_rect().center())
        self.setCursor(Qt.CursorShape.OpenHandCursor)
        self._mode = None                 # None | "resize" | "rotate"
        self._start_scale = 1.0
        self._start_dist = 1.0
        self.min_scale = 0.01
        self.max_scale = 100.0

    # geometry ---------------------------------------------------------
    def image_rect(self):
        return QRectF(0, 0, self.pixmap().width() * self.sx, self.pixmap().height() * self.sy)

    def set_stretch(self, sx, sy):
        """Change width / height independently while the centre stays where it is."""
        c0 = self._centre_scene()
        self.prepareGeometryChange()
        self.sx, self.sy = sx, sy
        self.setTransformOriginPoint(self.image_rect().center())
        self.setPos(self.pos() + (c0 - self._centre_scene()))
        self.update()

    def _side_rects(self):
        r = self.image_rect()
        h = min(self._px(self.HANDLE_PX), r.width() / 3, r.height() / 3)
        c = r.center()
        return {"sx": [QRectF(r.left(), c.y() - h / 2, h, h), QRectF(r.right() - h, c.y() - h / 2, h, h)],
                "sy": [QRectF(c.x() - h / 2, r.top(), h, h), QRectF(c.x() - h / 2, r.bottom() - h, h, h)]}

    def _on_side(self, pos):
        if not self.isSelected():
            return None
        for mode, rects in self._side_rects().items():
            for hr in rects:
                if hr.adjusted(-hr.width() / 2, -hr.width() / 2, hr.width() / 2, hr.width() / 2).contains(pos):
                    return mode
        return None

    def _zoom(self):
        v = self.scene().views() if self.scene() else []
        return v[0].transform().m11() if v else 1.0

    def _px(self, n):
        return n / max(1e-6, self._zoom() * self.scale())

    def _knob_centre(self):
        r = self.image_rect()
        return QPointF(r.center().x(), r.top() - self._px(self.STICK_PX))

    def boundingRect(self):
        k, m = self._knob_centre(), self._px(self.KNOB_PX + 3)
        return self.image_rect().united(QRectF(k.x() - m, k.y() - m, 2 * m, 2 * m)).adjusted(-m, 0, m, 0)

    def shape(self):
        path = QPainterPath()
        path.setFillRule(Qt.FillRule.WindingFill)
        path.addRect(self.image_rect())
        if self.isSelected():
            k, m = self._knob_centre(), self._px(self.KNOB_PX * 1.8)
            path.addEllipse(k, m, m)
            path.addRect(QRectF(k.x() - self._px(4), k.y(), self._px(8), self._px(self.STICK_PX)))
        return path

    def refresh_geometry(self):          # call after zoom / scale changes
        self.prepareGeometryChange()
        self.update()

    def _handle_rects(self):
        r = self.image_rect()
        h = min(self._px(self.HANDLE_PX), r.width() / 3, r.height() / 3)
        return [QRectF(r.left(), r.top(), h, h), QRectF(r.right() - h, r.top(), h, h),
                QRectF(r.left(), r.bottom() - h, h, h), QRectF(r.right() - h, r.bottom() - h, h, h)]

    def _on_corner(self, pos):
        return self.isSelected() and any(hr.adjusted(-hr.width() / 2, -hr.width() / 2, hr.width() / 2,
                                                     hr.width() / 2).contains(pos) for hr in self._handle_rects())

    def _on_knob(self, pos):
        if not self.isSelected():
            return False
        k = self._knob_centre()
        r = self._px(self.KNOB_PX * 1.8)
        return math.hypot(pos.x() - k.x(), pos.y() - k.y()) <= r

    # painting ---------------------------------------------------------
    def paint(self, painter, option, widget=None):
        painter.drawPixmap(self.image_rect(), self.pixmap(), QRectF(self.pixmap().rect()))
        if not self.isSelected():
            return
        z = max(1e-6, self._zoom() * self.scale())
        r = self.image_rect()
        acc = QColor(CUR["accent"])
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(acc, 1.4 / z))
        painter.drawRect(r)
        k = self._knob_centre()
        kr = self._px(self.KNOB_PX)
        painter.setPen(QPen(acc, 1.6 / z))                                         # the stick
        painter.drawLine(QPointF(k.x(), k.y() + kr), QPointF(r.center().x(), r.top()))
        painter.setBrush(QColor("white"))
        painter.setPen(QPen(acc, 2.2 / z))
        painter.drawEllipse(k, kr, kr)                                             # rotate knob
        for hr in self._handle_rects():
            painter.drawEllipse(hr)                                                # corner handles
        for rects in self._side_rects().values():                                  # side handles: pull / push
            for hr in rects:
                painter.drawRoundedRect(hr, hr.width() * 0.3, hr.height() * 0.3)

    def hoverMoveEvent(self, e):
        self.update()
        self.setCursor(Qt.CursorShape.PointingHandCursor if self._on_knob(e.pos()) else
                       Qt.CursorShape.SizeFDiagCursor if self._on_corner(e.pos()) else
                       Qt.CursorShape.SizeHorCursor if self._on_side(e.pos()) == "sx" else
                       Qt.CursorShape.SizeVerCursor if self._on_side(e.pos()) == "sy" else
                       Qt.CursorShape.OpenHandCursor)
        super().hoverMoveEvent(e)

    def _centre_scene(self):
        return self.mapToScene(self.image_rect().center())

    def mousePressEvent(self, e):
        self.on_press(self.pid)
        side = self._on_side(e.pos()) if e.button() == Qt.MouseButton.LeftButton else None
        if e.button() == Qt.MouseButton.LeftButton and (self._on_knob(e.pos()) or self._on_corner(e.pos()) or side):
            self._mode = "rotate" if self._on_knob(e.pos()) else "resize" if self._on_corner(e.pos()) else side
            self._start_scale = self.scale()
            self._start_dist = max(1.0, QLineF(self._centre_scene(), e.scenePos()).length())
            e.accept()
            return
        self.setCursor(Qt.CursorShape.ClosedHandCursor)
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        if self._mode == "resize":
            d = QLineF(self._centre_scene(), e.scenePos()).length()
            self.prepareGeometryChange()
            self.setScale(max(self.min_scale, min(self.max_scale, self._start_scale * d / self._start_dist)))
            self.update()
            e.accept()
            return
        if self._mode in ("sx", "sy"):                      # pull / push one side handle
            c = self._centre_scene()
            v = e.scenePos() - c
            a = math.radians(self.rotation())
            ux, uy = (math.cos(a), math.sin(a)) if self._mode == "sx" else (-math.sin(a), math.cos(a))
            length = abs(v.x() * ux + v.y() * uy) * 2                   # new full width / height in points
            base = (self.pixmap().width() if self._mode == "sx" else self.pixmap().height()) * self.scale()
            length = max(self.min_dim, min(self.max_dim, length))
            if self._mode == "sx":
                self.set_stretch(length / max(1e-6, base), self.sy)
            else:
                self.set_stretch(self.sx, length / max(1e-6, base))
            e.accept()
            return
        if self._mode == "rotate":
            c, p = self._centre_scene(), e.scenePos()
            ang = math.degrees(math.atan2(p.x() - c.x(), -(p.y() - c.y())))   # 0 = pointing straight up
            if e.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                ang = round(ang / 15) * 15
            else:
                nearest = round(ang / 90) * 90
                if abs(ang - nearest) < 2.5:
                    ang = nearest                      # magnet at 0/90/180
            self.setRotation(ang)
            self.update()
            e.accept()
            return
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):
        if self._mode:
            self._mode = None
            e.accept()
            self.on_release(self.pid)
            return
        super().mouseReleaseEvent(e)
        self.setCursor(Qt.CursorShape.OpenHandCursor)
        self.on_release(self.pid)




class _InlineEditor(QGraphicsTextItem):
    """The in-page text editor that appears inside a text box (type directly on the PDF page)."""
    def __init__(self, owner):
        super().__init__(owner)
        self.owner = owner

    def focusOutEvent(self, e):
        super().focusOutEvent(e)
        self.owner.finish_edit()

    def keyPressEvent(self, e):
        if e.key() == Qt.Key.Key_Escape:
            self.owner.finish_edit()
            return
        super().keyPressEvent(e)

    def event(self, e):
        if e.type() == QEvent.Type.ShortcutOverride:         # let Delete / Backspace / Ctrl+Z ... edit the text, not the app
            k, m = e.key(), e.modifiers()
            keys = (Qt.Key.Key_Delete, Qt.Key.Key_Backspace, Qt.Key.Key_Left, Qt.Key.Key_Right, Qt.Key.Key_Up, Qt.Key.Key_Down,
                    Qt.Key.Key_Home, Qt.Key.Key_End, Qt.Key.Key_Return, Qt.Key.Key_Enter)
            ctrl_keys = (Qt.Key.Key_A, Qt.Key.Key_C, Qt.Key.Key_V, Qt.Key.Key_X, Qt.Key.Key_Z, Qt.Key.Key_Y)
            if k in keys or ((m & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.MetaModifier)) and k in ctrl_keys):
                e.accept()
                return True
        return super().event(e)


class TextAnnotationItem(QGraphicsRectItem):
    """A text box that sits directly on the PDF page. Double-click (or just after Add Text) to type in place;
    drag the body to move it, the 8 blue handles to resize it, the round knob above it to rotate it
    (Shift = 15 degree steps). The box grows with its text."""
    HANDLE_PX, STICK_PX, KNOB_PX = 10, 32, 7

    def __init__(self, text, font_family, font_size, color, bold, italic, pid, on_press, on_release, on_edit_start, on_edit_end):
        super().__init__()
        self.pid = pid
        self.on_press, self.on_release = on_press, on_release
        self.on_edit_start, self.on_edit_end = on_edit_start, on_edit_end
        self.text = text or TEXT_PLACEHOLDER
        self.font_family = font_family
        self.font_size = float(font_size)
        self.color = color or "#111111"
        self.bold, self.italic, self.underline = bool(bold), bool(italic), False
        self.box_w, self.box_h = 200.0, 30.0
        self.editing, self.editor = False, None
        F = QGraphicsRectItem.GraphicsItemFlag
        self.setFlags(F.ItemIsMovable | F.ItemIsSelectable)
        self.setAcceptHoverEvents(True)
        self.setZValue(11)
        self.setCursor(Qt.CursorShape.OpenHandCursor)
        self._mode = None
        self.refit()

    # ---- geometry / fonts ----
    def _pdf_font(self):
        return pdf_font_name(self.font_family, self.bold, self.italic)

    def _qfont(self):
        qf = QFont(qt_family(self.font_family))
        qf.setPixelSize(max(1, int(round(self.font_size))))       # scene units are PDF points, so pixels == points here
        qf.setBold(self.bold)
        qf.setItalic(self.italic)
        qf.setUnderline(self.underline)
        return qf

    def inner_w(self):
        return max(20.0, self.box_w - 2 * TEXT_PAD)

    def _lines(self):
        return wrap_text(self.text, self._pdf_font(), self.font_size, self.inner_w())

    def needed_h(self):
        if self.editing and self.editor:
            return self.editor.document().size().height() + 2 * TEXT_PAD
        return len(self._lines()) * self.font_size * 1.25 + 2 * TEXT_PAD

    def refit(self, keep_taller=False):
        need = max(26.0, self.needed_h())
        h = max(need, self.box_h) if keep_taller else need
        self.prepareGeometryChange()
        self.box_h = h
        self.setRect(0, 0, self.box_w, self.box_h)
        self.setTransformOriginPoint(QPointF(self.box_w * 0.5, self.box_h * 0.5))
        self.update()

    def _centre_scene(self):
        return self.mapToScene(QPointF(self.box_w * 0.5, self.box_h * 0.5))

    def apply_style(self, text, font_family, font_size, color, bold, italic):
        c0 = self._centre_scene()
        if self.editing and self.editor:
            text = self.editor.toPlainText()
        self.text = text
        self.font_family, self.font_size, self.color = font_family, float(font_size), color
        self.bold, self.italic, self.underline = bool(bold), bool(italic), False
        if self.editing and self.editor:
            self.editor.setFont(self._qfont())
            self.editor.setDefaultTextColor(QColor(self.color))
            self._apply_line_height()
        self.refit()
        self.setPos(self.pos() + (c0 - self._centre_scene()))

    def set_text(self, text):
        self.text = text
        self.refit()

    # ---- in-page editing ----
    def _apply_line_height(self):
        cur = QTextCursor(self.editor.document())
        cur.select(QTextCursor.SelectionType.Document)
        fmt = QTextBlockFormat()
        fmt.setLineHeight(self.font_size * 1.25, QTextBlockFormat.LineHeightTypes.FixedHeight.value)
        cur.mergeBlockFormat(fmt)

    def start_edit(self, select_all=True, fresh=False):
        if self.editing or not self.scene():
            return
        self.editing = True
        self.on_edit_start(self.pid, fresh)
        ed = _InlineEditor(self)
        self.editor = ed
        ed.document().setDocumentMargin(0)
        ed.setPos(TEXT_PAD, TEXT_PAD)
        ed.setTextWidth(self.inner_w())
        ed.setDefaultTextColor(QColor(self.color))
        ed.setFont(self._qfont())
        ed.setPlainText(self.text)
        self._apply_line_height()
        ed.setTextInteractionFlags(Qt.TextInteractionFlag.TextEditorInteraction)
        ed.document().documentLayout().documentSizeChanged.connect(lambda _s: self.refit(keep_taller=True))
        views = self.scene().views()
        if views:
            views[0].setFocus()
        ed.setFocus(Qt.FocusReason.MouseFocusReason)
        cur = ed.textCursor()
        if select_all:
            cur.select(QTextCursor.SelectionType.Document)
        else:
            cur.movePosition(QTextCursor.MoveOperation.End)
        ed.setTextCursor(cur)
        self.refit(keep_taller=True)

    def finish_edit(self):
        if not self.editing:
            return
        ed, scene = self.editor, self.scene()
        text = ed.toPlainText()
        self.editing, self.editor = False, None
        ed.setTextInteractionFlags(Qt.TextInteractionFlag.NoTextInteraction)
        ed.hide()
        ed.setParentItem(None)
        if scene:
            QTimer.singleShot(0, lambda: scene.removeItem(ed))
        self.text = text
        self.refit()
        self.on_edit_end(self.pid, text)
        self.update()

    # ---- drawing ----
    def _zoom(self):
        v = self.scene().views() if self.scene() else []
        return v[0].transform().m11() if v else 1.0

    def _px(self, n):
        return n / max(1e-6, self._zoom())

    def _handle_rects(self):
        h = min(self._px(self.HANDLE_PX), self.box_w * 0.28, self.box_h * 0.45)
        w, hh, hx = self.box_w, self.box_h, h * 0.5
        return {"tl": QRectF(-hx, -hx, h, h), "tc": QRectF(w * 0.5 - hx, -hx, h, h), "tr": QRectF(w - hx, -hx, h, h),
                "ml": QRectF(-hx, hh * 0.5 - hx, h, h), "mr": QRectF(w - hx, hh * 0.5 - hx, h, h),
                "bl": QRectF(-hx, hh - hx, h, h), "bc": QRectF(w * 0.5 - hx, hh - hx, h, h), "br": QRectF(w - hx, hh - hx, h, h)}

    def _hit_handle(self, pos):
        if not self.isSelected():
            return None
        for key, hr in self._handle_rects().items():
            if hr.adjusted(-hr.width() * 0.35, -hr.height() * 0.35, hr.width() * 0.35, hr.height() * 0.35).contains(pos):
                return key
        return None

    def _knob_centre(self):
        return QPointF(self.box_w * 0.5, -self._px(self.STICK_PX))

    def _on_knob(self, pos):
        if not self.isSelected():
            return False
        k = self._knob_centre()
        return math.hypot(pos.x() - k.x(), pos.y() - k.y()) <= self._px(self.KNOB_PX * 1.8)

    def boundingRect(self):
        pad = self._px(self.HANDLE_PX + 4)
        k, m = self._knob_centre(), self._px(self.KNOB_PX + 4)
        return QRectF(-pad, -pad, self.box_w + 2 * pad, self.box_h + 2 * pad).united(QRectF(k.x() - m, k.y() - m, 2 * m, 2 * m))

    def shape(self):
        pad = self._px(self.HANDLE_PX + 4)
        path = QPainterPath()
        path.setFillRule(Qt.FillRule.WindingFill)
        path.addRect(QRectF(-pad, -pad, self.box_w + 2 * pad, self.box_h + 2 * pad))
        if self.isSelected():
            k, m = self._knob_centre(), self._px(self.KNOB_PX * 1.8)
            path.addEllipse(k, m, m)
        return path

    def refresh_geometry(self):
        self.prepareGeometryChange()
        self.update()

    def paint(self, painter, option, widget=None):
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
        z = max(1e-6, self._zoom())
        rect = QRectF(0, 0, self.box_w, self.box_h)
        if not self.editing:                                    # while editing, the in-page editor draws the text
            painter.setFont(self._qfont())
            painter.setPen(QPen(QColor(self.color or "#111111")))
            step = self.font_size * 1.25
            for i, ln in enumerate(self._lines()):
                painter.drawText(QPointF(TEXT_PAD, TEXT_PAD + self.font_size * 0.95 + i * step), ln)
        if not self.isSelected():
            return
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(QColor("#3898EC"), 1.5 / z))
        painter.drawRect(rect)
        k, kr = self._knob_centre(), self._px(self.KNOB_PX)                      # rotate knob + stick
        painter.drawLine(QPointF(k.x(), k.y() + kr), QPointF(self.box_w * 0.5, 0.0))
        painter.setBrush(QColor("#FFFFFF"))
        painter.setPen(QPen(QColor("#3898EC"), 2.0 / z))
        painter.drawEllipse(k, kr, kr)
        for _k, hr in self._handle_rects().items():
            painter.setBrush(QColor("#1D8CF8"))
            painter.setPen(QPen(QColor("#FFFFFF"), 1.2 / z))
            painter.drawRoundedRect(hr, 2.5 / z, 2.5 / z)

    # ---- mouse ----
    def hoverMoveEvent(self, e):
        self.update()
        hh = self._hit_handle(e.pos())
        if self._on_knob(e.pos()): self.setCursor(Qt.CursorShape.CrossCursor)
        elif hh in ("tl", "br"): self.setCursor(Qt.CursorShape.SizeFDiagCursor)
        elif hh in ("tr", "bl"): self.setCursor(Qt.CursorShape.SizeBDiagCursor)
        elif hh in ("ml", "mr"): self.setCursor(Qt.CursorShape.SizeHorCursor)
        elif hh in ("tc", "bc"): self.setCursor(Qt.CursorShape.SizeVerCursor)
        else: self.setCursor(Qt.CursorShape.OpenHandCursor)
        super().hoverMoveEvent(e)

    def mouseDoubleClickEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self.start_edit(select_all=True)
            e.accept()
            return
        super().mouseDoubleClickEvent(e)

    def mousePressEvent(self, e):
        self.on_press(self.pid)
        if e.button() == Qt.MouseButton.LeftButton:
            if self._on_knob(e.pos()):
                self._mode = "rotate"
                e.accept()
                return
            hh = self._hit_handle(e.pos())
            if hh:
                self._mode = hh
                e.accept()
                return
        self.setCursor(Qt.CursorShape.ClosedHandCursor)
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        if self._mode == "rotate":
            c, pt = self._centre_scene(), e.scenePos()
            ang = math.degrees(math.atan2(pt.x() - c.x(), -(pt.y() - c.y())))      # 0 = knob straight up
            if e.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                ang = round(ang / 15) * 15
            else:
                nearest = round(ang / 90) * 90
                if abs(ang - nearest) < 2.5:
                    ang = nearest                                                   # magnet at 0 / 90 / 180
            self.setRotation(ang)
            self.update()
            e.accept()
            return
        if self._mode:
            loc = self.mapFromScene(e.scenePos())
            self.prepareGeometryChange()
            min_w, min_h = 90.0, 26.0
            if "r" in self._mode:
                self.box_w = max(min_w, min(1200.0, loc.x()))
            if "l" in self._mode:
                dx = loc.x()
                if self.box_w - dx >= min_w:
                    self.setPos(self.pos() + QPointF(dx, 0.0))
                    self.box_w -= dx
            if "b" in self._mode:
                self.box_h = max(min_h, min(1200.0, loc.y()))
            if "t" in self._mode:
                dy = loc.y()
                if self.box_h - dy >= min_h:
                    self.setPos(self.pos() + QPointF(0.0, dy))
                    self.box_h -= dy
            if self.editor:
                self.editor.setTextWidth(self.inner_w())
            self.refit(keep_taller=True)
            e.accept()
            return
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):
        if self._mode:
            self._mode = None
            e.accept()
            self.on_release(self.pid)
            return
        super().mouseReleaseEvent(e)
        self.setCursor(Qt.CursorShape.OpenHandCursor)
        self.on_release(self.pid)


class PdfView(QGraphicsView):
    """Continuous multi-page PDF canvas:
    - All pages of the document are stacked vertically in a single scene so the vertical
      scrollbar thumb scales proportionally to the total page count (just like Adobe Reader / Preview).
    - Supports two-finger touchpad/trackpad scrolling (pixelDelta) and mouse wheel scrolling.
    - Ctrl/Cmd + wheel or trackpad pinch zooms smoothly under the cursor."""
    def __init__(self, owner):
        super().__init__()
        self.owner = owner
        self.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)
        self.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        self.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        self.setDragMode(QGraphicsView.DragMode.ScrollHandDrag)
        self._edit_select_mode = False
        self._sel_origin = None
        self._sel_rubber = None
        self.setTransformationAnchor(QGraphicsView.ViewportAnchor.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.ViewportAnchor.AnchorViewCenter)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.grabGesture(Qt.GestureType.PinchGesture)
        self.viewport().setAttribute(Qt.WidgetAttribute.WA_AcceptTouchEvents, True)
        self.verticalScrollBar().valueChanged.connect(self._on_scrolled)
        self.horizontalScrollBar().valueChanged.connect(self._on_scrolled)

    def _on_scrolled(self, *_):
        self.owner._on_canvas_scrolled()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.owner._on_view_resized()
    def set_edit_select_mode(self, enabled):
        self._edit_select_mode = bool(enabled)
        if enabled:
            self.setDragMode(QGraphicsView.DragMode.NoDrag)
            self.setCursor(Qt.CursorShape.CrossCursor)
        else:
            self.setDragMode(QGraphicsView.DragMode.ScrollHandDrag)
            self.unsetCursor()
            if self._sel_rubber is not None and self._sel_rubber.scene():
                self._sel_rubber.scene().removeItem(self._sel_rubber)
            self._sel_rubber = None
            self._sel_origin = None

    def mousePressEvent(self, e):
        if self._edit_select_mode and e.button() == Qt.MouseButton.LeftButton:
            self._sel_origin = self.mapToScene(e.pos())
            if self._sel_rubber is not None and self._sel_rubber.scene():
                self._sel_rubber.scene().removeItem(self._sel_rubber)
            self._sel_rubber = QGraphicsRectItem(QRectF(self._sel_origin, self._sel_origin))
            self._sel_rubber.setPen(QPen(QColor("#007AFF"), 1.5, Qt.PenStyle.DashLine))
            self._sel_rubber.setBrush(QColor(0, 122, 255, 40))
            self._sel_rubber.setZValue(50)
            self.scene().addItem(self._sel_rubber)
            e.accept()
            return
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        if self._edit_select_mode and self._sel_origin is not None and self._sel_rubber is not None:
            cur = self.mapToScene(e.pos())
            self._sel_rubber.setRect(QRectF(self._sel_origin, cur).normalized())
            e.accept()
            return
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):
        if self._edit_select_mode and self._sel_origin is not None and e.button() == Qt.MouseButton.LeftButton:
            cur = self.mapToScene(e.pos())
            rect = QRectF(self._sel_origin, cur).normalized()
            self.set_edit_select_mode(False)
            self.owner._on_edit_area_selected(rect)
            e.accept()
            return
        super().mouseReleaseEvent(e)


    def wheelEvent(self, e):
        # 1. Pinch / Ctrl+Wheel zoom
        if e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            d = e.angleDelta().y() or e.pixelDelta().y()
            if d:
                self.owner.zoom_by(1.15 if d > 0 else 1 / 1.15)
            e.accept()
            return

        # 2. Two-finger touchpad / trackpad smooth scrolling (pixelDelta) or mouse wheel (angleDelta)
        px = e.pixelDelta()
        ang = e.angleDelta()
        dy = px.y() if not px.isNull() else ang.y()
        dx = px.x() if not px.isNull() else ang.x()

        vsb = self.verticalScrollBar()
        hsb = self.horizontalScrollBar()

        if dx and hsb.maximum() > hsb.minimum():
            hsb.setValue(hsb.value() - int(dx))
        if dy and vsb.maximum() > vsb.minimum():
            vsb.setValue(vsb.value() - int(dy))
        if dx or dy:
            e.accept()
            return

        super().wheelEvent(e)

    def event(self, e):
        if e.type() == QEvent.Type.Gesture:
            g = e.gesture(Qt.GestureType.PinchGesture)
            if g and g.scaleFactor() > 0:
                self.owner.zoom_by(g.scaleFactor())
                e.accept()
                return True
        return super().event(e)


class TaskWorker(QThread):
    """Runs a slow document job off the interface thread."""
    done = Signal(object)
    failed = Signal(str)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn

    def run(self):
        try:
            self.done.emit(self.fn())
        except pdf_tools.ToolError as ex:
            self.failed.emit(str(ex))
        except Exception as ex:
            self.failed.emit(f"{type(ex).__name__}: {ex}")


CONVERT_TO = []
CONVERT_FROM = [("PDF to WORD (Editable Tables & Text)", "word", "f_doc", "#007AFF"),
                ("PDF to POWERPOINT (Editable Slides)", "ppt", "f_ppt", "#FF3B30"),
                ("PDF to EXCEL (Tables & Text)", "xls", "f_xls", "#34C759"),
                ("PDF to PLAIN TEXT (.txt)", "txt", "f_txt", "#5856D6"),
                ("PDF to JPG", "jpg", "f_img", "#FF9500"),
                ("PDF to PDF/A", "pdfa", "f_pdfa", "#AF52DE")]


class ConvertPopup(QFrame):
    """The two-column 'CONVERT PDF' drop-down (convert to PDF / convert from PDF)."""
    def __init__(self, owner, on_closed):
        super().__init__(owner, Qt.WindowType.Popup)
        self.setObjectName("convertPopup")
        self._on_closed = on_closed
        row = QHBoxLayout(self)
        row.setContentsMargins(22, 18, 28, 18)
        row.setSpacing(36)
        for title, items, to_pdf, cb in (
            ("CONVERT FROM PDF", CONVERT_FROM, False, owner.convert_from_pdf),
        ):
            col = QVBoxLayout()
            col.setSpacing(6)
            h = QLabel(title)
            h.setObjectName("convHead")
            col.addWidget(h)
            col.addSpacing(6)
            for label, kind, letter, colour in items:
                b = QPushButton("  " + label)
                b.setObjectName("convItem")
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.setIcon(conv_icon(letter, colour))
                b.setIconSize(QSize(34, 34))
                b.clicked.connect(lambda _=False, k=kind, cb=cb: (self.close(), cb(k)))
                col.addWidget(b)
            col.addStretch(1)
            row.addLayout(col)

    def hideEvent(self, e):
        super().hideEvent(e)
        self._on_closed()


# ------------------------------------------------ Lean Visual Merge Dialog ----
class DraggableMergeCard(QFrame):
    """Compact PDF card that can be held and dragged to any position (1st, 2nd, 3rd, ...)."""
    def __init__(self, info, index, total, on_move_step, on_remove, on_drag_start, on_drag_move, on_drag_end):
        super().__init__()
        self.info = info
        self.index = index
        self.on_move_step = on_move_step
        self.on_remove = on_remove
        self.on_drag_start = on_drag_start
        self.on_drag_move = on_drag_move
        self.on_drag_end = on_drag_end
        self._press_pos = None
        self._dragging = False

        self.setObjectName("leanMergeCard")
        self.setFixedSize(176, 224)
        self.setCursor(Qt.CursorShape.OpenHandCursor)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 8, 10, 10)
        lay.setSpacing(5)

        top = QHBoxLayout()
        top.setSpacing(2)
        pos_lbl = QLabel(f"#{index + 1}")
        pos_lbl.setObjectName("leanPosBadge")
        top.addWidget(pos_lbl)

        grip = QLabel("⋮⋮")
        grip.setObjectName("leanGrip")
        grip.setToolTip("Hold and drag to move to any position (1st, 2nd, 3rd…)")
        top.addWidget(grip)
        top.addStretch(1)

        def tiny_btn(glyph, tip, cb, enabled=True):
            b = QPushButton()
            b.setObjectName("leanTinyBtn")
            b.setIcon(make_icon(glyph, CUR["sub"] if enabled else CUR["dis"], 13))
            b.setIconSize(QSize(13, 13))
            b.setFixedSize(20, 20)
            b.setToolTip(tip)
            b.setEnabled(enabled)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, cb=cb: cb())
            return b

        top.addWidget(tiny_btn("left", "Move earlier", lambda: on_move_step(index, -1), index > 0))
        top.addWidget(tiny_btn("right", "Move later", lambda: on_move_step(index, 1), index < total - 1))
        top.addWidget(tiny_btn("close", "Remove", lambda: on_remove(index), True))
        lay.addLayout(top)

        img_lbl = QLabel()
        img_lbl.setObjectName("leanThumb")
        img_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        img_lbl.setPixmap(info["thumb"])
        lay.addWidget(img_lbl, 1)

        name_lbl = QLabel(info["name"])
        name_lbl.setObjectName("leanCardName")
        name_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        name_lbl.setToolTip(info["path"])
        name_lbl.setText(name_lbl.fontMetrics().elidedText(info["name"], Qt.TextElideMode.ElideMiddle, 152))

        meta_lbl = QLabel(f"{info['pages']}p • {info['size_str']}")
        meta_lbl.setObjectName("leanCardMeta")
        meta_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)

        lay.addWidget(name_lbl)
        lay.addWidget(meta_lbl)

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self._press_pos = e.globalPosition().toPoint()
            self._dragging = False
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        if self._press_pos is not None and (e.buttons() & Qt.MouseButton.LeftButton):
            dist = (e.globalPosition().toPoint() - self._press_pos).manhattanLength()
            if not self._dragging and dist >= 6:
                self._dragging = True
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
                self.setProperty("dragging", "true")
                self.style().unpolish(self)
                self.style().polish(self)
                if self.on_drag_start:
                    self.on_drag_start(self.index)
            if self._dragging and self.on_drag_move:
                self.on_drag_move(self.index, e.globalPosition().toPoint())
            e.accept()
            return
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):
        was_drag = self._dragging
        self._press_pos = None
        self._dragging = False
        self.setCursor(Qt.CursorShape.OpenHandCursor)
        self.setProperty("dragging", "false")
        self.style().unpolish(self)
        self.style().polish(self)
        if was_drag and self.on_drag_end:
            self.on_drag_end(e.globalPosition().toPoint())
            e.accept()
            return
        super().mouseReleaseEvent(e)


class MergeDialog(QDialog):
    """Clean, lean Merge PDF dialog:
    - Add PDFs (button or drag & drop)
    - Hold & drag any file card to any position (1st, 2nd, 3rd, ...)
    - Click Merge to merge directly into the main PDF Page View area (no direct save prompt)."""

    def __init__(self, parent, first=None):
        super().__init__(parent)
        self.setWindowTitle("Merge PDF")
        self.resize(740, 520)
        self.setMinimumSize(560, 420)
        self.setAcceptDrops(True)
        self.entries = []
        self._card_widgets = []
        self._drag_from_idx = None
        self._drop_target_idx = None

        t = CUR
        self.setStyleSheet(f"""
            QDialog {{ background:{t['bg']}; }}
            QLabel#leanTitle {{ color:{t['text']}; font-size:17px; font-weight:700; }}
            QLabel#leanSub {{ color:{t['sub']}; font-size:12px; }}
            QScrollArea#leanScroll {{ background:{t['card']}; border:1px solid {t['sep']}; border-radius:14px; }}
            QWidget#leanGridHost {{ background:transparent; }}
            QFrame#leanMergeCard {{
                background:{t['bg']};
                border:1px solid {t['sep']};
                border-radius:12px;
            }}
            QFrame#leanMergeCard:hover {{
                border:1.5px solid {t['accent']};
            }}
            QFrame#leanMergeCard[dragging="true"] {{
                border:2px solid {t['accent']};
                background:{t['hover']};
            }}
            QLabel#leanPosBadge {{
                background:{t['accent']};
                color:#FFFFFF;
                font-size:10px;
                font-weight:700;
                border-radius:6px;
                padding:1px 6px;
            }}
            QLabel#leanGrip {{
                color:{t['sub']};
                font-size:12px;
                font-weight:700;
                padding-left:2px;
            }}
            QPushButton#leanTinyBtn {{
                background:transparent;
                border:0;
                border-radius:5px;
                padding:0px;
                min-width:20px;
            }}
            QPushButton#leanTinyBtn:hover {{ background:{t['hover']}; }}
            QLabel#leanThumb {{
                background:#FFFFFF;
                border:1px solid {t['sep']};
                border-radius:6px;
                padding:4px;
            }}
            QLabel#leanCardName {{ color:{t['text']}; font-size:12px; font-weight:600; }}
            QLabel#leanCardMeta {{ color:{t['sub']}; font-size:11px; }}
            QPushButton#leanAddBtn {{
                background:{t['field']};
                color:{t['text']};
                border:0;
                border-radius:10px;
                padding:8px 14px;
                font-size:13px;
                font-weight:600;
            }}
            QPushButton#leanAddBtn:hover {{ background:{t['sep']}; }}
            QPushButton#leanMergeBtn {{
                background:{t['accent']};
                color:#FFFFFF;
                border:0;
                border-radius:10px;
                padding:9px 22px;
                font-size:13px;
                font-weight:700;
            }}
            QPushButton#leanMergeBtn:hover {{ background:{t['accent_h']}; }}
            QPushButton#leanMergeBtn:disabled {{ background:{t['dis']}; }}
            QPushButton#leanCancelBtn {{
                background:{t['field']};
                color:{t['text']};
                border:0;
                border-radius:10px;
                padding:9px 16px;
                font-size:13px;
                font-weight:600;
            }}
            QPushButton#leanCancelBtn:hover {{ background:{t['sep']}; }}
        """)

        root = QVBoxLayout(self)
        root.setContentsMargins(18, 16, 18, 16)
        root.setSpacing(12)

        hdr = QHBoxLayout()
        title_box = QVBoxLayout()
        title_box.setSpacing(2)
        lbl_t = QLabel("Merge PDF")
        lbl_t.setObjectName("leanTitle")
        self.lbl_sub = QLabel("Hold & drag any file to set order (1st, 2nd, 3rd…) • Opens in PDF View after merge")
        self.lbl_sub.setObjectName("leanSub")
        title_box.addWidget(lbl_t)
        title_box.addWidget(self.lbl_sub)
        hdr.addLayout(title_box, 1)

        add_btn = QPushButton("+ Add PDFs")
        add_btn.setObjectName("leanAddBtn")
        add_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        add_btn.clicked.connect(self.add)
        hdr.addWidget(add_btn)
        root.addLayout(hdr)

        self.scroll = QScrollArea()
        self.scroll.setObjectName("leanScroll")
        self.scroll.setWidgetResizable(True)
        self.grid_host = QWidget()
        self.grid_host.setObjectName("leanGridHost")
        self.grid = QGridLayout(self.grid_host)
        self.grid.setContentsMargins(12, 12, 12, 12)
        self.grid.setSpacing(12)
        self.grid.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.scroll.setWidget(self.grid_host)
        root.addWidget(self.scroll, 1)

        footer = QHBoxLayout()
        footer.setSpacing(10)
        self.count_lbl = QLabel("0 files")
        self.count_lbl.setObjectName("leanSub")
        footer.addWidget(self.count_lbl)
        footer.addStretch(1)

        cancel_btn = QPushButton("Cancel")
        cancel_btn.setObjectName("leanCancelBtn")
        cancel_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        cancel_btn.clicked.connect(self.reject)

        self.merge_btn = QPushButton("Merge")
        self.merge_btn.setObjectName("leanMergeBtn")
        self.merge_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.merge_btn.setEnabled(False)
        self.merge_btn.clicked.connect(self.accept)

        footer.addWidget(cancel_btn)
        footer.addWidget(self.merge_btn)
        root.addLayout(footer)

        if first:
            self._add([first])
        else:
            self._rebuild_grid()

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        pdfs = [u.toLocalFile() for u in e.mimeData().urls() if u.toLocalFile().lower().endswith(".pdf")]
        if pdfs:
            self._add(pdfs)

    def _render_thumb(self, path):
        try:
            d = fitz.open(path)
            if d.needs_pass:
                d.authenticate("")
            n_pages = len(d)
            if n_pages > 0:
                pg = d.load_page(0)
                scale = min(115.0 / max(1.0, pg.rect.width), 135.0 / max(1.0, pg.rect.height))
                pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()
                pm = QPixmap.fromImage(img)
            else:
                pm = QPixmap(95, 120)
                pm.fill(QColor("#F3F4F6"))
            d.close()
            return n_pages, pm
        except Exception:
            pm = QPixmap(95, 120)
            pm.fill(QColor("#F3F4F6"))
            return 1, pm

    def _add(self, files):
        for f in files:
            if not f or not os.path.isfile(f):
                continue
            pages, thumb = self._render_thumb(f)
            self.entries.append({
                "path": f,
                "name": Path(f).name,
                "pages": pages,
                "size_str": pdf_tools.human_size(os.path.getsize(f)),
                "thumb": thumb,
            })
        self._rebuild_grid()

    def add(self):
        files, _ = QFileDialog.getOpenFileNames(self, "Add PDF files", "", "PDF documents (*.pdf)")
        self._add(files)

    def _remove_at(self, idx):
        if 0 <= idx < len(self.entries):
            self.entries.pop(idx)
            self._rebuild_grid()

    def _move_step(self, idx, delta):
        nxt = idx + delta
        if 0 <= idx < len(self.entries) and 0 <= nxt < len(self.entries):
            self.entries[idx], self.entries[nxt] = self.entries[nxt], self.entries[idx]
            self._rebuild_grid()

    def _on_drag_start(self, idx):
        self._drag_from_idx = idx
        self._drop_target_idx = idx

    def _on_drag_move(self, _from_idx, global_pt):
        if not self._card_widgets:
            return
        best_i = 0
        best_dist = 10**12
        for i, cw in enumerate(self._card_widgets):
            center = cw.mapToGlobal(cw.rect().center())
            d = (center.x() - global_pt.x()) ** 2 + (center.y() - global_pt.y()) ** 2
            if d < best_dist:
                best_dist = d
                best_i = i
        self._drop_target_idx = best_i
        self.count_lbl.setText(f"{len(self.entries)} files • Move to #{best_i + 1}")

    def _on_drag_end(self, global_pt):
        self._on_drag_move(self._drag_from_idx, global_pt)
        src_i = self._drag_from_idx
        dst_i = self._drop_target_idx
        self._drag_from_idx = None
        self._drop_target_idx = None
        if src_i is not None and dst_i is not None and 0 <= src_i < len(self.entries) and 0 <= dst_i < len(self.entries) and src_i != dst_i:
            item = self.entries.pop(src_i)
            self.entries.insert(dst_i, item)
            self._rebuild_grid()
        else:
            self._update_status()

    def _update_status(self):
        n = len(self.entries)
        total_p = sum(e["pages"] for e in self.entries)
        self.count_lbl.setText(f"{n} file{'s' if n != 1 else ''} • {total_p} page{'s' if total_p != 1 else ''}")
        self.merge_btn.setEnabled(n >= 2)

    def _rebuild_grid(self):
        while self.grid.count():
            item = self.grid.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        self._card_widgets = []
        cols = max(2, (self.scroll.viewport().width() - 24) // 190) if self.scroll.viewport().width() > 200 else 3
        total = len(self.entries)
        for idx, info in enumerate(self.entries):
            cw = DraggableMergeCard(
                info, idx, total,
                on_move_step=self._move_step,
                on_remove=self._remove_at,
                on_drag_start=self._on_drag_start,
                on_drag_move=self._on_drag_move,
                on_drag_end=self._on_drag_end,
            )
            self.grid.addWidget(cw, idx // cols, idx % cols)
            self._card_widgets.append(cw)
        self._update_status()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if hasattr(self, "grid"):
            self._rebuild_grid()

    def paths(self):
        return [e["path"] for e in self.entries]


class TextFormatBar(QFrame):
    """Floating format bar shown at the top of the page view while a text box is selected."""
    def __init__(self, owner):
        super().__init__(owner.view)
        self.setObjectName("textBar")
        self.owner = owner
        self._loading = False
        lay = QHBoxLayout(self)
        lay.setContentsMargins(12, 7, 12, 7)
        lay.setSpacing(8)
        self.font_box = QComboBox()
        self.font_box.addItems(TEXT_FONTS)
        self.size_box = QSpinBox()
        self.size_box.setRange(6, 120)
        self.size_box.setSuffix(" pt")
        self.bold_btn, self.italic_btn = QPushButton("B"), QPushButton("I")
        for b, bold, ital in ((self.bold_btn, True, False), (self.italic_btn, False, True)):
            b.setObjectName("fmtBtn")
            b.setCheckable(True)
            b.setFixedSize(30, 30)
            f = QFont(); f.setBold(bold); f.setItalic(ital); f.setPixelSize(15)
            b.setFont(f)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
        lay.addWidget(self.font_box)
        lay.addWidget(self.size_box)
        lay.addWidget(self.bold_btn)
        lay.addWidget(self.italic_btn)
        for name, hx in TEXT_COLOURS:
            sw = QPushButton()
            sw.setObjectName("fmtSwatch")
            sw.setFixedSize(26, 26)
            sw.setIcon(swatch_icon(hx))
            sw.setIconSize(QSize(20, 20))
            sw.setToolTip(name)
            sw.setCursor(Qt.CursorShape.PointingHandCursor)
            sw.clicked.connect(lambda _=False, c=hx: owner._apply_text_style(color=c))
            lay.addWidget(sw)
        more = QPushButton("…")
        more.setObjectName("fmtBtn")
        more.setFixedSize(30, 30)
        more.setToolTip("Custom colour")
        more.setCursor(Qt.CursorShape.PointingHandCursor)
        more.clicked.connect(self._custom)
        lay.addWidget(more)
        for kind, delta, tip in (("rotl", -90, "Rotate text box left 90°"), ("rotr", 90, "Rotate text box right 90°")):
            rb = QPushButton()
            rb.setObjectName("fmtBtn")
            rb.setFixedSize(30, 30)
            rb.setIcon(make_icon(kind, "#8E8E93", 18))
            rb.setIconSize(QSize(18, 18))
            rb.setToolTip(tip + "  (or drag the round knob above the box)")
            rb.setCursor(Qt.CursorShape.PointingHandCursor)
            rb.clicked.connect(lambda _=False, d=delta: owner._rotate_text(d))
            lay.addWidget(rb)
        self.font_box.currentTextChanged.connect(self._changed)
        self.size_box.valueChanged.connect(self._changed)
        self.bold_btn.toggled.connect(self._changed)
        self.italic_btn.toggled.connect(self._changed)
        self.hide()

    def load(self, rec):
        self._loading = True
        self.font_box.setCurrentText(rec.get("font_family", "Helvetica"))
        self.size_box.setValue(int(round(rec.get("font_size", 14))))
        self.bold_btn.setChecked(bool(rec.get("bold")))
        self.italic_btn.setChecked(bool(rec.get("italic")))
        self._loading = False

    def _changed(self, *_):
        if not self._loading:
            self.owner._apply_text_style(font_family=self.font_box.currentText(), font_size=float(self.size_box.value()),
                                         bold=self.bold_btn.isChecked(), italic=self.italic_btn.isChecked())

    def _custom(self):
        rec = self.owner._selected_text_rec()
        c = QColorDialog.getColor(QColor((rec or {}).get("color", "#111111")), self.owner, "Text colour")
        if c.isValid():
            self.owner._apply_text_style(color=c.name())




class EditPdfDialog(QDialog):
    """Smart PDF Area/Text Editor:
    - Takes a user-selected rectangle (numbers, words, letters, or a whole line) OR lets the user pick a detected block.
    - Inspects exact font family, size, bold/italic flags, text color, AND samples the real background color around the region.
    - Defaults to matching the detected style identically, with full controls to customize font, size, B/I/U, text color, and background color."""
    def __init__(self, parent, page_index, doc, target_rect=None):
        super().__init__(parent)
        self.setWindowTitle(f"Edit PDF — Page {page_index + 1}")
        self.setMinimumWidth(540)
        self.doc = doc
        self.page_index = page_index
        self.target_rect = fitz.Rect(target_rect) if target_rect is not None else None

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)

        hint = QLabel(
            "Selected area detected automatically. Keep the detected style for a seamless match, "
            "or customize font, size, style, text color, and background color below."
        )
        hint.setWordWrap(True)
        lay.addWidget(hint)

        form = QFormLayout()
        form.setSpacing(8)

        page = doc.load_page(page_index)
        self._page = page

        # Sample real background color from pixels around the target rectangle
        def _sample_bg_hex(r):
            try:
                clip = fitz.Rect(r).normalize()
                if clip.is_empty or clip.width < 1 or clip.height < 1:
                    return "#FFFFFF"
                pix = page.get_pixmap(clip=clip + (-3, -3, 3, 3), dpi=72, alpha=False)
                img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                px = img.load()
                w, h = img.size
                border = []
                for x in range(w):
                    border.append(px[x, 0])
                    border.append(px[x, h - 1])
                for y in range(h):
                    border.append(px[0, y])
                    border.append(px[w - 1, y])
                if not border:
                    return "#FFFFFF"
                # Median RGB avoids text strokes touching the border
                rs = sorted(c[0] for c in border)
                gs = sorted(c[1] for c in border)
                bs = sorted(c[2] for c in border)
                mid = len(border) // 2
                return f"#{rs[mid]:02X}{gs[mid]:02X}{bs[mid]:02X}"
            except Exception:
                return "#FFFFFF"

        # Gather matching span/text info inside target_rect (or list all blocks if no rect passed)
        detected_spans = []
        blocks = []
        for b in page.get_text("dict").get("blocks", []):
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                for sp in ln.get("spans", []):
                    t = sp.get("text", "")
                    if not t.strip():
                        continue
                    sp_rect = fitz.Rect(sp.get("bbox", (0, 0, 10, 10)))
                    if self.target_rect is None or sp_rect.intersects(self.target_rect):
                        detected_spans.append((t, sp, sp_rect))
            blk_txt = " ".join(
                sp.get("text", "") for ln in b.get("lines", []) for sp in ln.get("spans", [])
            ).strip()
            if blk_txt:
                sp0 = next(
                    (sp for ln in b.get("lines", []) for sp in ln.get("spans", []) if sp.get("text", "").strip()),
                    {},
                )
                blocks.append((blk_txt[:80], blk_txt, sp0, fitz.Rect(b.get("bbox", (36, 36, 300, 60)))))

        self._blocks = blocks
        self.block_combo = QComboBox()
        if self.target_rect is not None:
            self.block_combo.addItem("Selected area on page")
        for idx, (label, _t, _sp, _bb) in enumerate(blocks):
            self.block_combo.addItem(f"#{idx + 1}: {label}")
        form.addRow("Target:", self.block_combo)

        self.editor = QPlainTextEdit()
        self.editor.setMinimumHeight(88)
        form.addRow("New text:", self.editor)

        self.font_combo = QComboBox()
        self.font_combo.addItems(TEXT_FONTS)
        form.addRow("Font style:", self.font_combo)

        self.size_spin = QSpinBox()
        self.size_spin.setRange(6, 120)
        self.size_spin.setSuffix(" pt")
        self.size_spin.setValue(11)
        form.addRow("Font size:", self.size_spin)

        style_row = QHBoxLayout()
        self.bold_chk = QCheckBox("Bold")
        self.italic_chk = QCheckBox("Italic")
        self.underline_chk = QCheckBox("Underline")
        style_row.addWidget(self.bold_chk)
        style_row.addWidget(self.italic_chk)
        style_row.addWidget(self.underline_chk)
        style_row.addStretch(1)
        form.addRow("Decoration:", style_row)

        self.text_color = "#111111"
        self.bg_color = "#FFFFFF"
        self.fg_btn = QPushButton()
        self.bg_btn = QPushButton()
        self.fg_btn.clicked.connect(self._pick_fg)
        self.bg_btn.clicked.connect(self._pick_bg)
        col_row = QHBoxLayout()
        col_row.addWidget(self.fg_btn)
        col_row.addWidget(self.bg_btn)
        form.addRow("Colours:", col_row)

        self.detected_lbl = QLabel("")
        self.detected_lbl.setWordWrap(True)
        form.addRow("Detected:", self.detected_lbl)

        lay.addLayout(form)

        def _populate_from_span(text_val, sp, rect_val):
            raw_font = str(sp.get("font", "Helvetica"))
            flags = int(sp.get("flags", 0))
            sz = float(sp.get("size", 11.0))
            col_int = int(sp.get("color", 0))
            self.editor.setPlainText(text_val)
            self.size_spin.setValue(max(6, min(120, int(round(sz)))))
            is_bold = bool(flags & 16) or ("bold" in raw_font.lower())
            is_italic = bool(flags & 2) or ("italic" in raw_font.lower()) or ("oblique" in raw_font.lower())
            self.bold_chk.setChecked(is_bold)
            self.italic_chk.setChecked(is_italic)

            # Match closest font name in dropdown
            low = raw_font.lower()
            matched_font = "Helvetica"
            for f_opt in TEXT_FONTS:
                if f_opt.lower() in low or low in f_opt.lower():
                    matched_font = f_opt
                    break
            else:
                if "times" in low:
                    matched_font = "Times-Roman"
                elif "cour" in low:
                    matched_font = "Courier"
                elif "arial" in low:
                    matched_font = "Arial"
                elif "calibri" in low:
                    matched_font = "Calibri"
            self.font_combo.setCurrentText(matched_font)

            self.text_color = f"#{col_int & 0xFFFFFF:06X}"
            self.bg_color = _sample_bg_hex(rect_val)
            self._refresh_color_btns()
            self.detected_lbl.setText(
                f"Font: {raw_font} | Size: {sz:.1f} pt | Text: {self.text_color} | Background: {self.bg_color}"
            )
            self._active_rect = rect_val

        self._active_rect = self.target_rect or (blocks[0][3] if blocks else fitz.Rect(36, 36, 260, 72))

        if self.target_rect is not None and detected_spans:
            joined = " ".join(t.strip() for t, _s, _r in detected_spans).strip()
            union_r = fitz.Rect(self.target_rect)
            _populate_from_span(joined, detected_spans[0][1], union_r)
        elif blocks:
            _populate_from_span(blocks[0][1], blocks[0][2], blocks[0][3])
        else:
            self.bg_color = _sample_bg_hex(self._active_rect)
            self._refresh_color_btns()
            self.detected_lbl.setText(f"No selectable text layer found in area (may be scanned image). Background: {self.bg_color}")

        def _on_combo(idx):
            if self.target_rect is not None:
                if idx == 0:
                    if detected_spans:
                        joined = " ".join(t.strip() for t, _s, _r in detected_spans).strip()
                        _populate_from_span(joined, detected_spans[0][1], fitz.Rect(self.target_rect))
                    return
                idx -= 1
            if 0 <= idx < len(self._blocks):
                _lbl, txt, sp0, bb = self._blocks[idx]
                _populate_from_span(txt, sp0, bb)

        self.block_combo.currentIndexChanged.connect(_on_combo)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Apply Edit")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _refresh_color_btns(self):
        self.fg_btn.setText(f"Text: {self.text_color}")
        self.bg_btn.setText(f"Background: {self.bg_color}")

    def _pick_fg(self):
        c = QColorDialog.getColor(QColor(self.text_color), self, "Text colour")
        if c.isValid():
            c.setAlpha(255)
            self.text_color = c.name(QColor.NameFormat.HexRgb).upper()
            self._refresh_color_btns()

    def _pick_bg(self):
        c = QColorDialog.getColor(QColor(self.bg_color), self, "Background colour")
        if c.isValid():
            c.setAlpha(255)
            self.bg_color = c.name(QColor.NameFormat.HexRgb).upper()
            self._refresh_color_btns()

    def values(self):
        return {
            "bbox": tuple(self._active_rect),
            "text": self.editor.toPlainText(),
            "font": self.font_combo.currentText(),
            "size": float(self.size_spin.value()),
            "bold": self.bold_chk.isChecked(),
            "italic": self.italic_chk.isChecked(),
            "underline": self.underline_chk.isChecked(),
            "fg": self.text_color,
            "bg": self.bg_color,
        }


class SplitDialog(QDialog):
    def __init__(self, parent, pages):
        super().__init__(parent)
        self.setWindowTitle("Split PDF")
        self.setMinimumWidth(430)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 16)
        lay.setSpacing(10)
        lay.addWidget(QLabel(f"This PDF has {pages} page(s). How should it be split?"))
        self.mode = QComboBox()
        self.mode.addItems(["One file per page", "Every N pages", "Custom page ranges"])
        lay.addWidget(self.mode)
        self.every = QSpinBox()
        self.every.setRange(1, max(1, pages))
        self.every.setValue(1)
        self.every.setPrefix("Pages per file: ")
        self.spec = QLineEdit()
        self.spec.setPlaceholderText("e.g. 1-3, 5, 8-10  (each range becomes its own file)")
        lay.addWidget(self.every)
        lay.addWidget(self.spec)
        self.mode.currentIndexChanged.connect(self._sync)
        self._sync()
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Choose folder…")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _sync(self):
        self.every.setVisible(self.mode.currentIndex() == 1)
        self.spec.setVisible(self.mode.currentIndex() == 2)

    def values(self):
        return ["each", "every", "ranges"][self.mode.currentIndex()], self.every.value(), self.spec.text()


class TraceDialog(QDialog):
    def __init__(self, parent, rep, name):
        super().__init__(parent)
        self.setWindowTitle(f"Trace editors - {name}")
        self.resize(720, 640)
        self.rep = rep
        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 14)
        lay.setSpacing(10)
        lay.addWidget(QLabel("Everything the file itself records about who and what created or changed it (as stored on disk)."))
        v = QTextBrowser()
        v.setOpenExternalLinks(False)
        lay.addWidget(v, 1)
        parts = []
        for title, rows in rep:
            parts.append(f"<h3 style='margin:16px 0 4px 0'>{htmllib.escape(title)}</h3><table cellpadding='3' cellspacing='0'>")
            for a, b in rows:
                if a == "" and b == "":
                    continue
                parts.append(f"<tr><td style='color:{CUR['sub']};white-space:nowrap;vertical-align:top'>{htmllib.escape(a)}&nbsp;&nbsp;</td><td>{htmllib.escape(b)}</td></tr>")
            parts.append("</table>")
        parts.append(f"<p style='color:{CUR['sub']};margin-top:18px'>A PDF only records what the programs that edited it chose to store. "
                     "These details can be missing, removed or altered, so treat them as evidence, not proof.</p>")
        v.setHtml("".join(parts))
        row = QHBoxLayout()
        save = QPushButton("Save report…")
        save.clicked.connect(self.save_report)
        close = QPushButton("Close")
        close.clicked.connect(self.accept)
        row.addWidget(save)
        row.addStretch(1)
        row.addWidget(close)
        lay.addLayout(row)

    def save_report(self):
        out, _ = QFileDialog.getSaveFileName(self, "Save report", "trace_report.txt", "Text file (*.txt)")
        if out:
            with open(out, "w", encoding="utf-8") as f:
                f.write(pdf_tools.report_text(self.rep))


class AboutDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"About {APP_NAME}")
        self.setMinimumWidth(440)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 22, 24, 18)
        lay.setSpacing(10)
        icon = QLabel()
        icon.setPixmap(make_logo_icon().pixmap(64, 64))
        icon.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        t = QLabel(f"<div style='font-size:20px;font-weight:600'>{APP_NAME}</div>"
                   f"<div style='color:{CUR['sub']}'>Version {APP_VERSION}</div>")
        t.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        b = QLabel("Offline PDF toolkit: continuous multi-page viewer, place and colour signature images, rotate pages, OCR, visual merge & export, "
                   "split, resize, convert to and from layout-preserved Word/PowerPoint/Excel/Text and trace who edited a file. Runs on Windows and macOS. "
                   "Files are processed locally; the imported signature is held for this session only.<br><br>"
                   "<b>Developed by Bharat Bhushan</b><br><br><b>Important:</b> an inserted signature image is not a certificate-based "
                   "digital signature and does not verify identity.")
        b.setWordWrap(True)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok)
        bb.accepted.connect(self.accept)
        for w in (icon, t, b, bb):
            lay.addWidget(w)


# ------------------------------------------------------------ main window ---
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} | v{APP_VERSION}")
        self.setWindowIcon(make_logo_icon())
        self.resize(1320, 860)
        self.setMinimumSize(760, 520)
        self.setAcceptDrops(True)
        self.pdf_path = None
        self.doc = None
        self.signature_bytes = None
        self.signature_pixmap = None
        self.placements = []
        self.text_items = []
        self.text_style = dict(font_family="Helvetica", font_size=14.0, color="#111111", bold=False, italic=False)
        self.format_bar = None; self._text_edit_snap = None; self._text_edit_fresh = False
        self.undo_stack = []
        self.redo_stack = []
        self.items = {}
        self.next_id = 1
        self.page_index = 0
        self.page_items = {}           # page_idx -> QGraphicsPixmapItem
        self.page_offsets = []         # list of QRectF in continuous scene coordinates
        self.rendered_scales = {}      # page_idx -> float scale currently rasterized
        self.hit_items = []
        self.dirty = False
        self.drag_snapshot = None
        self.repeat_detached = set()
        self.last_query = ""
        self.hits = []
        self.hit_pos = -1
        self.dark = False
        self.pdf_password = ""
        self.ocr_done = False
        self.ocr_worker = None
        self.source_path = None
        self.rotated = False
        self.sig_color = None
        self._tasks = []
        self._tmp = None
        self.convert_popup = None
        self.page_rect = QRectF(0, 0, 595, 842)
        self.icon_defs = []
        self.fit_mode = 'page'
        self._syncing_scroll = False

        self.scene = QGraphicsScene(self)
        self.scene.selectionChanged.connect(self._on_selection_changed)
        self.view = PdfView(self)
        self.view.setScene(self.scene)
        self.rerender_timer = QTimer(self)
        self.rerender_timer.setSingleShot(True)
        self.rerender_timer.timeout.connect(self._refresh_visible_pages)

        self._build_ui()
        self._build_find_bar()
        self.repeat_all.toggled.connect(self._on_repeat_toggled)
        self.apply_theme(False)
        self._set_controls(False)
        QShortcut(QKeySequence.StandardKey.Delete, self, activated=self.delete_selected)
        QShortcut(QKeySequence.StandardKey.Undo, self, activated=self.undo_last)
        QShortcut(QKeySequence("Ctrl+Z"), self, activated=self.undo_last)
        QShortcut(QKeySequence.StandardKey.Redo, self, activated=self.redo_last)
        QShortcut(QKeySequence("Ctrl+Y"), self, activated=self.redo_last)
        QShortcut(QKeySequence("Ctrl+Shift+Z"), self, activated=self.redo_last)
        QShortcut(QKeySequence("Ctrl+G"), self, activated=lambda: self.search_step(1) if self.hits else self.search_pdf())
        QShortcut(QKeySequence("Ctrl+Shift+G"), self, activated=lambda: self.search_step(-1))
        QShortcut(QKeySequence("Ctrl+O"), self, activated=self.open_pdf)
        QShortcut(QKeySequence("Ctrl+S"), self, activated=self.save_pdf)
        QShortcut(QKeySequence("Ctrl+F"), self, activated=self.search_pdf)
        QShortcut(QKeySequence("F3"), self, activated=lambda: self.search_step(1) if self.hits else self.search_pdf())
        QShortcut(QKeySequence("Shift+F3"), self, activated=lambda: self.search_step(-1))
        QShortcut(QKeySequence("PgUp"), self, activated=self.previous_page)
        QShortcut(QKeySequence("PgDown"), self, activated=self.next_page)

    # ---- UI: iOS-style grouped cards (same layout as the supplied mock-up) ----
    def _sep(self, indent=0):
        host = QWidget()
        h = QHBoxLayout(host)
        h.setContentsMargins(indent, 0, 8, 0)
        f = QFrame()
        f.setObjectName("hsep")
        f.setFixedHeight(1)
        h.addWidget(f)
        return host

    def _card(self, widgets, indent=0, margin=4):
        f = QFrame()
        f.setObjectName("card")
        v = QVBoxLayout(f)
        v.setContentsMargins(margin, margin, margin, margin)
        v.setSpacing(0)
        for i, w in enumerate(widgets):
            if i:
                v.addWidget(self._sep(indent))
            v.addWidget(w)
        return f

    def _reg(self, btn, kind, tile=None, size=24, white=False, sub=False):
        self.icon_defs.append((btn, kind, tile, size, white, sub))
        btn.setIconSize(QSize(size, size))

    def _build_ui(self):
        central = QWidget()
        central.setObjectName("central")
        outer = QVBoxLayout(central)
        outer.setContentsMargins(14, 14, 14, 6)
        outer.setSpacing(10)
        body = QHBoxLayout()
        body.setSpacing(14)

        def mk(label, cb, name, tip=None, h=None):
            b = QPushButton(label)
            b.setObjectName(name)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, cb=cb: cb())
            if tip:
                b.setToolTip(tip)
            if h:
                b.setMinimumHeight(h)
            return b

        def row(label, cb, kind, tile, tip=None):
            b = mk("  " + label, cb, "row", tip, 46)
            self._reg(b, kind, tile, 28)
            return b

        # ---- left: file / edit groups + Save
        self.left_panel = QFrame()
        self.left_panel.setObjectName("side")
        self.left_panel.setFixedWidth(232)
        L = QVBoxLayout(self.left_panel)
        L.setContentsMargins(0, 0, 0, 0)
        L.setSpacing(14)
        self.open_btn = row("Open New File", self.open_pdf, "open", "#007AFF", kt("Ctrl+O"))
        self.import_btn = row("Import Image/Sign", self.import_signature, "import", "#5856D6", "Import a PNG or JPEG image (for example your signature)")
        self.add_text_btn = row("Add Text", self.add_text_tool, "text_add", "#0A84FF", "Place a text box on the page, then type directly in it (double-click a text box to edit it again)")
        self.edit_pdf_btn = row("Edit PDF", self.edit_pdf_tool, "pen", "#FF9500", "Edit existing PDF text matching style or custom")
        self.ocr_btn = row("Make Searchable (OCR)", self.make_searchable, "ocr", "#34C759",
                           "Recognise text in scanned pages so the PDF becomes searchable & editable")
        self.delete_btn = row("Delete Selected", self.delete_selected, "trash", "#FF3B30", "Delete key")
        self.undo_btn = row("Undo Last", self.undo_last, "undo", "#8E8E93", kt("Ctrl+Z"))
        self.redo_btn = row("Redo Last", self.redo_last, "redo", "#8E8E93", kt("Ctrl+Y"))
        self.save_btn = mk("Save", self.save_pdf, "primary", kt("Ctrl+S"), 52)
        self._reg(self.save_btn, "save", None, 22, white=True)
        L.addWidget(self._card([self.open_btn, self.import_btn, self.add_text_btn, self.edit_pdf_btn, self.edit_pdf_btn, self.ocr_btn], 52))
        L.addWidget(self._card([self.delete_btn, self.undo_btn, self.redo_btn], 52))
        self.colour_btn = row("Signature Colour", self.show_colour_menu, "palette", "#FF9500", "Change the colour of the selected signature (or of the next one you place)")
        self.trace_btn = row("Trace Editors", self.trace_editors, "eye", "#AF52DE", "Show who created or edited this PDF")
        L.addWidget(self._card([self.colour_btn, self.trace_btn], 52))
        L.addStretch(1)
        L.addWidget(self.save_btn)

        # ---- centre: PDF page view
        self.view_panel = QFrame()
        self.view_panel.setObjectName("viewCard")
        M = QVBoxLayout(self.view_panel)
        M.setContentsMargins(0, 0, 0, 0)
        M.setSpacing(0)
        self.placeholder = QLabel()
        self.placeholder.setAlignment(Qt.AlignmentFlag.AlignCenter)
        M.addWidget(self.placeholder, 1)
        M.addWidget(self.view, 1)
        self.view.hide()
        self.view_panel.installEventFilter(self)

        # ---- right: search, view controls, page navigation, Place Image/Sign
        self.right_panel = QFrame()
        self.right_panel.setObjectName("side")
        self.right_panel.setFixedWidth(188)
        R = QVBoxLayout(self.right_panel)
        R.setContentsMargins(0, 0, 0, 0)
        R.setSpacing(14)
        self.search_btn = mk("  Search", self.search_pdf, "searchBar", kt("Ctrl+F  (F3 / Ctrl+G = next match)"), 40)
        self._reg(self.search_btn, "search", None, 18, sub=True)

        def seg(kind, cb, tip, size=22):
            b = mk("", cb, "seg", tip, 46)
            self._reg(b, kind, None, size)
            return b

        def vline():
            f = QFrame()
            f.setObjectName("vsep")
            f.setFixedWidth(1)
            return f

        def pair(a, b):
            f = QFrame()
            f.setObjectName("card")
            h = QHBoxLayout(f)
            h.setContentsMargins(4, 4, 4, 4)
            h.setSpacing(0)
            h.addWidget(a, 1)
            h.addWidget(vline())
            h.addWidget(b, 1)
            return f

        self.zoom_in_btn = seg("plus", lambda: self.zoom_by(1.15), "Zoom in")
        self.zoom_out_btn = seg("minus", lambda: self.zoom_by(1 / 1.15), "Zoom out")
        self.fit_width_btn = seg("fitw", self.fit_width, "Fit to width")
        self.fit_page_btn = seg("fitp", self.fit_page, "Fit to page")
        self.page_up_btn = seg("up", self.previous_page, "Page up (PgUp)")
        self.page_down_btn = seg("down", self.next_page, "Page down (PgDn)")
        self.page_number = QSpinBox()
        self.page_number.setObjectName("pageBox")
        self.page_number.setRange(1, 1)
        self.page_number.setMinimumHeight(40)
        self.page_number.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.page_number.setButtonSymbols(QSpinBox.ButtonSymbols.NoButtons)
        self.page_number.setToolTip("Current page number - type a number to jump")
        self.page_number.editingFinished.connect(lambda: self.go_to_page(self.page_number.value()))
        pager = self._card([self.page_up_btn, self.page_number, self.page_down_btn])
        self.place_btn = mk("Place Image/Sign", self.add_signature, "primary", None, 52)
        self._reg(self.place_btn, "pen", None, 20, white=True)
        R.addWidget(self.search_btn)
        R.addWidget(pair(self.zoom_in_btn, self.zoom_out_btn))
        R.addWidget(pair(self.fit_width_btn, self.fit_page_btn))
        R.addWidget(pager)
        self.rot_left_btn = seg("rotl", lambda: self.rotate_pages(-90, bool(QApplication.keyboardModifiers() & Qt.KeyboardModifier.ShiftModifier)), "Rotate this page left (90°)  -  Shift+click = all pages")
        self.rot_right_btn = seg("rotr", lambda: self.rotate_pages(90, bool(QApplication.keyboardModifiers() & Qt.KeyboardModifier.ShiftModifier)), "Rotate this page right (90°)  -  Shift+click = all pages")
        R.addWidget(pair(self.rot_left_btn, self.rot_right_btn))
        R.addStretch(1)
        R.addWidget(self.place_btn)

        body.addWidget(self.left_panel)
        body.addWidget(self.view_panel, 1)
        body.addWidget(self.right_panel)
        outer.addLayout(self._build_navbar())
        outer.addLayout(body, 1)

        # ---- bottom row: switches
        bottom = QHBoxLayout()
        bottom.setContentsMargins(6, 0, 6, 0)
        self.repeat_all = SwitchCheck("Place first-page image/sign(s) to all pages")
        self.dark_switch = SwitchCheck("Dark mode")
        self.dark_switch.toggled.connect(lambda on: self.apply_theme(on))
        about = mk("About", lambda: AboutDialog(self).exec(), "link")
        bottom.addWidget(self.repeat_all)
        bottom.addStretch()
        bottom.addWidget(self.dark_switch)
        bottom.addSpacing(8)
        bottom.addWidget(about)
        outer.addLayout(bottom)
        self.setCentralWidget(central)
        self.setStatusBar(QStatusBar())
        self.statusBar().showMessage("Open New File → Import Image/Sign → Place Image/Sign → drag into position → Save (continuous multi-page scroll enabled)")

    def apply_theme(self, dark):
        self.dark = dark
        CUR.update(THEMES[dark])
        t = CUR
        with QSignalBlocker(self.dark_switch):
            self.dark_switch.setChecked(dark)
        self.setStyleSheet(f"""
            QMainWindow, QWidget#central {{ background:{t['bg']}; }}
            QLabel {{ color:{t['text']}; background:transparent; }}
            QFrame#side {{ background:transparent; }}
            QFrame#card {{ background:{t['card']}; border-radius:14px; }}
            QFrame#viewCard {{ background:{t['canvas']}; border-radius:14px; }}
            QFrame#hsep, QFrame#vsep {{ background:{t['sep']}; border:0; }}
            QPushButton {{ font-size:14px; }}
            QPushButton#row {{ background:transparent; color:{t['text']}; border:0; text-align:left;
                               padding:6px 10px; border-radius:10px; }}
            QPushButton#row:hover {{ background:{t['hover']}; }}
            QPushButton#row:pressed {{ background:{t['sep']}; }}
            QPushButton#row:disabled {{ color:{t['dis']}; }}
            QPushButton#seg {{ background:transparent; border:0; border-radius:10px; }}
            QPushButton#seg:hover {{ background:{t['hover']}; }}
            QPushButton#seg:pressed {{ background:{t['sep']}; }}
            QPushButton#primary {{ background:{t['accent']}; color:#FFFFFF; border:0; border-radius:14px;
                                   font-size:15px; font-weight:600; padding:10px 14px; }}
            QPushButton#primary:hover {{ background:{t['accent_h']}; }}
            QPushButton#primary:pressed {{ background:{t['accent_p']}; }}
            QPushButton#primary:disabled {{ background:{t['dis']}; color:#FFFFFF; }}
            QPushButton#searchBar {{ background:{t['field']}; color:{t['sub']}; border:0; border-radius:12px;
                                     text-align:left; padding:0 12px; }}
            QPushButton#searchBar:hover {{ background:{t['sep']}; }}
            QPushButton#searchBar:disabled {{ color:{t['dis']}; }}
            QPushButton#link {{ background:transparent; color:{t['accent']}; border:0; padding:4px 8px; font-size:13px; }}
            QSpinBox#pageBox {{ background:transparent; border:0; color:{t['text']}; font-size:17px; font-weight:600; }}
            QSpinBox#pageBox:disabled {{ color:{t['dis']}; }}
            QStatusBar {{ background:transparent; color:{t['sub']}; }}
            QToolTip {{ background:#2C2C2E; color:#FFFFFF; border:0; padding:5px 8px; }}
            QFrame#findBar {{ background:rgba(44,44,46,244); border:1px solid rgba(255,255,255,28); border-radius:14px; }}
            QFrame#findBar QLineEdit {{ background:transparent; border:0; color:#FFFFFF; font-size:16px; padding:2px; }}
            QFrame#findBar QLabel {{ color:#AEAEB2; font-size:13px; background:transparent; }}
            QFrame#findBar QPushButton {{ background:transparent; border:0; border-radius:8px; padding:0px; }}
            QFrame#findBar QPushButton:hover {{ background:rgba(255,255,255,32); }}
            QFrame#findSep {{ background:rgba(255,255,255,50); border:0; }}
            QPushButton#nav {{ background:transparent; border:0; color:{t['text']}; font-size:13px; font-weight:700; padding:6px 2px; }}
            QPushButton#nav:hover {{ color:{RED}; }}
            QFrame#textBar {{ background:{t['card']}; border:1px solid {t['sep']}; border-radius:12px; }}
            QFrame#textBar QComboBox, QFrame#textBar QSpinBox {{ background:{t['field']}; color:{t['text']}; border:0; border-radius:8px; padding:4px 8px; min-height:22px; }}
            QPushButton#fmtBtn {{ background:{t['field']}; color:{t['text']}; border:0; border-radius:8px; padding:0px; }}
            QPushButton#fmtBtn:hover {{ background:{t['hover']}; }}
            QPushButton#fmtBtn:checked {{ background:{t['accent']}; color:#FFFFFF; }}
            QPushButton#fmtSwatch {{ background:transparent; border:0; border-radius:13px; padding:0px; }}
            QPushButton#fmtSwatch:hover {{ background:{t['hover']}; }}
            QFrame#convertPopup {{ background:{t['card']}; border:1px solid {t['sep']}; border-radius:14px; }}
            QLabel#convHead {{ color:{t['sub']}; font-size:13px; font-weight:700; }}
            QPushButton#convItem {{ text-align:left; background:transparent; border:0; color:{t['text']}; font-size:14px; font-weight:700; padding:6px 10px; border-radius:10px; min-width:265px; }}
            QPushButton#convItem:hover {{ background:{t['hover']}; }}
            QMenu {{ background:{t['card']}; color:{t['text']}; border:1px solid {t['sep']}; border-radius:10px; padding:6px; }}
            QMenu::item {{ padding:7px 24px 7px 12px; border-radius:6px; }}
            QMenu::item:selected {{ background:{t['hover']}; color:{t['accent']}; }}
            QMenu::item:disabled {{ color:{t['dis']}; }}
            QMenu::separator {{ height:1px; background:{t['sep']}; margin:5px 8px; }}
            QListWidget, QTextBrowser {{ background:{t['field']}; color:{t['text']}; border:0; border-radius:8px; padding:4px; }}
            QComboBox, QDialog QSpinBox {{ background:{t['field']}; color:{t['text']}; border:0; border-radius:8px; padding:6px 8px; }}
            QDialog, QMessageBox, QProgressDialog, QInputDialog {{ background:{t['card']}; }}
            QDialog QLabel, QMessageBox QLabel, QProgressDialog QLabel {{ color:{t['text']}; }}
            QDialog QPushButton, QMessageBox QPushButton, QProgressDialog QPushButton {{
                background:{t['field']}; color:{t['accent']}; border:0; border-radius:10px;
                padding:7px 18px; min-width:70px; font-weight:600; }}
            QDialog QPushButton:hover, QMessageBox QPushButton:hover {{ background:{t['sep']}; }}
            QLineEdit {{ background:{t['field']}; color:{t['text']}; border:0; border-radius:8px; padding:6px 8px; }}
            QProgressBar {{ background:{t['field']}; border:0; border-radius:5px; max-height:10px; text-align:center; color:transparent; }}
            QProgressBar::chunk {{ background:{t['accent']}; border-radius:5px; }}
            QScrollBar:vertical {{ background:transparent; width:10px; margin:6px 3px 6px 0; }}
            QScrollBar::handle:vertical {{ background:rgba(142,142,147,0.55); border-radius:5px; min-height:24px; }}
            QScrollBar::handle:vertical:hover {{ background:rgba(142,142,147,0.85); }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical, QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background:none; height:0; }}
            QScrollBar:horizontal {{ background:transparent; height:10px; margin:0 6px 3px 6px; }}
            QScrollBar::handle:horizontal {{ background:rgba(142,142,147,0.55); border-radius:5px; min-width:24px; }}
            QScrollBar::handle:horizontal:hover {{ background:rgba(142,142,147,0.85); }}
            QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal, QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background:none; width:0; }}
        """)
        for btn, kind, tile, size, white, sub in self.icon_defs:
            color = "#FFFFFF" if (white or tile) else (t["sub"] if sub else t["accent"])
            btn.setIcon(make_icon(kind, color, size, tile))
        self.view.setBackgroundBrush(QColor(t["canvas"]))
        self.placeholder.setText(f"<div style='font-size:30px;font-weight:600;color:{t['text']}'>PDF Page View</div>"
                                 f"<div style='font-size:14px;color:{t['sub']}'>Open New File to begin</div>")
        self.repeat_all.update()
        self.dark_switch.update()
        if self.doc:
            self.render_page(keep_view=True)

    def _set_controls(self, on):
        for w in (self.repeat_all, self.page_number, self.ocr_btn, self.place_btn, self.search_btn,
                  self.fit_width_btn, self.fit_page_btn, self.zoom_in_btn, self.zoom_out_btn,
                  self.delete_btn, self.undo_btn, self.redo_btn, self.save_btn, self.page_up_btn, self.page_down_btn, self.add_text_btn, self.edit_pdf_btn,
                  self.rot_left_btn, self.rot_right_btn, self.colour_btn):
            w.setEnabled(on)

    # ---- OCR: make scanned PDFs searchable ----
    def _offer_ocr_if_scanned(self):
        if not self.doc or not ocr_engine.ocr_available():
            return
        scanned = ocr_engine.scanned_pages(self.doc)
        if not scanned:
            return
        r = QMessageBox.question(self, "Scanned PDF detected",
            f"{len(scanned)} of {len(self.doc)} page(s) are scanned images without searchable text.\n\n"
            f"Run OCR on all {len(self.doc)} page(s) now so the whole PDF can be searched and converted with tables preserved? "
            "(Runs offline on this computer.)")
        if r == QMessageBox.StandardButton.Yes:
            self._run_ocr(ocr_engine.all_pages(self.doc))

    def make_searchable(self, *_):
        if not self.doc:
            return
        if not ocr_engine.ocr_available():
            QMessageBox.warning(self, APP_NAME, "The OCR component is not installed.\n\n"
                                "Run:  pip install rapidocr-onnxruntime   (or rebuild with build_windows.bat / build_macos.sh)")
            return
        self._run_ocr(ocr_engine.all_pages(self.doc))      # always every page of the PDF

    def _run_ocr(self, pages):
        if self.ocr_worker and self.ocr_worker.isRunning():
            return
        dlg = QProgressDialog(f"Recognising text on all {len(pages)} page(s)…", "Cancel", 0, len(pages), self)
        dlg.setWindowTitle("OCR")
        dlg.setWindowModality(Qt.WindowModality.WindowModal)
        dlg.setMinimumDuration(0)
        dlg.setAutoClose(False)
        dlg.setAutoReset(False)
        dlg.setValue(0)
        w = ocr_engine.OcrWorker(self.doc.tobytes(), pages)
        self.ocr_worker = w
        w.progress.connect(lambda n, t: (dlg.setValue(n), dlg.setLabelText(f"Recognising text… page {n} of {t}")))
        dlg.canceled.connect(w.cancel)
        w.finished_ok.connect(lambda res: self._ocr_finished(res, dlg, w.was_cancelled()))
        w.failed.connect(lambda msg: (dlg.close(), QMessageBox.critical(self, APP_NAME, f"OCR failed:\n{msg}")))
        w.start()

    def _ocr_finished(self, results, dlg=None, cancelled=False):
        if dlg:
            dlg.close()
        if cancelled:
            self.statusBar().showMessage("OCR cancelled - no changes made.", 5000)
            return
        lines = pages = 0
        for pi, found in results.items():
            n = ocr_engine.add_invisible_text(self.doc.load_page(pi), found)
            lines += n
            pages += 1 if n else 0
        if lines:
            self.ocr_done = self.dirty = True
            if self.search_input.text().strip():
                self.run_search()
            QMessageBox.information(self, APP_NAME, f"OCR complete: {lines} text line(s) recognised on {pages} page(s).\n\n"
                "The PDF is now searchable (" + kt("Ctrl+F") + ") and ready for table-preserved Word/Excel/PowerPoint/Text export.")
        else:
            QMessageBox.information(self, APP_NAME, "No text could be recognised on the selected pages.")

    # ---- small state helpers ----
    def _has_doc_edits(self):
        return self.ocr_done or self.rotated

    def _edit_summary(self):
        parts = []
        if self.placements:
            parts.append(f"{len(self.placements)} placed image(s)/signature(s)")
        if self.text_items:
            parts.append(f"{len(self.text_items)} added text box(es)")
        if self.rotated:
            parts.append("page rotation")
        if self.ocr_done:
            parts.append("the OCR text layer")
        return ", ".join(parts) or "your changes"

    def _tmpdir(self):
        if not self._tmp or not os.path.isdir(self._tmp):
            self._tmp = tempfile.mkdtemp(prefix="chikoo_")
        return self._tmp

    @staticmethod
    def _pix_for(p):
        return QPixmap.fromImage(QImage.fromData(tint_png(p["png"], p.get("color")), "PNG"))

    # ---- top tools bar: Merge | Split | Resize | Convert ----
    def _build_navbar(self):
        bar = QHBoxLayout()
        bar.setContentsMargins(10, 0, 6, 0)
        bar.setSpacing(30)

        def nav(text, cb):
            b = QPushButton(text)
            b.setObjectName("nav")
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, cb=cb: cb())
            bar.addWidget(b)
            return b

        self.merge_nav = nav("MERGE PDF", self.merge_tool)
        self.split_nav = nav("SPLIT PDF", self.split_tool)
        self.resize_nav = nav("RESIZE PDF", self.resize_tool)
        self.convert_nav = nav("CONVERT PDF  ▾", self.toggle_convert)
        bar.addStretch(1)
        return bar

    def toggle_convert(self):
        if self.convert_popup is None:
            self.convert_popup = ConvertPopup(self, self._convert_closed)
        if self.convert_popup.isVisible():
            self.convert_popup.close()
            return
        self.convert_nav.setText("CONVERT PDF  ▴")
        self.convert_nav.setStyleSheet(f"color:{RED};")
        self.convert_popup.adjustSize()
        self.convert_popup.move(self.convert_nav.mapToGlobal(QPoint(0, self.convert_nav.height() + 4)))
        self.convert_popup.show()

    def _convert_closed(self):
        self.convert_nav.setText("CONVERT PDF  ▾")
        self.convert_nav.setStyleSheet("")

    # ---- shared plumbing for the document tools ----
    def run_task(self, title, fn, on_done):
        dlg = QProgressDialog(title + "…", "", 0, 0, self)
        dlg.setCancelButton(None)
        dlg.setWindowTitle(APP_NAME)
        dlg.setWindowModality(Qt.WindowModality.WindowModal)
        dlg.setMinimumDuration(0)
        dlg.show()
        w = TaskWorker(fn)
        self._tasks.append(w)

        def finish():
            dlg.close()
            if w in self._tasks:
                self._tasks.remove(w)

        w.done.connect(lambda res: (finish(), on_done(res)))
        w.failed.connect(lambda msg: (finish(), QMessageBox.critical(self, APP_NAME, msg)))
        w.start()

    def _unlock(self, path):
        try:
            d = fitz.open(path)
            if not d.needs_pass:
                d.close()
                return ""
            pw, ok = QInputDialog.getText(self, "Password required", f"Password for {Path(path).name}:", QLineEditEcho())
            good = bool(ok) and d.authenticate(pw)
            d.close()
            if not good:
                QMessageBox.warning(self, APP_NAME, "The PDF could not be unlocked.")
                return None
            return pw
        except Exception as ex:
            QMessageBox.critical(self, APP_NAME, f"Could not open the PDF:\n{ex}")
            return None

    def _tool_source(self):
        """The PDF a tool should work on: the open document exactly as it looks now, else a file the user picks.
        Returns (path, password, display_path) or (None, '', None) when cancelled."""
        if self.doc:
            pw = self.pdf_password if self.doc.is_encrypted else ""
            disp = Path(self.source_path or self.pdf_path)
            if self.placements or self.text_items or self._has_doc_edits() or self.doc.is_encrypted:
                tmp = os.path.join(self._tmpdir(), f"current_{len(os.listdir(self._tmpdir()))}.pdf")
                try:
                    self.export(tmp, log=False)
                except Exception as ex:
                    QMessageBox.critical(self, APP_NAME, f"Could not prepare the document:\n{ex}")
                    return None, "", None
                return tmp, pw, disp
            return self.pdf_path, pw, disp
        path, _ = QFileDialog.getOpenFileName(self, "Choose a PDF", "", "PDF documents (*.pdf)")
        if not path:
            return None, "", None
        pw = self._unlock(path)
        return (None, "", None) if pw is None else (path, pw, Path(path))

    def _ask_save(self, title, default, avoid=(), filt="PDF documents (*.pdf)", ext=".pdf"):
        out, _ = QFileDialog.getSaveFileName(self, title, default, filt)
        if not out:
            return None
        if not out.lower().endswith(ext):
            out += ext
        rp = Path(out).resolve()
        if any(a and Path(a).resolve() == rp for a in avoid):
            QMessageBox.warning(self, APP_NAME, "Choose a different file name; the original is never overwritten.")
            return None
        return out

    def _done_pdf(self, out, text):
        if QMessageBox.question(self, APP_NAME, f"{text}:\n{out}\n\nOpen it now?") == QMessageBox.StandardButton.Yes:
            self.open_pdf(out)

    # ---- Merge / Split / Resize ----
    def merge_tool(self):
        first = self.pdf_path if (self.doc and self.pdf_path and os.path.isfile(self.pdf_path)) else None
        dlg = MergeDialog(self, first=first)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        files = dlg.paths()
        if len(files) < 2:
            QMessageBox.information(self, APP_NAME, "Add at least two PDF files to merge.")
            return

        merged_tmp = os.path.join(self._tmpdir(), f"merged_preview_{len(os.listdir(self._tmpdir()))}.pdf")

        def on_merged(_res):
            self.open_pdf(merged_tmp)
            self.dirty = True
            self.statusBar().showMessage("Merged PDF loaded in view — make any edits or click Save when ready.", 7000)

        self.run_task("Merging PDF files", lambda: pdf_tools.merge_pdfs(files, merged_tmp, auto_ocr=False), on_merged)

    def split_tool(self):
        src, pw, disp = self._tool_source()
        if not src:
            return
        try:
            d = pdf_tools._open(src, pw)
            n = len(d)
            d.close()
        except Exception as ex:
            QMessageBox.critical(self, APP_NAME, str(ex))
            return
        dlg = SplitDialog(self, n)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        mode, every, spec = dlg.values()
        try:
            if mode == "ranges":
                pdf_tools.parse_ranges(spec, n)
        except pdf_tools.ToolError as ex:
            QMessageBox.warning(self, APP_NAME, str(ex))
            return
        downloads = str(Path.home() / "Downloads")
        folder = QFileDialog.getExistingDirectory(self, "Choose a folder for the split files", downloads if os.path.isdir(downloads) else str(disp.parent))
        if not folder:
            return
        self.run_task("Splitting PDF", lambda: pdf_tools.split_pdf(src, folder, mode, every, spec, pw),
                      lambda files: QMessageBox.information(self, APP_NAME, f"Created {len(files)} file(s) in:\n{folder}"))


    def edit_pdf_tool(self):
        if not self.doc:
            return
        self.view.set_edit_select_mode(True)
        self.statusBar().showMessage(
            "Edit PDF active — drag a box around any word, number, letter, or line on the PDF page to edit it (or click once to pick a detected block).",
            9000,
        )

    def _on_edit_area_selected(self, scene_rect):
        if not self.doc:
            return
        page_idx = self._page_at_scene_y(scene_rect.center().y())
        self.page_index = page_idx
        self._sync_page_controls()
        off = self._page_rect_for(page_idx).topLeft()
        local_rect = fitz.Rect(
            scene_rect.left() - off.x(),
            scene_rect.top() - off.y(),
            scene_rect.right() - off.x(),
            scene_rect.bottom() - off.y(),
        ).normalize()
        target_r = local_rect if (local_rect.width > 3 and local_rect.height > 3) else None
        dlg = EditPdfDialog(self, page_idx, self.doc, target_rect=target_r)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            self.statusBar().showMessage("Edit PDF cancelled.", 3000)
            return
        vals = dlg.values()
        self._push_history(include_doc=True)
        page = self.doc.load_page(page_idx)
        rect = fitz.Rect(vals["bbox"]).normalize()
        bg_rgb = _hex_to_rgb01(vals.get("bg"), (1.0, 1.0, 1.0))
        fg_rgb = _hex_to_rgb01(vals.get("fg"), (0.067, 0.067, 0.067))
        fname = pdf_font_name(vals["font"], vals["bold"], vals["italic"])
        fs = float(vals.get("size", 11.0))
        txt_val = str(vals.get("text") or "")

        annot = page.add_redact_annot(rect, fill=bg_rgb)
        annot.set_colors({"stroke": bg_rgb, "fill": bg_rgb})
        annot.update()
        try:
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
        except Exception:
            page.apply_redactions()

        # Draw explicit background fill if needed, then insert colored text
        if txt_val.strip():
            rc = page.insert_textbox(
                rect,
                txt_val,
                fontsize=fs,
                fontname=fname,
                color=fg_rgb,
                overlay=True,
            )
            if rc < 0:
                lines = txt_val.splitlines() or [txt_val]
                step_y = fs * 1.25
                for idx_l, ln in enumerate(lines):
                    if not ln.strip():
                        continue
                    pt = fitz.Point(rect.x0 + 2.0, min(rect.y1 - 2.0, rect.y0 + fs * 0.95 + idx_l * step_y))
                    page.insert_text(pt, ln, fontsize=fs, fontname=fname, color=fg_rgb, overlay=True)

            if vals.get("underline"):
                y_line = min(rect.y1 - 1.0, rect.y0 + fs * 1.15)
                page.draw_line(
                    fitz.Point(rect.x0, y_line),
                    fitz.Point(rect.x1, y_line),
                    color=fg_rgb,
                    width=max(0.6, fs * 0.06),
                )

        # Force export() to serialize modified in-memory self.doc bytes
        self.ocr_done = True
        self.dirty = True
        self.rendered_scales.pop(page_idx, None)
        self.render_page(keep_view=True)
        self.statusBar().showMessage(
            f"PDF area edited (text color {vals.get('fg')}). Click Save to keep your changes.",
            6000,
        )

    def resize_tool(self):
        src, pw, disp = self._tool_source()
        if not src:
            return
        cur_sz = os.path.getsize(src) if os.path.isfile(src) else 0
        items = [
            f"Recommended ({pdf_tools.human_size(cur_sz)} -> ~{pdf_tools.human_size(cur_sz * 0.55)})",
            f"Maximum ({pdf_tools.human_size(cur_sz)} -> ~{pdf_tools.human_size(cur_sz * 0.30)})",
            f"Light ({pdf_tools.human_size(cur_sz)} -> ~{pdf_tools.human_size(cur_sz * 0.85)})",
        ]
        choice, ok = QInputDialog.getItem(self, "Resize PDF", "Size reduction level:", items, 0, False)
        if not ok:
            return
        level = ["recommended", "maximum", "light"][items.index(choice)]
        out = self._ask_save("Save resized PDF", str(disp.with_name(disp.stem + "_resized.pdf")), [disp, src])
        if not out:
            return

        def done(r):
            before, after = r
            pct = 100 * (before - after) / before if before else 0
            msg = (f"Size reduced from {pdf_tools.human_size(before)} to {pdf_tools.human_size(after)} ({pct:.0f}% smaller)."
                   if after < before else f"This PDF was already well optimised ({pdf_tools.human_size(before)} -> {pdf_tools.human_size(after)}).")
            self._done_pdf(out, msg + "\n\nSaved")
        self.run_task("Resizing PDF", lambda: pdf_tools.compress_pdf(src, out, level, pw), done)

    # ---- Convert to / from PDF ----
    def convert_to_pdf(self, kind):
        spec = {"jpg": ("Choose image(s) - they become pages in the order selected", "Images (" + _IMG_PAT + ")"),
                "word": ("Choose a Word document", "Word documents (*.docx *.doc *.rtf *.odt)"),
                "ppt": ("Choose a PowerPoint file", "PowerPoint (*.pptx *.ppt *.odp)"),
                "xls": ("Choose an Excel workbook", "Excel (*.xlsx *.xls *.ods)"),
                "html": ("Choose an HTML file", "HTML (*.html *.htm)")}[kind]
        if kind == "jpg":
            files, _ = QFileDialog.getOpenFileNames(self, spec[0], "", spec[1])
        else:
            f, _ = QFileDialog.getOpenFileName(self, spec[0], "", spec[1])
            files = [f] if f else []
        if not files:
            return
        out = self._ask_save("Save PDF as", str(Path(files[0]).with_suffix(".pdf")))
        if not out:
            return
        fn = (lambda: pdf_tools.images_to_pdf(files, out)) if kind == "jpg" else (lambda: pdf_tools.any_to_pdf(files[0], out))
        self.run_task("Converting to PDF", fn, lambda _r: self._done_pdf(out, "PDF created"))

    def convert_from_pdf(self, kind):
        src, pw, disp = self._tool_source()
        if not src:
            return
        base = disp.parent
        if kind == "jpg":
            folder = QFileDialog.getExistingDirectory(self, "Choose a folder for the JPG pages", str(base))
            if not folder:
                return
            out_dir = os.path.join(folder, disp.stem + "_pages")
            self.run_task("Converting pages to JPG", lambda: pdf_tools.pdf_to_images(src, out_dir, "jpg", 150, pw),
                          lambda files: QMessageBox.information(self, APP_NAME, f"Saved {len(files)} JPG page(s) in:\n{out_dir}"))
            return
        ext, filt, fn, label = {
            "word": (".docx", "Word document (*.docx)", pdf_tools.pdf_to_word, "Converting to editable Word (Tables & OCR)"),
            "ppt":  (".pptx", "PowerPoint (*.pptx)",    pdf_tools.pdf_to_pptx, "Converting to editable PowerPoint (Tables & OCR)"),
            "xls":  (".xlsx", "Excel workbook (*.xlsx)", pdf_tools.pdf_to_excel, "Extracting tables & text to Excel (OCR)"),
            "txt":  (".txt",  "Plain Text (*.txt)",      pdf_tools.pdf_to_text, "Extracting editable Plain Text (OCR)"),
            "pdfa": (".pdf",  "PDF documents (*.pdf)",   pdf_tools.pdf_to_pdfa, "Converting to PDF/A")}[kind]
        out = self._ask_save("Save as", str(base / (disp.stem + ("_PDFA" if kind == "pdfa" else "") + ext)), [disp, src], filt, ext)
        if not out:
            return

        def done(r):
            note = ""
            if kind == "word":
                note = "\n\nConverted with tables, rows, columns, and editable text preserved (including OCR on scanned pages)."
            elif kind == "ppt":
                note = "\n\nEach slide preserves tables as native PowerPoint tables and text as editable text boxes."
            elif kind == "xls" and isinstance(r, tuple):
                note = f"\n\n{r[1]} table(s) extracted into formatted sheets." if r[1] else "\n\nText rows extracted into structured spreadsheet cells."
            elif kind == "txt":
                note = "\n\nClean plain text extracted with table columns preserved."
            elif kind == "pdfa":
                note = "\n\nBest-effort PDF/A conversion with Ghostscript. For strict archival use, validate with a PDF/A checker."
            QMessageBox.information(self, APP_NAME, f"Saved:\n{out}{note}")
        self.run_task(label, lambda: fn(src, out, pw), done)

    # ---- rotate PDF pages ----
    def rotate_pages(self, delta, all_pages=False):
        if not self.doc:
            return
        self._push_history(include_doc=True)
        idxs = range(len(self.doc)) if all_pages else [self.page_index]
        for i in idxs:
            page = self.doc.load_page(i)
            W, H = page.rect.width, page.rect.height
            for q in self.placements:                       # keep placed signatures glued to the same spot of the page
                if q["page"] != i:
                    continue
                cx, cy = q["dx"] + q["dw"] / 2, q["dy"] + q["dh"] / 2
                ncx, ncy = (H - cy, cx) if delta % 360 == 90 else (cy, W - cx)
                dw, dh = q["dh"], q["dw"]
                lw, lh = q["pw"] * q.get("sx", 1.0), q["ph"] * q.get("sy", 1.0)
                q.update(rotation=((q.get("rotation", 0.0) + delta + 180) % 360) - 180, x=ncx - lw / 2, y=ncy - lh / 2,
                         dw=dw, dh=dh, dx=ncx - dw / 2, dy=ncy - dh / 2)
                if q.get("repeat_of"):
                    self.repeat_detached.add((q["repeat_of"], i))
                    q.pop("repeat_of")
            for t in self.text_items:                        # text boxes turn with the page
                if t["page"] != i:
                    continue
                cx, cy = t["x"] + t["box_w"] / 2, t["y"] + t["box_h"] / 2
                ncx, ncy = (H - cy, cx) if delta % 360 == 90 else (cy, W - cx)
                t.update(rotation=((t.get("rotation", 0.0) + delta + 180) % 360) - 180,
                         x=ncx - t["box_w"] / 2, y=ncy - t["box_h"] / 2)
            page.set_rotation((page.rotation + delta) % 360)
        self.rotated = self.dirty = True
        self.render_page(keep_view=True)
        if self.search_input.text().strip():
            self.run_search()
        self.statusBar().showMessage(("All pages" if all_pages else f"Page {self.page_index + 1}") +
                                     f" rotated {'right' if delta > 0 else 'left'}. Rotate the other way to undo. Save to keep it.", 6000)

    # ---- signature colour ----
    def show_colour_menu(self):
        if not self.doc:
            return
        m = QMenu(self)
        for name, col in SIG_COLOURS:
            a = m.addAction(swatch_icon(col), name)
            a.triggered.connect(lambda _=False, c=col: self.set_signature_colour(c))
        m.addSeparator()
        m.addAction("Custom colour…").triggered.connect(lambda _=False: self._custom_colour())
        m.exec(self.colour_btn.mapToGlobal(QPoint(self.colour_btn.width() - 12, 10)))

    def _custom_colour(self):
        c = QColorDialog.getColor(QColor(self.sig_color or "#000000"), self, "Signature colour")
        if c.isValid():
            self.set_signature_colour(c.name())

    def set_signature_colour(self, color):
        self.sig_color = color
        it = self._selected()
        p = next((q for q in self.placements if it and q["id"] == it.pid), None)
        if not p:
            self.statusBar().showMessage("New signatures will use this colour. Click a placed signature first to recolour it.", 6000)
            return
        self._push_history()
        p["color"] = color
        it.setPixmap(self._pix_for(p))
        it.update()
        if p.get("repeat_of"):
            self.repeat_detached.add((p["repeat_of"], p["page"]))
            p.pop("repeat_of")
        elif p["page"] == 0:
            self._sync_repeats()
        self.statusBar().showMessage("Signature colour changed.", 4000)

    # ---- trace the editor(s) of a PDF ----
    def trace_editors(self):
        if self.doc:
            path, pw, disp = self.pdf_path, self.pdf_password, Path(self.source_path or self.pdf_path)
        else:
            path, _ = QFileDialog.getOpenFileName(self, "Choose a PDF to trace", "", "PDF documents (*.pdf)")
            if not path:
                return
            pw = self._unlock(path)
            if pw is None:
                return
            disp = Path(path)
        self.run_task("Tracing editors", lambda: pdf_tools.trace_editors(path, pw), lambda rep: TraceDialog(self, rep, disp.name).exec())

    # ---- history (snapshot based; covers place/delete/move/resize) ----
    def _snap(self, include_doc=False):
        doc_bytes = None
        if include_doc and self.doc is not None:
            try:
                doc_bytes = self.doc.tobytes()
            except Exception:
                doc_bytes = None
        return (
            [dict(p) for p in self.placements],
            [dict(t) for t in self.text_items],
            doc_bytes,
            bool(self.rotated),
            bool(self.ocr_done),
        )

    def _push_history(self, snapshot=None, include_doc=False):
        self.undo_stack.append(snapshot if snapshot is not None else self._snap(include_doc=include_doc))
        del self.undo_stack[:-MAX_HISTORY]
        self.redo_stack.clear()
        self.dirty = True

    def _restore(self, snap):
        if isinstance(snap, tuple) and len(snap) == 5:
            self.placements, self.text_items, doc_bytes, rot_flag, ocr_flag = snap
            if doc_bytes is not None:
                try:
                    if self.doc is not None:
                        self.doc.close()
                    self.doc = fitz.open("pdf", doc_bytes)
                    if self.doc.needs_pass and self.pdf_password:
                        self.doc.authenticate(self.pdf_password)
                    self.rotated = bool(rot_flag)
                    self.ocr_done = bool(ocr_flag)
                except Exception:
                    pass
        elif isinstance(snap, tuple) and len(snap) == 2:
            self.placements, self.text_items = snap
        else:
            self.placements = snap
        self.dirty = True
        self.render_page(keep_view=True)

    def undo_last(self):
        if not self.undo_stack:
            self.statusBar().showMessage("Nothing to undo.", 2500)
            return
        snap = self.undo_stack.pop()
        has_doc = isinstance(snap, tuple) and len(snap) == 5 and snap[2] is not None
        self.redo_stack.append(self._snap(include_doc=has_doc))
        self._restore(snap)
        self.statusBar().showMessage("Undone.", 3000)

    def redo_last(self):
        if not self.redo_stack:
            self.statusBar().showMessage("Nothing to redo.", 2500)
            return
        snap = self.redo_stack.pop()
        has_doc = isinstance(snap, tuple) and len(snap) == 5 and snap[2] is not None
        self.undo_stack.append(self._snap(include_doc=has_doc))
        self._restore(snap)
        self.statusBar().showMessage("Redone.", 3000)

    # ---- file handling ----
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            f = u.toLocalFile()
            if f.lower().endswith(SUPPORTED_EXT):
                self.open_pdf(f)
                return

    def _confirm_discard(self):
        if self.dirty and (self.placements or self.text_items or self._has_doc_edits()):
            r = QMessageBox.question(self, APP_NAME, "You have changes (signatures, page rotation or OCR text) that are not saved. Discard them?",
                                     QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
                                     QMessageBox.StandardButton.Cancel)
            return r == QMessageBox.StandardButton.Discard
        return True

    def open_pdf(self, path=None):
        """Open New File: a PDF, or an image / Word / PowerPoint / Excel / HTML file (converted to PDF first)."""
        if not isinstance(path, str):
            path, _ = QFileDialog.getOpenFileName(self, "Open New File", "", OPEN_FILTER)
        if not path or not self._confirm_discard():
            return
        source = path
        if not path.lower().endswith(".pdf"):
            QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            try:
                path = pdf_tools.any_to_pdf(source, os.path.join(self._tmpdir(), Path(source).stem + ".pdf"))
            except Exception as ex:
                QApplication.restoreOverrideCursor()
                QMessageBox.critical(self, APP_NAME, f"Could not open the file:\n{ex}")
                return
            QApplication.restoreOverrideCursor()
        try:
            doc = fitz.open(path)
            if doc.needs_pass:
                pw, ok = QInputDialog.getText(self, "Password required", "PDF password:",
                                              QLineEditEcho())
                if not ok or not doc.authenticate(pw):
                    doc.close()
                    raise ValueError("Password-protected PDF could not be unlocked.")
                self._pending_pw = pw
            if not len(doc):
                doc.close()
                raise ValueError("The PDF contains no pages.")
        except Exception as ex:
            QMessageBox.critical(self, APP_NAME, f"Could not open the file:\n{ex}")
            return
        if self.doc:
            self.doc.close()
        self.doc, self.pdf_path, self.source_path = doc, path, source
        self.pdf_password = getattr(self, '_pending_pw', '') if doc.is_encrypted else ''
        self._pending_pw = ''
        self.ocr_done = False
        self.rotated = False
        self.placements, self.text_items, self.undo_stack, self.redo_stack = [], [], [], []
        self.next_id, self.page_index, self.dirty = 1, 0, False
        self.repeat_detached = set()
        self._clear_search()
        self.placeholder.hide()
        self.view.show()
        self._set_controls(True)
        self.render_page()
        self.fit_page()
        self.setWindowTitle(f"{Path(source).name} - {APP_NAME} | v{APP_VERSION}")
        self.statusBar().showMessage(f"Opened {Path(source).name} ({len(doc)} pages) — scroll through all pages with touchpad or scrollbar", 5000)
        QTimer.singleShot(250, self._offer_ocr_if_scanned)

    def import_signature(self):
        path, _ = QFileDialog.getOpenFileName(self, "Import Image/Sign", "", "Images (*.png *.jpg *.jpeg)")
        if not path:
            return
        try:
            with Image.open(path) as im:
                rgba = im.convert("RGBA")
            opaque = rgba.getchannel("A").getextrema()[0] == 255
            if opaque:
                r = QMessageBox.question(self, APP_NAME, "This image has a solid background.\n\n"
                    "Make the white background transparent so it does not cover the document text?")
                if r == QMessageBox.StandardButton.Yes:
                    rgba = self._white_to_transparent(rgba)
            bbox = rgba.getchannel("A").point(lambda a: 255 if a > 8 else 0).getbbox()
            if bbox:
                rgba = rgba.crop(bbox)
            buf = io.BytesIO()
            rgba.save(buf, format="PNG")
            self.signature_bytes = buf.getvalue()
            self.signature_pixmap = QPixmap.fromImage(QImage.fromData(self.signature_bytes))
            QMessageBox.information(self, APP_NAME, "Image imported. Click Place Image/Sign to add it to the page.")
        except Exception as ex:
            QMessageBox.critical(self, APP_NAME, f"Could not import image:\n{ex}")

    @staticmethod
    def _white_to_transparent(img):
        px = img.load()
        w, h = img.size
        for y in range(h):
            for x in range(w):
                r, g, b, a = px[x, y]
                dark = 255 - min(r, g, b)             # 0 for white, 255 for black ink
                alpha = 0 if dark < 25 else min(255, int((dark - 25) * 255 / 130))
                px[x, y] = (r, g, b, min(a, alpha))
        return img

    # ---- continuous multi-page rendering & proportional scrollbar ----
    def _page_rect_for(self, idx):
        if 0 <= idx < len(self.page_offsets):
            return self.page_offsets[idx]
        return QRectF(0, 0, 595, 842)

    def _page_at_scene_y(self, sy):
        if not self.page_offsets:
            return 0
        for idx, r in enumerate(self.page_offsets):
            if sy <= r.bottom() + PAGE_GAP * 0.5:
                return idx
        return len(self.page_offsets) - 1

    def render_page(self, keep_view=False):
        """Build the continuous vertical stack of ALL pages in the QGraphicsScene so the
        vertical scrollbar thumb accurately reflects total document length and current position."""
        if not self.doc:
            return
        tr = self.view.transform() if keep_view else None
        hs, vs = self.view.horizontalScrollBar().value(), self.view.verticalScrollBar().value()

        self.scene.clear()
        self.items = {}
        self.hit_items = []
        self.page_items = {}
        self.rendered_scales = {}
        self.page_offsets = []

        # 1. Compute centered vertical layout for all pages
        max_w = max((self.doc.load_page(i).rect.width for i in range(len(self.doc))), default=595.0)
        cur_y = 0.0
        for i in range(len(self.doc)):
            pr = self.doc.load_page(i).rect
            x0 = (max_w - pr.width) * 0.5
            r = QRectF(x0, cur_y, pr.width, pr.height)
            self.page_offsets.append(r)

            # Soft page shadow + crisp white paper backing placeholder for instant scrolling
            for grow, k in ((14, 0.25), (8, 0.4), (4, 0.6), (1.5, 0.8)):
                sh = QGraphicsRectItem(r.adjusted(-grow, -grow + 3, grow, grow + 3))
                sh.setBrush(QColor(0, 0, 0, int(CUR["shadow"] * k)))
                sh.setPen(QPen(Qt.PenStyle.NoPen))
                sh.setZValue(-2)
                sh.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
                self.scene.addItem(sh)

            paper = QGraphicsRectItem(r)
            paper.setBrush(QColor("#FFFFFF"))
            paper.setPen(QPen(QPen(QColor(0, 0, 0, 22), 1.0)))
            paper.setZValue(-1)
            paper.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
            self.scene.addItem(paper)

            cur_y += pr.height + PAGE_GAP

        total_h = max(100.0, cur_y - PAGE_GAP)
        self.scene.setSceneRect(QRectF(-60, -36, max_w + 120, total_h + 72))
        self.page_rect = self._page_rect_for(self.page_index)

        # 2. Add placed signatures on their respective pages
        for p in self.placements:
            self._add_item(p)
        for t_rec in self.text_items:
            self._add_text_graphics_item(t_rec)

        self._sync_page_controls()
        self._draw_hits()

        if tr is not None:
            self.view.setTransform(tr)
            self.view.horizontalScrollBar().setValue(hs)
            self.view.verticalScrollBar().setValue(vs)
        else:
            self.fit_page()

        self._refresh_visible_pages()

    def _sync_page_controls(self):
        if not self.doc:
            return
        self.page_rect = self._page_rect_for(self.page_index)
        with QSignalBlocker(self.page_number):
            self.page_number.setRange(1, len(self.doc))
            self.page_number.setValue(self.page_index + 1)
        self.page_up_btn.setEnabled(self.page_index > 0)
        self.page_down_btn.setEnabled(self.page_index < len(self.doc) - 1)

    def _on_canvas_scrolled(self):
        if not self.doc or self._syncing_scroll or not self.page_offsets:
            return
        vp_center = self.view.viewport().rect().center()
        scene_pt = self.view.mapToScene(vp_center)
        new_idx = self._page_at_scene_y(scene_pt.y())
        if new_idx != self.page_index:
            self.page_index = new_idx
            self._sync_page_controls()
        self.rerender_timer.start(60)

    def _visible_page_indices(self):
        if not self.doc or not self.page_offsets:
            return []
        vis_rect = self.view.mapToScene(self.view.viewport().rect()).boundingRect().adjusted(0, -400, 0, 400)
        out = []
        for idx, r in enumerate(self.page_offsets):
            if r.intersects(vis_rect):
                out.append(idx)
        return out or [self.page_index]

    def _refresh_visible_pages(self):
        """Rasterize currently visible pages (plus a 1-page buffer) at crisp zoom resolution."""
        if not self.doc:
            return
        dpr = self.devicePixelRatioF()
        target_scale = max(1.25, min(self.view.transform().m11() * dpr, 5.0))
        vis = self._visible_page_indices()
        to_render = set(vis)
        if vis:
            to_render.add(max(0, vis[0] - 1))
            to_render.add(min(len(self.doc) - 1, vis[-1] + 1))

        for idx in sorted(to_render):
            page = self.doc.load_page(idx)
            scale = min(target_scale, 6500 / max(1.0, max(page.rect.width, page.rect.height)))
            prev_scale = self.rendered_scales.get(idx)
            if prev_scale is not None and abs(prev_scale - scale) < 0.08:
                continue
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()
            item = self.page_items.get(idx)
            if item is None:
                item = QGraphicsPixmapItem()
                item.setZValue(0)
                item.setTransformationMode(Qt.TransformationMode.SmoothTransformation)
                item.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
                self.scene.addItem(item)
                self.page_items[idx] = item
            r = self._page_rect_for(idx)
            item.setPixmap(QPixmap.fromImage(img))
            item.setScale(1.0 / scale)
            item.setPos(r.topLeft())
            self.rendered_scales[idx] = scale


    # ---- add / edit / sync text boxes on PDF pages ----
    def add_text_tool(self):
        """Puts a text box straight onto the page in view, ready to type into (no dialog)."""
        if not self.doc:
            return
        c = self.view.mapToScene(self.view.viewport().rect().center())
        idx = self._page_at_scene_y(c.y())
        pr = self._page_rect_for(idx)
        st = dict(self.text_style)
        bw = max(160.0, min(260.0, pr.width() * 0.45))
        bh = st["font_size"] * 1.25 + 2 * TEXT_PAD
        x = min(max(8.0, c.x() - pr.left() - bw / 2), max(8.0, pr.width() - bw - 8.0))
        y = min(max(8.0, c.y() - pr.top() - bh / 2), max(8.0, pr.height() - bh - 8.0))
        self._push_history()
        t_rec = dict(id=self.next_id, page=idx, x=x, y=y, box_w=bw, box_h=bh, rotation=0.0, text=TEXT_PLACEHOLDER, **st)
        self.next_id += 1
        self.text_items.append(t_rec)
        self._add_text_graphics_item(t_rec)
        self.scene.clearSelection()
        g_it = self.items.get(t_rec["id"])
        if g_it:
            g_it.setSelected(True)

            def begin():
                try: g_it.start_edit(select_all=True, fresh=True)
                except RuntimeError: pass
            QTimer.singleShot(0, begin)
        self.statusBar().showMessage("Type to replace the sample text • drag the box to move it • drag a blue handle to resize • click outside to finish • Delete removes the box", 9000)

    def _text_edit_started(self, tid, fresh):
        self._text_edit_fresh = bool(fresh)
        self._text_edit_snap = None if fresh else self._snap()

    def _text_edit_ended(self, tid, text):
        rec = next((q for q in self.text_items if q["id"] == tid), None)
        if not rec:
            return
        fresh, snap = self._text_edit_fresh, self._text_edit_snap
        self._text_edit_snap, self._text_edit_fresh = None, False
        if not text.strip():                                     # an emptied box is removed, like in Word
            if fresh and self.undo_stack:
                self.undo_stack.pop()
            elif snap is not None:
                self._push_history(snap)
            self.text_items = [q for q in self.text_items if q["id"] != tid]
            it = self.items.pop(tid, None)
            if it is not None and it.scene():
                it.scene().removeItem(it)
            return
        if text != rec["text"]:
            rec["text"] = text
            if snap is not None:
                self._push_history(snap)
        self._sync_text_placement(tid)

    def _selected_text_item(self):
        try:
            return next((i for i in self.scene.selectedItems() if isinstance(i, TextAnnotationItem)), None)
        except RuntimeError:
            return None

    def _selected_text_rec(self):
        it = self._selected_text_item()
        return next((q for q in self.text_items if it and q["id"] == it.pid), None)

    def _rotate_text(self, delta):
        it, rec = self._selected_text_item(), self._selected_text_rec()
        if not it or not rec:
            return
        self._push_history()
        it.setRotation(((it.rotation() + delta + 180) % 360) - 180)
        it.update()
        self._sync_text_placement(rec["id"])

    def _apply_text_style(self, **changes):
        it, rec = self._selected_text_item(), self._selected_text_rec()
        if not it or not rec:
            return
        self._push_history()
        if it.editing and it.editor:
            rec["text"] = it.editor.toPlainText()
        rec.update(changes)
        self.text_style.update(changes)
        it.apply_style(rec["text"], rec["font_family"], rec["font_size"], rec["color"], rec["bold"], rec["italic"])
        self._sync_text_placement(rec["id"])

    def _refresh_format_bar(self):
        rec = self._selected_text_rec()
        if self.format_bar is None:
            self.format_bar = TextFormatBar(self)
        if rec:
            self.format_bar.load(rec)
            self.format_bar.show()
            self.format_bar.raise_()
            self._place_format_bar()
        else:
            self.format_bar.hide()

    def _place_format_bar(self):
        b = self.format_bar
        if b is not None and b.isVisible():
            b.adjustSize()
            b.move(max(8, (self.view.width() - b.width()) // 2), 10)

    def _add_text_graphics_item(self, t_rec):
        it = TextAnnotationItem(
            t_rec["text"], t_rec["font_family"], t_rec["font_size"], t_rec["color"],
            t_rec["bold"], t_rec["italic"], t_rec["id"],
            self._on_item_press, self._on_text_release, self._text_edit_started, self._text_edit_ended,
        )
        it.box_w = float(t_rec.get("box_w", 220.0))
        it.box_h = float(t_rec.get("box_h", 36.0))
        it.refit(keep_taller=True)
        it.setRotation(float(t_rec.get("rotation", 0.0)))
        off = self._page_rect_for(t_rec["page"]).topLeft()
        it.setPos(QPointF(off.x() + t_rec["x"], off.y() + t_rec["y"]))
        self.scene.addItem(it)
        self.items[t_rec["id"]] = it
        self._sync_text_placement(t_rec["id"])

    def _sync_text_placement(self, tid):
        it = self.items.get(tid)
        t_rec = next((q for q in self.text_items if q["id"] == tid), None)
        if not isinstance(it, TextAnnotationItem) or not t_rec:
            return
        center_scene = it.mapToScene(QPointF(it.box_w * 0.5, it.box_h * 0.5))
        target_page = self._page_at_scene_y(center_scene.y())
        t_rec["page"] = target_page
        off = self._page_rect_for(target_page).topLeft()
        t_rec.update(
            x=it.pos().x() - off.x(),
            y=it.pos().y() - off.y(),
            box_w=it.box_w,
            box_h=it.box_h,
            rotation=it.rotation(),
        )

    def _on_text_release(self, tid):
        before = self.drag_snapshot
        self._sync_text_placement(tid)
        if before is not None and before != self._snap():
            self._push_history(before)
        self.drag_snapshot = None

    def _add_item(self, p):
        pix = self._pix_for(p)
        it = SignatureItem(pix, p["id"], self._on_item_press, self._on_item_release)
        it.sx, it.sy = p.get("sx", 1.0), p.get("sy", 1.0)
        it.setTransformOriginPoint(it.image_rect().center())
        it.setScale(p["w"] / max(1.0, pix.width() * it.sx))
        it.setRotation(p.get("rotation", 0.0))
        pr = self.doc.load_page(p["page"]).rect
        it.min_scale = 5 * 72 / 25.4 / max(1, pix.width())
        it.max_scale = pr.width / max(1, pix.width())
        it.max_dim = max(pr.width, pr.height)
        off = self._page_rect_for(p["page"]).topLeft()
        it.setPos(QPointF(off.x() + p["x"], off.y() + p["y"]))
        self.scene.addItem(it)
        self.items[p["id"]] = it
        self._sync_placement(p["id"])

    def _sync_placement(self, pid):
        it = self.items.get(pid)
        p = next((q for q in self.placements if q["id"] == pid), None)
        if not it or not p:
            return
        # Detect if user dragged the signature onto another page in the continuous canvas
        center_scene = it.mapToScene(it.image_rect().center())
        target_page = self._page_at_scene_y(center_scene.y())
        p["page"] = target_page
        off = self._page_rect_for(target_page).topLeft()
        b = it.mapToScene(it.image_rect()).boundingRect()
        p.update(x=it.pos().x() - off.x(), y=it.pos().y() - off.y(),
                 w=it.pixmap().width() * it.sx * it.scale(),
                 h=it.pixmap().height() * it.sy * it.scale(), sx=it.sx, sy=it.sy, rotation=it.rotation(),
                 dx=b.x() - off.x(), dy=b.y() - off.y(), dw=b.width(), dh=b.height())

    def _on_item_press(self, pid):
        self.drag_snapshot = self._snap()

    def _on_selection_changed(self):
        self._refresh_format_bar()
        try:
            it = self._selected()
        except RuntimeError:
            return
        if it and not isinstance(it, TextAnnotationItem):
            self.statusBar().showMessage(
                "Corner = resize • side handle = pull / push width or height • round knob = rotate (Shift = 15° steps) • drag body to move • Delete removes it", 8000)

    def _on_item_release(self, pid):
        before = self.drag_snapshot
        self._sync_placement(pid)
        if before is not None and before != self._snap():
            self._push_history(before)
            p = next((q for q in self.placements if q["id"] == pid), None)
            if p and p.get("repeat_of"):                       # a copy edited by hand: stop following page 1
                self.repeat_detached.add((p["repeat_of"], p["page"]))
                p.pop("repeat_of")
            elif p and p["page"] == 0:
                self._sync_repeats()
        self.drag_snapshot = None

    def _selected(self):
        return next((i for i in self.scene.selectedItems() if isinstance(i, SignatureItem)), None)

    # ---- placing / editing ----
    def add_signature(self):
        if not self.signature_pixmap:
            QMessageBox.information(self, APP_NAME, "Import a PNG or JPEG image first (Import Image/Sign).")
            return
        self._push_history()
        r = self.doc.load_page(self.page_index).rect
        ratio = self.signature_pixmap.height() / max(1, self.signature_pixmap.width())
        w = min(DEFAULT_WIDTH_MM * 72 / 25.4, r.width)
        h = w * ratio
        p = dict(id=self.next_id, page=self.page_index, x=(r.width - self.signature_pixmap.width()) / 2,
                 y=(r.height - self.signature_pixmap.height()) / 2, w=w, h=h, rotation=0.0, png=self.signature_bytes,
                 sx=1.0, sy=1.0, color=self.sig_color,
                 pw=self.signature_pixmap.width(), ph=self.signature_pixmap.height())
        p.update(dx=p["x"], dy=p["y"], dw=w, dh=h)
        self.next_id += 1
        self.placements.append(p)
        self._add_item(p)
        self.scene.clearSelection()
        self.items[p["id"]].setSelected(True)
        if self.page_index == 0:
            self._sync_repeats()
        msg = "Signature placed - drag to position it."
        if self.repeat_all.isChecked() and self.page_index != 0:
            msg += " (Repeat follows page 1 only - place it on page 1 to copy it to every page.)"
        self.statusBar().showMessage(msg, 6000)

    # ---- repeat first-page signature(s) on all pages ----
    def _sync_repeats(self):
        """While 'repeat' is ticked, every signature on page 1 is mirrored on all other pages at the
        same relative position, size and rotation. Copies edited by hand on another page are left alone."""
        if not self.doc or not self.repeat_all.isChecked():
            return
        first = self.doc.load_page(0).rect
        sources = [p for p in self.placements if p["page"] == 0 and not p.get("repeat_of")]
        src_ids = {p["id"] for p in sources}
        self.placements = [p for p in self.placements if not p.get("repeat_of") or p["repeat_of"] in src_ids]
        for src in sources:
            cx_f = (src["dx"] + src["dw"] / 2) / first.width
            cy_f = (src["dy"] + src["dh"] / 2) / first.height
            pw = src.get("pw") or self.signature_pixmap.width()
            ph = src.get("ph") or self.signature_pixmap.height()
            for idx in range(1, len(self.doc)):
                if (src["id"], idx) in self.repeat_detached:
                    continue
                r = self.doc.load_page(idx).rect
                w = min(src["w"], r.width)
                h = src["h"] * w / src["w"]
                cx, cy = cx_f * r.width, cy_f * r.height
                sx, sy = src.get("sx", 1.0), src.get("sy", 1.0)
                geo = dict(page=idx, w=w, h=h, rotation=src["rotation"], png=src["png"], pw=pw, ph=ph, sx=sx, sy=sy,
                           color=src.get("color"), x=cx - pw * sx / 2, y=cy - ph * sy / 2, repeat_of=src["id"])
                cur = next((q for q in self.placements if q.get("repeat_of") == src["id"] and q["page"] == idx), None)
                if cur is None:
                    cur = dict(id=self.next_id)
                    self.next_id += 1
                    self.placements.append(cur)
                cur.update(geo)
                a = math.radians(src["rotation"])
                cw, sn = abs(math.cos(a)), abs(math.sin(a))
                cur.update(dw=w * cw + h * sn, dh=w * sn + h * cw)
                cur.update(dx=cx - cur["dw"] / 2, dy=cy - cur["dh"] / 2)
        self.render_page(keep_view=True)

    def _on_repeat_toggled(self, on):
        if not self.doc:
            return
        self._push_history()
        if on:
            self.repeat_detached = set()
            self._sync_repeats()
            self.statusBar().showMessage("First-page signature(s) copied to all pages. Edit them on page 1 to update every page.", 7000)
        else:
            self.placements = [p for p in self.placements if not p.get("repeat_of")]
            self.render_page(keep_view=True)
            self.statusBar().showMessage("Repeated copies removed (page-1 signatures kept).", 6000)

    def delete_selected(self):
        sel = next((i for i in self.scene.selectedItems() if isinstance(i, (SignatureItem, TextAnnotationItem))), None)
        if not sel:
            if self.doc:
                self.statusBar().showMessage("Click a placed signature or text box to select it first.", 4000)
            return
        self._push_history()
        if isinstance(sel, TextAnnotationItem):
            self.text_items = [t for t in self.text_items if t["id"] != sel.pid]
        else:
            gone = next((p for p in self.placements if p["id"] == sel.pid), None)
            if gone and gone.get("repeat_of"):
                self.repeat_detached.add((gone["repeat_of"], gone["page"]))
            self.placements = [p for p in self.placements if p["id"] != sel.pid and p.get("repeat_of") != sel.pid]
        self.render_page(keep_view=True)

    # ---- navigation / zoom (smooth scrolling across continuous pages) ----
    def _scroll_to_page(self, idx):
        if not self.doc or not (0 <= idx < len(self.doc)):
            return
        self.page_index = idx
        self._sync_page_controls()
        r = self._page_rect_for(idx)
        self._syncing_scroll = True
        try:
            s = max(1e-6, self.view.transform().m11())
            target_y = r.top() - 14.0 / s
            self.view.centerOn(QPointF(r.center().x(), target_y + self.view.viewport().height() / (2 * s)))
        finally:
            self._syncing_scroll = False
        self._refresh_visible_pages()

    def previous_page(self):
        if self.doc and self.page_index > 0:
            self._scroll_to_page(self.page_index - 1)

    def next_page(self):
        if self.doc and self.page_index < len(self.doc) - 1:
            self._scroll_to_page(self.page_index + 1)

    def go_to_page(self, n):
        if self.doc and 1 <= n <= len(self.doc):
            self._scroll_to_page(n - 1)

    def zoom_by(self, f):
        if not self.doc:
            return
        cur = self.view.transform().m11()
        new = min(8.0, max(0.1, cur * f))
        self.fit_mode = None
        self.view.scale(new / cur, new / cur)
        self._refresh_handles()
        self.rerender_timer.start(140)

    def fit_page(self):
        if not self.doc:
            return
        self.fit_mode = 'page'
        r = self._page_rect_for(self.page_index)
        vp = self.view.viewport()
        s = min(max(1, vp.width() - 36) / max(1.0, r.width()), max(1, vp.height() - 36) / max(1.0, r.height()))
        self._syncing_scroll = True
        try:
            self.view.resetTransform()
            self.view.scale(s, s)
            self.view.centerOn(r.center())
        finally:
            self._syncing_scroll = False
        self._refresh_handles()
        self.rerender_timer.start(40)

    def fit_width(self):
        if not self.doc:
            return
        self.fit_mode = 'width'
        r = self._page_rect_for(self.page_index)
        vp = self.view.viewport()
        s = max(1, vp.width() - 44) / max(1.0, r.width())
        self._syncing_scroll = True
        try:
            self.view.resetTransform()
            self.view.scale(s, s)
            self.view.centerOn(QPointF(r.center().x(), r.top() + vp.height() / (2 * s)))
        finally:
            self._syncing_scroll = False
        self._refresh_handles()
        self.rerender_timer.start(40)

    def _on_view_resized(self):
        self._place_format_bar()
        if getattr(self, 'doc', None) and self.fit_mode and self.view.isVisible():
            QTimer.singleShot(0, lambda: self.fit_page() if self.fit_mode == 'page' else self.fit_width())

    def _refresh_handles(self):
        for it in self.items.values():
            it.refresh_geometry()

    def resizeEvent(self, e):
        super().resizeEvent(e)

    # ---- search: floating find bar (text, n/N counter, previous, next, close) ----
    def _build_find_bar(self):
        bar = QFrame(self.view_panel)
        bar.setObjectName("findBar")
        bar.setFixedSize(404, 48)
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(14, 4, 8, 4)
        lay.setSpacing(4)
        self.search_input = FindEdit(lambda: self.search_step(1), lambda: self.search_step(-1), self.close_find_bar)
        self.search_input.setPlaceholderText("Find in PDF")
        self.search_count = QLabel("")
        self.search_count.setFixedWidth(64)
        self.search_count.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        sep = QFrame()
        sep.setObjectName("findSep")
        sep.setFixedSize(1, 26)
        self.prev_btn = QPushButton()
        self.next_btn = QPushButton()
        self.close_btn = QPushButton()
        for b, kind, tip, cb in ((self.prev_btn, "up", "Previous match (Shift+Enter)", lambda: self.search_step(-1)),
                                 (self.next_btn, "down", "Next match (Enter)", lambda: self.search_step(1)),
                                 (self.close_btn, "x", "Close (Esc)", self.close_find_bar)):
            b.setIcon(make_icon({"up": "up", "down": "down", "x": "close"}[kind], "#EBEBF5", 22))
            b.setIconSize(QSize(22, 22))
            b.setFixedSize(34, 34)
            b.setToolTip(tip)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, cb=cb: cb())
        lay.addWidget(self.search_input, 1)
        lay.addWidget(self.search_count)
        lay.addSpacing(6)
        lay.addWidget(sep)
        lay.addSpacing(4)
        lay.addWidget(self.prev_btn)
        lay.addWidget(self.next_btn)
        lay.addWidget(self.close_btn)
        self.find_bar = bar
        bar.hide()
        self.search_timer = QTimer(self)
        self.search_timer.setSingleShot(True)
        self.search_timer.setInterval(250)
        self.search_timer.timeout.connect(self.run_search)
        self.search_input.textChanged.connect(lambda _t: self.search_timer.start())
        self.view_panel.installEventFilter(self)
        self._place_find_bar()

    def eventFilter(self, obj, ev):
        if obj is self.view_panel and ev.type() in (QEvent.Type.Resize, QEvent.Type.Show):
            bm = QBitmap(self.view_panel.size())
            bm.fill(Qt.GlobalColor.color0)
            mp = QPainter(bm)
            mp.setBrush(Qt.GlobalColor.color1)
            mp.setPen(Qt.PenStyle.NoPen)
            mp.drawRoundedRect(QRectF(0, 0, bm.width(), bm.height()), 14, 14)
            mp.end()
            self.view_panel.setMask(bm)
            self._place_find_bar()
        return super().eventFilter(obj, ev)

    def _place_find_bar(self):
        self.find_bar.move(max(0, self.view_panel.width() - self.find_bar.width() - 18), 14)
        self.find_bar.raise_()

    def search_pdf(self, *_args):
        """Open the find bar (Ctrl+F / Search button)."""
        if not self.doc:
            return
        self._place_find_bar()
        self.find_bar.show()
        self.find_bar.raise_()
        self.search_input.setFocus()
        self.search_input.selectAll()
        if self.search_input.text().strip() and not self.hits:
            self.run_search()

    def close_find_bar(self):
        self.search_timer.stop()
        self.find_bar.hide()
        self.hits, self.hit_pos = [], -1
        self.search_count.setText("")
        self._draw_hits()
        self.view.setFocus()

    @staticmethod
    def _find_phrase_rects_on_page(page, query):
        """Find all matches for a single word OR multi-word phrase (with spaces) on a page,
        including phrases that span across line breaks or multiple whitespace tokens."""
        rects = list(page.search_for(query))
        if rects:
            return rects

        tokens = [t for t in query.split() if t]
        if len(tokens) <= 1:
            return []

        # Token-sequence matching across page words with normalized punctuation/case
        import re as _re
        norm_tokens = [_re.sub(r"[^\w]+", "", tok.lower()) for tok in tokens]
        norm_tokens = [nt for nt in norm_tokens if nt]
        if len(norm_tokens) <= 1:
            return []

        raw_words = page.get_text("words")  # (x0, y0, x1, y1, word, block, line, word_no)
        word_entries = []
        for w in raw_words:
            nw = _re.sub(r"[^\w]+", "", str(w[4]).lower())
            if nw:
                word_entries.append((fitz.Rect(w[0], w[1], w[2], w[3]), nw))

        matched_rects = []
        m_len = len(norm_tokens)
        idx = 0
        while idx <= len(word_entries) - m_len:
            # Check contiguous or near-contiguous token match
            pos = idx
            matched_boxes = []
            ok_match = True
            for target_tok in norm_tokens:
                found_here = False
                # Allow skipping tiny stray punctuation/noise tokens up to 1 step
                for look in range(0, 2):
                    if pos + look >= len(word_entries):
                        break
                    b_rect, b_tok = word_entries[pos + look]
                    if b_tok == target_tok or target_tok in b_tok or b_tok in target_tok:
                        matched_boxes.append(b_rect)
                        pos = pos + look + 1
                        found_here = True
                        break
                if not found_here:
                    ok_match = False
                    break
            if ok_match and matched_boxes:
                # Group matched boxes by line (similar y0) so multi-line phrases highlight cleanly
                lines_groups = []
                for br in matched_boxes:
                    if not lines_groups or abs(br.y0 - lines_groups[-1][0].y0) > max(8.0, br.height * 0.85):
                        lines_groups.append([br])
                    else:
                        lines_groups[-1].append(br)
                for grp in lines_groups:
                    u = fitz.Rect(grp[0])
                    for extra in grp[1:]:
                        u |= extra
                    matched_rects.append(u)
                idx = pos
            else:
                idx += 1

        return matched_rects

    def run_search(self):
        if not self.doc:
            return
        q = " ".join(self.search_input.text().split())
        self.last_query = q
        self.hits = []
        self.hit_pos = -1
        if not q:
            self.search_count.setText("")
            self._draw_hits()
            return
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            for i in range(len(self.doc)):
                page = self.doc.load_page(i)
                rot = page.rotation_matrix
                for r in self._find_phrase_rects_on_page(page, q):
                    self.hits.append((i, (fitz.Rect(r) * rot).normalize()))
                if len(self.hits) >= 5000:
                    break
        finally:
            QApplication.restoreOverrideCursor()
        if not self.hits:
            self.search_count.setStyleSheet("color:#FF453A")
            self.search_count.setText("0/0")
            self._draw_hits()
            if ocr_engine.scanned_pages(self.doc):
                self.statusBar().showMessage("No match. Some pages are scanned images - use “Make Searchable (OCR)” to search them.", 8000)
            return
        self.search_count.setStyleSheet("")
        self.hit_pos = next((n for n, (pg, _r) in enumerate(self.hits) if pg >= self.page_index), 0)
        self._goto_hit()

    def search_step(self, direction):
        if not self.hits:
            return
        self.hit_pos = (self.hit_pos + direction) % len(self.hits)
        self._goto_hit()

    def _goto_hit(self):
        pg, rect = self.hits[self.hit_pos]
        self.search_count.setText(f"{self.hit_pos + 1}/{len(self.hits)}")
        self.page_index = pg
        self._sync_page_controls()
        self._draw_hits()
        off = self._page_rect_for(pg).topLeft()
        self.view.ensureVisible(QRectF(off.x() + rect.x0, off.y() + rect.y0, rect.width, rect.height), 120, 120)
        self._refresh_visible_pages()

    def _clear_search(self):
        self.search_timer.stop()
        self.hits, self.hit_pos, self.last_query = [], -1, ""
        self.search_input.blockSignals(True)
        self.search_input.clear()
        self.search_input.blockSignals(False)
        self.search_count.setText("")
        self.find_bar.hide()

    def _draw_hits(self):
        for h in self.hit_items:
            if h.scene():
                self.scene.removeItem(h)
        self.hit_items = []
        for n, (pg, r) in enumerate(self.hits):
            cur = n == self.hit_pos
            off = self._page_rect_for(pg).topLeft()
            item = QGraphicsRectItem(QRectF(off.x() + r.x0, off.y() + r.y0, r.width, r.height))
            item.setBrush(QColor(255, 149, 0, 120) if cur else QColor(255, 204, 0, 95))
            item.setPen(QPen(Qt.PenStyle.NoPen))
            item.setZValue(5)
            item.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
            self.scene.addItem(item)
            self.hit_items.append(item)

    # ---- save ----
    @staticmethod
    def _rotated_png(png, angle_deg, sx=1.0, sy=1.0, color=None):
        im = Image.open(io.BytesIO(tint_png(png, color))).convert("RGBA")
        if abs(sx - 1) > 1e-3 or abs(sy - 1) > 1e-3:                       # pulled / pushed width and height
            im = im.resize((max(1, round(im.width * sx)), max(1, round(im.height * sy))), Image.Resampling.LANCZOS)
        if abs(angle_deg) > 0.001:
            im = im.rotate(-angle_deg, resample=Image.Resampling.BICUBIC, expand=True)
        out = io.BytesIO()
        im.save(out, format="PNG")
        return out.getvalue()

    def save_pdf(self):
        if not self.doc:
            QMessageBox.information(self, APP_NAME, "Open a PDF first.")
            return
        if not self.placements and not self.text_items and not self._has_doc_edits():
            QMessageBox.information(self, APP_NAME, "Nothing to save yet. Place a signature, rotate a page or run OCR first.")
            return
        if QMessageBox.question(self, "Confirm save",
                "Save a new PDF with " + self._edit_summary() + "?\n\nThe original file stays unchanged. "
                "Confirm that all placements and approval authority are correct.",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Save:
            return
        src = Path(self.source_path or self.pdf_path)
        default = str(src.with_name(src.stem + "_edited.pdf"))
        out, _ = QFileDialog.getSaveFileName(self, "Save", default, "PDF documents (*.pdf)")
        if not out:
            return
        if not out.lower().endswith(".pdf"):
            out += ".pdf"
        if Path(out).resolve() in (Path(self.pdf_path).resolve(), src.resolve()):
            QMessageBox.warning(self, APP_NAME, "Choose a different filename; the original is never overwritten.")
            return
        try:
            self.export(out)
            self.dirty = False
            QMessageBox.information(self, APP_NAME, f"Saved:\n{out}")
        except Exception as ex:
            QMessageBox.critical(self, APP_NAME, f"Could not save:\n{ex}")

    def export(self, out_path, log=True):
        output = fitz.open("pdf", self.doc.tobytes()) if (self._has_doc_edits() or self.doc.is_encrypted) else fitz.open(self.pdf_path)
        if output.needs_pass:
            output.authenticate(self.pdf_password)
        for p in self.placements:
            page = output.load_page(p["page"])
            rect = fitz.Rect(p["dx"], p["dy"], p["dx"] + p["dw"], p["dy"] + p["dh"])
            png = self._rotated_png(p["png"], p["rotation"], p.get("sx", 1.0), p.get("sy", 1.0), p.get("color"))
            if page.rotation:                       # page displayed rotated: convert back
                rect = rect * page.derotation_matrix
                rect.normalize()
                im = Image.open(io.BytesIO(png)).rotate(page.rotation, expand=True)
                buf = io.BytesIO()
                im.save(buf, format="PNG")
                png = buf.getvalue()
            page.insert_image(rect, stream=png, overlay=True, keep_proportion=False)
        for t_rec in self.text_items:
            page = output.load_page(t_rec["page"])
            color_rgb = tuple(QColor(t_rec["color"]).getRgbF()[:3])
            fontname = pdf_font_name(t_rec.get("font_family"), t_rec.get("bold"), t_rec.get("italic"))
            fs = float(t_rec.get("font_size", 14.0))
            x0, y0 = float(t_rec["x"]), float(t_rec["y"])
            bw = float(t_rec.get("box_w", 185.0))
            bh = float(t_rec.get("box_h", 30.0))
            theta = float(t_rec.get("rotation", 0.0))                   # clockwise, about the centre of the box
            pivot = fitz.Point(x0 + bw / 2, y0 + bh / 2)
            if page.rotation:
                pivot = pivot * page.derotation_matrix
            morph = (pivot, fitz.Matrix(morph_sign() * theta)) if abs(theta) > 0.05 else None
            lines = wrap_text(t_rec.get("text") or "", fontname, fs, max(20.0, bw - 2 * TEXT_PAD))
            step_y = fs * 1.25
            for idx_l, ln in enumerate(lines):
                if not ln.strip():
                    continue
                pt = fitz.Point(x0 + TEXT_PAD, y0 + TEXT_PAD + fs * 0.95 + idx_l * step_y)
                if page.rotation:
                    pt = pt * page.derotation_matrix
                page.insert_text(pt, ln, fontsize=fs, fontname=fontname, color=color_rgb, rotate=page.rotation, morph=morph)

        if log:
            pdf_tools.log_edit(output, "Saved with " + self._edit_summary())
        output.save(out_path, garbage=4, deflate=True)
        output.close()

    def closeEvent(self, e):
        if not self._confirm_discard():
            e.ignore()
            return
        if self.ocr_worker and self.ocr_worker.isRunning():
            self.ocr_worker.cancel()
            self.ocr_worker.wait(5000)
        if self.doc:
            self.doc.close()
        if self._tmp:
            shutil.rmtree(self._tmp, ignore_errors=True)
        e.accept()


def QLineEditEcho():
    from PySide6.QtWidgets import QLineEdit
    return QLineEdit.EchoMode.Password


class SopApplication(QApplication):
    """On macOS a PDF opened via Finder / 'Open With' / the Dock arrives as a FileOpen event, not argv."""
    window = None

    def event(self, e):
        if e.type() == QEvent.Type.FileOpen and self.window is not None:
            f = e.file()
            if f.lower().endswith(SUPPORTED_EXT):
                self.window.open_pdf(f)
            return True
        return super().event(e)


def main():
    if sys.platform.startswith("win"):            # own taskbar identity, so the Chikoo icon shows instead of Python's
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("MML3.ChikooPDFTool")
        except Exception:
            pass
    app = SopApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setWindowIcon(make_logo_icon())
    f = QFont()
    f.setFamilies(FONT_FAMILIES)
    f.setPointSize(10)
    app.setFont(f)
    app.setStyle("Fusion")
    w = MainWindow()
    app.window = w
    w.show()
    if len(sys.argv) > 1 and sys.argv[1].lower().endswith(SUPPORTED_EXT):
        w.open_pdf(sys.argv[1])
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
