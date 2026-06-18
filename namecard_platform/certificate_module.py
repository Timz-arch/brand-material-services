import io
import os
import re
from datetime import datetime

import fitz
import openpyxl
from fontTools.pens.basePen import BasePen
from fontTools.ttLib import TTFont


BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), os.pardir))
ASSET_DIR = os.path.join(BASE_DIR, "模板资料")
CERT_DIR = os.path.join(ASSET_DIR, "授权证书")
FONT_DIR = os.path.join(ASSET_DIR, "fonts")

CN_TEMPLATE = os.path.join(CERT_DIR, "授权证书-中文-空文本.pdf")
EN_TEMPLATE = os.path.join(CERT_DIR, "授权证书-英文-空文本.pdf")
CN_EXCEL = os.path.join(CERT_DIR, "中文格式.xlsx")
EN_EXCEL = os.path.join(CERT_DIR, "英文格式.xlsx")

CN_FONT = os.path.join(FONT_DIR, "NotoSansSC-6.ttf")
EN_FONT = os.path.join(FONT_DIR, "arialbd.ttf")
EN_FONT_REGULAR = os.path.join(FONT_DIR, "arial.ttf")

A4_W, A4_H = 595.28, 841.89


class OutlinePen(BasePen):
    """Draw TrueType glyph outlines directly into a PyMuPDF shape."""

    def __init__(self, glyph_set, shape, x, baseline, scale):
        super().__init__(glyph_set)
        self.shape = shape
        self.x = x
        self.baseline = baseline
        self.scale = scale
        self.current = None
        self.start = None

    def _pt(self, point):
        return fitz.Point(self.x + point[0] * self.scale, self.baseline - point[1] * self.scale)

    def _moveTo(self, point):
        self.current = self._pt(point)
        self.start = self.current

    def _lineTo(self, point):
        target = self._pt(point)
        self.shape.draw_line(self.current, target)
        self.current = target

    def _curveToOne(self, p1, p2, p3):
        c1, c2, target = self._pt(p1), self._pt(p2), self._pt(p3)
        self.shape.draw_bezier(self.current, c1, c2, target)
        self.current = target

    def _qCurveToOne(self, p1, p2):
        q = self._pt(p1)
        target = self._pt(p2)
        c1 = fitz.Point(
            self.current.x + (q.x - self.current.x) * (2 / 3),
            self.current.y + (q.y - self.current.y) * (2 / 3),
        )
        c2 = fitz.Point(
            target.x + (q.x - target.x) * (2 / 3),
            target.y + (q.y - target.y) * (2 / 3),
        )
        self.shape.draw_bezier(self.current, c1, c2, target)
        self.current = target

    def _closePath(self):
        if self.current and self.start and self.current != self.start:
            self.shape.draw_line(self.current, self.start)
        self.current = self.start


class OutlineFont:
    def __init__(self, path, font_number=0):
        self.font = TTFont(path, fontNumber=font_number)
        self.glyph_set = self.font.getGlyphSet()
        self.cmap = self.font.getBestCmap()
        self.hmtx = self.font["hmtx"]
        self.upem = self.font["head"].unitsPerEm
        self.missing = self.cmap.get(ord("?"), ".notdef")

    def text_width(self, text, size):
        total = 0
        for ch in text:
            glyph_name = self.cmap.get(ord(ch), self.missing)
            total += self.hmtx[glyph_name][0]
        return total / self.upem * size

    def draw_text(self, page, text, x, baseline, size, color=(0, 0, 0), align="left", max_width=None):
        text = "" if text is None else str(text)
        if not text:
            return
        if max_width and align in {"center", "right"}:
            width = self.text_width(text, size)
            if align == "center":
                x += (max_width - width) / 2
            elif align == "right":
                x += max_width - width

        scale = size / self.upem
        shape = page.new_shape()
        cursor = x
        for ch in text:
            glyph_name = self.cmap.get(ord(ch), self.missing)
            glyph = self.glyph_set[glyph_name]
            pen = OutlinePen(self.glyph_set, shape, cursor, baseline, scale)
            glyph.draw(pen)
            cursor += self.hmtx[glyph_name][0] * scale
        shape.finish(color=color, fill=color, width=0, even_odd=True)
        shape.commit()


_FONTS = {}


def _font(path):
    if path not in _FONTS:
        _FONTS[path] = OutlineFont(path)
    return _FONTS[path]


def _copy_template(path):
    template = fitz.open(path)
    doc = fitz.open()
    doc.insert_pdf(template)
    return doc


def _cell(row, idx):
    if idx >= len(row) or row[idx] is None:
        return ""
    return str(row[idx]).strip()


def _read_rows(file_bytes, mode):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if mode == "cn":
            object_label = _cell(row, 2) or "授权客户"
            object_value = _cell(row, 3)
            period = _cell(row, 4)
            if not period and _cell(row, 3):
                object_value = _cell(row, 2)
                period = _cell(row, 3)
            item = {
                "auth_no": _cell(row, 0),
                "company": _cell(row, 1),
                "object_label": object_label,
                "object_value": object_value,
                "period": period,
            }
        else:
            item = {
                "auth_no": _cell(row, 0),
                "company": _cell(row, 1),
                "region": _cell(row, 2),
                "period_start": _cell(row, 3),
                "period_end": _cell(row, 4),
                "products": _cell(row, 5),
                "our_company": _cell(row, 6),
                "date": _cell(row, 7),
            }
        if any(item.values()):
            rows.append(item)
    return rows


def _fit_text(font, text, max_size, max_width, min_size=8):
    size = max_size
    while size > min_size and font.text_width(text, size) > max_width:
        size -= 0.5
    return size


def _wrap_words(font, text, size, max_width):
    text = re.sub(r"\s+", " ", text or "").strip()
    if not text:
        return []
    lines, current = [], ""
    for word in text.split(" "):
        candidate = word if not current else f"{current} {word}"
        if font.text_width(candidate, size) <= max_width:
            current = candidate
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines


def _draw_wrapped_text(page, font, text, x, baseline, size, max_width, line_gap, color, max_lines=None):
    lines = _wrap_words(font, text, size, max_width)
    if max_lines:
        lines = lines[:max_lines]
    for index, line in enumerate(lines):
        font.draw_text(page, line, x, baseline + index * line_gap, size, color)
    return len(lines)


def _format_en_date(value):
    raw = str(value or "").strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(raw, fmt)
            suffix = "th" if 10 <= dt.day % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(dt.day % 10, "th")
            return f"{dt.day}{suffix} {dt.strftime('%b').upper()},{dt.year}"
        except ValueError:
            pass
    return raw


def _flatten_to_a4(doc):
    out = fitz.open()
    for src in doc:
        page = out.new_page(width=A4_W, height=A4_H)
        page.show_pdf_page(fitz.Rect(0, 0, A4_W, A4_H), doc, src.number)
    return out


def _draw_cn(page, item):
    cn = _font(CN_FONT)
    black = (0.13, 0.10, 0.10)

    no_size = _fit_text(cn, item["auth_no"], 14, 75, 9)
    cn.draw_text(page, item["auth_no"], 482, 110, no_size, black)

    company_size = _fit_text(cn, item["company"], 18, 265, 12)
    object_value_size = _fit_text(cn, item["object_value"], 18, 265, 12)
    period_size = _fit_text(cn, item["period"], 18, 330, 11)

    cn.draw_text(page, item["company"], 213, 374, company_size, black)
    cn.draw_text(page, item["object_label"], 118, 407, 18, black)
    cn.draw_text(page, item["object_value"], 213, 407, object_value_size, black)
    cn.draw_text(page, item["period"], 190, 484, period_size, black)


def _draw_en(page, item):
    bold = _font(EN_FONT)
    regular = _font(EN_FONT_REGULAR)
    black = (0, 0, 0)

    company_lines_preview = _wrap_words(bold, item["company"], 25, 395)
    is_company_wrapped = len(company_lines_preview) > 1

    regular.draw_text(page, item["auth_no"], 335, 251, _fit_text(regular, item["auth_no"], 13, 85), black)

    if not is_company_wrapped:
        bold.draw_text(page, item["company"], 154, 332, 25, black)
        bold.draw_text(page, item["region"], 179, 386, _fit_text(bold, item["region"], 24, 320, 12), black)
        bold.draw_text(page, item["period_start"], 128, 437, 23, black)
        bold.draw_text(page, item["period_end"], 299, 437, 23, black)

        product_size = 21
        lines = _wrap_words(bold, item["products"], product_size, 390)
        y = 489
        for line in lines[:5]:
            bold.draw_text(page, line, 150, y, product_size, black)
            y += product_size * 1.45

        regular.draw_text(page, item["our_company"], 264, 627, _fit_text(regular, item["our_company"], 15, 250, 9), black)
        regular.draw_text(page, _format_en_date(item["date"]), 303, 667, 15, black)
        return

    for rect in [
        fitz.Rect(45, 300, 205, 345),
        fitz.Rect(45, 355, 205, 395),
        fitz.Rect(45, 408, 150, 445),
        fitz.Rect(235, 408, 300, 445),
        fitz.Rect(45, 460, 165, 495),
    ]:
        page.add_redact_annot(rect, fill=(1, 1, 1))
    page.apply_redactions(
        images=fitz.PDF_REDACT_IMAGE_NONE,
        graphics=fitz.PDF_REDACT_LINE_ART_NONE,
        text=fitz.PDF_REDACT_TEXT_REMOVE,
    )

    company_y = 332
    sales_y = 374
    period_y = 419
    products_y = 467
    company_lines = _draw_wrapped_text(page, bold, item["company"], 154, company_y, 25, 395, 28, black, max_lines=3)
    compact_offset = max(0, company_lines - 1) * 18

    label_size = 20
    regular.draw_text(page, "Company:", 50, company_y, label_size, black)
    regular.draw_text(page, "Sales region:", 50, sales_y + compact_offset, label_size, black)
    regular.draw_text(page, "Period :", 50, period_y + compact_offset, label_size, black)
    regular.draw_text(page, "Products:", 50, products_y + compact_offset, label_size, black)

    bold.draw_text(page, item["region"], 179, sales_y + compact_offset, _fit_text(bold, item["region"], 24, 320, 12), black)
    bold.draw_text(page, item["period_start"], 128, period_y + compact_offset, 23, black)
    period_line = page.new_shape()
    period_line.draw_line(fitz.Point(242, period_y - 7 + compact_offset), fitz.Point(283, period_y - 7 + compact_offset))
    period_line.finish(color=black, width=1.8)
    period_line.commit()
    bold.draw_text(page, item["period_end"], 299, period_y + compact_offset, 23, black)

    product_size = 21
    lines = _wrap_words(bold, item["products"], product_size, 390)
    y = products_y + compact_offset
    for line in lines[:5]:
        bold.draw_text(page, line, 150, y, product_size, black)
        y += product_size * 1.45

    regular.draw_text(page, item["our_company"], 264, 627, _fit_text(regular, item["our_company"], 15, 250, 9), black)
    regular.draw_text(page, _format_en_date(item["date"]), 303, 667, 15, black)


def generate_certificate_pdf(file_bytes, mode):
    rows = _read_rows(file_bytes, mode)
    if not rows:
        raise ValueError("未找到有效数据，请从第 2 行开始填写。")

    template_path = CN_TEMPLATE if mode == "cn" else EN_TEMPLATE
    output = fitz.open()
    for item in rows:
        doc = _copy_template(template_path)
        page = doc[0]
        if mode == "cn":
            _draw_cn(page, item)
        else:
            _draw_en(page, item)
        flat = _flatten_to_a4(doc)
        output.insert_pdf(flat)

    return output.tobytes(garbage=4, deflate=True)


def template_path(mode):
    return CN_EXCEL if mode == "cn" else EN_EXCEL


def preview_path(mode):
    name = "授权证书-中文_01.png" if mode == "cn" else "授权证书-英文_01.png"
    return os.path.join(CERT_DIR, name)
