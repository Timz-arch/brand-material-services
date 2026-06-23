import io
import os
import re

import fitz
import openpyxl
from fontTools.pens.basePen import BasePen
from fontTools.ttLib import TTFont


BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), os.pardir))
ASSET_DIR = os.path.join(BASE_DIR, "模板资料")
DEPARTMENT_DIR = os.path.join(ASSET_DIR, "科室牌", "竖向门牌")
HORIZONTAL_DIR = os.path.join(ASSET_DIR, "科室牌", "横向门牌")
FONT_DIR = os.path.join(ASSET_DIR, "fonts")

BLANK_TEMPLATE = os.path.join(DEPARTMENT_DIR, "竖向空白.pdf")
SAFE_TEMPLATE = os.path.join(DEPARTMENT_DIR, "竖向蓝色安全区.pdf")
PREVIEW_IMAGE = os.path.join(DEPARTMENT_DIR, "竖向实物预览.jpg")
HORIZONTAL_PREVIEW_IMAGE = os.path.join(HORIZONTAL_DIR, "横向门牌预览.jpg")
HORIZONTAL_OTHER_PREVIEW_IMAGE = os.path.join(HORIZONTAL_DIR, "横向门牌预览2.jpg")
HORIZONTAL_TEMPLATES = {
    "single": os.path.join(HORIZONTAL_DIR, "横向科室牌01空白模板.pdf"),
    "double": os.path.join(HORIZONTAL_DIR, "横向科室牌02空白模板.pdf"),
    "size30x15": os.path.join(HORIZONTAL_DIR, "横向科室牌03（30x15cm）空白模板.pdf"),
    "size30x20": os.path.join(HORIZONTAL_DIR, "横向科室牌03（30x20cm）空白模板.pdf"),
    "size60x35": os.path.join(HORIZONTAL_DIR, "横向科室牌03（60x35cm）空白模板.pdf"),
}
CN_FONT = os.path.join(FONT_DIR, "NotoSansSC-Bold.ttf")
EN_FONT = os.path.join(FONT_DIR, "arialbd.ttf")

A3_W = 841.8897705078125
A3_H = 1190.5511474609375
TEXT_COLOR = (0.13, 0.10, 0.10)


class OutlinePen(BasePen):
    def __init__(self, glyph_set, shape, x, baseline, x_scale, y_scale):
        super().__init__(glyph_set)
        self.shape = shape
        self.x = x
        self.baseline = baseline
        self.x_scale = x_scale
        self.y_scale = y_scale
        self.current = None
        self.start = None

    def _pt(self, point):
        return fitz.Point(
            self.x + point[0] * self.x_scale,
            self.baseline - point[1] * self.y_scale,
        )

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


class RotatedOutlinePen(BasePen):
    def __init__(self, glyph_set, shape, origin_x, origin_y, cursor, x_scale, y_scale, mirror_center_x=None):
        super().__init__(glyph_set)
        self.shape = shape
        self.origin_x = origin_x
        self.origin_y = origin_y
        self.cursor = cursor
        self.x_scale = x_scale
        self.y_scale = y_scale
        self.mirror_center_x = mirror_center_x
        self.current = None
        self.start = None

    def _pt(self, point):
        horizontal_x = self.cursor + point[0] * self.x_scale
        horizontal_y = -point[1] * self.y_scale
        x = self.origin_x + horizontal_y
        y = self.origin_y + horizontal_x
        if self.mirror_center_x is not None:
            x = 2 * self.mirror_center_x - x
        return fitz.Point(x, y)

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
    def __init__(self, path):
        self.font = TTFont(path, fontNumber=0)
        self.glyph_set = self.font.getGlyphSet()
        self.cmap = self.font.getBestCmap()
        self.hmtx = self.font["hmtx"]
        self.upem = self.font["head"].unitsPerEm
        self.missing = self.cmap.get(ord("?"), ".notdef")
        metrics = self.font["hhea"]
        self.ascender = metrics.ascent
        self.descender = metrics.descent

    def _glyph_name(self, char):
        return self.cmap.get(ord(char), self.missing)

    def advance(self, char, size):
        glyph_name = self._glyph_name(char)
        return self.hmtx[glyph_name][0] / self.upem * size

    def text_width(self, text, size):
        return sum(self.advance(ch, size) for ch in str(text or ""))

    def box_height(self, size):
        return (self.ascender - self.descender) / self.upem * size

    def glyph_height(self, char, size):
        glyph = self.glyph_set[self._glyph_name(char)]
        bounds = getattr(glyph, "boundingBox", lambda: None)()
        if not bounds:
            return self.box_height(size)
        return (bounds[3] - bounds[1]) / self.upem * size

    def draw_glyph(self, page, char, center_x, center_y, size, color=TEXT_COLOR, y_scale_factor=1.0):
        if not char or char.isspace():
            return
        glyph_name = self._glyph_name(char)
        x_scale = size / self.upem
        y_scale = size * y_scale_factor / self.upem
        width = self.hmtx[glyph_name][0] * x_scale
        x = center_x - width / 2
        baseline = center_y + ((self.ascender + self.descender) / 2) * y_scale

        shape = page.new_shape()
        pen = OutlinePen(self.glyph_set, shape, x, baseline, x_scale, y_scale)
        self.glyph_set[glyph_name].draw(pen)
        shape.finish(color=color, fill=color, width=0, even_odd=True)
        shape.commit()

    def draw_text_line(
        self,
        page,
        text,
        center_x,
        center_y,
        size,
        max_width,
        color=TEXT_COLOR,
        tracking_max=16,
        min_tracking=2,
    ):
        text = str(text or "").strip()
        if not text:
            return

        raw_width = self.text_width(text, size)
        slots = max(0, len(text) - 1)
        if slots == 0:
            tracking = 0
        else:
            available_tracking = (max_width - raw_width) / slots
            tracking = max(min_tracking, min(tracking_max, available_tracking))
            if raw_width + tracking * slots > max_width:
                tracking = min_tracking

        total_width = raw_width + tracking * slots
        x_scale_factor = 1.0
        if total_width > max_width:
            x_scale_factor = max_width / total_width
            total_width = max_width

        x_scale = size * x_scale_factor / self.upem
        y_scale = size / self.upem
        baseline = center_y + ((self.ascender + self.descender) / 2) * y_scale
        cursor = center_x - total_width / 2

        shape = page.new_shape()
        for idx, char in enumerate(text):
            glyph_name = self._glyph_name(char)
            if not char.isspace():
                pen = OutlinePen(self.glyph_set, shape, cursor, baseline, x_scale, y_scale)
                self.glyph_set[glyph_name].draw(pen)
            cursor += self.hmtx[glyph_name][0] * x_scale
            if idx < len(text) - 1:
                cursor += tracking * x_scale_factor
        shape.finish(color=color, fill=color, width=0, even_odd=True)
        shape.commit()

    def draw_rotated_text(self, page, text, center_x, center_y, size, max_height, color=TEXT_COLOR, target_height=None):
        text = str(text or "")
        if not text:
            return

        advance_scale = 1.0
        raw_width = self.text_width(text, size)
        tracking = 0
        slots = max(0, len(text) - 1)
        if target_height and slots:
            tracking_limit = min(max_height, target_height)
            if raw_width < tracking_limit:
                tracking = (tracking_limit - raw_width) / slots
        total_width = raw_width + tracking * max(0, len(text) - 1)
        if total_width > max_height:
            advance_scale = max_height / total_width
            total_width *= advance_scale

        x_scale = size * advance_scale / self.upem
        y_scale = size / self.upem
        origin_x = center_x + ((self.ascender + self.descender) / 2) * y_scale
        origin_y = center_y - total_width / 2

        shape = page.new_shape()
        cursor = 0
        for idx, char in enumerate(text):
            glyph_name = self._glyph_name(char)
            if not char.isspace():
                pen = RotatedOutlinePen(
                    self.glyph_set,
                    shape,
                    origin_x,
                    origin_y,
                    cursor,
                    x_scale,
                    y_scale,
                    mirror_center_x=center_x,
                )
                self.glyph_set[glyph_name].draw(pen)
            cursor += self.hmtx[glyph_name][0] * x_scale
            if idx < len(text) - 1:
                cursor += tracking * advance_scale
        shape.finish(color=color, fill=color, width=0, even_odd=True)
        shape.commit()


_FONTS = {}


def _font(path):
    if path not in _FONTS:
        _FONTS[path] = OutlineFont(path)
    return _FONTS[path]


def preview_path():
    return PREVIEW_IMAGE


def horizontal_preview_path():
    return HORIZONTAL_PREVIEW_IMAGE


def horizontal_other_preview_path():
    return HORIZONTAL_OTHER_PREVIEW_IMAGE


def _cell(row, idx):
    if idx >= len(row) or row[idx] is None:
        return ""
    return str(row[idx]).strip()


def read_department_rows(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        item = {
            "cn": _cell(row, 0),
            "en": _cell(row, 1),
        }
        if item["cn"] or item["en"]:
            rows.append(item)
    return rows


def generate_department_excel_template():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "科室牌数据"

    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill(start_color="16181D", end_color="16181D", fill_type="solid")
    body_font = Font(name="微软雅黑", size=11)
    center = Alignment(horizontal="center", vertical="center")
    border = Border(
        left=Side(style="thin", color="DDDDDD"),
        right=Side(style="thin", color="DDDDDD"),
        top=Side(style="thin", color="DDDDDD"),
        bottom=Side(style="thin", color="DDDDDD"),
    )

    headers = ["科室名", "科室英文名（全部大写）"]
    samples = [
        ("温升测试室", "TEMPERATURE RISE TEST ROOM"),
        ("资源开发中心总监", "DIRECTOR OF RESOURCE DEVELOPMENT CENTER"),
    ]

    for col, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border

    for row_idx, sample in enumerate(samples, start=2):
        for col_idx, value in enumerate(sample, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = body_font
            cell.alignment = center
            cell.border = border

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 42
    ws.row_dimensions[1].height = 30

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


def generate_horizontal_department_excel_template():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "横向科室牌数据"

    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=16)
    header_fill = PatternFill(start_color="16181D", end_color="16181D", fill_type="solid")
    body_font = Font(name="微软雅黑", size=16)
    center = Alignment(horizontal="center", vertical="center")
    border = Border(
        left=Side(style="thin", color="DDDDDD"),
        right=Side(style="thin", color="DDDDDD"),
        top=Side(style="thin", color="DDDDDD"),
        bottom=Side(style="thin", color="DDDDDD"),
    )

    headers = ["科室名", "科室英文名（首字母大写）"]
    samples = [
        ("注塑 QC 一科", "Injection QC Dept. I"),
        ("大客户二组", "Key Account Line 2"),
    ]

    for col, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border

    for row_idx, sample in enumerate(samples, start=2):
        for col_idx, value in enumerate(sample, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = body_font
            cell.alignment = center
            cell.border = border

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 42
    ws.row_dimensions[1].height = 42
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 28

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


def _layout_even_units(units, unit_heights, max_height, gap_cap, min_gap):
    visible_count = len(units)
    if visible_count == 0:
        return [], 1.0
    if visible_count == 1:
        return [0], 1.0

    total_units = sum(unit_heights)
    available_gap = (max_height - total_units) / (visible_count - 1)
    gap = max(min_gap, min(gap_cap, available_gap))
    natural_total = total_units + gap * (visible_count - 1)

    if natural_total > max_height:
        gap = min_gap
        natural_total = total_units + gap * (visible_count - 1)

    y_scale = 1.0
    if natural_total > max_height:
        y_scale = max_height / natural_total

    offsets = []
    cursor = 0
    for idx, height in enumerate(unit_heights):
        offsets.append((cursor + height / 2) * y_scale)
        cursor += height
        if idx < visible_count - 1:
            cursor += gap
    return offsets, y_scale


def _draw_vertical_chinese(page, text, center_x, area_top=400, area_bottom=945):
    text = re.sub(r"\s+", "", str(text or ""))
    if not text:
        return

    font = _font(CN_FONT)
    size = 111
    max_height = area_bottom - area_top
    num_chars = len(text)

    if num_chars <= 5:
        step_by_count = {
            1: 0,
            2: 210,
            3: 180,
            4: 150,
            5: 126,
        }
        step = step_by_count[num_chars]
        y_scale = 0.92 if num_chars == 5 else 1.0
        if num_chars > 1:
            guard_height = size * (0.50 if num_chars == 5 else 1.0)
            step = min(step, (max_height - guard_height) / (num_chars - 1))
        center_y = (area_top + area_bottom) / 2
        first_y = center_y - step * (num_chars - 1) / 2
        for idx, char in enumerate(text):
            font.draw_glyph(page, char, center_x, first_y + idx * step, size, y_scale_factor=y_scale)
        return

    # For 6+ characters, collapse spacing first. Only compress vertically after
    # the minimum gap has been reached.
    glyph_heights = [size for _ in text]

    if num_chars <= 7:
        gap_cap = 0
        min_gap = 4
    else:
        gap_cap = 4
        min_gap = 4

    offsets, y_scale = _layout_even_units(
        list(text),
        glyph_heights,
        max_height,
        gap_cap=gap_cap,
        min_gap=min_gap,
    )
    total_height = (offsets[-1] + glyph_heights[-1] * y_scale / 2) - (
        offsets[0] - glyph_heights[0] * y_scale / 2
    )
    start_y = area_top + (max_height - total_height) / 2
    for char, offset in zip(text, offsets):
        font.draw_glyph(page, char, center_x, start_y + offset, size, y_scale_factor=y_scale)


def _vertical_chinese_reference_height(text, area_top=400, area_bottom=945):
    text = re.sub(r"\s+", "", str(text or ""))
    if not text:
        return None

    size = 111
    max_height = area_bottom - area_top
    num_chars = len(text)
    if num_chars <= 1:
        return None
    if num_chars <= 5:
        step_by_count = {
            1: 0,
            2: 210,
            3: 180,
            4: 150,
            5: 126,
        }
        y_scale = 0.92 if num_chars == 5 else 1.0
        step = step_by_count[num_chars]
        if num_chars > 1:
            guard_height = size * (0.50 if num_chars == 5 else 1.0)
            step = min(step, (max_height - guard_height) / (num_chars - 1))
        return step * (num_chars - 1)

    if num_chars <= 7:
        gap_cap = 0
        min_gap = 4
    else:
        gap_cap = 4
        min_gap = 4
    offsets, _ = _layout_even_units(
        list(text),
        [size for _ in text],
        max_height,
        gap_cap=gap_cap,
        min_gap=min_gap,
    )
    return offsets[-1] - offsets[0] if len(offsets) > 1 else None


def _draw_vertical_english(page, text, center_x, target_height=None, area_top=410, area_bottom=940):
    text = re.sub(r"\s+", " ", str(text or "").strip()).upper()
    if not text:
        return

    font = _font(EN_FONT)
    font.draw_rotated_text(
        page,
        text,
        center_x,
        (area_top + area_bottom) / 2,
        31,
        area_bottom - area_top,
        target_height=target_height,
    )


def _draw_department_pair(page, item):
    chinese_height = _vertical_chinese_reference_height(item["cn"])
    _draw_vertical_english(page, item["en"], 211, target_height=chinese_height)
    _draw_vertical_chinese(page, item["cn"], 324)
    _draw_vertical_chinese(page, item["cn"], 538)
    _draw_vertical_english(page, item["en"], 641, target_height=chinese_height)


def generate_department_pdf(file_bytes):
    rows = read_department_rows(file_bytes)
    if not rows:
        raise ValueError("未找到有效数据，请从第 2 行起填写科室名和科室英文名")

    template = fitz.open(BLANK_TEMPLATE)
    output = fitz.open()
    for item in rows:
        output.insert_pdf(template, from_page=0, to_page=0)
        page = output[output.page_count - 1]
        page.set_mediabox(fitz.Rect(0, 0, A3_W, A3_H))
        _draw_department_pair(page, item)

    return output.tobytes(garbage=4, deflate=True)


def _draw_horizontal_chinese(page, text, center_y, size, max_width, center_x=708.66):
    text = re.sub(r"\s+", " ", str(text or "").strip())
    if not text:
        return

    slots = max(0, len(text.replace(" ", "")) - 1)
    tracking_max = 28 if slots <= 4 else 12
    _font(CN_FONT).draw_text_line(
        page,
        text,
        center_x,
        center_y,
        size,
        max_width,
        tracking_max=tracking_max,
        min_tracking=2.5,
    )


def _draw_horizontal_english(page, text, center_y, size, max_width, center_x=708.66):
    text = re.sub(r"\s+", " ", str(text or "").strip())
    if not text:
        return

    words = text.split(" ")
    tracking_max = 4 if len(words) <= 3 else 2
    _font(EN_FONT).draw_text_line(
        page,
        text,
        center_x,
        center_y,
        size,
        max_width,
        tracking_max=tracking_max,
        min_tracking=0.5,
    )


def _draw_horizontal_department(page, item, style):
    if style == "single":
        _draw_horizontal_chinese(page, item["cn"], center_x=683, center_y=604, size=162, max_width=980)
        _draw_horizontal_english(page, item["en"], center_x=683, center_y=768, size=98, max_width=940)
        return

    if style == "double":
        _draw_horizontal_chinese(page, item["cn"], center_x=716, center_y=535, size=190, max_width=1000)
        _draw_horizontal_english(page, item["en"], center_x=716, center_y=725, size=108, max_width=970)
        return

    if style == "size30x15":
        _draw_horizontal_chinese(page, item["cn"], center_x=970, center_y=765, size=120, max_width=720)
        _draw_horizontal_english(page, item["en"], center_x=970, center_y=885, size=75, max_width=700)
        return

    if style == "size30x20":
        _draw_horizontal_chinese(page, item["cn"], center_x=971, center_y=770, size=125, max_width=730)
        _draw_horizontal_english(page, item["en"], center_x=971, center_y=900, size=80, max_width=710)
        return

    if style == "size60x35":
        _draw_horizontal_chinese(page, item["cn"], center_x=1011, center_y=739, size=195, max_width=1580)
        _draw_horizontal_english(page, item["en"], center_x=1011, center_y=979, size=128, max_width=1600)
        return

    raise ValueError("不支持的横向门牌类型")


def generate_horizontal_department_pdf(file_bytes, style):
    rows = read_department_rows(file_bytes)
    if not rows:
        raise ValueError("未找到有效数据，请从第 2 行起填写科室名和科室英文名")
    if style not in HORIZONTAL_TEMPLATES:
        raise ValueError("不支持的横向门牌类型")

    template = fitz.open(HORIZONTAL_TEMPLATES[style])
    output = fitz.open()
    for item in rows:
        output.insert_pdf(template, from_page=0, to_page=0)
        page = output[output.page_count - 1]
        _draw_horizontal_department(page, item, style)

    return output.tobytes(garbage=4, deflate=True)
