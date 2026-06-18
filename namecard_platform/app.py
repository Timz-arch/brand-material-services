#!/usr/bin/env python3
import os, io
import fitz
import openpyxl
from fontTools.pens.basePen import BasePen
from fontTools import ttLib
from flask import Flask, request, jsonify, send_file, send_from_directory
from certificate_module import generate_certificate_pdf, preview_path, template_path
from department_module import (
    generate_department_excel_template,
    generate_department_pdf,
    generate_horizontal_department_excel_template,
    generate_horizontal_department_pdf,
    horizontal_other_preview_path,
    horizontal_preview_path,
    preview_path as department_preview_path,
)

app = Flask(__name__)
APP_DIR = os.path.abspath(os.path.dirname(__file__))
BASE_DIR = os.path.abspath(os.path.join(APP_DIR, os.pardir))
ASSET_DIR = os.path.join(BASE_DIR, "模板资料")
DESK_DIR = os.path.join(ASSET_DIR, "桌卡资料")
FONT_DIR = os.path.join(ASSET_DIR, "fonts")
BRAND_DIR = os.path.join(ASSET_DIR, "brand-assets")

TEMPLATE_PATH = os.path.join(DESK_DIR, "公司桌卡模板A4-无姓名.pdf")
DESK_EXCEL_TEMPLATE = os.path.join(DESK_DIR, "desk-card-template.xlsx")
TRIANGLE_TEMPLATE_PATH = os.path.join(DESK_DIR, "三角桌卡-空模板.pdf")
TRIANGLE_PREVIEW_PATH = os.path.join(DESK_DIR, "三角桌牌实物预览.jpg")
FONT_PATH = os.path.join(FONT_DIR, "msyhbd.ttc")

# ─── font (loaded once) ───────────────────────────────────────────
_font_data = None
_cmap      = None
_hmtx      = None
_upem      = None

def _load_font():
    global _font_data, _cmap, _hmtx, _upem
    if _font_data is not None:
        return
    # 2. 将这里的 fontNumber=2 修改为 0 或者 1
    # 微软雅黑粗体通常索引 0 即可正常加载
    tt    = ttLib.TTFont(FONT_PATH, fontNumber=0)   
    _upem = tt['head'].unitsPerEm
    _cmap = tt.getBestCmap()
    _hmtx = tt['hmtx']
    buf = io.BytesIO()
    tt.save(buf); buf.seek(0)
    _font_data = buf.read()

def text_width(text, fontsize):
    _load_font()
    w = sum(_hmtx[_cmap.get(ord(c), next(iter(_cmap)))][0] for c in text)
    return w / _upem * fontsize


class _DeskOutlinePen(BasePen):
    def __init__(self, glyph_set, shape, x, baseline, scale, pivot=None):
        super().__init__(glyph_set)
        self.shape = shape
        self.x = x
        self.baseline = baseline
        self.scale = scale
        self.pivot = pivot
        self.current = None
        self.start = None

    def _pt(self, point):
        p = fitz.Point(self.x + point[0] * self.scale, self.baseline - point[1] * self.scale)
        if self.pivot:
            return fitz.Point(2 * self.pivot[0] - p.x, 2 * self.pivot[1] - p.y)
        return p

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


class _DeskOutlineFont:
    def __init__(self, path):
        self.font = ttLib.TTFont(path, fontNumber=0)
        self.glyph_set = self.font.getGlyphSet()
        self.cmap = self.font.getBestCmap()
        self.hmtx = self.font["hmtx"]
        self.upem = self.font["head"].unitsPerEm
        self.missing = self.cmap.get(ord("?"), ".notdef")

    def width(self, text, size):
        total = 0
        for ch in text:
            glyph_name = self.cmap.get(ord(ch), self.missing)
            total += self.hmtx[glyph_name][0]
        return total / self.upem * size

    def draw(self, page, text, x, baseline, size, color, pivot=None):
        if not text:
            return
        scale = size / self.upem
        shape = page.new_shape()
        cursor = x
        for ch in text:
            glyph_name = self.cmap.get(ord(ch), self.missing)
            pen = _DeskOutlinePen(self.glyph_set, shape, cursor, baseline, scale, pivot=pivot)
            self.glyph_set[glyph_name].draw(pen)
            cursor += self.hmtx[glyph_name][0] * scale
        shape.finish(color=color, fill=color, width=0, even_odd=True)
        shape.commit()


_desk_outline_font = None


def _get_desk_outline_font():
    global _desk_outline_font
    if _desk_outline_font is None:
        _desk_outline_font = _DeskOutlineFont(FONT_PATH)
    return _desk_outline_font

# ─── PDF ────────────────────────────────────────────────────────
W, H        = 595.28, 841.89
FOLD_Y      = 420.62          # 折线/对称轴 y 坐标（从顶端算起）
FS_NAME     = 72              # 名字字体大小
FS_CO       = 27              # 公司字体大小
LC_NAME_CY  = 547.2           # 下半页名字中心 Y
LC_CO_CY    = 621.4           # 下半页公司中心 Y
M180        = fitz.Matrix(-1, 0, 0, -1, 0, 0)

def generate_namecard_pdf(entries):
    _load_font()
    template_doc = fitz.open(TEMPLATE_PATH)
    output       = fitz.open()

    for i, entry in enumerate(entries):
        name    = entry.get('name',    '').strip()
        company = entry.get('company', '').strip()
        if not name:
            continue

        # ─── 名字字数处理逻辑 ───
        # 去除用户不小心多打的内部空格，重新计算纯字数
        clean_name = name.replace(" ", "").replace("　", "")
        if len(clean_name) == 2:
            name = f"{clean_name[0]}　{clean_name[1]}" # 两个字中间加一个全角空格
        else:
            name = clean_name # 三个字及以上或单字保持原样

        output.insert_pdf(template_doc)
        page = output[i]
        page.insert_font(fontname="nb", fontbuffer=_font_data)

        # ─── X 轴居中计算 ───
        tw_n = text_width(name, FS_NAME)
        tw_c = text_width(company, FS_CO) if company else 0
        x_n  = (W - tw_n) / 2
        x_c  = (W - tw_c) / 2 if company else 0
        px   = W / 2

        # ─── 1. 下半页（正常显示）坐标 ───
        y_n = LC_NAME_CY + 0.38 * FS_NAME
        y_c = LC_CO_CY   + 0.38 * FS_CO

        # 绘制下半页文字
        page.insert_text((x_n, y_n), name,    fontname="nb", fontsize=FS_NAME, color=(0,0,0))
        if company:
            page.insert_text((x_c, y_c), company, fontname="nb", fontsize=FS_CO,   color=(0,0,0))

        # ─── 2. 上半页（倒转镜像）坐标 ───
        # 严格基于下半页绝对坐标沿 FOLD_Y 进行物理镜像投射
        y_n_upper = 2 * FOLD_Y - y_n
        y_c_upper = 2 * FOLD_Y - y_c

        # 绘制上半页文字（文字在算好的镜像坐标上原地旋转 180 度，完美抵消字形体积形变）
        page.insert_text((x_n, y_n_upper), name, fontname="nb", fontsize=FS_NAME, color=(0,0,0),
                         morph=(fitz.Point(px, y_n_upper), M180))
        if company:
            page.insert_text((x_c, y_c_upper), company, fontname="nb", fontsize=FS_CO, color=(0,0,0),
                             morph=(fitz.Point(px, y_c_upper), M180))

    return output.tobytes(garbage=4, deflate=True)


TRI_NAME_SIZE = 80
TRI_COMPANY_SIZE = 28
TRI_CENTER_X = W / 2
TRI_LOWER_NAME_BASELINE = 693.17
TRI_LOWER_COMPANY_BASELINE = 749.36
TRI_UPPER_NAME_BASELINE = 422.83
TRI_UPPER_COMPANY_BASELINE = 366.63
TRI_TEXT_COLOR = (0x23 / 255, 0x19 / 255, 0x16 / 255)


def _normalize_desk_name(name):
    clean_name = str(name or "").replace(" ", "").replace("　", "")
    if len(clean_name) == 2:
        return f"{clean_name[0]}　{clean_name[1]}"
    return clean_name


def _fit_outline_size(font, text, max_size, max_width, min_size=12):
    size = max_size
    while size > min_size and font.width(text, size) > max_width:
        size -= 0.5
    return size


def _draw_triangle_text(page, font, text, center_x, baseline, size, max_width, rotated=False):
    text = str(text or "").strip()
    if not text:
        return
    size = _fit_outline_size(font, text, size, max_width)
    width = font.width(text, size)
    x = center_x - width / 2
    pivot = (center_x, baseline) if rotated else None
    font.draw(page, text, x, baseline, size, TRI_TEXT_COLOR, pivot=pivot)


def generate_triangle_namecard_pdf(entries):
    font = _get_desk_outline_font()
    template_doc = fitz.open(TRIANGLE_TEMPLATE_PATH)
    output = fitz.open()

    for entry in entries:
        name = _normalize_desk_name(entry.get("name", ""))
        company = str(entry.get("company", "") or "").strip()
        if not name:
            continue

        output.insert_pdf(template_doc)
        page = output[output.page_count - 1]

        _draw_triangle_text(page, font, name, TRI_CENTER_X, TRI_LOWER_NAME_BASELINE,
                            TRI_NAME_SIZE, 330, rotated=False)
        _draw_triangle_text(page, font, company, TRI_CENTER_X, TRI_LOWER_COMPANY_BASELINE,
                            TRI_COMPANY_SIZE, 360, rotated=False)
        _draw_triangle_text(page, font, name, TRI_CENTER_X, TRI_UPPER_NAME_BASELINE,
                            TRI_NAME_SIZE, 330, rotated=True)
        _draw_triangle_text(page, font, company, TRI_CENTER_X, TRI_UPPER_COMPANY_BASELINE,
                            TRI_COMPANY_SIZE, 360, rotated=True)

    return output.tobytes(garbage=4, deflate=True)


def generate_excel_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "桌卡数据"
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    hfont  = Font(name="微软雅黑", bold=True, color="FFFFFF", size=12)
    hfill  = PatternFill(start_color="16181D", end_color="16181D", fill_type="solid")
    halign = Alignment(horizontal="center", vertical="center")
    bdr    = Border(left=Side(style='thin',color='DDDDDD'), right=Side(style='thin',color='DDDDDD'),
                    top=Side(style='thin',color='DDDDDD'),  bottom=Side(style='thin',color='DDDDDD'))
    for col, title in [('A','姓名'),('B','公司名或职位')]:
        c = ws[f'{col}1']
        c.value, c.font, c.fill, c.alignment, c.border = title, hfont, hfill, halign, bdr
    dfont  = Font(name="微软雅黑", size=11)
    dalign = Alignment(horizontal="center", vertical="center")
    for i,(n,co) in enumerate([("张三","浙江一一有限公司"),("李四","技术总监"),("王五","市场部主管")],2):
        for col, val in [('A',n),('B',co)]:
            c = ws[f'{col}{i}']
            c.value, c.font, c.alignment, c.border = val, dfont, dalign, bdr
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 30
    ws.row_dimensions[1].height = 30
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf.read()


# ─── Routes ──────────────────────────────────────────────────────
@app.route('/')
def index():
    return send_from_directory(APP_DIR, 'index.html')

@app.route('/logo.png')
def logo():
    return send_from_directory(BRAND_DIR, 'logo.png')

@app.route('/certificate')
def certificate():
    return send_from_directory(APP_DIR, 'certificate.html')

@app.route('/department')
def department():
    return send_from_directory(APP_DIR, 'department.html')

@app.route('/department-preview')
def department_preview():
    return send_file(department_preview_path(), mimetype='image/jpeg')

@app.route('/department-horizontal-preview')
def department_horizontal_preview():
    return send_file(horizontal_preview_path(), mimetype='image/jpeg')

@app.route('/department-horizontal-other-preview')
def department_horizontal_other_preview():
    return send_file(horizontal_other_preview_path(), mimetype='image/jpeg')

@app.route('/department-template')
def department_template():
    return send_file(io.BytesIO(generate_department_excel_template()),
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name='竖向科室牌填写模板.xlsx')

@app.route('/department-horizontal-template')
def department_horizontal_template():
    return send_file(io.BytesIO(generate_horizontal_department_excel_template()),
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name='横向科室牌填写模板.xlsx')

@app.route('/department-generate', methods=['POST'])
def department_generate():
    try:
        if 'file' not in request.files:
            return jsonify({'error': '请上传 Excel 文件'}), 400
        pdf = generate_department_pdf(request.files['file'].read())
        return send_file(io.BytesIO(pdf), mimetype='application/pdf',
                         as_attachment=True, download_name='科室牌.pdf')
    except Exception as e:
        return jsonify({'error': f'生成失败：{e}'}), 500

@app.route('/department-horizontal-generate/<style>', methods=['POST'])
def department_horizontal_generate(style):
    names = {
        'single': '车间横向科室牌-单面粘贴式-40x25cm.pdf',
        'double': '车间横向科室牌-双面打孔悬挂式-42x30cm.pdf',
        'size30x15': '车间横向科室牌-单面粘贴式-30x15cm.pdf',
        'size30x20': '车间横向科室牌-单面粘贴式-30x20cm.pdf',
        'size60x35': '车间横向科室牌-单面粘贴式-60x35cm.pdf',
    }
    if style not in names:
        return jsonify({'error': 'unsupported department sign type'}), 404
    try:
        if 'file' not in request.files:
            return jsonify({'error': '请上传 Excel 文件'}), 400
        pdf = generate_horizontal_department_pdf(request.files['file'].read(), style)
        return send_file(io.BytesIO(pdf), mimetype='application/pdf',
                         as_attachment=True, download_name=names[style])
    except Exception as e:
        return jsonify({'error': f'生成失败：{e}'}), 500

@app.route('/certificate-preview/<mode>')
def certificate_preview(mode):
    if mode not in ('cn', 'en'):
        return jsonify({'error': 'unsupported preview type'}), 404
    return send_file(preview_path(mode), mimetype='image/png')

@app.route('/certificate-template/<mode>')
def certificate_template(mode):
    if mode not in ('cn', 'en'):
        return jsonify({'error': 'unsupported template type'}), 404
    name = '授权证书-中文格式.xlsx' if mode == 'cn' else '授权证书-英文格式.xlsx'
    return send_file(template_path(mode),
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name=name)

@app.route('/certificate-generate/<mode>', methods=['POST'])
def certificate_generate(mode):
    if mode not in ('cn', 'en'):
        return jsonify({'error': 'unsupported certificate type'}), 404
    try:
        if 'file' not in request.files:
            return jsonify({'error': '请上传 Excel 文件'}), 400
        pdf = generate_certificate_pdf(request.files['file'].read(), mode)
        name = '授权证书-中文.pdf' if mode == 'cn' else '授权证书-英文.pdf'
        return send_file(io.BytesIO(pdf), mimetype='application/pdf',
                         as_attachment=True, download_name=name)
    except Exception as e:
        return jsonify({'error': f'生成失败：{e}'}), 500

@app.route('/download-template')
def download_template():
    return send_file(DESK_EXCEL_TEMPLATE,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name='桌卡填写模板.xlsx')

@app.route('/desk-preview/<style>')
def desk_preview(style):
    if style != 'triangle':
        return jsonify({'error': 'unsupported desk preview type'}), 404
    return send_file(TRIANGLE_PREVIEW_PATH, mimetype='image/jpeg')


def _read_namecard_entries(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    entries = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = str(row[0]).strip() if row[0] else ''
        co = str(row[1]).strip() if len(row) > 1 and row[1] else ''
        if name and name != 'None':
            entries.append({'name': name, 'company': co if co != 'None' else ''})
    return entries


@app.route('/generate-triangle', methods=['POST'])
def generate_triangle():
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'Please upload an Excel file'}), 400
        entries = _read_namecard_entries(request.files['file'].read())
        if not entries:
            return jsonify({'error': 'No valid rows found. Please fill names from row 2.'}), 400
        pdf = generate_triangle_namecard_pdf(entries)
        return send_file(io.BytesIO(pdf), mimetype='application/pdf',
                         as_attachment=True, download_name=f'triangle-desk-card-{len(entries)}.pdf')
    except Exception as e:
        return jsonify({'error': f'Generate failed: {e}'}), 500


@app.route('/generate', methods=['POST'])
def generate():
    try:
        if 'file' not in request.files:
            return jsonify({'error': '请上传 Excel 文件'}), 400
        wb = openpyxl.load_workbook(io.BytesIO(request.files['file'].read()))
        ws = wb.active
        entries = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            name = str(row[0]).strip() if row[0] else ''
            co   = str(row[1]).strip() if len(row) > 1 and row[1] else ''
            if name and name != 'None':
                entries.append({'name': name, 'company': co if co != 'None' else ''})
        if not entries:
            return jsonify({'error': '未找到有效数据，请确保第 2 行起填有姓名'}), 400
        pdf = generate_namecard_pdf(entries)
        return send_file(io.BytesIO(pdf), mimetype='application/pdf',
                         as_attachment=True, download_name=f'桌卡_{len(entries)}张.pdf')
    except Exception as e:
        return jsonify({'error': f'生成失败：{e}'}), 500


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
