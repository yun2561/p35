# -*- coding: utf-8 -*-
"""Round-3 polish: unified business typography, color discipline, rebuilt diagrams,
capability-overview slide. SRC=v2 preview -> DST=v3 preview."""
import sys
import re
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

SRC = r"P:\P35\_tools\P35_v2_preview.pptx"
DST = sys.argv[1] if len(sys.argv) > 1 else r"P:\P35\_tools\P35_v3_preview.pptx"

FONT = '微软雅黑'
NAVY = '1F4E79'
BLUE = '2E75B6'
LIGHT = 'DEEBF7'
PANEL = 'F4F8FC'
PANEL_LN = '9DC3E6'
GREEN_F = 'C5E0B4'
GREEN_L = '538135'
ORANGE_F = 'FBE5D6'
ORANGE_L = 'C55A11'
YELLOW_F = 'FFF2CC'
YELLOW_L = 'BF9000'
GRAY = '595959'
DARK = '262626'

prs = Presentation(SRC)
slides = list(prs.slides)

# ---------------- helpers ----------------
def set_run_font(run, name=FONT, size=None, bold=None, color=None):
    f = run.font
    if name:
        f.name = name
        rPr = run._r.get_or_add_rPr()
        for tag in ('a:ea', 'a:cs'):
            e = rPr.find(qn(tag))
            if e is None:
                e = rPr.makeelement(qn(tag), {})
                rPr.append(e)
            e.set('typeface', name)
    if size:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if color is not None:
        f.color.rgb = RGBColor.from_string(color)

def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(sh.shapes)

def shape_by_name(slide, name):
    for sh in iter_shapes(slide.shapes):
        if sh.name == name:
            return sh
    return None

def del_shape(sh):
    sh._element.getparent().remove(sh._element)

def iter_runs(slide):
    for sh in iter_shapes(slide.shapes):
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    yield r
        if getattr(sh, 'has_table', False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            yield r

def run_rgb(r):
    try:
        if r.font.color and r.font.color.type is not None:
            return str(r.font.color.rgb)
    except Exception:
        pass
    return None

def add_box(s, l, t, w, h, text, size=12, fill=LIGHT, line=BLUE, bold=False,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, color=DARK, align=PP_ALIGN.CENTER,
            line_w=1.0, anchor=MSO_ANCHOR.MIDDLE):
    sp = s.shapes.add_shape(shape, Inches(l), Inches(t), Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = RGBColor.from_string(fill)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = RGBColor.from_string(line)
        sp.line.width = Pt(line_w)
    sp.shadow.inherit = False
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Emu(45720)
    tf.margin_top = tf.margin_bottom = Emu(18288)
    first = True
    for ln in text.split('\n'):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        r = p.add_run()
        r.text = ln
        set_run_font(r, FONT, size, bold, color)
    return sp

def add_arrow(s, x1, y1, x2, y2, both=False, color=BLUE, wpt=1.75):
    conn = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                  Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = RGBColor.from_string(color)
    conn.line.width = Pt(wpt)
    conn.shadow.inherit = False
    ln = conn.line._get_or_add_ln()
    tail = ln.makeelement(qn('a:tailEnd'), {'type': 'triangle', 'w': 'med', 'len': 'med'})
    ln.append(tail)
    if both:
        head = ln.makeelement(qn('a:headEnd'), {'type': 'triangle', 'w': 'med', 'len': 'med'})
        ln.append(head)
    return conn

def add_label(s, l, t, w, h, text, size=11, bold=False, color=DARK,
              align=PP_ALIGN.LEFT):
    tb = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for ln in text.split('\n'):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        r = p.add_run()
        r.text = ln
        set_run_font(r, FONT, size, bold, color)
    return tb

def p_init_text(p, txt):
    r = p.add_run()
    r.text = txt
    return p

def split_lead(p, lead_size, body_size, lead_color=DARK, body_color='404040'):
    """Split single-run paragraph at first '：' -> bold lead + regular body."""
    runs = p.runs
    if len(runs) == 1 and '：' in runs[0].text:
        full = runs[0].text
        head, _, tail = full.partition('：')
        runs[0].text = head + '：'
        set_run_font(runs[0], FONT, lead_size, True, lead_color)
        r2 = p.add_run()
        r2.text = tail
        set_run_font(r2, FONT, body_size, False, body_color)
    else:
        for i, r in enumerate(runs):
            set_run_font(r, FONT, body_size if i else lead_size,
                         (i == 0), lead_color if i == 0 else body_color)

# ================= 1. rebuild system block diagram (idx 8) =================
s = slides[8]
for sh in list(iter_shapes(s.shapes)):
    if sh.has_text_frame and '系统框图' in sh.text_frame.text:
        continue
    try:
        del_shape(sh)
    except Exception:
        pass

# column headers
add_box(s, 0.45, 0.95, 2.35, 0.40, '上位机系统', 13, NAVY, NAVY, True,
        shape=MSO_SHAPE.RECTANGLE, color='FFFFFF')
add_box(s, 3.40, 0.95, 2.90, 0.40, '测试仪器', 13, NAVY, NAVY, True,
        shape=MSO_SHAPE.RECTANGLE, color='FFFFFF')
add_box(s, 6.90, 0.95, 2.65, 0.40, '测试治具 & UUT', 13, NAVY, NAVY, True,
        shape=MSO_SHAPE.RECTANGLE, color='FFFFFF')
# containers
add_box(s, 0.45, 1.45, 2.35, 4.75, '', 10, PANEL, PANEL_LN)
add_box(s, 3.40, 1.45, 2.90, 4.75, '', 10, PANEL, PANEL_LN)
add_box(s, 6.90, 1.45, 2.65, 4.75, '', 10, PANEL, PANEL_LN)
# host column
add_box(s, 0.60, 1.70, 2.05, 0.85, '工控机\n研华AIMB-506G2', 10, GREEN_F, GREEN_L, True)
add_box(s, 0.60, 2.75, 2.05, 0.60, 'LabVIEW测试软件', 10, 'FFFFFF', GREEN_L)
add_box(s, 0.60, 3.55, 2.05, 0.60, '显示器（Dell）', 10, 'FFFFFF', GREEN_L)
add_box(s, 0.60, 4.35, 2.05, 0.60, '扫码枪\nMinde ES4650GHD', 9.5, 'FFFFFF', GREEN_L)
# instrument column
inst = ['程控电源 E3631A+E3634A', '音频分析仪 APx515', '音频切换盒 SWM12/SWF12',
        '频率计数器 Keysight 53220A', '数字万用表 GDM-8352', '控制箱(Interface+Relay板)']
y = 1.70
for txt in inst:
    add_box(s, 3.55, y, 2.60, 0.58, txt, 10, LIGHT, BLUE)
    y += 0.72
# fixture column
add_box(s, 7.05, 1.70, 2.35, 2.30, '', 10, ORANGE_F, ORANGE_L)
add_label(s, 7.05, 1.78, 2.35, 0.35, '测试治具（针床+气缸压合）', 10, True, ORANGE_L,
          PP_ALIGN.CENTER)
add_box(s, 7.20, 2.55, 2.05, 1.20, 'UUT\nP35主板+IO板\n（一次装夹）', 10.5,
        'FFFFFF', ORANGE_L, True)
add_box(s, 7.05, 4.30, 2.35, 1.05, '电压TP/时钟TP探针\n音频接口治具线束引出', 9.5,
        'FFFFFF', ORANGE_L)
# arrows + labels
add_arrow(s, 2.80, 2.10, 3.40, 2.10, both=True)
add_label(s, 2.62, 1.72, 1.00, 0.30, 'USB/LAN', 8.5, False, GREEN_L, PP_ALIGN.CENTER)
add_arrow(s, 6.30, 2.95, 6.90, 2.95, both=True)
add_label(s, 6.18, 2.57, 1.10, 0.30, '测试通路', 8.5, False, GREEN_L, PP_ALIGN.CENTER)
add_arrow(s, 6.15, 5.59, 6.90, 5.59)
add_label(s, 6.18, 5.66, 1.10, 0.30, '气缸/IO', 8.5, False, GREEN_L, PP_ALIGN.CENTER)
add_label(s, 0.45, 6.40, 9.10, 0.45,
          '程控接口：VISA/SCPI（万用表/计数器/电源）｜APx500 API（音频分析仪）｜'
          'DB25-USB（切换盒）｜Ethernet·SSH（UUT系统项）', 9.5, False, GRAY)

# ================= 2. rebuild operation flow diagram (idx 31) =================
s = slides[31]
for sh in list(iter_shapes(s.shapes)):
    if sh.has_text_frame and '测试操作流程' in sh.text_frame.text:
        continue
    try:
        del_shape(sh)
    except Exception:
        pass

steps = [
    ('STEP 1\n上板 · 扫码',
     '扫描主板/IO板SN条码（与测试记录绑定）；PCBA放入治具定位针床；双手按下启动按钮，气缸自动压合。'),
    ('STEP 2\n自动测试',
     '软件自动执行：电压巡检（GDM-8352+Relay）→ 时钟测量（53220A）→ 系统项（SSH指令）→ 音频性能'
     '（APx515+切换盒）；FAIL自动报警并标红。'),
    ('STEP 3\n交互测试',
     '画面图文提示作业员插拔1/4"TRS插头（Jack Sense / Control Sense测试），其余测试项继续并行执行。'),
    ('STEP 4\n判定 · 下板',
     '气缸自动抬起；测试结果自动保存（TXT/CSV）并可上传MES；PCBA按PASS/FAIL指示分类放置。'),
]
y = 1.05
for i, (st, dt) in enumerate(steps):
    add_box(s, 0.45, y, 2.30, 1.05, st, 12, BLUE, BLUE, True, color='FFFFFF')
    add_box(s, 3.10, y, 6.45, 1.05, dt, 10.5, PANEL, PANEL_LN,
            align=PP_ALIGN.LEFT)
    add_arrow(s, 2.75, y + 0.525, 3.10, y + 0.525, wpt=1.25)
    if i < len(steps) - 1:
        add_arrow(s, 1.60, y + 1.05, 1.60, y + 1.45)
    y += 1.45
add_box(s, 0.45, 6.45, 9.10, 0.45,
        '全程软件引导作业；交互项安排在自动测试尾段，人机并行，不增加整体节拍。',
        11, YELLOW_F, YELLOW_L, True)

# ================= 3. PC & power page (idx 23) =================
s = slides[23]
p = shape_by_name(s, '十字箭头 12')
if p is not None:
    del_shape(p)
for nm, txt, w, h in (('矩形 13', '研华工控机', 1.76, 0.32),
                      ('矩形 14', 'DELL显示器', 1.76, 0.32),
                      ('矩形 16', '直流程控电源（主选E363xA / 国产备选ITECH）', 3.10, 0.60)):
    sh = shape_by_name(s, nm)
    if sh is None:
        continue
    sh.width = Inches(w)
    sh.height = Inches(h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(LIGHT)
    sh.line.color.rgb = RGBColor.from_string(BLUE)
    sh.line.width = Pt(1)
    sh.shadow.inherit = False
    tf = sh.text_frame
    tf.clear()
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r = p0.add_run()
    r.text = txt
    set_run_font(r, FONT, 11, True, DARK)

# ================= 4. software intro page (idx 25) =================
s = slides[25]
for sh in list(iter_shapes(s.shapes)):
    if sh.has_text_frame and sh.text_frame.text.strip() == '软件方案介绍':
        del_shape(sh)
        break
sh = shape_by_name(s, 'Rectangle 3')
if sh is not None:
    tf = sh.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    paras = [
        '测试软件：采用NI的软件测试平台LabVIEW开发应用程序。',
        '系统操作简单：可记录所有的测试数据，实现用户的权限管理、机种管理、条码管控、'
        '参数设定、测试步骤的调整，并可对接MES系统，实现数据的集中管理。',
    ]
    first = True
    for txt in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        split_lead(p_init_text(p, txt), 15, 15, NAVY)
# move LabVIEW / Vision logos below the text block
for nm in ('图片 37', '图片 40'):
    pic = shape_by_name(s, nm)
    if pic is not None:
        pic.top = Inches(2.35)

# ================= 5. operation flow text page (idx 30) =================
s = slides[30]
sh = shape_by_name(s, '文本框 2')
if sh is not None:
    for p in sh.text_frame.paragraphs:
        runs = p.runs
        if not runs:
            continue
        sz = runs[0].font.size
        if sz is not None and sz.pt >= 14:           # section heads
            for r in runs:
                set_run_font(r, FONT, 15, True, NAVY)
        else:
            split_lead(p, 12, 12)

# ================= 6. after-sales page (idx 32) =================
s = slides[32]
sh = shape_by_name(s, '文本框 4')
if sh is not None:
    for p in sh.text_frame.paragraphs:
        runs = p.runs
        if not runs:
            continue
        full = ''.join(r.text for r in runs).strip()
        if re.match(r'^\d\.', full):                  # numbered section heads
            for r in runs:
                set_run_font(r, FONT, 14.5, True, NAVY)
        else:
            split_lead(p, 13.5, 13.5)

# ================= 7. dev-schedule page (idx 4) =================
s = slides[4]
sh = shape_by_name(s, '文本框 3')
if sh is not None:
    for i, p in enumerate(sh.text_frame.paragraphs):
        for r in p.runs:
            set_run_font(r, FONT, 16, i == 0, NAVY if i == 0 else DARK)
sh = shape_by_name(s, '文本框 6')
if sh is not None:
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            set_run_font(r, FONT, 18, True, NAVY)
# note: 矩形标注 5 sits ABOVE 文本框 6 in z-order — do not fill it,
# a solid fill would cover the callout text.

# ================= 8. recolor noisy red / blue text =================
RED_MAP = {5: '333333', 12: GRAY, 18: GRAY, 30: NAVY, 33: GRAY}
for idx, new in RED_MAP.items():
    for r in iter_runs(slides[idx]):
        if run_rgb(r) == 'FF0000':
            r.font.color.rgb = RGBColor.from_string(new)
# equipment-list pointer: red -> accent blue
for r in iter_runs(slides[15]):
    if run_rgb(r) == 'FF0000':
        set_run_font(r, FONT, 12, True, BLUE)
# operation-flow body: heavy blue bold -> regular dark with bold lead
sh = shape_by_name(slides[30], '文本框 2')
if sh is not None:
    for p in sh.text_frame.paragraphs:
        runs = p.runs
        if runs and run_rgb(runs[0]) == '0070C0':
            split_lead(p, 12, 12)

# ================= 9. NEW capability overview slide =================
DAVIS = prs.slides[4].slide_layout
s = prs.slides.add_slide(DAVIS)
for ph in list(s.placeholders):
    del_shape(ph)
add_label(s, 0.67, 0.16, 8.9, 0.5, '方案概览-核心技术能力', 20, True, NAVY)

cards = [
    ('01  全通路音频性能测试', BLUE, [
        'APx515 + SWM12/SWF12切换盒',
        '7路输入 / 11路输出 + SPDIF全覆盖',
        'SNR、THD+N、频响、增益、Mute',
        '判定能力至 SNR ≥ 114dB']),
    ('02  mV级电压精密巡检', GREEN_L, [
        'GDM-8352：5½位、0.012%精度',
        '30+测试点，0.67V ~ 48V',
        'Relay 32路自动切换巡检',
        'NPLC工频抑制·屏蔽双绞布线']),
    ('03  高精度时钟测量', YELLOW_L, [
        '53220A：12位/秒、100ps分辨率',
        '8路时钟 32.768kHz ~ 25MHz',
        'RTC时钟 ±2Hz 判定能力',
        '差分时钟经缓冲电路测量']),
    ('04  系统级功能覆盖', ORANGE_L, [
        'Ethernet/SSH指令，17类系统项',
        'SOC/DSP/DDR/eMMC/RTC/PMIC',
        'WiFi/BT/A2B/Y-Link/MIDI/USB',
        '与现有P35测试程序同源移植']),
    ('05  自动化治具平台', '7030A0', [
        '针床压接 + 气缸自动压合',
        '主板+IO板一次装夹全测',
        '模块化针床，快速换型',
        '目标节拍 ≤ 3.5min/板']),
    ('06  软件平台与验证体系', NAVY, [
        'LabVIEW平台·仪器驱动层解耦',
        '国产备选仪器可直接替换',
        'CSV配置·MES对接·SPC统计',
        'GR&R<10%·误判率≤0.5%门槛']),
]
CW, CH, HH = 3.00, 2.45, 0.42
xs = [0.35, 3.50, 6.65]
ys = [0.95, 3.60]
for i, (head, hc, lines) in enumerate(cards):
    x = xs[i % 3]
    yy = ys[i // 3]
    add_box(s, x, yy, CW, HH, head, 12.5, hc, hc, True,
            shape=MSO_SHAPE.RECTANGLE, color='FFFFFF', align=PP_ALIGN.LEFT)
    body = add_box(s, x, yy + HH, CW, CH - HH, '', 10.5, 'FFFFFF', 'D9D9D9',
                   anchor=MSO_ANCHOR.TOP)
    tf = body.text_frame
    first = True
    for ln in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(6)
        r = p.add_run()
        r.text = '▪ ' + ln
        set_run_font(r, FONT, 10.5, False, '404040')
add_box(s, 0.35, 6.30, 9.30, 0.60,
        '六大能力均基于现有测试平台与现有P35测试程序构建，开发风险低、周期可控（10-12周交付）。',
        12, YELLOW_F, YELLOW_L, True)

# ================= 10. global font normalization =================
for slide in prs.slides:
    for r in iter_runs(slide):
        set_run_font(r, FONT)

# ================= 11. title normalization =================
H_LIMIT = Inches(0.9)
T_LIMIT = Inches(0.78)
for idx, slide in enumerate(prs.slides):
    if idx in (0, 33):        # cover & closing (pre-reorder indices)
        continue
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if not txt or '国产备选' in txt:
            continue
        try:
            if sh.top is None or sh.top > T_LIMIT:
                continue
            if sh.height is not None and sh.height > H_LIMIT:
                continue
        except Exception:
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                set_run_font(r, FONT, 20, True, NAVY)

# ================= 12. cover styling (idx 0) =================
s = slides[0]
for sh in iter_shapes(s.shapes):
    if not sh.has_text_frame:
        continue
    t = sh.text_frame.text.strip()
    if t == 'P35 PCBA测试方案':
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                set_run_font(r, FONT, 40, True, NAVY)
    elif t == '深圳群晟':
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                set_run_font(r, FONT, 40, True, '0070C0')
add_label(s, 0.67, 5.80, 8.86, 0.45,
          '全自动针床压接式PCBA功能测试系统 ｜ 电压 · 时钟 · 系统功能 · 音频性能',
          15, False, GRAY, PP_ALIGN.CENTER)
add_label(s, 0.67, 6.35, 8.86, 0.35, '深圳市群晟科技有限公司 · 2026年6月',
          12, False, '8C8C8C', PP_ALIGN.CENTER)

# ================= 13. closing slide fonts (idx 33) =================
s = slides[33]
for sh in iter_shapes(s.shapes):
    if not sh.has_text_frame:
        continue
    t = sh.text_frame.text.strip()
    if t.startswith('以最优质'):
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                set_run_font(r, FONT, 32, True, NAVY)
    elif t == 'Q&A':
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                set_run_font(r, FONT, 44, True, NAVY)
    elif t.startswith('深圳市群晟科技'):
        for i, p in enumerate(sh.text_frame.paragraphs):
            for r in p.runs:
                set_run_font(r, FONT, 18 if i == 0 else 13, i == 0,
                             NAVY if i == 0 else '333333')
    elif t.startswith('深圳'):
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                set_run_font(r, FONT, 14, False, GRAY)

# ================= 14. reorder: capability slide after TOC =================
sldIdLst = prs.slides._sldIdLst
elems = list(sldIdLst)
order = [0, 1, 2, 34] + list(range(3, 34))
for i in order:
    e = elems[i]
    sldIdLst.remove(e)
    sldIdLst.append(e)

prs.save(DST)
print('saved:', DST, '| slides:', len(list(prs.slides)))
