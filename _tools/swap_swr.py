# -*- coding: utf-8 -*-
"""Round-4: replace ABTEC SWM12/SWF12 switchers with Audio Precision SWR-2755M/F.
Drops the DB25-USB comm-box (AP switchers are USB-controlled by APx500 directly).
SRC=v3 -> DST=v4."""
import sys
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

SRC = r"P:\P35\_tools\P35_v3_preview.pptx"
DST = sys.argv[1] if len(sys.argv) > 1 else r"P:\P35\_tools\P35_v4_preview.pptx"

FONT = '微软雅黑'
NAVY = '1F4E79'
BLUE = '2E75B6'
LIGHT = 'DEEBF7'
GRAY = '595959'
DARK = '262626'

prs = Presentation(SRC)
slides = list(prs.slides)
# v3 order (0-based):
# 0封面 1版本 2目录 3能力总览 4客户需求 5进度 6治具外观 7治具参考 8设计思路
# 9系统框图 10音频框架 11电压 12时钟 13音频明细 14系统明细 15节拍 16清单
# 17选型对比 18APx515 19SWM12 20SWF12 21DB25 22GDM 23 53220A 24电脑电源
# 25软件架构 26软件简介 27主界面 28调试 29数据保存 30实施计划 31操作流程
# 32流程图 33售后 34QA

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

def del_shape(sh):
    sh._element.getparent().remove(sh._element)

def set_cell(cell, text, size=9.5, bold=False, color='000000',
             align=None):
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    first = True
    for ln in str(text).split('\n'):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        if align:
            p.alignment = align
        r = p.add_run()
        r.text = ln
        set_run_font(r, FONT, size, bold, color)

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

def add_box(s, l, t, w, h, text, size=12, fill=LIGHT, line=BLUE, bold=False,
            color=DARK):
    sp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t),
                            Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = RGBColor.from_string(fill)
    sp.line.color.rgb = RGBColor.from_string(line)
    sp.line.width = Pt(1)
    sp.shadow.inherit = False
    tf = sp.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(45720)
    tf.margin_top = tf.margin_bottom = Emu(18288)
    first = True
    for ln in text.split('\n'):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = ln
        set_run_font(r, FONT, size, bold, color)
    return sp

# ============ 1. global model-name replacement ============
REPL = [('SWM12/SWF12', 'SWR-2755M/F'),
        ('SWM12', 'SWR-2755M'),
        ('SWF12', 'SWR-2755F')]
for slide in prs.slides:
    for r in iter_runs(slide):
        t = r.text
        for old, new in REPL:
            if old in t:
                t = t.replace(old, new)
        if t != r.text:
            r.text = t

# ============ 2. audio framework diagram (idx 10) ============
s = slides[10]
for sh in iter_shapes(s.shapes):
    if not sh.has_text_frame:
        continue
    txt = sh.text_frame.text
    if '通讯盒DB25-USB' in txt:
        tf = sh.text_frame
        tf.clear()
        for i, ln in enumerate(('APx500软件直接程控', '(USB·切换与测量同步)')):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = ln
            set_run_font(r, FONT, 9, False, DARK)
for r in iter_runs(s):
    if 'DB25-USB通讯盒程控' in r.text:
        r.text = r.text.replace('3.切换盒由工控机经DB25-USB通讯盒程控；',
                                '3.切换盒由APx500软件经USB直接程控，与测量序列同步；')

# ============ 3. system block diagram bottom note (idx 9) ============
for r in iter_runs(slides[9]):
    if 'DB25-USB（切换盒）' in r.text:
        r.text = (r.text.replace('APx500 API（音频分析仪）',
                                 'APx500 API（音频分析仪+切换盒）')
                       .replace('｜DB25-USB（切换盒）', ''))

# ============ 4. equipment list (idx 16): drop DB25 row, renumber ============
for sh in iter_shapes(slides[16].shapes):
    if getattr(sh, 'has_table', False) and sh.has_table:
        t = sh.table
        # find the comm-box row
        drop = None
        for ri, row in enumerate(t.rows):
            if '通讯盒' in row.cells[1].text:
                drop = ri
                break
        if drop is not None:
            tbl = t._tbl
            trs = tbl.findall(qn('a:tr'))
            tbl.remove(trs[drop])
        for ri, row in enumerate(t.rows):
            if ri == 0:
                continue
            set_cell(row.cells[0], str(ri), 10, False, '000000',
                     align=PP_ALIGN.CENTER)
        # remark for SWR rows
        for row in t.rows:
            if 'SWR-2755M' == row.cells[2].text.strip():
                set_cell(row.cells[4], 'APx515输出→UUT各音频输入，APx500程控', 10)
            if 'SWR-2755F' == row.cells[2].text.strip():
                set_cell(row.cells[4], 'UUT各音频输出→APx515输入，APx500程控', 10)
        break

# ============ 5. selection comparison (idx 17) ============
for sh in iter_shapes(slides[17].shapes):
    if getattr(sh, 'has_table', False) and sh.has_table:
        t = sh.table
        for row in t.rows:
            if row.cells[0].text.strip() == '音频切换盒':
                set_cell(row.cells[1], 'Audio Precision\nSWR-2755M/F')
                set_cell(row.cells[2], '爱普泰科 SWM12/SWF12\n（X32产线同款）')
                set_cell(row.cells[3],
                         '主选为APx515原厂配套，APx500软件USB直接程控、免通讯盒；'
                         '备选需DB25-USB通讯盒程控，驱动层已有成熟代码')
                break
        break

# ============ 6. rebuild switcher page (idx 19) ============
s = slides[19]
for sh in list(iter_shapes(s.shapes)):
    try:
        del_shape(sh)
    except Exception:
        pass
add_label(s, 0.67, 0.16, 8.9, 0.5,
          '测试方案介绍-主件仪器：音频切换盒SWR-2755M/F', 20, True, NAVY)
add_label(s, 0.50, 0.95, 9.1, 0.45,
          'Audio Precision SWR-2755系列（APx515原厂配套音频切换盒）', 18, True, '0E6EB9')
add_label(s, 0.50, 1.55, 9.1, 3.0,
          '● SWR-2755M（输出切换器）：12通道XLR（公），将APx515两路输出切换至UUT 7路音频输入；\n'
          '● SWR-2755F（输入切换器）：12通道XLR（母），将UUT 11路音频输出切换回APx515两路输入；\n'
          '● 单台12通道即可覆盖本产品全部音频输入/输出，支持多台菊花链级联扩展通道；\n'
          '● 密封继电器切换，串扰及THD+N贡献远低于本产品测试限值，不影响音频指标判定；\n'
          '● 由APx500软件/API经USB直接程控，切换动作与测量序列原生同步，免外置通讯盒及自编驱动。',
          14)
add_box(s, 0.50, 4.75, 9.1, 1.9,
        '选型理由：\n'
        '1.与APx515同厂（Audio Precision）原生配套，在APx500测量序列内直接调用，集成开发量最小；\n'
        '2.系统组成简化：免DB25-USB通讯盒，连接与故障点更少，可靠性更高；\n'
        '3.国产备选：爱普泰科SWM12/SWF12（X32产线同款，需DB25-USB通讯盒程控，驱动层已有成熟代码）。',
        12)

# ============ 7. software architecture driver box (idx 25) ============
for sh in iter_shapes(slides[25].shapes):
    if sh.has_text_frame and '切换盒驱动' in sh.text_frame.text:
        tf = sh.text_frame
        tf.clear()
        for i, ln in enumerate(('切换盒控制', 'APx500 API', 'SWR-2755M/F')):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = ln
            set_run_font(r, FONT, 9.5, False, DARK)
        break

# ============ 8. delete SWF12 page (idx 20) & DB25 page (idx 21) ============
sldIdLst = prs.slides._sldIdLst
elems = list(sldIdLst)
R = qn('r:id')
for i in (21, 20):
    prs.part.drop_rel(elems[i].get(R))
    sldIdLst.remove(elems[i])

prs.save(DST)
print('saved:', DST, '| slides:', len(list(prs.slides)))
