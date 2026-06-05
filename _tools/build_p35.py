# -*- coding: utf-8 -*-
"""Transform X32 V4 test plan PPT into P35 PCBA test plan (in place, same format)."""
import sys
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

SRC = r"P:\P35\_tools\X32_V4_backup.pptx"
DST = sys.argv[1] if len(sys.argv) > 1 else r"P:\P35\_tools\P35_preview.pptx"

prs = Presentation(SRC)

# ---------------- helpers ----------------
def set_run_font(run, name='微软雅黑', size=None, bold=None, color=None):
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

def replace_para(slide, needle, newtext, exact=False, first_only=True):
    """Replace whole paragraph text where needle matches; keep first run's format."""
    hit = False
    for sh in iter_shapes(slide.shapes):
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            runs = p.runs
            if not runs:
                continue
            full = ''.join(r.text for r in runs)
            ok = (full.strip() == needle) if exact else (needle in full)
            if ok:
                for r in runs:
                    r.text = ''
                runs[0].text = newtext
                hit = True
                if first_only:
                    return True
    return hit

def rewrite_tf(shape, paras, font='微软雅黑'):
    """paras: list of (text, size, bold, color or None)"""
    tf = shape.text_frame
    tf.clear()
    first = True
    for text, size, bold, color in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        r = p.add_run()
        r.text = text
        set_run_font(r, font, size, bold, color)

def set_cell(cell, text, size=10, bold=False, color=None, font='微软雅黑',
             align=None, anchor=MSO_ANCHOR.MIDDLE):
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    cell.vertical_anchor = anchor
    cell.margin_left = Emu(27432)
    cell.margin_right = Emu(27432)
    cell.margin_top = Emu(9144)
    cell.margin_bottom = Emu(9144)
    first = True
    for ln in str(text).split('\n'):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        if align:
            p.alignment = align
        r = p.add_run()
        r.text = ln
        set_run_font(r, font, size, bold, color)

def del_table_rows(table, row_indices):
    tbl = table._tbl
    trs = tbl.findall(qn('a:tr'))
    for i in sorted(row_indices, reverse=True):
        tbl.remove(trs[i])

def fill_table(table, data, header_size=10, body_size=9, col_align=None):
    for ri, row in enumerate(data):
        for ci, val in enumerate(row):
            cell = table.rows[ri].cells[ci]
            if ri == 0:
                set_cell(cell, val, header_size, True, 'FFFFFF', align=PP_ALIGN.CENTER)
            else:
                al = (col_align[ci] if col_align else None)
                set_cell(cell, val, body_size, False, '000000', align=al)

def add_box(s, l, t, w, h, text, size=12, fill='DEEBF7', line='2E75B6',
            bold=False, shape=MSO_SHAPE.ROUNDED_RECTANGLE, color='000000'):
    sp = s.shapes.add_shape(shape, Inches(l), Inches(t), Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = RGBColor.from_string(fill)
    sp.line.color.rgb = RGBColor.from_string(line)
    sp.line.width = Pt(1)
    sp.shadow.inherit = False
    tf = sp.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(27432)
    tf.margin_top = tf.margin_bottom = Emu(9144)
    first = True
    for ln in text.split('\n'):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = ln
        set_run_font(r, '微软雅黑', size, bold, color)
    return sp

def add_arrow(s, x1, y1, x2, y2, both=False, color='2E75B6', wpt=2.0):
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

def add_label(s, l, t, w, h, text, size=11, bold=False, color='000000',
              align=PP_ALIGN.LEFT, font='微软雅黑'):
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
        set_run_font(r, font, size, bold, color)
    return tb

DAVIS = prs.slides[4].slide_layout  # 'DAVIS' layout

def new_slide(title, title_size=20):
    s = prs.slides.add_slide(DAVIS)
    for ph in list(s.placeholders):
        del_shape(ph)
    add_label(s, 0.67, 0.16, 8.9, 0.5, title, title_size, False, '000000', font='等线')
    return s

slides = list(prs.slides)

# ================= 1. cover (idx 0) =================
s = slides[0]
replace_para(s, 'X32数字调音台测试方案', 'P35 PCBA测试方案')
replace_para(s, 'Ver:4.0', 'Ver:1.0')

# ================= 2. version table (idx 1) =================
s = slides[1]
for sh in iter_shapes(s.shapes):
    if sh.has_table:
        tbl = sh.table
        set_cell(tbl.rows[1].cells[0], 'Ver:1.0', 12, False, '000000', align=PP_ALIGN.CENTER)
        set_cell(tbl.rows[1].cells[1],
                 '初版：P35（主板+IO板）PCBA测试方案\n'
                 '1、音频测试：APx515音频分析仪+音频切换盒；\n'
                 '2、电压测试：GDM8352数字万用表+Relay切换板；\n'
                 '3、时钟速率测试：53220A频率计数器+Relay切换板；',
                 12, False, '000000')
        set_cell(tbl.rows[1].cells[2], '26.06.05', 12, False, '000000', align=PP_ALIGN.CENTER)
        del_table_rows(tbl, [2, 3, 4])
        break

# ================= 4. requirements (idx 3) =================
s = slides[3]
sh = shape_by_name(s, '文本框 5')
rewrite_tf(sh, [
    ('1.P35（主板+IO板）PCBA功能测试，覆盖电源电压、时钟频率、系统功能及音频性能指标；', 14, False, None),
    ('2.音频测试：Audio Precision APx515音频分析仪 + 音频切换盒（SWM12/SWF12）扩展通道；', 14, False, None),
    ('3.电压测试：GDM8352数字万用表，经订制Relay切换板巡检30+个电压测试点；', 14, False, None),
    ('4.时钟速率测试：选用Keysight 53220A通用频率计数器，经Relay切换板切换8路时钟测试点；', 14, False, None),
    ('5.UUT系统项测试通过Ethernet（SSH）下发指令，软件与现有PCBA测试平台兼容；', 14, False, None),
    ('6.治具为针床压接式设计，气缸自动压合，主板+IO板一次装夹完成全部测试。', 14, False, None),
])
cov = [
    ['NO.', '模块/类别', '测试内容', '测试能力', '测试资源'],
    ['1', '电源电压', '主板+IO板30+个电压测试点（0.67V~48V）', '☑ 是', 'GDM8352+Relay切换板'],
    ['2', '时钟CLOCK', '8路时钟频率测量（32.768kHz~25MHz）', '☑ 是', '53220A+Relay切换板'],
    ['3', '模拟音频输入', 'GTR1/2、MIC（各高/低增益）、RETURN1-4', '☑ 是', 'APx515+SWM12'],
    ['4', '模拟音频输出', 'FX SEND1-4、XLR、1/4"、HP（Inst/Line/Mute）', '☑ 是', 'APx515+SWF12'],
    ['5', 'SPDIF', 'SPDIF IN→OUT数字环回电平', '☑ 是', 'APx515数字接口'],
    ['6', 'USB', 'USB-C音频设备识别、USB-A VBUS过流保护', '☑ 是', 'SSH+Relay'],
    ['7', 'MIDI', 'MIDI收发环回', '☑ 是', 'SSH指令'],
    ['8', 'WiFi/BT', 'WiFi模块通讯、蓝牙模块检测', '☑ 是', 'SSH指令'],
    ['9', 'A2B/Y-Link', 'A2B I2C/SPI通讯、Y-Link通讯、24V/5V供电', '☑ 是', 'SSH+GDM8352'],
    ['10', 'DSP/DDR', 'DSP ID、DDR3 RAM Test、DDR4 memtester', '☑ 是', 'SSH指令'],
    ['11', 'eMMC/SD', '器件识别与状态读取', '☑ 是', 'SSH指令'],
    ['12', 'RTC', 'RTC型号/走时校验、32.768kHz时钟输出', '☑ 是', 'SSH+53220A'],
    ['13', 'SOC/固件', 'SOC ID/版本/SN、固件版本、PMIC读取', '☑ 是', 'SSH指令'],
    ['14', 'Jack Sense', '全部插孔在位状态检测', '☑ 是', '需1/4"TRS插头辅助'],
    ['15', 'Control Sense', '表情踏板ADC、Drum触发ADC', '☑ 是', '10kΩ TRS插头辅助'],
    ['16', '48V幻象电源', '48V开/关控制及电压检测', '☑ 是', 'GDM8352'],
    ['17', '关断功能', '11V/12V硬件关断逻辑（程控电源调压）', '☑ 是', '程控电源+FPGA'],
    ['18', '接地Lift', 'XLR PIN1对地阻抗（1kΩ/短路）', '☑ 是', 'GDM8352电阻档'],
    ['19', 'LED/LCD/按键', 'PCBA阶段无UI器件，不在本方案范围', '☐ 否', '整机阶段测试'],
]
for sh in iter_shapes(s.shapes):
    if sh.has_table:
        t = sh.table
        widths = [0.45, 1.15, 3.5, 0.85, 1.85]
        for i, w in enumerate(widths):
            t.columns[i].width = Inches(w)
        sh.width = Inches(sum(widths))
        sh.top = Inches(2.78)
        fill_table(t, cov, header_size=9, body_size=8,
                   col_align=[PP_ALIGN.CENTER, None, None, PP_ALIGN.CENTER, None])
        for r in t.rows:
            r.height = Inches(0.2)
        break
for nm in ('图片 6', '图片 7'):
    p = shape_by_name(s, nm)
    if p is not None:
        del_shape(p)

# ================= 6. fixture appearance (idx 5) =================
s = slides[5]
replace_para(s, '测试方案介绍-设备外观', '测试方案介绍-测试治具外观')
p = shape_by_name(s, '图片 4')
if p is not None:
    del_shape(p)
s.shapes.add_picture(r'P:\P35\shared image.jpg', Inches(0.3), Inches(1.45),
                     Inches(5.9), Inches(4.8))
replace_para(s, '正面', '治具照片', exact=True)
for sh in iter_shapes(s.shapes):
    if sh.has_text_frame and sh.text_frame.text.strip() == '治具照片':
        sh.width = Inches(1.6)
        sh.left = Inches(2.6)
        break
sh = shape_by_name(s, '文本框 3')
sh.left = Inches(6.4)
sh.width = Inches(3.4)
rewrite_tf(sh, [
    ('结构说明：', 18, True, None),
    ('1.治具为针床压接式设计，主板+IO板共用一套治具，一次装夹；', 12, False, 'FF0000'),
    ('2.双手按下启动按钮，气缸自动压合，探针接触PCBA测试点；', 12, False, 'FF0000'),
    ('3.治具与仪器集成于标准测试架内；', 12, False, 'FF0000'),
    ('4.更换产品仅需更换治具针床模块及程序，平台可兼容同系列产品。', 12, False, 'FF0000'),
])

# ================= 9. system block diagram (idx 14) =================
s = slides[14]
replace_para(s, '音频分析仪ABTEC-A8', '音频分析仪APx515')
replace_para(s, 'IT7222', '程控电源E3631A+E3634A')
replace_para(s, '数字音频通讯盒', '频率计数器53220A')
replace_para(s, '音频开关盒', '音频切换盒SWM12/SWF12', exact=True)
replace_para(s, '智能相机', '数字万用表GDM8352', exact=True)
replace_para(s, '控制箱（Interface 板）', '控制箱(Interface+Relay切换板)')
replace_para(s, 'UUT', 'UUT：P35主板+IO板', exact=True)
replace_para(s, '测试工装', '测试治具', exact=True)
# shrink font in small diagram boxes whose new text is longer
LONGTXT = ('程控电源E3631A+E3634A', '音频切换盒SWM12/SWF12', '控制箱(Interface+Relay切换板)',
           '频率计数器53220A', '数字万用表GDM8352', 'UUT：P35主板+IO板', '音频分析仪APx515')
for sh in iter_shapes(s.shapes):
    if sh.has_text_frame and sh.text_frame.text.strip() in LONGTXT:
        for p_ in sh.text_frame.paragraphs:
            for r_ in p_.runs:
                r_.font.size = Pt(10)

# ================= 15. main equipment list (idx 16) =================
s = slides[16]
eq = [
    ['序号', '项目', '型号(接口)', '数量', '备注'],
    ['1', '工控机+显示器', '研华AIMB-506G2/I7-9700/32G/SSD', '1', 'Dell显示器、WIN11'],
    ['2', '音频分析仪', 'Audio Precision APx515', '1', '2通道模拟+数字(SPDIF)接口'],
    ['3', '音频切换盒-输出', 'SWM12', '1', 'APx515输出→UUT各音频输入'],
    ['4', '音频切换盒-输入', 'SWF12', '1', 'UUT各音频输出→APx515输入'],
    ['5', '音频开关通讯盒', 'DB25-USB', '1', '切换盒程控'],
    ['6', '数字万用表', 'GW Instek GDM-8352', '1', '5½位双显示，电压测试'],
    ['7', '通用频率计数器', 'Keysight 53220A', '1', '350MHz，时钟速率测试'],
    ['8', 'Relay切换板', '订制（电压32路+时钟8路）', '2', '受控制箱Interface板控制'],
    ['9', '直流程控电源', 'E3631A+E3634A（或同等）', '2', 'UUT供电、关断测试调压'],
    ['10', '测试治具（针床）', '订制', '1', '主板+IO板测试点压接'],
    ['11', '气动压合结构', '订制', '1', '自动压合/抬起'],
    ['12', '扫码枪', 'Minde ES4650GHD', '1', '主板/IO板SN扫描'],
    ['13', '控制箱', '订制Interface板', '1', 'Relay控制、气缸控制、治具IO'],
    ['14', '线材及其它配件', '订制', '1', '含1/4"TRS辅助插头(10kΩ)'],
    ['15', '测试软件开发', '订制', '1', '兼容现有平台，SSH控制UUT'],
]
for sh in iter_shapes(s.shapes):
    if sh.has_table:
        t = sh.table
        del_table_rows(t, [16, 17])
        fill_table(t, eq, header_size=11, body_size=10,
                   col_align=[PP_ALIGN.CENTER, None, None, PP_ALIGN.CENTER, None])
        break

# ================= SWM12 / SWF12 / PC pages =================
replace_para(slides[18], '音频输出开关SWM12*4', '测试方案介绍-主件仪器：音频切换盒-输出SWM12')
sh18 = shape_by_name(slides[18], 'Rectangle 2')
if sh18 is not None:
    rewrite_tf(sh18, [('测试方案介绍-主件仪器：音频切换盒-输出SWM12', 20, False, None)], font='黑体')
sh19 = shape_by_name(slides[19], 'Rectangle 2')
if sh19 is not None:
    rewrite_tf(sh19, [('测试方案介绍-主件仪器：音频切换盒-输入SWF12', 20, False, None)], font='黑体')

s = slides[21]
replace_para(s, '电脑、相机及电源等', '测试方案介绍-主件仪器：电脑及电源等')
p = shape_by_name(s, '图片 5')
if p is not None:
    del_shape(p)
p = shape_by_name(s, '矩形 15')
if p is not None:
    del_shape(p)
replace_para(s, 'IT可编程电源', '直流程控电源', exact=True)

# ================= operation flow text (idx 30) =================
s = slides[30]
sh = shape_by_name(s, '文本框 2')
B, C0 = True, '0070C0'
rewrite_tf(sh, [
    ('开机', 15, True, None),
    ('1. 连接电源：设备接入电源，确认程控电源、APx515、GDM8352、53220A等仪器正常上电。', 12, True, C0),
    ('2. 连接气源：气动系统接入治具气源接口，气压调至要求范围。', 12, True, C0),
    ('3. 开启电源：开启测试架总电源，启动工控机，仪器自检。', 12, True, C0),
    ('4. 登录系统：打开测试软件，输入用户名和密码登录，选择P35机种程序。', 12, True, C0),
    ('测试准备', 15, True, None),
    ('1. 扫描条码：扫描主板及IO板SN条码；', 12, True, C0),
    ('2. 放置PCBA：将主板+IO板放入治具定位柱定位；', 12, True, C0),
    ('3. 启动测试：双手按下“启动”按钮，气缸自动压合，系统自动开始测试。', 12, True, C0),
    ('测试过程（详见下一页图文）', 15, True, 'FF0000'),
    ('1. 自动测试：软件按顺序自动执行 上电→电压巡检→时钟测量→系统项(SSH)→音频性能测试；', 12, True, C0),
    ('2. 交互测试：需人工辅助时（1/4"TRS插头插拔等Jack/Control Sense项），画面提示作业员操作；', 12, True, C0),
    ('3. 异常处理：测试FAIL时系统自动报警并标红，根据提示进行处理，必要时停止测试；', 12, True, C0),
    ('4. 测试结束：气缸自动抬起，测试结果自动保存并可上传MES，PCBA按PASS/FAIL分类放置。', 12, True, C0),
    ('关机', 15, True, None),
    ('1. 关闭系统：退出测试软件，关闭工控机及各仪器电源。', 12, True, C0),
    ('2. 断开电源和气源：长期不用时拔掉电源插头，关闭气源阀门。', 12, True, C0),
])

# ================= flow diagram (idx 31) =================
s = slides[31]
replace_para(s, '载有待测物X32载板自动流入到测试工装内；', '扫描条码，将P35主板+IO板放入治具定位针床；')
replace_para(s, '启动测试：自动对插，自动测试无需操作员协助部分', '双手按下启动按钮，气缸自动压合，开始自动测试')
replace_para(s, '1.数字和模拟信号通路、默认位置音频参数2.LED\\LCD、SD、不同输入电压工作状态',
             '1.电压巡检、时钟测量、系统项（SSH指令）；2.SPDIF环回及模拟音频通路性能测试')
replace_para(s, '如：旋钮、推子、按钮功能测试。', '如：1/4"TRS插头插拔（Jack/Control Sense测试）。')
replace_para(s, '自动退出插头，显示测试结果，根据测试结果分类，X32自动回流至现有生产线体',
             '气缸自动抬起，显示并保存测试结果，PCBA按PASS/FAIL分类放置')
for nm in ('图片 16', '图片 24'):
    p = shape_by_name(s, nm)
    if p is not None:
        del_shape(p)

# ================= NEW SLIDES =================
IMG = r'P:\P35\_tools\img'

# ---- A. fixture reference (idx 34) ----
s = new_slide('测试方案介绍-测试治具参考（现有YGG治具方案）')
s.shapes.add_picture(IMG + r'\s2_Picture_22.jpg', Inches(0.4), Inches(1.1), Inches(4.1), Inches(3.55))
s.shapes.add_picture(IMG + r'\s2_Picture_2.png', Inches(4.9), Inches(1.1), Inches(4.7), Inches(2.9))
add_box(s, 0.5, 4.75, 3.9, 0.4, '气动压合治具3D设计（参考）', 12, 'FFF2CC', 'BF9000')
add_box(s, 5.2, 4.1, 4.1, 0.4, '现有YGG测试架实拍', 12, 'FFF2CC', 'BF9000')
add_label(s, 0.5, 5.3, 9.1, 1.9,
          '治具设计思路：\n'
          '1.针床探针对位主板/IO板全部测试点（电压TP、时钟TP，详见《P35 Main and IO board test points》）；\n'
          '2.气缸压合自动对插，避免人工插拔损伤连接器，提升一致性与节拍；\n'
          '3.音频接口（GTR1/2、MIC、RETURN1-4、SEND1-4、XLR、1/4"、HP、SPDIF）经治具线束引出至音频切换盒；\n'
          '4.治具针床模块化设计，更换针床模块及程序即可兼容同系列产品。', 12)

# ---- B. design concept (idx 35) ----
s = new_slide('测试方案介绍-总体设计思路')
steps = ['上电&扫码', '电压巡检\nGDM8352', '时钟测量\n53220A', '系统项测试\nSSH指令', '音频性能\nAPx515', '结果判定\n保存/上传']
x = 0.42
for i, st in enumerate(steps):
    add_box(s, x, 1.2, 1.32, 0.95, st, 11, 'DEEBF7', '2E75B6', bold=True)
    if i < len(steps) - 1:
        add_arrow(s, x + 1.32, 1.68, x + 1.62, 1.68)
    x += 1.62
add_label(s, 0.5, 2.6, 9.1, 4.3,
          '分层测试设计思路：', 16, True, '0E6EB9')
add_label(s, 0.5, 3.1, 9.1, 3.9,
          '1.先静态后动态：上电后先确认全部电源电压正常，再测量时钟，最后进行系统与音频测试；\n'
          '   一旦前级失败立即停止，避免损坏并快速定位故障层级；\n'
          '2.仪器各司其职：APx515专注音频指标、GDM8352专注DC电压、53220A专注频率测量，\n'
          '   互不干扰，测试程序可优化并行节拍；\n'
          '3.通道复用降成本：30+电压点和8路时钟点通过订制Relay切换板复用一台仪器；\n'
          '   音频7路输入/11路输出通过SWM12/SWF12切换盒复用APx515双通道；\n'
          '4.平台化兼容：软件沿用现有测试平台架构，通过Ethernet（SSH）控制UUT执行系统项，\n'
          '   测试项可增删/禁用，数据支持TXT/CSV保存及MES上传；\n'
          '5.治具与仪器分离设计：仪器置于测试架内通用化，换产品仅换治具针床与程序。', 14)

# ---- C. audio test architecture (idx 36) ----
s = new_slide('测试方案介绍-音频测试框架图（APx515+切换盒）')
apx = add_box(s, 0.42, 1.55, 1.8, 3.1,
              'APx515\n音频分析仪\n\nOUT A/B\nIN A/B\nDIO(SPDIF)', 11, 'C5E0B4', '538135', bold=True)
add_box(s, 3.0, 0.75, 2.0, 0.55, '通讯盒DB25-USB\n(工控机USB控制)', 9, 'FFF2CC', 'BF9000')
swm = add_box(s, 3.0, 1.85, 2.0, 0.9, '音频切换盒\nSWM12（输出切换）', 10.5, 'DEEBF7', '2E75B6')
swf = add_box(s, 3.0, 3.6, 2.0, 0.9, '音频切换盒\nSWF12（输入切换）', 10.5, 'DEEBF7', '2E75B6')
uut = add_box(s, 5.85, 1.2, 3.6, 4.55, '', 10, 'FBE5D6', 'C55A11')
add_label(s, 6.0, 1.28, 3.3, 0.4, 'UUT：P35主板+IO板', 13, True, 'C55A11', PP_ALIGN.CENTER)
add_box(s, 6.05, 1.8, 3.2, 1.25, '音频输入（7路）\nGTR1 / GTR2 / MIC\nRETURN 1-4', 10, 'FFFFFF', 'C55A11')
add_box(s, 6.05, 3.45, 3.2, 1.25, '音频输出（11路）\nFX SEND1-4 / XLR L/R\n1/4" L/R / HP L/R', 10, 'FFFFFF', 'C55A11')
add_box(s, 6.05, 4.95, 3.2, 0.6, 'SPDIF IN / OUT', 10, 'FFFFFF', 'C55A11')
add_arrow(s, 2.22, 2.3, 3.0, 2.3)            # APx OUT -> SWM12
add_arrow(s, 5.0, 2.3, 6.05, 2.3)            # SWM12 -> UUT IN
add_arrow(s, 6.05, 4.05, 5.0, 4.05)          # UUT OUT -> SWF12
add_arrow(s, 3.0, 4.05, 2.22, 4.05)          # SWF12 -> APx IN
add_arrow(s, 4.0, 1.3, 4.0, 1.85)            # DB25 -> SWM12
add_arrow(s, 1.32, 4.65, 1.32, 5.25, wpt=1.5)
add_arrow(s, 1.32, 5.25, 6.05, 5.25, both=True, wpt=1.5)
add_label(s, 2.0, 5.32, 3.6, 0.35, 'SPDIF数字环回（APx515 DIO直连）', 9.5, False, '538135')
add_label(s, 0.42, 5.95, 9.16, 1.35,
          '设计说明：1.APx515双通道输出经SWM12切换至UUT 7路音频输入，UUT 11路音频输出经SWF12切换回APx515双通道输入，实现全通路覆盖；\n'
          '2.SPDIF数字环回经APx515标配数字接口直接测试；3.切换盒由工控机经DB25-USB通讯盒程控；\n'
          '测试项：RMS电平、SNR信噪比、THD+N（FFT频谱）、频响FR（20Hz-20kHz）、增益、Mute残余噪声、GTR输入8档阻抗。', 10.5)

# ---- D. voltage test design (idx 37) ----
s = new_slide('测试方案介绍-电压测试框架图（GDM8352+Relay切换板）')
add_box(s, 0.42, 1.15, 1.5, 0.8, '工控机\n(测试软件)', 11, 'C5E0B4', '538135', bold=True)
add_box(s, 2.65, 1.15, 1.85, 0.8, '数字万用表\nGDM-8352', 11, 'DEEBF7', '2E75B6', bold=True)
add_box(s, 5.2, 1.15, 1.95, 0.8, 'Relay切换板\n（32路→1）', 11, 'DEEBF7', '2E75B6', bold=True)
add_box(s, 7.85, 1.15, 1.75, 0.8, '治具针床\n探针→电压TP', 11, 'FBE5D6', 'C55A11', bold=True)
add_box(s, 5.2, 2.45, 1.95, 0.6, '控制箱Interface板', 10, 'FFF2CC', 'BF9000')
add_arrow(s, 1.92, 1.55, 2.65, 1.55)
add_label(s, 1.95, 1.18, 0.7, 0.3, 'USB', 9, False, '538135')
add_arrow(s, 5.2, 1.55, 4.5, 1.55)
add_arrow(s, 7.85, 1.55, 7.15, 1.55)
add_arrow(s, 6.17, 2.45, 6.17, 1.95)
add_arrow(s, 1.2, 1.95, 1.2, 2.75)
add_arrow(s, 1.2, 2.75, 5.2, 2.75)
add_label(s, 1.3, 2.78, 3.6, 0.3, 'USB/串口（Relay通道控制）', 9, False, '538135')
add_label(s, 0.42, 3.15, 9.16, 0.85,
          '设计说明：全部电压测试点经针床引至Relay切换板，逐路切换至GDM8352测量并自动判定上下限；GDM-8352为5½位双显示万用表（DCV基本精度0.012%，'
          'USB程控，最高320读数/秒）；Relay板选用信号继电器干接点切换，避免引入测量误差；48V/±12V/24V等较高电压与低压小信号分组布线。', 10)
vt = [
    ['测试点（代表）', '标称值', '容差', '说明'],
    ['TP_DSP_VREF / TP_VTT', '0.67V', '±0.10V', 'DSP基准/VTT'],
    ['TP_+1V0 / TP_VDD_SOC / TP_VDD_ARM', '1.0V / 0.9V', '±0.1V', 'SOC内核电源'],
    ['TP_DRAM_1V1 / TP_+1V2', '1.1V / 1.2V', '±0.1V', 'DRAM/1.2V电源'],
    ['TP_+1V35', '1.35V', '±0.15V', 'DDR电源'],
    ['TP_DSP_1V8 / TP_1V8 / TP_NVCC_1V8 / TP_VDD_1V8', '1.8V', '±0.15~0.2V', '1.8V组电源'],
    ['TP_DSP_3V3 / USB_VF', '3.3V', '±0.2V', '3.3V组电源'],
    ['TP_+5V / TP_+5VA_VREF / TP_+5VA1 / TP_+5V-A2B', '5.0V', '±0.2~0.5V', '5V组电源'],
    ['TP_+6V25', '6.25V', '±0.3V', '模拟供电'],
    ['TP_BL-LED+', '10.4V', '±0.5V', '背光电源'],
    ['TP_12V / TP_-12V', '±12V', '±0.6V', '模拟正负电源'],
    ['TP_-5VA', '-5.0V', '±0.2V', '模拟负电源'],
    ['TP_+24V-A2B / TP_+24V-A2B-1', '24V', '±0.5V', 'A2B总线供电'],
    ['TP_48V', '48V', '±1.6V', '幻象电源(开/关均测)'],
]
gf = s.shapes.add_table(len(vt), 4, Inches(0.42), Inches(4.1), Inches(9.16), Inches(2.9))
t = gf.table
for i, w in enumerate([4.1, 1.6, 1.5, 1.96]):
    t.columns[i].width = Inches(w)
fill_table(t, vt, header_size=10, body_size=8.5,
           col_align=[None, PP_ALIGN.CENTER, PP_ALIGN.CENTER, None])

# ---- E. clock test design (idx 38) ----
s = new_slide('测试方案介绍-时钟测试框架图（53220A频率计数器+Relay切换板）')
add_box(s, 0.42, 1.15, 1.5, 0.8, '工控机\n(测试软件)', 11, 'C5E0B4', '538135', bold=True)
add_box(s, 2.65, 1.15, 1.85, 0.8, '频率计数器\nKeysight 53220A', 11, 'DEEBF7', '2E75B6', bold=True)
add_box(s, 5.2, 1.15, 1.95, 0.8, 'Relay切换板\n（8路→1）', 11, 'DEEBF7', '2E75B6', bold=True)
add_box(s, 7.85, 1.15, 1.75, 0.8, '治具针床\n探针→时钟TP', 11, 'FBE5D6', 'C55A11', bold=True)
add_arrow(s, 1.92, 1.55, 2.65, 1.55)
add_label(s, 1.92, 1.18, 0.85, 0.3, 'USB/LAN', 8.5, False, '538135')
add_arrow(s, 5.2, 1.55, 4.5, 1.55)
add_arrow(s, 7.85, 1.55, 7.15, 1.55)
add_label(s, 0.42, 2.15, 9.16, 1.15,
          '仪器选型：Keysight 53220A通用频率计数器——频率范围0.1Hz~350MHz、12位/秒分辨率、单次时间间隔分辨率100ps、LAN/USB程控（LXI），'
          '覆盖本产品32.768kHz~25MHz全部时钟且平台余量充足（经济备选：GW Instek GFC-8270H）。\n'
          '设计说明：8路时钟TP经Relay切换板切换至计数器输入CH1；时钟探针引线尽量短并控制负载电容，差分/小摆幅时钟经治具内缓冲电路转换后测量，避免加载效应影响晶振。', 10)
ck = [
    ['测试点', '标称频率', '容差', '说明'],
    ['TP_CLK25M', '25MHz', '±300Hz', '主时钟'],
    ['TP_CLK22M6', '22.5792MHz', '±300Hz', '音频时钟（44.1kHz系）'],
    ['TP_CLK+H / TP_CLK-H', '8.192MHz', '±300Hz', 'A2B差分时钟（经缓冲）'],
    ['TP_FS', '48kHz', '±300Hz', 'TDM帧时钟/采样率'],
    ['TP_SCLK12288', '12.288MHz', '±300Hz', 'TDM位时钟（48kHz系）'],
    ['TP_CLKOUT1', '24MHz', '±500Hz', 'SOC CLKOUT1'],
    ['TP_CLKOUT2', '32.768kHz', '±2Hz', 'SOC CLKOUT2'],
    ['TP_RTC_CLK', '32.768kHz', '±4Hz', 'RTC时钟（SSH设置32K输出后测量）'],
]
gf = s.shapes.add_table(len(ck), 4, Inches(0.8), Inches(3.55), Inches(8.4), Inches(3.2))
t = gf.table
for i, w in enumerate([2.2, 1.7, 1.3, 3.2]):
    t.columns[i].width = Inches(w)
fill_table(t, ck, header_size=11, body_size=10,
           col_align=[None, PP_ALIGN.CENTER, PP_ALIGN.CENTER, None])

# ---- F. audio test detail (idx 39) ----
s = new_slide('测试方案介绍-音频测试项明细（APx515）')
au = [
    ['通路', '激励信号', '测试项', '限值参考', '备注'],
    ['SPDIF IN→SPDIF OUT', '1kHz -12dBFS', 'RMS电平', '-12±0.5dBFS', '数字环回'],
    ['GTR1/2 In(High)→SPDIF OUT', '1kHz 0.9Vpp', 'SNR、THD(FFT)、FR', 'SNR≥107.5dB；THD谱≤0.5%', '高增益档'],
    ['GTR1/2 In(Low)→SPDIF OUT', '1kHz 15Vpp', 'SNR、THD(FFT)、FR', 'SNR≥114dB', '低增益档'],
    ['GTR1/2 输入阻抗档', '20Hz-20kHz扫频', 'FR频响（8档）', '各档频响曲线判定', 'Impedance 0-7'],
    ['MIC In(High)→SPDIF OUT', '1kHz 1Vpp', 'SNR、THD(FFT)、FR', 'SNR≥98dB', '高增益档'],
    ['MIC In(Low)→SPDIF OUT', '1kHz 11.5Vpp', 'SNR、THD(FFT)、FR', 'SNR≥112dB', '低增益档'],
    ['MIC 增益步进', '1kHz，PreAmp +10dB', 'RMS电平', '-0.4±0.1dBFS', '增益精度'],
    ['RETURN1-4 In(High)→SPDIF OUT', '1kHz 1.2Vpp', 'SNR、THD(FFT)、FR', 'SNR≥104dB', '逐路测试'],
    ['RETURN1-4 In(Low)→SPDIF OUT', '1kHz 19Vpp', 'SNR、THD(FFT)、FR', 'SNR≥113dB', '逐路测试'],
    ['SPDIF In→FX SEND1-4', '1kHz 0dBFS', 'SNR、THD(FFT)、FR', 'SNR≥110dB', 'Instrument/Line两种模式'],
    ['SPDIF In→XLR OUT L/R', '1kHz 0dBFS', 'SNR、THD(FFT)、FR', 'SNR≥112~113dB', 'Instrument/Line两种模式'],
    ['SPDIF In→1/4" OUT L/R', '1kHz 0dBFS', 'SNR、THD(FFT)、FR', 'SNR≥113dB', 'Instrument/Line两种模式'],
    ['SPDIF In→HP OUT L/R', '1kHz 0dBFS', 'SNR、THD(FFT)、FR', 'SNR≥114dB', '耳机输出'],
    ['全部输出 Mute', '1kHz 0dBFS', '残余电平', '≤0.02~0.04Vpp', '逐路Mute验证'],
    ['GTR输入阻抗', '—', '输入阻抗', '按设计值判定', 'APx515阻抗测量'],
]
gf = s.shapes.add_table(len(au), 5, Inches(0.3), Inches(0.85), Inches(9.4), Inches(5.9))
t = gf.table
for i, w in enumerate([2.5, 1.45, 1.95, 1.9, 1.6]):
    t.columns[i].width = Inches(w)
fill_table(t, au, header_size=10, body_size=8.5)
add_label(s, 0.3, 6.85, 9.4, 0.5,
          '注：限值引用自现有P35 PCBA测试程序（test commands），最终以研发确认的SPEC为准；频响FR均为20Hz-20kHz。', 10, False, 'FF0000')

# ---- G. system test detail (idx 40) ----
s = new_slide('测试方案介绍-系统测试项明细（Ethernet/SSH指令）')
st = [
    ['类别', '测试项', '方法/指令', '判定'],
    ['SOC', 'SOC ID / 版本 / SN', 'cat /sys/devices/soc0/*', 'i.MX8MP / 1.1 / SN读取成功'],
    ['固件', '固件版本', 'manifest版本校验', '与目标版本一致'],
    ['DSP', 'DSP ID / DDR3 RAM Test', 'dspparam -i / dspparam -r 1', 'ID=28240cb / 返回0'],
    ['内存', 'DDR4测试', 'memtester', '所有项ok'],
    ['存储', 'eMMC/SD识别与状态', 'fdisk -l / mmc status', '类型与状态正常'],
    ['PMIC', 'PCA9450读取', 'i2cget 0x31', '正常应答'],
    ['RTC', '型号/走时校验', 'hwclock / date', 'rtc-pcf85063，走时正常'],
    ['MIDI', '收发环回', 'emc-midi-loopback', 'successfully'],
    ['UI', 'UI FPGA / UI I2C', 'fpgatransfer / i2ctransfer', 'ack_P35UI / device id'],
    ['无线', 'WiFi模块 / 蓝牙', 'check_wifi_module_comms.sh / hciconfig', 'pass / 模块信息正常'],
    ['A2B', 'A2B I2C / SPI通讯', 'i2ctransfer / fpgatransfer', '应答0xad'],
    ['Y-Link', '与X22通讯', 'i2ctransfer', '应答0xad'],
    ['Jack Sense', '全部插孔在位检测', 'jack_sense（人工插入1/4"插头）', '状态=1'],
    ['Control Sense', '踏板ADC / Drum ADC', 'EXP_FS_OUT_ADC / read_drum_ADC', 'ADC值在范围内'],
    ['电源管理', '48V幻象电源 / USB-A保护', '48V使能+GDM8352 / Relay短路VBUS', '48±1.6V / 保护动作&恢复'],
    ['关断功能', '11V/12V硬件关断', '程控电源调压12.4V→11.3V', '关断状态翻转正确'],
    ['接地Lift', 'XLR PIN1对地阻抗', 'Lift开/关 + 电阻测量', '1kΩ±50 / ≤10Ω'],
]
gf = s.shapes.add_table(len(st), 4, Inches(0.3), Inches(0.85), Inches(9.4), Inches(6.1))
t = gf.table
for i, w in enumerate([1.2, 2.5, 3.0, 2.7]):
    t.columns[i].width = Inches(w)
fill_table(t, st, header_size=10, body_size=8.5)

# ---- H. APx515 page (idx 41) ----
s = new_slide('测试方案介绍-主件仪器：音频分析仪APx515')
add_label(s, 0.5, 0.95, 9.1, 0.45, 'Audio Precision APx515（行业标准音频分析仪）', 18, True, '0E6EB9')
add_label(s, 0.5, 1.55, 9.1, 3.0,
          '● 2通道模拟输入/输出（平衡/非平衡）；\n'
          '● 标配数字接口（SPDIF/AES3/光纤），直接覆盖本产品SPDIF环回测试；\n'
          '● 典型残余THD+N -106dB，性能满足本产品SNR≥114dB的测试要求并留有余量；\n'
          '● 内置发生器/分析仪：RMS电平、SNR、THD+N、FFT频谱、扫频频响、串扰、增益等全套音频测量；\n'
          '● USB程控，提供APx500软件、API及LabVIEW驱动，便于自动化集成。', 14)
add_box(s, 0.5, 4.75, 9.1, 1.9,
        '选型理由：\n'
        '1.与研发实验室音频测试仪器平台一致，产线结果可直接对标设计SPEC；\n'
        '2.现有P35 PCBA测试程序基于AP平台开发，移植风险低、开发周期短；\n'
        '3.双通道+切换盒方案在测试覆盖与成本之间最优。', 12, 'DEEBF7', '2E75B6')

# ---- I. GDM8352 page (idx 42) ----
s = new_slide('测试方案介绍-主件仪器：数字万用表GDM-8352')
add_label(s, 0.5, 0.95, 9.1, 0.45, 'GW Instek GDM-8352（5½位双显示数字万用表）', 18, True, '0E6EB9')
add_label(s, 0.5, 1.55, 9.1, 3.0,
          '● DCV量程100mV~1000V，基本精度0.012%，完全覆盖0.67V~48V全部电压测试点；\n'
          '● 双显示设计，26种测量功能（DCV/ACV/电阻/二极管/频率等）；\n'
          '● 最高约320读数/秒，30+电压点Relay巡检节拍满足产线要求；\n'
          '● 电阻档复用于接地Lift测试（XLR PIN1对地 1kΩ/短路判定）；\n'
          '● 标配USB接口，SCPI指令程控。', 14)
add_box(s, 0.5, 4.75, 9.1, 1.9,
        '设计配合：\n'
        '1.订制Relay切换板（32路）将治具针床各电压TP逐路切换至GDM-8352输入端；\n'
        '2.Relay板由控制箱Interface板驱动，与测试软件时序联动；\n'
        '3.测量回路采用屏蔽双绞线并独立接地，保证mV级测试点精度。', 12, 'DEEBF7', '2E75B6')

# ---- J. 53220A page (idx 43) ----
s = new_slide('测试方案介绍-主件仪器：频率计数器53220A')
add_label(s, 0.5, 0.95, 9.1, 0.45, 'Keysight 53220A（350MHz通用频率计数器，CLOCK时钟速率测试）', 18, True, '0E6EB9')
add_label(s, 0.5, 1.55, 9.1, 3.0,
          '● 频率范围0.1Hz~350MHz，12位/秒频率分辨率，单次时间间隔分辨率100ps；\n'
          '● 覆盖本产品32.768kHz~25MHz全部8路时钟，测量精度满足±2Hz（32.768kHz RTC）判定要求；\n'
          '● 内置统计/趋势/直方图分析，便于产线SPC数据分析；\n'
          '● LAN/USB/GPIB程控（LXI Class C）；\n'
          '● 平台余量充足，可兼容同系列后续产品更高速时钟测试需求。', 14)
add_box(s, 0.5, 4.75, 9.1, 1.9,
        '设计配合与备选：\n'
        '1.8路时钟TP经Relay切换板（信号继电器，受Interface板控制）切换至计数器CH1；\n'
        '2.探针引线尽量短并控制负载电容，差分/小摆幅时钟经治具内缓冲电路后测量，避免影响晶振；\n'
        '3.经济备选方案：GW Instek GFC-8270H（2.7GHz）——精度满足但程控/统计功能较弱。', 12, 'DEEBF7', '2E75B6')

# ================= delete & reorder =================
sldIdLst = prs.slides._sldIdLst
elems = list(sldIdLst)
R = qn('r:id')
delete = [6, 7, 8, 9, 10, 11, 12, 13, 15, 17, 22, 26, 28, 29]
order = [0, 1, 2, 3, 4, 5, 34, 35, 14, 36, 37, 38, 39, 40, 16, 41,
         18, 19, 20, 42, 43, 21, 23, 24, 25, 27, 30, 31, 32, 33]
for i in delete:
    prs.part.drop_rel(elems[i].get(R))
    sldIdLst.remove(elems[i])
for i in order:
    e = elems[i]
    sldIdLst.remove(e)
    sldIdLst.append(e)

prs.save(DST)
print('saved:', DST, '| slides:', len(prs.slides.__iter__.__self__._sldIdLst))
