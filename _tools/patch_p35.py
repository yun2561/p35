# -*- coding: utf-8 -*-
"""Round-2 enhancement: technical depth + domestic instrument alternatives."""
import sys
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

SRC = r"P:\P35\X32数字调音台测试方案 V4-20260225.pptx"
DST = sys.argv[1] if len(sys.argv) > 1 else r"P:\P35\_tools\P35_v2_preview.pptx"

prs = Presentation(SRC)

# ---------------- helpers (same as build script) ----------------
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

def del_shape(sh):
    sh._element.getparent().remove(sh._element)

def replace_para(slide, needle, newtext, exact=False):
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
                return True
    return False

def append_para(slide, anchor_text, newline, size=12, bold=False, color='000000',
                align=PP_ALIGN.CENTER):
    for sh in iter_shapes(slide.shapes):
        if sh.has_text_frame and anchor_text in sh.text_frame.text:
            p = sh.text_frame.add_paragraph()
            p.alignment = align
            r = p.add_run()
            r.text = newline
            set_run_font(r, '微软雅黑', size, bold, color)
            return True
    return False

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
            bold=False, color='000000'):
    sp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t),
                            Inches(w), Inches(h))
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

DAVIS = prs.slides[4].slide_layout

def new_slide(title, title_size=20):
    s = prs.slides.add_slide(DAVIS)
    for ph in list(s.placeholders):
        del_shape(ph)
    add_label(s, 0.67, 0.16, 8.9, 0.5, title, title_size, False, '000000', font='等线')
    return s

slides = list(prs.slides)
# 0封面 1版本 2目录 3需求 4进度 5治具外观 6治具参考 7设计思路 8系统框图 9音频
# 10电压 11时钟 12音频明细 13系统明细 14清单 15APx515 16SWM12 17SWF12 18DB25
# 19GDM 20 53220A 21电脑电源 22软件简介 23主界面 24调试 25数据保存 26操作流程
# 27流程图 28售后 29QA

# ============ existing-page touch-ups ============
# system block diagram: '激励信号' label -> '测试仪器'
replace_para(slides[8], '激励信号', '测试仪器', exact=True)

# requirements page: note that audio switchers are domestic ABTEC
append_para(slides[3], '治具为针床压接式设计',
            '7.仪器选型提供国产备选方案（详见选型对比页），软件驱动层解耦、可直接替换。',
            size=14, align=PP_ALIGN.LEFT)

# equipment list page: red pointer to comparison page
add_label(slides[14], 6.7, 0.18, 3.0, 0.4, '（国产备选见选型对比页）', 12, True, 'FF0000')

# SWM12/SWF12 pages: mark as domestic ABTEC product
add_label(slides[16], 5.47, 5.75, 3.46, 0.7,
          '注：SWM12/SWF12切换盒为国产爱普泰科（ABTEC）产品，受DB25-USB通讯盒程控。',
          10.5, False, 'FF0000')

# instrument pages: domestic alternatives
append_para(slides[15], '选型理由',
            '4.国产备选：爱普泰科ABTEC-A8（X32产线方案同款），指标满足产线判定，备件与维护可与X32线共用。')
append_para(slides[19], '设计配合',
            '4.国产备选：鼎阳SDM3065X / 普源DM3068（6½位，DCV精度更高，SCPI兼容可直接替换）。')
append_para(slides[20], '设计配合与备选',
            '4.国产备选：数英仪器SS31xx系列通用计数器（程控指令与统计功能需软件层适配验证）。')

# ============ NEW SLIDE N1: takt time & timing analysis ============
s = new_slide('测试方案介绍-测试节拍与时序分析')
tk = [
    ['阶段', '内容', '预估耗时', '技术优化点'],
    ['1 上板/扫码/压合', '双板SN扫码、气缸压合', '~10s', '扫码与压合动作并行'],
    ['2 上电&系统启动', '程控电源上电、UUT系统启动', '~30s', '启动等待期间先执行电压巡检（不依赖系统）'],
    ['3 电压巡检', '30+点：Relay切换+DMM采样', '~15s', '按PCB布局分组就近切换，减少稳定等待'],
    ['4 时钟测量', '8路：继电器+门控测量', '~12s', '高频点短门控(0.1s)、低频点长门控(1s)分级设置'],
    ['5 系统项(SSH)', 'SOC/DSP/DDR/eMMC/RTC/无线/A2B', '~90s', 'memtester 64MB→32MB；与音频测试并行穿插'],
    ['6 音频性能', 'SPDIF环回+7入/11出全通路', '~120s', '单次FFT采集复用多指标；切换盒预切换流水化'],
    ['7 交互项', '1/4"TRS插拔(Jack/Control)', '~20s', '安排在自动测试尾段，人机并行'],
    ['8 结果/抬起', '判定、保存/上传、气缸抬起', '~5s', '上传异步执行'],
]
gf = s.shapes.add_table(len(tk), 4, Inches(0.35), Inches(0.85), Inches(9.3), Inches(3.4))
t = gf.table
for i, w in enumerate([1.5, 2.9, 1.0, 3.9]):
    t.columns[i].width = Inches(w)
fill_table(t, tk, header_size=10, body_size=9,
           col_align=[None, None, PP_ALIGN.CENTER, None])
add_box(s, 0.35, 4.45, 9.3, 0.75,
        '串行合计约5.0min/板  →  并行优化目标 ≤3.5min/板（系统项与音频并行执行，以联调实测为准）',
        13, 'FFF2CC', 'BF9000', bold=True)
add_label(s, 0.35, 5.4, 9.3, 1.6,
          '单点测量时序（技术细节）：\n'
          '● 电压：Relay ON → 稳定延时100~300ms（按继电器规格与回路时间常数设定）→ DMM采样（NPLC=1，工频抑制）→ Relay OFF；\n'
          '● 时钟：Relay ON → 缓冲建立300ms → 计数器门控测量（分辨率=被测频率/门控有效位，按容差反推门控时间）→ Relay OFF；\n'
          '● 音频：切换盒通道切换 → 静音建立 → 激励输出 → 采集分析（FFT一次采集同时输出RMS/THD/SNR，减少重复激励）。', 11)

# ============ NEW SLIDE N2: software architecture ============
s = new_slide('测试方案介绍-测试软件架构（技术实现）')
add_box(s, 0.45, 0.95, 9.1, 0.85,
        '测试序列引擎：机种管理 / 测试项增删·禁用·排序 / 并行分组调度 / 限值判定 / 权限&条码管控',
        12, 'C5E0B4', '538135', bold=True)
drv = [
    ('VISA/SCPI驱动\nGDM-8352\n53220A\nE363xA', 1.78),
    ('APx500 API\nAPx515\n音频测量序列', 1.78),
    ('切换盒驱动\nDB25-USB\nSWM12/SWF12', 1.78),
    ('SSH指令库\nUUT系统项\n(Ethernet)', 1.78),
    ('IO控制\nInterface板:Relay\n气缸/按钮/三色灯', 1.82),
]
x = 0.45
for txt, w in drv:
    add_box(s, x, 2.3, w, 1.15, txt, 9.5, 'DEEBF7', '2E75B6')
    add_arrow(s, x + w / 2, 1.8, x + w / 2, 2.3, wpt=1.5)
    x += w + 0.05
add_box(s, 0.45, 3.95, 9.1, 0.7,
        '数据层：TXT/CSV本地存档（1条码1档案）/ MES上传接口 / SPC统计分析', 12,
        'FBE5D6', 'C55A11', bold=True)
add_arrow(s, 5.0, 3.45, 5.0, 3.95, wpt=1.5)
add_label(s, 0.45, 4.9, 9.1, 2.0,
          '技术要点：\n'
          '1.仪器统一抽象为驱动接口：更换仪器（含国产替代）仅需替换驱动模块，测试序列与限值配置不变——国产化切换的软件保障；\n'
          '2.测试项由CSV配置表驱动（与现有PCBA测试平台同架构），现有P35测试程序的指令序列可直接移植；\n'
          '3.并行调度：SSH长耗时项（memtester等）与APx515音频测量分线程并行，互锁保护共享资源（Relay/电源）；\n'
          '4.异常处理：仪器通讯超时自动重连、单项重测次数可配置、FAIL即停/继续策略按机种设定；\n'
          '5.校准与自检：开机自检流程验证各仪器通讯与切换盒通路（含环回自校验路径），防止设备异常造成批量误判。', 11.5)

# ============ NEW SLIDE N3: implementation plan & validation ============
s = new_slide('测试方案介绍-实施计划与验证标准')
steps = ['方案评审\n锁定SPEC', '治具/Relay板\n设计(DFM)', '软件开发\n驱动+序列', '实验室联调\n金板+不良板',
         '限值&GR&R\n验证', '小批量试产\nCPK/误判率', '量产导入\nMES对接']
x = 0.32
for i, st in enumerate(steps):
    add_box(s, x, 1.1, 1.18, 0.95, st, 9.5, 'DEEBF7', '2E75B6', bold=True)
    if i < len(steps) - 1:
        add_arrow(s, x + 1.18, 1.58, x + 1.39, 1.58, wpt=1.5)
    x += 1.39
add_label(s, 0.45, 2.5, 9.1, 4.4,
          '验证标准（量产导入门槛）：', 16, True, '0E6EB9')
add_label(s, 0.45, 3.05, 9.1, 4.0,
          '1.重复性验证：金板连续25次重复测试，关键参数（音频SNR/电平、电压、频率）GR&R＜10%；\n'
          '2.检出能力验证：人为制造典型不良（缺件、短路、时钟不起振、音频通道虚焊等）逐项验证可检出；\n'
          '3.对标验证：APx515产线数据与研发实验室数据对标，偏差在测量不确定度范围内；\n'
          '4.试产指标：一次通过率≥98%、误判率（复测PASS率）≤0.5%、节拍达到目标值；\n'
          '5.限值管理：试产期按SPEC收紧10%运行，依据SPC分布数据评审后固化量产限值；\n'
          '6.交付输出：测试覆盖率报告、节拍实测报告、GR&R报告、设备验收报告（SAT）、操作/维护培训及源代码。', 13)

# ============ NEW SLIDE N4: instrument selection comparison ============
s = new_slide('测试方案介绍-仪器选型对比（主选 vs 国产备选）')
cmp_ = [
    ['仪器', '主选方案', '国产/经济备选', '差异与说明'],
    ['音频分析仪', 'Audio Precision\nAPx515', '爱普泰科 ABTEC-A8\n（X32产线同款）',
     '备选残余THD+N略高，满足产线判定；与X32线仪器统一、备件共用；主选可直接对标研发SPEC'],
    ['音频切换盒', '爱普泰科 SWM12/SWF12（本身即国产）', '——',
     '与X32方案同款，成熟应用'],
    ['数字万用表', 'GW Instek\nGDM-8352（5½位）', '鼎阳 SDM3065X /\n普源 DM3068（6½位）',
     '国产为6½位、DCV精度更高，SCPI兼容可直接替换'],
    ['频率计数器', 'Keysight 53220A\n350MHz/12位每秒', '数英 SS31xx系列 /\n固纬 GFC-8270H',
     '频率精度均满足；程控指令与统计功能需软件驱动层适配验证'],
    ['直流程控电源', 'Keysight\nE3631A+E3634A', 'ITECH 艾德克斯\nIT6302+IT6722',
     'ITECH为国产品牌，程控接口完备，性价比高，与现有IT7222同源'],
    ['工控机', '研华 AIMB-506G2', '同配置国产工控机', '软件平台无硬件依赖'],
]
gf = s.shapes.add_table(len(cmp_), 4, Inches(0.35), Inches(0.95), Inches(9.3), Inches(4.6))
t = gf.table
for i, w in enumerate([1.25, 2.15, 2.2, 3.7]):
    t.columns[i].width = Inches(w)
fill_table(t, cmp_, header_size=11, body_size=9.5)
add_box(s, 0.35, 5.9, 9.3, 1.0,
        '选型原则：软件驱动层与仪器解耦（见软件架构页），主选/备选可在不改测试序列的前提下切换；\n'
        '最终选型结合预算、交期与现场对标数据在方案评审会确定。', 11.5, 'FFF2CC', 'BF9000')

# ============ reorder ============
sldIdLst = prs.slides._sldIdLst
elems = list(sldIdLst)
# appended: 30=N1节拍 31=N2软件架构 32=N3实施计划 33=N4选型对比
order = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 30, 14, 33,
         15, 16, 17, 18, 19, 20, 21, 31, 22, 23, 24, 25, 32, 26, 27, 28, 29]
for i in order:
    e = elems[i]
    sldIdLst.remove(e)
    sldIdLst.append(e)

prs.save(DST)
print('saved:', DST, '| slides:', len(list(prs.slides)))
