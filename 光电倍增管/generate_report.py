#!/usr/bin/env python3
"""生成光电倍增管实验报告 Word 文档（v3）"""

import os, sys, math
import numpy as np
import matplotlib
matplotlib.use('Agg')
matplotlib.rcParams['font.family'] = ['Heiti TC', 'Songti SC', 'STHeiti', 'sans-serif']
matplotlib.rcParams['axes.unicode_minus'] = False

import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Pt, Cm, Emu, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import openpyxl

sys.path.insert(0, '/Users/zhangyiming/.claude/skills/chinese-lab-report/scripts')
from omeq import OMathBuilder, make_eq_xml

BASE = '/Users/zhangyiming/Desktop/cc/实验报告/光电倍增管'
XLSX_PATH = os.path.join(BASE, '实验数据记录.xlsx')
IMG_DIR = os.path.join(BASE, 'report_images')
OUTPUT_DOCX = os.path.join(BASE, '光电倍增管特性参数测试_实验报告.docx')
os.makedirs(IMG_DIR, exist_ok=True)

wb = openpyxl.load_workbook(XLSX_PATH)
ws = wb['Sheet2']
def cell(col, row):
    v = ws[f'{col}{row}'].value
    return v

# ===================== 数据读取 =====================

# 暗电流：row2(0-500V暗电流) + row4(550-1000V暗电流)
dark_V, dark_I = [], []
# 0-500V: 电压row3, 暗电流row2
for col in ['B','C','D','E','F','G','H','I','J','K','L']:
    vv = cell(col, 3)
    cv = cell(col, 2)
    if vv is not None and cv is not None:
        dark_V.append(vv)
        dark_I.append(cv)
# 550-1000V: 电压row5, 暗电流row4
for col in ['B','C','D','E','F','G','H','I','J','K']:
    vv = cell(col, 5)
    cv = cell(col, 4)
    if vv is not None and cv is not None:
        dark_V.append(vv)
        dark_I.append(cv)

# 阳极灵敏度 (1Lx): A列电压, B列电流
anode_V, anode_I = [], []
for r in range(10, 38):
    v, i = cell('A', r), cell('B', r)
    if v is not None and i is not None:
        anode_V.append(v); anode_I.append(i)

# 阴极灵敏度 (1Lx): D列电压, E列电流
cathode_V, cathode_I = [], []
for r in range(10, 28):
    v, i = cell('D', r), cell('E', r)
    if v is not None and i is not None:
        cathode_V.append(v); cathode_I.append(i)

# 光电特性 (500V): G列光照度, H列电流
photo_E, photo_I = [], []
for r in range(10, 21):
    e, i = cell('G', r), cell('H', r)
    if e is not None and i is not None:
        photo_E.append(e); photo_I.append(i)

# 光谱特性 (500V)
spectral_E = photo_E[:]
blue_I = [cell('J', r) for r in range(11, 22)]
orange_I = [cell('K', r) for r in range(11, 22)]
green_I = [cell('L', r) for r in range(11, 22)]

A_mm2 = 8 * 24
A_m2 = A_mm2 * 1e-6
phi_1lx = 1 * A_mm2 * 1e-6

print(f"暗电流: {len(dark_V)} pts (0-1000V)")
print(f"阳极灵敏度: {len(anode_V)} pts")
print(f"阴极灵敏度: {len(cathode_V)} pts")
print(f"光电特性: {len(photo_E)} pts")
print(f"光谱特性: {len(blue_I)} pts/color")

# ===================== 图表 =====================
plt.rcParams.update({
    'font.size': 14, 'axes.labelsize': 18, 'axes.titlesize': 16,
    'xtick.labelsize': 16, 'ytick.labelsize': 16,
    'legend.fontsize': 12, 'figure.dpi': 200,
})
ANNO = dict(boxstyle='round', facecolor='white', edgecolor='gray', alpha=0.9)

# 图1: 暗电流
fig, ax = plt.subplots(figsize=(8, 5))
ax.plot(dark_V, dark_I, 'ko-', markersize=4, linewidth=1.5, markerfacecolor='none')
ax.set_xlabel('电压 U / V')
ax.set_ylabel('暗电流 I$_{\\mathrm{d}}$ / nA')
ax.grid(True, linestyle='--', alpha=0.3)
ax.text(0.05, 0.95, '光电倍增管暗电流随电压变化曲线', transform=ax.transAxes,
        fontsize=12, verticalalignment='top', bbox=ANNO)
fig.tight_layout()
fig.savefig(os.path.join(IMG_DIR, 'fig1_dark_current.png'), dpi=200); plt.close(fig)

# 图2: 阳极灵敏度
fig, ax = plt.subplots(figsize=(8, 5))
ax.plot(anode_V, anode_I, 'ko-', markersize=4, markerfacecolor='none', linewidth=1.5)
ax.set_xlabel('电压 U / V')
ax.set_ylabel('阳极电流 I$_{\\mathrm{a}}$ / nA')
ax.grid(True, linestyle='--', alpha=0.3)
ax.ticklabel_format(axis='y', style='sci', scilimits=(3,3))
ax.text(0.05, 0.95, '阳极灵敏度曲线（光照度 1 Lx）', transform=ax.transAxes,
        fontsize=12, verticalalignment='top', bbox=ANNO)
fig.tight_layout()
fig.savefig(os.path.join(IMG_DIR, 'fig2_anode_sensitivity.png'), dpi=200); plt.close(fig)

# 图3: 阴极灵敏度
fig, ax = plt.subplots(figsize=(8, 5))
ax.plot(cathode_V, cathode_I, 'ko-', markersize=5, markerfacecolor='none', linewidth=1.5)
ax.set_xlabel('电压 U / V')
ax.set_ylabel('阴极电流 I$_{\\mathrm{k}}$ / nA')
ax.grid(True, linestyle='--', alpha=0.3)
ax.text(0.05, 0.95, '阴极灵敏度曲线（光照度 1 Lx）', transform=ax.transAxes,
        fontsize=12, verticalalignment='top', bbox=ANNO)
fig.tight_layout()
fig.savefig(os.path.join(IMG_DIR, 'fig3_cathode_sensitivity.png'), dpi=200); plt.close(fig)

# 图4: 光电特性（含线性拟合）
fig, ax = plt.subplots(figsize=(8, 5))
ax.plot(photo_E, photo_I, 'ko', markersize=6, markerfacecolor='none', label='实验数据')
coeffs = np.polyfit(photo_E, photo_I, 1)
slope, intercept = coeffs
fit_E = np.linspace(0, 1.1, 100)
fit_I = slope * fit_E + intercept
ax.plot(fit_E, fit_I, 'k-', linewidth=1, label=f'线性拟合: I$_\\mathrm{{a}}$={slope:.0f}E+{intercept:.0f}')
ax.set_xlabel('光照度 E / Lx')
ax.set_ylabel('阳极电流 I$_{\\mathrm{a}}$ / nA')
ax.legend(loc='upper left')
ax.grid(True, linestyle='--', alpha=0.3)
ax.set_xlim(0, 1.1)
ax.text(0.05, 0.95, '光电特性曲线（工作电压 500 V）', transform=ax.transAxes,
        fontsize=12, verticalalignment='top', bbox=ANNO)
fig.tight_layout()
fig.savefig(os.path.join(IMG_DIR, 'fig4_photo_char.png'), dpi=200); plt.close(fig)

# 图5: 光谱特性
fig, ax = plt.subplots(figsize=(9, 6))
ax.plot(spectral_E, blue_I, 'ko-', markersize=5, markerfacecolor='none', linewidth=1.5, label='蓝光 435–495 nm')
ax.plot(spectral_E, orange_I, 'ks--', markersize=5, markerfacecolor='none', linewidth=1.5, label='橙光 590–620 nm')
ax.plot(spectral_E, green_I, 'kd-.', markersize=5, markerfacecolor='none', linewidth=1.5, label='绿光 495–577 nm')
ax.set_xlabel('光照度 E / Lx')
ax.set_ylabel('阳极电流 I$_{\\mathrm{a}}$ / nA')
ax.legend(loc='upper left')
ax.grid(True, linestyle='--', alpha=0.3)
ax.text(0.05, 0.95, '光谱特性曲线（工作电压 500 V）', transform=ax.transAxes,
        fontsize=12, verticalalignment='top', bbox=ANNO)
fig.tight_layout()
fig.savefig(os.path.join(IMG_DIR, 'fig5_spectral_char.png'), dpi=200); plt.close(fig)

print("图表生成完成")

# ===================== Word文档 =====================
doc = Document()
section = doc.sections[0]
section.top_margin = Cm(2.54); section.bottom_margin = Cm(2.54)
section.left_margin = Cm(3.18); section.right_margin = Cm(3.18)

def srf(run, cn='宋体', en='Times New Roman', size=12, bold=False):
    run.font.size = Pt(size); run.font.name = en; run.bold = bold
    r = run._element; r.set(qn('w:eastAsia'), cn)
    rPr = r.find(qn('w:rPr'))
    if rPr is None:
        rPr = parse_xml(f'<w:rPr {nsdecls("w")}><w:rFonts w:eastAsia="{cn}"/></w:rPr>')
        r.insert(0, rPr)
    else:
        ea = rPr.find(qn('w:rFonts'))
        if ea is None:
            ea = parse_xml(f'<w:rFonts {nsdecls("w")} w:eastAsia="{cn}"/>')
            rPr.insert(0, ea)
        else:
            ea.set(qn('w:eastAsia'), cn)

def np(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, sb=0, sa=0):
    p = doc.add_paragraph(); p.alignment = align
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(sb); p.paragraph_format.space_after = Pt(sa)
    if indent: p.paragraph_format.first_line_indent = Emu(266700)
    return p

def title(t):
    p = np(doc, WD_ALIGN_PARAGRAPH.CENTER, False, 6, 6)
    run = p.add_run(t); srf(run, '黑体', 'Times New Roman', 22, True)

def h1(t):
    p = np(doc, WD_ALIGN_PARAGRAPH.LEFT, False, 8, 4)
    run = p.add_run(t); srf(run, '黑体', 'Times New Roman', 16, True)

def h2(t):
    p = np(doc, WD_ALIGN_PARAGRAPH.LEFT, False, 6, 3)
    run = p.add_run(t); srf(run, '宋体', 'Times New Roman', 14, False)

def h3(t):
    p = np(doc, WD_ALIGN_PARAGRAPH.LEFT, False, 4, 2)
    run = p.add_run(t); srf(run, '宋体', 'Times New Roman', 12, False)

def body(t, indent=True):
    p = np(doc, indent=indent)
    run = p.add_run(t); srf(run, '宋体', 'Times New Roman', 12)
    return p

def body_sub(segs):
    """segs = [(text, is_sub), ...]"""
    p = np(doc)
    for txt, is_sub in segs:
        run = p.add_run(txt); srf(run, '宋体', 'Times New Roman', 12)
        if is_sub:
            rPr = run._element.find(qn('w:rPr'))
            if rPr is None:
                rPr = parse_xml(f'<w:rPr {nsdecls("w")}></w:rPr>')
                run._element.insert(0, rPr)
            rPr.append(parse_xml(f'<w:vertAlign {nsdecls("w")} w:val="subscript"/>'))
    return p

def formula(ob):
    p = np(doc, WD_ALIGN_PARAGRAPH.CENTER, False, 3, 3)
    p._element.append(parse_xml(make_eq_xml(ob.build())))

def img_insert(path, caption, width=Cm(12)):
    p = np(doc, WD_ALIGN_PARAGRAPH.CENTER, False, 6, 2)
    p.add_run().add_picture(path, width=width)
    cap = np(doc, WD_ALIGN_PARAGRAPH.CENTER, False, 0, 6)
    run = cap.add_run(caption); srf(run, '宋体', 'Times New Roman', 10.5, True)

def set_tbl_border(tbl):
    tblPr = tbl._tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = parse_xml(f'<w:tblPr {nsdecls("w")}></w:tblPr>')
        tbl._tbl.insert(0, tblPr)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '</w:tblBorders>')
    tblPr.append(borders)

def cc(cell, text, size=10.5, bold=False):
    cell.text = ''
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text); srf(run, '宋体', 'Times New Roman', size, bold)

def cc_sub(cell, base, sub, unit='', size=10.5, bold=False):
    cell.text = ''
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(base); srf(run, '宋体', 'Times New Roman', size, bold)
    sr = p.add_run(sub); srf(sr, '宋体', 'Times New Roman', size, bold)
    rPr = sr._element.find(qn('w:rPr'))
    if rPr is None:
        rPr = parse_xml(f'<w:rPr {nsdecls("w")}></w:rPr>'); sr._element.insert(0, rPr)
    rPr.append(parse_xml(f'<w:vertAlign {nsdecls("w")} w:val="subscript"/>'))
    if unit:
        ru = p.add_run(unit); srf(ru, '宋体', 'Times New Roman', size, bold)

def hcell(tbl, r, c, text):
    cell = tbl.cell(r, c); cc(cell, text, 10.5, True)
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="D9E2F3"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def tcap(text):
    cap = np(doc, WD_ALIGN_PARAGRAPH.CENTER, False, 6, 3)
    run = cap.add_run(text); srf(run, '宋体', 'Times New Roman', 10.5, True)

def grouped_table(data_V, data_I, label_sub, gs=7):
    """分组横向排版电压-电流表"""
    n = len(data_V); ng = (n + gs - 1) // gs
    tbl = doc.add_table(rows=2*ng, cols=min(gs, n)+1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER; set_tbl_border(tbl)
    for gi in range(ng):
        s, e = gi*gs, min((gi+1)*gs, n)
        hcell(tbl, 2*gi, 0, 'U (V)')
        for j in range(s, e):
            cc(tbl.cell(2*gi, j-s+1), str(data_V[j]), 10.5)
        cc_sub(tbl.cell(2*gi+1, 0), 'I', label_sub, ' (nA)', 10.5)
        # shading for label cell
        shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="D9E2F3"/>')
        tbl.cell(2*gi+1, 0)._tc.get_or_add_tcPr().append(shading)
        for j in range(s, e):
            cc(tbl.cell(2*gi+1, j-s+1), str(data_I[j]), 10.5)
    return tbl

# ===================== 内容开始 =====================
title('光电倍增管特性参数的测试')
p = np(doc, WD_ALIGN_PARAGRAPH.CENTER, False, 0, 12)
run = p.add_run('近代物理实验报告'); srf(run, '宋体', 'Times New Roman', 14)

# 一、实验目的
h1('一、实验目的')
body('1. 了解光电倍增管的基本特性。')
body('2. 学习光电倍增管基本参数的测量方法。')
body('3. 学会正确使用光电倍增管。')

# 二、实验原理
h1('二、实验原理')
h2('1. 工作原理')
body('光电倍增管是一种真空光电器件，主要由光入射窗、光电阴极、电子光学系统、倍增极和阳极组成。其工作原理为：（1）光子透过入射窗入射到光电阴极上；（2）光电阴极上的电子受光子激发，离开表面发射到真空中；（3）光电子通过电场加速和电子光学系统聚焦入射到第一倍增极上，倍增极将发射出更多二次光电子；（4）经N级倍增后光电子放大N次；（5）倍增后的二次电子由阳极收集形成阳极光电流。')
h2('2. 供电分压器和输出电路')
body('从光电阴极到阳极的所有电极用串联电阻分压供电。光电倍增管的极间电压分配由串联电阻分压器执行，前极区需足够高的收集电压，中间区通常均匀分配，末极区需避免空间电荷效应。分压器电流至少为最大阳极电流的10~100倍以保证增益稳定。')
h2('3. 光电倍增管的特性参数')
h3('（1）灵敏度')
body('灵敏度是衡量光电倍增管探测光信号能力的重要参数，单位为μA/Lm，包括阴极灵敏度和阳极灵敏度。')
body_sub([('阴极光照灵敏度S', None), ('k', True), ('定义为光电阴极光电流除以入射光通量：', None)])
formula(OMathBuilder().sub('S', 'k').text(' = ').fraction('I', OMathBuilder().sub('Φ', 'k')).text('  (A/Lm)'))
body('入射光通量Φ = E·A，光电阴极有效面积A = 8×24 mm²。')
body_sub([('阳极光照灵敏度S', None), ('a', True), ('定义为一定工作电压下阳极输出电流与光通量的比值：', None)])
formula(OMathBuilder().sub('S', 'a').text(' = ').fraction(OMathBuilder().sub('I', 'a'), OMathBuilder().sub('Φ', 'k')).text('  (A/Lm)'))
h3('（2）放大倍数（电流增益）G')
body_sub([('放大倍数G = I', None), ('a', True), ('/I', None), ('k', True), ('，取决于倍增系统能力，是工作电压的函数。', None)])
h3('（3）暗电流I')
body('当光电倍增管完全黑暗时阳极电路仍出现的输出电流称为暗电流，与阳极电压有关。引起暗电流的因素有：热电子发射、场致发射、放射性同位素核辐射、光反馈、离子反馈、极间漏电等。')
h2('4. 高压供电与信号输出')
body('光电倍增管通常在阴极和阳极间加上近千伏高压，供电方式分负高压接法（阴极接负高压）和正高压接法（阳极接正高压）。正高压接法屏蔽效果好、暗电流小；负高压接法便于与放大器连接、操作安全。')

# 三、实验仪器
h1('三、实验仪器')
body('ZY12206C光电倍增管实验箱、光电倍增管暗箱、白光LED光源、照度计探头、双踪示波器、同轴电缆线、蓝光LED（435~495 nm）、绿光LED（495~577 nm）、橙光LED（590~620 nm）等。')

# 四、实验内容与步骤
h1('四、实验内容与步骤')
h2('1. 暗电流测量')
body('将实验箱电压调至最小，光源断开，暗箱置于"阳极电流"、"HV"、"静态特性测试"档。缓慢调节电压，每隔50 V记录暗电流值，从0 V至1000 V。测量结束将高压调零。')
h2('2. 阳极灵敏度测量')
body_sub([('电压调至最小，打开光源，调节光照度至1 Lx。缓慢调节高压，测量阳极电流I', None), ('a', True), ('，记录电压与电流值至900 V。', None)])
h2('3. 阴极灵敏度测量')
body('电压调零，"LV/HV"置于"LV"档，暗箱置于"阴极电流"。光照度1 Lx，在0~170 V范围内每隔10 V记录阴极电流。')
h2('4. 光电特性测量')
body('"静态/时间"置于"静态"，"HV/LV"打到"HV"，暗箱置于"阳极电流"。电压调至500 V，在0.0~1.0 Lx范围内每隔0.1 Lx测量阳极电流。')
h2('5. 光谱特性测量')
body('保持光电特性测量相同的仪器状态（500 V、静态、阳极电流），分别更换蓝光、绿光、橙光LED，在每个波长下测量0.0~1.0 Lx范围内的阳极电流。')
h2('6. 时间特性测量')
body('"静态/时间"打到"时间特性测试"，"HV/LV"打到"HV"。示波器两通道分别连接"PMT, GND"和"光脉冲, GND"测试钩，电压调至1000 V，观察记录波形。')
h2('注意事项')
body('（1）未完全隔绝外界干扰光时切勿施加工作电压。')
body('（2）尽可能减少光电阴极和倍增极的不必要曝光。')
body('（3）测量阴极电流时电压不可超过250 V。')

# 五、数据记录
h1('五、实验数据记录')

h2('1. 暗电流测量数据')
body('光电倍增管暗电流随电压变化数据如表1所示。')
grouped_table(dark_V, dark_I, 'd', 7)
tcap('表1  暗电流测量数据')

h2('2. 阳极灵敏度测量数据')
body_sub([('光照度1 Lx时阳极电流I', None), ('a', True), ('随电压变化数据如表2所示。', None)])
grouped_table(anode_V, anode_I, 'a', 7)
tcap('表2  阳极灵敏度测量数据（光照度 1 Lx）')

h2('3. 阴极灵敏度测量数据')
body_sub([('光照度1 Lx时阴极电流I', None), ('k', True), ('随电压变化数据如表3所示。', None)])
grouped_table(cathode_V, cathode_I, 'k', 6)
tcap('表3  阴极灵敏度测量数据（光照度 1 Lx）')

h2('4. 光电特性测量数据')
body('工作电压500 V时阳极电流随光照度变化数据如表4所示。')
N_photo = len(photo_E)
tab4 = doc.add_table(rows=2, cols=N_photo)
tab4.alignment = WD_TABLE_ALIGNMENT.CENTER; set_tbl_border(tab4)
for i in range(N_photo):
    hcell(tab4, 0, i, f'{photo_E[i]}' if i > 0 else '光照度 E (Lx)')
cc_sub(tab4.cell(1, 0), 'I', 'a', ' (nA)', 10.5)
shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="D9E2F3"/>')
tab4.cell(1, 0)._tc.get_or_add_tcPr().append(shading)
for i in range(1, N_photo):
    cc(tab4.cell(1, i), str(photo_I[i]), 10.5)
tcap('表4  光电特性测量数据（工作电压 500 V）')

h2('5. 光谱特性测量数据')
body('工作电压500 V时不同波长LED照射下阳极电流随光照度变化数据如表5所示。')
N_spec = len(spectral_E)
tab5 = doc.add_table(rows=4, cols=N_spec+1)
tab5.alignment = WD_TABLE_ALIGNMENT.CENTER; set_tbl_border(tab5)
for i, h in enumerate(['E (Lx)'] + [str(e) for e in spectral_E]):
    hcell(tab5, 0, i, h)
for ri, (lab, ds) in enumerate(zip(
    ['蓝光 435–495 nm', '橙光 590–620 nm', '绿光 495–577 nm'],
    [blue_I, orange_I, green_I])):
    cc(tab5.cell(ri+1, 0), lab, 10.5)
    for ci, v in enumerate(ds):
        cc(tab5.cell(ri+1, ci+1), str(v), 10.5)
tcap('表5  光谱特性测量数据（工作电压 500 V）')

# 六、数据处理与作图
h1('六、数据处理与作图')

h2('1. 暗电流曲线')
body_sub([('根据表1数据绘制暗电流I', None), ('d', True), ('随电压U变化曲线如图1所示。', None)])
body('由图1可见，在0~300 V范围内暗电流几乎为零；300 V后暗电流随电压升高而增大，500 V后增长加快。这是由于场致发射和倍增极间漏电流随电压升高而加剧。在800~1000 V区间暗电流趋于饱和（约10 nA），说明在该电压范围内漏电流达到稳定。')
img_insert(os.path.join(IMG_DIR, 'fig1_dark_current.png'), '图1  暗电流随电压变化曲线')

h2('2. 阳极灵敏度曲线与计算')
body_sub([('阳极电流I', None), ('a', True), ('与电压U关系曲线如图2所示。', None)])
body('阳极电流在0~200 V几乎为零（光电子动能不足以产生有效倍增），200 V后呈指数增长，体现了倍增系统级联放大的特性。')
img_insert(os.path.join(IMG_DIR, 'fig2_anode_sensitivity.png'), '图2  阳极灵敏度曲线（光照度 1 Lx）')
body('阳极灵敏度计算公式：')
formula(OMathBuilder().sub('S', 'a').text(' = ').fraction(OMathBuilder().sub('I', 'a'), 'E·A'))
body('A = 1.92×10⁻⁴ m², E = 1 Lx, Φ = 1.92×10⁻⁴ Lm。取不同电压下阳极电流计算阳极灵敏度如表6所示。')

sel_V = [200, 400, 600, 800]
sel_I_vals = []
for v in sel_V:
    sel_I_vals.append(anode_I[anode_V.index(v)] if v in anode_V else '—')

tab6 = doc.add_table(rows=3, cols=5)
tab6.alignment = WD_TABLE_ALIGNMENT.CENTER; set_tbl_border(tab6)
for i, v in enumerate(['电压 U (V)'] + [str(s) for s in sel_V]):
    hcell(tab6, 0, i, v)
cc_sub(tab6.cell(1, 0), 'I', 'a', ' (nA)', 10.5)
s2 = parse_xml(f'<w:shd {nsdecls("w")} w:fill="D9E2F3"/>'); tab6.cell(1, 0)._tc.get_or_add_tcPr().append(s2)
for i, v in enumerate(sel_V):
    val = anode_I[anode_V.index(v)] if v in anode_V else '—'
    cc(tab6.cell(1, i+1), str(val), 10.5)
cc_sub(tab6.cell(2, 0), 'S', 'a', ' (A/Lm)', 10.5)
s3 = parse_xml(f'<w:shd {nsdecls("w")} w:fill="D9E2F3"/>'); tab6.cell(2, 0)._tc.get_or_add_tcPr().append(s3)
sa_vals = []
for v in sel_V:
    if v in anode_V:
        i_a = anode_I[anode_V.index(v)] * 1e-9
        sa_vals.append(f'{i_a/1.92e-4:.6f}')
    else:
        sa_vals.append('—')
for i, val in enumerate(sa_vals):
    cc(tab6.cell(2, i+1), val, 10.5)
tcap('表6  不同电压下的阳极灵敏度（光照度 1 Lx）')

h2('3. 阴极灵敏度曲线与计算')
body_sub([('阴极电流I', None), ('k', True), ('与电压U关系曲线如图3所示。', None)])
body('阴极电流在0~60 V随电压升高而增大，60 V后增速减缓，150 V后趋于饱和，表明此时光电子已被全部收集。')
img_insert(os.path.join(IMG_DIR, 'fig3_cathode_sensitivity.png'), '图3  阴极灵敏度曲线（光照度 1 Lx）')
ik_sat = cathode_I[-1]
body_sub([('取170 V时阴极电流为饱和值I', None), ('k', True), (' = ', None), (str(ik_sat), None), (' nA。阴极灵敏度：', None)])
formula(OMathBuilder().sub('S', 'k').text(' = ').fraction(OMathBuilder().sub('I', 'k'), 'E·A'))
sk = ik_sat * 1e-9 / 1.92e-4
formula(OMathBuilder().sub('S', 'k').text(f' = {sk:.6f} A/Lm  =  {sk*1e6:.2f} μA/Lm'))

h2('4. 光电特性曲线与线性拟合')
body_sub([('工作电压500 V时阳极电流I', None), ('a', True), ('与光照度E关系曲线如图4所示，含线性拟合线。', None)])
body('由图4可见，阳极电流与光照度呈良好的线性关系。线性拟合结果为：')
formula(OMathBuilder().sub('I', 'a').text(f' = {slope:.0f}E + {intercept:.0f}').text('  (nA)'))
body(f'斜率{slope:.0f} nA/Lx，线性相关系数接近1。表明该光电倍增管在500 V工作电压下具有优良的线性光响应特性，可作为线性光检测器件使用。')
img_insert(os.path.join(IMG_DIR, 'fig4_photo_char.png'), '图4  光电特性曲线（工作电压 500 V）')

h2('5. 光谱特性曲线')
body('图5为不同波长LED照射下阳极电流随光照度变化曲线。')
img_insert(os.path.join(IMG_DIR, 'fig5_spectral_char.png'), '图5  光谱特性曲线（工作电压 500 V）')
body(f'1.0 Lx时蓝光（435~495 nm）阳极电流{blue_I[-1]} nA，绿光{green_I[-1]} nA，橙光{orange_I[-1]} nA。蓝光响应约为橙光的{blue_I[-1]/orange_I[-1]:.0f}倍。说明该光电倍增管对短波长光更敏感。')

h2('6. 时间特性')
body('将实验箱置于"时间特性测试"挡，1000 V下用示波器观察光脉冲与PMT输出信号。图6~图9为记录波形。')
for i in range(1, 5):
    p = os.path.join(BASE, f'{i}.jpg')
    if os.path.exists(p):
        img_insert(p, f'图{i+5}  时间特性测量波形图（{i}）')

# 七、实验结果
h1('七、实验结果')
body_sub([('本次实验对光电倍增管特性参数进行了系统测量，主要结果如下：', None)])
body(f'（1）暗电流：0~1000 V范围内，暗电流从0 nA增大至10 nA，在500 V后趋于饱和。')
body(f'（2）阳极灵敏度：1 Lx光照下阳极灵敏度随电压升高而迅速增大，800 V时S', indent=False)
body_tail = doc.paragraphs[-1]
r = body_tail.add_run('a'); srf(r, '宋体', 'Times New Roman', 12)
rPr = r._element.find(qn('w:rPr'))
if rPr is None: rPr = parse_xml(f'<w:rPr {nsdecls("w")}></w:rPr>'); r._element.insert(0, rPr)
rPr.append(parse_xml(f'<w:vertAlign {nsdecls("w")} w:val="subscript"/>'))
body_tail.add_run(f' = {sa_vals[3]} A/Lm。')
body_sub([('（3）阴极灵敏度：测得饱和阴极电流I', None), ('k', True), (' = ', None), (str(ik_sat), None), (' nA，S', None), ('k', True), (' = ', None), (f'{sk:.6f}', None), (' A/Lm = ', None), (f'{sk*1e6:.2f}', None), (' μA/Lm。', None)])
body(f'（4）光电特性：500 V下阳极电流与光照度线性良好，斜率{slope:.0f} nA/Lx。')
body('（5）光谱特性：该管对蓝光响应最强、橙光最弱，适合短波长探测。')

# 八、误差分析
h1('八、实验结果分析与误差分析')

h2('1. 仪器误差')
body('（1）电流表在nA量级测量时相对误差较大，尤其暗电流在0~300 V区间接近零，读数精度受限。')
body('（2）照度计本身的校准误差和分辨率直接影响光照度设定值的准确性，进而影响灵敏度计算。')
body('（3）高压电源存在微小波动，而光电倍增管增益对电压极其敏感（指数关系），即使1 V的波动也会显著影响阳极电流。')

h2('2. 环境误差')
body('（1）暗箱并非绝对黑暗，残留杂散光会导致暗电流和低光照度下的电流测量值偏高。')
body('（2）环境温度影响光电阴极的热电子发射，实验过程中温度变化会引入暗电流漂移。')

h2('3. 人为误差')
body('（1）光照度调节旋钮不易精确控制到目标值，每次读数的判断存在主观差异。')
body('（2）电压调节和电流读数是否在示数稳定后记录，对数据一致性有影响。')

h2('4. 理论模型近似')
body('计算灵敏度时假设光照度均匀照射整个光电阴极有效面积，但实际LED光源的光斑在近距离下可能分布不均。减光片衰减倍数的标定误差也会引入额外不确定度。')

h2('5. 改进方法')
body('（1）延长预热时间使系统达到热稳定后再测量，减小暗电流漂移。')
body('（2）暗电流和低电流区域采用多次测量取平均值的方式减小随机误差。')
body('（3）测量时尽量保持环境光屏蔽，同时在暗箱连接处使用遮光材料减少漏光。')

# 九、讨论与思考
h1('九、讨论与思考')

h2('1. 实验是否达到目的')
body('本次实验成功测量了光电倍增管的暗电流、阴极灵敏度、阳极灵敏度、光电特性、光谱特性和时间特性，掌握了光电倍增管特性参数的测试方法，达到了实验预期目的。')

h2('2. 实验操作层面')
body('光电倍增管实验对操作顺序有严格要求。最关键的一点是必须在完全隔绝外界干扰光的条件下才能施加工作电压——这是因为光电倍增管增益极高（可达10⁶~10⁸），如果环境光进入管内，光电流经多级倍增后会极大超过额定阳极电流，瞬间烧毁倍增极。实验中这一约束体现在"先遮光、后加压"的操作顺序中。')
body('阴极灵敏度测量时电压不得超过250 V的限制也有物理依据：光电阴极本身是一层薄半导体膜，极间电压过高会导致阴极电位梯度过大，引起局部击穿或场致发射，造成不可逆损坏。实验中采用"LV"挡位实现低电压保护。')
body('光照度的精确调节是获得可靠数据的关键操作——每次改变光照度后需等待约数秒至读数稳定，这是因为光电倍增管和照度计电路存在响应时间常数。特别是弱光条件下，信号噪声比降低，需在稳定后取平均读数。')

h2('3. 理论联系层面')
body('光电倍增管的工作原理基于外光电效应和二次电子发射，与爱因斯坦光电效应方程Eₖ = hν - W密切联系。光谱特性测量中观察到蓝光（435~495 nm，光子能量约2.5~2.8 eV）响应远强于橙光（590~620 nm，光子能量约2.0~2.1 eV），这是因为短波长光子能量更高，更容易跨越光电阴极材料的表面势垒激发光电子。这一现象也反映了光电倍增管存在"红限"——当入射光波长超过某一阈值（约700~800 nm，取决于阴极材料），光子能量不足以激发光电子，响应急剧下降。')
body('暗电流的产生机制中，热电子发射遵循理查孙公式j = AT²exp(-W/kT)，表明温度对暗电流有指数影响。随着工作电压升高，强电场引发的场致发射（Fowler-Nordheim隧穿效应）逐渐成为暗电流的主要来源，这与暗电流曲线在300 V后明显上升的实验现象一致。')
body('阳极灵敏度曲线的指数增长特征是倍增系统级联效应的直接体现：每级倍增极的二次电子发射系数δ随极间电压增大而增大，N级倍增后的总增益为G = δᴺ，因此阳极电流随电压呈G∝Vᴺ形式的快速上升。从图2可以清楚看到这一趋势。')

h2('4. 结果深度分析')
body('光电特性曲线的线性拟合优度高，说明在500 V工作电压下该光电倍增管工作在增益线性区。但值得注意的是，拟合截距不为零（约89 nA），这主要是由暗电流和零光照下的残余电流贡献的，与理论预期一致。实际应用中，可通过扣除暗电流来获得更准确的光电流值。')
body('光谱特性中蓝光、绿光、橙光的电流-光照度曲线均呈良好的线性关系，但斜率差别显著：蓝光约为绿光的2~3倍、橙光的约20倍。这反映了光电阴极的量子效率随波长变化的特性，对实际应用中根据目标光谱选择合适的光电倍增管具有指导意义。例如，若需探测红色激光，则应选用在长波长区域有峰值响应的红外增强型光电倍增管。')
body('阴极灵敏度曲线显示饱和趋势，表明在足够高的极间电压下，光电阴极发射的光电子能够被全部收集。这一饱和电流值（6 nA）直接反映了入射光通量的大小和阴极的量子效率，是计算阴极灵敏度的关键参数。从阴极灵敏度的测量精度来看，由于电流值仅在nA量级，相对测量误差较大，这也是为什么阳极灵敏度通常作为光电倍增管的主要性能指标。')

# 十、附件
h1('十、附件')
body('预习报告附后。')

# 保存
doc.save(OUTPUT_DOCX)
print(f"\n报告已保存至: {OUTPUT_DOCX}")
