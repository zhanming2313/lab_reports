#!/usr/bin/env python3
"""莫尔条纹实验报告生成器"""

import os, re, sys
import numpy as np
from scipy import stats
import matplotlib
matplotlib.use('Agg')
matplotlib.rcParams['font.sans-serif'] = ['Songti SC', 'Heiti TC', 'PingFang HK', 'DejaVu Sans']
matplotlib.rcParams['axes.unicode_minus'] = False
matplotlib.rcParams['font.family'] = 'sans-serif'
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Pt, Cm, Emu, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import lxml.etree as etree

BASE = '/Users/zhangyiming/Desktop/cc/实验报告/莫尔条纹'
sys.path.insert(0, '/Users/zhangyiming/.claude/skills/chinese-lab-report/scripts')
from omeq import OMathBuilder, make_eq_xml

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Part 1: Data Processing
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

# --- 1.1 放大倍数M测定 ---
mag_data = {
    5: {  # θ = 5°
        'Bp': 60,
        'pairs': [
            (99.4, 102.503),
            (100.389, 102.918),
            (103.97, 106.482),
            (96.97, 99.5),
            (96.831, 99.508),
            (96.98, 99.504),
        ]
    },
    10: {  # θ = 10°
        'Bp': 22.5,
        'pairs': [
            (99.574, 102.15),
            (101.609, 104.151),
            (96.413, 99.16),
            (98.162, 100.68),
            (97.046, 99.675),
            (97.031, 99.68),
        ]
    }
}

mag_results = {}
for theta, dat in mag_data.items():
    L_vals = [(b - a) / 5 for a, b in dat['pairs']]
    L_mean = np.mean(L_vals)
    L_std = np.std(L_vals, ddof=1)
    Bp = dat['Bp']
    M = Bp / L_mean
    mag_results[theta] = {'L_vals': L_vals, 'L_mean': L_mean, 'L_std': L_std, 'M': M, 'Bp': Bp}

# --- 1.2 光栅常数d测定 ---
d_data_k = [0, 5, 10, 15, 20, 25, 30, 35, 40, 45]
d_data_Lx = [104.921, 102.425, 99.939, 97.46, 94.919, 92.468, 89.931, 87.462, 84.921, 82.47]
# Convert comma to dot if needed
d_data_Lx = [float(str(x).replace(',', '.')) for x in d_data_Lx]
d_delta_L = [d_data_Lx[0] - x for x in d_data_Lx]  # ΔLk = L0 - Lk

d_slope, d_intercept, d_r_value, d_p_value, d_std_err = stats.linregress(d_data_k, d_delta_L)
d_fitted = d_slope * np.array(d_data_k) + d_intercept

d_true = 0.500  # mm
d_rel_error = abs(d_slope - d_true) / d_true * 100

# --- 1.3 径向圆光栅角位移测定 ---
radial_k = [0, 5, 10, 15, 20, 25, 30, 35, 40, 45]
radial_theta = [0, 5, 10, 15.2, 20.2, 25.5, 30.5, 35.6, 41, 46]
radial_delta = [t - radial_theta[0] for t in radial_theta]

r_slope, r_intercept, r_r_value, r_p_value, r_std_err = stats.linregress(radial_k, radial_delta)
r_fitted = r_slope * np.array(radial_k) + r_intercept

a_true = 1.0  # degrees
r_rel_error = abs(r_slope - a_true) / a_true * 100

# --- 1.4 切向圆光栅角位移测定 ---
tang_k = [0, 5, 10, 15, 20, 25, 30, 35, 40, 45]
tang_reading = [0, 5, 10, 15.5, 20.5, 26, 30.5, 36, 41.5, 46]
tang_delta = [t - tang_reading[0] for t in tang_reading]

t_slope, t_intercept, t_r_value, t_p_value, t_std_err = stats.linregress(tang_k, tang_delta)
t_fitted = t_slope * np.array(tang_k) + t_intercept

t_rel_error = abs(t_slope - a_true) / a_true * 100

print("=== Data Processing Results ===")
print(f"Magnification θ=5°: M={mag_results[5]['M']:.2f}, L̄={mag_results[5]['L_mean']:.4f}mm")
print(f"Magnification θ=10°: M={mag_results[10]['M']:.2f}, L̄={mag_results[10]['L_mean']:.4f}mm")
print(f"Grating constant d: slope={d_slope:.4f}mm, r²={d_r_value**2:.6f}, rel_err={d_rel_error:.2f}%")
print(f"Radial a: slope={r_slope:.4f}°, r²={r_r_value**2:.6f}, rel_err={r_rel_error:.2f}%")
print(f"Tangential a: slope={t_slope:.4f}°, r²={t_r_value**2:.6f}, rel_err={t_rel_error:.2f}%")

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Part 2: Chart Generation
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def make_chart(x, y, y_fit, xlabel, ylabel, title, fname, fit_label=None):
    fig, ax = plt.subplots(figsize=(8, 5.5))
    ax.plot(x, y, 'o', color='black', markersize=7, label='实验数据', zorder=5)
    ax.plot(x, y_fit, '-', color='black', linewidth=1.5, label=fit_label or '线性拟合', zorder=4)
    ax.set_xlabel(xlabel, fontsize=18)
    ax.set_ylabel(ylabel, fontsize=18)
    ax.tick_params(axis='both', labelsize=16)
    ax.grid(True, linestyle='--', color='gray', alpha=0.3)
    ax.legend(fontsize=14, frameon=True, facecolor='white', edgecolor='gray', fancybox=False)
    fig.tight_layout()
    fig.savefig(fname, dpi=200, bbox_inches='tight')
    plt.close(fig)
    print(f"Chart saved: {fname}")

chart_dir = os.path.join(BASE, 'report_images')
os.makedirs(chart_dir, exist_ok=True)

# Chart 1: 光栅常数测定 ΔLk vs k
make_chart(
    d_data_k, d_delta_L, d_fitted,
    'Fringe count $k$', 'Displacement $\\Delta L_k$ (mm)',
    'Grating constant measurement',
    os.path.join(chart_dir, 'chart_grating_constant.png'),
    fit_label=f'$\\Delta L_k = {d_slope:.4f}k {d_intercept:+.4f}$\n$R^2 = {d_r_value**2:.4f}$'
)

# Chart 2: 径向角位移 Δθk vs k
make_chart(
    radial_k, radial_delta, r_fitted,
    'Fringe count $k$', 'Angular displacement $\\Delta\\theta_k$ (°)',
    'Radial grating angular measurement',
    os.path.join(chart_dir, 'chart_radial.png'),
    fit_label=f'$\\Delta\\theta_k = {r_slope:.4f}k {r_intercept:+.4f}$\n$R^2 = {r_r_value**2:.4f}$'
)

# Chart 3: 切向角位移 Δθk vs k
make_chart(
    tang_k, tang_delta, t_fitted,
    'Fringe count $k$', 'Angular displacement $\\Delta\\theta_k$ (°)',
    'Tangential grating angular measurement',
    os.path.join(chart_dir, 'chart_tangential.png'),
    fit_label=f'$\\Delta\\theta_k = {t_slope:.4f}k {t_intercept:+.4f}$\n$R^2 = {t_r_value**2:.4f}$'
)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Part 3: Word Document Generation
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

doc = Document()

# --- Page setup ---
for section in doc.sections:
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.18)
    section.right_margin = Cm(3.18)

# Helper functions
def add_title(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.name = '黑体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    run.font.size = Pt(22)
    run.bold = True
    p_fmt = p.paragraph_format
    p_fmt.space_before = Pt(12)
    p_fmt.space_after = Pt(12)
    p_fmt.line_spacing = 1.0

def add_heading1(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    run.font.name = '黑体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    run.font.size = Pt(16)
    run.bold = True
    p_fmt = p.paragraph_format
    p_fmt.space_before = Pt(6)
    p_fmt.space_after = Pt(4)
    p_fmt.line_spacing = 1.0

def add_heading2(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(14)
    run.bold = False
    p_fmt = p.paragraph_format
    p_fmt.space_before = Pt(4)
    p_fmt.space_after = Pt(2)
    p_fmt.line_spacing = 1.0

def add_body(text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(12)
    p_fmt = p.paragraph_format
    p_fmt.first_line_indent = Emu(266700)
    p_fmt.line_spacing = 1.0
    p_fmt.space_before = Pt(0)
    p_fmt.space_after = Pt(0)
    return p

def add_body_no_indent(text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(12)
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.space_before = Pt(0)
    p_fmt.space_after = Pt(0)
    return p

def add_formula(ob):
    """Add an OMath formula to the document."""
    xml_str = make_eq_xml(ob.build())
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.space_before = Pt(3)
    p_fmt.space_after = Pt(3)
    p_fmt.first_line_indent = Emu(0)
    # Insert OMath XML
    p._element.append(etree.fromstring(xml_str))
    return p

def add_figure(image_path, caption):
    """Add a figure with caption below. Width = 10cm to avoid page break gaps."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.first_line_indent = Emu(0)
    p_fmt.space_before = Pt(2)
    p_fmt.space_after = Pt(0)
    run = p.add_run()
    run.add_picture(image_path, width=Cm(10))
    # Caption
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = p2.add_run(caption)
    run2.font.name = '宋体'
    run2._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run2.font.size = Pt(10.5)
    run2.bold = True
    p2_fmt = p2.paragraph_format
    p2_fmt.line_spacing = 1.0
    p2_fmt.space_before = Pt(2)
    p2_fmt.space_after = Pt(6)
    p2_fmt.first_line_indent = Emu(0)

def add_figure_placeholder(caption):
    """Add a placeholder caption for principle diagrams (user pastes image later)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f'[{caption}（请粘贴图片）]')
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(10.5)
    run.font.color.rgb = RGBColor(128, 128, 128)
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.space_before = Pt(4)
    p_fmt.space_after = Pt(2)
    p_fmt.first_line_indent = Emu(0)
    # Caption below placeholder
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = p2.add_run(caption)
    run2.font.name = '宋体'
    run2._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run2.font.size = Pt(10.5)
    run2.bold = True
    p2_fmt = p2.paragraph_format
    p2_fmt.line_spacing = 1.0
    p2_fmt.space_before = Pt(2)
    p2_fmt.space_after = Pt(6)
    p2_fmt.first_line_indent = Emu(0)

def add_table_caption(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(12)
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.space_before = Pt(4)
    p_fmt.space_after = Pt(2)
    p_fmt.first_line_indent = Emu(0)

def make_subscript_text(paragraph, text):
    """Add text with subscript support using format like 'λ₀' for lambda with subscript 0.
    Use format: text before | subscript | ^superscript^ for combined.
    Actually, we'll create a helper that builds Word subscript XML."""
    return paragraph  # placeholder, handled by specialized function

def add_para_with_subscript(parts):
    """Add paragraph with mixed normal and subscript text.
    parts: list of tuples ('text', style) where style is 'normal', 'sub', or 'super'
    """
    p = doc.add_paragraph()
    p_fmt = p.paragraph_format
    p_fmt.first_line_indent = Emu(266700)
    p_fmt.line_spacing = 1.0
    p_fmt.space_before = Pt(0)
    p_fmt.space_after = Pt(0)
    for text, style in parts:
        run = p.add_run(text)
        run.font.name = '宋体'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        run.font.size = Pt(12)
        if style == 'sub':
            rpr = run._element.rPr
            if rpr is None:
                rpr = parse_xml(f'<w:rPr {nsdecls("w")}></w:rPr>')
                run._element.insert(0, rpr)
            vert = parse_xml(f'<w:vertAlign {nsdecls("w")} w:val="subscript"/>')
            rpr.append(vert)
        elif style == 'super':
            rpr = run._element.rPr
            if rpr is None:
                rpr = parse_xml(f'<w:rPr {nsdecls("w")}></w:rPr>')
                run._element.insert(0, rpr)
            vert = parse_xml(f'<w:vertAlign {nsdecls("w")} w:val="superscript"/>')
            rpr.append(vert)
    return p

def set_cell_text(cell, text, bold=False, size=12, font_name='宋体', alignment=WD_ALIGN_PARAGRAPH.CENTER):
    """Set cell text with formatting."""
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = alignment
    run = p.add_run(str(text))
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    run.font.size = Pt(size)
    run.bold = bold
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.space_before = Pt(0)
    p_fmt.space_after = Pt(0)

def shade_cells(row, color='D9E2F3'):
    for cell in row.cells:
        shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>')
        cell._tc.get_or_add_tcPr().append(shading)

def set_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}></w:tblPr>')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

# ════════════════════════════════════════
# 报告正文
# ════════════════════════════════════════

add_title('莫尔效应及光栅传感实验报告')

# — 一、实验目的 —
add_heading1('一、实验目的')
add_body('1. 理解莫尔现象的产生机理。')
add_body('2. 了解光栅传感器的结构。')
add_body('3. 观察直线光栅、径向圆光栅、切向圆光栅的莫尔条纹并验证其特性。')
add_body('4. 用直线光栅测量线位移。')
add_body('5. 用圆光栅测量角位移。')

# — 二、实验原理 —
add_heading1('二、实验原理')

add_heading2('1. 莫尔条纹现象')
add_body('两只光栅以很小的交角相向叠合时，在相干或非相干光的照明下，在叠合面上将出现明暗相间的条纹，称为莫尔条纹。莫尔条纹现象是光栅传感器的理论基础。')

add_heading2('（1）直线光栅莫尔条纹')
add_body('两只光栅常数相同的光栅，其刻划面相向叠合并使两者栅线有很小的交角θ，则由于挡光效应或光的衍射作用，在与光栅刻线大致垂直的方向上形成明暗相间的条纹。若主光栅与副光栅之间的夹角为θ，光栅常数为d，则相邻莫尔条纹之间的距离B为：')

add_formula(
    OMathBuilder().text('B = ').fraction('d', OMathBuilder().text('2sin').fraction('θ', '2'))
)
add_formula(
    OMathBuilder().text('B ≈ ').fraction('d', 'θ').text('    （θ 很小时）')
)

add_figure_placeholder('图1  直线光栅莫尔条纹示意图')

add_body('直线光栅莫尔条纹的主要特性：')
add_body('（a）同步性：在保持两光栅交角一定的情况下，使一个光栅固定，另一个光栅沿栅线的垂直方向运动，每移动一个栅距d，莫尔条纹移动一个条纹间距B，若光栅反向运动，则莫尔条纹的移动方向也相反。')
add_body('（b）位移放大作用：当两光栅交角θ很小时，相当于把栅距d放大了1/θ倍，莫尔条纹可以将很小的光栅位移同步放大为莫尔条纹的位移。')
add_body('（c）误差减小作用：光电器件获取的莫尔条纹是两光栅重合区域所有光栅线综合作用的结果，对刻画误差有平均作用。')

add_heading2('（2）径向圆光栅莫尔条纹')
add_body('径向圆光栅是指大量在空间均匀分布且指向圆心的刻线形成的光栅，相邻刻线之间的夹角α称为栅距角。两只栅距角相同的径向圆光栅相向叠合产生同心圆族莫尔条纹。当其中一只光栅转动时，圆族将向外扩张或向内收缩，每转动1个栅距角，莫尔条纹移动一个条纹宽度。')
add_figure_placeholder('图2  径向圆光栅莫尔条纹图')

add_heading2('（3）切向圆光栅莫尔条纹')
add_body('切向圆光栅是由空间分布均匀且都与一个半径很小的圆相切的众多刻线构成的圆光栅。两只小圆半径相同、栅距角相同的切向圆光栅相向同心叠合产生一组同心圆环莫尔条纹。当其中一只光栅转动时，圆族将向外扩张或向内收缩。')
add_figure_placeholder('图3  切向圆光栅莫尔条纹图')

add_heading2('2. 光栅传感器')
add_body('光栅传感器由光源系统、光栅系统、光电转换及处理系统组成。光源系统给光栅系统提供照明；光栅系统用于产生各种类型的莫尔条纹；光电转换及处理系统用于检测莫尔条纹的变化并经适当处理后转换为位移或角度的变换。')
add_figure_placeholder('图4  光栅传感器系统组成示意图')

add_heading2('3. 线位移与角位移测量原理')
add_body('利用直线光栅测量线位移时，光栅移动距离ΔL与条纹移动数k满足关系：')
add_formula(OMathBuilder().text('ΔL = kd'))
add_body('利用圆光栅测量角位移时，光栅转动角度Δθ与条纹移动数k满足关系：')
add_formula(OMathBuilder().text('Δθ = kα'))

# — 三、实验仪器 —
add_heading1('三、实验仪器')
add_body('实验仪器由光栅传感实验仪主机、主光栅基座、副光栅滑座（含副光栅、可转动副光栅座及角度读数盘）、摄像头、监视器及连接线组成。主光栅基座上印有直线光栅、径向圆光栅和切向圆光栅三种光栅，配合百分手轮和读数装置（直尺）实现位移的精密控制与读数。')
add_figure_placeholder('图5  实验装置结构图')
add_figure_placeholder('图6  主光栅基座')
add_figure_placeholder('图7  副光栅滑座')
add_figure_placeholder('图8  摄像头升降台')

# — 四、实验内容与步骤 —
add_heading1('四、实验内容与步骤')

add_heading2('1. 仪器调节与预热')
add_body('打开仪器电源开关，主光栅板背光灯点亮。安装副光栅滑座，使滑座上的卡片插入读数装置滑块上的卡槽中。安装摄像头并连接视频接头，调整摄像头升降台的位置，使监视器上清晰显示莫尔条纹图案。')

add_heading2('2. 直线光栅莫尔条纹观察与放大倍数测定')
add_body('安装直线副光栅，使其0刻度线与角度读数盘0刻度大致对齐。转动副光栅座分别设定夹角θ=5°和θ=10°，监视器上呈现约3条莫尔条纹。转动手轮使莫尔条纹移动，每移动5个条纹记录手轮刻度读数L₁和L₂，记录监视器上条纹宽度B\'，数据填入表1。')

add_heading2('3. 直线光栅线位移测量（光栅常数测定）')
add_body('设定适当的光栅夹角，使监视器上出现清晰的莫尔条纹。将副光栅滑座移至最右端后反向转动手轮沿轨道运动，每移动5个莫尔条纹记录副光栅位置读数Lx，数据填入表2。为防止回程差，百分手轮须朝同一方向旋转。')

add_heading2('4. 径向圆光栅莫尔条纹观察与角位移测量')
add_body('取下摄像头，安装径向副光栅，调节两光栅中心距使其出现莫尔条纹，观察图案的对称性及转动副光栅时条纹的移动特性。随后安装摄像头并调节位置，沿同一方向转动副光栅，每移动5个莫尔条纹记录副光栅角位置读数，数据填入表3。')

add_heading2('5. 切向圆光栅莫尔条纹观察与角位移测量')
add_body('安装切向副光栅，使主副切向光栅基本同心，观察莫尔条纹的同心圆环特性。转动副光栅观察条纹的扩张与收缩。随后安装摄像头，沿同一方向转动副光栅，每移动5个莫尔条纹记录副光栅角位置读数，数据填入表4。')

# — 五、实验数据记录 —
add_heading1('五、实验数据记录')

# 表1: 放大倍数M测定
add_table_caption('表1  系统放大倍数M测定')

# θ=5° table
add_body_no_indent('θ = 5°')
t1 = doc.add_table(rows=8, cols=6)
t1.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t1)

headers1 = ['序号', 'L₁ (mm)', 'L₂ (mm)', 'L = |L₂−L₁|/5 (mm)', "B' (mm)", 'M']
for j, h in enumerate(headers1):
    set_cell_text(t1.rows[0].cells[j], h, bold=True, size=10)
shade_cells(t1.rows[0])

# Data for θ=5°
for i in range(6):
    row = t1.rows[i+1]
    n = i + 1
    l1, l2 = mag_data[5]['pairs'][i]
    L = (l2 - l1) / 5
    set_cell_text(row.cells[0], str(n), size=10)
    set_cell_text(row.cells[1], f'{l1:.3f}', size=10)
    set_cell_text(row.cells[2], f'{l2:.3f}', size=10)
    set_cell_text(row.cells[3], f'{L:.4f}', size=10)
    set_cell_text(row.cells[4], '60', size=10)
    set_cell_text(row.cells[5], f'{mag_results[5]["M"]:.1f}', size=10)

avg_row = t1.rows[7]
set_cell_text(avg_row.cells[0], '平均', bold=True, size=10)
set_cell_text(avg_row.cells[1], '', size=10)
set_cell_text(avg_row.cells[2], '', size=10)
set_cell_text(avg_row.cells[3], f'{mag_results[5]["L_mean"]:.4f}', bold=True, size=10)
set_cell_text(avg_row.cells[4], '60', size=10)
set_cell_text(avg_row.cells[5], f'{mag_results[5]["M"]:.1f}', bold=True, size=10)

# θ=10° table
add_body_no_indent('θ = 10°')
t1b = doc.add_table(rows=8, cols=6)
t1b.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t1b)

for j, h in enumerate(headers1):
    set_cell_text(t1b.rows[0].cells[j], h, bold=True, size=10)
shade_cells(t1b.rows[0])

for i in range(6):
    row = t1b.rows[i+1]
    n = i + 1
    l1, l2 = mag_data[10]['pairs'][i]
    L = (l2 - l1) / 5
    set_cell_text(row.cells[0], str(n), size=10)
    set_cell_text(row.cells[1], f'{l1:.3f}', size=10)
    set_cell_text(row.cells[2], f'{l2:.3f}', size=10)
    set_cell_text(row.cells[3], f'{L:.4f}', size=10)
    set_cell_text(row.cells[4], '22.5', size=10)
    set_cell_text(row.cells[5], f'{mag_results[10]["M"]:.1f}', size=10)

avg_row2 = t1b.rows[7]
set_cell_text(avg_row2.cells[0], '平均', bold=True, size=10)
set_cell_text(avg_row2.cells[1], '', size=10)
set_cell_text(avg_row2.cells[2], '', size=10)
set_cell_text(avg_row2.cells[3], f'{mag_results[10]["L_mean"]:.4f}', bold=True, size=10)
set_cell_text(avg_row2.cells[4], '22.5', size=10)
set_cell_text(avg_row2.cells[5], f'{mag_results[10]["M"]:.1f}', bold=True, size=10)

# 表2: 光栅常数d测定
add_table_caption('表2  光栅常数d测定')
t2 = doc.add_table(rows=11, cols=4)
t2.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t2)

h2 = ['条纹移动数 k', '副光栅读数 Lx (mm)', '位移 ΔLk (mm)', '']
for j, h in enumerate(h2):
    set_cell_text(t2.rows[0].cells[j], h, bold=True, size=10)
shade_cells(t2.rows[0])

for i in range(10):
    row = t2.rows[i+1]
    set_cell_text(row.cells[0], str(d_data_k[i]), size=10)
    set_cell_text(row.cells[1], f'{d_data_Lx[i]:.3f}', size=10)
    set_cell_text(row.cells[2], f'{d_delta_L[i]:.3f}', size=10)
    set_cell_text(row.cells[3], '', size=10)

# 表3: 径向圆光栅角位移测定
add_table_caption('表3  径向圆光栅角位移测定')
t3 = doc.add_table(rows=11, cols=3)
t3.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t3)

h3 = ['条纹移动数 k', '副光栅角位置 θ (°)', '角位移 Δθk (°)']
for j, h in enumerate(h3):
    set_cell_text(t3.rows[0].cells[j], h, bold=True, size=10)
shade_cells(t3.rows[0])

for i in range(10):
    row = t3.rows[i+1]
    set_cell_text(row.cells[0], str(radial_k[i]), size=10)
    set_cell_text(row.cells[1], f'{radial_theta[i]:.1f}', size=10)
    set_cell_text(row.cells[2], f'{radial_delta[i]:.1f}', size=10)

# 表4: 切向圆光栅角位移测定
add_table_caption('表4  切向圆光栅角位移测定')
t4 = doc.add_table(rows=11, cols=3)
t4.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t4)

h4 = ['条纹移动数 k', '副光栅角位置 (°)', '角位移 Δθk (°)']
for j, h in enumerate(h4):
    set_cell_text(t4.rows[0].cells[j], h, bold=True, size=10)
shade_cells(t4.rows[0])

for i in range(10):
    row = t4.rows[i+1]
    set_cell_text(row.cells[0], str(tang_k[i]), size=10)
    set_cell_text(row.cells[1], f'{tang_reading[i]:.1f}', size=10)
    set_cell_text(row.cells[2], f'{tang_delta[i]:.1f}', size=10)

# — 六、数据处理与作图 —
add_heading1('六、数据处理与作图')

add_heading2('1. 系统放大倍数计算')
add_body('根据公式 M = B\'/L̄，其中L̄为每移动一个莫尔条纹对应的手轮读数变化量的平均值：')

add_para_with_subscript([
    ('θ = 5°时：', 'normal'),
])
b5 = mag_results[5]
L5_str = ', '.join([f'{v:.4f}' for v in b5['L_vals']])
add_body(f'各次测量L值：{L5_str}')
add_body(f'L̄ = {b5["L_mean"]:.4f} mm，B\' = {b5["Bp"]} mm')
add_formula(
    OMathBuilder().text(f'M = {b5["Bp"]} / {b5["L_mean"]:.4f} = {b5["M"]:.1f}')
)

add_para_with_subscript([
    ('θ = 10°时：', 'normal'),
])
b10 = mag_results[10]
L10_str = ', '.join([f'{v:.4f}' for v in b10['L_vals']])
add_body(f'各次测量L值：{L10_str}')
add_body(f'L̄ = {b10["L_mean"]:.4f} mm，B\' = {b10["Bp"]} mm')
add_formula(
    OMathBuilder().text(f'M = {b10["Bp"]} / {b10["L_mean"]:.4f} = {b10["M"]:.1f}')
)

add_heading2('2. 光栅常数d测定')
add_body('以条纹移动数k为横坐标、位移ΔLk为纵坐标进行线性拟合，得到直线斜率即为光栅常数d。')
add_formula(
    OMathBuilder().text(f'ΔLk = {d_slope:.4f}k {d_intercept:+.4f}')
)
add_para_with_subscript([
    (f'拟合得到光栅常数 d = {d_slope:.4f} mm', 'normal'),
])
add_body(f'光栅常数标准值 d₀ = 0.500 mm。')
add_body(f'相对误差：δ = |{d_slope:.4f} − 0.500| / 0.500 × 100% = {d_rel_error:.2f}%')
add_formula(
    OMathBuilder().text(f'd = {d_slope:.4f} mm,  δ = {d_rel_error:.2f}%')
)

add_figure(os.path.join(chart_dir, 'chart_grating_constant.png'), '图9  光栅常数测定线性拟合')

add_heading2('3. 径向圆光栅角位移测定')
add_body('以条纹移动数k为横坐标、角位移Δθk为纵坐标进行线性拟合，得到直线斜率即为栅距角α。')
add_formula(
    OMathBuilder().text(f'Δθk = {r_slope:.4f}k {r_intercept:+.4f}')
)
add_para_with_subscript([
    (f'拟合得到栅距角 α = {r_slope:.4f}°', 'normal'),
])
add_body(f'栅距角标准值 α₀ = 1.0°。')
add_body(f'相对误差：δ = |{r_slope:.4f} − 1.0| / 1.0 × 100% = {r_rel_error:.2f}%')
add_formula(
    OMathBuilder().text(f'α = {r_slope:.4f}°,  δ = {r_rel_error:.2f}%')
)

add_figure(os.path.join(chart_dir, 'chart_radial.png'), '图10  径向圆光栅角位移测定线性拟合')

add_heading2('4. 切向圆光栅角位移测定')
add_body('以条纹移动数k为横坐标、角位移Δθk为纵坐标进行线性拟合，得到直线斜率即为栅距角α。')
add_formula(
    OMathBuilder().text(f'Δθk = {t_slope:.4f}k {t_intercept:+.4f}')
)
add_para_with_subscript([
    (f'拟合得到栅距角 α = {t_slope:.4f}°', 'normal'),
])
add_body(f'栅距角标准值 α₀ = 1.0°。')
add_body(f'相对误差：δ = |{t_slope:.4f} − 1.0| / 1.0 × 100% = {t_rel_error:.2f}%')
add_formula(
    OMathBuilder().text(f'α = {t_slope:.4f}°,  δ = {t_rel_error:.2f}%')
)

add_figure(os.path.join(chart_dir, 'chart_tangential.png'), '图11  切向圆光栅角位移测定线性拟合')

# — 七、实验结果 —
add_heading1('七、实验结果')
add_body('本次实验成功观察了直线光栅、径向圆光栅和切向圆光栅的莫尔条纹特性，验证了莫尔条纹的同步性、位移放大作用和误差减小作用。通过直线光栅测量线位移，测得光栅常数d = {:.4f} mm，与标准值0.500 mm的相对误差为{:.2f}%。通过径向圆光栅测量角位移，测得栅距角α = {:.4f}°，与标准值1.0°的相对误差为{:.2f}%。通过切向圆光栅测量角位移，测得栅距角α = {:.4f}°，与标准值1.0°的相对误差为{:.2f}%。三组实验结果均在合理误差范围内与理论值吻合，验证了ΔL = kd和Δθ = kα的位移测量关系。'.format(
    d_slope, d_rel_error,
    r_slope, r_rel_error,
    t_slope, t_rel_error
))

# — 八、误差分析 —
add_heading1('八、误差分析')
add_heading2('1. 仪器误差')
add_body('百分手轮和直尺的读数精度有限（手轮最小分度值0.01 mm，直尺分度值1 mm），带来读数误差。角度读数盘的分辨率约为1°，在设定光栅夹角和读取角位置时存在±0.5°的估读误差。')
add_heading2('2. 回程差')
add_body('尽管实验中注意朝同一方向旋转手轮以减小回程差，但机械传动系统的间隙仍可能对位移读数产生微小影响，特别是在改变旋转方向时。')
add_heading2('3. 环境与人为误差')
add_body('监视器上莫尔条纹宽度B\'的测量依赖目视估读，由于条纹边界存在一定的模糊区域，测量结果存在主观误差。手轮操作的平稳性和条纹计数的准确性也受到操作者熟练程度的影响。')
add_heading2('4. 理论模型近似')
add_body('公式B ≈ d/θ仅在小角度近似下成立，实验中使用的夹角（5°和10°）并非无穷小，近似的精度有限。光栅刻划的局部不均匀性也会使实际条纹间距偏离理论值。')
add_heading2('5. 改进方法')
add_body('采用高精度位移传感器（如光栅尺或激光干涉仪）代替手轮读数可提高位移测量精度。使用CCD图像采集与计算机图像处理技术对莫尔条纹进行自动计数和宽度测量，可减少人为读数误差。多次重复测量取平均也能有效降低随机误差。')

# — 九、讨论与思考 —
add_heading1('九、讨论与思考')
add_body('本次实验完整地验证了莫尔效应在精密位移测量中的应用。从实验结果来看，直线光栅的线位移测量和两种圆光栅的角位移测量均表现出良好的线性关系（R²均接近1），说明莫尔条纹计数法是一种可靠的位移测量手段。')
add_body('光栅传感器的核心优势在于其"放大"作用：通过调整光栅夹角θ，可以将微小的栅距d放大为易于测量的莫尔条纹宽度B，实现高精度的位移检测。同时，莫尔条纹的"平均效应"能够有效抑制光栅刻划的局部误差，这是光学测量方法相比机械接触式测量的重要优势。')
add_body('在径向圆光栅和切向圆光栅的角位移测量中，两种光栅的测量结果较为接近，说明二者均能有效实现角位移的精确测量。径向圆光栅的莫尔条纹为同心圆族，而切向圆光栅的莫尔条纹同样为同心圆环，二者在转动过程中都表现为条纹的向外扩张或向内收缩，测量原理一致。')
add_body('值得注意的是，径向圆光栅在k=40和45时对应的角度读数分别为41°和46°，而切向圆光栅在相同k值下读数分别为41.5°和46°，两者非常接近，说明两种方法的测量结果具有良好的一致性。然而在k=20~30区间，两种光栅的读数差异稍大（径向20.2°→25.5°→30.5°，切向20.5°→26.0°→30.5°），这可能是由于光栅安装的偏心或手动操作的不平稳所致。')
add_body('通过实验可以深刻理解莫尔计量学的物理意义：莫尔条纹本质上是两列周期性结构叠加产生的"差拍"现象，类似于光学中的干涉原理。条纹间距对两光栅的相对位移极其敏感，这正是光栅传感器能够实现高精度测量的物理基础。在工业应用中，配合光电探测和电子细分技术，光栅传感器的分辨率可以达到纳米量级，广泛应用于数控机床、精密定位、坐标测量等领域。')

# — 十、附件 —
add_heading1('十、附件')
add_body('（预习报告图片粘贴处）')

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Self-check
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

doc_path = os.path.join(BASE, '莫尔条纹实验报告.docx')
doc.save(doc_path)
print(f"\nReport saved: {doc_path}")

# Verification
doc2 = Document(doc_path)
body = doc2.element.body

# Check OMath for XML escaping
print("\n--- Self-check: OMath XML ---")
issues = 0
for om in body.findall('.//' + qn('m:oMath')):
    for t in om.findall('.//' + qn('m:t')):
        if t.text and '<m:' in t.text:
            print(f"  BUG: OMath contains raw XML: {t.text[:50]}")
            issues += 1

if issues == 0:
    print("  OMath check: PASS (no escaped XML)")

# Count images
drawings = body.findall('.//' + qn('w:drawing'))
print(f"  Images: {len(drawings)}")

# Count sections (headings)
print("  Sections in report:")
for p in doc2.paragraphs:
    if p.runs and p.runs[0].bold and p.runs[0].font.size and p.runs[0].font.size >= Pt(16):
        print(f"    ✓ {p.text}")
