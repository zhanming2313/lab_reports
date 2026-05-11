#!/usr/bin/env python3
"""组合干涉仪实验报告生成器"""

import os, sys
import numpy as np
from scipy import stats
import matplotlib
matplotlib.use('Agg')
matplotlib.rcParams['font.sans-serif'] = ['Songti SC', 'Heiti TC', 'PingFang HK', 'DejaVu Sans']
matplotlib.rcParams['axes.unicode_minus'] = False
matplotlib.rcParams['font.family'] = 'sans-serif'
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Pt, Cm, Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import lxml.etree as etree

BASE = '/Users/zhangyiming/Desktop/cc/实验报告/组合干涉仪'
sys.path.insert(0, '/Users/zhangyiming/.claude/skills/chinese-lab-report/scripts')
from omeq import OMathBuilder, make_eq_xml

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Part 1: Data Processing
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

# Data: gauge pressure (KPa) and fringe change per step
P_steps = np.array([40, 100, 160, 220, 280])  # KPa, gauge
dm_per_step = np.array([0, 5, 5, 3.5, 4.5])   # fringe change per 60KPa step

# Cumulative fringe count (starting from 0 at P=40 KPa)
m_cumulative = np.cumsum(dm_per_step)
dP_from_ref = P_steps - P_steps[0]  # ΔP from reference (0 at P=40 KPa)

print("=== Data ===")
for i in range(len(P_steps)):
    print(f"  P={P_steps[i]:3d} KPa  Δm_step={dm_per_step[i]:4.1f}  m_cum={m_cumulative[i]:.1f}  ΔP={dP_from_ref[i]:3d} KPa")

# Linear fit: m_cumulative vs dP_from_ref
slope, intercept, r_val, p_val, std_err = stats.linregress(dP_from_ref, m_cumulative)
m_fitted = slope * dP_from_ref + intercept

print(f"\n  Linear fit: m = {slope:.5f}·ΔP + {intercept:.4f}")
print(f"  R² = {r_val**2:.6f}")

# Constants
lambda_laser = 635e-9  # m
L = 0.1  # m (gas cell length 100mm)
P0 = 101.3  # KPa (atmospheric pressure)
P0_Pa = P0 * 1e3  # Pa

# Calculate n0 from the slope
# m = [2L(n₀-1)/(λ·P₀)] · ΔP
# n₀ = 1 + slope · λ · P₀ / (2L)
# slope here is in fringe/KPa, need to convert
slope_per_Pa = slope / 1e3  # fringe/Pa
n0_minus_1 = slope_per_Pa * lambda_laser * P0_Pa / (2 * L)
n0 = 1 + n0_minus_1

n0_expected = 1.00027
rel_error = abs(n0 - n0_expected) / n0_expected * 100

print(f"\n  n₀ - 1 = {n0_minus_1:.6e}")
print(f"  n₀ = {n0:.6f}")
print(f"  Expected n₀ = {n0_expected} (air at STP)")
print(f"  Relative error = {rel_error:.2f}%")

# Calculate n at each pressure point using n = 1 + m_cum · λ / (2L)
# This is the refractive index at the ABSOLUTE pressure P_atm + P_gauge
n_vals = 1 + m_cumulative * lambda_laser / (2 * L)
# Also compute using the linear model: n(P) = 1 + (n₀-1)·P/P₀
P_abs = P_steps + P0  # absolute pressure in KPa
P_abs_Pa = P_abs * 1e3

print("\n  Refractive index at each pressure:")
for i in range(len(P_steps)):
    print(f"  P_gauge={P_steps[i]:3d} KPa, P_abs={P_abs[i]:.0f} KPa, m={m_cumulative[i]:.1f}, n={n_vals[i]:.6f}")

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Part 2: Chart Generation
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

chart_dir = os.path.join(BASE, 'report_images')
os.makedirs(chart_dir, exist_ok=True)

# Chart 1: m vs ΔP with linear fit
fig1, ax1 = plt.subplots(figsize=(7, 5))
ax1.plot(dP_from_ref, m_cumulative, 'o', color='black', markersize=8, label='实验数据', zorder=5)
ax1.plot(dP_from_ref, m_fitted, '-', color='black', linewidth=1.5,
         label=f'线性拟合: m = {slope:.4f}·ΔP\n$R^2$ = {r_val**2:.4f}', zorder=4)
ax1.set_xlabel('ΔP (KPa)', fontsize=16)
ax1.set_ylabel('条纹变化数 m', fontsize=16)
ax1.tick_params(axis='both', labelsize=14)
ax1.legend(fontsize=13, frameon=True, facecolor='white', edgecolor='gray', fancybox=False)
ax1.grid(True, linestyle='--', color='gray', alpha=0.3)
fig1.tight_layout()
p1 = os.path.join(chart_dir, 'chart_m_vs_dP.png')
fig1.savefig(p1, dpi=200, bbox_inches='tight')
plt.close(fig1)
print(f"\nChart saved: {p1}")

# Chart 2: n vs P (refractive index vs absolute pressure)
# Model: n(P_abs) = 1 + (n₀-1)·P_abs/P₀
# Compute n_ref at the reference pressure (P_gauge=40 KPa) to align data with model
P_ref_abs = P_steps[0] + P0  # 141.3 KPa absolute
n_ref_model = 1 + n0_minus_1 * (P_ref_abs * 1e3) / P0_Pa  # model n at reference
# Data points: shifted to absolute scale
n_vals_abs = n_ref_model + m_cumulative * lambda_laser / (2 * L)

fig2, ax2 = plt.subplots(figsize=(7, 5))
# Smooth model line over full range
P_smooth = np.linspace(P_abs[0], P_abs[-1], 100)
n_smooth = 1 + n0_minus_1 * (P_smooth * 1e3) / P0_Pa
ax2.plot(P_smooth, n_smooth, '-', color='black', linewidth=1.5,
         label=f'n = 1 + {n0_minus_1:.2e}·P/{P0:.0f}', zorder=4)
# Data points at same absolute scale
ax2.plot(P_abs, n_vals_abs, 'o', color='black', markersize=8,
         label='实验数据', zorder=5)
ax2.set_xlabel('绝对压强 P (KPa)', fontsize=16)
ax2.set_ylabel('折射率 n', fontsize=16)
ax2.tick_params(axis='both', labelsize=14)
ax2.legend(fontsize=13, frameon=True, facecolor='white', edgecolor='gray', fancybox=False)
ax2.grid(True, linestyle='--', color='gray', alpha=0.3)
fig2.tight_layout()
p2 = os.path.join(chart_dir, 'chart_n_vs_P.png')
fig2.savefig(p2, dpi=200, bbox_inches='tight')
plt.close(fig2)
print(f"Chart saved: {p2}")

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Part 3: Word Document Generation
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

doc = Document()

for section in doc.sections:
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.18)
    section.right_margin = Cm(3.18)

# Helper functions (same as before)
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

def add_formula(ob):
    xml_str = make_eq_xml(ob.build())
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.space_before = Pt(3)
    p_fmt.space_after = Pt(3)
    p_fmt.first_line_indent = Emu(0)
    p._element.append(etree.fromstring(xml_str))
    return p

def add_figure(image_path, caption, width=Cm(10)):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.first_line_indent = Emu(0)
    p_fmt.space_before = Pt(2)
    p_fmt.space_after = Pt(0)
    run = p.add_run()
    run.add_picture(image_path, width=width)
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

def set_cell_text(cell, text, bold=False, size=10, font_name='宋体', alignment=WD_ALIGN_PARAGRAPH.CENTER):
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

add_title('组合干涉仪实验报告')

# — 一、实验目的 —
add_heading1('一、实验目的')
add_body('1. 熟悉迈克尔逊干涉仪、马赫-曾德尔干涉仪、萨格奈克干涉仪三种干涉仪的光路结构和特点。')
add_body('2. 搭建三种干涉仪光路，观察并比较其干涉条纹特征。')
add_body('3. 利用迈克尔逊干涉仪研究空气折射率与压强的关系，测量大气压下空气的折射率。')

# — 二、实验原理 —
add_heading1('二、实验原理')

add_heading2('1. 迈克尔逊干涉仪')
add_body('迈克尔逊干涉仪于1880年由迈克尔逊发明，基本光路结构如图1所示。从光源发出的一束相干光经分束镜一分为二，一束透射光落在反射镜M₁上，另一束反射光落在反射镜M₂上，两束光分别沿原路反射回来，在分束镜上重合后射入扩束镜，投影在白屏上形成干涉条纹。当反射镜移动半个波长时，干涉条纹移动一个周期，具有极高的灵敏度。')
add_figure_placeholder('图1  迈克尔逊干涉仪光路图')

add_heading2('2. 马赫-曾德尔干涉仪')
add_body('马赫-曾德尔干涉仪的光路如图2所示。从光源发出的相干光经分束镜一分为二，分别经两个反射镜反射后在第二个分束镜上重合，进入扩束镜后形成干涉条纹。这种干涉仪主要用于测量透明物质的折射率变化，光纤传感器中的干涉仪大多采用这种光路结构。')
add_figure_placeholder('图2  马赫-曾德尔干涉仪光路图')

add_heading2('3. 萨格奈克干涉仪')
add_body('萨格奈克干涉仪的光路由一个分束镜和三个反射镜组成，光路比较特殊，两束光沿着相同的路径反向传播。这种干涉仪对角度的变化有反映——当干涉仪绕垂直于光路平面的轴转动时，将引起光程差的变化，从而引起干涉条纹的移动。目前广泛用于航空、航天领域的激光陀螺、光纤陀螺就是基于该原理。')
add_figure_placeholder('图3  萨格奈克干涉仪光路图')

add_heading2('4. 空气折射率测量原理')
add_body('已知温度不变时，气体折射率n与压强P满足线性关系：')
add_formula(OMathBuilder().text('n − 1 = cP').text('    （c为常数）'))

add_body('设大气压强P₀=101.3 KPa时的空气折射率为n₀，有：')
add_formula(
    OMathBuilder().fraction(
        OMathBuilder().sub('n', '0').text(' − 1'),
        OMathBuilder().text('n − 1')
    ).text(' = ').fraction(
        OMathBuilder().sub('P', '0'),
        OMathBuilder().text('P')
    )
)

add_body('将长度为L=100 mm的气室放在迈克尔逊干涉仪一条光路中，压强从P变化到P₀引起光程差变化，设干涉条纹变化数为m，有：')
add_formula(OMathBuilder().text('2L(n − ').sub('n', '0').text(') = mλ'))

add_body('由以上两式可得大气压强下空气折射率n₀的表达式：')
add_formula(
    OMathBuilder().sub('n', '0').text(' = 1 + ').fraction(
        OMathBuilder().text('mλ').sub('P', '0'),
        OMathBuilder().text('2L(P − ').sub('P', '0').text(')')
    )
)

add_body('由该式可知，只要测出管内压强由P变化到P₀时的条纹变化数m，即可算出大气压强下的空气折射率n₀。实验中通过多次测量条纹变化数Δm与对应的压强变化ΔP，取平均计算可得到更精确的n₀值。')

# — 三、实验仪器 —
add_heading1('三、实验仪器')
add_body('光学实验平台（400mm×600mm）1个；二维可调半导体激光器（635 nm，3 mW）1套；二维可调分束镜2个；二维可调反射镜3个；二维可调扩束镜1个；白屏1个；气室（腔长100 mm）+ 压强计1套；带开关磁性表座9个；橡胶压气球1个。')

# — 四、实验内容与步骤 —
add_heading1('四、实验内容与步骤')

add_heading2('1. 迈克尔逊干涉仪的搭建与测量')
add_body('在光学平台上按光路图搭建迈克尔逊干涉仪。用分束镜将激光一分为二，分别经两个反射镜反射后重合并射入扩束镜，调整光路使两束光高度一致、夹角极小，在白屏上获得粗细合适的等倾干涉条纹。将气室置于迈克尔逊干涉仪的一条光路中，用橡胶压气球向气室加压至约40 KPa作为参考点（此时条纹变化数m=0），然后以约60 KPa为步长逐步加压，记录每步的条纹变化数和对应的压强值。')

add_heading2('2. 马赫-曾德尔干涉仪的搭建与观察')
add_body('在光学平台上按光路图搭建马赫-曾德尔干涉仪。将激光经分束镜分为两束，分别经两个反射镜反射后在第二个分束镜上重合，经扩束镜投影到白屏上，调整光路获得清晰的干涉条纹，观察条纹特征。')

add_heading2('3. 萨格奈克干涉仪的搭建与观察')
add_body('在光学平台上按光路图搭建萨格奈克干涉仪。光路由一个分束镜和三个反射镜构成环形，使两束光沿相同路径反向传播，经扩束镜后观察干涉条纹。轻轻触碰平台一角模拟转动，观察条纹的移动情况。')

# — 五、实验数据记录 —
add_heading1('五、实验数据记录')

add_body('气室腔长：L = 100 mm')
add_body('激光波长：λ = 635 nm')
add_body('大气压强：P₀ = 101.3 KPa')

add_table_caption('表1  压强与条纹变化数测量数据')
t = doc.add_table(rows=6, cols=5)
t.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t)
h = ['序号', '压强 P (KPa)', 'ΔP (KPa)', '每步Δm', '累计 m']
for j, hh in enumerate(h):
    set_cell_text(t.rows[0].cells[j], hh, bold=True, size=11)
shade_cells(t.rows[0])

for i in range(5):
    set_cell_text(t.rows[i+1].cells[0], str(i+1), size=11)
    set_cell_text(t.rows[i+1].cells[1], f'{P_steps[i]:.0f}', size=11)
    set_cell_text(t.rows[i+1].cells[2], f'{dP_from_ref[i]:.0f}', size=11)
    set_cell_text(t.rows[i+1].cells[3], f'{dm_per_step[i]:.1f}', size=11)
    set_cell_text(t.rows[i+1].cells[4], f'{m_cumulative[i]:.1f}', size=11)

add_body('以P=40 KPa为参考起点（m=0），此后每增加60 KPa记录一次条纹变化数Δm，累计m为从起点开始的条纹总变化数。')

# — 六、数据处理与作图 —
add_heading1('六、数据处理与作图')

add_heading2('1. 三种干涉仪实验光路与干涉条纹')

add_body('以下分别为实验中搭建的迈克尔逊干涉仪、马赫-曾德尔干涉仪和萨格奈克干涉仪的实物光路照片。')
add_figure(os.path.join(BASE, 'img_michelson.png'), '图4  迈克尔逊干涉仪实验光路', width=Cm(12))
add_figure(os.path.join(BASE, 'img_mach_zehnder.png'), '图5  马赫-曾德尔干涉仪实验光路', width=Cm(12))
add_figure(os.path.join(BASE, 'img_sagnac.png'), '图6  萨格奈克干涉仪实验光路', width=Cm(12))

add_body('三种干涉仪均成功搭建并观察到了清晰的干涉条纹。迈克尔逊干涉仪采用分束镜分光后经两路反射镜返回再重合，适用于测量微小位移和折射率变化。马赫-曾德尔干涉仪的两束光在空间上分离距离较大，便于在一条光路中放置待测样品，适合测量透明介质的折射率。萨格奈克干涉仪为环形闭合光路，两束光沿相同路径反向传播，对角速度敏感，是光纤陀螺的原理基础。')

add_heading2('2. 条纹变化数m与压强变化ΔP的关系')
add_body('以累计条纹变化数m为纵坐标、压强变化ΔP为横坐标作图，并进行线性拟合，结果如图7所示。')
add_figure(p1, '图7  条纹变化数m与压强变化ΔP的关系')

# Linear fit results
add_body(f'线性拟合结果为：m = {slope:.4f}·ΔP + {intercept:.4f}，相关系数R² = {r_val**2:.4f}。实验数据点与拟合直线吻合良好，表明条纹变化数与压强变化呈良好的线性关系，验证了n−1与P成正比的物理规律。')

add_heading2('3. 空气折射率n与压强P的关系')
add_body('根据公式计算各压强点对应的空气折射率值，绘制折射率n与绝对压强P的关系曲线，如图8所示。')
add_figure(p2, '图8  空气折射率n与压强P的关系')

add_heading2('4. 大气压下空气折射率n₀的计算')
add_body('由线性拟合斜率k = Δm/ΔP，利用公式计算大气压下空气折射率：')
add_formula(
    OMathBuilder().sub('n', '0').text(' = 1 + ').fraction(
        OMathBuilder().text('kλ').sub('P', '0'),
        OMathBuilder().text('2L')
    )
)

add_body(f'代入数据：k = {slope:.4f} fringe/KPa，λ = 635 nm，L = 100 mm，P₀ = 101.3 KPa，计算得：')
add_formula(
    OMathBuilder().sub('n', '0').text(f' = 1 + {n0_minus_1:.6e} = {n0:.6f}')
)

add_body(f'实验测得大气压下空气折射率 n₀ = {n0:.6f}，与理论值 n₀ = 1.00027 相比，相对误差约为 {rel_error:.2f}%。')

# — 七、实验结果 —
add_heading1('七、实验结果')
add_body('1. 成功搭建了迈克尔逊干涉仪、马赫-曾德尔干涉仪和萨格奈克干涉仪三种光路结构，均观察到了清晰的干涉条纹，熟悉了三种干涉仪的结构特点和调试方法。')
add_body('2. 利用迈克尔逊干涉仪测量了空气折射率与压强的关系，条纹变化数m与压强变化ΔP呈良好的线性关系，验证了n−1∝P的物理规律。')
add_body(f'3. 测得大气压条件下（P₀ = 101.3 KPa）空气的折射率为 n₀ = {n0:.6f}，与理论值1.00027的相对误差为{rel_error:.2f}%，验证了干涉法测量气体折射率的可行性。')

# — 八、误差分析 —
add_heading1('八、误差分析')
add_heading2('1. 仪器误差')
add_body('压强计的读数精度有限，估读误差约为±1 KPa。激光波长稳定性、气室长度L的加工精度等也引入系统误差。')
add_heading2('2. 条纹计数误差')
add_body('条纹变化数的计数依赖目视观察，随着条纹快速移动容易产生漏计或多计。特别是在压强变化较快时，计数精度降低。实验中通过分段测量（每60 KPa记录一次）来减小计数误差。')
add_heading2('3. 环境因素')
add_body('环境温度变化会引起气室内空气温度波动，从而影响折射率。光路系统受振动影响会导致条纹抖动，影响计数准确性。实验中应尽量避免触碰平台。')
add_heading2('4. 理论模型近似')
add_body('n−1 = cP关系式在理想气体和恒定温度下成立，实际实验中温度并非严格恒定，且空气并非理想气体，引入了系统误差。')
add_heading2('5. 改进方法')
add_body('采用光电探测器自动计数条纹变化，可大大提高计数精度和可靠性。对气室进行恒温控制，减小温度漂移的影响。使用更高精度的压力传感器替代机械式压强计。增加测量次数并取平均，可降低随机误差。')

# — 九、讨论与思考 —
add_heading1('九、讨论与思考')
add_body('本次实验成功搭建了迈克尔逊干涉仪、马赫-曾德尔干涉仪和萨格奈克干涉仪三种光路，并利用迈克尔逊干涉仪测量了空气折射率与压强的关系。在搭建过程中，最困难的是萨格奈克干涉仪的光路调节。由于萨格奈克干涉仪的光路呈环形，激光需要经过分束镜和三个反射镜后沿原路返回，一旦两条来回的光路没有对准，就无法观测到干涉条纹。')
add_body('经过反复摸索，我总结出了一套有效的调节方法：每一个光学器件上的反射或分束，其实同时受光路上前后两个光学器件的影响。校准光路时应从光源开始，逐级调节——先保证激光器出射光水平，再调节分束镜使两束光高度一致，然后依次调节每一个反射镜，通过观察前一级器件上的光点来反馈调节当前器件，如此逐级递推，最终使环形光路闭合。按照这个方法，能够更快速、稳定地生成干涉图样。这种校准思路实际上体现了光学实验中"逐级逼近"的基本思想：任何光学元件的调整都不是孤立的，需要从全局光路的角度去理解和操作。')
add_body('在空气折射率测量方面，条纹变化数m与压强变化ΔP呈现良好的线性关系（R² = {:.4f}），验证了气体折射率与压强成正比的物理规律（n−1 = cP）。测得大气压下空气折射率n₀ = {:.6f}，与理论值1.00027的相对误差为{rel_err:.2f}%。折射率的测量精度主要受限于条纹人工计数的准确性——当条纹快速移动时容易产生漏计。如果采用光电探测器自动计数并结合计算机处理，可以大幅提高测量精度。此外，气室密封性、温度稳定性也会对结果产生影响。'.format(r_val**2, n0, rel_err=rel_error))
add_body('三种干涉仪的对比也很有意思：迈克尔逊干涉仪结构最简洁，光路调节相对容易，适合测量微小位移和折射率变化；马赫-曾德尔干涉仪的两束光在空间上完全分离，便于在一条光路中放置样品或气室，适合折射率测量和流场诊断；萨格奈克干涉仪的环形闭合光路使两束光经历完全相同的路径，对转动敏感而对平动不敏感，这一特性使其成为光纤陀螺的核心原理。三种干涉仪虽然光路结构不同，但核心思想一致——通过分束与合束产生光程差，将待测物理量转化为可观测的干涉条纹变化。')

# — 十、附件 —
add_heading1('十、附件')
add_body('（预习报告图片粘贴处）')

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Self-check
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

doc_path = os.path.join(BASE, '组合干涉仪实验报告.docx')
doc.save(doc_path)
print(f"\nReport saved: {doc_path}")

# Verification
doc2 = Document(doc_path)
body = doc2.element.body

print("\n--- Self-check: OMath XML ---")
issues = 0
for om in body.findall('.//' + qn('m:oMath')):
    for t in om.findall('.//' + qn('m:t')):
        if t.text and '<m:' in t.text:
            print(f"  BUG: {t.text[:50]}")
            issues += 1
if issues == 0:
    print("  OMath check: PASS")

drawings = body.findall('.//' + qn('w:drawing'))
print(f"  Data chart images: {len(drawings)}")

for p in doc2.paragraphs:
    if p.text.startswith('[') and '粘贴' in p.text:
        print(f"  Placeholder: {p.text}")

print("\n  Sections:")
for p in doc2.paragraphs:
    if p.runs and p.runs[0].bold and p.runs[0].font.size and p.runs[0].font.size >= Pt(16):
        print(f"    ✓ {p.text}")
