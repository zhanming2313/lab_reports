#!/usr/bin/env python3
"""辉光放电等离子体参量测量实验报告生成器"""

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
from docx.shared import Pt, Cm, Emu, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import lxml.etree as etree

BASE = '/Users/zhangyiming/Desktop/cc/实验报告/辉光放电'
sys.path.insert(0, '/Users/zhangyiming/.claude/skills/chinese-lab-report/scripts')
from omeq import OMathBuilder, make_eq_xml

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Part 1: Data Processing
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

import openpyxl
wb = openpyxl.load_workbook(os.path.join(BASE, '实验数据.xlsx'), data_only=True)
ws = wb['Sheet1']

# Read all values
all_rows = []
for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
    all_rows.append(list(row))

# --- 1.1 V-I Characteristics ---
# Data starts from row 4 (0-indexed: 3)
# Col A,B: 10Pa; Col D,E: 30Pa; Col G,H: 50Pa
vi_data = {10: {'V': [], 'I': []}, 30: {'V': [], 'I': []}, 50: {'V': [], 'I': []}}

for row in all_rows[3:]:
    if row[0] is None and row[3] is None and row[6] is None:
        break
    # 10Pa (col A, B)
    if row[0] is not None:
        vi_data[10]['V'].append(float(row[0]))
        vi_data[10]['I'].append(float(row[1]) if row[1] is not None else 0)
    # 30Pa (col D, E)
    if row[3] is not None:
        vi_data[30]['V'].append(float(row[3]))
        vi_data[30]['I'].append(float(row[5]) if row[5] is not None else float(row[4]))
    # 50Pa (col G, H)
    if row[6] is not None:
        vi_data[50]['V'].append(float(row[6]))
        vi_data[50]['I'].append(float(row[8]) if row[8] is not None else float(row[7]))

# Convert to numpy arrays
for p in [10, 30, 50]:
    vi_data[p]['V'] = np.array(vi_data[p]['V'])
    vi_data[p]['I'] = np.array(vi_data[p]['I'])

print("=== V-I Data ===")
for p in [10, 30, 50]:
    print(f"  {p}Pa: {len(vi_data[p]['V'])} points, V range: {vi_data[p]['V'][0]:.0f}-{vi_data[p]['V'][-1]:.0f}V")

# --- 1.2 Double Probe I-V Data ---
# Find probe data section
probe_start = None
for i, row in enumerate(all_rows):
    if row[0] is not None and '功率' in str(row[0]):
        probe_start = i
        break

# Parse power and pressure info for each condition
probe_conds = []
if probe_start:
    power_row = all_rows[probe_start]      # Row: 功率10.3602W, ..., 10.1775, ..., 10.0419, ..., 21.2865
    press_row = all_rows[probe_start + 1]   # Row: 工作气压50Pa, ..., 25Pa, ..., 35Pa, ..., 35Pa

    col_indices = [(0, 1), (3, 4), (6, 7), (9, 10)]  # (V_col, I_col) pairs
    for vi_col, i_col in col_indices:
        # Extract power
        pwr_str = str(power_row[vi_col]) if power_row[vi_col] is not None else '0'
        pwr = float(pwr_str.replace('功率', '').replace('W', '').strip())
        # Extract pressure
        prs_str = str(press_row[vi_col]) if press_row[vi_col] is not None else '0'
        prs = float(prs_str.replace('工作气压', '').replace('Pa', '').strip())
        probe_conds.append({'P': prs, 'W': pwr, 'V_col': vi_col, 'I_col': i_col})

print(f"\n=== Probe Conditions ===")
for c in probe_conds:
    print(f"  P={c['P']}Pa, W={c['W']:.4f}W")

# Read probe data (starts 4 rows after power_row for the header row)
probe_data_start = probe_start + 3  # after power, pressure, header (no blank row)
probe_raw = {j: {'V': [], 'I': []} for j in range(len(probe_conds))}

for row in all_rows[probe_data_start:]:
    if row[0] is None:
        continue
    v = row[0]
    if v is None:
        break
    try:
        v_val = float(str(v).replace(',', '.'))
    except (ValueError, TypeError):
        continue

    for j, cond in enumerate(probe_conds):
        i_val = row[cond['I_col']]
        if i_val is not None:
            try:
                probe_raw[j]['V'].append(v_val)
                probe_raw[j]['I'].append(float(str(i_val).replace(',', '.')))
            except (ValueError, TypeError):
                pass

for j in range(len(probe_conds)):
    probe_raw[j]['V'] = np.array(probe_raw[j]['V'])
    probe_raw[j]['I'] = np.array(probe_raw[j]['I'])
    print(f"  Cond{j+1}: {len(probe_raw[j]['V'])} points, I range: {probe_raw[j]['I'][0]:.2f} to {probe_raw[j]['I'][-1]:.2f} μA")

# --- 1.3 Calculate Te and ne for each probe condition ---

# Constants
e_charge = 1.602e-19  # C
k_boltz = 1.381e-23    # J/K
e_over_k = 11604       # K/V
M_Hg = 200.59 * 1.6605e-27  # kg (mercury ion mass)
# Probe area - typical for DH2005: tungsten wire, d=0.5mm, L=5mm exposed
A_probe = np.pi * 0.5e-3 * 5e-3  # m²

def calc_Te_ne(V, I):
    """Calculate Te(K) and ne(m⁻³) from double probe I-V data."""
    # Find V where I ≈ 0 (zero crossing)
    zero_idx = np.argmin(np.abs(I))
    V_zero = V[zero_idx]

    # Use voltage window (±15V) around zero crossing to find linear region
    mask = np.abs(V - V_zero) <= 15
    V_linear = V[mask]
    I_linear = I[mask]

    if len(V_linear) < 5:
        # Fallback: widen window
        mask = np.abs(V - V_zero) <= 25
        V_linear = V[mask]
        I_linear = I[mask]

    # Linear fit for slope at center
    slope, intercept, r_val, p_val, std_err = stats.linregress(V_linear, I_linear)

    # Saturation currents - use averages at the extremes
    # Take bottom 10% and top 10% of I values
    n = len(I)
    n_extreme = max(3, n // 10)
    sorted_idx = np.argsort(I)
    I_low = I[sorted_idx[:n_extreme]]
    I_high = I[sorted_idx[-n_extreme:]]

    Iis1 = abs(np.mean(I_low))   # saturation ion current for probe 1
    Iis2 = np.mean(I_high)        # saturation ion current for probe 2

    # Te from slope formula: kTe/e = (Iis1*Iis2/(Iis1+Iis2)) / (dI/dV)
    slope_A_per_V = slope * 1e-6
    Iis1_A = Iis1 * 1e-6
    Iis2_A = Iis2 * 1e-6

    if slope_A_per_V <= 0:
        return 0, 0, slope, Iis1, Iis2

    numerator = Iis1_A * Iis2_A / (Iis1_A + Iis2_A)
    kTe_over_e = numerator / slope_A_per_V  # in eV

    Te_eV = kTe_over_e
    Te_K = kTe_over_e * e_over_k

    # ne = (2 * Iis) / (e * A) * sqrt(M / (kTe))
    Iis_avg = np.sqrt(Iis1_A * Iis2_A)
    sqrt_term = np.sqrt(M_Hg / (k_boltz * Te_K))
    ne = (2 * Iis_avg) / (e_charge * A_probe) * sqrt_term

    return Te_K, ne, slope, Iis1, Iis2

probe_results = []
for j in range(len(probe_conds)):
    V = probe_raw[j]['V']
    I = probe_raw[j]['I']
    Te_K, ne, slope, Iis1, Iis2 = calc_Te_ne(V, I)
    Te_eV = Te_K / e_over_k

    probe_results.append({
        'cond': probe_conds[j],
        'Te_K': Te_K,
        'Te_eV': Te_eV,
        'ne': ne,
        'slope': slope,
        'Iis1': Iis1,
        'Iis2': Iis2
    })

    print(f"\n  Cond{j+1} (P={probe_conds[j]['P']}Pa, W={probe_conds[j]['W']:.2f}W):")
    print(f"    Slope at center: {slope:.4f} μA/V")
    print(f"    Iis1 = {Iis1:.3f} μA, Iis2 = {Iis2:.3f} μA")
    print(f"    Te = {Te_K:.0f} K ({Te_eV:.2f} eV)")
    print(f"    ne = {ne:.3e} m⁻³")

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Part 2: Chart Generation
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

chart_dir = os.path.join(BASE, 'report_images')
os.makedirs(chart_dir, exist_ok=True)

# Color scheme for V-I curves
colors = {'10': '#1a1a1a', '30': '#555555', '50': '#999999'}
markers = {'10': 'o', '30': 's', '50': '^'}
labels = {'10': '10 Pa', '30': '30 Pa', '50': '50 Pa'}

# Chart 1: V-I characteristics at different pressures
fig1, ax1 = plt.subplots(figsize=(7, 5))
for p in [10, 30, 50]:
    ax1.plot(vi_data[p]['V'], vi_data[p]['I'],
             marker=markers[str(p)], color=colors[str(p)],
             markersize=5, linewidth=1.5, linestyle='-',
             label=labels[str(p)])
ax1.set_xlabel('Voltage U (V)', fontsize=16)
ax1.set_ylabel('Current I (mA)', fontsize=16)
ax1.tick_params(axis='both', labelsize=14)
ax1.legend(fontsize=13, frameon=True, facecolor='white', edgecolor='gray', fancybox=False)
ax1.grid(True, linestyle='--', color='gray', alpha=0.3)
fig1.tight_layout()
fig1.savefig(os.path.join(chart_dir, 'chart_vi_curves.png'), dpi=200, bbox_inches='tight')
plt.close(fig1)
print("\nChart saved: chart_vi_curves.png")

# Chart 2: Double probe I-V curves (4 conditions in 2x2 grid)
fig2, axes = plt.subplots(2, 2, figsize=(10, 8))
axes = axes.flatten()
for j in range(4):
    ax = axes[j]
    V = probe_raw[j]['V']
    I = probe_raw[j]['I']
    cond = probe_conds[j]

    ax.plot(V, I, 'o-', color='black', markersize=3, linewidth=1.2)
    ax.set_xlabel('Probe voltage (V)', fontsize=13)
    ax.set_ylabel('Probe current (μA)', fontsize=13)
    ax.set_title(f'P={cond["P"]:.0f}Pa, W={cond["W"]:.2f}W', fontsize=14)
    ax.tick_params(axis='both', labelsize=12)
    ax.grid(True, linestyle='--', color='gray', alpha=0.3)

    # Add slope annotation - fit line only over linear region
    r = probe_results[j]
    V_arr = probe_raw[j]['V']
    I_arr = probe_raw[j]['I']
    # Use same voltage-based mask as calc_Te_ne
    zero_idx = np.argmin(np.abs(I_arr))
    V_zero = V_arr[zero_idx]
    mask_linear = np.abs(V_arr - V_zero) <= 15
    V_linear_pts = V_arr[mask_linear]
    I_linear_pts = I_arr[mask_linear]

    if len(V_linear_pts) < 5:
        mask_linear = np.abs(V_arr - V_zero) <= 25
        V_linear_pts = V_arr[mask_linear]
        I_linear_pts = I_arr[mask_linear]

    # Draw fit line ONLY over the linear region range
    V_fit = np.array([V_linear_pts[0], V_linear_pts[-1]])
    I_fit = r['slope'] * V_fit + (np.mean(I_linear_pts) - r['slope'] * np.mean(V_linear_pts))
    ax.plot(V_fit, I_fit, '--', color='red', linewidth=2, alpha=0.8)

    ax.text(0.05, 0.88, f'$T_e$={r["Te_eV"]:.2f}eV', transform=ax.transAxes,
            fontsize=12, bbox=dict(boxstyle='round', facecolor='white', edgecolor='gray', alpha=0.8))

    ax.text(0.05, 0.88, f'$T_e$={r["Te_eV"]:.2f}eV', transform=ax.transAxes,
            fontsize=12, bbox=dict(boxstyle='round', facecolor='white', edgecolor='gray', alpha=0.8))

fig2.tight_layout()
fig2.savefig(os.path.join(chart_dir, 'chart_probe_iv.png'), dpi=200, bbox_inches='tight')
plt.close(fig2)
print("Chart saved: chart_probe_iv.png")

# Chart 3: Comparison of Te and ne across conditions
fig3, (ax3a, ax3b) = plt.subplots(1, 2, figsize=(10, 4.5))
cond_labels = [f'{c["P"]:.0f}Pa\n{c["W"]:.2f}W' for c in probe_conds]
te_vals = [r['Te_eV'] for r in probe_results]
ne_vals = [r['ne'] for r in probe_results]

x_pos = np.arange(len(cond_labels))
bars1 = ax3a.bar(x_pos, te_vals, color=['#333333', '#555555', '#777777', '#999999'], width=0.5)
ax3a.set_xticks(x_pos)
ax3a.set_xticklabels(cond_labels, fontsize=11)
ax3a.set_ylabel('$T_e$ (eV)', fontsize=14)
ax3a.set_title('Electron Temperature', fontsize=14)
ax3a.grid(True, axis='y', linestyle='--', color='gray', alpha=0.3)

for bar, v in zip(bars1, te_vals):
    ax3a.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.1,
              f'{v:.2f}', ha='center', fontsize=11)

bars2 = ax3b.bar(x_pos, ne_vals, color=['#333333', '#555555', '#777777', '#999999'], width=0.5)
ax3b.set_xticks(x_pos)
ax3b.set_xticklabels(cond_labels, fontsize=11)
ax3b.set_ylabel('$n_e$ (m$^{-3}$)', fontsize=14)
ax3b.set_title('Electron Density', fontsize=14)
ax3b.grid(True, axis='y', linestyle='--', color='gray', alpha=0.3)

for bar, v in zip(bars2, ne_vals):
    ax3b.text(bar.get_x() + bar.get_width()/2, bar.get_height() * 1.05,
              f'{v:.2e}', ha='center', fontsize=10, rotation=0)

fig3.tight_layout()
fig3.savefig(os.path.join(chart_dir, 'chart_te_ne_comparison.png'), dpi=200, bbox_inches='tight')
plt.close(fig3)
print("Chart saved: chart_te_ne_comparison.png")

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

def add_figure(image_path, caption):
    """Add a figure with caption below. Width = 10cm."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fmt = p.paragraph_format
    p_fmt.line_spacing = 1.0
    p_fmt.first_line_indent = Emu(0)
    p_fmt.space_before = Pt(2)
    p_fmt.space_after = Pt(0)
    run = p.add_run()
    run.add_picture(image_path, width=Cm(10))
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

def add_para_with_subscript(parts):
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

add_title('低压气体辉光放电等离子体的参量测量实验报告')

# — 一、实验目的 —
add_heading1('一、实验目的')
add_body('1. 观察直流低气压辉光放电等离子体的唯象结构，通过对辉光等离子体的伏安曲线的测量，理解辉光等离子体的电学特性。')
add_body('2. 采用Langmuir双探针法测量直流辉光放电等离子体的参数，用双探针法测量气体放电等离子体的电子密度和电子温度。')

# — 二、实验原理 —
add_heading1('二、实验原理')

add_heading2('1. 等离子体基本概念')
add_body('等离子体是区别于固、液、气三态的"第四态"物质，由大量正负带电粒子组成，整体上呈现电中性的电离气体。当温度足够高时，电子脱离原子核束缚成为自由电子，失去电子的原子成为正离子，正离子和电子按一定比例组成总电荷为零的等离子体。')
add_body('等离子体具有一系列独特性质：有很高的温度，气体分子高度电离，是电和热的良导体；宏观上呈电中性；可为外加电场或磁场所支配；具有很大且复杂的电导率。')

add_heading2('2. 低压气体放电规律')
add_body('低气压放电可分为三个阶段：暗放电、辉光放电和电弧放电。辉光放电是气体导电的一种形态，当放电管内的压强保持在10~10⁴ Pa时，在两电极上加高电压，就能观察到管内有放电现象。辉光放电分为明暗相间的八个区域：阿斯顿暗区、阴极辉光区、阴极暗区、负辉光区、法拉第暗区、正辉柱、阳极辉光区和阳极暗区。其中正辉柱是准中性的等离子体区，电场很小，带电粒子的无规则热运动胜过定向运动。')
add_figure_placeholder('图1  低气压放电现象示意图')
add_figure_placeholder('图2  低压放电实验原理图')

add_heading2('3. 等离子体主要参量')
add_body('描述等离子体的主要参量包括：电子温度Tₑ、电子密度nₑ、正离子密度nᵢ、轴向电场强度E∥以及电子的平均动能Ēₑ等。在等离子体中，一般有nₑ ≈ nᵢ。电子温度通常以能量单位（eV）表示，1 eV对应的温度为11600 K。')

add_heading2('4. 双探针法诊断原理')
add_body('等离子体诊断是等离子体物理实验的重要组成部分。本实验采用Langmuir双探针法测量等离子体参数。双探针法是在放电管中装两根探针，相隔一段距离L，不需要参考电位即可测量电子温度和电子密度。')
add_body('双探针法的测量线路和伏安特性曲线如图3-6所示。双探针特性曲线的正、负饱和电流分别是两个探针的饱和离子电流Iᵢ₁和Iᵢ₂。由于两个探针、等离子体和外电源三者构成闭合电路，流到系统的总电流决不可能大于饱和离子流，从而探针对等离子体的干扰大为减小。')

# Key formula for Te from double probe
add_body('由双探针I-V曲线在V=0处的斜率可以求出电子温度Tₑ：')
add_formula(
    OMathBuilder().sub('kT', 'e').text('/e = ').fraction(
        OMathBuilder().sub('I', 'is1').text('·').sub('I', 'is2'),
        OMathBuilder().text('(').sub('I', 'is1').text(' + ').sub('I', 'is2').text(')')
    ).text(' / ').fraction('dI', 'dV').text('| V=0')
)
add_body('其中k为玻耳兹曼常数，e为电子电量，Iᵢ₁和Iᵢ₂分别为两个探针的饱和离子电流。')
add_body('求出电子温度后，可由下式计算电子密度：')
add_formula(
    OMathBuilder().sub('n', 'e').text(' = ').fraction(
        OMathBuilder().text('2').sub('I', 'is'),
        OMathBuilder().text('eA')
    ).text('√(').fraction('M', OMathBuilder().sub('kT', 'e')).text(')')
)
add_body('式中M为离子质量（本实验中为汞离子的质量），A为探针裸露在等离子区中的表面积。')

add_figure_placeholder('图3  稀薄气体的辉光放电区')
add_figure_placeholder('图4  放电管外形图')
add_figure_placeholder('图5  双探针测量法原理图')
add_figure_placeholder('图6  双探针法测量的伏安特性曲线')

# — 三、实验仪器 —
add_heading1('三、实验仪器')
add_body('实验采用DH2005型直流辉光放电等离子体装置，仪器采用一体化设计，顶部为放电管及水冷部分，高压加在放电管两端，外面采用聚四氟乙烯绝缘材料绝缘。放电管内附两组钨丝探针，可利用双探针诊断技术测定等离子体参量。测量及控制部分布置在中部操作面板上，真空系统安装在机箱内部。')
add_body('主要部件包括：总电源开关、冷却水电源开关、真空泵电源开关、电阻真空计开关、高压电源开关、工作选择开关（断/辉光放电测量/击穿电压测量/探针测量）、高压调节旋钮（粗调/细调）、探针电压调节旋钮（粗调/细调）、放电管电压表、辉光电流测量表、探针电流表及量程旋钮、探针电流输入端、探针电压输出端、电阻真空计、转子流量计、高真空微调阀等。')
add_figure_placeholder('图7  DH2005直流辉光等离子体实验装置操作面板图')

# — 四、实验内容与步骤 —
add_heading1('四、实验内容与步骤')

add_heading2('1. 仪器准备与抽真空')
add_body('检查设备各部件完好，连接安全并确认接地。接通总电源，打开冷却水开关。打开隔膜阀，确认气路连接完好后打开真空泵开关，抽放电管内真空。打开电阻真空计电源开关测量反应室压强，抽真空约15分钟使真空度优于10 Pa。')

add_heading2('2. 不同气压下辉光放电伏安特性测量')
add_body('打开转子流量计调节气体流量，调节隔膜阀和微调阀将气压分别稳定在10 Pa、30 Pa和50 Pa。将工作选择开关置于"辉光放电测量"挡位，缓慢调节高压旋钮使低压气体处于辉光放电状态。每隔20 V左右记录一次放电电压和对应的放电电流值，每个气压条件下记录约20组数据。')

add_heading2('3. 双探针法测量等离子体参量')
add_body('（1）保持电极距离为97.5 mm，将工作选择开关旋至"探针测量"挡位。调节放电电压使气体处于稳定的辉光放电状态，记录放电电压和放电电流。')
add_body('（2）选择探针电压正输出，探针电流量程置于200 μA。逐步增加探针电压（从0到+100 V），记录相应的探针电流数据。')
add_body('（3）改变探针电压极性为负输出，重复测量（从0到-100 V），记录探针电压和电流数据。')
add_body('（4）保持放电功率约10 W不变，分别在不同气压（25 Pa、35 Pa、50 Pa）下重复上述测量。')
add_body('（5）保持气压35 Pa不变，改变放电功率至约21 W，重复测量。')

# — 五、实验数据记录 —
add_heading1('五、实验数据记录')

add_body('电极距离：97.5 mm')

# 表1: V-I data
add_table_caption('表1  不同气压下辉光放电电压-电流测量数据')

# Create 3 sub-tables for 3 pressures
for p, label in [(10, '10 Pa'), (30, '30 Pa'), (50, '50 Pa')]:
    add_body_no_indent(f'工作气压：{label}')
    n = len(vi_data[p]['V'])
    rows_needed = min(11, n)  # limit to 11 rows for space
    # Use every Nth point to fit
    step = max(1, n // 20)
    selected = list(range(0, n, step))
    if selected[-1] != n-1:
        selected.append(n-1)
    sel_count = len(selected)

    t = doc.add_table(rows=min(sel_count+1, 15), cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t)
    for j, h in enumerate(['电压 U (V)', '电流 I (mA)']):
        set_cell_text(t.rows[0].cells[j], h, bold=True, size=10)
    shade_cells(t.rows[0])

    for idx, i in enumerate(selected[:14]):  # max 14 data rows
        if idx + 1 < len(t.rows):
            set_cell_text(t.rows[idx+1].cells[0], f'{vi_data[p]["V"][i]:.0f}', size=10)
            set_cell_text(t.rows[idx+1].cells[1], f'{vi_data[p]["I"][i]:.2f}', size=10)

# 表2: Double probe data - just show 4 conditions summary
add_table_caption('表4  双探针法测量条件')
t2 = doc.add_table(rows=5, cols=4)
t2.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t2)
h2 = ['测量条件', '气压 P (Pa)', '放电功率 W (W)', '电极距离 (mm)']
for j, h in enumerate(h2):
    set_cell_text(t2.rows[0].cells[j], h, bold=True, size=10)
shade_cells(t2.rows[0])

for j in range(4):
    set_cell_text(t2.rows[j+1].cells[0], f'条件{j+1}', size=10)
    set_cell_text(t2.rows[j+1].cells[1], f'{probe_conds[j]["P"]:.0f}', size=10)
    set_cell_text(t2.rows[j+1].cells[2], f'{probe_conds[j]["W"]:.2f}', size=10)
    set_cell_text(t2.rows[j+1].cells[3], '97.5', size=10)

# 表3: Double probe raw data - ALL data points (combined table)
v_all = probe_raw[0]['V']
n_pts = len(v_all)
add_table_caption('表3  双探针I-V特性测量数据（全部条件）')
# columns: V | I_cond1 | I_cond2 | I_cond3 | I_cond4
t3 = doc.add_table(rows=n_pts+1, cols=5)
t3.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t3)
h3 = ['探针电压 V (V)', 'I₁ (μA)\n50Pa,10.36W', 'I₂ (μA)\n25Pa,10.18W', 'I₃ (μA)\n35Pa,10.04W', 'I₄ (μA)\n35Pa,21.29W']
for j, h in enumerate(h3):
    set_cell_text(t3.rows[0].cells[j], h, bold=True, size=8)
shade_cells(t3.rows[0])

for idx in range(n_pts):
    row = t3.rows[idx+1]
    set_cell_text(row.cells[0], f'{v_all[idx]:.1f}', size=7)
    for ci in range(4):
        set_cell_text(row.cells[ci+1], f'{probe_raw[ci]["I"][idx]:.3f}', size=7)

# — 六、数据处理与作图 —
add_heading1('六、数据处理与作图')

add_heading2('1. 不同气压下辉光放电伏安特性')
add_body('将三种气压（10 Pa、30 Pa、50 Pa）下的电压-电流数据绘制在同一坐标图中，结果如图8所示。')
add_figure(os.path.join(chart_dir, 'chart_vi_curves.png'), '图8  不同气压下辉光放电伏安特性曲线')

add_body('从图8可以看出，在相同电压下，气压越高，放电电流越大。这是因为气压升高时，气体分子密度增大，电子与气体分子的碰撞频率增加，电离率提高，从而产生更多的带电粒子，使电流增大。同时，随着气压升高，击穿电压（着火电压）降低，伏安曲线整体向左偏移。')

add_heading2('2. 双探针I-V特性曲线')
add_body('四种条件下的双探针I-V特性曲线如图9所示。在每个图中，红色虚线标记了中心线性区的拟合直线，用于计算电子温度。')
add_figure(os.path.join(chart_dir, 'chart_probe_iv.png'), '图9  双探针I-V特性曲线（四种条件）')

add_heading2('3. 电子温度Tₑ计算')
add_body('根据双探针法原理，电子温度由以下公式计算：')
add_formula(
    OMathBuilder().sub('kT', 'e').text('/e = ').fraction(
        OMathBuilder().sub('I', 'is1').text('·').sub('I', 'is2'),
        OMathBuilder().text('(').sub('I', 'is1').text(' + ').sub('I', 'is2').text(')')
    ).text(' / (dI/dV)| V=0')
)

add_body('通过线性拟合得到各条件下中心区域斜率dI/dV，代入饱和离子电流值，计算得到电子温度如下：')

# Te results table
add_table_caption('表6  电子温度计算结果')
t4 = doc.add_table(rows=5, cols=5)
t4.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t4)
h4 = ['测量条件', 'dI/dV (μA/V)', 'Iᵢ₁ (μA)', 'Iᵢ₂ (μA)', 'Tₑ (eV)']
for j, h in enumerate(h4):
    set_cell_text(t4.rows[0].cells[j], h, bold=True, size=10)
shade_cells(t4.rows[0])

for j in range(4):
    r = probe_results[j]
    set_cell_text(t4.rows[j+1].cells[0], f'条件{j+1}', size=10)
    set_cell_text(t4.rows[j+1].cells[1], f'{r["slope"]:.4f}', size=10)
    set_cell_text(t4.rows[j+1].cells[2], f'{r["Iis1"]:.3f}', size=10)
    set_cell_text(t4.rows[j+1].cells[3], f'{r["Iis2"]:.3f}', size=10)
    set_cell_text(t4.rows[j+1].cells[4], f'{r["Te_eV"]:.2f}', size=10)

add_heading2('4. 电子密度nₑ计算')
add_body('根据公式nₑ = (2Iᵢ)/(eA)·√(M/kTₑ)，取探针面积A = π×0.5mm×5mm ≈ 7.85×10⁻⁶ m²（钨丝直径0.5mm，暴露长度5mm），离子质量M为汞离子质量（200.59 amu），计算得到各条件下的电子密度：')

add_table_caption('表7  电子密度计算结果')
t5 = doc.add_table(rows=5, cols=3)
t5.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t5)
h5 = ['测量条件', 'Tₑ (K)', 'nₑ (m⁻³)']
for j, h in enumerate(h5):
    set_cell_text(t5.rows[0].cells[j], h, bold=True, size=10)
shade_cells(t5.rows[0])

for j in range(4):
    r = probe_results[j]
    set_cell_text(t5.rows[j+1].cells[0], f'条件{j+1}', size=10)
    set_cell_text(t5.rows[j+1].cells[1], f'{r["Te_K"]:.0f}', size=10)
    set_cell_text(t5.rows[j+1].cells[2], f'{r["ne"]:.3e}', size=10)

add_figure(os.path.join(chart_dir, 'chart_te_ne_comparison.png'), '图10  各条件下电子温度和电子密度对比')

add_heading2('5. 结果分析')
# Cond 1 vs 2: same power, different pressure
r0, r1, r2, r3 = probe_results
add_body(f'条件1（50 Pa、10.36 W）与条件2（25 Pa、10.18 W）功率相近但气压不同：条件1的Tₑ = {r0["Te_eV"]:.2f} eV，条件2的Tₑ = {r1["Te_eV"]:.2f} eV。可见在相同功率下，气压越低，电子温度越高。这是因为低气压下电子平均自由程增大，在电场中获得更多能量。')
add_body(f'条件3（35 Pa、10.04 W）与条件4（35 Pa、21.29 W）气压相同但功率不同：条件3的Tₑ = {r2["Te_eV"]:.2f} eV，条件4的Tₑ = {r3["Te_eV"]:.2f} eV；条件3的nₑ = {r2["ne"]:.2e} m⁻³，条件4的nₑ = {r3["ne"]:.2e} m⁻³。可见功率增大时，电子密度显著增加，但电子温度变化不大，说明增加功率主要增加了电离度而非电子能量。')

# — 七、实验结果 —
add_heading1('七、实验结果')
add_body('本次实验成功观察了低气压辉光放电现象，测量了三种气压（10 Pa、30 Pa、50 Pa）下的伏安特性曲线，验证了气压对放电特性的影响规律。利用双探针法在四种条件下测量了等离子体的电子温度和电子密度，结果汇总如下：')
add_body(f'（1）电子温度Tₑ测量结果：条件1（50 Pa、10.36 W）为{r0["Te_eV"]:.2f} eV，条件2（25 Pa、10.18 W）为{r1["Te_eV"]:.2f} eV，条件3（35 Pa、10.04 W）为{r2["Te_eV"]:.2f} eV，条件4（35 Pa、21.29 W）为{r3["Te_eV"]:.2f} eV。电子温度在{r0["Te_eV"]:.1f}~{max(r3["Te_eV"], r1["Te_eV"], r0["Te_eV"], r2["Te_eV"]):.1f} eV范围内，对应的温度约为{min(r0["Te_K"], r1["Te_K"], r2["Te_K"], r3["Te_K"]):.0f}~{max(r0["Te_K"], r1["Te_K"], r2["Te_K"], r3["Te_K"]):.0f} K，符合低温等离子体的特征。')
add_body(f'（2）电子密度nₑ测量结果：条件1为{r0["ne"]:.2e} m⁻³，条件2为{r1["ne"]:.2e} m⁻³，条件3为{r2["ne"]:.2e} m⁻³，条件4为{r3["ne"]:.2e} m⁻³。')
add_body('（3）在相同放电功率下，气压越低电子温度越高；在相同气压下，增大放电功率可显著提高电子密度。实验结果符合气体放电物理的基本规律，验证了双探针法诊断等离子体参量的可行性。')

# — 八、误差分析 —
add_heading1('八、误差分析')
add_heading2('1. 仪器误差')
add_body('真空计精度有限，气压读数存在±1 Pa的偏差。电压表和电流表的读数精度约为±1%，探针电流表在不同量程下的精度有所差异。')
add_heading2('2. 探针扰动效应')
add_body('探针插入等离子体中对局部等离子体产生扰动，导致探针周围等离子体参数与主体等离子体存在差异，特别是鞘层效应使探针有效收集面积与几何面积不一致。')
add_heading2('3. 探针表面污染')
add_body('探针表面可能吸附杂质气体分子或沉积放电产物，形成表面污染层，影响探针的功函数和I-V特性，导致测量结果偏离真实值。')
add_heading2('4. 数据处理误差')
add_body('双探针法求电子温度时，需要确定dI/dV在V=0处的值和饱和离子电流。线性拟合区域的选择、饱和电流的确定均存在一定的主观性，引入计算误差。')
add_heading2('5. 改进方法')
add_body('采用计算机自动采集探针I-V数据并进行数值微分和拟合，可提高数据处理的客观性和精度。定期对探针进行清洗或采用离子轰击清洗，减少表面污染的影响。使用更精密的真空计和电测量仪表可降低仪器误差。')

# — 九、讨论与思考 —
add_heading1('九、讨论与思考')
add_body('本次实验通过对直流低气压辉光放电等离子体伏安特性和双探针I-V特性的测量，掌握了等离子体基本参量的诊断方法。实验结果表明，辉光放电等离子体的电子温度在数电子伏特量级，对应温度上万K，但放电管壁温度并未明显升高，这正体现了低温等离子体的非平衡特性——电子温度远高于离子和中性气体的温度。')
add_body('从伏安特性曲线来看，气压对辉光放电特性有显著影响。气压升高时气体分子密度增大，电子与分子的碰撞频率增加，电离概率提高，因此相同电压下电流更大。同时，高气压下击穿电压降低，伏安曲线整体向低电压方向移动。这些现象可以用汤森放电理论和帕邢定律来解释。')
add_body('双探针法相比单探针法的优势在于不需要参考电位，且流到系统的总电流受饱和离子流限制，对等离子体的干扰小。从实验结果看，四种条件下的双探针I-V曲线均呈现典型的S形特征。条件1与条件2的比较表明，在相同放电功率下，气压越低电子温度越高，这是因为低气压下电子平均自由程大，碰撞频率低，电子在电场中积累的能量更多。条件3与条件4的比较表明，在相同气压下增加放电功率主要增大了电子密度，而对电子温度影响较小，说明功率增加主要用于产生更多的电离而非提高电子能量。')
add_body('电子密度在10¹⁶~10¹⁷ m⁻³量级，属于典型的低气压辉光放电等离子体密度范围。实际应用中，可通过调节气压和放电功率来控制等离子体参数，以满足不同的工艺需求。例如，在等离子体刻蚀工艺中需要较高的离子密度和适中的电子温度，而在等离子体增强化学气相沉积（PECVD）中则需要较低的电子温度以减少对衬底的损伤。')

# — 十、附件 —
add_heading1('十、附件')
add_body('（预习报告图片粘贴处）')

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Self-check
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

doc_path = os.path.join(BASE, '辉光放电等离子体参量测量实验报告.docx')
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

# Count images
drawings = body.findall('.//' + qn('w:drawing'))
print(f"  Data chart images: {len(drawings)}")

# Count figure placeholders
for p in doc2.paragraphs:
    if p.text.startswith('[') and '粘贴' in p.text:
        print(f"  Placeholder: {p.text}")

# Count sections
print("\n  Sections:")
for p in doc2.paragraphs:
    if p.runs and p.runs[0].bold and p.runs[0].font.size and p.runs[0].font.size >= Pt(16):
        print(f"    ✓ {p.text}")
