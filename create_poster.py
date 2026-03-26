#!/usr/bin/env python3
"""
Research Poster Generator - A1 Portrait
Flow Assurance Analysis for a Subsea Tie-Back
Yadissen Pather - University of Nottingham 2026
"""

from pptx import Presentation
from pptx.util import Pt, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# A1 Portrait: 59.4cm x 84.1cm
A1_WIDTH = Cm(59.4)
A1_HEIGHT = Cm(84.1)

prs = Presentation()
prs.slide_width = A1_WIDTH
prs.slide_height = A1_HEIGHT

slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank

# ===== COLOR SCHEME =====
NAVY = RGBColor(0x00, 0x2B, 0x5C)
MED_BLUE = RGBColor(0x00, 0x5C, 0x8A)
LIGHT_BLUE = RGBColor(0xE8, 0xF1, 0xF8)
ACCENT = RGBColor(0xD4, 0x5B, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
DGRAY = RGBColor(0x2A, 0x2A, 0x2A)
LGRAY = RGBColor(0xF7, 0xF7, 0xF7)
BORDER = RGBColor(0x00, 0x3D, 0x6B)
GOLD = RGBColor(0xFF, 0xD7, 0x00)

# Background
bg = slide.background.fill
bg.solid()
bg.fore_color.rgb = WHITE

# ===== HELPER FUNCTIONS =====

def rect(left, top, w, h, color, border_color=None, border_w=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    if border_color:
        s.line.color.rgb = border_color
        s.line.width = Pt(border_w or 1.5)
    else:
        s.line.fill.background()
    return s

def text(left, top, w, h, txt, size=13, bold=False, color=DGRAY, align=PP_ALIGN.LEFT, italic=False):
    tb = slide.shapes.add_textbox(left, top, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = txt
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.italic = italic
    p.alignment = align
    return tf

def section(left, top, w, h, title, lines):
    """Section box with title bar and bullet content."""
    rect(left, top, w, h, LGRAY, BORDER, 1.5)
    th = Cm(1.4)
    rect(left, top, w, th, MED_BLUE)
    text(left + Cm(0.4), top + Cm(0.05), w - Cm(0.8), th, title, 18, True, WHITE)

    tb = slide.shapes.add_textbox(left + Cm(0.4), top + th + Cm(0.2), w - Cm(0.8), h - th - Cm(0.4))
    tf = tb.text_frame
    tf.word_wrap = True

    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if isinstance(line, dict):
            p.text = line.get('t', '')
            p.font.size = Pt(line.get('s', 12))
            p.font.bold = line.get('b', False)
            p.font.color.rgb = line.get('c', DGRAY)
            p.font.italic = line.get('i', False)
        elif line == '':
            p.text = ''
            p.font.size = Pt(3)
        else:
            p.text = '• ' + line
            p.font.size = Pt(12)
            p.font.color.rgb = DGRAY
        p.space_after = Pt(3)
    return tf

def key_box(left, top, w, h, num, txt):
    """Highlighted key finding box."""
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = RGBColor(0xFF, 0xF3, 0xE0)
    s.line.color.rgb = ACCENT
    s.line.width = Pt(2)

    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Cm(0.3), top + Cm(0.25), Cm(1.2), Cm(1.2))
    c.fill.solid()
    c.fill.fore_color.rgb = ACCENT
    c.line.fill.background()
    text(left + Cm(0.3), top + Cm(0.25), Cm(1.2), Cm(1.2), str(num), 16, True, WHITE, PP_ALIGN.CENTER)

    tb = slide.shapes.add_textbox(left + Cm(1.8), top + Cm(0.15), w - Cm(2.2), h - Cm(0.3))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = txt
    p.font.size = Pt(11)
    p.font.color.rgb = DGRAY
    p.space_after = Pt(2)

# ===== HEADER =====
rect(0, 0, A1_WIDTH, Cm(7.5), NAVY)
text(Cm(1.5), Cm(0.6), Cm(56.4), Cm(3.8),
     'Flow Assurance Analysis for a Subsea Tie-Back:\nAssessment of Water Cut Progression, Terrain Slugging\nand Transient Operations',
     32, True, WHITE, PP_ALIGN.CENTER)
text(Cm(1.5), Cm(4.3), Cm(56.4), Cm(1.2),
     'Yadissen Pather', 22, True, GOLD, PP_ALIGN.CENTER)
text(Cm(1.5), Cm(5.5), Cm(56.4), Cm(0.8),
     'Department of Chemical and Environmental Engineering, University of Nottingham, NG7 2RD, Nottingham, UK',
     14, False, RGBColor(0xBB, 0xBB, 0xBB), PP_ALIGN.CENTER)
text(Cm(1.5), Cm(6.3), Cm(56.4), Cm(0.8),
     'Supervisors: Dr Buddhi N. Hewakandamby and Dr Maryam Mohammad Zadeh',
     13, False, RGBColor(0xBB, 0xBB, 0xBB), PP_ALIGN.CENTER, italic=True)

# ===== LAYOUT =====
margin = Cm(1.2)
gap = Cm(0.8)
top0 = Cm(8.3)
cw = (A1_WIDTH - 2 * margin - 2 * gap) / 3
c1 = margin
c2 = margin + cw + gap
c3 = margin + 2 * (cw + gap)

# ==================== COLUMN 1 ====================

# Introduction
section(c1, top0, cw, Cm(13), 'Introduction', [
    'Subsea tie-backs connect new wells to existing platforms without capital expenditure of new facilities, extending field life in mature offshore basins.',
    'Produced water fraction (water cut) increases progressively as oil is depleted — reaching up to 96% in mature basins — fundamentally altering mixture density, viscosity, and heat capacity.',
    'Flow assurance challenges (slugging, wax deposition, hydrate formation) impose billions of dollars in remediation costs annually across the offshore industry.',
    'Terrain-induced slugging from seabed undulations and hydrodynamic slugging are distinct mechanisms that have not been separately quantified under varying water cut.',
    'The combined effects of water cut evolution, terrain-induced slugging, and transient operations across field life on a system with realistic subsea topology have not been concurrently investigated.',
])

# Aims
section(c1, top0 + Cm(13.8), cw, Cm(11.5), 'Aims & Objectives', [
    {'t': 'Aim: Assess flow assurance performance of a 5.21 km subsea pipeline tie-back over a 10-year field life with water cut evolution from 0% to 96%.', 's': 12, 'b': True, 'c': DGRAY},
    '',
    {'t': 'Objectives:', 's': 13, 'b': True, 'c': MED_BLUE},
    'Assess influence of increasing water cut on pressure, temperature, liquid holdup, and flow regime transitions along the pipeline.',
    'Investigate and characterise terrain-induced and hydrodynamic slugging behaviour across the water cut range.',
    'Evaluate startup/restart and shutdown transient operations at beginning (0% WC) and end (96% WC) of field life, establishing shutdown window and no-touch time.',
])

# Methodology
section(c1, top0 + Cm(26.1), cw, Cm(20.5), 'Research Methodology', [
    {'t': 'Simulation Software: OLGA 2024.2 (Schlumberger)', 's': 12, 'b': True, 'c': DGRAY},
    'Industry-standard 1D transient multiphase flow simulator.',
    'Solves 7 conservation equations (3 mass, 3 momentum, 1 energy) + 1 equation of state using a three-fluid model.',
    'Validated through OVIP and comparative studies against experimental data.',
    '',
    {'t': 'System Configuration:', 's': 12, 'b': True, 'c': DGRAY},
    '5 km horizontal flowline with ±2 m seabed undulations, 110 m vertical riser, and 100 m topside pipe.',
    '12-inch diameter pipeline with 25 mm carbon steel wall and 50.8 mm polypropylene insulation.',
    'Separator outlet: 33 bara  |  Max manifold inlet: 60 bara.',
    'Constant gas lift injection: 15 MMscf/d at 40°C.',
    '',
    {'t': 'Fluid Characterisation:', 's': 12, 'b': True, 'c': DGRAY},
    'API 32 light crude oil (865 kg/m³), GOR 360 scf/sbbl.',
    'Reservoir: 140 bara, 95°C. WAT = 32°C, Hydrate = 25°C.',
    'Peng-Robinson (PR78) EoS applied to oil composition.',
    '',
    {'t': 'Validation:', 's': 12, 'b': True, 'c': DGRAY},
    'Grid independence: 121-section mesh (relative errors < 1%).',
    'Time independence: MAXDT = 5 s (relative errors < 0.02%).',
])

# Production table
table_top = top0 + Cm(47.4)
rect(c1, table_top - Cm(0.1), cw, Cm(0.1), WHITE)  # spacer
tbl_title = text(c1, table_top, cw, Cm(1), 'Production Scenarios Over 10-Year Field Life', 13, True, MED_BLUE, PP_ALIGN.CENTER)

data = [
    ['Year', 'WC (%)', 'Oil\n(sbbl/d)', 'Water\n(sbbl/d)', 'Total\n(sbbl/d)'],
    ['1', '0', '30,000', '0', '30,000'],
    ['2', '5', '28,500', '1,500', '30,000'],
    ['3', '25', '21,375', '7,125', '28,500'],
    ['4', '50', '14,250', '14,250', '28,500'],
    ['5', '65', '9,450', '17,550', '27,000'],
    ['6', '75', '6,750', '20,250', '27,000'],
    ['7', '85', '3,825', '21,675', '25,500'],
    ['8', '92', '2,040', '23,460', '25,500'],
    ['9', '95', '1,275', '24,225', '25,500'],
    ['10', '96', '900', '22,800', '23,700'],
]
tbl = slide.shapes.add_table(len(data), len(data[0]), c1, table_top + Cm(1.1), cw, Cm(12))
table = tbl.table

for i, row in enumerate(data):
    for j, val in enumerate(row):
        cell = table.cell(i, j)
        cell.text = val
        for par in cell.text_frame.paragraphs:
            par.font.size = Pt(9)
            par.alignment = PP_ALIGN.CENTER
            if i == 0:
                par.font.bold = True
                par.font.color.rgb = WHITE
            else:
                par.font.color.rgb = DGRAY
        if i == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = MED_BLUE
        elif i == 5:  # Year 4 highlight
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xFF, 0xF3, 0xE0)
        elif i % 2 == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = LIGHT_BLUE
        else:
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE

# Year 4 annotation
text(c1, table_top + Cm(13.2), cw, Cm(0.8),
     '* Year 4 (50% WC) highlighted — phase inversion point causing peak flowrate variability.',
     9, False, ACCENT, PP_ALIGN.CENTER, italic=True)

# ==================== COLUMN 2 ====================

# Results: Pressure & Temperature
section(c2, top0, cw, Cm(14.5), 'Results: Water Cut Progression', [
    {'t': 'Pressure Performance:', 's': 13, 'b': True, 'c': MED_BLUE},
    'Inlet pressure decreased 11% over field life: 56.3 bara (Yr 1) → 50.3 bara (Yr 10).',
    'Safety margin maintained > 4 bara below the 60 bara constraint throughout.',
    'Maximum pressure gradient decreased 41%: 326 Pa/m (Yr 1) → 192 Pa/m (Yr 10).',
    'Pressure reduction driven by declining liquid phase mass flowrate over field life.',
    '',
    {'t': 'Thermal Performance:', 's': 13, 'b': True, 'c': MED_BLUE},
    'Arrival temperature increased: 48.5°C (Yr 1) → 53.5°C (Yr 10).',
    'Thermal margin above WAT (32°C) increased from 52% to 67%.',
    'Higher specific heat capacity of water reduces temperature drop per unit heat loss.',
    '',
    {'t': 'Flow Regime Transition:', 's': 13, 'b': True, 'c': MED_BLUE},
    'Low WC (0–25%): Stratified → Slug → Bubble (riser) → Slug (topside).',
    'High WC (>50%): Slug flow extended throughout entire horizontal pipeline.',
    'Liquid holdup at riser base increased 16% from Yr 1 to Yr 10.',
])

# Results: Slugging
section(c2, top0 + Cm(15.3), cw, Cm(19), 'Results: Slugging Investigation', [
    {'t': 'KEY: Hydrodynamic slugging was the dominant mechanism — NOT terrain-induced slugging.', 's': 12, 'b': True, 'c': ACCENT},
    '',
    {'t': 'Terrain-Induced Slugging (Slug Tracking OFF):', 's': 13, 'b': True, 'c': MED_BLUE},
    'Gas lift (15 MMscf/d) effectively suppressed terrain-induced slugging.',
    'Pressure variations < 0.25% at pipeline inlet; negligible at separator.',
    'Total liquid flowrate variability < 1.2% at separator.',
    'System stabilised within 30 minutes — surges were transient startup effects only.',
    '',
    {'t': 'Hydrodynamic Slugging (Slug Tracking ON):', 's': 13, 'b': True, 'c': MED_BLUE},
    'Non-monotonic convex slug frequency trend: 125 slugs/hr (Yr 1) → 93 (Yr 5) → 110 (Yr 10).',
    'Mean slug body length decreased 39%: 85 m (Yr 1) → 52 m (Yr 10).',
    'Yrs 1–3: Bimodal slug distribution with maximum lengths >150 m.',
    'Yrs 5–10: Bottom-heavy distribution with high density of small slugs.',
    'Total liquid flowrate variability of 44% at separator in Year 4 (50% WC) — peak variability.',
    '',
    {'t': 'Critical Design Implication:', 's': 13, 'b': True, 'c': ACCENT},
    'Year 4 variability (44%) exceeds standard 40% separator oversize (API RP 14E).',
    'A 50% separator oversize is required to prevent flooding and production losses.',
])

# Results: Transient Operations
section(c2, top0 + Cm(35.1), cw, Cm(16), 'Results: Transient Operations', [
    {'t': 'Shutdown Event:', 's': 13, 'b': True, 'c': MED_BLUE},
    'Shutdown window: 2.5 hrs (Yr 1) → 3.2 hrs (Yr 10) — 26% increase with WC.',
    'No-touch time: 6.1 hrs (Yr 1) → 7.4 hrs (Yr 10) — 22% increase.',
    'Exponential temperature decay at separator inlet during shutdown.',
    'Both below recommended 8–12 hr threshold (Janoff et al., 2004).',
    'Active heating or MEG injection required for extended maintenance.',
    '',
    {'t': 'Startup/Restart Event:', 's': 13, 'b': True, 'c': MED_BLUE},
    'Peak inlet pressure: 58.3 bara (Yr 1), 54.3 bara (Yr 10) — within 60 bara limit.',
    'Pressure margins of 1.7 bara (Yr 1) and 5.7 bara (Yr 10) maintained.',
    'Flowrate overshoot: 61% (Yr 1) and 57% (Yr 10) above nominal conditions.',
    'System stabilised within 30 min to 1 hour.',
    'Damped sinusoidal pressure oscillation pattern observed before stabilisation.',
])

# Quantitative summary table for transient
trans_data = [
    ['Parameter', 'Year 1\n(0% WC)', 'Year 10\n(96% WC)'],
    ['Shutdown Window', '2.5 hrs', '3.2 hrs'],
    ['No-Touch Time', '6.1 hrs', '7.4 hrs'],
    ['Peak Restart\nPressure', '58.3 bara', '54.3 bara'],
    ['Pressure Margin', '1.7 bara', '5.7 bara'],
    ['Flowrate\nOvershoot', '61%', '57%'],
    ['Stabilisation\nTime', '~1 hr', '~1 hr'],
]
tt = top0 + Cm(51.8)
tbl2 = slide.shapes.add_table(len(trans_data), 3, c2, tt, cw, Cm(8.5))
t2 = tbl2.table
for i, row in enumerate(trans_data):
    for j, val in enumerate(row):
        cell = t2.cell(i, j)
        cell.text = val
        for par in cell.text_frame.paragraphs:
            par.font.size = Pt(10)
            par.alignment = PP_ALIGN.CENTER
            if i == 0:
                par.font.bold = True
                par.font.color.rgb = WHITE
            else:
                par.font.color.rgb = DGRAY
        if i == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = MED_BLUE
        elif i % 2 == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = LIGHT_BLUE
        else:
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE

text(c2, tt - Cm(0.9), cw, Cm(0.8),
     'Summary: Transient Operations Comparison', 12, True, MED_BLUE, PP_ALIGN.CENTER)

# ==================== COLUMN 3 ====================

# Key Findings header
rect(c3, top0, cw, Cm(1.2), ACCENT)
text(c3, top0 + Cm(0.05), cw, Cm(1.2), 'KEY FINDINGS', 18, True, WHITE, PP_ALIGN.CENTER)

kf_y = top0 + Cm(1.6)
kf_h = Cm(2.0)
kf_gap = Cm(0.4)

key_box(c3, kf_y, cw, kf_h, 1,
    '12-inch pipeline maintained viability over 10-year field life with inlet pressure 4–10 bara below the 60 bara constraint.')
key_box(c3, kf_y + kf_h + kf_gap, cw, kf_h, 2,
    'Arrival temperature remained 52–67% above WAT (32°C), confirming robust thermal performance despite declining production.')
key_box(c3, kf_y + 2*(kf_h + kf_gap), cw, kf_h, 3,
    'Gas lift (15 MMscf/d) effectively suppressed terrain-induced slugging. Hydrodynamic slugging was the dominant instability mechanism.')
key_box(c3, kf_y + 3*(kf_h + kf_gap), cw, Cm(2.3), 4,
    'Phase inversion at Year 4 (50% WC) caused 44% flowrate variability — exceeding standard 40% separator oversize, requiring 50% oversize.')
key_box(c3, kf_y + 3*(kf_h + kf_gap) + Cm(2.7), cw, kf_h, 5,
    'Shutdown windows (2.5–3.2 hrs) and no-touch times (6.1–7.4 hrs) below 8–12 hr threshold — active heating or MEG required.')

# Conclusions
conc_top = kf_y + 3*(kf_h + kf_gap) + Cm(5.2)
section(c3, conc_top, cw, Cm(14), 'Conclusions', [
    {'t': 'The 5.21 km subsea pipeline tie-back maintained flow assurance viability over the 10-year field life despite water cut evolution from 0% to 96%.', 's': 12, 'b': True, 'c': DGRAY},
    '',
    {'t': 'Critical Design Decisions:', 's': 13, 'b': True, 'c': MED_BLUE},
    'Separator must be oversized by 50% (not standard 40%) due to Year 4 phase inversion effects on flowrate variability.',
    'Active thermal management (heating or MEG injection) required for shutdowns exceeding 2.5 hours.',
    '',
    {'t': 'System Performance Confirmed:', 's': 13, 'b': True, 'c': MED_BLUE},
    'Pressure margin > 4 bara below 60 bara constraint across all years.',
    'Thermal margin 52–67% above WAT (32°C) — no wax deposition risk during steady-state operations.',
    'Startup/restart pressure peaks within safe operational limits (margins of 1.7–5.7 bara).',
    'Gas lift successfully mitigated terrain-induced slugging throughout field life.',
])

# Recommendations
rec_top = conc_top + Cm(14.8)
section(c3, rec_top, cw, Cm(10), 'Recommendations for Future Work', [
    'Validate OLGA predictions against field data from comparable high water cut tiebacks to quantify model uncertainty.',
    'Model realistic pressure-dependent hydrate formation conditions using OLGA Multiflash to improve no-touch time predictions.',
    'Extend transient simulations to Years 2–9 to confirm whether Year 4 (phase inversion) represents the worst-case scenario.',
    'Investigate alternative slug mitigation: topside choke valve, optimised gas lift rate, or slug catchers vs. 50% separator oversize.',
    'Evaluate insulation degradation and pipe roughness evolution over actual field life to quantify long-term performance impact.',
])

# References
ref_top = rec_top + Cm(10.8)
section(c3, ref_top, cw, Cm(10.5), 'Selected References', [
    {'t': '[1] Al-Hadhrami, L.M. et al. (2014) Scientific World Journal, 2014, pp.1–11.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[2] Kinate, B.B. et al. (2025) J. Petroleum & Mining Eng., 0(0).', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[3] McGuinness, M.J. (2008) Terrain-Induced Slugging, Academia.edu.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[4] Nemoto, R. et al. (2010) Flow Assurance of Pipeline-Riser System Using OLGA.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[5] Jhordann, J. et al. (2005) Transient Thermal Analysis in Subsea Pipelines.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[6] George, I.S. et al. (2024) World J. Adv. Research & Reviews, 22(2), pp.1326–1338.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[7] Chen, S. et al. (2024) Geoenergy Science and Eng., 246, pp.213546.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[8] Janoff, D. et al. (2004) Prediction of Cool Down Times, OTC-16507.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[9] O, A.I. et al. (2017) Underwater Technology, 34(4), pp.157–169.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[10] API RP 14E — Recommended Practice for Offshore Production Platforms.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[11] Parsazadeh, M. & Duan, X. (2015) Thermal Insulation for Subsea Pipelines.', 's': 9, 'b': False, 'c': DGRAY},
    {'t': '[12] Lin, J. et al. (2013) J. Petroleum Science and Eng., 102, pp.73–83.', 's': 9, 'b': False, 'c': DGRAY},
])

# ===== FOOTER =====
rect(0, A1_HEIGHT - Cm(1.5), A1_WIDTH, Cm(1.5), NAVY)
text(Cm(1.5), A1_HEIGHT - Cm(1.4), A1_WIDTH - Cm(3), Cm(1.3),
     'Journal of the Department of Chemical and Environmental Engineering  •  University of Nottingham 2026  •  Simulated using OLGA 2024.2 (Schlumberger)',
     13, False, RGBColor(0xBB, 0xBB, 0xBB), PP_ALIGN.CENTER)

# ===== DECORATIVE ACCENT LINE under header =====
rect(0, Cm(7.5), A1_WIDTH, Cm(0.3), ACCENT)

# ===== SAVE =====
output = '/home/user/Research-Poster/Pather_Research_Poster.pptx'
prs.save(output)
print(f'✓ Poster saved: {output}')
print(f'  Size: A1 Portrait (59.4 × 84.1 cm)')
print(f'  Format: .pptx (editable in PowerPoint/Google Slides)')
