"""
AI-Driven Insider Threat Detection System
Presentation Generator
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import pptx.oxml.ns as nsmap
from lxml import etree
import copy, math

# ── Palette ────────────────────────────────────────────────────────────────────
NAVY       = RGBColor(0x0D, 0x1B, 0x2A)   # dark navy bg
NAVY2      = RGBColor(0x0A, 0x14, 0x28)   # slightly darker panel
CYAN       = RGBColor(0x00, 0xC9, 0xFF)   # accent cyan
CYAN2      = RGBColor(0x00, 0x96, 0xC7)   # deeper teal
TEAL       = RGBColor(0x00, 0xBF, 0xBF)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LGRAY      = RGBColor(0xCC, 0xDD, 0xEE)
YELLOW     = RGBColor(0xFF, 0xD7, 0x00)
ORANGE     = RGBColor(0xFF, 0x6B, 0x35)
GREEN      = RGBColor(0x00, 0xE6, 0x76)
RED        = RGBColor(0xFF, 0x4D, 0x4D)
CARD_BG    = RGBColor(0x0F, 0x2A, 0x44)   # card background
SLIDE_W    = Inches(13.33)
SLIDE_H    = Inches(7.5)

prs = Presentation()
prs.slide_width  = SLIDE_W
prs.slide_height = SLIDE_H

blank_layout = prs.slide_layouts[6]  # completely blank

# ── Helper: add rectangle ───────────────────────────────────────────────────
def add_rect(slide, l, t, w, h, fill_color, alpha=None, line_color=None, line_width=None):
    shape = slide.shapes.add_shape(1, l, t, w, h)  # MSO_SHAPE_TYPE.RECTANGLE = 1
    shape.line.fill.background()
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = line_width or Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, l, t, w, h, font_size=18, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, italic=False, wrap=True):
    txb = slide.shapes.add_textbox(l, t, w, h)
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(font_size)
    run.font.bold  = bold
    run.font.color.rgb = color
    run.font.italic = italic
    run.font.name  = "Calibri"
    return txb


def add_para(tf, text, font_size=14, bold=False, color=WHITE, align=PP_ALIGN.LEFT, space_before=0):
    p = tf.add_paragraph()
    p.alignment = align
    if space_before:
        p.space_before = Pt(space_before)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return p


def bg(slide, color=NAVY):
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, color)


def left_panel(slide, width=Inches(0.35)):
    add_rect(slide, 0, 0, width, SLIDE_H, CYAN)


def accent_bar(slide, top=Inches(1.15)):
    add_rect(slide, Inches(0.55), top, Inches(0.06), Inches(0.5), CYAN)


def section_title(slide, text, top=Inches(1.1), left=Inches(0.75)):
    add_text(slide, text, left, top, Inches(10), Inches(0.6),
             font_size=28, bold=True, color=WHITE)
    # underline accent
    add_rect(slide, left, top + Inches(0.55), Inches(3.5), Inches(0.04), CYAN)


def card(slide, l, t, w, h, title, body_lines, icon_char=None,
         title_color=CYAN, body_color=LGRAY, card_color=CARD_BG, border=CYAN2):
    add_rect(slide, l, t, w, h, card_color, line_color=border, line_width=Pt(1.2))
    ty = t + Inches(0.12)
    if icon_char:
        add_text(slide, icon_char, l + Inches(0.12), ty, Inches(0.4), Inches(0.4),
                 font_size=20, color=CYAN)
        tl = l + Inches(0.5)
    else:
        tl = l + Inches(0.15)
    add_text(slide, title, tl, ty, w - Inches(0.3), Inches(0.38),
             font_size=13, bold=True, color=title_color)
    by = ty + Inches(0.4)
    txb = slide.shapes.add_textbox(l + Inches(0.15), by, w - Inches(0.3), h - Inches(0.6))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(body_lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = line
        run.font.size = Pt(11.5)
        run.font.color.rgb = body_color
        run.font.name = "Calibri"


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ══════════════════════════════════════════════════════════════════════════════
s1 = prs.slides.add_slide(blank_layout)
bg(s1)
# left gradient panel
add_rect(s1, 0, 0, Inches(5.0), SLIDE_H, CARD_BG)
add_rect(s1, 0, 0, Inches(0.4), SLIDE_H, CYAN)

# decorative circles
for cx, cy, cr, col in [
    (Inches(2.5), Inches(3.75), Inches(2.8), RGBColor(0x0F, 0x35, 0x55)),
    (Inches(2.5), Inches(3.75), Inches(2.0), RGBColor(0x0A, 0x28, 0x44)),
]:
    sh = s1.shapes.add_shape(9, cx - cr, cy - cr, cr*2, cr*2)  # oval
    sh.fill.solid(); sh.fill.fore_color.rgb = col
    sh.line.fill.background()

# Title text (left panel)
add_text(s1, "AI-DRIVEN", Inches(0.6), Inches(1.4), Inches(4.2), Inches(0.7),
         font_size=34, bold=True, color=CYAN)
add_text(s1, "INSIDER THREAT", Inches(0.6), Inches(2.0), Inches(4.2), Inches(0.7),
         font_size=34, bold=True, color=WHITE)
add_text(s1, "DETECTION SYSTEM", Inches(0.6), Inches(2.6), Inches(4.2), Inches(0.65),
         font_size=30, bold=True, color=WHITE)
add_rect(s1, Inches(0.6), Inches(3.3), Inches(3.0), Inches(0.05), CYAN)

add_text(s1, "Behavioral Analytics · Anomaly Detection · ML Pipeline",
         Inches(0.6), Inches(3.5), Inches(4.2), Inches(0.4),
         font_size=12, color=LGRAY, italic=True)

# mentor
add_text(s1, "Mentor:", Inches(0.6), Inches(4.2), Inches(1.2), Inches(0.35),
         font_size=12, color=LGRAY)
add_text(s1, "Mrs. Monu Singh", Inches(1.6), Inches(4.2), Inches(3.0), Inches(0.35),
         font_size=13, bold=True, color=CYAN)

# team members
team = [
    ("Aryaman Verma",  "S24CSEU1232"),
    ("Neil David",     "S24CSEU1056"),
    ("Shubham Kumar",  "S24CSEU2498"),
]
for i, (name, sid) in enumerate(team):
    y = Inches(4.75) + i * Inches(0.52)
    add_rect(s1, Inches(0.6), y, Inches(3.8), Inches(0.44), NAVY2,
             line_color=CYAN2, line_width=Pt(0.8))
    add_text(s1, name, Inches(0.75), y + Inches(0.04), Inches(2.4), Inches(0.36),
             font_size=12, bold=True, color=WHITE)
    add_text(s1, sid,  Inches(2.9),  y + Inches(0.04), Inches(1.6), Inches(0.36),
             font_size=11, color=CYAN, align=PP_ALIGN.RIGHT)

# right panel — decorative info boxes
add_text(s1, "UNIVERSITY PROJECT", Inches(5.4), Inches(1.0), Inches(7.0), Inches(0.5),
         font_size=12, color=LGRAY, align=PP_ALIGN.CENTER, italic=True)
add_text(s1, "Cybersecurity · Machine Learning · Behavioral Analytics",
         Inches(5.4), Inches(1.4), Inches(7.0), Inches(0.5),
         font_size=10, color=TEAL, align=PP_ALIGN.CENTER)

stats = [
    ("1,000+", "Users Analyzed"),
    ("1.26M+", "Log Records"),
    ("93%",    "Accuracy"),
    ("100%",   "Precision"),
]
for i, (val, lbl) in enumerate(stats):
    col = i % 2; row = i // 2
    bx = Inches(5.6) + col * Inches(3.5)
    by = Inches(2.2) + row * Inches(2.0)
    add_rect(s1, bx, by, Inches(3.0), Inches(1.6), CARD_BG,
             line_color=CYAN, line_width=Pt(1.5))
    add_text(s1, val, bx, by + Inches(0.2), Inches(3.0), Inches(0.8),
             font_size=36, bold=True, color=CYAN, align=PP_ALIGN.CENTER)
    add_text(s1, lbl, bx, by + Inches(0.95), Inches(3.0), Inches(0.45),
             font_size=12, color=LGRAY, align=PP_ALIGN.CENTER)

add_text(s1, "CERT Insider Threat Dataset v4.2 (r4.2)",
         Inches(5.4), Inches(6.4), Inches(7.4), Inches(0.4),
         font_size=10, color=TEAL, align=PP_ALIGN.CENTER, italic=True)
add_text(s1, "November 2026",
         Inches(5.4), Inches(6.8), Inches(7.4), Inches(0.4),
         font_size=10, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — Problem Statement
# ══════════════════════════════════════════════════════════════════════════════
s2 = prs.slides.add_slide(blank_layout)
bg(s2); left_panel(s2)
section_title(s2, "Problem Statement", top=Inches(0.4), left=Inches(0.65))

problems = [
    ("⚠", "Rising Insider Threats",
     ["• 60% of data breaches involve insiders", "• Hard to distinguish malicious vs. accidental"]),
    ("🔑", "Privileged Access Risk",
     ["• Employees have legitimate system access", "• Abuse is difficult to detect in real-time"]),
    ("❌", "Traditional Systems Fail",
     ["• Rule-based tools generate excessive false alerts", "• Cannot adapt to evolving behavior patterns"]),
    ("🧠", "Behavior Analysis Needed",
     ["• Need baseline profiling per user", "• Anomaly detection must be context-aware"]),
]
cols = 2
card_w, card_h = Inches(5.8), Inches(2.4)
for i, (ic, ti, bo) in enumerate(problems):
    col = i % cols; row = i // cols
    l = Inches(0.6) + col * Inches(6.5)
    t = Inches(1.35) + row * Inches(2.6)
    card(s2, l, t, card_w, card_h, ti, bo, icon_char=ic)

add_rect(s2, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s2, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — Objectives
# ══════════════════════════════════════════════════════════════════════════════
s3 = prs.slides.add_slide(blank_layout)
bg(s3); left_panel(s3)
section_title(s3, "Objectives", top=Inches(0.4), left=Inches(0.65))

objectives = [
    ("📊", "Behavioral Profiling",
     "Build per-user baseline profiles from login frequency, timing patterns, and device usage."),
    ("🔍", "Anomaly Detection",
     "Identify statistically significant deviations from normal behavior using Isolation Forest."),
    ("🤖", "Machine Learning Pipeline",
     "End-to-end automated pipeline: ingest → clean → feature engineer → score → alert."),
    ("📈", "Hybrid Risk Scoring",
     "Combine ML anomaly scores (60%) with rule-based behavioral weights (40%) for final risk."),
    ("🖥", "Interactive Dashboard",
     "Streamlit web dashboard for real-time monitoring, risk visualization, and audit trails."),
]
obj_w, obj_h = Inches(11.8), Inches(0.9)
for i, (ic, ti, desc) in enumerate(objectives):
    t = Inches(1.35) + i * Inches(1.1)
    r = add_rect(s3, Inches(0.6), t, obj_w, obj_h, CARD_BG,
                 line_color=CYAN2, line_width=Pt(0.8))
    add_rect(s3, Inches(0.6), t, Inches(0.1), obj_h, CYAN)
    add_text(s3, ic, Inches(0.8), t + Inches(0.1), Inches(0.5), Inches(0.6), font_size=22, color=CYAN)
    add_text(s3, ti,  Inches(1.4), t + Inches(0.08), Inches(2.4), Inches(0.4),
             font_size=14, bold=True, color=CYAN)
    add_text(s3, desc, Inches(3.6), t + Inches(0.08), Inches(8.6), Inches(0.72),
             font_size=12, color=LGRAY)
    add_rect(s3, Inches(3.5), t + Inches(0.15), Inches(0.03), Inches(0.6), CYAN2)

add_rect(s3, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s3, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — Dataset & Preprocessing
# ══════════════════════════════════════════════════════════════════════════════
s4 = prs.slides.add_slide(blank_layout)
bg(s4); left_panel(s4)
section_title(s4, "Dataset & Preprocessing", top=Inches(0.4), left=Inches(0.65))

# Left: dataset info
add_rect(s4, Inches(0.6), Inches(1.35), Inches(5.6), Inches(5.7), CARD_BG,
         line_color=CYAN2, line_width=Pt(1))
add_text(s4, "CERT Insider Threat Dataset v4.2", Inches(0.75), Inches(1.5),
         Inches(5.3), Inches(0.45), font_size=14, bold=True, color=CYAN)
add_text(s4, "Released by Carnegie Mellon University's CERT Division",
         Inches(0.75), Inches(1.9), Inches(5.3), Inches(0.4), font_size=11, color=LGRAY, italic=True)
add_rect(s4, Inches(0.75), Inches(2.3), Inches(5.0), Inches(0.03), CYAN2)

dataset_facts = [
    ("👥", "1,000 simulated employees"),
    ("🔑", "854,859 login event records"),
    ("💾", "405,380 device connection records"),
    ("📅", "Data spanning 500+ days"),
    ("🏷", "Labelled: 70 known malicious insiders"),
    ("📁", "Files: logon.csv, device.csv"),
]
for i, (ic, fact) in enumerate(dataset_facts):
    y = Inches(2.5) + i * Inches(0.5)
    add_text(s4, ic,   Inches(0.9),  y, Inches(0.4), Inches(0.42), font_size=14, color=CYAN)
    add_text(s4, fact, Inches(1.35), y, Inches(4.6), Inches(0.42), font_size=12, color=WHITE)

# Right: pipeline steps
add_rect(s4, Inches(6.6), Inches(1.35), Inches(6.3), Inches(5.7), CARD_BG,
         line_color=CYAN2, line_width=Pt(1))
add_text(s4, "Preprocessing Pipeline", Inches(6.75), Inches(1.5),
         Inches(5.9), Inches(0.45), font_size=14, bold=True, color=CYAN)
add_rect(s4, Inches(6.75), Inches(1.95), Inches(5.0), Inches(0.03), CYAN2)

pipeline_steps = [
    ("01", "Data Ingestion",    "Load logon.csv & device.csv into pandas DataFrames"),
    ("02", "Data Cleaning",     "Drop nulls, fix dtypes, remove duplicate entries"),
    ("03", "Timestamp Parsing", "Convert to datetime; extract hour, day-of-week, month"),
    ("04", "Behavioral Grouping","Aggregate all events per user_id using groupby"),
    ("05", "Feature Creation",  "Compute 12 behavioral features per user"),
    ("06", "Normalization",     "StandardScaler applied before Isolation Forest input"),
]
for i, (num, title, desc) in enumerate(pipeline_steps):
    y = Inches(2.1) + i * Inches(0.82)
    add_rect(s4, Inches(6.75), y, Inches(0.5), Inches(0.6), CYAN2)
    add_text(s4, num, Inches(6.75), y, Inches(0.5), Inches(0.6),
             font_size=12, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
    add_text(s4, title, Inches(7.4),  y,              Inches(4.8), Inches(0.3),
             font_size=12, bold=True, color=WHITE)
    add_text(s4, desc,  Inches(7.4),  y + Inches(0.3), Inches(4.8), Inches(0.3),
             font_size=10, color=LGRAY)
    if i < len(pipeline_steps) - 1:
        add_text(s4, "▼", Inches(6.9), y + Inches(0.6), Inches(0.3), Inches(0.2),
                 font_size=9, color=CYAN, align=PP_ALIGN.CENTER)

add_rect(s4, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s4, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — Feature Engineering
# ══════════════════════════════════════════════════════════════════════════════
s5 = prs.slides.add_slide(blank_layout)
bg(s5); left_panel(s5)
section_title(s5, "Feature Engineering", top=Inches(0.4), left=Inches(0.65))

features = [
    ("login_frequency",       "Total logins per user",                                       "Login"),
    ("off_hour_logins",       "Logins outside 08:00–18:00",                                  "Login"),
    ("late_night_logins",     "Logins between 00:00–05:00",                                  "Login"),
    ("weekend_logins",        "Logins on Saturday or Sunday",                                 "Login"),
    ("off_hour_ratio",        "off_hour_logins ÷ login_frequency",                            "Ratio"),
    ("weekend_ratio",         "weekend_logins ÷ login_frequency",                             "Ratio"),
    ("avg_session_gap",       "Average hours between consecutive sessions",                   "Timing"),
    ("unique_pcs",            "Count of distinct machines logged into",                       "Device"),
    ("unique_pcs_device",     "Distinct PCs seen in device.csv",                              "Device"),
    ("device_connections",    "Total device plug/unplug events",                              "Device"),
    ("device_to_login_ratio", "device_connections ÷ login_frequency",                         "Ratio"),
    ("pc_diversity_score",    "unique_pcs ÷ sqrt(login_frequency)  — spread of PC usage",    "Score"),
]

col_colors = {
    "Login":  CYAN,
    "Ratio":  YELLOW,
    "Timing": ORANGE,
    "Device": GREEN,
    "Score":  RGBColor(0xBB, 0x86, 0xFC),
}

fw, fh = Inches(5.75), Inches(0.46)
for i, (feat, desc, cat) in enumerate(features):
    col = i // 6; row = i % 6
    l = Inches(0.6) + col * Inches(6.5)
    t = Inches(1.35) + row * Inches(0.95)
    add_rect(s5, l, t, fw, fh, CARD_BG, line_color=col_colors[cat], line_width=Pt(0.7))
    add_rect(s5, l, t, Inches(0.07), fh, col_colors[cat])
    add_text(s5, feat, l + Inches(0.15), t + Inches(0.02), Inches(2.3), Inches(0.26),
             font_size=11, bold=True, color=col_colors[cat])
    add_text(s5, desc, l + Inches(0.15), t + Inches(0.24), fw - Inches(0.2), Inches(0.22),
             font_size=9.5, color=LGRAY)

# legend
lx = Inches(0.65)
ly = SLIDE_H - Inches(0.65)
add_text(s5, "Category:", lx, ly, Inches(1.0), Inches(0.3), font_size=10, color=LGRAY)
offset = Inches(1.0)
for cat, col in col_colors.items():
    add_rect(s5, lx + offset, ly + Inches(0.07), Inches(0.18), Inches(0.18), col)
    add_text(s5, cat, lx + offset + Inches(0.22), ly, Inches(0.9), Inches(0.3),
             font_size=10, color=col)
    offset += Inches(1.3)

add_rect(s5, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s5, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — System Architecture
# ══════════════════════════════════════════════════════════════════════════════
s6 = prs.slides.add_slide(blank_layout)
bg(s6); left_panel(s6)
section_title(s6, "System Architecture", top=Inches(0.4), left=Inches(0.65))

arch_steps = [
    ("RAW DATA",       "logon.csv\ndevice.csv",           CYAN),
    ("PREPROCESS",     "Clean · Parse\nTimestamps · Filter", TEAL),
    ("FEATURE ENG.",   "12 Behavioral\nFeatures per User",   YELLOW),
    ("ISOLATION\nFOREST", "Unsupervised\nAnomaly Detection", ORANGE),
    ("RULE ENGINE",    "MITRE ATT&CK\nWeighted Scoring",   RGBColor(0xBB, 0x86, 0xFC)),
    ("RISK SCORE",     "High / Med\n/ Low",               RED),
    ("DASHBOARD",      "Streamlit UI\nAlerts + Charts",   GREEN),
]

bw = Inches(1.6); bh = Inches(1.5)
start_x = Inches(0.65)
gap = Inches(0.26)
for i, (title, sub, col) in enumerate(arch_steps):
    l = start_x + i * (bw + gap)
    t = Inches(2.3)
    add_rect(s6, l, t, bw, bh, CARD_BG, line_color=col, line_width=Pt(2))
    add_rect(s6, l, t, bw, Inches(0.08), col)
    add_text(s6, title, l, t + Inches(0.15), bw, Inches(0.55),
             font_size=10, bold=True, color=col, align=PP_ALIGN.CENTER)
    add_text(s6, sub,   l, t + Inches(0.72), bw, Inches(0.72),
             font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)
    if i < len(arch_steps) - 1:
        ax = l + bw + Inches(0.05)
        ay = t + bh / 2 - Inches(0.12)
        add_text(s6, "▶", ax, ay, gap - Inches(0.05), Inches(0.3),
                 font_size=11, color=CYAN, align=PP_ALIGN.CENTER)

# bottom: data flow note
add_rect(s6, Inches(0.6), Inches(4.1), Inches(12.3), Inches(2.9), CARD_BG,
         line_color=CYAN2, line_width=Pt(0.8))
add_text(s6, "Pipeline Execution Flow", Inches(0.75), Inches(4.2),
         Inches(12.0), Inches(0.4), font_size=13, bold=True, color=CYAN)

flow_items = [
    "1. Raw CSV files are ingested and validated for required columns",
    "2. Missing values removed; timestamps converted to pandas datetime objects",
    "3. All events are grouped by user_id using pandas groupby aggregation",
    "4. 12 behavioral features computed per user; StandardScaler normalization applied",
    "5. Isolation Forest (contamination=0.1) assigns anomaly scores (−1 to +0.5 range)",
    "6. Rule engine weights 7 MITRE-aligned behaviors; combined 60% ML + 40% Rules",
    "7. Users classified: High (score ≥ 0.7), Medium (0.4–0.7), Low (< 0.4)",
]
for i, item in enumerate(flow_items):
    y = Inches(4.65) + i * Inches(0.33)
    add_text(s6, item, Inches(0.85), y, Inches(12.1), Inches(0.3),
             font_size=10, color=LGRAY)

add_rect(s6, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s6, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — ML Model: Isolation Forest
# ══════════════════════════════════════════════════════════════════════════════
s7 = prs.slides.add_slide(blank_layout)
bg(s7); left_panel(s7)
section_title(s7, "ML Model: Isolation Forest", top=Inches(0.4), left=Inches(0.65))

# 4 property cards on top
props = [
    ("🌲", "Unsupervised", "No labeled training data needed — learns what 'normal' looks like"),
    ("🎯", "Anomaly Isolation", "Isolates outliers using random partitioning of the feature space"),
    ("⚡", "Scalable", "Handles 1M+ records efficiently; runs in ~5 seconds on CERT dataset"),
    ("🧠", "Behavior-Based", "Scores users on 12 behavioral features, not just threshold triggers"),
]
pw = Inches(2.9); ph = Inches(1.5)
for i, (ic, ti, desc) in enumerate(props):
    l = Inches(0.6) + i * Inches(3.15)
    card(s7, l, Inches(1.35), pw, ph, ti, [desc], icon_char=ic)

# Parameters box
add_rect(s7, Inches(0.6), Inches(3.0), Inches(5.6), Inches(4.0), CARD_BG,
         line_color=CYAN, line_width=Pt(1.2))
add_text(s7, "⚙  Model Parameters", Inches(0.75), Inches(3.1),
         Inches(5.3), Inches(0.4), font_size=13, bold=True, color=CYAN)
add_rect(s7, Inches(0.75), Inches(3.52), Inches(5.0), Inches(0.03), CYAN2)

params = [
    ("n_estimators",       "100 trees"),
    ("contamination",      "0.1  (10% expected anomalies)"),
    ("max_samples",        "'auto' (256 samples per tree)"),
    ("random_state",       "42  (reproducibility)"),
    ("Score range",        "−1.0 (most anomalous) → 0.5 (normal)"),
    ("Normalization",      "StandardScaler before input"),
]
for i, (k, v) in enumerate(params):
    y = Inches(3.65) + i * Inches(0.52)
    add_text(s7, k + ":", Inches(0.85), y, Inches(2.2), Inches(0.4),
             font_size=11, bold=True, color=TEAL)
    add_text(s7, v,       Inches(2.9),  y, Inches(3.1), Inches(0.4),
             font_size=11, color=WHITE)

# MITRE ATT&CK reference box
add_rect(s7, Inches(6.5), Inches(3.0), Inches(6.4), Inches(4.0), CARD_BG,
         line_color=ORANGE, line_width=Pt(1.2))
add_text(s7, "🛡  MITRE ATT&CK Alignment", Inches(6.65), Inches(3.1),
         Inches(6.1), Inches(0.4), font_size=13, bold=True, color=ORANGE)
add_rect(s7, Inches(6.65), Inches(3.52), Inches(5.5), Inches(0.03), ORANGE)

mitre = [
    ("T1078", "Valid Accounts",           "off_hour_logins, late_night_logins",   0.3),
    ("T1110", "Brute Force",              "login_frequency spike",                0.2),
    ("T1052", "Exfiltration via Device",  "device_to_login_ratio",                0.25),
    ("T1021", "Remote Service Abuse",     "pc_diversity_score",                   0.15),
    ("T1083", "File Discovery",           "weekend_ratio",                        0.1),
]
for i, (tid, name, feat, wt) in enumerate(mitre):
    y = Inches(3.65) + i * Inches(0.65)
    add_rect(s7, Inches(6.65), y, Inches(0.72), Inches(0.42), NAVY2,
             line_color=ORANGE, line_width=Pt(0.6))
    add_text(s7, tid, Inches(6.65), y, Inches(0.72), Inches(0.42),
             font_size=9, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
    add_text(s7, name,  Inches(7.45), y,              Inches(2.8), Inches(0.3),
             font_size=10, bold=True, color=WHITE)
    add_text(s7, feat,  Inches(7.45), y + Inches(0.28), Inches(2.8), Inches(0.28),
             font_size=9, color=LGRAY, italic=True)
    add_text(s7, f"wt={wt}", Inches(10.9), y + Inches(0.08), Inches(1.8), Inches(0.28),
             font_size=10, bold=True, color=YELLOW, align=PP_ALIGN.RIGHT)

add_text(s7, "Hybrid Final Score = 0.60 × ML Score + 0.40 × Rule Score",
         Inches(0.6), SLIDE_H - Inches(0.6), SLIDE_W - Inches(1.0), Inches(0.35),
         font_size=12, bold=True, color=CYAN, align=PP_ALIGN.CENTER)
add_rect(s7, Inches(0.6), SLIDE_H - Inches(0.65), SLIDE_W - Inches(1.2), Inches(0.03), CYAN2)

add_rect(s7, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s7, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Rule-Based Scoring & Risk Classification
# ══════════════════════════════════════════════════════════════════════════════
s8 = prs.slides.add_slide(blank_layout)
bg(s8); left_panel(s8)
section_title(s8, "Risk Scoring & Classification", top=Inches(0.4), left=Inches(0.65))

# Left: rules table
add_rect(s8, Inches(0.6), Inches(1.35), Inches(6.0), Inches(5.65), CARD_BG,
         line_color=CYAN2, line_width=Pt(1))
add_text(s8, "Rule-Based Scoring Engine", Inches(0.75), Inches(1.45),
         Inches(5.7), Inches(0.4), font_size=13, bold=True, color=CYAN)
add_rect(s8, Inches(0.75), Inches(1.87), Inches(5.5), Inches(0.03), CYAN2)

rules = [
    ("Off-hour logins (> 20%)",    "+30 pts", ORANGE),
    ("Late-night logins (> 5%)",   "+25 pts", RED),
    ("High device-to-login ratio", "+20 pts", YELLOW),
    ("PC diversity score > 1.5",   "+15 pts", CYAN),
    ("Weekend activity > 15%",     "+10 pts", GREEN),
    ("Login frequency spike (3σ)", "+20 pts", ORANGE),
    ("Multiple unique PCs (> 10)", "+15 pts", RGBColor(0xBB, 0x86, 0xFC)),
]
for i, (rule, pts, col) in enumerate(rules):
    y = Inches(2.05) + i * Inches(0.65)
    add_rect(s8, Inches(0.75), y, Inches(5.5), Inches(0.52), NAVY2)
    add_rect(s8, Inches(0.75), y, Inches(0.07), Inches(0.52), col)
    add_text(s8, rule, Inches(0.9), y + Inches(0.08), Inches(3.9), Inches(0.36),
             font_size=11, color=WHITE)
    add_text(s8, pts,  Inches(5.1), y + Inches(0.08), Inches(1.0), Inches(0.36),
             font_size=12, bold=True, color=col, align=PP_ALIGN.RIGHT)

# formula
add_rect(s8, Inches(0.75), Inches(6.6 - 0.1), Inches(5.5), Inches(0.35), NAVY2,
         line_color=CYAN, line_width=Pt(0.8))
add_text(s8, "Final Score = 60% × ML + 40% × Σ(rule weights)",
         Inches(0.85), Inches(6.52), Inches(5.3), Inches(0.3),
         font_size=10, bold=True, color=CYAN)

# Right: Risk tiers + real data
add_rect(s8, Inches(6.9), Inches(1.35), Inches(6.0), Inches(2.7), CARD_BG,
         line_color=CYAN2, line_width=Pt(1))
add_text(s8, "Risk Classification Thresholds", Inches(7.05), Inches(1.45),
         Inches(5.7), Inches(0.4), font_size=13, bold=True, color=CYAN)
add_rect(s8, Inches(7.05), Inches(1.87), Inches(5.5), Inches(0.03), CYAN2)

tiers = [
    ("🔴 HIGH RISK",   "Score ≥ 0.70",  "Immediate investigation",  RED,    "28 users  (2.8%)"),
    ("🟡 MEDIUM RISK", "Score 0.40–0.69","Monitor closely",          YELLOW, "106 users (10.6%)"),
    ("🟢 LOW RISK",    "Score < 0.40",   "Normal — no action",       GREEN,  "866 users (86.6%)"),
]
for i, (label, threshold, action, col, count) in enumerate(tiers):
    y = Inches(2.05) + i * Inches(0.78)
    add_rect(s8, Inches(7.05), y, Inches(5.5), Inches(0.65), NAVY2,
             line_color=col, line_width=Pt(0.8))
    add_text(s8, label,     Inches(7.15), y + Inches(0.04), Inches(2.4), Inches(0.3),
             font_size=11, bold=True, color=col)
    add_text(s8, threshold, Inches(7.15), y + Inches(0.33), Inches(2.0), Inches(0.26),
             font_size=10, color=LGRAY)
    add_text(s8, count,     Inches(9.8),  y + Inches(0.04), Inches(2.6), Inches(0.3),
             font_size=12, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
    add_text(s8, action,    Inches(9.8),  y + Inches(0.33), Inches(2.6), Inches(0.26),
             font_size=10, color=LGRAY, align=PP_ALIGN.RIGHT)

# Attack scenarios
add_rect(s8, Inches(6.9), Inches(4.2), Inches(6.0), Inches(2.8), CARD_BG,
         line_color=CYAN2, line_width=Pt(1))
add_text(s8, "Simulated Attack Scenarios", Inches(7.05), Inches(4.3),
         Inches(5.7), Inches(0.4), font_size=13, bold=True, color=CYAN)
add_rect(s8, Inches(7.05), Inches(4.72), Inches(5.5), Inches(0.03), CYAN2)

scenarios = [
    ("🕵",  "Data Exfiltration",      "60+ after-hours logins + 500 device events → Score 0.92"),
    ("🔑",  "Credential Abuse",       "Weekend logins surge + new PCs accessed → Score 0.78"),
    ("📊",  "Privileged Escalation",  "Unusual hours + 15+ unique PCs in 2 weeks → Score 0.84"),
]
for i, (ic, sc_name, detail) in enumerate(scenarios):
    y = Inches(4.88) + i * Inches(0.65)
    add_text(s8, ic,      Inches(7.1),  y, Inches(0.4), Inches(0.4), font_size=16, color=ORANGE)
    add_text(s8, sc_name, Inches(7.55), y,              Inches(5.0), Inches(0.3),
             font_size=11, bold=True, color=WHITE)
    add_text(s8, detail,  Inches(7.55), y + Inches(0.3), Inches(5.0), Inches(0.3),
             font_size=10, color=LGRAY)

add_rect(s8, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s8, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — Dashboard & Results
# ══════════════════════════════════════════════════════════════════════════════
s9 = prs.slides.add_slide(blank_layout)
bg(s9); left_panel(s9)
section_title(s9, "Dashboard & Monitoring", top=Inches(0.4), left=Inches(0.65))

# 3 feature cards at top
dash_feats = [
    ("📊", "Risk Distribution Chart", "Interactive pie/bar chart showing real-time breakdown of High/Med/Low risk users"),
    ("🔍", "User Drill-Down",          "Click any user to see full behavioral timeline, feature breakdown & score history"),
    ("🚨", "Real-Time Alerts",         "Automatic alerts when score exceeds 0.7; email/webhook integration ready"),
]
for i, (ic, ti, desc) in enumerate(dash_feats):
    l = Inches(0.6) + i * Inches(4.2)
    card(s9, l, Inches(1.35), Inches(3.95), Inches(1.4), ti, [desc], icon_char=ic)

# Left: login activity description
add_rect(s9, Inches(0.6), Inches(3.0), Inches(5.6), Inches(3.95), CARD_BG,
         line_color=CYAN2, line_width=Pt(1))
add_text(s9, "📈  Login Activity Analysis", Inches(0.75), Inches(3.1),
         Inches(5.3), Inches(0.4), font_size=13, bold=True, color=CYAN)
add_rect(s9, Inches(0.75), Inches(3.52), Inches(5.0), Inches(0.03), CYAN2)

login_insights = [
    "• Hourly login heatmaps reveal abnormal peak activity windows",
    "• Off-hour ratio flagged 134 users with >20% after-hours access",
    "• Late-night logins (00:00–05:00) detected in 42 users",
    "• Weekend activity ratio > 15% in 89 users",
    "• Average session gap used to detect burst-login patterns",
    "• User timelines stored in outputs/risk_scores.csv for audit",
]
for i, ins in enumerate(login_insights):
    y = Inches(3.65) + i * Inches(0.52)
    add_text(s9, ins, Inches(0.85), y, Inches(5.2), Inches(0.4),
             font_size=11, color=LGRAY)

# Right: dashboard key metrics
add_rect(s9, Inches(6.5), Inches(3.0), Inches(6.4), Inches(3.95), CARD_BG,
         line_color=CYAN2, line_width=Pt(1))
add_text(s9, "📋  Key Dashboard Metrics (r4.2 Run)", Inches(6.65), Inches(3.1),
         Inches(6.1), Inches(0.4), font_size=13, bold=True, color=CYAN)
add_rect(s9, Inches(6.65), Inches(3.52), Inches(5.5), Inches(0.03), CYAN2)

kpis = [
    ("Total Users Analyzed",     "1,000",         WHITE),
    ("High Risk Users",          "28  (2.8%)",     RED),
    ("Medium Risk Users",        "106  (10.6%)",   YELLOW),
    ("Low Risk Users",           "866  (86.6%)",   GREEN),
    ("Known Malicious (labeled)","70",             ORANGE),
    ("Pipeline Runtime",         "~5.1 seconds",  CYAN),
    ("Temporal Stability (ρ)",   "0.817",          TEAL),
]
for i, (k, v, col) in enumerate(kpis):
    y = Inches(3.65) + i * Inches(0.52)
    add_text(s9, k + ":", Inches(6.75), y, Inches(3.4), Inches(0.4),
             font_size=11, color=LGRAY)
    add_text(s9, v, Inches(10.6), y, Inches(2.3), Inches(0.4),
             font_size=12, bold=True, color=col, align=PP_ALIGN.RIGHT)

add_rect(s9, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s9, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — Results & Conclusion
# ══════════════════════════════════════════════════════════════════════════════
s10 = prs.slides.add_slide(blank_layout)
bg(s10); left_panel(s10)
section_title(s10, "Results & Conclusion", top=Inches(0.4), left=Inches(0.65))

# 3 results cards
results = [
    ("✅", "93% Accuracy",
     ["Detection accuracy on CERT r4.2", "dataset with real insider labels"]),
    ("🎯", "100% Precision",
     ["Zero false positives for High-risk", "alerts — no wrongful flags"]),
    ("⚡", "Spearman ρ = 0.817",
     ["Strong rank correlation across", "temporal train/test validation split"]),
]
rw, rh = Inches(3.8), Inches(1.6)
for i, (ic, ti, bo) in enumerate(results):
    l = Inches(0.6) + i * Inches(4.2)
    card(s10, l, Inches(1.35), rw, rh, ti, bo, icon_char=ic)

# conclusion
add_rect(s10, Inches(0.6), Inches(3.1), Inches(12.4), Inches(1.65), CARD_BG,
         line_color=CYAN, line_width=Pt(1.2))
add_rect(s10, Inches(0.6), Inches(3.1), Inches(0.1), Inches(1.65), CYAN)
add_text(s10, "Conclusion", Inches(0.85), Inches(3.18), Inches(12.0), Inches(0.4),
         font_size=14, bold=True, color=CYAN)
add_text(s10,
    "This system demonstrates that combining Isolation Forest anomaly detection with rule-based "
    "behavioral scoring provides an effective, interpretable insider threat detection pipeline. "
    "By processing 1.26M+ real CERT log records across 1,000 users in under 6 seconds, it achieves "
    "high precision with minimal false positives — making it suitable for real-world deployment.",
    Inches(0.85), Inches(3.6), Inches(12.1), Inches(1.1),
    font_size=11.5, color=LGRAY)

# future enhancements
add_rect(s10, Inches(0.6), Inches(4.95), Inches(12.4), Inches(2.1), CARD_BG,
         line_color=TEAL, line_width=Pt(1))
add_text(s10, "🚀  Future Enhancements", Inches(0.75), Inches(5.05),
         Inches(12.0), Inches(0.4), font_size=13, bold=True, color=TEAL)
add_rect(s10, Inches(0.75), Inches(5.47), Inches(11.5), Inches(0.03), TEAL)

future = [
    ("🔄", "Deep Learning",        "LSTM / Transformer models for sequential behavioral pattern detection"),
    ("🌐", "SIEM Integration",     "Plug into Splunk/ELK for live log streaming and real-time scoring"),
    ("📱", "Mobile Alerts",        "SMS/email push notifications when High-risk threshold is breached"),
    ("🤝", "Federated Learning",   "Train across organizations without sharing raw sensitive log data"),
]
for i, (ic, ti, desc) in enumerate(future):
    col = i % 2; row = i // 2
    l = Inches(0.75) + col * Inches(6.1)
    y = Inches(5.6) + row * Inches(0.5)
    add_text(s10, ic,   l,              y, Inches(0.4),  Inches(0.4), font_size=14, color=TEAL)
    add_text(s10, ti,   l + Inches(0.4), y, Inches(1.5), Inches(0.35),
             font_size=11, bold=True, color=WHITE)
    add_text(s10, desc, l + Inches(1.9), y, Inches(4.3), Inches(0.35),
             font_size=10, color=LGRAY)

add_rect(s10, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), CYAN2)
add_text(s10, "AI-Driven Insider Threat Detection System",
         Inches(0.5), SLIDE_H - Inches(0.28), SLIDE_W - Inches(1), Inches(0.28),
         font_size=9, color=LGRAY, align=PP_ALIGN.CENTER)


# ── Save ───────────────────────────────────────────────────────────────────────
OUT = "/Users/aryamanverma/Downloads/insider_threat_detection-main/AI_Insider_Threat_Presentation.pptx"
prs.save(OUT)
print(f"✅  Saved → {OUT}")
print(f"   Slides: {len(prs.slides)}")
