"""
Build the Risk SteerCo action-tracking PowerPoint slide.
Single slide, 16:9, one table styled for an exec audience.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from copy import deepcopy
from lxml import etree

# ---------- Brand colours (Vodafone-style, adjust freely) ----------
VF_RED       = RGBColor(0xE6, 0x00, 0x00)
DARK_GREY    = RGBColor(0x33, 0x33, 0x33)
LIGHT_GREY   = RGBColor(0xF2, 0xF2, 0xF2)
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
BORDER_GREY  = RGBColor(0xBF, 0xBF, 0xBF)

# Workstream banding colours (subtle)
BAND_COLOURS = {
    "Tech Resilience & Op Risk":       RGBColor(0xFD, 0xEC, 0xEC),
    "Audit & Tech Assurance":          RGBColor(0xEC, 0xF2, 0xFD),
    "Risk Framework & Governance":     RGBColor(0xEC, 0xFD, 0xF0),
    "Policy & Compliance":             RGBColor(0xFD, 0xF8, 0xEC),
}

# ---------- Data ----------
COLUMNS = [
    ("#",                       0.35),
    ("Workstream",              1.55),
    ("Initiative / Action",     3.20),
    ("Owner",                   0.90),
    ("RAG",                     0.55),
    ("Trend",                   0.55),
    ("Due",                     0.75),
    ("Commentary & Next Steps", 3.55),
    ("Exec Ask",                0.70),
]
TOTAL_WIDTH = sum(w for _, w in COLUMNS)  # inches

ROWS = [
    # Tech Resilience & Op Risk
    ("Tech Resilience & Op Risk", "SPOF Reviews across application, infrastructure, connectivity and redundancy layers"),
    ("Tech Resilience & Op Risk", "Service Management Improvements - reduce incidents via improvement analysis"),
    ("Tech Resilience & Op Risk", "Third-Party Risk - improve availability, security, recovery and delivery"),
    ("Tech Resilience & Op Risk", "Lending AA DR Optimization - improve RTO/RPO to reduce customer, revenue and regulatory impact"),
    ("Tech Resilience & Op Risk", "VodaPay A+ Upgrade - address cyber, operational risk and cost efficiencies"),
    # Audit & Tech Assurance
    ("Audit & Tech Assurance",    "Cyber Security - 6/37 Charm Controls validated (Q1 FY27)"),
    ("Audit & Tech Assurance",    "Technical Recovery Plans - FY26 100% complete; FY27 plan TBD"),
    ("Audit & Tech Assurance",    "Vodafone FRR Assurance - Payments & ER compliant; DLS RAB in progress"),
    ("Audit & Tech Assurance",    "Audit Remediations - FY26 100% complete; FY27 in progress"),
    ("Audit & Tech Assurance",    "Technical Debt - review process, identify gaps, implement improvements"),
    # Risk Framework & Governance
    ("Risk Framework & Governance","Group Risk - Principal Risk Scenarios: technology outage impact analysis"),
    ("Risk Framework & Governance","Risk Management Framework Review - gap identification and improvements"),
    ("Risk Framework & Governance","Group Risk Impact Scale Alignment - Technology impact scale enhancement"),
    ("Risk Framework & Governance","Risk Monitoring - define KRIs per business area (led by VFS Risk & Compliance)"),
    # Policy & Compliance
    ("Policy & Compliance",       "Lifecycle & Obsolescence Management - platform, infrastructure, software"),
    ("Policy & Compliance",       "Shadow IT Management - identification and remediation in line with policy"),
]

# ---------- Presentation setup (16:9) ----------
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)

blank = prs.slide_layouts[6]  # blank layout
slide = prs.slides.add_slide(blank)

# ---------- Title bar ----------
title_box = slide.shapes.add_textbox(Inches(0.4), Inches(0.25), Inches(12.5), Inches(0.5))
tf = title_box.text_frame
tf.margin_left = tf.margin_right = 0
p = tf.paragraphs[0]
p.text = "Risk SteerCo - Action Tracker"
p.runs[0].font.size = Pt(22)
p.runs[0].font.bold = True
p.runs[0].font.color.rgb = VF_RED

sub_box = slide.shapes.add_textbox(Inches(0.4), Inches(0.72), Inches(12.5), Inches(0.3))
sp = sub_box.text_frame.paragraphs[0]
sp.text = "Technology Resilience, Assurance, Governance and Compliance workstreams"
sp.runs[0].font.size = Pt(11)
sp.runs[0].font.italic = True
sp.runs[0].font.color.rgb = DARK_GREY

# ---------- Table ----------
n_cols = len(COLUMNS)
n_rows = len(ROWS) + 1  # +1 for header

table_left   = Inches(0.4)
table_top    = Inches(1.15)
table_width  = Inches(TOTAL_WIDTH)
table_height = Inches(5.9)

shape = slide.shapes.add_table(n_rows, n_cols, table_left, table_top, table_width, table_height)
table = shape.table

# Column widths
for idx, (_, w) in enumerate(COLUMNS):
    table.columns[idx].width = Inches(w)

# Row heights - header a bit taller, body rows compact
table.rows[0].height = Inches(0.38)
body_row_h = Inches((5.9 - 0.38) / len(ROWS))
for r in range(1, n_rows):
    table.rows[r].height = body_row_h


def set_cell_fill(cell, rgb):
    cell.fill.solid()
    cell.fill.fore_color.rgb = rgb


def set_cell_text(cell, text, *, bold=False, size=9, colour=DARK_GREY,
                  align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE):
    cell.vertical_anchor = anchor
    cell.margin_left = cell.margin_right = Inches(0.06)
    cell.margin_top = cell.margin_bottom = Inches(0.02)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.text = ""
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = colour
    run.font.name = "Calibri"


def set_cell_border(cell, colour=BORDER_GREY, width_pt=0.5):
    """Add borders to a table cell (python-pptx has no direct API for this)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        # remove existing then add
        for existing in tcPr.findall(qn(f"a:{edge}")):
            tcPr.remove(existing)
        ln = etree.SubElement(tcPr, qn(f"a:{edge}"))
        ln.set("w", str(int(Pt(width_pt))))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = etree.SubElement(ln, qn("a:solidFill"))
        srgb = etree.SubElement(solidFill, qn("a:srgbClr"))
        srgb.set("val", f"{colour[0]:02X}{colour[1]:02X}{colour[2]:02X}")
        prstDash = etree.SubElement(ln, qn("a:prstDash"))
        prstDash.set("val", "solid")


# ---------- Header row ----------
for c, (name, _) in enumerate(COLUMNS):
    cell = table.cell(0, c)
    set_cell_fill(cell, VF_RED)
    set_cell_text(cell, name, bold=True, size=10, colour=WHITE,
                  align=PP_ALIGN.CENTER)
    set_cell_border(cell, colour=WHITE, width_pt=0.75)

# ---------- Body rows ----------
for r, (ws, initiative) in enumerate(ROWS, start=1):
    band = BAND_COLOURS.get(ws, LIGHT_GREY)
    values = [
        str(r),         # #
        ws,             # Workstream
        initiative,     # Initiative / Action
        "",             # Owner
        "",             # RAG
        "",             # Trend
        "",             # Due
        "",             # Commentary & Next Steps
        "",             # Exec Ask
    ]
    for c, val in enumerate(values):
        cell = table.cell(r, c)
        set_cell_fill(cell, band)
        # Alignment rules
        if c in (0, 4, 5, 6, 8):
            align = PP_ALIGN.CENTER
        else:
            align = PP_ALIGN.LEFT
        bold = (c == 1)  # Workstream bold
        set_cell_text(cell, val, size=9, align=align, bold=bold)
        set_cell_border(cell, colour=BORDER_GREY, width_pt=0.5)

# ---------- Legend / footer ----------
legend_top = Inches(7.10)
legend_box = slide.shapes.add_textbox(Inches(0.4), legend_top, Inches(12.5), Inches(0.32))
lp = legend_box.text_frame.paragraphs[0]
lp.alignment = PP_ALIGN.LEFT
def add_run(paragraph, text, *, bold=False, colour=DARK_GREY, size=9):
    r = paragraph.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.name = "Calibri"
    r.font.color.rgb = colour

add_run(lp, "RAG: ", bold=True)
add_run(lp, "G = On track   ", colour=RGBColor(0x00, 0x8A, 0x00))
add_run(lp, "A = At risk   ",  colour=RGBColor(0xE0, 0x8E, 0x00))
add_run(lp, "R = Off track     ", colour=RGBColor(0xC0, 0x00, 0x00))
add_run(lp, "Trend: ", bold=True)
add_run(lp, "^ improving   -> stable   v deteriorating     ")
add_run(lp, "Exec Ask: ", bold=True)
add_run(lp, "Y where SteerCo decision or escalation is required")

# Save
out_path = "templates/Risk_SteerCo_Action_Tracker.pptx"
prs.save(out_path)
print(f"Saved: {out_path}")
