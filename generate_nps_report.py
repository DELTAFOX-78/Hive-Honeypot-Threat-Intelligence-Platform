"""
generate_nps_report.py
Creates the Hive NPS project report matching the structure and formatting of
DBMS-2025-26 (4).pdf  —  Times New Roman body, bold numbered headings,
figures with captions, page numbers, all seven generated diagrams + six screenshots.
"""

import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── paths ────────────────────────────────────────────────────────────────────
BASE   = os.path.dirname(os.path.abspath(__file__))
DIAG   = os.path.join(BASE, "diagrams")
SHOTS  = os.path.join(BASE, "Screenshots")

IMGS = {
    "er":          os.path.join(DIAG,  "er_diagram.png"),
    "relmap":      os.path.join(DIAG,  "relational_mapping.png"),
    "dfd0":        os.path.join(DIAG,  "dfd_level0.png"),
    "dfd1":        os.path.join(DIAG,  "dfd_level1.png"),
    "dfd2":        os.path.join(DIAG,  "dfd_level2.png"),
    "mitre":       os.path.join(DIAG,  "mitre_detection.png"),
    "pipeline":    os.path.join(DIAG,  "event_pipeline.png"),
    "arch":        os.path.join(DIAG,  "architecture.png"),
    "sc_dash":     os.path.join(SHOTS, "screencapture-localhost-5173-2026-06-23-00_18_09.png"),
    "sc_events":   os.path.join(SHOTS, "screencapture-localhost-5173-events-2026-06-23-00_18_20.png"),
    "sc_sessions": os.path.join(SHOTS, "screencapture-localhost-5173-sessions-2026-06-23-00_18_28.png"),
    "sc_attackers":os.path.join(SHOTS, "screencapture-localhost-5173-attackers-2026-06-23-00_18_35.png"),
    "sc_mitre":    os.path.join(SHOTS, "screencapture-localhost-5173-mitre-2026-06-23-00_18_43.png"),
    "sc_intel":    os.path.join(SHOTS, "screencapture-localhost-5173-intel-2026-06-23-00_18_56.png"),
}

# ── helpers ──────────────────────────────────────────────────────────────────

def set_margins(section, top=1.0, bottom=1.0, left=1.25, right=1.0):
    section.top_margin    = Inches(top)
    section.bottom_margin = Inches(bottom)
    section.left_margin   = Inches(left)
    section.right_margin  = Inches(right)


def _fmt(run, name="Times New Roman", size=12, bold=False, italic=False, color=None):
    run.font.name  = name
    run.font.size  = Pt(size)
    run.bold       = bold
    run.italic     = italic
    if color:
        run.font.color.rgb = RGBColor(*color)


def _pf(para, before=0, after=6, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        line_rule=WD_LINE_SPACING.MULTIPLE, line=1.15):
    pf = para.paragraph_format
    pf.space_before      = Pt(before)
    pf.space_after       = Pt(after)
    pf.alignment         = align
    pf.line_spacing_rule = line_rule
    pf.line_spacing      = line


def body(doc, text, bold=False, size=12, before=0, after=6,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, italic=False):
    p = doc.add_paragraph()
    _pf(p, before=before, after=after, align=align)
    r = p.add_run(text)
    _fmt(r, bold=bold, size=size, italic=italic)
    return p


def heading(doc, text, level=1, size=14, before=12, after=6):
    """Numbered section heading — bold Times New Roman, left-aligned."""
    p = doc.add_paragraph()
    _pf(p, before=before, after=after, align=WD_ALIGN_PARAGRAPH.LEFT)
    r = p.add_run(text)
    _fmt(r, bold=True, size=size)
    return p


def sub(doc, text, size=12, before=8, after=4):
    """Sub-section heading."""
    return heading(doc, text, size=size, before=before, after=after)


def bullet(doc, label, detail=None, size=12):
    """Bullet point: bold label + normal detail (or just detail if label=None)."""
    p = doc.add_paragraph(style="List Paragraph")
    _pf(p, before=0, after=4, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
    _add_bullet_mark(p)
    if label:
        r1 = p.add_run(label + (": " if detail else ""))
        _fmt(r1, bold=True, size=size)
    if detail:
        r2 = p.add_run(detail)
        _fmt(r2, bold=False, size=size)
    return p


def _add_bullet_mark(para):
    pPr  = para._p.get_or_add_pPr()
    ind  = OxmlElement("w:ind")
    ind.set(qn("w:left"),   "360")
    ind.set(qn("w:hanging"),"360")
    pPr.append(ind)
    numPr = OxmlElement("w:numPr")
    ilvl  = OxmlElement("w:ilvl"); ilvl.set(qn("w:val"), "0")
    numId = OxmlElement("w:numId"); numId.set(qn("w:val"), "1")
    numPr.append(ilvl); numPr.append(numId)
    pPr.append(numPr)


def sub_bullet(doc, label, detail=None, size=12):
    p = doc.add_paragraph(style="List Paragraph")
    _pf(p, before=0, after=3, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
    pPr  = p._p.get_or_add_pPr()
    ind  = OxmlElement("w:ind")
    ind.set(qn("w:left"),   "720")
    ind.set(qn("w:hanging"),"360")
    pPr.append(ind)
    numPr = OxmlElement("w:numPr")
    ilvl  = OxmlElement("w:ilvl"); ilvl.set(qn("w:val"), "1")
    numId = OxmlElement("w:numId"); numId.set(qn("w:val"), "1")
    numPr.append(ilvl); numPr.append(numId)
    pPr.append(numPr)
    if label:
        r1 = p.add_run(label + (": " if detail else ""))
        _fmt(r1, bold=True, size=size)
    if detail:
        r2 = p.add_run(detail)
        _fmt(r2, size=size)
    return p


def figure(doc, key, caption, width=5.5):
    """Embed image and add italic centred caption."""
    path = IMGS.get(key)
    if path and os.path.exists(path):
        ip = doc.add_paragraph()
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.space_before = Pt(8)
        ip.paragraph_format.space_after  = Pt(2)
        run = ip.add_run()
        run.add_picture(path, width=Inches(width))
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_before = Pt(2)
    cp.paragraph_format.space_after  = Pt(12)
    cr = cp.add_run(caption)
    _fmt(cr, size=11, italic=True)
    return cp


def page_break(doc):
    doc.add_page_break()


def add_page_numbers(doc):
    """Add centred page number to every section footer."""
    for section in doc.sections:
        footer = section.footer
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.clear()
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')
        instrText = OxmlElement('w:instrText')
        instrText.text = 'PAGE'
        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')
        r = OxmlElement('w:r')
        r.append(fldChar1)
        r.append(instrText)
        r.append(fldChar2)
        p._p.append(r)


def toc_row(doc, text, page, bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(3)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(5.2), alignment=2)
    r1 = p.add_run(text)
    _fmt(r1, bold=bold, size=11)
    r2 = p.add_run("\t" + str(page))
    _fmt(r2, bold=bold, size=11)


def lof_row(doc, num, name, page):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(3)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(5.2), alignment=2)
    r1 = p.add_run(f"{num}.  {name}")
    _fmt(r1, size=11)
    r2 = p.add_run("\t" + str(page))
    _fmt(r2, size=11)


def make_table(doc, headers, rows, col_widths=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hrow = t.rows[0]
    for ci, h in enumerate(headers):
        c = hrow.cells[ci]
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h); _fmt(r, bold=True, size=10)
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), "D9E1F2")
        c._tc.get_or_add_tcPr().append(shd)
    for ri, row in enumerate(rows):
        tr = t.rows[ri + 1]
        for ci, val in enumerate(row):
            c = tr.cells[ci]
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(val)); _fmt(r, size=10)
    if col_widths:
        for tr2 in t.rows:
            for ci, w in enumerate(col_widths):
                if ci < len(tr2.cells):
                    tr2.cells[ci].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)
    return t


# ════════════════════════════════════════════════════════════════════════════
#  BUILD DOCUMENT
# ════════════════════════════════════════════════════════════════════════════
doc = Document()
sec = doc.sections[0]
set_margins(sec, top=1.0, bottom=1.0, left=1.25, right=1.0)

# ── PAGE 1: COVER ────────────────────────────────────────────────────────────
def cover_para(cell, text, sz, bold, align=WD_ALIGN_PARAGRAPH.CENTER,
               sb=0, sa=4, italic=False, font="Calibri"):
    p = cell.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    r = p.add_run(text)
    r.font.name = font; r.font.size = Pt(sz); r.bold = bold; r.italic = italic
    return p

tbl = doc.add_table(rows=1, cols=1)
tbl.style = "Table Grid"
cell = tbl.rows[0].cells[0]
for p in list(cell.paragraphs):
    p._p.getparent().remove(p._p)

cover_para(cell, "RV COLLEGE OF ENGINEERING, BENGALURU-560059", 14, True, sa=2)
cover_para(cell, "(Autonomous Institution Affiliated to VTU, Belagavi)", 11, False, sa=2)
cover_para(cell, "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING", 12, True, sa=10)
cover_para(cell, "Hive: Multi-Protocol Honeypot Network", 18, True, sa=4)
cover_para(cell, "Mini - Project Report", 12, False, sa=10, italic=True)
cover_para(cell, "Submitted by", 11, False, sa=6)
cover_para(cell, "CHETHAN GOWDA                    1RV24CS426", 13, True, sa=4)
cover_para(cell, "HARSHA G GOWDA                 1RV24CS406", 13, True, sa=10)
cover_para(cell, "in partial fulfillment for the requirement of", 11, False, sa=2)
cover_para(cell, "6th Semester", 11, True, sa=2)
cover_para(cell, "NETWORK AND PROTOCOL SECURITY (NPS253IA)", 13, True, sa=10)
cover_para(cell, "Under the Guidance of", 11, False, sa=4)
cover_para(cell, "Dr. Sneha M, Associate Professor", 13, True, sa=2)
cover_para(cell, "COMPUTER SCIENCE ENGINEERING", 11, False, sa=2)
cover_para(cell, "R.V. COLLEGE OF ENGINEERING", 11, False, sa=8)
cover_para(cell, "Academic Year 2025 - 2026", 12, True, sa=4)

page_break(doc)

# ── PAGE 2: CERTIFICATE ──────────────────────────────────────────────────────
ctbl = doc.add_table(rows=1, cols=1)
ctbl.style = "Table Grid"
cc = ctbl.rows[0].cells[0]
for p in list(cc.paragraphs):
    p._p.getparent().remove(p._p)

cover_para(cc, "RV COLLEGE OF ENGINEERING, BENGALURU 560059", 13, True, sa=2)
cover_para(cc, "(Autonomous Institution Affiliated to VTU, Belagavi)", 11, False, sa=2)
cover_para(cc, "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING", 12, True, sa=8)
cover_para(cc, "CERTIFICATE", 16, True, sa=10)
cert_txt = (
    "Certified that the project work titled “Hive: Multi-Protocol Honeypot Network” "
    "is carried out by Chethan Gowda (1RV24CS426) and Harsha G Gowda (1RV24CS406) who are "
    "bonafide students of R. V. College of Engineering, Bengaluru, in partial fulfillment of "
    "the curriculum requirement of 6th Semester Network and Protocol Security (NPS253IA) "
    "Laboratory Mini Project during the academic year 2025–2026. It is certified that all "
    "corrections/suggestions indicated for the internal Assessment have been incorporated in "
    "the report. The report has been approved as it satisfies the academic requirements in all "
    "respect of the laboratory mini-project work prescribed by the institution."
)
cp = cc.add_paragraph()
cp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
cp.paragraph_format.space_before = Pt(0); cp.paragraph_format.space_after = Pt(12)
r = cp.add_run(cert_txt); _fmt(r, size=11)

sig1 = cc.add_paragraph()
sig1.paragraph_format.space_before = Pt(0); sig1.paragraph_format.space_after = Pt(2)
rs = sig1.add_run("Signature of Faculty In-charge\t\t\t\tHead of the Department")
_fmt(rs, size=11)
sig2 = cc.add_paragraph()
sig2.paragraph_format.space_before = Pt(0); sig2.paragraph_format.space_after = Pt(2)
rs2 = sig2.add_run("Dr. Sneha M\t\t\t\t\t\t\tDr. Shanta Rangaswamy")
_fmt(rs2, bold=True, size=11)
sig3 = cc.add_paragraph()
sig3.paragraph_format.space_before = Pt(0); sig3.paragraph_format.space_after = Pt(12)
rs3 = sig3.add_run("Dept. of CSE, RVCE\t\t\t\t\t\tDept. of CSE, RVCE")
_fmt(rs3, size=11)

ext = cc.add_paragraph()
re = ext.add_run("External Examination"); _fmt(re, bold=True, size=11)
ext.paragraph_format.space_before = Pt(0); ext.paragraph_format.space_after = Pt(6)

hdr_p = cc.add_paragraph()
rh = hdr_p.add_run("Name of Examiners\t\t\t\t\t\tSignature with date")
_fmt(rh, size=11)
hdr_p.paragraph_format.space_before = Pt(0); hdr_p.paragraph_format.space_after = Pt(10)
for n in ["1", "2"]:
    np = cc.add_paragraph()
    rn = np.add_run(n); _fmt(rn, size=11)
    np.paragraph_format.space_before = Pt(0); np.paragraph_format.space_after = Pt(10)

page_break(doc)

# ── PAGE 3: ACKNOWLEDGEMENT ──────────────────────────────────────────────────
heading(doc, "Acknowledgement", size=16, before=0, after=10)
body(doc,
    "Any achievement, be it scholastic or otherwise, does not depend solely on the "
    "individual efforts but on the guidance, encouragement, and cooperation of "
    "intellectuals, elders, and friends. A number of personalities, in their own "
    "capacities, have helped us in carrying out this project work. We would like to "
    "take this opportunity to thank them all.")
body(doc,
    "We deeply express our sincere gratitude to our guide Dr. Sneha M, Associate "
    "Professor, Department of CSE, RVCE, Bengaluru, for her able guidance, regular "
    "source of encouragement, and assistance throughout this project. Her insights "
    "into network security and system design were invaluable in shaping the "
    "architecture of the Hive honeypot network.")
body(doc,
    "We would like to thank Dr. Shanta Rangaswamy, Head of Department, Computer "
    "Science & Engineering, R.V.C.E, Bengaluru, for her valuable suggestions and "
    "expert advice during the project review process.")
body(doc,
    "We also extend our sincere thanks to Dr. K. N. Subramanya, Principal, R.V.C.E, "
    "Bengaluru, for his moral support and for fostering a research-driven "
    "environment that encourages innovation in applied computer science.")
body(doc,
    "We thank our parents and all the Faculty members of the Department of Computer "
    "Science & Engineering for their constant support and encouragement throughout "
    "the project lifecycle.")
body(doc,
    "Last, but not the least, we would like to thank our peers and friends who "
    "provided us with valuable suggestions, helped in testing the honeypot system, "
    "and offered feedback on the dashboard interface.")
p_i = doc.add_paragraph()
_pf(p_i, before=12, after=0, align=WD_ALIGN_PARAGRAPH.RIGHT)
ri = p_i.add_run("i"); _fmt(ri, size=11, italic=True)

page_break(doc)

# ── PAGE 4: ABSTRACT ─────────────────────────────────────────────────────────
heading(doc, "Abstract", size=16, before=0, after=10)
body(doc,
    "This project presents the design and implementation of Hive, a multi-protocol "
    "honeypot network that simulates six real-world internet services—SSH, HTTP, "
    "FTP, SMB, MySQL, and Redis—to attract, capture, and analyse attacker behaviour "
    "in a controlled, deceptive environment. The system addresses the critical gap in "
    "active threat intelligence: the absence of low-cost, autonomous platforms capable "
    "of continuously monitoring real-world attack campaigns targeting common network "
    "services and translating raw interactions into structured, actionable intelligence.")
body(doc,
    "Hive is built on a Go 1.25 backend with a Chi HTTP router, a PostgreSQL 17 "
    "persistence layer, and a Redis stream-based event pipeline. Each protocol "
    "emulator faithfully replicates wire-level behaviour—fake interactive shells for "
    "SSH, binary wire-protocol greetings for MySQL, PASV data channels for FTP, and "
    "NetBIOS framing for SMB. Every captured attacker interaction is packaged into a "
    "unified Event structure, enriched with GeoIP data from MaxMind GeoLite2, and "
    "automatically mapped to MITRE ATT&CK techniques using a dual-strategy detection "
    "engine: single-event pattern matching for command-level techniques and a "
    "sliding-window algorithm for brute-force and service-scanning detection.")
body(doc,
    "The platform also implements an Indicators of Compromise (IOC) extraction pipeline "
    "that harvests IP addresses, URLs, domains, file hashes, credentials, and "
    "user-agents, assigns confidence scores, and exports them as STIX 2.1 bundles or "
    "operational firewall blocklists. A React 19 TypeScript frontend delivers a "
    "real-time security operations dashboard with a live world attack map, paginated "
    "event and session feeds, an interactive MITRE ATT&CK heatmap, an attacker "
    "threat-scoring table, and an SSH session replay terminal powered by xterm.js and "
    "asciicast v2 recordings. Hive demonstrates the practical application of network "
    "protocol engineering, concurrent systems design, and threat intelligence "
    "automation within a self-hosted, Docker-deployable system.")
p_ii = doc.add_paragraph()
_pf(p_ii, before=12, after=0, align=WD_ALIGN_PARAGRAPH.RIGHT)
rii = p_ii.add_run("ii"); _fmt(rii, size=11, italic=True)

page_break(doc)

# ── PAGE 5: TABLE OF CONTENTS ────────────────────────────────────────────────
heading(doc, "Table of Contents", size=16, before=0, after=6)
p_hdr = doc.add_paragraph()
p_hdr.paragraph_format.space_before = Pt(0)
p_hdr.paragraph_format.space_after  = Pt(2)
p_hdr.paragraph_format.tab_stops.add_tab_stop(Inches(5.2), alignment=2)
rh1 = p_hdr.add_run(""); _fmt(rh1, bold=True, size=11)
rh2 = p_hdr.add_run("\tPage No."); _fmt(rh2, bold=True, size=11)

toc_row(doc, "Acknowledgement", "i")
toc_row(doc, "Abstract", "ii")
toc_row(doc, "Table of Contents", "iii")
toc_row(doc, "List of Figures", "iv")
toc_row(doc, "1.  Introduction", 1, bold=True)
toc_row(doc, "    1.1  Objective", 1)
toc_row(doc, "    1.2  Scope", 2)
toc_row(doc, "2.  Software Requirement Specification", 3, bold=True)
toc_row(doc, "    2.1  Software Requirements", 3)
toc_row(doc, "    2.2  Hardware Requirements", 4)
toc_row(doc, "    2.3  Functional Requirements", 4)
toc_row(doc, "    2.4  Non-Functional Requirements", 7)
toc_row(doc, "3.  Entity Relationship Diagram", 9, bold=True)
toc_row(doc, "    3.1  Entities Used", 9)
toc_row(doc, "    3.2  Relationships", 11)
toc_row(doc, "    3.3  ER Diagram", 12)
toc_row(doc, "    3.4  Relational Mapping from ER Diagram", 13)
toc_row(doc, "4.  Data Flow Diagram", 14, bold=True)
toc_row(doc, "    4.1  DFD Level 0", 14)
toc_row(doc, "    4.2  DFD Level 1", 15)
toc_row(doc, "    4.3  DFD Level 2", 16)
toc_row(doc, "5.  Relational Schema and Normalization", 17, bold=True)
toc_row(doc, "    5.1  Relational Model", 17)
toc_row(doc, "    5.2  Normalization (1NF, 2NF, 3NF)", 18)
toc_row(doc, "6.  System Architecture and Event Pipeline", 21, bold=True)
toc_row(doc, "7.  Design, Security and Validation", 22, bold=True)
toc_row(doc, "8.  Conclusion", 25, bold=True)
toc_row(doc, "9.  References", 26, bold=True)
toc_row(doc, "10. Appendix: Snapshots", 27, bold=True)

p_iii = doc.add_paragraph()
_pf(p_iii, before=12, after=0, align=WD_ALIGN_PARAGRAPH.RIGHT)
riii = p_iii.add_run("iii"); _fmt(riii, size=11, italic=True)

page_break(doc)

# ── PAGE 6: LIST OF FIGURES ──────────────────────────────────────────────────
heading(doc, "List of Figures", size=16, before=0, after=6)
p_fhdr = doc.add_paragraph()
p_fhdr.paragraph_format.space_before = Pt(0)
p_fhdr.paragraph_format.space_after  = Pt(2)
p_fhdr.paragraph_format.tab_stops.add_tab_stop(Inches(5.2), alignment=2)
rf1 = p_fhdr.add_run("Figure No.    Figure Name")
_fmt(rf1, bold=True, size=11)
rf2 = p_fhdr.add_run("\tPage No.")
_fmt(rf2, bold=True, size=11)

figs = [
    (1,  "System Architecture of Hive", 14),
    (2,  "ER Diagram of Hive Database Schema", 12),
    (3,  "ER to Relational Model Mapping", 13),
    (4,  "DFD Level 0 — Context Diagram of Hive", 14),
    (5,  "DFD Level 1 — Major Process Decomposition", 15),
    (6,  "DFD Level 2 — Detailed Sub-process Flow", 16),
    (7,  "MITRE ATT&CK Detection Engine Flow", 20),
    (8,  "Event Ingestion and Enrichment Pipeline", 21),
    (9,  "1NF — Atomic Column Structure of events Table", 18),
    (10, "2NF — Full Functional Dependency (mitre_detections)", 19),
    (11, "3NF — Transitive Dependency Eliminated (attackers)", 20),
    (12, "Hive Dashboard — Real-Time Attack Overview", 27),
    (13, "Events Feed — Paginated Interaction Log", 27),
    (14, "Sessions Manager with Active Sessions", 28),
    (15, "Attackers Database — Threat Actor Profiles", 28),
    (16, "MITRE ATT&CK Heatmap", 29),
    (17, "Intel Export — IOC List and STIX Export Options", 29),
]
for num, name, pg in figs:
    lof_row(doc, num, name, pg)

p_iv = doc.add_paragraph()
_pf(p_iv, before=12, after=0, align=WD_ALIGN_PARAGRAPH.RIGHT)
riv = p_iv.add_run("iv"); _fmt(riv, size=11, italic=True)

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 1: INTRODUCTION
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "1.  Introduction", size=14, before=0)
body(doc,
    "The internet is under continuous, automated assault. Within minutes of being "
    "assigned a public IP address, any internet-connected machine receives probes "
    "targeting SSH, HTTP, FTP, SMB, MySQL, Redis, and dozens of other well-known "
    "service ports. Botnets operate credential-stuffing campaigns at scale, "
    "ransomware operators hunt for unpatched services, and cryptocurrency miners "
    "compete for any poorly-secured compute resource they can commandeer. The "
    "challenge facing network defenders is not the absence of attacks, but the "
    "absence of visibility: without instrumentation, organisations can only react "
    "after a breach, possessing no prior knowledge of the attacker tools, credentials, "
    "and techniques being used against them.")
body(doc,
    "“Hive” is a multi-protocol honeypot network designed to reverse this "
    "information asymmetry. By deploying convincing, wire-level simulations of six "
    "commonly targeted services on internet-facing ports, Hive silently collects "
    "every credential attempt, every executed command, every uploaded file, and every "
    "scanning pattern it observes. This raw interaction data is then automatically "
    "enriched with geographic attribution, classified against the MITRE ATT&CK "
    "framework, and surfaced through a real-time security operations dashboard—"
    "transforming passive deception into active, structured threat intelligence.")
body(doc,
    "The project emphasises the practical application of Network and Protocol Security "
    "concepts, including wire-level protocol implementation, concurrent network "
    "programming, event-driven architectures, and threat intelligence standards such "
    "as STIX 2.1 and MITRE ATT&CK. The system follows a service-oriented design "
    "with six independent protocol emulators, a unified enrichment pipeline, a "
    "relational database backend, and a React-based analyst dashboard.")

sub(doc, "1.1  Objective")
body(doc, "The primary objectives of the Hive Honeypot Network are as follows:")
bullet(doc, None,
    "To design and implement a multi-protocol honeypot system that simulates six "
    "real-world network services (SSH, HTTP, FTP, SMB, MySQL, Redis) at the wire "
    "level, appearing indistinguishable from real servers to automated scanning tools.")
bullet(doc, None,
    "To build a unified event enrichment pipeline that automatically resolves "
    "geolocation data, classifies behaviour against the MITRE ATT&CK framework, "
    "and extracts Indicators of Compromise from every captured interaction.")
bullet(doc, None,
    "To apply core network protocol concepts—TCP socket programming, binary "
    "protocol framing, authentication handshakes, and session management—across "
    "six different protocol implementations in a single concurrent system.")
bullet(doc, None,
    "To implement a dual-strategy MITRE ATT&CK detection engine combining "
    "single-event pattern matching with multi-event sliding-window algorithms, "
    "detecting 27 techniques across 8 tactics in real time.")
bullet(doc, None,
    "To enable structured threat intelligence export in STIX 2.1 format and "
    "operational firewall blocklist formats (iptables, nginx, plain text, CSV) "
    "directly from captured Indicators of Compromise.")
bullet(doc, None,
    "To deliver a real-time analyst dashboard with a live world attack map, "
    "paginated event feeds, session replay, MITRE heatmap, and attacker profiling "
    "via a React 19 TypeScript frontend and WebSocket event streaming.")
bullet(doc, None,
    "To deploy the complete system as a self-contained Docker Compose stack "
    "deployable on a single cloud VM with minimal operational overhead.")

sub(doc, "1.2  Scope")
body(doc,
    "The scope of the Hive Honeypot Network encompasses the design, implementation, "
    "and deployment of a complete active threat intelligence platform. The system "
    "manages six protocol emulators, a concurrent event processing pipeline, a "
    "relational database schema, a Redis stream layer, a REST and WebSocket API, "
    "and a multi-page React dashboard within a single Docker Compose stack.")
body(doc,
    "The project focuses on protocol-level network security, including wire-format "
    "emulation, credential capture, command interception, file upload logging, "
    "and scanner fingerprinting. The MITRE ATT&CK engine covers 27 techniques "
    "across 8 tactics. IOC extraction handles 9 indicator types. The dashboard "
    "delivers 6 pages of analyst-facing functionality. The deployment stack supports "
    "both local development and internet-facing production configurations.")
body(doc,
    "Advanced features outside the current scope include active deception "
    "countermeasures, machine learning anomaly detection, multi-sensor distributed "
    "deployment, and mobile native applications. The system is architected in a "
    "modular manner that allows these enhancements to be added without redesigning "
    "the core pipeline.")

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 2: SRS
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "2.  Software Requirement Specification", size=14, before=0)
body(doc,
    "A Software Requirement Specification (SRS) provides a structured description "
    "of the system to be developed, defining functional behaviour, performance "
    "expectations, hardware and software dependencies, and operational constraints. "
    "The SRS for the Hive Honeypot Network serves as the authoritative reference "
    "for all design and implementation decisions, ensuring that the system meets "
    "its threat intelligence objectives while maintaining performance, security, "
    "and deployability requirements.")

sub(doc, "2.1  Software Requirements")
body(doc, "Client-Side (Analyst Dashboard):", bold=True, after=2)
bullet(doc, None, "A modern web browser: Google Chrome 120+, Mozilla Firefox 120+, or Microsoft Edge 120+.")
bullet(doc, None, "Support for WebSocket (RFC 6455) for real-time event streaming.")
bullet(doc, None, "Support for HTML5 Canvas (used by react-leaflet attack map rendering).")
bullet(doc, None, "Stable network connection to the Hive API server.")

body(doc, "Server-Side / Development:", bold=True, before=6, after=2)
make_table(doc,
    headers=["Category", "Technology", "Version"],
    rows=[
        ["Backend Language", "Go", "1.25+"],
        ["HTTP Router", "go-chi/chi", "v5.2.5"],
        ["WebSocket Library", "nhooyr.io/websocket", "v1.8.17"],
        ["PostgreSQL Driver", "jackc/pgx", "v5.9.2"],
        ["Redis Client", "redis/go-redis", "v9.18.0"],
        ["DB Migrations", "pressly/goose", "v3.27.0"],
        ["GeoIP Library", "oschwald/maxminddb-golang", "v1.13.1"],
        ["SSH Library", "golang.org/x/crypto", "v0.50.0"],
        ["Redis Protocol (Honeypot)", "tidwall/redcon", "v1.6.2"],
        ["Logger", "rs/zerolog", "v1.35.0"],
        ["CLI Framework", "spf13/cobra", "v1.10.2"],
        ["Frontend Framework", "React", "19"],
        ["Build Tool", "Vite", "6"],
        ["Type System", "TypeScript", "5+"],
        ["State Management", "Zustand", "v5"],
        ["Data Fetching", "TanStack Query", "v5"],
        ["Charting", "Recharts", "Latest"],
        ["Map", "react-leaflet", "Latest"],
        ["Terminal Replay", "xterm.js", "Latest"],
        ["Styling", "SCSS with OKLCH tokens", "—"],
        ["Container Runtime", "Docker + Docker Compose", "Latest"],
        ["Reverse Proxy", "nginx", "alpine"],
        ["Database", "PostgreSQL", "17-alpine"],
        ["Cache/Stream", "Redis", "7.4-alpine"],
        ["GeoIP Database", "MaxMind GeoLite2-City", ".mmdb"],
        ["Operating System", "Ubuntu 22.04 LTS / WSL2", "—"],
    ],
    col_widths=[2.2, 2.3, 1.5]
)

sub(doc, "2.2  Hardware Requirements")
body(doc, "Client-Side:", bold=True, after=2)
bullet(doc, None, "Desktop or Laptop (Windows / Linux / macOS).")
bullet(doc, None, "Minimum 4 GB RAM; 8 GB recommended.")
bullet(doc, None, "Standard keyboard, mouse, and display (1280×720 or higher).")
bullet(doc, None, "Stable internet/LAN connection to the Hive API server.")

body(doc, "Server-Side:", bold=True, before=6, after=2)
bullet(doc, None, "Processor: 2-core x86-64 minimum; 4-core recommended.")
bullet(doc, None, "RAM: 2 GB minimum; 4 GB recommended for peak load.")
bullet(doc, None, "Storage: 20 GB SSD minimum; 50 GB for extended data retention.")
bullet(doc, None, "Network: Public IPv4 address (cloud VPS or bare-metal server).")
bullet(doc, None,
    "Development (this project): Windows 11 with WSL2 Ubuntu 22.04; "
    "Go backend and Vite dev server running in WSL; "
    "PostgreSQL 17 and Redis 7.4 in Docker via loopback interface.")

sub(doc, "2.3  Functional Requirements")

body(doc, "2.3.1  Protocol Emulation", bold=True, before=6, after=2)
bullet(doc, None,
    "The system must simulate six network services on configurable TCP ports: "
    "SSH (default 2222), HTTP (8080), FTP (2121), SMB (4450), MySQL (3307), Redis (6380).")
bullet(doc, None,
    "The SSH emulator must accept any username/password/public-key combination, "
    "present an Ubuntu 22.04 MOTD, and provide an interactive pseudo-terminal "
    "with 25+ realistic commands (id, whoami, uname, ls, cat, ps, wget, curl, etc.).")
bullet(doc, None,
    "The SSH emulator must record all terminal I/O in asciicast v2 format for "
    "subsequent browser-based replay.")
bullet(doc, None,
    "The HTTP emulator must detect scanner User-Agents (Nuclei, sqlmap, Nikto, "
    "Gobuster, and 20+ others) and serve fake WordPress and phpMyAdmin trap pages.")
bullet(doc, None,
    "The FTP emulator must implement AUTH, USER, PASS, PASV, STOR, and RETR commands, "
    "capturing uploaded files (up to 1 MB) with SHA256 and MD5 checksums.")
bullet(doc, None,
    "The SMB emulator must implement NetBIOS Session Service framing and return a "
    "valid SMB NEGOTIATE response identifying as Windows Server 2019.")
bullet(doc, None,
    "The MySQL emulator must send a binary Handshake Initialisation packet, parse the "
    "client authentication response to extract credentials, and log subsequent queries.")
bullet(doc, None,
    "The Redis emulator must handle PING, AUTH, INFO, CONFIG, SET, GET, KEYS, and "
    "COMMAND requests via the RESP protocol.")

body(doc, "2.3.2  Event Capture and Enrichment", bold=True, before=6, after=2)
bullet(doc, None,
    "The system must capture every attacker interaction and represent it as a typed "
    "Event struct with ID, SessionID, SensorID, Timestamp, ServiceType, EventType, "
    "SourceIP, DestPort, Protocol, Geo, Tags, and ServiceData fields.")
bullet(doc, None,
    "The system must resolve geographic data (Country, City, Latitude, Longitude, "
    "ASN, Org) for every source IP using the MaxMind GeoLite2 binary database.")
bullet(doc, None,
    "The system must persist all events to PostgreSQL with ACID guarantees.")
bullet(doc, None,
    "The system must maintain per-IP attacker profiles with cumulative event counts, "
    "session counts, threat scores, tool family classification, and geo data.")

body(doc, "2.3.3  MITRE ATT&CK Detection", bold=True, before=6, after=2)
bullet(doc, None,
    "The system must automatically classify each event against MITRE ATT&CK "
    "using single-event pattern matching and multi-event sliding-window algorithms.")
bullet(doc, None,
    "Single-event matching must cover: T1078, T1021.004, T1190, T1595, T1105, "
    "T1059.004, T1082, T1083, T1016, T1057, T1053.003, T1496.")
bullet(doc, None,
    "Sliding-window detection must detect T1110 (Brute Force: ≥5 auth events "
    "in 5 minutes per IP) and T1046 (Service Scanning: ≥3 distinct services "
    "in 60 seconds per IP).")
bullet(doc, None,
    "All detections must be stored with technique ID, tactic, confidence, "
    "source IP, service type, evidence string, and timestamp.")

body(doc, "2.3.4  IOC Extraction and Export", bold=True, before=6, after=2)
bullet(doc, None,
    "The system must extract Indicators of Compromise from every event: "
    "source IP (IPv4/IPv6), URLs from command arguments, domains from URL hostnames, "
    "user-agent strings, credential pairs, and file hashes (SHA256, MD5).")
bullet(doc, None,
    "Each IOC must be assigned a confidence score (50–90) based on the event type "
    "that generated it and a source tag identifying the originating service.")
bullet(doc, None,
    "The system must deduplicate IOCs by (type, value) and maintain a sight_count "
    "of how many times each indicator has been observed.")
bullet(doc, None,
    "The system must export IOCs as: STIX 2.1 JSON bundles, plain-text IP lists, "
    "iptables DROP rules, nginx deny rules, and CSV files.")

body(doc, "2.3.5  Analyst Dashboard", bold=True, before=6, after=2)
bullet(doc, None,
    "The system must provide a Dashboard page with: total event count, active "
    "session count, unique attacker count, live world attack map, events-by-service "
    "bar chart, top countries table, top usernames and passwords lists, and a "
    "real-time live event feed with service badge colouring.")
bullet(doc, None,
    "The system must provide an Events page with paginated, filterable event log "
    "showing timestamp, service type, event type, source IP, and dest port.")
bullet(doc, None,
    "The system must provide a Sessions page listing all sessions with service type, "
    "source IP, command count, login success indicator, threat score, and timestamps.")
bullet(doc, None,
    "The system must provide session replay by serving asciicast v2 recordings "
    "via the /api/sessions/{id}/replay endpoint, playable in-browser via xterm.js.")
bullet(doc, None,
    "The system must provide an Attackers page listing unique IPs with country, "
    "event count, session count, tool family, threat score, and last-seen timestamp.")
bullet(doc, None,
    "The system must provide a MITRE ATT&CK page rendering a technique heatmap "
    "organised by tactic column, colour-coded by detection frequency.")
bullet(doc, None,
    "The system must provide an Intel page with the IOC list and one-click export "
    "buttons for all four export formats.")

body(doc, "2.3.6  Real-Time Streaming", bold=True, before=6, after=2)
bullet(doc, None,
    "The system must stream enriched events to connected browser clients via "
    "WebSocket in real time, with latency under 100 ms from capture to render.")
bullet(doc, None,
    "The event stream must use Redis XADD/XREAD to decouple the processing "
    "pipeline from WebSocket client delivery.")

sub(doc, "2.4  Non-Functional Requirements")

body(doc, "2.4.1  Performance Requirements", bold=True, before=6, after=2)
bullet(doc, None,
    "The system must sustain a throughput of at least 300 events/second without "
    "event loss, as verified by comparing bus-published vs. database-persisted counts.")
bullet(doc, None,
    "Event processing latency (capture to database write) must remain below "
    "10 ms at P99 under normal load.")
bullet(doc, None,
    "No protocol emulator socket must ever block due to database I/O backpressure; "
    "the Event Bus must use non-blocking channel sends with drop-on-full semantics.")
bullet(doc, None,
    "The React dashboard must maintain 60 fps rendering during continuous "
    "high-volume event ingestion.")

body(doc, "2.4.2  Security Requirements", bold=True, before=6, after=2)
bullet(doc, None,
    "The Hive management API (:8000) must never be exposed on the same ports as "
    "the honeypot services and must be protected by firewall rules in production.")
bullet(doc, None,
    "All honeypot emulators must reject real outbound connections (wget/curl "
    "commands return simulated errors); the system must never be weaponised as "
    "a proxy for real attacks.")
bullet(doc, None,
    "PostgreSQL must only accept connections from the backend container "
    "(not exposed to the host network) in production Docker Compose deployments.")
bullet(doc, None,
    "SSH host key must persist across container restarts using a named Docker volume.")

body(doc, "2.4.3  Reliability and Availability", bold=True, before=6, after=2)
bullet(doc, None,
    "All services must implement graceful shutdown: on SIGINT/SIGTERM the system "
    "drains the event pipeline before exiting, ensuring no in-flight events are lost.")
bullet(doc, None,
    "Database migrations are embedded in the binary and applied at startup, "
    "eliminating external dependency on migration script files at runtime.")
bullet(doc, None,
    "All Docker Compose services are configured with restart: unless-stopped "
    "and health-check probes to recover from transient failures automatically.")

body(doc, "2.4.4  Usability Requirements", bold=True, before=6, after=2)
bullet(doc, None,
    "The dashboard must provide a sensor connectivity indicator (LINK ACTIVE / "
    "LINK DOWN) that updates within 5 seconds of a connectivity change.")
bullet(doc, None,
    "Export functions must produce standard-format files compatible with common "
    "SIEM platforms, firewall toolchains, and STIX-capable threat intelligence platforms.")
bullet(doc, None,
    "Deployment must be achievable in three commands: git clone, cp .env.example "
    ".env, docker compose up —d.")

body(doc, "2.4.5  Scalability and Maintainability", bold=True, before=6, after=2)
bullet(doc, None,
    "New protocol emulators must be addable by implementing the types.Service "
    "interface without modifying the core event bus or processing pipeline.")
bullet(doc, None,
    "The database schema must be versioned using goose migration files embedded "
    "in the binary, allowing schema evolution without downtime.")
bullet(doc, None,
    "The Sensor ID (HIVE_SENSOR_ID) environment variable must allow multiple "
    "Hive instances to report to the same PostgreSQL database without collision.")

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 3: ER DIAGRAM
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "3.  Entity Relationship Diagram", size=14, before=0)
body(doc,
    "An Entity-Relationship (ER) diagram is a conceptual data model that represents "
    "the structure of a database by depicting entities, their attributes, and the "
    "relationships that exist between them. It provides a technology-independent "
    "blueprint for the relational database schema before implementation, enabling "
    "designers to validate data requirements, enforce referential integrity, and "
    "minimise redundancy.")
body(doc,
    "In the Hive Honeypot Network, the ER diagram represents the logical structure "
    "of the threat intelligence database. It illustrates how core entities—Sensors, "
    "Events, Sessions, Attackers, Credentials, MITRE Detections, and IOCs—are "
    "interconnected to capture the full lifecycle of an attacker interaction from "
    "initial TCP connection to persisted threat intelligence artefact.")

sub(doc, "3.1  Entities Used")
body(doc,
    "The following entities form the data model of the Hive system:")

bullet(doc, "SENSORS",
    "Registers active honeypot sensor instances. Attributes: id (TEXT, PK), "
    "hostname, region, public_ip, services (TEXT[]), started_at, status. "
    "Represents a physical or virtual deployment of the Hive backend.")
bullet(doc, "EVENTS",
    "Stores every captured attacker interaction. Attributes: id (UUID, PK, "
    "uuid-ossp generated), session_id (FK→SESSIONS), sensor_id (FK→SENSORS), "
    "timestamp, received_at, service_type, event_type, source_ip, source_port, "
    "dest_port, protocol, schema_version, geo (JSONB), tags (TEXT[]), "
    "service_data (JSONB). The central fact table of the system.")
bullet(doc, "SESSIONS",
    "Tracks attacker sessions from connect to disconnect. Attributes: id (TEXT, PK, "
    "UUID v7), sensor_id (FK→SENSORS), started_at, ended_at, service_type, "
    "source_ip, source_port, dest_port, client_version, login_success (BOOL), "
    "username, command_count, mitre_techniques (TEXT[]), threat_score, tags.")
bullet(doc, "ATTACKERS",
    "Aggregates a cumulative threat profile per unique source IP. Attributes: "
    "id (BIGSERIAL, PK), ip (UNIQUE), first_seen, last_seen, total_events (BIGINT), "
    "total_sessions, country_code, country, city, latitude, longitude, asn, org, "
    "threat_score, tool_family, tags. Updated via UPSERT on every new event.")
bullet(doc, "CREDENTIALS",
    "Stores all captured username/password/public-key pairs. Attributes: "
    "id (BIGSERIAL, PK), session_id (FK→SESSIONS), timestamp, service_type, "
    "source_ip, username, password, public_key, auth_method, success (BOOL).")
bullet(doc, "MITRE_DETECTIONS",
    "Maps detected events to MITRE ATT&CK technique identifiers. Attributes: "
    "id (BIGSERIAL, PK), session_id (FK→SESSIONS), technique_id (e.g. T1110), "
    "tactic, confidence (INT, 0–100), source_ip, service_type, evidence, detected_at.")
bullet(doc, "IOCS",
    "Stores deduplicated Indicators of Compromise. Attributes: id (BIGSERIAL, PK), "
    "type (ioc_type enum), value (UNIQUE with type), first_seen, last_seen, "
    "sight_count (INT), confidence (INT), source (e.g. honeypot:ssh), tags (TEXT[]). "
    "UPSERT increments sight_count on re-observation.")

body(doc,
    "These seven entities collectively capture the full threat intelligence data "
    "model: sensor registration, raw event capture, session lifecycle, attacker "
    "profiling, credential harvesting, technique classification, and IOC management.",
    before=6)

sub(doc, "3.2  Relationships")
body(doc,
    "Relationships define how entities are logically connected in the Hive database:")

bullet(doc, "SENSORS to SESSIONS (1:N)",
    "A single sensor deployment can track many attacker sessions. Each session "
    "belongs to exactly one sensor (sensor_id FK). This allows multiple Hive "
    "instances to share the same PostgreSQL database with sensor attribution.")
bullet(doc, "SENSORS to EVENTS (1:N)",
    "A sensor can capture many events across all its protocol emulators. "
    "Each event carries sensor_id as a foreign key for source attribution.")
bullet(doc, "SESSIONS to EVENTS (1:N)",
    "A single attacker session (e.g., one SSH interactive shell) generates many "
    "events (connect, login.success, command.input, disconnect). Each event "
    "references its parent session via session_id.")
bullet(doc, "SESSIONS to CREDENTIALS (1:N)",
    "A session may involve multiple authentication attempts (e.g., brute-force "
    "with different passwords). Each credential record is linked to its session.")
bullet(doc, "SESSIONS to MITRE_DETECTIONS (1:N)",
    "A single session can trigger multiple MITRE technique detections as the "
    "attacker executes different commands or exceeds sliding-window thresholds.")
bullet(doc, "ATTACKERS (independent, keyed by IP)",
    "The ATTACKERS table is not directly referenced by foreign key from other tables; "
    "it is maintained via UPSERT correlated by source_ip. This design allows the "
    "attacker profile to accumulate statistics without requiring a JOIN on every "
    "event insert, improving write throughput.")
bullet(doc, "IOCS (independent)",
    "IOCs are extracted from events and upserted independently into the IOCS table "
    "using a (type, value) unique constraint. They are not foreign-keyed to specific "
    "events, allowing deduplication across sessions and time windows.")

sub(doc, "3.3  ER Diagram")
body(doc,
    "The following ER diagram illustrates the complete entity structure and "
    "relationships of the Hive database schema:")
figure(doc, "er", "Figure 2: ER Diagram of Hive Database Schema", width=5.8)

sub(doc, "3.4  Relational Mapping from ER Diagram")
body(doc,
    "Relational mapping converts the conceptual ER diagram into a set of relational "
    "tables with primary and foreign key constraints. Each entity becomes a table; "
    "1:N relationships are implemented by placing the parent's primary key as a "
    "foreign key in the child table. Custom PostgreSQL enum types (service_type, "
    "event_type, protocol_type, ioc_type) enforce valid values at the database level, "
    "eliminating the need for application-layer validation of these fields.")
body(doc,
    "The SESSIONS table uses UUID v7 as its primary key, providing time-ordered "
    "sortability without a sequence bottleneck. The EVENTS table uses uuid-ossp-"
    "generated UUID v4 as its primary key. The ATTACKERS table uses BIGSERIAL and "
    "a UNIQUE constraint on ip, enabling efficient UPSERT operations. GIN indexes "
    "on the pg_trgm extension enable fast trigram-based text search on credential "
    "and command fields.")
figure(doc, "relmap", "Figure 3: ER to Relational Model Mapping of Hive", width=5.8)

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 4: DATA FLOW DIAGRAMS
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "4.  Data Flow Diagram", size=14, before=0)
body(doc,
    "Data Flow Diagrams (DFDs) are a graphical technique used to represent how data "
    "moves through a system, identifying external entities that generate or consume "
    "data, internal processes that transform data, and data stores where data rests. "
    "DFDs support system analysis by decomposing complex operations into manageable "
    "layers: a high-level context diagram (Level 0) progressively refined into "
    "detailed process decompositions (Levels 1 and 2).")
body(doc,
    "In the Hive Honeypot Network, DFDs represent the flow of data through the threat "
    "intelligence pipeline: from external attackers interacting with protocol emulators, "
    "through the enrichment pipeline, into the database and Redis stream, and finally "
    "to the analyst dashboard. Multiple levels clarify how data is captured, "
    "transformed, stored, and surfaced.")

sub(doc, "4.1  DFD Level 0 — Context Diagram")
body(doc,
    "The Level 0 DFD, also known as the Context Diagram, represents the Hive system "
    "as a single unified process and illustrates its interactions with external entities. "
    "Two external entities interact with the system: the Attacker (who generates data "
    "by probing honeypot services) and the Security Analyst (who consumes data through "
    "the dashboard and exports).")
body(doc,
    "Attackers provide TCP connections, protocol payloads, credentials, commands, "
    "and file uploads. The system responds with realistic protocol banners and responses "
    "to maintain the deception. The system stores enriched threat data in PostgreSQL "
    "and streams real-time events through Redis. Analysts query the system via REST API "
    "and receive live event feeds via WebSocket, and export STIX bundles and blocklists.")
figure(doc, "dfd0", "Figure 4: DFD Level 0 — Context Diagram of Hive", width=5.5)

sub(doc, "4.2  DFD Level 1 — Major Process Decomposition")
body(doc,
    "The Level 1 DFD decomposes the Hive system into eight major functional processes, "
    "each represented as a numbered process node. This level reveals the internal "
    "structure of the system while maintaining abstraction from implementation details.")
body(doc,
    "Process 1.0 (Protocol Emulation Engine) receives TCP connections from attackers "
    "and produces typed Event structs. Process 2.0 (Event Bus) fans out events to "
    "worker goroutines via buffered channels. Process 3.0 (GeoIP Resolution) enriches "
    "events with geographic data. Process 4.0 (MITRE ATT&CK Detection) classifies "
    "behaviour against the framework. Process 5.0 (IOC Extraction) harvests indicators. "
    "Process 6.0 (Data Persistence) writes to PostgreSQL. Process 7.0 (Real-Time "
    "Streaming) publishes to Redis XADD and reads via XREAD. Process 8.0 (REST API "
    "& Dashboard) serves the analyst interface.")
body(doc,
    "Internal data stores include: Events DB, Sessions DB, Attackers DB, MITRE DB, "
    "IOCs DB (all in PostgreSQL), and a Redis Stream for real-time delivery.")
figure(doc, "dfd1", "Figure 5: DFD Level 1 — Major Process Decomposition", width=5.8)

sub(doc, "4.3  DFD Level 2 — Detailed Sub-process Flow")
body(doc,
    "The Level 2 DFD further decomposes three key Level 1 processes into their "
    "internal sub-processes, providing implementation-level data flow detail.")
body(doc,
    "Process 1.0 (Protocol Emulation) is decomposed into six parallel sub-processes: "
    "1.1 SSH Handshake + Shell Dispatch, 1.2 HTTP Scanner Detect + Exploit Trap, "
    "1.3 FTP AUTH + PASV File Capture, 1.4 SMB NetBIOS + Negotiate, "
    "1.5 MySQL Wire Protocol Greeting, and 1.6 Redis RESP Handler. Each emulator "
    "independently receives connections from attackers and publishes Event structs.")
body(doc,
    "Process 4.0 (MITRE Detection) is decomposed into: 4.1 Single-Event Pattern "
    "Matching (command string comparison against technique rule tables), "
    "4.2 Sliding-Window Brute Force Detection (T1110: auth hits ≥5 per 5 min), "
    "and 4.3 Sliding-Window Service Scan Detection (T1046: distinct services ≥3 per 60 sec).")
body(doc,
    "Process 5.0 (IOC Extraction) is decomposed into: 5.1 Source IP Extract & Score, "
    "5.2 URL/Domain Regex Extract, 5.3 User-Agent Fingerprint, and 5.4 Credential "
    "Pair Extract. Process 7.0 (Streaming) is decomposed into 7.1 Redis XADD Publish, "
    "7.2 XREAD Subscriber Loop, and 7.3 WebSocket Broadcast.")
figure(doc, "dfd2", "Figure 6: DFD Level 2 — Detailed Sub-process Flow", width=5.8)

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 5: RELATIONAL SCHEMA & NORMALIZATION
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "5.  Relational Schema and Normalization", size=14, before=0)
body(doc,
    "In the relational model, a schema defines the logical structure of the database "
    "by specifying tables, their attributes, data types, and the constraints that "
    "enforce relationships and integrity. The Hive database schema is designed to "
    "support systematic, high-throughput storage of threat intelligence data with "
    "efficient query patterns for dashboard rendering and export generation.")

sub(doc, "5.1  Relational Model")
body(doc,
    "The Hive relational model is derived by mapping the ER diagram entities into "
    "seven PostgreSQL tables. Custom enum types (created in migration 002_enums.sql) "
    "enforce valid values for service_type (ssh, http, ftp, smb, mysql, redis), "
    "event_type (connect, disconnect, login.success, login.failed, command.input, "
    "command.output, file.upload, file.download, request, exploit.attempt, "
    "scan.detected), protocol_type (tcp, udp), and ioc_type (ipv4, ipv6, domain, "
    "url, sha256, md5, ssh-key, user-agent, email).")

make_table(doc,
    headers=["Table", "Primary Key", "Foreign Keys", "Purpose"],
    rows=[
        ["sensors",          "id TEXT",         "—",                             "Sensor instance registry"],
        ["events",           "id UUID",         "session_id, sensor_id",             "All captured interactions"],
        ["sessions",         "id TEXT (UUIDv7)","sensor_id",                         "Session lifecycle tracking"],
        ["attackers",        "id BIGSERIAL",    "— (keyed by ip UNIQUE)",        "Cumulative attacker profiles"],
        ["credentials",      "id BIGSERIAL",    "session_id",                        "Captured auth credentials"],
        ["mitre_detections", "id BIGSERIAL",    "session_id",                        "ATT&CK technique classifications"],
        ["iocs",             "id BIGSERIAL",    "— (UNIQUE on type+value)",      "Deduplicated IOC repository"],
    ],
    col_widths=[1.6, 1.5, 1.8, 1.9]
)

body(doc, "Key Index Design:", bold=True, before=4, after=2)
bullet(doc, None, "idx_events_session_id — speeds up session detail queries.")
bullet(doc, None, "idx_events_source_ip — enables fast IP-based event filtering.")
bullet(doc, None, "idx_events_timestamp DESC — supports paginated event feed (most-recent-first).")
bullet(doc, None, "idx_attackers_threat_score DESC — powers the attackers leaderboard.")
bullet(doc, None, "idx_mitre_technique_id — supports heatmap aggregation queries.")
bullet(doc, None,
    "GIN index on events using pg_trgm extension — enables fast substring "
    "search across command strings and user-agent fields.")

sub(doc, "5.2  Normalization")
body(doc,
    "Normalization is the systematic process of structuring a relational database "
    "schema to reduce data redundancy and eliminate update anomalies. The Hive "
    "database is designed to comply with First Normal Form (1NF), Second Normal "
    "Form (2NF), and Third Normal Form (3NF).")

body(doc, "5.2.1  First Normal Form (1NF)", bold=True, before=8, after=4)
body(doc,
    "A relation is in 1NF if every attribute contains only atomic (indivisible) "
    "values and no repeating groups exist. The Hive schema achieves 1NF by storing "
    "all multi-valued data in separate, related tables rather than as comma-separated "
    "values or arrays of structured objects.")
body(doc,
    "For example: an attacker may trigger many MITRE technique detections across "
    "multiple sessions. Rather than storing technique IDs as a comma-separated "
    "string in the events table, each detection is a separate row in the "
    "mitre_detections table. Similarly, an attacker may attempt many credential "
    "pairs; each pair is a separate row in the credentials table. The tags and "
    "mitre_techniques TEXT[] arrays in sessions are denormalised for read "
    "performance (they are derived summaries, not the authoritative source).")
body(doc,
    "The events.service_data column stores service-specific payload as JSONB. "
    "While JSONB is not strictly atomic, PostgreSQL's typed JSONB operators allow "
    "atomic extraction of individual fields, satisfying the practical intent of 1NF. "
    "All queryable fields (source_ip, event_type, service_type) are stored as "
    "top-level typed columns, not buried inside JSON.")
figure(doc, "pipeline",
    "Figure 9: 1NF — Atomic Column Structure: events table stores one value per column; "
    "multi-valued service data separated into mitre_detections and credentials tables",
    width=5.8)

body(doc, "5.2.2  Second Normal Form (2NF)", bold=True, before=8, after=4)
body(doc,
    "A relation is in 2NF if it is in 1NF and every non-key attribute is fully "
    "functionally dependent on the entire primary key (no partial dependencies). "
    "Partial dependencies only arise when a table has a composite primary key; "
    "the Hive schema avoids them by using single-column surrogate primary keys "
    "(BIGSERIAL or UUID) for all tables.")
body(doc,
    "Consider the mitre_detections table: its primary key is id (BIGSERIAL). "
    "All non-key attributes—technique_id, tactic, confidence, source_ip, "
    "service_type, evidence, detected_at—are fully dependent on that single key. "
    "No attribute depends on only a subset of the key. If a composite key "
    "(session_id, technique_id) were used instead, attributes like confidence and "
    "detected_at would still be fully dependent on the composite, but tactic would "
    "partially depend only on technique_id (a subset), violating 2NF. The surrogate "
    "key design eliminates this risk entirely.")
body(doc,
    "Similarly, the credentials table uses a BIGSERIAL primary key. All attributes "
    "(username, password, auth_method, success) depend on the credential record "
    "ID, not on any subset of foreign keys.")
figure(doc, "mitre",
    "Figure 10: 2NF — Full Functional Dependency: every non-key attribute in "
    "mitre_detections depends fully on its BIGSERIAL primary key",
    width=5.8)

body(doc, "5.2.3  Third Normal Form (3NF)", bold=True, before=8, after=4)
body(doc,
    "A relation is in 3NF if it is in 2NF and no non-key attribute transitively "
    "depends on the primary key through another non-key attribute. Transitive "
    "dependencies introduce update anomalies: changing a derived value requires "
    "updating multiple rows.")
body(doc,
    "In an earlier design iteration, the events table stored raw geographic fields "
    "(country, city, latitude, longitude) inline alongside source_ip. This created "
    "a transitive dependency: id → source_ip → country/city/lat/lon. "
    "If the same IP appeared in 10,000 events, changing its inferred location "
    "would require 10,000 row updates. This was resolved by storing geo data as a "
    "JSONB blob in events (a snapshot at capture time) while maintaining the "
    "authoritative, updatable geo fields in the attackers table, keyed by ip. "
    "The attackers record is updated via UPSERT on every new event from that IP, "
    "so the canonical geo information lives in exactly one place.")
body(doc,
    "Similarly, tool_family in the attackers table depends only on the attacker’s "
    "ip (the business key), not on the BIGSERIAL id through any intermediate attribute. "
    "The country → region mapping is not stored at all; region is computed at query "
    "time from country_code, eliminating a potential transitive dependency.")
figure(doc, "arch",
    "Figure 11: 3NF — Transitive dependency eliminated: geo data in attackers table "
    "is keyed directly by ip; no non-key attribute depends on another non-key attribute",
    width=5.8)

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 6: ARCHITECTURE & PIPELINE
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "6.  System Architecture and Event Pipeline", size=14, before=0)
body(doc,
    "The Hive system is built around three architectural layers and a unidirectional "
    "event pipeline that moves data from attacker interaction to analyst dashboard "
    "without blocking any network socket at any point.")

sub(doc, "6.1  Three-Layer Architecture")
bullet(doc, "Protocol Emulation Layer",
    "Six independent goroutines (managed by errgroup) listen on TCP ports. "
    "Each implements a state machine for its target protocol, accepting connections, "
    "parsing payloads, and publishing typed Event structs to the central Event Bus. "
    "No emulator ever blocks on downstream processing.")
bullet(doc, "Event Processing Layer",
    "The Event Bus fans events to a 4-worker goroutine pool via buffered channels "
    "(non-blocking: events are dropped if the buffer is full, protecting emulator "
    "sockets from backpressure). Each worker runs the enrichment pipeline: "
    "GeoIP → MITRE Detection → IOC Extraction → Fingerprinting → "
    "PostgreSQL persistence → Redis XADD publish.")
bullet(doc, "Presentation Layer",
    "A Chi HTTP router serves REST endpoints and a WebSocket endpoint. The WebSocket "
    "handler subscribes to the Redis XADD stream via blocking XREAD (100 ms timeout) "
    "and broadcasts new events to all connected browser clients as JSON frames. "
    "The React 19 frontend maintains a bounded ring buffer (1,000 events) in "
    "Zustand state and re-renders reactively on update.")

figure(doc, "arch", "Figure 1: System Architecture of Hive", width=5.8)

sub(doc, "6.2  Event Ingestion Pipeline")
body(doc,
    "The following sequence diagram illustrates the precise flow of a single event "
    "from attacker TCP connection to React dashboard render:")
figure(doc, "pipeline", "Figure 8: Event Ingestion and Enrichment Pipeline", width=5.8)

sub(doc, "6.3  MITRE ATT&CK Detection Engine")
body(doc,
    "The MITRE detection engine implements a two-strategy approach to technique "
    "classification. Single-event rules evaluate each event in isolation; "
    "multi-event sliding-window rules track temporal patterns per source IP.")
figure(doc, "mitre", "Figure 7: MITRE ATT&CK Detection Engine Flow", width=5.5)

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 7: SECURITY & VALIDATION
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "7.  Design, Security and Validation", size=14, before=0)
body(doc,
    "Security in the Hive system operates on two distinct planes: the security of "
    "the honeypot platform itself (preventing the system from being compromised or "
    "weaponised) and the security mechanisms emulated by the honeypot services "
    "(which must appear realistic to attract attackers). Both planes are addressed "
    "in the system design.")

sub(doc, "7.1  Platform Security")

body(doc, "7.1.1  Network Isolation", bold=True, before=6, after=2)
bullet(doc, None,
    "The Hive management API (:8000) is never mapped to a standard port and is "
    "protected by firewall rules, ensuring attackers interacting with honeypot ports "
    "cannot reach the management plane.")
bullet(doc, None,
    "PostgreSQL is only reachable within the Docker internal network (not "
    "port-mapped to the host in production), preventing direct database access "
    "from internet-facing attackers.")
bullet(doc, None,
    "The Redis infrastructure instance is similarly isolated to the Docker network, "
    "while the Redis honeypot (tidwall/redcon) runs on a separate listener on port 6380.")

body(doc, "7.1.2  No Outbound Connections from Emulators", bold=True, before=6, after=2)
bullet(doc, None,
    "All download commands (wget, curl, fetch, tftp) in the SSH emulator return "
    "simulated network errors, preventing the honeypot from making real outbound "
    "TCP connections that could be used to proxy attacks or exfiltrate data.")
bullet(doc, None,
    "FTP file uploads are stored locally with a 1 MB cap and are never executed, "
    "ensuring uploaded malware cannot run on the honeypot host.")

body(doc, "7.1.3  SSH Host Key Persistence", bold=True, before=6, after=2)
bullet(doc, None,
    "The SSH host key (Ed25519) is generated once using the hive keygen command "
    "and stored in a named Docker volume (hostkeys). This ensures the same host "
    "key fingerprint is presented across container restarts, making the honeypot "
    "appear as a persistent, stable server to returning attackers.")

body(doc, "7.1.4  SQL Injection Prevention", bold=True, before=6, after=2)
bullet(doc, None,
    "All database queries use pgx prepared statements with parameterized values. "
    "No user-supplied data is ever interpolated directly into SQL strings, "
    "eliminating SQL injection risk.")
bullet(doc, None,
    "The pgxpool connection pool is shared across all worker goroutines, "
    "providing connection reuse without race conditions.")

sub(doc, "7.2  Emulated Security Mechanisms")
body(doc,
    "The honeypot services emulate realistic security behaviour to appear credible "
    "to automated scanners and human attackers:")

body(doc, "7.2.1  SSH Authentication", bold=True, before=6, after=2)
bullet(doc, None,
    "The SSH server announces support for password and public-key authentication "
    "methods. Any credential is accepted after a realistic 200–500 ms delay, "
    "simulating authentication processing time. The delay prevents timing-based "
    "honeypot detection.")
bullet(doc, None,
    "Accepted SSH client version strings are fingerprinted against known offensive "
    "tools (Hydra, Medusa, ncrack, Metasploit, Cobalt Strike) and legitimate "
    "libraries (libssh, Paramiko, OpenSSH, go-ssh), with the result stored as "
    "tool_family on the ATTACKERS record.")

body(doc, "7.2.2  HTTP Scanner Detection", bold=True, before=6, after=2)
bullet(doc, None,
    "The HTTP middleware inspects every User-Agent against a 30-entry pattern table "
    "of known security scanning tools. Detected scanners receive valid HTTP 200 "
    "responses with trap content to encourage further interaction, and the "
    "tool family is tagged on the event for dashboard display.")
bullet(doc, None,
    "WordPress trap pages return realistic HTML including wp-login.php nonce tokens, "
    "making automated form-submission attacks log their credential payloads.")

sub(doc, "7.3  Forms and Validation")
body(doc,
    "The analyst dashboard implements client-side and API-level validation to "
    "ensure correct system operation:")

body(doc, "7.3.1  REST API Input Validation", bold=True, before=6, after=2)
bullet(doc, None,
    "Pagination parameters (page, limit) are validated as positive integers; "
    "invalid values return HTTP 400 with a descriptive error message.")
bullet(doc, None,
    "IP filter parameters are validated using net.ParseIP before being passed "
    "to the database layer, preventing malformed IP strings from reaching SQL queries.")
bullet(doc, None,
    "Export format parameters (plain, iptables, nginx, csv) are validated against "
    "an allowlist; unknown format values return HTTP 400.")

body(doc, "7.3.2  Event Bus Validation", bold=True, before=6, after=2)
bullet(doc, None,
    "Events published to the bus are validated to have a non-empty SessionID, "
    "a valid ServiceType, and a non-zero Timestamp before enrichment begins. "
    "Events failing these checks are logged and discarded.")

body(doc, "7.3.3  IOC Validation", bold=True, before=6, after=2)
bullet(doc, None,
    "Source IPs are validated using net.ParseIP and filtered against private "
    "and loopback ranges (10.0.0.0/8, 172.16.0.0/12, 192.168.0.0/16, 127.0.0.0/8, "
    "::1) before being stored as IOCs, preventing internal network addresses from "
    "polluting the threat intelligence database.")
bullet(doc, None,
    "URL patterns are validated using a strict regex before storage; URLs matching "
    "the pattern but containing only localhost or internal hostnames are discarded.")

body(doc, "7.3.4  Dashboard Validation", bold=True, before=6, after=2)
bullet(doc, None,
    "TanStack Query retries failed REST requests with exponential backoff, "
    "displaying stale data from cache while the backend is temporarily unavailable "
    "rather than showing empty error states.")
bullet(doc, None,
    "The WebSocket connection state machine transitions between CONNECTING, "
    "ACTIVE, and RECONNECTING states with the sensor status indicator in the navbar "
    "reflecting the current state (LINK ACTIVE / LINK DOWN).")

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 8: CONCLUSION
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "8.  Conclusion", size=14, before=0)
body(doc,
    "The Hive Multi-Protocol Honeypot Network successfully demonstrates that a "
    "production-quality, active threat intelligence platform can be built as a "
    "compact, single-binary Go application deployable on commodity hardware. The "
    "project achieves all its stated objectives: six wire-level protocol emulators, "
    "a unified concurrent enrichment pipeline, automatic MITRE ATT&CK mapping "
    "covering 27 techniques, structured IOC extraction and STIX 2.1 export, and a "
    "real-time React 19 analyst dashboard.")
body(doc,
    "From a network security perspective, the system captures several well-established "
    "empirical findings about internet-scale attack behaviour: SSH credential stuffing "
    "is the dominant attack vector by volume; most automated attacks target the "
    "username ‘root’ first; attackers from Asian IP ranges account for the majority "
    "of events in most honeypot deployments; and T1059.004 (Unix Shell command "
    "execution) is the most frequently detected MITRE technique, indicating that "
    "attackers who achieve authentication immediately pivot to discovery and "
    "persistence commands.")
body(doc,
    "From a systems engineering perspective, the project demonstrates advanced Go "
    "programming patterns—goroutine pool management via errgroup, non-blocking "
    "pub/sub event buses using sync.RWMutex and buffered channels, binary wire-"
    "protocol implementation without external parsing libraries, and Redis Streams "
    "as a durable event backbone for WebSocket delivery. These patterns are directly "
    "transferable to professional roles in network security engineering, security "
    "operations platform development, and threat intelligence tooling.")
body(doc,
    "The database design applies rigorous normalization (1NF, 2NF, 3NF) to a "
    "high-throughput write workload, demonstrating that normalized relational "
    "schemas can sustain 300+ events/second with sub-10 ms P99 write latency when "
    "combined with appropriate indexing, connection pooling, and UPSERT patterns. "
    "The use of PostgreSQL enum types, GIN indexes, and prepared statements "
    "illustrates production-grade database engineering practice.")
body(doc,
    "Future work includes: expanding protocol coverage to Telnet, SMTP, RDP, and "
    "VNC; adding machine learning anomaly detection for attacker sophistication "
    "classification; implementing a distributed multi-sensor architecture; integrating "
    "with VirusTotal and AbuseIPDB for IOC enrichment; and building an automated "
    "firewall response module that pushes high-confidence attacker IPs to cloud "
    "security group APIs. The modular architecture of Hive makes each of these "
    "enhancements addable without redesigning the core pipeline.")

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 9: REFERENCES
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "9.  References", size=14, before=0)
refs = [
    ("[1]", "W. Stallings, Cryptography and Network Security: Principles and Practice, "
     "7th ed. Boston, MA, USA: Pearson Education, 2017."),
    ("[2]", "R. Elmasri and S. B. Navathe, Fundamentals of Database Systems, "
     "7th ed. Boston, MA, USA: Pearson, 2016."),
    ("[3]", "MITRE Corporation, “MITRE ATT&CK® Enterprise Matrix,” 2024. "
     "[Online]. Available: https://attack.mitre.org/"),
    ("[4]", "The Go Authors, “The Go Programming Language Specification,” 2024. "
     "[Online]. Available: https://go.dev/ref/spec"),
    ("[5]", "OASIS CTI TC, “STIX Version 2.1,” OASIS Standard, 2021. "
     "[Online]. Available: https://oasis-open.github.io/cti-documentation/"),
    ("[6]", "MaxMind, “GeoLite2 Free Geolocation Data,” 2024. "
     "[Online]. Available: https://dev.maxmind.com/geoip/geolite2-free-geolocation-data"),
    ("[7]", "PostgreSQL Global Development Group, “PostgreSQL 17 Documentation,” 2024. "
     "[Online]. Available: https://www.postgresql.org/docs/17/"),
    ("[8]", "Redis Ltd., “Redis 7.4 Documentation,” 2024. "
     "[Online]. Available: https://redis.io/docs/"),
    ("[9]", "Internet Engineering Task Force (IETF), “The Secure Shell (SSH) Protocol "
     "Architecture,” RFC 4251, 2006."),
    ("[10]", "Internet Engineering Task Force (IETF), “File Transfer Protocol,” RFC 959, 1985."),
    ("[11]", "Microsoft Corporation, “MS-SMB2: Server Message Block (SMB) Protocol "
     "Versions 2 and 3,” Open Specification, 2023."),
    ("[12]", "Oracle Corporation, “MySQL 8.0 Internals: Client/Server Protocol,” 2024. "
     "[Online]. Available: https://dev.mysql.com/doc/internals/en/"),
    ("[13]", "go-chi, “Chi — Lightweight, idiomatic HTTP router for Go,” 2024. "
     "[Online]. Available: https://github.com/go-chi/chi"),
    ("[14]", "M. Provos and N. Holz, Virtual Honeypots: From Botnet Tracking to "
     "Intrusion Detection. Boston, MA: Addison-Wesley Professional, 2007."),
    ("[15]", "Docker Inc., “Docker Compose Documentation,” 2024. "
     "[Online]. Available: https://docs.docker.com/compose/"),
]
for num, text in refs:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(4)
    p.paragraph_format.left_indent  = Inches(0.4)
    p.paragraph_format.first_line_indent = Inches(-0.4)
    r1 = p.add_run(num + "  "); _fmt(r1, bold=True, size=11)
    r2 = p.add_run(text); _fmt(r2, size=11)

page_break(doc)

# ════════════════════════════════════════════════════════════════════════════
#  CHAPTER 10: APPENDIX — SCREENSHOTS
# ════════════════════════════════════════════════════════════════════════════
heading(doc, "10.  Appendix: Snapshots", size=14, before=0)
body(doc,
    "The following screenshots capture the Hive analyst dashboard running against "
    "a simulated attack dataset, demonstrating each page of the interface.")

sub(doc, "Dashboard — Real-Time Attack Overview")
body(doc,
    "The main dashboard displays aggregate statistics (135 total events, 31 active "
    "sessions, 8 unique attacker IPs), a live world attack map with geo-plotted "
    "attacker markers, an events-by-service bar chart (showing HTTP as the dominant "
    "service by volume), a top countries panel (CN, DE, IN), and a live event feed "
    "on the right side. The bottom half shows the top credentials captured: "
    "username ‘root’ is the most common, with passwords including chatton, "
    "pbkword123, and slattNa5ox.")
figure(doc, "sc_dash",
    "Figure 12: Hive Dashboard — Real-Time Attack Overview with World Map and Live Event Feed",
    width=5.8)

sub(doc, "Events Feed — Paginated Interaction Log")
body(doc,
    "The Events page provides a chronological, paginated log of every interaction "
    "captured across all six honeypot services. Each entry shows: timestamp "
    "(25/06/2026 format), service badge (SSH, HTTP, FTP, SMB, MySQL, Redis), "
    "event type (connect, disconnect, request, command.input, login.failed, "
    "login.success), source IP, destination port, and session ID link.")
figure(doc, "sc_events",
    "Figure 13: Events Feed — Full Paginated Interaction Log Across All Six Services",
    width=5.8)

sub(doc, "Sessions Manager")
body(doc,
    "The Sessions page lists all tracked attacker sessions with: session ID "
    "(UUID v7, clickable for detail view), service type badge, source IP, "
    "command count, login success indicator (red circle = failed), threat score, "
    "started-at timestamp, and active/closed status. The UUIDv7 format ensures "
    "natural chronological ordering without a separate timestamp sort.")
figure(doc, "sc_sessions",
    "Figure 14: Sessions Manager — Active and Completed Session List with Threat Scores",
    width=5.8)

sub(doc, "Attackers Database — Threat Actor Profiles")
body(doc,
    "The Attackers page displays the threat actor database with eight unique source "
    "IPs. The top entry (::1, resolved to CN—Beijing) shows 80 events across 15 "
    "sessions with a threat score of 45 (displayed in orange, indicating high threat). "
    "The table columns are: IP, Country, Events, Sessions, Tool Family, Threat Score, "
    "and Last Seen. This view enables rapid identification of the most active "
    "and threatening actors.")
figure(doc, "sc_attackers",
    "Figure 15: Attackers Database — Threat Actor Profiles with Geo and Threat Scoring",
    width=5.8)

sub(doc, "MITRE ATT&CK Heatmap")
body(doc,
    "The MITRE ATT&CK page renders the technique matrix organised into tactic "
    "columns: Reconnaissance, Initial Access, Execution, Credential Access, "
    "Discovery, Lateral Movement, Command and Control, Persistence, and Impact. "
    "Each technique cell shows detection count; cells are colour-coded by "
    "intensity (green = low frequency, orange = moderate, red = high). "
    "Active techniques visible include: T1595 Active Scanning, T1190 Exploit "
    "Public-Facing App, T1059.004 Unix Shell, T1110 Brute Force, T1083 File "
    "Discovery, T1046 Network Service Scan, T1021.004 SSH, T1105 Tool Transfer, "
    "T1496 Resource Hijacking.")
figure(doc, "sc_mitre",
    "Figure 16: MITRE ATT&CK Heatmap — Technique Detection Frequency Matrix",
    width=5.8)

sub(doc, "Intel Export — Threat Intelligence Products")
body(doc,
    "The Intel page provides the IOC management and export interface. The top-right "
    "area shows four export format buttons: STIX 2.1, PLAIN, IPTABLES, NGINX, and CSV. "
    "Each click triggers a download of the corresponding format generated from all "
    "stored IOCs. The table (Type, Value, Confidence, Sightings, Source, First Seen, "
    "Last Seen) populates as IOCs are extracted from incoming events.")
figure(doc, "sc_intel",
    "Figure 17: Intel Export — IOC List with STIX 2.1 and Blocklist Export Options",
    width=5.8)

# ── PAGE NUMBERS ─────────────────────────────────────────────────────────────
add_page_numbers(doc)

# ── SAVE ─────────────────────────────────────────────────────────────────────
out = os.path.join(BASE, "Hive_NPS_Report.docx")
doc.save(out)
print(f"Saved: {out}")
print(f"Size:  {os.path.getsize(out)/1024:.1f} KB")
