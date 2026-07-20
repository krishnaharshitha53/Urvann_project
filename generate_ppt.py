from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
import copy

# ── Colour palette ──────────────────────────────────────────────────────────
DARK_BLUE   = RGBColor(0x1A, 0x37, 0x6C)   # deep navy
MID_BLUE    = RGBColor(0x27, 0x5E, 0xA8)   # primary blue
ACCENT_GOLD = RGBColor(0xF5, 0xA6, 0x23)   # gold accent
LIGHT_GREY  = RGBColor(0xF2, 0xF4, 0xF8)   # slide background
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
TEXT_DARK   = RGBColor(0x1C, 0x1C, 0x2E)
TEXT_MID    = RGBColor(0x3A, 0x3A, 0x5C)
ACCENT_LINE = RGBColor(0xF5, 0xA6, 0x23)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]   # completely blank layout


# ── Low-level helpers ────────────────────────────────────────────────────────

def bg(slide, color=LIGHT_GREY):
    """Fill slide background with a solid colour."""
    from pptx.util import Inches
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def rect(slide, l, t, w, h, fill_color, alpha=None):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(l), Inches(t), Inches(w), Inches(h)
    )
    shape.line.fill.background()
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    return shape

def add_text_box(slide, text, l, t, w, h,
                 font_size=18, bold=False, color=TEXT_DARK,
                 align=PP_ALIGN.LEFT, italic=False, wrap=True):
    txBox = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox

def add_bullet_box(slide, title, bullets, l, t, w, h,
                   title_size=15, bullet_size=13,
                   title_color=DARK_BLUE, bullet_color=TEXT_MID,
                   box_fill=WHITE, show_box=True):
    """Box with a bold title and bulleted body."""
    if show_box:
        s = rect(slide, l, t, w, h, box_fill)
        s.line.color.rgb = RGBColor(0xCC, 0xCC, 0xDD)

    txBox = slide.shapes.add_textbox(
        Inches(l + 0.15), Inches(t + 0.1),
        Inches(w - 0.3), Inches(h - 0.2)
    )
    tf = txBox.text_frame
    tf.word_wrap = True

    # Title paragraph
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = title
    run.font.size = Pt(title_size)
    run.font.bold = True
    run.font.color.rgb = title_color

    for b in bullets:
        p2 = tf.add_paragraph()
        p2.space_before = Pt(3)
        run2 = p2.add_run()
        run2.text = "• " + b
        run2.font.size = Pt(bullet_size)
        run2.font.color.rgb = bullet_color


def slide_header(slide, title, subtitle=None):
    """Dark blue header bar at top of content slides."""
    rect(slide, 0, 0, 13.33, 1.1, DARK_BLUE)
    # gold accent stripe
    rect(slide, 0, 1.0, 13.33, 0.07, ACCENT_GOLD)

    add_text_box(slide, title,
                 0.35, 0.1, 10, 0.75,
                 font_size=28, bold=True, color=WHITE)
    if subtitle:
        add_text_box(slide, subtitle,
                     0.35, 0.72, 10, 0.35,
                     font_size=14, color=RGBColor(0xCC, 0xDD, 0xFF), italic=True)

def footer(slide, text="Opelion Global Automation — Industrial Internship | IIIT Surat | 2026"):
    rect(slide, 0, 7.2, 13.33, 0.3, DARK_BLUE)
    add_text_box(slide, text,
                 0.3, 7.21, 12, 0.28,
                 font_size=9, color=RGBColor(0xCC, 0xDD, 0xFF), align=PP_ALIGN.CENTER)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 1 — TITLE
# ════════════════════════════════════════════════════════════════════════════
s1 = prs.slides.add_slide(BLANK)
bg(s1, DARK_BLUE)

# Large gold stripe at top
rect(s1, 0, 0, 13.33, 0.18, ACCENT_GOLD)

# Central content box
rect(s1, 1.2, 1.3, 10.9, 4.7, MID_BLUE)

add_text_box(s1,
    "Design and Implementation of an\nAutomated Lead Management CRM",
    1.4, 1.5, 10.5, 2.0,
    font_size=30, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

rect(s1, 3.5, 3.35, 6.3, 0.06, ACCENT_GOLD)

add_text_box(s1, "Industrial Internship Report",
             1.4, 3.5, 10.5, 0.5,
             font_size=17, italic=True, color=RGBColor(0xCC, 0xDD, 0xFF), align=PP_ALIGN.CENTER)

add_text_box(s1, "Mood Krishna Harshitha  |  Roll No.: UI22CS49",
             1.4, 4.05, 10.5, 0.45,
             font_size=14, color=WHITE, align=PP_ALIGN.CENTER)

add_text_box(s1,
    "Department of Computer Science Engineering\nIndian Institute of Information Technology, Surat",
    1.4, 4.55, 10.5, 0.65,
    font_size=13, color=RGBColor(0xCC, 0xDD, 0xFF), align=PP_ALIGN.CENTER)

add_text_box(s1,
    "Internship at  Opelion Global Private Limited  |  Jan 2026 – Jul 2026",
    1.4, 5.3, 10.5, 0.4,
    font_size=13, color=ACCENT_GOLD, align=PP_ALIGN.CENTER, bold=True)

add_text_box(s1, "Guided by: Dr. Ritesh Kumar",
             1.4, 5.75, 10.5, 0.35,
             font_size=12, color=RGBColor(0xBB, 0xCC, 0xEE), align=PP_ALIGN.CENTER)

rect(s1, 0, 7.2, 13.33, 0.3, RGBColor(0x0F, 0x20, 0x45))
add_text_box(s1, "July 2026",
             0, 7.22, 13.33, 0.28,
             font_size=9, color=RGBColor(0x99, 0xAA, 0xCC), align=PP_ALIGN.CENTER)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 2 — AGENDA
# ════════════════════════════════════════════════════════════════════════════
s2 = prs.slides.add_slide(BLANK)
bg(s2)
slide_header(s2, "Presentation Agenda")
footer(s2)

agenda = [
    ("01", "About Opelion Global & Business Context"),
    ("02", "Problem Statement"),
    ("03", "Internship Objectives"),
    ("04", "Tools & Technologies"),
    ("05", "System Architecture"),
    ("06", "Platform Evolution"),
    ("07", "Lead Management Module"),
    ("08", "Follow-up Automation & Email Outreach"),
    ("09", "Excel Backup, Territory Management & Dashboard"),
    ("10", "Gmail Migration Center — Architecture"),
    ("11", "Gmail Migration Center — Seven-Step Pipeline"),
    ("12", "Gmail API & SMTP Integration"),
    ("13", "Testing Strategy & Defect Management"),
    ("14", "Results & Key Metrics"),
    ("15", "Learning Outcomes"),
    ("16", "Conclusion & Future Scope"),
]

col_items = [agenda[:8], agenda[8:]]
for ci, col in enumerate(col_items):
    xl = 0.4 + ci * 6.55
    for ri, (num, text) in enumerate(col):
        yt = 1.35 + ri * 0.71
        rect(s2, xl, yt, 0.55, 0.52, MID_BLUE)
        add_text_box(s2, num, xl + 0.03, yt + 0.06, 0.5, 0.4,
                     font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_text_box(s2, text, xl + 0.65, yt + 0.1, 5.7, 0.42,
                     font_size=13, color=TEXT_DARK)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 3 — ABOUT OPELION GLOBAL
# ════════════════════════════════════════════════════════════════════════════
s3 = prs.slides.add_slide(BLANK)
bg(s3)
slide_header(s3, "About Opelion Global Private Limited",
             "Business Context & Industry Domain")
footer(s3)

add_bullet_box(s3, "Organisation Overview",
    ["Agro-product export company based in Surat, Gujarat",
     "Products: Quinoa, Chia Seeds, Foxnut, Chickpeas, Rice, Pulses, Dehydrated Vegetables",
     "Operates in B2B export sales targeting international importer companies",
     "Sales function relies on multi-country outreach, consistent follow-up, and documented communication"],
    0.4, 1.3, 7.8, 2.2)

add_bullet_box(s3, "Prior Manual Workflow",
    ["Lead data scattered across multiple Excel spreadsheets",
     "Email outreach via Gmail sent folder — no CRM link",
     "Follow-up reminders managed through personal calendars",
     "No structured audit trail or duplicate-detection mechanism"],
    0.4, 3.65, 7.8, 2.15)

# Right side — comparison table-style
rect(s3, 8.55, 1.3, 4.45, 4.5, WHITE)

add_text_box(s3, "Workflow Comparison", 8.65, 1.35, 4.2, 0.4,
             font_size=14, bold=True, color=DARK_BLUE)

rows = [
    ("Aspect", "Manual", "New CRM"),
    ("Lead Storage", "Excel files", "SQLite DB"),
    ("Follow-ups", "Calendar notes", "Auto-scheduler"),
    ("Email", "Manual send", "SMTP + templates"),
    ("History", "No link", "Full threading"),
    ("Duplicates", "None", "Auto-detect"),
    ("Data Recovery", "Not possible", "Gmail Migration"),
]
for ri, (a, b, c) in enumerate(rows):
    yt = 1.75 + ri * 0.44
    bg_c = RGBColor(0xE8, 0xEF, 0xFC) if ri % 2 == 0 else WHITE
    if ri == 0:
        bg_c = DARK_BLUE
    rect(s3, 8.55, yt, 4.45, 0.44, bg_c)
    fcol = WHITE if ri == 0 else TEXT_DARK
    add_text_box(s3, a, 8.6, yt + 0.07, 1.3, 0.35, font_size=10, bold=(ri==0), color=fcol)
    add_text_box(s3, b, 9.9, yt + 0.07, 1.35, 0.35, font_size=10, color=fcol)
    add_text_box(s3, c, 11.25, yt + 0.07, 1.7, 0.35, font_size=10, bold=(ri==0), color=ACCENT_GOLD if ri==0 else RGBColor(0x18, 0x70, 0x30))


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 4 — PROBLEM STATEMENT
# ════════════════════════════════════════════════════════════════════════════
s4 = prs.slides.add_slide(BLANK)
bg(s4)
slide_header(s4, "Problem Statement",
             "Six Core Challenges in the Prior Workflow")
footer(s4)

problems = [
    ("Missed Follow-ups", "No systematic reminder system; leads went cold without scheduled next actions."),
    ("Fragmented Data", "Lead info in Excel, emails in Gmail, notes in calendars — no single source of truth."),
    ("No Email Automation", "Every outreach email composed and sent manually; no templates or bulk-send."),
    ("Lost Conversation History", "Years of Gmail outreach had no structured CRM representation."),
    ("No Territory Visibility", "Leads could not be filtered by country, continent, or product interest."),
    ("No Audit Trail", "No record of send failures, duplicate sends, or delivery status."),
]

for i, (title, desc) in enumerate(problems):
    col = i % 3
    row = i // 3
    xl = 0.35 + col * 4.3
    yt = 1.4  + row * 2.7

    rect(s4, xl, yt, 4.05, 2.4, WHITE)
    rect(s4, xl, yt, 4.05, 0.45, MID_BLUE)
    add_text_box(s4, f"{i+1:02d}.  {title}",
                 xl + 0.1, yt + 0.08, 3.8, 0.35,
                 font_size=13, bold=True, color=WHITE)
    add_text_box(s4, desc,
                 xl + 0.1, yt + 0.55, 3.8, 1.7,
                 font_size=12, color=TEXT_MID)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 5 — INTERNSHIP OBJECTIVES
# ════════════════════════════════════════════════════════════════════════════
s5 = prs.slides.add_slide(BLANK)
bg(s5)
slide_header(s5, "Internship Objectives",
             "Opelion Global Private Limited  |  Jan – Jul 2026")
footer(s5)

objectives = [
    ("Core CRM Development",
     "Developed the Lead Management module, automated five-day follow-up scheduler, "
     "daily action dashboard, and RESTful JSON APIs for leads and follow-ups."),
    ("Email Outreach Automation",
     "Implemented SMTP-based communication with product-specific templates, "
     "RFC-compliant conversation threading, retry logic, and duplicate-send prevention."),
    ("Data Reliability",
     "Developed atomic Excel backup and monthly archival module, "
     "territory parsing, and structured filtering by continent, country, region, and product."),
    ("Gmail Migration Center",
     "Designed and implemented the seven-step migration wizard to analyze Gmail history, "
     "import master Excel data, match conversations, preview CRM records, and migrate verified data."),
]

for i, (ttl, desc) in enumerate(objectives):
    yt = 1.35 + i * 1.45
    rect(s5, 0.35, yt, 0.55, 1.25, MID_BLUE)
    add_text_box(s5, str(i+1), 0.35, yt + 0.35, 0.55, 0.55,
                 font_size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s5, 1.0, yt, 11.95, 1.25, WHITE)
    add_text_box(s5, ttl, 1.15, yt + 0.08, 11.6, 0.38,
                 font_size=14, bold=True, color=DARK_BLUE)
    add_text_box(s5, desc, 1.15, yt + 0.5, 11.6, 0.7,
                 font_size=12, color=TEXT_MID)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 6 — TOOLS & TECHNOLOGIES
# ════════════════════════════════════════════════════════════════════════════
s6 = prs.slides.add_slide(BLANK)
bg(s6)
slide_header(s6, "Tools and Technologies")
footer(s6)

tech_groups = [
    ("Backend", ["Python 3", "Flask", "Flask-SQLAlchemy", "APScheduler", "openpyxl", "cryptography"]),
    ("Database", ["SQLite (WAL mode)", "Flask-SQLAlchemy ORM", "migrate.py (schema migrations)"]),
    ("Integration", ["Gmail API (OAuth 2.0)", "SMTP (TLS / SSL)", "google-auth-oauthlib"]),
    ("Frontend", ["Bootstrap 5", "Jinja2 templating", "Responsive UI design"]),
    ("Dev Tools", ["Cursor IDE", "VS Code", "Git", "SQLite Browser", "Postman", "Google Cloud Console"]),
]

for i, (grp, items) in enumerate(tech_groups):
    col = i % 3
    row = i // 3
    xl = 0.35 + col * 4.3
    yt = 1.35 + row * 2.7

    rect(s6, xl, yt, 4.05, 2.55, WHITE)
    rect(s6, xl, yt, 4.05, 0.42, DARK_BLUE)
    add_text_box(s6, grp, xl + 0.12, yt + 0.08, 3.8, 0.3,
                 font_size=13, bold=True, color=WHITE)
    for j, item in enumerate(items):
        add_text_box(s6, "▸  " + item,
                     xl + 0.12, yt + 0.5 + j * 0.36, 3.8, 0.34,
                     font_size=12, color=TEXT_MID)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 7 — SYSTEM ARCHITECTURE
# ════════════════════════════════════════════════════════════════════════════
s7 = prs.slides.add_slide(BLANK)
bg(s7)
slide_header(s7, "System Architecture",
             "High-Level Architecture of the Opelion Global Automation Platform")
footer(s7)

# Draw architecture boxes
arch_nodes = [
    # (label, x, y, w, h, fill)
    ("Flask Web UI\n(Dashboard, Lead CRUD,\nEmail Settings)", 0.4, 1.4, 3.5, 1.3, MID_BLUE),
    ("APScheduler\n(9 AM daily job)", 9.0, 1.4, 3.5, 1.3, DARK_BLUE),
    ("Core CRM Engine\n(app.py, utils.py,\nterritory_service.py)", 0.4, 3.3, 3.5, 1.3, MID_BLUE),
    ("gmail_migration/\n(57 modules)", 4.7, 3.3, 3.5, 1.3, RGBColor(0x2E, 0x7D, 0x32)),
    ("leads.db\n(SQLite, WAL mode)", 0.4, 5.2, 3.5, 1.3, RGBColor(0x5C, 0x35, 0x97)),
    ("leads_master.xlsx\n+ Archive/", 4.7, 5.2, 3.5, 1.3, RGBColor(0x9E, 0x5E, 0x00)),
    ("Gmail API\n(OAuth2, read-only)", 9.0, 3.3, 3.5, 1.3, RGBColor(0xB7, 0x1C, 0x1C)),
    ("SMTP Server", 9.0, 5.2, 3.5, 1.3, RGBColor(0x00, 0x60, 0x64)),
]

for lbl, xl, yt, w, h, fill in arch_nodes:
    rect(s7, xl, yt, w, h, fill)
    add_text_box(s7, lbl, xl + 0.1, yt + 0.15, w - 0.2, h - 0.3,
                 font_size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Arrows (simple horizontal/vertical lines represented as thin rects)
arrows = [
    # Flask UI → APScheduler (top row right)
    (3.9, 1.95, 5.1, 0.07),
    # Flask UI → Core CRM Engine (downward)
    (2.1, 2.7, 0.07, 0.6),
    # Core CRM Engine → leads.db (downward)
    (2.1, 4.6, 0.07, 0.6),
    # Core CRM Engine → gmail_migration (right)
    (3.9, 3.88, 0.8, 0.07),
    # gmail_migration → leads_master (downward)
    (6.4, 4.6, 0.07, 0.6),
    # gmail_migration → Gmail API (right)
    (8.2, 3.88, 0.8, 0.07),
    # Core CRM → SMTP
    (3.9, 5.82, 5.1, 0.07),
]
for al, at, aw, ah in arrows:
    rect(s7, al, at, aw, ah, ACCENT_GOLD)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 8 — PLATFORM EVOLUTION
# ════════════════════════════════════════════════════════════════════════════
s8 = prs.slides.add_slide(BLANK)
bg(s8)
slide_header(s8, "Platform Evolution",
             "From a Simple Lead Tracker to a Production-Grade CRM")
footer(s8)

stages = [
    ("Phase 1", "Lead Tracker", "Centralized lead storage, CRUD operations, duplicate detection"),
    ("Phase 2", "Follow-up Automation", "5-day recurring scheduler, daily action list, monthly archival"),
    ("Phase 3", "Email Outreach", "SMTP integration, product templates, RFC threading, bulk send"),
    ("Phase 4", "Excel Backup & Territory", "Atomic live backup, monthly archive, geo-based filtering"),
    ("Phase 5", "Gmail Migration Center", "7-step OAuth2 pipeline reconstructing historical outreach"),
]

timeline_y = 3.3
rect(s8, 0.4, timeline_y + 0.55, 12.5, 0.06, ACCENT_GOLD)  # timeline bar

for i, (phase, title, desc) in enumerate(stages):
    xl = 0.4 + i * 2.5
    # dot
    rect(s8, xl + 0.9, timeline_y + 0.35, 0.45, 0.45, MID_BLUE)
    add_text_box(s8, str(i+1), xl + 0.9, timeline_y + 0.37, 0.45, 0.38,
                 font_size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    add_text_box(s8, phase, xl, timeline_y - 0.28, 2.3, 0.3,
                 font_size=10, color=ACCENT_GOLD, bold=True, align=PP_ALIGN.CENTER)
    add_text_box(s8, title, xl, timeline_y + 0.05, 2.3, 0.38,
                 font_size=12, bold=True, color=DARK_BLUE, align=PP_ALIGN.CENTER)

    rect(s8, xl + 0.05, timeline_y + 1.05, 2.2, 2.5, WHITE)
    add_text_box(s8, desc, xl + 0.12, timeline_y + 1.15, 2.0, 2.2,
                 font_size=11, color=TEXT_MID)

add_text_box(s8,
    "Each phase was implemented, tested, and validated before progressing to the next.",
    0.4, 1.35, 12.5, 0.45,
    font_size=13, italic=True, color=DARK_BLUE, align=PP_ALIGN.CENTER)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 9 — LEAD MANAGEMENT MODULE
# ════════════════════════════════════════════════════════════════════════════
s9 = prs.slides.add_slide(BLANK)
bg(s9)
slide_header(s9, "Lead Management Module",
             "Core Foundation of the CRM Platform")
footer(s9)

add_bullet_box(s9, "Module Overview",
    ["Centralized management of importer leads across the full sales lifecycle",
     "Supports Create, Read, Update, Delete (CRUD) operations on lead records",
     "Each lead stores: company info, contact details, sales data, email tracking, migration provenance",
     "Implemented in app.py using Flask, Flask-SQLAlchemy, and SQLite"],
    0.35, 1.35, 6.3, 2.35)

add_bullet_box(s9, "Lead Status Lifecycle",
    ["New — Lead first added to the CRM",
     "Emailed — First outreach email sent",
     "Interested — Buyer replies or shows interest",
     "Closed — Deal finalized; follow-up stops"],
    0.35, 3.8, 6.3, 2.3)

add_bullet_box(s9, "Duplicate Detection",
    ["Checks normalized company name, website domain, and contact email",
     "Displays warning with 'Continue Anyway' / 'Cancel' options",
     "Preserves operational flexibility while reducing data quality issues"],
    6.9, 1.35, 6.1, 1.9)

# Lead lifecycle diagram (simplified)
rect(s9, 6.9, 3.45, 6.1, 2.65, WHITE)
add_text_box(s9, "Lead Lifecycle Flow", 7.0, 3.52, 5.8, 0.38,
             font_size=13, bold=True, color=DARK_BLUE)
statuses = ["New", "Emailed", "Interested", "Closed"]
colors_s = [RGBColor(0x17,0x7B,0xCC), RGBColor(0xF5,0xA6,0x23), RGBColor(0x27,0xAE,0x60), RGBColor(0x8E,0x44,0xAD)]
for si, (st, sc) in enumerate(zip(statuses, colors_s)):
    xl2 = 7.1 + si * 1.45
    rect(s9, xl2, 4.05, 1.2, 0.55, sc)
    add_text_box(s9, st, xl2, 4.1, 1.2, 0.45,
                 font_size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    if si < 3:
        add_text_box(s9, "→", xl2 + 1.2, 4.18, 0.25, 0.3,
                     font_size=14, bold=True, color=DARK_BLUE, align=PP_ALIGN.CENTER)

add_text_box(s9, "5-day recurring follow-up active for New → Interested",
             7.1, 4.75, 5.8, 0.35, font_size=10, italic=True, color=TEXT_MID)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 10 — FOLLOW-UP AUTOMATION & EMAIL OUTREACH
# ════════════════════════════════════════════════════════════════════════════
s10 = prs.slides.add_slide(BLANK)
bg(s10)
slide_header(s10, "Follow-up Automation & Email Outreach",
             "Eliminating Missed Follow-ups and Manual Email Composition")
footer(s10)

add_bullet_box(s10, "Follow-up Automation (APScheduler)",
    ["Follow-up task auto-created 5 days after lead creation",
     "On completion, next follow-up scheduled 5 days later — recurring until Closed",
     "Daily job at 9:00 AM populates the Dashboard Action List",
     "Monthly job on 1st of month at 9:05 AM generates permanent Excel archive"],
    0.35, 1.35, 6.25, 2.65)

add_bullet_box(s10, "Email Outreach Module",
    ["Product-specific templates for 9 commodities (Quinoa, Chia, Foxnut, Chickpeas, Rice, Pulses, Beans, Lentils, Grains)",
     "Placeholders: {salutation}, {company_name} — auto-selected by priority order",
     "Individual send ('Send 1st Email', 'Send Followup') and bulk send operations",
     "Confirmation dialogs preview recipients before bulk execution",
     "RFC-compliant threading: Message-ID, In-Reply-To, References headers",
     "3-attempt SMTP retry with backoff; 3-minute duplicate-send prevention window"],
    0.35, 4.15, 6.25, 2.85)

add_bullet_box(s10, "Email Audit Logging",
    ["Every send attempt recorded in EmailLog model",
     "Fields captured: email type, subject, recipient, SMTP response, status, failure reason, Gmail thread ID",
     "Full audit trail for all outbound communication"],
    6.75, 1.35, 6.25, 1.95)

add_bullet_box(s10, "SMTP Configuration",
    ["Configurable: host, port, TLS/SSL, username, sender identity",
     "Password encrypted at rest using cryptography library",
     "Built-in test email to verify settings before live use"],
    6.75, 3.45, 6.25, 1.8)

add_bullet_box(s10, "Non-Functional Guarantees",
    ["NFR-3: 3-attempt retry with exponential backoff",
     "NFR-5: Duplicate send prevention — 3-minute window + count checks",
     "NFR-2: Encrypted SMTP credentials stored at rest"],
    6.75, 5.4, 6.25, 1.6)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 11 — EXCEL BACKUP, TERRITORY MANAGEMENT & DASHBOARD
# ════════════════════════════════════════════════════════════════════════════
s11 = prs.slides.add_slide(BLANK)
bg(s11)
slide_header(s11, "Excel Backup, Territory Management & Dashboard",
             "Data Reliability, Geo-Filtering, and the Central Workspace")
footer(s11)

add_bullet_box(s11, "Excel Backup & Archival Module",
    ["Live workbook (leads_master.xlsx) updated on every lead change and email activity",
     "Atomic write strategy: data written to temp file before replacing original (prevents corruption)",
     "One-click Excel export from the dashboard",
     "Monthly archival: permanent snapshot on 1st of each month — never overwritten"],
    0.35, 1.35, 6.25, 2.5)

add_bullet_box(s11, "Territory Management Module",
    ["Free-text country/region entries automatically parsed and mapped to structured values",
     "Implemented in territory_service.py",
     "Extracted: country, region, continent stored in dedicated DB fields",
     "Enables filtering by continent, country, region, product, contact status, buyer reply, interaction dates"],
    0.35, 4.0, 6.25, 2.55)

add_bullet_box(s11, "Dashboard Module",
    ["Central workspace consolidating all daily sales operations",
     "Summary statistics: Total, New, Emailed, Interested, Closed, Follow-ups Due, Contacted",
     "Daily Action List — due follow-ups populated each morning at 9 AM",
     "Searchable & filterable lead table with territory filters",
     "Bulk email controls, Gmail Migration status, one-click Excel export",
     "Eliminates need to cross-reference spreadsheets, Gmail, and calendar reminders"],
    6.75, 1.35, 6.25, 5.2)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 12 — GMAIL MIGRATION CENTER — OVERVIEW
# ════════════════════════════════════════════════════════════════════════════
s12 = prs.slides.add_slide(BLANK)
bg(s12)
slide_header(s12, "Gmail Migration Center — Overview",
             "Reconstructing Years of Historical Outreach into the CRM")
footer(s12)

add_text_box(s12,
    "The Gmail Migration Center is the platform's most significant enhancement — "
    "a seven-step guided pipeline capable of importing historical outreach from Gmail and a master Excel database.",
    0.4, 1.35, 12.5, 0.65, font_size=13, italic=True, color=DARK_BLUE)

add_bullet_box(s12, "Motivation",
    ["Prior system: single aggregated record per recipient in the Gmail Sent folder",
     "Unable to distinguish initial outreach, follow-ups, and buyer replies",
     "No structured way to reconstruct complete communication histories",
     "Designed to retrieve full Gmail conversations, classify every message, validate data, and import only verified records"],
    0.4, 2.1, 6.1, 2.65)

add_bullet_box(s12, "Scale & Scope",
    ["Implemented across 57 Python modules and 40 HTML templates",
     "Backed by 20+ dedicated migration DB tables in addition to 11 core CRM tables",
     "Maintains complete traceability and auditability of every imported record",
     "Once complete, becomes read-only audit history — prevents accidental re-migration"],
    0.4, 4.9, 6.1, 2.1)

add_bullet_box(s12, "Message Classification Categories",
    ["first_email — Initial outbound outreach",
     "follow_up — Subsequent outbound email",
     "buyer_reply — Genuine inbound customer reply",
     "tracking_notification — MailSuite/Mailtrack alerts (excluded)",
     "bounce — Delivery failure notification",
     "auto_reply — Out-of-office / automated response",
     "smtp_test — Test emails from the CRM itself"],
    6.65, 2.1, 6.3, 4.9)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 13 — GMAIL MIGRATION CENTER — SEVEN-STEP PIPELINE
# ════════════════════════════════════════════════════════════════════════════
s13 = prs.slides.add_slide(BLANK)
bg(s13)
slide_header(s13, "Gmail Migration Center — Seven-Step Pipeline")
footer(s13)

steps = [
    ("Step 0", "Connect Gmail",
     "OAuth 2.0 read-only auth; encrypted refresh token storage; configure sender aliases"),
    ("Step 1", "Analyze Gmail",
     "Discover & fetch full threads via threads.get(format=full); classify every message; detect product"),
    ("Step 2", "Master Excel Import",
     "Upload master spreadsheet (≤25 MB); column mapping; validation report with 15+ drill-down pages; data quality score"),
    ("Step 3", "Matching",
     "Match Gmail threads to Excel contacts: exact email → unique domain → company-name (manual review)"),
    ("Step 4", "CRM Preview",
     "Preview all companies to be updated, new leads to be created, and threads to be skipped — before any DB write"),
    ("Step 5", "Apply Migration",
     "Persist only first_email, follow_up, buyer_reply into live CRM; progress polling; cancel/rollback support"),
    ("Step 6", "Final Report",
     "Migration summary, import history, full audit trail; center transitions to read-only audit history"),
]

colors_step = [MID_BLUE, MID_BLUE, MID_BLUE, DARK_BLUE,
               RGBColor(0x2E,0x7D,0x32), RGBColor(0x9E,0x5E,0x00), RGBColor(0x5C,0x35,0x97)]

for i, (snum, stitle, sdesc) in enumerate(steps):
    col = i % 4
    row = i // 4
    xl = 0.3 + col * 3.25
    yt = 1.35 + row * 2.9

    rect(s13, xl, yt, 3.05, 2.65, WHITE)
    rect(s13, xl, yt, 3.05, 0.5, colors_step[i])
    add_text_box(s13, snum, xl + 0.07, yt + 0.07, 0.85, 0.38,
                 font_size=11, bold=True, color=ACCENT_GOLD)
    add_text_box(s13, stitle, xl + 0.9, yt + 0.1, 2.0, 0.38,
                 font_size=12, bold=True, color=WHITE)
    add_text_box(s13, sdesc, xl + 0.1, yt + 0.58, 2.8, 1.95,
                 font_size=11, color=TEXT_MID)

# Arrow between row 1 and row 2
rect(s13, 6.3, 4.05, 0.6, 0.07, ACCENT_GOLD)
add_text_box(s13, "→", 6.3, 3.95, 0.6, 0.3, font_size=14, bold=True, color=ACCENT_GOLD)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 14 — GMAIL API & SMTP INTEGRATION
# ════════════════════════════════════════════════════════════════════════════
s14 = prs.slides.add_slide(BLANK)
bg(s14)
slide_header(s14, "Gmail API & SMTP Integration",
             "Two Independent, Architecturally Separate External Integrations")
footer(s14)

add_bullet_box(s14, "Gmail API Integration (Migration Center)",
    ["OAuth 2.0 read-only scopes — no risk of CRM modifying the user's actual mailbox",
     "google-auth-oauthlib authorization code flow; refresh token encrypted at rest",
     "Thread identifier as canonical source of truth; threads.get(format=full) fetches every message in a conversation",
     "Enables accurate classification: initial outreach, follow-ups, and genuine buyer replies distinguished"],
    0.4, 1.35, 6.1, 3.0)

add_bullet_box(s14, "SMTP Integration (Email Outreach)",
    ["Supports TLS (port 587) and SSL (port 465) encryption modes",
     "Configuration per account: host, port, encryption, username, sender identity",
     "Password encrypted at rest using application SECRET_KEY",
     "Built-in test-email function verifies settings before any live send",
     "Retry logic: 3 attempts with backoff; full failure reason logged in EmailLog"],
    0.4, 4.5, 6.1, 2.6)

add_bullet_box(s14, "Architectural Separation — Key Design Decision",
    ["Gmail API and SMTP are kept architecturally independent",
     "An expired Gmail OAuth token cannot disrupt live SMTP outreach",
     "A misconfigured SMTP server cannot halt Gmail migration analysis",
     "Failure isolation ensures the sales team's daily operations are never blocked by migration issues"],
    6.65, 1.35, 6.3, 2.65)

add_bullet_box(s14, "Integration Testing",
    ["SMTP tested against wrong port, wrong credentials, and unreachable host — confirmed clear failure logging",
     "Email threading verified: first email + follow-up appeared in same Gmail and Outlook conversation thread",
     "Gmail API validated using headless scripts/run_phase1_verification.py — read-only, no production DB writes",
     "Classification accuracy validated (tracking-notification exclusion rule) before live migration applied"],
    6.65, 4.15, 6.3, 3.0)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 15 — TESTING STRATEGY
# ════════════════════════════════════════════════════════════════════════════
s15 = prs.slides.add_slide(BLANK)
bg(s15)
slide_header(s15, "Testing Strategy",
             "Multi-Layered Validation for Reliability and Data Integrity")
footer(s15)

test_types = [
    ("Unit-Level Validation",
     ["Core logic in utils.py tested in isolation",
      "Email format validation, duplicate detection, SMTP error formatting",
      "Edge cases: missing fields, semicolon-separated values, mixed LinkedIn/phone strings",
      "Territory parsing validated against real, inconsistently formatted strings"]),
    ("Integration Testing",
     ["Lead creation → follow-up task creation + Excel backup (verified end-to-end)",
      "Follow-up completion → next follow-up scheduled correctly",
      "Email send → lead counters updated + EmailLog entry written + thread headers preserved",
      "Gmail Migration Apply step: only first_email, follow_up, buyer_reply imported to live CRM"]),
    ("Headless Verification",
     ["scripts/run_phase1_verification.py CLI tool",
      "Re-runs Import Engine in fully read-only mode — zero writes to production leads table",
      "Validates classification accuracy, especially tracking-notification exclusion",
      "Fast, repeatable before trusting Migration Center with live Gmail account"]),
    ("User Acceptance Testing",
     ["Daily Action List verified to display correct due follow-ups each morning",
      "Bulk email confirmed to use correct product templates per lead",
      "Gmail Migration: full 7-step pipeline run against real master Excel + Gmail history in staging",
      "CRM Preview reviewed company-by-company before Apply Migration approved for production"]),
]

for i, (ttype, items) in enumerate(test_types):
    col = i % 2
    row = i // 2
    xl = 0.4 + col * 6.45
    yt = 1.35 + row * 2.9
    add_bullet_box(s15, ttype, items, xl, yt, 6.15, 2.65)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 16 — DEFECT MANAGEMENT
# ════════════════════════════════════════════════════════════════════════════
s16 = prs.slides.add_slide(BLANK)
bg(s16)
slide_header(s16, "Key Issues Identified & Resolved",
             "12 Significant Reliability and Security Issues Addressed During Development")
footer(s16)

issues = [
    ("Missed follow-ups", "Automated 5-day recurring scheduler with daily dashboard action list"),
    ("Fragmented Excel/Gmail data", "Seven-step Gmail Migration Center unifying both sources into the CRM"),
    ("Broken email thread continuity", "RFC-compliant Message-ID / In-Reply-To / References headers"),
    ("Legacy importer inaccuracy", "Full-thread Import Engine replacing aggregate-per-recipient scanner"),
    ("Excel file corruption risk", "Atomic write via temporary file and rename"),
    ("SMTP send failures", "3-attempt retry with backoff and full failure logging"),
    ("Plain-text credential storage", "Encryption at rest keyed to SECRET_KEY"),
    ("Duplicate leads / duplicate sends", "Duplicate detection on add; 3-minute duplicate-send window"),
    ("Mis-paired multi-value Excel fields", "Independent per-value collection model, pattern-based classification"),
    ("SQLite contention during migration", "WAL mode with 30-second busy timeout"),
    ("Tracking notifications miscounted", "Hard classification rule for @mailsuite.com senders"),
    ("Unsafe bulk sends", "Enhanced confirmation modal with recipient preview and disabled state"),
]

for i, (issue, resolution) in enumerate(issues):
    col = i % 2
    row = i // 2
    xl = 0.35 + col * 6.5
    yt = 1.35 + row * 0.98

    rect(s16, xl, yt, 6.25, 0.88, WHITE if row % 2 == 0 else LIGHT_GREY)
    rect(s16, xl, yt, 0.06, 0.88, MID_BLUE)
    add_text_box(s16, issue, xl + 0.15, yt + 0.04, 2.7, 0.35,
                 font_size=11, bold=True, color=DARK_BLUE)
    add_text_box(s16, "→ " + resolution, xl + 0.15, yt + 0.44, 5.9, 0.38,
                 font_size=10, color=TEXT_MID)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 17 — RESULTS & KEY METRICS
# ════════════════════════════════════════════════════════════════════════════
s17 = prs.slides.add_slide(BLANK)
bg(s17)
slide_header(s17, "Results & Key Metrics",
             "Platform Deployed and in Active Use at Opelion Global")
footer(s17)

metrics = [
    ("519", "Total Leads\nManaged", MID_BLUE),
    ("227", "Excel Contacts\nMatched", DARK_BLUE),
    ("1,995", "Emails\nImported", RGBColor(0x2E,0x7D,0x32)),
    ("99", "Buyer Replies\nImported", RGBColor(0x9E,0x5E,0x00)),
    ("19", "Functional\nRequirements", RGBColor(0x5C,0x35,0x97)),
    ("57", "Migration\nModules", RGBColor(0xB7,0x1C,0x1C)),
]

for i, (val, label, col) in enumerate(metrics):
    xl = 0.4 + i * 2.08
    rect(s17, xl, 1.4, 1.9, 1.8, col)
    add_text_box(s17, val, xl, 1.55, 1.9, 0.85,
                 font_size=32, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text_box(s17, label, xl, 2.35, 1.9, 0.75,
                 font_size=11, color=WHITE, align=PP_ALIGN.CENTER)

add_bullet_box(s17, "Functional Requirements — All 19 Implemented",
    ["FR-1 to FR-19: Lead CRUD, follow-up automation, email outreach, bulk send, audit logging",
     "Excel backup, monthly archival, duplicate detection, territory filtering",
     "Gmail OAuth2, 7-step Migration Center, master Excel import, CRM preview before migration"],
    0.4, 3.45, 6.1, 2.55)

add_bullet_box(s17, "Non-Functional Requirements — All 8 Satisfied",
    ["NFR-1: SQLite WAL mode for data persistence and concurrency",
     "NFR-2: Encrypted SMTP/Gmail credentials at rest",
     "NFR-3 & 5: Retry logic and duplicate-send prevention",
     "NFR-4: Atomic Excel write via temp file + rename",
     "NFR-6 to 8: Schema migrations, timezone config, Windows compatibility"],
    6.65, 3.45, 6.3, 2.55)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 18 — FUNCTIONAL REQUIREMENTS TABLE
# ════════════════════════════════════════════════════════════════════════════
s18 = prs.slides.add_slide(BLANK)
bg(s18)
slide_header(s18, "Functional Requirements — Implementation Summary")
footer(s18)

fr_rows = [
    ("FR-1", "Add, view, edit, and delete leads"),
    ("FR-2", "Auto-create follow-up tasks on lead creation (5-day cycle)"),
    ("FR-3", "Recurring follow-ups until lead is Closed"),
    ("FR-4", "Daily dashboard showing due follow-ups"),
    ("FR-5", "Lead status tracking (New, Emailed, Interested, Closed)"),
    ("FR-6", "SMTP email sending with product-specific templates"),
    ("FR-7", "Email conversation threading (RFC-compliant)"),
    ("FR-8", "Bulk send: first emails + due follow-ups"),
    ("FR-9", "Email audit logging with failure details"),
    ("FR-10", "Live Excel backup on every lead change"),
    ("FR-11", "Monthly Excel archive (permanent)"),
    ("FR-12", "Duplicate lead detection on add"),
    ("FR-13", "Territory parsing and geo-based filtering"),
    ("FR-14", "Gmail OAuth 2.0 read-only integration"),
    ("FR-15", "Gmail Migration Center (7-step wizard)"),
    ("FR-16", "Master Excel import with validation"),
    ("FR-17", "Gmail ↔ Excel email matching"),
    ("FR-18", "CRM preview before migration write"),
    ("FR-19", "REST JSON APIs for leads and follow-ups"),
]

header_row = [("ID", 0.8), ("Requirement", 8.5), ("Status", 2.5)]
xl_start = 0.35
yt_start = 1.35
row_h = 0.30

# Table header
rect(s18, xl_start, yt_start, 11.8, row_h, DARK_BLUE)
xpos = xl_start
for (htext, hw) in header_row:
    add_text_box(s18, htext, xpos + 0.05, yt_start + 0.04, hw - 0.1, row_h - 0.05,
                 font_size=11, bold=True, color=WHITE)
    xpos += hw

for ri, (frid, frdesc) in enumerate(fr_rows):
    yt = yt_start + (ri + 1) * row_h
    bg_c = WHITE if ri % 2 == 0 else RGBColor(0xEE, 0xF2, 0xFA)
    rect(s18, xl_start, yt, 11.8, row_h, bg_c)

    add_text_box(s18, frid, xl_start + 0.05, yt + 0.04, 0.75, row_h - 0.05,
                 font_size=10, bold=True, color=MID_BLUE)
    add_text_box(s18, frdesc, xl_start + 0.85, yt + 0.04, 8.4, row_h - 0.05,
                 font_size=10, color=TEXT_DARK)
    add_text_box(s18, "✓ Implemented", xl_start + 9.35, yt + 0.04, 2.4, row_h - 0.05,
                 font_size=10, bold=True, color=RGBColor(0x18, 0x70, 0x30))


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 19 — LEARNING OUTCOMES
# ════════════════════════════════════════════════════════════════════════════
s19 = prs.slides.add_slide(BLANK)
bg(s19)
slide_header(s19, "Learning Outcomes",
             "Technical and Domain Competencies Developed During the Internship")
footer(s19)

add_bullet_box(s19, "Technical Skills",
    ["Python, Flask, Flask-SQLAlchemy, SQLite — full-stack web development",
     "Database design and ORM-based schema management",
     "APScheduler — scheduled task automation in a production environment",
     "SMTP email communication: retry logic, threading, RFC compliance",
     "Gmail API integration with OAuth 2.0 for secure, read-only access",
     "Excel automation using openpyxl: live backup, archival, atomic writes",
     "Secure credential management using the cryptography library",
     "Modular architecture, database migrations, testing, and debugging a production CRM"],
    0.4, 1.35, 6.1, 5.4)

add_bullet_box(s19, "Domain Skills",
    ["B2B export sales processes — lead management, customer outreach, follow-up planning",
     "Conversation tracking and structured CRM-based sales operations",
     "Territory management and geo-based data organisation",
     "Data quality validation in spreadsheet-based workflows",
     "Understanding how CRM tools support agro-product export operations"],
    6.65, 1.35, 6.3, 3.15)

add_bullet_box(s19, "Professional Skills",
    ["Incremental, production-oriented software development",
     "Working with real business requirements in an export sales environment",
     "Writing technical documentation and producing a formal internship report",
     "Collaboration with the Opelion Global sales team for UAT and feedback"],
    6.65, 4.65, 6.3, 2.1)


# ════════════════════════════════════════════════════════════════════════════
#  SLIDE 20 — CONCLUSION & FUTURE SCOPE
# ════════════════════════════════════════════════════════════════════════════
s20 = prs.slides.add_slide(BLANK)
bg(s20)
slide_header(s20, "Conclusion & Future Scope")
footer(s20)

add_text_box(s20,
    "The Opelion Global Automation platform successfully transformed a manual, spreadsheet-based "
    "lead management workflow into a centralized, production-grade CRM with reliable automation, "
    "secure integrations, and a structured Gmail Migration Center.",
    0.4, 1.35, 12.5, 0.75, font_size=12, italic=True, color=DARK_BLUE)

add_bullet_box(s20, "Conclusion — What Was Delivered",
    ["Centralized CRM: lead management, follow-up automation, email outreach, Excel backup, territory management",
     "Gmail Migration Center: 7-step pipeline migrating years of historical outreach into the CRM",
     "All 19 functional and 8 non-functional requirements implemented and validated",
     "Platform actively deployed and supporting Opelion Global's day-to-day sales operations"],
    0.4, 2.2, 6.1, 2.85)

add_bullet_box(s20, "Future Scope — Reliability & Security",
    ["CSRF protection and REST API authentication (API keys / OAuth)",
     "Separate encryption key for credential storage from session key",
     "Centralized logging, automated health monitoring, periodic backup verification"],
    0.4, 5.2, 6.1, 1.85)

add_bullet_box(s20, "Future Scope — Scale & Intelligence",
    ["Real-time Gmail sync via background workers — continuous email tracking without manual import",
     "Advanced analytics: lead conversion rates, response trends, product/region performance",
     "AI-powered: personalized email drafting, lead scoring, response recommendations",
     "WhatsApp Business + LinkedIn integration; mobile interface for field teams",
     "ERP integration and containerized cloud deployment for enterprise scalability"],
    6.65, 2.2, 6.3, 4.85)


# ── Save ─────────────────────────────────────────────────────────────────────
out_path = "/workspace/Opelion_CRM_Internship_Presentation.pptx"
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
