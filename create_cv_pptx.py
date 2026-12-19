from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

NAVY = RGBColor(0x0D, 0x21, 0x37)
GOLD = RGBColor(0x8C, 0x6D, 0x1F)
SLATE = RGBColor(0x4A, 0x62, 0x74)
INK = RGBColor(0x1D, 0x24, 0x33)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CREAM = RGBColor(0xF5, 0xF2, 0xEC)
RULE = RGBColor(0xC8, 0xC0, 0xB4)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

def add_bg(slide, color=WHITE):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, left, top, width, height, text, font_size=18, color=INK, bold=False, italic=False, alignment=PP_ALIGN.LEFT, font_name='Calibri'):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.italic = italic
    p.font.name = font_name
    p.alignment = alignment
    return txBox

def add_multiline(slide, left, top, width, height, lines, font_size=16, color=INK, line_spacing=1.3, font_name='Calibri'):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, (text, bold, fs_override, clr) in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = text
        p.font.size = Pt(fs_override or font_size)
        p.font.color.rgb = clr or color
        p.font.bold = bold
        p.font.name = font_name
        p.space_after = Pt(2)
        p.line_spacing = Pt(int((fs_override or font_size) * line_spacing))
    return txBox

# ============ SLIDE 1: Title ============
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide, NAVY)

# Gold accent bar
add_rect(slide, Inches(0), Inches(3.1), Inches(13.333), Pt(4), GOLD)

add_text(slide, Inches(1), Inches(1.5), Inches(11), Inches(1.5),
         'RAFAEL BLOMSTEDT', font_size=54, color=WHITE, bold=True, font_name='Georgia')

add_text(slide, Inches(1), Inches(3.4), Inches(11), Inches(0.8),
         'Senior Revenue Leader  ·  Sales Director  ·  30+ Years Enterprise B2B Sales',
         font_size=22, color=CREAM, font_name='Calibri')

add_text(slide, Inches(1), Inches(4.3), Inches(11), Inches(0.5),
         'Helsinki  ·  +358 400 433 406  ·  rafael.blomstedt@gmail.com',
         font_size=16, color=RULE, font_name='Calibri')

add_text(slide, Inches(1), Inches(4.8), Inches(11), Inches(0.5),
         'linkedin.com/in/rafael-blomstedt  ·  www.blomstedt.net',
         font_size=16, color=RULE, font_name='Calibri')

add_text(slide, Inches(1), Inches(5.5), Inches(11), Inches(0.5),
         'Finnish, Swedish, English (native)  ·  German (basic)',
         font_size=14, color=SLATE, font_name='Calibri')

# ============ SLIDE 2: Executive Summary ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(1.1), NAVY)
add_text(slide, Inches(0.8), Inches(0.25), Inches(11), Inches(0.7),
         'Executive Summary', font_size=32, color=WHITE, bold=True, font_name='Georgia')

# Gold left border box
add_rect(slide, Inches(0.8), Inches(1.5), Pt(5), Inches(4.5), GOLD)

lines = [
    ("Senior revenue leader combining engineer-level technical depth with MBA business acumen and three decades of enterprise sales leadership across the Nordics.", False, 19, INK),
    ("", False, 10, INK),
    ("Built 600 computers from individual components. Held global responsibility for HP's server sales to Nokia. MBA from Helsinki School of Economics. This is not a manager who delegates understanding — this is a leader who knows the technology to its core and the business to its bottom line.", False, 17, INK),
    ("", False, 10, INK),
    ("Hands-on leader who does the work himself and brings in specialists when needed. Negotiated an €18M outsourcing contract single-handedly — lawyers were needed only for liability and IPR. When BCG (3-month engagement) and McKinsey (1-month engagement) were brought in on strategic projects, both firms ultimately sought his guidance to build their business cases.", False, 17, INK),
    ("", False, 10, INK),
    ("Builds the revenue engine — ICP, value proposition, sales process, pipeline discipline — and hands over a repeatable motion. Engages at founder, board and C-level where seniority changes the outcome.", False, 17, SLATE),
]
add_multiline(slide, Inches(1.2), Inches(1.5), Inches(11), Inches(5), lines, font_name='Calibri')

# ============ SLIDE 3: Key Metrics ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(1.1), NAVY)
add_text(slide, Inches(0.8), Inches(0.25), Inches(11), Inches(0.7),
         'Key Metrics', font_size=32, color=WHITE, bold=True, font_name='Georgia')

metrics = [
    ("€70M+", "Total contract\nvalue won"),
    ("25→42%", "Nokia server share\ngrowth at HP"),
    ("2.7→4.7", "CSAT turnaround\n(out of 5)"),
    ("~600", "People in service\ndelivery"),
    ("€18M", "Contract negotiated\nsolo"),
]

for i, (val, label) in enumerate(metrics):
    x = Inches(0.8 + i * 2.5)
    y = Inches(1.8)
    # Card
    card = add_rect(slide, x, y, Inches(2.2), Inches(2.4), CREAM, RULE)
    # Gold top bar
    add_rect(slide, x, y, Inches(2.2), Pt(4), GOLD)
    # Value
    add_text(slide, x, y + Inches(0.3), Inches(2.2), Inches(0.9),
             val, font_size=36, color=NAVY, bold=True, font_name='Georgia', alignment=PP_ALIGN.CENTER)
    # Label
    add_text(slide, x, y + Inches(1.3), Inches(2.2), Inches(0.8),
             label, font_size=14, color=SLATE, alignment=PP_ALIGN.CENTER)

# Additional proof points
add_text(slide, Inches(0.8), Inches(4.8), Inches(11.5), Inches(0.4),
         'Additional proof points:', font_size=16, color=NAVY, bold=True)

proof_lines = [
    ("€100M+ bids owned end to end  ·  €60M+ TCV signed at Tieto  ·  $100M+ global outsourcing bids led at AT&T", False, 15, INK),
    ("Tieto Accelerator Program: 1 of 16 from 13,000  ·  AT&T High Potential: 1 of 8 in Europe from 6,000", False, 15, INK),
    ("BCG and McKinsey engaged on his projects, then sought his guidance on business case development", False, 15, SLATE),
]
add_multiline(slide, Inches(0.8), Inches(5.3), Inches(11.5), Inches(1.5), proof_lines, line_spacing=1.5)

# ============ SLIDE 4: Career Timeline ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(1.1), NAVY)
add_text(slide, Inches(0.8), Inches(0.25), Inches(11), Inches(0.7),
         'Career Overview', font_size=32, color=WHITE, bold=True, font_name='Georgia')

roles = [
    ("Blomstedt Consultancy Oy", "Founder & Interim/Fractional Sales Director", "Dec 2025 – present", "Built enterprise sales motions for 2 AI-based B2B SaaS start-ups"),
    ("InterCloud", "Head of Nordics", "Feb 2023 – Feb 2024", "Established Nordic business from scratch; first employee in region"),
    ("Hexaware Technologies", "Head of Nordics, Assoc. VP", "May 2019 – May 2022", "CSAT 2.7→4.7, ~600-person delivery, European Leadership Team"),
    ("Tieto Corporation", "Sales Director, Large Deal Team", "Sep 2014 – May 2019", "€60M+ TCV, turned around 'unwinnable' deals, Accelerator 1/16"),
    ("AT&T", "Country Manager & Global Acct Dir (dual role)", "Oct 2007 – Jul 2014", "€18M solo negotiation, $100M+ bids, High Potential 1/8 in Europe"),
    ("Hewlett-Packard", "Global Account Manager, Nokia", "Jun 1999 – Oct 2007", "Nokia server share 25%→42%, margin 5%→22%, pricing ownership"),
]

for i, (company, title, dates, highlight) in enumerate(roles):
    y = Inches(1.4 + i * 0.95)
    # Gold marker
    add_rect(slide, Inches(0.8), y + Pt(6), Pt(8), Pt(8), GOLD)
    # Company
    add_text(slide, Inches(1.2), y - Pt(2), Inches(3.5), Inches(0.4),
             company, font_size=17, color=NAVY, bold=True)
    # Title
    add_text(slide, Inches(1.2), y + Inches(0.3), Inches(3.5), Inches(0.3),
             title, font_size=14, color=INK, italic=True)
    # Dates
    add_text(slide, Inches(5), y - Pt(2), Inches(2.5), Inches(0.3),
             dates, font_size=13, color=GOLD, bold=True)
    # Highlight
    add_text(slide, Inches(7.5), y, Inches(5.5), Inches(0.6),
             highlight, font_size=14, color=SLATE)

add_text(slide, Inches(0.8), Inches(7), Inches(11), Inches(0.3),
         'Earlier: PC-SuperStore, Oy CAIPro Ltd (1995–1999)', font_size=13, color=SLATE, italic=True)

# ============ SLIDE 5: Education & Skills ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(1.1), NAVY)
add_text(slide, Inches(0.8), Inches(0.25), Inches(11), Inches(0.7),
         'Education & Core Competencies', font_size=32, color=WHITE, bold=True, font_name='Georgia')

# Education column
add_text(slide, Inches(0.8), Inches(1.4), Inches(5), Inches(0.4),
         'Education', font_size=20, color=NAVY, bold=True, font_name='Georgia')

edu_lines = [
    ("MBA — Helsinki School of Economics (2004–2006)", True, 15, INK),
    ("Thesis: Account Management in an Outsourced Environment", False, 13, SLATE),
    ("", False, 6, INK),
    ("Tieto Accelerator Program — Stockholm School of Economics (2015)", False, 15, INK),
    ("Applied AI — Self-directed professional study (2024–2025)", False, 15, INK),
    ("Degree in Economics — MJK Institute, Helsinki (1998–2002)", False, 15, INK),
    ("Associate's Degree — Finnish Business College (1996–1997)", False, 15, INK),
    ("Military service (Seaman) — Finnish Navy (1994–1995)", False, 14, SLATE),
]
add_multiline(slide, Inches(0.8), Inches(1.9), Inches(5.5), Inches(4), edu_lines, line_spacing=1.6)

# Skills column
add_text(slide, Inches(7), Inches(1.4), Inches(5.5), Inches(0.4),
         'Core Competencies', font_size=20, color=NAVY, bold=True, font_name='Georgia')

skill_lines = [
    ("Strategic Sales & Business Leadership", True, 15, NAVY),
    ("B2B SaaS go-to-market · Sales org design · Pipeline & playbook\nNordic & European sales leadership · Revenue growth\nTurnaround of underperforming sales functions", False, 14, INK),
    ("", False, 8, INK),
    ("Technology & Process", True, 15, NAVY),
    ("Deep hardware-to-enterprise technical knowledge\nApplied AI across sales lifecycle · Complex outsourcing\nIndustrial IoT · IT infrastructure & cloud", False, 14, INK),
    ("", False, 8, INK),
    ("Negotiation & Relationships", True, 15, NAVY),
    ("Complex multi-stakeholder contract negotiation\nC-level & board engagement · Strategic account mgmt\nPricing & margin management · Large Nordic network", False, 14, INK),
]
add_multiline(slide, Inches(7), Inches(1.9), Inches(5.8), Inches(5), skill_lines, line_spacing=1.4)

# ============ SLIDE 6: Memberships, Interests, Contact ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)

# Gold accent bar
add_rect(slide, Inches(0), Inches(2.8), Inches(13.333), Pt(3), GOLD)

add_text(slide, Inches(1), Inches(1), Inches(11), Inches(0.8),
         'Rafael Blomstedt', font_size=42, color=WHITE, bold=True, font_name='Georgia')

add_text(slide, Inches(1), Inches(1.9), Inches(11), Inches(0.5),
         'Senior Revenue Leader  ·  Sales Director  ·  Helsinki', font_size=20, color=CREAM)

# Memberships
add_text(slide, Inches(1), Inches(3.3), Inches(5), Inches(0.4),
         'Memberships & Community', font_size=18, color=GOLD, bold=True)

mem_lines = [
    ("Helsinki Bourse Club (invitation only)", False, 15, WHITE),
    ("Handelsgillet", False, 15, WHITE),
    ("Advisor to technology start-ups, Nordics", False, 15, WHITE),
    ("Mentor, Aalto University (2017–2018)", False, 15, CREAM),
]
add_multiline(slide, Inches(1), Inches(3.8), Inches(5), Inches(2), mem_lines, line_spacing=1.5)

# Interests
add_text(slide, Inches(7), Inches(3.3), Inches(5), Inches(0.4),
         'Interests', font_size=18, color=GOLD, bold=True)

int_lines = [
    ("Billiards — 4x Finnish champion, European junior medalist", False, 15, WHITE),
    ("Chess — competitive player", False, 15, WHITE),
    ("Badminton, squash, tennis, floorball", False, 15, WHITE),
    ("Fitness & running · Golf · Boating", False, 15, CREAM),
]
add_multiline(slide, Inches(7), Inches(3.8), Inches(5.5), Inches(2), int_lines, line_spacing=1.5)

# Contact
add_text(slide, Inches(1), Inches(6), Inches(11), Inches(0.5),
         '+358 400 433 406  ·  rafael.blomstedt@gmail.com  ·  linkedin.com/in/rafael-blomstedt  ·  www.blomstedt.net',
         font_size=16, color=RULE, alignment=PP_ALIGN.CENTER)

add_text(slide, Inches(1), Inches(6.5), Inches(11), Inches(0.4),
         'Tehtaankatu 8 B 34, 00140 Helsinki, Finland',
         font_size=14, color=SLATE, alignment=PP_ALIGN.CENTER)

import os
prs.save(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Rafael_Blomstedt_CV_2026.pptx'))
print("PowerPoint saved successfully")
