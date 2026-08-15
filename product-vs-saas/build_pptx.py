#!/usr/bin/env python3
"""Product vs SaaS — 10-slide internal briefing (16:9 PowerPoint)."""

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

NAVY = RGBColor(0x0C, 0x1B, 0x33)
NAVY2 = RGBColor(0x16, 0x30, 0x50)
TEAL = RGBColor(0x12, 0x99, 0x8D)
TEAL_D = RGBColor(0x0C, 0x6F, 0x67)
TEAL_S = RGBColor(0xE5, 0xF6, 0xF3)
AMBER = RGBColor(0xC9, 0x84, 0x2A)
AMBER_S = RGBColor(0xFB, 0xF1, 0xDE)
SAND = RGBColor(0xF3, 0xF0, 0xE8)
PAPER = RGBColor(0xFF, 0xFD, 0xF9)
INK = RGBColor(0x14, 0x20, 0x33)
MUTED = RGBColor(0x5B, 0x6B, 0x7C)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xD8, 0xDF, 0xE7)
CREAM = RGBColor(0xF4, 0xEF, 0xE6)
MINT = RGBColor(0x7E, 0xE0, 0xD4)
SOFT = RGBColor(0x1A, 0x2F, 0x4A)

SW, SH = 13.333, 7.5


def set_run(run, size, color, bold=False, name="Calibri"):
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:latin", name), ("a:ea", name), ("a:cs", name)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)


def fill(shape, color, line=None, pt=1.15):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.shadow.inherit = False
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
        shape.line.width = Pt(pt)


def rect(s, l, t, w, h, color):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    fill(sh, color)
    return sh


def rrect(s, l, t, w, h, color, line=None, rad=0.07):
    sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    fill(sh, color, line)
    try:
        sh.adjustments[0] = rad
    except Exception:
        pass
    return sh


def arrow_r(s, l, t, w=0.32, h=0.22, color=TEAL):
    sh = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(l), Inches(t), Inches(w), Inches(h))
    fill(sh, color)
    return sh


def arrow_d(s, l, t, w=0.22, h=0.22, color=TEAL):
    sh = s.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(l), Inches(t), Inches(w), Inches(h))
    fill(sh, color)
    return sh


def tb(s, l, t, w, h, text, size, color, bold=False, name="Calibri",
       align=PP_ALIGN.LEFT, anchor="t"):
    box = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    try:
        tf._txBody.bodyPr.set("anchor", anchor)
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    set_run(run, size, color, bold, name)
    return box


def lines(s, l, t, w, h, items, anchor="t"):
    box = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    try:
        tf._txBody.bodyPr.set("anchor", anchor)
    except Exception:
        pass
    for i, it in enumerate(items):
        text, size, color, bold = it[0], it[1], it[2], it[3]
        name = it[4] if len(it) > 4 else "Calibri"
        after = it[5] if len(it) > 5 else 4
        align = it[6] if len(it) > 6 else PP_ALIGN.LEFT
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(after)
        run = p.add_run()
        run.text = text
        set_run(run, size, color, bold, name)
    return box


def bullets(s, l, t, w, h, items, size=13, color=MUTED, after=6):
    box = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(after)
        run = p.add_run()
        run.text = "●   " + item
        set_run(run, size, color, False)
    return box


def kicker(s, text, dark=False, y=0.28):
    rect(s, 0.55, y + 0.08, 0.26, 0.07, MINT if dark else TEAL)
    tb(s, 0.92, y, 11.6, 0.28, text.upper(), 11, MINT if dark else TEAL_D, True)


def heading(s, text, dark=False, y=0.52, size=26, w=12.2):
    tb(s, 0.55, y, w, 0.7, text, size, WHITE if dark else NAVY, True, "Georgia")


def footer(s, n, dark=False):
    c = RGBColor(0x9B, 0xB0, 0xC4) if dark else MUTED
    tb(s, 0.55, 7.18, 9.2, 0.22, "Product vs SaaS  ·  Internal briefing", 11, c)
    tb(s, 11.35, 7.18, 1.45, 0.22, f"{n}  /  10", 11, c, align=PP_ALIGN.RIGHT)


def bar(s, l, t, w, h, fill_c, text, size=14, tc=CREAM, bold=True):
    rrect(s, l, t, w, h, fill_c, rad=0.05)
    tb(s, l + 0.22, t + 0.12, w - 0.44, h - 0.18, text, size, tc, bold, anchor="ctr")


def add_table(s, l, t, w, h, rows, widths, head_fills, head_colors):
    shp = s.shapes.add_table(len(rows), len(rows[0]), Inches(l), Inches(t), Inches(w), Inches(h))
    table = shp.table
    for i, cw in enumerate(widths):
        table.columns[i].width = Inches(cw)
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            run = p.add_run()
            run.text = val
            header = r == 0
            label = c == 0 and r > 0
            if header:
                set_run(run, 12, head_colors[c], True)
                cell.fill.solid()
                cell.fill.fore_color.rgb = head_fills[c]
            else:
                set_run(run, 13, NAVY if label else INK, label)
                cell.fill.solid()
                cell.fill.fore_color.rgb = PAPER if r % 2 else RGBColor(0xF6, 0xF3, 0xEC)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for el in cell._tc.iter():
                if el.tag == qn("a:tcPr"):
                    el.set("marL", str(int(Inches(0.12))))
                    el.set("marR", str(int(Inches(0.10))))
                    el.set("marT", str(int(Inches(0.06))))
                    el.set("marB", str(int(Inches(0.06))))
    tblPr = table._tbl.find(qn("a:tblPr"))
    if tblPr is None:
        tblPr = etree.SubElement(table._tbl, qn("a:tblPr"))
    old = tblPr.find(qn("a:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    tblPr.append(parse_xml(
        '<a:tblBorders xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        + "".join(
            f'<{tag} w="6350" cap="flat" cmpd="sng" algn="ctr">'
            '<a:solidFill><a:srgbClr val="D8DFE7"/></a:solidFill><a:prstDash val="solid"/>'
            f"</{tag}>"
            for tag in ("a:left", "a:right", "a:top", "a:bottom", "a:insideH", "a:insideV")
        )
        + "</a:tblBorders>"
    ))
    return shp


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def slide_bg(s, dark=False):
    rect(s, 0, 0, SW, SH, NAVY if dark else SAND)
    rect(s, 0, 0, SW, 0.07, TEAL)


def build():
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    blank = prs.slide_layouts[6]

    # ------------------------------------------------------------------ 1
    s = prs.slides.add_slide(blank)
    slide_bg(s, dark=True)
    kicker(s, "Internal briefing  ·  10 minutes", dark=True)
    heading(s, "Product vs SaaS: two different worlds", True, 0.52, 28)
    tb(s, 0.55, 1.22, 12.2, 0.4,
       "We are moving from being primarily a product company toward a company that operates both product and SaaS / client projects.",
       15, RGBColor(0xC9, 0xD4, 0xE0))

    rrect(s, 0.55, 1.8, 5.7, 4.15, SOFT, RGBColor(0x2A, 0x48, 0x68), 0.05)
    rect(s, 0.55, 1.8, 5.7, 0.08, TEAL)
    tb(s, 0.8, 2.02, 5.2, 0.28, "PRODUCT", 12, MINT, True)
    tb(s, 0.8, 2.32, 5.2, 0.4, "Build once  →  Serve many", 20, WHITE, True, "Georgia")
    bullets(s, 0.8, 2.85, 5.2, 2.8, [
        "Product vision and product roadmap",
        "Multiple users and customers",
        "Long-term evolution",
        "Continuous improvement",
    ], 15, RGBColor(0xD5, 0xDE, 0xE8), 10)

    rrect(s, 7.1, 1.8, 5.7, 4.15, SOFT, RGBColor(0x2A, 0x48, 0x68), 0.05)
    rect(s, 7.1, 1.8, 5.7, 0.08, AMBER)
    tb(s, 7.35, 2.02, 5.2, 0.28, "SAAS  /  CLIENT PROJECT", 12, AMBER, True)
    tb(s, 7.35, 2.32, 5.2, 0.55, "Understand one business  →  Build a solution  →  Deliver value", 18, WHITE, True, "Georgia")
    bullets(s, 7.35, 3.0, 5.2, 2.6, [
        "Customer requirements and agreed scope",
        "Customer-specific workflows",
        "Project timelines",
        "Customer feedback and acceptance",
    ], 15, RGBColor(0xD5, 0xDE, 0xE8), 10)

    bar(s, 0.55, 6.15, 12.25, 0.78, RGBColor(0x0A, 0x16, 0x2A),
        "Both are software.  The way we think, prioritize, plan, and deliver can be different.", 16, CREAM)
    footer(s, 1, dark=True)
    notes(s, "45–60s. Open as a company conversation, not a process lecture. We are expanding into SaaS and client work — not replacing product. Walk the two sides: build once/serve many vs understand one business and deliver. Close on the key line: both are software; thinking and delivery can differ. Neither model is better.")

    # ------------------------------------------------------------------ 2
    s = prs.slides.add_slide(blank)
    slide_bg(s)
    kicker(s, "Why this expansion")
    heading(s, "Why are we expanding into SaaS?", y=0.52, size=28)
    tb(s, 0.55, 1.22, 12.2, 0.35, "SaaS should not replace our product mindset. It should strengthen our ability to solve real customer problems.", 15, MUTED)

    rrect(s, 0.55, 1.7, 5.7, 3.55, PAPER, LINE, 0.05)
    rect(s, 0.55, 1.7, 5.7, 0.08, TEAL)
    tb(s, 0.8, 1.92, 5.2, 0.35, "Product business gives us", 16, NAVY, True, "Georgia")
    bullets(s, 0.8, 2.4, 5.2, 2.6, [
        "Reusable technology",
        "Engineering expertise and product experience",
        "Domain knowledge",
        "Established development processes",
    ], 15, INK, 8)

    rrect(s, 7.1, 1.7, 5.7, 3.55, PAPER, LINE, 0.05)
    rect(s, 7.1, 1.7, 5.7, 0.08, AMBER)
    tb(s, 7.35, 1.92, 5.2, 0.35, "SaaS / client work gives us", 16, NAVY, True, "Georgia")
    bullets(s, 7.35, 2.4, 5.2, 2.6, [
        "Direct exposure to real business problems",
        "Customer relationships and new revenue",
        "Industry knowledge and idea validation",
        "Opportunities to create reusable solutions",
    ], 15, INK, 8)

    rrect(s, 0.55, 5.45, 12.25, 1.4, NAVY, rad=0.05)
    tb(s, 0.8, 5.58, 12.0, 0.28, "HOW THE TWO CONNECT", 11, MINT, True)
    tb(s, 0.8, 5.95, 12.0, 0.65, "Product expertise   +   Customer problems    →    SaaS opportunities", 22, WHITE, True, "Georgia")
    footer(s, 2)
    notes(s, "60s. Product is the foundation: technology, expertise, process. SaaS is not a downgrade — it is exposure to real problems, relationships, revenue, and reusable ideas. Hit the formula: Product expertise + Customer problems → SaaS opportunities. SaaS should strengthen, not replace, product thinking.")

    # ------------------------------------------------------------------ 3
    s = prs.slides.add_slide(blank)
    slide_bg(s)
    kicker(s, "Decision-making")
    heading(s, "Who defines what we build?", y=0.52, size=28)

    # product flow
    rrect(s, 0.55, 1.35, 5.9, 4.55, PAPER, LINE, 0.05)
    tb(s, 0.8, 1.5, 5.4, 0.28, "PRODUCT", 12, TEAL_D, True)
    flow_p = [
        "Users  +  Market  +  Business strategy",
        "Product vision",
        "Product roadmap",
        "Features",
    ]
    for i, label in enumerate(flow_p):
        y = 1.9 + i * 0.85
        rrect(s, 1.05, y, 4.9, 0.58, TEAL_S if i < 3 else TEAL, rad=0.08)
        tb(s, 1.15, y + 0.12, 4.7, 0.38, label, 14, NAVY if i < 3 else WHITE, True, align=PP_ALIGN.CENTER, anchor="ctr")
        if i < 3:
            arrow_d(s, 3.3, y + 0.6, 0.2, 0.18, TEAL)

    rrect(s, 6.9, 1.35, 5.9, 4.55, PAPER, LINE, 0.05)
    tb(s, 7.15, 1.5, 5.4, 0.28, "SAAS  /  CLIENT", 12, AMBER, True)
    flow_c = [
        "Customer business problem",
        "Requirement",
        "Agreed scope",
        "Solution",
    ]
    for i, label in enumerate(flow_c):
        y = 1.9 + i * 0.85
        rrect(s, 7.4, y, 4.9, 0.58, AMBER_S if i < 3 else AMBER, rad=0.08)
        tb(s, 7.5, y + 0.12, 4.7, 0.38, label, 14, NAVY if i < 3 else WHITE, True, align=PP_ALIGN.CENTER, anchor="ctr")
        if i < 3:
            arrow_d(s, 9.65, y + 0.6, 0.2, 0.18, AMBER)

    bar(s, 0.55, 6.1, 12.25, 0.82, NAVY,
        "Product asks:  “What should our product become?”      SaaS asks:  “What solution does this customer need?”",
        15, CREAM)
    footer(s, 3)
    notes(s, "60–70s. Product: users, market, and strategy shape vision, then roadmap, then features. The company decides. SaaS: a customer problem becomes a requirement, then agreed scope, then a solution — driven by contract, timeline, budget, and acceptance. Two questions: What should our product become? vs What solution does this customer need?")

    # ------------------------------------------------------------------ 4
    s = prs.slides.add_slide(blank)
    slide_bg(s)
    kicker(s, "Priorities")
    heading(s, "Different priorities. Same standard of quality.", y=0.52, size=26)
    rows = [
        ["", "PRODUCT", "SAAS / CLIENT"],
        ["North star", "Product vision", "Customer requirement"],
        ["Plan", "Product roadmap", "Project scope"],
        ["Time horizon", "Long-term scalability", "Delivery timeline"],
        ["Who we serve", "Multiple customers", "A specific customer"],
        ["Design for", "Reusability", "Customer-specific needs"],
        ["Cadence", "Continuous releases", "Milestones / releases"],
        ["Feedback", "User feedback  ·  product-market fit", "Client feedback  ·  customer satisfaction"],
    ]
    add_table(s, 0.55, 1.28, 12.25, 4.55, rows, [2.5, 4.875, 4.875],
              [NAVY, TEAL_S, AMBER_S], [WHITE, TEAL_D, RGBColor(0x8A, 0x5B, 0x12)])
    bar(s, 0.55, 6.0, 12.25, 0.92, NAVY,
        "Both require:  Quality  ·  Security  ·  Maintainability  ·  Good UX  ·  Reliable delivery  ·  Clear communication",
        15, CREAM)
    footer(s, 4)
    notes(s, "60s. Walk a few rows, not all. Different priorities do not mean different quality. The foundation bar is the point: quality, security, maintainability, UX, reliable delivery, clear communication apply to both. We do not lower the bar when a client is waiting.")

    # ------------------------------------------------------------------ 5
    s = prs.slides.add_slide(blank)
    slide_bg(s)
    kicker(s, "Development")
    heading(s, "What this means for development", y=0.52, size=28)

    rrect(s, 0.55, 1.35, 6.0, 4.55, PAPER, LINE, 0.05)
    rect(s, 0.55, 1.35, 6.0, 0.08, TEAL)
    tb(s, 0.8, 1.55, 5.5, 0.3, "PRODUCT  —  questions we ask", 13, TEAL_D, True)
    bullets(s, 0.8, 2.0, 5.5, 3.6, [
        "Is this scalable and reusable?",
        "Will this affect existing users?",
        "How will this support future features?",
        "Does this fit the product architecture?",
        "Are we creating technical debt?",
    ], 15, INK, 10)

    rrect(s, 6.8, 1.35, 6.0, 4.55, PAPER, LINE, 0.05)
    rect(s, 6.8, 1.35, 6.0, 0.08, AMBER)
    tb(s, 7.05, 1.55, 5.5, 0.3, "SAAS  —  questions we ask", 13, AMBER, True)
    bullets(s, 7.05, 2.0, 5.5, 3.6, [
        "What exactly is in the agreed scope?",
        "Is this requirement customer-specific?",
        "Can we use configuration instead of hard-coding?",
        "Could this affect other customers?",
        "Can this capability be reused later?",
        "What are the integration requirements?",
    ], 15, INK, 8)

    bar(s, 0.55, 6.1, 12.25, 0.82, NAVY,
        "Product: build for the future.     SaaS: solve today’s customer problem without damaging tomorrow’s product.",
        15, CREAM)
    footer(s, 5)
    notes(s, "70s. Same craft, different questions. Product: scale, reuse, existing users, architecture, debt. SaaS: scope, customer-specific vs shared, configure don’t hard-code, other tenants, reuse later, integrations. Principle: solve today’s problem without damaging tomorrow’s product.")

    # ------------------------------------------------------------------ 6
    s = prs.slides.add_slide(blank)
    slide_bg(s)
    kicker(s, "QA  ·  Design  ·  Content")
    heading(s, "What this means for QA, design & content", y=0.52, size=24)

    cols = [
        ("QA", TEAL,
         "PRODUCT", ["Regression", "Existing users & platforms", "Backward compatibility", "Long-term stability"],
         "SAAS", ["Customer-specific workflows", "Acceptance criteria", "Business scenarios & UAT", "Customer acceptance"]),
        ("UI / UX", RGBColor(0x4B, 0x5D, 0x8A),
         "PRODUCT", ["Consistency", "Design system", "Reusability & accessibility", "Product identity"],
         "SAAS", ["Customer workflows", "Business users", "Branding where applicable", "Usability for their process"]),
        ("CONTENT", AMBER,
         "PRODUCT", ["Consistent terminology", "UX content & help docs", "Release notes", "Localization"],
         "SAAS", ["Customer terminology", "User manuals & training", "Business-specific docs", "UAT / support materials"]),
    ]
    for i, (title, col, a, al, b, bl) in enumerate(cols):
        x = 0.45 + i * 4.25
        rrect(s, x, 1.28, 4.08, 4.72, PAPER, LINE, 0.05)
        tb(s, x + 0.2, 1.4, 3.7, 0.32, title, 16, col, True, "Georgia")
        tb(s, x + 0.2, 1.8, 3.7, 0.25, a, 11, TEAL_D, True)
        bullets(s, x + 0.2, 2.08, 3.7, 1.55, al, 13, INK, 5)
        tb(s, x + 0.2, 3.7, 3.7, 0.25, b, 11, AMBER, True)
        bullets(s, x + 0.2, 3.98, 3.7, 1.7, bl, 13, INK, 5)

    bar(s, 0.55, 6.15, 12.25, 0.75, NAVY,
        "Do not allow every customer customization to destroy product consistency.", 16, CREAM)
    footer(s, 6)
    notes(s, "70s. Three crafts, two lenses. QA: regression and stability vs workflows, UAT, acceptance. Design: design system and identity vs customer process and branding — without a new product per logo. Content: product terminology and help vs customer language, training, UAT docs. Principle: customization must not destroy consistency.")

    # ------------------------------------------------------------------ 7
    s = prs.slides.add_slide(blank)
    slide_bg(s)
    kicker(s, "Marketing  ·  Project / Product management")
    heading(s, "What this means for marketing & PM", y=0.52, size=26)

    # marketing
    rrect(s, 0.45, 1.28, 6.15, 3.35, PAPER, LINE, 0.05)
    tb(s, 0.7, 1.4, 5.7, 0.28, "MARKETING", 12, TEAL_D, True)
    tb(s, 0.7, 1.72, 5.7, 0.55, "Product: “How do we get the market to adopt our product?”", 14, NAVY, True, "Georgia")
    tb(s, 0.7, 2.3, 5.7, 0.7, "Positioning  ·  target users  ·  benefits  ·  brand  ·  acquisition  ·  growth", 13, MUTED)
    tb(s, 0.7, 3.05, 5.7, 0.55, "SaaS: “How do we show we can solve business problems?”", 14, NAVY, True, "Georgia")
    tb(s, 0.7, 3.65, 5.7, 0.7, "Industry solutions  ·  customer success  ·  case studies  ·  outcomes  ·  portfolio  ·  sales enablement", 13, MUTED)

    rrect(s, 6.75, 1.28, 6.15, 3.35, PAPER, LINE, 0.05)
    tb(s, 7.0, 1.4, 5.7, 0.28, "PROJECT  /  PRODUCT MANAGEMENT", 12, AMBER, True)
    tb(s, 7.0, 1.72, 5.7, 0.4, "Product focuses on", 14, NAVY, True, "Georgia")
    tb(s, 7.0, 2.15, 5.7, 0.85, "Vision  ·  roadmap  ·  prioritization  ·  user value  ·  product metrics  ·  long-term strategy", 13, MUTED)
    tb(s, 7.0, 3.05, 5.7, 0.4, "SaaS focuses on", 14, NAVY, True, "Georgia")
    tb(s, 7.0, 3.5, 5.7, 0.9, "Scope  ·  requirements  ·  timeline  ·  dependencies  ·  expectations  ·  change management  ·  delivery  ·  client communication", 13, MUTED)

    rrect(s, 0.55, 4.85, 12.25, 1.95, NAVY, rad=0.05)
    tb(s, 0.85, 5.08, 11.7, 0.28, "KEY MESSAGE", 12, MINT, True)
    tb(s, 0.85, 5.42, 11.7, 0.5, "Product management optimizes product value.", 20, WHITE, True, "Georgia")
    tb(s, 0.85, 5.95, 11.7, 0.55, "SaaS project management optimizes customer value + delivery.", 20, WHITE, True, "Georgia")
    footer(s, 7)
    notes(s, "60–70s. Marketing: adoption of our product vs proof we can solve a business problem. PM: vision, roadmap, metrics vs scope, timeline, change, client communication. Key line: product management optimizes product value; SaaS PM optimizes customer value plus delivery. Both are needed in one company.")

    # ------------------------------------------------------------------ 8
    s = prs.slides.add_slide(blank)
    slide_bg(s)
    kicker(s, "The most important decision")
    heading(s, "Customization vs productization", y=0.52, size=28)
    tb(s, 0.55, 1.2, 12.2, 0.35, "A client asks for a feature. Do not immediately assume: “Build exactly what they asked for.”", 15, MUTED)

    qs = [
        (TEAL, "Question 1", "Is this unique to this customer?", "→  Consider customization"),
        (AMBER, "Question 2", "Could other customers need this?", "→  Consider a reusable platform capability"),
        (NAVY2, "Question 3", "Does this have strong product / market value?", "→  Consider a product feature"),
    ]
    for i, (col, q, body, ans) in enumerate(qs):
        x = 0.55 + i * 4.2
        rrect(s, x, 1.7, 4.0, 2.15, PAPER, LINE, 0.05)
        rect(s, x, 1.7, 4.0, 0.08, col)
        tb(s, x + 0.22, 1.9, 3.55, 0.25, q.upper(), 11, col, True)
        tb(s, x + 0.22, 2.22, 3.55, 0.7, body, 16, NAVY, True, "Georgia")
        tb(s, x + 0.22, 3.05, 3.55, 0.55, ans, 13, MUTED)

    # decision flow
    rrect(s, 0.55, 4.05, 12.25, 1.85, PAPER, LINE, 0.05)
    tb(s, 0.8, 4.18, 11.8, 0.25, "DECISION FLOW", 11, TEAL_D, True)
    boxes = [
        (0.8, "Customer requirement"),
        (4.55, "Evaluate value + reusability + product fit + technical impact"),
        (8.95, "Customize  /  Platform  /  Product"),
    ]
    for i, (x, label) in enumerate(boxes):
        rrect(s, x, 4.55, 3.45 if i != 1 else 4.15, 1.05, TEAL_S if i != 2 else NAVY, rad=0.08)
        tb(s, x + 0.1, 4.7, (3.25 if i != 1 else 3.95), 0.8, label, 13, NAVY if i != 2 else WHITE, True, align=PP_ALIGN.CENTER, anchor="ctr")
        if i < 2:
            nx = boxes[i + 1][0]
            arrow_r(s, x + (3.45 if i != 1 else 4.15) + 0.02, 4.9, 0.22, 0.2)

    bar(s, 0.55, 6.08, 12.25, 0.82, NAVY,
        "The goal is not to reject customer requirements.  It is to turn them into sustainable solutions.",
        15, CREAM)
    footer(s, 8)
    notes(s, "70s. Slowest slide. A client request is a question, not an order to copy. Three tests: unique → customize; others need it → platform capability; market value → product feature. Flow: requirement → evaluate business value, reusability, product value, technical impact → choose the path. Goal: sustainable solutions, not rejection.")

    # ------------------------------------------------------------------ 9
    s = prs.slides.add_slide(blank)
    slide_bg(s)
    kicker(s, "The opportunity")
    heading(s, "Learn from SaaS to improve our products", y=0.52, size=26)

    rrect(s, 0.55, 1.32, 5.7, 2.55, PAPER, LINE, 0.05)
    rect(s, 0.55, 1.32, 5.7, 0.08, TEAL)
    tb(s, 0.8, 1.52, 5.2, 0.3, "PRODUCT  →  SAAS", 12, TEAL_D, True)
    tb(s, 0.8, 1.88, 5.2, 0.4, "Our product experience provides", 15, NAVY, True, "Georgia")
    tb(s, 0.8, 2.35, 5.2, 1.25, "Technology  ·  Components  ·  Architecture  ·  Domain knowledge  ·  Processes", 14, MUTED)

    rrect(s, 7.1, 1.32, 5.7, 2.55, PAPER, LINE, 0.05)
    rect(s, 7.1, 1.32, 5.7, 0.08, AMBER)
    tb(s, 7.35, 1.52, 5.2, 0.3, "SAAS  →  PRODUCT", 12, AMBER, True)
    tb(s, 7.35, 1.88, 5.2, 0.4, "Customer projects provide", 15, NAVY, True, "Georgia")
    tb(s, 7.35, 2.35, 5.2, 1.25, "Real business problems  ·  New use cases  ·  Industry knowledge  ·  Feedback  ·  Feature ideas", 14, MUTED)

    loop = [
        ("01", "Product"),
        ("02", "Technology + experience"),
        ("03", "SaaS / client solutions"),
        ("04", "Customer problems + learning"),
        ("05", "Reusable capabilities"),
        ("06", "Stronger products"),
    ]
    for i, (num, label) in enumerate(loop):
        x = 0.45 + i * 2.14
        rrect(s, x, 4.1, 2.02, 1.55, PAPER, LINE, 0.08)
        tb(s, x + 0.08, 4.22, 1.86, 0.35, num, 16, TEAL, True, "Georgia", PP_ALIGN.CENTER)
        tb(s, x + 0.08, 4.58, 1.86, 0.9, label, 13, NAVY, True, align=PP_ALIGN.CENTER)
        if i < 5:
            arrow_r(s, x + 1.98, 4.7, 0.2, 0.18)

    bar(s, 0.55, 5.9, 12.25, 0.95, NAVY,
        "SaaS projects can become a source of product innovation — not just project revenue.",
        16, CREAM)
    footer(s, 9)
    notes(s, "60s. This is the optimistic slide. Product feeds SaaS with technology and process. SaaS feeds product with real problems and ideas. Walk the loop: product → tech → client solutions → learning → reusable capabilities → stronger products. SaaS is a source of innovation, not only revenue.")

    # ------------------------------------------------------------------ 10
    s = prs.slides.add_slide(blank)
    slide_bg(s, dark=True)
    kicker(s, "How we work now", dark=True)
    heading(s, "One company. Two business models. One standard.", True, 0.52, 26)

    pillars = [
        (TEAL, "PRODUCT", "Think long-term"),
        (AMBER, "SAAS", "Think customer"),
        (MINT, "BOTH", "Think quality"),
    ]
    for i, (col, tag, line) in enumerate(pillars):
        x = 0.55 + i * 4.2
        rrect(s, x, 1.45, 4.0, 1.85, SOFT, RGBColor(0x2A, 0x48, 0x68), 0.06)
        tb(s, x + 0.25, 1.65, 3.5, 0.3, tag, 12, col, True)
        tb(s, x + 0.25, 2.05, 3.5, 0.9, line, 24, WHITE, True, "Georgia")

    rrect(s, 0.55, 3.55, 12.25, 1.45, RGBColor(0x0A, 0x16, 0x2A), rad=0.05)
    tb(s, 0.85, 3.72, 11.7, 0.28, "OUR GOAL", 12, MINT, True)
    tb(s, 0.85, 4.08, 11.7, 0.65, "Customer value   +   Product value   +   Business value", 24, WHITE, True, "Georgia")

    tb(s, 0.55, 5.25, 12.25, 0.9,
       "Whether we are building our own product or solving a customer’s problem, we should build software that is valuable, maintainable, scalable, and sustainable.",
       16, RGBColor(0xC9, 0xD4, 0xE0))
    tb(s, 0.55, 6.25, 12.25, 0.55, "One company   ·   Two business models   ·   One standard of quality", 18, MINT, True, "Georgia")
    footer(s, 10, dark=True)
    notes(s, "45–60s. Close as a shared standard, not a mandate. Product thinks long-term. SaaS thinks customer. Both think quality. Goal: customer value + product value + business value. Final line: valuable, maintainable, scalable, sustainable — whether it is our product or a customer’s problem. One company, two models, one standard.")

    out = "/workspace/product-vs-saas/Product-vs-SaaS.pptx"
    prs.save(out)
    print("saved", out, "slides", len(prs.slides))


if __name__ == "__main__":
    build()
