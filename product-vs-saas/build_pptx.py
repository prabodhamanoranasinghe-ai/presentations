#!/usr/bin/env python3
"""Build the Product vs SaaS internal briefing as a 16:9 PowerPoint file."""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import nsmap, qn
from pptx.oxml import parse_xml
from pptx.util import Emu, Inches, Pt
from lxml import etree

# --- palette ---
NAVY = RGBColor(0x0C, 0x1B, 0x33)
NAVY2 = RGBColor(0x16, 0x30, 0x50)
TEAL = RGBColor(0x12, 0x99, 0x8D)
TEAL_D = RGBColor(0x0C, 0x6F, 0x67)
TEAL_S = RGBColor(0xE5, 0xF6, 0xF3)
AMBER = RGBColor(0xC9, 0x84, 0x2A)
AMBER_S = RGBColor(0xFB, 0xF1, 0xDE)
CORAL = RGBColor(0xC4, 0x5C, 0x4A)
CORAL_S = RGBColor(0xFB, 0xEC, 0xEA)
SAND = RGBColor(0xF4, 0xEF, 0xE6)
PAPER = RGBColor(0xFF, 0xFD, 0xF9)
INK = RGBColor(0x14, 0x20, 0x33)
MUTED = RGBColor(0x5B, 0x6B, 0x7C)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xD9, 0xE0, 0xE8)
CREAM = RGBColor(0xF4, 0xEF, 0xE6)
MINT = RGBColor(0x7E, 0xE0, 0xD4)

W = Inches(13.333)
H = Inches(7.5)
SLIDE_W = 13.333
SLIDE_H = 7.5


def set_run(run, size, color, bold=False, name="Calibri", italic=False):
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    latin = rPr.find(qn("a:latin"))
    if latin is None:
        latin = etree.SubElement(rPr, qn("a:latin"))
    latin.set("typeface", name)
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", name)


def _fill(shape, color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def _fill_line(shape, fill, line_color=None, line_pt=1):
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_pt)


def rect(slide, l, t, w, h, color):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    _fill(s, color)
    s.shadow.inherit = False
    return s


def rrect(slide, l, t, w, h, color, line=None, radius=0.08):
    s = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h)
    )
    _fill_line(s, color, line, 1.25)
    try:
        s.adjustments[0] = radius
    except Exception:
        pass
    s.shadow.inherit = False
    return s


def tb(slide, l, t, w, h, text, size, color, bold=False, name="Calibri", align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False):
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    try:
        tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}[anchor])
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    set_run(run, size, color, bold, name, italic)
    return box


def tb_multi(slide, l, t, w, h, lines, anchor=MSO_ANCHOR.TOP):
    """lines: list of (text, size, color, bold, name, space_after_pt, align)"""
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    try:
        tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}[anchor])
    except Exception:
        pass
    for i, item in enumerate(lines):
        text, size, color, bold = item[0], item[1], item[2], item[3]
        name = item[4] if len(item) > 4 else "Calibri"
        after = item[5] if len(item) > 5 else 6
        align = item[6] if len(item) > 6 else PP_ALIGN.LEFT
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(after)
        run = p.add_run()
        run.text = text
        set_run(run, size, color, bold, name)
    return box


def bullets(slide, l, t, w, h, items, size=14, color=MUTED, bullet_color=TEAL):
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(8)
        p.level = 0
        run = p.add_run()
        run.text = "●  " + item
        set_run(run, size, color, False, "Calibri")
    return box


def footer(slide, n, dark=False):
    color = RGBColor(0x9B, 0xB0, 0xC4) if dark else MUTED
    tb(slide, 0.55, 7.18, 8.5, 0.24, "Product vs SaaS  ·  Internal briefing", 11, color)
    tb(slide, 11.4, 7.18, 1.4, 0.24, f"{n}  /  10", 11, color, align=PP_ALIGN.RIGHT)


def kicker(slide, text, y=0.32, dark=False):
    bar = rect(slide, 0.55, y + 0.07, 0.28, 0.07, MINT if dark else TEAL)
    tb(slide, 0.95, y, 11.5, 0.28, text.upper(), 11, MINT if dark else TEAL_D, True)


def title(slide, text, y=0.58, dark=False, size=28, w=12.2):
    tb(slide, 0.55, y, w, 0.85, text, size, WHITE if dark else NAVY, True, "Georgia")


def add_table(slide, l, t, w, h, rows, col_widths, header_fills, header_colors):
    table_shape = slide.shapes.add_table(len(rows), len(rows[0]), Inches(l), Inches(t), Inches(w), Inches(h))
    table = table_shape.table
    for i, cw in enumerate(col_widths):
        table.columns[i].width = Inches(cw)
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            run = p.add_run()
            run.text = val
            is_header = r == 0
            is_label = c == 0 and r > 0
            if is_header:
                set_run(run, 11, header_colors[c], True, "Calibri")
                cell.fill.solid()
                cell.fill.fore_color.rgb = header_fills[c]
            else:
                set_run(run, 13, NAVY if is_label else INK, is_label, "Calibri")
                cell.fill.solid()
                cell.fill.fore_color.rgb = PAPER if r % 2 else RGBColor(0xF7, 0xF4, 0xEE)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            # margins
            for el in cell._tc.iter():
                if el.tag == qn("a:tcPr"):
                    el.set("marL", str(int(Inches(0.12))))
                    el.set("marR", str(int(Inches(0.12))))
                    el.set("marT", str(int(Inches(0.08))))
                    el.set("marB", str(int(Inches(0.08))))
    # remove table borders visually by setting thin line
    tbl = table._tbl
    tblPr = tbl.find(qn("a:tblPr"))
    if tblPr is None:
        tblPr = etree.SubElement(tbl, qn("a:tblPr"))
    borders = """
    <a:tblBorders xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:left w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="D9E0E8"/></a:solidFill><a:prstDash val="solid"/></a:left>
      <a:right w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="D9E0E8"/></a:solidFill><a:prstDash val="solid"/></a:right>
      <a:top w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="D9E0E8"/></a:solidFill><a:prstDash val="solid"/></a:top>
      <a:bottom w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="D9E0E8"/></a:solidFill><a:prstDash val="solid"/></a:bottom>
      <a:insideH w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="D9E0E8"/></a:solidFill><a:prstDash val="solid"/></a:insideH>
      <a:insideV w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="D9E0E8"/></a:solidFill><a:prstDash val="solid"/></a:insideV>
    </a:tblBorders>
    """
    existing = tblPr.find(qn("a:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(parse_xml(borders))
    return table_shape


def chip(slide, l, t, w, text):
    rrect(slide, l, t, w, 0.38, RGBColor(0x1A, 0x33, 0x52), RGBColor(0x3A, 0x58, 0x78), 0.5)
    tb(slide, l, t + 0.04, w, 0.32, text, 12, CREAM, False, align=PP_ALIGN.CENTER)


def build():
    prs = Presentation()
    prs.slide_width = W
    prs.slide_height = H
    blank = prs.slide_layouts[6]

    # ========== SLIDE 1 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "Internal strategy briefing  ·  10 minutes", 0.42, dark=True)
    tb(s, 0.55, 1.35, 12.2, 1.15, "Product vs SaaS", 54, WHITE, True, "Georgia")
    tb(s, 0.55, 2.5, 12.2, 0.5, "Two different ways of building software", 24, RGBColor(0xD7, 0xE3, 0xEE))
    tb(
        s, 0.55, 3.2, 11.4, 1.05,
        "We are a product company expanding into SaaS and client software. Same craft. Different constraints. The goal is to deliver for clients without fragmenting the product.",
        16, RGBColor(0xC9, 0xD4, 0xE0),
    )
    labels = ["Engineering", "QA", "UI / UX", "Content", "Marketing", "Management"]
    widths = [1.55, 0.85, 1.2, 1.25, 1.4, 1.55]
    x = 0.55
    for lab, w in zip(labels, widths):
        chip(s, x, 4.55, w, lab)
        x += w + 0.14
    tb(s, 0.55, 6.55, 10, 0.35, "From product company  →  product + SaaS company", 15, RGBColor(0x9B, 0xB0, 0xC4))
    footer(s, 1, dark=True)

    # ========== SLIDE 2 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, SAND)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "Why this conversation now")
    title(s, "Same company. Two operating systems.", 0.58, size=28)
    tb(s, 0.55, 1.35, 12.0, 0.4, "We are not replacing product work. We are adding a second way of committing, building, and measuring success.", 15, MUTED)

    rrect(s, 0.55, 1.9, 5.55, 2.35, PAPER, LINE, 0.06)
    rect(s, 0.55, 1.9, 5.55, 0.1, TEAL)
    tb(s, 0.8, 2.12, 5.1, 0.25, "WHERE WE ARE STRONG", 11, TEAL_D, True)
    tb(s, 0.8, 2.4, 5.1, 0.4, "Product company", 20, NAVY, True, "Georgia")
    tb(s, 0.8, 2.9, 5.05, 1.1, "We decide the roadmap. We build for a market. Success is adoption, retention, and a platform that compounds.", 14, MUTED)

    # arrow
    arr = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(6.25), Inches(2.85), Inches(0.85), Inches(0.38))
    _fill(arr, TEAL)
    arr.shadow.inherit = False

    rrect(s, 7.25, 1.9, 5.55, 2.35, PAPER, LINE, 0.06)
    rect(s, 7.25, 1.9, 5.55, 0.1, AMBER)
    tb(s, 7.5, 2.12, 5.1, 0.25, "WHERE WE ARE EXPANDING", 11, AMBER, True)
    tb(s, 7.5, 2.4, 5.1, 0.4, "Product + client SaaS", 20, NAVY, True, "Georgia")
    tb(s, 7.5, 2.9, 5.05, 1.1, "We still own a product — and we also deliver under contracts, dates, and acceptance criteria.", 14, MUTED)

    cards = [
        ("Keep", "Product taste, architecture discipline, one coherent user experience."),
        ("Add", "Change control, tenant isolation, UAT, SLAs, and sales-to-delivery handoff."),
        ("Avoid", "Becoming a services shop that rebuilds a new product for every logo."),
    ]
    for i, (h, body) in enumerate(cards):
        x = 0.55 + i * 4.2
        rrect(s, x, 4.5, 4.0, 2.25, PAPER, LINE, 0.06)
        tb(s, x + 0.25, 4.68, 3.5, 0.4, h, 18, NAVY, True, "Georgia")
        tb(s, x + 0.25, 5.15, 3.5, 1.35, body, 14, MUTED)
    footer(s, 2)

    # ========== SLIDE 3 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, SAND)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "The difference")
    title(s, "Two ways of building — side by side", 0.58, size=28)
    rows = [
        ["", "PRODUCT DEVELOPMENT", "SAAS / CLIENT DEVELOPMENT"],
        ["Who we serve", "A market of users we may never meet", "A named client — then a market that looks like them"],
        ["Who owns the roadmap", "Us, informed by usage and research", "The contract, plus a change-request path"],
        ["“Done” means", "Users get value in production", "Client accepts the milestone / UAT"],
        ["Cadence", "Continuous release, learn, iterate", "SOW → sprint → milestone → sign-off"],
        ["Quality bar", "Platform health over years", "Acceptance criteria, SLAs, data isolation"],
        ["Saying no", "A core product skill", "Possible — through scope and CRs, not hallway deals"],
    ]
    add_table(
        s, 0.55, 1.55, 12.25, 5.35, rows,
        [2.55, 4.85, 4.85],
        [NAVY, TEAL_S, AMBER_S],
        [WHITE, TEAL_D, RGBColor(0x8A, 0x5B, 0x12)],
    )
    footer(s, 3)

    # ========== SLIDE 4 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, SAND)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "How priorities change")
    title(s, "When a client sits across the table, the clock is real.", 0.58, size=26)

    shifts = [
        ("PRODUCT DEFAULT", "Ship when the experience is right", "ALSO NOW", "Ship when we promised — then iterate inside the contract"),
        ("PRODUCT DEFAULT", "Best for most users", "ALSO NOW", "Right for this client, reusable for the next"),
        ("PRODUCT DEFAULT", "Discovery can change the plan", "ALSO NOW", "Discovery happens before we sign — or it is a CR"),
        ("PRODUCT DEFAULT", "Feature quality and craft", "ALSO NOW", "Scope, budget, sign-off, and operability"),
    ]
    for i, (a, b, c, d) in enumerate(shifts):
        y = 1.55 + i * 1.12
        rrect(s, 0.55, y, 12.25, 1.02, PAPER, LINE, 0.05)
        tb(s, 0.8, y + 0.12, 4.7, 0.22, a, 10, MUTED, True)
        tb(s, 0.8, y + 0.38, 4.7, 0.5, b, 16, MUTED)
        arr = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(5.7), Inches(y + 0.34), Inches(0.7), Inches(0.32))
        _fill(arr, TEAL)
        arr.shadow.inherit = False
        tb(s, 6.6, y + 0.12, 5.9, 0.22, c, 10, TEAL_D, True)
        tb(s, 6.6, y + 0.38, 5.9, 0.5, d, 16, NAVY, True)
    rrect(s, 0.55, 6.1, 12.25, 0.85, NAVY, radius=0.05)
    tb(s, 0.8, 6.28, 11.8, 0.55, "Non-negotiable in both models:  security, tenant isolation, and a stable core.  Speed never buys a fork of the company.", 15, CREAM)
    footer(s, 4)

    # ========== SLIDE 5 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, SAND)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "Development in practice")
    title(s, "Configure the product. Don’t fork the company.", 0.58, size=26)

    rrect(s, 0.55, 1.55, 6.0, 3.15, PAPER, LINE, 0.05)
    rect(s, 0.55, 1.55, 6.0, 0.1, TEAL)
    tb(s, 0.8, 1.78, 5.5, 0.28, "PRODUCT MUSCLE  —  KEEP THIS", 12, TEAL_D, True)
    bullets(s, 0.8, 2.15, 5.5, 2.3, [
        "One codebase, modules, feature flags",
        "Multi-tenant by default (or a clear isolation model)",
        "Backward-compatible APIs",
        "Definition of Done includes logs, metrics, rollback",
    ], 15, INK)

    rrect(s, 6.8, 1.55, 6.0, 3.15, PAPER, LINE, 0.05)
    rect(s, 6.8, 1.55, 6.0, 0.1, CORAL)
    tb(s, 7.05, 1.78, 5.5, 0.28, "CLIENT TRAP  —  STOP THIS", 12, CORAL, True)
    bullets(s, 7.05, 2.15, 5.5, 2.3, [
        "Client-named branches that never merge",
        'Hardcoded  if (client === "ACME")  in core flows',
        "One-off schemas, reports, and “just this once” screens",
        "“We’ll clean it up after go-live”",
    ], 15, INK)

    rrect(s, 0.55, 4.9, 12.25, 1.95, NAVY, radius=0.05)
    tb(s, 0.8, 5.05, 1.7, 0.4, "Example", 18, MINT, True, "Georgia")
    tb(s, 2.6, 5.08, 4.7, 0.28, "WRONG", 11, RGBColor(0xF0, 0xA8, 0x98), True)
    tb(s, 2.6, 5.38, 4.7, 1.2, "Client A wants a 5-step approval. We hardcode five steps, named after their departments.", 14, RGBColor(0xD5, 0xDE, 0xE8))
    tb(s, 7.6, 5.08, 4.8, 0.28, "RIGHT", 11, MINT, True)
    tb(s, 7.6, 5.38, 4.8, 1.2, "Build a workflow engine. Client A gets a 5-step template. Client B gets 3 steps. The product gains Approvals.", 14, RGBColor(0xD5, 0xDE, 0xE8))
    footer(s, 5)

    # ========== SLIDE 6 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, SAND)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "QA  ·  Design  ·  Content  ·  Marketing")
    title(s, "Same teams. Different lens on the work.", 0.58, size=26)

    depts = [
        (TEAL, "QA", "Two test packs",
         "Product: platform regression, automation, exploratory.\n\nClient: UAT scripts, tenant isolation, acceptance evidence.\n\nA core search bug is everyone’s P1. A label typo on Client B’s invoice is a client defect — not a product-wide hotfix."),
        (RGBColor(0x4B, 0x5D, 0x8A), "UX", "Theme, don’t reinvent",
         "Product: one design system, one mental model.\n\nClient: logo, color, density, locale — via tokens.\n\nA hospital wants “clinical density.” That is a density theme + information pattern — not a second application."),
        (AMBER, "WR", "One story, many packs",
         "Product: help center, release notes, stable narrative.\n\nClient: SOW language, UAT guides, runbooks tied to the contract.\n\nDo not rewrite the product story for every RFP. Keep a core story + industry one-pagers."),
        (CORAL, "MKT", "Proof, then productize",
         "Product: category, inbound, product-led motion.\n\nClient: case studies, vertical pages, sales enablement.\n\n“We built X for Client Y” becomes “we offer X for this industry” — only after it is a named capability."),
    ]
    for i, (col, code, head, body) in enumerate(depts):
        x = 0.45 + i * 3.2
        rrect(s, x, 1.55, 3.05, 5.25, PAPER, LINE, 0.05)
        badge = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + 0.2), Inches(1.75), Inches(0.55), Inches(0.4))
        _fill(badge, col)
        badge.shadow.inherit = False
        tb(s, x + 0.2, 1.8, 0.55, 0.32, code[:2] if code != "MKT" else "MK", 11, WHITE, True, align=PP_ALIGN.CENTER)
        tb(s, x + 0.2, 2.28, 2.65, 0.28, code if code not in ("WR",) else "CONTENT", 11, col, True)
        tb(s, x + 0.2, 2.52, 2.65, 0.55, head, 16, NAVY, True, "Georgia")
        tb(s, x + 0.2, 3.15, 2.65, 3.4, body, 12, MUTED)
    footer(s, 6)

    # ========== SLIDE 7 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, SAND)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "The decision that protects the company")
    title(s, "Customization vs productization", 0.58, size=28)
    tb(s, 0.55, 1.35, 12, 0.35, "Don’t ask “can we build it?”  Ask “where should it live?”", 16, MUTED)

    cols7 = [
        (CORAL, "1  ·  CUSTOMIZE", "One client, one time",
         "Unique code or process. Use only for legal, data, or true one-offs.",
         "Watch: snowflake clients, unmaintainable forks, support that never ends."),
        (AMBER, "2  ·  CONFIGURE  ·  DEFAULT", "Same product, different settings",
         "Flags, templates, roles, workflows, branding, integrations.",
         "This is the default answer to almost every client request."),
        (TEAL, "3  ·  PRODUCTIZE", "A capability we can sell twice",
         "Named, documented, tested, priced, and on the roadmap.",
         "This is how client work makes the product stronger."),
    ]
    for i, (col, tag, head, body, foot) in enumerate(cols7):
        x = 0.55 + i * 4.2
        rrect(s, x, 1.85, 4.0, 3.85, PAPER, LINE if i != 1 else AMBER, 0.05)
        rect(s, x, 1.85, 4.0, 0.1, col)
        tb(s, x + 0.25, 2.1, 3.5, 0.3, tag, 12, col, True)
        tb(s, x + 0.25, 2.5, 3.5, 0.85, head, 20, NAVY, True, "Georgia")
        tb(s, x + 0.25, 3.45, 3.5, 1.0, body, 14, MUTED)
        tb(s, x + 0.25, 4.55, 3.5, 0.9, foot, 14, NAVY, True)
    rrect(s, 0.55, 5.9, 12.25, 0.95, NAVY, radius=0.05)
    tb(s, 0.8, 6.1, 11.8, 0.6, "Filter: Would a second client pay for this in 6–12 months?  Is it a rule/workflow, or a one-off integration?  Can it be a setting, template, or module — not a fork?", 14, CREAM)
    footer(s, 7)

    # ========== SLIDE 8 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, SAND)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "Turning client pressure into product strength")
    title(s, "How a client requirement becomes a capability", 0.58, size=24)

    steps = [
        ("01", "Intake", "Sales, AM, or PM captures the ask against the contract — not a Slack promise."),
        ("02", "Classify", "In 48 hours: customize, configure, productize, or out of scope."),
        ("03", "Build in layer", "Overlay, config, or core. Never a client-named branch to production."),
        ("04", "Name & prove", "If we cannot name it without the client’s name, it is not a product yet."),
        ("05", "Package", "Docs, QA pack, pricing, one-pager — then offer it to the next client."),
    ]
    for i, (num, head, body) in enumerate(steps):
        x = 0.4 + i * 2.58
        rrect(s, x, 1.55, 2.45, 2.85, PAPER, LINE, 0.05)
        tb(s, x + 0.15, 1.68, 2.15, 0.4, num, 22, TEAL, True, "Georgia")
        tb(s, x + 0.15, 2.15, 2.15, 0.45, head, 15, NAVY, True)
        tb(s, x + 0.15, 2.65, 2.15, 1.5, body, 12, MUTED)
        if i < 4:
            arr = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 2.42), Inches(2.75), Inches(0.18), Inches(0.18))
            _fill(arr, TEAL)
            arr.shadow.inherit = False

    examples = [
        ("ERP export for Client X", "Becomes an ERP connector framework + an X adapter. Next client buys “connectors,” not a rewrite."),
        ("Hospital Y dashboard", "Becomes role-based dashboard templates for clinical ops — a density theme, not a new app."),
        ("Client Z approval chain", "Becomes a configurable workflow engine. Z is tenant config. Approvals is the product."),
    ]
    for i, (head, body) in enumerate(examples):
        x = 0.55 + i * 4.2
        rrect(s, x, 4.6, 4.0, 2.15, PAPER, LINE, 0.05)
        tb(s, x + 0.22, 4.75, 3.55, 0.5, head, 15, NAVY, True, "Georgia")
        tb(s, x + 0.22, 5.3, 3.55, 1.25, body, 13, MUTED)
    footer(s, 8)

    # ========== SLIDE 9 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, SAND)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "From Monday")
    title(s, "What each department should actually do", 0.58, size=26)

    play = [
        (TEAL, "ENGINEERING", "Protect the core", "Client work ships as modules or config. Architecture review before we say yes."),
        (TEAL, "QA", "Two packs, always", "Platform regression + client UAT. Isolation tests are non-negotiable on every tenant."),
        (TEAL, "DESIGN", "Extend tokens", "Brand and density through the design system. Resist one-off screens."),
        (AMBER, "CONTENT", "Trace the contract", "Core help stays stable. Client guides map to SOW clauses and UAT scripts."),
        (AMBER, "MARKETING", "Sell the second time", "Case study only when the capability can be offered to others. Enable sales with named modules."),
        (AMBER, "MANAGEMENT", "Dual scoreboard", "Product adoption and on-time client delivery. Every SOW funds the platform tax."),
    ]
    for i, (col, tag, head, body) in enumerate(play):
        r, c = divmod(i, 3)
        x = 0.55 + c * 4.2
        y = 1.5 + r * 2.15
        rrect(s, x, y, 4.0, 2.0, PAPER, LINE, 0.05)
        tb(s, x + 0.22, y + 0.15, 3.55, 0.25, tag, 11, col, True)
        tb(s, x + 0.22, y + 0.42, 3.55, 0.4, head, 16, NAVY, True, "Georgia")
        tb(s, x + 0.22, y + 0.9, 3.55, 0.9, body, 13, MUTED)
    rrect(s, 0.55, 5.9, 12.25, 0.95, NAVY, radius=0.05)
    tb(s, 0.8, 6.1, 11.8, 0.6, "Three guardrails:  no hallway scope  ·  every custom line item has an expiry or a productization path  ·  we do not start work we cannot support", 14, CREAM)
    footer(s, 9)

    # ========== SLIDE 10 ==========
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    rect(s, 0, 0, SLIDE_W, 0.08, TEAL)
    kicker(s, "How we work now", dark=True)
    title(s, "We are not choosing between product and SaaS.", 0.58, True, 26)
    tb(s, 0.55, 1.4, 12, 0.4, "We are learning to turn client pressure into product strength.", 16, RGBColor(0xC9, 0xD4, 0xE0))

    principles = [
        ("01", "One platform, many configurations"),
        ("02", "Client success without product fragmentation"),
        ("03", "Every custom ask is a product signal"),
        ("04", "Contracts get change control; the product gets a roadmap"),
        ("05", "Measure both: adoption and delivery"),
    ]
    for i, (num, text) in enumerate(principles):
        y = 1.95 + i * 0.72
        rrect(s, 0.55, y, 7.35, 0.64, RGBColor(0x16, 0x2C, 0x48), RGBColor(0x2A, 0x45, 0x68), 0.08)
        tb(s, 0.75, y + 0.12, 0.7, 0.42, num, 18, MINT, True, "Georgia")
        tb(s, 1.55, y + 0.14, 6.1, 0.4, text, 15, CREAM)

    rrect(s, 8.15, 1.95, 4.65, 4.55, CREAM, radius=0.05)
    tb(s, 8.4, 2.15, 4.2, 0.4, "Next 30 days", 16, NAVY, True, "Georgia")
    nexts = [
        "1.  Shared intake + classify template (customize / configure / productize)",
        "2.  Monthly “productize” review — last Friday",
        "3.  Client Definition of Done: config not fork, docs, QA pack",
    ]
    bullets_box = tb_multi(s, 8.4, 2.65, 4.2, 2.3, [
        (nexts[0], 13, NAVY2, False, "Calibri", 12),
        (nexts[1], 13, NAVY2, False, "Calibri", 12),
        (nexts[2], 13, NAVY2, False, "Calibri", 12),
    ])
    tb(s, 8.4, 5.15, 4.2, 1.05, "Questions — then we pick one live client request and classify it together.", 14, NAVY, False, "Georgia")
    footer(s, 10, dark=True)

    notes = [
        "0:00–0:45. Welcome a mixed room: engineering, QA, design, content, marketing, and management. We are expanding into SaaS and client software — not abandoning product work. If we treat client work like product work, we miss dates. If we treat the product like a pile of client projects, we fragment the company.",
        "0:45–1:45. We are adding an operating system, not replacing one. Product work still owns the vision. Client SaaS adds a contract, a date, and acceptance. The failure mode is becoming a services shop that rebuilds a new product for every logo. Pause on Avoid.",
        "1:45–3:00. Walk the table top to bottom. Spend time on “Done” (not done until the client accepts) and “Saying no” (a change request, not a hallway conversation). Mixing project fees and subscription in one SOW without naming them is how margin disappears.",
        "3:00–4:00. The clock is now real. Discovery belongs before we sign. After we sign, learning still happens — through change control. Security, tenant isolation, and a stable core are not optional. Speed never buys a fork of the company.",
        "4:00–5:10. Heart of the talk for builders. Wrong: if (client === ACME) and client-named branches. Right: configuration, modules, a workflow engine. Ask: where do we already have client-specific branches? That is the debt we retire first.",
        "5:10–6:20. One example each. QA: two packs and tenant isolation as a release gate. Design: theme through tokens; clinical density is not a second app. Content: core narrative + industry one-pagers. Marketing: case study only after it can be sold to the next client.",
        "6:20–7:30. Slow down. Configure is the default. Customize is allowed for legal, data, or true one-offs — and must expire or productize. Filter: Would a second client pay in 6–12 months? Workflow or one-off? Setting, template, or module — not a fork?",
        "7:30–8:30. Trace one example through the five steps. Naming rule: if we cannot name it without the client’s name, it is not a product yet. Packaging (docs, QA pack, one-pager) is how the second client pays for what the first client funded.",
        "8:30–9:20. So what on Monday. Dual scoreboard: adoption AND on-time delivery. Platform tax on every SOW. Guardrails: no hallway scope; every custom line item has an expiry or productization path; we do not start work we cannot support.",
        "9:20–10:00. Read principles 3 and 5 slowly. Next 30 days: intake template, monthly productize review, client Definition of Done. Close: we are not choosing between product and SaaS — we are learning to turn client pressure into product strength. If time remains, classify one live client request in the room.",
    ]
    for slide, note in zip(prs.slides, notes):
        ns = slide.notes_slide
        ns.notes_text_frame.text = note

    out = "/workspace/product-vs-saas/Product-vs-SaaS.pptx"
    prs.save(out)
    print(out)


if __name__ == "__main__":
    build()
