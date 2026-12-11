"""Build an editable PowerPoint version (main.pptx) of the TNO test deck.

Layout coordinates are in "beamer millimetres" (the PDF is 160 x 90 mm) and are
scaled to a 16:9 PowerPoint slide (13.333 x 7.5 in). Font sizes are the LaTeX
point sizes, scaled by the same factor.

Usage:  python build_pptx.py
"""
import io
from pathlib import Path

import pymupdf
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

HERE = Path(__file__).resolve().parent
OUT = HERE / "main.pptx"

SCALE = 12192000 / 914400 * 25.4 / 160  # PowerPoint mm per beamer mm (~2.117)


def mm(v):
    return Emu(int(round(v * 76200)))


def pt(v):
    return Pt(v * SCALE)


def rgb(h):
    return RGBColor.from_string(h.lstrip("#"))


BLUE, DARKBLUE, ORANGE = "#123EB7", "#002484", "#F57118"
INK, GREY, MUTED, WHITE = "#00030A", "#F0F3FA", "#737478", "#FFFFFF"
SECTION_NUM = "#A0B2E2"  # white!60!TNOblue
KEYMSG_BG = "#FEF5EF"    # TNOorange!7

LIGHT, REGULAR = "FS Me Pro Light", "FS Me Pro"
HEAD, HEAVY = "PP Object Sans", "PP Object Sans Heavy"

DECK_SHORT_TITLE = "Test presentation"


# ---------------------------------------------------------------------------
#  Assets: render the PDF logos to transparent PNGs in memory
# ---------------------------------------------------------------------------
def _png(name, dpi=600):
    page = pymupdf.open(HERE / "logos" / f"{name}.pdf")[0]
    pix = page.get_pixmap(dpi=dpi, alpha=True)
    return pix.tobytes("png"), pix.width / pix.height


ASSETS = {n: _png(n) for n in
          ("tno-logo2023-blue", "tno-logo2023-white", "tnobracket_blue", "tnobracket_white")}


def picture(slide, name, x, y, h=None, w=None, opacity=None):
    data, aspect = ASSETS[name]
    if h is not None and w is None:
        w = h * aspect
    pic = slide.shapes.add_picture(io.BytesIO(data), mm(x), mm(y), mm(w), mm(h))
    if opacity is not None:
        blip = pic._element.find(".//" + qn("a:blip"))
        etree.SubElement(blip, qn("a:alphaModFix"), amt=str(int(opacity * 100000)))
    return pic


# ---------------------------------------------------------------------------
#  Text helpers
# ---------------------------------------------------------------------------
def R(text, bold=False, color=None, font=None, italic=False, size=None):
    """A text run specification."""
    return dict(text=text, bold=bold, color=color, font=font, italic=italic, size=size)


def _style_run(run, spec, size, color, font):
    run.text = spec["text"]
    f = run.font
    bold = spec["bold"]
    f.name = spec["font"] or (REGULAR if bold and font == LIGHT else font)
    f.bold = bold
    f.italic = spec["italic"]
    f.size = pt(spec["size"] or size)
    f.color.rgb = rgb(spec["color"] or color)


def _runs(par):
    if isinstance(par, str):
        return [R(par)]
    if isinstance(par, dict):
        return [par]
    return list(par)


def text(container, paragraphs, size=10.9, color=INK, font=LIGHT, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, x=None, y=None, w=None, h=None, slide=None,
         space_after=0, insets=(0, 0, 0, 0), bullets=False):
    """Add paragraphs to a new text box (slide + x/y/w/h) or to an existing shape."""
    if slide is not None:
        shape = slide.shapes.add_textbox(mm(x), mm(y), mm(w), mm(h))
    else:
        shape = container
    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.vertical_anchor = anchor
    tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = (mm(v) for v in insets)
    if isinstance(paragraphs, (str, dict)):
        paragraphs = [paragraphs]
    for i, par in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = 1.0
        p.space_after = pt(space_after)
        for spec in _runs(par):
            _style_run(p.add_run(), spec, size, color, font)
        if bullets:
            _chevron_bullet(shape, p)
    return shape


def _chevron_bullet(shape, p, indent=2.8):
    """Use the blue TNO chevron as a picture bullet."""
    slide_part = shape.part
    _, rid = slide_part.get_or_add_image_part(io.BytesIO(ASSETS["tnobracket_blue"][0]))
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(mm(indent)))
    pPr.set("indent", str(-mm(indent)))
    etree.SubElement(pPr, qn("a:buSzPct"), val="75000")
    bu = etree.SubElement(pPr, qn("a:buBlip"))
    etree.SubElement(bu, qn("a:blip"), {qn("r:embed"): rid})


def bullets(slide, items, x=14.9, y=28.1, w=135, h=30, size=10.9, color=INK):
    return text(None, items, slide=slide, x=x, y=y, w=w, h=h, size=size, color=color,
                space_after=3.3, bullets=True)


def rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, mm(x), mm(y), mm(w), mm(h))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(fill)
    s.line.fill.background()
    s.shadow.inherit = False
    return s


# ---------------------------------------------------------------------------
#  Slide types
# ---------------------------------------------------------------------------
class Deck:
    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = mm(160), mm(90)
        self.blank = self.prs.slide_layouts[6]
        self.section = ""
        self.section_no = 0
        self.content_slides = []  # (slide, number) for footers

    def _new(self, background=WHITE):
        s = self.prs.slides.add_slide(self.blank)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = rgb(background)
        return s

    def title_slide(self, title, subtitle, author, institute, meta):
        s = self._new(BLUE)
        picture(s, "tnobracket_white", 127.7, 3.6, h=82.8, opacity=0.18)
        picture(s, "tno-logo2023-white", 10.1, 9.1, h=6)
        text(None, R(title, font=HEAVY), slide=s, x=10.1, y=22.3, w=83.2, h=11,
             size=22.9, color=WHITE, anchor=MSO_ANCHOR.TOP)
        text(None, subtitle, slide=s, x=10.1, y=34.9, w=83.2, h=6, size=12, color=WHITE)
        text(None, R(author, bold=True), slide=s, x=10.1, y=46.8, w=83.2, h=4.5,
             size=10, color=WHITE)
        text(None, institute, slide=s, x=10.1, y=52.0, w=83.2, h=4, size=9, color="#DBE2F4")
        text(None, meta, slide=s, x=10.1, y=79.6, w=83.2, h=3.5, size=8, color="#D0D8F1")
        return s

    def section_slide(self, title):
        self.section_no += 1
        self.section = title
        s = self._new(BLUE)
        picture(s, "tnobracket_white", 130.3, 20.3, h=49.5)
        picture(s, "tno-logo2023-white", 10.1, 9.1, h=5)
        text(None, R(f"{self.section_no:02d}", font=HEAVY), slide=s, x=10.1, y=19.6, w=60,
             h=25, size=53.8, color=SECTION_NUM)
        text(None, R(title, font=HEAVY), slide=s, x=10.1, y=41.6, w=99.2, h=10,
             size=21.9, color=WHITE)
        return s

    def divider_slide(self, title):
        s = self._new(BLUE)
        picture(s, "tnobracket_white", 130.3, 20.3, h=49.5)
        picture(s, "tno-logo2023-white", 10.1, 9.1, h=5)
        text(None, R(title, font=HEAVY), slide=s, x=10.1, y=30, w=99.2, h=30,
             size=25.9, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
        return s

    def closing_slide(self, title, lines):
        s = self._new(BLUE)
        picture(s, "tnobracket_white", 127.7, 3.6, h=82.8, opacity=0.18)
        picture(s, "tno-logo2023-white", 10.1, 9.1, h=6)
        text(None, R(title, font=HEAVY), slide=s, x=10.1, y=26.3, w=96, h=14,
             size=29.9, color=WHITE)
        text(None, lines, slide=s, x=10.1, y=44.8, w=96, h=10, size=10, color=WHITE)
        return s

    def content_slide(self, title):
        s = self._new(WHITE)
        picture(s, "tnobracket_blue", 9.8, 5.3, h=4.8)
        text(None, R(title, font=HEAD, bold=True), slide=s, x=13.6, y=4.9, w=136.4, h=7,
             size=14.3, color=BLUE)
        self.content_slides.append((s, self.section))
        return s

    def _footers(self):
        total = len(self.content_slides)
        for n, (s, section) in enumerate(self.content_slides, start=1):
            kw = dict(slide=s, y=83.6, h=2.6, size=6, color=MUTED)
            text(None, DECK_SHORT_TITLE, x=10, w=57.6, **kw)
            text(None, section, x=56, w=48, align=PP_ALIGN.CENTER, **kw)
            picture(s, "tno-logo2023-blue", 133.2, 83.9, h=1.8)
            text(None, [[R(str(n), bold=True, color=BLUE), R(f" / {total}")]],
                 x=144, w=6, align=PP_ALIGN.RIGHT, **kw)

    def save(self, path):
        self._footers()
        self.prs.save(path)


# ---------------------------------------------------------------------------
#  Content boxes (mirroring the Beamer theme helpers)
# ---------------------------------------------------------------------------
def keymessage(slide, body, x=10, y=52.2, w=140, h=8.6, title="Key message"):
    rect(slide, x, y, 1.2, h, ORANGE)
    box = rect(slide, x + 1.2, y, w - 1.2, h, KEYMSG_BG)
    text(box, [[R(title + "  ", bold=True, color=ORANGE), R(body)]], size=10,
         anchor=MSO_ANCHOR.MIDDLE, insets=(3, 1.5, 3, 1.5))


def definition(slide, title, body, x=10, y=29.1, w=140, h=17):
    rect(slide, x, y, 1.2, h, BLUE)
    box = rect(slide, x + 1.2, y, w - 1.2, h, GREY)
    text(box, [R(title, bold=True, color=BLUE), R(body, italic=True)], size=10,
         anchor=MSO_ANCHOR.MIDDLE, insets=(2.7, 1.5, 3, 1.5))


def card(slide, title, body, x, y=37.8, w=43.4, h=18.2, color=BLUE):
    rect(slide, x, y, w, 1, color)
    box = rect(slide, x, y + 1, w, h - 1, GREY)
    text(box, [R(title, bold=True, color=color, size=10), R(body, size=9)],
         anchor=MSO_ANCHOR.TOP, insets=(3, 1.6, 2, 1.5), space_after=1)


def block(slide, title, items, x, y, w, h_title=5.7, h_body=21.1):
    head = rect(slide, x, y, w, h_title, BLUE)
    text(head, R(title, bold=True), size=10.9, color=WHITE, anchor=MSO_ANCHOR.MIDDLE,
         insets=(1.4, 0, 1.4, 0))
    body = rect(slide, x, y + h_title + 0.9, w, h_body, GREY)
    text(body, items, size=10.9, anchor=MSO_ANCHOR.TOP, insets=(6.3, 1.0, 2, 1),
         space_after=3.3, bullets=True)


def source(slide, label, y, align=PP_ALIGN.LEFT):
    text(None, f"Source: {label}", slide=slide, x=10, y=y, w=140, h=3.5, size=8,
         color=MUTED, align=align)


def table(slide, rows, x=10, y=31.1, col_w=(39.2, 50.4, 50.4), row_h=5.9, grey_rows=(2,)):
    shape = slide.shapes.add_table(len(rows), len(col_w), mm(x), mm(y),
                                   mm(sum(col_w)), mm(row_h * len(rows)))
    tbl = shape.table
    # "No Style, No Grid" so only our own fills and rule are shown
    tbl._tbl.tblPr.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    tbl.first_row = False
    tbl.horz_banding = False
    for j, wdt in enumerate(col_w):
        tbl.columns[j].width = mm(wdt)
    for i, row in enumerate(rows):
        tbl.rows[i].height = mm(row_h)
        fill = BLUE if i == 0 else GREY if i in grey_rows else WHITE
        for j, value in enumerate(row):
            cell = tbl.cell(i, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(fill)
            spec = R(value, bold=True) if i == 0 else R(value)
            text(cell, spec, size=10, color=WHITE if i == 0 else INK,
                 anchor=MSO_ANCHOR.MIDDLE, insets=(2.1, 0, 2.1, 0))
            if i == len(rows) - 1:
                tcPr = cell._tc.get_or_add_tcPr()
                ln = etree.Element(qn("a:lnB"), w=str(Pt(1.6)), cap="flat", cmpd="sng")
                sf = etree.SubElement(ln, qn("a:solidFill"))
                etree.SubElement(sf, qn("a:srgbClr"), val=INK.lstrip("#"))
                tcPr.insert(0, ln)
    return shape


# ---------------------------------------------------------------------------
#  The deck (same content as main.tex + slides/*.tex)
# ---------------------------------------------------------------------------
def build():
    d = Deck()
    d.title_slide("Test presentation", "Trying out the TNO slide template", "Your Name",
                  "TNO | Energy Transition Studies", "Internal test | December 11, 2026")

    d.section_slide("Introduction")

    s = d.content_slide("Why this study?")
    bullets(s, ["Electricity demand is growing quickly",
                "Grid expansion takes 7–10 years",
                [R("We need to know "), R("where", bold=True), R(" and "),
                 R("when", bold=True), R(" congestion appears")]], y=28.1)
    keymessage(s, "Without extra flexibility, demand exceeds grid capacity around 2030.")

    s = d.content_slide("Key terms")
    definition(s, "Grid congestion",
               "A situation in which the demand for transport capacity exceeds the "
               "available capacity of the electricity network.")
    source(s, "Example definition for this test deck", y=60.8)

    s = d.content_slide("Approach")
    card(s, "1. Data", "Collect hourly demand and network data.", x=10)
    card(s, "2. Model", "Optimise dispatch and grid investments.", x=58.3, color=ORANGE)
    card(s, "3. Analyse", "Compare scenarios and costs.", x=106.6, color=DARKBLUE)

    d.section_slide("Results")

    s = d.content_slide("Demand versus grid capacity")
    s.shapes.add_picture(str(HERE / "Figs" / "example-plot.png"), mm(27.5), mm(16.5),
                         mm(105), mm(54))
    source(s, "Illustrative data generated for this test", y=74.5, align=PP_ALIGN.CENTER)

    s = d.content_slide("Scenario comparison")
    table(s, [["Scenario", "Congestion from", "Extra cost (M€/yr)"],
              ["Reference", "2030", "0"],
              ["Flexibility", "2034", "45"],
              ["Grid expansion", "2038", "120"]])

    s = d.content_slide("Two-column text and figure")
    block(s, "Findings", ["Flexibility delays congestion by 4 years",
                          "Grid expansion is the most robust option"],
          x=8.6, y=29.9, w=65.8)
    s.shapes.add_picture(str(HERE / "Figs" / "example-plot.png"), mm(77.2), mm(27.5),
                         mm(72.8), mm(37.4))

    d.divider_slide("Backup slides")

    s = d.content_slide("Still to do")
    bullets(s, [R("[TODO: Add sensitivity analysis]", bold=True, color=ORANGE),
                R("[TODO: Check input data with the grid operator]", bold=True, color=ORANGE)],
            y=37.1)

    d.closing_slide("Thank you", ["Your Name", "your.name@tno.nl"])
    d.save(OUT)
    print(f"Wrote {OUT} ({len(d.prs.slides)} slides)")


if __name__ == "__main__":
    build()
