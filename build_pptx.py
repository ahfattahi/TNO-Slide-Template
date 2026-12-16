"""Export TNO Beamer slides as editable PowerPoint objects.

Layout coordinates are in "beamer millimetres" (the PDF is 160 x 90 mm) and are
scaled to a 16:9 PowerPoint slide (13.333 x 7.5 in). Font sizes are the LaTeX
point sizes, scaled by the same factor.

Usage: python build_pptx.py [main.tex] [-o output.pptx] [--template TNO.potx]
"""
import argparse
from functools import lru_cache
import io
from pathlib import Path
import re
import subprocess
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from PIL import Image
import pymupdf
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.shapes.shapetree import SlideShapes
from pptx.util import Emu, Pt

from pdf_pptx import build_pdf, vector_logo
from tno_beamer import (
    COLORS, ExportError, LatexGroupNode, arguments, color, dimension, group_runs,
    ignored, inline, is_env, is_macro, load_deck, raw, run, table_rows, trim, unsupported,
)

HERE = Path(__file__).resolve().parent

SCALE = 12192000 / 914400 * 25.4 / 160  # PowerPoint mm per beamer mm (~2.117)


def mm(v):
    return Emu(int(round(v * 76200)))


def pt(v):
    return Pt(v * SCALE)


def rgb(h):
    return RGBColor.from_string(h.lstrip("#"))


BLUE, DARKBLUE, ORANGE, INK, GREY, WHITE = (
    COLORS[n] for n in ("TNOblue", "TNOdarkBlue", "TNOorange", "TNOink", "TNOgrey", "TNOwhite")
)
MUTED = "#737478"
SECTION_NUM = "#A0B2E2"  # white!60!TNOblue
KEYMSG_BG = "#FEF5EF"    # TNOorange!7

LIGHT, REGULAR = "FS Me Pro Light", "FS Me Pro"
HEAD, HEAVY = "PP Object Sans", "PP Object Sans Heavy"

# ---------------------------------------------------------------------------
#  Assets: vector logos and raster images for source-layout mode
# ---------------------------------------------------------------------------
@lru_cache(maxsize=16)
def pdf_image(path, dpi=300):
    with pymupdf.open(path) as doc:
        if len(doc) != 1:
            raise ExportError(f"Expected a single-page PDF image: {path}")
        pix = doc[0].get_pixmap(dpi=dpi, alpha=True)
        return pix.tobytes("png"), pix.width / pix.height


def logo(shapes, name, x, y, h, opacity=None):
    return vector_logo(shapes, HERE / "logos" / f"{name}.pdf",
                       mm(x).pt, mm(y).pt, mm(h).pt, opacity if opacity is not None else 1)


# ---------------------------------------------------------------------------
#  Text helpers
# ---------------------------------------------------------------------------
def _style_font(f, spec, size, color, font):
    bold = spec.get("bold", False)
    f.name = spec.get("font") or (REGULAR if bold and font == LIGHT else font)
    f.bold = bold
    f.italic = spec.get("italic", False)
    f.underline = spec.get("underline", False)
    f.size = pt(spec.get("size", size))
    f.color.rgb = rgb(spec.get("color", color))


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
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = (mm(v) for v in insets)
    for i, par in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = 1.0
        p.space_after = pt(space_after)
        _style_font(p.font, {}, size, color, font)
        for spec in par:
            for j, line in enumerate(spec["text"].split("\v")):
                if j:
                    p.add_line_break()
                if line:
                    r = p.add_run()
                    r.text = line
                    _style_font(r.font, spec, size, color, font)
        if bullets:
            _bullet(shape, p, bullets)
    return shape


def _bullet(shape, p, kind, indent=3.2):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(mm(indent)))
    pPr.set("indent", str(-mm(indent)))
    # Bullets precede the default run properties in DrawingML.
    props = pPr.find(qn("a:defRPr"))
    if kind == "enumerate":
        props.addprevious(etree.Element(qn("a:buAutoNum"), type="arabicPeriod"))
    else:
        data, _ = pdf_image(HERE / "logos" / "tnobracket_blue.pdf", dpi=600)
        _, rid = shape.part.get_or_add_image_part(io.BytesIO(data))
        props.addprevious(etree.Element(qn("a:buSzPct"), val="75000"))
        bu = etree.Element(qn("a:buBlip"))
        etree.SubElement(bu, qn("a:blip"), {qn("r:embed"): rid})
        props.addprevious(bu)


def rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, mm(x), mm(y), mm(w), mm(h))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(fill)
    s.line.fill.background()
    s.shadow.inherit = False
    return s


# ---------------------------------------------------------------------------
#  PowerPoint layouts
# ---------------------------------------------------------------------------
LAYOUTS = {
    "Title": (0, (10.1, 22.3, 83.2, 12, 22.9), (10.1, 35, 83.2, 40, 12)),
    "Content": (1, (13.6, 4.9, 136.4, 8, 14.3), (10, 15, 140, 65, 10.9)),
    "Section": (5, (10.1, 41.6, 99.2, 12, 21.9), None),
    "Closing": (2, (10.1, 26.3, 96, 15, 29.9), (10.1, 44.8, 96, 25, 10)),
}


def position(shape, box):
    shape.left, shape.top, shape.width, shape.height = (mm(v) for v in box[:4])


def set_theme(master):
    part = master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    root.set("name", "TNO")
    elements = root.find(qn("a:themeElements"))
    scheme = elements.find(qn("a:clrScheme"))
    scheme.set("name", "TNO")
    palette = dict(dk1=INK, lt1=WHITE, dk2=DARKBLUE, lt2=GREY, accent1=BLUE, accent2=ORANGE,
                   accent3=COLORS["TNOlightBlue"], accent4=DARKBLUE, accent5=MUTED, accent6=SECTION_NUM,
                   hlink=BLUE, folHlink=DARKBLUE)
    for entry in scheme:
        key = etree.QName(entry).localname
        if key in palette:
            entry.remove(entry[0])
            etree.SubElement(entry, qn("a:srgbClr"), val=palette[key].lstrip("#"))
    fonts = elements.find(qn("a:fontScheme"))
    fonts.set("name", "TNO")
    fonts.find(qn("a:majorFont")).find(qn("a:latin")).set("typeface", HEAD)
    fonts.find(qn("a:minorFont")).find(qn("a:latin")).set("typeface", LIGHT)
    part.blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def make_template():
    prs = Presentation()
    prs.slide_width, prs.slide_height = mm(160), mm(90)
    set_theme(prs.slide_master)
    layouts = {}
    for kind, (index, title_box, body_box) in LAYOUTS.items():
        layout = prs.slide_layouts[index]
        layouts[kind] = layout
        layout.name = f"TNO {kind}"
        dark = kind != "Content"
        layout.background.fill.solid()
        layout.background.fill.fore_color.rgb = rgb(BLUE if dark else WHITE)

        # LayoutShapes has no public shape-creation API.
        shapes = SlideShapes(layout.shapes._spTree, layout)
        if kind == "Content":
            logo(shapes, "tnobracket_blue", 9.8, 5.3, 4.8)
            logo(shapes, "tno-logo2023-blue", 133.2, 83.9, 1.8)
        elif kind == "Section":
            logo(shapes, "tnobracket_white", 130.3, 20.3, 49.5)
            logo(shapes, "tno-logo2023-white", 10.1, 9.1, 5)
        else:
            logo(shapes, "tnobracket_white", 127.7, 3.6, 82.8, opacity=0.18)
            logo(shapes, "tno-logo2023-white", 10.1, 9.1, 6)

        for ph in list(layout.placeholders):
            idx = ph.placeholder_format.idx
            box = title_box if idx == 0 else body_box if idx == 1 else None
            if box is None:
                ph.element.getparent().remove(ph.element)
                continue
            position(ph, box)
            text(ph, [[]], size=box[-1], color=WHITE if dark else BLUE if idx == 0 else INK,
                 font=(HEAVY if dark else HEAD) if idx == 0 else LIGHT)
    keep = {v[0] for v in LAYOUTS.values()}
    for i in reversed(range(len(prs.slide_layouts))):
        if i not in keep:
            prs.slide_layouts.remove(prs.slide_layouts[i])
    return prs, layouts


def save_template(prs, path):
    buf = io.BytesIO()
    prs.save(buf)
    with ZipFile(buf) as source, ZipFile(path, "w") as target:
        for entry in source.infolist():
            data = source.read(entry)
            if entry.filename == "[Content_Types].xml":
                data = data.replace(b"presentationml.presentation.main+xml",
                                    b"presentationml.template.main+xml")
            target.writestr(entry, data)


FONTS = {
    (LIGHT, False): "FSMePro/FSMEPRO-LIGHT.OTF",
    (LIGHT, True): "FSMePro/FSMEPRO-BOLD.OTF",
    (HEAD, False): "PPObjectSans/PPOBJECTSANS-BOLD.OTF",
    (HEAD, True): "PPObjectSans/PPOBJECTSANS-BOLD.OTF",
    (HEAVY, False): "PPObjectSans/PPOBJECTSANS-HEAVY.OTF",
}


@lru_cache
def metrics(font, bold):
    return pymupdf.Font(fontbuffer=(HERE / "fonts" / FONTS[font, bold]).read_bytes())


def text_height(paragraph, width, size, font=LIGHT):
    # Measure with the packaged fonts and leave a little room for Office wrapping.
    width *= 72 / 25.4 * 0.96
    lines, used, word = 1, 0, 0
    for spec in paragraph:
        face = metrics(spec.get("font", font), spec.get("bold", False))
        for token in re.findall(r"[^\s\v]+|[ \t]+|\v", spec["text"]):
            if token == "\v":
                lines += 1 + (used + word > width and used > 0)
                used, word = 0, 0
                continue
            span = face.text_length(token, fontsize=spec.get("size", size))
            if token.isspace():
                if used + word > width and used > 0:
                    lines += 1
                    used = 0
                used, word = used + word + span, 0
            else:
                word += span
                if word > width:
                    extra = int(word / width)
                    lines += extra
                    used = 0
                    word -= extra * width
    lines += used + word > width and used > 0
    return lines * size * 0.44 + 0.3


def textbox(slide, runs, x, y, w, size=10.9, color=INK, font=LIGHT, align=PP_ALIGN.LEFT):
    h = text_height(runs, w, size, font) if runs else 0
    if slide is not None and h:
        text(None, [runs], slide=slide, x=x, y=y, w=w, h=h, size=size, color=color,
             font=font, align=align)
    return h


def metadata_runs(metadata, name, short=False):
    args = metadata.get(name)
    return group_runs((args[0] if short and len(args) == 2 and args[0] is not None else args[-1])
                      if args else None)


def joined(parts):
    runs = []
    for part in filter(None, parts):
        if runs:
            runs.append(run(" | "))
        runs.extend(part)
    return runs


@lru_cache(maxsize=32)
def graphic(root, name):
    for folder in (root, root / "Figs", root / "logos"):
        base = folder / name
        for path in ([base] if base.suffix else [base.with_suffix(s) for s in (".pdf", ".png", ".jpg")]):
            if path.is_file():
                if path.suffix.lower() == ".pdf":
                    data, aspect = pdf_image(path)
                    return data, aspect
                with Image.open(path) as image:
                    return path.read_bytes(), image.width / image.height
    raise ExportError(f"Image not found: {name}")


def add_graphic(slide, data, name, x, y, w, h):
    shape = slide.shapes.add_picture(io.BytesIO(data), mm(x), mm(y), mm(w), mm(h))
    shape.name = Path(name).name
    return shape


def table(slide, node, x, y, width, size, stretch):
    args = arguments(node)
    w = dimension(raw(args[0]), width) if is_env(node, "tabularx") else width
    spec = re.sub(r"\s+", "", raw(args[-1]))
    cols = re.findall(r"[Lp]\{[^{}]+\}|[lcrXY]", spec)
    rows = table_rows(node.nodelist)
    if "".join(cols) != spec or len(cols) != len(rows[0][1]):
        raise ExportError(f"Unsupported or mismatched table columns: {spec}")
    fixed = [dimension(c[2:-1], width) if len(c) > 1 else None for c in cols]
    space = w - sum(v for v in fixed if v is not None)
    widths = [v if v is not None else space / fixed.count(None) for v in fixed]
    if w > width + 0.01 or space < -0.01 or min(widths) <= 5:
        raise ExportError("Table columns do not fit their available width")
    heights = [max(text_height(r, cw - 4.2, size) for r, cw in zip(row, widths))
               + max(1.2, 2.5 * (stretch - 1)) for _, row in rows]
    if slide is None:
        return sum(heights)
    tbl = slide.shapes.add_table(len(rows), len(cols), mm(x), mm(y), mm(sum(widths)),
                                 mm(sum(heights))).table
    tbl._tbl.tblPr.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    tbl.first_row = tbl.horz_banding = False
    for j, wdt in enumerate(widths):
        tbl.columns[j].width = mm(wdt)
    for i, (fill, row) in enumerate(rows):
        tbl.rows[i].height = mm(heights[i])
        for j, runs in enumerate(row):
            cell = tbl.cell(i, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(fill or WHITE)
            align = {"c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}.get(cols[j], PP_ALIGN.LEFT)
            text(cell, [runs], size=size, color=WHITE if fill == BLUE else INK, align=align,
                 anchor=MSO_ANCHOR.MIDDLE, insets=(2.1, 0, 2.1, 0))
            if i == len(rows) - 1 and any(is_macro(n, "bottomrule") for n in node.nodelist):
                tcPr = cell._tc.get_or_add_tcPr()
                ln = etree.SubElement(tcPr, qn("a:lnB"), w=str(Pt(1.6)), cap="flat", cmpd="sng")
                sf = etree.SubElement(ln, qn("a:solidFill"))
                etree.SubElement(sf, qn("a:srgbClr"), val=INK)
                tcPr.insert(0, ln)
    return sum(heights)


def list_items(slide, node, x, y, w, size):
    items = []
    for child in node.nodelist:
        if is_macro(child, "item"):
            if arguments(child)[0] is not None:
                raise unsupported(child)
            items.append([])
        elif items:
            items[-1].append(child)
        elif not ignored(child):
            raise unsupported(child)
    if not items:
        raise ExportError("A list has no items")
    paragraphs = [trim(inline(item)) for item in items]
    h = sum(text_height(p, w - 3.2, size) for p in paragraphs) + 2.4 * (len(items) - 1)
    if slide is not None:
        text(None, paragraphs, slide=slide, x=x, y=y, w=w, h=h, size=size,
             space_after=6.8, bullets=node.environmentname)
    return h


def columns(slide, node, root, x, y, w, size):
    children = [n for n in node.nodelist if not ignored(n)]
    if not children or any(not is_env(n, "column") for n in children):
        raise ExportError("A columns environment must contain column environments")
    widths = [dimension(raw(arguments(n)[-1]), w) for n in children]
    if sum(widths) > w + 0.01 or min(widths) < 10:
        raise ExportError("Column widths do not fit their available space")
    heights = [flow(None, n.nodelist, root, 0, 0, cw, size) for n, cw in zip(children, widths)]
    opt = arguments(node)[0]
    valign = set(raw(opt).split(",")) if opt is not None else set()
    gap = (w - sum(widths)) / max(1, len(widths) - 1)
    if slide is not None:
        for n, cw, h in zip(children, widths, heights):
            offset = 0 if valign & {"t", "T"} else (max(heights) - h) / (1 if "b" in valign else 2)
            flow(slide, n.nodelist, root, x, y + offset, cw, size)
            x += cw + gap
    return max(heights)


def panel(slide, node, root, x, y, w, size):
    kind, args = node.environmentname, arguments(node)
    title = group_runs(args[-1])
    if not title:
        title = [run("Key message" if kind == "keymessage" else "Definition")]
    if kind == "keymessage":
        runs = [{**r, "bold": True, "color": ORANGE} for r in title]
        runs += [run("  ")] + trim(inline(node.nodelist))
        h = text_height(runs, w - 7, 10) + 3
        if slide is not None:
            rect(slide, x, y, 1.2, h, ORANGE)
            box = rect(slide, x + 1.2, y, w - 1.2, h, KEYMSG_BG)
            text(box, [runs], size=10, insets=(3, 1.5, 2.8, 1.5))
        return h
    card = kind == "tnocard"
    definition = kind == "tnodefinition"
    accent = (color(raw(args[0])) if card and args[0] is not None else
              {"exampleblock": DARKBLUE, "alertblock": ORANGE}.get(kind, BLUE))
    filled_header = not (card or definition)
    title = [r | {"bold": True} for r in title]
    h_title = text_height(title, w - 6, size) + 2.4
    h_body = flow(None, node.nodelist, root, 0, 0, w - 6, min(size, 9.5) if card else size,
                  italic=definition)
    accent_top = 1 if card else 0
    h = accent_top + h_title + h_body + 2
    if slide is not None:
        rect(slide, x, y, w, h, KEYMSG_BG if kind == "alertblock" else GREY)
        if card:
            rect(slide, x, y, w, 1, accent)
        if definition:
            rect(slide, x, y, 1.2, h, accent)
        if filled_header:
            rect(slide, x, y, w, h_title, accent)
        textbox(slide, title, x + 3, y + accent_top + 1.2, w - 6, size,
                WHITE if filled_header else accent)
        flow(slide, node.nodelist, root, x + 3, y + accent_top + h_title + 0.8, w - 6,
             min(size, 9.5) if card else size, italic=definition)
    return h


def flow(slide, nodes, root, x, y, w, size=10.9, align=PP_ALIGN.LEFT, italic=False):
    top, pending, gap, stretch = y, [], 0, 1

    def flush():
        nonlocal y, gap, pending
        runs = trim(inline(pending, italic=italic))
        if runs:
            y += gap
            y += textbox(slide, runs, x, y, w, size, align=align)
            gap = 2
        pending = []

    for node in nodes:
        if is_macro(node, "small", "footnotesize", "scriptsize", "normalsize", "large", "centering",
                    "raggedright", "vspace", "par", "renewcommand", "source", "includegraphics") or \
                is_env(node, "columns", "center", "itemize", "enumerate", "tabularx", "tabular",
                       "block", "exampleblock", "alertblock", "keymessage", "tnodefinition", "tnocard"):
            flush()
        else:
            pending.append(node)
            continue
        if is_macro(node, "small", "footnotesize", "scriptsize", "normalsize", "large"):
            size = {"small": 10, "footnotesize": 9, "scriptsize": 8, "normalsize": 10.9, "large": 12}[node.macroname]
        elif is_macro(node, "centering", "raggedright"):
            align = PP_ALIGN.CENTER if is_macro(node, "centering") else PP_ALIGN.LEFT
        elif is_macro(node, "par"):
            gap = max(gap, 2)
        elif is_macro(node, "vspace"):
            gap += dimension(raw(arguments(node)[-1]), w)
        elif is_macro(node, "renewcommand"):
            star, name, count, default, value = arguments(node)
            if star is not None or raw(name) != r"\arraystretch" or count is not None or default is not None:
                raise unsupported(node)
            stretch = float(raw(value))
            if stretch <= 0:
                raise ExportError("Array stretch must be positive")
        else:
            y += gap
            gap = 2
            if is_macro(node, "includegraphics"):
                star, opts, path = arguments(node)
                name = raw(path)
                if star is not None:
                    raise unsupported(node)
                dims = {}
                for option in raw(opts).split(",") if opts is not None else ():
                    key, sep, value = option.partition("=")
                    key = key.strip()
                    if not sep or key not in {"width", "height"}:
                        raise unsupported(node)
                    dims[key] = dimension(value, w)
                data, aspect = graphic(root, name)
                gw = dims.get("width", min(w, dims.get("height", 58.0) * aspect))
                gh = dims.get("height", gw / aspect)
                if not 0 < gw <= w + 0.01 or gh <= 0:
                    raise ExportError(f"Image does not fit its available space: {name}")
                if slide is not None:
                    add_graphic(slide, data, name, x + ((w - gw) / 2 if align == PP_ALIGN.CENTER else 0),
                                y, gw, gh)
                y += gh
            elif is_macro(node, "source"):
                y += textbox(slide, [run("Source: "), *group_runs(arguments(node)[0])],
                             x, y, w, size=8, color=MUTED, align=align)
            elif is_env(node, "itemize", "enumerate"):
                y += list_items(slide, node, x + 3.2, y, w - 3.2, size)
            elif is_env(node, "columns"):
                y += columns(slide, node, root, x, y, w, size)
            elif is_env(node, "center"):
                y += flow(slide, node.nodelist, root, x, y, w, size, PP_ALIGN.CENTER, italic)
            elif is_env(node, "tabular", "tabularx"):
                y += table(slide, node, x, y, w, size, stretch)
            elif is_env(node, "block", "exampleblock", "alertblock", "keymessage", "tnodefinition", "tnocard"):
                y += panel(slide, node, root, x, y, w, size)
            else:
                raise unsupported(node)
    flush()
    return y - top


def title_text(slide, kind, runs, x=None, y=None, w=None, size=None):
    bx, by, bw, _, bs = LAYOUTS[kind][1]
    dark = kind != "Content"
    runs = [r | {"bold": True} for r in runs] if not dark else runs
    return textbox(slide, runs, x or bx, y or by, w or bw, size or bs,
                   WHITE if dark else BLUE, HEAVY if dark else HEAD)


def title_slide(slide, metadata, root):
    image = metadata.get("titleimage")
    if image:
        name = raw(image[0])
        data, aspect = graphic(root, name)
        pic = add_graphic(slide, data, name, 96, 0, 64, 90)
        if aspect > 64 / 90:
            pic.crop_left = pic.crop_right = (1 - 64 / 90 / aspect) / 2
        else:
            pic.crop_top = pic.crop_bottom = (1 - aspect / (64 / 90)) / 2
        logo(slide.shapes, "tnobracket_white", 91, 26.1, 37.8)
    y = 22.3 + title_text(slide, "Title", metadata_runs(metadata, "title")) + 2
    for key, size, tint, gap in (("subtitle", 12, WHITE, 6), ("author", 10, WHITE, 1),
                                 ("institute", 9, "DBE2F4", 0)):
        runs = metadata_runs(metadata, key)
        if key == "author":
            runs = [r | {"bold": True} for r in runs]
        if runs:
            y += textbox(slide, runs, 10.1, y, 83.2, size, tint) + gap
    meta = joined(metadata_runs(metadata, n) for n in ("event", "date", "reportnumber", "classification"))
    h = textbox(None, meta, 10.1, 0, 83.2, 8)
    if y + h > 83.4:
        raise ExportError("Title metadata does not fit on the title slide")
    textbox(slide, meta, 10.1, 83.4 - h, 83.2, 8, "D0D8F1")


def frame_parts(node):
    options = arguments(node)[0]
    flags = {s.strip() for s in raw(options).split(",")} if options is not None else set()
    if flags - {"t", "c", "b", "noframenumbering"}:
        raise ExportError(f"Unsupported frame options: {', '.join(sorted(flags))}")
    body = list(node.nodelist)
    titles = []
    while len(titles) < 2:
        while body and ignored(body[0]):
            body.pop(0)
        if not body or not isinstance(body[0], LatexGroupNode):
            break
        titles.append(group_runs(body.pop(0)))
    titles += [[] for _ in range(2 - len(titles))]
    for n in body[:]:
        if is_macro(n, "frametitle", "framesubtitle"):
            titles[int(is_macro(n, "framesubtitle"))] = group_runs(arguments(n)[-1])
            body.remove(n)
    return titles, body, flags


def build(source, template=None):
    metadata, nodes = load_deck(source)
    prs, layouts = make_template()
    section, section_no, footers, numbered, show_sections = [], 0, [], 0, True

    def new(kind):
        slide = prs.slides.add_slide(layouts[kind])
        for ph in list(slide.placeholders):
            ph.element.getparent().remove(ph.element)
        return slide

    for node in nodes:
        if ignored(node):
            continue
        if is_macro(node, "tnotitleframe"):
            title_slide(new("Title"), metadata, source.parent)
        elif is_macro(node, "tnosectionpagesfalse", "tnosectionpagestrue"):
            show_sections = is_macro(node, "tnosectionpagestrue")
        elif is_macro(node, "section"):
            star, short, title = arguments(node)
            section = group_runs(short if short is not None else title)
            if star is None:
                section_no += 1
                if show_sections:
                    slide = new("Section")
                    textbox(slide, [run(f"{section_no:02d}")], 10.1, 19.6, 60, 53.8, SECTION_NUM, HEAVY)
                    title_text(slide, "Section", group_runs(title))
        elif is_macro(node, "tnodividerframe"):
            runs = group_runs(arguments(node)[0])
            h = text_height(runs, 99.2, 25.9, HEAVY)
            title_text(new("Section"), "Section", runs, y=(90 - h) / 2, size=25.9)
        elif is_macro(node, "tnoclosingframe"):
            slide = new("Closing")
            title, body = arguments(node)
            y = 26.3 + title_text(slide, "Closing", group_runs(title) if title is not None
                                  else [run("Thank you")]) + 4
            if y + textbox(slide, group_runs(body), 10.1, y, 96, 10, WHITE) > 85:
                raise ExportError("Closing text does not fit on the slide")
        elif is_env(node, "frame"):
            (title, subtitle), body, flags = frame_parts(node)
            label = "".join(r["text"] for r in title) or "(untitled)"
            slide = new("Content")
            y = 4.9 + title_text(slide, "Content", title) + 0.7
            y += textbox(slide, subtitle, 13.6, y, 136.4, 10, MUTED)
            top, bottom = max(14, y + 1), 81
            try:
                h = flow(None, body, source.parent, 10, 0, 140)
                if h > bottom - top:
                    raise ExportError("Content does not fit; split the frame or reduce its size")
                y = top if "t" in flags else bottom - h if "b" in flags else (top + bottom - h) / 2
                flow(slide, body, source.parent, 10, y, 140)
            except (ExportError, ValueError, OSError) as exc:
                raise ExportError(f"Frame {label!r}: {exc}") from exc
            numbered += int("noframenumbering" not in flags)
            footers.append((slide, section, numbered))
        else:
            raise unsupported(node)
    if not len(prs.slides):
        raise ExportError("The LaTeX source contains no slides")
    short_title = joined(metadata_runs(metadata, name, short=True) for name in ("title", "reportnumber"))
    for slide, label, n in footers:
        textbox(slide, short_title, 10, 83.6, 45, 6, MUTED)
        textbox(slide, label, 56, 83.6, 48, 6, MUTED, align=PP_ALIGN.CENTER)
        textbox(slide, [run(str(n), bold=True, color=BLUE), run(f" / {numbered}")],
                144, 83.6, 6, 6, MUTED, align=PP_ALIGN.RIGHT)
    if template:
        save_template(make_template()[0], template)
    return prs


def build_rendered(source):
    prs = Presentation()
    set_theme(prs.slide_master)
    if source.suffix.lower() == ".pdf":
        return build_pdf(source, prs)
    with TemporaryDirectory() as output:
        command = ["lualatex", "-no-shell-escape", "-interaction=nonstopmode",
                   "-halt-on-error", "-file-line-error", f"-output-directory={output}", str(source)]
        for _ in range(2):
            try:
                subprocess.run(command, cwd=source.parent, check=True, stdout=subprocess.PIPE,
                               stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace")
            except FileNotFoundError as exc:
                raise ExportError("LuaLaTeX not found. Install it or pass a compiled Beamer PDF.") from exc
            except subprocess.CalledProcessError as exc:
                detail = "\n".join(exc.stdout.splitlines()[-25:])
                raise ExportError(f"LuaLaTeX failed for {source.name}:\n{detail}") from exc
        return build_pdf(Path(output) / source.with_suffix(".pdf").name, prs)


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("source", type=Path, nargs="?", default=HERE / "main.tex")
    parser.add_argument("-o", "--output", type=Path, help="output deck (default: alongside the input)")
    parser.add_argument("--template", type=Path, help="also save the reusable TNO .potx template")
    parser.add_argument("--source-layout", action="store_true",
                        help="use the restricted source parser for semantic objects such as native tables")
    args = parser.parse_args()
    output = args.output or args.source.with_suffix(".pptx")
    if output.suffix.lower() != ".pptx" or (args.template and args.template.suffix.lower() != ".potx"):
        parser.error("Use .pptx for the presentation and .potx for the template")
    if args.source.suffix.lower() not in ({".tex"} if args.source_layout else {".tex", ".pdf"}):
        parser.error("Supply a .tex source or compiled .pdf (--source-layout requires .tex)")
    try:
        if args.source_layout:
            prs = build(args.source.resolve(), args.template)
        else:
            prs = build_rendered(args.source.resolve())
            if args.template:
                save_template(make_template()[0], args.template)
        prs.save(output)
    except (ExportError, OSError, pymupdf.FileDataError) as exc:
        parser.exit(1, f"PowerPoint export failed: {exc}\n")
    print(f"Wrote {output} ({len(prs.slides)} slides)")
    if args.template:
        print(f"Wrote {args.template}")


if __name__ == "__main__":
    main()
