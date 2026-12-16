"""Transfer the painted objects of a Beamer PDF to editable PowerPoint."""

from collections import defaultdict
from io import BytesIO
from math import atan2, cos, degrees, radians, sin
import warnings

import pymupdf as fitz
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from tno_beamer import ExportError


FONT_FACES = {
    "FSMePro-Light": ("FS Me Pro Light", False, False),
    "FSMePro-Regular": ("FS Me Pro", False, False),
    "FSMePro-Bold": ("FS Me Pro", True, False),
    "PPObjectSans-Regular": ("PP Object Sans", False, False),
    "PPObjectSans-Bold": ("PP Object Sans", True, False),
    "PPObjectSans-Heavy": ("PP Object Sans Heavy", False, False),
    "PPObjectSans-Slanted": ("PP Object Sans", False, True),
}


def element(parent, tag, **attrs):
    child = OxmlElement(tag)
    for key, value in attrs.items():
        child.set(key, str(value))
    parent.append(child)
    return child


def hex_color(components):
    return "".join(f"{round(c * 255):02X}" for c in components)


def alpha(solid, opacity):
    if opacity < 1:
        element(solid[0], "a:alpha", val=round(opacity * 100000))


def box(rect, scale):
    return tuple(Pt(v * scale) for v in (rect.x0, rect.y0, rect.width, rect.height))


def add_path(shapes, drawing, scale, opacity=1, name="PDF vector shape"):
    bounds = drawing["rect"]
    kind = drawing["type"]
    items = drawing["items"]
    shape = shapes.add_shape(MSO_SHAPE.RECTANGLE, *box(bounds, scale))
    if len(items) != 1 or items[0][0] != "re":
        sppr = shape._element.spPr
        sppr.remove(sppr.find(qn("a:prstGeom")))
        geom = OxmlElement("a:custGeom")
        sppr.insert(1, geom)
        element(geom, "a:avLst")
        element(geom, "a:gdLst")
        element(geom, "a:ahLst")
        element(geom, "a:cxnLst")
        element(geom, "a:rect", l="l", t="t", r="r", b="b")
        paths = element(geom, "a:pathLst")
        # DrawingML permits compound paths; keep logo counters in the same path.
        path = element(paths, "a:path", w=max(1, round(bounds.width * 1000)),
                       h=max(1, round(bounds.height * 1000)))

        def segment(tag, *points):
            cmd = element(path, f"a:{tag}")
            for x, y in points:
                element(cmd, "a:pt", x=round((x - bounds.x0) * 1000),
                        y=round((y - bounds.y0) * 1000))

        current = None
        for op, *coords in items:
            if op in {"re", "qu"}:
                if op == "re":
                    rect, orientation = coords
                    points = [rect.tl, rect.tr, rect.br, rect.bl]
                    if orientation < 0:
                        points.reverse()
                else:
                    quad, = coords
                    points = [quad.ul, quad.ur, quad.lr, quad.ll]
                segment("moveTo", points[0])
                for point in points[1:]:
                    segment("lnTo", point)
                element(path, "a:close")
                current = None
            elif op in {"l", "c"}:
                start, *points = coords
                if current is None or start.distance_to(current) > 0.001:
                    if current is not None and "f" in kind:
                        element(path, "a:close")
                    segment("moveTo", start)
                segment("lnTo" if op == "l" else "cubicBezTo", *points)
                current = points[-1]
            else:
                raise ExportError(f"Unrecognized PDF path operator: {op}")
        if current is not None and ("f" in kind or drawing["closePath"]):
            element(path, "a:close")
    shape.name = name
    shape.shadow.inherit = False
    if "f" in kind:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(hex_color(drawing["fill"]))
        alpha(shape._element.spPr.find(qn("a:solidFill")), drawing["fill_opacity"] * opacity)
    else:
        shape.fill.background()
    if "s" in kind:
        shape.line.color.rgb = RGBColor.from_string(hex_color(drawing["color"]))
        shape.line.width = Pt(drawing["width"] * scale)
        ln = shape._element.spPr.find(qn("a:ln"))
        alpha(ln.find(qn("a:solidFill")), drawing["stroke_opacity"] * opacity)
        ln.set("cap", {0: "flat", 1: "rnd", 2: "sq"}[drawing["lineCap"][0]])
        element(ln, {0: "a:miter", 1: "a:round", 2: "a:bevel"}[drawing["lineJoin"]])
        values, _, _ = drawing["dashes"].partition("]")
        lengths = [float(v) for v in values.lstrip("[").split()]
        if lengths and drawing["width"]:
            join = ln[-1]
            dashes = element(ln, "a:custDash")
            join.addprevious(dashes)
            lengths *= 2 if len(lengths) % 2 else 1
            for dash, gap in zip(lengths[::2], lengths[1::2]):
                element(dashes, "a:ds", d=max(1, round(dash / drawing["width"] * 100000)),
                        sp=max(1, round(gap / drawing["width"] * 100000)))
    else:
        shape.line.fill.background()
    return shape


def vector_logo(shapes, file, x, y, height, opacity=1):
    with fitz.open(file) as doc:
        page = doc[0]
        scale = height / page.rect.height
        group = shapes.add_group_shape()
        for drawing in page.get_drawings():
            add_path(group.shapes, drawing, scale, opacity, file.stem)
        group.left += Pt(x)
        group.top += Pt(y)
        group.name = file.stem
        return group


def text_spans(line):
    for span in line["spans"]:
        chars = span["chars"]
        if span["font"] != "PPObjectSans-Heavy" or line["dir"] != (1, 0):
            yield dict(span, text="".join(ch["c"] for ch in chars))
            continue
        # LuaLaTeX uses fixed interword glue in display headings. At large
        # sizes this falls below MuPDF's threshold for inserting a space.
        start = 0
        for i, ch in enumerate(chars):
            if ch["c"] == " " and ch.get("synthetic"):
                gap = ch["bbox"][2] - ch["bbox"][0]
                next_start = i + 1
            elif i and ch["c"] != " " and chars[i - 1]["c"] != " ":
                gap = ch["origin"][0] - chars[i - 1]["bbox"][2]
                if gap < 0.1 * span["size"]:
                    continue
                next_start = i
            else:
                continue
            if start < i:
                yield dict(span, text="".join(c["c"] for c in chars[start:i]))
            # PP Object Sans Heavy's standard space advances by 0.243 em.
            yield dict(span, text=" ", spacing=gap - 0.243 * span["size"])
            start = next_start
        if start < len(chars):
            yield dict(span, text="".join(c["c"] for c in chars[start:]))


def add_text_line(slide, line, scale):
    spans = line["spans"]
    if not any(s["text"].strip() for s in spans):
        return
    dx, dy = line["dir"]
    x0, y0 = spans[0]["origin"]
    if any(abs((s["origin"][1] - y0) * dx - (s["origin"][0] - x0) * dy) > 0.2
           for s in spans):
        # A PDF can position superscripts independently of the surrounding line.
        for span in spans:
            add_text_line(slide, {**line, "bbox": span["bbox"], "spans": [span]}, scale)
        return
    largest = max(spans, key=lambda span: span["size"])
    size = largest["size"]
    left, baseline = spans[0]["origin"]
    right = line["bbox"][2]
    office_ascent = 0.90 * size
    shape = slide.shapes.add_textbox(Pt(left * scale), Pt((baseline - office_ascent) * scale),
                                    Pt(max(size, right - left + size) * scale), Pt(size * 1.4 * scale))
    tf = shape.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    p = tf.paragraphs[0]
    p.space_before = p.space_after = Pt(0)
    p.line_spacing = 1.0
    for span in spans:
        flags = span["flags"]
        face, bold, italic = FONT_FACES.get(
            span["font"], (span["font"], bool(flags & 16), bool(flags & 2)))
        if span["font"].startswith("FSMePro-") and (dx, dy) == (1, 0):
            # The theme shears upright FS Me glyphs (FakeSlant), so there
            # is no italic font flag. The lower-left corner shifts left.
            first = next((ch for ch in span["chars"] if not ch.get("synthetic")), None)
            if first is not None:
                italic |= first["origin"][0] - first["bbox"][0] > 0.01 * span["size"]
        if span["font"].startswith(("CMMI", "CMSY", "CMEX", "CMR")):
            face, italic = "Cambria Math", span["font"].startswith("CMMI")
        run = p.add_run()
        run.text = span["text"]
        run.font.name = face
        run.font.bold = bold
        run.font.italic = italic
        run.font.size = Pt(span["size"] * scale)
        run.font.color.rgb = RGBColor.from_string(f"{span['color']:06X}")
        alpha(run._r.get_or_add_rPr().find(qn("a:solidFill")), span["alpha"] / 255)
        # Enable normal kerning, including on the small footer text.
        run._r.get_or_add_rPr().set("kern", "0")
        if "spacing" in span:
            run._r.get_or_add_rPr().set("spc", str(round(span["spacing"] * scale * 100)))
    if abs(dy) > 0.0001 or dx < 0:
        angle = degrees(atan2(dy, dx))
        shape.rotation = angle % 360
        # Office rotates around the midpoint, not the baseline origin.
        c, s = cos(radians(angle)), sin(radians(angle))
        cx, cy = shape.width / 2, shape.height / 2
        ax, ay = -cx, Pt(office_ascent * scale) - cy
        shape.left += round(ax * (1 - c) + ay * s)
        shape.top += round(ay * (1 - c) - ax * s)


def add_image(slide, block, scale, shade):
    rect = fitz.Rect(block["bbox"])
    data = block["image"]
    if shade:
        with Image.open(BytesIO(data)) as image:
            rgba = image.convert("RGBA")
            rows = [rgba.getpixel((rgba.width // 2, y)) for y in range(rgba.height)]
            # PGF's rounded block uses a narrow vertical gradient between two fills.
            visible = [row for row in rows if row[3]]
            if len(visible) >= 2 and rgba.height <= 32 and all(
                rgba.getpixel((x, y)) == row for y, row in enumerate(rows)
                for x in range(1, rgba.width - 1)
            ):
                shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *box(rect, scale))
                shape.name = "PDF gradient"
                shape.shadow.inherit = False
                shape.line.fill.background()
                shape.fill.gradient()
                shape.fill.gradient_angle = 270
                gradient = shape._element.spPr.find(qn("a:gradFill"))
                stops = gradient.find(qn("a:gsLst"))
                for child in list(stops):
                    stops.remove(child)
                for i, (r, g, b, a) in enumerate(visible):
                    stop = element(stops, "a:gs", pos=round(100000 * i / max(1, len(visible) - 1)))
                    element(stop, "a:srgbClr", val=f"{r:02X}{g:02X}{b:02X}")
                    if a < 255:
                        alpha(stop, a / 255)
                return
        warnings.warn("A complex PDF shading was retained as a picture.", stacklevel=2)
    if block.get("mask"):
        with Image.open(BytesIO(data)) as image, Image.open(BytesIO(block["mask"])) as mask:
            image = image.convert("RGBA")
            image.putalpha(mask.convert("L"))
            out = BytesIO()
            image.save(out, format="PNG")
            data = out.getvalue()
    a, b, c, d, x, y = block["transform"]
    if not shade and (abs(b) > 0.001 or abs(c) > 0.001 or a < 0 or d < 0):
        horizontal, vertical = fitz.Point(a, b), fitz.Point(c, d)
        w, h = abs(horizontal), abs(vertical)
        center = fitz.Point(x, y) + (horizontal + vertical) / 2
        bounds = fitz.Rect(center.x - w / 2, center.y - h / 2,
                           center.x + w / 2, center.y + h / 2)
        pic = slide.shapes.add_picture(BytesIO(data), *box(bounds, scale))
        pic.rotation = degrees(atan2(b, a)) % 360
        if a * d - b * c < 0:
            pic._element.spPr.xfrm.set("flipV", "1")
        full = fitz.Rect(0, 0, 1, 1) * fitz.Matrix(*block["transform"])
        if abs(a * c + b * d) > 0.001 or any(abs(u - v) > 0.01 for u, v in zip(full, rect)):
            warnings.warn("A rotated or skewed PDF image may not preserve clipping or skew.", stacklevel=2)
    else:
        pic = slide.shapes.add_picture(BytesIO(data), *box(rect, scale))
        if not shade:
            # rawdict gives the visible box; the transform gives the full image.
            pic.crop_left = max(0, (rect.x0 - x) / a)
            pic.crop_right = max(0, (x + a - rect.x1) / a)
            pic.crop_top = max(0, (rect.y0 - y) / d)
            pic.crop_bottom = max(0, (y + d - rect.y1) / d)
    pic.name = "PDF shading" if shade else "Imported picture"


def is_rect_clip(clip):
    items = clip["items"]
    if len(items) == 1 and items[0][0] == "re":
        return True
    if len(items) != 4 or any(op != "l" for op, *_ in items):
        return False
    for i, (_, start, end) in enumerate(items):
        if end != items[(i + 1) % 4][1] or not (start.x == end.x or start.y == end.y):
            return False
    return len({(start.x, start.y) for _, start, _ in items}) == 4


def page_objects(page):
    log = page.get_bboxlog()
    if any(op == "stroke-text" for op, _ in log):
        warnings.warn(f"PDF page {page.number + 1}: outlined text may not retain its outline.", stacklevel=2)
    by_origin = defaultdict(list)
    for span in page.get_texttrace():
        if span["type"] in {0, 1}:
            for char in span["chars"]:
                by_origin[tuple(round(v, 2) for v in char[2])].append(span["seqno"])
    blocks = page.get_text("rawdict", clip=fitz.INFINITE_RECT())
    objects = []
    images = [b for b in blocks["blocks"] if b["type"] == 1]
    image_ops = [(i, op) for i, (op, _) in enumerate(log) if op in {"fill-image", "fill-shade"}]
    if len(images) != len(image_ops):
        raise ExportError(f"PDF page {page.number + 1}: cannot match painted images and shadings")
    for block, (seq, op) in zip(images, image_ops):
        objects.append((seq, "image", block, op == "fill-shade"))
    for block in blocks["blocks"]:
        for line in block.get("lines", []):
            seqs = [seq for span in line["spans"] for ch in span["chars"] if not ch.get("synthetic")
                    for seq in by_origin.get(tuple(round(v, 2) for v in ch["origin"]), ())]
            if not seqs:
                continue  # Hidden PDF text, such as an OCR layer.
            line["spans"] = list(text_spans(line))
            objects.append((min(seqs), "text", line, None))
    active = []
    for drawing in page.get_drawings(extended=True):
        level, kind = drawing["level"], drawing["type"]
        while active and active[-1]["level"] >= level:
            active.pop()
        if kind in {"group", "clip"}:
            if kind == "clip" and not is_rect_clip(drawing):
                warnings.warn(f"PDF page {page.number + 1}: nonrectangular vector clipping is not "
                              "transferred to PowerPoint.", stacklevel=2)
            if kind == "group" and drawing["blendmode"] != "Normal":
                warnings.warn(f"PDF page {page.number + 1}: {drawing['blendmode']} blending is not "
                              "transferred to PowerPoint.", stacklevel=2)
            active.append(drawing)
            continue
        opacity, group = 1, None
        for parent in active:
            if parent["type"] == "group":
                opacity *= parent["opacity"]
                if parent["level"]:
                    group = id(parent)
        objects.append((drawing["seqno"], "path", drawing, (opacity, group)))
    return sorted(objects, key=lambda obj: obj[0])


def build_pdf(path, prs=None):
    prs = prs if prs is not None else Presentation()
    blank = min(prs.slide_layouts, key=lambda layout: len(layout.placeholders))
    with fitz.open(path) as pdf:
        if not len(pdf):
            raise ExportError("The PDF has no slides")
        slide_width = 960
        scale = slide_width / pdf[0].rect.width
        prs.slide_width, prs.slide_height = Pt(slide_width), Pt(pdf[0].rect.height * scale)
        for page in pdf:
            if page.rect != pdf[0].rect or page.rotation:
                raise ExportError("All PDF pages must have the same size and no page rotation")
            slide = prs.slides.add_slide(blank)
            slide._element.set("showMasterSp", "0")
            for placeholder in list(slide.placeholders):
                placeholder.element.getparent().remove(placeholder.element)
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = RGBColor(255, 255, 255)
            previous, shapes = None, slide.shapes
            for _, kind, data, extra in page_objects(page):
                if kind == "path":
                    opacity, group = extra
                    if group is not None and previous != group:
                        container = slide.shapes.add_group_shape()
                        container.name = "PDF vector artwork"
                        shapes = container.shapes
                    elif group is None:
                        shapes = slide.shapes
                    add_path(shapes, data, scale, opacity)
                    previous = group
                elif kind == "text":
                    add_text_line(slide, data, scale)
                    previous = None
                else:
                    add_image(slide, data, scale, extra)
                    previous = None
    return prs
