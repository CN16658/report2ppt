"""Editable 16:9 PowerPoint components. Geometry is in inches, fonts in points.

Pass a flat theme dictionary from the academic palette library. Optional keys
are font_en, font_zh, formula_dir and formula_size_pt. Copy latex_to_omml.py and
render_formula.py beside this file.
Table highlight_rows uses zero-based data-row indices (excludes the header).
"""
import hashlib
import re
import subprocess
import sys
import warnings
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

from PIL import Image, ImageChops, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


def _color(theme, key):
    value = theme.get(key, key)
    if isinstance(value, RGBColor):
        return value
    return RGBColor.from_string(value.lstrip("#").upper())


def set_run_font(run, theme, size_pt, bold=False, italic=False, color_hex=None):
    """Bind East Asian and Latin fonts on this run, independent of the master."""
    font = run.font
    font.name = theme.get("font_en", "Arial")
    font.size = Pt(size_pt)
    font.bold = bold
    font.italic = italic
    font.color.rgb = _color(theme, color_hex or "text_main")
    props = run._r.get_or_add_rPr()
    ea = props.find(qn("a:ea"))
    if ea is None:
        ea = OxmlElement("a:ea")
        props.insert_element_before(ea, "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:extLst")
    ea.set("typeface", theme.get("font_zh", "Microsoft YaHei"))
    return run


def add_textbox(slide, left, top, width, height, text, theme, size_pt=12,
                bold=False, italic=False, color_hex=None, align=PP_ALIGN.LEFT,
                anchor=MSO_ANCHOR.MIDDLE, highlight_words=None):
    shape = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    words = sorted(set(filter(None, highlight_words or [])), key=len, reverse=True)
    pattern = "(" + "|".join(map(re.escape, words)) + ")" if words else None
    for index, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = p.space_after = Pt(0)
        for part in re.split(pattern, line) if pattern else [line]:
            if part:
                run = p.add_run()
                run.text = part
                marked = part in words
                set_run_font(run, theme, size_pt, bold or marked, italic,
                             "accent" if marked else color_hex)
    return shape


def _box(slide, theme, x, y, w, h, fill, stroke=None, radius=0):
    """A filled shape without text. Keep rounded corners fixed in physical size."""
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if radius:
        shape.adjustments[0] = min(0.5, radius / min(w, h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = _color(theme, fill)
    if stroke:
        shape.line.color.rgb = _color(theme, stroke)
        shape.line.width = Pt(0.65)
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def draw_badge(slide, theme, left, top, width, height, text, accent="primary", size_pt=11):
    bg = _box(slide, theme, left, top, width, height, accent, radius=height / 2)
    add_textbox(slide, left, top, width, height, text, theme, size_pt, True,
                color_hex="#FFFFFF", align=PP_ALIGN.CENTER)
    return bg


def draw_slide_shell(slide, theme, title, takeaway, section="", page_num=1, highlight_words=None):
    """Pass 2–3 phrases from takeaway for the emphasized conclusion banner."""
    if not 4 <= len(title.strip()) <= 10:
        raise ValueError("A body-slide title must contain 4–10 characters.")
    if not takeaway.strip() or len(takeaway.strip()) > 35 or "\n" in takeaway:
        raise ValueError("Use one takeaway line of at most 35 characters.")
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = _color(theme, "bg")
    _box(slide, theme, .5, .27, .08, .43, "primary")
    add_textbox(slide, .72, .21, 9.05, .55, title, theme, 25, True, color_hex="primary")
    if section:
        draw_badge(slide, theme, 10.12, .30, 2.71, .35, section, "secondary")
    _box(slide, theme, .5, .82, 12.333, .022, "border")
    _box(slide, theme, .5, .82, 2.15, .035, "primary")
    _box(slide, theme, .5, .95, 12.333, .52, "card_bg", "border", .08)
    add_textbox(slide, .68, .96, 11.97, .49, takeaway, theme, 16, highlight_words=highlight_words)
    _box(slide, theme, .5, 7.12, 11.56, .026, "border")
    _box(slide, theme, .5, 7.12, 1.18, .038, "primary")
    draw_badge(slide, theme, 12.17, 7.02, .66, .30, str(page_num))


def draw_card(slide, theme, left, top, width, height, title=None, accent="primary"):
    bg = _box(slide, theme, left, top, width, height, "card_bg", "border", .11)
    if title:
        _box(slide, theme, left+.1, top+.09, width-.2, .39, "#FFFFFF", radius=.05)
        _box(slide, theme, left+.17, top+.16, .04, .23, accent)
        add_textbox(slide, left+.29, top+.1, width-.53, .36, title, theme, 14, True,
                    color_hex=accent)
    return bg


def draw_subcard(slide, theme, left, top, width, height, title=None, number=None,
                 accent="secondary", body=None):
    bg = _box(slide, theme, left, top, width, height, "#FFFFFF", "border", .08)
    inset = .16
    if number is not None:
        draw_badge(slide, theme, left+inset, top+.11, .45, .29, str(number), accent)
        inset += .55
    if title:
        add_textbox(slide, left+inset, top+.09, width-inset-.16, .34, title,
                    theme, 14, True, color_hex=accent)
    if body:
        start = .52 if title or number is not None else .14
        add_textbox(slide, left+.16, top+start, width-.32, height-start-.12,
                    body, theme, anchor=MSO_ANCHOR.TOP)
    return bg


def draw_kpi_card(slide, theme, left, top, width, height, value, label, sublabel="", accent="accent"):
    bg = _box(slide, theme, left, top, width, height, "#FFFFFF", "border", .09)
    _box(slide, theme, left+.10, top+.13, .045, height-.26, accent)
    x, w = left+.24, width-.39
    add_textbox(slide, x, top+.06, w, height*.40, value, theme, 25, True, color_hex=accent)
    add_textbox(slide, x, top+height*.45, w, height*.25, label, theme, 13, True)
    if sublabel:
        add_textbox(slide, x, top+height*.71, w, height*.24, sublabel, theme, 11,
                    color_hex="text_muted")
    return bg


def _highlight(slide, theme, x, y, w, h):
    bg = _box(slide, theme, x, y, w, h, "highlight_bg", "accent", .08)
    _box(slide, theme, x+.09, y+.12, .045, h-.24, "accent")
    return bg


def draw_highlight_box(slide, theme, left, top, width, height, title, lines):
    bg = _highlight(slide, theme, left, top, width, height)
    add_textbox(slide, left+.23, top+.09, width-.39, .34, title, theme, 14, True,
                color_hex="accent")
    text = lines if isinstance(lines, str) else "\n".join(lines)
    add_textbox(slide, left+.23, top+.49, width-.39, height-.61, text, theme,
                anchor=MSO_ANCHOR.TOP)
    return bg


def add_styled_table(slide, theme, left, top, width, height, headers, rows, highlight_rows=None):
    data = [headers, *rows]
    if not headers or any(len(row) != len(headers) for row in data):
        raise ValueError("Table headers and data rows must have the same nonzero width.")
    table = slide.shapes.add_table(len(data), len(headers), Inches(left), Inches(top),
                                   Inches(width), Inches(height)).table
    table.first_row = table.horz_banding = False
    marked = set(highlight_rows or [])
    for i, row in enumerate(data):
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            selected = i > 0 and i-1 in marked
            fill = "card_bg" if i == 0 else "highlight_bg" if selected else "#FFFFFF"
            cell.fill.solid()
            cell.fill.fore_color.rgb = _color(theme, fill)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(.08)
            cell.margin_top = cell.margin_bottom = Inches(.025)
            cell.text_frame.word_wrap = True
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = str(value)
            set_run_font(run, theme, 12, bold=i == 0 or selected,
                         color_hex="accent" if selected else "text_main")
            props = cell._tc.get_or_add_tcPr()
            for side in ("lnL", "lnR", "lnT", "lnB"):
                line = OxmlElement("a:" + side)
                line.set("w", str(Pt(.5)))
                solid = OxmlElement("a:solidFill")
                rgb = OxmlElement("a:srgbClr")
                rgb.set("val", str(_color(theme, "border")))
                solid.append(rgb)
                line.append(solid)
                props.insert_element_before(line, "a:solidFill", "a:extLst")
    return table


def _fit_image(slide, image, x, y, w, h, max_inches_per_px=None):
    if w <= 0 or h <= 0:
        raise ValueError("The image area must be positive after padding and captions.")
    scale = min(w / image.width, h / image.height)
    if max_inches_per_px:
        scale = min(scale, max_inches_per_px)
    pic_w, pic_h = image.width * scale, image.height * scale
    stream = BytesIO()
    save_options = {"dpi": (300, 300)} if max_inches_per_px else {}
    image.save(stream, format="PNG", **save_options)
    stream.seek(0)
    return slide.shapes.add_picture(stream, Inches(x+(w-pic_w)/2), Inches(y+(h-pic_h)/2),
                                    Inches(pic_w), Inches(pic_h))


def add_framed_image(slide, theme, img_path, left, top, width, height, caption=None,
                     trim_whitespace=True):
    with Image.open(img_path) as src:
        rgba = ImageOps.exif_transpose(src).convert("RGBA")
    image = Image.new("RGB", rgba.size, "white")
    image.paste(rgba, mask=rgba.getchannel("A"))
    if trim_whitespace:
        bounds = ImageChops.difference(image, Image.new("RGB", image.size, "white")).getbbox()
        if bounds:
            image = ImageOps.expand(image.crop(bounds), border=5, fill="white")
    _box(slide, theme, left, top, width, height, "#FFFFFF", "border", .075)
    caption_h = .33 if caption else 0
    pic = _fit_image(slide, image, left+.12, top+.10, width-.24, height-.20-caption_h)
    if caption:
        add_textbox(slide, left+.13, top+height-.40, width-.26, .32, caption,
                    theme, 10, align=PP_ALIGN.CENTER)
    return pic


def _render_extended_math(expression, png, size, color):
    """MathML layout for environments such as bmatrix not handled by Mathtext."""
    try:
        import ziamath
        import pymupdf
    except ImportError as exc:
        raise RuntimeError("Extended math needs ziamath, latex2mathml and PyMuPDF, "
                           "or render the original expression with a full LaTeX engine.") from exc
    expr = expression.strip().removeprefix("$").removesuffix("$")
    previous = ziamath.config.svg2
    try:
        ziamath.config.svg2 = False
        svg = ziamath.Latex(expr, size=size, color=color, margin=3).svg()
    finally:
        ziamath.config.svg2 = previous
    with pymupdf.open(stream=svg.encode(), filetype="svg") as doc:
        pix = doc[0].get_pixmap(dpi=300, alpha=True)
        pix.save(str(png))


def _formula_image(folder, key, latex_expr, font_size, color):
    renderer = Path(__file__).with_name("render_formula.py")
    if not renderer.is_file():
        raise FileNotFoundError(f"Copy the packaged render_formula.py beside {__file__}")
    with TemporaryDirectory(dir=folder) as tmp:
        source, png = Path(tmp)/"formula.tex", Path(tmp)/"formula.png"
        source.write_text(latex_expr, encoding="utf-8")
        cmd = [sys.executable, str(renderer), str(source), str(png), "--size", str(font_size),
               "--color", color]
        result = subprocess.run(cmd, capture_output=True, text=True, errors="replace")
        if result.returncode:
            try:
                _render_extended_math(latex_expr, png, font_size, color)
            except Exception as exc:
                raise RuntimeError(f"Formula rendering failed: {exc}\n{result.stderr.strip()}") from exc
        with Image.open(png) as src:
            image = src.convert("RGBA")
        if not image.getchannel("A").getbbox():
            raise ValueError("The equation rendered as an empty image.")
        source.replace(folder/f"{key}.tex")
        png.replace(folder/f"{key}.png")
    return image


def add_formula_block(slide, theme, latex_expr, left, top, width, height, label=None,
                      desc=None, font_size=None, as_image=False):
    """Insert editable Office Math; name any image fallback for final delivery audit."""
    if __package__:
        from .latex_to_omml import ConversionError, append_equation, convert_latex
    else:
        from latex_to_omml import ConversionError, append_equation, convert_latex

    if font_size is None:
        font_size = theme.get("formula_size_pt", theme.get("body_size_pt", 20))
    color = "#" + str(_color(theme, "text_main"))
    folder = Path(theme.get("formula_dir", Path.cwd() / "公式"))
    folder.mkdir(parents=True, exist_ok=True)
    key = hashlib.sha256(f"{font_size}\\n{color}\\n{latex_expr}".encode()).hexdigest()[:20]
    equation = None
    fallback = None
    if not as_image:
        try:
            equation, backend = convert_latex(latex_expr)
        except ConversionError as exc:
            fallback = str(exc)
    if equation is None:
        image = _formula_image(folder, key, latex_expr, font_size, color)
        if fallback:
            warnings.warn(f"OMML 降级为公式图片（{label or key}）：{fallback}", stacklevel=2)
    else:
        (folder / f"{key}.tex").write_text(latex_expr, encoding="utf-8")
    _highlight(slide, theme, left, top, width, height)
    top_pad = .48 if label else .13
    bottom_pad = .43 if desc else .13
    if label:
        add_textbox(slide, left+.24, top+.09, width-.40, .34, label, theme, 14,
                    True, color_hex="accent")
    x, y = left+.23, top+top_pad
    w, h = width-.39, height-top_pad-bottom_pad
    if equation is not None:
        shape = add_textbox(slide, x, y, w, h, "", theme, size_pt=font_size,
                            align=PP_ALIGN.CENTER)
        append_equation(shape.text_frame.paragraphs[0], equation, font_size, color)
        shape.name = f"原生公式-{backend}-{key}"
    else:
        shape = _fit_image(slide, image, x, y, w, h, max_inches_per_px=1/300)
        status = "OMML降级" if fallback else "指定图片"
        shape.name = f"公式图片-{status}-{key}"
        detail = f" | {fallback}" if fallback else ""
        shape._element.nvPicPr.cNvPr.set("descr", f"{label or '公式'} | {status} | {latex_expr}{detail}")
    if desc:
        add_textbox(slide, left+.23, top+height-.40, width-.39, .30, desc, theme,
                    11, align=PP_ALIGN.CENTER)
    return shape
