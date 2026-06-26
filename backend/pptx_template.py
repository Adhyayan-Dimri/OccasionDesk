from __future__ import annotations

import io
import os
import re
import shutil
import tempfile
import uuid
from datetime import date

from PIL import Image, ImageDraw, ImageFont
from pptx.oxml.ns import qn

OUTPUT_WIDTH = 1600
WINDOWS_FONTS = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")

FACE_FILES = {
    "book antiqua": ("BKANT.TTF", "BKANT.TTF", "BKANT.TTF", "timesbi.ttf"),
    "amasis mt pro black": ("georgiaz.ttf", "georgiaz.ttf", "georgiai.ttf", "georgiaz.ttf"),
    "amasis mt pro": ("georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf"),
}


def _ordinal(n: int) -> str:
    if 11 <= (n % 100) <= 13:
        return f"{n}th"
    suffix = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"


def _pt_to_px(size_pt: float, prs, canvas_width: int) -> int:
    slide_inches = prs.slide_width / 914400
    px_per_inch = canvas_width / max(slide_inches, 1)
    return max(8, int(round(size_pt / 72 * px_per_inch)))


def _typeface_from_run(run) -> str | None:
    r_pr = run._r.rPr
    if r_pr is None:
        return None
    latin = r_pr.find(qn("a:latin"))
    if latin is not None:
        return latin.get("typeface")
    return None


def _run_size_pt(run, default_pt: float = 18.0) -> float:
    try:
        if run.font.size is not None:
            return run.font.size.pt
    except Exception:
        pass
    r_pr = run._r.rPr
    if r_pr is not None and r_pr.sz is not None:
        return r_pr.sz / 100.0
    return default_pt


def _run_bold(run) -> bool:
    try:
        if run.font.bold is not None:
            return bool(run.font.bold)
    except Exception:
        pass
    r_pr = run._r.rPr
    return bool(r_pr is not None and r_pr.get("b") in ("1", "true", True))


def _run_italic(run) -> bool:
    try:
        if run.font.italic is not None:
            return bool(run.font.italic)
    except Exception:
        pass
    r_pr = run._r.rPr
    return bool(r_pr is not None and r_pr.get("i") in ("1", "true", True))


def _run_color(run) -> tuple[int, int, int]:
    try:
        if run.font.color is not None and run.font.color.type is not None:
            rgb = run.font.color.rgb
            return (rgb[0], rgb[1], rgb[2])
    except Exception:
        pass
    r_pr = run._r.rPr
    if r_pr is not None:
        srgb = r_pr.find(qn("a:solidFill"))
        if srgb is not None:
            clr = srgb.find(qn("a:srgbClr"))
            if clr is not None:
                val = clr.get("val", "000000")
                return (int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16))
    return (0, 0, 0)


def _font_path(typeface: str | None, bold: bool, italic: bool) -> str:
    key = (typeface or "").strip().lower()
    regular, b, i, bi = FACE_FILES.get(key, ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"))
    fname = bi if bold and italic else b if bold else i if italic else regular
    path = os.path.join(WINDOWS_FONTS, fname)
    if os.path.isfile(path):
        return path
    for fallback in ("arial.ttf", "times.ttf", "calibri.ttf"):
        p = os.path.join(WINDOWS_FONTS, fallback)
        if os.path.isfile(p):
            return p
    return regular


def _load_run_font(run, prs, canvas_width: int, default_pt: float = 18.0) -> ImageFont.FreeTypeFont:
    typeface = run.font.name or _typeface_from_run(run)
    bold = _run_bold(run)
    italic = _run_italic(run)
    px = _pt_to_px(_run_size_pt(run, default_pt), prs, canvas_width)
    return ImageFont.truetype(_font_path(typeface, bold, italic), px)


def _fit_line_font(text: str, run, prs, canvas_width: int, max_width: int,
                   draw: ImageDraw.ImageDraw, default_pt: float) -> ImageFont.FreeTypeFont:
    typeface = run.font.name or _typeface_from_run(run)
    bold = _run_bold(run)
    italic = _run_italic(run)
    start_pt = _run_size_pt(run, default_pt)
    for pt in range(int(start_pt * 100), 800, -25):
        size_pt = pt / 100.0
        px = _pt_to_px(size_pt, prs, canvas_width)
        font = ImageFont.truetype(_font_path(typeface, bold, italic), px)
        if draw.textlength(text, font=font) <= max_width:
            return font
    return _load_run_font(run, prs, canvas_width, default_pt)


def _emu_to_px(emu: int, slide_emu: int, canvas_px: int) -> int:
    if not slide_emu:
        return 0
    return int(round(emu * canvas_px / slide_emu))


def _replace_anniversary_details(text: str, event_date: str, years: int) -> str:
    d = date.fromisoformat(event_date)
    day = _ordinal(d.day)
    month = d.strftime("%B")
    yrs = _ordinal(years)
    text = re.sub(r"\d+(?:st|nd|rd|th)\s+[A-Za-z]+", f"{day} {month}", text, count=1)
    text = re.sub(
        r"your\s+\d+(?:st|nd|rd|th)\s+Anniversary",
        f"your {yrs} Anniversary",
        text,
        count=1,
        flags=re.I,
    )
    return text


def _dear_line(name: str) -> str:
    return f"Dear {name},"


def _is_dear_box(text: str) -> bool:
    return bool(re.match(r"^\s*Dear\s+", text, re.I))


def _is_anniversary_body(text: str) -> bool:
    lower = text.lower()
    return "anniversary" in lower and "gmr family" in lower


def _replace_dear_shape(shape, name: str) -> None:
    tf = shape.text_frame
    if not tf.paragraphs:
        return
    para = tf.paragraphs[0]
    replaced = False
    for run in para.runs:
        chunk = run.text.strip()
        if chunk and not chunk.lower().startswith("dear") and chunk != ",":
            run.text = name
            replaced = True
            break
    if not replaced and len(para.runs) >= 2:
        para.runs[1].text = name
    for para in tf.paragraphs[1:]:
        for run in para.runs:
            run.text = ""
        para.text = ""


def _apply_text_keep_format(shape, new_text: str) -> None:
    tf = shape.text_frame
    new_lines = [line for line in new_text.split("\n") if line.strip()]
    content_indices = [i for i, para in enumerate(tf.paragraphs) if para.text.strip()]
    if len(content_indices) == len(new_lines):
        for line, para_idx in zip(new_lines, content_indices):
            para = tf.paragraphs[para_idx]
            if para.runs:
                para.runs[0].text = line
                for run in para.runs[1:]:
                    run.text = ""
            else:
                para.text = line


def personalize_pptx_shapes(
    slide,
    employee_name: str,
    event_type: str,
    event_date: str | None,
    years: int | None,
) -> None:
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text
        if _is_dear_box(text):
            _replace_dear_shape(shape, employee_name)
        elif event_type == "anniversary" and _is_anniversary_body(text) and event_date and years:
            _apply_text_keep_format(shape, _replace_anniversary_details(text, event_date, years))


def _paragraph_gap_px(para, prs, canvas_width: int) -> int:
    try:
        if para.space_after is not None and para.space_after.pt:
            return _pt_to_px(para.space_after.pt, prs, canvas_width)
    except Exception:
        pass
    return 0


def _is_birthday_tagline(text: str) -> bool:
    lower = text.lower()
    return "birthday" in lower and "incredible" in lower


def _measure_paragraph(para, prs, canvas_width: int, max_width: int, draw: ImageDraw.ImageDraw,
                       default_pt: float) -> tuple[int, list[list[tuple]], int]:
    if not para.text.strip():
        return 0, [], 0

    if _is_dear_box(para.text):
        segments: list[tuple[str, ImageFont.FreeTypeFont, tuple[int, int, int]]] = []
        line_h = 0
        for run in para.runs:
            if not run.text:
                continue
            font = _load_run_font(run, prs, canvas_width, 40.0)
            color = _run_color(run)
            segments.append((run.text, font, color))
            line_h = max(line_h, int(font.size * 1.15))
        if segments:
            return max(line_h, 1), [segments], max(line_h, 1)

    if len(para.runs) == 1 and para.runs[0].text.strip():
        run = para.runs[0]
        text = run.text.strip()
        if _is_birthday_tagline(text):
            font = _fit_line_font(text, run, prs, canvas_width, max_width, draw, default_pt)
            color = _run_color(run)
            line_h = max(int(font.size * 1.15), 1)
            return line_h, [[(text, font, color)]], line_h

    lines_out: list[list[tuple[str, ImageFont.FreeTypeFont, tuple[int, int, int]]]] = []
    current_line: list[tuple[str, ImageFont.FreeTypeFont, tuple[int, int, int]]] = []
    current_width = 0.0
    line_height = 0

    def flush_line() -> None:
        nonlocal current_line, current_width, line_height
        if current_line:
            lines_out.append(current_line)
        current_line = []
        current_width = 0.0

    for run in para.runs:
        if not run.text:
            continue
        font = _load_run_font(run, prs, canvas_width, default_pt)
        color = _run_color(run)
        line_height = max(line_height, int(font.size * 1.15))

        words = run.text.split(" ")
        for wi, word in enumerate(words):
            piece = word if wi == 0 else " " + word
            w = draw.textlength(piece, font=font)
            if current_width + w > max_width and current_line:
                flush_line()
                piece = word
                w = draw.textlength(piece, font=font)
            current_line.append((piece, font, color))
            current_width += w

    flush_line()
    if not lines_out:
        return 0, [], 0

    line_height = max(line_height, 1)
    return len(lines_out) * line_height, lines_out, line_height


def _measure_textbox(shape, prs, canvas_width: int, canvas_height: int,
                     draw: ImageDraw.ImageDraw) -> tuple[int, list]:
    tf = shape.text_frame
    left = _emu_to_px(shape.left, prs.slide_width, canvas_width)
    top = _emu_to_px(shape.top, prs.slide_height, canvas_height)
    width = max(1, _emu_to_px(shape.width, prs.slide_width, canvas_width))
    height = max(1, _emu_to_px(shape.height, prs.slide_height, canvas_height))
    left += _emu_to_px(tf.margin_left, prs.slide_width, canvas_width)
    top += _emu_to_px(tf.margin_top, prs.slide_height, canvas_height)
    width -= _emu_to_px(tf.margin_left + tf.margin_right, prs.slide_width, canvas_width)
    height -= _emu_to_px(tf.margin_top + tf.margin_bottom, prs.slide_height, canvas_height)

    default_pt = 20.0 if _is_dear_box(tf.text) or _is_anniversary_body(tf.text) else 18.0
    blocks: list[tuple[int, list, int]] = []
    total = 0
    para_gap = 0

    for para in tf.paragraphs:
        if not para.text.strip():
            continue
        para_h, line_groups, line_h = _measure_paragraph(
            para, prs, canvas_width, width, draw, default_pt
        )
        if not line_groups:
            continue
        gap = _paragraph_gap_px(para, prs, canvas_width)
        if blocks:
            para_gap = max(para_gap, int(line_h * 0.55))
        blocks.append((para_h + gap, line_groups, line_h))
        total += para_h + gap

    if len(blocks) > 1:
        total += para_gap * (len(blocks) - 1)

    return total, blocks, left, top, width, height, para_gap


def _render_textbox(draw: ImageDraw.ImageDraw, shape, prs, canvas_width: int, canvas_height: int) -> None:
    tf = shape.text_frame
    if not tf.text.strip():
        return

    total_h, blocks, left, top, width, height, para_gap = _measure_textbox(
        shape, prs, canvas_width, canvas_height, draw
    )
    if not blocks:
        return

    use_bottom = len(blocks) > 1
    y = top + (height - total_h) if use_bottom else top

    for i, (para_h, line_groups, line_h) in enumerate(blocks):
        for line in line_groups:
            x = left
            for piece, font, color in line:
                draw.text((x, y), piece, font=font, fill=color)
                x += draw.textlength(piece, font=font)
            y += line_h
        if use_bottom and i < len(blocks) - 1:
            y += para_gap


def _paste_picture(canvas: Image.Image, pic: Image.Image, left: int, top: int,
                   box_w: int, box_h: int, mode: str = "contain") -> None:
    img_w, img_h = pic.size
    if img_w <= 0 or img_h <= 0 or box_w <= 0 or box_h <= 0:
        return

    if mode == "cover":
        scale = max(box_w / img_w, box_h / img_h)
    else:
        scale = min(box_w / img_w, box_h / img_h)

    new_w = max(1, int(img_w * scale))
    new_h = max(1, int(img_h * scale))
    resized = pic.resize((new_w, new_h), Image.LANCZOS)
    x = left + (box_w - new_w) // 2
    y = top + (box_h - new_h) // 2

    if mode == "cover" and (new_w > box_w or new_h > box_h):
        crop_x = max(0, (new_w - box_w) // 2)
        crop_y = max(0, (new_h - box_h) // 2)
        resized = resized.crop((crop_x, crop_y, crop_x + box_w, crop_y + box_h))
        x, y = left, top

    if resized.mode == "RGBA":
        canvas.paste(resized, (x, y), resized)
    else:
        canvas.paste(resized, (x, y))


def _picture_mode(shape, prs) -> str:
    if shape.width >= prs.slide_width * 0.65:
        return "cover"
    return "contain"


def render_slide_to_image(pptx_path: str, out_path: str, canvas_width: int = OUTPUT_WIDTH) -> None:
    from template_utils import export_pptx_slide_to_png

    if export_pptx_slide_to_png(pptx_path, out_path, canvas_width):
        return

    from pptx import Presentation
    from pptx.enum.dml import MSO_FILL_TYPE
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    prs = Presentation(pptx_path)
    slide = prs.slides[0]
    canvas_height = max(1, int(canvas_width * prs.slide_height / prs.slide_width))
    canvas = Image.new("RGB", (canvas_width, canvas_height), (255, 255, 255))

    try:
        fill = slide.background.fill
        if fill.type == MSO_FILL_TYPE.SOLID:
            rgb = fill.foreground_color.rgb
            canvas = Image.new("RGB", (canvas_width, canvas_height), (rgb[0], rgb[1], rgb[2]))
        elif fill.type == MSO_FILL_TYPE.PICTURE:
            bg = Image.open(io.BytesIO(fill.image.blob)).convert("RGB")
            canvas = bg.resize((canvas_width, canvas_height), Image.LANCZOS)
    except Exception:
        pass

    for shape in slide.shapes:
        if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
            continue
        try:
            pic = Image.open(io.BytesIO(shape.image.blob)).convert("RGBA")
            left = _emu_to_px(shape.left, prs.slide_width, canvas_width)
            top = _emu_to_px(shape.top, prs.slide_height, canvas_height)
            w = max(1, _emu_to_px(shape.width, prs.slide_width, canvas_width))
            h = max(1, _emu_to_px(shape.height, prs.slide_height, canvas_height))
            mode = _picture_mode(shape, prs)
            _paste_picture(canvas, pic, left, top, w, h, mode)
        except Exception:
            continue

    draw = ImageDraw.Draw(canvas)
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            _render_textbox(draw, shape, prs, canvas_width, canvas_height)

    final = canvas.convert("RGB")
    if canvas_width != OUTPUT_WIDTH:
        final_h = max(1, int(OUTPUT_WIDTH * prs.slide_height / prs.slide_width))
        final = final.resize((OUTPUT_WIDTH, final_h), Image.LANCZOS)
    final.save(out_path, "PNG", optimize=True)


def generate_from_pptx_template(
    template_path: str,
    employee_name: str,
    event_type: str,
    output_path: str,
    event_date: str | None = None,
    years: int | None = None,
) -> str:
    work_dir = tempfile.mkdtemp(prefix="occasion-pptx-")
    try:
        working = os.path.join(work_dir, f"{uuid.uuid4().hex}.pptx")
        shutil.copy2(template_path, working)

        from pptx import Presentation

        prs = Presentation(working)
        personalize_pptx_shapes(prs.slides[0], employee_name, event_type, event_date, years)
        prs.save(working)

        render_slide_to_image(working, output_path)
        return output_path
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)
