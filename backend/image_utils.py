import io
import os
import random
import requests
from PIL import Image, ImageDraw, ImageFont, ImageFilter

from template_utils import resolve_template_to_image, is_pptx_template
from pptx_template import generate_from_pptx_template
FONT_DIR = os.path.join(os.path.dirname(__file__), "fonts")
FONT_BOLD = os.path.join(FONT_DIR, "Poppins-Bold.ttf")
FONT_REGULAR = os.path.join(FONT_DIR, "Poppins-Regular.ttf")

OUTPUT_SIZE = 1600
SUPERSAMPLE = 2
CANVAS = OUTPUT_SIZE * SUPERSAMPLE

CORAL = (255, 104, 89)
GOLD = (217, 164, 65)
INK = (43, 30, 53)

BIRTHDAY_FALLBACK_COLORS = [(123, 47, 247), (76, 29, 149)]
ANNIVERSARY_FALLBACK_COLORS = [(20, 99, 89), (12, 54, 48)]


def _load_font(path: str, size: int) -> ImageFont.FreeTypeFont:
    try:
        return ImageFont.truetype(path, size)
    except Exception:
        return ImageFont.load_default()


def generate_background_via_ai(prompt: str, size: int = OUTPUT_SIZE) -> Image.Image:
    encoded = requests.utils.quote(prompt)
    seed = random.randint(0, 999_999)
    gen_size = max(size, 1024)
    models = ("flux", "flux-realism")
    last_error = None
    for model in models:
        url = (
            f"https://image.pollinations.ai/prompt/{encoded}"
            f"?width={gen_size}&height={gen_size}&model={model}"
            f"&enhance=true&nologo=true&seed={seed}"
        )
        try:
            response = requests.get(url, timeout=60)
            response.raise_for_status()
            return Image.open(io.BytesIO(response.content)).convert("RGB")
        except Exception as exc:
            last_error = exc
    raise last_error or RuntimeError("AI background generation failed")


def _sample_edge_color(img: Image.Image) -> tuple[int, int, int]:
    img = img.convert("RGB")
    w, h = img.size
    pixels = []
    for x in range(w):
        pixels.append(img.getpixel((x, 0)))
        pixels.append(img.getpixel((x, h - 1)))
    for y in range(h):
        pixels.append(img.getpixel((0, y)))
        pixels.append(img.getpixel((w - 1, y)))
    return tuple(sum(c[i] for c in pixels) // len(pixels) for i in range(3))


def _fit_template_image(img: Image.Image, size: int) -> Image.Image:
    img = img.convert("RGB")
    iw, ih = img.size
    fill = _sample_edge_color(img)
    canvas = Image.new("RGB", (size, size), fill)
    scale = min(size / iw, size / ih)
    new_w, new_h = max(1, int(iw * scale)), max(1, int(ih * scale))
    resized = img.resize((new_w, new_h), Image.LANCZOS)
    canvas.paste(resized, ((size - new_w) // 2, (size - new_h) // 2))
    return canvas


def _vertical_gradient(size: int, colors: list) -> Image.Image:
    top, bottom = colors
    grad = Image.new("RGB", (1, size), 0)
    for y in range(size):
        t = y / max(size - 1, 1)
        r = round(top[0] + (bottom[0] - top[0]) * t)
        g = round(top[1] + (bottom[1] - top[1]) * t)
        b = round(top[2] + (bottom[2] - top[2]) * t)
        grad.putpixel((0, y), (r, g, b))
    return grad.resize((size, size))
def _fit_font(draw: ImageDraw.ImageDraw, text: str, font_path: str, max_width: float,
              start_size: int, min_size: int = 40) -> ImageFont.FreeTypeFont:
    size = start_size
    while size > min_size:
        font = _load_font(font_path, size)
        if draw.textlength(text, font=font) <= max_width:
            return font
        size -= 6
    return _load_font(font_path, min_size)


def _spaced(text: str) -> str:
    return " ".join(list(text.upper()))


def _draw_centered_with_shadow(base_draw, shadow_draw, text: str, y: float, canvas_width: int,
                                font, fill, shadow_offset: int = 8) -> None:
    w = base_draw.textlength(text, font=font)
    x = (canvas_width - w) / 2
    shadow_draw.text((x, y + shadow_offset), text, font=font, fill=(0, 0, 0, 255))
    base_draw.text((x, y), text, font=font, fill=fill, stroke_fill=(0, 0, 0, 90), stroke_width=2)


def _scatter_confetti(draw, canvas: int, count: int = 22) -> None:
    palette = [CORAL, GOLD, (255, 255, 255)]
    rng = random.Random()
    for _ in range(count):
        x = rng.uniform(0.04, 0.96) * canvas
        y = rng.uniform(0.04, 0.42) * canvas
        r = rng.uniform(0.004, 0.009) * canvas
        color = rng.choice(palette)
        alpha = rng.randint(110, 200)
        draw.ellipse([x - r, y - r, x + r, y + r], fill=(*color, alpha))


def _badge(draw, canvas: int, label: str, font, accent) -> None:
    text = _spaced(label)
    pad_x, pad_y = canvas * 0.022, canvas * 0.012
    w = draw.textlength(text, font=font)
    h = font.size
    box_w, box_h = w + pad_x * 2, h + pad_y * 2
    x0 = (canvas - box_w) / 2
    y0 = canvas * 0.07
    draw.rounded_rectangle([x0, y0, x0 + box_w, y0 + box_h], radius=box_h / 2, fill=(*accent, 235))
    draw.text((x0 + pad_x, y0 + pad_y * 0.85), text, font=font, fill=(255, 255, 255, 255))


def _default_prompt(event_type: str) -> str:
    if event_type == "birthday":
        return (
            "luxury birthday celebration flat-lay backdrop, premium satin ribbons, "
            "scattered rose petals, soft pastel balloons with subtle gold accents, "
            "warm cinematic golden-hour lighting, shallow depth of field, creamy "
            "bokeh, editorial product photography, 8k, ultra sharp, elegant and "
            "festive, no text, no people, no logos, no watermark"
        )
    return (
        "premium corporate milestone celebration backdrop, champagne gold confetti, "
        "elegant amber bokeh lights, refined modern office party atmosphere, "
        "warm sophisticated lighting, shallow depth of field, editorial photography, "
        "8k, ultra sharp, professional and celebratory, no text, no people, "
        "no logos, no watermark"
    )


def _short_note(event_type: str, employee_name: str, years: int | None = None) -> str:
    first = employee_name.strip().split()[0] if employee_name.strip() else "you"
    if event_type == "birthday":
        return f"Wishing you a day filled with joy, {first}!"
    if years:
        return f"Thank you for {years} incredible year{'s' if years != 1 else ''}, {first}!"
    return f"Thank you for everything you bring to our team, {first}!"


def create_event_image(
    employee_name: str,
    event_type: str,
    years: int | None = None,
    template_path: str | None = None,
    background_prompt: str | None = None,
    text_color: str = "#FFFFFF",
    output_path: str = "output.png",
    event_date: str | None = None,
) -> str:
    used_template = bool(template_path and os.path.exists(template_path))

    if used_template and is_pptx_template(template_path):
        generate_from_pptx_template(
            template_path=template_path,
            employee_name=employee_name,
            event_type=event_type,
            output_path=output_path,
            event_date=event_date,
            years=years,
        )
        return output_path

    accent = CORAL if event_type == "birthday" else GOLD

    if used_template:
        base = _fit_template_image(resolve_template_to_image(template_path), OUTPUT_SIZE)
    else:
        prompt = background_prompt or _default_prompt(event_type)
        try:
            base = generate_background_via_ai(prompt)
            base = base.resize((OUTPUT_SIZE, OUTPUT_SIZE), Image.LANCZOS)
        except Exception:
            colors = BIRTHDAY_FALLBACK_COLORS if event_type == "birthday" else ANNIVERSARY_FALLBACK_COLORS
            base = _vertical_gradient(OUTPUT_SIZE, colors)

    base = base.resize((CANVAS, CANVAS), Image.LANCZOS).convert("RGBA")

    overlay = Image.new("RGBA", (CANVAS, CANVAS), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)

    if not used_template:
        gradient_top = int(CANVAS * 0.50)
        for y in range(gradient_top, CANVAS):
            t = (y - gradient_top) / (CANVAS - gradient_top)
            alpha = int(190 * (t ** 1.4))
            draw.line([(0, y), (CANVAS, y)], fill=(0, 0, 0, alpha))

        _scatter_confetti(draw, CANVAS)

        badge_font = _load_font(FONT_BOLD, int(CANVAS * 0.026))
        _badge(draw, CANVAS, "Birthday" if event_type == "birthday" else "Work Anniversary",
               badge_font, accent)

    headline = "Happy Birthday!" if event_type == "birthday" else "Happy Anniversary!"
    sub_line = ""
    if event_type == "anniversary" and years:
        sub_line = f"{years} Year{'s' if years != 1 else ''} with us"
    note_line = "" if used_template else _short_note(event_type, employee_name, years)

    headline_font = _fit_font(draw, headline, FONT_BOLD, CANVAS * 0.86, int(CANVAS * 0.095))
    name_font = _fit_font(draw, employee_name, FONT_BOLD, CANVAS * 0.86, int(CANVAS * 0.078))
    sub_font = _load_font(FONT_REGULAR, int(CANVAS * 0.034))
    note_font = _load_font(FONT_REGULAR, int(CANVAS * 0.028))

    shadow_layer = Image.new("RGBA", (CANVAS, CANVAS), (0, 0, 0, 0))
    shadow_draw = ImageDraw.Draw(shadow_layer)

    y = CANVAS * 0.615
    _draw_centered_with_shadow(draw, shadow_draw, headline, y, CANVAS, headline_font, text_color)
    y += headline_font.size + CANVAS * 0.018
    _draw_centered_with_shadow(draw, shadow_draw, employee_name, y, CANVAS, name_font, text_color)
    if sub_line:
        y += name_font.size + CANVAS * 0.014
        _draw_centered_with_shadow(draw, shadow_draw, sub_line, y, CANVAS, sub_font, text_color)
    if note_line:
        y += (sub_font.size if sub_line else name_font.size) + CANVAS * 0.016
        note_font = _fit_font(draw, note_line, FONT_REGULAR, CANVAS * 0.80, int(CANVAS * 0.028), min_size=28)
        _draw_centered_with_shadow(draw, shadow_draw, note_line, y, CANVAS, note_font, text_color)

    shadow_layer = shadow_layer.filter(ImageFilter.GaussianBlur(CANVAS * 0.006))

    if not used_template:
        rule_w = CANVAS * 0.12
        rule_y = CANVAS * 0.605
        draw.rounded_rectangle(
            [(CANVAS - rule_w) / 2, rule_y, (CANVAS + rule_w) / 2, rule_y + CANVAS * 0.006],
            radius=CANVAS * 0.003, fill=(*accent, 255),
        )

    composed = Image.alpha_composite(base, shadow_layer)
    composed = Image.alpha_composite(composed, overlay)

    if not used_template:
        frame_draw = ImageDraw.Draw(composed)
        inset = CANVAS * 0.018
        frame_draw.rounded_rectangle(
            [inset, inset, CANVAS - inset, CANVAS - inset],
            radius=CANVAS * 0.02, outline=(255, 255, 255, 130), width=max(2, int(CANVAS * 0.0018)),
        )

    final = composed.convert("RGB").resize((OUTPUT_SIZE, OUTPUT_SIZE), Image.LANCZOS)
    final.save(output_path, "PNG", optimize=True)
    return output_path