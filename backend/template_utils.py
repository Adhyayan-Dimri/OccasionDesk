import os
import io
import tempfile
import uuid
import zipfile
import xml.etree.ElementTree as ET

from PIL import Image

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp"}
PPTX_EXTENSIONS = {".pptx", ".ppt"}

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
EMBED_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _ext(path: str) -> str:
    return os.path.splitext(path)[1].lower()


def is_supported_template(filename: str) -> bool:
    ext = _ext(filename)
    return ext in IMAGE_EXTENSIONS or ext in PPTX_EXTENSIONS


def is_pptx_template(path: str) -> bool:
    return _ext(path) in PPTX_EXTENSIONS


def export_pptx_slide_to_png(pptx_path: str, out_path: str, width: int = 1600) -> bool:
    try:
        import pythoncom
        import win32com.client
        from pptx import Presentation
    except ImportError:
        return False

    pptx_path = os.path.abspath(pptx_path)
    out_path = os.path.abspath(out_path)
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    if os.path.exists(out_path):
        os.remove(out_path)

    try:
        prs = Presentation(pptx_path)
        height = max(1, int(width * prs.slide_height / prs.slide_width))
    except Exception:
        height = int(width * 9 / 16)

    app = None
    pres = None
    try:
        pythoncom.CoInitialize()
        app = win32com.client.Dispatch("PowerPoint.Application")
        app.Visible = 1
        try:
            app.DisplayAlerts = 0
        except Exception:
            pass
        pres = app.Presentations.Open(pptx_path, WithWindow=False, ReadOnly=True)
        pres.Slides(1).Export(out_path, "PNG", width, height)
        return os.path.isfile(out_path) and os.path.getsize(out_path) > 0
    except Exception:
        return False
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _pptx_via_powerpoint(pptx_path: str, out_path: str) -> bool:
    return export_pptx_slide_to_png(pptx_path, out_path)


def _resolve_embed_target(rels_xml: bytes, embed_id: str) -> str | None:
    root = ET.fromstring(rels_xml)
    for rel in root:
        if rel.get("Id") == embed_id:
            return rel.get("Target")
    return None


def _collect_embed_ids_from_slide(slide_xml: bytes) -> list[str]:
    root = ET.fromstring(slide_xml)
    ids = []
    for node in root.iter(f"{{{A_NS}}}blip"):
        embed = node.get(f"{{{EMBED_NS}}}embed")
        if embed:
            ids.append(embed)
    return ids


def _pptx_extract_background(pptx_path: str, out_path: str) -> bool:
    with zipfile.ZipFile(pptx_path, "r") as z:
        slide_files = sorted(
            n for n in z.namelist()
            if n.startswith("ppt/slides/slide") and n.endswith(".xml") and "_rels" not in n
        )
        if not slide_files:
            return False

        slide_path = slide_files[0]
        slide_num = slide_path.replace("ppt/slides/slide", "").replace(".xml", "")
        rels_path = f"ppt/slides/_rels/slide{slide_num}.xml.rels"

        media_targets: list[str] = []
        if rels_path in z.namelist():
            rels_data = z.read(rels_path)
            for embed_id in _collect_embed_ids_from_slide(z.read(slide_path)):
                target = _resolve_embed_target(rels_data, embed_id)
                if target:
                    media_targets.append(target)

        for target in media_targets:
            normalized = target.replace("..", "ppt")
            if not normalized.startswith("ppt/"):
                normalized = f"ppt/{normalized.lstrip('/')}"
            if normalized in z.namelist():
                _save_zip_image(z, normalized, out_path)
                return True

        media_files = [n for n in z.namelist() if n.startswith("ppt/media/")]
        if media_files:
            largest = max(media_files, key=lambda n: z.getinfo(n).file_size)
            _save_zip_image(z, largest, out_path)
            return True

    return False


def _emu_to_px(emu: int, slide_emu: int, canvas_px: int) -> int:
    if not slide_emu:
        return 0
    return int(round(emu * canvas_px / slide_emu))


def _pptx_render_slide(pptx_path: str, out_path: str, canvas_width: int = 1600) -> bool:
    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        from pptx.enum.dml import MSO_FILL_TYPE
    except ImportError:
        return False

    try:
        prs = Presentation(pptx_path)
        if not prs.slides:
            return False

        slide = prs.slides[0]
        canvas_height = max(1, int(canvas_width * prs.slide_height / prs.slide_width))
        canvas = Image.new("RGB", (canvas_width, canvas_height), (255, 255, 255))

        try:
            fill = slide.background.fill
            if fill.type == MSO_FILL_TYPE.SOLID:
                rgb = fill.foreground_color.rgb
                canvas = Image.new("RGB", (canvas_width, canvas_height), (rgb[0], rgb[1], rgb[2]))
            elif fill.type == MSO_FILL_TYPE.PICTURE:
                img = fill.image
                bg = Image.open(io.BytesIO(img.blob)).convert("RGB")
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
                width = max(1, _emu_to_px(shape.width, prs.slide_width, canvas_width))
                height = max(1, _emu_to_px(shape.height, prs.slide_height, canvas_height))
                pic = pic.resize((width, height), Image.LANCZOS)
                canvas.paste(pic, (left, top), pic)
            except Exception:
                continue

        canvas.save(out_path, "PNG")
        return os.path.isfile(out_path) and os.path.getsize(out_path) > 0
    except Exception:
        return False


def _save_zip_image(z: zipfile.ZipFile, member: str, out_path: str) -> None:
    with z.open(member) as src:
        img = Image.open(src)
        img.convert("RGB").save(out_path, "PNG")


def resolve_template_to_image(template_path: str, cache_dir: str | None = None) -> Image.Image:
    if not template_path or not os.path.exists(template_path):
        raise ValueError("Template file not found")

    ext = _ext(template_path)
    if ext in IMAGE_EXTENSIONS:
        return Image.open(template_path)

    if ext not in PPTX_EXTENSIONS:
        raise ValueError(
            f"Unsupported template format '{ext}'. "
            "Upload .pptx, .png, .jpg, or .webp."
        )

    cache_dir = cache_dir or os.path.join(tempfile.gettempdir(), "occasion-desk-templates")
    os.makedirs(cache_dir, exist_ok=True)
    out_path = os.path.join(cache_dir, f"{uuid.uuid4().hex}.png")

    if _pptx_via_powerpoint(template_path, out_path):
        return Image.open(out_path)

    if _pptx_render_slide(template_path, out_path):
        return Image.open(out_path)

    if _pptx_extract_background(template_path, out_path):
        return Image.open(out_path)

    raise ValueError(
        "Could not read the PowerPoint template. "
        "If you have Microsoft PowerPoint, try opening and re-saving the file. "
        "Or export slide 1 as PNG and upload that instead."
    )
