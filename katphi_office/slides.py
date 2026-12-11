"""
Presentaciones .pptx → modelo de diapositivas para el visor.

Modelo: {"kind": "slides", "width": emu, "height": emu, "slides": [
  {"bg": "#rrggbb", "notes": str, "shapes": [
     {"type": "text|image|table|shape", "x", "y", "w", "h" (EMU), "rot",
      "fill", "line", "paragraphs": [{"align", "level", "runs": [{"t", "b",
      "i", "u", "size", "color"}]}], "src": data-URI, "rows": [[str]]}]}]}
El texto va como datos; el visor lo inserta con textContent.
"""
from __future__ import annotations

from office_viewer_i18n import tr
import base64

from .safety import check_zip

MAX_SLIDES = 500
MAX_IMAGE_BYTES = 8 * 1024 * 1024
MAX_IMAGES_TOTAL = 120 * 1024 * 1024
_IMAGE_TYPES = {"image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp"}


def _rgb_of(color_format) -> str:
    try:
        if color_format is not None and color_format.type is not None:
            return "#" + str(color_format.rgb).lower()
    except Exception:
        pass
    return ""


def _fill(shape) -> str:
    try:
        fill = shape.fill
        if fill.type == 1:   # MSO_FILL.SOLID
            return _rgb_of(fill.fore_color)
    except Exception:
        pass
    return ""


def _paragraphs(text_frame) -> list:
    out = []
    for p in text_frame.paragraphs:
        runs = []
        for r in p.runs:
            if not r.text:
                continue
            f = r.font
            run = {"t": r.text}
            if f.bold:
                run["b"] = 1
            if f.italic:
                run["i"] = 1
            if f.underline:
                run["u"] = 1
            if f.size is not None:
                run["size"] = round(f.size.pt, 1)
            c = _rgb_of(f.color) if f.color is not None else ""
            if c:
                run["color"] = c
            runs.append(run)
        align = ""
        try:
            if p.alignment is not None:
                align = str(p.alignment).split(".")[-1].split(" ")[0].lower()
        except Exception:
            pass
        out.append({"runs": runs, "level": p.level or 0,
                    "align": align if align in ("center", "right", "justify") else ""})
    return out


class _Budget:
    def __init__(self):
        self.images = 0


def _shape(shape, budget, dx=0, dy=0) -> list:
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    try:
        x, y = (shape.left or 0) + dx, (shape.top or 0) + dy
        w, h = shape.width or 0, shape.height or 0
    except Exception:
        return []
    base = {"x": int(x), "y": int(y), "w": int(w), "h": int(h),
            "rot": float(getattr(shape, "rotation", 0) or 0)}
    st = shape.shape_type
    if st == MSO_SHAPE_TYPE.GROUP:
        out = []
        for child in shape.shapes:
            out.extend(_shape(child, budget, 0, 0))
        return out
    img = None
    if st in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.PLACEHOLDER):
        try:
            img = shape.image     # Picture o marcador de posición con imagen
        except Exception:
            img = None
    if img is not None:
        try:
            if img.content_type in _IMAGE_TYPES and len(img.blob) <= MAX_IMAGE_BYTES \
                    and budget.images + len(img.blob) <= MAX_IMAGES_TOTAL:
                budget.images += len(img.blob)
                src = f"data:{img.content_type};base64," + base64.b64encode(img.blob).decode()
                return [dict(base, type="image", src=src)]
        except Exception:
            pass
        return [dict(base, type="shape", fill="#e0e0e0")]
    if getattr(shape, "has_table", False) and shape.has_table:
        rows = [[cell.text for cell in row.cells] for row in shape.table.rows]
        return [dict(base, type="table", rows=rows)]
    item = dict(base, type="shape")
    fill = _fill(shape)
    if fill:
        item["fill"] = fill
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        paras = _paragraphs(shape.text_frame)
        if any(p["runs"] for p in paras):
            item["type"] = "text"
            item["paragraphs"] = paras
    if item["type"] == "shape" and "fill" not in item:
        return []
    return [item]


def load_pptx(path: str) -> dict:
    check_zip(path).close()
    from pptx import Presentation
    prs = Presentation(path)
    budget = _Budget()
    slides, warnings = [], []
    for i, slide in enumerate(prs.slides):
        if i >= MAX_SLIDES:
            warnings.append(tr("Se muestran las primeras {MAX_SLIDES} diapositivas", MAX_SLIDES=MAX_SLIDES))
            break
        shapes = []
        for shape in slide.shapes:
            shapes.extend(_shape(shape, budget))
        bg = ""
        try:
            if slide.background.fill.type == 1:
                bg = _rgb_of(slide.background.fill.fore_color)
        except Exception:
            pass
        notes = ""
        try:
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            pass
        slides.append({"shapes": shapes, "bg": bg, "notes": notes})
    return {"kind": "slides", "width": int(prs.slide_width or 12192000),
            "height": int(prs.slide_height or 6858000), "slides": slides,
            "warnings": warnings}


def load(path: str, fmt: str) -> dict:
    if fmt in ("pptx", "pptm"):
        return load_pptx(path)
    raise ValueError(tr("Formato de presentación no soportado: {fmt}", fmt=fmt))
