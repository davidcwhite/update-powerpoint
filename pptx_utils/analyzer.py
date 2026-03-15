"""Analyze a PowerPoint file and extract its full structure into a Python dict."""

from __future__ import annotations

from io import BytesIO
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu


def _emu_to_inches(emu: int | None) -> float | None:
    if emu is None:
        return None
    return round(emu / 914400, 2)


def _extract_font_info(font) -> dict[str, Any]:
    color = None
    try:
        if font.color and font.color.rgb:
            color = str(font.color.rgb)
    except AttributeError:
        pass

    return {
        "name": font.name,
        "size": str(font.size) if font.size else None,
        "bold": font.bold,
        "italic": font.italic,
        "underline": font.underline,
        "color": color,
    }


def _extract_paragraphs(text_frame) -> list[dict[str, Any]]:
    paragraphs = []
    for para in text_frame.paragraphs:
        runs = []
        for run in para.runs:
            runs.append({
                "text": run.text,
                "font": _extract_font_info(run.font),
            })
        paragraphs.append({
            "text": para.text,
            "alignment": str(para.alignment) if para.alignment else None,
            "level": para.level,
            "runs": runs,
        })
    return paragraphs


def _extract_table(shape) -> dict[str, Any]:
    table = shape.table
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            cells.append(cell.text)
        rows.append(cells)
    return {
        "rows": len(table.rows),
        "cols": len(table.columns),
        "data": rows,
    }


def _extract_chart(shape) -> dict[str, Any] | None:
    try:
        chart = shape.chart
        chart_info: dict[str, Any] = {
            "chart_type": str(chart.chart_type),
        }
        try:
            plot = chart.plots[0]
            categories = [str(c) for c in plot.categories]
            chart_info["categories"] = categories
            series_list = []
            for series in plot.series:
                series_list.append({
                    "name": str(series.name) if series.name else None,
                    "values": list(series.values),
                })
            chart_info["series"] = series_list
        except Exception:
            chart_info["categories"] = []
            chart_info["series"] = []
        return chart_info
    except Exception:
        return None


def _extract_shape(shape) -> dict[str, Any]:
    shape_info: dict[str, Any] = {
        "shape_id": shape.shape_id,
        "name": shape.name,
        "left": _emu_to_inches(shape.left),
        "top": _emu_to_inches(shape.top),
        "width": _emu_to_inches(shape.width),
        "height": _emu_to_inches(shape.height),
    }

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        shape_info["type"] = "group"
        shape_info["children"] = [_extract_shape(s) for s in shape.shapes]
    elif shape.shape_type == MSO_SHAPE_TYPE.TABLE:
        shape_info["type"] = "table"
        shape_info["table"] = _extract_table(shape)
    elif shape.shape_type == MSO_SHAPE_TYPE.CHART:
        shape_info["type"] = "chart"
        shape_info["chart"] = _extract_chart(shape)
    elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        shape_info["type"] = "picture"
        shape_info["image_name"] = shape.image.filename if hasattr(shape, "image") else None
    elif shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER:
        ph = shape.placeholder_format
        shape_info["type"] = "placeholder"
        shape_info["placeholder_idx"] = ph.idx
        if shape.has_text_frame:
            shape_info["text"] = shape.text_frame.text
            shape_info["paragraphs"] = _extract_paragraphs(shape.text_frame)
        if hasattr(shape, "image"):
            try:
                shape_info["image_name"] = shape.image.filename
                shape_info["has_image"] = True
            except Exception:
                pass
    elif hasattr(shape, "has_text_frame") and shape.has_text_frame:
        shape_info["type"] = "text_box"
        shape_info["text"] = shape.text_frame.text
        shape_info["paragraphs"] = _extract_paragraphs(shape.text_frame)
    else:
        shape_info["type"] = "other"
        shape_info["shape_type_raw"] = str(shape.shape_type)

    if shape_info["type"] not in ("group", "table", "chart", "picture", "other"):
        if shape.has_text_frame and "text" not in shape_info:
            shape_info["text"] = shape.text_frame.text
            shape_info["paragraphs"] = _extract_paragraphs(shape.text_frame)

    return shape_info


def analyze(pptx_source: str | bytes | BytesIO) -> dict[str, Any]:
    """Analyze a PowerPoint file and return its structure.

    Args:
        pptx_source: file path, raw bytes, or BytesIO of the .pptx file.

    Returns:
        Nested dict describing every slide, shape, and content element.
    """
    if isinstance(pptx_source, bytes):
        pptx_source = BytesIO(pptx_source)

    prs = Presentation(pptx_source)

    result: dict[str, Any] = {
        "slide_width": _emu_to_inches(prs.slide_width),
        "slide_height": _emu_to_inches(prs.slide_height),
        "slide_count": len(prs.slides),
        "slides": [],
    }

    for slide_idx, slide in enumerate(prs.slides):
        layout_name = slide.slide_layout.name if slide.slide_layout else "Unknown"
        slide_info: dict[str, Any] = {
            "index": slide_idx,
            "layout_name": layout_name,
            "shapes": [],
        }
        for shape in slide.shapes:
            slide_info["shapes"].append(_extract_shape(shape))
        result["slides"].append(slide_info)

    return result
