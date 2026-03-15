"""Apply content changes to a PowerPoint file while preserving all formatting."""

from __future__ import annotations

from copy import deepcopy
from io import BytesIO
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches, Pt, Emu


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _iter_shapes(shapes):
    """Yield all shapes, recursing into groups."""
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes)


def _replace_text_in_textframe(text_frame, find: str, replace: str) -> bool:
    """Replace *find* with *replace* inside a text frame, preserving run formatting.

    Strategy:
    - Walk each paragraph. Concatenate run texts to find matches.
    - When a match sits inside a single run, swap in-place (formatting preserved).
    - When a match spans multiple runs, put the replacement in the first
      participating run and blank-out the portions of subsequent runs that
      were consumed by the match.
    """
    changed = False
    for para in text_frame.paragraphs:
        runs = para.runs
        if not runs:
            continue

        full_text = "".join(r.text for r in runs)
        if find not in full_text:
            continue

        start = 0
        while True:
            pos = full_text.find(find, start)
            if pos == -1:
                break

            end_pos = pos + len(find)
            run_offset = 0
            first_run_idx = None
            last_run_idx = None

            for idx, run in enumerate(runs):
                run_end = run_offset + len(run.text)
                if first_run_idx is None and run_end > pos:
                    first_run_idx = idx
                if run_end >= end_pos:
                    last_run_idx = idx
                    break
                run_offset = run_end

            if first_run_idx is None or last_run_idx is None:
                break

            if first_run_idx == last_run_idx:
                run = runs[first_run_idx]
                run_start = sum(len(runs[i].text) for i in range(first_run_idx))
                local_pos = pos - run_start
                run.text = run.text[:local_pos] + replace + run.text[local_pos + len(find):]
            else:
                cum = 0
                for idx in range(first_run_idx, last_run_idx + 1):
                    run = runs[idx]
                    run_start_abs = sum(len(runs[i].text) for i in range(idx))
                    run_end_abs = run_start_abs + len(run.text)

                    if idx == first_run_idx:
                        local_start = pos - run_start_abs
                        run.text = run.text[:local_start] + replace
                    elif idx == last_run_idx:
                        local_end = end_pos - run_start_abs
                        run.text = run.text[local_end:]
                    else:
                        run.text = ""

            changed = True
            full_text = "".join(r.text for r in runs)
            start = pos + len(replace)

    return changed


# ---------------------------------------------------------------------------
# Change appliers
# ---------------------------------------------------------------------------

def _apply_text_replace(prs: Presentation, change: dict[str, Any]) -> None:
    find = change["find"]
    replace = change["replace"]
    target_slide = change.get("slide")
    target_shape_name = change.get("shape_name")

    slides = prs.slides
    if target_slide is not None:
        slides = [prs.slides[target_slide]]

    for slide in slides:
        for shape in _iter_shapes(slide.shapes):
            if target_shape_name and shape.name != target_shape_name:
                continue
            if shape.has_text_frame:
                _replace_text_in_textframe(shape.text_frame, find, replace)
            if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                for row in shape.table.rows:
                    for cell in row.cells:
                        _replace_text_in_textframe(cell.text_frame, find, replace)


def _apply_table_update(prs: Presentation, change: dict[str, Any]) -> None:
    slide_idx = change["slide"]
    table_index = change.get("table_index", 0)
    new_data = change["data"]

    slide = prs.slides[slide_idx]
    tables_found = 0
    target_table = None

    for shape in _iter_shapes(slide.shapes):
        if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
            if tables_found == table_index:
                target_table = shape.table
                break
            tables_found += 1

    if target_table is None:
        return

    for row_idx, row_data in enumerate(new_data):
        if row_idx >= len(target_table.rows):
            break
        for col_idx, cell_value in enumerate(row_data):
            if col_idx >= len(target_table.columns):
                break
            cell = target_table.cell(row_idx, col_idx)
            _set_cell_text_preserve_format(cell, str(cell_value))


def _set_cell_text_preserve_format(cell, new_text: str) -> None:
    """Set table cell text while preserving the first run's formatting."""
    tf = cell.text_frame
    if not tf.paragraphs:
        cell.text = new_text
        return

    para = tf.paragraphs[0]
    if para.runs:
        first_run = para.runs[0]
        font_name = first_run.font.name
        font_size = first_run.font.size
        font_bold = first_run.font.bold
        font_italic = first_run.font.italic
        try:
            font_color = first_run.font.color.rgb if first_run.font.color and first_run.font.color.rgb else None
        except Exception:
            font_color = None

        first_run.text = new_text
        for run in para.runs[1:]:
            run.text = ""

        first_run.font.name = font_name
        first_run.font.size = font_size
        first_run.font.bold = font_bold
        first_run.font.italic = font_italic
        if font_color:
            first_run.font.color.rgb = font_color
    else:
        cell.text = new_text

    for para in tf.paragraphs[1:]:
        for run in para.runs:
            run.text = ""


def _apply_chart_update(prs: Presentation, change: dict[str, Any]) -> None:
    slide_idx = change["slide"]
    chart_index = change.get("chart_index", 0)
    categories = change["categories"]
    series_list = change["series"]

    slide = prs.slides[slide_idx]
    charts_found = 0
    target_chart = None

    for shape in _iter_shapes(slide.shapes):
        if shape.shape_type == MSO_SHAPE_TYPE.CHART:
            if charts_found == chart_index:
                target_chart = shape.chart
                break
            charts_found += 1

    if target_chart is None:
        return

    chart_data = CategoryChartData()
    chart_data.categories = categories
    for s in series_list:
        chart_data.add_series(s.get("name", ""), s["values"])

    target_chart.replace_data(chart_data)


def _apply_image_replace(prs: Presentation, change: dict[str, Any]) -> None:
    slide_idx = change["slide"]
    shape_name = change.get("shape_name")
    image_bytes = change.get("image_bytes")
    image_path = change.get("image_path")

    if not image_bytes and not image_path:
        return

    slide = prs.slides[slide_idx]
    for shape in _iter_shapes(slide.shapes):
        if shape.name == shape_name and shape.shape_type in (
            MSO_SHAPE_TYPE.PICTURE,
            MSO_SHAPE_TYPE.PLACEHOLDER,
        ):
            left, top, width, height = shape.left, shape.top, shape.width, shape.height

            sp = shape._element
            sp.getparent().remove(sp)

            if image_bytes:
                img_stream = BytesIO(image_bytes)
                slide.shapes.add_picture(img_stream, left, top, width, height)
            elif image_path:
                slide.shapes.add_picture(image_path, left, top, width, height)
            break


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

_APPLIERS = {
    "text_replace": _apply_text_replace,
    "table_update": _apply_table_update,
    "chart_update": _apply_chart_update,
    "image_replace": _apply_image_replace,
}


def apply_changes(pptx_source: str | bytes | BytesIO, changes: list[dict[str, Any]]) -> bytes:
    """Apply a list of changes to a PowerPoint and return the result as bytes.

    Args:
        pptx_source: file path, raw bytes, or BytesIO of the template .pptx.
        changes: list of change dicts, each with a ``"type"`` key and type-specific fields.

    Returns:
        The modified presentation as bytes (ready to write or download).
    """
    if isinstance(pptx_source, bytes):
        pptx_source = BytesIO(pptx_source)

    prs = Presentation(pptx_source)

    for change in changes:
        change_type = change.get("type")
        applier = _APPLIERS.get(change_type)
        if applier:
            applier(prs, change)

    output = BytesIO()
    prs.save(output)
    return output.getvalue()
