"""Streamlit app for updating PowerPoint templates in-place."""

from __future__ import annotations

from io import BytesIO

import pandas as pd
import streamlit as st

from pptx_utils.analyzer import analyze
from pptx_utils.updater import apply_changes

# ---------------------------------------------------------------------------
# Page config
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="PowerPoint Template Updater",
    page_icon="📊",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Custom CSS
# ---------------------------------------------------------------------------

st.markdown(
    """
    <style>
    .block-container { padding-top: 2rem; }
    .stExpander { border: 1px solid #e0e0e0; border-radius: 8px; margin-bottom: 0.5rem; }
    div[data-testid="stFileUploader"] { max-width: 600px; }
    .shape-label {
        font-size: 0.75rem;
        color: #888;
        margin-bottom: 0.25rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Session state defaults
# ---------------------------------------------------------------------------

if "template_bytes" not in st.session_state:
    st.session_state.template_bytes = None
if "structure" not in st.session_state:
    st.session_state.structure = None
if "file_name" not in st.session_state:
    st.session_state.file_name = None

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------

st.title("PowerPoint Template Updater")
st.markdown(
    "Upload a `.pptx` template, edit its content below, "
    "then download a perfectly formatted updated version."
)

st.divider()

# ---------------------------------------------------------------------------
# Step 1 – Upload
# ---------------------------------------------------------------------------

st.subheader("1 — Upload Template")

uploaded_file = st.file_uploader(
    "Drop your PowerPoint template here",
    type=["pptx"],
    help="Only .pptx files are supported (PowerPoint 2007+).",
)

if uploaded_file is not None:
    raw = uploaded_file.getvalue()
    if raw != st.session_state.template_bytes:
        st.session_state.template_bytes = raw
        st.session_state.structure = analyze(raw)
        st.session_state.file_name = uploaded_file.name
        st.rerun()

if st.session_state.structure is None:
    st.info("Upload a template to get started.")
    st.stop()

structure = st.session_state.structure

st.success(
    f"**{st.session_state.file_name}** — "
    f"{structure['slide_count']} slide(s), "
    f"{structure['slide_width']}″ × {structure['slide_height']}″"
)

st.divider()

# ---------------------------------------------------------------------------
# Step 2 – Review & Edit
# ---------------------------------------------------------------------------

st.subheader("2 — Review & Edit Content")
st.caption("Expand each slide to view and modify its content. Only change what you need — everything else stays exactly as the template.")


def _widget_key(slide_idx: int, shape_id: int, suffix: str = "") -> str:
    return f"s{slide_idx}_sh{shape_id}_{suffix}"


def _render_text_shape(slide_idx: int, shape: dict) -> None:
    """Render an editable text input/area for a text-bearing shape."""
    current_text = shape.get("text", "")
    label = shape["name"]
    key = _widget_key(slide_idx, shape["shape_id"], "text")

    if "\n" in current_text or len(current_text) > 120:
        st.text_area(label, value=current_text, key=key, height=120)
    else:
        st.text_input(label, value=current_text, key=key)


def _render_table(slide_idx: int, shape: dict) -> None:
    """Render an editable data_editor for a table shape."""
    table = shape["table"]
    data = table["data"]
    if not data:
        return

    st.markdown(f"**{shape['name']}** — Table ({table['rows']} × {table['cols']})")

    df = pd.DataFrame(data)
    key = _widget_key(slide_idx, shape["shape_id"], "table")
    st.data_editor(
        df,
        key=key,
        use_container_width=True,
        num_rows="fixed",
        hide_index=True,
    )


def _render_chart(slide_idx: int, shape: dict) -> None:
    """Render editable fields for chart categories and series."""
    chart = shape.get("chart")
    if not chart:
        return

    st.markdown(f"**{shape['name']}** — Chart ({chart.get('chart_type', 'Unknown')})")

    categories = chart.get("categories", [])
    cat_key = _widget_key(slide_idx, shape["shape_id"], "chart_cats")
    st.text_input(
        "Categories (comma-separated)",
        value=", ".join(categories),
        key=cat_key,
    )

    series_list = chart.get("series", [])
    for s_idx, series in enumerate(series_list):
        vals_key = _widget_key(slide_idx, shape["shape_id"], f"chart_s{s_idx}")
        name = series.get("name") or f"Series {s_idx + 1}"
        values_str = ", ".join(str(v) for v in series.get("values", []))
        st.text_input(
            f"{name} values (comma-separated)",
            value=values_str,
            key=vals_key,
        )


def _render_image(slide_idx: int, shape: dict) -> None:
    """Render a file uploader to replace an image."""
    img_name = shape.get("image_name", "image")
    st.markdown(f"**{shape['name']}** — Image ({img_name})")
    key = _widget_key(slide_idx, shape["shape_id"], "image")
    st.file_uploader(
        f"Replace {shape['name']}",
        type=["png", "jpg", "jpeg", "gif", "bmp", "svg"],
        key=key,
        label_visibility="collapsed",
    )


def _render_shape(slide_idx: int, shape: dict) -> None:
    shape_type = shape.get("type", "other")

    if shape_type in ("placeholder", "text_box"):
        _render_text_shape(slide_idx, shape)
    elif shape_type == "table":
        _render_table(slide_idx, shape)
    elif shape_type == "chart":
        _render_chart(slide_idx, shape)
    elif shape_type == "picture":
        _render_image(slide_idx, shape)
    elif shape_type == "group":
        for child in shape.get("children", []):
            _render_shape(slide_idx, child)
    else:
        st.caption(f"_{shape['name']}_ — {shape_type} (not editable)")


for slide in structure["slides"]:
    slide_idx = slide["index"]
    label = f"Slide {slide_idx + 1} — {slide['layout_name']}"
    with st.expander(label, expanded=(slide_idx == 0)):
        if not slide["shapes"]:
            st.caption("This slide has no editable shapes.")
            continue
        for shape in slide["shapes"]:
            _render_shape(slide_idx, shape)

st.divider()

# ---------------------------------------------------------------------------
# Step 3 – Generate
# ---------------------------------------------------------------------------

st.subheader("3 — Generate Updated Presentation")


def _collect_changes() -> list[dict]:
    """Walk the structure and compare widget values to originals to build a changes list."""
    changes: list[dict] = []

    for slide in structure["slides"]:
        slide_idx = slide["index"]
        for shape in _walk_shapes(slide["shapes"]):
            shape_type = shape.get("type", "other")

            if shape_type in ("placeholder", "text_box"):
                key = _widget_key(slide_idx, shape["shape_id"], "text")
                new_text = st.session_state.get(key, "")
                old_text = shape.get("text", "")
                if new_text != old_text and old_text:
                    changes.append({
                        "type": "text_replace",
                        "slide": slide_idx,
                        "shape_name": shape["name"],
                        "find": old_text,
                        "replace": new_text,
                    })

            elif shape_type == "table":
                key = _widget_key(slide_idx, shape["shape_id"], "table")
                edited_df = st.session_state.get(key)
                if edited_df is not None:
                    new_data = edited_df["edited_rows"]
                    original = shape["table"]["data"]
                    if new_data:
                        full_data = [list(row) for row in original]
                        for row_str, col_changes in new_data.items():
                            row_i = int(row_str)
                            for col_str, val in col_changes.items():
                                col_i = int(col_str)
                                full_data[row_i][col_i] = val
                        changes.append({
                            "type": "table_update",
                            "slide": slide_idx,
                            "table_index": _table_index_on_slide(slide, shape),
                            "data": full_data,
                        })

            elif shape_type == "chart":
                chart = shape.get("chart", {})
                cat_key = _widget_key(slide_idx, shape["shape_id"], "chart_cats")
                new_cats_str = st.session_state.get(cat_key, "")
                old_cats = chart.get("categories", [])
                new_cats = [c.strip() for c in new_cats_str.split(",") if c.strip()]

                series_list = chart.get("series", [])
                new_series = []
                series_changed = False
                for s_idx, series in enumerate(series_list):
                    vals_key = _widget_key(slide_idx, shape["shape_id"], f"chart_s{s_idx}")
                    new_vals_str = st.session_state.get(vals_key, "")
                    try:
                        new_vals = [float(v.strip()) for v in new_vals_str.split(",") if v.strip()]
                    except ValueError:
                        new_vals = series.get("values", [])
                    old_vals = series.get("values", [])
                    if new_vals != old_vals:
                        series_changed = True
                    new_series.append({
                        "name": series.get("name", f"Series {s_idx + 1}"),
                        "values": new_vals,
                    })

                if new_cats != old_cats or series_changed:
                    changes.append({
                        "type": "chart_update",
                        "slide": slide_idx,
                        "chart_index": _chart_index_on_slide(slide, shape),
                        "categories": new_cats,
                        "series": new_series,
                    })

            elif shape_type == "picture":
                key = _widget_key(slide_idx, shape["shape_id"], "image")
                replacement = st.session_state.get(key)
                if replacement is not None:
                    changes.append({
                        "type": "image_replace",
                        "slide": slide_idx,
                        "shape_name": shape["name"],
                        "image_bytes": replacement.getvalue(),
                    })

    return changes


def _walk_shapes(shapes: list[dict]):
    """Recursively yield shapes, descending into groups."""
    for shape in shapes:
        yield shape
        if shape.get("type") == "group":
            yield from _walk_shapes(shape.get("children", []))


def _table_index_on_slide(slide: dict, target_shape: dict) -> int:
    idx = 0
    for shape in _walk_shapes(slide["shapes"]):
        if shape is target_shape:
            return idx
        if shape.get("type") == "table":
            idx += 1
    return 0


def _chart_index_on_slide(slide: dict, target_shape: dict) -> int:
    idx = 0
    for shape in _walk_shapes(slide["shapes"]):
        if shape is target_shape:
            return idx
        if shape.get("type") == "chart":
            idx += 1
    return 0


col1, col2 = st.columns([1, 3])

with col1:
    output_name = st.text_input(
        "Output filename",
        value=f"updated_{st.session_state.file_name or 'presentation.pptx'}",
    )

generate_clicked = st.button("Generate Updated Presentation", type="primary", use_container_width=True)

if generate_clicked:
    with st.spinner("Applying changes..."):
        changes = _collect_changes()
        if not changes:
            st.warning("No changes detected. Edit some content above, then click Generate.")
        else:
            result_bytes = apply_changes(st.session_state.template_bytes, changes)
            st.session_state["result_bytes"] = result_bytes
            st.session_state["result_name"] = output_name
            st.success(f"Applied {len(changes)} change(s).")

if "result_bytes" in st.session_state:
    st.download_button(
        label=f"Download {st.session_state.get('result_name', 'output.pptx')}",
        data=st.session_state["result_bytes"],
        file_name=st.session_state.get("result_name", "output.pptx"),
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True,
    )
