"""Streamlit app for updating PowerPoint templates — Manual and AI-assisted modes."""

from __future__ import annotations

import os
from io import BytesIO

import pandas as pd
import streamlit as st

from pptx_utils.analyzer import analyze
from pptx_utils.updater import apply_changes
from pptx_utils.llm_bridge import generate_changes

# ---------------------------------------------------------------------------
# Page config
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="PowerPoint Template Updater",
    page_icon="\U0001f4ca",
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

_DEFAULTS: dict = {
    "template_bytes": None,
    "structure": None,
    "file_name": None,
    "ai_template_bytes": None,
    "ai_structure": None,
    "ai_file_name": None,
    "ai_messages": [],
    "ai_pending_changes": [],
    "ai_attached_data": None,
}
for _k, _v in _DEFAULTS.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v if not isinstance(_v, list) else list(_v)

# ---------------------------------------------------------------------------
# Sidebar — AI configuration
# ---------------------------------------------------------------------------

with st.sidebar:
    st.header("AI Configuration")

    ai_provider = st.selectbox(
        "Provider", ["OpenAI", "Anthropic"], key="ai_provider_select",
    )

    if ai_provider == "OpenAI":
        ai_model = st.selectbox(
            "Model",
            ["gpt-4o", "gpt-4o-mini", "gpt-4-turbo"],
            key="ai_model_openai",
        )
    else:
        ai_model = st.selectbox(
            "Model",
            ["claude-sonnet-4-20250514", "claude-3-5-haiku-20241022"],
            key="ai_model_anthropic",
        )

    use_env = st.checkbox("Use environment variable", key="ai_use_env")
    if use_env:
        env_var = (
            "OPENAI_API_KEY" if ai_provider == "OpenAI" else "ANTHROPIC_API_KEY"
        )
        ai_api_key = os.environ.get(env_var, "")
        if ai_api_key:
            st.success(f"Using `{env_var}`")
        else:
            st.warning(f"`{env_var}` is not set")
    else:
        ai_api_key = st.text_input(
            "API Key", type="password", key="ai_api_key_input",
        )

    st.divider()
    st.caption("Settings apply to the **AI Assistant** tab.")

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------

st.title("PowerPoint Template Updater")
st.markdown(
    "Upload a `.pptx` template, edit its content, "
    "then download a perfectly formatted updated version.",
)
st.divider()


# ===================================================================
# Shared helpers
# ===================================================================

def _widget_key(slide_idx: int, shape_id: int, suffix: str = "") -> str:
    return f"s{slide_idx}_sh{shape_id}_{suffix}"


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


# ===================================================================
# Manual-tab shape renderers
# ===================================================================

def _render_text_shape(slide_idx: int, shape: dict) -> None:
    current_text = shape.get("text", "")
    label = shape["name"]
    key = _widget_key(slide_idx, shape["shape_id"], "text")
    if "\n" in current_text or len(current_text) > 120:
        st.text_area(label, value=current_text, key=key, height=120)
    else:
        st.text_input(label, value=current_text, key=key)


def _render_table(slide_idx: int, shape: dict) -> None:
    table = shape["table"]
    data = table["data"]
    if not data:
        return
    st.markdown(
        f"**{shape['name']}** \u2014 Table ({table['rows']} \u00d7 {table['cols']})",
    )
    df = pd.DataFrame(data)
    key = _widget_key(slide_idx, shape["shape_id"], "table")
    st.data_editor(
        df, key=key, use_container_width=True, num_rows="fixed", hide_index=True,
    )


def _render_chart(slide_idx: int, shape: dict) -> None:
    chart = shape.get("chart")
    if not chart:
        return
    st.markdown(
        f"**{shape['name']}** \u2014 Chart ({chart.get('chart_type', 'Unknown')})",
    )
    categories = chart.get("categories", [])
    cat_key = _widget_key(slide_idx, shape["shape_id"], "chart_cats")
    st.text_input(
        "Categories (comma-separated)",
        value=", ".join(categories),
        key=cat_key,
    )
    for s_idx, series in enumerate(chart.get("series", [])):
        vals_key = _widget_key(slide_idx, shape["shape_id"], f"chart_s{s_idx}")
        name = series.get("name") or f"Series {s_idx + 1}"
        values_str = ", ".join(str(v) for v in series.get("values", []))
        st.text_input(
            f"{name} values (comma-separated)", value=values_str, key=vals_key,
        )


def _render_image(slide_idx: int, shape: dict) -> None:
    img_name = shape.get("image_name", "image")
    st.markdown(f"**{shape['name']}** \u2014 Image ({img_name})")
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
        st.caption(f"_{shape['name']}_ \u2014 {shape_type} (not editable)")


def _collect_manual_changes(structure: dict) -> list[dict]:
    """Compare widget values to the original structure and return a changes list."""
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
                new_cats = [
                    c.strip() for c in new_cats_str.split(",") if c.strip()
                ]

                series_list = chart.get("series", [])
                new_series: list[dict] = []
                series_changed = False
                for s_idx, series in enumerate(series_list):
                    vals_key = _widget_key(
                        slide_idx, shape["shape_id"], f"chart_s{s_idx}",
                    )
                    new_vals_str = st.session_state.get(vals_key, "")
                    try:
                        new_vals = [
                            float(v.strip())
                            for v in new_vals_str.split(",")
                            if v.strip()
                        ]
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


# ===================================================================
# AI-tab helpers
# ===================================================================

def _find_table_data(
    structure: dict | None, slide_idx: int, table_index: int,
) -> list | None:
    """Look up current table data from the analysis structure."""
    if not structure:
        return None
    try:
        slide = structure["slides"][slide_idx]
    except (IndexError, KeyError):
        return None
    idx = 0
    for shape in _walk_shapes(slide["shapes"]):
        if shape.get("type") == "table":
            if idx == table_index:
                return shape.get("table", {}).get("data")
            idx += 1
    return None


def _render_change_preview(change: dict, structure: dict | None) -> None:
    """Render a Before / After preview for a single change operation."""
    ctype = change.get("type", "")

    if ctype == "text_replace":
        slide = change.get("slide")
        shape_name = change.get("shape_name", "")
        loc = f"Slide {slide + 1}" if slide is not None else "All slides"
        if shape_name:
            loc += f" \u00b7 {shape_name}"

        st.markdown(f"**Text Replace** \u2014 {loc}")
        c1, c2 = st.columns(2)
        with c1:
            st.caption("Find")
            st.code(change.get("find", ""), language=None)
        with c2:
            st.caption("Replace with")
            st.code(change.get("replace", ""), language=None)

    elif ctype == "table_update":
        slide_idx = change.get("slide", 0)
        tidx = change.get("table_index", 0)
        st.markdown(
            f"**Table Update** \u2014 Slide {slide_idx + 1}, Table {tidx + 1}",
        )

        old_data = _find_table_data(structure, slide_idx, tidx)
        new_data = change.get("data", [])
        c1, c2 = st.columns(2)
        with c1:
            st.caption("Current")
            if old_data:
                st.dataframe(
                    pd.DataFrame(old_data),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.caption("_(unavailable)_")
        with c2:
            st.caption("Updated")
            if new_data:
                st.dataframe(
                    pd.DataFrame(new_data),
                    use_container_width=True,
                    hide_index=True,
                )

    elif ctype == "chart_update":
        slide_idx = change.get("slide", 0)
        cidx = change.get("chart_index", 0)
        st.markdown(
            f"**Chart Update** \u2014 Slide {slide_idx + 1}, Chart {cidx + 1}",
        )
        cats = change.get("categories", [])
        st.markdown(f"Categories: `{cats}`")
        for s in change.get("series", []):
            st.markdown(
                f"\u00b7 **{s.get('name', 'unnamed')}**: `{s.get('values', [])}`",
            )


# ===================================================================
# Tabs
# ===================================================================

tab_manual, tab_ai = st.tabs(["Manual Edit", "AI Assistant"])

# -------------------------------------------------------------------
# TAB 1 — Manual Edit
# -------------------------------------------------------------------

with tab_manual:
    st.subheader("1 \u2014 Upload Template")

    uploaded_file = st.file_uploader(
        "Drop your PowerPoint template here",
        type=["pptx"],
        key="manual_upload",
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
    else:
        structure_m = st.session_state.structure

        st.success(
            f"**{st.session_state.file_name}** \u2014 "
            f"{structure_m['slide_count']} slide(s), "
            f"{structure_m['slide_width']}\u2033 \u00d7 "
            f"{structure_m['slide_height']}\u2033"
        )

        st.divider()

        # Step 2 — Review & Edit ----------------------------------------

        st.subheader("2 \u2014 Review & Edit Content")
        st.caption(
            "Expand each slide to view and modify its content. "
            "Only change what you need \u2014 everything else stays exactly "
            "as the template.",
        )

        for slide in structure_m["slides"]:
            slide_idx = slide["index"]
            label = f"Slide {slide_idx + 1} \u2014 {slide['layout_name']}"
            with st.expander(label, expanded=(slide_idx == 0)):
                if not slide["shapes"]:
                    st.caption("This slide has no editable shapes.")
                    continue
                for shape in slide["shapes"]:
                    _render_shape(slide_idx, shape)

        st.divider()

        # Step 3 — Generate ---------------------------------------------

        st.subheader("3 \u2014 Generate Updated Presentation")

        col1, col2 = st.columns([1, 3])
        with col1:
            output_name = st.text_input(
                "Output filename",
                value=f"updated_{st.session_state.file_name or 'presentation.pptx'}",
            )

        generate_clicked = st.button(
            "Generate Updated Presentation",
            type="primary",
            use_container_width=True,
        )

        if generate_clicked:
            with st.spinner("Applying changes\u2026"):
                changes = _collect_manual_changes(structure_m)
                if not changes:
                    st.warning(
                        "No changes detected. Edit some content above, "
                        "then click Generate.",
                    )
                else:
                    result_bytes = apply_changes(
                        st.session_state.template_bytes, changes,
                    )
                    st.session_state["result_bytes"] = result_bytes
                    st.session_state["result_name"] = output_name
                    st.success(f"Applied {len(changes)} change(s).")

        if "result_bytes" in st.session_state:
            st.download_button(
                label=(
                    f"Download "
                    f"{st.session_state.get('result_name', 'output.pptx')}"
                ),
                data=st.session_state["result_bytes"],
                file_name=st.session_state.get("result_name", "output.pptx"),
                mime=(
                    "application/vnd.openxmlformats-officedocument"
                    ".presentationml.presentation"
                ),
                use_container_width=True,
            )

# -------------------------------------------------------------------
# TAB 2 — AI Assistant
# -------------------------------------------------------------------

with tab_ai:
    # Step 1 — Template ------------------------------------------------

    st.subheader("1 \u2014 Template")

    ai_upload = st.file_uploader(
        "Upload a .pptx template", type=["pptx"], key="ai_upload",
    )

    if ai_upload is not None:
        raw = ai_upload.getvalue()
        if raw != st.session_state.ai_template_bytes:
            st.session_state.ai_template_bytes = raw
            st.session_state.ai_structure = analyze(raw)
            st.session_state.ai_file_name = ai_upload.name
            st.session_state.ai_messages = []
            st.session_state.ai_pending_changes = []
            st.rerun()

    if (
        st.session_state.ai_template_bytes is None
        and st.session_state.template_bytes is not None
    ):
        if st.button("Use template loaded in Manual Edit tab"):
            st.session_state.ai_template_bytes = st.session_state.template_bytes
            st.session_state.ai_structure = st.session_state.structure
            st.session_state.ai_file_name = st.session_state.file_name
            st.rerun()

    if st.session_state.ai_structure is None:
        st.info(
            "Upload a template (or load one in the Manual Edit tab) to begin.",
        )
    else:
        ai_structure = st.session_state.ai_structure

        st.success(
            f"**{st.session_state.ai_file_name}** \u2014 "
            f"{ai_structure['slide_count']} slide(s), "
            f"{ai_structure['slide_width']}\u2033 \u00d7 "
            f"{ai_structure['slide_height']}\u2033"
        )

        # Template overview ----------------------------------------------

        with st.expander("Template overview", expanded=False):
            for slide in ai_structure["slides"]:
                st.markdown(
                    f"**Slide {slide['index'] + 1}** \u2014 "
                    f"{slide['layout_name']}",
                )
                for shape in slide["shapes"]:
                    stype = shape.get("type", "other")
                    name = shape.get("name", "unnamed")
                    if stype in ("placeholder", "text_box"):
                        preview = shape.get("text", "")[:80]
                        st.caption(f"\u2003{name} ({stype}): \"{preview}\"")
                    elif stype == "table":
                        tbl = shape.get("table", {})
                        st.caption(
                            f"\u2003{name} (table, "
                            f"{tbl.get('rows', '?')}\u00d7{tbl.get('cols', '?')})",
                        )
                    elif stype == "chart":
                        ch = shape.get("chart", {})
                        st.caption(
                            f"\u2003{name} "
                            f"(chart: {ch.get('chart_type', '?')})",
                        )
                    elif stype == "picture":
                        st.caption(f"\u2003{name} (image)")
                    else:
                        st.caption(f"\u2003{name} ({stype})")

        # Data attachment -------------------------------------------------

        with st.expander("Attach data (optional)", expanded=False):
            data_file = st.file_uploader(
                "Upload CSV or Excel",
                type=["csv", "xlsx", "xls"],
                key="ai_data_upload",
            )
            pasted_data = st.text_area(
                "Or paste data directly",
                height=120,
                key="ai_pasted_data",
                placeholder=(
                    "Paste CSV, table data, or any text the AI should "
                    "reference\u2026"
                ),
            )
            if data_file is not None:
                try:
                    if data_file.name.endswith(".csv"):
                        df_att = pd.read_csv(data_file)
                    else:
                        df_att = pd.read_excel(data_file)
                    st.session_state.ai_attached_data = df_att.to_csv(
                        index=False,
                    )
                    st.success(
                        f"Loaded {len(df_att)} rows from {data_file.name}",
                    )
                except Exception as exc:
                    st.error(f"Could not read file: {exc}")
            elif pasted_data:
                st.session_state.ai_attached_data = pasted_data
            else:
                st.session_state.ai_attached_data = None

        st.divider()

        # Step 2 — Chat --------------------------------------------------

        st.subheader("2 \u2014 Chat")

        if not st.session_state.ai_messages:
            st.caption(
                "Describe the changes you want in plain English. Examples:\n"
                '- "Update the client name to Acme Corp across all slides"\n'
                '- "Replace the Q4 data in the table on slide 3 with '
                'East $1.5M, West $1.1M"\n'
                '- "Change the chart categories to Q1, Q2, Q3 2026"',
            )

        for msg in st.session_state.ai_messages:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])
                if msg.get("changes"):
                    with st.expander(
                        f"Proposed changes ({len(msg['changes'])})",
                        expanded=True,
                    ):
                        for idx, ch in enumerate(msg["changes"]):
                            _render_change_preview(ch, ai_structure)
                            if idx < len(msg["changes"]) - 1:
                                st.markdown("---")

        # Chat input (form-based for compatibility with tabs) -------------

        with st.form("ai_chat_form", clear_on_submit=True):
            col_in, col_btn = st.columns([5, 1])
            with col_in:
                user_input = st.text_input(
                    "Message",
                    placeholder=(
                        "e.g. Update the client name to Acme Corp on all slides"
                    ),
                    label_visibility="collapsed",
                )
            with col_btn:
                send_pressed = st.form_submit_button(
                    "Send", use_container_width=True,
                )

        # Process submitted message
        if send_pressed and user_input:
            if not ai_api_key:
                st.error("Set an API key in the sidebar first.")
            else:
                st.session_state.ai_messages.append(
                    {"role": "user", "content": user_input},
                )

                history_for_llm = [
                    {"role": m["role"], "content": m["content"]}
                    for m in st.session_state.ai_messages
                    if m["role"] in ("user", "assistant")
                    and not m.get("is_notification")
                ]

                with st.spinner("Thinking\u2026"):
                    try:
                        ai_changes, explanation = generate_changes(
                            structure=st.session_state.ai_structure,
                            user_message=user_input,
                            conversation_history=history_for_llm[:-1],
                            api_key=ai_api_key,
                            provider=ai_provider.lower(),
                            model=ai_model,
                            attached_data=st.session_state.ai_attached_data,
                        )
                        st.session_state.ai_messages.append({
                            "role": "assistant",
                            "content": explanation,
                            "changes": ai_changes,
                        })
                        st.session_state.ai_pending_changes = ai_changes
                    except Exception as exc:
                        st.session_state.ai_messages.append({
                            "role": "assistant",
                            "content": f"Something went wrong: {exc}",
                        })
                        st.session_state.ai_pending_changes = []

                st.rerun()

        # Step 3 — Apply & Download ---------------------------------------

        st.divider()
        acol1, acol2, acol3 = st.columns([2, 2, 1])

        pending = st.session_state.ai_pending_changes

        with acol1:
            if pending:
                if st.button(
                    f"Apply {len(pending)} change(s)",
                    type="primary",
                    use_container_width=True,
                ):
                    try:
                        with st.spinner("Applying\u2026"):
                            result = apply_changes(
                                st.session_state.ai_template_bytes, pending,
                            )
                            st.session_state.ai_template_bytes = result
                            st.session_state.ai_structure = analyze(result)
                            n = len(pending)
                            st.session_state.ai_pending_changes = []
                            st.session_state.ai_messages.append({
                                "role": "assistant",
                                "content": (
                                    f"Done \u2014 applied {n} change(s). "
                                    "The working template is updated. "
                                    "You can keep making changes or "
                                    "download the result."
                                ),
                                "is_notification": True,
                            })
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Failed to apply changes: {exc}")
            else:
                st.button(
                    "Apply Changes",
                    disabled=True,
                    use_container_width=True,
                )

        with acol2:
            st.download_button(
                "Download",
                data=st.session_state.ai_template_bytes,
                file_name=(
                    f"ai_{st.session_state.ai_file_name or 'template.pptx'}"
                ),
                mime=(
                    "application/vnd.openxmlformats-officedocument"
                    ".presentationml.presentation"
                ),
                use_container_width=True,
            )

        with acol3:
            if st.button("Clear Chat", use_container_width=True):
                st.session_state.ai_messages = []
                st.session_state.ai_pending_changes = []
                st.rerun()
