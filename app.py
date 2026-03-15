"""Streamlit app — PowerPoint Template Updater with Manual Edit & Data Pipeline modes."""

from __future__ import annotations

from io import BytesIO
from typing import Any

import pandas as pd
import streamlit as st

from pptx_utils.analyzer import analyze
from pptx_utils.updater import apply_changes
from pptx_utils.mapper import (
    MappingConfig,
    MappingEntry,
    config_to_yaml,
    format_value,
    load_config_from_string,
    load_data_source_all_sheets,
    resolve_mappings,
)

# ---------------------------------------------------------------------------
# Page config & CSS
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="PowerPoint Template Updater",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .block-container { padding-top: 2rem; }
    .stExpander { border: 1px solid #e0e0e0; border-radius: 8px; margin-bottom: 0.5rem; }
    div[data-testid="stFileUploader"] { max-width: 600px; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Session-state defaults
# ---------------------------------------------------------------------------

_DEFAULTS: dict[str, Any] = {
    # Manual Edit
    "template_bytes": None,
    "structure": None,
    "file_name": None,
    # Data Pipeline
    "dp_template_bytes": None,
    "dp_structure": None,
    "dp_file_name": None,
    "dp_data_sources": {},
    "dp_data_file_info": {},
    "dp_data_cache_key": None,
    "dp_config_file_name": None,
}
for _k, _v in _DEFAULTS.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v

# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------


def _walk_shapes(shapes: list[dict]):
    """Recursively yield shapes, descending into groups."""
    for shape in shapes:
        yield shape
        if shape.get("type") == "group":
            yield from _walk_shapes(shape.get("children", []))


def _widget_key(slide_idx: int, shape_id: int, suffix: str) -> str:
    return f"s{slide_idx}_sh{shape_id}_{suffix}"


# ---------------------------------------------------------------------------
# Title
# ---------------------------------------------------------------------------

st.title("PowerPoint Template Updater")

tab_manual, tab_pipeline = st.tabs(["📝 Manual Edit", "🔄 Data Pipeline"])


# ═══════════════════════════════════════════════════════════════════════════
# TAB 1 — Manual Edit  (preserves existing functionality)
# ═══════════════════════════════════════════════════════════════════════════

with tab_manual:
    st.markdown(
        "Upload a `.pptx` template, edit its content below, "
        "then download a perfectly formatted updated version."
    )
    st.divider()

    # ------ Step 1: Upload ------

    st.subheader("1 — Upload Template")

    _me_uploaded = st.file_uploader(
        "Drop your PowerPoint template here",
        type=["pptx"],
        key="manual_upload",
        help="Only .pptx files are supported (PowerPoint 2007+).",
    )

    if _me_uploaded is not None:
        _raw = _me_uploaded.getvalue()
        if _raw != st.session_state.template_bytes:
            st.session_state.template_bytes = _raw
            st.session_state.structure = analyze(_raw)
            st.session_state.file_name = _me_uploaded.name
            st.rerun()

    if st.session_state.structure is None:
        st.info("Upload a template to get started.")
    else:
        _me_structure: dict = st.session_state.structure

        st.success(
            f"**{st.session_state.file_name}** — "
            f"{_me_structure['slide_count']} slide(s), "
            f"{_me_structure['slide_width']}″ × {_me_structure['slide_height']}″"
        )
        st.divider()

        # ------ Step 2: Edit ------

        st.subheader("2 — Review & Edit Content")
        st.caption(
            "Expand each slide to view and modify its content. "
            "Only change what you need — everything else stays exactly as the template."
        )

        def _render_text_shape(slide_idx: int, shape: dict) -> None:
            current = shape.get("text", "")
            key = _widget_key(slide_idx, shape["shape_id"], "text")
            if "\n" in current or len(current) > 120:
                st.text_area(shape["name"], value=current, key=key, height=120)
            else:
                st.text_input(shape["name"], value=current, key=key)

        def _render_table(slide_idx: int, shape: dict) -> None:
            table = shape["table"]
            if not table["data"]:
                return
            st.markdown(f"**{shape['name']}** — Table ({table['rows']} × {table['cols']})")
            df = pd.DataFrame(table["data"])
            st.data_editor(
                df,
                key=_widget_key(slide_idx, shape["shape_id"], "table"),
                use_container_width=True,
                num_rows="fixed",
                hide_index=True,
            )

        def _render_chart(slide_idx: int, shape: dict) -> None:
            chart = shape.get("chart")
            if not chart:
                return
            st.markdown(
                f"**{shape['name']}** — Chart ({chart.get('chart_type', 'Unknown')})"
            )
            cats = chart.get("categories", [])
            st.text_input(
                "Categories (comma-separated)",
                value=", ".join(cats),
                key=_widget_key(slide_idx, shape["shape_id"], "chart_cats"),
            )
            for s_idx, series in enumerate(chart.get("series", [])):
                name = series.get("name") or f"Series {s_idx + 1}"
                vals = ", ".join(str(v) for v in series.get("values", []))
                st.text_input(
                    f"{name} values (comma-separated)",
                    value=vals,
                    key=_widget_key(slide_idx, shape["shape_id"], f"chart_s{s_idx}"),
                )

        def _render_image(slide_idx: int, shape: dict) -> None:
            img_name = shape.get("image_name", "image")
            st.markdown(f"**{shape['name']}** — Image ({img_name})")
            st.file_uploader(
                f"Replace {shape['name']}",
                type=["png", "jpg", "jpeg", "gif", "bmp", "svg"],
                key=_widget_key(slide_idx, shape["shape_id"], "image"),
                label_visibility="collapsed",
            )

        def _render_shape(slide_idx: int, shape: dict) -> None:
            t = shape.get("type", "other")
            if t in ("placeholder", "text_box"):
                _render_text_shape(slide_idx, shape)
            elif t == "table":
                _render_table(slide_idx, shape)
            elif t == "chart":
                _render_chart(slide_idx, shape)
            elif t == "picture":
                _render_image(slide_idx, shape)
            elif t == "group":
                for child in shape.get("children", []):
                    _render_shape(slide_idx, child)
            else:
                st.caption(f"_{shape['name']}_ — {t} (not editable)")

        for _sl in _me_structure["slides"]:
            _si = _sl["index"]
            with st.expander(
                f"Slide {_si + 1} — {_sl['layout_name']}", expanded=(_si == 0)
            ):
                if not _sl["shapes"]:
                    st.caption("This slide has no editable shapes.")
                    continue
                for _sh in _sl["shapes"]:
                    _render_shape(_si, _sh)

        st.divider()

        # ------ Step 3: Generate ------

        st.subheader("3 — Generate Updated Presentation")

        def _table_index_on_slide(slide: dict, target: dict) -> int:
            idx = 0
            for s in _walk_shapes(slide["shapes"]):
                if s is target:
                    return idx
                if s.get("type") == "table":
                    idx += 1
            return 0

        def _chart_index_on_slide(slide: dict, target: dict) -> int:
            idx = 0
            for s in _walk_shapes(slide["shapes"]):
                if s is target:
                    return idx
                if s.get("type") == "chart":
                    idx += 1
            return 0

        def _collect_manual_changes() -> list[dict]:
            changes: list[dict] = []
            for slide in _me_structure["slides"]:
                si = slide["index"]
                for shape in _walk_shapes(slide["shapes"]):
                    st_type = shape.get("type", "other")

                    if st_type in ("placeholder", "text_box"):
                        key = _widget_key(si, shape["shape_id"], "text")
                        new = st.session_state.get(key, "")
                        old = shape.get("text", "")
                        if new != old and old:
                            changes.append({
                                "type": "text_replace",
                                "slide": si,
                                "shape_name": shape["name"],
                                "find": old,
                                "replace": new,
                            })

                    elif st_type == "table":
                        key = _widget_key(si, shape["shape_id"], "table")
                        edited = st.session_state.get(key)
                        if edited is not None:
                            edits = edited["edited_rows"]
                            if edits:
                                orig = shape["table"]["data"]
                                full = [list(r) for r in orig]
                                for row_s, cols in edits.items():
                                    for col_s, val in cols.items():
                                        full[int(row_s)][int(col_s)] = val
                                changes.append({
                                    "type": "table_update",
                                    "slide": si,
                                    "table_index": _table_index_on_slide(slide, shape),
                                    "data": full,
                                })

                    elif st_type == "chart":
                        chart = shape.get("chart", {})
                        old_cats = chart.get("categories", [])
                        new_cats_s = st.session_state.get(
                            _widget_key(si, shape["shape_id"], "chart_cats"), ""
                        )
                        new_cats = [c.strip() for c in new_cats_s.split(",") if c.strip()]

                        series_list = chart.get("series", [])
                        new_series, changed = [], False
                        for s_i, ser in enumerate(series_list):
                            vk = _widget_key(si, shape["shape_id"], f"chart_s{s_i}")
                            vs = st.session_state.get(vk, "")
                            try:
                                nv = [float(x.strip()) for x in vs.split(",") if x.strip()]
                            except ValueError:
                                nv = ser.get("values", [])
                            if nv != ser.get("values", []):
                                changed = True
                            new_series.append({
                                "name": ser.get("name", f"Series {s_i + 1}"),
                                "values": nv,
                            })
                        if new_cats != old_cats or changed:
                            changes.append({
                                "type": "chart_update",
                                "slide": si,
                                "chart_index": _chart_index_on_slide(slide, shape),
                                "categories": new_cats,
                                "series": new_series,
                            })

                    elif st_type == "picture":
                        key = _widget_key(si, shape["shape_id"], "image")
                        repl = st.session_state.get(key)
                        if repl is not None:
                            changes.append({
                                "type": "image_replace",
                                "slide": si,
                                "shape_name": shape["name"],
                                "image_bytes": repl.getvalue(),
                            })
            return changes

        _me_col1, _me_col2 = st.columns([1, 3])
        with _me_col1:
            _me_outname = st.text_input(
                "Output filename",
                value=f"updated_{st.session_state.file_name or 'presentation.pptx'}",
            )

        _me_gen = st.button(
            "Generate Updated Presentation",
            type="primary",
            use_container_width=True,
            key="manual_generate",
        )
        if _me_gen:
            with st.spinner("Applying changes…"):
                _ch = _collect_manual_changes()
                if not _ch:
                    st.warning("No changes detected. Edit some content above first.")
                else:
                    _res = apply_changes(st.session_state.template_bytes, _ch)
                    st.session_state["me_result_bytes"] = _res
                    st.session_state["me_result_name"] = _me_outname
                    st.success(f"Applied {len(_ch)} change(s).")

        if "me_result_bytes" in st.session_state:
            st.download_button(
                label=f"Download {st.session_state.get('me_result_name', 'output.pptx')}",
                data=st.session_state["me_result_bytes"],
                file_name=st.session_state.get("me_result_name", "output.pptx"),
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
                key="manual_download",
            )


# ═══════════════════════════════════════════════════════════════════════════
# TAB 2 — Data Pipeline
# ═══════════════════════════════════════════════════════════════════════════

with tab_pipeline:
    st.markdown(
        "Refresh your entire presentation pack in seconds.  Map template shapes "
        "to data sources, upload new data, and generate the updated deck."
    )
    st.divider()

    # ---- helpers scoped to the pipeline tab ----

    def _dp_key(slide_idx: int, shape_id: int, suffix: str) -> str:
        return f"dp_s{slide_idx}_sh{shape_id}_{suffix}"

    def _allowed_types(shape_type: str) -> list[str]:
        if shape_type in ("text_box", "placeholder"):
            return ["none", "text", "formula"]
        if shape_type == "table":
            return ["none", "table"]
        if shape_type == "chart":
            return ["none", "chart"]
        return ["none"]

    _TYPE_LABELS = {
        "none": "— None —",
        "text": "Text (cell value)",
        "formula": "Formula (template)",
        "table": "Table (range)",
        "chart": "Chart (columns)",
    }

    def _find_shape_by_name(structure: dict, slide_index: int, name: str) -> dict | None:
        slides = structure.get("slides", [])
        if slide_index >= len(slides):
            return None
        for sh in _walk_shapes(slides[slide_index].get("shapes", [])):
            if sh.get("name") == name:
                return sh
        return None

    def _populate_widgets_from_config(config: MappingConfig, structure: dict) -> None:
        """Set session-state keys so mapping widgets reflect a loaded config."""
        for entry in config.mappings:
            shape = _find_shape_by_name(structure, entry.slide_index, entry.shape_name)
            if shape is None:
                continue
            sid = shape["shape_id"]
            pfx = _dp_key(entry.slide_index, sid, "")

            st.session_state[f"{pfx}type"] = entry.mapping_type
            st.session_state[f"{pfx}source"] = entry.source_file or ""
            st.session_state[f"{pfx}sheet"] = entry.sheet or ""

            if entry.mapping_type == "text":
                st.session_state[f"{pfx}cell"] = entry.cell or ""
                st.session_state[f"{pfx}format"] = entry.format_str or ""
            elif entry.mapping_type == "table":
                st.session_state[f"{pfx}range"] = entry.range or ""
                st.session_state[f"{pfx}header"] = entry.header_row
                st.session_state[f"{pfx}format"] = entry.format_str or ""
            elif entry.mapping_type == "chart":
                st.session_state[f"{pfx}catcol"] = entry.categories_column or ""
                st.session_state[f"{pfx}valcols"] = ", ".join(entry.value_columns or [])
                st.session_state[f"{pfx}sernames"] = ", ".join(entry.series_names or [])
            elif entry.mapping_type == "formula":
                st.session_state[f"{pfx}template"] = entry.template or ""

    def _collect_pipeline_config(structure: dict) -> MappingConfig:
        """Build a MappingConfig from the current widget values."""
        mappings: list[MappingEntry] = []
        for slide in structure["slides"]:
            si = slide["index"]
            for shape in _walk_shapes(slide["shapes"]):
                stype = shape.get("type", "other")
                if stype in ("other", "picture"):
                    continue
                sid = shape["shape_id"]
                pfx = _dp_key(si, sid, "")
                mtype = st.session_state.get(f"{pfx}type", "none")
                if mtype == "none":
                    continue

                entry = MappingEntry(
                    slide_index=si,
                    shape_name=shape["name"],
                    mapping_type=mtype,
                    source_file=st.session_state.get(f"{pfx}source", ""),
                    sheet=st.session_state.get(f"{pfx}sheet", "") or None,
                )

                if mtype == "text":
                    entry.cell = st.session_state.get(f"{pfx}cell", "") or None
                    entry.format_str = st.session_state.get(f"{pfx}format", "") or None
                elif mtype == "table":
                    entry.range = st.session_state.get(f"{pfx}range", "") or None
                    entry.header_row = st.session_state.get(f"{pfx}header", False)
                    entry.format_str = st.session_state.get(f"{pfx}format", "") or None
                elif mtype == "chart":
                    cat = st.session_state.get(f"{pfx}catcol", "")
                    entry.categories_column = cat or None
                    vc = st.session_state.get(f"{pfx}valcols", "")
                    entry.value_columns = [v.strip() for v in vc.split(",") if v.strip()] or None
                    sn = st.session_state.get(f"{pfx}sernames", "")
                    entry.series_names = [n.strip() for n in sn.split(",") if n.strip()] or None
                elif mtype == "formula":
                    entry.template = st.session_state.get(f"{pfx}template", "") or None

                mappings.append(entry)
        return MappingConfig(mappings=mappings)

    # ================================================================
    # Step 1 — Upload Template
    # ================================================================

    st.subheader("1 — Upload Template")

    _dp_use_shared = False
    if st.session_state.template_bytes is not None:
        _dp_use_shared = st.checkbox(
            "Use template already loaded in Manual Edit tab",
            key="dp_use_shared",
        )

    if _dp_use_shared:
        st.session_state.dp_template_bytes = st.session_state.template_bytes
        st.session_state.dp_structure = st.session_state.structure
        st.session_state.dp_file_name = st.session_state.file_name
    else:
        _dp_up = st.file_uploader(
            "Upload template .pptx",
            type=["pptx"],
            key="dp_template_upload",
            help="Only .pptx files are supported.",
        )
        if _dp_up is not None:
            _dp_raw = _dp_up.getvalue()
            if _dp_raw != st.session_state.dp_template_bytes:
                st.session_state.dp_template_bytes = _dp_raw
                st.session_state.dp_structure = analyze(_dp_raw)
                st.session_state.dp_file_name = _dp_up.name
                st.rerun()

    if st.session_state.dp_structure is None:
        st.info("Upload a template to get started.")
    else:
        _dp_struct: dict = st.session_state.dp_structure

        st.success(
            f"**{st.session_state.dp_file_name}** — "
            f"{_dp_struct['slide_count']} slide(s), "
            f"{_dp_struct['slide_width']}″ × {_dp_struct['slide_height']}″"
        )
        st.divider()

        # ================================================================
        # Step 2 — Mapping Configuration
        # ================================================================

        st.subheader("2 — Mapping Configuration")
        st.caption(
            "Load a saved config or define mappings below. "
            "Each shape can be linked to a cell, range, or column in your data files."
        )

        _dp_cfg_file = st.file_uploader(
            "Load saved mapping config",
            type=["yaml", "yml", "json"],
            key="dp_config_upload",
            help="Upload a previously saved YAML or JSON mapping config.",
        )
        if _dp_cfg_file is not None:
            _cfg_name = _dp_cfg_file.name
            if _cfg_name != st.session_state.dp_config_file_name:
                try:
                    _loaded = load_config_from_string(
                        _dp_cfg_file.getvalue().decode("utf-8"),
                        fmt="json" if _cfg_name.endswith(".json") else "yaml",
                    )
                    _populate_widgets_from_config(_loaded, _dp_struct)
                    st.session_state.dp_config_file_name = _cfg_name
                    st.rerun()
                except Exception as exc:
                    st.error(f"Failed to parse config: {exc}")

        # Available data sources hint
        if st.session_state.dp_data_file_info:
            _src_parts: list[str] = []
            for _fn, _sheets in st.session_state.dp_data_file_info.items():
                _src_parts.append(
                    f"**{_fn}** ({', '.join(_sheets)})"
                    if len(_sheets) > 1
                    else f"**{_fn}**"
                )
            st.info("Loaded data sources: " + "  ·  ".join(_src_parts))

        # Per-slide mapping widgets
        for _dp_slide in _dp_struct["slides"]:
            _dp_si = _dp_slide["index"]
            with st.expander(f"Slide {_dp_si + 1} — {_dp_slide['layout_name']}"):
                _mappable = [
                    s for s in _walk_shapes(_dp_slide["shapes"])
                    if s.get("type") not in ("other", "picture", "group")
                ]
                if not _mappable:
                    st.caption("No mappable shapes on this slide.")
                    continue

                for _dp_sh in _mappable:
                    _dp_stype = _dp_sh.get("type", "other")
                    _dp_sid = _dp_sh["shape_id"]
                    _dp_pfx = _dp_key(_dp_si, _dp_sid, "")

                    # Shape label
                    _lbl = f"**{_dp_sh['name']}**  `{_dp_stype}`"
                    if "text" in _dp_sh and _dp_sh["text"]:
                        _preview = _dp_sh["text"][:80]
                        if len(_dp_sh["text"]) > 80:
                            _preview += "…"
                        _lbl += f'  —  "{_preview}"'
                    elif _dp_stype == "table":
                        tbl = _dp_sh.get("table", {})
                        _lbl += f"  —  {tbl.get('rows', '?')} × {tbl.get('cols', '?')}"
                    elif _dp_stype == "chart":
                        _lbl += f"  —  {_dp_sh.get('chart', {}).get('chart_type', '')}"
                    st.markdown(_lbl)

                    opts = _allowed_types(_dp_stype)
                    opt_labels = [_TYPE_LABELS[o] for o in opts]
                    current = st.session_state.get(f"{_dp_pfx}type", "none")
                    sel_idx = opts.index(current) if current in opts else 0

                    chosen_label = st.selectbox(
                        "Mapping type",
                        opt_labels,
                        index=sel_idx,
                        key=f"{_dp_pfx}type_sel",
                        label_visibility="collapsed",
                    )
                    chosen = opts[opt_labels.index(chosen_label)]
                    st.session_state[f"{_dp_pfx}type"] = chosen

                    if chosen == "text":
                        c1, c2, c3, c4 = st.columns(4)
                        with c1:
                            st.text_input("Source file", key=f"{_dp_pfx}source",
                                          help="Filename of data file, e.g. data.xlsx")
                        with c2:
                            st.text_input("Sheet", key=f"{_dp_pfx}sheet",
                                          help="Sheet name (leave blank for CSV)")
                        with c3:
                            st.text_input("Cell", key=f"{_dp_pfx}cell",
                                          help="e.g. A1, B3")
                        with c4:
                            st.text_input("Format", key=f"{_dp_pfx}format",
                                          help="e.g. $,.1fB  ,.2%  %B %d, %Y")

                    elif chosen == "table":
                        c1, c2, c3, c4 = st.columns(4)
                        with c1:
                            st.text_input("Source file", key=f"{_dp_pfx}source")
                        with c2:
                            st.text_input("Sheet", key=f"{_dp_pfx}sheet")
                        with c3:
                            st.text_input("Range", key=f"{_dp_pfx}range",
                                          help="e.g. A1:F20")
                        with c4:
                            st.text_input("Format", key=f"{_dp_pfx}format",
                                          help="Applied to every cell")
                        st.checkbox("First row is header", key=f"{_dp_pfx}header")

                    elif chosen == "chart":
                        c1, c2, c3 = st.columns(3)
                        with c1:
                            st.text_input("Source file", key=f"{_dp_pfx}source")
                        with c2:
                            st.text_input("Sheet", key=f"{_dp_pfx}sheet")
                        with c3:
                            st.text_input("Categories column", key=f"{_dp_pfx}catcol",
                                          help="Column letter, e.g. A")
                        c4, c5 = st.columns(2)
                        with c4:
                            st.text_input("Value columns (comma-sep)",
                                          key=f"{_dp_pfx}valcols",
                                          help="e.g. B, C, D")
                        with c5:
                            st.text_input("Series names (comma-sep)",
                                          key=f"{_dp_pfx}sernames",
                                          help="e.g. 2024, 2025, 2026")

                    elif chosen == "formula":
                        c1, c2 = st.columns([1, 3])
                        with c1:
                            st.text_input("Source file", key=f"{_dp_pfx}source")
                        with c2:
                            st.text_input(
                                "Template",
                                key=f"{_dp_pfx}template",
                                help="Use {Sheet1!A1} for cell refs. "
                                     "Inline format: {Sheet1!A1:$,.1fB}",
                            )

                    if chosen != "none":
                        st.markdown("---")

        # Save config button
        _dp_cur_config = _collect_pipeline_config(_dp_struct)
        if _dp_cur_config.mappings:
            st.download_button(
                "💾 Download Mapping Config (YAML)",
                data=config_to_yaml(_dp_cur_config),
                file_name="mapping_config.yaml",
                mime="text/yaml",
                key="dp_save_config",
            )
        else:
            st.caption("Define at least one mapping above to save a config.")

        st.divider()

        # ================================================================
        # Step 3 — Upload Data Sources
        # ================================================================

        st.subheader("3 — Upload Data Sources")

        _dp_data_files = st.file_uploader(
            "Upload Excel or CSV data files",
            type=["xlsx", "xls", "csv", "tsv"],
            accept_multiple_files=True,
            key="dp_data_upload",
            help="Upload the files referenced by your mapping config.",
        )

        if _dp_data_files:
            _cache_key = tuple(sorted((f.name, f.size) for f in _dp_data_files))
            if _cache_key != st.session_state.dp_data_cache_key:
                _ds: dict[str, pd.DataFrame] = {}
                _info: dict[str, list[str]] = {}
                for _f in _dp_data_files:
                    try:
                        _sheets = load_data_source_all_sheets(_f.getvalue(), _f.name)
                    except Exception as exc:
                        st.error(f"Failed to load **{_f.name}**: {exc}")
                        continue
                    _info[_f.name] = list(_sheets.keys())
                    if len(_sheets) == 1:
                        _ds[_f.name] = next(iter(_sheets.values()))
                    else:
                        for _sn, _sdf in _sheets.items():
                            _ds[f"{_f.name}|{_sn}"] = _sdf
                st.session_state.dp_data_sources = _ds
                st.session_state.dp_data_file_info = _info
                st.session_state.dp_data_cache_key = _cache_key
                st.rerun()

        if st.session_state.dp_data_file_info:
            _rows = []
            for _fn, _snames in st.session_state.dp_data_file_info.items():
                for _sn in _snames:
                    _ds_key = (
                        _fn if len(_snames) == 1 else f"{_fn}|{_sn}"
                    )
                    _sdf = st.session_state.dp_data_sources.get(_ds_key)
                    _rows.append({
                        "File": _fn,
                        "Sheet": _sn,
                        "Rows": len(_sdf) if _sdf is not None else "?",
                        "Columns": len(_sdf.columns) if _sdf is not None else "?",
                    })
            st.dataframe(pd.DataFrame(_rows), hide_index=True, use_container_width=True)
        else:
            st.caption("No data files uploaded yet.")

        st.divider()

        # ================================================================
        # Step 4 — Preview & Generate
        # ================================================================

        st.subheader("4 — Preview & Generate")

        _dp_config = _collect_pipeline_config(_dp_struct)

        if not _dp_config.mappings:
            st.info("Define at least one mapping in Step 2.")
        elif not st.session_state.dp_data_sources:
            st.info("Upload data files in Step 3.")
        else:
            # Resolve changes for preview
            _dp_changes = resolve_mappings(
                _dp_config,
                st.session_state.dp_data_sources,
                template_structure=_dp_struct,
            )

            if not _dp_changes:
                st.warning(
                    "No changes resolved. Check that your source files, sheet names, "
                    "and cell references are correct."
                )
            else:
                st.success(f"**{len(_dp_changes)}** change(s) ready to apply:")

                for _ci, _ch in enumerate(_dp_changes):
                    _ct = _ch.get("type", "")
                    if _ct == "text_replace":
                        _old = _ch.get("find", "")
                        _new = _ch.get("replace", "")
                        _old_preview = (_old[:60] + "…") if len(_old) > 60 else _old
                        _new_preview = (_new[:60] + "…") if len(_new) > 60 else _new
                        st.markdown(
                            f"**{_ci + 1}.** 📝  Slide {_ch['slide'] + 1} · "
                            f"`{_ch.get('shape_name', '')}`  \n"
                            f'&nbsp;&nbsp;&nbsp;&nbsp;"{_old_preview}" → "{_new_preview}"'
                        )
                    elif _ct == "table_update":
                        st.markdown(
                            f"**{_ci + 1}.** 📊  Slide {_ch['slide'] + 1} · "
                            f"Table #{_ch.get('table_index', 0) + 1}"
                        )
                        _tdata = _ch.get("data", [])
                        if _tdata:
                            st.dataframe(
                                pd.DataFrame(_tdata),
                                hide_index=True,
                                use_container_width=True,
                                height=min(35 * (len(_tdata) + 1), 300),
                            )
                    elif _ct == "chart_update":
                        st.markdown(
                            f"**{_ci + 1}.** 📈  Slide {_ch['slide'] + 1} · "
                            f"Chart #{_ch.get('chart_index', 0) + 1}"
                        )
                        _cats = _ch.get("categories", [])
                        st.caption(f"Categories: {', '.join(str(c) for c in _cats)}")
                        for _ser in _ch.get("series", []):
                            _vals = ", ".join(f"{v:g}" for v in _ser.get("values", []))
                            st.caption(f"  {_ser.get('name', '?')}: {_vals}")

                st.divider()

                _dp_col1, _dp_col2 = st.columns([1, 3])
                with _dp_col1:
                    _dp_outname = st.text_input(
                        "Output filename",
                        value=f"updated_{st.session_state.dp_file_name or 'deck.pptx'}",
                        key="dp_outname",
                    )

                if st.button(
                    "Generate Updated Presentation",
                    type="primary",
                    use_container_width=True,
                    key="dp_generate",
                ):
                    with st.spinner("Applying changes…"):
                        _dp_result = apply_changes(
                            st.session_state.dp_template_bytes, _dp_changes
                        )
                        st.session_state["dp_result_bytes"] = _dp_result
                        st.session_state["dp_result_name"] = _dp_outname
                        st.success(f"Applied {len(_dp_changes)} change(s).")

                if "dp_result_bytes" in st.session_state:
                    st.download_button(
                        label=f"Download {st.session_state.get('dp_result_name', 'output.pptx')}",
                        data=st.session_state["dp_result_bytes"],
                        file_name=st.session_state.get("dp_result_name", "output.pptx"),
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        use_container_width=True,
                        key="dp_download",
                    )
