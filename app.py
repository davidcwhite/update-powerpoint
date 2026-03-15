"""Streamlit app — PowerPoint Template Updater with Manual Edit, Data Pipeline, and Full Pipeline."""

from __future__ import annotations

import os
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
from pptx_utils.commentary import (
    build_data_summary,
    calculate_deltas,
    generate_commentary,
)
from pptx_utils.data_pipeline import PipelineReport, run_pipeline

# ---------------------------------------------------------------------------
# Page config & CSS
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="PowerPoint Template Updater",
    page_icon="\U0001f4ca",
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
    # Full Pipeline
    "fp_template_bytes": None,
    "fp_structure": None,
    "fp_file_name": None,
    "fp_data_sources": {},
    "fp_data_file_info": {},
    "fp_data_cache_key": None,
    "fp_prior_sources": {},
    "fp_prior_file_info": {},
    "fp_prior_cache_key": None,
    "fp_config": None,
    "fp_config_file_name": None,
    "fp_commentary": None,
}
for _k, _v in _DEFAULTS.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v

# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------


def _walk_shapes(shapes: list[dict]):
    for shape in shapes:
        yield shape
        if shape.get("type") == "group":
            yield from _walk_shapes(shape.get("children", []))


def _widget_key(slide_idx: int, shape_id: int, suffix: str) -> str:
    return f"s{slide_idx}_sh{shape_id}_{suffix}"


def _load_data_files(
    files, cache_key_state: str, sources_state: str, info_state: str,
) -> None:
    """Load uploaded data files into session state (shared by DP and FP tabs)."""
    if not files:
        return
    cache_key = tuple(sorted((f.name, f.size) for f in files))
    if cache_key == st.session_state[cache_key_state]:
        return

    ds: dict[str, pd.DataFrame] = {}
    info: dict[str, list[str]] = {}
    for f in files:
        try:
            sheets = load_data_source_all_sheets(f.getvalue(), f.name)
        except Exception as exc:
            st.error(f"Failed to load **{f.name}**: {exc}")
            continue
        info[f.name] = list(sheets.keys())
        if len(sheets) == 1:
            ds[f.name] = next(iter(sheets.values()))
        else:
            for sn, sdf in sheets.items():
                ds[f"{f.name}|{sn}"] = sdf
    st.session_state[sources_state] = ds
    st.session_state[info_state] = info
    st.session_state[cache_key_state] = cache_key
    st.rerun()


def _show_data_file_table(info_state: str, sources_state: str) -> None:
    info = st.session_state[info_state]
    if not info:
        st.caption("No data files uploaded yet.")
        return
    rows = []
    for fn, snames in info.items():
        for sn in snames:
            ds_key = fn if len(snames) == 1 else f"{fn}|{sn}"
            sdf = st.session_state[sources_state].get(ds_key)
            rows.append({
                "File": fn,
                "Sheet": sn,
                "Rows": len(sdf) if sdf is not None else "?",
                "Columns": len(sdf.columns) if sdf is not None else "?",
            })
    st.dataframe(pd.DataFrame(rows), hide_index=True, use_container_width=True)


# ---------------------------------------------------------------------------
# Title
# ---------------------------------------------------------------------------

st.title("PowerPoint Template Updater")

tab_manual, tab_pipeline, tab_full = st.tabs(
    ["\U0001f4dd Manual Edit", "\U0001f504 Data Pipeline", "\U0001f680 Full Pipeline"],
)


# ===================================================================
# TAB 1 — Manual Edit
# ===================================================================

with tab_manual:
    st.markdown(
        "Upload a `.pptx` template, edit its content below, "
        "then download a perfectly formatted updated version."
    )
    st.divider()

    st.subheader("1 \u2014 Upload Template")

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
            f"**{st.session_state.file_name}** \u2014 "
            f"{_me_structure['slide_count']} slide(s), "
            f"{_me_structure['slide_width']}\u2033 \u00d7 {_me_structure['slide_height']}\u2033"
        )
        st.divider()

        # Step 2 — Edit
        st.subheader("2 \u2014 Review & Edit Content")
        st.caption(
            "Expand each slide to view and modify its content. "
            "Only change what you need \u2014 everything else stays exactly as the template."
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
            st.markdown(f"**{shape['name']}** \u2014 Table ({table['rows']} \u00d7 {table['cols']})")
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
                f"**{shape['name']}** \u2014 Chart ({chart.get('chart_type', 'Unknown')})"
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
            st.markdown(f"**{shape['name']}** \u2014 Image ({img_name})")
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
                st.caption(f"_{shape['name']}_ \u2014 {t} (not editable)")

        for _sl in _me_structure["slides"]:
            _si = _sl["index"]
            with st.expander(
                f"Slide {_si + 1} \u2014 {_sl['layout_name']}", expanded=(_si == 0)
            ):
                if not _sl["shapes"]:
                    st.caption("This slide has no editable shapes.")
                    continue
                for _sh in _sl["shapes"]:
                    _render_shape(_si, _sh)

        st.divider()

        # Step 3 — Generate
        st.subheader("3 \u2014 Generate Updated Presentation")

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
            with st.spinner("Applying changes\u2026"):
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


# ===================================================================
# TAB 2 — Data Pipeline
# ===================================================================

with tab_pipeline:
    st.markdown(
        "Refresh your entire presentation pack in seconds.  Map template shapes "
        "to data sources, upload new data, and generate the updated deck."
    )
    st.divider()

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
        "none": "\u2014 None \u2014",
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

    # Step 1 — Upload Template
    st.subheader("1 \u2014 Upload Template")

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
            "Upload template .pptx", type=["pptx"], key="dp_template_upload",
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
            f"**{st.session_state.dp_file_name}** \u2014 "
            f"{_dp_struct['slide_count']} slide(s), "
            f"{_dp_struct['slide_width']}\u2033 \u00d7 {_dp_struct['slide_height']}\u2033"
        )
        st.divider()

        # Step 2 — Mapping Configuration
        st.subheader("2 \u2014 Mapping Configuration")
        st.caption(
            "Load a saved config or define mappings below. "
            "Each shape can be linked to a cell, range, or column in your data files."
        )

        _dp_cfg_file = st.file_uploader(
            "Load saved mapping config",
            type=["yaml", "yml", "json"],
            key="dp_config_upload",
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

        if st.session_state.dp_data_file_info:
            _src_parts: list[str] = []
            for _fn, _sheets in st.session_state.dp_data_file_info.items():
                _src_parts.append(
                    f"**{_fn}** ({', '.join(_sheets)})"
                    if len(_sheets) > 1
                    else f"**{_fn}**"
                )
            st.info("Loaded data sources: " + "  \u00b7  ".join(_src_parts))

        for _dp_slide in _dp_struct["slides"]:
            _dp_si = _dp_slide["index"]
            with st.expander(f"Slide {_dp_si + 1} \u2014 {_dp_slide['layout_name']}"):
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

                    _lbl = f"**{_dp_sh['name']}**  `{_dp_stype}`"
                    if "text" in _dp_sh and _dp_sh["text"]:
                        _preview = _dp_sh["text"][:80]
                        if len(_dp_sh["text"]) > 80:
                            _preview += "\u2026"
                        _lbl += f'  \u2014  "{_preview}"'
                    elif _dp_stype == "table":
                        tbl = _dp_sh.get("table", {})
                        _lbl += f"  \u2014  {tbl.get('rows', '?')} \u00d7 {tbl.get('cols', '?')}"
                    elif _dp_stype == "chart":
                        _lbl += f"  \u2014  {_dp_sh.get('chart', {}).get('chart_type', '')}"
                    st.markdown(_lbl)

                    opts = _allowed_types(_dp_stype)
                    opt_labels = [_TYPE_LABELS[o] for o in opts]
                    current = st.session_state.get(f"{_dp_pfx}type", "none")
                    sel_idx = opts.index(current) if current in opts else 0

                    chosen_label = st.selectbox(
                        "Mapping type", opt_labels, index=sel_idx,
                        key=f"{_dp_pfx}type_sel", label_visibility="collapsed",
                    )
                    chosen = opts[opt_labels.index(chosen_label)]
                    st.session_state[f"{_dp_pfx}type"] = chosen

                    if chosen == "text":
                        c1, c2, c3, c4 = st.columns(4)
                        with c1:
                            st.text_input("Source file", key=f"{_dp_pfx}source")
                        with c2:
                            st.text_input("Sheet", key=f"{_dp_pfx}sheet")
                        with c3:
                            st.text_input("Cell", key=f"{_dp_pfx}cell", help="e.g. A1, B3")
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
                            st.text_input("Range", key=f"{_dp_pfx}range", help="e.g. A1:F20")
                        with c4:
                            st.text_input("Format", key=f"{_dp_pfx}format")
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
                                          key=f"{_dp_pfx}valcols", help="e.g. B, C, D")
                        with c5:
                            st.text_input("Series names (comma-sep)",
                                          key=f"{_dp_pfx}sernames", help="e.g. 2024, 2025, 2026")
                    elif chosen == "formula":
                        c1, c2 = st.columns([1, 3])
                        with c1:
                            st.text_input("Source file", key=f"{_dp_pfx}source")
                        with c2:
                            st.text_input(
                                "Template", key=f"{_dp_pfx}template",
                                help="Use {Sheet1!A1} for cell refs. Inline format: {Sheet1!A1:$,.1fB}",
                            )

                    if chosen != "none":
                        st.markdown("---")

        _dp_cur_config = _collect_pipeline_config(_dp_struct)
        if _dp_cur_config.mappings:
            st.download_button(
                "\U0001f4be Download Mapping Config (YAML)",
                data=config_to_yaml(_dp_cur_config),
                file_name="mapping_config.yaml",
                mime="text/yaml",
                key="dp_save_config",
            )
        else:
            st.caption("Define at least one mapping above to save a config.")

        st.divider()

        # Step 3 — Upload Data Sources
        st.subheader("3 \u2014 Upload Data Sources")

        _dp_data_files = st.file_uploader(
            "Upload Excel or CSV data files",
            type=["xlsx", "xls", "csv", "tsv"],
            accept_multiple_files=True,
            key="dp_data_upload",
        )
        _load_data_files(
            _dp_data_files, "dp_data_cache_key", "dp_data_sources", "dp_data_file_info",
        )
        _show_data_file_table("dp_data_file_info", "dp_data_sources")

        st.divider()

        # Step 4 — Preview & Generate
        st.subheader("4 \u2014 Preview & Generate")

        _dp_config = _collect_pipeline_config(_dp_struct)

        if not _dp_config.mappings:
            st.info("Define at least one mapping in Step 2.")
        elif not st.session_state.dp_data_sources:
            st.info("Upload data files in Step 3.")
        else:
            _dp_changes = resolve_mappings(
                _dp_config, st.session_state.dp_data_sources,
                template_structure=_dp_struct,
            )

            if not _dp_changes:
                st.warning(
                    "No changes resolved. Check source files, sheet names, and cell references."
                )
            else:
                st.success(f"**{len(_dp_changes)}** change(s) ready to apply:")

                for _ci, _ch in enumerate(_dp_changes):
                    _ct = _ch.get("type", "")
                    if _ct == "text_replace":
                        _old = _ch.get("find", "")
                        _new = _ch.get("replace", "")
                        _old_p = (_old[:60] + "\u2026") if len(_old) > 60 else _old
                        _new_p = (_new[:60] + "\u2026") if len(_new) > 60 else _new
                        st.markdown(
                            f"**{_ci + 1}.** \U0001f4dd  Slide {_ch['slide'] + 1} \u00b7 "
                            f"`{_ch.get('shape_name', '')}`  \n"
                            f'&nbsp;&nbsp;&nbsp;&nbsp;"{_old_p}" \u2192 "{_new_p}"'
                        )
                    elif _ct == "table_update":
                        st.markdown(
                            f"**{_ci + 1}.** \U0001f4ca  Slide {_ch['slide'] + 1} \u00b7 "
                            f"Table #{_ch.get('table_index', 0) + 1}"
                        )
                        _tdata = _ch.get("data", [])
                        if _tdata:
                            st.dataframe(
                                pd.DataFrame(_tdata), hide_index=True,
                                use_container_width=True,
                                height=min(35 * (len(_tdata) + 1), 300),
                            )
                    elif _ct == "chart_update":
                        st.markdown(
                            f"**{_ci + 1}.** \U0001f4c8  Slide {_ch['slide'] + 1} \u00b7 "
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
                    type="primary", use_container_width=True, key="dp_generate",
                ):
                    with st.spinner("Applying changes\u2026"):
                        _dp_result = apply_changes(
                            st.session_state.dp_template_bytes, _dp_changes,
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


# ===================================================================
# TAB 3 — Full Pipeline
# ===================================================================

with tab_full:
    st.markdown(
        "The **premium automated workflow**: combine config-driven data refresh "
        "with AI-generated market commentary to produce a complete, "
        "ready-to-send weekly update pack in one click."
    )
    st.divider()

    # ---- Step 1: Upload Template ----

    st.subheader("1 \u2014 Upload Template")

    _fp_use_shared = False
    if st.session_state.template_bytes is not None:
        _fp_use_shared = st.checkbox(
            "Use template from Manual Edit tab", key="fp_use_shared",
        )

    if _fp_use_shared:
        st.session_state.fp_template_bytes = st.session_state.template_bytes
        st.session_state.fp_structure = st.session_state.structure
        st.session_state.fp_file_name = st.session_state.file_name
    else:
        _fp_up = st.file_uploader(
            "Upload template .pptx", type=["pptx"], key="fp_template_upload",
        )
        if _fp_up is not None:
            _fp_raw = _fp_up.getvalue()
            if _fp_raw != st.session_state.fp_template_bytes:
                st.session_state.fp_template_bytes = _fp_raw
                st.session_state.fp_structure = analyze(_fp_raw)
                st.session_state.fp_file_name = _fp_up.name
                st.rerun()

    if st.session_state.fp_structure is None:
        st.info("Upload a template to get started.")
    else:
        _fp_struct: dict = st.session_state.fp_structure

        st.success(
            f"**{st.session_state.fp_file_name}** \u2014 "
            f"{_fp_struct['slide_count']} slide(s), "
            f"{_fp_struct['slide_width']}\u2033 \u00d7 {_fp_struct['slide_height']}\u2033"
        )
        st.divider()

        # ---- Step 2: Load Mapping Config ----

        st.subheader("2 \u2014 Mapping Config")
        st.caption("Upload a YAML or JSON mapping config defining which shapes map to which data.")

        _fp_cfg_file = st.file_uploader(
            "Upload mapping config",
            type=["yaml", "yml", "json"],
            key="fp_config_upload",
        )
        if _fp_cfg_file is not None:
            _fp_cfg_name = _fp_cfg_file.name
            if _fp_cfg_name != st.session_state.fp_config_file_name:
                try:
                    _fp_loaded_cfg = load_config_from_string(
                        _fp_cfg_file.getvalue().decode("utf-8"),
                        fmt="json" if _fp_cfg_name.endswith(".json") else "yaml",
                    )
                    st.session_state.fp_config = _fp_loaded_cfg
                    st.session_state.fp_config_file_name = _fp_cfg_name
                    st.rerun()
                except Exception as exc:
                    st.error(f"Failed to parse config: {exc}")

        if st.session_state.fp_config is not None:
            _fp_cfg: MappingConfig = st.session_state.fp_config
            st.success(f"Loaded **{len(_fp_cfg.mappings)}** mapping(s) from `{st.session_state.fp_config_file_name}`")
            with st.expander("View mappings"):
                for _m in _fp_cfg.mappings:
                    _src_label = _m.source_file or "\u2014"
                    _sheet_label = f", sheet: {_m.sheet}" if _m.sheet else ""
                    st.caption(
                        f"Slide {_m.slide_index + 1} \u00b7 **{_m.shape_name}** "
                        f"\u2192 `{_m.mapping_type}` "
                        f"(source: {_src_label}{_sheet_label})"
                    )

        st.divider()

        # ---- Step 3: Upload This Week's Data ----

        st.subheader("3 \u2014 This Week's Data")

        _fp_data_files = st.file_uploader(
            "Upload this week's data files (Excel/CSV)",
            type=["xlsx", "xls", "csv", "tsv"],
            accept_multiple_files=True,
            key="fp_data_upload",
        )
        _load_data_files(
            _fp_data_files, "fp_data_cache_key", "fp_data_sources", "fp_data_file_info",
        )
        _show_data_file_table("fp_data_file_info", "fp_data_sources")

        st.divider()

        # ---- Step 4: Prior Week Data (optional) ----

        st.subheader("4 \u2014 Prior Week's Data (optional)")
        st.caption("Upload last week's data files to enable week-over-week delta commentary.")

        _fp_prior_files = st.file_uploader(
            "Upload prior week data files",
            type=["xlsx", "xls", "csv", "tsv"],
            accept_multiple_files=True,
            key="fp_prior_upload",
        )
        _load_data_files(
            _fp_prior_files, "fp_prior_cache_key", "fp_prior_sources", "fp_prior_file_info",
        )
        if st.session_state.fp_prior_file_info:
            _show_data_file_table("fp_prior_file_info", "fp_prior_sources")
        else:
            st.caption("No prior-week data uploaded \u2014 commentary will describe this week only.")

        st.divider()

        # ---- Step 5: AI Commentary Settings ----

        st.subheader("5 \u2014 AI Commentary")

        _fp_gen_commentary = st.toggle("Generate market commentary", value=False, key="fp_gen_toggle")

        if _fp_gen_commentary:
            _fp_ai_c1, _fp_ai_c2, _fp_ai_c3 = st.columns(3)
            with _fp_ai_c1:
                _fp_provider = st.selectbox(
                    "Provider", ["OpenAI", "Anthropic"], key="fp_provider",
                )
            with _fp_ai_c2:
                if _fp_provider == "OpenAI":
                    _fp_model = st.selectbox(
                        "Model", ["gpt-4o", "gpt-4o-mini", "gpt-4-turbo"], key="fp_model_oai",
                    )
                else:
                    _fp_model = st.selectbox(
                        "Model",
                        ["claude-sonnet-4-20250514", "claude-3-5-haiku-20241022"],
                        key="fp_model_ant",
                    )
            with _fp_ai_c3:
                _fp_use_env = st.checkbox("Use environment variable", key="fp_use_env")
                if _fp_use_env:
                    _env_var = "OPENAI_API_KEY" if _fp_provider == "OpenAI" else "ANTHROPIC_API_KEY"
                    _fp_api_key = os.environ.get(_env_var, "")
                    if _fp_api_key:
                        st.success(f"Using `{_env_var}`")
                    else:
                        st.warning(f"`{_env_var}` is not set")
                else:
                    _fp_api_key = st.text_input("API Key", type="password", key="fp_api_key")

            _fp_custom = st.text_area(
                "Custom instructions (optional)",
                key="fp_custom_instructions",
                height=80,
                placeholder='e.g. "Focus on the tightening in utilities spreads" '
                'or "Emphasise record new issuance volume"',
            )

            # Commentary preview
            if st.session_state.fp_data_sources and _fp_api_key:
                if st.button("Preview Commentary", key="fp_preview_btn"):
                    with st.spinner("Generating commentary preview\u2026"):
                        try:
                            _fp_summary = build_data_summary(st.session_state.fp_data_sources)
                            _fp_prior_summary = (
                                build_data_summary(st.session_state.fp_prior_sources)
                                if st.session_state.fp_prior_sources
                                else None
                            )
                            _fp_preview_commentary = generate_commentary(
                                data_summary=_fp_summary,
                                prior_week_summary=_fp_prior_summary,
                                api_key=_fp_api_key,
                                provider=_fp_provider.lower(),
                                model=_fp_model,
                                custom_instructions=_fp_custom or None,
                            )
                            st.session_state.fp_commentary = _fp_preview_commentary
                        except Exception as exc:
                            st.error(f"Commentary generation failed: {exc}")

                if st.session_state.fp_commentary:
                    st.markdown("**Commentary Preview**")
                    for _section, _text in st.session_state.fp_commentary.items():
                        with st.expander(f"`{{{{{_section}}}}}`", expanded=True):
                            st.markdown(_text)

        st.divider()

        # ---- Step 6: Preview All Changes ----

        st.subheader("6 \u2014 Preview All Changes")

        _fp_has_config = st.session_state.fp_config is not None and st.session_state.fp_config.mappings
        _fp_has_data = bool(st.session_state.fp_data_sources)

        if not _fp_has_config:
            st.info("Load a mapping config in Step 2.")
        elif not _fp_has_data:
            st.info("Upload data files in Step 3.")
        else:
            _fp_data_changes = resolve_mappings(
                st.session_state.fp_config,
                st.session_state.fp_data_sources,
                template_structure=_fp_struct,
            )

            _fp_all_preview: list[dict[str, Any]] = list(_fp_data_changes)

            if _fp_gen_commentary and st.session_state.fp_commentary:
                for _ph, _txt in st.session_state.fp_commentary.items():
                    _fp_all_preview.append({
                        "type": "text_replace",
                        "find": f"{{{{{_ph}}}}}",
                        "replace": str(_txt),
                        "_source": "ai_commentary",
                    })

            if not _fp_all_preview:
                st.warning("No changes to preview. Check your config and data.")
            else:
                _n_data = len(_fp_data_changes)
                _n_ai = len(_fp_all_preview) - _n_data
                _parts = []
                if _n_data:
                    _parts.append(f"{_n_data} data-driven")
                if _n_ai:
                    _parts.append(f"{_n_ai} AI commentary")
                st.success(f"**{len(_fp_all_preview)}** change(s) ready: {' + '.join(_parts)}")

                for _ci, _ch in enumerate(_fp_all_preview):
                    _ct = _ch.get("type", "")
                    _is_ai = _ch.get("_source") == "ai_commentary"
                    _badge = "\U0001f916" if _is_ai else "\U0001f4dd"

                    if _ct == "text_replace":
                        _old = _ch.get("find", "")
                        _new = _ch.get("replace", "")
                        _old_p = (_old[:60] + "\u2026") if len(_old) > 60 else _old
                        _new_p = (_new[:80] + "\u2026") if len(_new) > 80 else _new
                        _loc = ""
                        if "slide" in _ch:
                            _loc = f"Slide {_ch['slide'] + 1}"
                        if _ch.get("shape_name"):
                            _loc += f" \u00b7 `{_ch['shape_name']}`"
                        st.markdown(
                            f"**{_ci + 1}.** {_badge}  {_loc}  \n"
                            f'&nbsp;&nbsp;&nbsp;&nbsp;"{_old_p}" \u2192 "{_new_p}"'
                        )
                    elif _ct == "table_update":
                        st.markdown(
                            f"**{_ci + 1}.** \U0001f4ca  Slide {_ch['slide'] + 1} \u00b7 "
                            f"Table #{_ch.get('table_index', 0) + 1}"
                        )
                        _tdata = _ch.get("data", [])
                        if _tdata:
                            st.dataframe(
                                pd.DataFrame(_tdata), hide_index=True,
                                use_container_width=True,
                                height=min(35 * (len(_tdata) + 1), 300),
                            )
                    elif _ct == "chart_update":
                        st.markdown(
                            f"**{_ci + 1}.** \U0001f4c8  Slide {_ch['slide'] + 1} \u00b7 "
                            f"Chart #{_ch.get('chart_index', 0) + 1}"
                        )
                        _cats = _ch.get("categories", [])
                        st.caption(f"Categories: {', '.join(str(c) for c in _cats)}")
                        for _ser in _ch.get("series", []):
                            _vals = ", ".join(f"{v:g}" for v in _ser.get("values", []))
                            st.caption(f"  {_ser.get('name', '?')}: {_vals}")

        st.divider()

        # ---- Step 7: Generate & Download ----

        st.subheader("7 \u2014 Generate & Download")

        _fp_col1, _fp_col2 = st.columns([1, 3])
        with _fp_col1:
            _fp_outname = st.text_input(
                "Output filename",
                value=f"weekly_update_{st.session_state.fp_file_name or 'deck.pptx'}",
                key="fp_outname",
            )

        _fp_ready = (
            st.session_state.fp_template_bytes is not None
            and st.session_state.fp_config is not None
            and st.session_state.fp_config.mappings
            and st.session_state.fp_data_sources
        )

        if st.button(
            "Generate Weekly Update Pack",
            type="primary",
            use_container_width=True,
            key="fp_generate",
            disabled=not _fp_ready,
        ):
            with st.spinner("Running full pipeline\u2026"):
                _run_api_key = None
                _run_provider = None
                _run_model = None
                _run_custom = None

                if _fp_gen_commentary:
                    _run_api_key = _fp_api_key if _fp_api_key else None
                    _run_provider = _fp_provider.lower() if _run_api_key else None
                    _run_model = _fp_model if _run_api_key else None
                    _run_custom = _fp_custom or None

                _fp_result_bytes, _fp_report = run_pipeline(
                    template_bytes=st.session_state.fp_template_bytes,
                    config=st.session_state.fp_config,
                    data_sources=st.session_state.fp_data_sources,
                    api_key=_run_api_key,
                    provider=_run_provider,
                    model=_run_model,
                    prior_data_sources=st.session_state.fp_prior_sources or None,
                    custom_instructions=_run_custom,
                )

                st.session_state["fp_result_bytes"] = _fp_result_bytes
                st.session_state["fp_result_name"] = _fp_outname
                st.session_state["fp_report"] = _fp_report

        if "fp_result_bytes" in st.session_state:
            st.download_button(
                label=f"Download {st.session_state.get('fp_result_name', 'output.pptx')}",
                data=st.session_state["fp_result_bytes"],
                file_name=st.session_state.get("fp_result_name", "output.pptx"),
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
                key="fp_download",
            )

        # Pipeline report
        if "fp_report" in st.session_state:
            _rpt: PipelineReport = st.session_state["fp_report"]
            st.divider()
            st.markdown("**Pipeline Report**")

            _rpt_c1, _rpt_c2, _rpt_c3 = st.columns(3)
            with _rpt_c1:
                st.metric("Changes Applied", _rpt.changes_applied)
            with _rpt_c2:
                st.metric("Commentary Sections", len(_rpt.commentary_generated))
            with _rpt_c3:
                st.metric("Data Sources", len(_rpt.data_sources_used))

            if _rpt.commentary_generated:
                with st.expander("Commentary sections generated"):
                    for _sec in _rpt.commentary_generated:
                        st.caption(f"`{{{{{_sec}}}}}`")

            if _rpt.data_sources_used:
                with st.expander("Data sources used"):
                    for _ds in _rpt.data_sources_used:
                        st.caption(f"`{_ds}`")

            if _rpt.warnings:
                with st.expander("Warnings", expanded=True):
                    for _w in _rpt.warnings:
                        st.warning(_w)
