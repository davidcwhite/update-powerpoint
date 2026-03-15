"""Config-driven mapping between PowerPoint template shapes and data sources.

Maps template shapes (text boxes, tables, charts) to Excel/CSV cell coordinates
so an entire presentation can be refreshed from new data files in one pass.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd
import yaml


# ---------------------------------------------------------------------------
# Cell-reference helpers
# ---------------------------------------------------------------------------

def _col_letter_to_index(col: str) -> int:
    """Convert Excel column letter(s) to a 0-based index (A=0, Z=25, AA=26)."""
    result = 0
    for ch in col.upper():
        result = result * 26 + (ord(ch) - ord("A") + 1)
    return result - 1


def _parse_cell_ref(ref: str) -> tuple[int, int]:
    """Parse ``'A1'`` into ``(row_index, col_index)`` (0-based)."""
    match = re.match(r"^([A-Za-z]+)(\d+)$", ref.strip())
    if not match:
        raise ValueError(f"Invalid cell reference: {ref!r}")
    return int(match.group(2)) - 1, _col_letter_to_index(match.group(1))


def _parse_range_ref(ref: str) -> tuple[int, int, int, int]:
    """Parse ``'A1:D10'`` into ``(start_row, start_col, end_row, end_col)`` (inclusive, 0-based)."""
    parts = ref.strip().split(":")
    if len(parts) != 2:
        raise ValueError(f"Invalid range reference: {ref!r}")
    r1, c1 = _parse_cell_ref(parts[0])
    r2, c2 = _parse_cell_ref(parts[1])
    return r1, c1, r2, c2


def _get_cell_value(df: pd.DataFrame, row: int, col: int) -> Any:
    if row < 0 or col < 0 or row >= len(df) or col >= len(df.columns):
        return None
    val = df.iloc[row, col]
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    return val


def _get_range_values(
    df: pd.DataFrame, r1: int, c1: int, r2: int, c2: int
) -> list[list[Any]]:
    r2 = min(r2, len(df) - 1)
    c2 = min(c2, len(df.columns) - 1)
    return [
        [_get_cell_value(df, r, c) for c in range(c1, c2 + 1)]
        for r in range(r1, r2 + 1)
    ]


# ---------------------------------------------------------------------------
# Value formatting
# ---------------------------------------------------------------------------

_SCALE_SUFFIXES: dict[str, float] = {
    "T": 1e12,
    "B": 1e9,
    "M": 1e6,
    "K": 1e3,
}


def _split_prefix_spec(fmt: str) -> tuple[str, str]:
    """Split ``'$,.1f'`` into ``('$', ',.1f')``."""
    prefix = ""
    i = 0
    while i < len(fmt) and fmt[i] in "$€£¥ ":
        prefix += fmt[i]
        i += 1
    return prefix, fmt[i:]


def format_value(value: Any, fmt: str | None = None) -> str:
    """Format a value with optional financial/date format string.

    Scale suffixes: B (billions), M (millions), K (thousands), T (trillions).
    ``bps`` suffix multiplies by 10 000.
    Python ``%`` format type (e.g. ``,.2%``) works natively for percentages.
    Date/Timestamp values accept strftime patterns.

    Examples::

        format_value(1.2e9, "$,.1fB")      # "$1.2B"
        format_value(0.0345, ",.2%")        # "3.45%"
        format_value(5e-4, "+,.0fbps")      # "+5bps"
        format_value(datetime(2026,3,15), "%B %d, %Y")  # "March 15, 2026"
    """
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    if fmt is None:
        return str(value)

    # Date / Timestamp
    if isinstance(value, (datetime, date, pd.Timestamp)):
        try:
            return value.strftime(fmt)
        except (ValueError, TypeError):
            return str(value)

    # Numeric
    try:
        num = float(value)
    except (ValueError, TypeError):
        return str(value)

    if pd.isna(num):
        return ""

    try:
        if fmt.endswith("bps"):
            prefix, spec = _split_prefix_spec(fmt[:-3])
            return f"{prefix}{num * 10_000:{spec}}bps"

        for suffix, divisor in _SCALE_SUFFIXES.items():
            if fmt.endswith(suffix):
                prefix, spec = _split_prefix_spec(fmt[: -len(suffix)])
                return f"{prefix}{num / divisor:{spec}}{suffix}"

        prefix, spec = _split_prefix_spec(fmt)
        return f"{prefix}{num:{spec}}"
    except (ValueError, IndexError, KeyError):
        return str(value)


# ---------------------------------------------------------------------------
# Data classes
# ---------------------------------------------------------------------------

@dataclass
class MappingEntry:
    """One mapping from a template shape to a data-source coordinate."""

    slide_index: int
    shape_name: str
    mapping_type: str               # "text", "table", "chart", "formula"
    source_file: str = ""
    sheet: str | None = None
    # text
    cell: str | None = None
    format_str: str | None = None
    # table
    range: str | None = None        # noqa: A003 (shadows built-in intentionally)
    header_row: bool = False
    # chart
    categories_column: str | None = None
    value_columns: list[str] | None = None
    series_names: list[str] | None = None
    # formula
    template: str | None = None

    def to_dict(self) -> dict[str, Any]:
        d: dict[str, Any] = {
            "slide_index": self.slide_index,
            "shape_name": self.shape_name,
            "mapping_type": self.mapping_type,
            "source_file": self.source_file,
        }
        if self.sheet:
            d["sheet"] = self.sheet

        if self.mapping_type == "text":
            if self.cell:
                d["cell"] = self.cell
            if self.format_str:
                d["format_str"] = self.format_str
        elif self.mapping_type == "table":
            if self.range:
                d["range"] = self.range
            d["header_row"] = self.header_row
            if self.format_str:
                d["format_str"] = self.format_str
        elif self.mapping_type == "chart":
            if self.categories_column:
                d["categories_column"] = self.categories_column
            if self.value_columns:
                d["value_columns"] = self.value_columns
            if self.series_names:
                d["series_names"] = self.series_names
        elif self.mapping_type == "formula":
            if self.template:
                d["template"] = self.template

        return d

    @classmethod
    def from_dict(cls, d: dict[str, Any]) -> MappingEntry:
        return cls(**{k: v for k, v in d.items() if k in cls.__dataclass_fields__})


@dataclass
class MappingConfig:
    """Complete mapping configuration for a template."""

    version: str = "1.0"
    mappings: list[MappingEntry] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "version": self.version,
            "mappings": [m.to_dict() for m in self.mappings],
        }

    @classmethod
    def from_dict(cls, d: dict[str, Any]) -> MappingConfig:
        return cls(
            version=d.get("version", "1.0"),
            mappings=[MappingEntry.from_dict(m) for m in d.get("mappings", [])],
        )


# ---------------------------------------------------------------------------
# Config I/O
# ---------------------------------------------------------------------------

def load_config(path: str | Path) -> MappingConfig:
    """Load a mapping config from a YAML or JSON file."""
    path = Path(path)
    raw = path.read_text(encoding="utf-8")
    if path.suffix.lower() in (".yaml", ".yml"):
        data = yaml.safe_load(raw)
    elif path.suffix.lower() == ".json":
        data = json.loads(raw)
    else:
        try:
            data = yaml.safe_load(raw)
        except yaml.YAMLError:
            data = json.loads(raw)
    return MappingConfig.from_dict(data)


def load_config_from_string(text: str, fmt: str = "yaml") -> MappingConfig:
    """Load a mapping config from a raw YAML or JSON string."""
    data = json.loads(text) if fmt == "json" else yaml.safe_load(text)
    return MappingConfig.from_dict(data)


def save_config(config: MappingConfig, path: str | Path) -> None:
    """Save a mapping config to a YAML or JSON file."""
    path = Path(path)
    payload = config.to_dict()
    if path.suffix.lower() == ".json":
        path.write_text(json.dumps(payload, indent=2, default=str), encoding="utf-8")
    else:
        path.write_text(
            yaml.dump(payload, default_flow_style=False, sort_keys=False),
            encoding="utf-8",
        )


def config_to_yaml(config: MappingConfig) -> str:
    """Serialize a mapping config to a YAML string."""
    return yaml.dump(config.to_dict(), default_flow_style=False, sort_keys=False)


def config_to_json(config: MappingConfig) -> str:
    """Serialize a mapping config to a JSON string."""
    return json.dumps(config.to_dict(), indent=2, default=str)


# ---------------------------------------------------------------------------
# Data-source loading
# ---------------------------------------------------------------------------

def load_data_source(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """Load a data file and return the first sheet as a positional DataFrame."""
    ext = Path(filename).suffix.lower()
    buf = BytesIO(file_bytes)
    if ext in (".xlsx", ".xls", ".xlsm", ".xlsb"):
        return pd.read_excel(buf, sheet_name=0, header=None, engine="openpyxl")
    if ext in (".csv", ".tsv"):
        return pd.read_csv(buf, header=None, sep="\t" if ext == ".tsv" else ",")
    raise ValueError(f"Unsupported file format: {ext}")


def load_data_source_all_sheets(
    file_bytes: bytes, filename: str,
) -> dict[str, pd.DataFrame]:
    """Load all sheets from a data file.

    Returns a dict keyed by sheet name (or the filename for CSV/TSV).
    All DataFrames use ``header=None`` for raw positional cell access.
    """
    ext = Path(filename).suffix.lower()
    buf = BytesIO(file_bytes)
    if ext in (".xlsx", ".xls", ".xlsm", ".xlsb"):
        sheets = pd.read_excel(buf, sheet_name=None, header=None, engine="openpyxl")
        return {str(k): v for k, v in sheets.items()}
    if ext in (".csv", ".tsv"):
        return {filename: pd.read_csv(buf, header=None, sep="\t" if ext == ".tsv" else ",")}
    raise ValueError(f"Unsupported file format: {ext}")


# ---------------------------------------------------------------------------
# Internal resolution helpers
# ---------------------------------------------------------------------------

def _walk_shapes_flat(shapes: list[dict]):
    """Yield every shape dict, recursing into groups."""
    for s in shapes:
        yield s
        if s.get("type") == "group":
            yield from _walk_shapes_flat(s.get("children", []))


def _find_shape_in_structure(
    structure: dict, slide_index: int, shape_name: str,
) -> dict | None:
    slides = structure.get("slides", [])
    if slide_index >= len(slides):
        return None
    for shape in _walk_shapes_flat(slides[slide_index].get("shapes", [])):
        if shape.get("name") == shape_name:
            return shape
    return None


def _shape_type_index(
    structure: dict, slide_index: int, shape_name: str, type_name: str,
) -> int:
    """0-based index of *shape_name* among same-typed shapes on its slide."""
    slides = structure.get("slides", [])
    if slide_index >= len(slides):
        return 0
    idx = 0
    for shape in _walk_shapes_flat(slides[slide_index].get("shapes", [])):
        if shape.get("name") == shape_name:
            return idx
        if shape.get("type") == type_name:
            idx += 1
    return 0


def _lookup_source(
    data_sources: dict[str, pd.DataFrame],
    source_file: str,
    sheet: str | None,
) -> pd.DataFrame | None:
    """Look up a DataFrame using compound ``file|sheet`` keys with fallbacks."""
    if sheet:
        compound = f"{source_file}|{sheet}"
        if compound in data_sources:
            return data_sources[compound]
    if source_file in data_sources:
        return data_sources[source_file]
    if sheet and sheet in data_sources:
        return data_sources[sheet]
    for key in data_sources:
        if key.split("|", 1)[0] == source_file:
            return data_sources[key]
    return None


# Supports {Sheet1!A1} and {Sheet1!A1:$,.1fB} (inline format after colon)
_FORMULA_REF = re.compile(r"\{(?:([^!}]+)!)?([A-Za-z]+\d+)(?::([^}]+))?\}")


def _resolve_formula_template(
    template: str,
    data_sources: dict[str, pd.DataFrame],
    source_file: str,
) -> str:
    """Resolve ``{Sheet1!A1}`` references inside a template string."""

    def _sub(m: re.Match) -> str:
        sheet, cell_ref, fmt = m.group(1), m.group(2), m.group(3)
        df = _lookup_source(data_sources, source_file, sheet)
        if df is None:
            return m.group(0)
        r, c = _parse_cell_ref(cell_ref)
        val = _get_cell_value(df, r, c)
        if val is None:
            return ""
        return format_value(val, fmt) if fmt else str(val)

    return _FORMULA_REF.sub(_sub, template)


# ---------------------------------------------------------------------------
# Per-type resolvers
# ---------------------------------------------------------------------------

def _resolve_text(
    entry: MappingEntry,
    data_sources: dict[str, pd.DataFrame],
    structure: dict | None,
) -> dict[str, Any] | None:
    df = _lookup_source(data_sources, entry.source_file, entry.sheet)
    if df is None or not entry.cell:
        return None
    val = _get_cell_value(df, *_parse_cell_ref(entry.cell))
    if val is None:
        return None
    formatted = format_value(val, entry.format_str)

    find_text = ""
    if structure:
        shape = _find_shape_in_structure(structure, entry.slide_index, entry.shape_name)
        if shape:
            find_text = shape.get("text", "")
    if not find_text:
        return None

    return {
        "type": "text_replace",
        "slide": entry.slide_index,
        "shape_name": entry.shape_name,
        "find": find_text,
        "replace": formatted,
    }


def _resolve_table(
    entry: MappingEntry,
    data_sources: dict[str, pd.DataFrame],
    structure: dict | None,
) -> dict[str, Any] | None:
    df = _lookup_source(data_sources, entry.source_file, entry.sheet)
    if df is None or not entry.range:
        return None
    data = _get_range_values(df, *_parse_range_ref(entry.range))
    formatted = [
        [
            format_value(v, entry.format_str) if entry.format_str else (str(v) if v is not None else "")
            for v in row
        ]
        for row in data
    ]
    table_idx = (
        _shape_type_index(structure, entry.slide_index, entry.shape_name, "table")
        if structure
        else 0
    )
    return {
        "type": "table_update",
        "slide": entry.slide_index,
        "table_index": table_idx,
        "data": formatted,
    }


def _resolve_chart(
    entry: MappingEntry,
    data_sources: dict[str, pd.DataFrame],
    structure: dict | None,
) -> dict[str, Any] | None:
    df = _lookup_source(data_sources, entry.source_file, entry.sheet)
    if df is None or not entry.categories_column or not entry.value_columns:
        return None

    cat_idx = _col_letter_to_index(entry.categories_column)
    categories: list[str] = []
    for r in range(len(df)):
        val = _get_cell_value(df, r, cat_idx)
        if val is not None and str(val).strip():
            categories.append(str(val))
        else:
            break

    n_rows = len(categories)
    names = entry.series_names or []
    series: list[dict[str, Any]] = []
    for i, vc in enumerate(entry.value_columns):
        ci = _col_letter_to_index(vc)
        values: list[float] = []
        for r in range(n_rows):
            v = _get_cell_value(df, r, ci)
            try:
                values.append(float(v))
            except (ValueError, TypeError):
                values.append(0.0)
        series.append({
            "name": names[i] if i < len(names) else f"Series {i + 1}",
            "values": values,
        })

    chart_idx = (
        _shape_type_index(structure, entry.slide_index, entry.shape_name, "chart")
        if structure
        else 0
    )
    return {
        "type": "chart_update",
        "slide": entry.slide_index,
        "chart_index": chart_idx,
        "categories": categories,
        "series": series,
    }


def _resolve_formula(
    entry: MappingEntry,
    data_sources: dict[str, pd.DataFrame],
    structure: dict | None,
) -> dict[str, Any] | None:
    if not entry.template:
        return None
    resolved = _resolve_formula_template(entry.template, data_sources, entry.source_file)

    find_text = ""
    if structure:
        shape = _find_shape_in_structure(structure, entry.slide_index, entry.shape_name)
        if shape:
            find_text = shape.get("text", "")
    if not find_text:
        return None

    return {
        "type": "text_replace",
        "slide": entry.slide_index,
        "shape_name": entry.shape_name,
        "find": find_text,
        "replace": resolved,
    }


_RESOLVERS: dict[str, Any] = {
    "text": _resolve_text,
    "table": _resolve_table,
    "chart": _resolve_chart,
    "formula": _resolve_formula,
}


# ---------------------------------------------------------------------------
# Public API — resolve
# ---------------------------------------------------------------------------

def resolve_mappings(
    config: MappingConfig,
    data_sources: dict[str, pd.DataFrame],
    template_structure: dict | None = None,
) -> list[dict[str, Any]]:
    """Resolve a mapping config + loaded data into updater-compatible changes.

    Args:
        config: The mapping configuration.
        data_sources: Dict mapping source identifiers to DataFrames.
            Keys: ``"filename"`` for single-sheet files,
            ``"filename|sheetname"`` for multi-sheet Excel files.
        template_structure: Output of ``analyzer.analyze()``.  Required for
            text/formula mappings (to determine current shape text for
            find-and-replace).

    Returns:
        List of change dicts accepted by ``updater.apply_changes()``.
    """
    changes: list[dict[str, Any]] = []
    for entry in config.mappings:
        resolver = _RESOLVERS.get(entry.mapping_type)
        if resolver is None:
            continue
        try:
            change = resolver(entry, data_sources, template_structure)
            if change is not None:
                changes.append(change)
        except Exception:
            continue
    return changes
