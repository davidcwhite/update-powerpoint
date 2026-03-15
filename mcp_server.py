"""MCP server exposing PowerPoint analysis and editing as tools."""

import json
import os
import sys
from pathlib import Path
from typing import Optional

from mcp.server.fastmcp import FastMCP

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from pptx_utils import analyze, apply_changes

mcp = FastMCP(
    "powerpoint-updater",
    description="Analyze and edit PowerPoint files while preserving formatting",
)


@mcp.tool()
def analyze_presentation(file_path: str) -> str:
    """Analyze a PowerPoint file and return its complete structure including all slides, shapes, text content, tables, charts, and images."""
    path = Path(file_path).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    if path.suffix.lower() != ".pptx":
        raise ValueError(f"Expected a .pptx file, got: {path.suffix}")

    result = analyze(str(path))
    return json.dumps(result, indent=2, default=str)


@mcp.tool()
def replace_text(
    file_path: str,
    find: str,
    replace: str,
    slide: Optional[int] = None,
    shape_name: Optional[str] = None,
    output_path: Optional[str] = None,
) -> str:
    """Replace text in a PowerPoint file while preserving all formatting."""
    path = Path(file_path).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")

    change: dict = {"type": "text_replace", "find": find, "replace": replace}
    if slide is not None:
        change["slide"] = slide
    if shape_name is not None:
        change["shape_name"] = shape_name

    result_bytes = apply_changes(str(path), [change])

    out = Path(output_path).expanduser().resolve() if output_path else path
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(result_bytes)

    scope_parts = []
    if slide is not None:
        scope_parts.append(f"slide {slide}")
    if shape_name:
        scope_parts.append(f"shape '{shape_name}'")
    scope_str = f" in {', '.join(scope_parts)}" if scope_parts else ""

    return f"Replaced '{find}' with '{replace}'{scope_str}. Saved to {out}"


@mcp.tool()
def update_table(
    file_path: str,
    slide: int,
    data: list[list[str]],
    table_index: int = 0,
    output_path: Optional[str] = None,
) -> str:
    """Update table content in a PowerPoint slide while preserving cell formatting."""
    path = Path(file_path).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")

    change = {
        "type": "table_update",
        "slide": slide,
        "table_index": table_index,
        "data": data,
    }

    result_bytes = apply_changes(str(path), [change])

    out = Path(output_path).expanduser().resolve() if output_path else path
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(result_bytes)

    rows = len(data)
    cols = len(data[0]) if data else 0
    return f"Updated table {table_index} on slide {slide} ({rows}x{cols} cells). Saved to {out}"


@mcp.tool()
def update_chart(
    file_path: str,
    slide: int,
    categories: list[str],
    series: list[dict],
    chart_index: int = 0,
    output_path: Optional[str] = None,
) -> str:
    """Update chart data in a PowerPoint slide while preserving chart type and styling."""
    path = Path(file_path).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")

    change = {
        "type": "chart_update",
        "slide": slide,
        "chart_index": chart_index,
        "categories": categories,
        "series": series,
    }

    result_bytes = apply_changes(str(path), [change])

    out = Path(output_path).expanduser().resolve() if output_path else path
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(result_bytes)

    series_names = [s.get("name", "unnamed") for s in series]
    return (
        f"Updated chart {chart_index} on slide {slide} "
        f"with {len(categories)} categories and {len(series)} series "
        f"({', '.join(series_names)}). Saved to {out}"
    )


@mcp.tool()
def replace_image(
    file_path: str,
    slide: int,
    shape_name: str,
    image_path: str,
    output_path: Optional[str] = None,
) -> str:
    """Replace an image in a PowerPoint slide while preserving position and dimensions."""
    path = Path(file_path).expanduser().resolve()
    img = Path(image_path).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"Presentation not found: {path}")
    if not img.exists():
        raise FileNotFoundError(f"Image not found: {img}")

    change = {
        "type": "image_replace",
        "slide": slide,
        "shape_name": shape_name,
        "image_path": str(img),
    }

    result_bytes = apply_changes(str(path), [change])

    out = Path(output_path).expanduser().resolve() if output_path else path
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(result_bytes)

    return f"Replaced image in shape '{shape_name}' on slide {slide} with {img.name}. Saved to {out}"


@mcp.tool()
def batch_update(
    file_path: str,
    changes: list[dict],
    output_path: Optional[str] = None,
) -> str:
    """Apply multiple changes to a PowerPoint file in a single operation.

    Each change dict must include a "type" key and type-specific fields:
      - text_replace: {type, find, replace, slide?, shape_name?}
      - table_update: {type, slide, data, table_index?}
      - chart_update: {type, slide, categories, series, chart_index?}
      - image_replace: {type, slide, shape_name, image_path}
    """
    path = Path(file_path).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    if not changes:
        return "No changes provided."

    result_bytes = apply_changes(str(path), changes)

    out = Path(output_path).expanduser().resolve() if output_path else path
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(result_bytes)

    type_counts: dict[str, int] = {}
    for c in changes:
        t = c.get("type", "unknown")
        type_counts[t] = type_counts.get(t, 0) + 1
    summary = ", ".join(f"{v} {k}" for k, v in type_counts.items())

    return f"Applied {len(changes)} changes ({summary}). Saved to {out}"


if __name__ == "__main__":
    mcp.run()
