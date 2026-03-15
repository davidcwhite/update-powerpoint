# PowerPoint Updater — MCP Server

An [MCP (Model Context Protocol)](https://modelcontextprotocol.io/) server that lets AI assistants analyze and edit PowerPoint files while preserving all formatting, styles, and layout.

## What it does

This server wraps the PowerPoint analysis and editing engine as MCP tools, allowing any MCP-compatible client (Claude Desktop, Cursor, etc.) to:

- **Inspect** a `.pptx` file's full structure (slides, shapes, text, tables, charts, images)
- **Replace text** across slides while preserving font, color, and paragraph formatting
- **Update tables** with new data while keeping cell styles intact
- **Update charts** with new categories and series data
- **Replace images** while preserving position and dimensions
- **Batch multiple changes** in a single operation

## Installation

```bash
cd /path/to/update-powerpoint
pip install -r _staging/mcp-server/requirements.txt
```

Or install dependencies directly:

```bash
pip install "python-pptx>=1.0.0" "mcp>=1.0.0"
```

## Claude Desktop configuration

Add this to your `claude_desktop_config.json`:

**macOS:** `~/Library/Application Support/Claude/claude_desktop_config.json`
**Windows:** `%APPDATA%\Claude\claude_desktop_config.json`

```json
{
  "mcpServers": {
    "powerpoint-updater": {
      "command": "python",
      "args": ["/absolute/path/to/update-powerpoint/_staging/mcp-server/mcp_server.py"]
    }
  }
}
```

> Replace `/absolute/path/to/update-powerpoint` with the actual path on your machine. If you use a virtual environment, point `"command"` to the Python binary inside it (e.g. `/path/to/venv/bin/python`).

## Tools

### `analyze_presentation`

Analyze a PowerPoint file and return its complete structure.

| Parameter   | Type   | Required | Description             |
|-------------|--------|----------|-------------------------|
| `file_path` | string | yes      | Path to the `.pptx` file |

Returns a JSON object describing every slide, shape, text run, table, chart, and image in the file.

---

### `replace_text`

Replace text while preserving all formatting.

| Parameter    | Type   | Required | Description                              |
|--------------|--------|----------|------------------------------------------|
| `file_path`  | string | yes      | Path to the `.pptx` file                  |
| `find`       | string | yes      | Text to search for                       |
| `replace`    | string | yes      | Replacement text                         |
| `slide`      | int    | no       | Limit to a specific slide (0-indexed)    |
| `shape_name` | string | no       | Limit to a specific shape by name        |
| `output_path`| string | no       | Save to a different file (default: overwrite input) |

---

### `update_table`

Update table cell contents while preserving cell formatting.

| Parameter     | Type            | Required | Description                              |
|---------------|-----------------|----------|------------------------------------------|
| `file_path`   | string          | yes      | Path to the `.pptx` file                  |
| `slide`       | int             | yes      | Slide index (0-indexed)                  |
| `data`        | list[list[str]] | yes      | 2D array of cell values                  |
| `table_index` | int             | no       | Which table on the slide (default: 0)    |
| `output_path` | string          | no       | Save to a different file                 |

---

### `update_chart`

Update chart data while preserving chart type and styling.

| Parameter     | Type                              | Required | Description                           |
|---------------|-----------------------------------|----------|---------------------------------------|
| `file_path`   | string                            | yes      | Path to the `.pptx` file               |
| `slide`       | int                               | yes      | Slide index (0-indexed)               |
| `categories`  | list[string]                      | yes      | Category labels                       |
| `series`      | list[{name: string, values: list}]| yes      | Data series with name and values      |
| `chart_index` | int                               | no       | Which chart on the slide (default: 0) |
| `output_path` | string                            | no       | Save to a different file              |

---

### `replace_image`

Replace an image while preserving its position and dimensions.

| Parameter    | Type   | Required | Description                              |
|--------------|--------|----------|------------------------------------------|
| `file_path`  | string | yes      | Path to the `.pptx` file                  |
| `slide`      | int    | yes      | Slide index (0-indexed)                  |
| `shape_name` | string | yes      | Name of the image shape to replace       |
| `image_path` | string | yes      | Path to the new image file               |
| `output_path`| string | no       | Save to a different file                 |

---

### `batch_update`

Apply multiple changes in a single operation.

| Parameter    | Type       | Required | Description                              |
|--------------|------------|----------|------------------------------------------|
| `file_path`  | string     | yes      | Path to the `.pptx` file                  |
| `changes`    | list[dict] | yes      | List of change objects (see below)       |
| `output_path`| string     | no       | Save to a different file                 |

Each change dict must include a `"type"` key:

```json
[
  {"type": "text_replace", "find": "DRAFT", "replace": "FINAL"},
  {"type": "table_update", "slide": 1, "data": [["Q1", "100"], ["Q2", "200"]]},
  {"type": "chart_update", "slide": 2, "categories": ["A", "B"], "series": [{"name": "Revenue", "values": [10, 20]}]},
  {"type": "image_replace", "slide": 0, "shape_name": "Logo", "image_path": "/path/to/logo.png"}
]
```

## Example workflow

A typical AI assistant interaction might look like:

1. **Analyze** the file to understand its structure
2. **Replace text** to update titles, dates, or placeholder values
3. **Update tables** with fresh data
4. **Update charts** to reflect new numbers
5. **Replace images** with updated logos or photos

All changes preserve the original template's formatting, fonts, colors, and layout.
