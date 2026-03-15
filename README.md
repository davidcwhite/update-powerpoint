# PowerPoint Template Updater

A Streamlit app that lets you upload a PowerPoint template, edit its content in-place (text, tables, charts, images), and download a perfectly formatted updated version — with all original styling preserved.

## Quick Start

```bash
pip install -r requirements.txt
streamlit run app.py
```

The app opens in your browser. From there:

1. **Upload** a `.pptx` template
2. **Edit** — the app breaks the file down slide-by-slide with editable fields for every text box, table, chart, and image
3. **Download** — click **Generate** and grab the updated `.pptx`

## What Gets Preserved

All formatting from the original template is kept intact:

- Font family, size, bold, italic, color
- Paragraph alignment and indentation
- Table cell styles and borders
- Chart type, colors, and layout
- Image position and dimensions
- Slide layouts, masters, and themes

## Supported Content Types

| Type | How It Works |
|------|-------------|
| **Text** (placeholders, text boxes) | Inline text input / text area pre-filled with current content |
| **Tables** | Editable data grid — click any cell to change it |
| **Charts** | Edit categories and series values as comma-separated lists |
| **Images** | Upload a replacement image (PNG, JPG, etc.) |
| **Grouped shapes** | Recursively expanded so nested text/images are editable |

## Project Structure

```
pptx_utils/
  analyzer.py   — reads a .pptx and extracts its full structure
  updater.py    — applies changes while preserving formatting
app.py          — Streamlit UI
requirements.txt
```

## How the Updater Preserves Formatting

The key technical detail: PowerPoint stores character formatting on individual *runs* inside paragraphs. The updater works at the run level:

- **Single-run match** — text is replaced in-place; font properties are automatically preserved.
- **Cross-run match** — the replacement goes into the first participating run (keeping its font), and consumed portions of subsequent runs are cleared.
- **Table cells** — same run-level logic applied per cell.
- **Charts** — `Chart.replace_data()` swaps the data while keeping chart type and visual styling.
- **Images** — the old shape is removed and a new picture is inserted at the exact same position and size.

## Requirements

- Python 3.9+
- `python-pptx >= 1.0.0`
- `streamlit >= 1.30.0`
- `pandas >= 2.0.0`
