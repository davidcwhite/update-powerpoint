"""LLM integration for AI-assisted PowerPoint template editing.

Provides ``generate_changes`` which accepts a natural-language instruction and
the analysed template structure, calls an LLM (OpenAI or Anthropic), and
returns a list of change dicts ready for ``updater.apply_changes``.
"""

from __future__ import annotations

import json
import re
from typing import Any


# ---------------------------------------------------------------------------
# System prompt builder
# ---------------------------------------------------------------------------

def build_system_prompt(structure: dict) -> str:
    """Create a system prompt describing the template so the LLM knows what
    can be changed and how to reference every slide / shape / content element.
    """
    parts: list[str] = [
        "You are an expert assistant that helps investment banking "
        "professionals modify PowerPoint presentation templates. You analyse "
        "the user's request and produce a precise list of structured JSON "
        "change operations that will be applied programmatically.",
        "",
        "# Current Template Structure",
        "",
        f"Presentation: {structure['slide_count']} slide(s), "
        f"{structure['slide_width']}\" \u00d7 {structure['slide_height']}\"",
        "",
    ]

    for slide in structure["slides"]:
        parts.append(
            f"## Slide {slide['index']} "
            f"(layout: \"{slide['layout_name']}\")"
        )
        parts.append("")
        if not slide["shapes"]:
            parts.append("_(empty slide \u2014 no editable shapes)_")
            parts.append("")
            continue
        for shape in slide["shapes"]:
            _describe_shape(shape, parts, indent=0)
        parts.append("")

    parts.extend([
        "# Supported Change Operations",
        "",
        "You MUST return changes using ONLY these three types.",
        "",
        "## text_replace",
        "Replace an exact substring inside a text shape or placeholder.",
        "```json",
        "{",
        '  "type": "text_replace",',
        '  "slide": 0,              // 0-based index (omit to search ALL slides)',
        '  "shape_name": "Title 1", // omit to search ALL shapes',
        '  "find": "exact old text",',
        '  "replace": "new text"',
        "}",
        "```",
        "- `find` must be a VERBATIM, case-sensitive substring of the current text.",
        "- To change text on every slide, omit `slide` and `shape_name`.",
        "",
        "## table_update",
        "Replace the full contents of a table.",
        "```json",
        "{",
        '  "type": "table_update",',
        '  "slide": 1,',
        '  "table_index": 0,',
        '  "data": [["Header A", "Header B"], ["Cell 1", "Cell 2"]]',
        "}",
        "```",
        "- `data` must contain ALL rows and ALL columns.",
        "",
        "## chart_update",
        "Replace categories and series data for a chart.",
        "```json",
        "{",
        '  "type": "chart_update",',
        '  "slide": 2,',
        '  "chart_index": 0,',
        '  "categories": ["Q1", "Q2", "Q3"],',
        '  "series": [',
        '    {"name": "Revenue", "values": [1.5, 2.0, 2.4]},',
        '    {"name": "Cost",    "values": [1.0, 1.1, 1.3]}',
        "  ]",
        "}",
        "```",
        "",
        "# Rules",
        "",
        "1. `find` strings must EXACTLY match text that currently exists. "
        "Copy them character-for-character from the structure above.",
        "2. Slide indices are 0-based (Slide 0 = first slide).",
        "3. You MAY return multiple changes in one response.",
        "4. If the request cannot be fulfilled (e.g. references content that "
        "does not exist), explain why and return an empty changes list.",
        "5. When the user supplies data (CSV, table, numbers), map it "
        "accurately to the correct table or chart.",
        "6. Prefer the most targeted change possible: include `slide` and "
        "`shape_name` when you know the exact location.",
    ])

    return "\n".join(parts)


def _describe_shape(shape: dict, lines: list[str], indent: int) -> None:
    """Append a human-readable description of *shape* to *lines*."""
    prefix = "  " * indent
    name = shape.get("name", "unnamed")
    stype = shape.get("type", "other")

    if stype in ("placeholder", "text_box"):
        text = shape.get("text", "")
        preview = (text[:150] + "\u2026") if len(text) > 150 else text
        preview = preview.replace("\n", "\\n")
        lines.append(f'{prefix}- **{name}** ({stype}): `"{preview}"`')

    elif stype == "table":
        tbl = shape.get("table", {})
        lines.append(
            f"{prefix}- **{name}** (table, "
            f"{tbl.get('rows', '?')} rows \u00d7 {tbl.get('cols', '?')} cols):"
        )
        for ri, row in enumerate(tbl.get("data", [])[:8]):
            lines.append(f"{prefix}    Row {ri}: {row}")
        total = len(tbl.get("data", []))
        if total > 8:
            lines.append(f"{prefix}    \u2026 ({total - 8} more rows)")

    elif stype == "chart":
        ch = shape.get("chart", {})
        lines.append(
            f"{prefix}- **{name}** "
            f"(chart, type: {ch.get('chart_type', 'unknown')}):"
        )
        cats = ch.get("categories", [])
        if cats:
            lines.append(f"{prefix}    Categories: {cats}")
        for s in ch.get("series", []):
            sname = s.get("name", "unnamed")
            lines.append(
                f"{prefix}    Series \"{sname}\": {s.get('values', [])}"
            )

    elif stype == "picture":
        lines.append(
            f"{prefix}- **{name}** "
            f"(image: {shape.get('image_name', 'embedded')})"
        )

    elif stype == "group":
        lines.append(f"{prefix}- **{name}** (group):")
        for child in shape.get("children", []):
            _describe_shape(child, lines, indent + 1)

    else:
        lines.append(f"{prefix}- **{name}** ({stype})")


# ---------------------------------------------------------------------------
# JSON extraction helpers
# ---------------------------------------------------------------------------

def _extract_json(text: str) -> dict | list | None:
    """Best-effort extraction of a JSON object or array from *text*."""
    text = text.strip()
    for candidate in _json_candidates(text):
        try:
            return json.loads(candidate)
        except (json.JSONDecodeError, ValueError):
            continue
    return None


def _json_candidates(text: str):
    """Yield plausible JSON substrings from *text*."""
    yield text

    for m in re.finditer(r"```(?:json)?\s*\n(.*?)\n\s*```", text, re.DOTALL):
        yield m.group(1).strip()

    for opener, closer in [("{", "}"), ("[", "]")]:
        start = text.find(opener)
        if start == -1:
            continue
        depth = 0
        for i in range(start, len(text)):
            if text[i] == opener:
                depth += 1
            elif text[i] == closer:
                depth -= 1
                if depth == 0:
                    yield text[start : i + 1]
                    break


# ---------------------------------------------------------------------------
# Tool / function-call definitions (shared schema, provider-specific wrapper)
# ---------------------------------------------------------------------------

_CHANGES_PARAMS: dict[str, Any] = {
    "type": "object",
    "properties": {
        "explanation": {
            "type": "string",
            "description": (
                "A clear, concise explanation of the changes, "
                "written for the end-user."
            ),
        },
        "changes": {
            "type": "array",
            "description": "Ordered list of change operations.",
            "items": {
                "type": "object",
                "properties": {
                    "type": {
                        "type": "string",
                        "enum": ["text_replace", "table_update", "chart_update"],
                    },
                    "slide": {"type": "integer"},
                    "shape_name": {"type": "string"},
                    "find": {"type": "string"},
                    "replace": {"type": "string"},
                    "table_index": {"type": "integer"},
                    "data": {
                        "type": "array",
                        "items": {
                            "type": "array",
                            "items": {"type": "string"},
                        },
                    },
                    "chart_index": {"type": "integer"},
                    "categories": {
                        "type": "array",
                        "items": {"type": "string"},
                    },
                    "series": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": {"type": "string"},
                                "values": {
                                    "type": "array",
                                    "items": {"type": "number"},
                                },
                            },
                            "required": ["name", "values"],
                        },
                    },
                },
                "required": ["type"],
            },
        },
    },
    "required": ["explanation", "changes"],
}

_OPENAI_TOOL: dict[str, Any] = {
    "type": "function",
    "function": {
        "name": "apply_template_changes",
        "description": (
            "Return structured change operations together with a "
            "human-readable explanation."
        ),
        "parameters": _CHANGES_PARAMS,
    },
}

_ANTHROPIC_TOOL: dict[str, Any] = {
    "name": "apply_template_changes",
    "description": (
        "Return structured change operations together with a "
        "human-readable explanation."
    ),
    "input_schema": _CHANGES_PARAMS,
}


# ---------------------------------------------------------------------------
# Provider callers
# ---------------------------------------------------------------------------

def _call_openai(
    system: str, messages: list[dict], api_key: str, model: str,
) -> tuple[list[dict], str]:
    from openai import OpenAI

    client = OpenAI(api_key=api_key)
    response = client.chat.completions.create(
        model=model,
        messages=[{"role": "system", "content": system}] + messages,
        tools=[_OPENAI_TOOL],
        tool_choice={
            "type": "function",
            "function": {"name": "apply_template_changes"},
        },
        temperature=0.1,
    )

    choice = response.choices[0].message

    if choice.tool_calls:
        args = json.loads(choice.tool_calls[0].function.arguments)
        return args.get("changes", []), args.get("explanation", "")

    if choice.content:
        parsed = _extract_json(choice.content)
        if isinstance(parsed, dict):
            return parsed.get("changes", []), parsed.get(
                "explanation", choice.content
            )
        if isinstance(parsed, list):
            return parsed, choice.content

    return [], (
        "I couldn't determine what changes to make. "
        "Please try rephrasing your request."
    )


def _call_anthropic(
    system: str, messages: list[dict], api_key: str, model: str,
) -> tuple[list[dict], str]:
    import anthropic

    client = anthropic.Anthropic(api_key=api_key)
    response = client.messages.create(
        model=model,
        max_tokens=4096,
        system=system,
        messages=messages,
        tools=[_ANTHROPIC_TOOL],
        tool_choice={"type": "tool", "name": "apply_template_changes"},
    )

    explanation = ""
    changes: list[dict] = []

    for block in response.content:
        if block.type == "text":
            explanation = block.text
        elif (
            block.type == "tool_use"
            and block.name == "apply_template_changes"
        ):
            payload = block.input
            changes = payload.get("changes", [])
            if not explanation:
                explanation = payload.get("explanation", "")

    if not explanation and not changes:
        full = " ".join(
            b.text
            for b in response.content
            if hasattr(b, "text") and b.text
        )
        parsed = _extract_json(full)
        if isinstance(parsed, dict):
            return parsed.get("changes", []), parsed.get("explanation", full)
        if isinstance(parsed, list):
            return parsed, full
        return [], full or (
            "I couldn't determine what changes to make. "
            "Please try rephrasing your request."
        )

    return changes, explanation


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def generate_changes(
    structure: dict,
    user_message: str,
    conversation_history: list[dict[str, str]],
    api_key: str,
    provider: str = "openai",
    model: str = "gpt-4o",
    attached_data: str | None = None,
) -> tuple[list[dict], str]:
    """Generate template changes from a natural-language request.

    Args:
        structure: Output of ``analyzer.analyze()``.
        user_message: The user's latest instruction.
        conversation_history: Prior ``{"role": …, "content": …}`` dicts.
        api_key: API key for the selected provider.
        provider: ``"openai"`` or ``"anthropic"``.
        model: Model identifier (e.g. ``"gpt-4o"``).
        attached_data: Optional CSV / text data the user pasted or uploaded.

    Returns:
        ``(changes, explanation)`` where *changes* is a list compatible with
        ``updater.apply_changes`` and *explanation* is user-facing text.
    """
    if not api_key:
        raise ValueError("An API key is required. Set one in the sidebar.")

    system = build_system_prompt(structure)

    messages: list[dict[str, str]] = [
        {"role": m["role"], "content": m["content"]}
        for m in conversation_history
    ]

    content = user_message
    if attached_data:
        content += "\n\n--- Attached Data ---\n" + attached_data

    messages.append({"role": "user", "content": content})

    provider = provider.lower().strip()
    if provider == "openai":
        return _call_openai(system, messages, api_key, model)
    if provider == "anthropic":
        return _call_anthropic(system, messages, api_key, model)

    raise ValueError(
        f"Unsupported provider: {provider!r}. Use 'openai' or 'anthropic'."
    )
