"""LLM-powered DCM market commentary generation for weekly update packs.

Generates professional investment banking-grade commentary by analysing
current-week data and optionally comparing against prior-week metrics.
"""

from __future__ import annotations

import json
import re
from typing import Any

import pandas as pd

# ---------------------------------------------------------------------------
# Column-classification heuristics
# ---------------------------------------------------------------------------

_DCM_KEYWORDS: dict[str, list[str]] = {
    "volume": ["volume", "issuance", "supply", "issued", "priced", "notional", "amount"],
    "spreads": ["spread", "oas", "z-spread", "g-spread", "swap", "bps", "basis"],
    "yields": ["yield", "yld", "coupon", "rate", "treasury", "tsy"],
    "flows": ["flow", "inflow", "outflow", "redemption", "subscription"],
    "deals": ["deal", "issuer", "borrower", "tranche", "maturity", "tenor"],
    "returns": ["return", "total return", "excess", "performance", "index"],
}


def _classify_columns(df: pd.DataFrame) -> dict[str, list[int]]:
    """Map DataFrame column indices to DCM data categories."""
    if df.empty:
        return {k: [] for k in _DCM_KEYWORDS}

    headers = [
        str(df.iloc[0, c]).lower() for c in range(len(df.columns))
    ]
    classified: dict[str, list[int]] = {k: [] for k in _DCM_KEYWORDS}

    for col_idx, header in enumerate(headers):
        for category, keywords in _DCM_KEYWORDS.items():
            if any(kw in header for kw in keywords):
                classified[category].append(col_idx)
                break

    return classified


def _extract_numeric_summary(
    df: pd.DataFrame, col_idx: int, header: str,
) -> dict[str, Any]:
    """Compute summary statistics for a single numeric column."""
    values: list[float] = []
    for r in range(1, len(df)):
        val = df.iloc[r, col_idx]
        try:
            if pd.notna(val):
                values.append(float(val))
        except (ValueError, TypeError):
            continue

    if not values:
        return {"header": header, "type": "empty"}

    return {
        "header": header,
        "count": len(values),
        "sum": round(sum(values), 2),
        "mean": round(sum(values) / len(values), 2),
        "min": round(min(values), 2),
        "max": round(max(values), 2),
        "latest": round(values[-1], 2),
    }


# ---------------------------------------------------------------------------
# Public helpers
# ---------------------------------------------------------------------------


def build_data_summary(data_sources: dict[str, pd.DataFrame]) -> dict:
    """Extract key metrics from uploaded data for LLM commentary generation.

    Scans DataFrames for DCM-relevant data: issuance volume, spread levels,
    yield movements, notable deals, and fund flows.

    Args:
        data_sources: Dict mapping source identifiers to DataFrames.

    Returns:
        Structured summary dict the LLM can use to write commentary.
    """
    summary: dict[str, Any] = {
        "sources": {},
        "raw_tables": {},
    }

    for source_name, df in data_sources.items():
        if df.empty:
            continue

        headers = [
            str(df.iloc[0, c]) if len(df) > 0 else f"Col{c}"
            for c in range(len(df.columns))
        ]

        source_info: dict[str, Any] = {
            "rows": len(df),
            "columns": len(df.columns),
            "headers": headers,
            "classified_columns": {
                k: v
                for k, v in _classify_columns(df).items()
                if v
            },
        }

        col_summaries = [
            _extract_numeric_summary(df, ci, headers[ci] if ci < len(headers) else f"Col{ci}")
            for ci in range(len(df.columns))
        ]
        source_info["column_summaries"] = [
            s for s in col_summaries if s.get("type") != "empty"
        ]

        preview_rows = min(len(df), 15)
        summary["raw_tables"][source_name] = (
            df.iloc[:preview_rows].to_string(index=False, header=False)
        )
        summary["sources"][source_name] = source_info

    return summary


def calculate_deltas(current: dict, prior: dict) -> dict:
    """Compute week-over-week changes between two data summaries.

    Compares matching sources and columns, producing human-readable deltas:
    spread tightening / widening (bps), volume change (%), yield movement.

    Args:
        current: ``build_data_summary()`` output for this week.
        prior:   ``build_data_summary()`` output for last week.

    Returns:
        Dict of deltas keyed by source name, then metric header.
    """
    deltas: dict[str, Any] = {}
    cur_sources = current.get("sources", {})
    pri_sources = prior.get("sources", {})

    for source_name in cur_sources:
        if source_name not in pri_sources:
            continue

        cur_sums = {
            s["header"]: s
            for s in cur_sources[source_name].get("column_summaries", [])
        }
        pri_sums = {
            s["header"]: s
            for s in pri_sources[source_name].get("column_summaries", [])
        }

        source_deltas: dict[str, Any] = {}
        for header in cur_sums:
            if header not in pri_sums:
                continue
            cur = cur_sums[header]
            pri = pri_sums[header]
            if "latest" not in cur or "latest" not in pri:
                continue

            diff = round(cur["latest"] - pri["latest"], 4)
            pct_change = (
                round((diff / pri["latest"]) * 100, 2)
                if pri["latest"] != 0
                else None
            )

            header_lower = header.lower()
            if any(kw in header_lower for kw in _DCM_KEYWORDS["spreads"]):
                direction = "wider" if diff > 0 else "tighter" if diff < 0 else "unchanged"
                formatted = f"{abs(diff):.0f}bps {direction}"
            elif any(kw in header_lower for kw in _DCM_KEYWORDS["yields"]):
                direction = "higher" if diff > 0 else "lower" if diff < 0 else "unchanged"
                formatted = f"{abs(diff):.2f}% {direction}"
            elif any(kw in header_lower for kw in _DCM_KEYWORDS["volume"]):
                sign = "+" if diff > 0 else ""
                formatted = f"{sign}{diff:,.0f}"
                if pct_change is not None:
                    formatted += f" ({sign}{pct_change:.1f}%)"
            else:
                sign = "+" if diff > 0 else ""
                formatted = f"{sign}{diff:,.2f}"
                if pct_change is not None:
                    formatted += f" ({sign}{pct_change:.1f}%)"

            source_deltas[header] = {
                "current": cur["latest"],
                "prior": pri["latest"],
                "change": diff,
                "pct_change": pct_change,
                "formatted": formatted,
            }

        if source_deltas:
            deltas[source_name] = source_deltas

    return deltas


# ---------------------------------------------------------------------------
# Commentary prompt
# ---------------------------------------------------------------------------

_COMMENTARY_SYSTEM_PROMPT = """\
You are a senior DCM (Debt Capital Markets) analyst at a bulge-bracket \
investment bank.  You write weekly market commentary for the bank's fixed \
income weekly update pack, distributed to institutional clients and internal \
stakeholders.

Your writing style is:
- Professional, concise, and data-driven
- Uses standard DCM terminology (OAS, bps, WoW, tighter/wider, etc.)
- Focuses on credit market dynamics: spreads, new issuance, fund flows, \
macro drivers
- References specific data points with precision
- Provides brief forward-looking context where appropriate

Example sentences in the expected style:
- "IG credit spreads tightened 5bps WoW to OAS +95bps, supported by \
strong technicals."
- "Primary market activity remained robust with $35B in new issuance \
across 42 tranches."
- "Fund flows turned positive with $2.1B of inflows into IG credit \
funds, reversing the prior week's outflows."
- "HY spreads compressed 12bps to +340bps as risk appetite improved \
following dovish Fed commentary."

You MUST return a JSON object mapping section placeholder names to \
commentary paragraphs.  Use these placeholder keys:

- "market_overview": 2-3 sentence high-level market summary
- "spread_commentary": Commentary on spread movements and credit dynamics
- "issuance_commentary": Commentary on primary market / new issuance activity
- "flow_commentary": Commentary on fund flows and technical positioning
- "outlook": 1-2 sentence forward-looking view

If data for a section is insufficient, still provide the key with a brief \
note that the section needs manual review.

Return ONLY valid JSON.  No markdown fencing.  No explanation outside the JSON.
"""


def _build_commentary_user_prompt(
    data_summary: dict,
    prior_week_summary: dict | None,
    deltas: dict | None,
    custom_instructions: str | None = None,
) -> str:
    parts: list[str] = ["# This Week's Data Summary\n"]

    for source_name, info in data_summary.get("sources", {}).items():
        parts.append(f"## {source_name}")
        parts.append(f"Headers: {info.get('headers', [])}")
        for cs in info.get("column_summaries", []):
            parts.append(
                f"  {cs['header']}: latest={cs.get('latest', 'N/A')}, "
                f"mean={cs.get('mean', 'N/A')}, "
                f"range=[{cs.get('min', 'N/A')}, {cs.get('max', 'N/A')}]"
            )
        parts.append("")

    raw_tables = data_summary.get("raw_tables", {})
    if raw_tables:
        parts.append("# Raw Data Preview\n")
        for name, text in raw_tables.items():
            parts.append(f"## {name}")
            parts.append(text)
            parts.append("")

    if deltas:
        parts.append("# Week-over-Week Changes\n")
        for source, metrics in deltas.items():
            parts.append(f"## {source}")
            for metric, info in metrics.items():
                parts.append(
                    f"  {metric}: {info['formatted']} "
                    f"(current: {info['current']}, prior: {info['prior']})"
                )
            parts.append("")

    if prior_week_summary:
        parts.append("# Prior Week Data Summary\n")
        for source_name, info in prior_week_summary.get("sources", {}).items():
            parts.append(f"## {source_name}")
            for cs in info.get("column_summaries", []):
                parts.append(f"  {cs['header']}: latest={cs.get('latest', 'N/A')}")
            parts.append("")

    if custom_instructions:
        parts.append(f"# Additional Instructions\n{custom_instructions}\n")

    parts.append(
        "Generate the commentary JSON now.  "
        "Reference the specific data points provided above."
    )
    return "\n".join(parts)


# ---------------------------------------------------------------------------
# JSON extraction
# ---------------------------------------------------------------------------

def _extract_json_from_text(text: str) -> dict | None:
    text = text.strip()
    try:
        return json.loads(text)
    except (json.JSONDecodeError, ValueError):
        pass

    for m in re.finditer(r"```(?:json)?\s*\n(.*?)\n\s*```", text, re.DOTALL):
        try:
            return json.loads(m.group(1).strip())
        except (json.JSONDecodeError, ValueError):
            continue

    start = text.find("{")
    if start != -1:
        depth = 0
        for i in range(start, len(text)):
            if text[i] == "{":
                depth += 1
            elif text[i] == "}":
                depth -= 1
                if depth == 0:
                    try:
                        return json.loads(text[start : i + 1])
                    except (json.JSONDecodeError, ValueError):
                        break
    return None


# ---------------------------------------------------------------------------
# Provider callers
# ---------------------------------------------------------------------------

def _call_openai_commentary(
    system: str, user_msg: str, api_key: str, model: str,
) -> dict[str, str]:
    from openai import OpenAI

    client = OpenAI(api_key=api_key)
    response = client.chat.completions.create(
        model=model,
        messages=[
            {"role": "system", "content": system},
            {"role": "user", "content": user_msg},
        ],
        temperature=0.3,
        response_format={"type": "json_object"},
    )
    text = response.choices[0].message.content or "{}"
    result = _extract_json_from_text(text)
    return result if isinstance(result, dict) else {}


def _call_anthropic_commentary(
    system: str, user_msg: str, api_key: str, model: str,
) -> dict[str, str]:
    import anthropic

    client = anthropic.Anthropic(api_key=api_key)
    response = client.messages.create(
        model=model,
        max_tokens=4096,
        system=system,
        messages=[{"role": "user", "content": user_msg}],
    )
    text = ""
    for block in response.content:
        if hasattr(block, "text"):
            text += block.text
    result = _extract_json_from_text(text)
    return result if isinstance(result, dict) else {}


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def generate_commentary(
    data_summary: dict,
    prior_week_summary: dict | None,
    api_key: str,
    provider: str = "openai",
    model: str = "gpt-4o",
    custom_instructions: str | None = None,
) -> dict[str, str]:
    """Generate DCM market commentary using an LLM.

    Args:
        data_summary: Output of ``build_data_summary()`` for this week.
        prior_week_summary: Output of ``build_data_summary()`` for last week,
            or ``None`` if delta comparison is not needed.
        api_key: API key for the selected provider.
        provider: ``"openai"`` or ``"anthropic"``.
        model: Model identifier (e.g. ``"gpt-4o"``).
        custom_instructions: Optional additional guidance for the LLM
            (e.g. "Focus on the tightening in utilities spreads").

    Returns:
        Dict mapping placeholder names (e.g. ``"market_overview"``) to
        generated commentary paragraphs.
    """
    if not api_key:
        raise ValueError("An API key is required for commentary generation.")

    deltas = None
    if prior_week_summary:
        deltas = calculate_deltas(data_summary, prior_week_summary)

    user_msg = _build_commentary_user_prompt(
        data_summary, prior_week_summary, deltas, custom_instructions,
    )

    provider = provider.lower().strip()
    if provider == "openai":
        return _call_openai_commentary(
            _COMMENTARY_SYSTEM_PROMPT, user_msg, api_key, model,
        )
    if provider == "anthropic":
        return _call_anthropic_commentary(
            _COMMENTARY_SYSTEM_PROMPT, user_msg, api_key, model,
        )

    raise ValueError(
        f"Unsupported provider: {provider!r}. Use 'openai' or 'anthropic'."
    )
