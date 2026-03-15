"""Orchestration module for the full data + AI commentary pipeline.

Combines config-driven data mapping with LLM-generated market commentary
to produce complete, ready-to-send weekly market update PowerPoint packs.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

import pandas as pd

from .analyzer import analyze
from .commentary import build_data_summary, generate_commentary
from .mapper import MappingConfig, resolve_mappings
from .updater import apply_changes


@dataclass
class PipelineReport:
    """Summary of what the pipeline did."""

    changes_applied: int = 0
    commentary_generated: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    data_sources_used: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "changes_applied": self.changes_applied,
            "commentary_generated": list(self.commentary_generated),
            "warnings": list(self.warnings),
            "data_sources_used": list(self.data_sources_used),
        }


def run_pipeline(
    template_bytes: bytes,
    config: MappingConfig,
    data_sources: dict[str, pd.DataFrame],
    api_key: str | None = None,
    provider: str | None = None,
    model: str | None = None,
    prior_data_sources: dict[str, pd.DataFrame] | None = None,
    custom_instructions: str | None = None,
) -> tuple[bytes, PipelineReport]:
    """Run the full data-refresh + commentary pipeline.

    Steps:
      1. ``resolve_mappings()`` to produce data-driven changes.
      2. If an API key is provided, generate market commentary and add
         ``text_replace`` changes for each commentary placeholder.
      3. ``apply_changes()`` with the combined change list.

    Args:
        template_bytes: Raw bytes of the ``.pptx`` template.
        config: Mapping configuration linking shapes to data coordinates.
        data_sources: This week's data as ``{name: DataFrame}`` dict.
        api_key: LLM API key (omit to skip commentary generation).
        provider: ``"openai"`` or ``"anthropic"``.
        model: Model identifier.
        prior_data_sources: Last week's data for delta comparison.
        custom_instructions: Extra guidance for the commentary LLM.

    Returns:
        ``(updated_pptx_bytes, PipelineReport)``
    """
    report = PipelineReport(data_sources_used=list(data_sources.keys()))

    # Step 1 — resolve data-driven changes
    structure = analyze(template_bytes)
    data_changes = resolve_mappings(
        config, data_sources, template_structure=structure,
    )

    if not data_changes:
        report.warnings.append(
            "No data-driven changes resolved from the mapping config."
        )

    all_changes: list[dict[str, Any]] = list(data_changes)

    # Step 2 — generate AI commentary (optional)
    if api_key and provider and model:
        try:
            current_summary = build_data_summary(data_sources)
            prior_summary = (
                build_data_summary(prior_data_sources)
                if prior_data_sources
                else None
            )

            commentary = generate_commentary(
                data_summary=current_summary,
                prior_week_summary=prior_summary,
                api_key=api_key,
                provider=provider,
                model=model,
                custom_instructions=custom_instructions,
            )

            for placeholder, text in commentary.items():
                all_changes.append({
                    "type": "text_replace",
                    "find": f"{{{{{placeholder}}}}}",
                    "replace": str(text),
                })
                report.commentary_generated.append(placeholder)
        except Exception as exc:
            report.warnings.append(f"Commentary generation failed: {exc}")

    # Step 3 — apply all changes
    if all_changes:
        result_bytes = apply_changes(template_bytes, all_changes)
        report.changes_applied = len(all_changes)
    else:
        result_bytes = template_bytes
        report.warnings.append("No changes to apply.")

    return result_bytes, report
