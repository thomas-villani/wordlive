"""Consistency rules — direct formatting that drifted from the applied style.

The reframing from `spec-linter.md` §2: a "consistency" defect is almost always a
**direct override that deviates from the paragraph's own style** (a `Heading 1`
at 15pt, a body run in a different face). `anchor.format_info()` already reports
this per field (`override: true` with the style baseline alongside), so these
rules are a thin walk over that probe.

The default **targeted, idempotent** fix writes the *style's* value back as a
direct property (`format_run(size=style_size)` / `format_paragraph(...)`): re-running
writes the same value, so a second `regularize` is a no-op (the idempotency
contract), and it never disturbs other intentional formatting in the paragraph.
The aggressive `Font.Reset()` strip-to-style is deferred (a profile flag).

Note: point values come from `format_info()`, which rounds to 0.01pt, so a fix
may write e.g. `12.0` where the style's true value is `11.995` — a ≤0.01pt snap.
It stays idempotent (the read rounds the same way) and is below any visible
threshold; carrying the unrounded baseline would mean widening the `format_info`
contract, which isn't worth it for a sub-hundredth-point difference.

This module is imported by `_linting` for its side effect of registering the
rules; it must not be imported before `_linting` finishes defining `Rule` /
`Finding` / `_register_rule` (it is imported at the bottom of that module).
"""

from __future__ import annotations

from collections.abc import Iterator
from typing import TYPE_CHECKING, Any

from ._linting import (
    Finding,
    Rule,
    Span,
    _emphasized_like_heading,
    _in_table,
    _overlaps,
    _paragraph_rows,
    _register_rule,
    _row_format_info,
    _table_spans,
)

if TYPE_CHECKING:
    from ._document import Document
    from ._lint_profile import Profile

# Which format_info font field maps to which `format_run` op keyword (the read
# mirror and the write verb diverge only on `name` -> `font`).
_FONT_FIX_KEY = {"name": "font", "size": "size", "bold": "bold"}


def _in_span(span: Span | None, row: dict[str, Any]) -> bool:
    """Whether a paragraphs.list() row overlaps the audit span — the row-keyed
    view of the one `_overlaps` interval test (kept unified, not duplicated)."""
    return _overlaps(span, int(row["start"]), int(row["end"]))


def _font_finding(
    rule_id: str, anchor_id: str, field: str, info: dict[str, Any], label: str
) -> Finding | None:
    """A finding for one direct font override, with a targeted style-value fix.

    Returns `None` when the field isn't a genuine, fixable override (not flagged,
    a mixed run, or the style itself has no concrete baseline)."""
    cell = info["font"][field]
    if not cell["override"] or cell["value"] is None:
        return None
    style_val = cell["style"]
    if style_val is None:
        return None
    return Finding(
        rule=rule_id,
        kind="consistency",
        severity="info",
        anchor_id=anchor_id,
        message=(
            f"{label} font {field} is {cell['value']!r} but its style "
            f"({info['style']!r}) specifies {style_val!r}."
        ),
        fixable=True,
        fix={"op": "format_run", "anchor_id": anchor_id, _FONT_FIX_KEY[field]: style_val},
        observed=f"{field}={cell['value']!r}",
        expected=f"{field}={style_val!r}",
    )


def _spacing_finding(
    anchor_id: str, field: str, info: dict[str, Any], label: str
) -> Finding | None:
    cell = info["paragraph"][field]
    if not cell["override"] or cell["value"] is None:
        return None
    style_val = cell["style"]
    if style_val is None:
        return None
    return Finding(
        rule="heading-spacing-consistent",
        kind="consistency",
        severity="info",
        anchor_id=anchor_id,
        message=(
            f"{label} {field} is {cell['value']}pt but its style "
            f"({info['style']!r}) specifies {style_val}pt."
        ),
        fixable=True,
        fix={"op": "format_paragraph", "anchor_id": anchor_id, field: style_val},
        observed=f"{field}={cell['value']}",
        expected=f"{field}={style_val}",
    )


def _check_heading_font_consistent(
    doc: Document, span: Span | None, profile: Profile
) -> Iterator[Finding]:
    for row in _paragraph_rows(doc):
        if not row["is_heading"] or not _in_span(span, row):
            continue
        if row.get("in_frame"):
            continue  # a drop cap's framed letter departs from its style by design
        info = _row_format_info(doc, row)
        for field in ("name", "size", "bold"):
            finding = _font_finding(
                "heading-font-consistent", row["anchor_id"], field, info, "Heading"
            )
            if finding is not None:
                yield finding


def _check_heading_spacing_consistent(
    doc: Document, span: Span | None, profile: Profile
) -> Iterator[Finding]:
    for row in _paragraph_rows(doc):
        if not row["is_heading"] or not _in_span(span, row):
            continue
        if row.get("in_frame"):
            continue  # a drop cap's frame carries its own spacing
        info = _row_format_info(doc, row)
        for field in ("space_before", "space_after"):
            finding = _spacing_finding(row["anchor_id"], field, info, "Heading")
            if finding is not None:
                yield finding


def _check_body_font_consistent(
    doc: Document, span: Span | None, profile: Profile
) -> Iterator[Finding]:
    """A body paragraph whose font drifts from its applied style — face, size, or weight.

    Audits the same three fields as `heading-font-consistent`, with one carve-out.
    A *short, emphasized, non-sentence* paragraph is what `manual-heading-formatting`
    flags as a heading someone bolded instead of styling; fixing its `size`/`bold`
    back to the `Normal` baseline would strip exactly the emphasis that rule points
    at, and the paragraph would then stop tripping it. So those two fields are
    skipped there (see `_emphasized_like_heading`) and only `name` is audited — the
    font face is never a heading signal.

    Table cells are skipped. A cell's font is the table's business — a table style
    sets it and `table-style-consistent` polices that — so auditing cells here buries
    the real prose findings under one finding per cell (a wide table yields hundreds),
    and it matches how the policy rules already define "body prose". Cells are the
    expensive ones too: every cell is a paragraph, so this is what kept a lint on a
    large table slow even once the walk itself was linear."""
    tables = _table_spans(doc)
    for row in _paragraph_rows(doc):
        if row["is_heading"] or _in_table(row, tables) or not _in_span(span, row):
            continue
        if row.get("is_equation") or row.get("in_frame"):
            continue  # math is set in the math font; a drop cap is oversized by design
        info = _row_format_info(doc, row)
        fields = ("name",) if _emphasized_like_heading(row, info) else ("name", "size", "bold")
        for field in fields:
            finding = _font_finding(
                "body-font-consistent", row["anchor_id"], field, info, "Body paragraph"
            )
            if finding is not None:
                yield finding


def _check_mixed_run_format(
    doc: Document, span: Span | None, profile: Profile
) -> Iterator[Finding]:
    """A heading whose font varies across runs (a `wdUndefined` field). Headings
    are normally a uniform run, so a mixed one is often an accidental stray
    override — but pinpointing the outlier run needs a run-walk, so this is
    **report-only** (no fix)."""
    for row in _paragraph_rows(doc):
        if not row["is_heading"] or not _in_span(span, row):
            continue
        mixed = _row_format_info(doc, row)["font"]["mixed"]
        if mixed:
            yield Finding(
                rule="mixed-run-format",
                kind="consistency",
                severity="info",
                anchor_id=row["anchor_id"],
                message=(
                    f"Heading has mixed character formatting across its runs "
                    f"({', '.join(mixed)}); expected a uniform heading."
                ),
                fixable=False,
                observed=f"mixed={mixed}",
            )


for _rule in (
    Rule(
        id="heading-font-consistent",
        kind="consistency",
        severity="info",
        tags=("headings", "fonts"),
        check=_check_heading_font_consistent,
    ),
    Rule(
        id="heading-spacing-consistent",
        kind="consistency",
        severity="info",
        tags=("headings", "spacing"),
        check=_check_heading_spacing_consistent,
    ),
    Rule(
        id="body-font-consistent",
        kind="consistency",
        severity="info",
        tags=("fonts",),
        check=_check_body_font_consistent,
    ),
    Rule(
        id="mixed-run-format",
        kind="consistency",
        severity="info",
        tags=("headings", "fonts"),
        check=_check_mixed_run_format,
    ),
):
    _register_rule(_rule)
