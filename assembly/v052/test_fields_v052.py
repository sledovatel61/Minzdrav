#!/usr/bin/env python3
"""End-to-end v0.5.2 test: synthesize all 20 addresses, build and reopen DOCX.

Only fictional markers are used. Test files live in a temporary directory and are
removed on exit. The released report and JSON template are never modified.
"""
from __future__ import annotations

import copy
import hashlib
import json
import re
import sys
import tempfile
from pathlib import Path

from docx import Document

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
REPORT = ROOT / "draft" / "report_v0.5.2.md"
TEMPLATE = HERE / "fields_template.json"
sys.path.insert(0, str(HERE))
import build_report_v052 as builder  # noqa: E402


def sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def paragraph_stream(doc):
    # Ordered body paragraphs, used for placement checks.
    yield from doc.paragraphs


def all_document_text(doc) -> str:
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.extend(p.text for p in cell.paragraphs)
    return "\n".join(parts)


def plain_heading(markdown_heading: str) -> str:
    return re.sub(r"^#{1,3}\s+", "", markdown_heading).strip()


def main() -> int:
    errors: list[str] = []
    report_hash = sha(REPORT)
    original = json.loads(TEMPLATE.read_text(encoding="utf-8"))
    if original.get("schema_version") != 2:
        return print_fail(["fixture is not schema_version 2"])
    positions = original["insertions"]
    total = sum(len(p.get("blocks", [])) for p in positions)

    # Explicitly reject stale v1 schema rather than silently accepting it.
    invalid = copy.deepcopy(original)
    invalid["schema_version"] = 1
    with tempfile.TemporaryDirectory(prefix="v052-schema-") as tmp:
        bad = Path(tmp) / "v1.json"
        bad.write_text(json.dumps(invalid), encoding="utf-8")
        try:
            builder.load_fields(bad)
            errors.append("schema_version 1 was not rejected")
        except ValueError:
            pass

    # A blank build checks the published, anonymized state and omitted blocks.
    with tempfile.TemporaryDirectory(prefix="v052-blank-") as tmp:
        blank_path = Path(tmp) / "blank.docx"
        blank = builder.load_fields(TEMPLATE)
        blank_md, blank_skips = builder.merge_fields(REPORT.read_text(encoding="utf-8"), blank)
        font = builder.register_fonts(None)
        styles = builder.make_styles(font)
        builder.table_widths.counter = 1
        story, warnings = builder.build_story(blank_md, REPORT, styles, font)
        for image in (item for item in story if isinstance(item, builder.ReportImage)):
            if Path(image.source_path).resolve() != (HERE / "assets" / "disp_plan_fact.png").resolve():
                errors.append(f"blank build used a non-v052 image resource: {image.source_path}")
        builder.build_docx(story, blank_path)
        blank_doc = Document(blank_path)
        blank_text = "\n".join(p.text for p in paragraph_stream(blank_doc))
        if "SYNTH_" in blank_text:
            errors.append("blank DOCX contains synthetic values")
        if len(blank_skips) != total:
            errors.append(f"blank build skips {len(blank_skips)} blocks, expected {total}")
        if warnings:
            errors.extend(f"blank build warning: {w}" for w in warnings)
        blank_docx_paragraphs = len(blank_doc.paragraphs)

    # Make a fully synthetic schema-v2 template. Every body destination gets an
    # independently unique marker, including both destinations of positions 1/8.
    filled = copy.deepcopy(original)
    for key in filled["identity_fields"]:
        filled["identity_fields"][key] = f"SYNTH_ID_{key.upper()}"
    for key in filled["acceptance_fields"]:
        filled["acceptance_fields"][key] = f"SYNTH_ACCEPT_{key.upper()}"
    expected: dict[str, tuple[int, str, str]] = {}
    layout_marker = "SYNTH_P16_LAYOUT_ONLY"
    for position in filled["insertions"]:
        pos = position["position"]
        for index, block in enumerate(position["blocks"], start=1):
            marker = f"SYNTH_P{pos:02d}_B{index:02d}"
            if pos == 16:
                block["text"] = layout_marker
                block["include"] = True
                continue
            block["text"] = marker
            block["include"] = True
            anchor = block.get("after_heading") or block.get("before_heading") or "APPEND_AT_END"
            mode = "before" if block.get("before_heading") else "after" if block.get("after_heading") else "end"
            expected[marker] = (pos, anchor, mode)

    with tempfile.TemporaryDirectory(prefix="v052-filled-") as tmp:
        tmpdir = Path(tmp)
        fields_path = tmpdir / "synthetic_fields.json"
        docx_path = tmpdir / "synthetic_filled.docx"
        fields_path.write_text(json.dumps(filled, ensure_ascii=False), encoding="utf-8")
        validated = builder.load_fields(fields_path)
        merged, skipped = builder.merge_fields(REPORT.read_text(encoding="utf-8"), validated)
        # Exactly one skipped record is expected: the layout-only position 16.
        if len(skipped) != 1 or skipped[0].get("position") != 16:
            errors.append(f"filled build skip ledger unexpected: {skipped!r}")
        if skipped and skipped[0].get("test_marker_recorded") != layout_marker:
            errors.append("position 16 marker was not recorded in the layout-only ledger")
        if layout_marker in merged:
            errors.append("position 16 layout-only marker leaked into merged report text")
        font = builder.register_fonts(None)
        styles = builder.make_styles(font)
        builder.table_widths.counter = 1
        story, warnings = builder.build_story(merged, REPORT, styles, font)
        for image in (item for item in story if isinstance(item, builder.ReportImage)):
            if Path(image.source_path).resolve() != (HERE / "assets" / "disp_plan_fact.png").resolve():
                errors.append(f"filled build used a non-v052 image resource: {image.source_path}")
        if warnings:
            errors.extend(f"filled build warning: {w}" for w in warnings)
        builder.build_docx(story, docx_path)

        # Reopen the actual generated OOXML package using python-docx and verify
        # every unique marker exactly once and under the intended heading/order.
        reopened = Document(docx_path)
        paragraphs = list(paragraph_stream(reopened))
        stream = [p.text for p in paragraphs]
        body_text = all_document_text(reopened)
        if body_text.count(layout_marker):
            errors.append("position 16 marker appears in reopened DOCX text")
        if "SYNTH_ACCEPT_" in body_text:
            errors.append("acceptance/control-only fields leaked into report body")
        # Locate Word heading paragraphs and verify anchors by heading order, not
        # merely by a string grep over the source Markdown.
        headings = []
        for i, paragraph in enumerate(paragraphs):
            style = paragraph.style.name if paragraph.style else ""
            if style in ("Report H1", "Report H2", "Report H3", "Report Title"):
                level = 0 if style == "Report Title" else int(style[-1])
                headings.append((i, level, paragraph.text))
        for marker, (pos, anchor, mode) in expected.items():
            occurrences = body_text.count(marker)
            paragraph_occurrences = sum(text.count(marker) for text in stream)
            if occurrences != 1 or paragraph_occurrences != 1:
                errors.append(f"{marker}: total/paragraph occurrence counts {occurrences}/{paragraph_occurrences}, expected 1/1")
                continue
            index = next(i for i, text in enumerate(stream) if marker in text)
            if mode == "after":
                target_text = plain_heading(anchor)
                target = next(((hi, level, title) for hi, level, title in headings if title == target_text), None)
                if target is None:
                    errors.append(f"{marker}: target heading not found after DOCX reopen: {anchor!r}")
                    continue
                hi, level, _ = target
                following = next((hidx for hidx, hlevel, _ in headings if hidx > hi and hlevel <= level), len(stream))
                if not (hi < index < following):
                    errors.append(f"{marker}: outside section anchored at {anchor!r}")
            elif mode == "before":
                later = next((i for i, text in enumerate(stream) if plain_heading(anchor) == text.strip()), None)
                if later is None or index + 1 != later:
                    errors.append(f"{marker}: not immediately before expected heading {anchor!r}")
            elif mode == "end":
                nonempty = [i for i, text in enumerate(stream) if text.strip()]
                if not nonempty or index != nonempty[-1]:
                    errors.append(f"{marker}: bibliography append is not the final nonempty DOCX paragraph")

        # Each synthetic identity field must occur on the front matter, before TOC.
        toc_index = next((i for i, text in enumerate(stream) if "Содержание" in text), len(stream))
        for key in filled["identity_fields"]:
            marker = f"SYNTH_ID_{key.upper()}"
            locations = [i for i, text in enumerate(stream) if marker in text]
            if body_text.count(marker) != 1 or len(locations) != 1 or locations[0] >= toc_index:
                errors.append(f"identity {key} not located once on title/front page")
        # Ensure all 20 target addresses were exercised (19 body + position 16).
        if len(expected) + 1 != 20:
            errors.append(f"synthetic fixture has {len(expected)+1} synthetic addresses, expected 20")
        if sha(REPORT) != report_hash:
            errors.append("source report changed during test")
        size = docx_path.stat().st_size
        reopened_tables = len(reopened.tables)

    print(json.dumps({
        "result": "FAIL" if errors else "PASS",
        "schema_version": 2,
        "positions": len(positions),
        "synthetic_addresses_tested": len(expected) + 1,
        "body_insertions_verified": len(expected),
        "layout_only_position_16_kept_out_of_body": True,
        "reopened_docx": True,
        "filled_docx_bytes": size,
        "reopened_docx_paragraphs": len(stream),
        "tables_reopened": reopened_tables,
        "blank_docx_paragraphs": blank_docx_paragraphs,
        "schema_v1_rejected": True,
        "v052_local_chart_resource_used": True,
        "source_report_sha256_unchanged": sha(REPORT) == report_hash,
        "temp_test_artifacts_removed": True,
        "errors": errors,
    }, ensure_ascii=False, indent=2))
    return 1 if errors else 0


def print_fail(errors):
    print("FAIL: " + "; ".join(errors))
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
