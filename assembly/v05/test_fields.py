#!/usr/bin/env python3
"""Safe synthetic integration test for all 20 v0.5.1 local-addition slots.

Creates only synthetic values in an automatically removed temporary directory.
It never opens identity or clinical source files and never writes test artifacts
inside the repository.
"""
from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
BUILDER = Path(__file__).with_name("build_report.py")
TEMPLATE = Path(__file__).with_name("fields_template.json")
REPORT = ROOT / "draft" / "report_v0.5.1.md"


def load_builder():
    spec = importlib.util.spec_from_file_location("v051_builder", BUILDER)
    module = importlib.util.module_from_spec(spec)
    assert spec and spec.loader
    spec.loader.exec_module(module)
    return module


def main() -> int:
    builder = load_builder()
    fields = json.loads(TEMPLATE.read_text(encoding="utf-8"))
    slots: list[tuple[int, int, str, dict]] = []
    for item in fields["insertions"]:
        for ordinal, block in enumerate(item["blocks"], 1):
            marker = f"SYNTHETIC_SLOT_{item['position']:02d}_{ordinal:02d}"
            block["text"] = marker
            block["include"] = True
            slots.append((item["position"], ordinal, marker, block))
    assert len(slots) == 20, f"expected 20 slots, got {len(slots)}"
    assert len({s[2] for s in slots}) == 20, "synthetic markers are not unique"

    fields["identity_fields"] = {key: f"SYNTHETIC_ID_{index:02d}"
                                  for index, key in enumerate(fields["identity_fields"], 1)}
    fields["acceptance_fields"] = {key: "SYNTHETIC_CHECKED"
                                    for key in fields["acceptance_fields"]}
    report_sha_before = builder.sha256(REPORT)
    merged, skipped = builder.merge_fields(REPORT.read_text(encoding="utf-8"), fields)
    lines = merged.splitlines()

    layout_slots = [slot for slot in slots if slot[0] == 16]
    assert len(layout_slots) == 1, "position 16 must be represented once"
    layout_marker = layout_slots[0][2]
    assert layout_marker not in merged, "layout-only test marker leaked into report body"
    layout_records = [item for item in skipped
                      if item.get("position") == 16 and item.get("test_marker_recorded") == layout_marker]
    assert len(layout_records) == 1, "position 16 layout marker was not recorded exactly once"

    body_slots = [slot for slot in slots if slot[0] != 16]
    for position, ordinal, marker, block in body_slots:
        count = merged.count(marker)
        assert count == 1, f"{marker}: expected one body insertion, found {count}"
        idx = next(i for i, line in enumerate(lines) if marker in line)
        if block.get("after_heading"):
            anchor = block["after_heading"]
            anchor_idx = lines.index(anchor)
            assert idx > anchor_idx, f"{marker} did not follow its assigned heading"
        elif block.get("before_heading"):
            anchor = block["before_heading"]
            anchor_idx = lines.index(anchor)
            assert idx < anchor_idx, f"{marker} did not precede its assigned heading"
        elif block.get("append_at_end") is True:
            assert idx > lines.index("## Раздел 5. Заключение: выводы и предложения")
        else:
            raise AssertionError(f"{marker}: missing placement mode")
    assert len([x for x in skipped if x.get("position") != 16]) == 0, "unexpected skipped body slots"

    # In particular, both separate destinations at positions 1 and 8 remain distinct.
    for position in (1, 8):
        at_position = [slot for slot in slots if slot[0] == position]
        assert len(at_position) == 2
        assert at_position[0][2] != at_position[1][2]
        assert at_position[0][2] in merged and at_position[1][2] in merged

    with tempfile.TemporaryDirectory(prefix="minzdrav-v051-synthetic-") as temp:
        temp_path = Path(temp)
        fields_path = temp_path / "synthetic_fields.json"
        fields_path.write_text(json.dumps(fields, ensure_ascii=False, indent=2), encoding="utf-8")
        out = temp_path / "build"
        result = subprocess.run(
            [sys.executable, str(BUILDER), "--report", str(REPORT), "--fields", str(fields_path),
             "--output-dir", str(out)],
            check=False, capture_output=True, text=True,
        )
        if result.returncode != 0:
            raise RuntimeError(f"synthetic build failed ({result.returncode}):\n{result.stdout}\n{result.stderr}")
        manifest = json.loads((out / "build_manifest.json").read_text(encoding="utf-8"))
        assert manifest["inputs_unchanged"] is True
        skipped_16 = [x for x in manifest["skipped_insertions"] if x.get("position") == 16]
        assert len(skipped_16) == 1 and skipped_16[0]["test_marker_recorded"] == layout_marker
        assert len(manifest["skipped_insertions"]) == 1, manifest["skipped_insertions"]

        from docx import Document
        doc = Document(out / "report_working.docx")
        doc_text = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
            cell.text for table in doc.tables for row in table.rows for cell in row.cells)
        for _, _, marker, _ in body_slots:
            assert doc_text.count(marker) == 1, f"{marker}: DOCX marker count is not one"
        assert layout_marker not in doc_text, "layout-only marker leaked into DOCX"

        import pymupdf
        pdf = pymupdf.open(out / "report_working.pdf")
        pdf_text = "\n".join(page.get_text() for page in pdf)
        for _, _, marker, _ in body_slots:
            assert pdf_text.count(marker) == 1, f"{marker}: PDF marker count is not one"
        assert layout_marker not in pdf_text, "layout-only marker leaked into PDF"

    assert builder.sha256(REPORT) == report_sha_before, "report input was modified"
    print(json.dumps({
        "test": "PASS",
        "synthetic_slots_total": 20,
        "body_slots_injected_once": len(body_slots),
        "layout_only_slots_recorded_once": len(layout_slots),
        "position_1_and_8_two_destinations_distinct": True,
        "unexpected_skips": 0,
        "synthetic_values_written_to_repository": False,
        "temporary_test_build_removed": True,
        "report_input_unchanged": True,
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
