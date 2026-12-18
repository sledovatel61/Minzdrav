#!/usr/bin/env python3
"""Синтетический тест адресов вставок для редакции v0.5.2.

Проверяет:
1) 18 позиций и 20 адресов (как в assembly/v05/fields_template.json);
2) каждый after_heading / before_heading существует среди заголовков отчёта
   (POST_LAYOUT_DOCX_TOC_CHECK — служебный маркер вёрстки, проверяется отдельно);
3) append_at_end используется только у позиции факультативного списка литературы;
4) include == False у всех блоков (публикуется только обезличенный текст);
5) позиции 1 и 8 имеют два различных адреса каждый (различие адресов сохранено);
6) входной текст отчёта не изменяется при запуске теста (сверка SHA-256).

Тест работает на синтетических значениях: блоки text пустые, include False.
Запуск: python3 assembly/v052/test_fields_v052.py
"""
import hashlib
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
REPORT = ROOT / "draft" / "report_v0.5.2.md"
FIELDS = Path(__file__).resolve().parent / "fields_template.json"


def main() -> int:
    report_before = hashlib.sha256(REPORT.read_bytes()).hexdigest()
    text = REPORT.read_text(encoding="utf-8")
    headings = set(re.findall(r"^#{1,3} .+$", text, re.M))
    data = json.loads(FIELDS.read_text(encoding="utf-8"))

    errors = []
    positions = data["insertions"]
    if len(positions) != 18:
        errors.append(f"позиций: {len(positions)} (ожидалось 18)")

    total = 0
    addr_by_pos = {}
    for p in positions:
        pos = p["position"]
        blocks = p.get("blocks", [])
        addr_by_pos[pos] = []
        if not blocks:
            errors.append(f"позиция {pos}: блоков нет (ожидался хотя бы один адрес)")
        for b in blocks:
            total += 1
            if b.get("include") is not False:
                errors.append(f"позиция {pos}: include != False")
            if "after_heading" in b:
                h = b["after_heading"]
                if h == "POST_LAYOUT_DOCX_TOC_CHECK":
                    addr_by_pos[pos].append(h)
                    continue
                if h not in headings:
                    errors.append(f"позиция {pos}: заголовок не найден: {h!r}")
                addr_by_pos[pos].append(h)
            elif "before_heading" in b:
                h = b["before_heading"]
                if h not in headings:
                    errors.append(f"позиция {pos}: заголовок не найден: {h!r}")
                addr_by_pos[pos].append(h)
            elif b.get("append_at_end"):
                if pos != 12:
                    errors.append(f"позиция {pos}: append_at_end допустим только у позиции 12")
                addr_by_pos[pos].append("APPEND_AT_END")
            else:
                errors.append(f"позиция {pos}: адрес не определён")

    if total != 20:
        errors.append(f"адресов: {total} (ожидалось 20)")

    for pos in (1, 8):
        if len(addr_by_pos.get(pos, [])) != 2:
            errors.append(f"позиция {pos}: ожидалось 2 адреса")
        elif len(set(addr_by_pos[pos])) != 2:
            errors.append(f"позиция {pos}: адреса совпадают между собой")

    report_after = hashlib.sha256(REPORT.read_bytes()).hexdigest()
    if report_before != report_after:
        errors.append("входной текст отчёта изменён тестом")

    print(f"позиций: {len(positions)}; адресов: {total}; заголовков отчёта: {len(headings)}")
    print(f"SHA-256 отчёта: {report_after}")
    if errors:
        print("FAIL")
        for e in errors:
            print(" -", e)
        return 1
    print("PASS: 20 адресов, 18 позиций, все заголовки существуют, include=False везде, текст не изменён")
    return 0


if __name__ == "__main__":
    sys.exit(main())
