#!/usr/bin/env python3
"""Offline working-draft builder for the anonymized v0.5 report.

The script never transmits data, never modifies inputs, and refuses to write inside
the repository or over a non-empty output directory. Every result is a working
draft, including when all fields are filled; general acceptance remains human.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import html
import json
import re
import sys
import zipfile
from html.parser import HTMLParser
from pathlib import Path
from xml.etree import ElementTree as ET

import pymupdf as fitz
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt
from PIL import Image as PILImage, ImageDraw
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate,
    Image,
    KeepTogether,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)
from reportlab.platypus.tableofcontents import TableOfContents

REPO_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_REPORT = REPO_ROOT / "draft" / "report_v0.5.2.md"
DEFAULT_FIELDS = Path(__file__).resolve().parent / "fields_template.json"
PAGE_WIDTH, PAGE_HEIGHT = A4
LEFT = 30 * mm
RIGHT = 20 * mm
TOP = 20 * mm
BOTTOM = 20 * mm
USABLE_WIDTH = PAGE_WIDTH - LEFT - RIGHT
BODY_SIZE = 14
TABLE_SIZE = 12
STATUS_TEXT = "РАБОЧИЙ МАКЕТ — НЕ ДЛЯ ПОДАЧИ"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def normalized(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def load_fields(path: Path) -> dict:
    data = json.loads(path.read_text(encoding="utf-8"))
    if data.get("schema_version") != 2:
        raise ValueError("Unsupported fields schema: v0.5.2 requires schema_version 2")
    if data.get("edition") != "v0.5.2":
        raise ValueError("Fields template edition must be v0.5.2")
    for group in ("identity_fields", "acceptance_fields"):
        if not isinstance(data.get(group), dict):
            raise ValueError(f"Missing {group}")
        for key, value in data[group].items():
            if not isinstance(value, str):
                raise ValueError(f"Field {group}.{key} must be a string")
    insertions = data.get("insertions", [])
    positions = [item.get("position") for item in insertions]
    if sorted(positions) != list(range(1, 19)):
        raise ValueError("Insertions must contain each position 1..18 exactly once")
    for item in insertions:
        blocks = item.get("blocks", [])
        if not isinstance(blocks, list) or not blocks:
            raise ValueError(f"Position {item.get('position')} has no insertion blocks")
        for block in blocks:
            if not isinstance(block.get("text", ""), str) or not isinstance(block.get("include", False), bool):
                raise ValueError(f"Invalid text/include flag at position {item.get('position')}")
            modes = sum((bool(block.get("after_heading")), bool(block.get("before_heading")),
                         block.get("append_at_end", False) is True))
            if modes != 1:
                raise ValueError(f"Position {item.get('position')} needs exactly one insertion anchor")
            if item.get("position") == 16:
                if block.get("after_heading") != "POST_LAYOUT_DOCX_TOC_CHECK":
                    raise ValueError("Position 16 must be the layout-only DOCX/TOC check")
                if not isinstance(block.get("include"), bool) or not isinstance(block.get("text", ""), str):
                    raise ValueError("Position 16 layout marker must have text/include fields")
                if block.get("text", "") and block.get("include") is not True:
                    raise ValueError("Position 16 test marker requires include=True to be recorded")
            elif block.get("after_heading") == "POST_LAYOUT_DOCX_TOC_CHECK":
                raise ValueError(f"Layout-only marker may only be used at position 16; found at {item.get('position')}")
            if block.get("append_at_end") and item.get("position") != 12:
                raise ValueError(f"append_at_end is reserved for bibliography position 12")
    return data


def choose_status(fields: dict) -> tuple[str, list[str], list[str]]:
    identity_missing = [k for k, v in fields["identity_fields"].items() if not v.strip()]
    acceptance_missing = [k for k, v in fields["acceptance_fields"].items() if not v.strip()]
    if identity_missing:
        status = "INCOMPLETE_WORKING_DRAFT_NOT_FOR_SUBMISSION"
    elif acceptance_missing:
        status = "ASSEMBLED_DRAFT_ACCEPTANCE_EVIDENCE_INCOMPLETE"
    else:
        status = "ASSEMBLED_DRAFT_REQUIRES_GENERAL_ACCEPTANCE"
    return status, identity_missing, acceptance_missing


def status_label(status: str) -> str:
    return {
        "INCOMPLETE_WORKING_DRAFT_NOT_FOR_SUBMISSION": "НЕУКОМПЛЕКТОВАН — НЕ ДЛЯ ПОДАЧИ",
        "ASSEMBLED_DRAFT_ACCEPTANCE_EVIDENCE_INCOMPLETE": "СОБРАН, НО ПРИЁМКА НЕ ЗАВЕРШЕНА — НЕ ДЛЯ ПОДАЧИ",
        "ASSEMBLED_DRAFT_REQUIRES_GENERAL_ACCEPTANCE": "ТРЕБУЕТ ОБЩЕЙ ПРИЁМКИ — НЕ ДЛЯ ПОДАЧИ",
    }[status]


def merge_fields(markdown: str, fields: dict) -> tuple[str, list[dict]]:
    status, _, _ = choose_status(fields)
    lines = markdown.splitlines()
    skipped: list[dict] = []
    additions: dict[int, list[str]] = {}

    title = "# Отчёт о профессиональной деятельности"
    if title not in lines:
        raise ValueError("Report title heading not found")
    identity_labels = {
        "full_name": "Ф.И.О.",
        "birth_date": "Дата рождения",
        "position_exact": "Должность",
        "organization_legal_name": "Организация",
        "organization_addresses": "Адреса",
        "settlement": "Населённый пункт",
    }
    unknown_identity = set(fields["identity_fields"]) - set(identity_labels)
    if unknown_identity:
        raise ValueError(f"Unknown identity fields: {sorted(unknown_identity)}")
    identity_lines = [
        f"**{identity_labels[key]}:** {value.strip()}  "
        for key, value in fields["identity_fields"].items()
        if value.strip()
    ]
    if identity_lines:
        at = lines.index(title) + 1
        lines[at:at] = identity_lines

    for item in fields["insertions"]:
        position = item["position"]
        for block in item.get("blocks", []):
            after = block.get("after_heading")
            before = block.get("before_heading")
            append = block.get("append_at_end", False) is True
            text = block.get("text", "").strip()
            include = block.get("include", False) is True
            base = {"position": position,
                    "target": after or before or ("END" if append else "")}
            if position == 16:
                if include and not text:
                    raise ValueError("Position 16 layout check is included but its test marker is empty")
                if text and not include:
                    raise ValueError("Position 16 layout marker is present while include is false")
                skipped.append({**base,
                                "layout_only": True,
                                "reason": "post-layout DOCX/TOC/pagination check; no report-body insertion",
                                "test_marker_recorded": text if include else None})
                continue
            if not append and (after or before) not in lines:
                skipped.append({**base, "reason": "target heading not found"})
                continue
            if include and not text:
                skipped.append({**base, "reason": "included flag is set but text is empty"})
                continue
            if text and not include:
                skipped.append({**base, "reason": "text is present but include flag is false"})
                continue
            if not text:
                skipped.append({**base, "reason": "empty optional insertion"})
                continue
            if append:
                at = len(lines)
                addition = ["", text]
            elif before:
                at = lines.index(before)
                addition = [text, ""]
            else:
                at = lines.index(after) + 1
                addition = ["", text]
            additions.setdefault(at, []).extend(addition)

    for at in sorted(additions, reverse=True):
        lines[at:at] = additions[at]

    contents = "## Содержание"
    if contents not in lines:
        raise ValueError("Contents heading not found")
    at = lines.index(contents)
    lines[at:at] = [f"**СТАТУС:** {STATUS_TEXT}  ", f"**Состояние:** {status_label(status)}  ", ""]
    return "\n".join(lines) + "\n", skipped


def inline_markup(text: str) -> str:
    value = html.escape(text, quote=False).replace("\n", "<br/>")
    value = value.replace("&lt;br&gt;", "<br/>").replace("&lt;br/&gt;", "<br/>")
    value = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", value)
    value = re.sub(r"`(.+?)`", r"\1", value)
    value = re.sub(r"(?<!\*)\*([^*]+?)\*(?!\*)", r"<i>\1</i>", value)
    # Keep thousands and numeric ranges intact; explicit <br> controls table wrapping.
    value = re.sub(r"(?<=\d) (?=\d)", "\u00a0", value)
    return value


def split_row(line: str) -> list[str]:
    return [cell.strip() for cell in line.strip().strip("|").split("|")]


def is_table_separator(line: str) -> bool:
    cells = split_row(line)
    return bool(cells) and all(re.fullmatch(r":?-{3,}:?", cell.replace(" ", "")) for cell in cells)


def iter_blocks(markdown: str):
    lines = markdown.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i]
        if not line.strip():
            i += 1
            continue
        heading = re.match(r"^(#{1,6})\s+(.+?)\s*$", line)
        if heading:
            yield ("heading", len(heading.group(1)), heading.group(2))
            i += 1
            continue
        if line.lstrip().startswith("|"):
            raw = []
            while i < len(lines) and lines[i].lstrip().startswith("|"):
                raw.append(lines[i])
                i += 1
            rows = [split_row(value) for value in raw if not is_table_separator(value)]
            yield ("table", rows)
            continue
        image = re.match(r"^!\[(.*?)\]\((.*?)\)\s*$", line)
        if image:
            yield ("image", image.group(1), image.group(2))
            i += 1
            continue
        numbered = re.match(r"^(\d+)\.\s+(.+)$", line)
        if numbered:
            yield ("numbered", numbered.group(1), numbered.group(2))
            i += 1
            continue
        if re.match(r"^[-*]\s+", line):
            yield ("bullet", re.sub(r"^[-*]\s+", "", line))
            i += 1
            continue
        paragraph = [line]
        hard_break = line.endswith("  ")
        i += 1
        while not hard_break and i < len(lines) and lines[i].strip():
            if (lines[i].lstrip().startswith(("#", "|", "!["))
                    or re.match(r"^(\d+)\.\s+", lines[i])
                    or re.match(r"^[-*]\s+", lines[i])):
                break
            paragraph.append(lines[i])
            hard_break = lines[i].endswith("  ")
            i += 1
        yield ("paragraph", "\n".join(paragraph))


class ReportDocTemplate(BaseDocTemplate):
    def afterFlowable(self, flowable):
        if hasattr(flowable, "toc_level"):
            level = flowable.toc_level
            text = flowable.getPlainText()
            key = flowable.bookmark
            self.canv.bookmarkPage(key)
            self.notify("TOCEntry", (level, text, self.page, key))
            self.canv.addOutlineEntry(text, key, level=level, closed=False)


class ReportImage(Image):
    pass


def register_fonts(font_dir: Path | None) -> dict:
    candidates = {}
    if font_dir:
        candidates = {
            "regular": font_dir / "times.ttf",
            "bold": font_dir / "timesbd.ttf",
            "italic": font_dir / "timesi.ttf",
            "bold_italic": font_dir / "timesbi.ttf",
        }
        if all(path.is_file() for path in candidates.values()):
            family = "TimesNewRoman"
            files = candidates
        else:
            raise FileNotFoundError("Font directory must contain times.ttf, timesbd.ttf, timesi.ttf and timesbi.ttf")
    else:
        import matplotlib
        root = Path(matplotlib.get_data_path()) / "fonts" / "ttf"
        family = "DejaVuSerif"
        files = {
            "regular": root / "DejaVuSerif.ttf",
            "bold": root / "DejaVuSerif-Bold.ttf",
            "italic": root / "DejaVuSerif-Italic.ttf",
            "bold_italic": root / "DejaVuSerif-BoldItalic.ttf",
        }
        if not all(path.is_file() for path in files.values()):
            raise FileNotFoundError("No Times New Roman directory or DejaVu Serif fallback was found")
    names = {
        "regular": family,
        "bold": family + "-Bold",
        "italic": family + "-Italic",
        "bold_italic": family + "-BoldItalic",
    }
    for key, path in files.items():
        pdfmetrics.registerFont(TTFont(names[key], str(path)))
    pdfmetrics.registerFontFamily(family, normal=names["regular"], bold=names["bold"],
                                  italic=names["italic"], boldItalic=names["bold_italic"])
    return {
        "family": family,
        "regular": names["regular"],
        "bold": names["bold"],
        "italic": names["italic"],
        "bold_italic": names["bold_italic"],
        "times_new_roman": family == "TimesNewRoman",
        "files": {key: path.name for key, path in files.items()},
    }


def make_styles(font: dict) -> dict:
    common = dict(fontName=font["regular"], bulletFontName=font["regular"],
                  fontSize=BODY_SIZE, leading=BODY_SIZE * 1.5, textColor=colors.black,
                  allowWidows=0, allowOrphans=0, splitLongWords=0)

    def style(name: str, **overrides) -> ParagraphStyle:
        options = {**common, **overrides}
        return ParagraphStyle(name, **options)

    table_common = dict(fontSize=TABLE_SIZE, leading=TABLE_SIZE * 1.25,
                        firstLineIndent=0)
    return {
        "Title": style("Title", fontName=font["bold"], alignment=TA_CENTER, spaceAfter=14),
        "Meta": style("Meta", alignment=TA_CENTER, spaceAfter=5),
        "Status": style("Status", fontName=font["bold"], alignment=TA_CENTER,
                        textColor=colors.HexColor("#8b1e1e"), spaceBefore=10, spaceAfter=8),
        "TOCTitle": style("TOCTitle", fontName=font["bold"], alignment=TA_CENTER, spaceAfter=12),
        "H1": style("H1", fontName=font["bold"], alignment=TA_LEFT,
                    spaceBefore=8, spaceAfter=10, keepWithNext=True),
        "H2": style("H2", fontName=font["bold"], alignment=TA_LEFT,
                    spaceBefore=8, spaceAfter=7, keepWithNext=True),
        "H3": style("H3", fontName=font["bold"], alignment=TA_LEFT,
                    spaceBefore=6, spaceAfter=6, keepWithNext=True),
        "Body": style("Body", alignment=TA_JUSTIFY, firstLineIndent=12.5 * mm, spaceAfter=7),
        "Numbered": style("Numbered", alignment=TA_JUSTIFY,
                          leftIndent=7 * mm, firstLineIndent=0, spaceAfter=6),
        "Bullet": style("Bullet", alignment=TA_JUSTIFY,
                        leftIndent=7 * mm, firstLineIndent=0, spaceAfter=5),
        "Caption": style("Caption", fontName=font["italic"], **table_common,
                         alignment=TA_CENTER, spaceBefore=3, spaceAfter=8),
        "TableCaption": style("TableCaption", fontName=font["bold"], alignment=TA_LEFT,
                              spaceBefore=8, spaceAfter=6, keepWithNext=True),
        "TableCell": style("TableCell", **table_common, alignment=TA_LEFT, spaceAfter=0),
        "TableCenter": style("TableCenter", **table_common, alignment=TA_CENTER, spaceAfter=0),
        "TableHeader": style("TableHeader", fontName=font["bold"], **table_common,
                             alignment=TA_CENTER, spaceAfter=0),
    }


def toc_styles(font: dict) -> list[ParagraphStyle]:
    return [
        ParagraphStyle("TOC0", fontName=font["bold"], fontSize=12, leading=18,
                       leftIndent=0, firstLineIndent=0, spaceBefore=4),
        ParagraphStyle("TOC1", fontName=font["regular"], fontSize=12, leading=18,
                       leftIndent=14, firstLineIndent=0, spaceBefore=2),
        ParagraphStyle("TOC2", fontName=font["regular"], fontSize=12, leading=18,
                       leftIndent=28, firstLineIndent=0, spaceBefore=1),
    ]


def table_widths(rows: list[list[str]]) -> list[float]:
    count = len(rows[0])
    table_number = table_widths.counter
    table_widths.counter += 1
    ratios = {
        1: [0.36, 0.2133, 0.2133, 0.2134],
        2: [0.22, 0.27, 0.51],
        3: [0.08, 0.18, 0.17, 0.55],
        4: [0.055, 0.405, 0.54],
    }.get(table_number)
    if not ratios or len(ratios) != count:
        ratios = [1 / count] * count
    return [USABLE_WIDTH * value for value in ratios]


table_widths.counter = 1


def make_table(rows: list[list[str]], styles: dict, font: dict) -> Table:
    if not rows or not rows[0]:
        raise ValueError("Empty table")
    count = len(rows[0])
    if any(len(row) != count for row in rows):
        raise ValueError("Inconsistent table column count")
    table_number = table_widths.counter
    widths = table_widths(rows)
    data = []
    for r, row in enumerate(rows):
        converted = []
        for c, cell in enumerate(row):
            if r == 0:
                style = styles["TableHeader"]
            elif table_number == 1:
                style = styles["TableCell"] if c == 0 else styles["TableCenter"]
            elif table_number == 2:
                style = styles["TableCell"]
            elif table_number == 3:
                style = styles["TableCenter"] if c in (0, 1) else styles["TableCell"]
            else:
                style = styles["TableCenter"] if c == 0 else styles["TableCell"]
            converted.append(Paragraph(inline_markup(cell), style))
        data.append(converted)
    table = Table(data, colWidths=widths, repeatRows=1,
                  splitByRow=1, splitInRow=0, hAlign="CENTER")
    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#59636b")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e7ebee")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return table


def build_story(markdown: str, report_path: Path, styles: dict, font: dict) -> tuple[list, list[str]]:
    story: list = []
    warnings: list[str] = []
    in_contents = False
    seen_section = False
    heading_counter = 0
    for block in iter_blocks(markdown):
        kind = block[0]
        if in_contents and kind != "heading":
            continue
        if kind == "heading":
            level, text = block[1], block[2]
            if level == 2 and text == "Содержание":
                story.append(PageBreak())
                story.append(Paragraph(inline_markup(text), styles["TOCTitle"]))
                toc = TableOfContents()
                toc.levelStyles = toc_styles(font)
                toc.dotsMinLevel = 0
                story.append(toc)
                story.append(PageBreak())
                in_contents = True
                continue
            in_contents = False
            if level == 1:
                story.append(Paragraph(inline_markup(text), styles["Title"]))
                continue
            if level == 2 and text.startswith("Раздел "):
                if seen_section:
                    story.append(PageBreak())
                seen_section = True
                style = styles["H1"]
                toc_level = 0
            elif level == 2:
                style = styles["H1"]
                toc_level = 0
            elif level == 3 and text.startswith("Таблица"):
                story.append(Paragraph(inline_markup(text), styles["TableCaption"]))
                continue
            elif level == 3:
                style = styles["H2"]
                toc_level = 1
            else:
                style = styles["H3"]
                toc_level = min(level - 2, 2)
            heading_counter += 1
            paragraph = Paragraph(inline_markup(text), style)
            paragraph.toc_level = toc_level
            paragraph.bookmark = f"heading-{heading_counter}"
            story.append(paragraph)
            continue
        if kind == "table":
            story.append(make_table(block[1], styles, font))
            story.append(Spacer(1, 5 * mm))
            continue
        if kind == "image":
            alt, target = block[1], block[2]
            path = (report_path.parent / target).resolve()
            # The v0.5.2 markdown preserves its original asset reference for content fidelity;
            # resolve the bundled chart from this edition's own assembly directory.
            local_asset = Path(__file__).resolve().parent / "assets" / Path(target).name
            if Path(target).name == "disp_plan_fact.png" and local_asset.is_file():
                path = local_asset
            try:
                path.relative_to(REPO_ROOT)
            except ValueError:
                warnings.append(f"Image outside repository skipped: {alt}")
                continue
            if not path.is_file():
                warnings.append(f"Missing image skipped: {alt}")
                continue
            with PILImage.open(path) as im:
                width_px, height_px = im.size
            image = ReportImage(str(path), width=USABLE_WIDTH,
                                height=USABLE_WIDTH * height_px / width_px)
            image.source_path = path
            image.hAlign = "CENTER"
            image.keepWithNext = True
            story.append(image)
            continue
        if kind == "numbered":
            story.append(Paragraph(inline_markup(block[2]), styles["Numbered"],
                                   bulletText=block[1] + "."))
            continue
        if kind == "bullet":
            story.append(Paragraph(inline_markup(block[1]), styles["Bullet"], bulletText="•"))
            continue
        text = block[1]
        stripped = text.strip()
        if stripped.startswith("**СТАТУС:**") or stripped.startswith("**Состояние:**"):
            style = styles["Status"]
        elif stripped.startswith("*") and stripped.endswith("*") and not stripped.startswith("**"):
            style = styles["Caption"]
        elif not seen_section:
            style = styles["Meta"]
        else:
            style = styles["Body"]
        story.append(Paragraph(inline_markup(text), style))
    return story, warnings


def footer(canvas, doc, font: dict):
    canvas.saveState()
    canvas.setAuthor("")
    canvas.setTitle("")
    canvas.setSubject("")
    canvas.setCreator("")
    if doc.page > 1:
        canvas.setFont(font["regular"], 12)
        canvas.drawCentredString(PAGE_WIDTH / 2, 8 * mm, str(doc.page))
    canvas.restoreState()


def build_pdf(story: list, output: Path, font: dict) -> None:
    doc = ReportDocTemplate(
        str(output), pagesize=A4,
        leftMargin=LEFT, rightMargin=RIGHT, topMargin=TOP, bottomMargin=BOTTOM,
        title="", author="", subject="", creator="",
    )
    frame = PageTemplate(
        id="report",
        frames=[],
        onPage=lambda canvas, document: footer(canvas, document, font),
    )
    from reportlab.platypus import Frame
    frame.frames = [Frame(LEFT, BOTTOM, USABLE_WIDTH, PAGE_HEIGHT - TOP - BOTTOM,
                          leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
                          id="body")]
    doc.addPageTemplates([frame])
    doc.multiBuild(copy.deepcopy(story))
    with fitz.open(output) as pdf:
        pdf.set_metadata({})
        if pdf.xref_xml_metadata():
            pdf.del_xml_metadata()
        pdf.save(output.with_suffix(".clean.pdf"), garbage=4, deflate=True)
    output.with_suffix(".clean.pdf").replace(output)


def format_docx_run(run, size: int = BODY_SIZE, bold=None, italic=None) -> None:
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
        r_fonts.set(qn(f"w:{attribute}"), "Times New Roman")


class RunHTMLParser(HTMLParser):
    def __init__(self, paragraph):
        super().__init__(convert_charrefs=True)
        self.paragraph = paragraph
        self.bold = 0
        self.italic = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("b", "strong"):
            self.bold += 1
        elif tag in ("i", "em"):
            self.italic += 1
        elif tag == "br":
            run = self.paragraph.add_run()
            format_docx_run(run)
            run.add_break(WD_BREAK.LINE)

    def handle_endtag(self, tag):
        if tag in ("b", "strong") and self.bold:
            self.bold -= 1
        elif tag in ("i", "em") and self.italic:
            self.italic -= 1

    def handle_data(self, data):
        if data:
            run = self.paragraph.add_run(data)
            style_name = self.paragraph.style.name
            size = TABLE_SIZE if style_name.startswith("Table") or style_name == "Report Caption" else BODY_SIZE
            format_docx_run(run, size=size, bold=bool(self.bold), italic=bool(self.italic))


def set_cell_margins(cell, top=80, start=80, bottom=80, end=80):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in("w:tcMar")
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tcMar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tcMar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    cantSplit = OxmlElement("w:cantSplit")
    trPr.append(cantSplit)


def set_outline_level(style, level: int):
    pPr = style.element.get_or_add_pPr()
    outline = OxmlElement("w:outlineLvl")
    outline.set(qn("w:val"), str(level))
    pPr.append(outline)


def configure_docx_styles(doc: Document):
    definitions = {
        "Report Title": (14, True, WD_ALIGN_PARAGRAPH.CENTER, 0),
        "Report Meta": (14, False, WD_ALIGN_PARAGRAPH.CENTER, 0),
        "Report Status": (14, True, WD_ALIGN_PARAGRAPH.CENTER, 0),
        "Report TOC Title": (14, True, WD_ALIGN_PARAGRAPH.CENTER, 0),
        "Report H1": (14, True, WD_ALIGN_PARAGRAPH.LEFT, 0),
        "Report H2": (14, True, WD_ALIGN_PARAGRAPH.LEFT, 1),
        "Report H3": (14, True, WD_ALIGN_PARAGRAPH.LEFT, 2),
        "Report Body": (14, False, WD_ALIGN_PARAGRAPH.JUSTIFY, None),
        "Report Numbered": (14, False, WD_ALIGN_PARAGRAPH.JUSTIFY, None),
        "Report Bullet": (14, False, WD_ALIGN_PARAGRAPH.JUSTIFY, None),
        "Report Caption": (12, False, WD_ALIGN_PARAGRAPH.CENTER, None),
        "Report Table Caption": (14, True, WD_ALIGN_PARAGRAPH.LEFT, None),
        "Table Cell": (12, False, WD_ALIGN_PARAGRAPH.LEFT, None),
        "Table Center": (12, False, WD_ALIGN_PARAGRAPH.CENTER, None),
        "Table Header": (12, True, WD_ALIGN_PARAGRAPH.CENTER, None),
    }
    for name, (size, bold, alignment, outline) in definitions.items():
        if name in doc.styles:
            style = doc.styles[name]
        else:
            style = doc.styles.add_style(name, 1)
        style.font.name = "Times New Roman"
        r_pr = style.element.get_or_add_rPr()
        r_fonts = r_pr.find(qn("w:rFonts"))
        if r_fonts is None:
            r_fonts = OxmlElement("w:rFonts")
            r_pr.insert(0, r_fonts)
        for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
            r_fonts.set(qn(f"w:{attribute}"), "Times New Roman")
        style.font.size = Pt(size)
        style.font.bold = bold
        style.paragraph_format.alignment = alignment
        if name.startswith("Table "):
            style.paragraph_format.line_spacing = 1.15
            style.paragraph_format.space_after = Pt(0)
        else:
            style.paragraph_format.line_spacing = 1.5
            style.paragraph_format.space_after = Pt(6)
        if name == "Report Body":
            style.paragraph_format.first_line_indent = Cm(1.25)
        else:
            style.paragraph_format.first_line_indent = Cm(0)
        if outline is not None:
            set_outline_level(style, outline)
    doc.styles["Report Caption"].font.italic = True


def docx_style_for(name: str) -> str:
    return {
        "Title": "Report Title", "Meta": "Report Meta", "Status": "Report Status",
        "TOCTitle": "Report TOC Title", "H1": "Report H1", "H2": "Report H2",
        "H3": "Report H3", "Body": "Report Body", "Numbered": "Report Numbered",
        "Bullet": "Report Bullet", "Caption": "Report Caption",
        "TableCaption": "Report Table Caption", "TableCell": "Table Cell",
        "TableCenter": "Table Center", "TableHeader": "Table Header",
    }.get(name, "Report Body")


def append_word_field(run, instruction_text: str, placeholder: str) -> None:
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = instruction_text
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = placeholder
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instruction, separate, text, end):
        run._r.append(element)


def add_toc_field(doc: Document):
    paragraph = doc.add_paragraph(style="Report Body")
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run()
    format_docx_run(run, size=TABLE_SIZE)
    append_word_field(run, ' TOC \\o "1-3" \\h \\z \\u ',
                      "Оглавление: обновить поля и проверить страницы после редактирования")
    settings = doc.settings.element
    update = OxmlElement("w:updateFields")
    update.set(qn("w:val"), "true")
    settings.append(update)


def add_page_number_footer(doc: Document) -> None:
    for section in doc.sections:
        section.different_first_page_header_footer = True
        section.footer_distance = Mm(8)
        paragraph = section.footer.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run()
        format_docx_run(run, size=TABLE_SIZE)
        append_word_field(run, " PAGE ", "1")
        section.first_page_footer.paragraphs[0].text = ""


def scrub_docx_metadata(path: Path) -> None:
    temporary = path.with_suffix(".scrubbed.docx")
    with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(temporary, "w") as target:
        target.comment = b""
        removed_parts = {
            "docProps/thumbnail.jpeg",
            "customXml/item1.xml",
            "customXml/itemProps1.xml",
            "customXml/_rels/item1.xml.rels",
        }
        for info in source.infolist():
            if info.filename in removed_parts:
                continue
            data = source.read(info.filename)
            if info.filename == "[Content_Types].xml":
                root = ET.fromstring(data)
                for element in list(root):
                    if element.attrib.get("PartName") in (
                        "/docProps/thumbnail.jpeg", "/customXml/itemProps1.xml"
                    ):
                        root.remove(element)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif info.filename == "_rels/.rels":
                root = ET.fromstring(data)
                for element in list(root):
                    target_name = element.attrib.get("Target", "").lstrip("/")
                    if target_name in removed_parts:
                        root.remove(element)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif info.filename == "word/_rels/document.xml.rels":
                root = ET.fromstring(data)
                for element in list(root):
                    if element.attrib.get("Target", "").endswith("customXml/item1.xml"):
                        root.remove(element)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif info.filename == "docProps/core.xml":
                root = ET.fromstring(data)
                for child in list(root):
                    root.remove(child)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif info.filename == "docProps/app.xml":
                root = ET.fromstring(data)
                for child in list(root):
                    root.remove(child)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif info.filename == "docProps/custom.xml":
                root = ET.fromstring(data)
                for child in list(root):
                    root.remove(child)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            info.date_time = (1980, 1, 1, 0, 0, 0)
            info.extra = b""
            info.comment = b""
            target.writestr(info, data)
    temporary.replace(path)


def build_docx(story: list, output: Path) -> None:
    doc = Document()
    configure_docx_styles(doc)
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.left_margin = Mm(30)
        section.right_margin = Mm(20)
        section.top_margin = Mm(20)
        section.bottom_margin = Mm(20)
    add_page_number_footer(doc)
    props = doc.core_properties
    for attribute in ("author", "last_modified_by", "title", "subject", "keywords", "comments", "category"):
        setattr(props, attribute, "")

    def add_paragraph(flowable):
        style_name = docx_style_for(flowable.style.name)
        paragraph = doc.add_paragraph(style=style_name)
        bullet = getattr(flowable, "bulletText", None)
        if bullet:
            run = paragraph.add_run(str(bullet) + " ")
            format_docx_run(run, size=BODY_SIZE)
        parser = RunHTMLParser(paragraph)
        parser.feed(flowable.text)
        parser.close()
        if flowable.style.name in ("H1", "H2", "H3", "TableCaption"):
            paragraph.paragraph_format.keep_with_next = True

    def process(flowable):
        if isinstance(flowable, PageBreak):
            doc.add_page_break()
        elif isinstance(flowable, TableOfContents):
            add_toc_field(doc)
        elif isinstance(flowable, Paragraph):
            add_paragraph(flowable)
        elif isinstance(flowable, Table):
            data = flowable._cellvalues
            rows = len(data)
            cols = len(data[0])
            table = doc.add_table(rows=rows, cols=cols)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False
            widths = list(flowable._colWidths)
            for c, width in enumerate(widths):
                table.columns[c].width = Mm(width / mm)
            for r in range(rows):
                prevent_row_split(table.rows[r])
                if r == 0:
                    set_repeat_table_header(table.rows[r])
                for c in range(cols):
                    cell = table.cell(r, c)
                    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                    cell.width = Mm(widths[c] / mm)
                    set_cell_margins(cell)
                    paragraph = cell.paragraphs[0]
                    value = data[r][c]
                    if isinstance(value, Paragraph):
                        paragraph.style = doc.styles[docx_style_for(value.style.name)]
                        parser = RunHTMLParser(paragraph)
                        parser.feed(value.text)
                        parser.close()
                    else:
                        paragraph.text = str(value)
            doc.add_paragraph()
        elif isinstance(flowable, ReportImage):
            paragraph = doc.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.keep_with_next = True
            paragraph.add_run().add_picture(str(flowable.source_path), width=Mm(USABLE_WIDTH / mm))
        elif isinstance(flowable, KeepTogether):
            for child in flowable._content:
                process(child)
        elif isinstance(flowable, Spacer):
            paragraph = doc.add_paragraph()
            paragraph.paragraph_format.space_after = Pt(flowable.height)

    for item in story:
        process(item)
    doc.save(output)
    scrub_docx_metadata(output)


def render_pdf_pages(pdf_path: Path, output_dir: Path) -> dict:
    pages_dir = output_dir / "pages"
    pages_dir.mkdir()
    contact_dir = output_dir / "contact_sheets"
    contact_dir.mkdir()
    report = {"pages": 0, "blank_pages": [], "out_of_media_box": [],
              "body_footer_overlap_candidates": [], "page_sizes": [],
              "font_resources": set(), "fonts_used": set(), "images": 0,
              "rendered_pages": 0, "render_scale": 2, "contact_sheets": 0}
    rendered = []
    with fitz.open(pdf_path) as pdf:
        report["pages"] = len(pdf)
        report["metadata"] = pdf.metadata
        report["xml_metadata_present"] = bool(pdf.xref_xml_metadata())
        toc = pdf.get_toc(simple=True)
        report["toc_entries"] = toc
        toc_missing = []
        for level, title, page_number in toc:
            if not 1 <= page_number <= len(pdf) or normalized(title) not in normalized(pdf[page_number - 1].get_text()):
                toc_missing.append({"title": title, "page": page_number})
        report["toc_targets_missing"] = toc_missing
        for index, page in enumerate(pdf):
            number = index + 1
            rect = page.rect
            report["page_sizes"].append([round(rect.width, 2), round(rect.height, 2)])
            text = page.get_text().strip()
            images = page.get_images(full=True)
            drawings = page.get_drawings()
            report["images"] += len(images)
            if not text and not images and not drawings:
                report["blank_pages"].append(number)
            for block in page.get_text("dict")["blocks"]:
                x0, y0, x1, y1 = block["bbox"]
                if x0 < -1 or y0 < -1 or x1 > rect.width + 1 or y1 > rect.height + 1:
                    report["out_of_media_box"].append(number)
                if block.get("type") == 0:
                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            report["fonts_used"].add(span["font"])
                            span_text = normalized(span["text"])
                            if span_text and span_text != str(number) and span["bbox"][3] > rect.height - 15 * mm:
                                report["body_footer_overlap_candidates"].append(number)
            for image in page.get_image_info():
                x0, y0, x1, y1 = image["bbox"]
                if x0 < -1 or y0 < -1 or x1 > rect.width + 1 or y1 > rect.height + 1:
                    report["out_of_media_box"].append(number)
            for drawing in drawings:
                box = drawing["rect"]
                if box.x0 < -1 or box.y0 < -1 or box.x1 > rect.width + 1 or box.y1 > rect.height + 1:
                    report["out_of_media_box"].append(number)
            for font in page.get_fonts(full=True):
                report["font_resources"].add(font[3])
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            path = pages_dir / f"page-{number:02d}.png"
            pix.save(path)
            rendered.append(path)
            report["rendered_pages"] += 1
    for start in range(0, len(rendered), 4):
        group = rendered[start:start + 4]
        thumb_width = 900
        cells = []
        for path in group:
            with PILImage.open(path) as im:
                ratio = thumb_width / im.width
                cells.append((path, im.resize((thumb_width, int(im.height * ratio)))))
        cell_height = max(im.height for _, im in cells) + 40
        sheet = PILImage.new("RGB", (thumb_width * 2, cell_height * 2), "white")
        draw = ImageDraw.Draw(sheet)
        for j, (path, im) in enumerate(cells):
            x = (j % 2) * thumb_width
            y = (j // 2) * cell_height
            sheet.paste(im, (x, y + 30))
            draw.text((x + 10, y + 8), path.stem, fill="black")
        sheet_path = contact_dir / f"contact-{start + 1:02d}-{start + len(group):02d}.jpg"
        sheet.save(sheet_path, quality=90)
        report["contact_sheets"] += 1
    for key in ("out_of_media_box", "body_footer_overlap_candidates"):
        report[key] = sorted(set(report[key]))
    report["font_resources"] = sorted(report["font_resources"])
    report["fonts_used"] = sorted(report["fonts_used"])
    return report


def validate_docx(path: Path) -> dict:
    doc = Document(path)
    sections = []
    for section in doc.sections:
        sections.append({
            "width_mm": round(section.page_width / Mm(1), 2),
            "height_mm": round(section.page_height / Mm(1), 2),
            "left_mm": round(section.left_margin / Mm(1), 2),
            "right_mm": round(section.right_margin / Mm(1), 2),
            "top_mm": round(section.top_margin / Mm(1), 2),
            "bottom_mm": round(section.bottom_margin / Mm(1), 2),
        })
    with zipfile.ZipFile(path) as package:
        document_xml = package.read("word/document.xml")
        styles_xml = package.read("word/styles.xml")
        settings_xml = package.read("word/settings.xml")
        footer_xml = b"".join(package.read(name) for name in package.namelist()
                              if name.startswith("word/footer") and name.endswith(".xml"))
        core_root = ET.fromstring(package.read("docProps/core.xml"))
    body = doc.styles["Report Body"]
    return {
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "inline_images": len(doc.inline_shapes),
        "sections": sections,
        "author": doc.core_properties.author,
        "last_modified_by": doc.core_properties.last_modified_by,
        "metadata_scrubbed": len(core_root) == 0,
        "times_new_roman_declared": b"Times New Roman" in styles_xml and b"Times New Roman" in document_xml,
        "body_style": {
            "font_name": body.font.name,
            "font_size_pt": body.font.size.pt if body.font.size else None,
            "line_spacing": body.paragraph_format.line_spacing,
            "first_line_indent_mm": round(body.paragraph_format.first_line_indent / Mm(1), 2),
        },
        "toc_field_present": b"TOC" in document_xml,
        "page_number_field_present": b"PAGE" in footer_xml,
        "update_fields_on_open": b"updateFields" in settings_xml,
        "pagination_verified": False,
        "toc_field_update_required": True,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--report", type=Path, default=DEFAULT_REPORT)
    parser.add_argument("--fields", type=Path, default=DEFAULT_FIELDS)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--font-dir", type=Path,
                        help="Optional directory with legally available Times New Roman TTF files")
    args = parser.parse_args()

    report_path = args.report.resolve()
    fields_path = args.fields.resolve()
    output_dir = args.output_dir.resolve()
    try:
        output_dir.relative_to(REPO_ROOT)
    except ValueError:
        pass
    else:
        parser.error("Output directory must be outside the repository")
    if output_dir.exists() and any(output_dir.iterdir()):
        parser.error("Output directory must be absent or empty; inputs are never overwritten")
    output_dir.mkdir(parents=True, exist_ok=True)

    inputs = {"report": report_path, "fields": fields_path}
    before = {role: sha256(path) for role, path in inputs.items()}
    fields = load_fields(fields_path)
    status, identity_missing, acceptance_missing = choose_status(fields)
    markdown, skipped = merge_fields(report_path.read_text(encoding="utf-8"), fields)
    font = register_fonts(args.font_dir.resolve() if args.font_dir else None)
    styles = make_styles(font)
    table_widths.counter = 1
    story, warnings = build_story(markdown, report_path, styles, font)
    raster_images = []
    for index, item in enumerate((value for value in story if isinstance(value, ReportImage)), start=1):
        role = f"image_{index}"
        original_path = item.source_path
        inputs[role] = original_path
        before[role] = sha256(original_path)
        sidecar = original_path.with_suffix(".json")
        sidecar_data = {}
        if sidecar.is_file():
            sidecar_data = json.loads(sidecar.read_text(encoding="utf-8"))
            sidecar_role = f"{role}_sidecar"
            inputs[sidecar_role] = sidecar
            before[sidecar_role] = sha256(sidecar)
        with PILImage.open(original_path) as source_image:
            input_metadata = dict(source_image.info)
            cleaned_image = source_image.copy()
        if cleaned_image.mode not in ("RGB", "RGBA", "L", "LA", "P"):
            cleaned_image = cleaned_image.convert("RGB")
        cleaned_path = output_dir / f"{role}.png"
        cleaned_image.save(cleaned_path, format="PNG", optimize=True)
        with PILImage.open(cleaned_path) as cleaned:
            output_metadata = dict(cleaned.info)
            pixels = list(cleaned.size)
        item.source_path = cleaned_path
        item._file = str(cleaned_path)
        times_declared = sidecar_data.get("times_new_roman_declared") is True
        if not times_declared:
            warnings.append(f"Raster font is not verified as Times New Roman: {role}")
        raster_images.append({
            "image": role,
            "output_name": cleaned_path.name,
            "output_sha256": sha256(cleaned_path),
            "pixels": pixels,
            "input_metadata": input_metadata,
            "output_metadata": output_metadata,
            "metadata_scrubbed": not output_metadata,
            "declared_font_family": sidecar_data.get("declared_font_family"),
            "times_new_roman_declared": times_declared,
            "font_declaration_not_visual_proof": True,
            "visual_acceptance": sidecar_data.get("visual_acceptance", "PENDING"),
        })

    docx_path = output_dir / "report_working.docx"
    pdf_path = output_dir / "report_layout_mockup.pdf"
    build_docx(story, docx_path)
    build_pdf(story, pdf_path, font)
    docx_check = validate_docx(docx_path)
    pdf_check = render_pdf_pages(pdf_path, output_dir)

    after = {role: sha256(path) for role, path in inputs.items()}
    unchanged = before == after
    with fitz.open(pdf_path) as pdf:
        all_text = normalized(" ".join(page.get_text() for page in pdf))
    required_text = [
        "Раздел 1. Общие сведения", "Раздел 2. Краткая характеристика медицинской организации",
        "Раздел 3. Сводные показатели и организация деятельности за 2023–2025 годы",
        "Раздел 4. Профессиональный рост и научно-методическая работа",
        "Раздел 5. Заключение: выводы и предложения", "Таблица 4.", "Рисунок 1.",
    ]
    missing_text = [value for value in required_text if normalized(value) not in all_text]
    page_count = pdf_check["pages"]
    manifest = {
        "schema_version": 2,
        "edition": "v0.5.2",
        "status": status,
        "ready_for_submission": False,
        "general_acceptance": "REQUIRED_AND_NOT_PERFORMED",
        "identity_fields_missing": identity_missing,
        "acceptance_fields_missing": acceptance_missing,
        "skipped_insertions": skipped,
        "warnings": warnings + (["PDF font is not Times New Roman"] if not font["times_new_roman"] else []),
        "network_used": False,
        "inputs_unchanged": unchanged,
        "input_sha256_before": before,
        "input_sha256_after": after,
        "font": font,
        "raster_images": raster_images,
        "docx": docx_check,
        "pdf": pdf_check,
        "pdf_required_text_missing": missing_text,
        "pdf_page_count_within_25_30_target": 25 <= page_count <= 30,
        "visual_review_status": "PENDING_HUMAN_REVIEW_OF_EVERY_RENDERED_PAGE; PDF_IS_REPORTLAB_LAYOUT_MOCKUP_NOT_WORD_EXPORT",
        "outputs": {
            "docx": {"name": docx_path.name, "sha256": sha256(docx_path)},
            "pdf": {"name": pdf_path.name, "sha256": sha256(pdf_path)},
        },
    }
    manifest_path = output_dir / "build_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "status": status,
        "output_dir": str(output_dir),
        "pages": page_count,
        "identity_fields_missing": identity_missing,
        "acceptance_fields_missing": acceptance_missing,
        "skipped_insertion_blocks": len(skipped),
        "warnings": manifest["warnings"],
        "inputs_unchanged": unchanged,
        "pdf_required_text_missing": missing_text,
        "visual_review_status": manifest["visual_review_status"],
    }, ensure_ascii=False, indent=2))
    return 0 if unchanged and not missing_text else 2


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"BUILD FAILED: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise
