#!/usr/bin/env python3
"""Create the aggregate plan/fact chart offline without overwriting any input.

The output must be outside the repository and must not already exist. The figure's
physical width matches its intended 160 mm print width, so 12–14 pt fonts remain
12–14 pt in the report. A JSON sidecar records the declared font and source values.
"""
from __future__ import annotations

import argparse
import hashlib
import json
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from PIL import Image

YEARS = (2023, 2024, 2025)
PLAN = (16344, 16751, 23122)
FACT = (19474, 18349, 26303)
REPO_ROOT = Path(__file__).resolve().parents[2]


def ratios() -> tuple[str, ...]:
    values = []
    for fact, plan in zip(FACT, PLAN):
        value = Decimal(fact) / Decimal(plan) * 100
        rounded = value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        values.append(f"{rounded}%".replace(".", ","))
    return tuple(values)


def spaced(value: int) -> str:
    return f"{value:,}".replace(",", " ")


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def configure_font(font_dir: Path | None) -> tuple[str, dict[str, str], bool]:
    if font_dir is None:
        return "DejaVu Serif", {}, False
    files = {
        "regular": font_dir / "times.ttf",
        "bold": font_dir / "timesbd.ttf",
        "italic": font_dir / "timesi.ttf",
        "bold_italic": font_dir / "timesbi.ttf",
    }
    missing = [path.name for path in files.values() if not path.is_file()]
    if missing:
        raise FileNotFoundError(f"Missing font files: {missing}")
    for path in files.values():
        font_manager.fontManager.addfont(str(path))
    return "Times New Roman", {key: path.name for key, path in files.items()}, True


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True, help="New PNG path outside the repository")
    parser.add_argument("--font-dir", type=Path, help="Directory with licensed Times New Roman TTF files")
    args = parser.parse_args()
    output = args.output.resolve()
    sidecar = output.with_suffix(".json")
    try:
        output.relative_to(REPO_ROOT)
    except ValueError:
        pass
    else:
        parser.error("Chart output must be outside the repository")
    if output.suffix.lower() != ".png":
        parser.error("Output must have a .png extension")
    if output.exists() or sidecar.exists():
        parser.error("Refusing to overwrite an existing PNG or JSON sidecar")
    family, font_files, is_times = configure_font(args.font_dir.resolve() if args.font_dir else None)
    output.parent.mkdir(parents=True, exist_ok=True)

    plt.rcParams.update({
        "font.family": family,
        "font.size": 12,
        "axes.titlesize": 14,
        "axes.labelsize": 12,
        "xtick.labelsize": 12,
        "ytick.labelsize": 12,
        "legend.fontsize": 12,
    })
    fig, ax = plt.subplots(figsize=(6.3, 3.9))
    fig.subplots_adjust(left=0.18, right=0.98, top=0.70, bottom=0.25)
    x = list(range(len(YEARS)))
    width = 0.34
    plan_bars = ax.bar([value - width / 2 for value in x], PLAN, width,
                       label="План", color="#9aa7b2", edgecolor="#34454f")
    fact_bars = ax.bar([value + width / 2 for value in x], FACT, width,
                       label="Факт", color="#316b83", edgecolor="#34454f")
    fig.suptitle("Диспансерные осмотры: план и факт", y=0.95, fontsize=14, fontweight="bold")
    ax.set_xticks(x, [str(value) for value in YEARS])
    ax.set_ylabel("Число осмотров")
    ax.set_ylim(0, 34000)
    ax.set_yticks(range(0, 30001, 5000))
    ax.grid(axis="y", alpha=0.25, linewidth=0.7)
    ax.set_axisbelow(True)
    ax.spines[["top", "right"]].set_visible(False)
    fig.legend(handles=(plan_bars, fact_bars), frameon=False,
               loc="upper center", bbox_to_anchor=(0.5, 0.86), ncol=2)
    fig.text(0.5, 0.755, "Над парами столбцов — отношение факт/план",
             ha="center", va="center", fontsize=12)
    for bars in (plan_bars, fact_bars):
        for bar in bars:
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 650,
                    spaced(int(bar.get_height())), ha="center", va="bottom", fontsize=12)
    for index, ratio in enumerate(ratios()):
        ax.text(index, 33000, ratio, ha="center", va="center",
                fontsize=12, fontweight="bold")
    fig.text(0.5, 0.025,
             "Абсолютные числа; факт/план — не охват населения\nи не эффект мероприятия.",
             ha="center", va="bottom", fontsize=12, linespacing=1.5)
    temporary = output.with_suffix(".tmp.png")
    fig.savefig(temporary, dpi=300, facecolor="white")
    plt.close(fig)
    with Image.open(temporary) as image:
        image.save(output, format="PNG", optimize=True)
    temporary.unlink()
    with Image.open(output) as image:
        width_px, height_px = image.size
        png_metadata = dict(image.info)
    record = {
        "schema_version": 1,
        "source": "Aggregate plan/fact values printed in report table 1",
        "years": YEARS,
        "plan": PLAN,
        "fact": FACT,
        "fact_over_plan_percent": ratios(),
        "intended_print_width_mm": 160,
        "figure_width_mm": 160.02,
        "base_font_pt": 12,
        "title_font_pt": 14,
        "declared_font_family": family,
        "times_new_roman_declared": is_times,
        "font_files": font_files,
        "pixels": [width_px, height_px],
        "png_metadata": png_metadata,
        "png_sha256": sha256(output),
        "visual_acceptance": "PENDING",
    }
    sidecar.write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"output": str(output), "sidecar": str(sidecar), **record}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
