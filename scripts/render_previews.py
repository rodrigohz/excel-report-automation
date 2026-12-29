"""Render PNG previews of the sample inputs and generated reports."""

from __future__ import annotations

import csv
import shutil
import subprocess
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"
SAMPLES = ROOT / "samples"
TMP = ROOT / ".preview-tmp"

NAVY = (27, 54, 93)
TEAL = (42, 111, 127)
SLATE = (51, 65, 85)
PALE = (244, 247, 250)
WHITE = (255, 255, 255)
LINE = (214, 222, 232)


def main() -> None:
    EXAMPLES.mkdir(parents=True, exist_ok=True)
    if TMP.exists():
        shutil.rmtree(TMP)
    TMP.mkdir()

    _render_before_table()
    _pdf_to_pngs(EXAMPLES / "management_report.pdf", EXAMPLES / "preview_pdf", max_pages=2)
    _excel_to_pngs(EXAMPLES / "management_report.xlsx")
    shutil.rmtree(TMP)
    print(f"Wrote previews to {EXAMPLES}")


def _render_before_table() -> None:
    west_rows = list(csv.reader((SAMPLES / "west_sales_feb.csv").open(encoding="utf-8")))
    south = load_workbook(SAMPLES / "south_sales_q1_export.xlsx", data_only=True).active
    south_preview = []
    for row in south.iter_rows(min_row=1, max_row=8, max_col=8, values_only=True):
        south_preview.append(["" if cell is None else str(cell) for cell in row])

    image = Image.new("RGB", (1400, 860), WHITE)
    draw = ImageDraw.Draw(image)
    title_font = _font(28, bold=True)
    label_font = _font(16, bold=True)
    body_font = _font(14)
    small_font = _font(13)

    draw.rectangle((0, 0, 1400, 64), fill=NAVY)
    draw.text((28, 18), "Before: messy source files", font=title_font, fill=WHITE)

    draw.text(
        (28, 84),
        "west_sales_feb.csv  ·  inconsistent region names and currency strings",
        font=label_font,
        fill=TEAL,
    )
    _draw_table(
        draw,
        west_rows[:8],
        origin=(28, 116),
        font=small_font,
        col_widths=[110, 100, 100, 150, 110, 70, 90, 100],
    )

    draw.text(
        (28, 430),
        "south_sales_q1_export.xlsx  ·  title rows, mixed dates, currency text",
        font=label_font,
        fill=TEAL,
    )
    _draw_table(
        draw,
        south_preview,
        origin=(28, 462),
        font=small_font,
        col_widths=[130, 100, 120, 150, 150, 90, 80, 120],
    )

    draw.text(
        (28, 820),
        "Fictional sample data for Harbor & Pine Supply Co.",
        font=body_font,
        fill=SLATE,
    )
    image.save(EXAMPLES / "preview_before.png", optimize=True)


def _draw_table(draw, rows, origin, font, col_widths) -> None:
    x0, y0 = origin
    row_h = 32
    for r, row in enumerate(rows):
        x = x0
        y = y0 + r * row_h
        fill = TEAL if r == 0 and any(cell.lower() in {"date", "sale date"} for cell in row) else (
            PALE if r % 2 == 0 else WHITE
        )
        if r < 3 and not any(cell.lower() in {"date", "sale date", "order date"} for cell in row):
            fill = (253, 236, 236) if r < 2 else WHITE
        text_fill = WHITE if fill == TEAL else SLATE
        for c, width in enumerate(col_widths):
            value = row[c] if c < len(row) else ""
            draw.rectangle((x, y, x + width, y + row_h), fill=fill, outline=LINE)
            label = _clip(str(value), width - 10, font)
            draw.text((x + 6, y + 8), label, font=font, fill=text_fill)
            x += width


def _clip(text: str, max_width: int, font: ImageFont.ImageFont) -> str:
    if font.getlength(text) <= max_width:
        return text
    while text and font.getlength(text + "…") > max_width:
        text = text[:-1]
    return text + "…"


def _pdf_to_pngs(pdf_path: Path, prefix: Path, max_pages: int) -> None:
    subprocess.run(
        [
            "pdftoppm",
            "-png",
            "-r",
            "140",
            "-f",
            "1",
            "-l",
            str(max_pages),
            str(pdf_path),
            str(prefix),
        ],
        check=True,
    )
    # pdftoppm writes prefix-1.png, prefix-2.png
    for index in range(1, max_pages + 1):
        src = Path(f"{prefix}-{index}.png")
        dest = EXAMPLES / f"{prefix.name}_page{index}.png"
        if src.exists():
            src.replace(dest)


def _excel_to_pngs(xlsx_path: Path) -> None:
    subprocess.run(
        [
            "soffice",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(TMP),
            str(xlsx_path),
        ],
        check=True,
        capture_output=True,
    )
    pdf_path = TMP / "management_report.pdf"
    subprocess.run(
        ["pdftoppm", "-png", "-r", "130", str(pdf_path), str(TMP / "excel")],
        check=True,
    )
    pages = sorted(TMP.glob("excel-*.png"))
    if not pages:
        raise RuntimeError("LibreOffice conversion produced no preview pages.")
    # First page is the Summary sheet in this workbook's print layout.
    Image.open(pages[0]).save(EXAMPLES / "preview_excel_summary.png", optimize=True)
    if len(pages) > 1:
        Image.open(pages[1]).save(EXAMPLES / "preview_excel_data.png", optimize=True)

    Image.open(pages[-1]).save(EXAMPLES / "preview_excel_quality.png", optimize=True)


def _font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"
        if bold
        else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
        if bold
        else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


if __name__ == "__main__":
    main()
