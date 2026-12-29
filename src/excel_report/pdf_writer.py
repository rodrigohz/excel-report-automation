"""Write a two-page PDF summary with a matplotlib chart."""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    Image,
    KeepTogether,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from excel_report.aggregate import ReportTables
from excel_report.config import ReportConfig
from excel_report.quality import QualityLog

NAVY = colors.HexColor("#1B365D")
TEAL = colors.HexColor("#2A6F7F")
SLATE = colors.HexColor("#334155")
PALE = colors.HexColor("#F4F7FA")
LINE = colors.HexColor("#D6DEE8")
WHITE = colors.white


def write_pdf_report(
    path: Path,
    *,
    config: ReportConfig,
    tables: ReportTables,
    quality: QualityLog,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    chart_bytes = _month_chart(tables)
    styles = _styles()

    doc = SimpleDocTemplate(
        str(path),
        pagesize=letter,
        leftMargin=0.65 * inch,
        rightMargin=0.65 * inch,
        topMargin=0.7 * inch,
        bottomMargin=0.65 * inch,
        title=f"{config.company_name} — {config.report_title}",
        author="Redglare Consulting",
    )

    story = [
        Paragraph(config.company_name, styles["company"]),
        Paragraph(f"{config.report_title}  ·  {tables.period_label}", styles["subtitle"]),
        Paragraph(
            f"Generated {datetime.now().strftime('%d %b %Y')}  ·  Fictional sample data  ·  USD",
            styles["meta"],
        ),
        Spacer(1, 10),
        _kpi_table(tables),
        Spacer(1, 8),
        Paragraph(
            f"Top region: <b>{tables.kpis['top_region']}</b> &nbsp;&nbsp; "
            f"Top category: <b>{tables.kpis['top_category']}</b> &nbsp;&nbsp; "
            f"Units sold: <b>{tables.kpis['units']:,.0f}</b>",
            styles["body"],
        ),
        Spacer(1, 10),
        Paragraph("Revenue and expenses by month", styles["section"]),
        Image(chart_bytes, width=7.1 * inch, height=3.15 * inch),
        Spacer(1, 8),
        KeepTogether(
            [
                Paragraph("Monthly performance", styles["section"]),
                _month_table(tables),
            ]
        ),
        Spacer(1, 14),
        KeepTogether(
            [
                Paragraph("Revenue by region", styles["section"]),
                _simple_table(
                    ["Region", "Revenue", "Orders", "Units"],
                    [
                        [
                            row["region"],
                            _money(row["revenue"]),
                            f"{int(row['orders']):,}",
                            f"{row['units']:,.0f}",
                        ]
                        for row in tables.by_region.to_dict(orient="records")
                    ],
                ),
            ]
        ),
        Spacer(1, 12),
        KeepTogether(
            [
                Paragraph("Revenue by category", styles["section"]),
                _simple_table(
                    ["Category", "Revenue", "Units"],
                    [
                        [row["category"], _money(row["revenue"]), f"{row['units']:,.0f}"]
                        for row in tables.by_category.to_dict(orient="records")
                    ],
                ),
            ]
        ),
        Spacer(1, 12),
        KeepTogether(
            [
                Paragraph("Top products", styles["section"]),
                _simple_table(
                    ["Category", "Product", "Revenue", "Units"],
                    [
                        [
                            row["category"],
                            row["product"],
                            _money(row["revenue"]),
                            f"{row['units']:,.0f}",
                        ]
                        for row in tables.by_product.head(8).to_dict(orient="records")
                    ],
                ),
            ]
        ),
        Spacer(1, 12),
        Paragraph("Data quality", styles["section"]),
        Paragraph(_quality_blurb(quality), styles["body"]),
        Spacer(1, 6),
        _simple_table(
            ["Check", "Count"],
            [
                [row["Check"], f"{int(row['Count']):,}"]
                for row in quality.summary_frame().to_dict(orient="records")
            ],
            col_widths=[5.4 * inch, 1.6 * inch],
        ),
    ]

    doc.build(story, onFirstPage=_footer, onLaterPages=_footer)


def _styles() -> dict[str, ParagraphStyle]:
    base = getSampleStyleSheet()
    return {
        "company": ParagraphStyle(
            "company",
            parent=base["Title"],
            fontName="Times-Bold",
            fontSize=18,
            textColor=NAVY,
            alignment=TA_LEFT,
            spaceAfter=2,
        ),
        "subtitle": ParagraphStyle(
            "subtitle",
            parent=base["Normal"],
            fontName="Times-Bold",
            fontSize=12,
            textColor=TEAL,
            spaceAfter=2,
        ),
        "meta": ParagraphStyle(
            "meta",
            parent=base["Normal"],
            fontName="Times-Italic",
            fontSize=9,
            textColor=SLATE,
            spaceAfter=4,
        ),
        "section": ParagraphStyle(
            "section",
            parent=base["Heading2"],
            fontName="Times-Bold",
            fontSize=12,
            textColor=NAVY,
            spaceBefore=2,
            spaceAfter=6,
        ),
        "body": ParagraphStyle(
            "body",
            parent=base["Normal"],
            fontName="Times-Roman",
            fontSize=10,
            textColor=SLATE,
            leading=13,
        ),
        "kpi_label": ParagraphStyle(
            "kpi_label",
            parent=base["Normal"],
            fontName="Times-Bold",
            fontSize=8,
            textColor=WHITE,
            alignment=TA_LEFT,
        ),
        "kpi_value": ParagraphStyle(
            "kpi_value",
            parent=base["Normal"],
            fontName="Times-Bold",
            fontSize=11,
            textColor=NAVY,
            alignment=TA_LEFT,
        ),
        "footer": ParagraphStyle(
            "footer",
            parent=base["Normal"],
            fontName="Times-Roman",
            fontSize=8,
            textColor=SLATE,
            alignment=TA_RIGHT,
        ),
    }


def _kpi_table(tables: ReportTables) -> Table:
    styles = _styles()
    items = [
        ("TOTAL REVENUE", _money(tables.kpis["total_revenue"])),
        ("TOTAL EXPENSES", _money(tables.kpis["total_expenses"])),
        ("NET RESULT", _money(tables.kpis["net_result"])),
        ("MARGIN", f"{tables.kpis['margin']:.1%}"),
        ("ORDERS", f"{int(tables.kpis['orders']):,}"),
        ("AVG ORDER", _money(tables.kpis["avg_order_value"])),
    ]
    labels = [Paragraph(label, styles["kpi_label"]) for label, _ in items]
    values = [Paragraph(value, styles["kpi_value"]) for _, value in items]
    table = Table([labels, values], colWidths=[1.18 * inch] * 6)
    table.hAlign = "LEFT"
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), NAVY),
                ("BACKGROUND", (0, 1), (-1, 1), PALE),
                ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, 0), 5),
                ("BOTTOMPADDING", (0, 0), (-1, 0), 5),
                ("TOPPADDING", (0, 1), (-1, 1), 7),
                ("BOTTOMPADDING", (0, 1), (-1, 1), 7),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BOX", (0, 0), (-1, -1), 0.4, NAVY),
                ("LINEAFTER", (0, 0), (-2, -1), 0.3, LINE),
            ]
        )
    )
    return table


def _month_table(tables: ReportTables) -> Table:
    rows = [
        [
            row["month"],
            _money(row["revenue"]),
            _money(row["expenses"]),
            _money(row["profit"]),
            f"{row['margin']:.1%}",
            f"{int(row['orders']):,}",
        ]
        for row in tables.by_month.to_dict(orient="records")
    ]
    return _simple_table(["Month", "Revenue", "Expenses", "Profit", "Margin", "Orders"], rows)


def _simple_table(
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
) -> Table:
    data = [headers, *rows] if rows else [headers, ["—"] * len(headers)]
    table = Table(data, colWidths=col_widths, repeatRows=1)
    table.hAlign = "LEFT"
    style_commands = [
        ("BACKGROUND", (0, 0), (-1, 0), TEAL),
        ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
        ("FONTNAME", (0, 0), (-1, 0), "Times-Bold"),
        ("FONTNAME", (0, 1), (-1, -1), "Times-Roman"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("TEXTCOLOR", (0, 1), (-1, -1), SLATE),
        ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("BACKGROUND", (0, 1), (-1, -1), WHITE),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, PALE]),
        ("GRID", (0, 0), (-1, -1), 0.3, LINE),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]
    table.setStyle(TableStyle(style_commands))
    return table


def _month_chart(tables: ReportTables) -> BytesIO:
    figure, axis = plt.subplots(figsize=(8.4, 3.6), dpi=140)
    months = tables.by_month["month"].tolist()
    x = range(len(months))
    width = 0.38
    revenue = tables.by_month["revenue"].tolist()
    expenses = tables.by_month["expenses"].tolist()
    axis.bar([i - width / 2 for i in x], revenue, width=width, color="#1B365D", label="Revenue")
    axis.bar([i + width / 2 for i in x], expenses, width=width, color="#2A6F7F", label="Expenses")
    axis.set_xticks(list(x), months)
    axis.set_ylabel("USD")
    axis.yaxis.set_major_formatter(plt.FuncFormatter(lambda value, _: f"${value:,.0f}"))
    axis.legend(frameon=False, loc="upper right")
    peak = max([*revenue, *expenses, 1])
    axis.set_ylim(0, peak * 1.22)
    axis.spines["top"].set_visible(False)
    axis.spines["right"].set_visible(False)
    axis.grid(axis="y", linestyle=":", alpha=0.5)
    figure.tight_layout()
    buffer = BytesIO()
    figure.savefig(buffer, format="png")
    plt.close(figure)
    buffer.seek(0)
    return buffer


def _quality_blurb(quality: QualityLog) -> str:
    rejected = int(quality.stats.get("rows_rejected", 0))
    duplicates = int(quality.stats.get("duplicates_removed", 0))
    blanks = int(quality.stats.get("blank_rows_skipped", 0))
    kept = int(quality.stats.get("sales_rows_kept", 0))
    return (
        f"The cleaner kept <b>{kept:,}</b> sales rows after skipping <b>{blanks:,}</b> blank rows, "
        f"removing <b>{duplicates:,}</b> duplicates, and rejecting <b>{rejected:,}</b> rows that "
        "could not be trusted. The Excel workbook lists every exception "
        "with the source file and row."
    )


def _money(value: object) -> str:
    return f"${float(value):,.2f}"


def _footer(canvas, doc) -> None:  # noqa: ANN001
    canvas.saveState()
    canvas.setStrokeColor(NAVY)
    canvas.setLineWidth(1)
    canvas.line(0.65 * inch, 0.48 * inch, letter[0] - 0.65 * inch, 0.48 * inch)
    canvas.setFont("Times-Roman", 8)
    canvas.setFillColor(SLATE)
    canvas.drawString(
        0.65 * inch,
        0.32 * inch,
        "Harbor & Pine Supply Co.  ·  Sample management report",
    )
    canvas.drawRightString(letter[0] - 0.65 * inch, 0.32 * inch, f"Page {doc.page}")
    canvas.restoreState()
