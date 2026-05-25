"""Markdown-Dokumentation als gut formatiertes PDF erzeugen."""
from pathlib import Path
import re

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    ListFlowable,
    ListItem,
    Paragraph,
    Preformatted,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

BASE = Path(__file__).resolve().parent
MD_PATH = BASE / "OneDrive-SharePoint-Sync-Ansatz.md"
PDF_PATH = BASE / "OneDrive-SharePoint-Sync-Ansatz.pdf"
FONT_DIR = Path(r"C:\Windows\Fonts")

FONT = "DocArial"
FONT_BOLD = "DocArial-Bold"


def register_fonts() -> None:
    pdfmetrics.registerFont(TTFont(FONT, str(FONT_DIR / "arial.ttf")))
    pdfmetrics.registerFont(TTFont(FONT_BOLD, str(FONT_DIR / "arialbd.ttf")))


def md_inline_to_xml(text: str) -> str:
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    text = re.sub(r"`(.+?)`", r'<font name="Courier">\1</font>', text)
    text = re.sub(
        r"\[(.+?)\]\((.+?)\)",
        r'<a href="\2" color="blue">\1</a>',
        text,
    )
    return text


def parse_table_row(line: str) -> list[str]:
    parts = [c.strip() for c in line.strip().strip("|").split("|")]
    return [md_inline_to_xml(p) for p in parts]


def is_table_separator(line: str) -> bool:
    return bool(re.match(r"^\|[\s\-:|]+\|$", line.strip()))


def build_styles():
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle(
            "DocTitle",
            parent=base["Heading1"],
            fontName=FONT_BOLD,
            fontSize=18,
            spaceAfter=12,
            textColor=colors.HexColor("#1a365d"),
        ),
        "h2": ParagraphStyle(
            "DocH2",
            parent=base["Heading2"],
            fontName=FONT_BOLD,
            fontSize=14,
            spaceBefore=14,
            spaceAfter=8,
            textColor=colors.HexColor("#2c5282"),
        ),
        "h3": ParagraphStyle(
            "DocH3",
            parent=base["Heading3"],
            fontName=FONT_BOLD,
            fontSize=12,
            spaceBefore=10,
            spaceAfter=6,
        ),
        "body": ParagraphStyle(
            "DocBody",
            parent=base["Normal"],
            fontName=FONT,
            fontSize=10.5,
            leading=14,
            alignment=TA_LEFT,
            spaceAfter=6,
        ),
        "bullet": ParagraphStyle(
            "DocBullet",
            parent=base["Normal"],
            fontName=FONT,
            fontSize=10.5,
            leading=14,
            leftIndent=12,
            spaceAfter=4,
        ),
        "code": ParagraphStyle(
            "DocCode",
            parent=base["Code"],
            fontName="Courier",
            fontSize=9,
            leading=12,
            backColor=colors.HexColor("#f0f4f8"),
            borderPadding=6,
            spaceAfter=8,
        ),
        "meta": ParagraphStyle(
            "DocMeta",
            parent=base["Normal"],
            fontName=FONT,
            fontSize=9,
            textColor=colors.grey,
            spaceAfter=12,
        ),
    }


def make_table(rows: list[list[str]], col_widths: list[float] | None = None) -> Table:
    usable = 17 * cm
    if col_widths is None:
        n = len(rows[0])
        col_widths = [usable / n] * n
    table = Table(rows, colWidths=col_widths, repeatRows=1)
    table.setStyle(
        TableStyle(
            [
                ("FONT", (0, 0), (-1, 0), FONT_BOLD, 10),
                ("FONT", (0, 1), (-1, -1), FONT, 9.5),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e2e8f0")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#1a365d")),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e0")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    return table


def table_to_flowable(table_lines: list[str], styles) -> Table:
    data_rows = []
    for line in table_lines:
        if is_table_separator(line):
            continue
        cells = parse_table_row(line)
        data_rows.append([Paragraph(c, styles["body"]) for c in cells])

    ncols = len(data_rows[0])
    if ncols == 2:
        widths = [5.5 * cm, 11.5 * cm]
    elif ncols == 3:
        widths = [4 * cm, 5 * cm, 8 * cm]
    else:
        widths = [17 * cm / ncols] * ncols
    return make_table(data_rows, widths)


def parse_markdown_to_story(text: str, styles) -> list:
    story = []
    lines = text.splitlines()
    i = 0

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        if stripped == "---":
            story.append(Spacer(1, 0.15 * cm))
            i += 1
            continue

        if stripped.startswith("```"):
            code_lines = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            i += 1
            story.append(
                Preformatted(
                    "\n".join(code_lines),
                    styles["code"],
                    maxLineLength=90,
                )
            )
            story.append(Spacer(1, 0.2 * cm))
            continue

        if stripped.startswith("|"):
            table_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                table_lines.append(lines[i])
                i += 1
            story.append(table_to_flowable(table_lines, styles))
            story.append(Spacer(1, 0.25 * cm))
            continue

        if stripped.startswith("# "):
            story.append(Paragraph(md_inline_to_xml(stripped[2:]), styles["title"]))
            i += 1
            continue

        if stripped.startswith("## "):
            story.append(Paragraph(md_inline_to_xml(stripped[3:]), styles["h2"]))
            i += 1
            continue

        if stripped.startswith("### "):
            story.append(Paragraph(md_inline_to_xml(stripped[4:]), styles["h3"]))
            i += 1
            continue

        if re.match(r"^\d+\.\s", stripped):
            items = []
            while i < len(lines) and re.match(r"^\d+\.\s", lines[i].strip()):
                item_text = re.sub(r"^\d+\.\s*", "", lines[i].strip())
                items.append(
                    ListItem(
                        Paragraph(md_inline_to_xml(item_text), styles["bullet"]),
                        leftIndent=12,
                    )
                )
                i += 1
            story.append(ListFlowable(items, bulletType="1", start="1"))
            story.append(Spacer(1, 0.15 * cm))
            continue

        if stripped.startswith("- "):
            items = []
            while i < len(lines) and lines[i].strip().startswith("- "):
                item_text = lines[i].strip()[2:]
                items.append(
                    ListItem(
                        Paragraph(md_inline_to_xml(item_text), styles["bullet"]),
                        leftIndent=12,
                    )
                )
                i += 1
            story.append(ListFlowable(items, bulletType="bullet"))
            story.append(Spacer(1, 0.15 * cm))
            continue

        if stripped.startswith("*") and stripped.endswith("*"):
            story.append(Paragraph(md_inline_to_xml(stripped.strip("*")), styles["meta"]))
            i += 1
            continue

        para_lines = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if (
                not nxt
                or nxt.startswith("#")
                or nxt.startswith("|")
                or nxt.startswith("- ")
                or nxt.startswith("```")
                or nxt == "---"
                or re.match(r"^\d+\.\s", nxt)
            ):
                break
            para_lines.append(nxt)
            i += 1
        story.append(Paragraph(md_inline_to_xml(" ".join(para_lines)), styles["body"]))

    return story


def build_pdf() -> None:
    register_fonts()
    styles = build_styles()
    text = MD_PATH.read_text(encoding="utf-8")

    doc = SimpleDocTemplate(
        str(PDF_PATH),
        pagesize=A4,
        leftMargin=2 * cm,
        rightMargin=2 * cm,
        topMargin=2 * cm,
        bottomMargin=2 * cm,
        title="OneDrive/SharePoint-Sync – PimcoreImport",
        author="PimcoreImport",
    )

    story = parse_markdown_to_story(text, styles)
    doc.build(story)


if __name__ == "__main__":
    build_pdf()
    print(f"Erstellt: {PDF_PATH}")
