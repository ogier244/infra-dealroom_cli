"""
pdf_generator.py — compile all project data into a formatted PDF report.

Sections:
  1. Cover page  (white, professional header bar)
  2. Project overview (summary, highlights)
  3. Technology & business model
  4. Development status        ← page break before this
  5. Financial metrics (tables + year-accurate charts)
  6. Document index
"""

import io
import json
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm, cm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    Image as RLImage,
    NextPageTemplate,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    HRFlowable,
)

# ── Palette ───────────────────────────────────────────────────────────────────

ACCENT2    = colors.HexColor("#0066cc")
LIGHT_GREY = colors.HexColor("#f4f6f9")
MID_GREY   = colors.HexColor("#9ca3af")
DARK_GREY  = colors.HexColor("#374151")
WHITE      = colors.white
COVER_BAR  = colors.HexColor("#0d2d5e")   # dark navy bar on cover

PAGE_W, PAGE_H = A4
MARGIN = 2.2 * cm


# ── Styles ────────────────────────────────────────────────────────────────────

def _build_styles():
    base = getSampleStyleSheet()

    def add(name, **kw):
        base.add(ParagraphStyle(name=name, **kw))

    # Cover
    add("CoverTitle",
        fontName="Helvetica-Bold", fontSize=28, textColor=DARK_GREY,
        alignment=TA_CENTER, spaceAfter=3 * mm, leading=34)
    add("CoverType",
        fontName="Helvetica", fontSize=13, textColor=ACCENT2,
        alignment=TA_CENTER, spaceAfter=2 * mm)
    add("CoverMeta",
        fontName="Helvetica", fontSize=10, textColor=DARK_GREY,
        alignment=TA_CENTER, spaceAfter=1.5 * mm)
    add("CoverDisclaimer",
        fontName="Helvetica-Oblique", fontSize=8, textColor=MID_GREY,
        alignment=TA_CENTER)

    # Content
    add("SectionHeader",
        fontName="Helvetica-Bold", fontSize=14, textColor=ACCENT2,
        alignment=TA_LEFT, spaceBefore=6 * mm, spaceAfter=3 * mm)
    add("SubHeader",
        fontName="Helvetica-Bold", fontSize=10, textColor=DARK_GREY,
        alignment=TA_LEFT, spaceBefore=3 * mm, spaceAfter=2 * mm)
    add("Body",
        fontName="Helvetica", fontSize=9.5, textColor=DARK_GREY,
        alignment=TA_JUSTIFY, spaceAfter=2 * mm, leading=14)
    add("BulletItem",
        fontName="Helvetica", fontSize=9.5, textColor=DARK_GREY,
        alignment=TA_LEFT, spaceAfter=1.5 * mm, leftIndent=8, leading=13)
    add("TableHeader",
        fontName="Helvetica-Bold", fontSize=7.5, textColor=WHITE,
        alignment=TA_CENTER)
    add("TableCell",
        fontName="Helvetica", fontSize=7.5, textColor=DARK_GREY,
        alignment=TA_LEFT)
    add("TableCellR",
        fontName="Helvetica", fontSize=7.5, textColor=DARK_GREY,
        alignment=TA_LEFT)

    return base


STYLES = _build_styles()


# ── Page callbacks ────────────────────────────────────────────────────────────

def _cover_page(canvas, doc):
    """White cover with a narrow navy bar at top."""
    canvas.saveState()
    # Top accent bar
    canvas.setFillColor(COVER_BAR)
    canvas.rect(0, PAGE_H - 18 * mm, PAGE_W, 18 * mm, stroke=0, fill=1)
    # Bottom accent bar
    canvas.setFillColor(ACCENT2)
    canvas.rect(0, 0, PAGE_W, 4 * mm, stroke=0, fill=1)
    # "ASSETBASE REPORT" in top bar
    canvas.setFont("Helvetica-Bold", 9)
    canvas.setFillColor(WHITE)
    canvas.drawCentredString(PAGE_W / 2, PAGE_H - 11 * mm, "ASSETBASE REPORT")
    canvas.restoreState()


def _content_page(canvas, doc):
    """Header/footer for all content pages."""
    canvas.saveState()
    canvas.setStrokeColor(ACCENT2)
    canvas.setLineWidth(0.7)
    canvas.line(MARGIN, PAGE_H - 16 * mm, PAGE_W - MARGIN, PAGE_H - 16 * mm)

    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(MID_GREY)
    name = getattr(doc, "_project_name", "")
    canvas.drawString(MARGIN, PAGE_H - 13 * mm, name.upper())
    canvas.drawRightString(PAGE_W - MARGIN, PAGE_H - 13 * mm, "ASSETBASE REPORT")

    canvas.line(MARGIN, 14 * mm, PAGE_W - MARGIN, 14 * mm)
    canvas.drawCentredString(PAGE_W / 2, 10 * mm, f"Page {doc.page}")
    canvas.restoreState()


# ── Financial data helpers ────────────────────────────────────────────────────

def _extract_fin(raw: Any) -> Tuple[List[str], List[float]]:
    """
    Parse a financial metric value (JSON string or dict) into
    (year_labels, values).  Handles both Y1-style and actual-year-style keys.
    Takes at most 10 periods.
    """
    if isinstance(raw, str):
        try:
            d = json.loads(raw)
        except Exception:
            d = {}
    elif isinstance(raw, dict):
        d = raw
    else:
        d = {}

    if not d:
        return [f"Y{i}" for i in range(1, 11)], [0.0] * 10

    sample = str(next(iter(d)))
    if sample.upper().startswith("Y"):
        labels = [f"Y{i}" for i in range(1, 11)]
        vals   = [float(d.get(f"Y{i}", 0) or 0) for i in range(1, 11)]
    else:
        try:
            items = sorted(d.items(), key=lambda x: int(str(x[0]).strip()))
        except ValueError:
            items = list(d.items())
        items  = items[:10]
        labels = [str(k) for k, _ in items]
        vals   = [float(v) if v is not None else 0.0 for _, v in items]
        # pad to 10
        while len(labels) < 10:
            labels.append("")
            vals.append(0.0)

    return labels, vals


def _fmt(v: float) -> str:
    if v == 0:
        return "—"
    if abs(v) >= 1_000_000_000:
        return f"{v/1_000_000_000:.1f}B"
    if abs(v) >= 1_000_000:
        return f"{v/1_000_000:.1f}M"
    if abs(v) >= 1_000:
        return f"{v/1_000:.0f}K"
    return f"{v:.0f}"


def _fmt_m(v: float) -> str:
    """Format a USDm value."""
    return f"USDm {v:,.1f}" if v else "—"


# ── Chart helper ──────────────────────────────────────────────────────────────

def _bar_chart(
    labels: List[str],
    values: List[float],
    title: str,
    color: str = "#0066cc",
    w_mm: float = 80,
    h_mm: float = 52,
) -> Optional[RLImage]:
    # only non-empty labels
    pairs = [(l, v) for l, v in zip(labels, values) if l]
    if not pairs or not any(v for _, v in pairs):
        return None
    lbs, vals = zip(*pairs)

    fig, ax = plt.subplots(figsize=(w_mm / 25.4, h_mm / 25.4))
    x = np.arange(len(lbs))
    ax.bar(x, vals, color=color, width=0.6, zorder=2)
    ax.set_xticks(x)
    ax.set_xticklabels(lbs, fontsize=6.5, rotation=45 if len(lbs) > 6 else 0, ha="right")
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: _fmt(v)))
    ax.tick_params(axis="y", labelsize=6.5)
    ax.set_title(title, fontsize=8, fontweight="bold", pad=5)
    ax.yaxis.grid(True, linestyle="--", alpha=0.4, zorder=1)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format="PNG", dpi=160, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return RLImage(buf, width=w_mm * mm, height=h_mm * mm)


# ── Section builders ──────────────────────────────────────────────────────────

def _cover_section(project_info: Dict) -> List:
    name    = project_info.get("name", "Unnamed Project")
    p_type  = project_info.get("project_type", "")
    country = project_info.get("country", "")
    stage   = project_info.get("stage", "")
    eq      = project_info.get("equity_amount", 0) or 0
    debt    = project_info.get("debt_amount", 0) or 0
    grants  = project_info.get("grants_amount", 0) or 0
    total   = eq + debt + grants
    cod     = project_info.get("cod") or ""
    mwh     = project_info.get("mwh")

    story = [
        Spacer(1, 52 * mm),
        Paragraph(name, STYLES["CoverTitle"]),
        Spacer(1, 2 * mm),
        Paragraph(p_type, STYLES["CoverType"]),
        Spacer(1, 10 * mm),
        HRFlowable(width="50%", thickness=1.5, color=ACCENT2,
                   hAlign="CENTER", spaceAfter=8 * mm),
    ]

    meta_lines = [f"Country: {country}", f"Stage: {stage}"]
    if total:
        meta_lines.append(f"Total Funding Required: {_fmt_m(total)}")
    if mwh:
        meta_lines.append(f"Capacity: {mwh} MWh/MW")
    if cod:
        meta_lines.append(f"COD: {cod}")

    for line in meta_lines:
        story.append(Paragraph(line, STYLES["CoverMeta"]))

    story += [
        Spacer(1, 14 * mm),
        Paragraph("Confidential Investment Analysis Report", STYLES["CoverDisclaimer"]),
        # Switch to Content template before the page break so page 2 is white
        NextPageTemplate("Content"),
        PageBreak(),
    ]
    return story


def _overview_section(project_info: Dict, analysis: Dict) -> List:
    story = [Paragraph("Project Overview", STYLES["SectionHeader"])]
    story.append(HRFlowable(width="100%", thickness=0.5, color=LIGHT_GREY, spaceAfter=3 * mm))

    eq  = project_info.get("equity_amount", 0) or 0
    dbt = project_info.get("debt_amount", 0) or 0
    gr  = project_info.get("grants_amount", 0) or 0
    cod = project_info.get("cod") or "—"
    mwh = project_info.get("mwh")
    offtake = project_info.get("offtake") or "—"

    stats = [
        ["Project Type",  project_info.get("project_type", "—"),  "Stage",     project_info.get("stage", "—")],
        ["Country",       project_info.get("country", "—"),        "Asset Type",project_info.get("asset_type", "—")],
        ["Equity Req.",   _fmt_m(eq),                              "COD",       cod],
        ["Debt Req.",     _fmt_m(dbt),                             "Capacity",  f"{mwh} MWh/MW" if mwh else "—"],
        ["Grants Req.",   _fmt_m(gr),                              "Offtake",   offtake],
    ]

    col_w = [(PAGE_W - 2 * MARGIN) / 4] * 4
    tbl = Table(
        [[Paragraph(r[0], STYLES["SubHeader"]), Paragraph(str(r[1]), STYLES["Body"]),
          Paragraph(r[2], STYLES["SubHeader"]), Paragraph(str(r[3]), STYLES["Body"])]
         for r in stats],
        colWidths=col_w,
    )
    tbl.setStyle(TableStyle([
        ("ROWBACKGROUNDS", (0, 0), (-1, -1), [WHITE, LIGHT_GREY]),
        ("BOX",      (0, 0), (-1, -1), 0.3, MID_GREY),
        ("INNERGRID",(0, 0), (-1, -1), 0.3, colors.HexColor("#e5e7eb")),
        ("TOPPADDING",   (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 4),
        ("LEFTPADDING",  (0, 0), (-1, -1), 6),
    ]))
    story.append(tbl)
    story.append(Spacer(1, 5 * mm))

    # Summary
    summary = (
        analysis.get("project_summary")
        or analysis.get("summary")
        or ""
    )
    if summary and summary != "NA":
        story.append(Paragraph("Summary", STYLES["SubHeader"]))
        story.append(Paragraph(str(summary), STYLES["Body"]))

    # Highlights
    highlights_raw = analysis.get("project_highlights") or analysis.get("highlights", [])
    if isinstance(highlights_raw, str):
        highlights_raw = [h.strip() for h in highlights_raw.split(";") if h.strip()]
    highlights = [h for h in (highlights_raw or []) if h and h != "NA"]

    if highlights:
        story.append(Spacer(1, 3 * mm))
        story.append(Paragraph("Key Highlights", STYLES["SubHeader"]))
        for h in highlights:
            story.append(Paragraph(f"• {h}", STYLES["BulletItem"]))

    return story


def _technology_section(analysis: Dict) -> List:
    story = [Paragraph("Technology & Business Model", STYLES["SectionHeader"])]
    story.append(HRFlowable(width="100%", thickness=0.5, color=LIGHT_GREY, spaceAfter=3 * mm))

    tech = (
        analysis.get("technology_description")
        or analysis.get("technology")
        or (analysis.get("project_info") or {}).get("technology_description", "")
    )
    if tech and tech != "NA":
        story.append(Paragraph("Technology", STYLES["SubHeader"]))
        story.append(Paragraph(str(tech), STYLES["Body"]))

    biz = (analysis.get("project_info") or {}).get("business_model", "")
    if biz and biz != "NA":
        story.append(Paragraph("Business Model", STYLES["SubHeader"]))
        story.append(Paragraph(str(biz), STYLES["Body"]))

    loc_name  = (analysis.get("project_info") or {}).get("location_name", "")
    loc_notes = (analysis.get("project_info") or {}).get("location_notes", "")
    if loc_name and loc_name != "NA":
        loc_text = str(loc_name)
        if loc_notes and loc_notes != "NA":
            loc_text += f" — {loc_notes}"
        story.append(Paragraph("Location", STYLES["SubHeader"]))
        story.append(Paragraph(loc_text, STYLES["Body"]))

    return story


def _development_section(analysis: Dict) -> List:
    # Page break before this section
    story = [PageBreak(), Paragraph("Development Status", STYLES["SectionHeader"])]
    story.append(HRFlowable(width="100%", thickness=0.5, color=LIGHT_GREY, spaceAfter=3 * mm))

    dev = analysis.get("development_stage") or analysis.get("development_description", "")
    if dev and dev != "NA":
        story.append(Paragraph("Overview", STYLES["SubHeader"]))
        story.append(Paragraph(str(dev), STYLES["Body"]))

    dev_info = analysis.get("development_info") or {}
    detail_rows = [
        ("Feasibility Studies", "feasibility_studies"),
        ("E&S Studies",         "es_studies"),
        ("Permits",             "permits"),
        ("Land Status",         "land_status"),
        ("PPA / Offtake",       "ppa_status"),
        ("Supplier Status",     "supplier_status"),
        ("Grid Connection",     "grid_status"),
        ("Other Milestones",    "other_milestones"),
        ("Operator",            "operator"),
        ("EPC Contractor",      "epc"),
        ("Estimated Start Year","year_start"),
    ]
    rows_data = [
        (label, str(dev_info.get(key) or "—"))
        for label, key in detail_rows
        if dev_info.get(key) not in (None, "NA", "", "None")
    ]

    if rows_data:
        story.append(Paragraph("Development Detail", STYLES["SubHeader"]))
        col_w = [5.5 * cm, PAGE_W - 2 * MARGIN - 5.5 * cm]
        tbl = Table(
            [[Paragraph(l, STYLES["SubHeader"]), Paragraph(v, STYLES["Body"])]
             for l, v in rows_data],
            colWidths=col_w,
        )
        tbl.setStyle(TableStyle([
            ("ROWBACKGROUNDS", (0, 0), (-1, -1), [WHITE, LIGHT_GREY]),
            ("BOX",      (0, 0), (-1, -1), 0.3, MID_GREY),
            ("INNERGRID",(0, 0), (-1, -1), 0.3, colors.HexColor("#e5e7eb")),
            ("TOPPADDING",   (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING",(0, 0), (-1, -1), 4),
            ("LEFTPADDING",  (0, 0), (-1, -1), 6),
            ("VALIGN",   (0, 0), (-1, -1), "TOP"),
        ]))
        story.append(tbl)

    return story


def _financials_section(financials: Dict) -> List:
    story = [Paragraph("Financial Metrics", STYLES["SectionHeader"])]
    story.append(HRFlowable(width="100%", thickness=0.5, color=LIGHT_GREY, spaceAfter=3 * mm))

    if not financials:
        story.append(Paragraph("No financial data available.", STYLES["Body"]))
        return story

    rev_lbl,  revenues   = _extract_fin(financials.get("revenues",   {}))
    ebi_lbl,  ebitda     = _extract_fin(financials.get("ebitda",     {}))
    ni_lbl,   net_income = _extract_fin(financials.get("net_income",  {}))
    cf_lbl,   cash_flow  = _extract_fin(financials.get("cash_flow",  {}))

    # Use the label set with the most non-empty entries as the canonical header
    year_labels = rev_lbl

    # ── Financial table ───────────────────────────────────────────────────────
    col_w_label = 2.6 * cm
    col_w_val   = (PAGE_W - 2 * MARGIN - col_w_label) / 10

    header_row = [Paragraph("Metric", STYLES["TableHeader"])] + [
        Paragraph(lbl, STYLES["TableHeader"]) for lbl in year_labels
    ]
    data_rows = [
        ("Revenue",    revenues),
        ("EBITDA",     ebitda),
        ("Net Income", net_income),
        ("Cash Flow",  cash_flow),
    ]
    tbl_data = [header_row] + [
        [Paragraph(label, STYLES["TableCell"])] +
        [Paragraph(_fmt(v), STYLES["TableCellR"]) for v in vals]
        for label, vals in data_rows
    ]

    tbl = Table(tbl_data, colWidths=[col_w_label] + [col_w_val] * 10)
    tbl.setStyle(TableStyle([
        ("BACKGROUND",  (0, 0), (-1, 0), ACCENT2),
        ("TEXTCOLOR",   (0, 0), (-1, 0), WHITE),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, LIGHT_GREY]),
        ("BOX",      (0, 0), (-1, -1), 0.3, MID_GREY),
        ("INNERGRID",(0, 0), (-1, -1), 0.3, colors.HexColor("#e5e7eb")),
        ("TOPPADDING",   (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 3),
        ("LEFTPADDING",  (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
    ]))

    story.append(Paragraph("Financial Summary", STYLES["SubHeader"]))
    story.append(tbl)
    story.append(Spacer(1, 5 * mm))

    # ── Charts 2×2 ────────────────────────────────────────────────────────────
    chart_defs = [
        (rev_lbl, revenues,   "Revenue",    "#0066cc"),
        (ebi_lbl, ebitda,     "EBITDA",     "#00aa66"),
        (ni_lbl,  net_income, "Net Income", "#cc6600"),
        (cf_lbl,  cash_flow,  "Cash Flow",  "#6600cc"),
    ]
    charts = [
        _bar_chart(lbl, vals, title, color) or Spacer(80 * mm, 52 * mm)
        for lbl, vals, title, color in chart_defs
    ]
    for i in range(0, len(charts), 2):
        row = charts[i: i + 2]
        while len(row) < 2:
            row.append(Spacer(80 * mm, 52 * mm))
        ct = Table([row], colWidths=[85 * mm, 85 * mm])
        ct.setStyle(TableStyle([
            ("ALIGN",  (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ]))
        story.append(ct)
        story.append(Spacer(1, 3 * mm))

    return story


def _documents_section(files_index: List[Dict]) -> List:
    story = [
        PageBreak(),
        Paragraph("Document Index", STYLES["SectionHeader"]),
        HRFlowable(width="100%", thickness=0.5, color=LIGHT_GREY, spaceAfter=3 * mm),
    ]
    if not files_index:
        story.append(Paragraph("No documents indexed.", STYLES["Body"]))
        return story

    col_w = [4 * cm, 5.5 * cm, 2.5 * cm, PAGE_W - 2 * MARGIN - 12 * cm]
    tbl_data = [[
        Paragraph("Filename",    STYLES["TableHeader"]),
        Paragraph("Title",       STYLES["TableHeader"]),
        Paragraph("Category",    STYLES["TableHeader"]),
        Paragraph("Description", STYLES["TableHeader"]),
    ]]
    for f in files_index:
        tbl_data.append([
            Paragraph(f.get("original_filename", "")[:45], STYLES["TableCell"]),
            Paragraph(f.get("suggested_title",   "")[:60], STYLES["TableCell"]),
            Paragraph(f.get("category",          ""),      STYLES["TableCell"]),
            Paragraph(f.get("description",       "")[:160],STYLES["Body"]),
        ])

    tbl = Table(tbl_data, colWidths=col_w, repeatRows=1)
    tbl.setStyle(TableStyle([
        ("BACKGROUND",  (0, 0), (-1, 0), ACCENT2),
        ("TEXTCOLOR",   (0, 0), (-1, 0), WHITE),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, LIGHT_GREY]),
        ("BOX",      (0, 0), (-1, -1), 0.3, MID_GREY),
        ("INNERGRID",(0, 0), (-1, -1), 0.3, colors.HexColor("#e5e7eb")),
        ("TOPPADDING",   (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 3),
        ("LEFTPADDING",  (0, 0), (-1, -1), 5),
        ("VALIGN",   (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(tbl)
    return story


# ── Entry point ───────────────────────────────────────────────────────────────

def generate_pdf(
    project_info: Dict,
    analysis: Dict,
    financials: Dict,
    files_index: List[Dict],
    output_path: Path,
) -> Path:
    output_path = Path(output_path)

    doc = BaseDocTemplate(
        str(output_path),
        pagesize=A4,
        leftMargin=MARGIN,
        rightMargin=MARGIN,
        topMargin=MARGIN + 8 * mm,
        bottomMargin=MARGIN + 6 * mm,
        title=project_info.get("name", "AssetBase Report"),
        author="AssetBase CLI",
    )
    doc._project_name = project_info.get("name", "")

    # Cover frame spans the full page; Content frame has normal margins
    cover_frame = Frame(
        MARGIN, MARGIN,
        PAGE_W - 2 * MARGIN, PAGE_H - 2 * MARGIN,
        id="cover_frame", showBoundary=0,
    )
    content_frame = Frame(
        MARGIN, MARGIN + 6 * mm,
        PAGE_W - 2 * MARGIN,
        PAGE_H - 2 * MARGIN - 14 * mm,
        id="content_frame",
    )
    doc.addPageTemplates([
        PageTemplate(id="Cover",   frames=[cover_frame],   onPage=_cover_page),
        PageTemplate(id="Content", frames=[content_frame], onPage=_content_page),
    ])

    # Cover is the first/default template; _cover_section switches to Content
    # before its PageBreak so page 2 onwards is always white.
    story = []
    story.extend(_cover_section(project_info))
    story.extend(_overview_section(project_info, analysis))
    story.append(Spacer(1, 4 * mm))
    story.extend(_technology_section(analysis))
    # Development section starts with its own PageBreak
    story.extend(_development_section(analysis))
    story.append(PageBreak())
    story.extend(_financials_section(financials))
    story.extend(_documents_section(files_index))

    doc.build(story)
    return output_path
