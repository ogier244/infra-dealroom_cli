"""
docx_generator.py — compile all project data into a formatted Word document.

Mirrors the section structure of pdf_generator.py:
  1. Cover page
  2. Project overview (summary, highlights)
  3. Technology & business model
  4. Development status
  5. Financial metrics (tables + embedded bar charts)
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

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

# ── Palette (hex, no #) ───────────────────────────────────────────────────────

_ACCENT2    = "0066cc"
_COVER_BAR  = "0d2d5e"
_LIGHT_GREY = "f4f6f9"
_MID_GREY   = "9ca3af"
_DARK_GREY  = "374151"
_WHITE      = "FFFFFF"


# ── Low-level XML helpers ─────────────────────────────────────────────────────

def _set_cell_bg(cell, hex_color: str) -> None:
    """Set table cell background colour via XML (python-docx has no built-in)."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color.lstrip("#"))
    tcPr.append(shd)


def _cell_font(cell, bold: bool = False, size_pt: int = 9,
               color_hex: str = _DARK_GREY) -> None:
    """Apply font settings to every run in a cell's first paragraph."""
    para = cell.paragraphs[0]
    for run in para.runs:
        run.bold = bold
        run.font.size = Pt(size_pt)
        run.font.color.rgb = RGBColor.from_string(color_hex)


def _set_row_bg(row, hex_color: str) -> None:
    for cell in row.cells:
        _set_cell_bg(cell, hex_color)


def _add_hr(doc: Document, color_hex: str = _ACCENT2) -> None:
    """Add a thin horizontal rule paragraph."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(2)
    para.paragraph_format.space_after  = Pt(4)
    pPr  = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    btm  = OxmlElement("w:bottom")
    btm.set(qn("w:val"),   "single")
    btm.set(qn("w:sz"),    "6")
    btm.set(qn("w:space"), "1")
    btm.set(qn("w:color"), color_hex.lstrip("#"))
    pBdr.append(btm)
    pPr.append(pBdr)


def _set_table_borders(table) -> None:
    """Apply a light border grid to a table via XML."""
    tbl  = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)

    tblBorders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"),   "single")
        el.set(qn("w:sz"),    "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "D1D5DB")
        tblBorders.append(el)
    tblPr.append(tblBorders)


# ── Paragraph / heading helpers ───────────────────────────────────────────────

def _section_heading(doc: Document, text: str) -> None:
    """Bold accent-coloured section heading + thin rule beneath."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(14)
    para.paragraph_format.space_after  = Pt(2)
    run = para.add_run(text)
    run.bold = True
    run.font.size = Pt(14)
    run.font.color.rgb = RGBColor.from_string(_ACCENT2)
    _add_hr(doc, _ACCENT2)


def _sub_heading(doc: Document, text: str) -> None:
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(6)
    para.paragraph_format.space_after  = Pt(2)
    run = para.add_run(text)
    run.bold = True
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor.from_string(_DARK_GREY)


def _body_para(doc: Document, text: str) -> None:
    para = doc.add_paragraph(str(text))
    para.paragraph_format.space_after = Pt(4)
    for run in para.runs:
        run.font.size = Pt(9.5)
        run.font.color.rgb = RGBColor.from_string(_DARK_GREY)


def _bullet(doc: Document, text: str) -> None:
    para = doc.add_paragraph(style="List Bullet")
    para.paragraph_format.space_after = Pt(2)
    run = para.add_run(str(text))
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor.from_string(_DARK_GREY)


def _page_break(doc: Document) -> None:
    doc.add_page_break()


# ── Formatting helpers ────────────────────────────────────────────────────────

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
    return f"USDm {v:,.1f}" if v else "—"


def _extract_fin(raw: Any) -> Tuple[List[str], List[float]]:
    """Parse a financial metric value into (year_labels, values) — up to 10."""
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
        while len(labels) < 10:
            labels.append("")
            vals.append(0.0)

    return labels, vals


# ── Chart helper ──────────────────────────────────────────────────────────────

def _bar_chart_img(
    labels: List[str],
    values: List[float],
    title: str,
    color: str = "#0066cc",
) -> Optional[io.BytesIO]:
    """Return a PNG BytesIO of a bar chart, or None if no data."""
    pairs = [(l, v) for l, v in zip(labels, values) if l]
    if not pairs or not any(v for _, v in pairs):
        return None
    lbs, vals = zip(*pairs)

    fig, ax = plt.subplots(figsize=(3.15, 2.05))  # ~8×5.2 cm at 100 dpi
    x = np.arange(len(lbs))
    ax.bar(x, vals, color=color, width=0.6, zorder=2)
    ax.set_xticks(x)
    ax.set_xticklabels(lbs, fontsize=6.5, rotation=45 if len(lbs) > 6 else 0, ha="right")
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: _fmt(v)))
    ax.tick_params(axis="y", labelsize=6.5)
    ax.set_title(title, fontsize=8, fontweight="bold", pad=4)
    ax.yaxis.grid(True, linestyle="--", alpha=0.4, zorder=1)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format="PNG", dpi=160, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf


# ── Section builders ──────────────────────────────────────────────────────────

def _build_cover(doc: Document, project_info: Dict) -> None:
    name    = project_info.get("name", "Unnamed Project")
    p_type  = project_info.get("project_type", "")
    country = project_info.get("country", "")
    stage   = project_info.get("stage", "")
    eq      = project_info.get("equity_amount", 0) or 0
    debt    = project_info.get("debt_amount",   0) or 0
    grants  = project_info.get("grants_amount", 0) or 0
    total   = eq + debt + grants
    cod     = project_info.get("cod") or ""
    mwh     = project_info.get("mwh")

    # ── Top navy bar via table (1 row, full width) ────────────────────────────
    bar = doc.add_table(rows=1, cols=1)
    bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    bar_cell = bar.cell(0, 0)
    _set_cell_bg(bar_cell, _COVER_BAR)
    bar_cell.width = Cm(16.5)
    bar_para = bar_cell.paragraphs[0]
    bar_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bar_para.paragraph_format.space_before = Pt(6)
    bar_para.paragraph_format.space_after  = Pt(6)
    bar_run = bar_para.add_run("ASSETBASE REPORT")
    bar_run.bold = True
    bar_run.font.size = Pt(9)
    bar_run.font.color.rgb = RGBColor.from_string(_WHITE)

    # ── Spacer ────────────────────────────────────────────────────────────────
    for _ in range(8):
        doc.add_paragraph()

    # ── Project name ──────────────────────────────────────────────────────────
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name_para.paragraph_format.space_after = Pt(4)
    name_run = name_para.add_run(name)
    name_run.bold = True
    name_run.font.size = Pt(28)
    name_run.font.color.rgb = RGBColor.from_string(_DARK_GREY)

    # ── Project type ──────────────────────────────────────────────────────────
    type_para = doc.add_paragraph()
    type_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    type_para.paragraph_format.space_after = Pt(10)
    type_run = type_para.add_run(p_type)
    type_run.font.size = Pt(13)
    type_run.font.color.rgb = RGBColor.from_string(_ACCENT2)

    # ── Accent rule (via paragraph border) ───────────────────────────────────
    _add_hr(doc, _ACCENT2)

    doc.add_paragraph()  # small gap

    # ── Meta lines ────────────────────────────────────────────────────────────
    meta_lines = [f"Country: {country}", f"Stage: {stage}"]
    if total:
        meta_lines.append(f"Total Funding Required: {_fmt_m(total)}")
    if mwh:
        meta_lines.append(f"Capacity: {mwh} MWh/MW")
    if cod:
        meta_lines.append(f"COD: {cod}")

    for line in meta_lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(line)
        r.font.size = Pt(10)
        r.font.color.rgb = RGBColor.from_string(_DARK_GREY)

    doc.add_paragraph()  # gap

    disc = doc.add_paragraph()
    disc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    disc_run = disc.add_run("Confidential Investment Analysis Report")
    disc_run.italic = True
    disc_run.font.size = Pt(8)
    disc_run.font.color.rgb = RGBColor.from_string(_MID_GREY)

    # ── Bottom accent bar ─────────────────────────────────────────────────────
    for _ in range(6):
        doc.add_paragraph()

    bot = doc.add_table(rows=1, cols=1)
    bot.alignment = WD_TABLE_ALIGNMENT.CENTER
    bot_cell = bot.cell(0, 0)
    _set_cell_bg(bot_cell, _ACCENT2)
    bot_cell.width = Cm(16.5)
    bot_para = bot_cell.paragraphs[0]
    bot_para.paragraph_format.space_before = Pt(3)
    bot_para.paragraph_format.space_after  = Pt(3)

    _page_break(doc)


def _build_overview(doc: Document, project_info: Dict, analysis: Dict) -> None:
    _section_heading(doc, "Project Overview")

    eq  = project_info.get("equity_amount", 0) or 0
    dbt = project_info.get("debt_amount",   0) or 0
    gr  = project_info.get("grants_amount", 0) or 0
    cod = project_info.get("cod") or "—"
    mwh = project_info.get("mwh")
    offtake = project_info.get("offtake") or "—"

    stats = [
        ("Project Type",  str(project_info.get("project_type", "—")), "Stage",       str(project_info.get("stage", "—"))),
        ("Country",       str(project_info.get("country", "—")),       "Asset Type",  str(project_info.get("asset_type", "—"))),
        ("Equity Req.",   _fmt_m(eq),                                   "COD",         str(cod)),
        ("Debt Req.",     _fmt_m(dbt),                                  "Capacity",    f"{mwh} MWh/MW" if mwh else "—"),
        ("Grants Req.",   _fmt_m(gr),                                   "Offtake",     str(offtake)),
    ]

    tbl = doc.add_table(rows=len(stats), cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl)

    for i, (lbl1, val1, lbl2, val2) in enumerate(stats):
        row = tbl.rows[i]
        # alternating row background
        bg = _WHITE if i % 2 == 0 else _LIGHT_GREY
        for cell in row.cells:
            _set_cell_bg(cell, bg)

        def _fill(cell, text, bold=False):
            para = cell.paragraphs[0]
            para.paragraph_format.space_before = Pt(3)
            para.paragraph_format.space_after  = Pt(3)
            run = para.add_run(text)
            run.bold = bold
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor.from_string(_DARK_GREY)

        _fill(row.cells[0], lbl1, bold=True)
        _fill(row.cells[1], val1)
        _fill(row.cells[2], lbl2, bold=True)
        _fill(row.cells[3], val2)

    # Set column widths
    for row in tbl.rows:
        widths = [Cm(3.5), Cm(4.5), Cm(3.5), Cm(5.0)]
        for cell, w in zip(row.cells, widths):
            cell.width = w

    doc.add_paragraph()

    summary = (
        analysis.get("project_summary")
        or analysis.get("summary")
        or ""
    )
    if summary and summary != "NA":
        _sub_heading(doc, "Summary")
        _body_para(doc, summary)

    highlights_raw = analysis.get("project_highlights") or analysis.get("highlights", [])
    if isinstance(highlights_raw, str):
        highlights_raw = [h.strip() for h in highlights_raw.split(";") if h.strip()]
    highlights = [h for h in (highlights_raw or []) if h and h != "NA"]

    if highlights:
        _sub_heading(doc, "Key Highlights")
        for h in highlights:
            _bullet(doc, h)


def _build_technology(doc: Document, analysis: Dict) -> None:
    _section_heading(doc, "Technology & Business Model")

    tech = (
        analysis.get("technology_description")
        or analysis.get("technology")
        or (analysis.get("project_info") or {}).get("technology_description", "")
    )
    if tech and tech != "NA":
        _sub_heading(doc, "Technology")
        _body_para(doc, tech)

    biz = (analysis.get("project_info") or {}).get("business_model", "")
    if biz and biz != "NA":
        _sub_heading(doc, "Business Model")
        _body_para(doc, biz)

    loc_name  = (analysis.get("project_info") or {}).get("location_name", "")
    loc_notes = (analysis.get("project_info") or {}).get("location_notes", "")
    if loc_name and loc_name != "NA":
        loc_text = str(loc_name)
        if loc_notes and loc_notes != "NA":
            loc_text += f" — {loc_notes}"
        _sub_heading(doc, "Location")
        _body_para(doc, loc_text)


def _build_development(doc: Document, analysis: Dict) -> None:
    _page_break(doc)
    _section_heading(doc, "Development Status")

    dev = analysis.get("development_stage") or analysis.get("development_description", "")
    if dev and dev != "NA":
        _sub_heading(doc, "Overview")
        _body_para(doc, dev)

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
        _sub_heading(doc, "Development Detail")
        tbl = doc.add_table(rows=len(rows_data), cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_borders(tbl)

        for i, (label, value) in enumerate(rows_data):
            row = tbl.rows[i]
            bg  = _WHITE if i % 2 == 0 else _LIGHT_GREY
            _set_cell_bg(row.cells[0], bg)
            _set_cell_bg(row.cells[1], bg)

            lbl_para = row.cells[0].paragraphs[0]
            lbl_para.paragraph_format.space_before = Pt(3)
            lbl_para.paragraph_format.space_after  = Pt(3)
            lbl_run = lbl_para.add_run(label)
            lbl_run.bold = True
            lbl_run.font.size = Pt(9)
            lbl_run.font.color.rgb = RGBColor.from_string(_DARK_GREY)

            val_para = row.cells[1].paragraphs[0]
            val_para.paragraph_format.space_before = Pt(3)
            val_para.paragraph_format.space_after  = Pt(3)
            val_run = val_para.add_run(value)
            val_run.font.size = Pt(9)
            val_run.font.color.rgb = RGBColor.from_string(_DARK_GREY)

            row.cells[0].width = Cm(4.5)
            row.cells[1].width = Cm(12.0)


def _hdr_para(cell, text: str) -> None:
    """Write white bold text into a (blue) header cell."""
    para = cell.paragraphs[0]
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_before = Pt(2)
    para.paragraph_format.space_after  = Pt(2)
    run = para.add_run(text)
    run.bold = True
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor.from_string(_WHITE)


def _build_financials(doc: Document, financials: Dict) -> None:
    _section_heading(doc, "Financial Metrics")

    if not financials:
        _body_para(doc, "No financial data available.")
        return

    rev_lbl,  revenues   = _extract_fin(financials.get("revenues",   {}))
    ebi_lbl,  ebitda     = _extract_fin(financials.get("ebitda",     {}))
    ni_lbl,   net_income = _extract_fin(financials.get("net_income",  {}))
    cf_lbl,   cash_flow  = _extract_fin(financials.get("cash_flow",  {}))

    year_labels = rev_lbl

    # ── Summary table ─────────────────────────────────────────────────────────
    _sub_heading(doc, "Financial Summary")

    metrics = [
        ("Revenue",    revenues),
        ("EBITDA",     ebitda),
        ("Net Income", net_income),
        ("Cash Flow",  cash_flow),
    ]

    col_count  = 1 + 10  # metric name + 10 year columns
    tbl = doc.add_table(rows=1 + len(metrics), cols=col_count)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    for cell in hdr_row.cells:
        _set_cell_bg(cell, _ACCENT2)
    _hdr_para(hdr_row.cells[0], "Metric")
    for j, lbl in enumerate(year_labels):
        _hdr_para(hdr_row.cells[j + 1], lbl)

    # Data rows
    for i, (label, vals) in enumerate(metrics):
        row = tbl.rows[i + 1]
        bg  = _WHITE if i % 2 == 0 else _LIGHT_GREY
        for cell in row.cells:
            _set_cell_bg(cell, bg)

        lbl_para = row.cells[0].paragraphs[0]
        lbl_para.paragraph_format.space_before = Pt(2)
        lbl_para.paragraph_format.space_after  = Pt(2)
        lbl_run = lbl_para.add_run(label)
        lbl_run.bold = True
        lbl_run.font.size = Pt(8)
        lbl_run.font.color.rgb = RGBColor.from_string(_DARK_GREY)

        for j, v in enumerate(vals):
            val_para = row.cells[j + 1].paragraphs[0]
            val_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            val_para.paragraph_format.space_before = Pt(2)
            val_para.paragraph_format.space_after  = Pt(2)
            val_run = val_para.add_run(_fmt(v))
            val_run.font.size = Pt(8)
            val_run.font.color.rgb = RGBColor.from_string(_DARK_GREY)

    # Column widths: metric col wider, year cols narrow
    metric_w  = Cm(2.4)
    year_w    = Cm((16.5 - 2.4) / 10)
    for row in tbl.rows:
        row.cells[0].width = metric_w
        for j in range(10):
            row.cells[j + 1].width = year_w

    doc.add_paragraph()

    # ── Charts 2×2 ────────────────────────────────────────────────────────────
    chart_defs = [
        (rev_lbl, revenues,   "Revenue",    "#0066cc"),
        (ebi_lbl, ebitda,     "EBITDA",     "#00aa66"),
        (ni_lbl,  net_income, "Net Income", "#cc6600"),
        (cf_lbl,  cash_flow,  "Cash Flow",  "#6600cc"),
    ]

    chart_imgs: List[Optional[io.BytesIO]] = [
        _bar_chart_img(lbl, vals, title, color)
        for lbl, vals, title, color in chart_defs
    ]

    # Embed charts in a 2-column table
    for i in range(0, len(chart_imgs), 2):
        pair = chart_imgs[i: i + 2]
        tbl_c = doc.add_table(rows=1, cols=2)
        tbl_c.alignment = WD_TABLE_ALIGNMENT.CENTER

        for j, buf in enumerate(pair):
            cell = tbl_c.cell(0, j)
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if buf is not None:
                run = para.add_run()
                run.add_picture(buf, width=Cm(7.8))

        doc.add_paragraph()


def _build_documents(doc: Document, files_index: List[Dict]) -> None:
    _page_break(doc)
    _section_heading(doc, "Document Index")

    if not files_index:
        _body_para(doc, "No documents indexed.")
        return

    col_headers = ["Filename", "Title", "Category", "Description"]
    col_widths  = [Cm(3.5), Cm(4.5), Cm(2.5), Cm(6.0)]

    tbl = doc.add_table(rows=1 + len(files_index), cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    for cell in hdr_row.cells:
        _set_cell_bg(cell, _ACCENT2)
    for j, hdr in enumerate(col_headers):
        _hdr_para(hdr_row.cells[j], hdr)

    # Data rows
    for i, f in enumerate(files_index):
        row = tbl.rows[i + 1]
        bg  = _WHITE if i % 2 == 0 else _LIGHT_GREY
        for cell in row.cells:
            _set_cell_bg(cell, bg)

        values = [
            f.get("original_filename", "")[:45],
            f.get("suggested_title",   "")[:60],
            f.get("category",          ""),
            f.get("description",       "")[:160],
        ]
        for j, val in enumerate(values):
            para = row.cells[j].paragraphs[0]
            para.paragraph_format.space_before = Pt(2)
            para.paragraph_format.space_after  = Pt(2)
            run = para.add_run(str(val))
            run.font.size = Pt(8.5)
            run.font.color.rgb = RGBColor.from_string(_DARK_GREY)

    for row in tbl.rows:
        for j, w in enumerate(col_widths):
            row.cells[j].width = w


# ── Entry point ───────────────────────────────────────────────────────────────

def generate_docx(
    project_info: Dict,
    analysis: Dict,
    financials: Dict,
    files_index: List[Dict],
    output_path: Path,
) -> Path:
    output_path = Path(output_path)

    doc = Document()

    # ── Page margins ──────────────────────────────────────────────────────────
    for section in doc.sections:
        section.top_margin    = Cm(2.2)
        section.bottom_margin = Cm(2.2)
        section.left_margin   = Cm(2.2)
        section.right_margin  = Cm(2.2)

    # ── Default paragraph font ────────────────────────────────────────────────
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(9.5)

    # ── Sections ─────────────────────────────────────────────────────────────
    _build_cover(doc, project_info)
    _build_overview(doc, project_info, analysis)
    _build_technology(doc, analysis)
    _build_development(doc, analysis)
    doc.add_page_break()
    _build_financials(doc, financials)
    _build_documents(doc, files_index)

    doc.save(str(output_path))
    return output_path
