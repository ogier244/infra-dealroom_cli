"""
main.py — AssetBase CLI orchestrator.

Usage:
    python main.py

Pipeline:
    1. Questionnaire (project info, auto-creates Projects/<name>/ folder)
    2. User copies files into folder and types y to continue
    3. Scan & extract text from all documents in the folder
    4. Chunk + embed documents → save to project.db
    5. Extract 10-year financials from the xlsx → save to project.db
    6. [Confirm] Run full AI analysis (generates stage_detail automatically)
    7. Save all results as JSON alongside the documents
    8. [Confirm] Compile everything into project_report.pdf + project_report.docx

Design principle: the pipeline never crashes or exits on a minor error.
Every failure is caught, reported, and either retried or skipped gracefully.
"""

import asyncio
import io
import json
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Any

import aiofiles
import PyPDF2
import pdf2image
from PIL import Image
import pytesseract
from openpyxl import load_workbook as openpyxl_load_workbook
from docx import Document as DocxDocument
from pptx import Presentation
from openai import AsyncOpenAI
from rich.console import Console
from rich.panel import Panel
from rich.progress import (
    Progress,
    SpinnerColumn,
    BarColumn,
    TextColumn,
    TimeElapsedColumn,
)
from rich.prompt import Prompt, Confirm

import local_db
from questionnaire import run_questionnaire
from vector_processing import DocumentProcessor
from project_analyzer import ProjectAnalyzer
from analyze_xlsx_json import FinancialModelAnalyzer
from pdf_generator import generate_pdf
from docx_generator import generate_docx

console = Console()

SUPPORTED_EXTENSIONS = {
    ".pdf", ".doc", ".docx", ".ppt", ".pptx",
    ".xlsx", ".xls", ".txt", ".md", ".csv",
    ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff",
}


# ── Text extraction helpers ───────────────────────────────────────────────────

def extract_workbook_content(wb) -> str:
    parts: List[str] = []
    for sheet in wb.worksheets:
        try:
            sheet_parts: List[str] = []
            for row in sheet.rows:
                row_values: List[str] = []
                for cell in row:
                    value = cell.value
                    if value is not None:
                        if isinstance(value, (datetime, date)):
                            value = value.isoformat()
                        else:
                            value = str(value)
                        row_values.append(value)
                if row_values:
                    sheet_parts.append(" ".join(row_values))
            if sheet_parts:
                parts.append(f"\n--- Sheet: {sheet.title} ---\n")
                parts.extend(sheet_parts)
        except Exception:
            continue
    return "\n".join(parts)


async def extract_text_with_ocr(file_path: Path) -> str:
    try:
        if file_path.suffix.lower() == ".pdf":
            images = pdf2image.convert_from_path(str(file_path))
            text = ""
            for image in images:
                buf = io.BytesIO()
                image.save(buf, format="PNG")
                img = Image.open(io.BytesIO(buf.getvalue()))
                text += pytesseract.image_to_string(img) + "\n"
            return text.strip()
        else:
            img = Image.open(file_path)
            return pytesseract.image_to_string(img).strip()
    except Exception as e:
        console.print(f"[yellow]  OCR failed for {file_path.name}: {e}[/yellow]")
        return ""


async def extract_text_from_file(file_path: Path) -> Optional[str]:
    """Extract raw text from a file. Returns None if no usable text found."""
    ext = file_path.suffix.lower()
    try:
        if ext in (".doc", ".docx"):
            doc = DocxDocument(str(file_path))
            content = "\n".join(p.text for p in doc.paragraphs)

        elif ext in (".xlsx", ".xls"):
            wb = openpyxl_load_workbook(str(file_path), data_only=True, read_only=True)
            content = extract_workbook_content(wb)
            wb.close()

        elif ext in (".ppt", ".pptx"):
            prs = Presentation(str(file_path))
            content = "\n".join(
                shape.text
                for slide in prs.slides
                for shape in slide.shapes
                if hasattr(shape, "text")
            )

        elif ext in (".txt", ".md", ".csv"):
            async with aiofiles.open(file_path, "r", errors="replace") as f:
                content = await f.read()

        elif ext == ".pdf":
            with open(file_path, "rb") as f:
                reader = PyPDF2.PdfReader(f)
                content = ""
                for page in reader.pages:
                    content += page.extract_text() or ""
            if len(content) < 100:
                content = await extract_text_with_ocr(file_path)

        elif ext in (".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff"):
            content = await extract_text_with_ocr(file_path)

        else:
            return None

        return content if len(content) > 200 else None

    except Exception as e:
        console.print(f"[yellow]  Could not read {file_path.name}: {e}[/yellow]")
        return None


# ── GPT document metadata ─────────────────────────────────────────────────────

async def analyse_document_metadata(
    client: AsyncOpenAI, filename: str, text_preview: str
) -> Dict[str, str]:
    prompt = (
        "You are analysing an infrastructure project document. "
        "Given the filename and a text excerpt, respond with a JSON object "
        "with exactly these keys: category, suggested_title, description, keywords.\n\n"
        "category: one of [Legal, Financial, Development, Operations, "
        "Investment details, Technology, E&S, Market intelligence, Other]\n"
        "suggested_title: clear descriptive title (no 'Document' or 'File' word)\n"
        "description: 2-3 sentence summary\n"
        "keywords: comma-separated list of relevant search terms\n\n"
        "Return ONLY the JSON object, nothing else."
    )
    user_content = f"Filename: {filename}\n\nText excerpt:\n{text_preview[:1500]}"
    try:
        response = await client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "You are a financial analyst assistant."},
                {"role": "user", "content": f"{prompt}\n\n{user_content}"},
            ],
            temperature=0,
            max_tokens=500,
        )
        raw = response.choices[0].message.content.strip()
        start = raw.find("{")
        end = raw.rfind("}")
        if start != -1 and end != -1:
            return json.loads(raw[start: end + 1])
    except Exception as e:
        console.print(f"[yellow]  Metadata GPT call failed for {filename}: {e}[/yellow]")
    return {
        "category": "Other",
        "suggested_title": filename,
        "description": "",
        "keywords": "",
    }


# ── Pipeline steps ────────────────────────────────────────────────────────────

async def step_process_documents(
    project_dir: Path,
    project_id: str,
    client: AsyncOpenAI,
    doc_processor: DocumentProcessor,
    xlsx_path: Optional[Path],
) -> int:
    """
    Scan project_dir, extract text, GPT-categorise, chunk, embed, store.
    Skips the xlsx financial model (processed separately).
    Individual file failures are logged and skipped — never crash the pipeline.
    Returns number of files successfully processed.
    """
    xlsx_resolved = xlsx_path.resolve() if xlsx_path else None
    files = [
        f for f in project_dir.iterdir()
        if f.is_file()
        and f.suffix.lower() in SUPPORTED_EXTENSIONS
        and f.resolve() != xlsx_resolved
        and f.name not in ("project.db",)
    ]

    if not files:
        console.print("[yellow]  No supported documents found in the folder.[/yellow]")
        return 0

    console.print(f"\n  Found [bold]{len(files)}[/bold] file(s) to process.\n")

    processed = 0
    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        BarColumn(),
        TextColumn("[progress.percentage]{task.percentage:>3.0f}%"),
        TimeElapsedColumn(),
        console=console,
        transient=False,
    ) as progress:
        task = progress.add_task("Processing documents...", total=len(files))

        for file_path in files:
            progress.update(task, description=f"  {file_path.name[:50]}")
            try:
                text = await extract_text_from_file(file_path)
                if not text:
                    progress.advance(task)
                    continue

                meta = await analyse_document_metadata(client, file_path.name, text)

                file_id = local_db.save_file_record(project_dir, {
                    "project_id":        project_id,
                    "original_filename": file_path.name,
                    "suggested_title":   meta.get("suggested_title", file_path.name),
                    "category":          meta.get("category", "Other"),
                    "description":       meta.get("description", ""),
                    "keywords":          meta.get("keywords", ""),
                    "file_path":         str(file_path),
                    "file_type":         file_path.suffix.lower(),
                })

                chunks = doc_processor.process_document(text, metadata=meta)

                for chunk in chunks:
                    local_db.save_chunk(project_dir, {
                        "project_id":         project_id,
                        "file_id":            file_id,
                        "chunk_text":         chunk.text,
                        "start_idx":          chunk.start_idx,
                        "end_idx":            chunk.end_idx,
                        "embedding":          chunk.embedding,
                        "combined_embedding": chunk.combined_embedding,
                        "chunk_title":        chunk.title or "",
                        "chunk_keywords":     ", ".join(chunk.keywords),
                    })

                processed += 1
            except Exception as e:
                console.print(
                    f"\n[yellow]  Skipping {file_path.name} — error: {e}[/yellow]"
                )
            finally:
                progress.advance(task)

    return processed


async def _attempt_financial_analysis(
    project_dir: Path,
    project_id: str,
    xlsx_path: Path,
    api_key: str,
) -> Dict:
    """Single attempt. Raises on any error so the caller can handle retries."""
    analyzer = FinancialModelAnalyzer(api_key=api_key)
    result = await analyzer.analyze_financial_model(str(xlsx_path))

    if result.get("errors"):
        for err in result["errors"]:
            console.print(f"  [yellow]Warning: {err}[/yellow]")

    metrics = result.get("metrics", {})
    local_db.save_financials(project_dir, project_id, metrics)
    out_path = project_dir / "financials.json"
    out_path.write_text(json.dumps(metrics, indent=2))
    console.print(f"  Saved financials → [green]{out_path.name}[/green]")
    return metrics


async def step_financials(
    project_dir: Path,
    project_id: str,
    xlsx_path: Optional[Path],
    api_key: str,
) -> Dict:
    """
    Extract 10-year financials from the xlsx with full retry support.
    Returns {} if no file was provided or the user chooses to skip.
    Never raises — all errors are caught and handled interactively.
    """
    if xlsx_path is None:
        console.print("  [dim]No financial model provided — skipping.[/dim]")
        return {}

    current_path = xlsx_path
    while True:
        console.print(f"\n  Analysing [bold]{current_path.name}[/bold]...")
        try:
            return await _attempt_financial_analysis(
                project_dir, project_id, current_path, api_key
            )
        except Exception as e:
            console.print(f"\n  [red]Financial model analysis failed:[/red] {e}")

        # Offer retry
        if not Confirm.ask(
            "\n  Would you like to try a different file?", default=True
        ):
            console.print(
                "  [dim]Financial analysis skipped — continuing without it.[/dim]"
            )
            return {}

        # Show available xlsx files and ask for a new one
        available = [
            f.name for f in project_dir.iterdir()
            if f.is_file() and f.suffix.lower() in (".xlsx", ".xls")
        ]
        if available:
            console.print(
                "  [dim]Excel files in project folder: " + ", ".join(available) + "[/dim]"
            )

        while True:
            raw = Prompt.ask(
                "  [bold]Financial model filename[/bold] [dim](press Enter to skip)[/dim]",
                default="",
            ).strip().strip('"').strip("'")
            if not raw:
                console.print(
                    "  [dim]Financial analysis skipped — continuing without it.[/dim]"
                )
                return {}
            # exact match
            candidate = (project_dir / raw).resolve()
            if candidate.is_file() and candidate.suffix.lower() in (".xlsx", ".xls"):
                current_path = candidate
                break
            # case-insensitive
            matches = [
                f for f in project_dir.iterdir()
                if f.is_file()
                and f.suffix.lower() in (".xlsx", ".xls")
                and f.name.lower() == raw.lower()
            ]
            if matches:
                current_path = matches[0]
                break
            console.print(
                f"  [red]File not found: {raw}[/red] — try again or press Enter to skip."
            )


async def step_analysis(
    project_dir: Path,
    project_id: str,
    project_info: Dict,
    client: AsyncOpenAI,
) -> Dict:
    """
    Run the full AI analysis pipeline.
    Every individual sub-step is wrapped — a failure in one step never
    prevents the others from running.
    """
    analyzer = ProjectAnalyzer(project_dir=project_dir, openai_client=client)
    results: Dict[str, Any] = {}

    steps = [
        ("Project summary",        analyzer.create_project_summary),
        ("Technology description",  analyzer.extract_technology),
        ("Development stage",       analyzer.analyze_development_stage),
        ("Project highlights",      analyzer.create_highlights),
    ]

    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        BarColumn(),
        TextColumn("[progress.percentage]{task.percentage:>3.0f}%"),
        TimeElapsedColumn(),
        console=console,
        transient=False,
    ) as progress:
        task = progress.add_task("Running AI analysis...", total=len(steps) + 1)

        for label, fn in steps:
            progress.update(task, description=f"  {label}...")
            try:
                results[label.lower().replace(" ", "_")] = await fn(project_id)
            except Exception as e:
                console.print(f"\n[yellow]  {label} failed: {e}[/yellow]")
                results[label.lower().replace(" ", "_")] = "NA"
            progress.advance(task)

        progress.update(task, description="  Running structured queries...")
        try:
            queries = analyzer.get_queries_for_project_type(project_id, project_info)
            query_results = await analyzer.process_queries(project_id, queries)
            results.update(query_results)
        except Exception as e:
            console.print(f"\n[yellow]  Structured queries failed: {e}[/yellow]")
        progress.advance(task)

    # Persist everything
    for key, value in results.items():
        try:
            local_db.save_analysis_result(project_dir, project_id, key, value)
        except Exception:
            pass

    try:
        out_path = project_dir / "analysis_results.json"
        out_path.write_text(json.dumps(results, indent=2, ensure_ascii=False))
        console.print(f"  Saved analysis → [green]{out_path.name}[/green]")
    except Exception as e:
        console.print(f"[yellow]  Could not write analysis_results.json: {e}[/yellow]")

    return results


# ── Entry point ───────────────────────────────────────────────────────────────

async def main() -> None:

    # ── 1. Questionnaire ──────────────────────────────────────────────────────
    config = run_questionnaire()

    api_key       = config.pop("api_key")
    documents_dir: Path          = config.pop("documents_dir")
    xlsx_path: Optional[Path]    = config.pop("xlsx_path")

    client = AsyncOpenAI(api_key=api_key)

    # ── 2. Initialise local DB ────────────────────────────────────────────────
    console.rule("[bold cyan]Initialising local database[/bold cyan]")
    try:
        local_db.init_db(documents_dir)
        project_id = local_db.save_project_info(documents_dir, config)
        console.print(f"  Project ID : [bold]{project_id}[/bold]")
        console.print(f"  Database   : [bold]{documents_dir / 'project.db'}[/bold]")

        info_path = documents_dir / "project_info.json"
        info_path.write_text(
            json.dumps({**config, "project_id": project_id}, indent=2, ensure_ascii=False)
        )
        console.print(f"  Project info saved → [green]{info_path.name}[/green]")
    except Exception as e:
        console.print(
            f"[red]  Failed to initialise database: {e}[/red]\n"
            f"  [dim]Check that the project folder is writable: {documents_dir}[/dim]"
        )
        sys.exit(1)

    # ── 3. Document processing ────────────────────────────────────────────────
    console.rule("[bold cyan]Processing documents[/bold cyan]")
    doc_processor = DocumentProcessor()
    n_processed = 0
    try:
        n_processed = await step_process_documents(
            documents_dir, project_id, client, doc_processor, xlsx_path
        )
        console.print(
            f"\n  [green]✓[/green] Processed [bold]{n_processed}[/bold] document(s)."
        )
    except Exception as e:
        console.print(
            f"\n  [yellow]Document processing encountered an unexpected error: {e}[/yellow]\n"
            "  [dim]Continuing with whatever was processed successfully.[/dim]"
        )

    # ── 4. Financial model ────────────────────────────────────────────────────
    console.rule("[bold cyan]Extracting financial metrics[/bold cyan]")
    financials = await step_financials(documents_dir, project_id, xlsx_path, api_key)
    if financials:
        console.print("  [green]✓[/green] Financial metrics extracted.")
    else:
        console.print("  [dim]No financial data — section will be omitted from the report.[/dim]")

    # ── 5. Confirm analysis ───────────────────────────────────────────────────
    fin_label = (
        xlsx_path.name if (xlsx_path and financials)
        else "skipped" if not xlsx_path
        else "failed — skipped"
    )
    console.print()
    console.print(
        Panel(
            "[bold]Document processing complete.[/bold]\n\n"
            f"  Documents processed : {n_processed}\n"
            f"  Financial model     : {fin_label}\n\n"
            "The next step runs the full AI analysis "
            "(summary, technology, development status, structured queries).\n"
            "This may take several minutes depending on the number of documents.\n\n"
            "[dim]Choosing 'no' will skip analysis and go straight to PDF generation "
            "using whatever data has already been collected.[/dim]",
            title="Ready to Analyse",
            border_style="cyan",
        )
    )

    analysis: Dict[str, Any] = {}
    if Confirm.ask("[bold]Run AI analysis now?[/bold]", default=True):
        console.rule("[bold cyan]Running AI analysis[/bold cyan]")
        try:
            analysis = await step_analysis(documents_dir, project_id, config, client)

            # Write back the AI-generated development description as stage_detail
            generated_stage_detail = (
                analysis.get("development_stage")
                or analysis.get("development_description")
            )
            if generated_stage_detail and generated_stage_detail != "NA":
                config["stage_detail"] = generated_stage_detail
                try:
                    local_db.save_project_info(
                        documents_dir, {**config, "project_id": project_id}
                    )
                    info_path = documents_dir / "project_info.json"
                    info_path.write_text(
                        json.dumps(
                            {**config, "project_id": project_id},
                            indent=2, ensure_ascii=False,
                        )
                    )
                except Exception:
                    pass

            console.print("  [green]✓[/green] Analysis complete.")
        except Exception as e:
            console.print(
                f"\n  [yellow]Analysis encountered an unexpected error: {e}[/yellow]\n"
                "  [dim]Any partial results were saved. Continuing to PDF.[/dim]"
            )
    else:
        console.print(
            "  [dim]Analysis skipped. "
            "The PDF will be generated from project info and financials only.[/dim]"
        )

    # ── 6. Confirm PDF ────────────────────────────────────────────────────────
    fin_line = "  • Financial metrics with charts\n" if financials else ""
    console.print()
    console.print(
        Panel(
            "[bold]Ready to generate the report.[/bold]\n\n"
            "Sections included:\n"
            "  • Cover page & project overview\n"
            "  • Technology & business model\n"
            "  • Development status\n"
            + fin_line +
            "  • Document index\n\n"
            "Output formats: [bold]PDF[/bold] + [bold]DOCX[/bold]\n"
            f"  {documents_dir / 'project_report.pdf'}\n"
            f"  {documents_dir / 'project_report.docx'}",
            title="Ready to Generate Reports",
            border_style="cyan",
        )
    )

    if not Confirm.ask("[bold]Generate reports now?[/bold]", default=True):
        console.print(
            "\n  [dim]Report generation skipped. All data has been saved:\n"
            f"  {documents_dir / 'project.db'}\n"
            f"  {documents_dir / 'project_info.json'}\n"
            + (f"  {documents_dir / 'financials.json'}\n" if financials else "")
            + (f"  {documents_dir / 'analysis_results.json'}\n" if analysis else "")
            + "  Re-run main.py at any time to generate the reports.[/dim]"
        )
        return

    project_info_full = {**config, "project_id": project_id}
    files_index = local_db.get_all_files(documents_dir, project_id)

    # ── 7. PDF generation ─────────────────────────────────────────────────────
    console.rule("[bold cyan]Generating PDF report[/bold cyan]")

    pdf_generated = False
    while True:
        try:
            pdf_path = generate_pdf(
                project_info=project_info_full,
                analysis=analysis,
                financials=financials,
                files_index=files_index,
                output_path=documents_dir / "project_report.pdf",
            )
            console.print(f"  [green]✓[/green] PDF saved → [bold]{pdf_path}[/bold]")
            pdf_generated = True
            break
        except Exception as e:
            console.print(f"\n  [red]PDF generation failed:[/red] {e}")
            if not Confirm.ask(
                "  Would you like to try generating the PDF again?", default=True
            ):
                console.print(
                    "  [dim]PDF skipped. All other outputs were saved successfully.[/dim]"
                )
                break

    # ── 8. DOCX generation ────────────────────────────────────────────────────
    console.rule("[bold cyan]Generating Word document[/bold cyan]")

    docx_generated = False
    while True:
        try:
            docx_path = generate_docx(
                project_info=project_info_full,
                analysis=analysis,
                financials=financials,
                files_index=files_index,
                output_path=documents_dir / "project_report.docx",
            )
            console.print(f"  [green]✓[/green] DOCX saved → [bold]{docx_path}[/bold]")
            docx_generated = True
            break
        except Exception as e:
            console.print(f"\n  [red]DOCX generation failed:[/red] {e}")
            if not Confirm.ask(
                "  Would you like to try generating the Word document again?", default=True
            ):
                console.print(
                    "  [dim]DOCX skipped. All other outputs were saved successfully.[/dim]"
                )
                break

    # ── Done ──────────────────────────────────────────────────────────────────
    saved = (
        "  • project.db            (SQLite database)\n"
        "  • project_info.json     (project metadata)\n"
        + ("  • financials.json       (extracted financial metrics)\n" if financials else "")
        + ("  • analysis_results.json (AI analysis output)\n" if analysis else "")
        + ("  • project_report.pdf    (PDF report)\n" if pdf_generated else "")
        + ("  • project_report.docx   (Word report)\n" if docx_generated else "")
    )
    console.print()
    console.print(
        Panel.fit(
            "[bold green]All done![/bold green]\n\n"
            f"Files saved in [bold]{documents_dir}[/bold]:\n{saved}",
            border_style="green",
        )
    )


if __name__ == "__main__":
    asyncio.run(main())
