"""
questionnaire.py — interactive terminal questionnaire for AssetBase CLI.

All prompts use console.print + plain input() so backspace never erases
the label text. Funding amounts are collected in USD millions.
"""

import getpass
from pathlib import Path
from typing import Dict, Any, Optional

from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from rich import box

console = Console()

PROJECT_TYPES = [
    "Energy - Solar PV",
    "Energy - Wind Onshore",
    "Energy - Wind Offshore",
    "Energy - Hydropower",
    "Energy - Battery Storage",
    "Energy - Biomass",
    "Energy - Geothermal",
    "Energy - Other",
    "Waste - Waste-to-Energy",
    "Waste - Recycling",
    "Water - Desalination",
    "Water - Treatment",
    "Transport - Road",
    "Transport - Rail",
    "Transport - Port",
    "Social - Healthcare",
    "Social - Education",
    "Digital - Telecoms",
    "Digital - Data Centre",
    "Other",
]

ASSET_TYPES = ["Greenfield", "Brownfield", "Refinancing", "Secondary"]

STAGES = [
    "Early Development",
    "Advanced Development",
    "Ready to Build",
    "Under Construction",
    "Operational",
]

STAGE_SUMMARIES = {
    "Early Development":   "Early Dev",
    "Advanced Development": "Adv Dev",
    "Ready to Build":      "RTB",
    "Under Construction":  "Construction",
    "Operational":         "Operational",
}


# ── Low-level input primitives ────────────────────────────────────────────────
# Using console.print for labels + plain input() for values avoids the Rich
# cursor-overwrite bug that erases the label when the user presses backspace.

def _ask(label: str, hint: str = "", default: str = "") -> str:
    """Print a rich label on its own line, then collect input on the next line."""
    parts = [f"[bold]{label}[/bold]"]
    if hint:
        parts.append(f"[dim]{hint}[/dim]")
    if default:
        parts.append(f"[dim](default: {default})[/dim]")
    console.print(" ".join(parts))
    try:
        val = input("  › ").strip()
        return val if val else default
    except (EOFError, KeyboardInterrupt):
        return default


def _ask_secret(label: str) -> str:
    """Ask for a hidden value (password). Loops until non-empty."""
    while True:
        console.print(f"[bold]{label}[/bold] [dim](hidden)[/dim]")
        try:
            val = getpass.getpass("  › ").strip()
        except (EOFError, KeyboardInterrupt):
            val = ""
        if val:
            return val
        console.print("[red]  Cannot be empty — please try again.[/red]")


def _ask_confirm(question: str, default: bool = True) -> bool:
    """Ask a yes/no question using plain input. Loops until valid."""
    suffix = "[Y/n]" if default else "[y/N]"
    while True:
        console.print(f"[bold]{question}[/bold] [dim]{suffix}[/dim]")
        try:
            raw = input("  › ").strip().lower()
        except (EOFError, KeyboardInterrupt):
            return default
        if raw == "":
            return default
        if raw in ("y", "yes"):
            return True
        if raw in ("n", "no"):
            return False
        console.print("[red]  Please enter y or n.[/red]")


# ── Higher-level helpers ──────────────────────────────────────────────────────

def _ask_required(label: str, hint: str = "") -> str:
    """Loops until a non-empty value is provided."""
    while True:
        val = _ask(label, hint)
        if val:
            return val
        console.print(f"[red]  {label} cannot be empty — please try again.[/red]")


def _ask_float(label: str, default: float = 0.0) -> float:
    """Ask for an optional float. Returns default on blank input."""
    while True:
        raw = _ask(label, default=str(default)).replace(",", "")
        if raw == str(default) or raw == "":
            return default
        try:
            return float(raw)
        except ValueError:
            console.print("[red]  Please enter a number (e.g. 5.5).[/red]")


def _ask_optional_float(label: str) -> Optional[float]:
    """Ask for an optional float. Returns None on blank input."""
    while True:
        raw = _ask(label, hint="(press Enter to skip)").replace(",", "")
        if raw == "":
            return None
        try:
            return float(raw)
        except ValueError:
            console.print("[red]  Please enter a number, or press Enter to skip.[/red]")


def _ask_optional_int(label: str) -> Optional[int]:
    while True:
        raw = _ask(label, hint="(press Enter to skip)").replace(",", "")
        if raw == "":
            return None
        try:
            return int(raw)
        except ValueError:
            console.print("[red]  Please enter a whole number, or press Enter to skip.[/red]")


def _menu(title: str, options: list) -> str:
    """Display a numbered menu. Loops until a valid number is entered."""
    console.print(f"\n[bold cyan]{title}[/bold cyan]")
    for i, opt in enumerate(options, 1):
        console.print(f"  [dim]{i:2}.[/dim] {opt}")
    while True:
        raw = _ask("Select number")
        if raw.isdigit():
            idx = int(raw)
            if 1 <= idx <= len(options):
                return options[idx - 1]
        console.print(f"[red]  Please enter a number between 1 and {len(options)}.[/red]")


def _find_xlsx(documents_dir: Path, raw: str) -> Optional[Path]:
    """Exact → case-insensitive → absolute path lookup for an xlsx/xls file."""
    candidate = (documents_dir / raw).resolve()
    if candidate.is_file() and candidate.suffix.lower() in (".xlsx", ".xls"):
        return candidate
    for f in documents_dir.iterdir():
        if f.is_file() and f.suffix.lower() in (".xlsx", ".xls") and f.name.lower() == raw.lower():
            return f
    abs_c = Path(raw).expanduser().resolve()
    if abs_c.is_file() and abs_c.suffix.lower() in (".xlsx", ".xls"):
        return abs_c
    return None


# ── Main questionnaire ────────────────────────────────────────────────────────

def run_questionnaire() -> Dict[str, Any]:
    """
    Run the full interactive questionnaire.
    Never exits on a user mistake — always loops back.
    Funding amounts are in USD millions.

    Returns a dict including:
      api_key       — OpenAI key (memory only)
      documents_dir — auto-created project subfolder
      xlsx_path     — Path to financial model, or None
    """
    repo_root = Path(__file__).parent.resolve()
    projects_root = repo_root / "Projects"
    projects_root.mkdir(exist_ok=True)

    console.print(
        Panel.fit(
            "[bold white]AssetBase CLI[/bold white]\n"
            "[dim]Open-source local infrastructure project analyser[/dim]",
            border_style="cyan",
        )
    )
    console.print(
        "\nThis tool guides you through setting up your project, processing "
        "your documents, and generating a full PDF report.\n"
        "All processing runs locally. An OpenAI API key is required only for AI calls.\n"
    )

    # Outer loop: restart if the user rejects the confirmation summary
    while True:

        # ── Step 1: API key ───────────────────────────────────────────────────
        console.rule("[bold cyan]Step 1 of 4 — OpenAI API Key[/bold cyan]")
        console.print("[dim]Your key is used only for AI calls and is never saved to disk.[/dim]\n")
        api_key = _ask_secret("OpenAI API key")

        # ── Step 2: Project information ───────────────────────────────────────
        console.rule("[bold cyan]Step 2 of 4 — Project Information[/bold cyan]")

        name = _ask_required("Project name")
        safe_name = "".join(c if c.isalnum() or c in " _-" else "_" for c in name).strip()
        documents_dir = projects_root / safe_name
        documents_dir.mkdir(exist_ok=True)

        country = _ask_required("Country / region", "(e.g. Germany, East Africa, Brazil)")

        project_type  = _menu("Project type", PROJECT_TYPES)
        asset_type    = _menu("Asset type", ASSET_TYPES)
        stage         = _menu("Development stage", STAGES)
        stage_summary = STAGE_SUMMARIES.get(stage, stage)

        console.print("\n[bold cyan]Funding[/bold cyan] [dim](in USD millions — enter 50 for $50M; leave blank or 0 to skip)[/dim]")
        equity_amount = _ask_float("  Equity required (USDm)", 0.0)
        debt_amount   = _ask_float("  Debt required (USDm)", 0.0)
        grants_amount = _ask_float("  Grants required (USDm)", 0.0)
        equity_raised = _ask_float("  Equity already raised (USDm)", 0.0)
        debt_raised   = _ask_float("  Debt already raised (USDm)", 0.0)
        grants_raised = _ask_float("  Grants already raised (USDm)", 0.0)

        console.print("\n[bold cyan]Optional technical details[/bold cyan] [dim](press Enter to skip any)[/dim]")
        cod     = _ask("  Commercial Operation Date", "(e.g. 2027-Q2)") or None
        offtake = _ask("  Offtake arrangement", "(e.g. PPA, merchant)") or None
        mwh     = _ask_optional_float("  Capacity (MWh / MW)")
        grid    = _ask("  Grid connection status") or None

        console.print("\n[bold cyan]Company details[/bold cyan] [dim](all optional)[/dim]")
        company_hq = _ask("  Company headquarter location") or None
        website    = _ask("  Website") or None
        fte        = _ask_optional_int("  Full-time employees")
        ceo        = _ask("  CEO name") or None

        is_scalable = _ask_confirm("Is the project scalable / replicable?", default=False)

        # ── Step 3: Documents folder ──────────────────────────────────────────
        console.rule("[bold cyan]Step 3 of 4 — Add Project Documents[/bold cyan]")
        console.print(
            f"\nA project folder has been created for you at:\n"
            f"  [bold green]{documents_dir}[/bold green]\n\n"
            "Please copy all project-related files into that folder now.\n"
            "[dim](PDFs, Word docs, PowerPoints, images — anything relevant to the project)[/dim]\n"
        )
        while True:
            console.print("[bold]Type y when you have copied all files and are ready to continue[/bold]")
            try:
                ready = input("  › ").strip().lower()
            except (EOFError, KeyboardInterrupt):
                ready = ""
            if ready == "y":
                break
            console.print("[dim]  Waiting... copy your files into the folder and type y when done.[/dim]")

        # ── Step 4: Financial model (optional) ────────────────────────────────
        console.rule("[bold cyan]Step 4 of 4 — Financial Model (optional)[/bold cyan]")

        available_xlsx = sorted([
            f for f in documents_dir.iterdir()
            if f.is_file() and f.suffix.lower() in (".xlsx", ".xls")
        ], key=lambda f: f.name)

        xlsx_path: Optional[Path] = None

        if available_xlsx:
            console.print("[dim]Excel files found in your project folder:[/dim]")
            for i, f in enumerate(available_xlsx, 1):
                console.print(f"  [dim]{i}.[/dim] {f.name}")
            console.print("  [dim]0.[/dim] None / skip\n")

            while True:
                raw = _ask(
                    "Select financial model",
                    hint="(enter number, filename, or 0 to skip)",
                )
                if raw == "" or raw == "0":
                    console.print("[dim]  Financial model skipped.[/dim]")
                    break
                # Number selection
                if raw.isdigit() and 1 <= int(raw) <= len(available_xlsx):
                    xlsx_path = available_xlsx[int(raw) - 1]
                    console.print(f"  Selected: [green]{xlsx_path.name}[/green]")
                    break
                # Name/path fallback
                found = _find_xlsx(documents_dir, raw)
                if found:
                    xlsx_path = found
                    console.print(f"  Found: [green]{xlsx_path.name}[/green]")
                    break
                console.print(
                    f"[red]  Not found: {raw}[/red] — enter a number from the list, "
                    "a filename, or 0 to skip."
                )
        else:
            console.print(
                "[dim]No Excel files detected in the folder yet. "
                "You can enter a filename if you add one now, or press Enter to skip.[/dim]\n"
            )
            while True:
                raw = _ask("Financial model filename", hint="(press Enter to skip)")
                if not raw:
                    console.print("[dim]  Financial model skipped.[/dim]")
                    break
                found = _find_xlsx(documents_dir, raw)
                if found:
                    xlsx_path = found
                    console.print(f"  Found: [green]{xlsx_path.name}[/green]")
                    break
                console.print(
                    f"[red]  File not found: {raw}[/red] — "
                    "check the filename and try again, or press Enter to skip."
                )

        # ── Confirmation summary ──────────────────────────────────────────────
        console.print()
        table = Table(title="Project Summary", box=box.ROUNDED, border_style="cyan")
        table.add_column("Field", style="bold", no_wrap=True)
        table.add_column("Value")

        def _fmt_m(v: float) -> str:
            return f"USDm {v:,.1f}" if v else "—"

        summary_rows = [
            ("Project Name",    name),
            ("Country",         country),
            ("Type",            project_type),
            ("Asset Type",      asset_type),
            ("Stage",           stage),
            ("Equity Required", _fmt_m(equity_amount)),
            ("Debt Required",   _fmt_m(debt_amount)),
            ("Grants Required", _fmt_m(grants_amount)),
            ("COD",             cod or "—"),
            ("Offtake",         offtake or "—"),
            ("Capacity",        f"{mwh} MWh/MW" if mwh else "—"),
            ("Project Folder",  str(documents_dir)),
            ("Financial Model", xlsx_path.name if xlsx_path else "— (skipped)"),
        ]
        for field, value in summary_rows:
            table.add_row(field, value)

        console.print(table)
        console.print()

        if _ask_confirm("Proceed with this configuration?", default=True):
            break

        console.print("\n[yellow]  No problem — let's start over. Your project folder is kept.[/yellow]\n")

    return {
        "api_key":              api_key,
        "documents_dir":        documents_dir,
        "xlsx_path":            xlsx_path,
        "name":                 name,
        "country":              country,
        "type":                 project_type.split(" - ")[0],
        "asset_type":           asset_type,
        "project_type":         project_type,
        "stage":                stage,
        "stage_summary":        stage_summary,
        "stage_detail":         None,
        "equity_amount":        equity_amount,
        "debt_amount":          debt_amount,
        "grants_amount":        grants_amount,
        "equity_raised":        equity_raised,
        "debt_raised":          debt_raised,
        "grants_raised":        grants_raised,
        "is_scalable":          int(is_scalable),
        "cod":                  cod,
        "offtake":              offtake,
        "mwh":                  mwh,
        "grid":                 grid,
        "company_headquarter":  company_hq,
        "website":              website,
        "fte":                  fte,
        "ceo":                  ceo,
    }
