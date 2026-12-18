"""CLI entry point for the OFF585 Interactive Grading Sheet Generator."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from rich.console import Console
from rich.table import Table
import typer

from grading_model import default_config, discover_candidates, load_config, save_config
from gsheet_writer import get_service_account_email, sync_to_google_sheet, test_google_connection
from ui_server import run_ui_server
from xlsx_writer import export_xlsx


HELPER_DIR = Path(__file__).resolve().parent
WORKSPACE_DIR = HELPER_DIR.parent
DEFAULT_CONFIG_PATH = HELPER_DIR / "grading_config.json"
DEFAULT_CREDENTIALS_PATH = HELPER_DIR / "credentials.json"
DEFAULT_PAPERS_DIR = WORKSPACE_DIR / "papers"

app = typer.Typer(
    help="Interactive Grading Sheet Generator for Google Sheets and Excel (.xlsx).",
    add_completion=False,
)
console = Console()


@app.callback(invoke_without_command=True)
def main_callback(ctx: typer.Context) -> None:
    """Launch the interactive web UI when invoked without a subcommand."""
    if ctx.invoked_subcommand is None:
        run_ui_server(
            host="127.0.0.1",
            port=8585,
            open_browser=True,
            config_path=DEFAULT_CONFIG_PATH,
            credentials_path=DEFAULT_CREDENTIALS_PATH,
            papers_dir=DEFAULT_PAPERS_DIR,
        )


@app.command()
def ui(
    host: str = typer.Option("127.0.0.1", help="Host address to bind."),
    port: int = typer.Option(8585, help="Port to serve the interactive UI on."),
    no_browser: bool = typer.Option(False, "--no-browser", help="Do not open a browser window automatically."),
    config: Path = typer.Option(DEFAULT_CONFIG_PATH, "--config", help="Config JSON path for saving/loading."),
    credentials: Path = typer.Option(DEFAULT_CREDENTIALS_PATH, "--credentials", help="Google service account credentials JSON."),
    papers_dir: Path = typer.Option(DEFAULT_PAPERS_DIR, "--papers-dir", help="Directory containing candidate PDF files."),
) -> None:
    """Launch the interactive browser-based grading sheet builder."""
    run_ui_server(
        host=host,
        port=port,
        open_browser=not no_browser,
        config_path=config,
        credentials_path=credentials,
        papers_dir=papers_dir,
    )


@app.command("init-config")
def init_config(
    output: Path = typer.Option(DEFAULT_CONFIG_PATH, "--output", "-o", help="Destination config JSON path."),
    papers_dir: Path = typer.Option(DEFAULT_PAPERS_DIR, "--papers-dir", help="Directory containing candidate PDF files."),
) -> None:
    """Write a starter grading_config.json populated with candidates from papers/."""
    cfg = default_config(papers_dir)
    saved = save_config(cfg, output)
    console.print(f"[green]Saved starter config:[/green] {saved}")
    console.print(
        f"Big questions: {len(cfg.big_questions)} | Sub-questions: {cfg.total_sub_questions} | "
        f"Total marks: {cfg.total_marks} | Graders: {len(cfg.graders)} | Candidates: {len(cfg.candidates)}"
    )


@app.command()
def generate(
    config: Optional[Path] = typer.Option(None, "--config", "-c", help="Path to grading_config.json (defaults to saved config or OFF585 template)."),
    xlsx: Optional[Path] = typer.Option(None, "--xlsx", help="Export local .xlsx file to this path."),
    gsheet_url: Optional[str] = typer.Option(None, "--gsheet-url", help="Target Google Sheet URL or Spreadsheet ID to sync."),
    overwrite: bool = typer.Option(True, "--overwrite/--no-overwrite", help="Overwrite existing candidate tabs in Google Sheets."),
    aggregation: Optional[str] = typer.Option(None, "--aggregation", help="Override Row 3 aggregation mode: max, average, or manual."),
    prefill_zeros: Optional[bool] = typer.Option(None, "--prefill-zeros/--no-prefill-zeros", help="Override whether grading score fields are prefilled with 0."),
    credentials: Path = typer.Option(DEFAULT_CREDENTIALS_PATH, "--credentials", help="Google service account credentials JSON."),
    papers_dir: Optional[Path] = typer.Option(None, "--papers-dir", help="Override candidates by scanning PDFs in this directory."),
) -> None:
    """Generate .xlsx and/or sync to Google Sheets headlessly from a config file."""
    if config is not None:
        cfg = load_config(config)
    elif DEFAULT_CONFIG_PATH.exists():
        cfg = load_config(DEFAULT_CONFIG_PATH)
    else:
        cfg = default_config(papers_dir or DEFAULT_PAPERS_DIR)

    if aggregation is not None:
        cfg.aggregation_mode = aggregation.strip().lower()
    if prefill_zeros is not None:
        cfg.prefill_zeros = prefill_zeros

    if papers_dir is not None:
        discovered = discover_candidates(papers_dir)
        if not discovered:
            console.print(f"[red]No PDF files found in {papers_dir}[/red]")
            raise typer.Exit(code=1)
        cfg.candidates = discovered

    target_url = gsheet_url or cfg.google_sheet_url
    if xlsx is None and not target_url:
        xlsx = WORKSPACE_DIR / f"{cfg.title}.xlsx"

    if xlsx is not None:
        out_path = export_xlsx(cfg, xlsx)
        console.print(
            f"[green]Exported Excel workbook:[/green] {out_path} "
            f"(1 summary tab + {len(cfg.candidates)} candidate tabs)"
        )

    if target_url:
        console.print("[cyan]Syncing to Google Sheets...[/cyan]")
        res = sync_to_google_sheet(
            config=cfg,
            spreadsheet_url=target_url,
            credentials_path=credentials,
            overwrite_existing=overwrite,
        )
        console.print(f"[green]Synced spreadsheet:[/green] {res['spreadsheet_title']}")
        console.print(f"URL: {res['spreadsheet_url']}")
        console.print(f"Written tabs ({len(res['sheets_written'])}): {', '.join(res['sheets_written'])}")
        if res["skipped_sheets"]:
            console.print(f"[yellow]Skipped existing tabs:[/yellow] {', '.join(res['skipped_sheets'])}")


@app.command("test-auth")
def test_auth(
    gsheet_url: Optional[str] = typer.Option(None, "--gsheet-url", help="Optional Google Sheet URL or ID to verify access."),
    credentials: Path = typer.Option(DEFAULT_CREDENTIALS_PATH, "--credentials", help="Google service account credentials JSON."),
) -> None:
    """Test Google service account credentials and optional spreadsheet access."""
    try:
        res = test_google_connection(credentials, gsheet_url)
    except Exception as exc:
        email = get_service_account_email(credentials)
        console.print(f"[red]Connection check failed:[/red] {exc}")
        if email:
            console.print(f"Service account email: [bold]{email}[/bold]")
        raise typer.Exit(code=1)

    table = Table(title="Google Sheets Connection")
    table.add_column("Field", style="cyan")
    table.add_column("Value")
    table.add_row("Service Account", str(res.get("service_account_email")))
    table.add_row("Authenticated", str(res.get("authenticated")))
    if "spreadsheet_title" in res:
        table.add_row("Spreadsheet", str(res["spreadsheet_title"]))
        table.add_row("Existing Tabs", ", ".join(res.get("existing_tabs", [])))
    console.print(table)


if __name__ == "__main__":
    app()
