"""Typer + Rich command-line application for hsu-extractor."""

from __future__ import annotations

import importlib
import json
import os
import sys
import zipfile
from collections.abc import Callable
from enum import StrEnum
from pathlib import Path
from typing import Annotated, Any

import typer
from pydantic import ValidationError
from rich.console import Console
from rich.markup import escape
from rich.table import Table

from hsu_extractor.formats.mbs_json import serialize_mbs_json
from hsu_extractor.formats.schema import (
    generate_deck_document_schema,
    validate_deck_document,
    write_deck_document_schema,
)
from hsu_extractor.service.engine import (
    DeckService,
    discover_assets_dir,
    load_media_blobs_from_dir,
)
from hsu_extractor.service.http import SERVICE_EXTRA_HINT, create_app
from hsu_extractor.service.ports import (
    DEFAULT_EXPORT_SLIDE_HEIGHT_EMU,
    DEFAULT_EXPORT_SLIDE_WIDTH_EMU,
    ExportOptions,
)

_EMU_PER_INCH = 914_400

_SUBCOMMANDS = frozenset(
    {
        "extract",
        "extract-images",
        "export",
        "roundtrip",
        "preview",
        "schema",
        "verify-parity",
        "serve",
    }
)


class OutputFormat(StrEnum):
    """Supported serialization output formats for the extract command."""

    mbs_json = "mbs_json"
    ir = "ir"
    both = "both"


def discover_pptx_files(directory: Path) -> list[Path]:
    """Return sorted ``.pptx`` files in ``directory``, excluding Office lock files (``~$*``)."""
    if not directory.is_dir():
        return []
    return sorted(
        path
        for path in directory.glob("*.pptx")
        if path.is_file() and not path.name.startswith("~$")
    )


def find_default_pptx_dir(base_dir: Path | None = None) -> Path | None:
    """Locate a default PPTX source directory from environment or sibling folders."""
    env_dir = os.environ.get("HSU_PPTX_DIR")
    candidates: list[Path] = []
    if env_dir:
        candidates.append(Path(env_dir))

    root = base_dir if base_dir is not None else Path.cwd()
    repo_root = Path(__file__).resolve().parents[3]
    candidates.extend(
        [
            root / "hsu-pptx",
            root / "pptx",
            root.parent / "hsu-pptx",
            root.parent / "pptx",
            repo_root.parent / "hsu-pptx",
            repo_root.parent / "pptx",
        ]
    )

    seen: set[Path] = set()
    for candidate in candidates:
        resolved = candidate.resolve()
        if resolved in seen:
            continue
        seen.add(resolved)
        if resolved.is_dir() and discover_pptx_files(resolved):
            return resolved
    return None


def _prompt_for_pptx_file(
    pptx_files: list[Path],
    console: Console,
    *,
    action: str = "extract",
) -> Path | None:
    """Display an interactive numbered deck picker and return the chosen path (or None on exit)."""
    table = Table(title="Available PowerPoint Decks", show_lines=False)
    table.add_column("#", justify="right", style="cyan", no_wrap=True)
    table.add_column("File", style="white")
    for index, pptx_path in enumerate(pptx_files, start=1):
        table.add_row(str(index), pptx_path.name)
    console.print(table)

    while True:
        raw = typer.prompt(f"Enter deck number to {action} (0 to exit)")
        try:
            choice = int(raw.strip())
        except ValueError:
            console.print("[red]Invalid input. Enter a number.[/red]")
            continue

        if choice == 0:
            console.print("Exiting.")
            return None
        if 1 <= choice <= len(pptx_files):
            return pptx_files[choice - 1]
        console.print(f"[red]Invalid selection. Choose between 0 and {len(pptx_files)}.[/red]")


def run_parity_check(
    corpus_dir: Path,
    *,
    service: DeckService,
    oracle_extractor: Callable[[Path], dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Run extraction, IR validation, and optional oracle structural comparison over a corpus."""
    pptx_files = discover_pptx_files(corpus_dir)
    results: list[dict[str, Any]] = []
    passed = 0
    failed = 0

    for pptx_path in pptx_files:
        deck_report: dict[str, Any] = {
            "file_name": pptx_path.name,
            "status": "passed",
            "issues": [],
        }
        try:
            extract_result = service.extract(pptx_path)
            doc = validate_deck_document(extract_result.document.model_dump(mode="python"))
            mbs_payload = serialize_mbs_json(doc)
            deck_report["total_slides"] = mbs_payload["total_slides"]
            deck_report["total_linked_slides"] = mbs_payload["total_linked_slides"]
            deck_report["total_custom_shows"] = mbs_payload["total_custom_shows"]
            deck_report["diagnostics_count"] = len(doc.diagnostics)

            if oracle_extractor is not None:
                oracle_payload = oracle_extractor(pptx_path)
                issues: list[str] = []
                for key in ("total_slides", "total_linked_slides", "total_custom_shows"):
                    if mbs_payload.get(key) != oracle_payload.get(key):
                        issues.append(
                            f"{key}: extracted={mbs_payload.get(key)} "
                            f"vs oracle={oracle_payload.get(key)}"
                        )
                new_linked_keys = sorted(mbs_payload.get("linked_slides", {}).keys())
                oracle_linked_keys = sorted(
                    str(k) for k in oracle_payload.get("linked_slides", {})
                )
                if new_linked_keys != oracle_linked_keys:
                    issues.append(
                        f"linked_slides keys: extracted={new_linked_keys} "
                        f"vs oracle={oracle_linked_keys}"
                    )
                if issues:
                    deck_report["status"] = "failed"
                    deck_report["issues"] = issues
        except Exception as exc:
            deck_report["status"] = "failed"
            deck_report["issues"] = [str(exc)]

        if deck_report["status"] == "passed":
            passed += 1
        else:
            failed += 1
        results.append(deck_report)

    return {
        "corpus_dir": str(corpus_dir),
        "decks_checked": len(pptx_files),
        "passed": passed,
        "failed": failed,
        "results": results,
    }


def _default_preview_output_path(pptx_path: Path, cwd: Path | None = None) -> Path:
    """Compute the default HTML preview destination for ``pptx_path``.

    Writes to ``.tmp/previews/<stem>-preview.html`` when running inside the repository,
    or ``<cwd>/<stem>-preview.html`` outside it.
    """
    current_dir = (cwd if cwd is not None else Path.cwd()).resolve()
    repo_root = Path(__file__).resolve().parents[3].resolve()
    filename = f"{pptx_path.stem}-preview.html"
    if current_dir == repo_root or repo_root in current_dir.parents:
        return current_dir / ".tmp" / "previews" / filename
    return current_dir / filename


def _default_export_output_path(input_path: Path) -> Path:
    """Compute the default ``.pptx`` output path next to an IR JSON file.

    Strips a trailing ``.ir`` suffix before replacing the extension so
    ``birthrights.ir.json`` maps to ``birthrights.pptx``.
    """
    stem = input_path.stem
    if stem.lower().endswith(".ir") and len(stem) > 3:
        stem = stem[:-3]
    return input_path.with_name(f"{stem}.pptx")


def _format_validation_error(exc: ValidationError, *, max_items: int = 5) -> str:
    """Format a Pydantic ``ValidationError`` into a concise human-readable summary."""
    errors = exc.errors(include_url=False)
    lines: list[str] = []
    for err in errors[:max_items]:
        loc = ".".join(str(part) for part in err.get("loc", ())) or "<root>"
        msg = err.get("msg", "validation error")
        lines.append(f"  - {loc}: {msg}")
    if len(errors) > max_items:
        lines.append(f"  ... and {len(errors) - max_items} more error(s)")
    return "\n".join(lines)


def create_cli_app(
    service_factory: Callable[[], DeckService] | None = None,
    *,
    oracle_extractor: Callable[[Path], dict[str, Any]] | None = None,
) -> typer.Typer:
    """Build the Typer CLI application with optional dependency injection for testing."""
    make_service = service_factory or DeckService
    cli = typer.Typer(
        name="hsu",
        help="PowerPoint and MBS presentation deck extraction, schema, and HTTP service CLI.",
        rich_markup_mode="rich",
        add_completion=False,
    )

    @cli.callback(invoke_without_command=True)
    def root_callback(ctx: typer.Context) -> None:
        """Display help cleanly when invoked with no subcommand."""
        if ctx.invoked_subcommand is None:
            typer.echo(ctx.get_help())
            raise typer.Exit(code=0)

    @cli.command("extract")
    def extract_command(
        input_path: Annotated[
            Path | None,
            typer.Argument(
                help="Path to a .pptx file or directory of .pptx decks. "
                "Omit to launch the interactive deck picker.",
            ),
        ] = None,
        output_dir: Annotated[
            Path,
            typer.Option(
                "--output-dir",
                "-o",
                help="Root output directory where each deck subfolder is written.",
            ),
        ] = Path("extracted"),
        output_format: Annotated[
            OutputFormat,
            typer.Option(
                "--format",
                "-f",
                help="Serialization format: mbs_json, ir, or both.",
            ),
        ] = OutputFormat.mbs_json,
        extract_all: Annotated[
            bool,
            typer.Option(
                "--all",
                help="Extract every non-lock .pptx deck found in the input or default corpus.",
            ),
        ] = False,
        include_mbs_extensions: Annotated[
            bool,
            typer.Option(
                "--mbs-extensions/--no-mbs-extensions",
                help="Include additive MBS metadata fields in MBS JSON output.",
            ),
        ] = True,
    ) -> None:
        """Extract one or more PowerPoint decks into MBS JSON, IR JSON, and media files."""
        console = Console()
        targets: list[Path] = []

        if input_path is not None:
            if not input_path.exists():
                console.print(f"[red]Error: Path not found: {input_path}[/red]")
                raise typer.Exit(code=1)
            if input_path.is_dir():
                targets = discover_pptx_files(input_path)
                if not targets:
                    console.print(f"[red]Error: No .pptx files found in {input_path}[/red]")
                    raise typer.Exit(code=1)
            else:
                if input_path.suffix.lower() != ".pptx":
                    console.print(f"[red]Error: File must be a .pptx file: {input_path}[/red]")
                    raise typer.Exit(code=1)
                targets = [input_path]
        else:
            default_dir = find_default_pptx_dir()
            if default_dir is None:
                console.print(
                    "[red]Error: No PPTX directory found. Pass an INPUT path or set "
                    "HSU_PPTX_DIR (or place decks in ../hsu-pptx or ../pptx).[/red]"
                )
                raise typer.Exit(code=1)
            discovered = discover_pptx_files(default_dir)
            if not discovered:
                console.print(f"[red]Error: No .pptx files found in {default_dir}[/red]")
                raise typer.Exit(code=1)
            if extract_all:
                targets = discovered
            else:
                chosen = _prompt_for_pptx_file(discovered, console)
                if chosen is None:
                    raise typer.Exit(code=0)
                targets = [chosen]

        service = make_service()
        write_mbs = output_format in (OutputFormat.mbs_json, OutputFormat.both)
        write_ir = output_format in (OutputFormat.ir, OutputFormat.both)

        for pptx_file in targets:
            deck_dir = output_dir / pptx_file.stem
            result, primary_path = service.extract_to_directory(
                pptx_file,
                deck_dir,
                write_mbs=write_mbs,
                write_ir=write_ir,
                include_mbs_extensions=include_mbs_extensions,
            )
            console.print(
                f"[green]Extracted[/green] {pptx_file.name} -> {primary_path} "
                f"({result.document.total_slides} slides, "
                f"{result.document.total_linked_slides} linked, "
                f"{len(result.assets)} assets)"
            )

    @cli.command("extract-images")
    def extract_images_command(
        input_path: Annotated[
            Path,
            typer.Argument(help="Path to a .pptx presentation file."),
        ],
        output_dir: Annotated[
            Path | None,
            typer.Option(
                "--output-dir",
                "-o",
                help="Destination folder for extracted media files.",
            ),
        ] = None,
    ) -> None:
        """Extract all embedded media files from a .pptx archive."""
        console = Console()
        if not input_path.is_file():
            console.print(f"[red]Error: File not found: {input_path}[/red]")
            raise typer.Exit(code=1)
        if input_path.suffix.lower() != ".pptx":
            console.print(f"[red]Error: File must be a .pptx file: {input_path}[/red]")
            raise typer.Exit(code=1)

        target_dir = (
            output_dir
            if output_dir is not None
            else Path(f"extracted_images_{input_path.stem}")
        )
        service = make_service()
        written = service.extract_images(input_path, target_dir)
        if not written:
            console.print(f"[yellow]No embedded media files found in {input_path.name}.[/yellow]")
            return
        console.print(
            f"[green]Extracted {len(written)} media file(s)[/green] from "
            f"{input_path.name} -> {target_dir}"
        )

    @cli.command("export")
    def export_command(
        input_path: Annotated[
            Path,
            typer.Argument(
                help="Path to a validated DeckDocument IR JSON file (e.g. deck.ir.json).",
            ),
        ],
        output: Annotated[
            Path | None,
            typer.Option(
                "--output",
                "-o",
                help="Destination .pptx path (defaults to <stem>.pptx next to INPUT).",
            ),
        ] = None,
        assets_dir: Annotated[
            Path | None,
            typer.Option(
                "--assets-dir",
                help="Directory containing referenced media files "
                "(auto-discovers sibling assets/ or <images_folder>/ when omitted).",
            ),
        ] = None,
        width_in: Annotated[
            float | None,
            typer.Option(
                "--width-in",
                help="Slide width in inches (defaults to 13.333... in / 12192000 EMU).",
            ),
        ] = None,
        height_in: Annotated[
            float | None,
            typer.Option(
                "--height-in",
                help="Slide height in inches (defaults to 7.5 in / 6858000 EMU).",
            ),
        ] = None,
    ) -> None:
        """Export an evaluated DeckDocument IR JSON file (and media assets) to a .pptx deck."""
        console = Console()
        if not input_path.is_file():
            console.print(f"[red]Error: File not found: {escape(str(input_path))}[/red]")
            raise typer.Exit(code=1)
        if assets_dir is not None and not assets_dir.is_dir():
            console.print(
                f"[red]Error: Assets directory not found: {escape(str(assets_dir))}[/red]"
            )
            raise typer.Exit(code=1)
        if width_in is not None and width_in <= 0:
            console.print("[red]Error: --width-in must be greater than 0.[/red]")
            raise typer.Exit(code=1)
        if height_in is not None and height_in <= 0:
            console.print("[red]Error: --height-in must be greater than 0.[/red]")
            raise typer.Exit(code=1)

        try:
            raw_json = input_path.read_text(encoding="utf-8")
            doc = validate_deck_document(raw_json)
        except ValidationError as exc:
            console.print(
                f"[red]Error: Invalid DeckDocument JSON in {escape(str(input_path))}:[/red]\n"
                f"{escape(_format_validation_error(exc))}"
            )
            raise typer.Exit(code=1) from exc
        except (OSError, UnicodeDecodeError) as exc:
            console.print(
                f"[red]Error: Unable to read {escape(str(input_path))}: {escape(str(exc))}[/red]"
            )
            raise typer.Exit(code=1) from exc

        resolved_assets_dir = (
            assets_dir if assets_dir is not None else discover_assets_dir(doc, input_path)
        )
        blobs = (
            load_media_blobs_from_dir(doc, resolved_assets_dir)
            if resolved_assets_dir is not None
            else []
        )

        slide_width_emu = (
            round(width_in * _EMU_PER_INCH)
            if width_in is not None
            else DEFAULT_EXPORT_SLIDE_WIDTH_EMU
        )
        slide_height_emu = (
            round(height_in * _EMU_PER_INCH)
            if height_in is not None
            else DEFAULT_EXPORT_SLIDE_HEIGHT_EMU
        )
        options = ExportOptions(
            slide_width_emu=slide_width_emu,
            slide_height_emu=slide_height_emu,
        )

        target_output = output if output is not None else _default_export_output_path(input_path)
        service = make_service()
        try:
            export_result, written_path = service.export_to_file(
                doc,
                target_output,
                assets=blobs,
                options=options,
            )
        except (NotImplementedError, ValueError) as exc:
            console.print(f"[red]Error: {escape(str(exc))}[/red]")
            raise typer.Exit(code=1) from exc

        console.print(
            f"[green]Exported[/green] {escape(input_path.name)} -> {escape(str(written_path))} "
            f"({doc.total_slides} slides, "
            f"{doc.total_linked_slides} linked, "
            f"{doc.total_custom_shows} custom shows, "
            f"{len(blobs)} assets, "
            f"{len(export_result.diagnostics)} diagnostics, "
            f"{len(export_result.pptx_bytes):,} bytes)"
        )

    @cli.command("roundtrip")
    def roundtrip_command(
        input_path: Annotated[
            Path,
            typer.Argument(help="Path to a source .pptx presentation file."),
        ],
        output: Annotated[
            Path | None,
            typer.Option(
                "--output",
                "-o",
                help="Destination .pptx path (defaults to <stem>-roundtrip.pptx next to INPUT).",
            ),
        ] = None,
        preview_output: Annotated[
            Path | None,
            typer.Option(
                "--preview-output",
                help="Optional path to write a re-extracted 960x540 HTML preview.",
            ),
        ] = None,
    ) -> None:
        """Extract a .pptx deck to DeckDocument IR and export it back to .pptx."""
        console = Console()
        if not input_path.is_file():
            console.print(f"[red]Error: File not found: {escape(str(input_path))}[/red]")
            raise typer.Exit(code=1)
        if input_path.suffix.lower() != ".pptx":
            console.print(
                f"[red]Error: File must be a .pptx file: {escape(str(input_path))}[/red]"
            )
            raise typer.Exit(code=1)

        target_output = (
            output
            if output is not None
            else input_path.with_name(f"{input_path.stem}-roundtrip.pptx")
        )
        service = make_service()
        try:
            extract_result, export_result = service.roundtrip(input_path)
        except (NotImplementedError, ValueError, zipfile.BadZipFile) as exc:
            console.print(f"[red]Error: {escape(str(exc))}[/red]")
            raise typer.Exit(code=1) from exc

        target_output.parent.mkdir(parents=True, exist_ok=True)
        target_output.write_bytes(export_result.pptx_bytes)

        doc = extract_result.document
        console.print(
            f"[green]Round-tripped[/green] {escape(input_path.name)} -> "
            f"{escape(str(target_output))} "
            f"({doc.total_slides} slides, "
            f"{doc.total_linked_slides} linked, "
            f"{doc.total_custom_shows} custom shows, "
            f"{len(extract_result.assets)} assets, "
            f"{len(export_result.diagnostics)} diagnostics, "
            f"{len(export_result.pptx_bytes):,} bytes)"
        )

        if preview_output is not None:
            try:
                _, written_preview = service.preview_to_file(
                    export_result.pptx_bytes,
                    preview_output,
                    file_name=target_output.name,
                )
            except (ValueError, zipfile.BadZipFile) as exc:
                console.print(f"[red]Error rendering preview: {escape(str(exc))}[/red]")
                raise typer.Exit(code=1) from exc
            console.print(
                f"[green]Rendered roundtrip preview[/green] -> {escape(str(written_preview))}"
            )

    @cli.command("preview")
    def preview_command(
        input_path: Annotated[
            Path | None,
            typer.Argument(
                help="Path to a .pptx presentation file. "
                "Omit to launch the interactive deck picker.",
            ),
        ] = None,
        output: Annotated[
            Path | None,
            typer.Option(
                "--output",
                "-o",
                help="Destination HTML preview file path.",
            ),
        ] = None,
        slide: Annotated[
            int | None,
            typer.Option(
                "--slide",
                help="Render only this 1-indexed slide number.",
            ),
        ] = None,
        step: Annotated[
            int | None,
            typer.Option(
                "--step",
                help="Initial animation click step (0..maxStep).",
            ),
        ] = None,
        include_linked: Annotated[
            bool,
            typer.Option(
                "--linked/--no-linked",
                help="Include hidden linked/drill slides in the preview.",
            ),
        ] = True,
        open_browser: Annotated[
            bool,
            typer.Option(
                "--open",
                help="Open the generated HTML preview in the default browser.",
            ),
        ] = False,
    ) -> None:
        """Render a self-contained 960x540 interactive HTML preview from a .pptx deck."""
        console = Console()
        if slide is not None and slide < 1:
            console.print("[red]Error: --slide must be >= 1.[/red]")
            raise typer.Exit(code=1)
        if step is not None and step < 0:
            console.print("[red]Error: --step must be >= 0.[/red]")
            raise typer.Exit(code=1)

        if input_path is not None:
            if not input_path.is_file():
                console.print(f"[red]Error: File not found: {input_path}[/red]")
                raise typer.Exit(code=1)
            if input_path.suffix.lower() != ".pptx":
                console.print(f"[red]Error: File must be a .pptx file: {input_path}[/red]")
                raise typer.Exit(code=1)
            target_pptx = input_path
        else:
            default_dir = find_default_pptx_dir()
            if default_dir is None:
                console.print(
                    "[red]Error: No PPTX directory found. Pass an INPUT path or set "
                    "HSU_PPTX_DIR (or place decks in ../hsu-pptx or ../pptx).[/red]"
                )
                raise typer.Exit(code=1)
            discovered = discover_pptx_files(default_dir)
            if not discovered:
                console.print(f"[red]Error: No .pptx files found in {default_dir}[/red]")
                raise typer.Exit(code=1)
            chosen = _prompt_for_pptx_file(discovered, console, action="preview")
            if chosen is None:
                raise typer.Exit(code=0)
            target_pptx = chosen

        output_path = (
            output if output is not None else _default_preview_output_path(target_pptx)
        )
        service = make_service()
        try:
            result, written_path = service.preview_to_file(
                target_pptx,
                output_path,
                slide_numbers=[slide] if slide is not None else None,
                include_linked=include_linked,
                initial_slide=slide,
                initial_step=step,
            )
        except ValueError as exc:
            console.print(f"[red]Error: {escape(str(exc))}[/red]")
            raise typer.Exit(code=1) from exc

        console.print(
            f"[green]Rendered preview[/green] {target_pptx.name} -> {written_path} "
            f"({result.document.total_slides} slides, "
            f"{result.document.total_linked_slides} linked, "
            f"{len(result.assets)} assets)"
        )
        if open_browser:
            typer.launch(str(written_path.resolve()))

    @cli.command("schema")
    def schema_command(
        output: Annotated[
            Path | None,
            typer.Option(
                "--output",
                "-o",
                help="Write the standalone Draft 2020-12 JSON Schema to this file path.",
            ),
        ] = None,
    ) -> None:
        """Print or write the standalone Draft 2020-12 JSON Schema for DeckDocument."""
        if output is not None:
            written = write_deck_document_schema(output)
            Console().print(f"[green]Wrote DeckDocument JSON Schema -> {written}[/green]")
            return
        schema = generate_deck_document_schema()
        typer.echo(json.dumps(schema, indent=2, ensure_ascii=False))

    @cli.command("verify-parity")
    def verify_parity_command(
        corpus_dir: Annotated[
            Path | None,
            typer.Option(
                "--corpus-dir",
                help="Directory containing .pptx decks to verify.",
            ),
        ] = None,
        report: Annotated[
            Path | None,
            typer.Option(
                "--report",
                help="Optional path to write a JSON parity summary report.",
            ),
        ] = None,
    ) -> None:
        """Verify extraction and IR schema compliance across a PPTX corpus directory."""
        console = Console()
        resolved_dir = corpus_dir if corpus_dir is not None else find_default_pptx_dir()
        if resolved_dir is None or not resolved_dir.is_dir():
            console.print(
                "[red]Error: Corpus directory not found. Supply --corpus-dir or set "
                "HSU_PPTX_DIR.[/red]"
            )
            raise typer.Exit(code=1)

        pptx_files = discover_pptx_files(resolved_dir)
        if not pptx_files:
            console.print(f"[red]Error: No .pptx files found in {resolved_dir}[/red]")
            raise typer.Exit(code=1)

        service = make_service()
        summary = run_parity_check(
            resolved_dir,
            service=service,
            oracle_extractor=oracle_extractor,
        )

        table = Table(title=f"Parity Verification ({resolved_dir.name})")
        table.add_column("Deck", style="white")
        table.add_column("Status", style="bold")
        table.add_column("Slides", justify="right")
        table.add_column("Linked", justify="right")
        table.add_column("Issues")

        for item in summary["results"]:
            status_str = (
                "[green]PASS[/green]" if item["status"] == "passed" else "[red]FAIL[/red]"
            )
            table.add_row(
                item["file_name"],
                status_str,
                str(item.get("total_slides", "-")),
                str(item.get("total_linked_slides", "-")),
                "; ".join(item.get("issues", [])),
            )
        console.print(table)

        if report is not None:
            report.parent.mkdir(parents=True, exist_ok=True)
            report.write_text(
                json.dumps(summary, indent=2, ensure_ascii=False) + "\n",
                encoding="utf-8",
            )
            console.print(f"[green]Wrote parity report -> {report}[/green]")

        if summary["failed"] > 0:
            raise typer.Exit(code=1)

    @cli.command("serve")
    def serve_command(
        host: Annotated[str, typer.Option("--host", help="Bind address.")] = "127.0.0.1",
        port: Annotated[int, typer.Option("--port", help="Listening TCP port.")] = 8000,
    ) -> None:
        """Start the FastAPI HTTP service with uvicorn."""
        console = Console()
        try:
            uvicorn = importlib.import_module("uvicorn")
            fastapi_app = create_app(service=make_service())
        except ImportError as exc:
            console.print(f"[red]Error:[/red] {escape(SERVICE_EXTRA_HINT)}")
            raise typer.Exit(code=1) from exc

        console.print(f"[green]Starting hsu-extractor service on http://{host}:{port}[/green]")
        uvicorn.run(fastapi_app, host=host, port=port)

    return cli


app = create_cli_app()


def _normalize_cli_args(args: list[str]) -> list[str]:
    """Route a bare ``.pptx`` path argument to the ``extract`` subcommand."""
    if not args:
        return args
    first = args[0]
    if first.startswith("-") or first in _SUBCOMMANDS:
        return args
    if first.lower().endswith(".pptx") or Path(first).exists():
        return ["extract", *args]
    return args


def main(argv: list[str] | None = None) -> None:
    """Entry point for the ``hsu``, ``hsu-extractor``, and root ``extractor.py`` commands."""
    raw_args = list(sys.argv[1:] if argv is None else argv)
    normalized = _normalize_cli_args(raw_args)
    app(args=normalized, prog_name="hsu", standalone_mode=True)


__all__ = [
    "OutputFormat",
    "app",
    "create_cli_app",
    "discover_pptx_files",
    "find_default_pptx_dir",
    "main",
    "run_parity_check",
]
