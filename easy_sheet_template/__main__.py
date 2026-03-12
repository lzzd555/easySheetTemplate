"""CLI entry point for EasySheetTemplate."""

import json
import sys
from pathlib import Path
from typing import Optional

import click
from rich.console import Console
from rich.table import Table
from rich.panel import Panel

from easy_sheet_template import __version__
from easy_sheet_template.api import EasySheetTemplate
from easy_sheet_template.parser.structure import FieldMapping


console = Console()


def print_version(ctx, param, value):
    """Print version and exit."""
    if not value or ctx.resilient_parsing:
        return
    console.print(f"easy-sheet-template version {__version__}")
    sys.exit(0)


@click.group(invoke_without_command=True)
@click.option('--version', '-v', is_flag=True, callback=print_version,
              expose_value=False, is_eager=True, help='Show version and exit.')
@click.pass_context
def main(ctx):
    """EasySheetTemplate - Excel template filling tool with AI-powered field mapping."""
    if ctx.invoked_subcommand is None:
        console.print(ctx.get_help())


@main.command()
@click.argument('template', type=click.Path(exists=True))
@click.argument('data_files', nargs=-1, type=click.Path(exists=True), required=True)
@click.option('-o', '--output', default='output.xlsx', help='Output file path')
@click.option('--api-key', envvar='ANTHROPIC_API_KEY', help='API key for AI mapping')
@click.option('--no-ai', is_flag=True, help='Disable AI mapping, use rule-based only')
@click.option('--show-mapping', is_flag=True, help='Show mapping suggestions without generating')
@click.option('--mapping', type=click.Path(exists=True), help='JSON file with field mappings')
@click.option('--sheet', help='Target sheet name (uses active sheet if not specified)')
@click.option('--verbose', '-V', is_flag=True, default=True, help='Verbose output')
def fill(
    template: str,
    data_files: tuple,
    output: str,
    api_key: Optional[str],
    no_ai: bool,
    show_mapping: bool,
    mapping: Optional[str],
    sheet: Optional[str],
    verbose: bool,
):
    """Fill a template with data from one or more Excel files.

    TEMPLATE: Path to the template Excel file
    DATA_FILES: One or more data source Excel files
    """
    try:
        est = EasySheetTemplate(
            api_key=api_key,
            verbose=verbose,
        )

        # Parse template
        console.print(f"[cyan]Parsing template:[/] {template}")
        template_info = est.parse(template)

        # Parse data sources
        for data_file in data_files:
            console.print(f"[cyan]Parsing data:[/] {data_file}")
            est.parse_data(data_file)

        # Load or generate mappings
        if mapping:
            console.print(f"[cyan]Loading mappings from:[/] {mapping}")
            with open(mapping, 'r', encoding='utf-8') as f:
                mapping_data = json.load(f)
            mappings = [FieldMapping.from_dict(m) for m in mapping_data.get('mappings', [])]
        else:
            use_ai = not no_ai and bool(api_key)
            if use_ai:
                console.print("[cyan]Generating AI-powered field mappings...[/]")
            else:
                console.print("[cyan]Generating rule-based field mappings...[/]")

            mappings = est.suggest_mapping(use_ai=use_ai)

        if show_mapping:
            # Just show mapping and exit
            console.print("\n[green]Field Mapping Suggestions:[/]")
            table = Table()
            table.add_column("Template Field", style="cyan")
            table.add_column("Data Source Field", style="green")
            table.add_column("Confidence", justify="right")

            for m in mappings:
                conf_style = "green" if m.confidence >= 0.8 else "yellow" if m.confidence >= 0.5 else "red"
                table.add_row(
                    m.template_field,
                    m.source_field or "(unmapped)",
                    f"[{conf_style}]{m.confidence:.2f}[/{conf_style}]",
                )

            console.print(table)
            console.print(f"\n[dim]Total: {len(mappings)} fields mapped[/]")
            return

        # Generate output
        console.print(f"[cyan]Generating output:[/] {output}")
        result = est.generate(
            mappings=mappings,
            output_path=output,
            sheet_name=sheet,
        )

        console.print(f"\n[green]✓ Successfully generated:[/] {result}")
        est.close()

    except Exception as e:
        console.print(f"[red]Error:[/] {e}")
        sys.exit(1)


@main.command()
@click.argument('template', type=click.Path(exists=True))
@click.argument('data_files', nargs=-1, type=click.Path(exists=True), required=True)
@click.option('--api-key', envvar='ANTHROPIC_API_KEY', help='API key for AI mapping')
@click.option('--no-ai', is_flag=True, help='Disable AI mapping')
@click.option('-o', '--output', default='mapping.json', help='Output JSON file path')
def map(
    template: str,
    data_files: tuple,
    api_key: Optional[str],
    no_ai: bool,
    output: str,
):
    """Generate and save field mappings without creating output Excel.

    TEMPLATE: Path to the template Excel file
    DATA_FILES: One or more data source Excel files
    """
    try:
        est = EasySheetTemplate(
            api_key=api_key,
            verbose=True,
        )

        # Parse files
        console.print(f"[cyan]Parsing template:[/] {template}")
        est.parse(template)

        for data_file in data_files:
            console.print(f"[cyan]Parsing data:[/] {data_file}")
            est.parse_data(data_file)

        # Generate mappings
        use_ai = not no_ai and bool(api_key)
        mappings = est.suggest_mapping(use_ai=use_ai)

        # Save to JSON
        mapping_data = {
            "mappings": [m.to_dict() for m in mappings],
        }

        with open(output, 'w', encoding='utf-8') as f:
            json.dump(mapping_data, f, indent=2, ensure_ascii=False)

        console.print(f"\n[green]✓ Mapping saved to:[/] {output}")
        est.close()

    except Exception as e:
        console.print(f"[red]Error:[/] {e}")
        sys.exit(1)


@main.command()
@click.argument('file', type=click.Path(exists=True))
@click.option('--as-data', is_flag=True, help='Parse as data source instead of template')
def info(file: str, as_data: bool):
    """Show structure information about an Excel file.

    FILE: Path to Excel file to analyze
    """
    try:
        est = EasySheetTemplate(verbose=False)

        if as_data:
            info_obj = est.parse_data(file)
            console.print(Panel(f"[bold]Data Source:[/] {file}", expand=False))

            table = Table()
            table.add_column("Property", style="cyan")
            table.add_column("Value", style="green")

            table.add_row("File Path", info_obj.file_path)
            table.add_row("Row Count", str(info_obj.row_count))
            table.add_row("Column Count", str(len(info_obj.headers)))
            table.add_row("Sheet Count", str(len(info_obj.sheets)))

            console.print(table)

            # Show headers
            console.print("\n[bold]Headers:[/]")
            for i, header in enumerate(info_obj.headers, 1):
                console.print(f"  {i}. {header}")

        else:
            info_obj = est.parse(file)
            console.print(Panel(f"[bold]Template:[/] {file}", expand=False))

            for sheet in info_obj.sheets:
                console.print(f"\n[bold cyan]Sheet: {sheet.name}[/]")
                console.print(f"  Header Row: {sheet.header_row}")
                console.print(f"  Data Range: {sheet.data_range}")
                console.print(f"  Columns: {len(sheet.headers)}")
                console.print(f"  Formula Cells: {len(sheet.formula_cells)}")

                console.print(f"  [dim]Headers:[/] {', '.join(sheet.headers[:10])}"
                             + ("..." if len(sheet.headers) > 10 else ""))

        est.close()

    except Exception as e:
        console.print(f"[red]Error:[/] {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
