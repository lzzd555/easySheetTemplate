"""
Example usage of EasySheetTemplate.

This demo shows how to use the Python API to:
1. Parse a template Excel file
2. Parse data source Excel files
3. Get AI-powered field mapping suggestions
4. Generate a new Excel file with the data filled in
"""

from easy_sheet_template import EasySheetTemplate


def demo_basic_usage():
    """Basic usage example."""
    # Initialize with optional API key for AI-powered mapping
    # If no API key, rule-based mapping will be used
    est = EasySheetTemplate(
        api_key=None,  # Set to your Anthropic API key for AI mapping
        verbose=True,
    )

    try:
        # Parse the template
        template_info = est.parse("examples/template.xlsx")
        print(f"Template has {len(template_info.sheets)} sheets")

        # Parse data source(s)
        data_info = est.parse_data("examples/data.xlsx")
        print(f"Data has {data_info.row_count} rows")

        # Get field mapping suggestions
        # This will use AI if api_key is set, otherwise rule-based
        mappings = est.suggest_mapping(use_ai=False)  # Using rule-based for demo

        # You can manually adjust mappings if needed
        # est.adjust_mapping({"Template Field": "Data Field"})

        # Generate the output Excel
        output_path = est.generate(output_path="examples/output.xlsx")
        print(f"Generated: {output_path}")

    finally:
        est.close()


def demo_one_liner():
    """One-liner usage for simple cases."""
    est = EasySheetTemplate()

    # Run the complete workflow in one call
    result = est.run(
        template_path="examples/template.xlsx",
        data_paths=["examples/data.xlsx"],
        output_path="examples/output.xlsx",
        use_ai=False,  # Using rule-based mapping
    )
    print(f"Generated: {result}")

    est.close()


def demo_multiple_data_sources():
    """Using multiple data sources."""
    est = EasySheetTemplate(verbose=True)

    try:
        # Parse template
        est.parse("examples/template.xlsx")

        # Parse multiple data sources
        est.parse_multiple([
            "examples/data1.xlsx",
            "examples/data2.xlsx",
        ])

        # Get mappings
        mappings = est.suggest_mapping(use_ai=False)

        # Generate with all data combined
        est.generate(output_path="examples/output.xlsx")

    finally:
        est.close()


def demo_with_manual_mapping():
    """Using custom/manual field mappings."""
    from easy_sheet_template import FieldMapping

    est = EasySheetTemplate()

    try:
        # Parse files
        est.parse("examples/template.xlsx")
        est.parse_data("examples/data.xlsx")

        # Create custom mappings
        custom_mappings = [
            FieldMapping("姓名", "name", 1.0),
            FieldMapping("年龄", "age", 1.0),
            FieldMapping("城市", "city", 1.0),
        ]

        # Generate with custom mappings
        est.generate(
            mappings=custom_mappings,
            output_path="examples/output.xlsx",
        )

    finally:
        est.close()


def demo_cli_usage():
    """Show equivalent CLI commands."""
    print("CLI Usage Examples:")
    print("=" * 50)
    print()
    print("# Basic usage:")
    print("easy-sheet-template fill template.xlsx data.xlsx -o output.xlsx")
    print()
    print("# Multiple data sources:")
    print("easy-sheet-template fill template.xlsx data1.xlsx data2.xlsx -o output.xlsx")
    print()
    print("# Show mapping suggestions only:")
    print("easy-sheet-template fill template.xlsx data.xlsx --show-mapping")
    print()
    print("# Use AI-powered mapping:")
    print("export ANTHROPIC_API_KEY=your-key")
    print("easy-sheet-template fill template.xlsx data.xlsx -o output.xlsx")
    print()
    print("# Use custom mapping file:")
    print("easy-sheet-template fill template.xlsx data.xlsx --mapping mapping.json -o output.xlsx")
    print()
    print("# View file info:")
    print("easy-sheet-template info template.xlsx")
    print("easy-sheet-template info data.xlsx --as-data")


if __name__ == "__main__":
    import sys

    if len(sys.argv) > 1 and sys.argv[1] == "--cli":
        demo_cli_usage()
    else:
        print("Running basic demo...")
        print("Note: This requires example Excel files in examples/ directory")
        print()
        try:
            demo_basic_usage()
        except FileNotFoundError as e:
            print(f"Example file not found: {e}")
            print("Creating the demo Excel files first would be needed.")
            print()
            print("Showing CLI usage examples instead:")
            print()
            demo_cli_usage()
