"""High-level API for EasySheetTemplate."""

from pathlib import Path
from typing import Optional, Union, List, Dict

from rich.console import Console

from easy_sheet_template.parser.excel_parser import ExcelParser
from easy_sheet_template.parser.structure import (
    TemplateInfo,
    DataSourceInfo,
    FieldMapping,
)
from easy_sheet_template.mapper.field_mapper import FieldMapper
from easy_sheet_template.generator.excel_generator import ExcelGenerator
from easy_sheet_template.encoder.sheet_encoder import SheetEncoder


class EasySheetTemplate:
    """High-level API for Excel template filling."""

    def __init__(
        self,
        api_key: Optional[str] = None,
        model: str = "claude-sonnet-4-6-20250514",
        verbose: bool = True,
    ):
        """
        Initialize EasySheetTemplate.

        Args:
            api_key: API key for AI field mapping (optional)
            model: AI model to use for mapping
            verbose: Whether to print progress messages
        """
        self.api_key = api_key
        self.model = model
        self.verbose = verbose
        self.console = Console()

        # Components
        self._mapper = FieldMapper(api_key=api_key, model=model)
        self._encoder = SheetEncoder()

        # Cached data
        self._template_info: Optional[TemplateInfo] = None
        self._data_sources: List[DataSourceInfo] = []
        self._data_parsers: List[ExcelParser] = []
        self._mappings: List[FieldMapping] = []

    def _log(self, message: str, style: str = None):
        """Print message if verbose mode is enabled."""
        if self.verbose:
            if style:
                self.console.print(f"[{style}]{message}[/{style}]")
            else:
                self.console.print(message)

    def parse(self, file_path: Union[str, Path]) -> TemplateInfo:
        """
        Parse an Excel file as a template.

        Args:
            file_path: Path to Excel template file

        Returns:
            TemplateInfo with template structure
        """
        self._log(f"Parsing template: {file_path}")

        parser = ExcelParser(file_path)
        self._template_info = parser.parse_template()

        self._log(f"Found {len(self._template_info.sheets)} sheet(s)", "green")
        self._log(f"Active sheet: {self._template_info.active_sheet}")

        return self._template_info

    def parse_data(self, file_path: Union[str, Path]) -> DataSourceInfo:
        """
        Parse an Excel file as a data source.

        Args:
            file_path: Path to Excel data file

        Returns:
            DataSourceInfo with data structure
        """
        self._log(f"Parsing data source: {file_path}")

        parser = ExcelParser(file_path)
        data_info = parser.parse_data_source()

        self._data_sources.append(data_info)
        self._data_parsers.append(parser)

        self._log(f"Found {data_info.row_count} rows, {len(data_info.headers)} columns", "green")

        return data_info

    def parse_multiple(self, file_paths: List[Union[str, Path]]) -> List[DataSourceInfo]:
        """
        Parse multiple Excel files as data sources.

        Args:
            file_paths: List of paths to Excel data files

        Returns:
            List of DataSourceInfo objects
        """
        results = []
        for fp in file_paths:
            results.append(self.parse_data(fp))
        return results

    def suggest_mapping(
        self,
        template: Optional[TemplateInfo] = None,
        data_sources: Optional[List[DataSourceInfo]] = None,
        use_ai: bool = True,
    ) -> List[FieldMapping]:
        """
        Get AI-powered field mapping suggestions.

        Args:
            template: Template info (uses cached if not provided)
            data_sources: Data source info (uses cached if not provided)
            use_ai: Whether to use AI for mapping

        Returns:
            List of FieldMapping objects
        """
        template = template or self._template_info
        data_sources = data_sources or self._data_sources

        if not template:
            raise ValueError("No template parsed. Call parse() first.")
        if not data_sources:
            raise ValueError("No data sources parsed. Call parse_data() first.")

        self._log("Generating field mappings...")

        self._mappings = self._mapper.suggest_mapping(
            template=template,
            data_sources=data_sources,
            use_ai=use_ai and bool(self.api_key),
        )

        self._mapper.display_mapping(self._mappings)

        # Show warnings
        warnings = self._mapper.validate_mapping(self._mappings)
        for warning in warnings:
            self._log(f"Warning: {warning}", "yellow")

        return self._mappings

    def adjust_mapping(
        self,
        overrides: Dict[str, str],
    ) -> List[FieldMapping]:
        """
        Apply manual mapping overrides.

        Args:
            overrides: Dict of template_field -> source_field

        Returns:
            Updated FieldMapping list
        """
        if not self._mappings:
            raise ValueError("No mappings generated. Call suggest_mapping() first.")

        self._mappings = self._mapper.apply_manual_mapping(self._mappings, overrides)
        self._mapper.display_mapping(self._mappings)

        return self._mappings

    def get_mapping_json(self) -> str:
        """Get current mappings as JSON string."""
        if not self._mappings:
            raise ValueError("No mappings generated. Call suggest_mapping() first.")
        return self._encoder.to_json(self._encoder.encode_mapping(self._mappings))

    def load_mapping_json(self, json_str: str) -> List[FieldMapping]:
        """
        Load mappings from JSON string.

        Args:
            json_str: JSON string with mappings

        Returns:
            List of FieldMapping objects
        """
        data = self._encoder.from_json(json_str)
        self._mappings = [
            FieldMapping.from_dict(m) for m in data.get("mappings", [])
        ]
        return self._mappings

    def generate(
        self,
        template: Optional[TemplateInfo] = None,
        data: Optional[List[Dict]] = None,
        mappings: Optional[List[FieldMapping]] = None,
        output_path: Union[str, Path] = "output.xlsx",
        sheet_name: Optional[str] = None,
    ) -> str:
        """
        Generate output Excel file.

        Args:
            template: Template info (uses cached if not provided)
            data: List of row dicts (extracted from data sources if not provided)
            mappings: Field mappings (uses cached if not provided)
            output_path: Output file path
            sheet_name: Target sheet name

        Returns:
            Path to generated file
        """
        template = template or self._template_info
        mappings = mappings or self._mappings

        if not template:
            raise ValueError("No template parsed. Call parse() first.")
        if not mappings:
            raise ValueError("No mappings generated. Call suggest_mapping() first.")

        self._log(f"Generating output: {output_path}")

        # Get data from data sources if not provided
        if data is None:
            data = []
            for parser in self._data_parsers:
                data.extend(parser.get_raw_data(sheet_name))

        generator = ExcelGenerator(template)
        result_path = generator.generate(
            data=data,
            mappings=mappings,
            output_path=output_path,
            sheet_name=sheet_name,
        )

        self._log(f"Generated: {result_path}", "green")

        return result_path

    def generate_from_sources(
        self,
        output_path: Union[str, Path] = "output.xlsx",
        sheet_name: Optional[str] = None,
    ) -> str:
        """
        Generate output Excel file from all parsed data sources.

        Args:
            output_path: Output file path
            sheet_name: Target sheet name

        Returns:
            Path to generated file
        """
        if not self._template_info:
            raise ValueError("No template parsed. Call parse() first.")
        if not self._data_sources:
            raise ValueError("No data sources parsed. Call parse_data() first.")
        if not self._mappings:
            raise ValueError("No mappings generated. Call suggest_mapping() first.")

        self._log(f"Generating output from {len(self._data_sources)} data source(s)...")

        generator = ExcelGenerator(self._template_info)
        result_path = generator.generate_from_sources(
            data_sources=self._data_sources,
            data_parsers=self._data_parsers,
            mappings=self._mappings,
            output_path=output_path,
            sheet_name=sheet_name,
        )

        self._log(f"Generated: {result_path}", "green")

        return result_path

    def run(
        self,
        template_path: Union[str, Path],
        data_paths: List[Union[str, Path]],
        output_path: Union[str, Path] = "output.xlsx",
        mapping_overrides: Optional[Dict[str, str]] = None,
        use_ai: bool = True,
    ) -> str:
        """
        Run the complete workflow in one call.

        Args:
            template_path: Path to template Excel
            data_paths: List of paths to data Excel files
            output_path: Output file path
            mapping_overrides: Optional mapping overrides
            use_ai: Whether to use AI for mapping

        Returns:
            Path to generated file
        """
        # Parse template
        self.parse(template_path)

        # Parse data sources
        self.parse_multiple(data_paths)

        # Get mapping suggestions
        self.suggest_mapping(use_ai=use_ai)

        # Apply overrides if provided
        if mapping_overrides:
            self.adjust_mapping(mapping_overrides)

        # Generate output
        return self.generate(output_path=output_path)

    def close(self):
        """Close all open file handles."""
        for parser in self._data_parsers:
            parser.close()
        self._data_parsers.clear()
