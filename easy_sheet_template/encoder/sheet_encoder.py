"""Encoder for converting Excel structures to AI-friendly JSON format."""

import json
from typing import Optional, Union, List, Dict

from easy_sheet_template.parser.structure import (
    CellInfo,
    DataType,
    SheetStructure,
    TemplateInfo,
    DataSourceInfo,
    FieldMapping,
)


class SheetEncoder:
    """Encoder to convert Excel structures to JSON format for AI processing."""

    @staticmethod
    def encode_cell(cell: CellInfo) -> dict:
        """
        Encode a single cell to JSON-friendly dict.

        Args:
            cell: CellInfo object

        Returns:
            Dictionary representation
        """
        result = {
            "address": cell.address,
            "type": cell.data_type.value,
        }

        if cell.data_type == DataType.FORMULA:
            result["formula"] = cell.formula
        elif cell.value is not None:
            result["value"] = cell.value

        if cell.format_info:
            result["format"] = cell.format_info

        return result

    @staticmethod
    def encode_sheet(sheet: SheetStructure, include_cells: bool = True) -> dict:
        """
        Encode a sheet structure to JSON-friendly dict.

        Args:
            sheet: SheetStructure object
            include_cells: Whether to include all cell details

        Returns:
            Dictionary representation
        """
        result = {
            "name": sheet.name,
            "headers": sheet.headers,
            "header_row": sheet.header_row,
            "data_range": sheet.data_range,
            "column_count": len(sheet.headers),
        }

        if include_cells:
            result["cells"] = [SheetEncoder.encode_cell(c) for c in sheet.cells]

        # Include formula information
        if sheet.formula_cells:
            result["formula_cells"] = sheet.formula_cells
            result["formula_count"] = len(sheet.formula_cells)

        if sheet.dependencies:
            result["formula_dependencies"] = sheet.dependencies

        # Include format information
        if sheet.merged_ranges:
            result["merged_ranges"] = sheet.merged_ranges

        if sheet.column_widths:
            result["column_widths"] = sheet.column_widths

        return result

    @staticmethod
    def encode_template(template: TemplateInfo, include_cells: bool = False) -> dict:
        """
        Encode a template to AI-friendly JSON format.

        Args:
            template: TemplateInfo object
            include_cells: Whether to include all cell details

        Returns:
            Dictionary suitable for AI analysis
        """
        result = {
            "file_path": template.file_path,
            "sheet_count": len(template.sheets),
            "active_sheet": template.active_sheet,
            "sheets": [],
        }

        for sheet in template.sheets:
            sheet_data = SheetEncoder.encode_sheet(sheet, include_cells)
            result["sheets"].append(sheet_data)

        return result

    @staticmethod
    def encode_data_source(data_source: DataSourceInfo, include_cells: bool = False) -> dict:
        """
        Encode a data source to AI-friendly JSON format.

        Args:
            data_source: DataSourceInfo object
            include_cells: Whether to include all cell details

        Returns:
            Dictionary suitable for AI analysis
        """
        result = {
            "file_path": data_source.file_path,
            "headers": data_source.headers,
            "header_count": len(data_source.headers),
            "row_count": data_source.row_count,
            "sheet_count": len(data_source.sheets),
            "sheets": [],
        }

        for sheet in data_source.sheets:
            sheet_data = SheetEncoder.encode_sheet(sheet, include_cells)
            result["sheets"].append(sheet_data)

        return result

    @staticmethod
    def encode_for_mapping(
        template: TemplateInfo,
        data_sources: List[DataSourceInfo],
    ) -> dict:
        """
        Encode template and data sources for AI field mapping.

        Args:
            template: TemplateInfo object
            data_sources: List of DataSourceInfo objects

        Returns:
            Dictionary with all info needed for field mapping
        """
        # Get template headers from active sheet
        template_sheet = template.get_sheet(template.active_sheet)
        template_headers = template_sheet.headers if template_sheet else []

        # Collect all data source headers
        data_headers = set()
        for ds in data_sources:
            data_headers.update(ds.headers)

        return {
            "template": {
                "file_path": template.file_path,
                "active_sheet": template.active_sheet,
                "headers": template_headers,
                "header_count": len(template_headers),
            },
            "data_sources": [
                {
                    "file_path": ds.file_path,
                    "headers": ds.headers,
                    "row_count": ds.row_count,
                }
                for ds in data_sources
            ],
            "all_data_headers": sorted(list(data_headers)),
            "task": "map_fields",
            "description": (
                "Map the data source fields to the template fields. "
                "Return a list of field mappings with confidence scores."
            ),
        }

    @staticmethod
    def encode_mapping(mapping: List[FieldMapping]) -> Dict:
        """
        Encode field mappings to JSON.

        Args:
            mapping: List of FieldMapping objects

        Returns:
            Dictionary representation
        """
        return {
            "mappings": [m.to_dict() for m in mapping],
            "mapping_count": len(mapping),
        }

    @staticmethod
    def to_json(data: Union[dict, list], indent: Optional[int] = 2) -> str:
        """
        Convert data to JSON string.

        Args:
            data: Data to convert
            indent: Indentation level

        Returns:
            JSON string
        """
        return json.dumps(data, indent=indent, ensure_ascii=False)

    @staticmethod
    def from_json(json_str: str) -> Union[dict, list]:
        """
        Parse JSON string to Python object.

        Args:
            json_str: JSON string

        Returns:
            Parsed data
        """
        return json.loads(json_str)
