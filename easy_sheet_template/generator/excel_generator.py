"""Excel generator that preserves template formats and formulas."""

import re
from copy import copy
from pathlib import Path
from typing import Optional, Union, List, Dict

from openpyxl import load_workbook, Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Font, PatternFill, Border, Alignment
from openpyxl.utils import get_column_letter

from easy_sheet_template.parser.structure import (
    TemplateInfo,
    DataSourceInfo,
    FieldMapping,
    SheetStructure,
)


class ExcelGenerator:
    """Generator for creating Excel files from templates and data."""

    def __init__(self, template_info: TemplateInfo):
        """
        Initialize generator with template info.

        Args:
            template_info: Parsed template information
        """
        self.template_info = template_info
        self._template_workbook: Optional[Workbook] = None

    def _load_template_workbook(self, template_path: str) -> Workbook:
        """Load the template workbook."""
        if self._template_workbook is None:
            self._template_workbook = load_workbook(
                template_path,
                data_only=False,
                keep_vba=False,
            )
        return self._template_workbook

    def _copy_cell_style(self, source_cell: Cell, target_cell: Cell):
        """Copy style from source cell to target cell."""
        if source_cell.has_style:
            target_cell.font = copy(source_cell.font)
            target_cell.border = copy(source_cell.border)
            target_cell.fill = copy(source_cell.fill)
            target_cell.number_format = copy(source_cell.number_format)
            target_cell.protection = copy(source_cell.protection)
            target_cell.alignment = copy(source_cell.alignment)

    def _copy_row_style(
        self,
        ws,
        source_row: int,
        target_row: int,
        max_col: int,
    ):
        """Copy row style from source row to target row."""
        for col in range(1, max_col + 1):
            source_cell = ws.cell(row=source_row, column=col)
            target_cell = ws.cell(row=target_row, column=col)
            self._copy_cell_style(source_cell, target_cell)

        # Copy row height
        if source_row in ws.row_dimensions:
            source_height = ws.row_dimensions[source_row].height
            if source_height:
                ws.row_dimensions[target_row].height = source_height

    def _adjust_formula_references(
        self,
        formula: str,
        row_offset: int,
        data_start_row: int,
    ) -> str:
        """
        Adjust formula references for new row positions.

        Args:
            formula: Original formula string
            row_offset: Number of rows to offset
            data_start_row: First row of data area

        Returns:
            Adjusted formula string
        """
        if not formula:
            return formula

        def adjust_reference(match):
            ref = match.group(0)

            # Handle range references (e.g., A1:B10)
            if ':' in ref:
                parts = ref.split(':')
                adjusted_parts = []
                for part in parts:
                    adjusted_parts.append(self._adjust_single_ref(part, row_offset, data_start_row))
                return ':'.join(adjusted_parts)
            else:
                return self._adjust_single_ref(ref, row_offset, data_start_row)

        # Pattern for cell references
        pattern = r"(?:'?[^'!]+'!)?\$?[A-Za-z]+\$?\d+"
        return re.sub(pattern, adjust_reference, formula)

    def _adjust_single_ref(self, ref: str, row_offset: int, data_start_row: int) -> str:
        """Adjust a single cell reference."""
        # Extract sheet prefix if present
        sheet_prefix = ""
        if '!' in ref:
            parts = ref.split('!')
            sheet_prefix = parts[0] + '!'
            ref = parts[1]

        # Parse column and row
        match = re.match(r'^(\$?)([A-Za-z]+)(\$?)(\d+)$', ref)
        if not match:
            return sheet_prefix + ref

        col_abs, col, row_abs, row_str = match.groups()
        row_num = int(row_str)

        # Only adjust relative row references in data area
        if not row_abs and row_num >= data_start_row:
            new_row = row_num + row_offset
            return f"{sheet_prefix}{col_abs}{col}{row_abs}{new_row}"

        return sheet_prefix + ref

    def _get_column_index(self, sheet_structure: SheetStructure, header: str) -> int:
        """Get column index for a header (1-indexed)."""
        try:
            return sheet_structure.headers.index(header) + 1
        except ValueError:
            return 0

    def generate(
        self,
        data: List[Dict],
        mappings: List[FieldMapping],
        output_path: Union[str, Path],
        sheet_name: Optional[str] = None,
        append_mode: bool = False,
    ) -> str:
        """
        Generate a new Excel file by filling template with data.

        Args:
            data: List of row dictionaries with data
            mappings: Field mappings
            output_path: Output file path
            sheet_name: Target sheet name (uses active sheet if not specified)
            append_mode: Whether to append to existing data

        Returns:
            Path to generated file
        """
        output_path = Path(output_path)

        # Load template workbook
        wb = self._load_template_workbook(self.template_info.file_path)

        # Get target sheet
        if sheet_name:
            ws = wb[sheet_name]
        else:
            ws = wb.active
            sheet_name = ws.title

        # Get sheet structure
        sheet_structure = self.template_info.get_sheet(sheet_name)
        if not sheet_structure:
            raise ValueError(f"Sheet not found in template: {sheet_name}")

        header_row = sheet_structure.header_row
        data_start_row = header_row + 1
        max_col = len(sheet_structure.headers)

        # Build mapping lookup
        mapping_dict = {m.template_field: m.source_field for m in mappings}

        # Create set of formula cell columns in the FIRST DATA ROW only
        # These are the columns that contain row-level formulas (like amount = qty * price)
        # that should be copied to each new data row
        formula_columns = set()
        for formula_addr in sheet_structure.formula_cells:
            # Extract column and row from address
            match = re.match(r'^([A-Za-z]+)(\d+)$', formula_addr)
            if match:
                col_letter = match.group(1)
                row_num = int(match.group(2))
                # Only consider cells in the first data row (row-level formulas)
                if row_num == data_start_row:
                    formula_columns.add(col_letter)

        # Get first data row as template for style copying
        template_row = data_start_row

        # Determine starting row for data
        if append_mode:
            # Find last row with data
            start_row = ws.max_row + 1
        else:
            start_row = data_start_row

        # Fill data
        for data_idx, row_data in enumerate(data):
            target_row = start_row + data_idx

            # Copy style from template row
            if target_row > data_start_row:
                self._copy_row_style(ws, template_row, target_row, max_col)

            # Fill each column based on mapping
            for col_idx, template_header in enumerate(sheet_structure.headers, start=1):
                col_letter = get_column_letter(col_idx)

                # Skip formula cells
                if col_letter in formula_columns:
                    # Copy and adjust formula
                    template_cell = ws.cell(row=template_row, column=col_idx)
                    if template_cell.value and str(template_cell.value).startswith('='):
                        adjusted_formula = self._adjust_formula_references(
                            str(template_cell.value),
                            target_row - template_row,
                            data_start_row,
                        )
                        ws.cell(row=target_row, column=col_idx).value = adjusted_formula
                    continue

                # Get source field from mapping
                source_field = mapping_dict.get(template_header, "")
                if source_field and source_field in row_data:
                    value = row_data.get(source_field)
                    ws.cell(row=target_row, column=col_idx).value = value

        # Note: We don't delete extra rows to preserve summary/total rows
        # The template may have formulas that reference specific row ranges
        # If needed, users can adjust the template to match expected data size

        # Ensure column widths are preserved
        for col_letter, width in sheet_structure.column_widths.items():
            if col_letter in ws.column_dimensions:
                ws.column_dimensions[col_letter].width = width

        # Save output
        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output_path)
        wb.close()

        # Clear cached workbook since we modified it
        self._template_workbook = None

        return str(output_path)

    def generate_from_sources(
        self,
        data_sources: List[DataSourceInfo],
        data_parsers: List,
        mappings: List[FieldMapping],
        output_path: Union[str, Path],
        sheet_name: Optional[str] = None,
    ) -> str:
        """
        Generate Excel by merging multiple data sources.

        Args:
            data_sources: List of data source info
            data_parsers: List of corresponding parsers with get_raw_data method
            mappings: Field mappings
            output_path: Output file path
            sheet_name: Target sheet name

        Returns:
            Path to generated file
        """
        # Collect all data from sources
        all_data = []
        for parser in data_parsers:
            raw_data = parser.get_raw_data(sheet_name)
            all_data.extend(raw_data)

        # Generate output
        return self.generate(
            data=all_data,
            mappings=mappings,
            output_path=output_path,
            sheet_name=sheet_name,
            append_mode=False,
        )
