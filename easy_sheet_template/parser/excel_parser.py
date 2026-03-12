"""Excel file parser using openpyxl."""

import re
from pathlib import Path
from typing import Optional, Union, List, Dict

from openpyxl import load_workbook, Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Font, Fill, Border, Alignment, PatternFill
from openpyxl.utils import get_column_letter, column_index_from_string

from easy_sheet_template.parser.structure import (
    CellInfo,
    DataType,
    SheetStructure,
    TemplateInfo,
    DataSourceInfo,
)


class ExcelParser:
    """Parser for Excel files to extract structure and data."""

    def __init__(self, file_path: Union[str, Path]):
        """
        Initialize parser with Excel file path.

        Args:
            file_path: Path to Excel file
        """
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"Excel file not found: {file_path}")

        self._workbook: Optional[Workbook] = None

    def _load_workbook(self) -> Workbook:
        """Load the workbook if not already loaded."""
        if self._workbook is None:
            self._workbook = load_workbook(
                self.file_path,
                data_only=False,  # Keep formulas
                keep_vba=False,
            )
        return self._workbook

    def _get_cell_data_type(self, cell: Cell) -> DataType:
        """Determine the data type of a cell."""
        if cell.data_type == "f":  # Formula
            return DataType.FORMULA
        elif cell.data_type == "s":  # String
            return DataType.STRING
        elif cell.data_type == "n":  # Number
            return DataType.NUMBER
        elif cell.data_type == "b":  # Boolean
            return DataType.BOOLEAN
        elif cell.data_type == "d":  # Date
            return DataType.DATE
        elif cell.data_type == "e":  # Error
            return DataType.ERROR
        else:
            return DataType.EMPTY

    def _extract_format_info(self, cell: Cell) -> dict:
        """Extract format information from a cell."""
        format_info = {}

        # Font
        if cell.font:
            font_info = {}
            if cell.font.name:
                font_info["name"] = cell.font.name
            if cell.font.size:
                font_info["size"] = cell.font.size
            if cell.font.bold:
                font_info["bold"] = cell.font.bold
            if cell.font.italic:
                font_info["italic"] = cell.font.italic
            if cell.font.color and cell.font.color.rgb:
                font_info["color"] = cell.font.color.rgb
            if font_info:
                format_info["font"] = font_info

        # Fill
        if cell.fill and isinstance(cell.fill, PatternFill) and cell.fill.start_color:
            if cell.fill.start_color.rgb and cell.fill.start_color.rgb != "00000000":
                format_info["fill"] = cell.fill.start_color.rgb

        # Alignment
        if cell.alignment:
            align_info = {}
            if cell.alignment.horizontal:
                align_info["horizontal"] = cell.alignment.horizontal
            if cell.alignment.vertical:
                align_info["vertical"] = cell.alignment.vertical
            if cell.alignment.wrap_text:
                align_info["wrap_text"] = cell.alignment.wrap_text
            if align_info:
                format_info["alignment"] = align_info

        # Border
        if cell.border and (cell.border.left or cell.border.right or
                           cell.border.top or cell.border.bottom):
            format_info["has_border"] = True

        # Number format
        if cell.number_format and cell.number_format != "General":
            format_info["number_format"] = cell.number_format

        return format_info

    def _parse_cell(self, cell: Cell) -> CellInfo:
        """Parse a single cell into CellInfo."""
        data_type = self._get_cell_data_type(cell)

        formula = None
        value = cell.value

        if data_type == DataType.FORMULA:
            formula = cell.value
            # For formula cells, we keep the formula as value
            value = None

        format_info = self._extract_format_info(cell)

        return CellInfo(
            address=cell.coordinate,
            value=value,
            data_type=data_type,
            formula=formula,
            format_info=format_info,
        )

    def _find_header_row(self, ws, max_rows: int = 20) -> int:
        """
        Find the header row by looking for a row with mostly non-empty strings.
        Prefers rows with more consecutive non-empty cells.

        Args:
            ws: Worksheet
            max_rows: Maximum rows to search

        Returns:
            Header row number (1-indexed), defaults to 1 if not found
        """
        best_row = 1
        best_score = 0

        for row_idx in range(1, min(max_rows + 1, ws.max_row + 1)):
            string_count = 0
            non_empty_count = 0
            consecutive_count = 0
            max_consecutive = 0

            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                if cell.value is not None:
                    non_empty_count += 1
                    consecutive_count += 1
                    max_consecutive = max(max_consecutive, consecutive_count)
                    if isinstance(cell.value, str) and not str(cell.value).startswith('='):
                        string_count += 1
                else:
                    consecutive_count = 0

            # Score based on: string ratio, consecutive cells, and minimum 2 non-empty cells
            if non_empty_count >= 2:
                string_ratio = string_count / non_empty_count if non_empty_count > 0 else 0
                score = string_ratio * 0.5 + (max_consecutive / ws.max_column) * 0.5

                if score > best_score:
                    best_score = score
                    best_row = row_idx

        return best_row

        return 1  # Default to first row

    def _extract_headers(self, ws, header_row: int) -> List[str]:
        """Extract headers from the specified row."""
        headers = []
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=header_row, column=col_idx)
            value = cell.value
            if value is not None:
                headers.append(str(value).strip())
            else:
                headers.append(f"Column_{get_column_letter(col_idx)}")
        return headers

    def _get_data_range(self, ws, header_row: int) -> str:
        """Get the data range string."""
        start_col = get_column_letter(1)
        end_col = get_column_letter(ws.max_column)
        start_row = header_row + 1
        end_row = max(ws.max_row, header_row + 1)

        return f"{start_col}{start_row}:{end_col}{end_row}"

    def _extract_formula_dependencies(self, formula: str) -> List[str]:
        """Extract cell references from a formula."""
        if not formula:
            return []

        # Pattern to match cell references like A1, $A$1, Sheet1!A1, etc.
        pattern = r"(?:'?[^'!]+'!)?\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?"
        matches = re.findall(pattern, str(formula))
        return list(set(matches))

    def parse_sheet(self, ws) -> SheetStructure:
        """
        Parse a single worksheet.

        Args:
            ws: openpyxl worksheet object

        Returns:
            SheetStructure with sheet information
        """
        header_row = self._find_header_row(ws)
        headers = self._extract_headers(ws, header_row)
        data_range = self._get_data_range(ws, header_row)

        cells = []
        formula_cells = []
        dependencies = {}

        # Parse all cells
        for row in ws.iter_rows():
            for cell in row:
                cell_info = self._parse_cell(cell)
                cells.append(cell_info)

                if cell_info.data_type == DataType.FORMULA:
                    formula_cells.append(cell_info.address)
                    deps = self._extract_formula_dependencies(cell_info.formula)
                    if deps:
                        dependencies[cell_info.address] = deps

        # Extract merged ranges
        merged_ranges = [str(mr) for mr in ws.merged_cells.ranges]

        # Extract column widths
        column_widths = {}
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            if col_letter in ws.column_dimensions:
                column_widths[col_letter] = ws.column_dimensions[col_letter].width or 8.43

        # Extract row heights
        row_heights = {}
        for row_idx in range(1, ws.max_row + 1):
            if row_idx in ws.row_dimensions:
                height = ws.row_dimensions[row_idx].height
                if height:
                    row_heights[row_idx] = height

        return SheetStructure(
            name=ws.title,
            headers=headers,
            header_row=header_row,
            data_range=data_range,
            cells=cells,
            formula_cells=formula_cells,
            dependencies=dependencies,
            merged_ranges=merged_ranges,
            column_widths=column_widths,
            row_heights=row_heights,
        )

    def parse_template(self) -> TemplateInfo:
        """
        Parse the Excel file as a template.

        Returns:
            TemplateInfo with complete template structure
        """
        wb = self._load_workbook()

        sheets = []
        for ws in wb.worksheets:
            sheet_structure = self.parse_sheet(ws)
            sheets.append(sheet_structure)

        active_sheet = wb.active.title if wb.active else (sheets[0].name if sheets else "")

        return TemplateInfo(
            file_path=str(self.file_path),
            sheets=sheets,
            active_sheet=active_sheet,
        )

    def parse_data_source(self) -> DataSourceInfo:
        """
        Parse the Excel file as a data source.

        Returns:
            DataSourceInfo with data source information
        """
        wb = self._load_workbook()

        sheets = []
        all_headers = set()
        total_rows = 0

        for ws in wb.worksheets:
            sheet_structure = self.parse_sheet(ws)
            sheets.append(sheet_structure)

            # Collect headers
            all_headers.update(sheet_structure.headers)

            # Count data rows
            if sheet_structure.header_row < ws.max_row:
                total_rows += ws.max_row - sheet_structure.header_row

        return DataSourceInfo(
            file_path=str(self.file_path),
            sheets=sheets,
            headers=list(all_headers),
            row_count=total_rows,
        )

    def get_raw_data(self, sheet_name: Optional[str] = None) -> List[Dict]:
        """
        Get raw data as list of dictionaries.

        Args:
            sheet_name: Specific sheet name, or None for active sheet

        Returns:
            List of row dictionaries with header keys
        """
        wb = self._load_workbook()

        if sheet_name:
            ws = wb[sheet_name]
        else:
            ws = wb.active

        sheet_structure = self.parse_sheet(ws)
        headers = sheet_structure.headers
        header_row = sheet_structure.header_row

        data = []
        for row_idx in range(header_row + 1, ws.max_row + 1):
            row_data = {}
            has_data = False

            for col_idx, header in enumerate(headers, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)
                value = cell.value

                # Handle formula cells - get calculated value
                if cell.data_type == "f":
                    # We store the formula, not the calculated value
                    # For data sources, formulas are usually not expected in data area
                    pass

                row_data[header] = value
                if value is not None:
                    has_data = True

            if has_data:
                data.append(row_data)

        return data

    def close(self):
        """Close the workbook."""
        if self._workbook:
            self._workbook.close()
            self._workbook = None
