"""Core data structures for Excel parsing and field mapping."""

from dataclasses import dataclass, field
from typing import Any, Optional, List, Dict
from enum import Enum


class DataType(Enum):
    """Cell data types."""
    STRING = "string"
    NUMBER = "number"
    FORMULA = "formula"
    EMPTY = "empty"
    BOOLEAN = "boolean"
    DATE = "date"
    ERROR = "error"


@dataclass
class CellInfo:
    """Information about a single Excel cell."""
    address: str  # e.g., "A1"
    value: Any  # Cell value
    data_type: DataType  # Type of data
    formula: Optional[str] = None  # Formula string if cell contains formula
    format_info: Dict = field(default_factory=dict)  # Format metadata (font, color, etc.)

    def to_dict(self) -> Dict:
        """Convert to dictionary for JSON serialization."""
        return {
            "address": self.address,
            "value": self.value,
            "data_type": self.data_type.value,
            "formula": self.formula,
            "format_info": self.format_info,
        }

    @classmethod
    def from_dict(cls, data: Dict) -> "CellInfo":
        """Create from dictionary."""
        return cls(
            address=data["address"],
            value=data["value"],
            data_type=DataType(data["data_type"]),
            formula=data.get("formula"),
            format_info=data.get("format_info", {}),
        )


@dataclass
class SheetStructure:
    """Structure information for an Excel sheet."""
    name: str  # Sheet name
    headers: List[str]  # Column headers
    header_row: int  # Row number where headers are located (1-indexed)
    data_range: str  # Data area range, e.g., "A2:D100"
    cells: List[CellInfo] = field(default_factory=list)  # All cells in the sheet
    formula_cells: List[str] = field(default_factory=list)  # Addresses of formula cells
    dependencies: Dict[str, List[str]] = field(default_factory=dict)  # Formula dependency graph

    # Additional format information
    merged_ranges: List[str] = field(default_factory=list)  # Merged cell ranges
    column_widths: Dict[str, float] = field(default_factory=dict)  # Column widths
    row_heights: Dict[int, float] = field(default_factory=dict)  # Row heights

    def to_dict(self) -> Dict:
        """Convert to dictionary for JSON serialization."""
        return {
            "name": self.name,
            "headers": self.headers,
            "header_row": self.header_row,
            "data_range": self.data_range,
            "cells": [c.to_dict() for c in self.cells],
            "formula_cells": self.formula_cells,
            "dependencies": self.dependencies,
            "merged_ranges": self.merged_ranges,
            "column_widths": self.column_widths,
            "row_heights": self.row_heights,
        }

    @classmethod
    def from_dict(cls, data: Dict) -> "SheetStructure":
        """Create from dictionary."""
        return cls(
            name=data["name"],
            headers=data["headers"],
            header_row=data["header_row"],
            data_range=data["data_range"],
            cells=[CellInfo.from_dict(c) for c in data.get("cells", [])],
            formula_cells=data.get("formula_cells", []),
            dependencies=data.get("dependencies", {}),
            merged_ranges=data.get("merged_ranges", []),
            column_widths=data.get("column_widths", {}),
            row_heights=data.get("row_heights", {}),
        )


@dataclass
class FieldMapping:
    """Mapping between template and data source fields."""
    template_field: str  # Field name in template
    source_field: str  # Field name in data source
    confidence: float = 1.0  # AI confidence score (0-1)

    def to_dict(self) -> Dict:
        """Convert to dictionary for JSON serialization."""
        return {
            "template_field": self.template_field,
            "source_field": self.source_field,
            "confidence": self.confidence,
        }

    @classmethod
    def from_dict(cls, data: Dict) -> "FieldMapping":
        """Create from dictionary."""
        return cls(
            template_field=data["template_field"],
            source_field=data["source_field"],
            confidence=data.get("confidence", 1.0),
        )


@dataclass
class TemplateInfo:
    """Complete information about a template Excel file."""
    file_path: str  # Original file path
    sheets: List[SheetStructure] = field(default_factory=list)  # All sheets
    active_sheet: str = ""  # Name of the active/main sheet

    def get_sheet(self, name: str) -> Optional[SheetStructure]:
        """Get sheet by name."""
        for sheet in self.sheets:
            if sheet.name == name:
                return sheet
        return None

    def to_dict(self) -> Dict:
        """Convert to dictionary for JSON serialization."""
        return {
            "file_path": self.file_path,
            "sheets": [s.to_dict() for s in self.sheets],
            "active_sheet": self.active_sheet,
        }

    @classmethod
    def from_dict(cls, data: Dict) -> "TemplateInfo":
        """Create from dictionary."""
        return cls(
            file_path=data["file_path"],
            sheets=[SheetStructure.from_dict(s) for s in data.get("sheets", [])],
            active_sheet=data.get("active_sheet", ""),
        )


@dataclass
class DataSourceInfo:
    """Information about a data source Excel file."""
    file_path: str  # Original file path
    sheets: List[SheetStructure] = field(default_factory=list)  # All sheets
    headers: List[str] = field(default_factory=list)  # All unique headers
    row_count: int = 0  # Total number of data rows

    def to_dict(self) -> Dict:
        """Convert to dictionary for JSON serialization."""
        return {
            "file_path": self.file_path,
            "sheets": [s.to_dict() for s in self.sheets],
            "headers": self.headers,
            "row_count": self.row_count,
        }

    @classmethod
    def from_dict(cls, data: Dict) -> "DataSourceInfo":
        """Create from dictionary."""
        return cls(
            file_path=data["file_path"],
            sheets=[SheetStructure.from_dict(s) for s in data.get("sheets", [])],
            headers=data.get("headers", []),
            row_count=data.get("row_count", 0),
        )
