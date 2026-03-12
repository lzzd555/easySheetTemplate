"""
EasySheetTemplate - Excel template filling tool with AI-powered field mapping.

This package provides tools to:
- Parse Excel templates and extract structure
- Map fields between data sources and templates using AI
- Generate new Excel files preserving formats and formulas
"""

__version__ = "0.1.0"
__author__ = "EasySheetTemplate Team"

from easy_sheet_template.api import EasySheetTemplate
from easy_sheet_template.parser.structure import (
    CellInfo,
    SheetStructure,
    FieldMapping,
    TemplateInfo,
    DataSourceInfo,
)

__all__ = [
    "EasySheetTemplate",
    "CellInfo",
    "SheetStructure",
    "FieldMapping",
    "TemplateInfo",
    "DataSourceInfo",
]
