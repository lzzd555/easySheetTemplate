"""Basic tests for EasySheetTemplate."""

import pytest
from pathlib import Path
import tempfile
import os

from easy_sheet_template.parser.structure import (
    CellInfo,
    DataType,
    SheetStructure,
    FieldMapping,
    TemplateInfo,
    DataSourceInfo,
)
from easy_sheet_template.encoder.sheet_encoder import SheetEncoder
from easy_sheet_template.mapper.field_mapper import FieldMapper


class TestCellInfo:
    """Tests for CellInfo dataclass."""

    def test_create_cell_info(self):
        """Test creating a CellInfo object."""
        cell = CellInfo(
            address="A1",
            value="Hello",
            data_type=DataType.STRING,
        )
        assert cell.address == "A1"
        assert cell.value == "Hello"
        assert cell.data_type == DataType.STRING
        assert cell.formula is None

    def test_cell_info_to_dict(self):
        """Test CellInfo serialization."""
        cell = CellInfo(
            address="B2",
            value=42,
            data_type=DataType.NUMBER,
            format_info={"bold": True},
        )
        d = cell.to_dict()
        assert d["address"] == "B2"
        assert d["value"] == 42
        assert d["data_type"] == "number"
        assert d["format_info"]["bold"] is True

    def test_cell_info_from_dict(self):
        """Test CellInfo deserialization."""
        d = {
            "address": "C3",
            "value": "=SUM(A1:A10)",
            "data_type": "formula",
            "formula": "=SUM(A1:A10)",
        }
        cell = CellInfo.from_dict(d)
        assert cell.address == "C3"
        assert cell.data_type == DataType.FORMULA
        assert cell.formula == "=SUM(A1:A10)"


class TestSheetStructure:
    """Tests for SheetStructure dataclass."""

    def test_create_sheet_structure(self):
        """Test creating a SheetStructure object."""
        sheet = SheetStructure(
            name="Sheet1",
            headers=["Name", "Age", "City"],
            header_row=1,
            data_range="A2:C100",
        )
        assert sheet.name == "Sheet1"
        assert len(sheet.headers) == 3
        assert sheet.header_row == 1

    def test_sheet_structure_to_dict(self):
        """Test SheetStructure serialization."""
        sheet = SheetStructure(
            name="Data",
            headers=["A", "B"],
            header_row=1,
            data_range="A2:B10",
            formula_cells=["B2"],
        )
        d = sheet.to_dict()
        assert d["name"] == "Data"
        assert d["headers"] == ["A", "B"]
        assert d["formula_cells"] == ["B2"]

    def test_sheet_structure_from_dict(self):
        """Test SheetStructure deserialization."""
        d = {
            "name": "Test",
            "headers": ["X", "Y", "Z"],
            "header_row": 2,
            "data_range": "A3:C50",
            "cells": [],
            "formula_cells": [],
            "dependencies": {},
        }
        sheet = SheetStructure.from_dict(d)
        assert sheet.name == "Test"
        assert sheet.header_row == 2


class TestFieldMapping:
    """Tests for FieldMapping dataclass."""

    def test_create_field_mapping(self):
        """Test creating a FieldMapping object."""
        mapping = FieldMapping(
            template_field="用户名",
            source_field="name",
            confidence=0.95,
        )
        assert mapping.template_field == "用户名"
        assert mapping.source_field == "name"
        assert mapping.confidence == 0.95

    def test_field_mapping_serialization(self):
        """Test FieldMapping serialization and deserialization."""
        mapping = FieldMapping(
            template_field="金额",
            source_field="amount",
            confidence=0.88,
        )
        d = mapping.to_dict()
        restored = FieldMapping.from_dict(d)
        assert restored.template_field == mapping.template_field
        assert restored.source_field == mapping.source_field
        assert restored.confidence == mapping.confidence


class TestTemplateInfo:
    """Tests for TemplateInfo dataclass."""

    def test_create_template_info(self):
        """Test creating a TemplateInfo object."""
        sheet = SheetStructure(
            name="Main",
            headers=["A", "B"],
            header_row=1,
            data_range="A2:B10",
        )
        template = TemplateInfo(
            file_path="template.xlsx",
            sheets=[sheet],
            active_sheet="Main",
        )
        assert template.file_path == "template.xlsx"
        assert len(template.sheets) == 1
        assert template.active_sheet == "Main"

    def test_get_sheet(self):
        """Test getting a sheet by name."""
        sheet1 = SheetStructure(
            name="Sheet1",
            headers=["A"],
            header_row=1,
            data_range="A2:A10",
        )
        sheet2 = SheetStructure(
            name="Sheet2",
            headers=["B"],
            header_row=1,
            data_range="B2:B10",
        )
        template = TemplateInfo(
            file_path="test.xlsx",
            sheets=[sheet1, sheet2],
        )
        assert template.get_sheet("Sheet1") == sheet1
        assert template.get_sheet("Sheet2") == sheet2
        assert template.get_sheet("NonExistent") is None


class TestDataSourceInfo:
    """Tests for DataSourceInfo dataclass."""

    def test_create_data_source_info(self):
        """Test creating a DataSourceInfo object."""
        sheet = SheetStructure(
            name="Data",
            headers=["Name", "Value"],
            header_row=1,
            data_range="A2:B100",
        )
        ds = DataSourceInfo(
            file_path="data.xlsx",
            sheets=[sheet],
            headers=["Name", "Value"],
            row_count=99,
        )
        assert ds.file_path == "data.xlsx"
        assert ds.row_count == 99
        assert "Name" in ds.headers


class TestSheetEncoder:
    """Tests for SheetEncoder."""

    def test_encode_cell(self):
        """Test encoding a cell."""
        cell = CellInfo(
            address="A1",
            value="Test",
            data_type=DataType.STRING,
        )
        encoded = SheetEncoder.encode_cell(cell)
        assert encoded["address"] == "A1"
        assert encoded["type"] == "string"
        assert encoded["value"] == "Test"

    def test_encode_formula_cell(self):
        """Test encoding a formula cell."""
        cell = CellInfo(
            address="B1",
            value=None,
            data_type=DataType.FORMULA,
            formula="=SUM(A1:A10)",
        )
        encoded = SheetEncoder.encode_cell(cell)
        assert encoded["type"] == "formula"
        assert encoded["formula"] == "=SUM(A1:A10)"

    def test_encode_for_mapping(self):
        """Test encoding for field mapping."""
        template = TemplateInfo(
            file_path="template.xlsx",
            sheets=[
                SheetStructure(
                    name="Main",
                    headers=["Name", "Age"],
                    header_row=1,
                    data_range="A2:B10",
                )
            ],
            active_sheet="Main",
        )
        ds = DataSourceInfo(
            file_path="data.xlsx",
            headers=["full_name", "age_years"],
            row_count=10,
        )
        encoded = SheetEncoder.encode_for_mapping(template, [ds])
        assert "template" in encoded
        assert "data_sources" in encoded
        assert encoded["template"]["headers"] == ["Name", "Age"]
        assert "full_name" in encoded["all_data_headers"]


class TestFieldMapper:
    """Tests for FieldMapper."""

    def test_rule_based_mapping_exact_match(self):
        """Test exact field name matching."""
        mapper = FieldMapper()
        mappings = mapper.rule_based_mapping(
            template_headers=["Name", "Age", "City"],
            data_headers=["Name", "Age", "City"],
        )
        assert len(mappings) == 3
        for m in mappings:
            assert m.confidence == 1.0
            assert m.template_field == m.source_field

    def test_rule_based_mapping_fuzzy(self):
        """Test fuzzy field name matching."""
        mapper = FieldMapper()
        mappings = mapper.rule_based_mapping(
            template_headers=["用户名", "年龄"],
            data_headers=["user_name", "age"],
        )
        # Should return mappings (though with lower confidence)
        assert len(mappings) == 2

    def test_similarity_score(self):
        """Test string similarity calculation."""
        mapper = FieldMapper()
        assert mapper._similarity_score("Name", "Name") == 1.0
        assert mapper._similarity_score("Name", "name") == 1.0
        assert mapper._similarity_score("user_name", "userName") > 0.5

    def test_validate_mapping(self):
        """Test mapping validation."""
        mapper = FieldMapper()
        mappings = [
            FieldMapping("A", "a", 0.9),
            FieldMapping("B", "", 0.0),  # Unmapped
            FieldMapping("C", "c", 0.3),  # Low confidence
        ]
        warnings = mapper.validate_mapping(mappings)
        assert len(warnings) >= 2
        assert any("not mapped" in w for w in warnings)
        assert any("low confidence" in w for w in warnings)

    def test_apply_manual_mapping(self):
        """Test applying manual mapping overrides."""
        mapper = FieldMapper()
        original = [
            FieldMapping("A", "a", 0.5),
            FieldMapping("B", "b", 0.8),
        ]
        overrides = {"A": "new_a"}
        updated = mapper.apply_manual_mapping(original, overrides)
        assert updated[0].source_field == "new_a"
        assert updated[0].confidence == 1.0
        assert updated[1].source_field == "b"


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
