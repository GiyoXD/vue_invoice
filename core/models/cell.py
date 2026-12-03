from typing import Any, Dict, List, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator


def _filter_empty(d: Dict[str, Any]) -> Dict[str, Any]:
    """Remove keys with values of None, False, or empty string."""
    return {k: v for k, v in d.items() if v not in (None, False, "")}


# ==============================================================================
# STYLE SUB-MODELS (Visual Styling of Cells)
# ==============================================================================

class FontStyle(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    name: Optional[str] = None
    size: Optional[float] = None
    bold: bool = False
    italic: bool = False
    color: Optional[str] = None

    @field_validator("bold", "italic", mode="before")
    @classmethod
    def _none_to_false(cls, v: Any) -> Any:
        return False if v is None else v

    def to_dict(self) -> Dict[str, Any]:
        return _filter_empty({
            "name": self.name,
            "size": self.size,
            "bold": self.bold,
            "italic": self.italic,
            "color": self.color,
        })

    @classmethod
    def from_dict(cls, d: Optional[Dict[str, Any]]) -> Optional["FontStyle"]:
        if not d:
            return None
        return cls.model_validate(d)


class AlignmentStyle(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    horizontal: Optional[str] = None
    vertical: Optional[str] = None
    wrap_text: bool = False

    @field_validator("wrap_text", mode="before")
    @classmethod
    def _none_to_false(cls, v: Any) -> Any:
        return False if v is None else v

    def to_dict(self) -> Dict[str, Any]:
        return _filter_empty({
            "horizontal": self.horizontal,
            "vertical": self.vertical,
            "wrap_text": self.wrap_text,
        })

    @classmethod
    def from_dict(cls, d: Optional[Dict[str, Any]]) -> Optional["AlignmentStyle"]:
        if not d:
            return None
        return cls.model_validate(d)


class FillStyle(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    fill_type: Optional[str] = Field(default=None, alias="type")
    color: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return _filter_empty({
            "type": self.fill_type,
            "color": self.color,
        })

    @classmethod
    def from_dict(cls, d: Optional[Dict[str, Any]]) -> Optional["FillStyle"]:
        if not d:
            return None
        return cls.model_validate(d)


class BorderStyle(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    left: Optional[str] = None
    right: Optional[str] = None
    top: Optional[str] = None
    bottom: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return _filter_empty({
            "left": self.left,
            "right": self.right,
            "top": self.top,
            "bottom": self.bottom,
        })

    @classmethod
    def from_dict(cls, d: Optional[Dict[str, Any]]) -> Optional["BorderStyle"]:
        if not d:
            return None
        return cls.model_validate(d)


class CellStyle(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    font: Optional[FontStyle] = None
    alignment: Optional[AlignmentStyle] = None
    fill: Optional[FillStyle] = None
    border: Optional[BorderStyle] = None
    number_format: str = "General"

    @field_validator("number_format", mode="before")
    @classmethod
    def _none_to_general(cls, v: Any) -> Any:
        return "General" if v is None else v

    def to_dict(self) -> Dict[str, Any]:
        return _filter_empty({
            "font": self.font.to_dict() if self.font else None,
            "alignment": self.alignment.to_dict() if self.alignment else None,
            "fill": self.fill.to_dict() if self.fill else None,
            "border": self.border.to_dict() if self.border else None,
            "number_format": self.number_format if self.number_format != "General" else None,
        })

    @classmethod
    def from_dict(cls, d: Optional[Dict[str, Any]]) -> Optional["CellStyle"]:
        if not d:
            return None
        return cls.model_validate(d)


# ==============================================================================
# LAYOUT STRUCTURE MODELS (Positioning, Merges, Rows, Grid Layout)
# ==============================================================================

class TemplateMerge(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    min_col: int
    max_col: int
    row_span: int = 1
    value: str = ""


class UnitCell(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    col_index: int
    value: Optional[Any] = None
    style: Optional[CellStyle] = None
    merge: Optional[TemplateMerge] = None

    def to_dict(self) -> Dict[str, Any]:
        return {
            k: v
            for k, v in {
                "col_index": self.col_index,
                "value": self.value,
                "style": self.style.to_dict() if self.style else None,
                "merge": {
                    "min_col": self.merge.min_col,
                    "max_col": self.merge.max_col,
                    "row_span": self.merge.row_span,
                    "value": self.merge.value,
                }
                if self.merge
                else None,
            }.items()
            if v is not None
        }

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "UnitCell":
        return cls.model_validate(d)


class UnitRow(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    relative_index: int
    height: Optional[float] = None
    cells: List[UnitCell] = Field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "relative_index": self.relative_index,
            "height": self.height,
            "cells": [c.to_dict() for c in self.cells],
        }

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "UnitRow":
        return cls.model_validate(d)
