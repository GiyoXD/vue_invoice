from typing import Any, Dict, List, Optional

from pydantic import BaseModel, ConfigDict, Field

from .cell import UnitRow


class TemplateFingerprint(BaseModel):
    """Source metadata identifying where a template layout was extracted from."""

    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    source_file: str = ""
    created_at: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "source_file": self.source_file,
            "created_at": self.created_at,
        }

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "TemplateFingerprint":
        return cls.model_validate(d)


class TemplateLayout(BaseModel):
    """Visual shell layout for a single worksheet (header/footer rows, column widths)."""

    # Ignore legacy empty header_images/footer_images keys when loading older DB records
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True, extra="ignore")

    header_rows: List[UnitRow] = Field(default_factory=list)
    footer_rows: List[UnitRow] = Field(default_factory=list)
    col_widths: Dict[str, float] = Field(default_factory=dict)
    original_footer_start_row: Optional[int] = None

    def to_dict(self) -> Dict[str, Any]:
        return {
            "header_rows": [r.to_dict() for r in self.header_rows],
            "footer_rows": [r.to_dict() for r in self.footer_rows],
            "col_widths": dict(self.col_widths),
            "original_footer_start_row": self.original_footer_start_row,
        }

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "TemplateLayout":
        return cls.model_validate(d)


class TemplateDocument(BaseModel):
    """Canonical contract for the persisted template_json blob."""

    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    fingerprint: TemplateFingerprint = Field(default_factory=TemplateFingerprint)
    template_layout: Dict[str, TemplateLayout]
    notes: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        result: Dict[str, Any] = {
            "fingerprint": self.fingerprint.to_dict(),
            "template_layout": {
                sheet_name: layout.to_dict()
                for sheet_name, layout in self.template_layout.items()
            },
        }
        if self.notes is not None:
            result["notes"] = self.notes
        return result

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "TemplateDocument":
        return cls.model_validate(d)
