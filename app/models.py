"""
Data models for Template-in-Macro-Out.
All dataclasses used throughout the application.
"""

from dataclasses import dataclass, field
from typing import Optional, List, Dict, Any
from datetime import datetime


# ---------------------------------------------------------------------------
# Cell / formatting models
# ---------------------------------------------------------------------------

@dataclass
class CellFormat:
    """Represents all formatting attributes for a single cell."""
    font_name: str = "Calibri"
    font_size: float = 11.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    font_color: str = "FF000000"   # ARGB hex string
    bg_color: Optional[str] = None  # ARGB hex string, None = no fill

    number_format: str = "General"

    h_align: str = "general"   # left / center / right / general / justify
    v_align: str = "bottom"    # top / center / bottom
    wrap_text: bool = False
    indent: int = 0

    border_left: Optional[str] = None    # openpyxl border style string
    border_right: Optional[str] = None
    border_top: Optional[str] = None
    border_bottom: Optional[str] = None
    border_left_color: str = "FF000000"
    border_right_color: str = "FF000000"
    border_top_color: str = "FF000000"
    border_bottom_color: str = "FF000000"

    def to_dict(self) -> dict:
        return self.__dict__.copy()

    @classmethod
    def from_dict(cls, d: dict) -> "CellFormat":
        f = cls()
        for k, v in d.items():
            if hasattr(f, k):
                setattr(f, k, v)
        return f


@dataclass
class TemplateColumn:
    """One column in the target template."""
    header: str
    index: int              # 0-based column index in the template sheet
    width: float = 15.0     # column width in Excel units
    data_format: CellFormat = field(default_factory=CellFormat)
    header_format: CellFormat = field(default_factory=CellFormat)

    def to_dict(self) -> dict:
        return {
            "header": self.header,
            "index": self.index,
            "width": self.width,
            "data_format": self.data_format.to_dict(),
            "header_format": self.header_format.to_dict(),
        }

    @classmethod
    def from_dict(cls, d: dict) -> "TemplateColumn":
        col = cls(header=d["header"], index=d["index"])
        col.width = d.get("width", 15.0)
        col.data_format = CellFormat.from_dict(d.get("data_format", {}))
        col.header_format = CellFormat.from_dict(d.get("header_format", {}))
        return col


@dataclass
class TemplateConfig:
    """Complete description of the target template structure and formatting."""
    file_path: str = ""
    header_row: int = 0        # 0-based row index where headers live
    data_start_row: int = 1    # 0-based first data row
    columns: List[TemplateColumn] = field(default_factory=list)
    row_height: float = 15.0
    sheet_name: str = "Sheet1"
    # Extra rows before header (e.g. title/logo rows) – stored as raw cell values
    pre_header: List[List[Any]] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "file_path": self.file_path,
            "header_row": self.header_row,
            "data_start_row": self.data_start_row,
            "columns": [c.to_dict() for c in self.columns],
            "row_height": self.row_height,
            "sheet_name": self.sheet_name,
        }

    @classmethod
    def from_dict(cls, d: dict) -> "TemplateConfig":
        cfg = cls()
        cfg.file_path = d.get("file_path", "")
        cfg.header_row = d.get("header_row", 0)
        cfg.data_start_row = d.get("data_start_row", 1)
        cfg.row_height = d.get("row_height", 15.0)
        cfg.sheet_name = d.get("sheet_name", "Sheet1")
        cfg.columns = [TemplateColumn.from_dict(c) for c in d.get("columns", [])]
        return cfg


# ---------------------------------------------------------------------------
# Column mapping
# ---------------------------------------------------------------------------

TRANSFORM_TYPES = ["copy", "currency", "date", "percentage", "text_id", "integer", "text"]
TRANSFORM_LABELS = {
    "copy": "Copy as-is",
    "currency": "Currency ($)",
    "date": "Date (mm/dd/yyyy)",
    "percentage": "Percentage (%)",
    "text_id": "ID / Code (keep as text)",
    "integer": "Integer",
    "text": "Plain text",
}


@dataclass
class ColumnMapping:
    """Maps one source column to one target template column."""
    source_col: str
    target_col: str
    transform: str = "copy"    # one of TRANSFORM_TYPES
    confidence: float = 0.0    # 0-100, auto-match confidence (0 = manual)

    def to_dict(self) -> dict:
        return {
            "source_col": self.source_col,
            "target_col": self.target_col,
            "transform": self.transform,
        }

    @classmethod
    def from_dict(cls, d: dict) -> "ColumnMapping":
        return cls(
            source_col=d["source_col"],
            target_col=d["target_col"],
            transform=d.get("transform", "copy"),
        )


# ---------------------------------------------------------------------------
# Payer config
# ---------------------------------------------------------------------------

@dataclass
class PayerConfig:
    """All configuration for a single payer."""
    name: str
    inbox_folder: str = ""
    source_sample_path: str = ""
    template_path: str = ""
    column_mappings: List[ColumnMapping] = field(default_factory=list)
    template_config: Optional[TemplateConfig] = None
    enabled: bool = True
    queue_paused: bool = False   # True when a file failed and needs human review

    def output_folder(self) -> str:
        """Returns the path to the output subfolder (created on demand)."""
        import os
        return os.path.join(self.inbox_folder, "output")

    def macros_folder(self) -> str:
        """Returns the path to the macros subfolder (created on demand)."""
        import os
        return os.path.join(self.inbox_folder, "macros")

    def errors_folder(self) -> str:
        import os
        return os.path.join(self.inbox_folder, "errors")

    def is_configured(self) -> bool:
        return bool(
            self.inbox_folder
            and self.template_path
            and self.column_mappings
            and self.template_config
        )

    def to_dict(self) -> dict:
        return {
            "name": self.name,
            "inbox_folder": self.inbox_folder,
            "source_sample_path": self.source_sample_path,
            "template_path": self.template_path,
            "column_mappings": [m.to_dict() for m in self.column_mappings],
            "template_config": self.template_config.to_dict() if self.template_config else None,
            "enabled": self.enabled,
        }

    @classmethod
    def from_dict(cls, d: dict) -> "PayerConfig":
        p = cls(name=d["name"])
        p.inbox_folder = d.get("inbox_folder", "")
        p.source_sample_path = d.get("source_sample_path", "")
        p.template_path = d.get("template_path", "")
        p.enabled = d.get("enabled", True)
        p.column_mappings = [ColumnMapping.from_dict(m) for m in d.get("column_mappings", [])]
        tc = d.get("template_config")
        p.template_config = TemplateConfig.from_dict(tc) if tc else None
        return p


# ---------------------------------------------------------------------------
# Runtime events / results
# ---------------------------------------------------------------------------

@dataclass
class LogEntry:
    """A single entry in the activity log."""
    timestamp: datetime
    payer_name: str
    message: str
    level: str = "info"        # info / success / warning / error
    source_file: str = ""
    output_file: str = ""
    needs_review: bool = False


@dataclass
class ProcessResult:
    """Result of processing one source file."""
    success: bool
    source_file: str
    output_file: str = ""
    macro_file: str = ""
    error_message: str = ""
    rows_processed: int = 0
