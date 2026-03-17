"""
Data models for Template-in-Macro-Out.
All configuration and state is represented by these dataclasses.
"""

from __future__ import annotations
from dataclasses import dataclass, field
from typing import Optional, List, Dict, Any
import json
import datetime


# ---------------------------------------------------------------------------
# Cell / column formatting
# ---------------------------------------------------------------------------

@dataclass
class CellFormat:
    """Complete formatting specification for a single cell (or column default)."""
    font_name: str = "Calibri"
    font_size: float = 11.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    font_color: str = "FF000000"   # ARGB hex string

    bg_color: Optional[str] = None  # ARGB hex or None = no fill

    number_format: str = "General"

    h_align: str = "general"   # general | left | center | right | fill | justify
    v_align: str = "bottom"    # top | center | bottom | justify
    wrap_text: bool = False
    indent: int = 0

    border_left: Optional[str] = None    # openpyxl border style name or None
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
        obj = cls()
        for k, v in d.items():
            if hasattr(obj, k):
                setattr(obj, k, v)
        return obj


@dataclass
class TemplateColumn:
    """One column as extracted from the target template."""
    header: str
    index: int          # 0-based column index in the template
    width: float = 15.0
    header_format: CellFormat = field(default_factory=CellFormat)
    data_format: CellFormat = field(default_factory=CellFormat)

    def to_dict(self) -> dict:
        return {
            "header": self.header,
            "index": self.index,
            "width": self.width,
            "header_format": self.header_format.to_dict(),
            "data_format": self.data_format.to_dict(),
        }

    @classmethod
    def from_dict(cls, d: dict) -> "TemplateColumn":
        obj = cls(header=d["header"], index=d["index"])
        obj.width = d.get("width", 15.0)
        obj.header_format = CellFormat.from_dict(d.get("header_format", {}))
        obj.data_format = CellFormat.from_dict(d.get("data_format", {}))
        return obj


@dataclass
class TemplateConfig:
    """Full formatting specification extracted from a target template file."""
    file_path: str = ""
    header_row: int = 0          # 0-based row index of the header row
    data_start_row: int = 1      # 0-based row index where data begins
    columns: List[TemplateColumn] = field(default_factory=list)
    row_height: float = 15.0
    sheet_name: str = "Sheet1"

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
        obj = cls()
        obj.file_path = d.get("file_path", "")
        obj.header_row = d.get("header_row", 0)
        obj.data_start_row = d.get("data_start_row", 1)
        obj.row_height = d.get("row_height", 15.0)
        obj.sheet_name = d.get("sheet_name", "Sheet1")
        obj.columns = [TemplateColumn.from_dict(c) for c in d.get("columns", [])]
        return obj

    def header_names(self) -> List[str]:
        return [c.header for c in self.columns]


# ---------------------------------------------------------------------------
# Column mapping
# ---------------------------------------------------------------------------

TRANSFORM_TYPES = [
    "copy",        # copy value as-is
    "currency",    # parse to float, format as $#,##0.00
    "date",        # parse to date, format as mm/dd/yyyy
    "percentage",  # parse to float, format as 0.00%
    "text_id",     # force as text (SSN, NPI, claim IDs, etc.)
    "integer",     # parse to integer
]


@dataclass
class ColumnMapping:
    """Maps one source column → one template column with an optional transform."""
    source_col: str
    target_col: str
    transform: str = "copy"      # one of TRANSFORM_TYPES
    confidence: float = 0.0      # auto-match confidence 0-100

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
# Payer configuration
# ---------------------------------------------------------------------------

@dataclass
class PayerConfig:
    """All settings for one payer's automated processing pipeline."""
    name: str
    inbox_folder: str = ""
    source_sample_path: str = ""
    template_path: str = ""
    column_mappings: List[ColumnMapping] = field(default_factory=list)
    template_config: Optional[TemplateConfig] = None
    enabled: bool = True
    queue_paused: bool = False   # True when an error requires human review

    def to_dict(self) -> dict:
        return {
            "name": self.name,
            "inbox_folder": self.inbox_folder,
            "source_sample_path": self.source_sample_path,
            "template_path": self.template_path,
            "column_mappings": [m.to_dict() for m in self.column_mappings],
            "template_config": self.template_config.to_dict() if self.template_config else None,
            "enabled": self.enabled,
            "queue_paused": self.queue_paused,
        }

    @classmethod
    def from_dict(cls, d: dict) -> "PayerConfig":
        obj = cls(name=d["name"])
        obj.inbox_folder = d.get("inbox_folder", "")
        obj.source_sample_path = d.get("source_sample_path", "")
        obj.template_path = d.get("template_path", "")
        obj.enabled = d.get("enabled", True)
        obj.queue_paused = d.get("queue_paused", False)
        obj.column_mappings = [
            ColumnMapping.from_dict(m) for m in d.get("column_mappings", [])
        ]
        tc = d.get("template_config")
        obj.template_config = TemplateConfig.from_dict(tc) if tc else None
        return obj

    def output_folder(self) -> str:
        import os
        return os.path.join(self.inbox_folder, "output")

    def macros_folder(self) -> str:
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


# ---------------------------------------------------------------------------
# Processing results / log entries
# ---------------------------------------------------------------------------

@dataclass
class ProcessResult:
    """Result of processing one source file for one payer."""
    success: bool
    payer_name: str
    source_file: str
    output_file: str = ""
    macro_file: str = ""
    error_message: str = ""
    rows_processed: int = 0
    timestamp: datetime.datetime = field(default_factory=datetime.datetime.now)


@dataclass
class LogEntry:
    """One entry in the activity log."""
    timestamp: datetime.datetime
    payer_name: str
    message: str
    level: str = "info"       # info | success | warning | error
    source_file: str = ""
    output_file: str = ""
    needs_review: bool = False
