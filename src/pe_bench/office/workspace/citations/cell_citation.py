import re
from typing import Any

from pydantic import BaseModel, model_validator


def clean_docx_source_spans(spans: list[str] | None) -> list[str] | None:
    if not spans:
        return spans
    cleaned: list[str] = []
    for span in spans:
        span = re.sub(r"^#+\s*", "", span, flags=re.MULTILINE)
        span = re.sub(r"\n{2,}", "\n", span)
        span = span.strip()
        cleaned.append(span)
    return cleaned


class Citation(BaseModel):
    file_id: str | None = None
    filename: str | None = None
    title: str | None = None
    source_spans: list[str] | None = None
    source_spans_pages: list[int] | None = None
    cell_range: str | None = None
    sheet_name: str | None = None
    slide_number: int | None = None
    line_range: str | None = None
    source_label: str | None = None
    url: str | None = None
    mcp_id: str | None = None
    as_of: str | None = None

    @model_validator(mode="before")
    @classmethod
    def migrate_old_format(cls, data: Any) -> Any:
        if not isinstance(data, dict):
            return data
        source_spans_pages = data.get("source_spans_pages")
        if source_spans_pages and isinstance(source_spans_pages[0], list):
            data["source_spans_pages"] = [p[0] if p else 0 for p in source_spans_pages]
        return data

    @model_validator(mode="after")
    def require_file_xor_mcp(self) -> "Citation":
        has_file = self.file_id is not None
        has_mcp = self.source_label is not None
        if has_file == has_mcp:
            raise ValueError(
                "exactly one of file_id (file citation) or source_label "
                "(MCP citation) must be set"
            )
        return self

    @model_validator(mode="after")
    def clean_docx_spans(self) -> "Citation":
        if (
            self.filename is not None
            and self.filename.lower().endswith(".docx")
            and self.source_spans
        ):
            object.__setattr__(
                self, "source_spans", clean_docx_source_spans(self.source_spans)
            )
        return self
