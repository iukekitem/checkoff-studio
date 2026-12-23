from __future__ import annotations

from datetime import date
from typing import Literal, Optional
from pydantic import BaseModel, Field


class CheckoffMetadata(BaseModel):
    title: str = "Technical Standard Compliance Checkoff"
    standard_name: str = "Event Wagering Systems Technical Standard"
    standard_version: str = "Version 2.0"
    checkoff_id: str = "STD-CHK-001"
    approved_by: str = ""
    revision_date: str = Field(default_factory=lambda: date.today().strftime("%m/%d/%Y"))
    last_verified: str = Field(default_factory=lambda: date.today().strftime("%m/%d/%Y"))
    author_initials: str = "QA"
    jurisdiction_note: str = (
        "PLEASE NOTE: THIS CHECKOFF CONTAINS THE APPLICABLE TECHNICAL REQUIREMENTS "
        "EXTRACTED FROM THE SOURCE STANDARD OR REGULATION. PLEASE REFER TO APPLICABLE "
        "JURISDICTIONAL MAPPINGS THAT OBSERVE OR ADOPT THIS STANDARD."
    )
    source_filename: str = ""
    version_history_note: str = "Newly created checkoff."


class CheckoffItem(BaseModel):
    id: str
    level: Literal["stem", "letter", "roman", "note", "info"] = "stem"
    label: str = ""  # e.g., "a)", "i.", "NOTE:", ""
    text: str
    testable: bool = True
    included: bool = True


class CheckoffClause(BaseModel):
    clause_id: str  # e.g., "2.2.1", "A.2.3", "Art. 5º"
    title: str
    items: list[CheckoffItem] = Field(default_factory=list)
    included: bool = True


class CheckoffSection(BaseModel):
    section_id: str  # e.g., "2.2", "A.2", "CAP. I"
    title: str
    clauses: list[CheckoffClause] = Field(default_factory=list)
    included: bool = True


class CheckoffChapter(BaseModel):
    chapter_id: str  # e.g., "Chapter 2", "Appendix A"
    title: str
    sections: list[CheckoffSection] = Field(default_factory=list)
    included: bool = True
    is_informational: bool = False


class ParseStats(BaseModel):
    total_pages: int = 0
    total_chapters: int = 0
    total_sections: int = 0
    total_clauses: int = 0
    total_items: int = 0
    testable_items: int = 0
    parse_seconds: float = 0.0
    detected_format: str = "technical_standard"


class CheckoffDocument(BaseModel):
    metadata: CheckoffMetadata = Field(default_factory=CheckoffMetadata)
    chapters: list[CheckoffChapter] = Field(default_factory=list)
    parser_mode: str = "offline_deterministic"
    stats: ParseStats = Field(default_factory=ParseStats)


class AIConfig(BaseModel):
    provider: Literal["none", "gemini", "ollama", "azure_openai"] = "none"
    api_key: Optional[str] = None
    model: Optional[str] = None
    endpoint: Optional[str] = None
    translate_to_english: bool = False


class ExportRequest(BaseModel):
    document: CheckoffDocument
    logo_base64: Optional[str] = None
