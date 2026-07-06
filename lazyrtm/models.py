from dataclasses import dataclass, field
from typing import Optional


@dataclass
class RequirementItem:
    id: str
    title: str
    description: str
    doc_type: str
    source_refs: list[str] = field(default_factory=list)
    section_number: str = ""
    sil_level: str = ""
    metadata: dict[str, str] = field(default_factory=dict)
    source_file: str = ""

    def __hash__(self):
        return hash((self.id, self.doc_type))


@dataclass
class TraceLink:
    source_id: str
    source_doc: str
    target_id: str
    target_doc: str
    relation: str = "正向追溯"
    source_field: str = ""

    def __hash__(self):
        return hash((self.source_id, self.target_id, self.relation))


@dataclass
class ParseResult:
    document_type: str
    document_label: str
    source_file: str
    items: list[RequirementItem] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    metadata: dict = field(default_factory=dict)
