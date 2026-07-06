from abc import ABC, abstractmethod
from typing import Optional
from ..models import ParseResult, RequirementItem


class BaseParser(ABC):
    def __init__(self, config: dict):
        self.config = config

    @abstractmethod
    def parse(self, filepath: str) -> ParseResult:
        ...

    @classmethod
    def clean_id(cls, raw: str) -> str:
        raw = raw.strip().rstrip("。.,；;")
        raw = raw.replace(" ", "_").replace("　", "_")
        raw = raw.replace("__", "_")
        return raw

    @classmethod
    def extract_ids_from_text(cls, text: str, prefix: str) -> list[str]:
        import re
        pattern = rf'{prefix}_[A-Z]{{2}}_\d+[ _]?[SBI]*'
        found = re.findall(pattern, text)
        result = []
        for f in found:
            f = f.strip().rstrip("。.,；; ")
            if f not in result:
                result.append(f)
        return result

    @classmethod
    def normalize_field_value(cls, value: str) -> str:
        value = value.strip().lstrip("：:").strip()
        return value
