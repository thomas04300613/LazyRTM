from .docx_parser import StandardDocxParser, SwadDocxParser
from .xlsx_parser import SyrtXlsxParser, SwcXlsxParser


PARSER_MAP = {
    "standard": StandardDocxParser,
    "swad": SwadDocxParser,
    "syrt": SyrtXlsxParser,
    "swc": SwcXlsxParser,
}


def get_parser(parser_type: str, config: dict):
    cls = PARSER_MAP.get(parser_type)
    if cls is None:
        raise ValueError(f"Unknown parser type: {parser_type}")
    return cls(config)
