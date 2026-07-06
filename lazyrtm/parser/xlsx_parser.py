import re
import os
from typing import Optional
from openpyxl import load_workbook
from ..models import RequirementItem, TraceLink, ParseResult
from .base import BaseParser


class SyrtXlsxParser(BaseParser):
    def parse(self, filepath: str) -> ParseResult:
        prefix = self.config["prefix"]
        doc_label = self.config.get("label", prefix)
        result = ParseResult(document_type=prefix, document_label=doc_label, source_file=filepath)

        wb = load_workbook(filepath, data_only=True)
        sheet = wb.active
        sheet_name = sheet.title

        syrt_tc_ids = set()
        syr_ids = set()
        links: list[tuple[str, str]] = []

        max_row = sheet.max_row or 0
        for row_idx in range(3, max_row + 1):
            row = (
                sheet.cell(row=row_idx, column=1).value,
                sheet.cell(row=row_idx, column=2).value,
                sheet.cell(row=row_idx, column=3).value,
                sheet.cell(row=row_idx, column=4).value,
                sheet.cell(row=row_idx, column=5).value,
                sheet.cell(row=row_idx, column=6).value,
            )
            if len(row) < 4:
                continue
            syr_id = str(row[1]).strip() if row[1] else ""
            tc_cell = str(row[3]).strip() if row[3] else ""

            if not syr_id or not tc_cell:
                continue

            syr_id = syr_id.rstrip("。.,；; ")
            syr_ids.add(syr_id)

            tc_ids = self._expand_tc_ids(tc_cell)
            for tc in tc_ids:
                syrt_tc_ids.add(tc)
                links.append((tc, syr_id))

        for tc_id in sorted(syrt_tc_ids):
            item = RequirementItem(
                id=tc_id,
                title=f"測試案例 {tc_id}",
                description="",
                doc_type=prefix,
                source_file=filepath,
            )
            result.items.append(item)

        result.metadata = {
            "trace_links": links,
            "syr_ids": sorted(syr_ids),
            "sheet_name": sheet_name,
        }

        wb.close()
        return result

    def _expand_tc_ids(self, cell_text: str) -> list[str]:
        ids = set()
        parts = cell_text.replace("\n", " ").replace("\r", " ").split()
        for part in parts:
            part = part.strip()
            if not part:
                continue
            if "~" in part:
                ids.update(self._expand_range(part))
            else:
                clean = part.rstrip("。.,；; ")
                if self._is_valid_tc_id(clean):
                    ids.add(clean)
        return sorted(ids)

    def _expand_range(self, part: str) -> list[str]:
        left, right = part.split("~", 1)
        left = left.strip()
        right = right.strip()

        m_left = re.match(r'(SYRT_[A-Z0-9_]+_TC)(\d+)$', left)
        if not m_left:
            return []

        prefix = m_left.group(1)
        start = int(m_left.group(2))

        m_right = re.match(r'(?:SYRT_[A-Z0-9_]+_TC)?(\d+)$', right)
        if not m_right:
            return []

        end = int(m_right.group(1))
        return [f"{prefix}{i:02d}" for i in range(start, end + 1)]

    def _is_valid_tc_id(self, text: str) -> bool:
        return bool(re.match(r'SYRT_[A-Z0-9_]+_TC\d+', text))

    @classmethod
    def find_companion_xlsx(cls, docx_path: str) -> Optional[str]:
        base, _ = os.path.splitext(docx_path)
        for ext in [".xlsx", ".xlsm", ".xls"]:
            candidate = base + ext
            if os.path.exists(candidate):
                return candidate
        return None


class SwcXlsxParser(BaseParser):
    def parse(self, filepath: str) -> ParseResult:
        prefix = self.config["prefix"]
        doc_label = self.config.get("label", prefix)
        result = ParseResult(document_type=prefix, document_label=doc_label, source_file=filepath)

        wb = load_workbook(filepath, data_only=True)
        sheet = wb.active

        rows = list(sheet.iter_rows(min_row=1, values_only=True))
        if not rows:
            wb.close()
            return result

        header_row_idx = None
        for i, row in enumerate(rows):
            texts = [str(c).strip() if c else "" for c in row]
            if any("軟體元件" in t for t in texts):
                header_row_idx = i
                break

        if header_row_idx is None:
            wb.close()
            return result

        headers = [str(c).strip() if c else "" for c in rows[header_row_idx]]
        col_classify = next((i for i, h in enumerate(headers) if "分類" in h), None)
        col_swad = next((i for i, h in enumerate(headers) if "軟體架構" in h), None)
        col_swc = next((i for i, h in enumerate(headers) if "軟體元件" in h), None)
        col_func = next((i for i, h in enumerate(headers) if "功能" in h), None)

        if col_swc is None:
            wb.close()
            return result

        last_swad_id = ""
        seen_ids = set()

        for row in rows[header_row_idx + 1:]:
            swc_id = str(row[col_swc]).strip() if col_swc is not None and row[col_swc] else ""
            if not swc_id:
                continue
            swc_id = self._clean_id(swc_id)
            if swc_id in seen_ids:
                continue
            seen_ids.add(swc_id)

            raw_swad = str(row[col_swad]).strip() if col_swad is not None and row[col_swad] else ""
            if raw_swad:
                last_swad_id = self._clean_id(raw_swad)

            func = str(row[col_func]).strip() if col_func is not None and row[col_func] else ""

            source_refs = []
            if last_swad_id:
                source_refs.append(last_swad_id)

            item = RequirementItem(
                id=swc_id,
                title=func or swc_id,
                description=func or "",
                doc_type=prefix,
                source_refs=source_refs,
                source_file=filepath,
            )
            result.items.append(item)

        wb.close()
        return result

    def _clean_id(self, raw: str) -> str:
        raw = raw.strip().rstrip("。.,；; ")
        raw = raw.replace(" ", "_").replace("　", "_")
        raw = re.sub(r'_+', '_', raw)
        return raw


class AnyParser(BaseParser):
    def parse(self, filepath: str) -> ParseResult:
        ext = os.path.splitext(filepath)[1].lower()
        if ext in (".xlsx", ".xlsm", ".xls"):
            parser = SyrtXlsxParser(self.config)
            return parser.parse(filepath)
        msg = f"Cannot parse {ext} files with AnyParser"
        return ParseResult(document_type="unknown", document_label="unknown", source_file=filepath, errors=[msg])
