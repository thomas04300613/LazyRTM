import re
from typing import Optional
from docx import Document
from ..models import RequirementItem, ParseResult
from .base import BaseParser


class StandardDocxParser(BaseParser):
    def parse(self, filepath: str) -> ParseResult:
        doc = Document(filepath)
        prefix = self.config["prefix"]
        doc_label = self.config.get("label", prefix)
        result = ParseResult(document_type=prefix, document_label=doc_label, source_file=filepath)

        def ensure_list(v):
            return v if isinstance(v, list) else [v] if v else []

        id_labels = ensure_list(self.config.get("fields", {}).get("id")) or ["需求編號", "編號"]
        source_labels = ensure_list(self.config.get("fields", {}).get("source")) or ["來源"]
        desc_labels = ensure_list(self.config.get("fields", {}).get("description")) or ["描述"]
        sil_labels = ensure_list(self.config.get("fields", {}).get("sil")) or ["安全等級"]

        all_label_types = id_labels + source_labels + desc_labels + sil_labels + ["分配"]

        paragraphs = [(p.style.name if p.style else "", p.text.strip()) for p in doc.paragraphs if p.text.strip()]

        current_item = None
        last_title = ""
        item_idx = 0

        heading_pattern = re.compile(r'^Heading\s+\d+$')

        for style_name, text in paragraphs:
            is_heading = bool(heading_pattern.match(style_name or ""))

            id_match = self._match_field(text, id_labels)
            if id_match:
                if current_item is not None:
                    self._finalize_item(current_item, result)
                clean_id = self._clean_item_id(id_match.group(1))
                current_item = RequirementItem(
                    id=clean_id,
                    title=last_title or clean_id,
                    description="",
                    doc_type=prefix,
                    source_file=filepath,
                )
                item_idx += 1
                last_title = ""
                continue

            source_match = self._match_field(text, source_labels)
            if source_match and current_item is not None:
                refs = self._find_ids_in_text(source_match.group(1))
                current_item.source_refs.extend(r for r in refs if r not in current_item.source_refs)
                continue

            desc_match = self._match_field(text, desc_labels)
            if desc_match and current_item is not None:
                val = desc_match.group(1).strip()
                if val:
                    if current_item.description:
                        current_item.description += "\n" + val
                    else:
                        current_item.description = val
                continue

            sil_match = self._match_field(text, sil_labels)
            if sil_match and current_item is not None:
                current_item.sil_level = sil_match.group(1).strip()
                continue

            alloc_match = self._match_field(text, ["分配"])
            if alloc_match and current_item is not None:
                current_item.metadata["分配"] = alloc_match.group(1).strip()
                continue

            if text.startswith("表 ") or text.startswith("圖 "):
                continue

            is_labeled = any(text.startswith(label) for label in all_label_types)
            if is_labeled and current_item is not None:
                label, _, val = text.partition("：")
                current_item.metadata[label.strip()] = val.strip()
                continue

            if current_item is not None:
                if is_heading:
                    self._finalize_item(current_item, result)
                    current_item = None
                    last_title = text
                else:
                    if current_item.description:
                        current_item.description += "\n" + text
                    else:
                        current_item.description = text
            else:
                last_title = text

        if current_item is not None:
            self._finalize_item(current_item, result)

        return result

    def _match_field(self, text: str, labels: list[str]):
        for label in labels:
            pattern = rf'^{re.escape(label)}\s*[：:]\s*(.*)'
            m = re.match(pattern, text)
            if m:
                return m
        return None

    def _clean_item_id(self, raw: str) -> str:
        raw = raw.strip().rstrip("。.,；; ")
        raw = raw.replace(" ", "_").replace("　", "_")
        raw = re.sub(r'_+', '_', raw)
        return raw

    def _find_ids_in_text(self, text: str) -> list[str]:
        all_prefixes = ["SYR", "SAD", "SWR", "SWAD", "SYRT"]
        found = []
        for prefix in all_prefixes:
            pattern = rf'{prefix}_[A-Z0-9]{{2}}_\d+[ _]?[SBI]*'
            matches = re.findall(pattern, text)
            for m in matches:
                m = m.strip().rstrip("。.,；; ")
                if m not in found:
                    found.append(m)
        return found

    def _finalize_item(self, item: RequirementItem, result: ParseResult):
        result.items.append(item)


class SwadDocxParser(BaseParser):
    def parse(self, filepath: str) -> ParseResult:
        doc = Document(filepath)
        prefix = self.config["prefix"]
        doc_label = self.config.get("label", prefix)
        result = ParseResult(document_type=prefix, document_label=doc_label, source_file=filepath)

        seen_ids = set()

        for table in doc.tables:
            is_summary, summary_rows = self._is_summary_table(table)
            if is_summary:
                continue
            item = self._parse_detail_table(table, prefix, filepath)
            if item and item.id not in seen_ids:
                seen_ids.add(item.id)
                result.items.append(item)

        for table in doc.tables:
            is_summary, summary_rows = self._is_summary_table(table)
            if not is_summary:
                continue
            for row in summary_rows:
                swad_id = self._clean_item_id(row["swad_id"])
                if swad_id in seen_ids:
                    continue
                seen_ids.add(swad_id)
                section = row.get("section", "")
                section = section.replace("請參閱", "").replace("參閱", "").strip()
                item = RequirementItem(
                    id=swad_id,
                    title=row["title"],
                    description=f"參閱 {section}" if section else "",
                    doc_type=prefix,
                    source_refs=[],
                    source_file=filepath,
                )
                result.items.append(item)

        for paragraph in doc.paragraphs:
            text = paragraph.text.strip()
            m = re.match(r'(?:架構編號|軟體架構編號)\s*[：:]\s*(SWAD_EA_\d+[ _]?[SBI]*)', text)
            if m:
                swad_id = self._clean_item_id(m.group(1))
                if swad_id not in seen_ids:
                    seen_ids.add(swad_id)
                    item = RequirementItem(
                        id=swad_id,
                        title=swad_id,
                        description="",
                        doc_type=prefix,
                        source_refs=[],
                        source_file=filepath,
                    )
                    result.items.append(item)

        return result

    def _is_summary_table(self, table):
        if len(table.rows) < 3:
            return False, []
        first_row = [c.text.strip() for c in table.rows[0].cells]
        headers = " ".join(first_row)
        if "模組項目" in headers and "元件項目" in headers and "軟體架構編號" in headers:
            rows = []
            for row in table.rows[1:]:
                cells = [c.text.strip() for c in row.cells]
                if len(cells) >= 4 and re.match(r'SWAD_[A-Z0-9]{2}_\d+', cells[2]):
                    rows.append({
                        "module": cells[0],
                        "title": cells[1],
                        "swad_id": cells[2],
                        "section": cells[3],
                    })
            return True, rows
        return False, []

    def _parse_detail_table(self, table, prefix: str, filepath: str) -> Optional[RequirementItem]:
        data = {}
        source_refs = []

        for row in table.rows:
            label = row.cells[0].text.strip()
            value = row.cells[1].text.strip() if len(row.cells) > 1 else ""

            normalized_label = label.replace("：", "").replace(":", "").strip()
            data[normalized_label] = value

            if "軟體需求編號" in label or "需求來源" in label or normalized_label == "需求編號":
                ids = re.findall(r'(?:SWR|SWAD|SYR|SAD|SYRT)_[A-Z0-9]+_\d+[ _]?[SBI]*', value)
                source_refs.extend(ids)

        id_value = data.get("軟體架構編號") or data.get("架構編號") or ""
        if not id_value:
            return None

        if not re.match(r'SWAD_[A-Z0-9]{2}_\d+', id_value):
            return None

        id_value = self._clean_item_id(id_value)
        title = data.get("元件名稱", id_value)
        description = data.get("功能描述", data.get("描述", ""))
        sil = data.get("安全等級", "")

        seen_ids = set()
        unique_refs = []
        for r in source_refs:
            r = self._clean_item_id(r)
            if r not in seen_ids:
                seen_ids.add(r)
                unique_refs.append(r)

        return RequirementItem(
            id=id_value,
            title=title,
            description=description,
            doc_type=prefix,
            source_refs=unique_refs,
            sil_level=sil,
            source_file=filepath,
        )

    def _clean_item_id(self, raw: str) -> str:
        raw = raw.strip().rstrip("。.,；; ")
        raw = raw.replace(" ", "_").replace("　", "_")
        raw = re.sub(r'_+', '_', raw)
        return raw
