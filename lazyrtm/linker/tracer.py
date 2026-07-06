import re
from collections import defaultdict
from ..models import RequirementItem, TraceLink


class Tracer:
    def __init__(self, trace_rules: list[dict]):
        self.trace_rules = trace_rules

    def build_links(self, all_items: list[RequirementItem], extra_links: list[tuple[str, str, str, str]] = None) -> list[TraceLink]:
        items_by_doc: dict[str, list[RequirementItem]] = defaultdict(list)
        items_by_id: dict[str, RequirementItem] = {}

        for item in all_items:
            items_by_doc[item.doc_type].append(item)
            items_by_id[item.id] = item

        links: list[TraceLink] = []
        seen = set()

        for rule in self.trace_rules:
            from_doc = rule["from"]
            to_doc = rule["to"]
            fields = rule.get("field", "來源")
            if isinstance(fields, str):
                fields = [fields]

            from_items = items_by_doc.get(from_doc, [])

            for item in from_items:
                target_ids = []
                for field in fields:
                    if field in item.metadata:
                        id_str = item.metadata[field]
                        found = re.findall(r'(?:SYR|SAD|SWR|SWAD|SYRT)_[A-Z0-9]+_\d+[ _]?[SBI]*', id_str)
                        target_ids.extend(found)

                target_ids = list(dict.fromkeys(target_ids))

                if not target_ids and item.source_refs:
                    target_ids = item.source_refs

                for tid in target_ids:
                    tid = tid.strip().rstrip("。.,；; ")
                    if tid in items_by_id:
                        link_key = (item.id, tid, "正向追溯")
                        if link_key not in seen:
                            seen.add(link_key)
                            links.append(TraceLink(
                                source_id=item.id,
                                source_doc=from_doc,
                                target_id=tid,
                                target_doc=to_doc,
                                relation="正向追溯",
                                source_field=", ".join(fields),
                            ))

                        rev_key = (tid, item.id, "反向追溯")
                        if rev_key not in seen:
                            seen.add(rev_key)
                            links.append(TraceLink(
                                source_id=tid,
                                source_doc=to_doc,
                                target_id=item.id,
                                target_doc=from_doc,
                                relation="反向追溯",
                                source_field=", ".join(fields),
                            ))

        if extra_links:
            for src_id, src_doc, tgt_id, tgt_doc in extra_links:
                if src_id in items_by_id and tgt_id in items_by_id:
                    fwd_key = (src_id, tgt_id, "正向追溯")
                    if fwd_key not in seen:
                        seen.add(fwd_key)
                        links.append(TraceLink(
                            source_id=src_id, source_doc=src_doc,
                            target_id=tgt_id, target_doc=tgt_doc,
                            relation="正向追溯", source_field="追溯表",
                        ))
                    rev_key = (tgt_id, src_id, "反向追溯")
                    if rev_key not in seen:
                        seen.add(rev_key)
                        links.append(TraceLink(
                            source_id=tgt_id, source_doc=tgt_doc,
                            target_id=src_id, target_doc=src_doc,
                            relation="反向追溯", source_field="追溯表",
                        ))

        return links

    def detect_gaps(self, links: list[TraceLink], items: list[RequirementItem]) -> list[dict]:
        items_by_id = {item.id: item for item in items}
        linked_sources = {l.source_id for l in links if l.relation == "正向追溯"}

        gaps = []
        for item in items:
            if item.id not in linked_sources and item.doc_type != "SYRT":
                gaps.append({
                    "id": item.id,
                    "doc_type": item.doc_type,
                    "title": item.title,
                    "description": item.description[:100] if item.description else "",
                })
        return gaps
