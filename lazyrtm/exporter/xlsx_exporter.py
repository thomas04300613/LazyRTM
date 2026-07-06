from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from ..models import RequirementItem, TraceLink


HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(name="Microsoft JhengHei", bold=True, color="FFFFFF", size=10)
NORMAL_FONT = Font(name="Microsoft JhengHei", size=10)
WRAP_ALIGN = Alignment(wrap_text=True, vertical="top")
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def styled_header(ws, row, col, text):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
    return cell


def styled_cell(ws, row, col, text):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = NORMAL_FONT
    cell.alignment = WRAP_ALIGN
    cell.border = THIN_BORDER
    return cell


DOC_ORDER = ['SYR', 'SAD', 'SWR', 'SWAD', 'SWC', 'SYRT']


def _doc_rank(doc_type: str) -> int:
    try:
        return DOC_ORDER.index(doc_type)
    except ValueError:
        return 999


class XlsxExporter:
    def __init__(self, items: list[RequirementItem], links: list[TraceLink]):
        self.items = items
        self.links = links
        self.doc_types = sorted(set(item.doc_type for item in items))

    def export(self, output_path: str):
        wb = Workbook()

        self._create_master_sheet(wb)

        pairs = self._get_document_pairs()
        for upper_doc, lower_doc in pairs:
            sheet_name = f"{upper_doc} ↔ {lower_doc}"
            if len(sheet_name) > 31:
                sheet_name = f"{upper_doc}_{lower_doc}"
            ws = wb.create_sheet(title=sheet_name)
            self._create_pairwise_sheet(ws, upper_doc, lower_doc)

        if "Master" in wb.sheetnames:
            wb.move_sheet("Master", offset=0)
        wb.save(output_path)

    def _create_master_sheet(self, wb: Workbook):
        ws = wb.active
        ws.title = "Master 追溯表"

        headers = [
            "來源 ID", "來源文件", "來源標題",
            "目標 ID", "目標文件", "目標標題",
            "關係類型", "追溯欄位",
        ]
        for col, h in enumerate(headers, 1):
            styled_header(ws, 1, col, h)

        items_by_id = {item.id: item for item in self.items}

        sorted_links = sorted(self.links, key=lambda l: (_doc_rank(l.source_doc), l.source_id))

        row = 2
        for link in sorted_links:
            src_item = items_by_id.get(link.source_id, None)
            tgt_item = items_by_id.get(link.target_id, None)

            styled_cell(ws, row, 1, link.source_id)
            styled_cell(ws, row, 2, link.source_doc)
            styled_cell(ws, row, 3, src_item.title if src_item else "")
            styled_cell(ws, row, 4, link.target_id)
            styled_cell(ws, row, 5, link.target_doc)
            styled_cell(ws, row, 6, tgt_item.title if tgt_item else "")
            styled_cell(ws, row, 7, link.relation)
            styled_cell(ws, row, 8, link.source_field)
            row += 1

        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["D"].width = 22
        ws.column_dimensions["E"].width = 14
        ws.column_dimensions["F"].width = 30
        ws.column_dimensions["G"].width = 12
        ws.column_dimensions["H"].width = 16
        ws.auto_filter.ref = f"A1:H{row - 1}"
        ws.freeze_panes = "A2"

    def _create_pairwise_sheet(self, ws, upper_doc: str, lower_doc: str):
        pair_links = [
            l for l in self.links
            if (l.source_doc == upper_doc and l.target_doc == lower_doc)
            or (l.source_doc == lower_doc and l.target_doc == upper_doc)
        ]

        items_upper = sorted(
            [item for item in self.items if item.doc_type == upper_doc],
            key=lambda x: x.id,
        )
        items_lower = sorted(
            [item for item in self.items if item.doc_type == lower_doc],
            key=lambda x: x.id,
        )

        link_map = defaultdict(list)
        for link in pair_links:
            key = (link.source_id, link.target_id)
            link_map[key].append(link)

        headers = [
            f"{upper_doc} ID", f"{upper_doc} 標題",
            f"{lower_doc} ID", f"{lower_doc} 標題",
            "關係類型", "追溯欄位",
        ]
        for col, h in enumerate(headers, 1):
            styled_header(ws, 1, col, h)

        items_by_id = {item.id: item for item in self.items}

        row = 2
        for up_item in items_upper:
            for low_item in items_lower:
                fwd_key = (up_item.id, low_item.id)
                rev_key = (low_item.id, up_item.id)
                matched_links = link_map.get(fwd_key, []) or link_map.get(rev_key, [])
                for link in matched_links:
                    styled_cell(ws, row, 1, link.source_id)
                    src = items_by_id.get(link.source_id)
                    styled_cell(ws, row, 2, src.title if src else "")
                    styled_cell(ws, row, 3, link.target_id)
                    tgt = items_by_id.get(link.target_id)
                    styled_cell(ws, row, 4, tgt.title if tgt else "")
                    styled_cell(ws, row, 5, link.relation)
                    styled_cell(ws, row, 6, link.source_field)
                    row += 1

        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 30
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 30
        ws.column_dimensions["E"].width = 12
        ws.column_dimensions["F"].width = 16
        ws.auto_filter.ref = f"A1:F{max(2, row - 1)}"
        ws.freeze_panes = "A2"

    def _get_document_pairs(self) -> list[tuple[str, str]]:
        pairs_set = set()
        for link in self.links:
            upper = link.source_doc
            lower = link.target_doc
            if _doc_rank(upper) > _doc_rank(lower):
                upper, lower = lower, upper
            pairs_set.add((upper, lower))

        def pair_key(pair):
            return (_doc_rank(pair[0]), _doc_rank(pair[1]))

        return sorted(pairs_set, key=pair_key)
