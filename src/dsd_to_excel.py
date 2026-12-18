"""DART 편집기 DSD(감사보고서) → 엑셀.

사용: python dsd_to_excel.py <입력.dsd> <출력.xlsx>

시트: 재무제표 · 주석 · 요약정보 · 검증 + 숨김 _map.
- 숫자는 숫자 셀로, 원래 표기(음수 괄호·0='-')는 셀 서식으로 유지
- 행마다 숨김 키(_key 열)를 둔다. 엑셀에서 행을 넣고 빼도 excel_to_dsd가 원래 요소를 찾는다
- _map: 셀 ↔ contents.xml 요소 경로. 역변환(excel_to_dsd)에서 쓴다
"""
import os
import re
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from checks import SKIP, STATUS, run_checks, summarize
from dsdcore import (build_paths, no_formulas, fs_groups, load_dsd, norm_text, notes_section, num_format, parse_amount,
                     walk_notes)

FONT = "맑은 고딕"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE = Font(name=FONT, size=12, bold=True)
F_CODE = Font(name=FONT, size=9, color="808080")
F_LINK = Font(name=FONT, size=10, color="0563C1", underline="single")
FILL_HEAD = PatternFill("solid", fgColor="DDE3EA")
FILL_NG = PatternFill("solid", fgColor="F8D7DA")
FILL_CHK = PatternFill("solid", fgColor="FFF3CD")
KEY_HEADER = "_key"
NOTE_TEXT_COLS = (2, 8)  # 주석 문단은 B~H 병합
NOTE_COL_W = {"A": 9, "B": 30}
NOTE_COL_W_DEFAULT = 16
NOTE_KEY_COL = 20


class Sheet:
    """시트 하나에 셀을 쓰면서 _map(셀↔요소)과 행 키를 기록한다."""

    def __init__(self, ws, ctx, key_col):
        self.ws, self.ctx, self.key_col = ws, ctx, key_col
        self.row = 2

    def row_key(self, r):
        c = self.ws.cell(row=r, column=self.key_col)
        if c.value is None:
            self.ctx["seq"] += 1
            c.value = f"k{self.ctx['seq']}"
            c.font = F_CODE
        return c.value

    def put(self, r, c, el, text, numeric=True, font=F_BASE, indent=0, kind="text"):
        cell = self.ws.cell(row=r, column=c)
        parsed = parse_amount(text) if (numeric and text) else None
        if parsed is not None:
            cell.value, cell.number_format = parsed[0], num_format(parsed[1])
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.value = text if text else None
            if text.startswith("="):  # openpyxl은 '='로 시작하는 문자열을 수식으로 저장한다
                cell.data_type = "s"
            cell.alignment = Alignment(indent=indent, vertical="center", wrap_text="\n" in text)
        cell.font = font
        if el is not None:
            path = self.ctx["paths"][el]
            self.ctx["map"].append((self.ws.title, self.row_key(r), c, path, kind, text))
            self.ctx["where"].setdefault(path, (self.ws.title, cell.coordinate))
        return cell

    def table(self, table_el, col0=1, header_fill=True, level_indent=False):
        """TABLE을 칸 단위 격자로 펼쳐 쓴다. colspan/rowspan은 병합. TH·TU는 숫자로 바꾸지 않는다."""
        occupied = set()
        start = self.row
        for r_i, tr in enumerate(table_el.iter("TR")):
            c_i = 0
            row = start + r_i
            self.ctx["map"].append((self.ws.title, self.row_key(row), 0, self.ctx["paths"][tr], "tr", ""))
            for cell_el in tr:
                if cell_el.tag not in ("TD", "TH", "TE", "TU"):
                    continue
                while (r_i, c_i) in occupied:
                    c_i += 1
                cs, rs = int(cell_el.get("COLSPAN", "1")), int(cell_el.get("ROWSPAN", "1"))
                for dr in range(rs):
                    for dc in range(cs):
                        occupied.add((r_i + dr, c_i + dc))
                text = norm_text(cell_el)
                is_head = cell_el.tag == "TH"
                indent = int(cell_el.get("ALEVEL", "0")) if level_indent else 0
                col = col0 + c_i
                cell = self.put(row, col, cell_el, text, numeric=cell_el.tag in ("TD", "TE"),
                                font=F_BOLD if is_head else F_BASE, indent=indent)
                if is_head and header_fill:
                    cell.fill = FILL_HEAD
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if cs > 1 or rs > 1:
                    self.ws.merge_cells(start_row=row, start_column=col, end_row=row + rs - 1, end_column=col + cs - 1)
                c_i += cs
        n_rows = max((r for r, _ in occupied), default=-1) + 1
        self.row = start + max(n_rows, len(list(table_el.iter("TR"))))
        return n_rows


def statement_title(g, parent):
    """표 묶음과 같은 LIBRARY 안의 TITLE."""
    p = parent.get(g)
    while p is not None and p.tag != "LIBRARY":
        p = parent.get(p)
    return p.find(".//TITLE") if p is not None else None


def table_width(t):
    return max((sum(int(c.get("COLSPAN", "1")) for c in tr) for tr in t.iter("TR")), default=0)


def write_statements(ws, root, ctx):
    parent = {c: p for p in root.iter() for c in p}
    groups = fs_groups(root)
    max_cols = max((table_width(t) for g in groups for t in g.findall("TABLE")), default=1)
    code_col, key_col = max_cols + 1, max_cols + 2
    sh = Sheet(ws, ctx, key_col)
    for g in groups:
        title_el = statement_title(g, parent)
        title = re.sub(r"\s+", "", norm_text(title_el)) if title_el is not None else g.get("ACLASS")
        sh.put(sh.row, 1, title_el, title, numeric=False, font=F_TITLE, kind="title")
        sh.row += 1
        for t in g.findall("TABLE"):
            if t.get("ACLASS") == "FINANCE":
                start = sh.row
                sh.table(t, level_indent=True)
                for r_i, tr in enumerate(t.iter("TR")):
                    te = tr.find("TE")
                    if te is not None and te.get("ACODE"):
                        ws.cell(row=start + r_i, column=code_col, value=te.get("ACODE")).font = F_CODE
            else:
                sh.table(t, header_fill=False)
        sh.row += 2
    ws.cell(row=1, column=code_col, value="계정코드(ACODE)").font = F_CODE
    ws.cell(row=1, column=key_col, value=KEY_HEADER).font = F_CODE
    ws.column_dimensions["A"].width = 38
    for c in range(2, max_cols + 1):
        ws.column_dimensions[get_column_letter(c)].width = 17
    ws.column_dimensions[get_column_letter(code_col)].width = 17
    ws.column_dimensions[get_column_letter(key_col)].hidden = True
    return len(groups), key_col


def wrap_paragraph(ws, row):
    """문단 한 줄을 B~H에 병합하고 줄바꿈. 병합 셀은 엑셀이 행 높이를 자동 조정하지 않아 직접 잡는다."""
    c0, c1 = NOTE_TEXT_COLS
    cell = ws.cell(row=row, column=c0)
    text = str(cell.value or "")
    ws.merge_cells(start_row=row, start_column=c0, end_row=row, end_column=c1)
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    width = sum(NOTE_COL_W.get(get_column_letter(c), NOTE_COL_W_DEFAULT) for c in range(c0, c1 + 1))
    disp = sum(2 if ord(ch) > 0x2E80 else 1 for ch in text)  # 한글·한자 2칸
    lines = max(1, -(-int(disp * 1.1) // int(width)))
    if lines > 1:
        ws.row_dimensions[row].height = 14.5 * lines


def write_notes(ws, root, ctx):
    sh = Sheet(ws, ctx, NOTE_KEY_COL)
    sec = notes_section(root)
    if sec is None:
        return [], ["주석 섹션(SECTION-2 TITLE=주석)을 찾지 못함"]
    for c, h in enumerate(["주석번호", "내용"], start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font, cell.fill = F_BOLD, FILL_HEAD
    ws.cell(row=1, column=NOTE_KEY_COL, value=KEY_HEADER).font = F_CODE
    found, warnings, last = [], [], 0
    for kind, no, el, i, line in walk_notes(sec):
        if kind == "head":
            if no != last + 1:
                warnings.append(f"주석 {last + 1}~{no - 1}번 제목을 찾지 못함")
            last = no
            found.append(no)
            sh.row += 1
            ws.cell(row=sh.row, column=1, value=no).font = F_BOLD
            sh.put(sh.row, 2, el, line, numeric=False, font=F_BOLD, kind=f"line:{i}")
            wrap_paragraph(ws, sh.row)
            sh.row += 1
        elif kind == "line":
            ws.cell(row=sh.row, column=1, value=no).font = F_CODE
            sh.put(sh.row, 2, el, line, numeric=False, kind=f"line:{i}")
            wrap_paragraph(ws, sh.row)
            sh.row += 1
        else:
            start = sh.row
            n = sh.table(el, col0=2)
            for r in range(start, start + n):
                ws.cell(row=r, column=1, value=no).font = F_CODE
            sh.row += 1
    for c in range(1, NOTE_KEY_COL):
        col = get_column_letter(c)
        ws.column_dimensions[col].width = NOTE_COL_W.get(col, NOTE_COL_W_DEFAULT)
    ws.column_dimensions[get_column_letter(NOTE_KEY_COL)].hidden = True
    return found, warnings


GUIDE = [
    "이 엑셀은 DSD 엑셀 변환 도구로 만들었습니다. 고친 뒤 원본 DSD와 함께 넣으면 DSD에 반영합니다.",
    "",
    "반영되는 것",
    "  재무제표·주석 시트의 금액과 문장, 표 안의 행 추가·삭제",
    "  금액을 고치면 요약정보의 자산·부채·매출(백만원)도 다시 계산해 넣습니다",
    "",
    "경고만 하고 반영하지 않는 것(DART 편집기에서 고치세요)",
    "  요약정보 시트, 표 밖 문단의 추가·삭제, 칸 병합 변경, 행 순서 변경",
    "",
    "멈추는 것(고친 뒤 다시 하세요)",
    "  열 추가·삭제, 행을 복사해 붙여 넣기(숨은 _key 값이 겹침), 금액 칸에 숫자가 아닌 글자",
    "",
    "지우거나 고치면 안 되는 것",
    "  숨김 시트 _map, 숨김 열(_key), 시트 이름",
    "",
    "편집기 공식검사·DART 스키마는 DART 편집기 파일이 있어야 검사합니다. 미실행은 통과가 아닙니다.",
    "만든 DSD는 DART 편집기에서 열어 검증한 뒤 제출하세요.",
]


def summary_rows(root, meta, sha):
    """요약정보 시트의 행(머리글 포함, 중복 제거). 되돌릴 때 이 시트가 바뀌었는지 비교하는 데도 쓴다."""
    rows = [("구분", "항목", "값")]
    if meta is not None:
        for el in meta:
            for k, v in el.attrib.items():
                rows.append(("meta.xml " + el.tag, k, v))
    head = root.find("DOCUMENT-HEADER")
    for tag in ("DOCUMENT-NAME", "FORMULA-VERSION", "COMPANY-NAME"):
        el = head.find(tag) if head is not None else None
        if el is not None:
            rows.append(("DOCUMENT-HEADER", tag, norm_text(el)))
            for k, v in el.attrib.items():
                rows.append(("DOCUMENT-HEADER", f"{tag}@{k}", v))
    for ex in root.iter("EXTRACTION"):
        rows.append(("SUMMARY", ex.get("ACODE"), (ex.text or "").strip()))
    for tu in root.iter("TU"):
        if tu.get("AUNIT", "").startswith("PERIOD"):
            rows.append(("기간(TU)", tu.get("AUNIT"), tu.get("AUNITVALUE")))
    rows.append(("원본파일", "sha256", sha))
    seen, out = set(), []
    for row in rows:
        if row not in seen:
            seen.add(row)
            out.append(row)
    return out


def write_summary(ws, root, meta, sha):
    for r, row in enumerate(summary_rows(root, meta, sha), start=1):
        for c, v in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = F_BOLD if r == 1 else F_BASE
            if r == 1:
                cell.fill = FILL_HEAD
    for col, w in (("A", 26), ("B", 30), ("C", 70)):
        ws.column_dimensions[col].width = w


def write_checks(ws, results, ctx):
    ws.cell(row=1, column=1, value="검증 요약").font = F_TITLE
    r = 2
    sum_cols = (2, 4, 5, 6, 7)  # 구분은 넓은 B열, 건수는 숫자 열(D~G)에 맞춘다
    for c, h in zip(sum_cols, ["구분", "일치", "불일치", "확인필요", "미실행"]):
        cell = ws.cell(row=r, column=c, value=h)
        cell.font, cell.fill = F_BOLD, FILL_HEAD
    for cat, ok, ng, chk, skip in summarize(results):
        r += 1
        for c, v in zip(sum_cols, [cat, ok, ng, chk, skip]):
            ws.cell(row=r, column=c, value=v).font = F_BASE
        if ng:
            ws.cell(row=r, column=5).fill = FILL_NG
        if chk:
            ws.cell(row=r, column=6).fill = FILL_CHK
        if skip:
            ws.cell(row=r, column=7).fill = FILL_CHK
    r += 2
    heads = ["판정", "구분", "항목", "기대(계산)", "실제(표시)", "차이", "위치", "비고"]
    for c, h in enumerate(heads, start=1):
        cell = ws.cell(row=r, column=c, value=h)
        cell.font, cell.fill = F_BOLD, FILL_HEAD
    ws.freeze_panes = ws.cell(row=r + 1, column=1)
    order = {False: 0, None: 1, SKIP: 2, True: 3}
    for k in sorted(results, key=lambda k: order[k.ok]):
        r += 1
        vals = [STATUS[k.ok], k.category, k.item, k.expected, k.actual, k.diff, None, k.note]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = F_BASE
            if isinstance(v, (int, float)):
                cell.number_format = num_format(0)
        fill = FILL_NG if k.ok is False else FILL_CHK if (k.ok is None or k.ok == SKIP) else None
        if fill:
            ws.cell(row=r, column=1).fill = fill
        loc = ctx["where"].get(ctx["paths"].get(k.el)) if k.el is not None else None
        if loc:
            cell = ws.cell(row=r, column=7, value=f"{loc[0]}!{loc[1]}")
            cell.hyperlink = f"#'{loc[0]}'!{loc[1]}"
            cell.font = F_LINK
    for col, w in zip("ABCDEFGH", (9, 16, 70, 17, 17, 14, 14, 50)):
        ws.column_dimensions[col].width = w


def convert(src, dst):
    root, meta, sha, raw = load_dsd(src)
    ctx = {"paths": build_paths(root), "map": [], "where": {}, "seq": 0}

    wb = Workbook()
    ws_fs = wb.active
    ws_fs.title = "재무제표"
    ws_notes = wb.create_sheet("주석")
    ws_sum = wb.create_sheet("요약정보")
    ws_chk = wb.create_sheet("검증")
    ws_guide = wb.create_sheet("사용법")
    for i, line in enumerate(GUIDE, start=1):
        ws_guide.cell(row=i, column=1, value=line).font = F_BOLD if line and not line.startswith(" ") and i > 1 else F_BASE
    ws_guide.column_dimensions["A"].width = 110
    ws_guide.sheet_view.showGridLines = False
    ws_map = wb.create_sheet("_map")

    n_groups, fs_key_col = write_statements(ws_fs, root, ctx)
    found, warnings = write_notes(ws_notes, root, ctx)
    write_summary(ws_sum, root, meta, sha)
    results = run_checks(root, raw)
    write_checks(ws_chk, results, ctx)

    ws_map.append(["template_sha256", sha, os.path.basename(src)])
    ws_map.append(["key_cols", f"재무제표={fs_key_col};주석={NOTE_KEY_COL}"])
    ws_map.append(["sheet", "row_key", "col", "xml_path", "kind", "orig_text"])
    for m in ctx["map"]:
        ws_map.append(list(m))
    for row in ws_map.iter_rows(min_row=4, min_col=6, max_col=6):
        if isinstance(row[0].value, str) and row[0].value.startswith("="):
            row[0].data_type = "s"
    ws_map.sheet_state = "hidden"

    for ws in (ws_fs, ws_notes, ws_sum, ws_chk):
        if ws is not ws_chk:
            ws.freeze_panes = "B2" if ws is ws_notes else "A2"
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    no_formulas(wb)
    wb.save(dst)
    return {"statements": n_groups, "notes": found, "warnings": warnings,
            "mapped_cells": sum(1 for m in ctx["map"] if m[4] != "tr"), "checks": summarize(results), "results": results}


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("사용: python dsd_to_excel.py <입력.dsd> <출력.xlsx>")
    res = convert(sys.argv[1], sys.argv[2])
    print(f"재무제표 {res['statements']}개, 주석 {len(res['notes'])}개, 매핑 셀 {res['mapped_cells']}개")
    for cat, ok, ng, chk, skip in res["checks"]:
        print(f"  검증 {cat}: 일치 {ok} / 불일치 {ng} / 확인필요 {chk} / 미실행 {skip}")
    for w in res["warnings"]:
        print("경고:", w)
