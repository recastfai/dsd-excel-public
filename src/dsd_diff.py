"""두 DSD 비교(초안 ↔ 최종 등).

사용: python dsd_diff.py <이전.dsd> <이후.dsd> [<결과.xlsx>]
- 재무제표: 표별·과목별 금액 변경, 과목 추가·삭제
- 주석: 주석 번호별 문단 줄·표 행 변경(줄 단위 비교)
- SUMMARY 항목 변경
"""
import difflib
import re
import sys
from collections import Counter

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from dsdcore import fs_groups, label_key, load_dsd, norm_text, notes_section, statement_rows, walk_notes

F = Font(name="맑은 고딕", size=10)
FB = Font(name="맑은 고딕", size=10, bold=True)
FILL_HEAD = PatternFill("solid", fgColor="DDE3EA")


REF = re.compile(r"\(\s*주\s*석[^)]*\)")


def fs_index(root):
    """(표, 과목 키) → (표시 과목명, {열: 값}). 과목 키는 '(주석N)'을 뺀 이름. 같은 이름이 또 나오면 #2, #3."""
    out = {}
    for g in fs_groups(root):
        name = g.get("ACLASS", "")[:3]
        seen = Counter()
        for r in statement_rows(g):
            k = REF.sub("", r["key"])
            seen[k] += 1
            key = (name, k if seen[k] == 1 else f"{k}#{seen[k]}")
            out[key] = (r["label"], {d: norm_text(c) for d, c in r["cells"].items()})
    return out


STATEMENT = {"PBS": "재무상태표", "PIS": "손익계산서", "PCI": "포괄손익계산서", "PEF": "자본변동표", "PCF": "현금흐름표"}


def notes_lines(root):
    """주석 제목 키 → (표시명, 비교용 줄 목록). 번호가 재정렬돼도 제목으로 맞춘다."""
    sec = notes_section(root)
    out, cur = {}, ("(번호 전)", "주석(번호 전)")
    for kind, no, el, _, line in walk_notes(sec) if sec is not None else []:
        if kind == "head":
            title = re.sub(r"^\d+\s*\.\s*", "", line)
            cur = (label_key(title), f"주석{no} {title[:20]}")
            out.setdefault(cur[0], (cur[1], []))
            continue
        out.setdefault(cur[0], (cur[1], []))
        if kind == "table":
            for tr in el.iter("TR"):
                cells = [norm_text(c) for c in tr if c.tag in ("TD", "TH", "TE")]
                out[cur[0]][1].append("[표] " + " | ".join(cells))
        else:
            out[cur[0]][1].append(line)
    return out


def diff(a_path, b_path):
    ra, rb = load_dsd(a_path)[0], load_dsd(b_path)[0]
    rows = []
    fa, fb = fs_index(ra), fs_index(rb)
    for key in list(fa) + [k for k in fb if k not in fa]:
        st = STATEMENT.get(key[0], key[0])
        if key not in fb:
            rows.append(("재무제표", st, fa[key][0], "과목 삭제", "", ""))
            continue
        if key not in fa:
            rows.append(("재무제표", st, fb[key][0], "과목 추가", "", " / ".join(v for v in fb[key][1].values() if v)))
            continue
        if fa[key][0] != fb[key][0]:
            rows.append(("재무제표", st, fb[key][0], "과목명 변경", fa[key][0], fb[key][0]))
        va, vb = fa[key][1], fb[key][1]
        for d in sorted(set(va) | set(vb)):
            if va.get(d, "") != vb.get(d, ""):
                rows.append(("재무제표", st, fa[key][0], f"값 열{d}", va.get(d, ""), vb.get(d, "")))
    na, nb = notes_lines(ra), notes_lines(rb)
    for tk in list(nb) + [k for k in na if k not in nb]:
        if tk not in na:
            rows.append(("주석", nb[tk][0], "주석 전체", "추가", "", ""))
            continue
        if tk not in nb:
            rows.append(("주석", na[tk][0], "주석 전체", "삭제", "", ""))
            continue
        where = nb[tk][0] if na[tk][0].split()[0] == nb[tk][0].split()[0] else f"{nb[tk][0]} (이전 {na[tk][0].split()[0]})"
        la, lb = na[tk][1], nb[tk][1]
        sm = difflib.SequenceMatcher(a=la, b=lb, autojunk=False)
        for op, i1, i2, j1, j2 in sm.get_opcodes():
            if op == "equal":
                continue
            old, new = la[i1:i2], lb[j1:j2]
            for k in range(max(len(old), len(new))):
                o = old[k] if k < len(old) else ""
                n = new[k] if k < len(new) else ""
                kind = "추가" if not o else "삭제" if not n else "변경"
                rows.append(("주석", where, "표 행" if (o or n).startswith("[표]") else "문단", kind, o, n))
    ea = {e.get("ACODE"): (e.text or "").strip() for e in ra.iter("EXTRACTION")}
    eb = {e.get("ACODE"): (e.text or "").strip() for e in rb.iter("EXTRACTION")}
    for k in sorted(set(ea) | set(eb)):
        if ea.get(k, "") != eb.get(k, ""):
            rows.append(("요약정보", "SUMMARY", k, "값", ea.get(k, ""), eb.get(k, "")))
    return rows


def write(rows, path, a_name, b_name):
    wb = Workbook()
    ws = wb.active
    ws.title = "비교"
    ws.append([f"이전: {a_name}"])
    ws.append([f"이후: {b_name}"])
    ws.append([])
    ws.append(["구분", "위치", "항목", "변경", "이전", "이후"])
    for c in ws[4]:
        c.font, c.fill = FB, FILL_HEAD
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows(min_row=5):
        for c in row:
            c.font = F
    for col, w in zip("ABCDEF", (10, 14, 34, 10, 60, 60)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    wb.save(path)


if __name__ == "__main__":
    if len(sys.argv) not in (3, 4):
        sys.exit("사용: python dsd_diff.py <이전.dsd> <이후.dsd> [<결과.xlsx>]")
    rows = diff(sys.argv[1], sys.argv[2])
    c = Counter((r[0], r[3]) for r in rows)
    print(f"차이 {len(rows)}건:", ", ".join(f"{k[0]} {k[1]} {v}" for k, v in c.items()) or "없음")
    if len(sys.argv) == 4:
        write(rows, sys.argv[3], re.sub(r".*[\\/]", "", sys.argv[1]), re.sub(r".*[\\/]", "", sys.argv[2]))
        print("저장:", sys.argv[3])
