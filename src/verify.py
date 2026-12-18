"""DSD → 엑셀 변환 누락 검사(전수 대사).

사용: python verify.py <원본.dsd> <결과.xlsx>
재무제표·주석 범위의 모든 셀(TD·TH·TE·TU)과 주석 문단 줄이 엑셀에 정확히 한 번, 같은 값으로 있는지 본다.
내용 검증(합계·차대 등)은 checks.py 몫이다.
"""
import sys
from collections import Counter

from openpyxl import load_workbook

from dsdcore import CELL_TAGS, build_paths, fs_groups, load_dsd, norm_text, notes_section, parse_amount, walk_notes
from excel_to_dsd import locate_rows, read_map


def expected_value(tag, text):
    if tag in ("TD", "TE"):
        p = parse_amount(text)
        if p is not None:
            return p[0]
    return text


def main(src, xlsx):
    root, _, sha, _ = load_dsd(src)
    paths = build_paths(root)
    wb = load_workbook(xlsx)
    key_cols, entries = read_map(wb, sha)
    rows = locate_rows(wb, key_cols)
    index = {}
    count = Counter()
    for sheet, key, col, path, kind, _ in entries:
        if kind == "tr":
            continue
        count[(path, kind)] += 1
        index[(path, kind)] = wb[sheet].cell(row=rows[sheet][key], column=col)

    fails = []
    targets = [e for g in fs_groups(root) for e in g.iter() if e.tag in CELL_TAGS]
    sec = notes_section(root)
    items = walk_notes(sec)
    targets += [e for kind, _, el, _, _ in items if kind == "table" for e in el.iter() if e.tag in CELL_TAGS]
    n_cells = n_blank = n_lines = 0
    for e in targets:
        text = norm_text(e)
        if not text:
            n_blank += 1
            continue
        n_cells += 1
        k = (paths[e], "text")
        if count[k] != 1:
            fails.append(f"[누락/중복] {paths[e]} {text[:20]!r} x{count[k]}")
        elif index[k].value != expected_value(e.tag, text):
            fails.append(f"[값 불일치] {index[k].coordinate} 기대 {expected_value(e.tag, text)!r} / 엑셀 {index[k].value!r}")
    for kind, _, el, i, line in items:
        if kind == "table":
            continue
        n_lines += 1
        k = (paths[el], f"line:{i}")
        if count[k] != 1:
            fails.append(f"[문단 누락] {paths[el]} 줄{i} {line[:20]!r}")
        elif index[k].value != line:
            fails.append(f"[문단 불일치] {index[k].coordinate}")
    print(f"전수 대사: 셀 {n_cells}개(빈 셀 {n_blank}개 제외) + 주석 문단 {n_lines}줄 → 불일치 {len(fails)}건")
    for f in fails[:30]:
        print("  ", f)
    return 0 if not fails else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2]))
