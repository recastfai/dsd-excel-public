"""엑셀 → DSD. dsd_to_excel로 만든 엑셀을 고친 뒤 원본 DSD에 되돌려 쓴다.

사용: python excel_to_dsd.py <원본.dsd> <수정한.xlsx> <출력.dsd>

- 원본 contents.xml 바이트는 그대로 두고 바뀐 글자만 끼워 넣는다(무수정이면 원본과 동일)
- 반영: 값·텍스트 변경, 주석 문단 줄 변경, 표 행 삭제, 표 행 추가(바로 위 행 복제)
- 미반영(경고): 문단 추가·삭제, 문단 줄 삭제, 행 순서 변경, 병합 구조 변경
- 중단(오류): 열 추가·삭제, 숨은 _key가 같은 행(행 복사·붙여넣기), 숫자 칸의 숫자 아닌 값·소수 자릿수 초과,
  계산값 없는 수식
- 결과는 DART 스키마(C:\\DART 설치 시)와 내용 검증을 다시 돌리고, 변경 로그(<출력>.log.xlsx)를 남긴다
"""
import re
import sys
import zipfile
from collections import defaultdict
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook

import dartcode
from checks import run_checks, summarize, summary_expected
from dsd_to_excel import summary_rows
from dsdcore import RawDoc, no_formulas, build_paths, format_amount, load_dsd, norm_text, parse_amount, patch_fragment

USER_ACODE = "99999999999999"  # DART 편집기에서 회사가 추가한 계정 코드


CONTRA_ACODE = "99999999999901"  # 편집기가 표준 짝이 없는 차감 계정(부속항목)에 주는 코드 '{차감 계정과목}'


def standard_acode(group, label, used, prev_code=None):
    """추가한 행의 계정코드(편집기 계정 선택 규칙과 같게 맞춤).

    - 차감 계정(대손충당금·감가상각누계액 등 '부속항목'): 바로 위 과목의 표준계정 뒤에 딸린 같은 이름의 부속항목 코드.
      위 과목이 표준계정이 아니면 차감 계정과목 코드(99999999999901)
    - 그 밖: 과목명·별칭이 표준계정표에 하나뿐이고 아직 안 쓰였으면 그 코드, 아니면 회사추가 코드
    """
    tbl = dartcode.table_for(group.get("ACLASS", "")) if group is not None else None
    if tbl is None:
        return USER_ACODE, ""
    hits = [a for a in tbl.by_name(label) if a.code not in used]
    if hits and all(a.attr == "부속항목" for a in hits):
        idx = next((i for i, a in enumerate(tbl.accounts) if a.code == prev_code), None)
        if idx is not None:
            for a in tbl.accounts[idx + 1:]:
                if a.attr != "부속항목":
                    break
                if a in hits:
                    return a.code, f"'{tbl.accounts[idx].name}'의 차감 계정 '{a.name}' 코드 적용"
        return CONTRA_ACODE, "위 과목이 표준계정이 아니라 차감 계정과목 코드"
    if len(hits) == 1:
        return hits[0].code, f"표준계정 '{hits[0].name}' 코드 적용"
    return USER_ACODE, ("표준계정 후보 여러 개 → 회사추가 코드" if hits else "")


class MapError(Exception):
    pass


def row_label(wb, sheet, coord):
    """변경 로그에 붙일 행 이름: 그 행에서 고친 칸 앞쪽의 첫 글자 칸(계정명·항목명)."""
    m = re.fullmatch(r"([A-Z]+)(\d+)", coord or "")
    if not m or sheet not in wb.sheetnames:
        return ""
    from openpyxl.utils import column_index_from_string
    ws, r, col = wb[sheet], int(m.group(2)), column_index_from_string(m.group(1))
    for c in range(1, col):
        v = ws.cell(row=r, column=c).value
        if isinstance(v, str) and v.strip():
            return v.strip()[:40]
    return ""


def read_map(wb, sha):
    if "_map" not in wb.sheetnames:
        raise MapError("변환용 숨김 시트(_map)가 없습니다. 이 도구(DSD → 엑셀)로 만든 엑셀인지, 숨김 시트를 지우지 않았는지 확인하세요.")
    m = wb["_map"]
    if m["B1"].value != sha:
        made_from = m["C1"].value or "다른 DSD"
        raise MapError(f"이 엑셀은 '{made_from}'로 만들었습니다. 원본 DSD 자리에 그 파일을 넣으세요. "
                       "엑셀을 만든 뒤 DART 편집기에서 DSD를 다시 저장했다면, 그 DSD로 엑셀을 새로 만들어 고쳐야 합니다.")
    key_cols = dict(kv.split("=") for kv in m["B2"].value.split(";"))
    key_cols = {k: int(v) for k, v in key_cols.items()}
    entries = [r for r in m.iter_rows(min_row=4, values_only=True) if r[0]]
    return key_cols, entries


def locate_rows(wb, key_cols):
    """시트별 {행키: 현재 행번호}. 키 열 위치가 바뀌었으면(열 삽입·삭제) 중단."""
    rows = {}
    for sheet, kc in key_cols.items():
        ws = wb[sheet]
        if ws.cell(row=1, column=kc).value != "_key":
            moved = [c.column for c in ws[1] if c.value == "_key"]
            raise MapError(f"'{sheet}' 시트에 열을 넣거나 지웠습니다. 열은 그대로 두고 행만 넣거나 빼세요.")
        found = {}
        for r in range(2, ws.max_row + 1):
            k = ws.cell(row=r, column=kc).value
            if not k:
                continue
            if k in found:
                col = ws.cell(row=r, column=kc).column_letter
                raise MapError(f"'{sheet}' 시트 {found[k]}행과 {r}행의 숨은 _key 값이 같습니다(행을 복사·붙여넣기한 것으로 보임). "
                               f"그대로 두면 복사한 행이 원래 행을 덮어씁니다. 새로 넣은 행의 _key 칸({col}열, 숨김 열)을 "
                               "지운 뒤 다시 실행하면 새 행으로 추가됩니다.")
            found[k] = r
        rows[sheet] = found
    return rows


def is_amount_cell(el, orig):
    """금액 칸인가: 원래 값이 금액 모양이거나, 재무제표 금액 칸(TE ADELIM≠0)."""
    if el.tag == "TE" and el.get("ADELIM", "0") != "0":
        return True
    return el.tag in ("TD", "TE") and bool((orig or "").strip()) and parse_amount(orig) is not None


def amount_problem(v, orig):
    """금액 칸에 넣은 값의 문제(없으면 None). '16,000,000원'·'1,000원' 같은 글자, 원래보다 많은 소수 자릿수."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    odec = (parse_amount(orig) or (0, 0))[1]
    if isinstance(v, bool):
        return "숫자가 아님"
    if isinstance(v, (int, float)):
        if isinstance(v, float) and round(v, odec) != v:
            return f"소수 자릿수 초과(원래 {odec}자리)"
        return None
    p = parse_amount(str(v).strip())
    if p is None:
        return "숫자가 아님"
    if p[1] > odec:
        return f"소수 자릿수 초과(원래 {odec}자리)"
    return None


def bad_amount_error(bad):
    lines = "\n".join(f"  {where} '{v}': {why}" for where, v, why in bad[:20])
    more = f"\n  … 외 {len(bad) - 20}개" if len(bad) > 20 else ""
    return MapError("금액 칸에 쓸 수 없는 값이 있어 멈췄습니다('원' 같은 글자가 붙었거나 원래보다 소수 자릿수가 많음). "
                    "숫자·쉼표·괄호·마이너스만 넣고 다시 하세요.\n" + lines + more)


def cell_text(v, orig, numeric):
    if v is None:
        return ""
    if numeric and isinstance(v, (int, float)) and not isinstance(v, bool):
        return format_amount(v, orig)
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).replace("\r\n", "\n").strip()


def same(new, orig, numeric):
    if numeric:
        a, b = parse_amount(new), parse_amount(orig)
        if a is not None and b is not None:
            return a[0] == b[0]
    return new == orig


def refill_summary(raw, log):
    """금액을 바꿨으면 SUMMARY(자산·부채·매출 백만원)를 편집기 형식검사와 같은 규칙으로 다시 채운다."""
    root = ET.fromstring(raw)
    exp = summary_expected(root)
    paths = build_paths(root)
    rd = RawDoc(raw)
    for e in root.iter("EXTRACTION"):
        key, cur = e.get("ACODE"), (e.text or "").strip()
        if key in exp and re.fullmatch(r"-?\d+", cur) and int(cur) != exp[key][0]:
            rd.set_text(paths[e], str(exp[key][0]))
            log.append(("요약정보", "SUMMARY", key, cur, str(exp[key][0])))
    return rd.render() if rd.edits else raw


def excel_to_dsd(template, xlsx, out):
    root, meta, sha, raw = load_dsd(template)
    paths = build_paths(root)
    el_of = {p: e for e, p in paths.items()}
    wb_v = load_workbook(xlsx, data_only=True)
    wb_f = load_workbook(xlsx)
    key_cols, entries = read_map(wb_v, sha)
    rows = locate_rows(wb_v, key_cols)
    rd = RawDoc(raw)
    log, warns, bad = [], [], []

    # 요약정보 시트는 반영하지 않는다(자산·부채·매출 요약은 금액을 고치면 아래에서 다시 계산). 고쳤으면 알린다
    if "요약정보" in wb_v.sheetnames:
        want = summary_rows(root, meta, sha)
        ws_s = wb_v["요약정보"]
        have = [tuple("" if c is None else str(c) for c in row[:3]) for row in ws_s.iter_rows(max_col=3, values_only=True)]
        want = [tuple("" if c is None else str(c) for c in row) for row in want]
        if have[:len(want)] != want or any(any(c for c in row) for row in have[len(want):]):
            warns.append("요약정보 시트를 고친 것은 반영하지 않습니다. 자산·부채·매출(백만원)은 재무제표 금액을 고치면 "
                         "다시 계산해 넣고, 그 밖의 요약정보는 DART 편집기에서 고치세요.")

    # 행 순서 변경 감지: 같은 시트에서 원래 순서와 지금 행 번호 순서가 다르면 경고(반영은 원래 순서)
    first = defaultdict(list)
    for sheet, key, *_ in entries:
        if key in rows.get(sheet, {}) and (not first[sheet] or first[sheet][-1] != key) and key not in first[sheet]:
            first[sheet].append(key)
    for sheet, keys in first.items():
        nums = [rows[sheet][k] for k in keys]
        moved = [r for a, r in zip(nums, nums[1:]) if r < a]
        if moved:
            warns.append(f"'{sheet}' 시트: 행 순서 변경은 반영 안 됨 — 원래 순서대로 저장 (예: {moved[0]}행 부근). "
                         "순서를 바꾸려면 DART 편집기에서 하세요.")

    # 1) 값·텍스트
    p_lines = defaultdict(dict)
    tr_entries = defaultdict(list)       # sheet -> [(key, tr_path)] 원래 순서
    cells_of_tr = defaultdict(dict)      # tr_path -> {col: (cell_path, orig)}
    for sheet, key, col, path, kind, orig in entries:
        orig = orig or ""
        if kind == "tr":
            tr_entries[sheet].append((key, path))
            continue
        el = el_of[path]
        if kind == "text" and el.tag in ("TD", "TH", "TE"):
            cells_of_tr["/".join(path.split("/")[:-1])][col] = (path, orig)
        r = rows[sheet].get(key)
        if r is None:
            if kind.startswith("line:") and orig.strip():
                warns.append(f"{sheet}: 문단 줄 삭제는 반영 안 됨 — 원래 줄 유지: {orig[:40]}")
            continue  # 표 행 삭제 → 아래 3)에서 처리
        ws_v, ws_f = wb_v[sheet], wb_f[sheet]
        v = ws_v.cell(row=r, column=col).value
        f = ws_f.cell(row=r, column=col).value
        if v is None and isinstance(f, str) and f.startswith("="):
            raise MapError(f"{sheet}!{ws_v.cell(row=r, column=col).coordinate} 수식의 계산값이 없습니다. "
                           "엑셀에서 파일을 열어 저장한 뒤 다시 실행하세요.")
        numeric = el.tag in ("TD", "TE")
        coord = ws_v.cell(row=r, column=col).coordinate
        if is_amount_cell(el, orig):
            why = amount_problem(v, orig)
            if why:
                bad.append((f"{sheet}!{coord}", v, why))
                continue
        new = cell_text(v, orig, numeric)
        if kind.startswith("line:"):
            p_lines[path][int(kind[5:])] = (new, orig, sheet, coord)
            continue
        if same(new, orig, numeric):
            continue
        rd.set_text(path, new)
        log.append(("값변경" if numeric else "텍스트변경", sheet, coord, orig, new))

    if bad:
        raise bad_amount_error(bad)

    # 2) 주석 문단(줄 단위로 바꾼 뒤 &cr;로 다시 합친다)
    for path, lines in p_lines.items():
        cur = norm_text(el_of[path]).split("\n")
        changed = False
        for i, (new, orig, sheet, coord) in lines.items():
            if new != orig:
                cur[i] = new
                changed = True
                log.append(("문단변경", sheet, coord, orig, new))
        if changed:
            rd.set_text(path, "\n".join(cur))

    # 3) 표 행 삭제·추가
    for sheet, trs in tr_entries.items():
        ws = wb_v[sheet]
        kc = key_cols[sheet]
        present = rows[sheet]
        tr_keys = {k for k, _ in trs}
        for key, tr_path in trs:
            if key not in present:
                tr = el_of[tr_path]
                if tr.get("ADELETE") == "N":
                    warns.append(f"{sheet}: 삭제 금지 행(ADELETE=N)이라 원본 유지 — {norm_text(tr)[:30]}")
                    continue
                rd.delete(tr_path)
                log.append(("행삭제", sheet, "", norm_text(tr)[:60], ""))
        # 키 없는 행 = 사용자가 넣은 행. 바로 위의 표 행(TR)을 틀로 복제한다
        content_cols = range(1, kc)
        prev_tr, pending = None, []

        def flush():
            if prev_tr and pending:
                src = rd.element_source(prev_tr)
                tr = el_of[prev_tr]
                if any(int(c.get("ROWSPAN", "1")) > 1 for c in tr):
                    warns.append(f"{sheet}: 병합(rowspan) 행 아래 추가 행은 미지원 — {len(pending)}행 무시")
                    return
                frags = []
                cmap = cells_of_tr[prev_tr]
                parts = prev_tr.split("/")
                group = next((el_of[p] for p in ("/".join(parts[:i]) for i in range(len(parts), 0, -1))
                              if el_of.get(p) is not None and el_of[p].tag == "TABLE-GROUP"), None)
                used = {te.get("ACODE") for te in group.iter("TE")} if group is not None else set()
                prev_code = next((te.get("ACODE") for te in el_of[prev_tr].findall("TE") if te.get("ACODE")), None)
                for r in pending:
                    texts = [None] * len(list(tr))
                    for col, (cpath, orig) in cmap.items():
                        idx = int(cpath.split("/")[-1])
                        cel = el_of[cpath]
                        numeric = cel.tag in ("TD", "TE")
                        v = ws.cell(row=r, column=col).value
                        f = wb_f[sheet].cell(row=r, column=col).value
                        coord = ws.cell(row=r, column=col).coordinate
                        if v is None and isinstance(f, str) and f.startswith("="):
                            raise MapError(f"{sheet}!{coord} 수식의 계산값이 없습니다(추가한 행). "
                                           "엑셀에서 파일을 열어 저장한 뒤 다시 실행하세요.")
                        if is_amount_cell(cel, orig):
                            why = amount_problem(v, orig)
                            if why:
                                bad.append((f"{sheet}!{coord}", v, why))
                                continue
                        texts[idx] = cell_text(v, orig, numeric)
                    if bad:
                        raise bad_amount_error(bad)
                    frag = patch_fragment(src, texts)
                    label = next((t for t in texts if t and parse_amount(t) is None), "")
                    code, why = standard_acode(group, label, used, prev_code) if 'ACODE="' in frag else (None, "")
                    if code:
                        frag = re.sub(r'ACODE="\d+"', f'ACODE="{code}"', frag)
                        if code not in (USER_ACODE, CONTRA_ACODE):
                            used.add(code)
                        prev_code = code
                    frags.append(frag)
                    log.append(("행추가", sheet, f"{r}행", why, " | ".join(t for t in texts if t)))
                rd.insert_after(prev_tr, "\r\n".join(frags))

        for r in range(2, ws.max_row + 1):
            key = ws.cell(row=r, column=kc).value
            if key:
                flush()
                pending = []
                prev_tr = next((p for k, p in trs if k == key), None) if key in tr_keys else None
                continue
            has = any(ws.cell(row=r, column=c).value not in (None, "") for c in content_cols
                      if not (sheet == "주석" and c == 1))
            if has:
                if prev_tr:
                    pending.append(r)
                else:
                    warns.append(f"{sheet}!{r}행: 표 밖에 추가된 행(문단 추가 등)은 미지원 — 무시")
            else:
                flush()
                pending, prev_tr = [], None
        flush()

    new_raw = rd.render()
    ET.fromstring(new_raw)  # well-formed 확인
    if log:
        new_raw = refill_summary(new_raw, log)
    zin = zipfile.ZipFile(template)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = new_raw if info.filename == "contents.xml" else zin.read(info.filename)
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            # ZIP 항목 헤더(작성 OS·속성 등)를 원본과 같게 둔다. 리눅스 기본값(create_system=3)이면 DART 편집기와 다를 수 있다
            for a in ("compress_type", "create_system", "create_version", "extract_version", "external_attr", "flag_bits"):
                setattr(zi, a, getattr(info, a))
            zout.writestr(zi, data)

    results = run_checks(ET.fromstring(new_raw), new_raw)
    if log or warns:
        wb = Workbook()
        ws = wb.active
        ws.title = "변경로그"
        ws.append(["구분", "시트", "셀", "행 이름", "원래", "변경"])
        for kind, sheet, coord, orig, new in log:
            ws.append([kind, sheet, coord, row_label(wb_v, sheet, coord), orig, new])
        for w in warns:
            ws.append(["경고", "", "", "", w, ""])
        for col, w in zip("ABCDEF", (10, 10, 8, 30, 50, 50)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        no_formulas(wb)
        wb.save(re.sub(r"\.dsd$", "", out, flags=re.I) + ".log.xlsx")
    labeled = [(k, s, c, row_label(wb_v, s, c), o, n) for k, s, c, o, n in log]
    return {"log": log, "log_labeled": labeled, "warnings": warns, "identical": new_raw == raw, "checks": summarize(results), "results": results}


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit("사용: python excel_to_dsd.py <원본.dsd> <수정한.xlsx> <출력.dsd>")
    try:
        res = excel_to_dsd(*sys.argv[1:])
    except MapError as e:
        sys.exit(f"중단: {e}")
    from collections import Counter
    cnt = Counter(k for k, *_ in res["log"])
    print("변경:", ", ".join(f"{k} {v}건" for k, v in cnt.items()) or "없음(원본과 동일)")
    for w in res["warnings"]:
        print("경고:", w)
    for cat, ok, ng, chk, skip in res["checks"]:
        print(f"  검증 {cat}: 일치 {ok} / 불일치 {ng} / 확인필요 {chk} / 미실행 {skip}")
