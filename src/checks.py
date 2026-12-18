"""DSD 내용 검증: 합계·차대·재무제표 간 대사·주석 교차검증·DART 스키마.

사용: python checks.py <파일.dsd>
결과는 Check 목록. dsd_to_excel이 엑셀 `검증` 시트로도 쓴다.
"""
import os
import re
import sys
from dataclasses import dataclass, field

import dartcode
from dsdcore import (fs_groups, label_key, load_dsd, norm_text, notes_section, parse_amount,
                     statement_rows, walk_notes)

XSD_CANDIDATES = (r"C:\DART\Resource\Dtd\Dart4.xsd", "/mnt/c/DART/Resource/Dtd/Dart4.xsd")
DECREASE = ("감소", "처분", "상환", "회수", "환입", "사용")
TOTAL_LABELS = ("합계", "계", "총계", "합", "소계")
# 합계 아래에서 '직전 합계 - 이 행'으로 빼도 되는 행(차감 계정). 그 밖의 행을 빼서 맞추면 오류를 가린다.
CONTRA_WORDS = ("충당금", "누계액", "차감", "할인차금", "손상", "현재가치할인", "대손", "유동성대체", "유동성장기", "국고보조금", "정부보조금")
NON_ADDITIVE = ("주식수", "수량", "율", "%", "단가", "내용연수")
SKIP = "skip"   # 검사를 돌리지 못함(편집기·스키마 없음, 표 모양을 못 알아봄). 일치로 세지 않는다.


@dataclass
class Check:
    category: str
    item: str
    expected: object = None
    actual: object = None
    ok: object = True          # True 일치 / False 불일치 / None 확인필요 / SKIP 미실행
    el: object = None          # 엑셀 링크용 대상 요소
    note: str = ""
    extra: dict = field(default_factory=dict)

    @property
    def diff(self):
        if isinstance(self.expected, (int, float)) and isinstance(self.actual, (int, float)):
            return self.actual - self.expected
        return None


def _periods(rows):
    """값 열(ADELIM)을 당기·전기로 나눈다. 1~4면 (1,2)/(3,4), 1~2면 (1)/(2)."""
    n = max((d for r in rows for d in r["vals"]), default=0)
    half = max(n // 2, 1)
    return [("당기", range(1, half + 1)), ("전기", range(half + 1, n + 1))]


def _pv(row, cols):
    vs = [row["vals"][d] for d in cols if row["vals"].get(d) is not None]
    return vs[-1] if vs else None


def _has_vals(row):
    return any(v is not None for v in row["vals"].values())


def check_statement_footing(title, rows):
    out = []
    periods = _periods(rows)
    for i, r in enumerate(rows):
        if not _has_vals(r):
            continue
        kids = []
        for c in rows[i + 1:]:
            if c["level"] <= r["level"]:
                break
            kids.append(c)
        if not kids:
            continue
        lv = min(c["level"] for c in kids)
        direct = [c for c in kids if c["level"] == lv and _has_vals(c)]
        if not direct:
            continue
        for pname, cols in periods:
            exp = _pv(r, cols)
            if exp is None:
                continue
            s = sum(_pv(c, cols) or 0 for c in direct)
            out.append(Check("합계검증", f"{title} {r['label']} ({pname}) = 하위 {len(direct)}개 합",
                             s, exp, s == exp, r["lab"]))
    return out


def _find(rows, *keys, contains=False):
    for r in rows:
        k = r["key"]
        if any((key in k) if contains else (k == key or re.sub(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ\d]+\.?", "", k) == key) for key in keys):
            return r
    return None


def check_bs(rows):
    out = []
    periods = _periods(rows)
    block = []
    totals = {}
    for r in rows:
        if not _has_vals(r):
            continue   # 값이 없는 대분류(예: 자본조정 '-' 없이 빈칸)는 건너뛴다. 블록은 총계에서만 비운다
        if r["key"] in ("부채및자본총계", "부채와자본총계"):
            totals["LE"] = r
            continue
        if r["key"].endswith("총계"):
            secs = [b for b in block if b["level"] == 0]
            for pname, cols in periods:
                exp = _pv(r, cols)
                if exp is None or not secs:
                    continue
                s = sum(_pv(b, cols) or 0 for b in secs)
                out.append(Check("합계검증", f"재무상태표 {r['label']} ({pname}) = 대분류 {len(secs)}개 합", s, exp, s == exp, r["lab"]))
            totals[r["key"]] = r
            block = []
            continue
        block.append(r)
    a, l, e, le = totals.get("자산총계"), totals.get("부채총계"), totals.get("자본총계"), totals.get("LE")
    for pname, cols in periods:
        if l and e and le:
            s = (_pv(l, cols) or 0) + (_pv(e, cols) or 0)
            out.append(Check("차대검증", f"부채및자본총계 ({pname}) = 부채총계 + 자본총계", s, _pv(le, cols), s == _pv(le, cols), le["lab"]))
        if a and le:
            out.append(Check("차대검증", f"자산총계 = 부채및자본총계 ({pname})", _pv(a, cols), _pv(le, cols),
                             _pv(a, cols) == _pv(le, cols), a["lab"]))
    return out, totals


CF_INC = ("현금의증가", "현금의감소", "현금및현금성자산의증가", "현금및현금성자산의감소", "현금및현금성자산의순증가",
          "현금및현금성자산의순감소", "현금및현금성자산순증가", "현금및현금성자산순감소", "현금성자산의증가", "현금의순증가", "현금의순감소")
CF_BEG = ("기초의현금", "기초현금", "기초의현금및현금성자산", "기초현금및현금성자산")
CF_END = ("기말의현금", "기말현금", "기말의현금및현금성자산", "기말현금및현금성자산")
CF_FX = ("환율변동", "환산", "외화표시현금")


def check_cf(rows):
    """활동별 합 = 현금 증감, 기초 + 증감 (+ 환율변동효과) = 기말.

    환율변동효과 행이 증감 행보다 위에 있으면 증감에 포함된 것으로(활동 합 + 환율 = 증감),
    아래에 있으면 기말 = 기초 + 증감 + 환율로 본다. 행을 못 찾으면 '미실행'으로 남긴다.
    """
    out = []
    if not rows:
        return out, None
    periods = _periods(rows)
    top = [r for r in rows if r["level"] == 0]
    acts = [r for r in top if "활동" in r["key"]]
    inc = _find(top, *CF_INC, contains=True) or _find(rows, *CF_INC, contains=True)
    beg = _find(top, *CF_BEG, contains=True) or _find(rows, *CF_BEG, contains=True)
    end = _find(top, *CF_END, contains=True) or _find(rows, *CF_END, contains=True)
    fx = next((r for r in top if any(w in r["key"] for w in CF_FX) and r is not inc and "활동" not in r["key"]), None)
    pos = {id(r): i for i, r in enumerate(rows)}
    fx_in_inc = bool(fx and inc and pos[id(fx)] < pos[id(inc)])
    for pname, cols in periods:
        if inc and acts:
            s = sum(_pv(r, cols) or 0 for r in acts)
            name = f"현금흐름표 현금의 증감 ({pname}) = 활동별 {len(acts)}개 합"
            if fx_in_inc:
                s += _pv(fx, cols) or 0
                name += " + 환율변동효과"
            out.append(Check("합계검증", name, s, _pv(inc, cols), s == _pv(inc, cols), inc["lab"]))
        if inc and beg and end:
            s = (_pv(inc, cols) or 0) + (_pv(beg, cols) or 0)
            name = f"현금흐름표 기말현금 ({pname}) = 기초현금 + 증감"
            if fx and not fx_in_inc:
                s += _pv(fx, cols) or 0
                name += " + 환율변동효과"
            out.append(Check("합계검증", name, s, _pv(end, cols), s == _pv(end, cols), end["lab"]))
    if not out:
        miss = [n for n, r in (("활동별 현금흐름", acts), ("현금의 증감", inc), ("기초현금", beg), ("기말현금", end)) if not r]
        out.append(Check("현금흐름 검증", "현금흐름표 증감·기말현금 검사 못 함(과목명 인식 실패)", ok=SKIP,
                         note="못 찾은 행: " + ", ".join(miss) + " → 직접 확인"))
    return out, end


def check_ce(rows):
    out = []
    if not rows:
        return out, None
    n = max(d for r in rows for d in r["vals"])
    last_open = None
    end_row = None
    for r in rows:
        tot = r["vals"].get(n)
        parts = [v for d, v in r["vals"].items() if d != n and v is not None]
        if tot is not None and parts:
            s = sum(parts)
            out.append(Check("합계검증", f"자본변동표 {r['label']} 가로합", s, tot, s == tot, r["lab"]))
        if "기초" in r["key"]:
            last_open, moves = r, []
            continue
        if "기말" in r["key"] and last_open is not None:
            for d in range(1, n + 1):
                exp = (last_open["vals"].get(d) or 0) + sum(m["vals"].get(d) or 0 for m in moves)
                act = r["vals"].get(d) or 0
                if exp or act:
                    out.append(Check("합계검증", f"자본변동표 {r['label']} 열{d} = 기초 + 변동", exp, act, exp == act, r["lab"]))
            end_row = r
            last_open = None
            continue
        if last_open is not None:
            moves.append(r)
    return out, end_row


_ROMAN = r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]+\.?|^\(\d+\)|^\d+\.|^[가-하]\."


def _is_name(key):
    k = re.sub(_ROMAN, "", key)
    return re.sub(r"\(주석[\d,\s]*\)$", "", k)


def is_orient(key):
    """손익계산서 과목의 표시 부호: 양수가 이익(+1)인지 손실(-1)인지. 모르면 None.

    과목명에서 먼저 나오는 말을 따른다('당기순손실(이익)' → 손실이 양수, 이익은 괄호).
    '법인세비용차감전순손실'처럼 '차감전'이 있으면 그 뒤만 본다.
    """
    k = _is_name(key)
    if "차감전" in k:
        k = k.split("차감전", 1)[1]
    if k.startswith(("매출액", "영업수익", "수익(매출액)")) or k == "매출":
        return 1
    if k.startswith(("판매비", "관리비")):
        return -1
    if k.startswith("법인세") and not k.startswith("법인세수익"):
        return -1
    hits = [(k.find(w), sgn) for w, sgn in (("이익", 1), ("수익", 1), ("손실", -1), ("비용", -1), ("원가", -1)) if w in k]
    return min(hits)[1] if hits else None


IS_ANCHORS = (("매출총", "매출총이익"), ("영업", "영업이익"), ("차감전", "법인세비용차감전순이익"),
              ("계속영업", "계속영업이익"), ("당기순", "당기순이익"), ("총포괄", "총포괄이익"))


def _is_anchor(key):
    k = _is_name(key)
    if k.startswith("매출총"):
        return 0
    if (k.startswith("영업이익") or k.startswith("영업손실") or k.startswith("영업손익")) and "외" not in k[:3]:
        return 1
    if "차감전" in k:
        return 2
    if k.startswith("계속영업") and "차감전" not in k:
        return 3
    if k.startswith("당기순"):
        return 4
    if k.startswith("총포괄"):
        return 5
    return None


def check_is_subtotals(rows):
    """매출총이익·영업손익·법인세차감전손익·당기순손익을 DART 편집기 없이 직접 검산한다.

    대분류(ALEVEL 0) 행만 본다. 각 중간이익 = 직전 중간이익(없으면 맨 위부터) + 그 사이 행들,
    모두 '이익 = +, 손실·비용 = -'로 바꿔 더한다(is_orient). 기대값은 그 행의 표시 부호로 되돌려 보여준다.
    부호를 알 수 없는 과목(예: '지분법손익')이 끼면 확인필요.
    """
    out = []
    top = [r for r in rows if r["level"] == 0]
    if not top:
        return out
    for pname, cols in _periods(rows):
        prev_anchor, between = None, []
        for r in top:
            a = _is_anchor(r["key"])
            v = _pv(r, cols)
            if a is None:
                if v is not None:
                    between.append(r)
                continue
            if v is None:
                prev_anchor, between = None, []
                continue
            o = is_orient(r["key"])
            terms = ([prev_anchor] if prev_anchor is not None else []) + between
            unknown = [t["label"] for t in terms + [r] if is_orient(t["key"]) is None]
            if not terms:
                prev_anchor, between = r, []
                continue
            if unknown:
                out.append(Check("손익 산식검사", f"손익계산서 {r['label']} ({pname})", None, v, None, r["lab"],
                                 note="이익·손실 방향을 모르는 과목: " + ", ".join(unknown[:5]) + " → 직접 확인"))
            else:
                profit = sum(is_orient(t["key"]) * (_pv(t, cols) or 0) for t in terms)
                exp = o * profit
                expr = " ".join(("+ " if is_orient(t["key"]) > 0 else "- ") + _is_name(t["key"]) for t in terms).lstrip("+ ")
                ok = abs(exp - v) < 0.5
                out.append(Check("손익 산식검사", f"손익계산서 {r['label']} = {expr} ({pname})", exp, v, ok, r["lab"],
                                 note="산식은 이익 = +, 손실·비용 = - 기준. 기대값은 이 과목의 표시 부호로 환산"
                                 + ("" if ok else f" / 계산상 {'이익' if profit >= 0 else '손실'} {abs(profit):,}")))
            prev_anchor, between = r, []
    return out


def check_cross(bs_totals, bs_rows, cf_end, ce_end, is_rows, cf_rows, ce_rows):
    out = []
    cur = lambda rows, r: _pv(r, _periods(rows)[0][1]) if r else None
    cash = _find(bs_rows, "현금및현금성자산", contains=True)
    if cash and cf_end:
        out.append(Check("재무제표간 대사", "현금흐름표 기말현금 = 재무상태표 현금및현금성자산(당기)",
                         cur(bs_rows, cash), cur(cf_rows, cf_end), cur(bs_rows, cash) == cur(cf_rows, cf_end), cf_end["lab"]))
    eq = bs_totals.get("자본총계")
    if eq and ce_end:
        n = max(ce_end["vals"])
        out.append(Check("재무제표간 대사", "자본변동표 기말 총계 = 재무상태표 자본총계(당기)",
                         cur(bs_rows, eq), ce_end["vals"].get(n), cur(bs_rows, eq) == ce_end["vals"].get(n), ce_end["lab"]))
    # 당기순손익은 '이익 = +'로 맞춰 부호까지 비교한다. 손익계산서는 과목명의 표시 부호(손실(이익) 서식)를 따르고,
    # 현금흐름표·자본변동표의 당기순손익 행은 이익이 양수, 손실이 괄호로 적힌다(샘플 감사보고서 확인).
    ni = {}
    r = _find(is_rows, "당기순이익", "당기순손실", "당기순손익", contains=True)
    if r and cur(is_rows, r) is not None:
        o = is_orient(r["key"])
        ni["손익계산서"] = ((o or 1) * cur(is_rows, r), r, o)
    r = _find(cf_rows, "당기순이익", "당기순손실", "당기순손익", contains=True)
    if r and cur(cf_rows, r) is not None:
        ni["현금흐름표"] = (cur(cf_rows, r), r, 1)
    if ce_rows:
        last = None
        for r in ce_rows:
            if "당기순" in r["key"]:
                last = r
        if last:
            n = max(last["vals"])
            ni["자본변동표"] = (last["vals"].get(n) or 0, last, 1)
    if len(ni) >= 2:
        base_name, (base, _, bo) = next(iter(ni.items()))
        for name, (v, r, _) in list(ni.items())[1:]:
            ok = base == v
            note = "이익 = 양수로 맞춰 부호까지 비교"
            if not ok and abs(base) == abs(v):
                note = "금액은 같고 부호가 반대 → 이익·손실을 거꾸로 적었는지 확인(표시 관례 차이일 수도 있음)"
            if bo is None:
                ok, note = (None if ok else False), "손익계산서 당기순손익 과목의 부호 방향을 몰라 이익 = 양수로 가정"
            out.append(Check("재무제표간 대사", f"당기순손익(이익 +): {name} = {base_name}", base, v, ok, r["lab"], note=note))
    return out


def row_acode(r):
    return next((te.get("ACODE") for te in r["tr"].findall("TE") if te.get("ACODE")), None)


def check_formula(title, aclass, rows):
    """DART 편집기 표준계정표(.cod)의 재무제표 검사 공식을 계정코드로 적용한다.

    같은 과목의 공식이 여럿이면 대안으로 본다(예: 영업이익 = 매출총이익 - 판관비 또는 매출액 - 판관비).
    적용할 수 있는 대안(우변 과목이 하나 이상 있는 것) 중 하나라도 맞으면 일치.
    회사추가 계정(99999999999999)은 공식에 잡히지 않으므로, 그런 행이 있는 표의 불일치는 확인필요로 둔다.
    '절대음수' 계정(영업손실 등)은 짝 계정코드(영업이익)의 음수로 넣는다.
    """
    tbl = dartcode.table_for(aclass)
    if tbl is not None and not tbl.formulas:
        return []   # 편집기 계정표에 이 표의 검사 공식이 없음(자본변동표 PEF-1 등). 편집기도 검사하지 않으므로 미실행으로 세지 않는다
    if tbl is None:
        why = "DART 편집기 표준계정표(C:\\DART\\Resource\\Code) 없음" if dartcode.code_dir() is None else f"{aclass} 계정표 없음"
        return [Check("편집기 공식검사", f"{title} 편집기 공식검사 → 미실행", ok=SKIP,
                      note=why + ". 미실행은 통과가 아님 — DART 편집기에서 DSD를 열어 검증하거나, 편집기가 설치된 PC에서 데스크톱판으로 다시 확인")]
    by, sign, user = {}, {}, []
    for r in rows:
        c = row_acode(r)
        if c in dartcode.USER_ACODES and _has_vals(r):
            user.append(r["label"])
        elif c and c not in by and _has_vals(r):
            by[c], sign[c] = r, 1
            a = tbl.by_code.get(c)
            if a and a.abs_neg and a.ref and a.ref not in by:   # 예: 영업손실 행 = 영업이익 코드의 음수(절대음수)
                by[a.ref], sign[a.ref] = r, -1
    # '손실(이익)' 행은 손실이 양수, 이익이 괄호(음수)로 적히므로 짝 계정 값은 부호만 뒤집는다
    val = lambda c, cols: None if _pv(by[c], cols) is None else sign[c] * _pv(by[c], cols)
    name = lambda c: by[c]["label"] if c in by else (tbl.by_code[c].name if c in tbl.by_code else c)
    alts = {}
    for lhs, rhs in tbl.formulas:
        if lhs in by and any(c in by for _, c in rhs):
            alts.setdefault(lhs, []).append(rhs)
    out = []
    for lhs, cands in alts.items():
        for pname, cols in _periods(rows):
            act = val(lhs, cols)
            if act is None:
                continue
            evals = [(sum(s * (val(c, cols) or 0) for s, c in rhs if c in by), rhs) for rhs in cands]
            exp, rhs = next(((e, r) for e, r in evals if e == act), evals[0])
            expr = " ".join(("+ " if s > 0 else "- ") + name(c) for s, c in rhs).lstrip("+ ")
            missing = [name(c) for _, c in rhs if c not in by]
            notes = (["없는 과목 0 처리: " + ", ".join(missing)] if missing else [])
            ok = exp == act
            if not ok and user:
                ok = None
                notes.append("회사추가 계정이 있어 공식에 안 잡힘: " + ", ".join(user[:5]))
            out.append(Check("편집기 공식검사", f"{title} {by[lhs]['label']} = {expr} ({pname})", exp, act, ok,
                             by[lhs]["lab"], note="; ".join(notes)))
    return out


def table_grid(table):
    """TABLE → [(행 요소들 [(요소, 열번호)])] colspan/rowspan 펼침(대표 셀만 기록)."""
    occupied, grid = set(), []
    for r_i, tr in enumerate(table.iter("TR")):
        row, c_i = [], 0
        for cell in tr:
            if cell.tag not in ("TD", "TH", "TE"):
                continue
            while (r_i, c_i) in occupied:
                c_i += 1
            cs, rs = int(cell.get("COLSPAN", "1")), int(cell.get("ROWSPAN", "1"))
            for dr in range(rs):
                for dc in range(cs):
                    occupied.add((r_i + dr, c_i + dc))
            row.append((cell, c_i))
            c_i += cs
        grid.append(row)
    return grid


def _span_group_starts(seg):
    """seg 안에서 세로 병합 칸이 시작돼 seg 끝(소계 직전 또는 소계 행)까지 덮는 행 번호들(0 제외)."""
    first, n = {}, len(seg)
    for k, (_, cells) in enumerate(seg):
        for c, _ in cells.values():
            span = int(c.get("ROWSPAN", "1") or 1)
            if span > 1 and id(c) not in first:
                first[id(c)] = (k, span)
    return sorted({k for k, span in first.values() if 0 < k and k + span >= n})


def _is_decrease(h):
    return any(k in h for k in DECREASE) and not any(k in h for k in ("증가", "증감"))


def check_note_table(note_no, table):
    out = []
    grid = table_grid(table)
    rows, header = [], {}
    for row in grid:
        if any(c.tag == "TH" for c, _ in row):
            for c, ci in row:
                header[ci] = label_key(norm_text(c))
            continue
        cells = {ci: (c, parse_amount(norm_text(c))) for c, ci in row}
        label = label_key(norm_text(row[0][0])) if row else ""
        rows.append((label, cells))
    if not rows:
        return out
    # 주식수·지분율·이자율처럼 더하지 않는 열은 합계 검사에서 뺀다(합계 행에 '-'나 빈칸을 두는 게 관행. 0으로 보면 오탐)
    num_cols = sorted({ci for _, cells in rows for ci, (_, p) in cells.items() if p is not None and ci > 0
                       and not any(w in header.get(ci, "") for w in NON_ADDITIVE)})
    val = lambda cells, ci: cells[ci][1][0] if cells.get(ci) and cells[ci][1] is not None else None

    # 세로: 소계 = 바로 위 연속 행들의 합 / 합계·총계 = 직전 합계 이후 상세 행 합(또는 직전 합계 ± 조정 행)
    seg, block, prev_total = [], [], None
    for label, cells in rows:
        if label == "소계" or label in TOTAL_LABELS:
            for ci in num_cols:
                tgt = val(cells, ci)
                if tgt is None:
                    continue
                h = header.get(ci, f"열{ci}")
                if label == "소계":
                    # 소계 = 직전 소계·합계 이후 모든 행의 합. (예전: 아래쪽 몇 행만 더한 값 중 가까운 것 → 빠진 행을 못 잡음)
                    # 단, 소계 위 몇 행이 세로 병합(ROWSPAN) 칸 하나로 묶여 있고 그 병합이 소계 행까지 이어지면
                    # 그 묶음만의 소계로도 본다(샘플 주석14 지급보증: '대표A' 4행 + 소계).
                    if not seg:
                        continue
                    vals = [val(c, ci) or 0 for _, c in seg]
                    cands = [sum(vals)] + [sum(vals[k:]) for k in _span_group_starts(seg)]
                    exp = tgt if tgt in cands else cands[0]
                else:
                    base = sum(val(c, ci) or 0 for c in block)
                    cands = {base}
                    if prev_total is not None and seg:
                        adj = sum(val(c, ci) or 0 for _, c in seg)
                        pt = val(prev_total, ci) or 0
                        cands.add(pt + adj)
                        # '직전 합계 - 이 행'은 차감 계정(충당금·누계액 등)만 허용
                        if all(any(w in lab for w in CONTRA_WORDS) for lab, _ in seg):
                            cands.add(pt - adj)
                    if not block and not seg:
                        continue
                    exp = min(cands, key=lambda x: abs(x - tgt))
                out.append(Check("주석 합계검증", f"주석{note_no} 표 '{h}' 열 {label}(세로)", exp, tgt, exp == tgt, cells[ci][0]))
            if label != "소계":
                prev_total, block = cells, []
            seg = []
        else:
            seg.append((label, cells))
            block.append(cells)

    # 가로: 합계 열 = 직전 합계 열 다음부터의 숫자 열 합 / 기말 열 = 기초부터 롤포워드(감소 열 차감 허용)
    checks = []
    prev = 0
    for ci in num_cols:
        if header.get(ci, "") in TOTAL_LABELS:
            checks.append(("가로합", ci, [c for c in num_cols if prev < c < ci]))
            prev = ci
    open_c = next((c for c in num_cols if "기초" in header.get(c, "")), None)
    close_c = next((c for c in num_cols if "기말" in header.get(c, "")), None)
    if open_c is not None and close_c is not None and open_c < close_c:
        checks.append(("롤포워드(기초+증감=기말)", close_c, [c for c in num_cols if open_c <= c < close_c]))
    for kind, tc, lefts in checks:
        if not lefts:
            continue
        for label, cells in rows:
            tgt = val(cells, tc)
            vs = [(ci, val(cells, ci)) for ci in lefts if val(cells, ci) is not None]
            if tgt is None or not vs:
                continue
            if kind == "가로합":
                exp = sum(v for _, v in vs)
            else:
                exp = sum(-abs(v) if _is_decrease(header.get(ci, "")) else v for ci, v in vs)
            out.append(Check("주석 합계검증", f"주석{note_no} 표 '{label or '행'}' {kind}", exp, tgt, exp == tgt, cells[tc][0]))
    return out


def check_note_refs(fs_rows_all, note_items):
    out = []
    amounts = {}
    for kind, no, el, _, line in note_items:
        if kind == "table":
            for c in el.iter():
                if c.tag in ("TD", "TE"):
                    p = parse_amount(norm_text(c))
                    if p and p[0]:
                        amounts.setdefault(no, set()).add(abs(p[0]))
        elif line:
            for tok in re.findall(r"\d{1,3}(?:,\d{3})+", line):
                amounts.setdefault(no, set()).add(int(tok.replace(",", "")))
    for title, rows in fs_rows_all:
        periods = _periods(rows)
        for r in rows:
            m = re.search(r"주석\s*([\d,\s]+)", r["label"])
            if not m:
                continue
            refs = [int(x) for x in re.findall(r"\d+", m.group(1))]
            for pname, cols in periods:
                v = _pv(r, cols)
                if not v:
                    continue
                hit = [n for n in refs if abs(v) in amounts.get(n, set())]
                out.append(Check("주석 교차검증", f"{title} {r['label']} ({pname}) 금액을 주석 {','.join(map(str, refs))}에서 찾기",
                                 abs(v), abs(v) if hit else None, True if hit else None, r["lab"],
                                 note=f"주석{hit[0]}에서 찾음" if hit else "같은 금액을 찾지 못함(특수관계자·담보 주석처럼 금액이 원래 다른 주석이면 정상일 수 있음)"))
    return out


SUMMARY_CODES = (("TOT_ASSETS", "11500000010000", "자산총계"), ("TOT_DEBTS", "11800000010000", "부채총계"),
                 ("TOT_SALES", "12100000010000", "매출액"))


def summary_expected(root):
    """DART 편집기 형식검사와 같은 방식으로 SUMMARY 값(백만원)을 계산한다(편집기 형식검사 결과와 대조해 맞춤).

    감사보고서(00760)·연결감사보고서(00761)만. 계정코드 행의 당기 합계 칸(ADELIM=2) 금액을
    단위(TU AUNIT=WON, 1=원→÷1,000,000, 2=천원→÷1,000, 그 밖=÷1)로 나눠 십만 자리에서 반올림.
    → {SUMMARY 코드: (값, 대상 TE, 과목명)}
    """
    doc = root.find(".//DOCUMENT-NAME")
    if doc is None or doc.get("ACODE") not in ("00760", "00761"):
        return {}
    won = next((t.get("AUNITVALUE") for t in root.iter("TU") if t.get("AUNIT") == "WON"), None)
    unit = {"1": 1_000_000, "2": 1_000}.get(won, 1)
    cells = {}
    for te in root.iter("TE"):
        if te.get("ADELIM") == "2" and te.get("ACODE") and te.get("ACODE") not in cells:
            cells[te.get("ACODE")] = te
    out = {}
    for key, code, name in SUMMARY_CODES:
        te = cells.get(code)
        p = parse_amount(norm_text(te)) if te is not None else None
        if p is not None:
            out[key] = (int(p[0] / unit + 0.5), te, name)   # C의 (int) 변환처럼 0 쪽으로 버림
    return out


def check_summary(root):
    out = []
    ex = {e.get("ACODE"): (e.text or "").strip() for e in root.iter("EXTRACTION")}
    for key, (exp, te, name) in summary_expected(root).items():
        if not re.fullmatch(r"-?\d+", ex.get(key, "")):
            continue
        out.append(Check("요약정보 대사", f"SUMMARY {key}(백만원) = {name}(당기, 십만 자리 반올림)", exp, int(ex[key]),
                         exp == int(ex[key]), te))
    return out


def check_xsd(contents_raw):
    xsd_path = next((p for p in XSD_CANDIDATES if os.path.exists(p)), None)
    if not xsd_path:
        return [Check("DART 스키마", "Dart4.xsd 없음 → 미실행(통과 아님. 편집기가 설치된 PC에서 데스크톱판이 검사)", ok=SKIP,
                      note="스키마 검사를 하지 않았음. 통과가 아님")]
    from lxml import etree
    xsd = etree.XMLSchema(etree.parse(xsd_path))
    ok = xsd.validate(etree.fromstring(contents_raw))
    errs = [f"{e.line}행: {e.message}" for e in xsd.error_log][:20]
    return [Check("DART 스키마", f"contents.xml ↔ {os.path.basename(xsd_path)}", "오류 0", f"오류 {len(xsd.error_log)}", ok,
                  note="; ".join(errs))]


def run_checks(root, contents_raw):
    groups = {g.get("ACLASS", "")[:3]: g for g in fs_groups(root)}
    bs = statement_rows(groups["PBS"]) if "PBS" in groups else []
    is_ = statement_rows(groups["PIS"]) if "PIS" in groups else (statement_rows(groups["PCI"]) if "PCI" in groups else [])
    ce = statement_rows(groups["PEF"]) if "PEF" in groups else []
    cf = statement_rows(groups["PCF"]) if "PCF" in groups else []
    out = []
    titles = {"PBS": "재무상태표", "PIS": "손익계산서", "PCI": "손익계산서", "PCF": "현금흐름표", "PEF": "자본변동표"}
    for k, g in groups.items():
        out += check_formula(titles.get(k, k), g.get("ACLASS", ""), statement_rows(g))
    out += check_statement_footing("재무상태표", bs)
    bs_res, bs_totals = check_bs(bs)
    out += bs_res
    out += check_statement_footing("손익계산서", is_)
    out += check_is_subtotals(is_)
    out += check_statement_footing("현금흐름표", cf)
    cf_res, cf_end = check_cf(cf)
    out += cf_res
    ce_res, ce_end = check_ce(ce)
    out += ce_res
    out += check_cross(bs_totals, bs, cf_end, ce_end, is_, cf, ce)
    out += check_summary(root)
    sec = notes_section(root)
    note_items = walk_notes(sec) if sec is not None else []
    for kind, no, el, _, _ in note_items:
        if kind == "table":
            out += check_note_table(no, el)
    out += check_note_refs([("재무상태표", bs), ("손익계산서", is_), ("현금흐름표", cf)], note_items)
    out += check_xsd(contents_raw)
    return out


STATUS = {True: "일치", False: "불일치", None: "확인필요", SKIP: "미실행"}


def summarize(checks):
    """→ [(구분, 일치, 불일치, 확인필요, 미실행)]"""
    from collections import Counter
    c = Counter((k.category, k.ok) for k in checks)
    cats = sorted({k.category for k in checks}, key=[k.category for k in checks].index)
    return [(cat, c[(cat, True)], c[(cat, False)], c[(cat, None)], c[(cat, SKIP)]) for cat in cats]


if __name__ == "__main__":
    root, _, _, raw = load_dsd(sys.argv[1])
    res = run_checks(root, raw)
    for cat, ok, ng, chk, skip in summarize(res):
        print(f"{cat}: 일치 {ok} / 불일치 {ng} / 확인필요 {chk} / 미실행 {skip}")
    for k in res:
        if k.ok is not True:
            mark = {False: "✗", None: "?", SKIP: "-"}[k.ok]
            print(f"  {mark} [{k.category}] {k.item}: 기대 {k.expected} / 실제 {k.actual} {k.note}")
