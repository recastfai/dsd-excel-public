"""GUI 목업용 데이터 만들기: 전기 DSD + 가상의 ERP 계정잔액 → 단계별 화면 데이터(mock_data.js).

사용: python ui/build_mock.py <전기.dsd> <출력 폴더>
ERP 잔액은 시험용으로 지어낸 값이다(전기 당기 금액에 계정별 증감률을 곱함). 실제 연결 엔진이 생기면 이 파일은 없앤다.
"""
import hashlib
import json
import os
import random
import re
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

import dartcode  # noqa: E402
from mock_notes import build_notes  # noqa: E402
from checks import row_acode  # noqa: E402
from dsdcore import fs_groups, load_dsd, statement_rows  # noqa: E402

TITLES = {"PBS": ("BS", "재무상태표"), "PIS": ("IS", "손익계산서"), "PCF": ("CF", "현금흐름표"), "PEF": ("CE", "자본변동표")}
# 흔한 ERP 계정 쪼개기(공시 과목 1개 = ERP 계정 여러 개)
SPLITS = {
    "현금및현금성자산": [("101", "현금"), ("103", "보통예금"), ("102", "당좌예금")],
    "매출채권": [("108", "외상매출금"), ("110", "받을어음")],
    "재고자산": [("146", "상품"), ("150", "제품")],
    "급여": [("801", "급여"), ("803", "상여금")],
    "미지급금": [("253", "미지급금"), ("253-1", "미지급금(카드)")],
}


def clean(label):
    s = re.sub(r"\s+", "", label)
    s = re.sub(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|^\(\d+\)|^\d+\.", "", s)
    return re.sub(r"\(주석[\d,\s]*\)$", "", s)


def tree(rows):
    """행마다 직계 자식 인덱스(바로 아래 더 깊은 행들 중 가장 얕은 계층). 합계검증과 같은 기준."""
    kids = {}
    for i, r in enumerate(rows):
        sub = []
        for j in range(i + 1, len(rows)):
            if rows[j]["level"] <= r["level"]:
                break
            sub.append(j)
        lv = min((rows[j]["level"] for j in sub), default=None)
        kids[i] = [j for j in sub if rows[j]["level"] == lv]
    return kids


def period_of(root):
    """작년 DSD의 (당기 사업연도, 당기 기수, 종료 월.일).
    표지의 TU PERIODTO 값을 먼저 쓰고, 없으면 재무제표 머리 '제 N 기 YYYY년 MM월 DD일 현재'에서 읽는다."""
    ki = None
    for el in root.iter():
        if el.tag in ("TD", "TH", "TE", "TU"):
            t = "".join(el.itertext())
            m = re.search(r"제\s*(\d+)\s*(?:\(당\)\s*)?기\s*(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일", t)
            if m:
                return int(m.group(2)), int(m.group(1)), f"{int(m.group(3)):02d}.{int(m.group(4)):02d}"
            m = ki or re.search(r"제\s*(\d+)\s*\(당\)", t)
            ki = ki or m
    to = next((tu.get("AUNITVALUE") for tu in root.iter("TU") if tu.get("AUNIT") in ("PERIODTO", "PERIODTO2") and tu.get("AUNITVALUE")), "")
    if len(to) == 8 and ki:
        return int(to[:4]), int(ki.group(1)), f"{to[4:6]}.{to[6:8]}"
    raise SystemExit("작년 DSD에서 당기 기수와 종료일('제 N 기 YYYY년 MM월 DD일' 또는 표지 PERIODTO)을 찾지 못했습니다")


def recompute(out, kids, tbl):
    for i in reversed(range(len(out))):
        if kids[i] and any(out[k]["cur"] is not None or out[k]["prev"] is not None for k in kids[i]):
            out[i]["cur"] = sum(out[k]["cur"] or 0 for k in kids[i]) + out[i].get("extra", 0)
    if tbl:  # 편집기 공식으로 파생 과목(매출총이익·영업이익·총계…) 계산. 'A = B' 같은 대사식은 빼고
        by = coded(out, tbl)
        val = lambda c: by[c][1] * (by[c][0]["cur"] or 0) if c in by else 0
        first = {}  # 같은 과목 공식이 여럿이면 쓸 수 있는 첫 공식만(매출총이익 - 판관비 ↔ 매출액 - 판관비)
        for lhs, rhs in tbl.formulas:
            if len(rhs) > 1 and lhs in by and lhs not in first and any(c in by for _, c in rhs):
                first[lhs] = rhs
        for _ in range(3):
            for lhs, rhs in first.items():
                if not kids[out.index(by[lhs][0])]:
                    row, sign = by[lhs]
                    row["cur"] = sign * sum(s * val(c) for s, c in rhs)


def coded(out, tbl):
    """계정코드 → (행, 부호). 영업손실 같은 절대음수 과목은 짝 코드(영업이익)에 부호 -1로 건다."""
    by = {}
    for r in out:
        a = tbl.by_code.get(r["code"]) if r["code"] else None
        if a and a.abs_neg and a.ref:
            by[a.ref] = (r, -1)
        elif r["code"]:
            by.setdefault(r["code"], (r, 1))
    return by


def derived(out, tbl):
    """공식 왼쪽(매출총이익·영업손익·순손익 등) 행 id — ERP 계정이 붙지 않는 과목."""
    if not tbl:
        return set()
    by = coded(out, tbl)
    return {by[lhs][0]["id"] for lhs, rhs in tbl.formulas if len(rhs) > 1 and lhs in by and any(c in by for _, c in rhs)}


def fill(out, kids, tbl, erp, key, field="amount"):
    """연결된 ERP 잔액 합 → 과목 당기 금액, 상위 합계·파생 과목 재계산."""
    for r in out:
        r["cur"] = None
    for e in erp:
        if e["stmt"] == key and e["row"]:
            r = next(x for x in out if x["id"] == e["row"])
            r["cur"] = (r["cur"] or 0) + e[field]
    recompute(out, kids, tbl)


# 감사 수정분개를 반영한 ERP(수정 후)를 다시 넣는 장면용: (재무제표, 과목, 증감) 묶음. 한 묶음은 차대가 맞는다
ADJUSTMENTS = [
    ("미지급비용 계상 누락", [("BS", "미지급비용", 5_000_000), ("IS", "이자비용", 5_000_000), ("BS", "RE", -5_000_000)]),
    ("선급비용 기간 경과분", [("BS", "선급비용", -2_000_000), ("IS", "보험료", 2_000_000), ("BS", "RE", -2_000_000)]),
]


def main(src, out_dir):
    random.seed(7)
    root, *_ = load_dsd(src)
    stmts, erp, changes, built = [], [], [], []
    erp_no = 500
    for g in fs_groups(root):
        pre = g.get("ACLASS", "")[:3]
        if pre not in ("PBS", "PIS"):
            continue
        key, title = TITLES[pre]
        tbl = dartcode.table_for(g.get("ACLASS"))
        rows = statement_rows(g)
        n = max(d for r in rows for d in r["vals"])
        half = n // 2
        out = []
        for i, r in enumerate(rows):
            cur = next((r["vals"].get(d) for d in range(half, 0, -1) if r["vals"].get(d) is not None), None)
            prev = next((r["vals"].get(d) for d in range(n, half, -1) if r["vals"].get(d) is not None), None)
            code = row_acode(r)
            std = tbl.by_code.get(code) if tbl else None
            out.append(dict(id=f"{key}{i}", label=r["label"], level=r["level"], code=code,
                            std=std.name if std else None, attr=std.attr if std else "",
                            old_cur=cur, old_prev=prev, prev=cur, cur=None, nodel=r["tr"].get("ADELETE") == "N"))
        kids = tree(out)
        skip = derived(out, tbl)
        leaves = [i for i, r in enumerate(out) if not kids[i] and r["old_cur"] is not None and r["id"] not in skip]
        # ERP 잔액 지어내기 + 연결 상태
        for i in leaves:
            r = out[i]
            base = r["old_cur"] or 0
            if base == 0 and r["old_prev"] in (0, None):
                continue  # 양기 0 → 삭제 후보로 남김
            new = int(round(base * random.uniform(0.9, 1.12), -3)) if base else 0
            parts = SPLITS.get(clean(r["label"]), [(str(erp_no), clean(r["label"]))])
            erp_no += 1
            amounts = [new] if len(parts) == 1 else [int(new * w) for w in (0.7, 0.2)] + [0]
            if len(parts) > 1:
                amounts[-1] = new - sum(amounts[:-1])
            for (c, nm), a in zip(parts, amounts):
                status = "learned" if random.random() < 0.8 else "name"
                erp.append(dict(code=c, name=nm, amount=a, stmt=key, row=r["id"], status=status,
                                reason="작년 연결 재사용" if status == "learned" else f"이름 일치: {clean(r['label'])}"))
        # 새 계정 1개(표준계정으로 행 추가) + 미연결 1개
        if key == "IS":
            erp.append(dict(code="932", name="외화환산손실", amount=3_870_000, stmt=key, row=None, status="new",
                            reason="공시 과목 없음 → 표준계정 '외화환산손실' 행 추가 제안",
                            target=dict(std="외화환산손실", code="12617400010000", under=next(
                                (r["id"] for r in out if clean(r["label"]) == "영업외비용"), None))))
        if key == "BS":
            cands = [r for r in out if clean(r["label"]) in ("단기대여금", "미수금", "선급금")]
            erp.append(dict(code="134", name="가지급금", amount=12_500_000, stmt=key, row=None, status="unmapped",
                            reason=f"후보 {len(cands)}개: " + " · ".join(clean(r["label"]) for r in cands),
                            cands=[r["id"] for r in cands]))
        for e in erp:  # ERP 새 계정 → 추가할 행의 상위 과목 합계에 넣는다
            if e["stmt"] == key and e["status"] == "new" and e["target"]["under"]:
                r = next(x for x in out if x["id"] == e["target"]["under"])
                r["extra"] = r.get("extra", 0) + e["amount"]
        fill(out, kids, tbl, erp, key)
        if key == "BS":  # 지어낸 잔액이라 차대가 안 맞는다 → 미처분이익잉여금으로 맞춘다. 미연결 계정(가지급금)까지 넣어야 맞도록
            tot = {clean(r["label"]): r["cur"] or 0 for r in out}
            unm = sum(e["amount"] for e in erp if e["stmt"] == key and e["status"] == "unmapped")
            diff = tot.get("자산총계", 0) + unm - tot.get("부채및자본총계", 0)
            re_row = next((r for r in out if "미처분이익잉여금" in clean(r["label"]) or "미처리결손금" in clean(r["label"])), None)
            re_erp = next((e for e in erp if re_row and e["row"] == re_row["id"]), None)
            if re_erp and diff:
                re_erp["amount"] += diff
                fill(out, kids, tbl, erp, key)
        built.append((out, kids, tbl, key))
        for i, r in enumerate(out):
            if r["old_cur"] is None and r["old_prev"] is None:
                continue
            if (r["cur"] or 0) == 0 and (r["prev"] or 0) == 0 and not kids[i] and not r["nodel"]:
                changes.append(dict(type="delete", row=r["id"], stmt=key, label=r["label"], why="당기·전기 모두 0"))
            elif r["cur"] is not None and r["prev"] and abs(r["cur"] - r["prev"]) >= max(abs(r["prev"]) * 0.15, 10_000_000):
                changes.append(dict(type="value", row=r["id"], stmt=key, label=r["label"], before=r["prev"], after=r["cur"],
                                    why=f"전기 대비 {100 * (r['cur'] - r['prev']) / abs(r['prev']):+.0f}%"))
        stmts.append(dict(key=key, title=title, rows=out))
    for e in erp:
        if e["status"] == "new":
            changes.append(dict(type="add", stmt=e["stmt"], label=e["target"]["std"], code=e["target"]["code"],
                                under=e["target"]["under"], after=e["amount"], why="ERP 새 계정 '" + e["name"] + "'"))
    # 수정 후 ERP: 수정분개만큼 ERP 잔액을 바꾼 판(amount_adj)으로 다시 계산 → 과목별 cur_adj
    for e in erp:
        e["amount_adj"] = e["amount"]
    adjust = []
    for why, legs in ADJUSTMENTS:
        hits = []
        for st, lab, d in legs:
            rows = next(b[0] for b in built if b[3] == st)
            is_re = lambda x: "미처분이익잉여금" in clean(x["label"]) or "미처리결손금" in clean(x["label"])
            r = next((x for x in rows if (is_re(x) if lab == "RE" else clean(x["label"]) == lab)), None)
            e = next((e for e in erp if r and e["row"] == r["id"]), None)
            hits.append((e, d, r))
        if all(h[0] for h in hits):
            for e, d, r in hits:
                e["amount_adj"] += d
            adjust.append(dict(why=why, legs=[dict(erp=f"{e['code']} {e['name']}", row=r["id"], label=clean(r["label"]), delta=d) for e, d, r in hits]))
    for out, kids, tbl, key in built:
        first = {r["id"]: r["cur"] for r in out}
        fill(out, kids, tbl, erp, key, "amount_adj")
        for r in out:
            r["cur_adj"] = r["cur"]
            r["cur"] = first[r["id"]]
    fy, ki, mmdd = period_of(root)
    end = lambda y: f"{y}.{mmdd}"
    periods = dict(old=[f"제 {ki} (당) 기 {end(fy)}", f"제 {ki - 1} (전) 기 {end(fy - 1)}"],
                   new=[f"제 {ki + 1} (당) 기 {end(fy + 1)}", f"제 {ki} (전) 기 {end(fy)}"])
    notes = build_notes(root, stmts, fy, ki)
    cn, dn = root.find(".//COMPANY-NAME"), root.find(".//DOCUMENT-NAME")
    company = (cn.text or "").strip() if cn is not None else ""
    form = ((dn.text or "").strip() + (f"({dn.get('ACODE')})" if dn.get("ACODE") else "")) if dn is not None else ""
    data = dict(
        company=company, form=form, periods=periods,
        source_id=hashlib.sha256(open(src, "rb").read()).hexdigest()[:16],   # 화면 저장 범위(회사·원본별)
        inputs=dict(dsd=os.path.basename(src), erp=f"ERP_재무제표_{fy + 1}.xlsx", erp_rows=len(erp)),
        statements=stmts, erp=erp, changes=changes, adjust=adjust,
        notes=notes,
        not_from_erp=["현금흐름표·자본변동표: 작년 DSD에서 이월한 뒤 직접 입력",
                      "주석: 재무제표 과목과 같은 칸은 자동으로 채우고, 나머지 칸과 문장은 5단계 주석에서 표시"],
    )
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "mock_data.js")
    with open(path, "w", encoding="utf-8") as f:
        f.write("window.MOCK = " + json.dumps(data, ensure_ascii=False) + ";\n")
    print(path, f"ERP {len(erp)}개 · 변경 {len(changes)}건 · 주석 {len(notes)}개")


if __name__ == "__main__":
    main(*sys.argv[1:3])
