"""목업 주석 단계 데이터: 작년 DSD 주석을 올해 것으로 이월하면서 칸마다 출처를 붙인다.

칸 종류(k)
  head   머리글(기수·연도만 1년 올림)
  same   그대로 두는 글자·빈칸
  prev   올해 전기 = 작년 당기 금액
  roll   기초 = 작년 기말
  erp    재무제표(ERP 연결 결과) 과목에서 가져옴. ref = [[행 id, 부호], ...]
  sum    표 안 합계. refs = [[행, 칸], ...]
  input  회사가 입력할 칸
  keep   당기 열의 글자(보험회사명 등). 작년 것을 남겨 두고 확인
  stale  당기·전기 구분이 없는 표의 금액. 작년 값이 남아 있어 확인 필요
"""
import itertools
import re

from dsdcore import norm_text, notes_section, parse_amount, walk_notes

ROMAN = "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ"
TOTAL = re.compile(r"^(합계|총계|계|소계)$")
CONTRA = re.compile(r"누계액|충당금|국고보조금")


def squash(s):
    return re.sub(r"\s+", "", s or "")


def key(label):
    s = squash(label)
    s = re.sub(rf"^[{ROMAN}]+\.|^\(\d+\)|^\d+\.", "", s)
    return re.sub(r"\((주석?[\d,]*)\)", "", s)


def amount(t):
    t = (t or "").strip()
    if not t or not (re.search(r"\d", t) or t == "-"):
        return None
    p = parse_amount(t)
    return p[0] if p else None


DATE_RE = r"(\d{4})(년\s*\d{1,2}월\s*\d{1,2}일|\.\s*\d{1,2}\.\s*\d{1,2})"


def shift(text, fy, ki):
    """기수만 1 올린다. 날짜는 자동으로 바꾸지 않는다(보고기간 종료일·차입일·만기일 등 뜻이 제각각).

    → (문장, 날짜 아닌 연도 있음, 금액 있음, 날짜 있음). 날짜가 있으면 화면 할 일 '날짜 확인'에 올린다.
    """
    t = text
    date = any(fy - 1 <= int(m.group(1)) <= fy + 1 for m in re.finditer(DATE_RE, t))
    t = re.sub(r"제\s*(\d+)\s*(\((?:당|전)\)\s*)?기",
               lambda m: m.group(0).replace(m.group(1), str(int(m.group(1)) + 1), 1) if ki - 1 <= int(m.group(1)) <= ki else m.group(0), t)
    bare = any(fy - 1 <= int(y) <= fy + 1 for y in re.findall(r"(?<!\d)(\d{4})년(?!\s*\d{1,2}월)", t))
    money = bool(re.search(r"\d{1,3}(,\d{3})+", t))
    return t, bare, money, date


def grid(table):
    """TR/TD를 칸 목록으로. lc = 논리 열 번호(ROWSPAN·COLSPAN 반영). occ[(행, 논리열)] = (행, 칸 번호)."""
    rows, occ = [], {}
    for ri, tr in enumerate(table.iter("TR")):
        cells, c = [], 0
        for el in tr:
            if el.tag not in ("TD", "TH", "TE", "TU"):
                continue
            while (ri, c) in occ:
                c += 1
            rs, cs = int(el.get("ROWSPAN", 1)), int(el.get("COLSPAN", 1))
            for dr in range(rs):
                for dc in range(cs):
                    occ[(ri + dr, c + dc)] = (ri, len(cells))
            cells.append(dict(t=norm_text(el).replace("\n", " "), th=el.tag == "TH", rs=rs, cs=cs, lc=c,
                              al=(el.get("ALIGN") or "").lower()))
            c += cs
        rows.append(cells)
    return rows, occ


def period(lab):
    if re.search(r"당기|\(당\)", lab):
        return "cur"
    if re.search(r"전기|\(전\)", lab):
        return "prev"
    return None


def pnorm(lab):
    return re.sub(r"제\d+|\((?:당|전)\)|(?:당|전)기말?|기$", "", lab)


class FS:
    """재무제표 과목 찾기: 이름 → (행 id, 바로 아래 차감 계정 id들)."""
    def __init__(self, statements):
        self.idx = {}
        for st in statements:
            rows = st["rows"]
            for i, r in enumerate(rows):
                contras = []
                for x in rows[i + 1:]:
                    if "부속" in (x["attr"] or "") or (x["code"] or "").endswith("901") or CONTRA.search(x["label"]):
                        contras.append(x["id"])
                    else:
                        break
                self.idx.setdefault(key(r["label"]), []).append((r["id"], contras))

    def ref(self, label, role="gross"):
        hit = self.idx.get(key(label))
        if not hit or len(hit) != 1 or not key(label):
            return None
        rid, contras = hit[0]
        if role == "net":
            return [[rid, 1]] + [[c, 1] for c in contras]
        if role == "contra":
            return [[c, -1] for c in contras] or None
        if role == "cost":  # 취득원가: 재무제표에 차감 계정이 따로 있을 때만 그 과목 금액이 취득원가
            return [[rid, 1]] if contras else None
        return [[rid, 1]]


def col_role(lab):
    if "기초" in lab:
        return "open"
    if "기말" in lab or "장부" in lab:
        return "close"
    if "취득원가" in lab:
        return "cost"
    if "상각누계" in lab:
        return "contra"
    return None


AMOUNT_COL = re.compile(r"금액|장부|잔액|판매비와관리비")


def one_text(cells):
    """글자 칸이 하나뿐인 행만 과목명으로 본다(유형자산·본사부지처럼 두 개면 무엇의 금액인지 모름)."""
    return sum(1 for c in cells if c["t"].strip() and amount(c["t"]) is None) == 1


def row_label(cells):
    return next((c["t"] for c in cells if c["t"].strip() and amount(c["t"]) is None), "")


def flow_signs(rows, h, occ, open_c, close_c, mids):
    """작년 표에서 기초 + Σ부호×증감 = 기말이 가장 많이 맞는 부호 조합."""
    def val(ri, lc):
        o = occ.get((ri, lc))
        return amount(rows[o[0]][o[1]]["t"]) if o and o[0] == ri else None
    best, best_n = [1] * len(mids), -1
    for signs in itertools.product((1, -1), repeat=len(mids)):
        n = 0
        for ri in range(h, len(rows)):
            a, b = val(ri, open_c), val(ri, close_c)
            if a is None or b is None:
                continue
            if abs(a + sum(s * (val(ri, m) or 0) for s, m in zip(signs, mids)) - b) < 1:
                n += 1
        if n > best_n:
            best, best_n = list(signs), n
    return best


def header_count(rows):
    h = 0
    for cells in rows:
        if any(amount(c["t"]) is not None for c in cells):
            break
        h += 1
    return 1 if h >= len(rows) else h


def build_table(table, fs, fy, ki, as_cur_flow=False):
    """작년 표 → 올해 표(칸마다 k). as_cur_flow: <당기>/<전기>로 나뉜 표의 당기 표."""
    rows, occ = grid(table)
    h = header_count(rows)
    ncol = max((c["lc"] + c["cs"] for cells in rows for c in cells), default=0)
    labels = []
    for lc in range(ncol):
        seen, parts = set(), []
        for ri in range(h):
            o = occ.get((ri, lc))
            if o and o not in seen:
                seen.add(o)
                parts.append(squash(rows[o[0]][o[1]]["t"]))
        labels.append("".join(parts))
    per = [period(l) for l in labels]
    # 당기 열 → 짝 전기 열
    pair, used = {}, set()
    for c, p in enumerate(per):
        if p == "cur":
            pc = next((d for d, q in enumerate(per) if q == "prev" and d not in used and pnorm(labels[d]) == pnorm(labels[c])), None)
            if pc is not None:
                pair[pc] = c
                used.add(pc)
    has_period = any(per)
    roles = [col_role(l) for l in labels]
    flow = not has_period and "open" in roles and "close" in roles
    curflow = as_cur_flow or flow

    def old_at(ri, lc):
        o = occ.get((ri, lc))
        return rows[o[0]][o[1]]["t"] if o else ""

    out = []
    last_tot = h
    body = list(range(h, len(rows)))
    for ri, cells in enumerate(rows):
        lab = row_label(cells)
        new = []
        for ci, c in enumerate(cells):
            t, cell = c["t"], dict(t=c["t"], th=c["th"], rs=c["rs"], cs=c["cs"], lc=c["lc"], al=c["al"], k="same")
            new.append(cell)
            if ri < h or amount(t) is None:
                cell["t"], _, _, dt = shift(t, fy, ki)
                if dt:
                    cell["d"] = True
                if ri < h:
                    cell["k"] = "head"
                elif has_period and per[c["lc"]] == "cur" and t.strip():
                    cell["k"] = "keep"
                continue
            lc = c["lc"]
            if has_period:
                if per[lc] == "prev":
                    src = pair.get(lc)
                    cell.update(k="prev", t=old_at(ri, src) if src is not None else "")
                    continue
                if per[lc] != "cur":
                    continue
                if TOTAL.match(key(lab)):
                    cell.update(k="sum", refs=[[r2, occ[(r2, lc)][1]] for r2 in range(last_tot, ri)
                                                if occ.get((r2, lc), (None,))[0] == r2 and amount(rows[r2][occ[(r2, lc)][1]]["t"]) is not None])
                    continue
                if re.match(rf"^[{ROMAN}]", squash(lab)):
                    nxt = [r2 for r2 in range(ri + 1, len(rows)) if not re.match(rf"^[{ROMAN}]", squash(row_label(rows[r2])))]
                    stop = next((r2 for r2 in range(ri + 1, len(rows)) if re.match(rf"^[{ROMAN}]", squash(row_label(rows[r2])))), len(rows))
                    det = [r2 for r2 in nxt if r2 < stop]
                    if det:
                        refs = []
                        for r2 in det:
                            for ci2, c2 in enumerate(rows[r2]):
                                if per[c2["lc"]] == "cur" and amount(c2["t"]) is not None:
                                    refs.append([r2, ci2])
                        cell.update(k="sum", refs=refs)
                        continue
                if re.search(r"기초|전기이월", key(lab)):
                    last = rows[body[-1]]
                    v = next((amount(x["t"]) for x in last if per[x["lc"]] == "cur" and amount(x["t"]) is not None), None)
                    cell.update(k="roll", v=v)
                    continue
                if "합계" in pnorm(labels[lc]) and len([d for d, q in enumerate(per) if q == "cur"]) > 1:
                    refs = [[ri, ci2] for ci2, c2 in enumerate(cells) if per[c2["lc"]] == "cur" and c2["lc"] != lc and amount(c2["t"]) is not None]
                    cell.update(k="sum", refs=refs)
                    continue
                ref = fs.ref(lab) if one_text(cells) and AMOUNT_COL.search(pnorm(labels[lc]) or "금액") else None
                cell.update(k="erp", ref=ref) if ref else cell.update(k="input", v=None)
                continue
            # 당기·전기 열이 없는 표
            if TOTAL.match(key(lab)) and (curflow or roles[lc]):
                cell.update(k="sum", refs=[[r2, occ[(r2, lc)][1]] for r2 in range(last_tot, ri)
                                            if occ.get((r2, lc), (None,))[0] == r2 and amount(rows[r2][occ[(r2, lc)][1]]["t"]) is not None])
                continue
            if curflow:
                role = roles[lc]
                if role == "open":
                    close = next((d for d, r in enumerate(roles) if r == "close"), None)
                    cell.update(k="roll", v=amount(old_at(ri, close)) if close is not None else None)
                elif role in ("close", "cost", "contra"):
                    ref = fs.ref(lab, "net" if role == "close" else role)
                    cell.update(k="erp", ref=ref) if ref else cell.update(k="input", v=None)
                else:
                    cell.update(k="input", v=None)
                continue
            if ("합계" in labels[lc] or roles[lc] == "close") and one_text(cells):
                ref = fs.ref(lab)
                if ref:
                    cell.update(k="erp", ref=ref)
                    continue
            cell["k"] = "stale"
        if TOTAL.match(key(lab)):
            last_tot = ri + 1
        out.append(new)
    meta = dict(rows=out)
    if curflow and "open" in roles and "close" in roles:
        o, cl = roles.index("open"), roles.index("close")
        mids = [d for d in range(ncol) if d not in (o, cl) and roles[d] is None and any(
            amount(old_at(ri, d)) is not None for ri in body)]
        meta["flow"] = dict(open=o, close=cl, mids=[[m, s] for m, s in zip(mids, flow_signs(rows, h, occ, o, cl, mids))])
    return meta


def prev_copy(table, fy, ki):
    """<전기> 표 자리에 들어갈 표 = 작년 <당기> 표 그대로(금액은 전기 표시)."""
    rows, _ = grid(table)
    h = header_count(rows)
    out = []
    for ri, cells in enumerate(rows):
        out.append([dict(t=shift(c["t"], fy, ki)[0] if amount(c["t"]) is None else c["t"], th=c["th"], rs=c["rs"], cs=c["cs"],
                         lc=c["lc"], al=c["al"], k="head" if ri < h else "prev" if amount(c["t"]) is not None else "same")
                    for c in cells])
    return dict(rows=out)


def build_notes(root, statements, fy, ki):
    sec = notes_section(root)
    if sec is None:
        return []
    fs = FS(statements)
    notes, cur = [], None
    items = walk_notes(sec)
    tables = [(i, it) for i, it in enumerate(items) if it[0] == "table"]
    caption = {}
    last_line = ""
    for i, (kind, no, el, _, line) in enumerate(items):
        if kind == "table":
            caption[i] = last_line
        elif line:
            last_line = line
    for i, (kind, no, el, _, line) in enumerate(items):
        if cur is None or (kind == "head" and no != cur["no"]):
            cur = dict(no=no or 0, title="주석 머리말" if not no else "", items=[])
            notes.append(cur)
        if kind == "head":
            cur["title"] = re.sub(r"^\d+\.\s*", "", line)
            continue
        if kind == "line":
            t, bare, money, date = shift(line, fy, ki)
            cur["items"].append(dict(type="p", t=t, old=line if t != line else None, bare=bare, money=money, date=date))
            continue
        cap = squash(caption.get(i, ""))
        nxt = next(((j, it) for j, it in tables if j > i and it[1] == no), None)
        if "<당기>" in cap and nxt and "<전기>" in squash(caption.get(nxt[0], "")):
            cur["items"].append(dict(type="table", **build_table(el, fs, fy, ki, as_cur_flow=True)))
            cur["pending_prev"] = (nxt[0], el)
            continue
        if cur.get("pending_prev") and cur["pending_prev"][0] == i:
            cur["items"].append(dict(type="table", **prev_copy(cur.pop("pending_prev")[1], fy, ki)))
            continue
        cur["items"].append(dict(type="table", **build_table(el, fs, fy, ki)))
    return notes
