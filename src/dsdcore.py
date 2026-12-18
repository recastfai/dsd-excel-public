"""DSD 공통: 읽기·텍스트 정규화·숫자 해석/서식·원본 바이트 색인."""
import hashlib
import re
import zipfile
from xml.etree import ElementTree as ET

NEG_MARKS = "△▲"
DASHES = ("-", "－", "—", "–")
FS_GROUP = re.compile(r"^P(BS|IS|EF|CF|CI)")  # 재무제표 TABLE-GROUP ACLASS 접두
NOTE_HEAD = re.compile(r"^(\d{1,2})\s*\.\s*(\S.*)$")
CELL_TAGS = ("TD", "TH", "TE", "TU")


# ---------- 읽기 ----------
MAX_UNZIP = 512 * 1024 * 1024   # 압축 푼 크기 상한(압축 폭탄 방지). 실제 감사보고서 DSD는 수 MB


def load_dsd(path):
    """(contents 루트, meta 루트, 원본 sha256, contents.xml 원본 바이트)"""
    raw = open(path, "rb").read()
    z = zipfile.ZipFile(path)
    total = sum(i.file_size for i in z.infolist())
    if total > MAX_UNZIP:
        raise ValueError(f"DSD 압축을 풀면 {total:,}바이트로 너무 큽니다(상한 {MAX_UNZIP:,}). 올바른 DSD인지 확인하세요.")
    contents_raw = z.read("contents.xml")
    meta = ET.fromstring(z.read("meta.xml")) if "meta.xml" in z.namelist() else None
    return ET.fromstring(contents_raw), meta, hashlib.sha256(raw).hexdigest(), contents_raw


def build_paths(root):
    """요소 → 루트부터의 자식 인덱스 경로('0/3/1'). 엑셀↔DSD 대응 키."""
    paths = {root: ""}
    stack = [root]
    while stack:
        el = stack.pop()
        for i, ch in enumerate(el):
            paths[ch] = f"{paths[el]}/{i}" if paths[el] else str(i)
            stack.append(ch)
    return paths


def notes_section(root):
    for s in root.iter("SECTION-2"):
        t = s.find("TITLE")
        if t is not None and re.sub(r"\s+", "", norm_text(t)) == "주석":
            return s
    return None


def fs_groups(root):
    return [g for g in root.iter("TABLE-GROUP") if FS_GROUP.match(g.get("ACLASS", ""))]


def walk_notes(sec):
    """주석 섹션을 순서대로: ('head'|'line', 주석번호, P요소, 줄번호, 줄) 또는 ('table', 주석번호, TABLE요소, None, None).

    주석 제목은 별도 태그가 없고 &cr; 줄 맨 앞 "N. 제목"으로만 나온다. 번호가 1~3 범위로 이어질 때만 제목으로 본다.
    """
    out, last = [], 0
    for el in sec:
        if el.tag == "P":
            text = norm_text(el)
            for i, line in enumerate(text.split("\n") if text else []):
                if not line:
                    continue
                m = NOTE_HEAD.match(line)
                if m and last < int(m.group(1)) <= last + 3:
                    last = int(m.group(1))
                    out.append(("head", last, el, i, line))
                else:
                    out.append(("line", last or None, el, i, line))
        elif el.tag == "TABLE":
            out.append(("table", last or None, el, None, None))
    return out


def statement_rows(group):
    """재무제표 FINANCE 표의 TE 행: dict(label, key, level, vals{ADELIM:값}, cells{ADELIM:요소}, tr)."""
    rows = []
    for t in group.findall("TABLE"):
        if t.get("ACLASS") != "FINANCE":
            continue
        for tr in t.iter("TR"):
            tes = tr.findall("TE")
            if not tes:
                continue
            lab = next((te for te in tes if te.get("ADELIM") == "0"), tes[0])
            vals, cells = {}, {}
            for te in tes:
                if te is lab:
                    continue
                d = int(te.get("ADELIM", "-1"))
                cells[d] = te
                p = parse_amount(norm_text(te))
                vals[d] = p[0] if p else None
            text = norm_text(lab)
            rows.append(dict(label=text, key=label_key(text), level=int(lab.get("ALEVEL", "0")),
                             vals=vals, cells=cells, lab=lab, tr=tr))
    return rows


# ---------- 텍스트·숫자 ----------
def norm_text(el):
    """원본 줄바꿈은 편집기 배치용이라 버리고, &cr;만 줄바꿈으로 쓴다."""
    s = "".join(el.itertext()).replace("\r", "").replace("\n", "")
    s = s.replace("&cr;", "\n")
    lines = [re.sub(r"[^\S\n]+", " ", ln).strip() for ln in s.split("\n")]
    return "\n".join(lines).strip("\n")


def label_key(s):
    return re.sub(r"\s+", "", s or "")


def parse_amount(s):
    """'1,234' '(1,234)' '△1,234' '-' → (값, 소수자릿수). 숫자가 아니면 None."""
    t = (s or "").replace(" ", "")
    if t in DASHES:
        return 0, 0
    neg = False
    if t[:1] in NEG_MARKS:
        neg, t = True, t[1:]
    if t.startswith("(") and t.endswith(")"):
        neg, t = True, t[1:-1]
    if t.startswith("-"):
        neg, t = True, t[1:]
    if not re.fullmatch(r"\d{1,3}(,\d{3})*(\.\d+)?|\d+(\.\d+)?", t):
        return None
    digits = t.replace(",", "")
    dec = len(digits.split(".")[1]) if "." in digits else 0
    v = float(digits) if dec else int(digits)
    return (-v if neg else v), dec


def format_amount(v, orig=""):
    """숫자를 원래 셀의 표기 방식(쉼표·음수 표기·자릿수·0='-')대로 문자열로."""
    o = (orig or "").replace(" ", "")
    p = parse_amount(o) if o else None
    if p is not None:
        dec = p[1]
    elif isinstance(v, float) and not v.is_integer():
        dec = len(repr(v).split(".")[1])
    else:
        dec = 0
    if v == 0 and (not o or o in DASHES or p is not None):
        return "-"
    comma = ("," in o) if p is not None else True
    s = f"{abs(v):,.{dec}f}" if comma else f"{abs(v):.{dec}f}"
    if v < 0:
        if o[:1] in NEG_MARKS:
            return o[0] + s
        if o.startswith("-") and len(o) > 1:
            return "-" + s
        return f"({s})"
    return s


def num_format(dec):
    frac = "." + "0" * dec if dec else ""
    return f'#,##0{frac};(#,##0{frac});"-"'


# ---------- 원본 바이트 색인 ----------
_TOKEN = re.compile(r"<!--.*?-->|<\?.*?\?>|<!\[CDATA\[.*?\]\]>|<![^>]*>|<[^>]+>", re.S)


class RawDoc:
    """contents.xml 원문을 그대로 두고 요소 경로 → 원문 위치를 색인한다.

    바뀐 글자만 원문에 끼워 넣어 나머지 바이트(CRLF·선언·들여쓰기)를 보존한다.
    """

    def __init__(self, raw):
        self.text = raw.decode("utf-8")
        self.nodes = {}  # path -> (start, inner_start, inner_end, end, tag)
        stack = []
        for m in _TOKEN.finditer(self.text):
            tok = m.group(0)
            if tok.startswith(("<!--", "<?", "<!")):
                continue
            if tok.startswith("</"):
                path, _, start, istart, tag = stack.pop()
                self.nodes[path] = (start, istart, m.start(), m.end(), tag)
                continue
            tag = re.match(r"<([^\s/>]+)", tok).group(1)
            if stack:
                parent = stack[-1]
                path = f"{parent[0]}/{parent[1]}" if parent[0] else str(parent[1])
                parent[1] += 1
            else:
                path = ""
            if tok.endswith("/>"):
                self.nodes[path] = (m.start(), m.end(), m.end(), m.end(), tag)
            else:
                stack.append([path, 0, m.start(), m.end(), tag])
        self.edits = []  # (start, end, replacement)

    def text_segments(self, path):
        _, s, e, _, _ = self.nodes[path]
        segs, pos = [], s
        for m in _TOKEN.finditer(self.text, s, e):
            if m.start() > pos:
                segs.append((pos, m.start()))
            pos = m.end()
        if e > pos:
            segs.append((pos, e))
        return segs

    def set_text(self, path, new_text):
        """요소 안 첫 글자 구간에 새 텍스트, 나머지 글자 구간은 비운다(태그는 유지)."""
        start, istart, iend, end, tag = self.nodes[path]
        esc = escape_text(new_text)
        if istart == end:  # <TAG .../> 자기닫힘
            open_tag = self.text[start:end][:-2].rstrip()
            self.edits.append((start, end, f"{open_tag}>{esc}</{tag}>"))
            return
        segs = [sg for sg in self.text_segments(path) if self.text[sg[0]:sg[1]].strip()]
        if not segs:
            self.edits.append((istart, istart, esc))
            return
        self.edits.append((segs[0][0], segs[0][1], esc))
        for a, b in segs[1:]:
            self.edits.append((a, b, ""))

    def element_source(self, path):
        start, _, _, end, _ = self.nodes[path]
        return self.text[start:end]

    def delete(self, path):
        start, _, _, end, _ = self.nodes[path]
        # 뒤따르는 줄바꿈까지 지워 빈 줄을 남기지 않는다
        m = re.match(r"\r?\n", self.text[end:end + 2])
        self.edits.append((start, end + (m.end() if m else 0), ""))

    def insert_after(self, path, source):
        _, _, _, end, _ = self.nodes[path]
        self.edits.append((end, end, "\r\n" + source))

    def render(self):
        out = self.text
        for a, b, rep in sorted(self.edits, key=lambda x: (x[0], x[1]), reverse=True):
            out = out[:a] + rep + out[b:]
        return out.encode("utf-8")


def escape_text(s):
    s = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return s.replace("\n", "&amp;cr;")


def patch_fragment(source, cell_texts):
    """TR 원문 조각의 셀(TD/TH/TE)마다 텍스트를 바꿔 끼운 새 조각을 만든다."""
    frag = RawDoc(source.encode("utf-8"))
    cells = sorted(p for p, n in frag.nodes.items() if p and n[4] in ("TD", "TH", "TE") and "/" not in p)
    for p in cells:
        i = int(p)
        if i < len(cell_texts) and cell_texts[i] is not None:
            frag.set_text(p, cell_texts[i])
    return frag.render().decode("utf-8")


def no_formulas(wb):
    """이 도구가 만드는 엑셀에는 수식이 없다. DSD 글자가 '='로 시작하면 openpyxl이 수식으로 저장하므로
    (남이 준 DSD로 엑셀 수식을 심을 수 있다) 저장 직전에 모든 칸을 글자로 되돌린다."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
