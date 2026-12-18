"""DART 편집기 표준계정표(.cod) 읽기.

편집기 설치 폴더(C:\\DART\\Resource\\Code)의 파일을 실행할 때 읽는다. 파일 자체는 저장소에 넣지 않는다.

- Finance.cod [종류코드]: 재무제표 종류(TABLE-GROUP ACLASS 앞부분, 예 PBS-2) → 계정표 파일·이름
- <업종>/<파일>.cod
  <FORMULA> 편집기 재무제표 검사 공식(계정코드 기준, 'a = b + c - d', 'a = b = c' 연쇄 가능)
  <CODE>    표준계정 트리. 탭으로 나눈 9칸(설치된 .cod 파일의 칸 구성 기준):
            0~3 과목명(앞 탭 수 = 계층, 4단계까지) · 4 '절대음수' 표시 · 5 연결 계정코드(절대음수와 짝)
            6 별칭 · 7 속성(부속항목·음의부호·주기항목·하위금액위치자유·신설불가) · 8 계정코드
"""
import os
import re
from dataclasses import dataclass
from functools import lru_cache

CODE_DIRS = (r"C:\DART\Resource\Code", "/mnt/c/DART/Resource/Code")
USER_ACODES = ("99999999999999", "99999999999901")  # 회사추가 계정, 표준 짝이 없는 차감 계정과목


@dataclass
class Account:
    name: str
    level: int
    alias: str
    attr: str
    code: str
    ref: str = ""        # 5칸 연결 계정코드
    abs_neg: bool = False  # 4칸 '절대음수'


@dataclass
class CodeTable:
    kind: str           # PBS-2
    title: str          # 재무상태표
    accounts: list      # [Account] 파일 순서
    formulas: list      # [(lhs, [(sign, code)])] 등식 하나씩. 같은 lhs의 등식들은 대안(매출원가가 없는 회사 등)

    @property
    def by_code(self):
        return {a.code: a for a in self.accounts}

    def by_name(self, name):
        """과목명·별칭이 같은 표준계정(공백 무시). 같은 이름이 여럿이면 전부."""
        k = re.sub(r"\s+", "", name or "")
        k = re.sub(r"^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ\d]+\.?\(?\d*\)?", "", k)
        k = re.sub(r"\(주석[\d,\s]*\)$", "", k)
        return [a for a in self.accounts if k and k in (a.name, a.alias)]


def code_dir():
    return next((d for d in CODE_DIRS if os.path.isdir(d)), None)


def _read(path):
    raw = open(path, "rb").read()
    for enc in ("cp949", "utf-8"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("cp949", "replace")


def _ini(text):
    secs, cur = {}, None
    for line in text.splitlines():
        line = line.strip()
        m = re.fullmatch(r"\[(.+)\]", line)
        if m:
            cur = secs.setdefault(m.group(1), {})
        elif cur is not None and "=" in line:
            k, v = line.split("=", 1)
            cur[k.strip()] = v.strip()
    return secs


@lru_cache(maxsize=None)
def kinds():
    """{종류코드: (파일이름, 표시이름)} — Finance.cod [종류코드]. 편집기가 없으면 빈 dict."""
    d = code_dir()
    if not d or not os.path.exists(os.path.join(d, "Finance.cod")):
        return {}
    out = {}
    for k, v in _ini(_read(os.path.join(d, "Finance.cod"))).get("종류코드", {}).items():
        parts = v.split(":")
        if len(parts) >= 2 and parts[0]:
            out[k] = (parts[0], parts[1])
    return out


def parse_formula(line):
    sides = [s.strip() for s in line.split("=")]
    terms = []
    for s in sides:
        toks = re.findall(r"([+-]?)\s*(\d{14})", s)
        terms.append([(-1 if sg == "-" else 1, c) for sg, c in toks])
    lhs = terms[0]
    out = []
    if len(lhs) != 1:
        return out
    for rhs in terms[1:]:
        if rhs:
            out.append((lhs[0][1], rhs))
    return out


@lru_cache(maxsize=None)
def table_for(aclass):
    """TABLE-GROUP ACLASS('PBS-2:A') → CodeTable. 편집기·계정표가 없으면 None."""
    d = code_dir()
    kind, _, industry = (aclass or "").partition(":")
    info = kinds().get(kind)
    if not d or not info:
        return None
    folder = industry or ("K" if kind.startswith("K") else "A")
    path = os.path.join(d, folder, info[0] + ".cod")
    if not os.path.exists(path) and kind.startswith("C"):
        path = os.path.join(d, "CF", info[0] + ".cod")
    if not os.path.exists(path):
        return None
    text = _read(path)
    fsec = re.search(r"<FORMULA>(.*?)</FORMULA>", text, re.S)
    csec = re.search(r"<CODE>(.*?)</CODE>", text, re.S)
    formulas = []
    for line in (fsec.group(1).splitlines() if fsec else []):
        if line.strip():
            formulas += parse_formula(line)
    accounts = []
    for line in (csec.group(1).splitlines() if csec else []):
        p = line.rstrip("\r").split("\t")
        if len(p) != 9 or not p[8].strip():
            continue
        lv = next((i for i in range(4) if p[i]), None)
        if lv is None:
            continue
        accounts.append(Account(p[lv].strip(), lv, p[6].strip(), p[7].strip(), p[8].strip(),
                                p[5].strip(), p[4].strip() == "절대음수"))
    return CodeTable(kind, info[1], accounts, formulas)
