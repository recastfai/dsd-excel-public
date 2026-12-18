"""왕복 시험: DSD → 엑셀 → (수정) → DSD → 엑셀.

사용: python tests/test_roundtrip.py <샘플.dsd> [<결과 보관 폴더>]
결과 보관 폴더를 주면 수정한 엑셀(b.xlsx)·DSD(b.dsd)를 남긴다(DART 편집기에서 직접 열어 보는 용도).
샘플은 저장소에 넣지 않는다(고객 자료). 익명화한 감사보고서 DSD를 지정한다.
"""
import os
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

from openpyxl import load_workbook  # noqa: E402

from dsd_to_excel import convert  # noqa: E402
from dsdcore import build_paths, load_dsd, norm_text  # noqa: E402
from excel_to_dsd import excel_to_dsd, standard_acode  # noqa: E402
from dsdcore import fs_groups  # noqa: E402
from checks import SKIP  # noqa: E402

FAILS = []
SKIPS = []


def skip(msg):
    """환경에 없는 것(DART 편집기·XSD)이 필요해 확인 못 함 — 통과로 세지 않고 따로 센다."""
    print("  건너뜀 " + msg)
    SKIPS.append(msg)


def has_editor_codes(root):
    bs = next((g for g in fs_groups(root) if g.get("ACLASS", "").startswith("PBS")), None)
    return standard_acode(bs, "단기대여금", set())[0] != "99999999999999"


def ok(cond, msg):
    print(("  통과 " if cond else "  실패 ") + msg)
    if not cond:
        FAILS.append(msg)


def find_row(ws, col, text, start=1):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(row=r, column=col).value
        if isinstance(v, str) and text in v.replace(" ", ""):
            return r
    raise AssertionError(f"'{text}' 행을 못 찾음")


def shift_merges(ws, at, n):
    """openpyxl insert/delete_rows는 병합 범위를 옮기지 않는다(엑셀은 옮긴다). 시험용 보정."""
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row >= at:
            mr.shift(0, n)


def insert_row(ws, at):
    ws.insert_rows(at)
    shift_merges(ws, at, 1)


def delete_row(ws, at):
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row == at == mr.max_row:
            ws.merged_cells.remove(mr)
    ws.delete_rows(at)
    shift_merges(ws, at + 1, -1)


def contents(path):
    return zipfile.ZipFile(path).read("contents.xml")


def main(sample, keep=None):
    tmp = keep or tempfile.mkdtemp()
    os.makedirs(tmp, exist_ok=True)
    x0 = os.path.join(tmp, "a.xlsx")
    convert(sample, x0)

    print("1) 무수정 왕복")
    d0 = os.path.join(tmp, "a0.dsd")
    res = excel_to_dsd(sample, x0, d0)
    ok(res["identical"] and contents(d0) == contents(sample), "contents.xml 바이트 동일")

    print("2) 수정 왕복")
    wb = load_workbook(x0)
    fs, nt = wb["재무제표"], wb["주석"]
    r_cash = find_row(fs, 1, "현금및현금성자산")
    old_cash = fs.cell(row=r_cash, column=2).value
    fs.cell(row=r_cash, column=2).value = old_cash + 1000
    r_ta = find_row(fs, 1, "자산총계")
    fs.cell(row=r_ta, column=3).value = fs.cell(row=r_ta, column=3).value + 700_000_000
    r_del = find_row(fs, 1, "견본비")
    delete_row(fs, r_del)
    r_ins = find_row(fs, 1, "잡손실") + 1
    insert_row(fs, r_ins)
    fs.cell(row=r_ins, column=1).value = "테스트계정"
    fs.cell(row=r_ins, column=2).value = 1000
    insert_row(fs, r_ins + 1)
    fs.cell(row=r_ins + 1, column=1).value = "외환차손"
    fs.cell(row=r_ins + 1, column=2).value = 2000
    r_note = find_row(nt, 2, "한국의일반기업회계기준에따라작성")
    nt.cell(row=r_note, column=2).value = nt.cell(row=r_note, column=2).value + " (시험 문장)"
    r_sh = find_row(nt, 2, "주주D") + 1
    insert_row(nt, r_sh)
    nt.cell(row=r_sh, column=2).value = "주주E"
    nt.cell(row=r_sh, column=3).value = 1
    x1 = os.path.join(tmp, "b.xlsx")
    wb.save(x1)

    d1 = os.path.join(tmp, "b.dsd")
    res = excel_to_dsd(sample, x1, d1)
    kinds = [k for k, *_ in res["log"]]
    ok(kinds.count("값변경") == 2, f"값변경 2건 (로그 {kinds.count('값변경')})")
    ok(kinds.count("행삭제") == 1, "행삭제 1건")
    ok(kinds.count("행추가") == 3, f"행추가 3건 (로그 {kinds.count('행추가')})")
    ok(kinds.count("문단변경") == 1, "문단변경 1건")
    xsd = [k for k in res["results"] if k.category == "DART 스키마"][0]
    if xsd.ok == SKIP:
        skip(f"DART 스키마 검사: Dart4.xsd 없음 ({xsd.item})")
    else:
        ok(xsd.ok is True, f"DART 스키마 통과 ({xsd.actual})")
    summ = [k for k in res["results"] if k.category == "요약정보 대사"]
    ok(summ and all(k.ok is True for k in summ) and kinds.count("요약정보") == 1,
       f"자산총계 변경 → SUMMARY 자동 재계산, 요약정보 대사 일치 (로그 {kinds.count('요약정보')}건)")
    foot = [k for k in res["results"] if k.category == "합계검증" and k.ok is False]
    ok(len(foot) > 0, f"현금 +1,000 → 합계검증이 불일치를 잡음 ({len(foot)}건)")

    root, *_ = load_dsd(d1)
    texts = [norm_text(e) for e in root.iter() if e.tag in ("TD", "TE", "P")]
    ok(any(t == f"{old_cash + 1000:,}" for t in texts), "바뀐 현금 금액이 DSD에 있음")
    ok(not any(t.replace(" ", "") == "견본비" for t in texts), "삭제한 견본비 행이 없음")
    te = [e for e in root.iter("TE") if norm_text(e) == "테스트계정"]
    ok(len(te) == 1 and te[0].get("ACODE") == "99999999999999", "추가 계정 행 + 회사추가 계정코드")
    fx = [e for e in root.iter("TE") if norm_text(e) == "외환차손"]
    if has_editor_codes(load_dsd(sample)[0]):
        ok(len(fx) == 1 and fx[0].get("ACODE") == "12616000010000", "표준계정명으로 추가한 행 → 편집기 표준계정코드")
    else:
        ok(len(fx) == 1, "표준계정명으로 추가한 행이 들어감")
        skip("표준계정명 → 편집기 표준계정코드(12616000010000): DART 편집기 표준계정표 없음")
    ok(any(t == "주주E" for t in texts), "주석 표 추가 행 반영")
    ok(any("(시험 문장)" in t for t in texts), "주석 문단 수정 반영")
    x2 = os.path.join(tmp, "c.xlsx")
    convert(d1, x2)
    ok(True, "수정 DSD 재변환 성공")
    print("3) 추가 행 계정코드 규칙(편집기 표준계정표 필요)")
    root, *_ = load_dsd(sample)
    bs = next((g for g in fs_groups(root) if g.get("ACLASS", "").startswith("PBS")), None)
    if not has_editor_codes(root):
        skip("3) 전체: DART 편집기 표준계정표(C:\\DART\\Resource\\Code) 없음 — 편집기가 설치된 PC에서 다시 실행")
    else:
        ok(standard_acode(bs, "감가상각누계액", set(), "11312000010000")[0] == "11312100030003", "건물 아래 감가상각누계액 → 건물 차감 계정 코드")
        ok(standard_acode(bs, "감가상각누계액", set(), "99999999999999")[0] == "99999999999901", "회사추가 과목 아래 차감 계정 → 차감 계정과목 코드")
        ok(standard_acode(bs, "단기대여금", set())[0] == "11117000010000", "표준계정명 → 표준 코드")
    print("결과:", "모두 통과" if not FAILS else f"실패 {len(FAILS)}건",
          f"· 건너뜀 {len(SKIPS)}건(통과 아님 — DART 편집기가 설치된 PC에서 다시 확인)" if SKIPS else "")
    return 0 if not FAILS else 1


if __name__ == "__main__":
    sys.exit(main(*sys.argv[1:3]))
