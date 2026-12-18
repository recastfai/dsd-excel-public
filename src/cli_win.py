"""Windows 끌어다 놓기용 진입점(1_dsd_to_excel.bat · 2_excel_to_dsd.bat이 호출).

  to-excel <파일.dsd>...   → 같은 폴더에 <이름>.xlsx (있으면 _v2, _v3 …)
  to-dsd   <파일.xlsx>...  → 같은 폴더(없으면 상위 폴더)에서 원본 DSD를 해시로 찾아 <이름>_edited.dsd
원본 파일은 덮어쓰지 않는다.
"""
import glob
import hashlib
import os
import sys
from collections import Counter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import load_workbook  # noqa: E402

from dsd_to_excel import convert  # noqa: E402
from excel_to_dsd import MapError, excel_to_dsd  # noqa: E402


def free_name(stem, ext):
    path, n = stem + ext, 2
    while os.path.exists(path):
        path, n = f"{stem}_v{n}{ext}", n + 1
    return path


def sha256(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def print_checks(checks):
    skipped = 0
    for cat, ok, ng, chk, skip in checks:
        mark = "X" if ng else ("?" if chk else ("-" if skip else "O"))
        print(f"   [{mark}] {cat}: 일치 {ok} / 불일치 {ng} / 확인필요 {chk} / 미실행 {skip}")
        skipped += skip
    if skipped:
        print(f"   ※ 검증 불완전: 미실행 {skipped}개 — DART 편집기가 설치된 PC에서 다시 확인하세요.")


def to_excel(paths):
    for p in paths:
        print(f"\n▶ {os.path.basename(p)}")
        if not p.lower().endswith(".dsd"):
            print("   DSD 파일이 아니라 건너뜁니다.")
            continue
        out = free_name(os.path.splitext(p)[0], ".xlsx")
        res = convert(p, out)
        print(f"   엑셀 생성: {out}")
        print(f"   재무제표 {res['statements']}개 · 주석 {len(res['notes'])}개")
        print_checks(res["checks"])
        for w in res["warnings"]:
            print("   경고:", w)


def find_template(xlsx):
    m = load_workbook(xlsx, read_only=True)["_map"]
    sha, hint = None, None
    for row in m.iter_rows(min_row=1, max_row=1, values_only=True):
        sha, hint = row[1], (row[2] if len(row) > 2 else None)
    folder = os.path.dirname(os.path.abspath(xlsx))
    parent = os.path.dirname(folder)
    searched = []
    # 같은 폴더 → 바로 위 폴더 → 바로 위 폴더의 하위 폴더(예: output\ 엑셀 ↔ samples\ 원본)
    for pattern in (os.path.join(folder, "*.dsd"), os.path.join(parent, "*.dsd"), os.path.join(parent, "*", "*.dsd")):
        cands = sorted(glob.glob(pattern), key=lambda f: os.path.basename(f) != hint)
        for f in cands:
            searched.append(f)
            if sha256(f) == sha:
                return f, searched, hint
    return None, searched, hint


def to_dsd(paths):
    for x in paths:
        print(f"\n▶ {os.path.basename(x)}")
        if not x.lower().endswith(".xlsx"):
            print("   엑셀(.xlsx) 파일이 아니라 건너뜁니다.")
            continue
        try:
            tpl, searched, hint = find_template(x)
        except KeyError:
            print("   이 엑셀에는 _map 시트가 없습니다. 1_dsd_to_excel로 만든 엑셀만 되돌릴 수 있습니다.")
            continue
        if tpl is None:
            print(f"   원본 DSD를 찾지 못했습니다(원래 이름: {hint or '모름'}). 엑셀과 같은 폴더에 원본 DSD를 두세요.")
            print(f"   찾아본 DSD {len(searched)}개 — 내용이 바뀐 DSD는 원본으로 인정하지 않습니다.")
            continue
        out = free_name(os.path.splitext(x)[0] + "_edited", ".dsd")
        try:
            res = excel_to_dsd(tpl, x, out)
        except MapError as e:
            print("   중단:", e)
            continue
        except PermissionError:
            print("   파일을 읽을 수 없습니다. 엑셀에서 저장한 뒤 다시 끌어다 놓으세요.")
            continue
        cnt = Counter(k for k, *_ in res["log"])
        print(f"   원본: {os.path.basename(tpl)}")
        print(f"   DSD 생성: {out}")
        print("   변경:", ", ".join(f"{k} {v}건" for k, v in cnt.items()) or "없음(원본과 동일)")
        if res["log"] or res["warnings"]:
            print(f"   변경 로그: {os.path.splitext(out)[0]}.log.xlsx")
        for w in res["warnings"]:
            print("   경고:", w)
        print_checks(res["checks"])


def main(argv):
    if len(argv) < 2 or argv[0] not in ("to-excel", "to-dsd"):
        print("파일을 아이콘에 끌어다 놓으세요.")
        print("  1_dsd_to_excel.bat ← DSD 파일")
        print("  2_excel_to_dsd.bat ← 1번으로 만든 뒤 고친 엑셀 파일")
        return 1
    try:
        (to_excel if argv[0] == "to-excel" else to_dsd)(argv[1:])
    except Exception as e:  # 창이 바로 닫히지 않게 메시지를 남긴다
        print(f"\n오류: {type(e).__name__}: {e}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
