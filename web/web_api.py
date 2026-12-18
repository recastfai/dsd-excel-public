"""브라우저판이 부르는 함수. 계산은 데스크톱판과 같은 src/ 코드가 한다.

결과는 화면에서 바로 쓰도록 JSON 문자열로 돌려준다.
"""
import json
import os
import traceback
from collections import Counter

import dsdcore
from checks import SKIP, run_checks
from dsd_to_excel import convert
from excel_to_dsd import MapError, excel_to_dsd

# 브라우저 메모리(wasm32)에 맞춰 압축 푼 크기 상한을 낮춘다. 실제 감사보고서 DSD는 수 MB다.
dsdcore.MAX_UNZIP = 64 * 1024 * 1024


def _status(ok):
    if ok is SKIP:
        return "미실행"
    if ok is True:
        return "일치"
    if ok is False:
        return "불일치"
    return "확인필요"


def _num(v):
    if isinstance(v, bool) or v is None:
        return v
    if isinstance(v, (int, float)):
        return v
    return str(v)


def _details(results):
    """불일치·확인필요만 화면에 보인다. 미실행(편집기 파일이 필요한 검사)은 요약표에만 센다."""
    order = {"불일치": 0, "확인필요": 1}
    rows = []
    for k in results:
        st = _status(k.ok)
        if st not in order:
            continue
        rows.append({"status": st, "category": k.category, "item": k.item,
                     "expected": _num(k.expected), "actual": _num(k.actual),
                     "diff": _num(k.diff), "note": k.note or ""})
    rows.sort(key=lambda r: order[r["status"]])
    return rows


def _summary(summ):
    return [{"category": c, "ok": a, "ng": b, "check": d, "skip": e} for c, a, b, d, e in summ]


def to_excel(src, dst):
    try:
        res = convert(src, dst)
        return json.dumps({
            "ok": True,
            "statements": res["statements"],
            "notes": len(res["notes"]),
            "mapped": res["mapped_cells"],
            "warnings": list(res["warnings"]),
            "summary": _summary(res["checks"]),
            "details": _details(res["results"]),
        }, ensure_ascii=False)
    except Exception as e:  # 화면에 까닭을 보인다
        return json.dumps({"ok": False, "error": f"{type(e).__name__}: {e}",
                           "trace": traceback.format_exc(limit=3)}, ensure_ascii=False)


def to_dsd(template, xlsx, out):
    try:
        res = excel_to_dsd(template, xlsx, out)
        root, _, _, raw = dsdcore.load_dsd(template)
        before = {(d["category"], d["item"], d["status"]) for d in _details(run_checks(root, raw))}
    except MapError as e:
        return json.dumps({"ok": False, "error": str(e), "kind": "map"}, ensure_ascii=False)
    except KeyError as e:
        msg = "이 엑셀에는 _map 시트가 없습니다. 이 도구로 DSD에서 만든 엑셀만 되돌릴 수 있습니다." if "_map" in str(e) else f"KeyError: {e}"
        return json.dumps({"ok": False, "error": msg}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"ok": False, "error": f"{type(e).__name__}: {e}",
                           "trace": traceback.format_exc(limit=3)}, ensure_ascii=False)
    log_path = out[:-4] + ".log.xlsx"
    cnt = Counter(k for k, *_ in res["log"])
    details = _details(res["results"])
    for d in details:  # 원본에 없던 항목 = 이번 수정으로 생긴 것
        d["new"] = (d["category"], d["item"], d["status"]) not in before
    details.sort(key=lambda d: not d["new"])  # 안정 정렬: 이번 수정 → 원래 있던 것, 각각 불일치 → 확인필요
    return json.dumps({
        "ok": True,
        "identical": res["identical"],
        "changes": [{"kind": k, "count": v} for k, v in cnt.items()],
        "log_rows": [{"kind": k, "sheet": s, "cell": c, "label": lb, "orig": _num(o), "new": _num(n)}
                     for k, s, c, lb, o, n in res["log_labeled"][:300]],
        "log_total": len(res["log_labeled"]),
        "warnings": list(res["warnings"]),
        "log": os.path.exists(log_path),
        "summary": _summary(res["checks"]),
        "details": details,
    }, ensure_ascii=False)
