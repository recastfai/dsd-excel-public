"""리뷰 지적 사항 회귀 테스트(2026-10-30). 합성 DSD(fixture_dsd)로 돌리므로 고객 샘플 없이도 실행된다.

사용: python -m unittest discover -s tests -p "test_*.py"   (저장소 최상위에서)
샘플(samples/*.dsd)이 있으면 샘플 기반 시험도 돌고, 없으면 건너뛴다.
"""
import contextlib
import glob
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, "src"))
sys.path.insert(0, os.path.join(ROOT, "ui"))
sys.path.insert(0, HERE)

from openpyxl import load_workbook  # noqa: E402
from openpyxl.cell.cell import MergedCell  # noqa: E402

import fixture_dsd as F  # noqa: E402
from checks import STATUS, run_checks, summarize  # noqa: E402
from dsd_to_excel import convert  # noqa: E402
from dsdcore import load_dsd, norm_text  # noqa: E402
from excel_to_dsd import MapError, excel_to_dsd  # noqa: E402

SAMPLES = sorted(glob.glob(os.path.join(ROOT, "samples", "*.dsd")))


def status(k):
    return STATUS.get(k.ok, str(k.ok))


class Tmp(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="dsdtest_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def dsd(self, name="a.dsd", **kw):
        return F.make_dsd(os.path.join(self.tmp, name), **kw)

    def checks(self, **kw):
        root, _, _, raw = load_dsd(self.dsd(**kw))
        return run_checks(root, raw)

    def find(self, res, category, *words):
        return [k for k in res if k.category == category and all(w in k.item for w in words)]


# ---------- 상(a) 돌지 않은 검사는 '일치'가 아니다 ----------
class TestNotRun(Tmp):
    """편집기·XSD가 없는 PC를 흉내 낸다(편집기가 깔린 PC에서도 같은 결과가 나오게)."""
    def setUp(self):
        import checks
        import dartcode
        super().setUp()
        self._saved = (checks.XSD_CANDIDATES, dartcode.CODE_DIRS)
        checks.XSD_CANDIDATES, dartcode.CODE_DIRS = (), ()
        dartcode.kinds.cache_clear()
        dartcode.table_for.cache_clear()

    def tearDown(self):
        import checks
        import dartcode
        checks.XSD_CANDIDATES, dartcode.CODE_DIRS = self._saved
        dartcode.kinds.cache_clear()
        dartcode.table_for.cache_clear()
        super().tearDown()

    def test_xsd_absent_is_not_ok(self):
        k = [k for k in self.checks() if k.category == "DART 스키마"]
        self.assertEqual(len(k), 1)
        self.assertNotEqual(status(k[0]), "일치")
        self.assertEqual(status(k[0]), "미실행")

    def test_editor_formula_check_reported_as_not_run(self):
        k = [k for k in self.checks() if k.category == "편집기 공식검사"]
        self.assertTrue(k, "편집기가 없을 때도 '편집기 공식검사' 항목이 결과에 있어야 함")
        self.assertTrue(all(status(x) == "미실행" for x in k))

    def test_summarize_counts_not_run(self):
        rows = summarize(self.checks())
        self.assertTrue(all(len(r) == 5 for r in rows), "summarize = (구분, 일치, 불일치, 확인필요, 미실행)")
        self.assertTrue(any(r[4] for r in rows))
        xsd = [r for r in rows if r[0] == "DART 스키마"][0]
        self.assertEqual(xsd[1], 0, "미실행 검사가 일치로 세어지면 안 됨")

    def test_cli_marks_not_run(self):
        import cli_win
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            cli_win.print_checks(summarize(self.checks()))
        out = buf.getvalue()
        self.assertIn("미실행", out)
        self.assertRegex(out, r"\[-\] DART 스키마")

    def test_excel_check_sheet_shows_not_run(self):
        x = os.path.join(self.tmp, "a.xlsx")
        convert(self.dsd(), x)
        ws = load_workbook(x)["검증"]
        vals = [[c.value for c in row] for row in ws.iter_rows()]
        self.assertIn("미실행", vals[1], "요약 머리글에 미실행 열")
        xsd = [r for r in vals if r[1] == "DART 스키마"]
        self.assertTrue(xsd and xsd[-1][0] == "미실행", xsd)

    def test_fixture_passes_dart_schema(self):
        """편집기가 깔린 PC에서는 시험용 DSD도 실제 Dart4.xsd 검사를 통과해야 한다(가짜 DSD 구조가 틀리면 다른 시험이 엉뚱하게 깨진다)."""
        import checks
        if not any(os.path.exists(p) for p in self._saved[0]):
            self.skipTest("Dart4.xsd 없음")
        checks.XSD_CANDIDATES = self._saved[0]
        k = [k for k in self.checks() if k.category == "DART 스키마"]
        self.assertTrue(k and all(x.ok is True for x in k), [(x.item, x.actual, x.note) for x in k])

    def test_cf_not_recognised_is_reported(self):
        rows = [(lab.replace("현금의증가(감소)", "순현금변동").replace("기초의현금", "연초잔액").replace("기말의현금", "연말잔액"), *rest)
                for lab, *rest in F.CF_KGAAP]
        res = self.checks(cf_rows=rows)
        k = [k for k in res if k.category == "현금흐름 검증"]
        self.assertTrue(k, "현금흐름표 검사를 못 하면 '미실행'으로 남겨야 함(침묵 금지)")
        self.assertTrue(all(status(x) == "미실행" for x in k))


# ---------- 상(b) 손익 중간이익 산식 ----------
class TestIncomeStatement(Tmp):
    def is_checks(self, res):
        return [k for k in res if k.category == "손익 산식검사"]

    def test_profit_format_all_ok(self):
        k = self.is_checks(self.checks())
        self.assertGreaterEqual(len(k), 8)   # 매출총이익·영업이익·차감전·당기순 × 당기·전기
        self.assertTrue(all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k if x.ok is not True])

    def test_loss_format_all_ok(self):
        k = self.is_checks(self.checks(is_rows=F.IS_LOSS, cf_rows=F.CF_LOSS))
        self.assertGreaterEqual(len(k), 8)
        self.assertTrue(all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k if x.ok is not True])

    def test_gross_profit_error_caught(self):
        rows = F.replace_row(F.IS_PROFIT, "Ⅲ.매출총이익", ("Ⅲ.매출총이익", 0, {2: "4,100", 4: "3,500"}))
        bad = [x for x in self.is_checks(self.checks(is_rows=rows)) if x.ok is False]
        self.assertTrue(any("매출총이익" in x.item and "당기" in x.item for x in bad), bad)

    def test_net_loss_error_caught(self):
        rows = F.replace_row(F.IS_LOSS, "Ⅹ.당기순손실(이익)", ("Ⅹ.당기순손실(이익)", 0, {2: "280", 4: "(100)"}))
        bad = [x for x in self.is_checks(self.checks(is_rows=rows, cf_rows=F.CF_LOSS)) if x.ok is False]
        self.assertTrue(any("당기순손실" in x.item and "당기" in x.item for x in bad), bad)

    def test_operating_sign_error_caught(self):
        # 영업손실인데 이익처럼 계산해 적은 경우(-300 대신 300을 '영업이익'으로)
        rows = F.replace_row(F.IS_LOSS, "Ⅴ.영업손실", ("Ⅴ.영업이익", 0, {2: "300", 4: "300"}))
        bad = [x for x in self.is_checks(self.checks(is_rows=rows, cf_rows=F.CF_LOSS)) if x.ok is False]
        self.assertTrue(any("영업이익" in x.item for x in bad), bad)


# ---------- 상(c) 주석 표 소계·증감표 ----------
class TestNoteTables(Tmp):
    def notes(self, res, no):
        return [k for k in res if k.category == "주석 합계검증" and k.item.startswith(f"주석{no} ")]

    def test_base_all_ok(self):
        res = self.checks()
        for no in (2, 3, 4):
            k = self.notes(res, no)
            self.assertTrue(k and all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k])

    def test_subtotal_missing_row_caught(self):
        sub = (F.SUBTOTAL[0], [["보통예금", "100"], ["정기예금", "200"], ["소계", "200"], ["현금", "50"], ["합계", "250"]])
        k = [x for x in self.notes(self.checks(subtotal=sub), 3) if "소계" in x.item]
        self.assertTrue(k and k[0].ok is False, [(x.item, x.expected, x.actual, x.ok) for x in k])

    def test_non_additive_column_not_totalled(self):
        # 주식수 합계 칸에 '-'를 두는 관행(실제 감사보고서 주석): 불일치로 세면 안 되고, 더하는 열(장부금액)은 계속 검사
        sub = (["회사명", "주식수", "장부금액"], [["A사", "6,000", "300"], ["B사", "25,000", "500"], ["합계", "-", "900"]])
        k = self.notes(self.checks(subtotal=sub), 3)
        self.assertFalse([x for x in k if "주식수" in x.item], [(x.item, x.ok) for x in k])
        self.assertTrue(any("장부금액" in x.item and x.ok is False for x in k), [(x.item, x.expected, x.actual, x.ok) for x in k])

    def test_disposal_added_instead_of_subtracted_caught(self):
        roll = (F.ROLL[0], [["토지", "2,000", "-", "-", "2,000"], ["비품", "100", "50", "30", "180"],
                            ["합계", "2,100", "50", "30", "2,180"]])
        k = [x for x in self.notes(self.checks(roll=roll), 2) if "비품" in x.item and "롤포워드" in x.item]
        self.assertTrue(k and k[0].ok is False, [(x.item, x.expected, x.actual, x.ok) for x in k])

    def test_disposal_in_brackets_ok(self):
        roll = (F.ROLL[0], [["토지", "2,000", "-", "-", "2,000"], ["비품", "100", "50", "(30)", "120"],
                            ["합계", "2,100", "50", "(30)", "2,120"]])
        k = self.notes(self.checks(roll=roll), 2)
        self.assertTrue(k and all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k])

    def test_non_contra_row_cannot_be_subtracted(self):
        tbl = (F.CONTRA[0], [["건물", "600"], ["기계장치", "400"], ["합계", "1,000"], ["추가분", "200"], ["총계", "800"]])
        k = [x for x in self.notes(self.checks(contra=tbl), 4) if "총계" in x.item]
        self.assertTrue(k and k[0].ok is False, [(x.item, x.expected, x.actual, x.ok) for x in k])


# ---------- 하: 값 없는 재무상태표 행(자본조정 등)이 총계 검사를 깨지 않음 ----------
class TestBalanceSheetBlankRow(Tmp):
    def test_empty_section_row_does_not_reset_block(self):
        k = self.find(self.checks(), "합계검증", "자본총계")
        self.assertTrue(k and all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k])


# ---------- 중: 당기순손익 부호 ----------
class TestNetIncomeSign(Tmp):
    def cross(self, res):
        return [k for k in res if k.category == "재무제표간 대사" and "당기순손익" in k.item]

    def test_sign_error_in_cf_caught(self):
        cf = F.replace_row(F.CF_KGAAP, "당기순이익", ("당기순이익", 1, {1: "(100)", 3: "100"}))
        k = self.cross(self.checks(cf_rows=cf))
        self.assertTrue(k and k[0].ok is False, [(x.item, x.expected, x.actual, x.ok) for x in k])

    def test_loss_format_matches_with_sign(self):
        k = self.cross(self.checks(is_rows=F.IS_LOSS, cf_rows=F.CF_LOSS))
        self.assertTrue(k and all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k])
        self.assertTrue(any(x.expected == -270 for x in k), "부호 있는 값(손실 = 음수)으로 비교")


# ---------- 중: 현금흐름표 K-IFRS 명칭·환율변동효과 ----------
class TestCashFlow(Tmp):
    def test_ifrs_labels_and_fx(self):
        res = self.checks(cf_rows=F.CF_IFRS)
        k = [x for x in res if x.category == "합계검증" and x.item.startswith("현금흐름표 기말현금")]
        self.assertEqual(len(k), 2, [x.item for x in res if "현금흐름표" in x.item])
        self.assertTrue(all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k])
        self.assertTrue(any("환율" in x.item for x in k))
        act = [x for x in res if x.category == "합계검증" and x.item.startswith("현금흐름표 현금의 증감")]
        self.assertTrue(len(act) == 2 and all(x.ok is True for x in act))

    def test_fx_error_caught(self):
        cf = F.replace_row(F.CF_IFRS, "Ⅶ.기말현금및현금성자산", ("Ⅶ.기말현금및현금성자산", 0, {2: "590", 4: "500"}))
        k = [x for x in self.checks(cf_rows=cf) if x.item.startswith("현금흐름표 기말현금") and "당기" in x.item]
        self.assertTrue(k and k[0].ok is False)


# ---------- 엑셀 → DSD ----------
def find_row(ws, col, text):
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=col).value
        if isinstance(v, str) and text in v.replace(" ", ""):
            return r
    raise AssertionError(text)


def key_col(ws):
    return next(c.column for c in ws[1] if c.value == "_key")


def insert_row(ws, at):
    ws.insert_rows(at)
    for mr in list(ws.merged_cells.ranges):   # openpyxl은 병합 범위를 옮기지 않는다(엑셀은 옮김)
        if mr.min_row >= at:
            mr.shift(0, 1)


class TestExcelBack(Tmp):
    def prepare(self, **kw):
        self.src = self.dsd(**kw)
        self.x = os.path.join(self.tmp, "a.xlsx")
        convert(self.src, self.x)
        self.wb = load_workbook(self.x)
        return self.wb

    def back(self):
        self.wb.save(self.x)
        out = os.path.join(self.tmp, "b.dsd")
        return excel_to_dsd(self.src, self.x, out), out

    def te_texts(self, path):
        root, *_ = load_dsd(path)
        return [norm_text(e) for e in root.iter("TE")]

    def test_untouched_is_identical(self):
        self.prepare()
        res, _ = self.back()
        self.assertTrue(res["identical"])

    def test_copied_row_with_key_stops(self):
        ws = self.prepare()["재무제표"]
        r = find_row(ws, 1, "단기대여금")
        insert_row(ws, r + 1)
        for c in range(1, ws.max_column + 1):
            ws.cell(row=r + 1, column=c, value=ws.cell(row=r, column=c).value)
        ws.cell(row=r + 1, column=1, value="장기대여금")
        ws.cell(row=r + 1, column=2, value=999)
        with self.assertRaises(MapError) as cm:
            self.back()
        self.assertIn("_key", str(cm.exception))

    def test_copied_row_without_key_is_added(self):
        ws = self.prepare()["재무제표"]
        r = find_row(ws, 1, "단기대여금")
        kc = key_col(ws)
        insert_row(ws, r + 1)
        for c in range(1, kc):
            ws.cell(row=r + 1, column=c, value=ws.cell(row=r, column=c).value)
        ws.cell(row=r + 1, column=1, value="장기대여금")
        ws.cell(row=r + 1, column=2, value=999)
        res, out = self.back()
        t = self.te_texts(out)
        self.assertIn("400", t, "원래 단기대여금 400은 그대로")
        self.assertIn("장기대여금", t)

    def test_non_numeric_amount_rejected(self):
        ws = self.prepare()["재무제표"]
        ws.cell(row=find_row(ws, 1, "단기대여금"), column=2, value="16,000,000원")
        with self.assertRaises(MapError) as cm:
            self.back()
        self.assertIn("16,000,000원", str(cm.exception))

    def test_non_numeric_amount_in_added_row_rejected(self):
        ws = self.prepare()["재무제표"]
        r = find_row(ws, 1, "단기대여금")
        insert_row(ws, r + 1)
        ws.cell(row=r + 1, column=1, value="장기대여금")
        ws.cell(row=r + 1, column=2, value="1,000원")
        with self.assertRaises(MapError):
            self.back()

    def test_excess_decimals_rejected(self):
        ws = self.prepare()["재무제표"]
        ws.cell(row=find_row(ws, 1, "단기대여금"), column=2, value=400.5)
        with self.assertRaises(MapError):
            self.back()

    def test_formula_without_value_in_added_row_rejected(self):
        ws = self.prepare()["재무제표"]
        r = find_row(ws, 1, "단기대여금")
        insert_row(ws, r + 1)
        ws.cell(row=r + 1, column=1, value="장기대여금")
        ws.cell(row=r + 1, column=2, value=f"=B{r}*2")
        with self.assertRaises(MapError):
            self.back()

    def test_deleted_paragraph_line_warns(self):
        ws = self.prepare()["주석"]
        r = find_row(ws, 2, "당사는2015년")
        for c in range(1, key_col(ws) + 1):
            if not isinstance(ws.cell(row=r, column=c), MergedCell):
                ws.cell(row=r, column=c).value = None
        res, out = self.back()
        self.assertTrue(any("문단" in w and "삭제" in w for w in res["warnings"]), res["warnings"])

    def test_reordered_rows_warn(self):
        ws = self.prepare()["주석"]
        a, b = find_row(ws, 2, "토지"), find_row(ws, 2, "비품")
        for c in range(1, key_col(ws) + 1):
            if isinstance(ws.cell(row=a, column=c), MergedCell) or isinstance(ws.cell(row=b, column=c), MergedCell):
                continue
            va, vb = ws.cell(row=a, column=c).value, ws.cell(row=b, column=c).value
            ws.cell(row=a, column=c).value, ws.cell(row=b, column=c).value = vb, va
        res, out = self.back()
        self.assertTrue(any("순서" in w for w in res["warnings"]), res["warnings"])


# ---------- 중: 목업 날짜 자동 +1년 제거 ----------
class TestMockDates(unittest.TestCase):
    def test_dates_not_shifted_but_flagged(self):
        from mock_notes import shift
        t, *flags = shift("당사의 보고기간 종료일은 2023년 12월 31일입니다.", 2023, 11)
        self.assertIn("2023년 12월 31일", t, "날짜를 자동으로 바꾸지 않음")
        self.assertTrue(any(flags), "바꾸지 않은 날짜는 확인 대상으로 표시")

    def test_note_paragraph_dates_flagged(self):
        from mock_notes import build_notes
        tmp = tempfile.mkdtemp()
        try:
            root, *_ = load_dsd(F.make_dsd(os.path.join(tmp, "a.dsd")))
            notes = build_notes(root, [], 2023, 11)
        finally:
            shutil.rmtree(tmp)
        ps = [it for n in notes for it in n["items"] if it["type"] == "p" and "2023년 12월 31일" in it["t"]]
        self.assertTrue(ps and ps[0].get("date"), ps)


# ---------- 중: 목업 화면 XSS·저장 범위(크롬 헤드리스) ----------
NODE = shutil.which("node")
PROBE = '<b class="xss-probe">X</b>'


def probe_dsd(path, company="주식회사테스트", probe=PROBE):
    """과목명·주석 문장·주석 표·회사명에 HTML 조각을 넣은 합성 DSD."""
    bs = [(r[0] + probe if r[1] == 1 else r[0],) + tuple(r[1:]) for r in F.BS]
    paras = [F.PARAS[0] + probe, F.PARAS[1]]
    roll = (F.ROLL[0], [[F.ROLL[1][0][0] + probe] + F.ROLL[1][0][1:]] + F.ROLL[1][1:])
    return F.make_dsd(path, bs_rows=bs, paras=paras, roll=roll, company=company + probe)


@unittest.skipUnless(NODE, "node 없음 → 화면 시험 건너뜀")
class TestMockPage(unittest.TestCase):
    """ui/build_mock.py로 합성 DSD의 목업 데이터를 만들고 ui/index.html 스크립트를 node(tests/ui_harness.js)로 돌린다.
    화면에 넣은 HTML 문자열(innerHTML·title)에 탐침 태그가 날것으로 들어가면 XSS다."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="dsdui_")
        self.store = os.path.join(self.tmp, "localStorage.json")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run_page(self, company, action_js, probe=PROBE):
        src = probe_dsd(os.path.join(self.tmp, "src.dsd"), company, probe)
        out_dir = os.path.join(self.tmp, "out")
        subprocess.run([sys.executable, os.path.join(ROOT, "ui", "build_mock.py"), src, out_dir],
                       check=True, capture_output=True, env=dict(os.environ, PYTHONDONTWRITEBYTECODE="1"))
        act = os.path.join(self.tmp, "action.js")
        with open(act, "w", encoding="utf-8") as f:
            f.write(action_js)
        r = subprocess.run([NODE, os.path.join(HERE, "ui_harness.js"), os.path.join(ROOT, "ui", "index.html"),
                            os.path.join(out_dir, "mock_data.js"), self.store, act], capture_output=True, text=True, encoding="utf-8", timeout=60)
        self.assertEqual(r.returncode, 0, r.stderr)
        out = json.loads(r.stdout)
        self.assertIsNone(out["err"], out["err"])
        return out

    def test_dsd_text_is_escaped_everywhere(self):
        js = """
          for (const v of ["todo", "fs", "notes", "prev"]) show(v);
          for (const t of M.statements.map(x => x.key).concat(["NOTES"])) { pvTab = t; show("prev"); }
          for (const t of M.statements.map(x => x.key)) { fsTab = t; openRow = null; show("fs"); }
          M.notes.forEach((nt, i) => { selNote = i; show("notes"); });
          for (const r of M.statements[0].rows) { openRow = r.id; fsTab = "BS"; show("fs"); }
          S.ver = "post"; applyState(); show("todo"); show("fs");
        """
        out = self.run_page("회사A", js)
        raw = [(i, k, v[:120]) for i, k, v in out["written"] if k != "textContent" and PROBE in v]
        self.assertEqual(raw, [], "DSD 글자에 든 HTML이 그대로 화면 HTML에 들어가면 안 됨")
        self.assertTrue(any("&lt;b class=" in v for _, _, v in out["written"]), "글자 그대로(이스케이프되어) 보여야 함")

    def test_storage_is_per_company(self):
        self.run_page("회사A", "S.texts['0.0'] = '회사A가 고친 문장'; save();", probe="")
        b = self.run_page("회사B", "return S.texts;", probe="")
        self.assertNotIn("회사A가 고친 문장", json.dumps(b["result"], ensure_ascii=False),
                         "다른 회사 목업에서 저장한 입력이 보이면 안 됨")
        a = self.run_page("회사A", "return S.texts;", probe="")
        self.assertIn("회사A가 고친 문장", json.dumps(a["result"], ensure_ascii=False), "같은 회사(같은 원본)는 저장한 입력을 다시 불러옴")

    def test_date_todo_listed(self):
        out = self.run_page("회사A", "show('todo');", probe="")
        self.assertTrue(any("날짜 확인" in v for _, _, v in out["written"]))



# ---------- 하: 값싼 수정 ----------
class TestCheapFixes(Tmp):
    prepare, back = TestExcelBack.prepare, TestExcelBack.back

    def test_missing_map_sheet_message(self):
        wb = self.prepare()
        del wb["_map"]
        with self.assertRaises(MapError) as cm:
            self.back()
        self.assertIn("숨김 시트", str(cm.exception))

    def test_log_name_upper_case_extension(self):
        ws = self.prepare()["재무제표"]
        ws.cell(row=find_row(ws, 1, "단기대여금"), column=2, value=401)
        self.wb.save(self.x)
        out = os.path.join(self.tmp, "B.DSD")
        excel_to_dsd(self.src, self.x, out)
        self.assertTrue(os.path.exists(os.path.join(self.tmp, "B.log.xlsx")), os.listdir(self.tmp))

    def test_unzip_size_limit(self):
        import dsdcore
        src = self.dsd()
        old = getattr(dsdcore, "MAX_UNZIP", None)
        dsdcore.MAX_UNZIP = 1000
        try:
            with self.assertRaises(ValueError):
                load_dsd(src)
        finally:
            if old is None:
                del dsdcore.MAX_UNZIP
            else:
                dsdcore.MAX_UNZIP = old

    def test_handoff_ignored(self):
        lines = open(os.path.join(ROOT, ".gitignore"), encoding="utf-8").read().split()
        self.assertIn(".handoff/", lines)

# ---------- 샘플(있을 때만) ----------
# 샘플 원본(공시된 감사보고서) 자체의 합계 불일치. 도구 버그가 아니라 원본 공시 오류.
# 샘플은 저장소에 없으므로 목록도 samples/known_source_errors.json(저장소 밖)에서 읽는다.
# 형식: {"파일명.dsd": [[항목, 기대(계산), 실제(표시)], ...]}
# 도구는 계속 '불일치'로 잡아야 하고, 이것 말고 다른 불일치가 생기면 회귀다.
def _load_known_source_errors():
    import json
    path = os.path.join(ROOT, "samples", "known_source_errors.json")
    if not os.path.exists(path):
        return {}
    data = json.load(open(path, encoding="utf-8"))
    return {k: [tuple(x) for x in v] for k, v in data.items()}


KNOWN_SOURCE_ERRORS = _load_known_source_errors()


@unittest.skipUnless(SAMPLES, "samples/*.dsd 없음(고객 자료라 저장소에 없음)")
class TestSample(unittest.TestCase):
    def test_is_subtotals_ok(self):
        for p in SAMPLES:
            root, _, _, raw = load_dsd(p)
            k = [x for x in run_checks(root, raw) if x.category == "손익 산식검사"]
            self.assertTrue(k, p)
            self.assertTrue(all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k if x.ok is not True])

    def test_known_source_errors_still_flagged(self):
        """알려진 원본 공시 오류 4건은 계속 불일치로 잡히고, 그 밖의 불일치는 없어야 한다."""
        for p in SAMPLES:
            known = KNOWN_SOURCE_ERRORS.get(os.path.basename(p))
            if known is None:
                continue
            root, _, _, raw = load_dsd(p)
            ng = sorted((x.item, x.expected, x.actual) for x in run_checks(root, raw) if x.ok is False)
            self.assertEqual(ng, sorted(known))

    def test_net_income_signed_match(self):
        for p in SAMPLES:
            root, _, _, raw = load_dsd(p)
            k = [x for x in run_checks(root, raw) if x.category == "재무제표간 대사" and "당기순손익" in x.item]
            self.assertTrue(k and all(x.ok is True for x in k), [(x.item, x.expected, x.actual) for x in k])


if __name__ == "__main__":
    unittest.main()
