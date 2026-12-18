"""브라우저판(web/dist) 시험. 데스크톱판과 같은 결과가 나오는지 칸 단위로 비교한다.

    python web/build.py
    python tests/web_check.py samples/<샘플>.dsd [다른 원본.dsd]

필요: pip install playwright openpyxl && playwright install chromium
두 번째 DSD를 주면 '원본이 다를 때 막는지'도 본다. 샘플은 저장소에 없다(고객 자료·외부 자료).
"""
import functools
import http.server
import io
import os
import shutil
import sys
import tempfile
import threading
import time
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DIST = os.path.join(ROOT, "web", "dist")
sys.path.insert(0, os.path.join(ROOT, "src"))

import checks  # noqa: E402
import dartcode  # noqa: E402
# 데스크톱판도 편집기 파일이 없는 PC처럼 돌려 브라우저와 조건을 맞춘다
checks.XSD_CANDIDATES = ()
dartcode.CODE_DIRS = ()
from dsd_to_excel import convert  # noqa: E402
from excel_to_dsd import excel_to_dsd  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from playwright.sync_api import sync_playwright  # noqa: E402

fails = []


def check(name, got, want=True):
    good = got == want
    print(("PASS " if good else "FAIL ") + name + ("" if good else f"\n     got  {got!r}\n     want {want!r}"))
    if not good:
        fails.append(name)


def wait(cond, sec=60):
    """페이지 CSP가 eval을 막아 wait_for_function을 못 쓰므로 여기서 기다린다."""
    end = time.time() + sec
    while time.time() < end:
        if cond():
            return
        time.sleep(0.2)
    raise TimeoutError("기다리다 시간 초과")


def cells(path):
    wb = load_workbook(path)
    return {ws.title: [[c.value for c in row] for row in ws.iter_rows()] for ws in wb.worksheets}


def contents(path):
    return zipfile.ZipFile(path).read("contents.xml")


# 운영(recastfai.com)에서 모든 응답에 거는 헤더와 같은 값. meta CSP는 계산 워커에 걸리지 않아 헤더가 필요하다
CSP = ("default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; worker-src 'self'; connect-src 'self'; "
       "style-src 'self'; img-src 'self' data:; font-src 'self'; form-action 'none'; base-uri 'none'; frame-ancestors 'none'")
# 워커 안에서 외부로 보내려 하면 막히는지 보는 시험용 워커(배포본에는 없음)
PROBE = (b"fetch('https://example.invalid/x',{method:'POST',body:'x'})"
         b".then(()=>postMessage('sent'),e=>postMessage('blocked'))")


class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def end_headers(self):
        if os.environ.get("WEB_CHECK_NO_CSP") != "1":   # 1이면 헤더 없이(시험이 헛돌지 않는지 확인용)
            self.send_header("Content-Security-Policy", CSP)
        super().end_headers()

    def do_GET(self):
        if self.path == "/__probe.mjs":
            self.send_response(200)
            self.send_header("Content-Type", "text/javascript")
            self.end_headers()
            self.wfile.write(PROBE)
            return
        super().do_GET()


def main(sample, other=None):
    tmp = tempfile.mkdtemp()
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), functools.partial(Quiet, directory=DIST))
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    url = f"http://127.0.0.1:{srv.server_port}/index.html"

    # 데스크톱판 기준값
    ref_x = os.path.join(tmp, "ref.xlsx")
    convert(sample, ref_x)

    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(accept_downloads=True)
        pg = ctx.new_page()
        errors, outside = [], []
        pg.on("pageerror", lambda e: errors.append(str(e)))
        pg.on("console", lambda m: m.type == "error" and errors.append(m.text))
        ctx.on("request", lambda r: not r.url.startswith(f"http://127.0.0.1:{srv.server_port}/") and not r.url.startswith(("blob:", "data:")) and outside.append(r.url))
        # 0) 실행 환경 파일을 못 받으면 멈춰 있지 않고 오류를 보인다
        bad_ctx = b.new_context()
        bp = bad_ctx.new_page()
        bp.route("**/pyodide.asm.wasm", lambda r: r.abort())
        bp.goto(url)
        bp.set_input_files("#file-x", sample)
        wait(lambda: bp.is_visible("#err"), 60)
        check("0 engine download failure shown", "실행 환경을 준비하지 못했습니다" in bp.inner_text("#err"))
        check("0 inputs usable again", bp.is_enabled("#file-x"))
        bad_ctx.close()

        pg.goto(url)
        # 0b) 워커에서 외부로 보내기가 막힌다(응답 헤더 CSP). 외부 주소에 가짜 응답을 걸어 두어
        #     막히지 않으면 'sent'가 나오게 한다(주소 조회 실패를 차단으로 잘못 세지 않도록)
        ctx.route("https://example.invalid/**", lambda r: r.fulfill(status=200, body="ok"))
        got = pg.evaluate("""() => new Promise(r => { const w = new Worker('/__probe.mjs', {type: 'module'});
            w.onmessage = e => r(e.data); setTimeout(() => r('timeout'), 10000); })""")
        check("0b worker cannot send outside", got, "blocked")
        outside.clear()

        # 1) DSD → 엑셀
        t0 = time.time()
        pg.set_input_files("#file-x", sample)
        pg.wait_for_selector("#result:not([hidden])", timeout=240000)
        print(f"     첫 변환(실행 환경 받기 포함) {time.time() - t0:.1f}초")
        check("1 no error shown", pg.is_hidden("#err"))
        with pg.expect_download() as dl:
            pg.click("#res-dl a")
        web_x = os.path.join(tmp, "web.xlsx")
        dl.value.save_as(web_x)
        check("1 file name", dl.value.suggested_filename, os.path.splitext(os.path.basename(sample))[0] + ".xlsx")
        a, r = cells(web_x), cells(ref_x)
        check("1 same sheets as desktop", list(a), list(r))
        for name in r:
            check(f"1 sheet '{name}' cells same as desktop", a.get(name) == r[name])
        rows = [r.split("\t") for r in pg.inner_text("#res-sum").split("\n") if r.strip()]
        check("1 file name shown in drop box", pg.inner_text("#name-x"), os.path.basename(sample))
        check("1 checks needing the DART editor shown as not run", sorted(r[0] for r in rows if r[-1].strip() not in ("0", "")), ["DART 스키마", "편집기 공식검사"])

        # 같은 파일 한 번 더(실행 환경을 다시 받지 않는다)
        t0 = time.time()
        pg.set_input_files("#file-x", sample)
        wait(lambda: pg.is_hidden("#status") and pg.is_visible("#result"))
        print(f"     두 번째 변환 {time.time() - t0:.1f}초")

        # 1b) 중지하면 멈추고 다시 쓸 수 있다
        pg.set_input_files("#file-x", sample)
        wait(lambda: pg.is_visible("#stop"), 10)
        pg.click("#stop")
        wait(lambda: pg.is_visible("#err"), 10)
        check("1b stop shows stopped", pg.inner_text("#err"), "중지했습니다.")
        check("1b previous result kept", pg.is_visible("#result"))
        pg.set_input_files("#file-x", sample)
        wait(lambda: pg.is_hidden("#status") and pg.is_hidden("#err"), 120)
        check("1b works again after stop", pg.is_visible("#result"))

        # 2) 엑셀 → DSD, 고치지 않은 엑셀: 원본과 contents.xml이 같다
        pg.click("#tab-d")
        check("2 other tab starts without result", pg.is_hidden("#result"))
        pg.set_input_files("#file-d1", sample)
        pg.set_input_files("#file-d2", web_x)
        pg.click("#run-d")
        pg.wait_for_selector("#result:not([hidden])", timeout=60000)
        check("2 unchanged: says identical", "원본과 내용이 같습니다" in pg.inner_text("#res-line"))
        with pg.expect_download() as dl:
            pg.click("#res-dl a")
        out0 = os.path.join(tmp, "same.dsd")
        dl.value.save_as(out0)
        check("2 unchanged: contents.xml bytes same", contents(out0) == contents(sample))

        # 3) 값을 고친 엑셀: 데스크톱판과 같은 DSD
        wb = load_workbook(web_x)
        ws = wb["재무제표"]
        target = None
        for row in ws.iter_rows(min_row=2):
            for c in row[1:]:
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) and c.value:
                    target = c
                    break
            if target:
                break
        target.value = target.value + 1000
        edit_x = os.path.join(tmp, "edit.xlsx")
        wb.save(edit_x)
        ref_d = os.path.join(tmp, "ref_edited.dsd")
        excel_to_dsd(sample, edit_x, ref_d)
        pg.set_input_files("#file-d2", edit_x)
        pg.click("#run-d")
        wait(lambda: pg.is_visible("#result") and "변경:" in pg.inner_text("#res-line"))
        links = pg.query_selector_all("#res-dl a")
        check("3 edited: DSD and change log offered", len(links), 2)
        with pg.expect_download() as dl:
            links[0].click()
        out1 = os.path.join(tmp, "web_edited.dsd")
        dl.value.save_as(out1)
        check("3 edited: same contents.xml as desktop", contents(out1) == contents(ref_d))
        check("3 edited: differs from original", contents(out1) != contents(sample))
        check("3 edited: mismatch found by checks", "불일치" in pg.inner_text("#res-det"))

        check("3 changed cell listed", "값변경" in pg.inner_text("#res-chg"))
        pg.click("#tab-x")
        check("3 first tab result kept", pg.is_visible("#result") and pg.inner_text("#res-title") == os.path.basename(sample))
        pg.click("#tab-d")

        # 3b) 요약정보 시트만 고치면 경고
        wb = load_workbook(web_x)
        ws = wb["요약정보"]
        ws.cell(row=2, column=3, value="바꿈")
        sum_x = os.path.join(tmp, "sum.xlsx")
        wb.save(sum_x)
        pg.set_input_files("#file-d2", sum_x)
        pg.click("#run-d")
        wait(lambda: pg.is_visible("#result") and "요약정보 시트" in pg.inner_text("#res-warn"))
        check("3b summary sheet edit warned", True)

        # 4) 다른 원본 DSD를 주면 막는다
        if other:
            pg.set_input_files("#file-d1", other)
            pg.click("#run-d")
            pg.wait_for_selector("#err:not([hidden])", timeout=60000)
            check("4 wrong original is refused and names the right file",
                  "DSD를 만들지 못했습니다" in pg.inner_text("#err") and os.path.basename(sample) in pg.inner_text("#err"))

        # 5) 잘못된 파일
        pg.click("#tab-x")
        bad = os.path.join(tmp, "x.txt")
        open(bad, "w").write("x")
        pg.set_input_files("#file-x", bad)
        check("5 non-DSD refused", "DSD(.dsd) 파일을 골라 주세요" in pg.inner_text("#err"))

        # 6) 외부 요청 없음·오류 없음·좁은 화면 넘침 없음
        check("6 no requests outside this site", outside, [])
        check("6 no page or console errors", errors, [])
        pg.set_viewport_size({"width": 400, "height": 800})
        check("6 no horizontal overflow at 400px", pg.evaluate("document.documentElement.scrollWidth <= 400"))
        b.close()
    srv.shutdown()
    shutil.rmtree(tmp, ignore_errors=True)
    print(f"\n{'모두 통과' if not fails else '실패 ' + str(len(fails)) + '건: ' + ', '.join(fails)}")
    return 1 if fails else 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    sys.exit(main(*sys.argv[1:3]))
