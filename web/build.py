"""브라우저판 배포본을 web/dist/ 에 만든다.

    python web/build.py            # 받은 파일은 web/.cache/ 에 두고 다시 쓴다

- Pyodide(브라우저 안 Python)와 openpyxl·et_xmlfile 휠을 공식 배포처에서 받아 아래 해시와 맞을 때만 쓴다.
- src/ 의 변환 코드와 web/ 의 화면 파일을 함께 넣는다. 계산 코드는 데스크톱판과 같은 파일이다.
- dist/ 를 그대로 정적 호스팅에 올리면 된다(같은 사이트 안의 파일만 불러온다).
"""
import hashlib
import io
import os
import shutil
import sys
import tarfile
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
CACHE = os.path.join(HERE, ".cache")
DIST = os.path.join(HERE, "dist")

PYODIDE_VER = "314.0.8"
PYODIDE = (f"https://github.com/pyodide/pyodide/releases/download/{PYODIDE_VER}/pyodide-core-{PYODIDE_VER}.tar.bz2",
           "ff3e5f9d9bc8e98ff30b99515535fc24d375994f47a978c61975d653e162ca37")
PYODIDE_FILES = ("pyodide.mjs", "pyodide.asm.mjs", "pyodide.asm.wasm", "python_stdlib.zip", "pyodide-lock.json")
WHEELS = [
    ("https://files.pythonhosted.org/packages/py2.py3/o/openpyxl/openpyxl-3.1.5-py2.py3-none-any.whl",
     "5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2"),
    ("https://files.pythonhosted.org/packages/py3/e/et_xmlfile/et_xmlfile-2.0.0-py3-none-any.whl",
     "7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa"),
]
# 브라우저에서 쓰는 변환 코드(데스크톱판과 같은 파일)
PY_SRC = ("dsdcore.py", "checks.py", "dartcode.py", "dsd_to_excel.py", "excel_to_dsd.py")
WEB_FILES = ("index.html", "style.css", "app.js", "worker.mjs", "web_api.py")


def fetch(url, sha):
    os.makedirs(CACHE, exist_ok=True)
    path = os.path.join(CACHE, url.rsplit("/", 1)[1])
    if not os.path.exists(path):
        print("받는 중", url)
        with urllib.request.urlopen(url, timeout=60) as r, open(path + ".part", "wb") as f:
            shutil.copyfileobj(r, f)
        os.replace(path + ".part", path)
    got = hashlib.sha256(open(path, "rb").read()).hexdigest()
    if got != sha:
        sys.exit(f"해시 불일치: {path}\n  기록 {sha}\n  실제 {got}")
    return path


def main():
    if os.path.exists(DIST):
        shutil.rmtree(DIST)
    vend = os.path.join(DIST, "vendor")
    os.makedirs(os.path.join(vend, "pyodide"))
    os.makedirs(os.path.join(vend, "wheels"))
    os.makedirs(os.path.join(DIST, "py"))

    tar = tarfile.open(fetch(*PYODIDE), "r:bz2")
    for name in PYODIDE_FILES:
        data = tar.extractfile(f"pyodide/{name}").read()
        open(os.path.join(vend, "pyodide", name), "wb").write(data)
    for url, sha in WHEELS:
        shutil.copy(fetch(url, sha), os.path.join(vend, "wheels"))
    for name in PY_SRC:
        shutil.copy(os.path.join(ROOT, "src", name), os.path.join(DIST, "py"))
    for name in WEB_FILES:
        dst = os.path.join(DIST, "py" if name.endswith(".py") else "", name)
        shutil.copy(os.path.join(HERE, name), dst)
    for name in ("LICENSE",):
        shutil.copy(os.path.join(ROOT, name), DIST)

    # 화면이 읽는 목록(받을 파일 크기 표시와 워커가 불러올 파일)
    total = 0
    lines = []
    for d, _, fs in os.walk(DIST):
        for f in sorted(fs):
            p = os.path.join(d, f)
            rel = os.path.relpath(p, DIST).replace(os.sep, "/")
            size = os.path.getsize(p)
            total += size
            lines.append(f"{size:>10}  {rel}")
    import json
    sizes = {l.split()[-1]: int(l.split()[0]) for l in lines}
    # 배포 뒤 받은 파일과 대조할 수 있게 크기와 sha256을 함께 적는다
    sha = {k: hashlib.sha256(open(os.path.join(DIST, k), "rb").read()).hexdigest() for k in sizes}
    open(os.path.join(DIST, "manifest.json"), "w", encoding="utf-8").write(
        json.dumps({"files": sizes, "sha256": sha}, ensure_ascii=False, indent=1))
    print("\n".join(sorted(lines, key=lambda x: x.split()[-1])))
    print(f"합계 {total / 1e6:.1f} MB → {DIST}")


if __name__ == "__main__":
    main()
