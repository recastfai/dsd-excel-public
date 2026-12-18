// 계산 전용 워커: 브라우저 안 Python(Pyodide)으로 src/ 의 변환 코드를 돌린다.
// 고른 파일은 이 워커의 메모리 안에서만 다루고, 어디로도 보내지 않는다.
import { loadPyodide } from './vendor/pyodide/pyodide.mjs';

const BASE = new URL('./', import.meta.url);
const BIG = ['vendor/pyodide/pyodide.asm.wasm', 'vendor/pyodide/python_stdlib.zip', 'vendor/pyodide/pyodide.asm.mjs'];
const WHEELS = ['vendor/wheels/openpyxl-3.1.5-py2.py3-none-any.whl', 'vendor/wheels/et_xmlfile-2.0.0-py3-none-any.whl'];
const PY = ['dsdcore.py', 'checks.py', 'dartcode.py', 'dsd_to_excel.py', 'excel_to_dsd.py', 'web_api.py'];

let py = null, api = null;
let ready = null;

function post(msg, transfer) { self.postMessage(msg, transfer || []); }

async function get(p) {
  const r = await fetch(new URL(p, BASE));
  if (!r.ok) throw new Error(`${p} 를 받지 못했습니다(${r.status})`);
  return r;
}

// 큰 파일을 먼저 받아 받은 바이트를 알린다(이어서 Pyodide가 같은 주소를 다시 읽을 때는 브라우저 캐시를 쓴다)
async function prefetch() {
  // 서버가 압축해 보내면 content-length로는 원래 크기를 모르므로 빌드가 적은 크기를 쓴다
  const man = await (await get('manifest.json')).json();
  const total = BIG.reduce((a, p) => a + (man.files[p] || 0), 0);
  let got = 0;
  await Promise.all(BIG.map(async p => {
    const r = await get(p);
    const rd = r.body.getReader();
    for (;;) {
      const { done, value } = await rd.read();
      if (done) break;
      got += value.length;
      post({ type: 'progress', got, total });
    }
  }));
}

async function init() {
  await prefetch();
  post({ type: 'stage', text: '실행 환경을 여는 중' });
  py = await loadPyodide({ indexURL: new URL('vendor/pyodide/', BASE).href });
  for (const w of WHEELS) {
    const buf = await (await get(w)).arrayBuffer();
    py.unpackArchive(buf, 'wheel');
  }
  py.FS.mkdirTree('/app');
  py.FS.mkdirTree('/work');
  for (const f of PY) {
    const text = await (await get('py/' + f)).text();
    py.FS.writeFile('/app/' + f, text);
  }
  py.runPython("import sys; sys.path.insert(0, '/app'); import web_api");
  api = py.globals.get('web_api');
}

// 원래 파일 이름을 쓴다(엑셀 _map 시트에 원본 이름이 적혀 데스크톱판과 같아진다)
function safe(name, ext) {
  const n = String(name || '').split(/[\\/]/).pop().replace(/[\x00-\x1f]/g, '').slice(0, 200);
  return n && !n.startsWith('.') ? n : 'input' + ext;
}

function clean() {
  for (const f of py.FS.readdir('/work')) if (f !== '.' && f !== '..') py.FS.unlink('/work/' + f);
}

function read(path) {
  try { return py.FS.readFile(path); } catch { return null; }
}

self.onmessage = async (e) => {
  const m = e.data;
  try {
    try {
      await (ready = ready || init());
    } catch (err) {
      ready = null;
      throw err;
    }
    if (m.type === 'init') {
      post({ type: 'done', id: m.id });
      return;
    }
    clean();
    if (m.type === 'toExcel') {
      const src = '/work/' + safe(m.name, '.dsd');
      py.FS.writeFile(src, new Uint8Array(m.dsd));
      const res = JSON.parse(api.to_excel(src, '/work/__out__.xlsx'));
      const xlsx = res.ok ? read('/work/__out__.xlsx') : null;
      clean();
      post({ type: 'done', id: m.id, res, files: xlsx ? { xlsx: xlsx.buffer } : {} }, xlsx ? [xlsx.buffer] : []);
    } else if (m.type === 'toDsd') {
      py.FS.writeFile('/work/orig.dsd', new Uint8Array(m.dsd));
      py.FS.writeFile('/work/edit.xlsx', new Uint8Array(m.xlsx));
      const res = JSON.parse(api.to_dsd('/work/orig.dsd', '/work/edit.xlsx', '/work/out.dsd'));
      const dsd = res.ok ? read('/work/out.dsd') : null;
      const log = res.ok && res.log ? read('/work/out.log.xlsx') : null;
      clean();
      const files = {}, tr = [];
      if (dsd) { files.dsd = dsd.buffer; tr.push(dsd.buffer); }
      if (log) { files.log = log.buffer; tr.push(log.buffer); }
      post({ type: 'done', id: m.id, res, files }, tr);
    }
  } catch (err) {
    post({ type: 'fail', id: m.id, error: String(err && err.message || err) });
  }
};
