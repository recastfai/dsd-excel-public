// ui/index.html 스크립트를 브라우저 없이(node) 돌리는 시험용 장치.
// 사용: node ui_harness.js <index.html> <mock_data.js> <storage.json> <action.js>
// DOM은 흉내만 낸다: innerHTML·title 등에 들어간 문자열을 모아 JSON으로 출력한다.
// localStorage는 storage.json 파일에 저장해 실행 사이에 이어진다(브라우저 프로필 대신).
"use strict";
const fs = require("fs");
const vm = require("vm");
const [, , htmlPath, dataPath, storePath, actionPath] = process.argv;

const html = fs.readFileSync(htmlPath, "utf8");
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
const written = [];   // [id, 속성, 값]
function stub(id) {
  const el = {
    id, style: {}, dataset: {}, checked: false, value: "",
    classList: { add() {}, remove() {}, toggle() {}, contains() { return false; } },
    querySelectorAll() { return []; }, querySelector() { return null; },
    scrollIntoView() {}, focus() {}, setAttribute(k, v) { written.push([id, k, String(v)]); },
    parentElement: null, closest() { return null; },
  };
  for (const prop of ["innerHTML", "title", "textContent"]) {
    let v = "";
    Object.defineProperty(el, prop, { get: () => v, set: x => { v = String(x); written.push([id, prop, v]); } });
  }
  return el;
}
const els = {};
let store = {};
try { store = JSON.parse(fs.readFileSync(storePath, "utf8")); } catch (e) {}
const localStorage = {
  getItem: k => (k in store ? store[k] : null),
  setItem: (k, v) => { store[k] = String(v); fs.writeFileSync(storePath, JSON.stringify(store)); },
  removeItem: k => { delete store[k]; fs.writeFileSync(storePath, JSON.stringify(store)); },
};
const document = {
  getElementById: id => (els[id] = els[id] || stub(id)),
  querySelectorAll: () => [], querySelector: () => null,
  documentElement: stub("html"), activeElement: null, createRange: () => ({}),
};
const window = { scrollTo() {}, addEventListener() {} };
const ctx = vm.createContext({ window, document, localStorage, location: { hash: "", reload() {} }, confirm: () => true,
                               console, setTimeout, clearTimeout });
vm.runInContext(fs.readFileSync(dataPath, "utf8"), ctx);
const out = { err: null, result: null };
try {
  vm.runInContext(scripts.join("\n") + "\n;globalThis.__result = (function(){" + fs.readFileSync(actionPath, "utf8") + "})();", ctx);
  out.result = ctx.__result === undefined ? null : ctx.__result;
} catch (e) { out.err = String(e && e.stack || e); }
out.written = written;
process.stdout.write(JSON.stringify(out));
