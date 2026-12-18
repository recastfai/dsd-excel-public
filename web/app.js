// 화면 담당. 계산은 worker.mjs(브라우저 안 Python)가 한다. 파일 값은 모두 textContent로만 넣는다.
{
const $ = id => document.getElementById(id);
const MAX = 30 * 1024 * 1024;   // 파일 하나 상한(화면 '알아 둘 것'과 같은 값)
const fmt = v => typeof v === 'number' ? v.toLocaleString('ko-KR') : (v == null ? '' : String(v));
const stem = n => n.replace(/\.[^.]+$/, '');
const mb = x => (x / 1e6).toFixed(1);

/* ---------- 계산 워커 ---------- */
let worker = null, engine = null, seq = 0;
const waiting = new Map();

function startWorker() {
  worker = new Worker('worker.mjs', { type: 'module' });
  worker.onmessage = e => {
    const m = e.data;
    if (m.type === 'progress') {
      status(m.total ? `처음 한 번 실행 환경을 받는 중 · ${mb(m.got)} / ${mb(m.total)} MB` : `실행 환경을 받는 중 · ${mb(m.got)} MB`,
        m.total ? m.got / m.total * 100 : null);
    } else if (m.type === 'stage') {
      status(m.text + '…', 100);
    } else if (m.type === 'done' || m.type === 'fail') {
      const w = waiting.get(m.id); waiting.delete(m.id);
      if (w) m.type === 'done' ? w.resolve(m) : w.reject(new Error(m.error));
    }
  };
  worker.onerror = e => { e.preventDefault(); restart(new Error('실행 환경 파일을 열지 못했습니다' + (e.message ? ` (${e.message})` : ''))); };
}
// 워커를 끝내고 새로 띄운다(중지, 실행 환경 오류). 기다리던 요청은 모두 실패로 돌린다
function restart(err) {
  if (worker) worker.terminate();
  for (const w of waiting.values()) w.reject(err);
  waiting.clear();
  engine = null;
  startWorker();
}
function call(msg, transfer) {
  const id = ++seq;
  return new Promise((resolve, reject) => { waiting.set(id, { resolve, reject }); worker.postMessage({ ...msg, id }, transfer || []); });
}
function ensureEngine() {
  if (!engine) {
    status('실행 환경을 준비하는 중…', 0);
    engine = call({ type: 'init' }).catch(err => {
      if (err.cancel) throw err;   // 중지: restart()가 이미 워커를 새로 띄웠다
      restart(err);
      throw new Error('실행 환경을 준비하지 못했습니다. 인터넷 연결을 확인하고 다시 해 보세요. ' + err.message);
    });
  }
  return engine;
}
startWorker();

/* ---------- 상태 표시 ---------- */
let busy = false;
function status(text, pct) {
  $('status').hidden = !text;
  $('status-t').textContent = text || '';
  $('meter').hidden = pct == null;
  if (pct != null) $('meter-v').style.width = Math.min(100, pct) + '%';
}
function error(text) { $('err').hidden = !text; $('err').textContent = text || ''; }
function setBusy(on) {
  busy = on;
  $('stop').hidden = !on;
  for (const id of ['file-x', 'file-d1', 'file-d2', 'tab-x', 'tab-d']) $(id).disabled = on;
  $('run-d').disabled = on || !(pick.d1 && pick.d2);
}
$('stop').onclick = () => { const e = new Error('중지했습니다.'); e.cancel = true; restart(e); };

/* ---------- 탭(탭마다 마지막 결과를 따로 둔다) ---------- */
const shown = { 'tab-x': null, 'tab-d': null };
let current = 'tab-x';
function tab(which) {
  if (busy) return;
  current = which;
  for (const [t, p] of [['tab-x', 'pane-x'], ['tab-d', 'pane-d']]) {
    $(t).setAttribute('aria-selected', t === which); $(p).hidden = t !== which;
  }
  error('');
  render(shown[which]);
}
$('tab-x').onclick = () => tab('tab-x');
$('tab-d').onclick = () => tab('tab-d');
document.querySelector('.seg').addEventListener('keydown', e => {
  if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') { const t = current === 'tab-x' ? 'tab-d' : 'tab-x'; tab(t); $(t).focus(); }
});

/* ---------- 끌어다 놓기 ---------- */
for (const d of document.querySelectorAll('.drop')) {
  d.addEventListener('dragover', e => { e.preventDefault(); d.classList.add('over'); });
  d.addEventListener('dragleave', () => d.classList.remove('over'));
  d.addEventListener('drop', e => {
    e.preventDefault(); d.classList.remove('over');
    const inp = d.querySelector('input'); const f = e.dataTransfer.files[0];
    if (!f || busy) return;
    const dt = new DataTransfer(); dt.items.add(f); inp.files = dt.files; inp.dispatchEvent(new Event('change'));
  });
}
// 페이지 아무 데나 떨어뜨려 브라우저가 파일을 열어 버리는 것을 막는다
addEventListener('dragover', e => e.preventDefault());
addEventListener('drop', e => e.preventDefault());

function checkFile(f, re, kind) {
  if (!re.test(f.name)) return `${kind} 파일을 골라 주세요.`;
  if (f.size > MAX) return `${f.name}은(는) ${mb(f.size)}MB입니다. 이 페이지는 파일 하나에 30MB까지 받습니다.`;
  return '';
}

/* ---------- 결과 그리기 ---------- */
function td(text, cls, label) { const c = document.createElement('td'); c.textContent = text; if (cls) c.className = cls; if (label) c.dataset.l = label; return c; }
function li(text) { const x = document.createElement('li'); x.textContent = text; return x; }
function keep(tabId, state) {
  const old = shown[tabId];
  if (old) for (const d of old.dls) URL.revokeObjectURL(d.url);
  shown[tabId] = state;
  if (tabId === current) render(state);
}
function dl(label, name, bytes, type, primary) {
  return { label, name, primary, url: URL.createObjectURL(new Blob([bytes], { type })) };
}
function render(s) {
  $('result').hidden = !s;
  if (!s) return;
  const r = s.res;
  $('res-title').textContent = s.title;
  $('res-line').textContent = s.line;
  $('res-next').textContent = s.next;
  $('res-dl').replaceChildren(...s.dls.map(d => {
    const a = document.createElement('a');
    a.href = d.url; a.download = d.name; a.className = 'btn sm' + (d.primary ? '' : ' ghost'); a.textContent = d.label;
    return a;
  }));
  $('res-warn').replaceChildren(...(r.warnings || []).map(li));

  const rows = r.log_rows || [];
  $('chg-box').hidden = !rows.length;
  $('chg-h').textContent = `바뀐 곳 ${fmt(r.log_total || rows.length)}건` + (r.log_total > rows.length ? ` (처음 ${rows.length}건, 전체는 변경 로그)` : '');
  $('res-chg').replaceChildren(...rows.map(c => {
    const tr = document.createElement('tr');
    tr.append(td(c.kind, 'st', '구분'), td(c.sheet, '', '시트'), td(c.cell, '', '칸'), td(c.label, '', '행 이름'), td(fmt(c.orig), '', '원래'), td(fmt(c.new), '', '변경'));
    return tr;
  }));

  $('res-sum').replaceChildren(...r.summary.map(x => {
    const tr = document.createElement('tr');
    tr.append(td(x.category), td(fmt(x.ok)), td(fmt(x.ng), x.ng ? 'ng' : ''), td(fmt(x.check), x.check ? 'ck' : ''), td(fmt(x.skip), x.skip ? 'sk' : ''));
    return tr;
  }));

  const det = r.details || [];
  const fresh = det.filter(d => d.new).length;
  $('det-h').textContent = det.length ? `살펴볼 항목 ${det.length}건` + (fresh ? ` (이번 수정으로 생김 ${fresh}건)` : '') : '살펴볼 항목 없음';
  $('det-box').hidden = !det.length;
  $('res-det').replaceChildren(...det.map(d => {
    const tr = document.createElement('tr');
    const st = td(d.status, (d.status === '불일치' ? 'ng' : 'ck') + ' st', '결과');
    if (d.new) { const b = document.createElement('span'); b.className = 'tag'; b.textContent = '이번 수정'; st.append(b); }
    tr.append(st, td(d.category, '', '구분'), td(d.item + (d.note ? ` (${d.note})` : ''), '', '항목'),
      td(fmt(d.expected), 'n', '계산'), td(fmt(d.actual), 'n', '표시'), td(fmt(d.diff), 'n', '차이'));
    return tr;
  }));
}

/* ---------- DSD → 엑셀 ---------- */
$('file-x').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = '';
  if (!f || busy) return;
  error('');
  const bad = checkFile(f, /\.dsd$/i, 'DSD(.dsd)');
  if (bad) { error(bad); return; }
  $('name-x').textContent = f.name; $('drop-x').classList.add('has');
  setBusy(true);
  try {
    await ensureEngine();
    status(`${f.name} 변환 중…`, null);
    const buf = await f.arrayBuffer();
    const m = await call({ type: 'toExcel', dsd: buf, name: f.name }, [buf]);
    if (!m.res.ok) { error('변환하지 못했습니다. ' + m.res.error); return; }
    const r = m.res;
    keep('tab-x', {
      title: f.name, res: r,
      line: `재무제표 ${r.statements}개 · 주석 ${r.notes}개`,
      next: "다음: 엑셀을 고친 뒤 '엑셀 → DSD'에 이 DSD와 함께 넣으세요. 엑셀의 '사용법' 시트에 지킬 것이 있습니다.",
      dls: [dl('엑셀 받기', stem(f.name) + '.xlsx', m.files.xlsx, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', true)],
    });
  } catch (err) { error(err.cancel ? '중지했습니다.' : '변환하지 못했습니다. ' + err.message); }
  finally { status(''); setBusy(false); }
});

/* ---------- 엑셀 → DSD ---------- */
const pick = { d1: null, d2: null };
function onPick(key, re, kind) {
  $('file-' + key).addEventListener('change', e => {
    const f = e.target.files[0]; e.target.value = '';
    if (!f || busy) return;
    error('');
    const bad = checkFile(f, re, kind);
    if (bad) { error(bad); return; }
    pick[key] = f; $('name-' + key).textContent = f.name; $('drop-' + key).classList.add('has');
    $('run-d').disabled = !(pick.d1 && pick.d2);
    // 미리 실행 환경을 받아 둔다. 실패하면 여기서 알리고, 'DSD 만들기'를 누르면 다시 시도한다
    ensureEngine().then(() => { if (!busy) status(''); }, err => { status(''); error(err.message); });
  });
}
onPick('d1', /\.dsd$/i, 'DSD(.dsd)');
onPick('d2', /\.xlsx$/i, '엑셀(.xlsx)');
$('run-d').onclick = async () => {
  if (busy) return;
  error('');
  setBusy(true);
  const d1 = pick.d1, d2 = pick.d2;
  try {
    await ensureEngine();
    status('DSD 만드는 중…', null);
    const [a, b] = await Promise.all([d1.arrayBuffer(), d2.arrayBuffer()]);
    const m = await call({ type: 'toDsd', dsd: a, xlsx: b }, [a, b]);
    if (!m.res.ok) { error('DSD를 만들지 못했습니다. ' + m.res.error); return; }
    const r = m.res, base = stem(d2.name) + '_edited';
    const dls = [dl('DSD 받기', base + '.dsd', m.files.dsd, 'application/octet-stream', true)];
    if (m.files.log) dls.push(dl('변경 로그 받기', base + '.log.xlsx', m.files.log, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'));
    const ch = r.changes.map(c => `${c.kind} ${c.count}건`).join(', ');
    keep('tab-d', {
      title: base + '.dsd', res: r, dls,
      line: r.identical ? '고친 곳이 없어 원본과 내용이 같습니다.' : `원본 ${d1.name}에 반영 · 변경: ${ch}`,
      next: '다음: 받은 DSD를 DART 편집기에서 열어 검증한 뒤 제출하세요.',
    });
  } catch (err) { error(err.cancel ? '중지했습니다.' : 'DSD를 만들지 못했습니다. ' + err.message); }
  finally { status(''); setBusy(false); }
};
}
