// © 2026 티쳐무 · 모든 권리 보유 — 녹음 → 엑셀 받아쓰기 화면
// 화면은 서버(app.py)에 묻고 보여 주기만 한다. 받아쓰기는 서버가 뒤에서 한다.
// 받아쓰는 동안 1초마다 /api/status 를 읽어 진행 막대와 표를 고친다.

const $ = (id) => document.getElementById(id);
const state = {
  folder: '', files: [], picked: new Set(),
  promptKind: '없음', model: 'large-v3-turbo', prompts: {}, models: [],
  polling: null, lastPhase: '',
};

// ---------- 작은 도우미 ----------
async function api(path, body) {
  const opt = body === undefined ? {} : {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'X-App': 'voice-to-excel' },
    body: JSON.stringify(body),
  };
  let res;
  try { res = await fetch(path, opt); } catch (e) {
    throw new Error('서버와 연결이 끊겼습니다. 실행.bat 창이 켜져 있는지 보세요.');
  }
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || `서버 오류 (${res.status})`);
  return data;
}

function toast(text, ms = 3200) {
  const t = $('toast');
  t.textContent = text; t.hidden = false;
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => { t.hidden = true; }, ms);
}

function el(tag, attrs = {}, ...kids) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === 'class') e.className = v;
    else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
    else e.setAttribute(k, v);
  }
  for (const k of kids) if (k !== null && k !== undefined && k !== false) e.append(k);
  return e;
}

// 초 → 「1시간 5분」 / 「4분 12초」
function hms(sec) {
  if (sec == null) return '—';
  const s = Math.round(sec), h = Math.floor(s / 3600), m = Math.floor(s % 3600 / 60), r = s % 60;
  if (h) return `${h}:${String(m).padStart(2, '0')}:${String(r).padStart(2, '0')}`;
  return `${m}:${String(r).padStart(2, '0')}`;
}
function roughly(sec) {
  if (sec == null) return '';
  const m = Math.round(sec / 60);
  if (m < 1) return '1분 안쪽';
  if (m < 60) return `약 ${m}분`;
  return `약 ${Math.floor(m / 60)}시간 ${m % 60}분`;
}

// ---------- ① 폴더 ----------
async function browse() {
  $('browse').disabled = true;
  try {
    const r = await api('/api/pick', { initial: $('folder').value.trim() });
    if (r.folder) { $('folder').value = r.folder; await load(); }
  } catch (e) { toast(e.message); }
  finally { $('browse').disabled = false; }
}

async function load() {
  const folder = $('folder').value.trim().replace(/^"|"$/g, '');
  if (!folder) { toast('녹음 폴더 경로를 넣어 주세요.'); return; }
  $('load').disabled = true;
  $('summary').textContent = '녹음을 찾는 중…';
  $('listWrap').hidden = false;
  try {
    const r = await api('/api/scan', { folder, recursive: $('recursive').checked });
    state.folder = r.folder;
    state.files = r.files;
    // 처음에는 아직 받아쓰지 않은 파일만 고른다(이미 받아쓴 것도 엑셀에는 들어가게 하려면 「모두 고르기」)
    state.picked = new Set(r.files.filter((f) => !f.done).map((f) => f.rel));
    if (state.picked.size === 0) state.picked = new Set(r.files.map((f) => f.rel));
    $('xlsx').value = r.xlsx;
    if (!r.files.length) toast('이 폴더에서 녹음 파일을 찾지 못했습니다.');
    drawRows();
  } catch (e) {
    toast(e.message);
    state.files = []; drawRows();
  } finally { $('load').disabled = false; }
}

function badge(f, live) {
  const s = live ? live.state : (f.done ? 'done' : 'new');
  const map = {
    new: ['b-new', '새 파일'], waiting: ['b-new', '기다리는 중'], done: ['b-done', '✔ 받아씀'],
    skipped: ['b-skip', '✔ 전에 받아씀'], working: ['b-work', '받아쓰는 중'], error: ['b-err', '⚠ 못 읽음'],
  };
  const [cls, text] = map[s] || map.new;
  const b = el('span', { class: `badge ${cls}` }, text);
  if (live && live.error) b.title = live.error;
  return b;
}

function drawRows(liveFiles) {
  const tbody = $('rows');
  tbody.replaceChildren();
  const live = new Map((liveFiles || []).map((f) => [f.rel, f]));
  const busy = !!liveFiles;
  for (const f of state.files) {
    const on = state.picked.has(f.rel);
    const box = el('input', { type: 'checkbox' });
    box.checked = on;
    box.disabled = busy;
    box.addEventListener('change', () => {
      if (box.checked) state.picked.add(f.rel); else state.picked.delete(f.rel);
      drawRows();
    });
    const name = el('td', {}, f.name, f.sub ? el('div', { class: 'subdir' }, `📁 ${f.sub}`) : null);
    const when = el('td', { title: `${f.recorded_from}에서 읽음` }, f.recorded,
      f.recorded_from === '파일 수정 시각' ? el('span', { class: 'subdir' }, ' *') : null);
    tbody.append(el('tr', { class: on ? '' : 'off' },
      el('td', { class: 'c' }, box), name, el('td', { class: 'r' }, hms(f.duration)),
      when, el('td', {}, badge(f, live.get(f.rel)))));
  }
  summarize();
}

function summarize() {
  const picked = state.files.filter((f) => state.picked.has(f.rel));
  const total = picked.reduce((a, f) => a + (f.duration || 0), 0);
  const todo = picked.filter((f) => !(f.done && $('skipDone').checked));
  const work = todo.reduce((a, f) => a + (f.duration || 0), 0);
  const speed = state.model === 'small' ? 0.35 : 1.0;
  const est = todo.length ? ` · 예상 ${roughly(work * speed)}` : ' · 모두 받아쓴 파일이라 엑셀만 만듭니다';
  $('summary').textContent = state.files.length
    ? `녹음 ${state.files.length}개 중 ${picked.length}개 고름 · 총 길이 ${hms(total)}${picked.length ? est : ''}`
    : '녹음 파일이 없습니다';
  $('start').disabled = picked.length === 0;
}

function selectBy(kind) {
  if (kind === 'all') state.picked = new Set(state.files.map((f) => f.rel));
  if (kind === 'new') state.picked = new Set(state.files.filter((f) => !f.done).map((f) => f.rel));
  if (kind === 'none') state.picked = new Set();
  drawRows();
}

// ---------- ② 설정 ----------
function drawPills() {
  const kinds = $('promptKinds');
  kinds.replaceChildren();
  for (const k of [...Object.keys(state.prompts), '직접 쓰기']) {
    kinds.append(el('button', {
      class: `pill ${state.promptKind === k ? 'on' : ''}`,
      onclick: () => {
        state.promptKind = k;
        if (k !== '직접 쓰기') $('prompt').value = state.prompts[k];
        else $('prompt').focus();
        drawPills();
      },
    }, k));
  }
  const models = $('models');
  models.replaceChildren();
  for (const m of state.models) {
    models.append(el('button', {
      class: `pill ${state.model === m.name ? 'on' : ''}`,
      onclick: () => { state.model = m.name; drawPills(); summarize(); },
    }, m.label, m.ready ? null : el('span', { class: 'tag' }, '처음 한 번 내려받음(인터넷 필요)')));
  }
}

// ---------- ③ 받아쓰기 ----------
async function start() {
  const files = state.files.filter((f) => state.picked.has(f.rel)).map((f) => f.rel);
  try {
    await api('/api/start', {
      folder: state.folder, files, model: state.model,
      promptKind: state.promptKind, prompt: $('prompt').value,
      xlsx: $('xlsx').value, skipDone: $('skipDone').checked,
    });
    showProgress();
  } catch (e) { toast(e.message); }
}

function setBusy(busy) {
  for (const id of ['folder', 'browse', 'load', 'recursive', 'prompt', 'xlsx', 'skipDone', 'start'])
    $(id).disabled = busy;
  document.querySelectorAll('.pill, .mini').forEach((b) => { b.disabled = busy; });
  if (!busy) summarize();
}

function showProgress() {
  $('step3').hidden = false;
  setBusy(true);
  $('step3').scrollIntoView({ behavior: 'smooth', block: 'start' });
  clearInterval(state.polling);
  state.polling = setInterval(poll, 1000);
  poll();
}

async function poll() {
  let s;
  try { s = await api('/api/status'); } catch (e) { toast(e.message); return; }
  if (s.phase === 'idle') { clearInterval(state.polling); setBusy(false); return; }

  // 다른 탭에서 시작했거나 새로 고침했으면 표를 서버 쪽 작업으로 맞춘다
  if (s.folder && s.folder !== state.folder) {
    state.folder = s.folder; $('folder').value = s.folder;
    state.files = s.files.map((f) => ({
      rel: f.rel, name: f.rel.split('/').pop(), sub: f.rel.split('/').slice(0, -1).join('/'),
      duration: f.duration, recorded: '', recorded_from: '', done: false,
    }));
    state.picked = new Set(s.files.map((f) => f.rel));
  }
  for (const f of s.files) {          // 받아쓴 뒤 알게 된 길이를 표에도
    const row = state.files.find((x) => x.rel === f.rel);
    if (row && !row.duration && f.duration) row.duration = f.duration;
  }

  const live = s.files;
  const known = live.filter((f) => f.duration).map((f) => f.duration);
  const avg = known.length ? known.reduce((a, b) => a + b, 0) / known.length : 600;
  let all = 0, got = 0;
  for (const f of live) {
    const d = f.duration || avg;
    all += d;
    if (f.state === 'done' || f.state === 'skipped' || f.state === 'error') got += d;
    else if (f.state === 'working') got += Math.min(d, f.pos);
  }
  const finished = live.filter((f) => ['done', 'skipped', 'error'].includes(f.state)).length;
  const ended = ['done', 'stopped', 'error'].includes(s.phase);
  $('barAll').style.width = `${ended && s.phase === 'done' ? 100 : (all ? 100 * got / all : 0)}%`;
  $('countText').textContent = `${finished} / ${live.length}개 끝남`;
  $('etaText').textContent = s.phase === 'working' && s.eta != null
    ? `남은 시간 ${roughly(s.eta)} (어림)` : `걸린 시간 ${roughly(s.elapsed)}`;

  const titles = { model: '모델을 준비하는 중', working: '받아쓰는 중', excel: '엑셀을 만드는 중',
    done: '끝났습니다', stopped: '멈췄습니다', error: '문제가 생겼습니다' };
  $('phaseTitle').textContent = titles[s.phase] || '';

  const cur = s.current >= 0 ? live[s.current] : null;
  $('nowBox').hidden = !cur;
  if (cur) {
    $('nowName').textContent = cur.rel;
    $('nowPos').textContent = `${hms(cur.pos)} / ${hms(cur.duration)}`;
    $('barNow').style.width = `${cur.duration ? 100 * cur.pos / cur.duration : 0}%`;
    $('recent').replaceChildren(...(s.recent.length ? s.recent : ['(첫 문장을 기다리는 중…)'])
      .map((t) => el('p', {}, t)));
  }

  const msg = $('message');
  msg.textContent = s.message;
  msg.className = `message ${s.phase === 'error' ? 'err' : (s.phase === 'done' ? 'ok' : '')}`;
  const errs = live.filter((f) => f.state === 'error');
  if (ended && errs.length) msg.textContent += ` 읽지 못한 녹음 ${errs.length}개는 표에 ⚠ 로 표시했습니다(마우스를 올리면 까닭).`;

  $('stop').hidden = ended;
  $('stop').disabled = !!state.stopping;
  $('openXlsx').hidden = $('openDir').hidden = !s.xlsx;
  $('again').hidden = !ended;
  drawRows(live);
  document.querySelectorAll('#rows input').forEach((b) => { b.disabled = true; });

  if (ended) {
    clearInterval(state.polling);
    state.stopping = false;
    if (state.lastPhase !== s.phase && s.phase === 'done') toast('받아쓰기를 마쳤습니다. 📊 엑셀 열기를 누르세요.', 5000);
  }
  state.lastPhase = s.phase;
}

async function stop() {
  state.stopping = true;
  $('stop').disabled = true;
  $('message').textContent = '지금 문장까지만 받아쓰고 멈춥니다…';
  try { await api('/api/stop', {}); } catch (e) { toast(e.message); }
}

async function again() {
  $('step3').hidden = true;
  setBusy(false);
  if (state.folder) await load();   // 받아쓴 상태를 다시 읽어 「✔ 받아씀」 으로 보이게
  $('folder').focus();
}

async function openIt(what) {
  try { await api('/api/open', { what }); } catch (e) { toast(e.message); }
}

async function quit() {
  try {
    await api('/api/quit', {});
    document.body.replaceChildren(el('main', {}, el('section', { class: 'card' },
      el('h2', {}, '끝냈습니다'), el('p', {}, '이 창을 닫아도 됩니다. 다시 쓰려면 실행.bat 을 누르세요.'))));
  } catch (e) { toast(e.message); }
}

// ---------- 시작 ----------
async function init() {
  $('browse').onclick = browse;
  $('load').onclick = load;
  $('folder').addEventListener('keydown', (e) => { if (e.key === 'Enter') load(); });
  $('recursive').onchange = () => { if (state.folder) load(); };
  $('skipDone').onchange = summarize;
  $('prompt').addEventListener('input', () => {
    if (state.promptKind !== '직접 쓰기') { state.promptKind = '직접 쓰기'; drawPills(); }
  });
  document.querySelectorAll('[data-sel]').forEach((b) => { b.onclick = () => selectBy(b.dataset.sel); });
  $('start').onclick = start;
  $('stop').onclick = stop;
  $('again').onclick = again;
  $('openXlsx').onclick = () => openIt('xlsx');
  $('openDir').onclick = () => openIt('folder');
  $('quit').onclick = quit;

  try {
    const info = await api('/api/info');
    state.prompts = info.prompts;
    state.models = info.models;
    $('prompt').value = state.prompts[state.promptKind] || '';
    drawPills();
    const s = await api('/api/status');
    if (s.running || ['done', 'stopped', 'error'].includes(s.phase)) showProgress();
  } catch (e) { toast(e.message, 8000); }
}
init();
