'use strict';
/* 가계부 — offline PWA. All data lives in this phone's localStorage; the Excel export is the backup. */

const KEY = 'gagyebu.v1';
const HEADERS = ['날짜', '유형', '카테고리', '금액', '결제수단', '메모', '별점', '한줄평'];
const TYPES = ['지출', '수입'];
const PLACE_HEADERS = ['장소', '주소', '장소분류', '위도', '경도'];
// Kakao JavaScript key for place search. It is public by design: Kakao only honours it on the
// web domains registered for it in the Kakao Developers console. Empty = remote search off;
// places already used are still searchable offline.
let KAKAO_JS_KEY = '315a98a79918d9965c040f17b03ea007';

// Display-only emoji per category (never exported). Editable in 설정; unknown names get FALLBACK_ICON.
const DEFAULT_ICONS = {
  '식비': '🍚', '카페/간식': '☕', '술자리': '🍺', '주거/통신': '🏠', '생활용품': '🧴', '교통': '🚌',
  '의료/건강': '💊', '문화/여가': '🎬', '구독': '📺', '의류/미용': '👕', '교육': '📚', '경조사': '💐', '기타': '📦',
  '급여': '💰', '용돈': '💵', '부수입': '💼', '이자': '🏦', '환급': '↩️', '기타수입': '➕',
};
const FALLBACK_ICON = '🏷️';

// Seeded from config/master.json; editable afterwards in 설정.
const DEFAULT_SETTINGS = {
  categories: [
    ['식비', '지출'], ['카페/간식', '지출'], ['술자리', '지출'], ['주거/통신', '지출'], ['생활용품', '지출'],
    ['교통', '지출'], ['의료/건강', '지출'], ['문화/여가', '지출'], ['구독', '지출'], ['의류/미용', '지출'],
    ['교육', '지출'], ['경조사', '지출'], ['기타', '지출'],
    ['급여', '수입'], ['용돈', '수입'], ['부수입', '수입'], ['이자', '수입'], ['환급', '수입'], ['기타수입', '수입'],
  ].map(([name, type]) => ({ name, type, icon: DEFAULT_ICONS[name] })),
  methods: ['현금', '체크카드-국민', '체크카드-토스', '신용카드', '계좌이체', '기타'],
  targets: { '체크카드-국민': 200000 },
  lastMethod: '체크카드-국민',
};

// ------------------------------------------------------------------ storage
function load() {
  try {
    const d = JSON.parse(localStorage.getItem(KEY));
    if (d && Array.isArray(d.tx)) {
      d.settings = Object.assign(structuredClone(DEFAULT_SETTINGS), d.settings || {});
      d.meta = d.meta || {};
      // stores saved before icons existed: give every category its default icon
      for (const c of d.settings.categories) if (!c.icon) c.icon = DEFAULT_ICONS[c.name] || FALLBACK_ICON;
      return d;
    }
  } catch (_) { /* fall through to a fresh store */ }
  return { tx: [], settings: structuredClone(DEFAULT_SETTINGS), meta: {} };
}
let db = load();
function persist() {
  try {
    localStorage.setItem(KEY, JSON.stringify(db));
  } catch (e) {
    alert('저장 공간이 부족해 저장하지 못했습니다. 설정에서 엑셀로 백업해 주세요.');
    throw e;
  }
}
const S = () => db.settings;

// ------------------------------------------------------------------ utils
const $ = sel => document.querySelector(sel);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = n => Math.round(n).toLocaleString('ko-KR');
const won = n => fmt(n) + '원';
const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const pad = n => String(n).padStart(2, '0');
const isoOf = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const today = () => isoOf(new Date());
const ymOf = iso => iso.slice(0, 7);
const addMonths = (ym, n) => {
  const [y, m] = ym.split('-').map(Number);
  const t = y * 12 + (m - 1) + n;
  return `${Math.floor(t / 12)}-${pad(t % 12 + 1)}`;
};
const WD = ['일', '월', '화', '수', '목', '금', '토'];
function dateLabel(iso) {
  const t = today();
  if (iso === t) return '오늘';
  const y = new Date(); y.setDate(y.getDate() - 1);
  if (iso === isoOf(y)) return '어제';
  const [yy, m, d] = iso.split('-').map(Number);
  const wd = WD[new Date(yy, m - 1, d).getDay()];
  return (String(yy) === t.slice(0, 4) ? '' : `${yy}년 `) + `${m}월 ${d}일 (${wd})`;
}
const ymLabel = ym => `${ym.slice(0, 4)}년 ${Number(ym.slice(5))}월`;
const shortWon = v => {
  const a = Math.abs(v);
  if (a >= 1e8) return (v / 1e8).toFixed(a >= 1e9 ? 0 : 1).replace(/\.0$/, '') + '억';
  if (a >= 1e4) return +(v / 1e4).toFixed(a >= 1e5 ? 0 : 1) + '만';
  if (a >= 1e3) return Math.round(v / 1e3) + '천';
  return String(v);
};
const dedupeKey = t => `${t.date}|${Math.round(t.amount)}|${t.type}|${(t.memo || '').trim()}`;
const sortTx = (a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : (a.ts || 0) - (b.ts || 0);
// Read-only 5-star row (half stars supported), same yellow as the entry form's stars.
function starRow(r) {
  if (!r) return '';
  let h = `<span class="star-row" aria-label="별점 ${r}점">`;
  for (let i = 1; i <= 5; i++) h += `<span>★<span class="fill" style="width:${r >= i ? 100 : r >= i - 0.5 ? 50 : 0}%">★</span></span>`;
  return h + '</span>';
}

let toastTimer;
function toast(msg, action) {
  const el = $('#toast');
  el.innerHTML = esc(msg) + (action ? `<button id="toast-act">${esc(action.label)}</button>` : '');
  if (action) $('#toast-act').onclick = () => { el.classList.remove('show'); action.fn(); };
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), action ? 4500 : 2200);
}

// ------------------------------------------------------------------ queries
const inMonth = ym => db.tx.filter(t => t.date.startsWith(ym));
const sumOf = (rows, type) => rows.reduce((s, t) => s + (t.type === type ? t.amount : 0), 0);
function groupSum(rows, key, type) {
  const m = new Map();
  for (const t of rows) if (t.type === type) m.set(t[key], (m.get(t[key]) || 0) + t.amount);
  return m;
}
const categoriesFor = type => S().categories.filter(c => c.type === type).map(c => c.name);
function catIcon(name, type) {
  const cs = S().categories;
  const c = cs.find(x => x.name === name && (!type || x.type === type)) || cs.find(x => x.name === name);
  return (c && c.icon) || DEFAULT_ICONS[name] || FALLBACK_ICON;
}
const catLabel = (name, type) => `${catIcon(name, type)} ${esc(name)}`;

// ------------------------------------------------------------------ ui state
const ui = { tab: 'entry', month: ymOf(today()), year: Number(today().slice(0, 4)), cat: '', q: '' };
let form;
function blankForm(keep = {}) {
  return {
    id: null, type: keep.type || '지출', date: keep.date || today(), amount: '', neg: false,
    category: null, method: S().lastMethod && S().methods.includes(S().lastMethod) ? S().lastMethod : S().methods[0],
    memo: '', rating: null, comment: '', catTouched: false, extra: false, place: null, photos: [],
  };
}
form = blankForm();

function show(tab) {
  if (sheet.open) closeSheet();
  if (viewer.open) closeViewer();
  ui.tab = tab;
  document.querySelectorAll('nav.tabs button').forEach(b =>
    b.dataset.tab === tab ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current'));
  document.querySelectorAll('.view').forEach(v => v.hidden = v.id !== 'view-' + tab);
  render();
  window.scrollTo(0, 0);
}
function render() {
  ({ entry: renderEntry, list: renderList, calendar: renderCalendar, stats: renderStats, year: renderYear, settings: renderSettings })[ui.tab]();
}

// ------------------------------------------------------------------ entry
function memoHistory(type) {
  // memo -> most recent {category, method, count}
  const m = new Map();
  for (const t of db.tx) {
    if (t.type !== type || !t.memo) continue;
    const e = m.get(t.memo) || { count: 0, date: '' };
    e.count++;
    if (t.date >= e.date) Object.assign(e, { date: t.date, category: t.category, method: t.method });
    m.set(t.memo, e);
  }
  return m;
}

function starsHtml(r) {
  let h = '<span class="stars" data-act="stars">';
  for (let i = 1; i <= 5; i++) {
    const fill = r >= i ? 100 : r >= i - 0.5 ? 50 : 0;
    h += `<span>★<span class="fill" style="width:${fill}%">★</span></span>`;
  }
  return h + '</span>';
}

function renderEntry() {
  const f = form;
  const memos = [...memoHistory(f.type).entries()].sort((a, b) => b[1].count - a[1].count).slice(0, 40);
  const showExtra = f.extra || f.rating || f.comment || f.photos.length;

  $('#view-entry').innerHTML = `
    ${f.id ? `<div class="edit-banner">거래 수정 중<span class="spacer"></span><button class="btn" style="padding:4px 10px" data-act="cancel-edit">취소</button></div>` : ''}
    <div class="row">
      <div class="seg">${TYPES.map(t => `<button class="t-${t}" data-act="type" data-v="${t}" aria-pressed="${f.type === t}">${t}</button>`).join('')}</div>
      <span class="spacer"></span>
      <label class="date-btn"><span id="date-text">${dateLabel(f.date)}</span><input type="date" id="f-date" value="${f.date}"></label>
    </div>
    <div class="amount" id="amount"></div>
    <button class="field pick" data-act="open-sheet" data-kind="cat"><label>카테고리</label><span class="pick-val" id="cat-val"></span><span class="chev">›</span></button>
    <button class="field pick" data-act="open-sheet" data-kind="method"><label>결제수단</label><span class="pick-val" id="method-val"></span><span class="chev">›</span></button>
    <div class="field"><label for="f-memo">메모</label>
      <input type="text" id="f-memo" list="memo-list" value="${esc(f.memo)}" placeholder="어디서 · 무엇을" autocomplete="off" enterkeyhint="done">
      <datalist id="memo-list">${memos.map(([m]) => `<option value="${esc(m)}">`).join('')}</datalist>
    </div>
    <div class="field"><label>장소</label><div id="place-box" class="place-box"></div></div>
    <div id="place-results"></div>
    ${showExtra ? `
    <div class="field"><label>별점</label><span id="stars">${starsHtml(f.rating)}</span>
      <span class="caption" id="rating-text">${f.rating ? f.rating + '점' : ''}</span><span class="spacer"></span>
      <button class="icon-btn" data-act="clear-rating" style="font-size:14px">지우기</button></div>
    <div class="field"><label for="f-comment">한줄평</label>
      <input type="text" id="f-comment" value="${esc(f.comment)}" placeholder="가성비 좋았음, 또 갈 듯…" enterkeyhint="done"></div>
    <div class="field"><label>사진</label><div id="photo-box" class="photo-box"></div></div>`
    : `<div class="field"><button class="icon-btn" style="font-size:13px;padding:2px 0" data-act="extra">＋ 별점 · 한줄평 · 사진</button></div>`}
    <div class="keypad">
      ${['1', '2', '3', '4', '5', '6', '7', '8', '9', '00', '0', '⌫'].map(k => `<button data-act="key" data-v="${k}">${k}</button>`).join('')}
    </div>
    <div class="save-row">
      ${f.id ? '<button class="btn danger" data-act="delete">삭제</button>' : ''}
      <button class="btn primary" id="save-btn" data-act="save">${f.id ? '수정 완료' : '저장'}</button>
    </div>`;

  $('#f-date').onchange = e => { if (e.target.value) { f.date = e.target.value; $('#date-text').textContent = dateLabel(f.date); } };
  const memo = $('#f-memo');
  memo.oninput = () => {
    f.memo = memo.value;
    const hit = memoHistory(f.type).get(f.memo.trim());
    if (hit && !f.catTouched) {
      if (categoriesFor(f.type).includes(hit.category)) f.category = hit.category;
      if (S().methods.includes(hit.method)) f.method = hit.method;
      patchEntry();
    }
  };
  memo.onkeydown = e => { if (e.key === 'Enter') memo.blur(); };
  const cm = $('#f-comment');
  if (cm) { cm.oninput = () => { f.comment = cm.value; }; cm.onkeydown = e => { if (e.key === 'Enter') cm.blur(); }; }
  renderPlaceBox();
  renderPhotoBox();
  patchEntry();
}

// ------------------------------------------------------------------ picker sheet
// Category / payment method are one-line fields; tapping one slides a list up from the bottom.
// The sheet takes a history entry so the phone's back button closes it instead of leaving the app.
const sheet = { kind: null, open: false };

function sheetItems(kind) {
  const f = form;
  if (kind === 'cat') {
    const cats = categoriesFor(f.type);
    if (f.category && !cats.includes(f.category)) cats.push(f.category);
    return { title: f.type + ' 카테고리', items: cats, current: f.category };
  }
  const methods = [...S().methods];
  if (f.method && !methods.includes(f.method)) methods.push(f.method);
  return { title: '결제수단', items: methods, current: f.method };
}

function openSheet(kind) {
  const { title, items, current } = sheetItems(kind);
  const el = $('#sheet');
  el.querySelector('.sheet-title').textContent = title;
  const list = el.querySelector('.sheet-list');
  list.innerHTML = items.map(v => `<button class="sheet-item" data-act="pick-sheet" data-v="${esc(v)}" aria-pressed="${v === current}">
      <span>${kind === 'cat' ? catLabel(v, form.type) : esc(v)}</span>${v === current ? '<span class="check">✓</span>' : ''}</button>`).join('');
  sheet.kind = kind;
  sheet.open = true;
  el.hidden = false;
  document.body.style.overflow = 'hidden';
  history.pushState({ sheet: true }, '');
  requestAnimationFrame(() => {
    el.classList.add('open');
    const sel = list.querySelector('[aria-pressed="true"]');
    list.scrollTop = sel ? sel.offsetTop - list.clientHeight / 2 + sel.offsetHeight / 2 : 0;
  });
}

function hideSheet() {
  if (!sheet.open) return;
  sheet.open = false;
  const el = $('#sheet');
  el.classList.remove('open');
  el.querySelector('.sheet-panel').style.transform = '';
  document.body.style.overflow = '';
  setTimeout(() => { if (!sheet.open) el.hidden = true; }, 220);
}

// Close through history when we pushed an entry, so back-stack and UI stay in step.
function closeSheet() {
  if (!sheet.open) return;
  if (history.state && history.state.sheet) history.back(); else hideSheet();
}
window.addEventListener('popstate', hideSheet);

function pickFromSheet(v) {
  if (sheet.kind === 'cat') { form.category = v; form.catTouched = true; }
  else form.method = v;
  patchEntry();
  closeSheet();
}

// Drag the panel down to dismiss (only when the list is scrolled to its top).
(function sheetDrag() {
  let startY = null, dy = 0;
  document.addEventListener('touchstart', e => {
    const panel = e.target.closest && e.target.closest('.sheet-panel');
    if (!panel || !sheet.open) return;
    const list = panel.querySelector('.sheet-list');
    if (list.contains(e.target) && list.scrollTop > 0) return;
    startY = e.touches[0].clientY; dy = 0;
  }, { passive: true });
  document.addEventListener('touchmove', e => {
    if (startY === null) return;
    dy = Math.max(0, e.touches[0].clientY - startY);
    $('#sheet .sheet-panel').style.transform = dy ? `translateY(${dy}px)` : '';
  }, { passive: true });
  document.addEventListener('touchend', () => {
    if (startY === null) return;
    startY = null;
    if (dy > 90) closeSheet(); else $('#sheet .sheet-panel').style.transform = '';
  });
})();

function patchEntry() {
  const f = form;
  const a = $('#amount');
  a.className = 'amount' + (f.amount ? '' : ' empty') + (f.amount ? (f.type === '수입' ? ' inc' : ' exp') : '');
  a.innerHTML = `${f.neg ? '−' : ''}${f.amount ? fmt(Number(f.amount)) : '0'}<small>원</small>`;
  const cv = $('#cat-val'), mv = $('#method-val');
  cv.textContent = f.category ? `${catIcon(f.category, f.type)} ${f.category}` : '선택하세요';
  cv.classList.toggle('empty', !f.category);
  mv.textContent = f.method || '선택하세요';
  mv.classList.toggle('empty', !f.method);
  $('#save-btn').disabled = !(Number(f.amount) > 0 && f.category);
  const st = $('#stars');
  if (st) { st.innerHTML = starsHtml(f.rating); $('#rating-text').textContent = f.rating ? f.rating + '점' : ''; }
}

function saveForm() {
  const f = form;
  const amount = Number(f.amount) * (f.neg ? -1 : 1);
  if (!amount || !f.category) return;
  const tx = {
    id: f.id || newId(), date: f.date, type: f.type, category: f.category, amount,
    method: f.method || '', memo: f.memo.trim(), rating: f.rating || null, comment: f.comment.trim(),
    place: f.place || null,
    ...(f.photos.length ? { photos: [...f.photos] } : {}),
    ts: f.id ? (db.tx.find(t => t.id === f.id)?.ts || Date.now()) : Date.now(),
  };
  if (f.id) {
    db.tx = db.tx.map(t => t.id === f.id ? tx : t);
    persist();
    toast('수정했습니다');
    form = blankForm();
    ui.month = ymOf(tx.date);
    show('list');
    return;
  }
  db.tx.push(tx);
  S().lastMethod = tx.method;
  persist();
  if (navigator.vibrate) navigator.vibrate(15);
  toast(`${tx.category} ${won(tx.amount)} 저장`, {
    label: '되돌리기', fn: () => { db.tx = db.tx.filter(t => t.id !== tx.id); persist(); render(); toast('취소했습니다'); },
  });
  form = blankForm({ type: f.type, date: f.date });
  resetPlaceSearch();
  renderEntry();
}

function startEdit(id) {
  const t = db.tx.find(x => x.id === id);
  if (!t) return;
  form = {
    id: t.id, type: t.type, date: t.date, amount: String(Math.abs(t.amount)), neg: t.amount < 0,
    category: t.category, method: t.method, memo: t.memo || '', rating: t.rating || null,
    comment: t.comment || '', catTouched: true, extra: false, place: t.place || null, photos: [...(t.photos || [])],
  };
  resetPlaceSearch();
  show('entry');
}

// ------------------------------------------------------------------ places
const placeAddress = p => p.roadAddress || p.address || '';
const placeKey = p => p.name + '|' + placeAddress(p);
const squash = s => String(s || '').replace(/\s+/g, '').toLowerCase();

// Places already used, most frequent first, with the category/method last used there.
function placeHistory() {
  const m = new Map();
  for (const t of db.tx) {
    if (!t.place || !t.place.name) continue;
    const k = placeKey(t.place);
    const e = m.get(k) || { place: t.place, count: 0, date: '' };
    e.count++;
    if (t.date >= e.date) Object.assign(e, { date: t.date, place: t.place, type: t.type, category: t.category, method: t.method });
    m.set(k, e);
  }
  return [...m.values()].sort((a, b) => b.count - a.count || (a.date < b.date ? 1 : -1));
}

const placeKind = p => String(p.category || '').split('>').pop().trim();

// The Kakao Maps SDK is loaded lazily, on the first search, so the app itself stays offline-capable.
let kakaoReady = null;
function loadKakao() {
  if (window.kakao?.maps?.services) return Promise.resolve();
  if (kakaoReady) return kakaoReady;
  kakaoReady = new Promise((resolve, reject) => {
    const el = document.createElement('script');
    el.src = `https://dapi.kakao.com/v2/maps/sdk.js?appkey=${KAKAO_JS_KEY}&libraries=services&autoload=false`;
    const timer = setTimeout(() => reject(new Error('timeout')), 10000);
    el.onload = () => window.kakao.maps.load(() => { clearTimeout(timer); resolve(); });
    el.onerror = () => { clearTimeout(timer); reject(new Error('sdk')); };
    document.head.appendChild(el);
  }).catch(e => { kakaoReady = null; throw e; });   // let a later search retry the load
  return kakaoReady;
}

async function kakaoSearch(q) {
  await loadKakao();
  const S = window.kakao.maps.services;
  return new Promise((resolve, reject) => {
    new S.Places().keywordSearch(q, (data, status) => {
      if (status === S.Status.ZERO_RESULT) return resolve([]);
      if (status !== S.Status.OK) return reject(new Error(String(status)));
      resolve(data.map(d => ({
        name: d.place_name, category: d.category_name || '',
        address: d.address_name || '', roadAddress: d.road_address_name || '',
        lat: Number(d.y) || null, lng: Number(d.x) || null,
      })));
    }, { size: 10 });
  });
}

const placeSearch = { q: '', results: [], status: '', seq: 0, timer: null };
function resetPlaceSearch() {
  clearTimeout(placeSearch.timer);
  placeSearch.seq++;
  Object.assign(placeSearch, { q: '', results: [], status: '' });
}

function renderPlaceBox() {
  const box = $('#place-box');
  if (!box) return;
  const p = form.place;
  if (p) {
    box.innerHTML = `<div class="place-chip"><div class="place-main">
        <div class="place-name">📍 ${esc(p.name)}</div><div class="sub">${esc(placeAddress(p))}</div></div>
      <button class="btn small" data-act="open-map">지도</button>
      <button class="icon-btn" data-act="clear-place" aria-label="장소 지우기">✕</button></div>`;
    $('#place-results').innerHTML = '';
    return;
  }
  box.innerHTML = `<input type="search" id="f-place" placeholder="가게 이름으로 검색 (선택)" autocomplete="off" enterkeyhint="search" value="${esc(placeSearch.q)}">`;
  const inp = $('#f-place');
  inp.oninput = () => searchPlaces(inp.value);
  inp.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); searchPlaces(inp.value, true); } };
  inp.onfocus = () => setTimeout(() => inp.scrollIntoView({ block: 'start', behavior: 'smooth' }), 250);
  renderPlaceResults();
}

function renderPlaceResults() {
  const el = $('#place-results');
  if (!el) return;
  const { results, status, q } = placeSearch;
  if (!q.trim() || form.place) { el.innerHTML = ''; return; }
  el.innerHTML = `<div class="place-results">${results.map((p, i) => `
      <button class="place-item" data-act="pick-place" data-i="${i}">
        <div class="place-name">${esc(p.name)}${p.recent ? '<span class="tag">최근</span>' : ''}</div>
        <div class="sub">${esc([placeKind(p), placeAddress(p)].filter(Boolean).join(' · '))}</div></button>`).join('')}
      ${status ? `<div class="place-status">${status}</div>` : ''}</div>`;
}

function searchPlaces(q, now = false) {
  placeSearch.q = q;
  const needle = squash(q);
  const local = needle ? placeHistory().filter(e => squash(e.place.name).includes(needle)).slice(0, 5)
    .map(e => ({ ...e.place, recent: true })) : [];
  placeSearch.results = local;
  clearTimeout(placeSearch.timer);
  const seq = ++placeSearch.seq;
  if (needle.length < 2) { placeSearch.status = ''; return renderPlaceResults(); }
  if (!KAKAO_JS_KEY) { placeSearch.status = local.length ? '' : '최근에 쓴 장소 중에는 없어요'; return renderPlaceResults(); }
  if (!navigator.onLine) { placeSearch.status = '인터넷에 연결되어 있지 않아 최근 장소만 보여요'; return renderPlaceResults(); }
  placeSearch.status = '찾는 중…';
  renderPlaceResults();
  placeSearch.timer = setTimeout(async () => {
    try {
      const remote = await kakaoSearch(q.trim());
      if (seq !== placeSearch.seq) return;   // a newer keystroke already took over
      const seen = new Set(local.map(placeKey));
      placeSearch.results = [...local, ...remote.filter(p => !seen.has(placeKey(p)))];
      placeSearch.status = placeSearch.results.length ? '' : '검색 결과가 없어요. 동네 이름을 붙여 보세요 (예: 천하일면 성대)';
    } catch (_) {
      if (seq !== placeSearch.seq) return;
      placeSearch.status = '장소 검색에 실패했어요 <button class="link-btn" data-act="retry-place">다시 시도</button>';
    }
    renderPlaceResults();
  }, now ? 0 : 450);
}

function pickPlace(p) {
  if (!p) return;
  const { recent, ...place } = p;
  const f = form;
  f.place = place;
  if (!f.memo.trim()) f.memo = place.name;
  const hit = placeHistory().find(e => placeKey(e.place) === placeKey(place) && e.type === f.type);
  if (hit && !f.catTouched) {
    if (categoriesFor(f.type).includes(hit.category)) f.category = hit.category;
    if (S().methods.includes(hit.method)) f.method = hit.method;
  }
  resetPlaceSearch();
  renderEntry();
}

// Open the exact spot in the Naver Map app; Chrome falls back to the web map if it isn't installed.
function mapUrl(p, android) {
  const web = 'https://map.naver.com/p/search/' + encodeURIComponent(p.name);
  if (!android || !p.lat || !p.lng) return web;
  return `intent://place?lat=${p.lat}&lng=${p.lng}&name=${encodeURIComponent(p.name)}&appname=io.github.simson86.kakyebu` +
    `#Intent;scheme=nmap;package=com.nhn.android.nmap;S.browser_fallback_url=${encodeURIComponent(web)};end`;
}
function openMap(p) {
  const android = /Android/i.test(navigator.userAgent);
  const url = mapUrl(p, android);
  if (android) location.href = url; else window.open(url, '_blank', 'noopener');
}

// ------------------------------------------------------------------ list
function monthPicker(act, label) {
  return `<div class="picker"><button class="icon-btn" data-act="${act}" data-v="-1">‹</button>
    <strong>${label}</strong><button class="icon-btn" data-act="${act}" data-v="1">›</button></div>`;
}

function backupNotice() {
  if (!db.tx.length) return '';
  const last = db.meta.lastBackup;
  const days = last ? Math.floor((Date.now() - last) / 864e5) : null;
  if (days !== null && days < 14) return '';
  return `<div class="notice"><span>${days === null ? '아직 백업한 적이 없어요.' : `마지막 백업이 ${days}일 전이에요.`} 데이터는 이 폰에만 저장돼요.</span>
    <span class="spacer"></span><button class="btn" style="padding:6px 10px;white-space:nowrap" data-act="export">백업</button></div>`;
}

// ------------------------------------------------------------------ photos
// Up to MAX_PHOTOS per transaction. Images are shrunk and kept in IndexedDB — localStorage holds
// only ~5 MB — and a transaction stores just their ids in tx.photos. Photos no transaction refers
// to (deleted rows, abandoned entries, removed thumbnails) are dropped on the next launch by
// gcPhotos(), which is also what makes 삭제 → 되돌리기 and 수정 → 취소 safe. gcPhotos() takes its
// "in use" snapshot synchronously and never touches photos stored during this session, so a row
// deleted (undo pending) or a photo stored but not yet attached can't be swept from under the user.
const MAX_PHOTOS = 3;
const PHOTO_MAX_SIDE = 1600;      // keeps receipt text readable at ~0.2–0.4 MB a photo
const PHOTO_QUALITY = 0.82;
let photoDbP = null;
function photoDb() {
  return photoDbP ||= new Promise((res, rej) => {
    const r = indexedDB.open('gagyebu-photos', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('photos');
    r.onsuccess = () => res(r.result);
    r.onerror = () => { photoDbP = null; rej(r.error); };
  });
}
async function photoStore(mode, fn) {
  const idb = await photoDb();
  return new Promise((res, rej) => {
    const tx = idb.transaction('photos', mode);
    const req = fn(tx.objectStore('photos'));
    tx.oncomplete = () => res(req && req.result);
    tx.onerror = tx.onabort = () => rej(tx.error);
  });
}
const sessionPhotos = new Set();
const putPhoto = (id, blob) => { sessionPhotos.add(id); return photoStore('readwrite', st => st.put(blob, id)); };
const getPhoto = id => photoStore('readonly', st => st.get(id));
const photoKeys = () => photoStore('readonly', st => st.getAllKeys());
const delPhotos = ids => photoStore('readwrite', st => { ids.forEach(id => st.delete(id)); });

const photoUrls = new Map();
async function photoUrl(id) {
  if (!photoUrls.has(id)) {
    const b = await getPhoto(id).catch(() => null);
    photoUrls.set(id, b ? URL.createObjectURL(b) : '');
  }
  return photoUrls.get(id);
}
// Fill <img data-photo="id"> placeholders after a render.
function hydratePhotos(root) {
  root.querySelectorAll('img[data-photo]:not([src])').forEach(async img => {
    const u = await photoUrl(img.dataset.photo);
    if (u) img.src = u; else img.classList.add('missing');
  });
}

async function shrinkPhoto(file) {
  let src;
  try { src = await createImageBitmap(file, { imageOrientation: 'from-image' }); }
  catch (_) {
    src = await new Promise((res, rej) => {
      const i = new Image();
      i.onload = () => res(i);
      i.onerror = () => rej(new Error('decode'));
      i.src = URL.createObjectURL(file);
    });
  }
  const w = src.naturalWidth || src.width, h = src.naturalHeight || src.height;
  const k = Math.min(1, PHOTO_MAX_SIDE / Math.max(w, h));
  const c = document.createElement('canvas');
  c.width = Math.round(w * k);
  c.height = Math.round(h * k);
  c.getContext('2d').drawImage(src, 0, 0, c.width, c.height);
  src.close?.();
  return new Promise((res, rej) => c.toBlob(b => b ? res(b) : rej(new Error('encode')), 'image/jpeg', PHOTO_QUALITY));
}

async function addPhotos(files) {
  const f = form;
  const room = MAX_PHOTOS - f.photos.length;
  if (files.length > room) toast(`사진은 거래당 ${MAX_PHOTOS}장까지예요`);
  for (const file of [...files].slice(0, room)) {
    try {
      const blob = await shrinkPhoto(file);
      const id = 'p' + newId();
      await putPhoto(id, blob);
      if (form !== f) return;           // the entry was left meanwhile; gcPhotos() drops the orphan
      f.photos.push(id);
      renderPhotoBox();
    } catch (e) {
      toast(e && e.name === 'QuotaExceededError' ? '저장 공간이 부족해 사진을 넣지 못했어요' : '이 사진은 열 수 없어요');
    }
  }
}

function renderPhotoBox() {
  const box = $('#photo-box');
  if (!box) return;
  box.innerHTML = form.photos.map((id, i) => `<span class="thumb">
      <img data-photo="${id}" alt="사진 ${i + 1}" data-act="photo-view" data-i="${i}">
      <button class="thumb-x" data-act="photo-rm" data-i="${i}" aria-label="사진 ${i + 1} 빼기">✕</button></span>`).join('') +
    (form.photos.length < MAX_PHOTOS
      ? `<button class="thumb add" data-act="photo-add" aria-label="사진 추가">📷<small>${form.photos.length}/${MAX_PHOTOS}</small></button>` : '');
  hydratePhotos(box);
}

async function gcPhotos() {
  const used = new Set([...db.tx.flatMap(t => t.photos || []), ...form.photos]);   // snapshot before any await
  try {
    const orphans = (await photoKeys()).filter(k => !used.has(k) && !sessionPhotos.has(k));
    if (orphans.length) await delPhotos(orphans);
  } catch (_) { /* IndexedDB unavailable: nothing to clean */ }
}

// ---- full-screen viewer: swipe between photos, pinch or double-tap to zoom, back button closes
const viewer = { open: false, n: 0, idx: 0, s: 1, x: 0, y: 0 };
function openViewer(ids, idx = 0) {
  if (!ids || !ids.length) return;
  const track = $('#viewer-track');
  track.innerHTML = ids.map((id, i) => `<div class="viewer-slide"><img data-photo="${id}" alt="사진 ${i + 1}" draggable="false"></div>`).join('');
  hydratePhotos(track);
  Object.assign(viewer, { open: true, n: ids.length });
  $('#viewer').hidden = false;
  document.body.style.overflow = 'hidden';
  history.pushState({ viewer: true }, '');
  resetZoom();
  track.scrollLeft = idx * track.clientWidth;
  setViewerIdx(idx);
}
function setViewerIdx(i) {
  viewer.idx = i;
  $('#viewer-count').textContent = viewer.n > 1 ? `${i + 1} / ${viewer.n}` : '';
}
function hideViewer() {
  if (!viewer.open) return;
  viewer.open = false;
  $('#viewer').hidden = true;
  $('#viewer-track').innerHTML = '';
  document.body.style.overflow = '';
}
function closeViewer() {
  if (!viewer.open) return;
  if (history.state && history.state.viewer) history.back(); else hideViewer();
}
window.addEventListener('popstate', hideViewer);

const curImg = () => $('#viewer-track').children[viewer.idx]?.firstElementChild;
function applyZoom() {
  const img = curImg();
  if (img) img.style.transform = viewer.s > 1 ? `translate(${viewer.x}px, ${viewer.y}px) scale(${viewer.s})` : '';
  $('#viewer-track').classList.toggle('zoomed', viewer.s > 1);
}
function resetZoom() {
  document.querySelectorAll('#viewer-track img').forEach(i => { i.style.transform = ''; });
  Object.assign(viewer, { s: 1, x: 0, y: 0 });
  $('#viewer-track').classList.remove('zoomed');
}
// keep the zoomed photo covering the screen instead of sliding off it
function clampPan() {
  const img = curImg();
  if (!img) return;
  const box = img.parentElement;
  const mx = Math.max(0, (img.offsetWidth * viewer.s - box.clientWidth) / 2);
  const my = Math.max(0, (img.offsetHeight * viewer.s - box.clientHeight) / 2);
  viewer.x = Math.min(mx, Math.max(-mx, viewer.x));
  viewer.y = Math.min(my, Math.max(-my, viewer.y));
}
(function viewerGestures() {
  const track = $('#viewer-track');
  let g = null, lastTap = 0, moved = false;
  // touch points relative to the screen centre, which is the photo's transform origin
  const rel = t => { const r = track.getBoundingClientRect(); return { x: t.clientX - (r.left + r.width / 2), y: t.clientY - (r.top + r.height / 2) }; };
  const mid = ts => { const a = rel(ts[0]), b = rel(ts[1]); return { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2, d: Math.hypot(a.x - b.x, a.y - b.y) || 1 }; };
  track.addEventListener('scroll', () => {
    if (viewer.s > 1 || !track.clientWidth) return;
    const i = Math.round(track.scrollLeft / track.clientWidth);
    if (i !== viewer.idx) { resetZoom(); setViewerIdx(i); }
  });
  track.addEventListener('touchstart', e => {
    moved = false;
    if (e.touches.length === 2) {
      g = { kind: 'pinch', m: mid(e.touches), s: viewer.s, x: viewer.x, y: viewer.y };
      e.preventDefault();
    } else if (e.touches.length === 1 && viewer.s > 1) {
      g = { kind: 'pan', p: rel(e.touches[0]), x: viewer.x, y: viewer.y };
    }
  }, { passive: false });
  track.addEventListener('touchmove', e => {
    moved = true;
    if (!g) return;
    e.preventDefault();
    if (g.kind === 'pinch' && e.touches.length === 2) {
      const m = mid(e.touches);
      const s = Math.min(4, Math.max(1, g.s * m.d / g.m.d));
      // keep the photo point that started under the fingers under them
      viewer.x = m.x - (g.m.x - g.x) * s / g.s;
      viewer.y = m.y - (g.m.y - g.y) * s / g.s;
      viewer.s = s;
    } else if (g.kind === 'pan' && e.touches.length === 1) {
      const p = rel(e.touches[0]);
      viewer.x = g.x + p.x - g.p.x;
      viewer.y = g.y + p.y - g.p.y;
      clampPan();
    }
    applyZoom();
  }, { passive: false });
  track.addEventListener('touchend', e => {
    if (e.touches.length) {             // one finger lifted from a pinch: carry on panning
      g = viewer.s > 1 && e.touches.length === 1 ? { kind: 'pan', p: rel(e.touches[0]), x: viewer.x, y: viewer.y } : null;
      return;
    }
    if (g) { if (viewer.s < 1.05) resetZoom(); else { clampPan(); applyZoom(); } }
    g = null;
    if (moved || e.changedTouches.length !== 1) return;
    const now = Date.now();
    if (now - lastTap > 300) { lastTap = now; return; }
    lastTap = 0;                        // double tap: zoom in on that spot, or back out
    if (viewer.s > 1) resetZoom();
    else {
      const p = rel(e.changedTouches[0]);
      Object.assign(viewer, { s: 2.5, x: -p.x * 1.5, y: -p.y * 1.5 });
      clampPan();
      applyZoom();
    }
    e.preventDefault();
  });
})();

// ---- photo backup: one zip of JPEGs plus manifest.json. Photos are matched back to their
// transaction by dedupeKey, so restore works on a new phone after the Excel backup is imported.
async function saveFile(blob, name) {
  const file = new File([blob], name, { type: blob.type });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: name });
      return 'shared';
    } catch (e) {
      if (e.name === 'AbortError') return null;   // user closed the share sheet
    }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  return 'downloaded';
}
const stamp = () => { const d = new Date(); return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`; };
const photoCount = () => db.tx.reduce((n, t) => n + (t.photos || []).length, 0);

async function exportPhotos() {
  const rows = db.tx.filter(t => t.photos && t.photos.length).sort(sortTx);
  if (!rows.length) return toast('백업할 사진이 없습니다');
  toast('사진을 묶는 중…');
  const files = [], list = [], names = new Set();
  for (const t of rows) {
    for (const [i, id] of t.photos.entries()) {
      const b = await getPhoto(id).catch(() => null);
      if (!b) continue;
      const label = (t.memo || t.category).replace(/[\\/:*?"<>|\s]+/g, '').slice(0, 20);
      const base = `${t.date}_${Math.abs(Math.round(t.amount))}원_${label}_${i + 1}`;
      let name = base + '.jpg';
      for (let k = 2; names.has(name); k++) name = `${base}-${k}.jpg`;
      names.add(name);
      files.push({ name, data: new Uint8Array(await b.arrayBuffer()) });
      list.push({ file: name, id, key: dedupeKey(t), order: i });
    }
  }
  if (!list.length) return toast('백업할 사진이 없습니다');
  files.unshift({ name: 'manifest.json', data: JSON.stringify({ app: 'gagyebu', version: 1, photos: list }, null, 1) });
  const how = await saveFile(XLSX.zip(files, 'application/zip'), `가계부_사진_${stamp()}.zip`);
  if (!how) return;
  db.meta.lastPhotoBackup = Date.now();
  persist();
  render();
  toast(how === 'shared' ? `사진 ${list.length}장을 백업했습니다` : `사진 ${list.length}장을 다운로드 폴더에 저장했습니다`);
}

async function importPhotos(file) {
  let z, man;
  try {
    z = await XLSX.unzip(await file.arrayBuffer());
    man = JSON.parse(await z.text('manifest.json'));
  } catch (_) { man = null; }
  if (!man || !Array.isArray(man.photos)) return alert('가계부 사진 백업(zip) 파일이 아닙니다.');
  const byKey = new Map(db.tx.map(t => [dedupeKey(t), t]));
  let added = 0, had = 0, lost = 0, full = 0;
  try {
    for (const p of [...man.photos].sort((a, b) => a.order - b.order)) {
      const t = byKey.get(p.key);
      if (!t) { lost++; continue; }
      t.photos = t.photos || [];
      const present = t.photos.includes(p.id);
      if (present && await getPhoto(p.id).catch(() => null)) { had++; continue; }
      if (!present && t.photos.length >= MAX_PHOTOS) { full++; continue; }
      const data = await z.bytes(p.file);
      if (!data) { lost++; continue; }
      await putPhoto(p.id, new Blob([data], { type: 'image/jpeg' }));
      photoUrls.delete(p.id);
      if (!present) t.photos.push(p.id);
      added++;
    }
  } catch (e) {
    alert(e && e.name === 'QuotaExceededError' ? '저장 공간이 부족해 일부 사진만 가져왔습니다.' : '사진을 가져오다 멈췄습니다: ' + (e && e.message));
  }
  persist();
  render();
  alert(`사진 가져오기 완료\n\n추가 ${added}장 · 이미 있음 ${had}장` +
    (full ? ` · 3장이 차서 건너뜀 ${full}장` : '') +
    (lost ? `\n맞는 거래를 찾지 못한 사진 ${lost}장 — 엑셀 백업을 먼저 가져온 뒤 다시 해 보세요.` : ''));
}

// One transaction as a tappable row (used by 내역 and 달력). A 📷 mark sits beside the amount;
// tapping it opens the photos, tapping anywhere else still opens the edit form.
function txRow(t) {
  const n = (t.photos || []).length;
  const ph = n ? `<span class="ph" data-act="view-photos" data-id="${t.id}" role="button" aria-label="사진 ${n}장 보기">📷${n > 1 ? `<small>${n}</small>` : ''}</span>` : '';
  const rest = [t.place && t.place.name !== t.memo ? t.place.name : '', t.method, t.comment];
  const sub = (t.place ? '📍 ' : '') + rest.filter(Boolean).map(esc).join(' · ');
  return `<button class="tx" data-act="edit" data-id="${t.id}">
      <span class="cat">${catLabel(t.category, t.type)}</span>
      <span class="body"><div class="memo">${esc(t.memo) || '<span class="caption">메모 없음</span>'}</div>${sub ? `<div class="sub">${sub}</div>` : ''}</span>
      <span class="amt-col"><span class="amt-line">${ph}<span class="amt num ${t.type === '수입' ? 'inc' : 'exp'}">${t.type === '수입' ? '+' : ''}${fmt(t.amount)}</span></span>${starRow(t.rating)}</span></button>`;
}

// ------------------------------------------------------------------ calendar (달력)
// Month grid: each day shows its 지출 total, shaded by size; a blue dot marks days with 수입.
// Tapping a day lists its transactions below, with a shortcut to enter one on that date.
function calAmount(v) {
  return Math.abs(v) >= 1e6 ? shortWon(v) : fmt(v);
}

function renderCalendar() {
  const ym = ui.month;
  const rows = inMonth(ym);
  const [y, m] = ym.split('-').map(Number);
  const days = new Date(y, m, 0).getDate();
  const lead = new Date(y, m - 1, 1).getDay();
  const t0 = today();
  const sel = ui.calDay && ui.calDay.startsWith(ym) ? ui.calDay : (t0.startsWith(ym) ? t0 : null);

  const exp = {}, inc = {};
  for (const t of rows) {
    const k = t.date;
    if (t.type === '지출') exp[k] = (exp[k] || 0) + t.amount;
    else inc[k] = (inc[k] || 0) + t.amount;
  }
  const max = Math.max(0, ...Object.values(exp));
  const totalExp = sumOf(rows, '지출'), totalInc = sumOf(rows, '수입');

  let cells = '<span class="cal-blank"></span>'.repeat(lead);
  for (let d = 1; d <= days; d++) {
    const iso = `${ym}-${pad(d)}`;
    const v = exp[iso] || 0;
    // sqrt keeps one huge day from washing every other day out to white
    // capped at .22 so the deep-red amount on top stays >= 4.5:1 contrast on the darkest cell
    const heat = v > 0 && max > 0 ? 0.05 + 0.17 * Math.sqrt(v / max) : 0;
    cells += `<button class="cal-cell${iso === sel ? ' sel' : ''}${iso === t0 ? ' today' : ''}" data-act="cal-day" data-v="${iso}"
        style="${heat ? `background:rgba(211,47,47,${heat.toFixed(3)})` : ''}">
      <span class="cal-d">${d}</span>${inc[iso] ? '<i class="cal-inc"></i>' : ''}
      <span class="cal-v">${v ? calAmount(v) : ''}</span></button>`;
  }

  let detail = '';
  if (sel) {
    const dayRows = rows.filter(t => t.date === sel).sort((a, b) => -sortTx(a, b));
    const dExp = exp[sel] || 0, dInc = inc[sel] || 0;
    detail = `<div class="day"><span>${dateLabel(sel)}</span>
        <span>${dExp ? '<span class="exp">지출 ' + fmt(dExp) + '</span>' : ''}${dExp && dInc ? ' · ' : ''}${dInc ? '<span class="inc">수입 +' + fmt(dInc) + '</span>' : ''}</span></div>
      ${dayRows.map(txRow).join('') || '<div class="empty-state" style="padding:22px 0">이 날은 거래가 없어요</div>'}
      <button class="btn" style="width:100%;margin-top:12px" data-act="add-on-day" data-v="${sel}">＋ 이 날짜로 입력</button>`;
  }

  $('#view-calendar').innerHTML = `
    ${monthPicker('month', ymLabel(ym))}
    <div class="summary" style="grid-template-columns:repeat(2,1fr)">
      <div><div class="caption">지출</div><div class="v exp">${won(totalExp)}</div></div>
      <div><div class="caption">수입</div><div class="v inc">${won(totalInc)}</div></div>
    </div>
    <div class="cal">
      ${WD.map(w => `<span class="cal-wd">${w}</span>`).join('')}
      ${cells}
    </div>
    ${detail}`;
}

function renderList() {
  const rows = inMonth(ui.month);
  const exp = sumOf(rows, '지출'), inc = sumOf(rows, '수입');
  const rated = rows.filter(t => t.rating);
  const avg = rated.length ? (rated.reduce((s, t) => s + t.rating, 0) / rated.length).toFixed(1) : null;
  const cats = [...new Set(rows.map(t => t.category))];
  const q = ui.q.trim().toLowerCase();
  const shown = rows.filter(t => (!ui.cat || t.category === ui.cat) &&
    (!q || (t.memo + ' ' + t.comment + ' ' + t.method + ' ' + (t.place ? t.place.name + ' ' + placeAddress(t.place) : '')).toLowerCase().includes(q)))
    .sort((a, b) => -sortTx(a, b));

  let body = '';
  let day = null;
  for (const t of shown) {
    if (t.date !== day) {
      day = t.date;
      const dayRows = shown.filter(x => x.date === day);
      const dExp = sumOf(dayRows, '지출');
      body += `<div class="day"><span>${dateLabel(day)}</span><span class="exp">${dExp ? '−' + fmt(dExp) : ''}</span></div>`;
    }
    body += txRow(t);
  }
  $('#view-list').innerHTML = `
    ${monthPicker('month', ymLabel(ui.month))}
    ${backupNotice()}
    <div class="summary">
      <div><div class="caption">지출</div><div class="v exp">${won(exp)}</div></div>
      <div><div class="caption">수입</div><div class="v inc">${won(inc)}</div></div>
      <div><div class="caption">${rows.length}건 · 평균 별점</div><div class="v">${avg ? `${avg}<span class="star-y">★</span>` : '–'}</div></div>
    </div>
    <div class="filter">
      <select id="list-cat"><option value="">전체 카테고리</option>${cats.map(c => `<option ${c === ui.cat ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>
      <input type="search" id="list-q" placeholder="메모 검색" value="${esc(ui.q)}">
    </div>
    ${body || '<div class="empty-state">이 달에는 거래가 없어요</div>'}`;
  $('#list-cat').onchange = e => { ui.cat = e.target.value; renderList(); };
  const qi = $('#list-q');
  qi.oninput = () => { ui.q = qi.value; const pos = qi.selectionStart; renderList(); const n = $('#list-q'); n.focus(); n.setSelectionRange(pos, pos); };
}

// ------------------------------------------------------------------ charts
// Axis top such that each of the 4 gridline steps is a round number (1/2/2.5/5 × 10^k).
function niceMax(v) {
  if (v <= 0) return 4;
  const raw = v / 4, p = Math.pow(10, Math.floor(Math.log10(raw)));
  for (const m of [1, 2, 2.5, 5, 10]) if (m * p >= raw) return 4 * m * p;
  return 40 * p;
}

function lineChart(labels, series) {
  const W = 340, H = 170, L = 34, R = 10, T = 10, B = 22;
  const max = niceMax(Math.max(1, ...series.flatMap(s => s.values)));
  const x = i => L + (labels.length === 1 ? 0 : i * (W - L - R) / (labels.length - 1));
  const y = v => T + (H - T - B) * (1 - Math.max(0, v) / max);
  let g = '';
  for (let k = 0; k <= 4; k++) {
    const v = max * k / 4, yy = y(v);
    g += `<line x1="${L}" x2="${W - R}" y1="${yy}" y2="${yy}" stroke="${k ? '#EEEDE8' : '#E1E0D9'}"/>`;
    g += `<text x="${L - 5}" y="${yy + 3}" text-anchor="end">${shortWon(v)}</text>`;
  }
  labels.forEach((lb, i) => { g += `<text x="${x(i)}" y="${H - 6}" text-anchor="middle">${lb}</text>`; });
  for (const s of series) {
    const pts = s.values.map((v, i) => `${x(i).toFixed(1)},${y(v).toFixed(1)}`).join(' ');
    g += `<polyline points="${pts}" fill="none" stroke="${s.color}" stroke-width="2" stroke-linejoin="round"/>`;
    s.values.forEach((v, i) => { g += `<circle cx="${x(i)}" cy="${y(v)}" r="${i === s.values.length - 1 ? 3.5 : 2.2}" fill="${s.color}"/>`; });
  }
  return `<svg class="chart" viewBox="0 0 ${W} ${H}">${g}</svg>`;
}

function barChart(labels, values, color) {
  const W = 340, H = 150, L = 34, R = 6, T = 10, B = 22;
  const max = niceMax(Math.max(1, ...values));
  const n = labels.length, slot = (W - L - R) / n, bw = Math.min(16, slot * 0.6);
  const y = v => T + (H - T - B) * (1 - Math.max(0, v) / max);
  let g = '';
  for (let k = 0; k <= 4; k++) {
    const v = max * k / 4, yy = y(v);
    g += `<line x1="${L}" x2="${W - R}" y1="${yy}" y2="${yy}" stroke="${k ? '#EEEDE8' : '#E1E0D9'}"/>`;
    g += `<text x="${L - 5}" y="${yy + 3}" text-anchor="end">${shortWon(v)}</text>`;
  }
  values.forEach((v, i) => {
    const cx = L + slot * (i + 0.5);
    if (v > 0) g += `<rect x="${cx - bw / 2}" y="${y(v)}" width="${bw}" height="${y(0) - y(v)}" rx="2" fill="${color}"/>`;
    g += `<text x="${cx}" y="${H - 6}" text-anchor="middle">${labels[i]}</text>`;
  });
  return `<svg class="chart" viewBox="0 0 ${W} ${H}">${g}</svg>`;
}

// ------------------------------------------------------------------ stats (월간 대시보드)
function renderStats() {
  const ym = ui.month;
  const rows = inMonth(ym);
  const exp = sumOf(rows, '지출'), inc = sumOf(rows, '수입');
  const prevExp = sumOf(inMonth(addMonths(ym, -1)), '지출');
  const bal = inc - exp;
  let delta = '';
  if (prevExp > 0) {
    const d = (exp - prevExp) / prevExp * 100;
    delta = `지난달보다 ${fmt(Math.abs(exp - prevExp))}원 ${exp >= prevExp ? '많이' : '적게'} 썼어요 (${d >= 0 ? '+' : ''}${d.toFixed(0)}%)`;
  }

  const byCat = [...groupSum(rows, 'category', '지출')].filter(([, v]) => v !== 0).sort((a, b) => b[1] - a[1]);
  const catMax = Math.max(1, ...byCat.map(([, v]) => v));
  const catRows = byCat.map(([c, v]) => `<tr><td class="bar-cell">${catLabel(c, '지출')}<div class="bar" style="width:${Math.max(0, v / catMax * 100)}%"></div></td>
      <td class="num exp">${won(v)}</td><td class="num caption">${exp ? (v / exp * 100).toFixed(1) + '%' : ''}</td></tr>`).join('');

  const byMethod = groupSum(rows, 'method', '지출');
  const methods = [...new Set([...S().methods, ...byMethod.keys()])].filter(m => byMethod.get(m) || S().targets[m]);
  const methodRows = methods.map(m => {
    const v = byMethod.get(m) || 0, tg = Number(S().targets[m]) || 0;
    const pct = tg ? v / tg * 100 : 0;
    return `<tr><td>${esc(m || '(없음)')}${tg ? `<div class="track"><div class="${pct >= 100 ? 'done' : ''}" style="width:${Math.min(100, pct)}%"></div></div>` : ''}</td>
      <td class="num exp">${won(v)}</td><td class="num caption">${tg ? `${pct.toFixed(0)}% / ${shortWon(tg)}` : ''}</td></tr>`;
  }).join('');

  const months = Array.from({ length: 12 }, (_, i) => addMonths(ym, i - 11));
  const mi = months.map(m => sumOf(inMonth(m), '수입'));
  const me = months.map(m => sumOf(inMonth(m), '지출'));

  $('#view-stats').innerHTML = `
    ${monthPicker('month', ymLabel(ym))}
    <div class="hero"><div class="caption">이번 달 지출</div><div class="v exp">${won(exp)}</div>
      ${delta ? `<div class="caption" style="margin-top:4px">${delta}</div>` : ''}</div>
    <div class="kpis">
      <div><div class="caption">총수입</div><div class="v inc">${won(inc)}</div></div>
      <div><div class="caption">잔액</div><div class="v">${won(bal)}</div></div>
      <div><div class="caption">저축률</div><div class="v">${inc > 0 ? (bal / inc * 100).toFixed(1) + '%' : '–'}</div></div>
    </div>
    <h2>카테고리별 지출</h2>
    ${byCat.length ? `<table><tbody>${catRows}<tr class="total"><td>합계</td><td class="num exp">${won(exp)}</td><td></td></tr></tbody></table>`
      : '<div class="empty-state">지출 내역이 없어요</div>'}
    ${methods.length ? `<h2>결제수단별</h2><table><tbody>${methodRows}</tbody></table>` : ''}
    <h2>최근 12개월</h2>
    <div class="legend"><span><i style="background:var(--inc)"></i>수입</span><span><i style="background:var(--exp)"></i>지출</span></div>
    ${lineChart(months.map(m => Number(m.slice(5)) + '월'), [{ color: '#2A78D6', values: mi }, { color: '#D32F2F', values: me }])}`;
}

// ------------------------------------------------------------------ year (연간 요약)
function renderYear() {
  const y = String(ui.year);
  const rows = db.tx.filter(t => t.date.startsWith(y));
  const exp = sumOf(rows, '지출'), inc = sumOf(rows, '수입');
  const months = Array.from({ length: 12 }, (_, i) => `${y}-${pad(i + 1)}`);
  const me = months.map(m => sumOf(rows.filter(t => t.date.startsWith(m)), '지출'));
  const mi = months.map(m => sumOf(rows.filter(t => t.date.startsWith(m)), '수입'));
  const activeMonths = me.filter((v, i) => v || mi[i]).length || 1;
  const byCat = [...groupSum(rows, 'category', '지출')].filter(([, v]) => v !== 0).sort((a, b) => b[1] - a[1]);
  const catMax = Math.max(1, ...byCat.map(([, v]) => v));

  const matrix = byCat.map(([c]) => {
    const vals = months.map(m => rows.filter(t => t.type === '지출' && t.category === c && t.date.startsWith(m)).reduce((s, t) => s + t.amount, 0));
    return `<tr><td>${catLabel(c, '지출')}</td>${vals.map(v => `<td class="exp">${v ? fmt(v) : ''}</td>`).join('')}<td class="exp"><b>${fmt(vals.reduce((a, b) => a + b, 0))}</b></td></tr>`;
  }).join('');

  $('#view-year').innerHTML = `
    <div class="picker"><button class="icon-btn" data-act="year" data-v="-1">‹</button><strong>${y}년</strong><button class="icon-btn" data-act="year" data-v="1">›</button></div>
    <div class="hero"><div class="caption">올해 지출</div><div class="v exp">${won(exp)}</div>
      <div class="caption" style="margin-top:4px">월평균 ${won(exp / activeMonths)}</div></div>
    <div class="kpis">
      <div><div class="caption">총수입</div><div class="v inc">${won(inc)}</div></div>
      <div><div class="caption">잔액</div><div class="v">${won(inc - exp)}</div></div>
      <div><div class="caption">저축률</div><div class="v">${inc > 0 ? ((inc - exp) / inc * 100).toFixed(1) + '%' : '–'}</div></div>
    </div>
    <h2>월별 지출</h2>
    ${barChart(months.map((_, i) => String(i + 1)), me, '#D32F2F')}
    <h2>카테고리별</h2>
    ${byCat.length ? `<table><thead><tr><th>카테고리</th><th class="num">합계</th><th class="num">월평균</th></tr></thead><tbody>
      ${byCat.map(([c, v]) => `<tr><td class="bar-cell">${catLabel(c, '지출')}<div class="bar" style="width:${Math.max(0, v / catMax * 100)}%"></div></td>
        <td class="num exp">${won(v)}</td><td class="num caption">${fmt(v / activeMonths)}</td></tr>`).join('')}
      </tbody></table>
    <h2>카테고리 × 월</h2>
    <div class="scroll-x"><table class="matrix"><thead><tr><th>카테고리</th>${months.map((_, i) => `<th>${i + 1}월</th>`).join('')}<th>합계</th></tr></thead>
      <tbody>${matrix}
      <tr class="total"><td>총지출</td>${me.map(v => `<td class="exp">${v ? fmt(v) : ''}</td>`).join('')}<td class="exp">${fmt(exp)}</td></tr>
      <tr><td>총수입</td>${mi.map(v => `<td class="inc">${v ? fmt(v) : ''}</td>`).join('')}<td class="inc">${fmt(inc)}</td></tr>
      <tr><td>잔액</td>${months.map((_, i) => `<td>${me[i] || mi[i] ? fmt(mi[i] - me[i]) : ''}</td>`).join('')}<td>${fmt(inc - exp)}</td></tr>
      </tbody></table></div>` : '<div class="empty-state">이 해에는 지출 내역이 없어요</div>'}`;
}

// ------------------------------------------------------------------ settings
function listEditor(kind, items, extra) {
  return items.map((name, i) => `<div class="set-item">${kind === 'method' ? '' : `<button class="ico-btn" data-act="set-icon" data-kind="${kind}" data-v="${esc(name)}" aria-label="${esc(name)} 이모티콘 바꾸기">${catIcon(name, kind)}</button>`}<span class="name">${esc(name)}</span>
      ${extra ? extra(name) : ''}
      <button class="icon-btn" data-act="mv" data-kind="${kind}" data-v="${esc(name)}" data-d="-1" ${i ? '' : 'disabled'}>↑</button>
      <button class="icon-btn" data-act="mv" data-kind="${kind}" data-v="${esc(name)}" data-d="1" ${i < items.length - 1 ? '' : 'disabled'}>↓</button>
      <button class="icon-btn" data-act="rm" data-kind="${kind}" data-v="${esc(name)}">✕</button></div>`).join('') +
    `<div class="add-row"><input type="text" id="add-${kind}" placeholder="새 항목"><button class="btn" data-act="add" data-kind="${kind}">추가</button></div>`;
}

async function renderSettings() {
  const last = db.meta.lastBackup ? new Date(db.meta.lastBackup).toLocaleString('ko-KR') : '없음';
  let persisted = '';
  try { persisted = (await navigator.storage?.persisted?.()) ? '보호됨' : '브라우저가 정리할 수 있음'; } catch (_) { /* unsupported */ }
  // The service worker's cache name doubles as the app version (see sw.js).
  let version = '';
  try { version = ((await caches.keys()).find(k => k.startsWith('gagyebu-')) || '').replace('gagyebu-', ''); } catch (_) { /* no cache yet */ }
  $('#view-settings').innerHTML = `
    <h2 style="margin-top:6px">백업</h2>
    <div class="caption" style="margin-bottom:10px">거래 ${db.tx.length}건 · 마지막 백업 ${esc(last)}${persisted ? ' · 저장소 ' + persisted : ''}</div>
    <div class="stack">
      <button class="btn primary" data-act="export">엑셀로 내보내기</button>
      <button class="btn" data-act="import">엑셀에서 가져오기</button>
    </div>
    <div class="caption" style="margin-top:8px;line-height:1.5">
      데이터는 이 폰에만 저장됩니다. 내보내기로 OneDrive에 정기적으로 저장해 두세요.<br>
      PC의 <b>가계부.xlsx</b>도 가져올 수 있어요. 날짜·금액·유형·메모가 같은 거래는 건너뜁니다.</div>
    <h2>사진 백업</h2>
    <div class="caption" style="margin-bottom:10px">사진 ${photoCount()}장 · 마지막 사진 백업 ${esc(db.meta.lastPhotoBackup ? new Date(db.meta.lastPhotoBackup).toLocaleString('ko-KR') : '없음')}</div>
    <div class="stack">
      <button class="btn" data-act="export-photos">사진 내보내기 (zip)</button>
      <button class="btn" data-act="import-photos">사진 가져오기</button>
    </div>
    <div class="caption" style="margin-top:8px;line-height:1.5">
      사진은 엑셀 백업에 들어가지 않아요. zip 파일을 엑셀과 함께 OneDrive에 두세요.<br>
      새 폰에서는 <b>엑셀을 먼저 가져온 뒤</b> 사진을 가져오면 각 거래에 다시 붙습니다.</div>
    <h2>지출 카테고리</h2>${listEditor('지출', categoriesFor('지출'))}
    <h2>수입 카테고리</h2>${listEditor('수입', categoriesFor('수입'))}
    <h2>결제수단 · 월 실적 목표</h2>
    ${listEditor('method', S().methods, m => `<input type="number" inputmode="numeric" min="0" step="10000" placeholder="목표 없음" data-target="${esc(m)}" value="${S().targets[m] || ''}">`)}
    <h2>초기화</h2>
    <button class="btn danger" data-act="wipe" style="width:100%">모든 거래 삭제</button>
    <div class="caption" style="text-align:center;margin-top:24px">가계부 ${esc(version || '(버전 확인 중)')}</div>`;
  document.querySelectorAll('[data-target]').forEach(inp => inp.onchange = () => {
    const v = Math.max(0, Math.round(Number(inp.value) || 0));
    if (v) S().targets[inp.dataset.target] = v; else delete S().targets[inp.dataset.target];
    persist();
    toast('목표를 저장했습니다');
  });
}

function editList(kind, op, name, dir) {
  const s = S();
  if (kind === 'method') {
    const arr = s.methods, i = arr.indexOf(name);
    if (op === 'rm') { if (!confirm(`'${name}' 결제수단을 목록에서 뺄까요? (기존 거래는 그대로 남습니다)`)) return; arr.splice(i, 1); }
    if (op === 'mv') { const j = i + dir; if (j < 0 || j >= arr.length) return; [arr[i], arr[j]] = [arr[j], arr[i]]; }
  } else {
    const arr = s.categories, i = arr.findIndex(c => c.name === name && c.type === kind);
    if (op === 'rm') { if (!confirm(`'${name}' 카테고리를 목록에서 뺄까요? (기존 거래는 그대로 남습니다)`)) return; arr.splice(i, 1); }
    if (op === 'mv') {
      // swap with the nearest neighbour of the same type
      let j = i + dir;
      while (j >= 0 && j < arr.length && arr[j].type !== kind) j += dir;
      if (j < 0 || j >= arr.length) return;
      [arr[i], arr[j]] = [arr[j], arr[i]];
    }
  }
  persist();
  renderSettings();
}

// Ask for one emoji; keep only the first grapheme so a stray word can't blow up the layout.
function setIcon(kind, name) {
  const c = S().categories.find(x => x.name === name && x.type === kind);
  if (!c) return;
  const raw = prompt(`'${name}' 이모티콘을 입력하세요`, c.icon || '');
  if (raw === null) return;
  const text = raw.trim();
  if (!text) return toast('이모티콘을 입력해 주세요');
  const first = typeof Intl.Segmenter === 'function'
    ? new Intl.Segmenter('ko', { granularity: 'grapheme' }).segment(text)[Symbol.iterator]().next().value.segment
    : Array.from(text)[0];
  c.icon = first;
  persist();
  renderSettings();
}

function addItem(kind) {
  const inp = $('#add-' + kind);
  const name = inp.value.trim();
  if (!name) return;
  const s = S();
  if (kind === 'method') {
    if (s.methods.includes(name)) return toast('이미 있습니다');
    s.methods.push(name);
  } else {
    if (s.categories.some(c => c.name === name && c.type === kind)) return toast('이미 있습니다');
    s.categories.push({ name, type: kind, icon: DEFAULT_ICONS[name] || FALLBACK_ICON });
  }
  persist();
  renderSettings();
}

// ------------------------------------------------------------------ excel export / import
function buildWorkbook() {
  const rows = [...db.tx].sort(sortTx);
  // Place columns go after 한줄평, so ledger.py (which reads the first 8 columns) is unaffected.
  const tx = [[...HEADERS, ...PLACE_HEADERS].map(h => ({ head: h })), ...rows.map(t => [
    { date: t.date }, t.type, t.category, { num: t.amount, fmt: 'krw' }, t.method, t.memo,
    t.rating ? { num: t.rating, fmt: 'star' } : null, t.comment,
    ...(t.place ? [t.place.name, placeAddress(t.place), t.place.category || '',
      t.place.lat ?? null, t.place.lng ?? null] : []),
  ])];
  const months = [...new Set(rows.map(t => ymOf(t.date)))].sort();
  const summary = [['연월', '수입', '지출', '잔액', '건수'].map(h => ({ head: h })), ...months.map(m => {
    const r = rows.filter(t => t.date.startsWith(m));
    const i = sumOf(r, '수입'), e = sumOf(r, '지출');
    return [m, { num: i, fmt: 'krw' }, { num: e, fmt: 'krw' }, { num: i - e, fmt: 'krw' }, r.length];
  })];
  return XLSX.write([
    { name: '거래내역', widths: [12, 7, 12, 13, 15, 28, 7, 28, 24, 36, 16, 11, 11], rows: tx },
    { name: '월별요약', widths: [10, 14, 14, 14, 7], rows: summary },
  ]);
}

async function exportExcel() {
  if (!db.tx.length) return toast('내보낼 거래가 없습니다');
  const d = new Date();
  const name = `가계부_백업_${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}.xlsx`;
  const how = await saveFile(buildWorkbook(), name);
  if (!how) return;
  db.meta.lastBackup = Date.now();
  persist();
  render();
  toast(how === 'shared' ? '백업했습니다' : '다운로드 폴더에 저장했습니다');
}

function normDate(v) {
  if (typeof v === 'number' && v > 20000 && v < 80000) return XLSX.serialToDate(v);
  if (typeof v === 'string') {
    const m = v.trim().match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
    if (m) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`;
  }
  return null;
}

async function importExcel(file) {
  let sheet;
  try {
    sheet = await XLSX.readSheet(await file.arrayBuffer(), '거래내역');
  } catch (e) {
    return alert('파일을 읽지 못했습니다: ' + e.message);
  }
  const rows = sheet.rows;
  let h = rows.findIndex(r => r && String(r[0] ?? '').trim() === '날짜');
  const head = h >= 0 ? rows[h].map(x => String(x ?? '').trim()) : HEADERS;
  const col = (name, fallback) => { const i = head.indexOf(name); return i >= 0 ? i : fallback; };
  const C = {
    date: col('날짜', 0), type: col('유형', 1), cat: col('카테고리', 2), amt: col('금액', 3), method: col('결제수단', 4),
    memo: col('메모', 5), rating: col('별점', 6), comment: head.includes('한줄평') ? head.indexOf('한줄평') : col('기분', 7),
    place: head.indexOf('장소'), addr: head.indexOf('주소'), pcat: head.indexOf('장소분류'),
    lat: head.indexOf('위도'), lng: head.indexOf('경도'),
  };
  const num = v => (v === null || v === undefined || v === '' || !Number.isFinite(Number(v))) ? null : Number(v);
  const txt = v => v === null || v === undefined ? '' : String(v).trim();
  const seen = new Set(db.tx.map(dedupeKey));
  let added = 0, dup = 0, bad = 0;
  const base = Date.now();
  for (const r of rows.slice(h + 1)) {
    if (!r || !r.length) continue;
    const date = normDate(r[C.date]);
    const amount = Math.round(Number(r[C.amt]));
    if (!date || !Number.isFinite(amount) || r[C.amt] === null || r[C.amt] === '') { if (r.some(v => v !== null && v !== '')) bad++; continue; }
    const rating = Number(r[C.rating]);
    const t = {
      id: newId(), date, type: TYPES.includes(txt(r[C.type])) ? txt(r[C.type]) : '지출',
      category: txt(r[C.cat]) || '기타', amount, method: txt(r[C.method]), memo: txt(r[C.memo]),
      rating: rating > 0 && rating <= 5 ? rating : null, comment: txt(r[C.comment]), ts: base + added,
      place: C.place >= 0 && txt(r[C.place]) ? {
        name: txt(r[C.place]), roadAddress: C.addr >= 0 ? txt(r[C.addr]) : '', address: '',
        category: C.pcat >= 0 ? txt(r[C.pcat]) : '', lat: C.lat >= 0 ? num(r[C.lat]) : null, lng: C.lng >= 0 ? num(r[C.lng]) : null,
      } : null,
    };
    const k = dedupeKey(t);
    if (seen.has(k)) { dup++; continue; }
    seen.add(k);
    db.tx.push(t);
    added++;
    // make imported names pickable
    if (!S().categories.some(c => c.name === t.category && c.type === t.type)) S().categories.push({ name: t.category, type: t.type, icon: DEFAULT_ICONS[t.category] || FALLBACK_ICON });
    if (t.method && !S().methods.includes(t.method)) S().methods.push(t.method);
  }
  persist();
  render();
  alert(`가져오기 완료\n\n추가 ${added}건 · 중복 건너뜀 ${dup}건${bad ? ` · 날짜나 금액이 비어 건너뛴 줄 ${bad}건` : ''}`);
}

// ------------------------------------------------------------------ events
const ACTIONS = {
  tab: el => show(el.dataset.tab),
  type: el => { if (form.type === el.dataset.v) return; form.type = el.dataset.v; form.category = null; form.catTouched = false; renderEntry(); },
  'open-sheet': el => openSheet(el.dataset.kind),
  'pick-sheet': el => pickFromSheet(el.dataset.v),
  'close-sheet': closeSheet,
  key: el => {
    const k = el.dataset.v;
    if (k === '⌫') form.amount = form.amount.slice(0, -1);
    else if (form.amount.length < 11) form.amount = (form.amount + k).replace(/^0+/, '');
    patchEntry();
  },
  stars: (el, e) => {
    const r = el.getBoundingClientRect();
    form.rating = Math.min(5, Math.max(0.5, Math.ceil((e.clientX - r.left) / r.width * 10) / 2));
    patchEntry();
  },
  'clear-rating': () => { form.rating = null; patchEntry(); },
  extra: () => { form.extra = true; renderEntry(); },
  save: saveForm,
  'cancel-edit': () => { form = blankForm(); resetPlaceSearch(); show('list'); },
  delete: () => {
    const t = db.tx.find(x => x.id === form.id);
    if (!t || !confirm(`${dateLabel(t.date)} ${t.category} ${won(t.amount)} 거래를 삭제할까요?`)) return;
    db.tx = db.tx.filter(x => x.id !== t.id);
    persist();
    form = blankForm();
    show('list');
    toast('삭제했습니다', { label: '되돌리기', fn: () => { db.tx.push(t); persist(); render(); } });
  },
  edit: el => startEdit(el.dataset.id),
  'view-photos': el => openViewer(db.tx.find(t => t.id === el.dataset.id)?.photos),
  'photo-add': () => $('#file-photo').click(),
  'photo-view': el => openViewer(form.photos, Number(el.dataset.i)),
  'photo-rm': el => { if (!confirm('이 사진을 뺄까요?')) return; form.photos.splice(Number(el.dataset.i), 1); renderPhotoBox(); },
  'close-viewer': closeViewer,
  'export-photos': exportPhotos,
  'import-photos': () => $('#file-photos').click(),
  'pick-place': el => pickPlace(placeSearch.results[Number(el.dataset.i)]),
  'clear-place': () => { form.place = null; renderPlaceBox(); setTimeout(() => $('#f-place')?.focus(), 0); },
  'open-map': () => form.place && openMap(form.place),
  'retry-place': () => searchPlaces(placeSearch.q, true),
  month: el => { ui.month = addMonths(ui.month, Number(el.dataset.v)); ui.cat = ''; render(); },
  'cal-day': el => { ui.calDay = el.dataset.v; renderCalendar(); },
  'add-on-day': el => { form = blankForm({ date: el.dataset.v }); resetPlaceSearch(); show('entry'); },
  year: el => { ui.year += Number(el.dataset.v); render(); },
  export: exportExcel,
  import: () => $('#file-import').click(),
  mv: el => editList(el.dataset.kind, 'mv', el.dataset.v, Number(el.dataset.d)),
  rm: el => editList(el.dataset.kind, 'rm', el.dataset.v),
  add: el => addItem(el.dataset.kind),
  'set-icon': el => setIcon(el.dataset.kind, el.dataset.v),
  wipe: () => {
    if (!confirm('모든 거래를 삭제할까요? 되돌릴 수 없습니다.')) return;
    if (prompt('확인을 위해 "삭제"라고 입력하세요') !== '삭제') return;
    db.tx = [];
    persist();
    gcPhotos();
    render();
    toast('모두 삭제했습니다');
  },
};

document.addEventListener('click', e => {
  const el = e.target.closest('[data-act], [data-tab]');
  if (!el || el.disabled) return;
  if (el.dataset.tab) return show(el.dataset.tab);
  ACTIONS[el.dataset.act]?.(el, e);
});
$('#file-import').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) importExcel(f); };
$('#file-photo').onchange = e => { const picked = [...e.target.files]; e.target.value = ''; if (picked.length) addPhotos(picked); };
$('#file-photos').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) importPhotos(f); };

// Coming back to the app on a later day: an untouched form should default to today again.
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState !== 'visible') return;
  if (!form.id && !form.amount && form.date !== today()) { form.date = today(); if (ui.tab === 'entry') renderEntry(); }
  if (ui.tab !== 'entry') render();
});

// ------------------------------------------------------------------ boot
navigator.storage?.persist?.().catch(() => {});
gcPhotos();
// Updates: Chrome's own navigation-triggered update check proved unreliable (a deploy didn't
// land after several reopens), so ask for one on every launch and every return to the app.
// When a new worker takes over, reload once so the new version shows — unless an entry is being
// typed, in which case the next launch picks it up (network-first, see sw.js).
if ('serviceWorker' in navigator && location.protocol !== 'file:') {
  const hadController = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then(reg => {
    reg.update().catch(() => {});
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') reg.update().catch(() => {});
    });
  }).catch(() => {});
  let reloading = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (!hadController || reloading) return;               // first install: page is already current
    if (form.id || form.amount || form.memo.trim() || form.photos.length || sheet.open || viewer.open) return;   // don't lose an entry in progress
    reloading = true;
    location.reload();
  });
}
show('entry');
