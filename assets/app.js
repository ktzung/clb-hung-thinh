/* ============================================================
   QLB — Ứng dụng quản lý CLB Pickleball Hưng Thịnh
   Thuần JavaScript, chạy offline, không phụ thuộc CDN.
   ============================================================ */
(function () {
'use strict';

/* ---------------------------------------------------------- 1. Nhà nước */

const SEED = window.CLB_DATA;
const LS_KEY = 'clb-hungthinh-quy-qlb.v1';
/* Ban cong khai: chi xem, khong luu, khong sua duoc. */
const PUBLIC_MODE = window.CLB_PUBLIC === true ||
  (typeof location !== 'undefined' && /[?&]che=xem\b/.test(location.search));
/* Ban dung tren Qoder Sites: so lieu nam tren may chu, moi thiet bi cung thay. */
const BACKEND = (typeof window !== 'undefined' && window.CLB_BACKEND) || null;

function blankState() {
  const s = JSON.parse(JSON.stringify(SEED));
  const win = s.dues_month_columns.map(c => c.key);
  s.settings = {
    monthlyFee: s.meta.monthly_fee || 100000,
    qbsFee: s.meta.qbs_fee_2025 || 500000,
    windowStart: win[0] || '2025-09',
    windowEnd: win[win.length - 1] || '2026-12',
    currentMonth: s.meta.current_month || todayYM(),
    carryOver: s.summary.opening_balance || 0
  };
  s._edited = false;
  s._savedAt = null;
  return s;
}

let S = load();

function load() {
  if (PUBLIC_MODE || BACKEND) return blankState();
  try {
    const raw = localStorage.getItem(LS_KEY);
    if (!raw) return blankState();
    const saved = JSON.parse(raw);
    if (!saved || !Array.isArray(saved.members)) return blankState();
    const base = blankState();
    const st = Object.assign(base.settings, saved.settings || {});
    return {
      meta: base.meta, members: saved.members, dues: saved.dues,
      transactions: saved.transactions,
      summary: base.summary, reconciliation: base.reconciliation, warnings: base.warnings,
      dues_month_columns: base.dues_month_columns, settings: st,
      _edited: !!saved._edited, _savedAt: saved._savedAt || null, _fromStorage: true
    };
  } catch (e) {
    console.warn('Không đọc được dữ liệu lưu, dùng dữ liệu Excel:', e);
    return blankState();
  }
}

let saveTimer = null;
function persist() {
  if (PUBLIC_MODE) return;
  S._edited = true;
  if (BACKEND) return schedulePush();
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    try {
      S._savedAt = new Date().toISOString();
      localStorage.setItem(LS_KEY, JSON.stringify(S));
      paintStamp();
    } catch (e) { toast('Không lưu được vào trình duyệt: ' + e.message, 'err'); }
  }, 250);
}

/* ------------------------------------------- 1b. Đồng bộ máy chủ (Sites) */

const sync = { state: 'idle', rev: 0, at: null, error: '', timer: null, pending: false, serverRev: null };
const SYNC_LABEL = {
  loading: 'Đang tải số liệu…', synced: 'Đã đồng bộ', dirty: 'Chưa lưu…',
  pushing: 'Đang lưu…', conflict: 'Xung đột bản sửa', offline: 'Mất kết nối máy chủ', fresh: 'Bản nhúng Excel'
};

function validRemote(obj) {
  return !!obj && typeof obj === 'object' && Array.isArray(obj.members) &&
    Array.isArray(obj.transactions) && Array.isArray(obj.dues);
}

async function api(path, init) {
  const res = await fetch(BACKEND.base + path, Object.assign({
    credentials: 'same-origin',
    headers: { 'content-type': 'application/json' },
    signal: AbortSignal.timeout(20000)
  }, init || {}));
  let body = null;
  try { body = await res.json(); } catch (e) { body = null; }
  if (!res.ok) {
    const err = new Error((body && typeof body.error === 'string' ? body.error : 'http_' + res.status));
    err.status = res.status; err.body = body; throw err;
  }
  return body;
}

function statePayload() {
  return { members: S.members, dues: S.dues, transactions: S.transactions, settings: S.settings };
}

async function pullState() {
  sync.state = 'loading'; paintChrome(); paintStamp();
  try {
    const r = await api('/api/state');
    if (r && r.found && validRemote(r.data)) {
      const base = blankState();
      S = {
        meta: base.meta, members: r.data.members, dues: r.data.dues, transactions: r.data.transactions,
        summary: base.summary, reconciliation: base.reconciliation, warnings: base.warnings,
        dues_month_columns: base.dues_month_columns,
        settings: Object.assign(base.settings, r.data.settings || {}),
        _edited: false, _savedAt: r.updated_at || null, _remote: true
      };
      sync.rev = r.rev; sync.at = r.updated_at; sync.state = 'synced'; sync.error = '';
      syncMonthInput();
      toast('Đã tải số liệu từ máy chủ (lần sửa ' + (r.updated_at ? new Date(r.updated_at).toLocaleString('vi-VN') : '—') + ')', 'ok');
    } else {
      sync.rev = 0; sync.state = 'fresh';
      toast('Máy chủ chưa có dữ liệu — đang dùng bản trích từ Excel. Sửa xong nhớ bấm Lưu.', 'info');
    }
  } catch (e) {
    sync.state = 'offline'; sync.error = e.message;
    toast('Không tải được số liệu từ máy chủ (' + e.message + '). Thay đổi lúc này chỉ giữ trong trình duyệt.', 'err');
  }
  refresh(); paintChrome(); paintStamp();
}

function schedulePush() {
  if (sync.state === 'offline') { localFallback(); return; }
  sync.state = 'dirty'; paintChrome(); paintStamp();
  clearTimeout(sync.timer);
  sync.timer = setTimeout(pushNow, 700);
}

async function pushNow() {
  clearTimeout(sync.timer);
  if (sync.state === 'pushing') { sync.pending = true; return; }
  if (sync.state === 'offline') { localFallback(); return; }
  sync.state = 'pushing'; paintChrome(); paintStamp();
  try {
    const r = await api('/api/state', {
      method: 'PUT', body: JSON.stringify({ data: statePayload(), base_rev: sync.rev })
    });
    sync.rev = r.rev; sync.at = r.updated_at; sync.state = 'synced'; sync.error = '';
    S._savedAt = r.updated_at;
    if (sync.pending) { sync.pending = false; return pushNow(); }
  } catch (e) {
    if (e.status === 409) {
      sync.state = 'conflict'; sync.serverRev = e.body && e.body.rev;
      confirmBox('Đã có bản sửa khác trên máy chủ',
        `<p>Trong lúc bạn sửa, một thiết bị khác đã lưu số liệu (bản của máy chủ đang là lần lưu ${esc(String(sync.serverRev))}).</p>
         <p class="small muted">“Tải bản mới nhất” sẽ nạp số liệu trên máy chủ và bỏ các thay đổi chưa lưu ở máy này.</p>`,
        () => { pullState(); }, 'Tải bản mới nhất');
    } else {
      sync.state = 'offline'; sync.error = e.message; localFallback();
    }
    toast('Chưa lưu được lên máy chủ: ' + e.message, 'err');
  }
  paintChrome(); paintStamp();
}

function localFallback() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    try { localStorage.setItem(LS_KEY, JSON.stringify(S)); } catch (e) { /* hết chỗ lưu */ }
  }, 50);
}

function mountSyncBar() {
  const box = document.createElement('div');
  box.className = 'sync-box';
  box.innerHTML = '<span class="sync-chip" id="sync-chip">—</span>' +
    '<button class="btn btn-quiet btn-sm" id="sync-push">Lưu ngay</button>' +
    '<button class="btn btn-quiet btn-sm" id="sync-pull">Tải bản mới nhất</button>';
  $('.top-actions').prepend(box);
  $('#sync-push').onclick = () => { pushNow(); toast('Đang lưu lên máy chủ…', 'info'); };
  $('#sync-pull').onclick = () => confirmBox('Tải số liệu từ máy chủ?',
    '<p>Mọi thay đổi chưa lưu trên máy này sẽ mất và bảng quay về đúng số liệu đang có trên máy chủ.</p>',
    () => { pullState(); }, 'Tải về');
}

/* ---------------------------------------------------------- 2. Tiện ích */

function esc(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
function nf(v) { return (Math.round(Number(v) || 0)).toLocaleString('vi-VN'); }
function money(v) { const n = Math.round(Number(v) || 0); return n.toLocaleString('vi-VN') + ' đ'; }
function fmtShort(v) {
  const a = Math.abs(v);
  if (a >= 1e6) return (v / 1e6).toFixed(a >= 1e7 ? 0 : 1).replace('.', ',') + ' tr';
  if (a >= 1e3) return Math.round(v / 1e3) + ' k';
  return String(Math.round(v));
}
function fmtDate(iso) {
  if (!iso) return '';
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso);
  return m ? m[3] + '/' + m[2] + '/' + m[1] : iso;
}
function todayISO() { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
function todayYM() { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1); }
function pad(n) { return String(n).padStart(2, '0'); }
function ymAdd(ym, n) {
  const p = ym.split('-').map(Number);
  const d = new Date(p[0], p[1] - 1 + n, 1);
  return d.getFullYear() + '-' + pad(d.getMonth() + 1);
}
function ymLabel(ym) { if (!ym) return ''; const p = ym.split('-'); return p[1] + '/' + p[0]; }
function ymRange(from, to) {
  const out = []; let c = from, guard = 0;
  while (c <= to && guard++ < 400) { out.push(c); c = ymAdd(c, 1); }
  return out;
}
function qOf(ym) { return Math.floor((Number(ym.split('-')[1]) - 1) / 3) + 1; }
function $(sel, root) { return (root || document).querySelector(sel); }
function $$(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }
function uid(prefix, list) {
  let n = 1; const keys = new Set(list.map(x => x.id));
  while (keys.has(prefix + n)) n++;
  return prefix + n;
}

/* ------------------------------------------------------- 3. Tính toán */

function months() { return ymRange(S.settings.windowStart, S.settings.windowEnd); }
function curYM() { return S.settings.currentMonth; }
function feeFor(m) { return Number(m && m.fee) > 0 ? Number(m.fee) : S.settings.monthlyFee; }
function memberById(id) { return S.members.find(m => m.id === id) || null; }
function duesFor(id) { return S.dues.find(d => d.member_id === id) || null; }

function statusOf(member, entry, ym) {
  const fee = feeFor(member);
  const start = member.obligation_start || S.settings.windowStart;
  if (member.status === 'inactive') return 'na';
  if (ym < start) return 'na';
  if (member.exempt) return 'exempt';
  const paid = (entry && entry.months[ym]) || 0;
  if (paid >= fee) return 'paid';
  if (paid > 0) return 'partial';
  if (ym > curYM()) {
    return (member.prepaid_to && ym <= member.prepaid_to) ? 'prepaid' : 'future';
  }
  return 'due';
}

function duesSummary(member) {
  const entry = duesFor(member.id);
  const fee = feeFor(member);
  const start = member.obligation_start || S.settings.windowStart;
  const res = {
    paidMonths: 0, dueMonths: 0, partialMonths: 0, debt: 0, paid: 0,
    credit: Number(member.prepaid_amount) || 0, prepaidMonths: 0, exempt: !!member.exempt,
    firstDue: null, lastPaid: null, qbs: (entry && entry.qbs_2025) || 0, cells: {}
  };
  if (!entry && member.status !== 'inactive') { /* vẫn tính nghĩa vụ */ }
  const monthsData = entry ? entry.months : {};
  months().forEach(ym => {
    const st = statusOf(member, entry, ym);
    res.cells[ym] = st;
    const paid = monthsData[ym] || 0;
    if (paid > 0) res.paid += paid;
    if (st === 'paid') { res.paidMonths++; res.lastPaid = ym; }
    else if (st === 'partial') { res.partialMonths++; res.dueMonths++; res.debt += fee - paid; if (!res.firstDue) res.firstDue = ym; }
    else if (st === 'due') { res.dueMonths++; res.debt += fee; if (!res.firstDue) res.firstDue = ym; }
    else if (st === 'prepaid') { res.prepaidMonths++; }
  });
  res.creditMonths = res.prepaidMonths;
  res.net = res.credit - res.debt;
  res.coveredThrough = coveredThrough(member, monthsData);
  return res;
}

function coveredThrough(member, monthsData) {
  let last = null;
  months().forEach(ym => {
    const st = statusOf(member, monthsData ? { months: monthsData } : null, ym);
    if (st === 'paid' || st === 'partial') last = ym;
  });
  if (member.prepaid_to && (!last || member.prepaid_to > last)) last = member.prepaid_to;
  return last;
}

function balanceLedger() {
  let bal = 0;
  return S.transactions.map(t => {
    bal += (t.type === 'thu' ? t.amount : -t.amount);
    return Object.assign({}, t, { balance: bal });
  });
}
function totals() {
  const t = { thu: 0, chi: 0 };
  S.transactions.forEach(x => { if (x.type === 'thu') t.thu += x.amount; else t.chi += x.amount; });
  t.balance = t.thu - t.chi;
  return t;
}
function allMemberStats() {
  return S.members.map(m => ({ m, s: duesSummary(m) }));
}

/* ------------------------------------------------------ 4. Linh kiện */

let modalOnClose = null;
function openModal(opts) {
  $('#modal-title').innerHTML = opts.title || '';
  $('#modal-body').innerHTML = opts.body || '';
  const foot = $('#modal-foot'); foot.innerHTML = '';
  (opts.actions || [{ label: 'Đóng', class: 'btn btn-quiet' }]).forEach(a => {
    const b = document.createElement('button');
    b.className = 'btn ' + (a.class || 'btn-quiet'); b.textContent = a.label;
    b.onclick = () => { if (!a.onClick || a.onClick($('#modal-body')) !== false) closeModal(); };
    foot.appendChild(b);
  });
  $('#modal').hidden = false;
  document.body.style.overflow = 'hidden';
  modalOnClose = opts.onMount || null;
  if (modalOnClose) modalOnClose($('#modal-body'));
  const first = $('#modal-body').querySelector('input,select,textarea');
  if (first) setTimeout(() => first.focus(), 40);
}
function closeModal() { $('#modal').hidden = true; document.body.style.overflow = ''; modalOnClose = null; }
$('#modal-close').onclick = closeModal;
$('#modal').addEventListener('mousedown', e => { if (e.target.id === 'modal') closeModal(); });
document.addEventListener('keydown', e => { if (e.key === 'Escape' && !$('#modal').hidden) closeModal(); });

function toast(msg, kind) {
  const el = document.createElement('div');
  el.className = 'toast ' + (kind || 'ok'); el.textContent = msg;
  $('#toast-wrap').appendChild(el);
  setTimeout(() => { el.style.opacity = '0'; el.style.transition = 'opacity .25s'; setTimeout(() => el.remove(), 260); }, 2600);
}

function field(id, label, value, type, extra) {
  const o = extra || {};
  const attr = String(id).replace(/^#/, '');
  if (type === 'select') {
    return `<div class="field"><label for="${attr}">${esc(label)}</label><select id="${attr}">` +
      o.options.map(op => `<option value="${esc(op.v)}"${op.v === value ? ' selected' : ''}>${esc(op.t)}</option>`).join('') +
      `</select>${o.tip ? `<span class="tip">${esc(o.tip)}</span>` : ''}</div>`;
  }
  if (type === 'textarea') {
    return `<div class="field"><label for="${attr}">${esc(label)}</label><textarea id="${attr}" rows="${o.rows || 2}">${esc(value || '')}</textarea></div>`;
  }
  return `<div class="field"><label for="${attr}">${esc(label)}</label><input id="${attr}" type="${type || 'text'}" value="${esc(value === null || value === undefined ? '' : value)}"${o.step ? ` step="${o.step}"` : ''}${o.placeholder ? ` placeholder="${esc(o.placeholder)}"` : ''}></div>`;
}
function val(id) { const el = $(id); return el ? el.value.trim() : ''; }
function numVal(id) { const v = val(id).replace(/[^\d.-]/g, ''); return v ? Number(v) : 0; }

/* ------------------------------------------------------- 5. Biểu đồ */

function chartBars(labels, a, b) {
  const W = 720, H = 210, PL = 46, PB = 34, PT = 12;
  const max = Math.max(1, ...a, ...b);
  const iw = W - PL - 12, ih = H - PB - PT;
  const step = iw / Math.max(1, labels.length);
  const bw = Math.max(5, Math.min(26, step * 0.32));
  let g = '';
  for (let i = 0; i <= 4; i++) {
    const y = PT + ih * (1 - i / 4);
    g += `<line x1="${PL}" y1="${y.toFixed(1)}" x2="${W - 8}" y2="${y.toFixed(1)}" stroke="#eef2f6"/>` +
         `<text x="${PL - 7}" y="${(y + 3.5).toFixed(1)}" font-size="10" fill="#9ca3af" text-anchor="end">${fmtShort(max * i / 4)}</text>`;
  }
  labels.forEach((L, i) => {
    const x = PL + step * i + step / 2;
    const ha = ih * (a[i] / max), hb = ih * (b[i] / max);
    g += `<rect x="${(x - bw - 1.5).toFixed(1)}" y="${(PT + ih - ha).toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(0, ha).toFixed(1)}" rx="2" fill="#0d9488"><title>Thu ${L}: ${money(a[i])}</title></rect>`;
    g += `<rect x="${(x + 1.5).toFixed(1)}" y="${(PT + ih - hb).toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(0, hb).toFixed(1)}" rx="2" fill="#e06b5a"><title>Chi ${L}: ${money(b[i])}</title></rect>`;
    g += `<text x="${x.toFixed(1)}" y="${H - 14}" font-size="10" fill="#6b7280" text-anchor="middle">${esc(L)}</text>`;
  });
  g += `<line x1="${PL}" y1="${PT + ih}" x2="${W - 8}" y2="${PT + ih}" stroke="#d7dee6"/>`;
  return `<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="Biểu đồ thu chi theo tháng">${g}</svg>`;
}

function chartArea(labels, vals) {
  const W = 720, H = 190, PL = 48, PB = 30, PT = 14;
  const max = Math.max(1, ...vals), min = Math.min(0, ...vals);
  const iw = W - PL - 12, ih = H - PB - PT, span = (max - min) || 1;
  const step = labels.length > 1 ? iw / (labels.length - 1) : 0;
  const pt = (i, v) => [PL + step * i, PT + ih * (1 - (v - min) / span)];
  let path = '', area = '';
  labels.forEach((L, i) => { const p = pt(i, vals[i]); path += (i ? 'L' : 'M') + p[0].toFixed(1) + ' ' + p[1].toFixed(1); });
  area = path + `L${(PL + step * (labels.length - 1)).toFixed(1)} ${PT + ih}L${PL} ${PT + ih}Z`;
  let g = '';
  for (let i = 0; i <= 3; i++) {
    const v = min + span * i / 3, y = PT + ih * (1 - i / 3);
    g += `<line x1="${PL}" y1="${y.toFixed(1)}" x2="${W - 8}" y2="${y.toFixed(1)}" stroke="#eef2f6"/>` +
         `<text x="${PL - 7}" y="${(y + 3.5).toFixed(1)}" font-size="10" fill="#9ca3af" text-anchor="end">${fmtShort(v)}</text>`;
  }
  g += `<path d="${area}" fill="rgba(13,148,136,.13)"/><path d="${path}" fill="none" stroke="#0f766e" stroke-width="2" stroke-linejoin="round"/>`;
  labels.forEach((L, i) => {
    const p = pt(i, vals[i]);
    g += `<circle cx="${p[0].toFixed(1)}" cy="${p[1].toFixed(1)}" r="3" fill="#fff" stroke="#0f766e" stroke-width="1.8"><title>${esc(L)}: ${money(vals[i])}</title></circle>`;
    if (labels.length <= 14 || i % 2 === 0)
      g += `<text x="${p[0].toFixed(1)}" y="${H - 11}" font-size="10" fill="#6b7280" text-anchor="middle">${esc(L)}</text>`;
  });
  return `<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="Diễn biến số dư quỹ">${g}</svg>`;
}

/* ------------------------------------------------------- 6. Góc nhìn */

const VIEW_META = {
  dashboard: ['Tổng quan', 'Diễn biến thu – chi, số dư quỹ và công nợ hội viên'],
  members: ['Hội viên', 'Hồ sơ, liên hệ và tình trạng quỹ của từng hội viên'],
  ledger: ['Thu chi & tồn quỹ', 'Nhật ký tất cả khoản thu, khoản chi và số dư theo dòng'],
  dues: ['Nộp quỹ & công nợ', 'Bảng theo dõi đóng quỹ hằng quý / hằng tháng của hội viên'],
  data: ['Dữ liệu & cài đặt', 'Đồng bộ với Excel, xuất nhập file, kiểm tra chất lượng dữ liệu']
};
if (PUBLIC_MODE) VIEW_META.members = ['Hội viên', 'Danh sách và tình trạng quỹ của từng hội viên'];
let currentView = 'dashboard';

function switchView(name) {
  currentView = name;
  $$('.nav-item').forEach(b => b.classList.toggle('is-active', b.dataset.view === name));
  $$('.view').forEach(v => v.classList.remove('is-active'));
  const el = $('#view-' + name); if (el) el.classList.add('is-active');
  $('#view-title').textContent = VIEW_META[name][0];
  $('#view-sub').textContent = VIEW_META[name][1];
  render(name);
  if (location.hash !== '#' + name) location.hash = name;
  window.scrollTo({ top: 0, behavior: 'smooth' });
  $('#sidebar').classList.remove('open');
}

function render(name) {
  ({ dashboard: renderDashboard, members: renderMembers, ledger: renderLedger, dues: renderDues, data: renderData })[name]();
  paintChrome();
}
function refresh() { render(currentView); }

function paintChrome() {
  const t = totals(), stats = allMemberStats();
  $('#side-balance').textContent = money(t.balance);
  $('#side-source').innerHTML = 'Trích từ Excel · cập nhật ' + esc(SEED.meta.extracted_at) +
    (PUBLIC_MODE ? '<br>Bản công khai · chỉ xem'
      : BACKEND ? '<br>Máy chủ: ' + esc(SYNC_LABEL[sync.state] || sync.state) + (sync.rev ? ' · lần lưu ' + sync.rev : '')
      : (S._edited ? '<br>Đã sửa trong trình duyệt' : ''));
  const chip = $('#sync-chip');
  if (chip) {
    chip.textContent = SYNC_LABEL[sync.state] || sync.state;
    chip.className = 'sync-chip ' + (sync.state === 'synced' || sync.state === 'fresh' ? 'ok'
      : sync.state === 'conflict' || sync.state === 'offline' ? 'bad' : 'wait');
    const save = $('#sync-push'); if (save) save.disabled = sync.state !== 'dirty' && sync.state !== 'conflict' && sync.state !== 'offline';
  }
  const nc = $$('.nav-count');
  nc.forEach(el => {
    const k = el.dataset.count;
    if (k === 'members') el.textContent = S.members.length;
    if (k === 'txns') el.textContent = S.transactions.length;
    if (k === 'debtors') {
      const n = stats.filter(x => x.s.dueMonths > 0 && !x.m.exempt && x.m.status !== 'inactive').length;
      el.textContent = n; el.classList.toggle('hot', n > 0);
    }
  });
}
function paintStamp() {
  $('#foot-stamp').textContent = PUBLIC_MODE
    ? 'Cập nhật số liệu: ' + SEED.meta.extracted_at + ' · bảng công khai, chỉ xem'
    : BACKEND
    ? (sync.state === 'synced' || sync.state === 'fresh'
        ? 'Số liệu lưu trên máy chủ' + (sync.at ? ' · lần lưu ' + new Date(sync.at).toLocaleString('vi-VN') : '')
        : '⚠ ' + (SYNC_LABEL[sync.state] || sync.state) + (sync.error ? ' — ' + sync.error : ''))
    : S._savedAt
    ? 'Đã lưu thay đổi lúc ' + new Date(S._savedAt).toLocaleString('vi-VN')
    : 'Chưa có thay đổi nào so với dữ liệu Excel';
}

/* ------------------------------------------------ DASHBOARD --------- */

function renderDashboard() {
  const t = totals(), stats = allMemberStats();
  const debtors = stats.filter(x => x.s.debt > 0 && !x.m.exempt && x.m.status !== 'inactive')
    .sort((a, b) => b.s.debt - a.s.debt);
  const totalDebt = debtors.reduce((s, x) => s + x.s.debt, 0);
  const credits = stats.filter(x => x.s.credit > 0).sort((a, b) => b.s.credit - a.s.credit);
  const upNext = ymAdd(curYM(), -11);
  const ml = ymRange(upNext, curYM());
  const thu = ml.map(() => 0), chi = ml.map(() => 0);
  S.transactions.forEach(x => {
    if (!x.date) return;
    const ym = x.date.slice(0, 7);
    const i = ml.indexOf(ym); if (i < 0) return;
    if (x.type === 'thu') thu[i] += x.amount; else chi[i] += x.amount;
  });
  const hist = [];
  let acc = 0;
  S.transactions.forEach(x => { acc += x.type === 'thu' ? x.amount : -x.amount; if (x.date) hist.push({ d: x.date, v: acc }); });
  const trend = []; let cursor = null;
  hist.forEach(h => { cursor = h; if (!trend.length || h.d.slice(0, 7) !== trend[trend.length - 1].k) trend.push({ k: h.d.slice(0, 7), v: h.v }); else trend[trend.length - 1].v = h.v; });
  const tlab = trend.map(x => ymLabel(x.k)), tval = trend.map(x => x.v);

  const active = S.members.filter(m => m.status !== 'inactive');
  const paidFully = stats.filter(x => !x.m.exempt && x.m.status !== 'inactive' && x.s.dueMonths === 0).length;

  const recent = balanceLedger().slice(-8).reverse();

  $('#view-dashboard').innerHTML = `
  <div class="grid grid-kpi" style="margin-bottom:16px">
    ${kpi('Tồn quỹ hiện tại', money(t.balance), `Kỳ sổ từ ${fmtDate(minDate())} đến nay`, t.balance >= 0 ? 'good' : 'bad')}
    ${kpi('Tổng thu kỳ này', money(t.thu), `Trong đó số dư đầu kỳ ${money(S.settings.carryOver)}`, 'info')}
    ${kpi('Tổng chi kỳ này', money(t.chi), `Trung bình ${money(Math.round(t.chi / Math.max(1, monthsTouched())))} / tháng`, 'warn')}
    ${kpi('Hội viên đang sinh hoạt', active.length, `${paidFully} người đã đóng đủ đến ${ymLabel(curYM())}`, '')}
    ${kpi('Công nợ quỹ hội viên', money(totalDebt), `${debtors.length} người còn thiếu`, debtors.length ? 'bad' : 'good')}
  </div>

  <div class="grid grid-2" style="margin-bottom:16px">
    <div class="card">
      <div class="card-head"><h3>Thu – chi 12 tháng gần nhất</h3>
        <span class="hint">Rê chuột vào cột để xem số tiền</span></div>
      <div class="card-body">
        ${chartBars(ml.map(ymLabel), thu, chi)}
        <div class="chart-legend"><span><i style="background:#0d9488"></i>Thu</span><span><i style="background:#e06b5a"></i>Chi</span></div>
      </div>
    </div>
    <div class="card">
      <div class="card-head"><h3>Diễn biến số dư quỹ</h3><span class="hint">Cuối mỗi tháng</span></div>
      <div class="card-body">
        ${tlab.length ? chartArea(tlab, tval) : '<div class="empty">Chưa đủ dữ liệu để vẽ</div>'}
        <div class="chart-legend"><span><i style="background:#0f766e"></i>Số dư lũy kế</span>
        <span class="muted">Số dư đầu kỳ ${fmtDate(minDate())}: ${money(S.settings.carryOver)}</span></div>
      </div>
    </div>
  </div>

  <div class="grid grid-2">
    <div class="card">
      <div class="card-head"><h3>Cần nhắc nộp quỹ</h3>
        <button class="btn btn-sm btn-ghost" data-goto="dues">Xem bảng lớn</button></div>
      <div class="card-body tight">
        ${debtors.length ? `<ol class="rank">${debtors.slice(0, 8).map((x, i) => `
          <li class="${i === 0 ? 'top1' : i < 3 ? 'top2' : ''}">
            <span class="rk">${i + 1}</span>
            <span class="nm">${esc(x.m.full_name)}
              <span class="sub">· ${x.s.dueMonths} tháng, từ ${ymLabel(x.s.firstDue)}</span></span>
            <span class="amt">${money(x.s.debt)}</span>
          </li>`).join('')}</ol>` : '<div class="empty"><strong>Không ai còn nợ</strong>Toàn bộ hội viên đã đóng quỹ đến kỳ hiện tại.</div>'}
        ${debtors.length > 8 ? `<div class="small muted" style="padding:10px 16px">Còn ${debtors.length - 8} người khác trong bảng lớn.</div>` : ''}
      </div>
    </div>

    <div class="card">
      <div class="card-head"><h3>Phát sinh mới ghi nhận</h3>
        <button class="btn btn-sm btn-ghost" data-goto="ledger">Sổ chi tiết</button></div>
      <div class="card-body tight">
        ${recent.length ? `<div class="list-x" style="border:0;max-height:none">${recent.map(x => `
          <div class="li"><span class="d">${fmtDate(x.date)}</span>
            <span class="t">${esc(x.description)}<br><span class="tiny muted">${esc(x.person || '')} · ${esc(x.category)}</span></span>
            <span class="v ${x.type}">${x.type === 'thu' ? '+' : '−'}${nf(x.amount)}</span></div>`).join('')}</div>`
        : '<div class="empty">Chưa có phát sinh</div>'}
      </div>
    </div>

    <div class="card">
      <div class="card-head"><h3>Người đóng dư / ứng trước</h3></div>
      <div class="card-body tight">
        ${credits.length ? `<ol class="rank">${credits.map(x => `
          <li><span class="rk">✓</span><span class="nm">${esc(x.m.full_name)}
            <span class="sub">· đến ${ymLabel(x.s.coveredThrough || curYM())}</span></span>
            <span class="amt credit">${money(x.s.credit)}</span></li>`).join('')}</ol>`
        : '<div class="empty">Chưa ghi nhận khoản đóng dư nào</div>'}
      </div>
    </div>

    <div class="card">
      <div class="card-head"><h3>Cơ cấu chi theo nhóm</h3></div>
      <div class="card-body">${spendBreakdown()}</div>
    </div>
  </div>`;

  $$('[data-goto]').forEach(b => b.onclick = () => switchView(b.dataset.goto));
}

function kpi(label, value, note, tone) {
  return `<div class="kpi ${tone || ''}"><div class="kpi-label">${esc(label)}</div>
    <div class="kpi-value">${esc(value)}</div><div class="kpi-note">${esc(note)}</div></div>`;
}
function minDate() {
  const d = S.transactions.filter(x => x.date).map(x => x.date).sort();
  return d[0] || todayISO();
}
function monthsTouched() {
  return new Set(S.transactions.filter(x => x.date).map(x => x.date.slice(0, 7))).size;
}
function spendBreakdown() {
  const map = {};
  S.transactions.filter(x => x.type === 'chi').forEach(x => { map[x.category] = (map[x.category] || 0) + x.amount; });
  const arr = Object.keys(map).map(k => [k, map[k]]).sort((a, b) => b[1] - a[1]);
  if (!arr.length) return '<div class="empty">Chưa có khoản chi</div>';
  const max = arr[0][1], sum = arr.reduce((s, x) => s + x[1], 0);
  return `<div class="bars">${arr.map(([k, v]) => `
    <div class="bar-row"><span>${esc(k)}</span><span class="num strong">${money(v)} <span class="tiny muted">(${(v * 100 / sum).toFixed(0)}%)</span></span>
    <span class="bar-track"><span class="bar-fill ${v === max ? 'red' : ''}" style="width:${(v * 100 / max).toFixed(1)}%"></span></span></div>`).join('')}</div>
    <p class="tiny muted" style="margin-top:10px">Tổng chi ghi nhận: ${money(sum)}</p>`;
}

/* --------------------------------------------------- HỘI VIÊN --------- */

const memberFilter = { q: '', role: '', status: '', sort: 'name' };

function renderMembers() {
  const stats = {}; allMemberStats().forEach(x => stats[x.m.id] = x.s);
  const roles = Array.from(new Set(S.members.map(m => m.role).filter(Boolean))).sort();
  let rows = S.members.filter(m => {
    if (memberFilter.role && m.role !== memberFilter.role) return false;
    if (memberFilter.status === 'active' && m.status === 'inactive') return false;
    if (memberFilter.status === 'inactive' && m.status !== 'inactive') return false;
    if (memberFilter.status === 'debt' && !(stats[m.id].debt > 0)) return false;
    if (memberFilter.q) {
      const hay = [m.full_name, m.short_name, m.role, m.address, m.phone, (m.source_names || []).join(' ')].join(' ').toLowerCase();
      if (!normVN(hay).includes(normVN(memberFilter.q))) return false;
    }
    return true;
  });
  const dir = memberFilter.sort.startsWith('-') ? -1 : 1;
  const key = memberFilter.sort.replace('-', '');
  rows.sort((a, b) => {
    if (key === 'debt') return (stats[b.id].debt - stats[a.id].debt) * -dir;
    if (key === 'join') return String(a.join_date || '9999').localeCompare(String(b.join_date || '9999')) * dir;
    if (key === 'age') return ((a.birth_year || 9999) - (b.birth_year || 9999)) * dir;
    return normVN(a.full_name).localeCompare(normVN(b.full_name)) * dir;
  });

  const contactCol = PUBLIC_MODE ? '' : '<th>Liên hệ</th>';
  const actionCol = PUBLIC_MODE ? '' : '<th></th>';

  $('#view-members').innerHTML = `
  <div class="toolbar">
    <div class="field search"><label>Tìm hội viên</label>
      <input id="mf-q" placeholder="${PUBLIC_MODE ? 'Tên, chức vụ…' : 'Tên, số điện thoại, địa chỉ…'}" value="${esc(memberFilter.q)}"></div>
    <div class="field"><label>Chức vụ</label><select id="mf-role">
      <option value="">Tất cả</option>${roles.map(r => `<option${r === memberFilter.role ? ' selected' : ''}>${esc(r)}</option>`).join('')}</select></div>
    <div class="field"><label>Trạng thái</label><select id="mf-status">
      <option value="">Tất cả</option>
      <option value="active"${memberFilter.status === 'active' ? ' selected' : ''}>Đang sinh hoạt</option>
      <option value="inactive"${memberFilter.status === 'inactive' ? ' selected' : ''}>Đã dừng</option>
      <option value="debt"${memberFilter.status === 'debt' ? ' selected' : ''}>Còn nợ quỹ</option></select></div>
    <div class="field"><label>Sắp xếp</label><select id="mf-sort">
      <option value="name">Theo tên A→Z</option>
      <option value="-name">Theo tên Z→A</option>
      <option value="-debt">Nhiều nợ nhất</option>
      <option value="join">Ngày tham gia</option>
      <option value="age">Năm sinh</option></select></div>
    ${PUBLIC_MODE ? '' : '<button class="btn" id="mf-add">+ Thêm hội viên</button>'}
    <button class="btn btn-quiet" id="mf-csv">Xuất CSV</button>
  </div>

  <div class="card">
    <div class="card-head"><h3>${rows.length} hội viên</h3>
      <span class="hint">Nhấp vào dòng để xem hồ sơ và lịch sử nộp quỹ</span></div>
    <div class="card-body tight"><div class="table-wrap">
      <table class="tbl"><thead><tr>
        <th style="width:34px">STT</th><th>Họ và tên</th><th>Chức vụ</th>
        <th class="n">Năm sinh</th><th>Ngày tham gia</th>${contactCol}
        <th class="c">Đã đóng</th><th class="n">Còn nợ</th><th class="n">Đóng dư</th>${actionCol}
      </tr></thead><tbody>
      ${rows.map((m, i) => {
        const s = stats[m.id];
        return `<tr data-id="${m.id}" style="cursor:pointer">
          <td class="muted">${i + 1}</td>
          <td class="strong">${esc(m.full_name)}
            ${m.status === 'inactive' ? '<span class="badge">Đã dừng</span>' : ''}
            ${m.exempt ? '<span class="badge info">Miễn quỹ</span>' : ''}
            ${(m.note_rules || []).length ? '' : ''}</td>
          <td>${m.role ? `<span class="badge role">${esc(m.role)}</span>` : '<span class="muted">—</span>'}</td>
          <td class="n">${m.birth_year ? m.birth_year + (m.birth_date ? ' <span class="tiny muted">(' + fmtDate(m.birth_date) + ')</span>' : '') : '—'}</td>
          <td class="nowrap">${m.join_date ? fmtDate(m.join_date) : '<span class="muted">chưa rõ</span>'}${m.join_date_fix ? `<span class="flag fix" title="${esc(m.join_date_fix)}"></span>` : ''}</td>
          ${PUBLIC_MODE ? '' : `<td class="small">${m.phone ? '<div>' + esc(m.phone) + '</div>' : ''}${m.address ? '<div class="muted tiny">' + esc(m.address) + '</div>' : ''}${!m.phone && !m.address ? '<span class="muted">—</span>' : ''}</td>`}
          <td class="c">${s.exempt ? '<span class="badge info">miễn</span>' : (s.paidMonths + s.partialMonths) + ' <span class="tiny muted">tháng</span>'}${s.prepaidMonths ? ` <span class="badge info">${s.prepaidMonths}</span>` : ''}</td>
          <td class="n" style="color:${s.debt ? 'var(--bad)' : 'var(--ink-400)'};font-weight:${s.debt ? 700 : 400}">${s.debt ? money(s.debt) : '—'}</td>
          <td class="n" style="color:${s.credit ? 'var(--info)' : 'var(--ink-400)'}">${s.credit ? money(s.credit) : '—'}</td>
          ${PUBLIC_MODE ? '' : `<td><span class="cell-actions"><button class="mini-btn" data-edit="${m.id}">Sửa</button></span></td>`}
        </tr>`;
      }).join('')}
      </tbody></table>
      ${rows.length ? '' : '<div class="empty"><strong>Không tìm thấy hội viên nào</strong>Thử đổi từ khóa hoặc bộ lọc.</div>'}
    </div></div>
  </div>`;

  const bind = (id, ev, fn) => { const el = $(id); if (el) el[ev] = fn; };
  bind('#mf-q', 'oninput', e => { memberFilter.q = e.target.value; keepScroll(renderMembers); });
  bind('#mf-role', 'onchange', e => { memberFilter.role = e.target.value; renderMembers(); });
  bind('#mf-status', 'onchange', e => { memberFilter.status = e.target.value; renderMembers(); });
  bind('#mf-sort', 'onchange', e => { memberFilter.sort = e.target.value; renderMembers(); });
  bind('#mf-add', 'onclick', () => memberForm(null));
  bind('#mf-csv', 'onclick', exportMembersCSV);
  $$('#view-members tbody tr').forEach(tr => {
    tr.onclick = e => { if (e.target.dataset.edit) return; memberDetail(tr.dataset.id); };
  });
  $$('#view-members [data-edit]').forEach(b => b.onclick = e => { e.stopPropagation(); memberForm(memberById(b.dataset.edit)); });
}
function keepScroll(fn) { const y = window.scrollY; fn(); window.scrollTo(0, y); }
function normVN(s) {
  return String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/\s+/g, ' ').trim();
}

function memberForm(m) {
  const isNew = !m;
  const d = m || { full_name: '', short_name: '', role: 'Hội Viên', birth_year: '', birth_date: '', join_date: '', address: '', phone: '', note: '', status: 'active', exempt: false, obligation_start: '', prepaid_amount: 0, prepaid_to: '', fee: '' };
  openModal({
    title: isNew ? 'Thêm hội viên mới' : 'Sửa hồ sơ · ' + esc(d.full_name),
    body: `<div class="form-grid">
      ${field('#f-name', 'Họ và tên *', d.full_name, 'text', { placeholder: 'NGUYỄN VĂN A' })}
      ${field('#f-short', 'Tên gọi / viết tắt', d.short_name)}
      ${field('#f-role', 'Chức vụ', d.role, 'select', { options: ['', 'Chủ Tịch', 'Phó Chủ Tịch', 'Thư Ký; Kế Toán', 'GĐ Kỹ Thuật', 'Ủy Viên', 'Hội Viên'].map(v => ({ v: v || '—', t: v || '(chưa rõ)' })) })}
      ${field('#f-year', 'Năm sinh', d.birth_year || '', 'number', { step: 1 })}
      ${field('#f-bdate', 'Ngày sinh', d.birth_date || '', 'date')}
      ${field('#f-join', 'Ngày tham gia CLB', d.join_date || '', 'date')}
      ${field('#f-phone', 'Số điện thoại', d.phone)}
      ${field('#f-status', 'Trạng thái sinh hoạt', d.status, 'select', { options: [{ v: 'active', t: 'Đang sinh hoạt' }, { v: 'inactive', t: 'Đã dừng / ra khỏi CLB' }] })}
      ${field('#f-fee', 'Quỹ tháng riêng (bỏ trống = dùng mức chung)', d.fee || '', 'number', { step: 1000 })}
      ${field('#f-oblig', 'Bắt đầu phải đóng từ tháng', d.obligation_start || '', 'month')}
      ${field('#f-prepaid', 'Số tiền đóng dư / ứng trước', d.prepaid_amount || 0, 'number', { step: 1000 })}
      ${field('#f-prepaidto', 'Đóng dư đến hết tháng', d.prepaid_to || '', 'month')}
      ${field('#f-addr', 'Địa chỉ', d.address, 'text')}
      ${field('#f-note', 'Ghi chú', d.note, 'textarea')}
      <div class="field" style="grid-column:1/-1"><label class="check"><input type="checkbox" id="f-exempt" ${d.exempt ? 'checked' : ''}>
        <span>Miễn đóng quỹ thường kỳ (hội viên danh dự, khách…)</span></label></div>
    </div>`,
    actions: [
      { label: 'Hủy', class: 'btn btn-quiet' },
      { label: isNew ? 'Tạo hội viên' : 'Lưu hồ sơ', class: 'btn', onClick: () => {
        const name = val('#f-name');
        if (!name) { toast('Phải nhập họ và tên', 'err'); return false; }
        const payload = {
          full_name: name.toUpperCase(), short_name: val('#f-short'), role: val('#f-role') === '—' ? '' : val('#f-role'),
          birth_year: numVal('#f-year') || null, birth_date: val('#f-bdate') || null, join_date: val('#f-join') || null,
          phone: val('#f-phone'), address: val('#f-addr'), note: val('#f-note'), status: val('#f-status'),
          exempt: $('#f-exempt').checked, obligation_start: val('#f-oblig') || null,
          prepaid_amount: numVal('#f-prepaid'), prepaid_to: val('#f-prepaidto') || null,
          fee: numVal('#f-fee') || null
        };
        if (isNew) {
          const m2 = Object.assign({ id: uid('HV', S.members), source_names: [payload.full_name], alias_keys: [normVN(payload.full_name)], in_dues_sheet: false, in_profile_sheet: true, note_rules: [] }, payload);
          S.members.push(m2);
          S.dues.push({ member_id: m2.id, member_name: m2.full_name, months: {}, qbs_2025: null, note: '', row: null });
          toast('Đã thêm ' + m2.full_name, 'ok');
        } else {
          const prevJoin = m.join_date;
          Object.assign(m, payload);
          if (m.join_date !== prevJoin) delete m.join_date_fix;
          const de = duesFor(m.id); if (de) de.member_name = m.full_name;
          toast('Đã lưu hồ sơ ' + m.full_name, 'ok');
        }
        persist(); refresh();
      } }
    ]
  });
}

function memberDetail(id) {
  const m = memberById(id); if (!m) return;
  const s = duesSummary(m);
  const my = balanceLedger().filter(t => (t.person || '').toLowerCase() && normVN(t.person).includes(normVN(m.short_name || m.full_name))).slice(-14).reverse();
  const msc = months();
  openModal({
    title: esc(m.full_name),
    body: `<div class="detail-head">
        <div class="avatar">${esc(initials(m.full_name))}</div>
        <div style="flex:1;min-width:180px">
          ${m.role ? `<span class="badge role">${esc(m.role)}</span> ` : ''}
          ${m.exempt ? '<span class="badge info">Miễn quỹ</span> ' : ''}
          ${m.status === 'inactive' ? '<span class="badge">Đã dừng sinh hoạt</span> ' : ''}
          ${PUBLIC_MODE || (m.source_names || []).length <= 1 ? '' : `<div class="tiny muted" style="margin-top:4px">Tên khác trong Excel: ${(m.source_names || []).map(esc).join(' · ')}</div>`}
          ${(m.note_rules || []).length ? `<div class="tiny" style="margin-top:4px;color:var(--teal-700)">${m.note_rules.map(esc).join(' · ')}</div>` : ''}
        </div></div>
      <div class="kv">
        <div><dt>Năm sinh</dt><dd>${m.birth_year || '—'}${m.birth_date ? ' (' + fmtDate(m.birth_date) + ')' : ''}</dd></div>
        <div><dt>Ngày tham gia</dt><dd>${m.join_date ? fmtDate(m.join_date) : '—'}${m.join_date_fix ? `<div class="tiny muted">Đã chỉnh: ${esc(m.join_date_fix)}</div>` : ''}</dd></div>
        ${PUBLIC_MODE ? '' : `<div><dt>Điện thoại</dt><dd>${m.phone ? `<a href="tel:${esc(m.phone)}">${esc(m.phone)}</a>` : '—'}</dd></div>`}
        <div><dt>Đã đóng quỹ</dt><dd>${money(s.paid)}</dd></div>
        <div><dt>Còn nợ</dt><dd style="color:${s.debt ? 'var(--bad)' : 'inherit'}">${s.debt ? money(s.debt) + ' (' + s.dueMonths + ' tháng)' : '0 đ'}</dd></div>
        <div><dt>Đóng dư đến</dt><dd>${s.coveredThrough ? ymLabel(s.coveredThrough) : '—'}</dd></div>
      </div>
      ${m.address ? `<p class="small" style="margin-bottom:14px"><b>Địa chỉ:</b> ${esc(m.address)}</p>` : ''}
      ${m.note ? `<div class="note info" style="margin-bottom:14px"><b>Ghi chú:</b> ${esc(m.note)}</div>` : ''}
      <h4 style="font-size:13px;margin-bottom:8px">Lược đồ nộp quỹ ${ymLabel(msc[0])} → ${ymLabel(msc[msc.length - 1])}</h4>
      <div class="table-wrap" style="margin-bottom:16px"><table class="matrix"><thead><tr>
        ${msc.map(k => `<th class="${k === curYM() ? 'col-cur' : ''}">${k.slice(5)}</th>`).join('')}</tr></thead>
        <tbody><tr><th>${esc(m.short_name || m.full_name)}</th>
        ${msc.map(k => { const st = s.cells[k]; const p = (duesFor(m.id).months || {})[k]; return `<td class="mcell ${st}" title="${esc(labelOf(st))}${p ? ' · ' + nf(p) + ' đ' : ''}">${cellMark(st, p)}</td>`; }).join('')}
        </tr></tbody></table></div>
      ${my.length ? `<h4 style="font-size:13px;margin-bottom:8px">Phát sinh liên quan trong nhật ký</h4>
        <div class="list-x">${my.map(t => `<div class="li"><span class="d">${fmtDate(t.date)}</span><span class="t">${esc(t.description)}</span><span class="v ${t.type}">${t.type === 'thu' ? '+' : '−'}${nf(t.amount)}</span></div>`).join('')}</div>` : ''}`,
    actions: PUBLIC_MODE ? [{ label: 'Đóng', class: 'btn btn-quiet' }] : [
      { label: 'Đóng', class: 'btn btn-quiet' },
      { label: 'Sửa hồ sơ', class: 'btn btn-ghost', onClick: () => { setTimeout(() => memberForm(m), 10); } },
      { label: 'Xóa hội viên', class: 'btn-danger', onClick: () => { removeMember(m); return false; } }
    ]
  });
}
function removeMember(m) {
  const linked = S.dues.find(x => x.member_id === m.id);
  const paid = linked ? Object.keys(linked.months || {}).length : 0;
  confirmBox('Xóa hội viên?', `<p>Bạn sắp xóa <b>${esc(m.full_name)}</b> khỏi danh sách.</p>
    ${paid ? `<p class="small">Hội viên này đang có <b>${paid} tháng</b> đã ghi nộp trong bảng quỹ; các dòng thu nối với bảng quỹ cũng sẽ bị xóa theo.</p>` : ''}
    <p class="muted small">Dùng nút “Khôi phục nguyên bản Excel” ở mục Dữ liệu để lấy lại bản gốc.</p>`, () => {
    S.members = S.members.filter(x => x.id !== m.id);
    S.dues = S.dues.filter(x => x.member_id !== m.id);
    S.transactions = S.transactions.filter(x => !x.dues_key || x.dues_key.split('|')[0] !== m.id);
    persist(); refresh(); toast('Đã xóa ' + m.full_name + ' khỏi danh sách', 'info');
  });
}
function initials(name) {
  const p = String(name).trim().split(/\s+/);
  return ((p[p.length - 2] || p[0] || '?')[0] + (p[p.length - 1] || '')[0]).toUpperCase();
}
function cellMark(st, paid) {
  if (st === 'paid') return paid && paid !== S.settings.monthlyFee ? nf(paid).replace(/\.000$/, 'k') : '✓';
  if (st === 'partial') return '±';
  if (st === 'due') return 'Nợ';
  if (st === 'prepaid') return 'ỨT';
  if (st === 'exempt') return 'MD';
  if (st === 'future') return '·';
  return '';
}

/* ------------------------------------------------------ THU CHI ------- */

const ledFilter = { q: '', type: '', category: '', month: '', byRecord: true };

function renderLedger() {
  const rows = balanceLedger();
  const cats = Array.from(new Set(S.transactions.map(t => t.category))).sort();
  const seen = new Set(); const monthsAvail = [];
  rows.forEach(t => { if (t.date && !seen.has(t.date.slice(0, 7))) { seen.add(t.date.slice(0, 7)); monthsAvail.push(t.date.slice(0, 7)); } });
  monthsAvail.sort().reverse();

  let list = rows.map((t, i) => Object.assign({}, t, { seq: i + 1 }))
    .filter(t => {
      if (ledFilter.type && t.type !== ledFilter.type) return false;
      if (ledFilter.category && t.category !== ledFilter.category) return false;
      if (ledFilter.month && (!t.date || t.date.slice(0, 7) !== ledFilter.month)) return false;
      if (ledFilter.q) {
        const hay = [t.description, t.person, t.note, t.category].join(' ').toLowerCase();
        if (!normVN(hay).includes(normVN(ledFilter.q))) return false;
      }
      return true;
    });
  if (!ledFilter.byRecord) list = list.slice().sort((a, b) => String(a.date || '9999').localeCompare(String(b.date || '9999')) || a.seq - b.seq);

  const sumT = list.filter(t => t.type === 'thu').reduce((s, x) => s + x.amount, 0);
  const sumC = list.filter(t => t.type === 'chi').reduce((s, x) => s + x.amount, 0);

  $('#view-ledger').innerHTML = `
  <div class="toolbar">
    <div class="field search"><label>Tìm trong nhật ký</label>
      <input id="lf-q" placeholder="Nội dung, người nộp, ghi chú…" value="${esc(ledFilter.q)}"></div>
    <div class="field"><label>Loại</label><select id="lf-type">
      <option value="">Thu + Chi</option><option value="thu"${ledFilter.type === 'thu' ? ' selected' : ''}>Chỉ thu</option>
      <option value="chi"${ledFilter.type === 'chi' ? ' selected' : ''}>Chỉ chi</option></select></div>
    <div class="field"><label>Nhóm</label><select id="lf-cat"><option value="">Tất cả nhóm</option>
      ${cats.map(c => `<option${c === ledFilter.category ? ' selected' : ''}>${esc(c)}</option>`).join('')}</select></div>
    <div class="field"><label>Tháng</label><select id="lf-month"><option value="">Mọi tháng</option>
      ${monthsAvail.map(mo => `<option value="${mo}"${mo === ledFilter.month ? ' selected' : ''}>${ymLabel(mo)}</option>`).join('')}</select></div>
    <div class="spacer"></div>
    <div class="pill-toggle"><button class="${ledFilter.byRecord ? 'on' : ''}" id="lf-ord-rec">Theo thứ tự ghi</button>
      <button class="${!ledFilter.byRecord ? 'on' : ''}" id="lf-ord-date">Theo ngày</button></div>
    ${PUBLIC_MODE ? '' : '<button class="btn" id="lf-add">+ Thêm khoản</button>'}
    <button class="btn btn-quiet" id="lf-csv">Xuất CSV</button>
  </div>

  <div class="grid grid-kpi" style="margin-bottom:16px">
    ${kpi('Số dòng đang hiển thị', nf(list.length), 'Tổng sổ: ' + nf(rows.length) + ' dòng', '')}
    ${kpi('Cộng thu (bộ lọc)', money(sumT), '', 'good')}
    ${kpi('Cộng chi (bộ lọc)', money(sumC), '', 'bad')}
    ${kpi('Chênh lệch', money(sumT - sumC), 'Bản in đối chiếu được', 'info')}
  </div>

  <div class="card">
    <div class="card-head"><h3>Nhật ký thu chi</h3>
      <span class="hint">Cột “Số dư” tính theo thứ tự ghi trong Excel — bản chất sổ quỹ, không sắp lại theo ngày</span></div>
    <div class="card-body tight"><div class="table-wrap" style="max-height:72vh">
      <table class="tbl"><thead><tr>
        <th style="width:44px">#</th><th style="width:92px">Ngày</th><th style="width:52px">Loại</th>
        <th class="w-desc">Nội dung</th><th style="width:110px">Người thu/chi</th><th style="width:130px">Nhóm</th>
        <th class="n" style="width:104px">Thu</th><th class="n" style="width:104px">Chi</th>
        <th class="n" style="width:112px">Số dư</th>${PUBLIC_MODE ? '' : '<th style="width:78px"></th>'}</tr></thead>
      <tbody>
      ${list.map(t => `<tr data-id="${t.id}">
        <td class="muted">${t.seq}</td>
        <td class="nowrap">${t.date ? fmtDate(t.date) : `<span class="muted">${esc(t.date_raw || '—')}</span>`}${t.date_fix ? `<span class="flag fix" title="Sổ Excel ghi ngược tháng/ngày (${esc(t.date_fix)}) — đã đảo lại"></span>` : ''}${t.date && isOutOfOrder(t) ? '<span class="flag" title="Ngày ghi không theo thứ tự"></span>' : ''}</td>
        <td><span class="badge ${t.type === 'thu' ? 'good' : 'bad'}">${t.type}</span></td>
        <td>${esc(t.description)}${t.note ? `<div class="tiny muted">${esc(t.note)}</div>` : ''}</td>
        <td class="small">${esc(t.person || '—')}</td>
        <td class="tiny">${esc(t.category)}</td>
        <td class="n" style="color:var(--good);font-weight:600">${t.type === 'thu' ? nf(t.amount) : ''}</td>
        <td class="n" style="color:var(--bad);font-weight:600">${t.type === 'chi' ? nf(t.amount) : ''}</td>
        <td class="n ${t.balance !== null && t.balance < 0 ? '' : 'strong'}" style="color:${t.balance < 0 ? 'var(--bad)' : 'inherit'}">${t.balance === null ? '—' : nf(t.balance)}</td>
        ${PUBLIC_MODE ? '' : `<td><span class="cell-actions"><button class="mini-btn" data-e="${t.id}">Sửa</button>
          <button class="mini-btn danger" data-d="${t.id}">Xóa</button></span></td>`}</tr>`).join('')}
      </tbody>
      <tfoot><tr class="total-row"><td colspan="6">Cộng theo bộ lọc</td>
        <td class="n">${nf(sumT)}</td><td class="n">${nf(sumC)}</td>
        <td class="n">${nf(sumT - sumC)}</td>${PUBLIC_MODE ? '' : '<td></td>'}</tr></tfoot></table>
      ${list.length ? '' : '<div class="empty"><strong>Không có dòng nào khớp bộ lọc</strong>Đổi loại, nhóm hoặc xóa từ khóa tìm kiếm.</div>'}
    </div></div>
  </div>`;

  const bind = (id, ev, fn) => { const el = $(id); if (el) el[ev] = fn; };
  bind('#lf-q', 'oninput', e => { ledFilter.q = e.target.value; keepScroll(renderLedger); });
  ['type', 'cat', 'month'].forEach(k => bind('#lf-' + k, 'onchange', e => { ledFilter[k === 'cat' ? 'category' : k] = e.target.value; renderLedger(); }));
  bind('#lf-ord-rec', 'onclick', () => { ledFilter.byRecord = true; renderLedger(); });
  bind('#lf-ord-date', 'onclick', () => { ledFilter.byRecord = false; renderLedger(); });
  bind('#lf-add', 'onclick', () => txnForm(null));
  bind('#lf-csv', 'onclick', exportLedgerCSV);
  $$('#view-ledger [data-e]').forEach(b => b.onclick = () => txnForm(S.transactions.find(t => t.id === b.dataset.e)));
  $$('#view-ledger [data-d]').forEach(b => b.onclick = () => deleteTxn(b.dataset.d));
}
function isOutOfOrder(t) {
  if (!t.date) return false;
  const arr = S.transactions.filter(x => x.date && x.row);
  const i = arr.indexOf(arr.find(x => x.id === t.id));
  if (i <= 0) return false;
  return arr[i].date < arr[i - 1].date;
}

function txnForm(t) {
  const isNew = !t;
  const d = t || { date: todayISO(), type: 'thu', description: '', person: 'Dũng', amount: S.settings.monthlyFee, note: '', category: 'Quỹ hội viên' };
  const cats = Array.from(new Set(S.transactions.map(x => x.category).concat(['Quỹ hội viên', 'Điện - Nước', 'Bóng - Dụng cụ', 'Làm sân / CSVC', 'Ăn uống - Liên hoan', 'Thăm hỏi - Hiếu hỷ', 'Giải thưởng - Thi đấu', 'Ủng hộ - Kết dư', 'Thuê - In ấn', 'Tạm ứng', 'Quỹ - khoản khác', 'Chi khác']))).sort();
  openModal({
    title: isNew ? 'Ghi nhận khoản thu / chi' : 'Sửa dòng ' + esc(t.id),
    body: `<div class="form-grid">
      ${field('#t-date', 'Ngày phát sinh *', d.date || '', 'date')}
      ${field('#t-type', 'Loại', d.type, 'select', { options: [{ v: 'thu', t: 'THU — tiền vào quỹ' }, { v: 'chi', t: 'CHI — tiền ra quỹ' }] })}
      ${field('#t-amount', 'Số tiền (đồng) *', d.amount || '', 'number', { step: 1000 })}
      ${field('#t-person', 'Người nộp / người chi', d.person || '')}
      ${field('#t-cat', 'Nhóm khoản', d.category, 'select', { options: cats.map(c => ({ v: c, t: c })) })}
      ${field('#t-desc', 'Nội dung *', d.description, 'textarea', { rows: 3 })}
      ${field('#t-note', 'Ghi chú thêm', d.note || '')}
    </div>`,
    actions: [
      { label: 'Hủy', class: 'btn btn-quiet' },
      { label: isNew ? 'Ghi sổ' : 'Lưu thay đổi', class: 'btn', onClick: () => {
        const desc = val('#t-desc'), amt = numVal('#t-amount');
        if (!desc) { toast('Chưa nhập nội dung', 'err'); return false; }
        if (!amt || amt <= 0) { toast('Số tiền phải lớn hơn 0', 'err'); return false; }
        const payload = { date: val('#t-date') || todayISO(), type: val('#t-type'), amount: amt, person: val('#t-person'), category: val('#t-cat'), description: desc, note: val('#t-note') };
        if (isNew) {
          S.transactions.push(Object.assign({ id: uid('T', S.transactions), source: 'Nhap tay', recorded_balance: null, row: null, date_raw: null }, payload));
          toast('Đã ghi sổ: ' + money(amt) + ' (' + payload.type + ')', 'ok');
        } else { Object.assign(t, payload); toast('Đã cập nhật dòng ' + t.id, 'ok'); }
        persist(); refresh();
      } }
    ]
  });
}
function deleteTxn(id) {
  const t = S.transactions.find(x => x.id === id); if (!t) return;
  confirmBox('Xóa dòng nhật ký?', `<p>Bạn sắp xóa <b>${esc(t.description)}</b> — ${money(t.amount)} ngày ${fmtDate(t.date)}.</p><p class="muted small">Hành động này chỉ ảnh hưởng dữ liệu đang lưu trong trình duyệt. Dùng nút “Khôi phục nguyên bản Excel” ở mục Dữ liệu để lấy lại bản gốc.</p>`, () => {
    S.transactions = S.transactions.filter(x => x.id !== id);
    persist(); refresh(); toast('Đã xóa khỏi nhật ký', 'info');
  });
}
function confirmBox(title, html, onYes, yesLabel) {
  openModal({ title: esc(title), body: html, actions: [
    { label: 'Không', class: 'btn btn-quiet' },
    { label: yesLabel || 'Đồng ý xóa', class: yesLabel ? 'btn' : 'btn-danger', onClick: onYes }
  ] });
}

/* ------------------------------------------------------ NỘP QUỸ ------- */

const duesFilter = { q: '', only: '' };

function renderDues() {
  const msc = months();
  const stats = allMemberStats();
  const totalDebt = stats.reduce((s, x) => s + x.s.debt, 0);
  const totalPaid = stats.reduce((s, x) => s + x.s.paid, 0);
  const totalCredit = stats.reduce((s, x) => s + x.s.credit, 0);
  const nDue = stats.filter(x => x.s.dueMonths > 0 && !x.m.exempt && x.m.status !== 'inactive').length;
  let rows = stats.filter(x => {
    if (duesFilter.only === 'debt' && !(x.s.dueMonths > 0)) return false;
    if (duesFilter.only === 'ok' && x.s.dueMonths > 0) return false;
    if (duesFilter.only === 'credit' && !(x.s.credit > 0)) return false;
    if (duesFilter.q && !normVN(x.m.full_name + ' ' + x.m.short_name).includes(normVN(duesFilter.q))) return false;
    return true;
  });
  if (duesFilter.only === 'debt') rows.sort((a, b) => b.s.debt - a.s.debt);
  const colTotals = {};
  msc.forEach(k => colTotals[k] = stats.reduce((s, x) => s + ((duesFor(x.m.id).months || {})[k] || 0), 0));

  $('#view-dues').innerHTML = `
  <div class="grid grid-kpi" style="margin-bottom:16px">
    ${kpi('Quỹ hội viên đã thu', money(totalPaid), 'Trong khung ' + ymLabel(msc[0]) + ' → ' + ymLabel(msc[msc.length - 1]), 'info')}
    ${kpi('Còn phải thu', money(totalDebt), nDue + ' hội viên còn thiếu', nDue ? 'bad' : 'good')}
    ${kpi('Đóng dư / ứng trước', money(totalCredit), stats.filter(x => x.s.credit > 0).length + ' người', 'good')}
    ${kpi('Mức quỹ tháng', money(S.settings.monthlyFee), PUBLIC_MODE ? 'Theo quy định của CLB' : 'Sửa ở mục Dữ liệu & cài đặt', '')}
  </div>

  <div class="toolbar">
    <div class="field search"><label>Tìm hội viên</label><input id="df-q" value="${esc(duesFilter.q)}" placeholder="Nhập tên…"></div>
    <div class="pill-toggle">
      <button class="${duesFilter.only === '' ? 'on' : ''}" data-only="">Tất cả</button>
      <button class="${duesFilter.only === 'debt' ? 'on' : ''}" data-only="debt">Đang nợ</button>
      <button class="${duesFilter.only === 'ok' ? 'on' : ''}" data-only="ok">Đã đóng đủ</button>
      <button class="${duesFilter.only === 'credit' ? 'on' : ''}" data-only="credit">Đóng dư</button>
    </div>
    <div class="spacer"></div>
    ${PUBLIC_MODE ? '' : `<button class="btn btn-ghost" id="df-markcur">Nhắc nộp tháng ${ymLabel(curYM())}</button>`}
    <button class="btn btn-quiet" id="df-csv">Xuất CSV bảng quỹ</button>
  </div>

  <div class="card">
    <div class="card-head"><h3>Bảng theo dõi nộp quỹ</h3>
      <span class="hint">${PUBLIC_MODE ? 'Ô xanh = đã đóng đủ, vàng = đóng thiếu, đỏ = còn nợ — số liệu trích từ bảng quỹ trong file Excel' : 'Nhấp vào một ô để đánh dấu đã nộp / bỏ đánh dấu — mỗi lần đánh dấu có thể ghi thẳng vào nhật ký thu'}</span></div>
    <div class="card-body tight"><div class="table-wrap" style="max-height:74vh">
      <table class="matrix"><thead><tr>
        <th class="corner">Hội viên</th>
        ${msc.map(k => `<th class="${k === curYM() ? 'col-cur' : ''}" title="${ymLabel(k)} · Quý ${qOf(k)}">${k.slice(5)}/${k.slice(2, 4)}</th>`).join('')}
        <th class="n" style="min-width:92px">QBS 2025</th><th class="n" style="min-width:96px">Đã đóng</th>
        <th class="n" style="min-width:78px">Tháng nợ</th><th class="n" style="min-width:104px">Còn nợ</th>
        <th class="n" style="min-width:104px">Đóng dư</th><th style="min-width:120px">Đến</th>
      </tr></thead><tbody>
      ${rows.map(x => {
        const m = x.m, s = x.s, e = duesFor(m.id) || { months: {} };
        return `<tr>
          <th><span class="strong" data-open="${m.id}" style="cursor:pointer">${esc(m.full_name)}</span>
            ${m.exempt ? ' <span class="badge info">miễn</span>' : ''}${m.status === 'inactive' ? ' <span class="badge">dừng</span>' : ''}</th>
          ${msc.map(k => { const st = s.cells[k]; const p = e.months[k]; return `<td class="mcell ${st}" data-member="${m.id}" data-ym="${k}" title="${esc(m.full_name)} · ${ymLabel(k)} · ${labelOf(st)}${p ? ' — ' + nf(p) + ' đ' : ''}">${cellMark(st, p)}</td>`; }).join('')}
          <td class="sum">${e.qbs_2025 ? nf(e.qbs_2025) : '—'}</td>
          <td class="sum">${nf(s.paid)}</td>
          <td class="sum ${s.dueMonths ? 'due' : ''}">${s.exempt ? '—' : s.dueMonths}</td>
          <td class="sum ${s.debt ? 'due' : 'ok'}">${s.debt ? nf(s.debt) : '0'}</td>
          <td class="sum ${s.credit ? 'credit' : ''}">${s.credit ? nf(s.credit) : '—'}</td>
          <td class="sum small">${s.coveredThrough ? ymLabel(s.coveredThrough) : '—'}</td>
        </tr>`;
      }).join('')}
      <tr class="total-row"><th>Tổng cộng (${rows.length} người)</th>
        ${msc.map(k => `<td class="sum">${colTotals[k] ? fmtShort(colTotals[k]) : '·'}</td>`).join('')}
        <td class="sum">${fmtShort(stats.reduce((s, x) => s + x.s.qbs, 0))}</td>
        <td class="sum">${fmtShort(totalPaid)}</td><td class="sum">${stats.reduce((s, x) => s + x.s.dueMonths, 0)}</td>
        <td class="sum due">${fmtShort(totalDebt)}</td><td class="sum credit">${fmtShort(totalCredit)}</td><td></td></tr>
      </tbody></table>
    </div></div>
    <div class="legend">
      <span><i class="paid"></i>Đã đóng đủ</span><span><i class="partial"></i>Đóng thiếu một phần</span>
      <span><i class="due"></i>Chưa đóng</span><span><i class="prepaid"></i>Được đóng dư bù</span>
      <span><i class="exempt"></i>Miễn / hội viên danh dự</span><span><i class="na"></i>Chưa tới kỳ hoặc ngoài khung</span>
    </div>
  </div>`;

  const q = $('#df-q'); q.oninput = e => { duesFilter.q = e.target.value; keepScroll(renderDues); };
  $$('[data-only]').forEach(b => b.onclick = () => { duesFilter.only = b.dataset.only; renderDues(); });
  $('#df-csv').onclick = exportDuesCSV;
  if (!PUBLIC_MODE) {
    $('#df-markcur').onclick = remindCurrentMonth;
    $$('#view-dues .mcell').forEach(td => td.onclick = () => duesCell(td.dataset.member, td.dataset.ym));
  }
  $$('#view-dues [data-open]').forEach(el => el.onclick = () => memberDetail(el.dataset.open));
}
function labelOf(st) {
  return { paid: 'đã đóng đủ', partial: 'đóng thiếu', due: 'chưa đóng', future: 'chưa tới kỳ', na: 'không áp dụng', prepaid: 'bù từ tiền đóng dư', exempt: 'miễn đóng' }[st] || st;
}

function duesCell(mid, ym) {
  const m = memberById(mid), e = duesFor(mid);
  if (!e) { toast('Hội viên này chưa có dòng trong bảng quỹ', 'err'); return; }
  const fee = feeFor(m), st = duesSummary(m).cells[ym];
  const paid = e.months[ym] || 0;
  if (st === 'future' || st === 'na') {
    openModal({ title: m.full_name + ' · ' + ymLabel(ym),
      body: `<p>Kỳ <b>${ymLabel(ym)}</b> hiện ở trạng thái <b>${labelOf(st)}</b> (không tính nợ).</p>
        <div class="form-grid" style="margin-top:14px">${field('#x-amt', 'Vẫn muốn ghi nhận số tiền đã nộp', paid || fee, 'number', { step: 1000 })}</div>`,
      actions: [{ label: 'Đóng', class: 'btn btn-quiet' }, { label: 'Ghi nhận', class: 'btn', onClick: () => {
        const v = numVal('#x-amt'); if (!v) return false;
        e.months[ym] = v; markEdited(m); persist(); refresh(); toast('Đã ghi nhận ' + money(v) + ' cho ' + m.full_name, 'ok');
      } }] });
    return;
  }
  const removeLabel = paid ? 'Bỏ đánh dấu đã nộp' : 'Xóa ghi nhận';
  openModal({
    title: m.full_name + ' · Quỹ ' + ymLabel(ym),
    body: `<div class="kv">
        <div><dt>Trạng thái</dt><dd>${labelOf(st)}</dd></div>
        <div><dt>Đã ghi trong bảng</dt><dd>${paid ? money(paid) : '—'}</dd></div>
        <div><dt>Mức quỹ áp dụng</dt><dd>${money(fee)}</dd></div>
        <div><dt>Tổng còn nợ</dt><dd style="color:${duesSummary(m).debt ? 'var(--bad)' : 'var(--good)'}">${money(duesSummary(m).debt)}</dd></div>
      </div>
      <div class="form-grid">
        ${field('#d-amt', 'Số tiền đã nộp', paid || fee, 'number', { step: 1000 })}
        ${field('#d-date', 'Ngày nộp', defaultPayDate(ym), 'date')}
        ${field('#d-person', 'Người nhận', 'Dũng', 'text')}
      </div>
      <label class="check" style="margin-top:12px"><input type="checkbox" id="d-ledger" checked>
        <span>Ghi thêm một dòng <b>THU</b> vào nhật ký quỹ (nếu thực nhận tiền mặt / chuyển khoản)</span></label>`,
    actions: [
      { label: 'Hủy', class: 'btn btn-quiet' },
      { label: removeLabel, class: 'btn-danger', onClick: () => {
        delete e.months[ym]; markEdited(m);
        const linked = S.transactions.find(x => x.dues_key === mid + '|' + ym);
        if (linked) S.transactions = S.transactions.filter(x => x.id !== linked.id);
        persist(); refresh(); toast('Đã bỏ đánh dấu ' + ymLabel(ym) + ' của ' + m.full_name, 'info');
      } },
      { label: 'Lưu đánh dấu đã nộp', class: 'btn', onClick: () => {
        const amt = numVal('#d-amt'); if (!amt) { toast('Nhập số tiền', 'err'); return false; }
        e.months[ym] = amt; markEdited(m);
        if ($('#d-ledger').checked) {
          S.transactions.push({
            id: uid('T', S.transactions), type: 'thu', date: val('#d-date') || todayISO(), date_raw: null,
            description: m.full_name + ' nộp quỹ ' + ymLabel(ym), person: val('#d-person'), amount: amt,
            note: 'Ghi từ bảng theo dõi nộp quỹ', source: 'Bang nop quy',
            recorded_balance: null, row: null, category: 'Quỹ hội viên', dues_key: mid + '|' + ym
          });
        }
        persist(); refresh(); toast('Đã ghi nhận ' + money(amt) + ' cho ' + m.full_name, 'ok');
      } }
    ]
  });
}
function defaultPayDate(ym) { return ym === curYM() ? todayISO() : ym + '-28'; }
function markEdited(m) { m._manual_dues = true; }

function remindCurrentMonth() {
  const list = allMemberStats().filter(x => x.s.cells[curYM()] === 'due' || x.s.cells[curYM()] === 'partial');
  if (!list.length) { toast('Không còn ai chưa đóng quỹ tháng ' + ymLabel(curYM()), 'ok'); return; }
  openModal({
    title: 'Nhắc nộp quỹ tháng ' + ymLabel(curYM()),
    body: `<p style="margin-bottom:12px">${list.length} hội viên chưa đóng đủ quỹ tháng ${ymLabel(curYM())}.</p>
      <div class="list-x" style="max-height:340px">${list.map(x => `<div class="li">
        <span class="t"><b>${esc(x.m.full_name)}</b>${x.m.phone ? ' · ' + esc(x.m.phone) : ''}
          <br><span class="tiny muted">Thiếu ${x.s.dueMonths} tháng, tổng ${money(x.s.debt)}</span></span>
        <span class="v chi">${money(x.s.cells[curYM()] === 'partial' ? feeFor(x.m) - ((duesFor(x.m.id).months || {})[curYM()] || 0) : feeFor(x.m))}</span></div>`).join('')}</div>
      <p class="tiny muted" style="margin-top:12px">Bôi đen danh sách rồi Ctrl/⌘+C để dán vào nhóm Zalo của CLB.</p>`,
    actions: [{ label: 'Đóng', class: 'btn btn-quiet' }, { label: 'In danh sách', class: 'btn', onClick: () => { window.print(); return false; } }]
  });
}

/* ------------------------------------------------------ DỮ LIỆU ------- */

function renderData() {
  const checks = integrityChecks();
  $('#view-data').innerHTML = `
  <div class="grid grid-2">
    <div class="card"><div class="card-head"><h3>Quy ước quỹ</h3><span class="hint">Áp dụng ngay cho bảng công nợ</span></div>
      <div class="card-body"><div class="form-grid">
        ${field('#s-fee', 'Mức quỹ hằng tháng (đ)', S.settings.monthlyFee, 'number', { step: 1000 })}
        ${field('#s-qbs', 'Quỹ bổ sung / quý (đ)', S.settings.qbsFee, 'number', { step: 1000 })}
        ${field('#s-cur', 'Tháng hiện tại', S.settings.currentMonth, 'month')}
        ${field('#s-from', 'Khung theo dõi từ', S.settings.windowStart, 'month')}
        ${field('#s-to', 'đến hết', S.settings.windowEnd, 'month')}
        ${field('#s-carry', 'Số dư đầu kỳ (đ)', S.settings.carryOver, 'number', { step: 1000, tip: 'Chỉ để thuyết minh, không cộng lại vào sổ' })}
      </div>
      <div class="row" style="margin-top:14px"><button class="btn" id="s-save">Áp dụng</button>
        <span class="tiny muted">Thêm cột tháng tương lai: đặt “đến hết” xa hơn.</span></div>
      </div></div>

    <div class="card"><div class="card-head"><h3>Sổ dữ liệu</h3><span class="hint">${BACKEND ? 'Đang dùng bản lưu trên máy chủ · lần lưu ' + (sync.at ? new Date(sync.at).toLocaleString('vi-VN') : 'chưa có') : S._fromStorage ? 'Đang dùng bản đã sửa trong trình duyệt' : 'Đang dùng nguyên bản trích từ Excel'}</span></div>
      <div class="card-body stack" style="gap:12px">
        <div class="row">
          <button class="btn btn-ghost" id="d-json">Xuất toàn bộ JSON</button>
          <button class="btn btn-quiet" id="d-import">Nhập từ file JSON</button>
          <input type="file" id="d-file" accept="application/json,.json" hidden>
        </div>
        <div class="row">
          <button class="btn btn-quiet" id="d-csv-ledger">CSV nhật ký thu chi</button>
          <button class="btn btn-quiet" id="d-csv-dues">CSV bảng nộp quỹ</button>
          <button class="btn btn-quiet" id="d-csv-members">CSV danh sách hội viên</button>
        </div>
        <div class="row">
          <button class="btn btn-danger" id="d-reset">Khôi phục nguyên bản Excel</button>
        </div>
        <div class="note">${BACKEND
          ? 'Số liệu sửa trên trang này được lưu lên máy chủ và dùng chung cho mọi thiết bị mở trang. Khi muốn nạp lại toàn bộ từ Excel: sửa file nguồn, chạy <code>python3 tools/extract_from_excel.py &amp;&amp; python3 tools/build_site.py</code> rồi cập nhật lại trang — hoặc nhanh hơn là bấm nút “Nhập từ file JSON” ở trên.'
          : 'Cách làm khuyến nghị: mỗi lần sửa file Excel xong, chạy lại <code>python3 tools/extract_from_excel.py</code> rồi tải lại trang; các thay đổi ghi trực tiếp trên website sẽ nằm ở nút “Xuất JSON” để bạn giữ lại trước khi nạp dữ liệu mới.'}</div>
      </div></div>

    <div class="card"><div class="card-head"><h3>Kiểm tra chất lượng dữ liệu</h3>
      <span class="hint">${checks.length} điểm cần lưu ý</span></div>
      <div class="card-body tight"><ul class="alert-list" style="padding:4px 16px">
        ${checks.length ? checks.map(c => `<li><span class="badge ${c.level === 'bad' ? 'bad' : c.level === 'ok' ? 'good' : 'warn'}">${c.level === 'bad' ? 'lỗi' : c.level === 'ok' ? 'khớp' : 'lưu ý'}</span>
          <span><span class="src">${esc(c.src)}</span>${esc(c.msg)}</span></li>`).join('')
        : '<li>Dữ liệu đối chiếu hợp lệ.</li>'}
      </ul></div></div>

    <div class="card"><div class="card-head"><h3>Ngày nhập ngược tháng / ngày</h3>
      <span class="hint">Từ 12/2026 sổ ghi “ngày trước, tháng sau” — website đã đảo lại khi đọc Excel</span></div>
      <div class="card-body tight">${dateFixList()}</div></div>

    <div class="card"><div class="card-head"><h3>Danh sách còn thiếu hồ sơ</h3></div>
      <div class="card-body tight">${missingProfiles()}</div></div>

    <div class="card"><div class="card-head"><h3>Thông tin nguồn</h3></div>
      <div class="card-body"><div class="kv">
        <div><dt>Tệp nguồn</dt><dd class="small">${esc(SEED.meta.source_file)}</dd></div>
        <div><dt>Trích xuất lúc</dt><dd class="small">${esc(SEED.meta.extracted_at)}</dd></div>
        <div><dt>Đơn vị tiền</dt><dd>${esc(SEED.meta.currency)}</dd></div>
        <div><dt>Thành viên / giao dịch</dt><dd>${S.members.length} · ${S.transactions.length}</dd></div>
      </div>
      <p class="tiny muted" style="margin-top:10px">${esc(SEED.meta.unit_note)}</p></div></div>
  </div>`;

  const bind = (id, ev, fn) => { const el = $(id); if (el) el[ev] = fn; };
  bind('#s-save', 'onclick', () => {
    S.settings.monthlyFee = numVal('#s-fee') || S.settings.monthlyFee;
    S.settings.qbsFee = numVal('#s-qbs') || S.settings.qbsFee;
    S.settings.currentMonth = val('#s-cur') || S.settings.currentMonth;
    S.settings.windowStart = val('#s-from') || S.settings.windowStart;
    S.settings.windowEnd = val('#s-to') || S.settings.windowEnd;
    S.settings.carryOver = numVal('#s-carry');
    persist(); refresh(); toast('Đã cập nhật quy ước quỹ', 'ok');
  });
  bind('#d-json', 'onclick', exportJSON);
  bind('#d-csv-ledger', 'onclick', exportLedgerCSV);
  bind('#d-csv-dues', 'onclick', exportDuesCSV);
  bind('#d-csv-members', 'onclick', exportMembersCSV);
  bind('#d-import', 'onclick', () => $('#d-file').click());
  bind('#d-file', 'onchange', importJSON);
  bind('#d-reset', 'onclick', () => confirmBox('Khôi phục nguyên bản Excel?',
    `<p>Mọi thay đổi bạn ghi trên website (hội viên, khoản thu chi, đánh dấu nộp quỹ) sẽ mất và dữ liệu quay về đúng nội dung file Excel.</p><p class="small muted">Hãy “Xuất toàn bộ JSON” trước nếu muốn giữ lại.${BACKEND ? ' Ở bản máy chủ, số liệu khôi phục này cũng được ghi đè lên bản đang lưu.</p>' : '</p>'}`,
    () => {
      clearTimeout(saveTimer); localStorage.removeItem(LS_KEY); S = blankState(); syncMonthInput(); refresh(); paintStamp();
      if (BACKEND) { sync.state = 'dirty'; pushNow(); }
      toast('Đã khôi phục dữ liệu Excel' + (BACKEND ? ' và lưu lên máy chủ' : ''), 'ok');
    }));
}

function dateFixList() {
  const rows = S.transactions.filter(t => t.date_fix);
  if (!rows.length) return '<div class="empty"><strong>Không có dòng nào</strong>Toàn bộ ngày trong sổ đúng thứ tự.</div>';
  return `<div class="table-wrap"><table class="tbl" style="font-size:12px"><thead><tr>
      <th style="width:78px">Dòng</th><th>Nội dung</th><th style="width:190px">Đã chỉnh</th></tr></thead>
    <tbody>${rows.map(t => `<tr><td class="mono tiny muted">${esc(t.id)} · ${esc(t.row)}</td>
      <td>${esc(t.description)}</td><td class="nowrap">${esc(t.date_fix)}</td></tr>`).join('')}</tbody></table></div>
    <p class="tiny muted" style="padding:0 16px 12px">Vui lòng sửa lại ô ngày tương ứng trong sheet <b>DUNGKT_QL_THU_CHI</b> để Excel và website khớp nhau.</p>`;
}

function missingProfiles() {
  const list = (SEED.reconciliation && SEED.reconciliation.dues_only) || [];
  if (!list.length) return '<div class="empty">Hồ sơ hội viên đã đầy đủ theo cả hai bảng.</div>';
  return `<div class="card-body"><p class="small muted" style="margin-bottom:10px">Những người có trong bảng nộp quỹ nhưng chưa có trong bảng trích ngang <b>DS CLB</b> (thiếu địa chỉ, số điện thoại, ngày sinh):</p>
    <ul class="alert-list">${list.map(n => {
      const m = S.members.find(x => normVN(x.full_name) === normVN(n));
      return `<li><span>${esc(n)}</span><span class="spacer"></span>${m ? `<button class="mini-btn" data-fill="${m.id}">Bổ sung hồ sơ</button>` : '<span class="badge">không có hồ sơ</span>'}</li>`;
    }).join('')}</ul></div>`;
}
function integrityChecks() {
  const out = [];
  const t = totals();
  out.push({ level: t.balance === t.thu - t.chi ? 'ok' : 'bad', src: 'Cân đối',
    msg: 'Thu ' + nf(t.thu) + ' − Chi ' + nf(t.chi) + ' = Tồn quỹ ' + nf(t.balance) + ' đ' });
  const last = S.transactions.filter(x => x.recorded_balance).slice(-1)[0];
  if (last) out.push({ level: Math.round(last.recorded_balance) === Math.round(t.balance) ? 'ok' : 'warn', src: 'Đối chiếu Excel',
    msg: 'Số dư website ' + nf(t.balance) + ' đ so với cột “Thực còn” cuối bảng DUNGKT_QL_THU_CHI ' + nf(last.recorded_balance) + ' đ' });
  const fixes = S.transactions.filter(x => x.date_fix);
  if (fixes.length) out.push({ level: 'warn', src: 'Ngày tháng',
    msg: fixes.length + ' dòng sổ ghi ngược tháng/ngày, website đã đảo lại: ' + fixes.map(x => x.date_fix).join(' | ') });
  const bad = S.transactions.filter(x => !x.date);
  if (bad.length) out.push({ level: 'warn', src: 'Ngày tháng', msg: bad.length + ' dòng chưa đọc được ngày: ' + bad.map(x => x.description.slice(0, 26)).join(' | ') });
  (SEED.warnings || []).forEach(w => out.push({ level: 'warn', src: 'Trích xuất Excel', msg: w }));
  const noPhone = S.members.filter(m => !m.phone).length;
  if (noPhone) out.push({ level: 'warn', src: 'Hồ sơ', msg: noPhone + ' hội viên chưa có số điện thoại liên hệ' });
  const noJoin = S.members.filter(m => !m.join_date).length;
  if (noJoin) out.push({ level: 'warn', src: 'Hồ sơ', msg: noJoin + ' hội viên chưa có ngày tham gia CLB' });
  const qbsMiss = S.dues.filter(d => !d.qbs_2025 && memberById(d.member_id) && memberById(d.member_id).status !== 'inactive').length;
  if (qbsMiss) out.push({ level: 'warn', src: 'Quỹ bổ sung', msg: qbsMiss + ' hội viên chưa ghi nhận quỹ bổ sung (' + money(S.settings.qbsFee) + '/người)' });
  return out;
}

/* ------------------------------------------------- XUẤT / NHẬP -------- */

function download(name, content, type) {
  const blob = new Blob([content], { type: type || 'text/plain;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = name; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 400);
}
function csvCell(v) {
  const s = v === null || v === undefined ? '' : String(v);
  return /[",;\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}
function csv(rows) { return '﻿' + rows.map(r => r.map(csvCell).join(';')).join('\r\n'); }
function stamp() { return new Date().toISOString().slice(0, 10); }

/* O chon thang nam ngoai cac khu vuc render — can ghi theo khi nap so lieu moi. */
function syncMonthInput() {
  const el = $('#current-month');
  if (el) el.value = S.settings.currentMonth;
}

function exportLedgerCSV() {
  const rows = balanceLedger();
  download('CLB-Hung-Thinh-nhat-ky-thu-chi-' + stamp() + '.csv',
    csv([['STT', 'Ngày', 'Loại', 'Nội dung', 'Người thu/chi', 'Nhóm', 'Thu', 'Chi', 'Số dư', 'Nguồn', 'Ghi chú']]
      .concat(rows.map((t, i) => [i + 1, fmtDate(t.date), t.type, t.description, t.person, t.category,
        t.type === 'thu' ? t.amount : '', t.type === 'chi' ? t.amount : '', t.balance === null ? '' : t.balance,
        t.source, t.note + (t.date_fix ? ' (đã chỉnh ngày: ' + t.date_fix + ')' : '')]))), 'text/csv;charset=utf-8');
  toast('Đã xuất CSV nhật ký thu chi', 'ok');
}
function exportDuesCSV() {
  const msc = months(), stats = allMemberStats();
  download('CLB-Hung-Thinh-nop-quy-' + stamp() + '.csv',
    csv([['Hội viên', 'Chức vụ'].concat(msc.map(ymLabel)).concat(['QBS 2025', 'Đã đóng', 'Tháng nợ', 'Còn nợ', 'Đóng dư', 'Đóng đến'])]
      .concat(stats.map(x => { const e = duesFor(x.m.id) || { months: {} };
        return [x.m.full_name, x.m.role].concat(msc.map(k => { const st = x.s.cells[k]; const p = e.months[k]; return p ? p : (st === 'due' ? 'Nợ' : st === 'exempt' ? 'MD' : st === 'prepaid' ? 'ỨT' : ''); }))
          .concat([x.s.qbs || '', x.s.paid, x.s.dueMonths, x.s.debt, x.s.credit, x.s.coveredThrough ? ymLabel(x.s.coveredThrough) : '']); }))), 'text/csv;charset=utf-8');
  toast('Đã xuất CSV bảng nộp quỹ', 'ok');
}
function exportMembersCSV() {
  const stats = {}; allMemberStats().forEach(x => stats[x.m.id] = x.s);
  download('CLB-Hung-Thinh-danh-sach-hoi-vien-' + stamp() + '.csv',
    csv([['TT', 'Họ và tên', 'Tên gọi', 'Chức vụ', 'Năm sinh', 'Ngày sinh', 'Ngày tham gia', 'Điện thoại', 'Địa chỉ', 'Trạng thái', 'Đã đóng quỹ', 'Còn nợ', 'Đóng dư', 'Ghi chú']]
      .concat(S.members.map((m, i) => [i + 1, m.full_name, m.short_name, m.role, m.birth_year || '', m.birth_date ? fmtDate(m.birth_date) : '', m.join_date ? fmtDate(m.join_date) : '', m.phone, m.address, m.status === 'inactive' ? 'Đã dừng' : 'Đang sinh hoạt', stats[m.id].paid, stats[m.id].debt, stats[m.id].credit, (m.note || '') + (m.join_date_fix ? ' (đã chỉnh ngày tham gia: ' + m.join_date_fix + ')' : '')]))), 'text/csv;charset=utf-8');
  toast('Đã xuất CSV danh sách hội viên', 'ok');
}
function exportJSON() {
  download('CLB-Hung-Thinh-du-lieu-' + stamp() + '.json', JSON.stringify(S, null, 1), 'application/json');
  toast('Đã xuất file JSON dự phòng', 'ok');
}
function importJSON(e) {
  const f = e.target.files && e.target.files[0]; if (!f) return;
  const rd = new FileReader();
  rd.onload = () => {
    try {
      const obj = JSON.parse(rd.result);
      if (!Array.isArray(obj.members) || !Array.isArray(obj.transactions)) throw new Error('Thiếu mảng members/transactions');
      S = Object.assign(blankState(), obj);
      syncMonthInput(); persist(); refresh(); paintStamp();
      toast('Đã nạp ' + obj.members.length + ' hội viên, ' + obj.transactions.length + ' giao dịch', 'ok');
    } catch (err) { toast('File không hợp lệ: ' + err.message, 'err'); }
  };
  rd.readAsText(f, 'utf-8');
  e.target.value = '';
}

/* ------------------------------------------------------------ 7. Khởi động */

function init() {
  $$('.nav-item').forEach(b => b.onclick = () => switchView(b.dataset.view));
  $('#toggle-sidebar').onclick = () => $('#sidebar').classList.toggle('open');
  if (PUBLIC_MODE) {
    document.body.classList.add('is-public');
    const navData = $('.nav-item[data-view="data"]'); if (navData) navData.remove();
    const secData = $('#view-data'); if (secData) secData.remove();
    const qt = $('#btn-quick-txn'); if (qt) qt.remove();
    const mp = $('.month-picker');
    if (mp) mp.innerHTML = '<label>Tháng đối chiếu</label><strong class="month-static">' + ymLabel(S.settings.currentMonth) + '</strong>';
  } else {
    $('#current-month').value = S.settings.currentMonth;
    $('#current-month').onchange = e => { S.settings.currentMonth = e.target.value; persist(); refresh(); };
    $('#btn-quick-txn').onclick = () => txnForm(null);
  }
  $('#btn-print').onclick = () => {
    $$('.view').forEach(v => v.classList.remove('is-printing'));
    $('#view-' + currentView).classList.add('is-printing');
    setTimeout(() => window.print(), 60);
  };
  document.addEventListener('keydown', e => {
    if ((e.metaKey || e.ctrlKey) && e.key === 'p') {
      e.preventDefault(); $$('.view').forEach(v => v.classList.remove('is-printing'));
      $('#view-' + currentView).classList.add('is-printing'); setTimeout(() => window.print(), 60);
    }
  });
  if (!window.CLB_DATA) {
    document.body.innerHTML = '<div style="padding:40px;font-family:sans-serif"><h2>Thiếu tệp dữ liệu</h2><p>Không tìm thấy <code>assets/data.js</code>. Chạy <code>python3 tools/extract_from_excel.py</code> rồi tải lại trang.</p></div>';
    return;
  }
  paintStamp();
  const start = (location.hash || '').replace(/^#/, '');
  switchView(VIEW_META[start] ? start : 'dashboard');
  addEventListener('hashchange', () => {
    const v = (location.hash || '').replace(/^#/, '');
    if (VIEW_META[v] && v !== currentView) switchView(v);
  });
  if (BACKEND) { mountSyncBar(); pullState(); }
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
else init();

})();
