/* Sắp xếp thời khóa biểu kỳ 20262 - HTML/CSS/JS thuần, một đối tượng state duy nhất */
(() => {
'use strict';

/* ================= Hằng số & tiện ích ================= */
const DAYS = [2, 3, 4, 5, 6, 7];
const WEEKS = Array.from({ length: 20 }, (_, i) => 22 + i);           // tuần 22 đến 41
const HUES = [162, 212, 28, 282, 342, 52, 190, 100, 320, 240];
const ROW_LABEL = [
  ...['06:45', '07:30', '08:25', '09:20', '10:15', '11:00'].map((t, i) => ['Sáng', i + 1, t]),
  ...['12:30', '13:15', '14:10', '15:05', '16:00', '16:45'].map((t, i) => ['Chiều', i + 1, t]),
  ...['17:30', '18:00', '18:30', '19:00', '19:30', '20:00'].map(t => ['Tối', 0, t])
];
const REQUIRED = ['Mã_lớp', 'Mã_lớp_kèm', 'Mã_HP', 'Tên_HP', 'Khối_lượng', 'Ghi_chú', 'Loại_lớp', 'Buổi_số', 'Thứ',
  'Thời_gian', 'BĐ', 'KT', 'Kíp', 'Tuần', 'Phòng', 'Cần_TN', 'SL_Max', 'Mã_QL', 'TeachingType', 'Trường_Viện_Khoa'];
const LS_STATE = 'tkb20262.state', LS_THEME = 'tkb20262.theme';

const $ = (s, r = document) => r.querySelector(s);
const ic = (n, c = '') => `<svg class="ic ${c}" aria-hidden="true"><use href="#i-${n}"/></svg>`;
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
// Bỏ dấu + hạ chữ thường để tìm kiếm không phân biệt hoa thường/dấu
const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd').toLowerCase();
const toInt = v => { const n = parseInt(String(v).trim(), 10); return Number.isFinite(n) ? n : null; };
const fmtTime = t => /^\d{4}-\d{4}$/.test(t) ? `${t.slice(0, 2)}:${t.slice(2, 4)}-${t.slice(5, 7)}:${t.slice(7)}` : t;
const roomLabel = r => r === 'x' ? 'Chưa xếp phòng' : r;
const NARROW = matchMedia('(max-width:980px)'), TOUCH = matchMedia('(pointer:coarse) and (max-width:980px)');

/* ================= State duy nhất ================= */
const S = {
  idx: null,            // chỉ mục dữ liệu: courses, secs, byHp, list
  raw: null,            // dữ liệu chuẩn hóa (để xuất data.json)
  sel: [],              // mã học phần đã chọn
  placed: [],           // mã lớp đã xếp
  hues: {},             // màu theo học phần
  week: 'all',
  active: null,         // học phần đang xem danh sách lớp
  f: { kh: '', ql: '', kip: '', day: '', q: '' },
  drag: null, conf: [], tab: 'conf', sugg: [], suggI: -1
};
let seenPlaced = new Set(), seenSel = new Set(), cardsKey = '';   // để chỉ animate phần mới

/* ================= Parse tuần ================= */
const wcache = new Map();
/** "22,25-31,33-40" -> Set các số tuần. Đoạn là số đơn hoặc khoảng a-b. */
function parseWeeks(str) {
  str = String(str || '').trim();
  if (wcache.has(str)) return wcache.get(str);
  const out = new Set();
  str.split(',').forEach(p => {
    p = p.trim();
    const m = p.match(/^(\d+)\s*-\s*(\d+)$/);
    if (m) for (let i = +m[1]; i <= +m[2]; i++) out.add(i);
    else if (/^\d+$/.test(p)) out.add(+p);
  });
  wcache.set(str, out);
  return out;
}
/** Mảng tuần -> chuỗi rút gọn "22,25-31" */
function fmtWeeks(arr) {
  const a = [...arr].sort((x, y) => x - y), parts = [];
  for (let i = 0; i < a.length;) {
    let j = i;
    while (j + 1 < a.length && a[j + 1] === a[j] + 1) j++;
    parts.push(j > i ? `${a[i]}-${a[j]}` : `${a[i]}`);
    i = j + 1;
  }
  return parts.join(',');
}
const inter = (a, b) => [...a].filter(x => b.has(x)).sort((x, y) => x - y);

/* ================= Nạp & chuẩn hóa dữ liệu ================= */
const QL_MAP = { 'ct chuan': 'CT Chuẩn', elitech: 'Elitech', kscsdt: 'KSCS', kscs: 'KSCS', sie: 'SIE' };
const kipOfTime = t => { const h = parseInt(String(t).slice(0, 4), 10); return !Number.isFinite(h) ? '' : h < 1200 ? 'sáng' : h < 1730 ? 'chiều' : 'tối'; };

/** Dựng dữ liệu chuẩn hóa từ các dòng Excel: mỗi dòng là một buổi, gom theo Mã_lớp thành lớp. */
function normalizeRows(header, rows) {
  const ix = {}; header.forEach((h, i) => ix[h] = i);
  // Ô "NULL" hoặc trống đều coi là rỗng; cột không tồn tại trả về ''
  const g = (r, k) => {
    if (!(k in ix)) return '';
    const v = r[ix[k]]; if (v == null) return '';
    const t = String(v).trim();
    return t.toUpperCase() === 'NULL' ? '' : t;
  };
  const courses = new Map(), secs = new Map();
  rows.forEach(r => {
    const id = toInt(g(r, 'Mã_lớp'));
    if (id == null) return;
    const hp = g(r, 'Mã_HP');
    if (!courses.has(hp)) {
      const kl = g(r, 'Khối_lượng'), m = kl.match(/^([\d.]+)/);
      courses.set(hp, { code: hp, name: g(r, 'Tên_HP'), load: kl, credits: m ? parseFloat(m[1]) : 0, faculty: g(r, 'Trường_Viện_Khoa') });
    }
    if (!secs.has(id)) {
      const note = g(r, 'Ghi_chú');
      // Khóa: ưu tiên cột "Khóa" nếu có, nếu không thì lấy K68..K71 trong ghi chú
      const kh = g(r, 'Khóa') ? g(r, 'Khóa').split(',').map(x => x.trim()).filter(Boolean)
        : [...new Set(note.match(/K\d{2}/g) || [])];
      const qlRaw = g(r, 'Mã_QL');
      secs.set(id, {
        id, hp, type: g(r, 'Loại_lớp'), link: toInt(g(r, 'Mã_lớp_kèm')), kh,
        kip: '', note, ql: QL_MAP[norm(qlRaw)] || qlRaw, tt: g(r, 'TeachingType'),
        tn: g(r, 'Cần_TN') === 'TN', qs: g(r, 'Tuần QS'), max: toInt(g(r, 'SL_Max')), meets: []
      });
    }
    // Lớp không có lịch (ĐA, ĐATN, thực tập...) thì không có buổi nào
    const day = toInt(g(r, 'Thứ'));
    if (day == null) return;
    const s = secs.get(id), time = g(r, 'Thời_gian');
    const kip = g(r, 'Kíp').toLowerCase() || kipOfTime(time);
    if (!s.kip) s.kip = kip;
    s.meets.push({
      no: toInt(g(r, 'Buổi_số')), day, bd: toInt(g(r, 'BĐ')), kt: toInt(g(r, 'KT')),
      time, kip, weeks: g(r, 'Tuần').replace(/[,-\s]+$/, ''), room: g(r, 'Phòng')
    });
  });
  secs.forEach(s => s.meets.sort((a, b) => (a.no || 0) - (b.no || 0)));
  return { courses: [...courses.values()], sections: [...secs.values()] };
}
/** Số phút trong ngày từ dạng hhmm (ví dụ 1745 -> 1065) */
const hm = v => Math.floor(v / 100) * 60 + v % 100;
/** Giờ bắt đầu (phút trong ngày) của 18 hàng trên lưới: 6 tiết sáng, 6 tiết chiều, 6 mốc tối */
const ROW_START = [405, 450, 505, 560, 615, 660, 750, 795, 850, 905, 960, 1005, 1050, 1080, 1110, 1140, 1170, 1200];
/** Hàng đầu/cuối trên lưới của một buổi. BĐ/KT là số tiết (1-6) hoặc giờ thật hhmm (>= 100, hoặc lớp tối). */
function rowsOf(m) {
  if (m.kip === 'tối' || m.bd >= 100) {
    const a = hm(m.bd), b = hm(m.kt);
    let r0 = 0, r1 = 0;
    ROW_START.forEach((s, i) => { if (s <= a) r0 = i; if (s < b) r1 = i; });
    return [r0, Math.max(r0, r1)];
  }
  const cl = x => Math.max(0, Math.min(5, x)), o = m.kip === 'chiều' ? 6 : 0;
  return [o + cl(m.bd - 1), o + cl(m.kt - 1)];
}
/** Đánh chỉ mục theo Mã_HP và Mã_lớp để tra cứu nhanh (chỉ dựng DOM cho học phần đang chọn). */
function buildIndex(raw) {
  const courses = new Map(), secs = new Map(), byHp = new Map();
  raw.courses.forEach(c => courses.set(c.code, c));
  raw.sections.forEach(s => {
    s.meets.forEach(m => { m.w = parseWeeks(m.weeks); [m.r0, m.r1] = rowsOf(m); });
    s.qsw = parseWeeks(s.qs); s._n = norm(s.note);
    secs.set(s.id, s);
    if (!byHp.has(s.hp)) byHp.set(s.hp, []);
    byHp.get(s.hp).push(s);
  });
  byHp.forEach(a => a.sort((x, y) => x.id - y.id));
  const list = raw.courses.map(c => ({ c, n: norm(c.code + ' ' + c.name), nc: norm(c.code) }));
  return { courses, secs, byHp, list };
}
function setData(raw) {
  S.raw = raw; S.idx = buildIndex(raw);
  if (S.pending) { Object.assign(S, S.pending); S.pending = null; }
  S.sel = S.sel.filter(h => S.idx.courses.has(h));
  S.placed = S.placed.filter(id => S.idx.secs.has(id));
  if (!S.idx.courses.has(S.active)) S.active = S.sel[0] || null;
  $('#hpInput').disabled = false; $('#hpInput').placeholder = 'Ví dụ: SSH1121Q'; $('#hpAdd').disabled = false; $('#btnDataJson').disabled = false;
  save(); renderAll();
}
function setStatus(kind, msg) {
  const el = $('#status');
  el.className = 'status' + (kind ? ' show ' + kind : '');
  el.innerHTML = kind === 'loading' ? `<span class="spin"></span><span>${esc(msg)}</span>` : kind === 'error' ? `${ic('alert')}<span>${esc(msg)}</span>` : '';
}
/** Tự đọc data.json cùng thư mục khi mở trang */
async function autoLoad() {
  S.loading = true; setStatus('loading', 'Đang tải dữ liệu thời khóa biểu...');
  try {
    const res = await fetch('data.json', { cache: 'no-cache' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    setData(await res.json());
  } catch (e) { /* chưa có data.json: hiện hướng dẫn nạp Excel */ }
  finally { S.loading = false; setStatus(''); renderCards(); }
}
/** Nhập file .xlsx bằng SheetJS, kiểm tra cột bắt buộc */
async function importExcel(file) {
  setStatus('loading', 'Đang đọc ' + file.name + '...');
  try {
    if (typeof XLSX === 'undefined') throw new Error('Không tải được thư viện SheetJS (kiểm tra kết nối mạng).');
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    let aoa = null, hi = -1;
    for (const name of wb.SheetNames) {      // lấy sheet đầu tiên có dòng tiêu đề chứa "Mã_lớp"
      const a = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false });
      const i = a.findIndex(r => r.some(c => String(c).trim() === 'Mã_lớp'));
      if (i >= 0) { aoa = a; hi = i; break; }
    }
    if (!aoa) throw new Error('Không tìm thấy dòng tiêu đề chứa cột "Mã_lớp".');
    const header = aoa[hi].map(c => String(c).trim());
    const miss = REQUIRED.filter(c => !header.includes(c));
    if (miss.length) throw new Error('Thiếu cột bắt buộc: ' + miss.join(', '));
    const raw = normalizeRows(header, aoa.slice(hi + 1));
    if (!raw.sections.length) throw new Error('File không có dòng dữ liệu hợp lệ.');
    setData(raw); setStatus('');
    toast(`Đã nạp ${raw.courses.length} học phần, ${raw.sections.length} lớp. Có thể bấm "Xuất data.json".`);
  } catch (e) { setStatus('error', 'Lỗi file: ' + e.message); }
}

/* ================= Lưu trạng thái ================= */
function save() {
  try { localStorage.setItem(LS_STATE, JSON.stringify({ sel: S.sel, placed: S.placed, hues: S.hues, week: S.week, active: S.active })); } catch (e) { /* bỏ qua */ }
}
function load() {
  try {
    const o = JSON.parse(localStorage.getItem(LS_STATE) || 'null');
    if (o) Object.assign(S, { sel: o.sel || [], placed: o.placed || [], hues: o.hues || {}, week: o.week || 'all', active: o.active || null });
  } catch (e) { /* bỏ qua */ }
}
function download(name, text, type = 'application/json') {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([text], { type }));
  a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}
let toastT;
function toast(msg) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('show'), 3600);
}
/** Hộp thoại xác nhận (Promise<boolean>) */
function ask(title, msg, ok, cancel = 'Hủy') {
  return new Promise(res => {
    const d = $('#dlg');
    $('#dlgTitle').textContent = title; $('#dlgMsg').textContent = msg;
    $('#dlgOk').textContent = ok; $('#dlgCancel').textContent = cancel;
    d.returnValue = 'cancel';
    d.addEventListener('close', () => res(d.returnValue === 'ok'), { once: true });
    d.showModal();
  });
}

/* ================= Logic học phần / lớp ================= */
const sec = id => S.idx.secs.get(id);
/** Nhóm LT-BT: BT có Mã_lớp_kèm khác chính nó thuộc nhóm của LT kèm; các lớp còn lại là nhóm riêng. */
const groupOf = s => (s.type === 'BT' && s.link && s.link !== s.id) ? s.link : s.id;
const hueOf = hp => S.hues[hp] ?? 200;

function addCourse(code) {
  if (!S.idx.courses.has(code)) return false;
  if (!S.sel.includes(code)) {
    S.sel.push(code);
    const used = new Set(Object.entries(S.hues).filter(([h]) => S.sel.includes(h)).map(e => e[1]));
    S.hues[code] = HUES.find(h => !used.has(h)) ?? HUES[S.sel.length % HUES.length];
  }
  S.active = code; save(); renderAll();
  return true;
}
function removeCourse(code) {
  S.placed = S.placed.filter(id => sec(id).hp !== code);
  S.sel = S.sel.filter(h => h !== code); delete S.hues[code];
  if (S.active === code) S.active = S.sel[0] || null;
  save(); renderAll();
}
/** Thêm lớp vào TKB: tự kéo theo LT kèm; mỗi học phần chỉ giữ một nhóm lớp (hỏi trước khi thay thế). */
async function addSection(id) {
  const s = sec(id);
  if (!s || S.placed.includes(id)) { if (s) toast('Lớp ' + id + ' đã có trong thời khóa biểu.'); return; }
  const g = groupOf(s);
  const others = S.placed.filter(p => sec(p).hp === s.hp && groupOf(sec(p)) !== g);
  if (others.length) {
    const ok = await ask('Thay thế lớp đã chọn?', `Học phần ${s.hp} đã có lớp ${others.join(', ')} trong thời khóa biểu. Thay bằng lớp ${id}?`, 'Thay thế');
    if (!ok) return;
    S.placed = S.placed.filter(p => !others.includes(p));
  }
  let extra = '';
  if (s.link && s.link !== s.id && S.idx.secs.has(s.link) && !S.placed.includes(s.link)) {
    S.placed.push(s.link); extra = ` và lớp LT kèm ${s.link}`;
  }
  S.placed.push(id);
  if (!S.sel.includes(s.hp)) addCourse(s.hp); else { S.active = s.hp; }
  save(); renderAll();
  if (NARROW.matches) document.body.classList.remove('drawer-open');   // thêm xong thì đóng ngăn kéo để thấy lịch
  toast(`Đã thêm lớp ${id}${extra}.`);
}
/** Gỡ lớp; nếu là BT có LT kèm đang xếp thì hỏi có gỡ cả LT không. */
async function removeSection(id) {
  const s = sec(id); if (!s) return;
  let both = false;
  if (s.type === 'BT' && s.link && s.link !== s.id && S.placed.includes(s.link))
    both = await ask('Gỡ cả lớp LT kèm?', `Lớp BT ${id} đi kèm lớp LT ${s.link}. Bạn muốn gỡ luôn lớp LT?`, 'Gỡ cả hai', 'Chỉ gỡ BT');
  S.placed = S.placed.filter(p => p !== id && !(both && p === s.link));
  save(); renderAll();
}

/* ================= Xung đột & cảnh báo ================= */
/** Hai buổi xung đột khi cùng thứ, hàng trên lưới giao nhau và tập tuần giao nhau khác rỗng. */
function meetConflict(a, b) {
  if (a.day !== b.day) return null;
  const hit = (a.r0 != null && b.r0 != null) ? (a.r0 <= b.r1 && b.r0 <= a.r1)
    : (a.kip === b.kip && a.bd <= b.kt && b.bd <= a.kt);
  if (!hit) return null;
  const w = inter(a.w, b.w);
  return w.length ? w : null;
}
function computeConflicts() {
  const items = [];
  S.placed.forEach(id => { const s = sec(id); if (s) s.meets.forEach(m => items.push({ s, m })); });
  const out = [];
  for (let i = 0; i < items.length; i++) for (let j = i + 1; j < items.length; j++) {
    if (items[i].s.id === items[j].s.id) continue;
    const wk = meetConflict(items[i].m, items[j].m);
    if (wk) out.push({ a: items[i], b: items[j], wk });
  }
  return out;
}
/** Cảnh báo bổ sung (không chặn): phòng "x", lớp TN K71 trùng Tuần QS */
function computeWarnings() {
  const out = [];
  S.placed.forEach(id => {
    const s = sec(id);
    if (s.meets.some(m => m.room === 'x')) out.push({ s, text: 'Chưa xếp phòng.' });
    if (s.tn && s.kh.includes('K71') && s.qsw.size) {
      const all = new Set(); s.meets.forEach(m => m.w.forEach(w => all.add(w)));
      const w = inter(all, s.qsw);
      if (w.length) out.push({ s, text: `Lớp thí nghiệm K71 có tuần học trùng tuần QS (tuần ${fmtWeeks(w)}), nên tránh xếp thực hành vào các tuần này.` });
    }
  });
  return out;
}
const cname = s => `${s.hp} (lớp ${s.id})`;
const dayTime = m => `Thứ ${m.day}, ${fmtTime(m.time)}`;

/* ================= Hiển thị ================= */
function renderAll() {
  renderSel(); renderFilters(); renderCards(); renderWeeks(); renderGrid(); renderStats(); renderPanel();
}
function renderSel() {
  $('#selList').innerHTML = S.sel.map(code => {
    const c = S.idx.courses.get(code);
    return `<li class="chip ${code === S.active ? 'active' : ''} ${seenSel.has(code) ? '' : 'new'}" style="--h:${hueOf(code)}" data-hp="${esc(code)}" tabindex="0" role="button" aria-label="Xem lớp của ${esc(code)}">
      <span class="dot"></span><div class="t"><b>${esc(code)}</b><span title="${esc(c.name)}">${esc(c.name)}</span></div>
      <span class="tc">${c.credits} TC</span>
      <button data-rm="${esc(code)}" aria-label="Xóa học phần ${esc(code)}">${ic('x')}</button></li>`;
  }).join('');
  seenSel = new Set(S.sel);
}
function renderFilters() { $('#filters').hidden = !S.active; }
const onboardHtml = () => `<div class="onboard">
  <div class="ob-ic">${ic('upload', 'lg')}</div>
  <h3>Bước 1: Nạp dữ liệu thời khóa biểu</h3>
  <p>Chọn file Excel (.xlsx) có sheet <b>TKB20262</b>. Bạn cũng có thể kéo thả file vào khung này.</p>
  <button class="btn primary" data-pickxlsx>${ic('upload')}Chọn file Excel</button>
  <small>Sau khi nạp, bấm "Xuất data.json" và đặt cạnh index.html để lần sau trang tự tải.</small></div>`;
function passFilter(s) {
  const f = S.f;
  return (!f.kh || s.kh.includes(f.kh)) && (!f.ql || s.ql === f.ql) &&
    (!f.kip || s.meets.some(m => m.kip === f.kip)) && (!f.day || s.meets.some(m => m.day === +f.day)) &&
    (!f.q || s._n.includes(norm(f.q)));
}
function cardHtml(s) {
  const placed = S.placed.includes(s.id);
  const lt = (s.type === 'BT' && s.link && s.link !== s.id) ? s.link : null;
  const meets = s.meets.map(m => `<li class="${m.room === 'x' ? 'noroom' : ''}">${ic('clock')}<b>Thứ ${m.day}</b><span>${esc(fmtTime(m.time))}</span>${ic('pin')}<span>${esc(roomLabel(m.room))}</span></li>`).join('');
  return `<article class="card ${placed ? 'placed' : ''}" draggable="true" data-sid="${s.id}">
    <div class="r1"><span class="grip">${ic('grip')}</span><span class="id">${s.id}</span>
      <span class="badge type">${esc(s.type)}</span>
      ${s.tn ? `<span class="badge tn">${ic('flask')}TN</span>` : ''}
      ${s.tt ? `<span class="badge">${esc(s.tt)}</span>` : ''}
      ${s.kh.length ? `<span class="badge">${esc(s.kh.join(','))}</span>` : ''}</div>
    <div class="note">${esc(s.note || 'Không có ghi chú')}</div>
    <ul>${meets}</ul>
    <div class="foot"><div class="meta"><span>${ic('user')}${s.max ?? '?'}</span>${lt ? `<span>${ic('link')}Kèm LT: ${lt}</span>` : ''}</div>
      ${placed ? `<button class="btn sm" data-rem="${s.id}" aria-label="Gỡ lớp ${s.id}">${ic('x')}Gỡ</button>`
        : `<button class="btn primary sm" data-add="${s.id}" aria-label="Thêm lớp ${s.id} vào thời khóa biểu">${ic('plus')}Thêm</button>`}</div>
  </article>`;
}
function renderCards() {
  const box = $('#cards'), head = $('#cardHead');
  document.body.classList.toggle('nodata', !S.raw);
  if (!S.raw) {
    head.hidden = true; box.innerHTML = S.loading ? '' : onboardHtml();
    if (!S.loading && NARROW.matches) document.body.classList.add('drawer-open');   // điện thoại: tự mở ngăn kéo để thấy hướng dẫn
    return;
  }
  if (!S.active) {
    head.hidden = true;
    box.innerHTML = `<div class="empty"><h3>Bắt đầu xếp thời khóa biểu</h3><ol>
      <li>Nhập mã hoặc tên học phần rồi nhấn Enter.</li><li>Lọc danh sách lớp theo khóa, kíp, thứ.</li>
      <li>Kéo thẻ lớp vào lưới bên phải, hoặc bấm "Thêm".</li></ol></div>`;
    return;
  }
  const c = S.idx.courses.get(S.active), all = S.idx.byHp.get(S.active) || [], list = all.filter(passFilter);
  head.hidden = false;
  head.innerHTML = `<b>${esc(c.code)} - ${esc(c.name)}</b><span>${c.credits} tín chỉ (${esc(c.load)}). Hiển thị ${list.length} / ${all.length} lớp.</span>`;
  const key = S.active + '|' + JSON.stringify(S.f);
  box.classList.toggle('enter', key !== cardsKey); cardsKey = key;   // chỉ animate khi đổi học phần/bộ lọc
  box.innerHTML = list.length ? list.map(cardHtml).join('') : `<div class="empty">Không có lớp nào khớp bộ lọc. Hãy nới lỏng điều kiện lọc.</div>`;
  box.scrollTop = 0;
}
function renderWeeks() {
  $('#weekBar').innerHTML = `<button class="wall" data-w="all" aria-pressed="${S.week === 'all'}">Tất cả tuần</button>` +
    WEEKS.map(w => `<button data-w="${w}" aria-pressed="${S.week === w}" aria-label="Tuần ${w}">${w}</button>`).join('');
}
/** Chia làn cho các khối chồng nhau trong cùng một cột thứ để không đè lên nhau */
function layoutLanes(items) {
  items.sort((a, b) => a.m.r0 - b.m.r0 || a.m.r1 - b.m.r1);
  let cluster = [], end = -1;
  const flush = () => {
    const lanes = [];
    cluster.forEach(it => {
      let l = lanes.findIndex(e => e < it.m.r0);
      if (l < 0) { l = lanes.length; lanes.push(-1); }
      lanes[l] = it.m.r1; it.lane = l;
    });
    cluster.forEach(it => it.n = lanes.length);
  };
  items.forEach(it => {
    if (cluster.length && it.m.r0 > end) { flush(); cluster = []; end = -1; }
    cluster.push(it); end = Math.max(end, it.m.r1);
  });
  if (cluster.length) flush();
}
function renderGrid() {
  const w = S.week;
  S.conf = computeConflicts();
  const fresh = new Set(S.placed.filter(id => !seenPlaced.has(id)));
  seenPlaced = new Set(S.placed);
  const bad = new Set();
  S.conf.forEach(c => { if (w === 'all' || c.wk.includes(w)) { bad.add(c.a.s.id + ':' + c.a.m.no); bad.add(c.b.s.id + ':' + c.b.m.no); } });
  const perDay = {}; DAYS.forEach(d => perDay[d] = []);
  S.placed.forEach(id => {
    const s = sec(id);
    s.meets.forEach(m => { if (perDay[m.day] && (w === 'all' || m.w.has(w))) perDay[m.day].push({ s, m }); });
  });
  let h = `<div class="tt"><div class="hd corner">Tiết / giờ</div>` + DAYS.map(d => `<div class="hd">Thứ ${d}</div>`).join('');
  h += `<div class="labels">` + ROW_LABEL.map((r, i) =>
    `<div class="lab ${i === 6 || i === 12 ? 'k1' : ''}">${r[1] ? `<b>${r[0]} - tiết ${r[1]}</b>` : `<b>Tối</b>`}<span>${r[2]}</span></div>`).join('') + `</div>`;
  DAYS.forEach(d => {
    const items = perDay[d]; layoutLanes(items);
    h += `<div class="daycol" data-d="${d}">` + ROW_LABEL.map((_, r) => `<div class="cell ${r === 6 || r === 12 ? 'edge' : ''}" data-d="${d}" data-r="${r}"></div>`).join('');
    items.forEach(it => {
      const { s, m } = it, span = m.r1 - m.r0 + 1, isBad = bad.has(s.id + ':' + m.no);
      h += `<div class="blk ${isBad ? 'bad' : ''} ${fresh.has(s.id) ? 'pop' : ''}" draggable="true" tabindex="0" role="button" data-sid="${s.id}" data-no="${m.no}"
        aria-label="${esc(s.hp)} lớp ${s.id}, ${dayTime(m)}${isBad ? ', có xung đột' : ''}" style="--h:${hueOf(s.hp)};top:calc(var(--rh) * ${m.r0});height:calc(var(--rh) * ${span} - 2px);left:${it.lane / it.n * 100}%;width:calc(${100 / it.n}% - 2px)">
        <b>${esc(s.hp)}</b><span>Lớp ${s.id}</span>${span > 1 ? `<span>${esc(roomLabel(m.room))}</span><span>${esc(fmtTime(m.time))}</span>` : ''}
        ${w === 'all' && span > 2 ? `<span class="wk">Tuần ${esc(m.weeks)}</span>` : ''}</div>`;
    });
    h += `</div>`;
  });
  $('#gridWrap').innerHTML = h + `</div>`;
  $('#printHead').textContent = 'Thời khóa biểu kỳ 20262 - ' + (w === 'all' ? 'tất cả tuần' : 'tuần ' + w);
  // Banner cảnh báo xung đột
  const bn = $('#banner');
  if (S.conf.length) {
    const sample = S.conf.slice(0, 2).map(c => `${esc(cname(c.a.s))} đụng ${esc(cname(c.b.s))} (${dayTime(c.a.m)}, tuần ${fmtWeeks(c.wk)})`).join('; ');
    bn.hidden = false;
    bn.innerHTML = `${ic('conflict')}<div><b>Có ${S.conf.length} xung đột lịch học.</b> ${sample}${S.conf.length > 2 ? '...' : ''} <button data-go="conf">Xem tất cả</button></div>`;
  } else bn.hidden = true;
}
function renderStats() {
  const cr = S.sel.reduce((t, h) => t + (S.idx.courses.get(h)?.credits || 0), 0);
  const st = (n, l, bad) => `<div class="stat ${bad ? 'bad' : ''}"><b>${n}</b><span>${l}</span></div>`;
  $('#stats').innerHTML = st(S.sel.length, 'Học phần') + st(+cr.toFixed(1), 'Tổng tín chỉ') + st(S.placed.length, 'Lớp đã xếp') + st(S.conf.length, 'Xung đột', S.conf.length > 0);
}
function renderPanel() {
  const warns = computeWarnings();
  const tabs = { conf: `Xung đột (${S.conf.length})`, warn: `Cảnh báo (${warns.length})`, list: `Lớp đã xếp (${S.placed.length})` };
  Object.keys(tabs).forEach(k => { const b = $('[data-tab=' + k + ']'); b.textContent = tabs[k]; b.setAttribute('aria-selected', S.tab === k); });
  let h = '';
  if (S.tab === 'conf') h = S.conf.length ? `<ul class="plist">${S.conf.map(c =>
    `<li>${ic('conflict', 'bad')}<span><b>${esc(cname(c.a.s))}</b> đụng <b>${esc(cname(c.b.s))}</b><br>${dayTime(c.a.m)}; tuần trùng: ${fmtWeeks(c.wk)}</span></li>`).join('')}</ul>` : `<div class="none">Chưa có xung đột nào.</div>`;
  else if (S.tab === 'warn') h = warns.length ? `<ul class="plist">${warns.map(x => `<li>${ic('alert', 'warnic')}<span><b>${esc(cname(x.s))}</b>: ${esc(x.text)}</span></li>`).join('')}</ul>` : `<div class="none">Không có cảnh báo.</div>`;
  else h = S.placed.length ? `<ul class="plist">${S.placed.map(id => { const s = sec(id); return `<li style="--h:${hueOf(s.hp)}"><span><b>${esc(cname(s))}</b> - ${esc(s.type)}<br>${s.meets.map(m => dayTime(m)).join('; ')}</span><button data-rem="${id}" aria-label="Gỡ lớp ${id}">${ic('x')}</button></li>`; }).join('')}</ul>` : `<div class="none">Chưa xếp lớp nào.</div>`;
  $('#pBody').innerHTML = h;
}
function showInfo(id) {
  const s = sec(id), c = S.idx.courses.get(s.hp);
  $('#infoBody').innerHTML = `<h2>${esc(c.code)} - ${esc(c.name)}</h2><dl>
    <dt>Mã lớp</dt><dd>${s.id} (${esc(s.type)})${s.link && s.link !== s.id ? `, kèm LT ${s.link}` : ''}</dd>
    <dt>Ghi chú</dt><dd>${esc(s.note || '-')}</dd><dt>Sĩ số tối đa</dt><dd>${s.max ?? '?'}</dd>
    <dt>Tín chỉ</dt><dd>${c.credits} (${esc(c.load)})</dd>
    <dt>Các buổi</dt><dd>${s.meets.map(m => `${dayTime(m)}; ${esc(roomLabel(m.room))}<br>Tuần ${esc(m.weeks)}`).join('<br><br>')}</dd></dl>`;
  const d = $('#info'); d.dataset.sid = id; d.showModal();
}

/* ================= Kéo thả ================= */
/** Tô sáng các ô lớp sẽ chiếm (đỏ nếu đụng lịch đã có) khi bắt đầu kéo */
function highlight(id) {
  const s = sec(id); if (!s) return;
  const ms = [...s.meets];
  if (s.type === 'BT' && s.link && s.link !== s.id && sec(s.link) && !S.placed.includes(s.link)) ms.push(...sec(s.link).meets);
  const placedMeets = S.placed.filter(p => p !== id).flatMap(p => sec(p).meets);
  ms.forEach(m => {
    const hit = placedMeets.some(o => meetConflict(m, o));
    for (let r = m.r0; r <= m.r1; r++) {
      const cell = $(`.cell[data-d="${m.day}"][data-r="${r}"]`);
      if (cell) cell.classList.add('hl', ...(hit ? ['bad'] : []));
    }
  });
}
const clearHl = () => document.querySelectorAll('.cell.hl').forEach(c => c.classList.remove('hl', 'bad'));
function bindDnD() {
  const wrap = $('#gridWrap');
  document.addEventListener('dragstart', e => {
    if (TOUCH.matches) { e.preventDefault(); return; }
    const el = e.target.closest && e.target.closest('.card, .blk'); if (!el) return;
    const id = +el.dataset.sid, grid = el.classList.contains('blk');
    S.drag = { id, from: grid ? 'grid' : 'panel' };
    e.dataTransfer.setData('text/plain', String(id));
    e.dataTransfer.effectAllowed = grid ? 'move' : 'copy';
    requestAnimationFrame(() => el.classList.add('dragging'));
    if (!grid) highlight(id);
    else { $('#dragHint').hidden = false; setTimeout(() => S.drag && showGhosts(sec(id)), 0); }   // nhấc block đã xếp: hiện các ô gợi ý
  });
  const endDrag = () => {
    S.drag = null; clearHl(); clearGhosts(); wrap.classList.remove('over');
    document.querySelectorAll('.dragging').forEach(x => x.classList.remove('dragging'));
  };
  document.addEventListener('dragend', e => {
    const d = S.drag; endDrag();
    if (d && d.from === 'grid' && e.dataTransfer.dropEffect === 'none') removeSection(d.id);
  });
  wrap.addEventListener('dragover', e => { if (S.drag) { e.preventDefault(); e.dataTransfer.dropEffect = S.drag.from === 'grid' ? 'move' : 'copy'; wrap.classList.add('over'); hotGhost(e.target); } });
  wrap.addEventListener('dragleave', e => { if (!wrap.contains(e.relatedTarget)) wrap.classList.remove('over'); });
  wrap.addEventListener('drop', e => {
    e.preventDefault();
    const d = S.drag, gh = e.target.closest('.ghost'), g = gh && S.ghosts[+gh.dataset.gi];
    endDrag();   // Dọn ngay vì renderAll có thể xóa block đang kéo trước khi dragend chạy.
    if (d && d.from === 'panel') addSection(d.id);
    else if (d && g) pickReplace(d.id, g.alts);
  });
}

/* ================= Đổi lớp: nhấc block đã xếp lên để thấy các chỗ có thể thay ================= */
const isLinked = x => x.type === 'BT' && x.link && x.link !== x.id && S.idx.secs.has(x.link);
/** Các lớp đang xếp cùng nhóm LT-BT với lớp s */
const groupIds = s => S.placed.filter(p => sec(p).hp === s.hp && groupOf(sec(p)) === groupOf(s));

/** Mỗi lựa chọn: s = lớp hiện trên ô gợi ý, ids = các lớp sẽ được xếp vào */
function alternatives(s) {
  const all = S.idx.byHp.get(s.hp) || [];
  let cand = all.filter(x => x.type === s.type && x.id !== s.id);
  if (S.active === s.hp) cand = cand.filter(passFilter);
  const one = x => ({ s: x, ids: [x.id] });
  if (isLinked(s)) return cand.filter(isLinked).map(x => ({ s: x, ids: [x.link, x.id] }));
  if (s.type === 'BT') return cand.filter(x => !isLinked(x)).map(one);
  const hasBT = groupIds(s).some(id => id !== s.id && isLinked(sec(id)));
  if (!hasBT) return cand.map(one);
  return cand.flatMap(x => all.filter(b => isLinked(b) && b.link === x.id).map(b => ({ s: x, ids: [x.id, b.id] })));
}
const slotKey = a => a.meets.map(m => `${m.day}|${m.kip}|${m.bd}-${m.kt}`).sort().join(';');
function swapGroups(s) {
  const old = groupIds(s);
  const others = S.placed.filter(p => !old.includes(p)).flatMap(p => sec(p).meets);
  const map = new Map();
  alternatives(s).forEach(a => {
    const bad = a.ids.flatMap(id => sec(id).meets).some(m => others.some(o => meetConflict(m, o)));
    const k = slotKey(a.s);
    if (!map.has(k)) map.set(k, { meets: a.s.meets, alts: [] });
    map.get(k).alts.push({ ...a, bad });
  });
  return [...map.values()];
}
function showGhosts(s) {
  const groups = swapGroups(s); S.ghosts = groups;
  if (!groups.length) { toast('Không có lớp nào khác để thay (kiểm tra bộ lọc bên trái).'); return; }
  const per = {}; DAYS.forEach(d => per[d] = []);
  groups.forEach((g, gi) => g.meets.forEach(m => { if (per[m.day]) per[m.day].push({ g, gi, m }); }));
  DAYS.forEach(d => {
    const items = per[d], col = $(`.daycol[data-d="${d}"]`);
    if (!col || !items.length) return;
    layoutLanes(items);
    col.insertAdjacentHTML('beforeend', items.map(it => {
      const ok = it.g.alts.some(a => !a.bad), span = it.m.r1 - it.m.r0 + 1;
      return `<div class="ghost ${ok ? 'ok' : 'bad'}" data-gi="${it.gi}" style="top:calc(var(--rh) * ${it.m.r0});height:calc(var(--rh) * ${span} - 2px);left:${it.lane / it.n * 100}%;width:calc(${100 / it.n}% - 2px)">
        <b>${esc(fmtTime(it.m.time))}</b><span>${it.g.alts.length} lựa chọn${ok ? '' : ', đụng lịch'}</span></div>`;
    }).join(''));
  });
}
function clearGhosts() {
  document.querySelectorAll('.ghost').forEach(x => x.remove());
  S.ghosts = []; S.hotGi = null; $('#dragHint').hidden = true;
}
function hotGhost(target) {
  const gh = target.closest && target.closest('.ghost'), gi = gh ? gh.dataset.gi : null;
  if (gi === S.hotGi) return;
  S.hotGi = gi;
  document.querySelectorAll('.ghost.hot').forEach(x => x.classList.remove('hot'));
  if (gi != null) document.querySelectorAll(`.ghost[data-gi="${gi}"]`).forEach(x => x.classList.add('hot'));
}
function doReplace(oldId, ids) {
  const old = groupIds(sec(oldId));
  const at = S.placed.findIndex(p => old.includes(p));
  if (at < 0) return;
  const rest = S.placed.filter(p => !old.includes(p));
  rest.splice(at, 0, ...ids);
  S.placed = rest; save(); renderAll();
  toast(`Đã đổi sang lớp ${ids.join(' + ')}.` + (S.conf.length ? ' Có xung đột, hãy xem các khối viền đỏ.' : ''));
}
function pickReplace(oldId, list) {
  if (list.length === 1) doReplace(oldId, list[0].ids); else openPicker(oldId, list);
}
function openPicker(oldId, list) {
  $('#pickTitle').textContent = `Chọn lớp thay cho lớp ${oldId} (${sec(oldId).hp})`;
  $('#pickList').innerHTML = [...list].sort((a, b) => a.bad - b.bad || a.s.id - b.s.id).map(({ s, ids, bad }) =>
    `<button class="pickitem ${bad ? 'bad' : ''}" data-ids="${ids.join(',')}" data-old="${oldId}">
      <span><b>Lớp ${ids.join(' + ')}</b> ${bad ? '<span class="badge tn">Đụng lịch</span>' : ''}</span>
      <span class="n">${esc(s.note || 'Không có ghi chú')}</span>
      ${ids.map(id => `<span class="m">${esc(sec(id).type)}: ${sec(id).meets.map(m => `Thứ ${m.day} ${esc(fmtTime(m.time))}, ${esc(roomLabel(m.room))}, tuần ${esc(m.weeks)}`).join('; ')}</span>`).join('')}
    </button>`).join('');
  $('#pick').showModal();
}
/** Đổi lớp từ hộp chi tiết (dùng được bằng bàn phím và cảm ứng, không cần kéo thả) */
function openSwap(id) {
  const list = swapGroups(sec(id)).flatMap(g => g.alts);
  if (!list.length) return toast('Không có lớp nào khác để thay (kiểm tra bộ lọc bên trái).');
  openPicker(id, list);
}
function bindSwap() {
  $('#pickList').addEventListener('click', e => {
    const b = e.target.closest('.pickitem'); if (!b) return;
    $('#pick').close(); doReplace(+b.dataset.old, b.dataset.ids.split(',').map(Number));
  });
  $('#pickCancel').addEventListener('click', () => $('#pick').close());
  $('#infoSwap').addEventListener('click', () => { const id = +$('#info').dataset.sid; $('#info').close(); openSwap(id); });
}

/* ================= Gợi ý nhập mã học phần ================= */
function updateSuggest() {
  const q = norm($('#hpInput').value.trim()), ul = $('#hpList');
  if (!q || !S.idx) { S.sugg = []; ul.hidden = true; $('#hpInput').setAttribute('aria-expanded', 'false'); return; }
  S.sugg = S.idx.list.filter(x => x.n.includes(q)).sort((a, b) => (b.nc.startsWith(q)) - (a.nc.startsWith(q)) || a.c.code.localeCompare(b.c.code)).slice(0, 8);
  S.suggI = -1;
  ul.innerHTML = S.sugg.map((x, i) => `<li role="option" id="sg${i}" data-code="${esc(x.c.code)}"><b>${esc(x.c.code)}</b><span>${esc(x.c.name)}</span></li>`).join('');
  ul.hidden = !S.sugg.length; $('#hpInput').setAttribute('aria-expanded', String(!!S.sugg.length));
}
function submitHp(code) {
  const err = $('#hpErr'), inp = $('#hpInput');
  const q = norm(inp.value.trim());
  code = code || (S.suggI >= 0 ? S.sugg[S.suggI].c.code : null) ||
    (S.idx.list.find(x => x.nc === q)?.c.code) || (S.sugg.length === 1 ? S.sugg[0].c.code : null);
  if (!code) { err.hidden = false; err.textContent = inp.value.trim() ? `Không tìm thấy học phần "${inp.value.trim()}". Kiểm tra lại mã hoặc tên.` : 'Hãy nhập mã học phần.'; return; }
  err.hidden = true; addCourse(code); inp.value = ''; updateSuggest();
}

/* ================= Gắn sự kiện ================= */
function bind() {
  const inp = $('#hpInput');
  $('#btnDrawerClose')?.addEventListener('click', () => document.body.classList.remove('drawer-open'));
  document.addEventListener('click', e => { if (e.target.closest('[data-pickxlsx]')) $('#fileXlsx').click(); });
  const cardsBox = $('#cards');
  cardsBox.addEventListener('dragover', e => { if (!S.raw && e.dataTransfer.types.includes('Files')) e.preventDefault(); });
  cardsBox.addEventListener('drop', e => { if (S.raw) return; e.preventDefault(); const f = e.dataTransfer.files[0]; if (f) importExcel(f); });
  inp.addEventListener('input', () => { $('#hpErr').hidden = true; updateSuggest(); });
  inp.addEventListener('keydown', e => {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault(); if (!S.sugg.length) return;
      S.suggI = (S.suggI + (e.key === 'ArrowDown' ? 1 : -1) + S.sugg.length) % S.sugg.length;
      document.querySelectorAll('#hpList li').forEach((li, i) => li.setAttribute('aria-selected', i === S.suggI));
      inp.setAttribute('aria-activedescendant', 'sg' + S.suggI);
    } else if (e.key === 'Enter') { e.preventDefault(); submitHp(); }
    else if (e.key === 'Escape') { $('#hpList').hidden = true; }
  });
  $('#hpAdd').addEventListener('click', () => submitHp());
  $('#hpList').addEventListener('mousedown', e => { const li = e.target.closest('li'); if (li) { e.preventDefault(); submitHp(li.dataset.code); } });
  document.addEventListener('click', e => { if (!e.target.closest('.combo')) $('#hpList').hidden = true; });

  $('#selList').addEventListener('click', e => {
    const rm = e.target.closest('[data-rm]'); if (rm) { e.stopPropagation(); removeCourse(rm.dataset.rm); return; }
    const chip = e.target.closest('.chip'); if (chip) { S.active = chip.dataset.hp; save(); renderSel(); renderFilters(); renderCards(); }
  });
  $('#selList').addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.classList.contains('chip')) e.target.click(); });

  [['fKh', 'kh'], ['fQl', 'ql'], ['fKip', 'kip'], ['fDay', 'day']].forEach(([id, k]) => $('#' + id).addEventListener('change', e => { S.f[k] = e.target.value; renderCards(); }));
  let t; $('#fQ').addEventListener('input', e => { clearTimeout(t); t = setTimeout(() => { S.f.q = e.target.value.trim(); renderCards(); }, 150); });

  // Thẻ lớp & danh sách đã xếp: nút Thêm / Gỡ (thay thế cho kéo thả, dùng được bằng bàn phím và cảm ứng)
  document.addEventListener('click', e => {
    const add = e.target.closest('[data-add]'); if (add) return void addSection(+add.dataset.add);
    const rem = e.target.closest('[data-rem]'); if (rem) return void removeSection(+rem.dataset.rem);
    const go = e.target.closest('[data-go]'); if (go) { S.tab = go.dataset.go; $('#panel').classList.remove('folded'); renderPanel(); $('#panel').scrollIntoView({ behavior: 'smooth', block: 'nearest' }); }
  });
  $('#weekBar').addEventListener('click', e => {
    const b = e.target.closest('[data-w]'); if (!b) return;
    S.week = b.dataset.w === 'all' ? 'all' : +b.dataset.w; save(); renderWeeks(); renderGrid();
  });
  $('#gridWrap').addEventListener('click', e => { const b = e.target.closest('.blk'); if (b) showInfo(+b.dataset.sid); });
  $('#gridWrap').addEventListener('keydown', e => {
    const b = e.target.closest('.blk'); if (!b) return;
    if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); showInfo(+b.dataset.sid); }
    else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); removeSection(+b.dataset.sid); }
  });
  $('#infoClose').addEventListener('click', () => $('#info').close());
  $('#infoRemove').addEventListener('click', () => { const id = +$('#info').dataset.sid; $('#info').close(); removeSection(id); });
  document.querySelectorAll('[data-tab]').forEach(b => b.addEventListener('click', () => { S.tab = b.dataset.tab; renderPanel(); }));
  $('#btnFold').addEventListener('click', () => $('#panel').classList.toggle('folded'));

  // Thanh công cụ
  $('#btnXlsx').addEventListener('click', () => $('#fileXlsx').click());
  $('#fileXlsx').addEventListener('change', e => { if (e.target.files[0]) importExcel(e.target.files[0]); e.target.value = ''; });
  $('#btnDataJson').addEventListener('click', () => S.raw && download('data.json', JSON.stringify(S.raw)));
  $('#btnExport').addEventListener('click', () => download('tkb-cua-toi.json', JSON.stringify({ sel: S.sel, placed: S.placed, hues: S.hues, week: S.week }, null, 1)));
  $('#btnImport').addEventListener('click', () => $('#fileJson').click());
  $('#fileJson').addEventListener('change', async e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    try {
      const o = JSON.parse(await f.text());
      if (!Array.isArray(o.sel) || !Array.isArray(o.placed)) throw new Error('sai định dạng');
      if (!S.raw) throw new Error('chưa nạp dữ liệu học phần, hãy nạp file Excel trước');
      S.sel = o.sel.filter(h => S.idx.courses.has(h)); S.placed = o.placed.filter(id => S.idx.secs.has(id));
      S.hues = o.hues || {}; S.week = o.week ?? 'all'; S.active = S.sel[0] || null;
      save(); renderAll(); toast('Đã khôi phục lịch học.');
    } catch (err) { toast('Không nhập được file lịch: ' + err.message + '.'); }
  });
  $('#btnPrint').addEventListener('click', () => window.print());
  $('#btnClear').addEventListener('click', async () => {
    if (!S.sel.length && !S.placed.length) return;
    if (await ask('Xóa toàn bộ?', 'Học phần đã chọn và lớp đã xếp sẽ bị xóa khỏi thời khóa biểu.', 'Xóa toàn bộ')) {
      S.sel = []; S.placed = []; S.hues = {}; S.active = null; save(); renderAll();
    }
  });
  $('#btnTheme').addEventListener('click', () => setTheme(document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark'));
  const drawer = open => document.body.classList.toggle('drawer-open', open);
  $('#btnDrawer').addEventListener('click', () => drawer(true));
  $('#scrim').addEventListener('click', () => drawer(false));
  bindDnD(); bindSwap();
}
function setTheme(t) {
  document.documentElement.dataset.theme = t;
  $('#btnTheme').innerHTML = ic(t === 'dark' ? 'sun' : 'moon');
  try { localStorage.setItem(LS_THEME, t); } catch (e) { /* bỏ qua */ }
}

/* ================= Trợ lý AI (Gemini): AI hiểu mong muốn, thuật toán cục bộ xếp lịch ================= */
// Địa chỉ proxy (Cloudflare Worker) giữ khóa Gemini ở phía máy chủ. Để trống thì mỗi người dùng tự nhập khóa trong "Cài đặt API".
const PROXY_URL = 'https://tkb-ai.vokhanhtoannghithu.workers.dev';   // ví dụ: 'https://tkb-ai.tenban.workers.dev'
const DEFAULT_AI = { key: '', model: 'gemini-3.5-flash-lite' };
const AI = { ...DEFAULT_AI };
const LS_AI = 'tkb20262.ai', LS_W = 'tkb20262.sideW';
const QL_LIST = ['CT Chuẩn', 'Elitech', 'KSCS', 'SIE'], KIP_LIST = ['sáng', 'chiều', 'tối'], KH_LIST = ['K68', 'K69', 'K70', 'K71'];

// Lược đồ JSON bắt Gemini trả về đúng cấu trúc "ưu tiên của người dùng"
const PREF_SCHEMA = {
  type: 'OBJECT', required: ['courses', 'summary'],
  properties: {
    courses: { type: 'ARRAY', items: { type: 'STRING' } },
    kh: { type: 'STRING', nullable: true }, ql: { type: 'STRING', nullable: true },
    allowedKips: { type: 'ARRAY', items: { type: 'STRING' } },
    preferKip: { type: 'STRING', nullable: true },
    avoidDays: { type: 'ARRAY', items: { type: 'INTEGER' } },
    minimizeDays: { type: 'BOOLEAN' },
    noteKeywords: { type: 'ARRAY', items: { type: 'STRING' } },
    perCourse: { type: 'ARRAY', items: { type: 'OBJECT', required: ['code'], properties: {
      code: { type: 'STRING' }, noteKeyword: { type: 'STRING' }, kip: { type: 'STRING' }, avoidDays: { type: 'ARRAY', items: { type: 'INTEGER' } } } } },
    summary: { type: 'STRING' }
  }
};
const AI_SYS = `Bạn là bộ phân tích yêu cầu xếp thời khóa biểu đại học. Đọc mong muốn của sinh viên (tiếng Việt) và trích xuất ưu tiên.
- courses: các mã học phần viết HOA (ví dụ SSH1111, MI1111). Chỉ lấy mã có trong câu, không tự bịa.
- kh: một trong K68, K69, K70, K71 nếu sinh viên nêu khóa. ql: một trong "CT Chuẩn", "Elitech", "KSCS", "SIE" nếu nêu chương trình.
- allowedKips: kíp chỉ được học (sáng, chiều, tối) khi sinh viên yêu cầu cứng ("chỉ học sáng"). preferKip: kíp ưa thích (mềm).
- avoidDays: các thứ (2 đến 7) tuyệt đối không học, ví dụ "không học thứ 7" thì [7].
- minimizeDays: true nếu muốn ít ngày đến trường nhất.
- noteKeywords: từ khóa nhóm/ngành cần có trong ghi chú lớp (ví dụ "ME", "Elitech", "Tài năng"), áp cho mọi học phần.
- perCourse: yêu cầu riêng cho từng học phần (noteKeyword, kip, avoidDays).
- summary: một câu tiếng Việt tóm tắt bạn hiểu gì. Không dùng emoji. Trường nào không được nhắc thì để null hoặc mảng rỗng.`;

/** Nếu người dùng tự nhập khóa riêng trong "Cài đặt API" thì dùng khóa đó, nếu không thì dùng khóa mặc định */
function loadAI() {
  try {
    const o = JSON.parse(localStorage.getItem(LS_AI) || '{}');
    if (o.key) { AI.key = o.key; AI.model = o.model || DEFAULT_AI.model; }
  } catch (e) { /* bỏ qua */ }
}

/** Gọi Gemini REST API trực tiếp từ trình duyệt, ép trả JSON theo PREF_SCHEMA */
async function askGemini(wish) {
  const body = {
    systemInstruction: { parts: [{ text: AI_SYS }] },
    contents: [{ role: 'user', parts: [{ text: wish }] }],
    generationConfig: { responseMimeType: 'application/json', responseSchema: PREF_SCHEMA, temperature: 0.1 }
  };
  if (PROXY_URL) {                                                   // gọi qua proxy: khóa không nằm trong trang
    const r = await fetch(PROXY_URL, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ wish }) });
    if (!r.ok) throw new Error(`Máy chủ AI trả lỗi ${r.status}. ${(await r.text()).slice(0, 220)}`);
    const jp = await r.json();
    return JSON.parse((jp.candidates?.[0]?.content?.parts || []).map(p => p.text || '').join(''));
  }
  const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(AI.model)}:generateContent`, {
    method: 'POST', headers: { 'Content-Type': 'application/json', 'x-goog-api-key': AI.key }, body: JSON.stringify(body)
  });
  if (!res.ok) throw new Error(`Gemini trả lỗi ${res.status}. ${(await res.text()).slice(0, 180)}`);
  const j = await res.json();
  const txt = (j.candidates?.[0]?.content?.parts || []).map(p => p.text || '').join('');
  return JSON.parse(txt);
}
/** Không tin đầu ra của AI: chỉ giữ giá trị nằm trong danh sách cho phép */
function sanitizePrefs(p) {
  const days = a => (Array.isArray(a) ? a : []).map(Number).filter(d => DAYS.includes(d));
  const kips = a => (Array.isArray(a) ? a : []).map(k => String(k).toLowerCase()).filter(k => KIP_LIST.includes(k));
  const ql = QL_LIST.find(q => norm(q) === norm(p.ql || ''));
  return {
    courses: (Array.isArray(p.courses) ? p.courses : []).map(c => String(c).trim().toUpperCase()),
    kh: KH_LIST.includes(String(p.kh || '').toUpperCase()) ? String(p.kh).toUpperCase() : null, ql: ql || null,
    allowedKips: kips(p.allowedKips), preferKip: kips([p.preferKip])[0] || null, avoidDays: days(p.avoidDays),
    minimizeDays: !!p.minimizeDays,
    noteKeywords: (Array.isArray(p.noteKeywords) ? p.noteKeywords : []).map(k => String(k).slice(0, 40)).filter(Boolean),
    perCourse: (Array.isArray(p.perCourse) ? p.perCourse : []).map(x => ({
      code: String(x.code || '').toUpperCase(), noteKeyword: String(x.noteKeyword || '').slice(0, 40),
      kip: kips([x.kip])[0] || null, avoidDays: days(x.avoidDays) })),
    summary: String(p.summary || '').slice(0, 300)
  };
}

/** Dựng các phương án lớp cho một học phần: LT+BT riêng lẻ, hoặc cặp (LT, BT kèm). strict=false thì nới ràng buộc thứ/kíp thành điểm phạt. */
function buildOptions(code, p, strict) {
  const all = S.idx.byHp.get(code) || [], pc = p.perCourse.find(x => x.code === code) || {};
  const kws = [...p.noteKeywords, pc.noteKeyword].filter(Boolean).map(norm);
  const kips = pc.kip ? [pc.kip] : p.allowedKips, avoid = new Set([...p.avoidDays, ...(pc.avoidDays || [])]);
  const idOk = s => (!p.kh || s.kh.includes(p.kh)) && (!p.ql || s.ql === p.ql) && kws.every(k => s._n.includes(k));
  const children = {};
  all.forEach(s => { if (s.type === 'BT' && s.link && s.link !== s.id && S.idx.secs.has(s.link)) (children[s.link] ||= []).push(s); });
  const raw = [];
  all.forEach(s => {
    if (s.type === 'BT' && s.link && s.link !== s.id && S.idx.secs.has(s.link)) return;   // BT đi cùng LT của nó
    if (s.type === 'LT' && children[s.id]) children[s.id].forEach(b => raw.push([s, b])); else raw.push([s]);
  });
  const seen = new Set(), out = [];
  raw.forEach(secs => {
    if (!idOk(secs[secs.length - 1])) return;                        // lọc khóa/chương trình/ghi chú theo lớp chính (BT)
    const meets = secs.flatMap(s => s.meets);
    for (let i = 0; i < meets.length; i++) for (let j = i + 1; j < meets.length; j++) if (meetConflict(meets[i], meets[j])) return;   // LT đụng BT của chính nó
    let pen = 0;
    meets.forEach(m => {
      if (avoid.has(m.day)) { if (strict) pen = Infinity; else pen += 100; }
      if (kips.length && !kips.includes(m.kip)) { if (strict) pen = Infinity; else pen += 100; }
      if (p.preferKip && m.kip !== p.preferKip) pen += 3;
      if (m.room === 'x') pen += 2;
    });
    secs.forEach(s => { if (s.tn && s.kh.includes('K71') && s.qsw.size && meets.some(m => inter(m.w, s.qsw).length)) pen += 20; });
    if (pen === Infinity) return;
    const sig = meets.map(m => `${m.day}${m.kip}${m.bd}-${m.kt}:${m.weeks}`).sort().join('|');   // bỏ lớp trùng khung giờ
    if (seen.has(sig)) return; seen.add(sig);
    out.push({ secs, meets, pen });
  });
  return out.sort((a, b) => a.pen - b.pen);
}
/** Quay lui + cắt nhánh: tìm bộ lớp không xung đột có điểm phạt nhỏ nhất (giới hạn số nút để không treo trình duyệt) */
function solveSchedule(codes, optsBy, p) {
  const order = [...codes].sort((a, b) => optsBy[a].length - optsBy[b].length);
  const fixed = S.placed.filter(id => !codes.includes(sec(id).hp)).flatMap(id => sec(id).meets);   // lớp đã xếp của môn khác giữ nguyên
  const cur = [...fixed], dayCnt = {}, chosen = [];
  let best = null, bestScore = Infinity, nodes = 0;
  const dfs = (i, pen) => {
    if (nodes > 200000) return;
    const bound = pen + (p.minimizeDays ? 10 * Object.keys(dayCnt).length : 0);
    if (bound >= bestScore) return;
    if (i === order.length) { best = chosen.slice(); bestScore = bound; return; }
    for (const o of optsBy[order[i]]) {
      nodes++;
      if (o.meets.some(m => cur.some(x => meetConflict(m, x)))) continue;
      o.meets.forEach(m => { cur.push(m); dayCnt[m.day] = (dayCnt[m.day] || 0) + 1; });
      chosen.push(o); dfs(i + 1, pen + o.pen); chosen.pop();
      o.meets.forEach(m => { cur.pop(); if (!--dayCnt[m.day]) delete dayCnt[m.day]; });
    }
  };
  dfs(0, 0);
  return best && order.map((c, i) => [c, best[i]]);
}

async function runAI() {
  const msg = $('#aiMsg'), btn = $('#aiRun'), wish = $('#aiWish').value.trim();
  const say = t => { msg.textContent = t; };
  if (!S.raw) return say('Hãy nạp dữ liệu thời khóa biểu trước.');
  if (!wish) return say('Hãy mô tả mong muốn, ví dụ: xếp SSH1111, MI1111 cho K70, học buổi sáng, tránh thứ 7.');
  if (!AI.key && !PROXY_URL) { say('Cần nhập khóa Gemini API trước.'); return openAiCfg(); }
  btn.disabled = true; say('Đang nhờ Gemini phân tích yêu cầu...');
  try {
    const p = sanitizePrefs(await askGemini(wish));
    // Mã học phần: lấy từ AI và từ chính câu người dùng, rồi đối chiếu với dữ liệu thật
    const typed = (wish.toUpperCase().match(/[A-Z]{2,4}\d{4}Q?/g) || []);
    const want = [...new Set([...p.courses, ...typed])];
    const codes = want.filter(c => S.idx.courses.has(c)), unknown = want.filter(c => !S.idx.courses.has(c));
    if (!codes.length) return say('Không tìm thấy mã học phần hợp lệ trong yêu cầu.' + (unknown.length ? ' Mã không có trong dữ liệu: ' + unknown.join(', ') : ''));
    say('Đang tìm phương án không xung đột...');
    await new Promise(r => setTimeout(r, 30));                       // nhường trình duyệt cập nhật giao diện
    let relaxed = false, optsBy = {}, result = null;
    for (const strict of [true, false]) {
      codes.forEach(c => optsBy[c] = buildOptions(c, p, strict));
      const empty = codes.filter(c => !optsBy[c].length);
      if (!empty.length) result = solveSchedule(codes, optsBy, p);
      if (result) { relaxed = !strict; break; }
      if (!strict) {
        return say(empty.length ? `Không có lớp nào khớp bộ lọc cho: ${empty.join(', ')}. Hãy nới điều kiện (khóa, chương trình, từ khóa ghi chú).`
          : 'Không có cách xếp nào hết xung đột với các học phần này. Hãy bỏ bớt một học phần hoặc đổi điều kiện.');
      }
    }
    S.placed = S.placed.filter(id => !codes.includes(sec(id).hp));
    result.forEach(([c, o]) => { o.secs.forEach(s => S.placed.push(s.id)); if (!S.sel.includes(c)) addCourse(c); });
    S.active = codes[0]; save(); renderAll();
    const lines = result.map(([c, o]) => `${c}: lớp ${o.secs.map(s => s.id).join(' + ')}`);
    say([p.summary, ...lines, relaxed ? 'Lưu ý: không thỏa hết điều kiện về thứ/kíp nên đã nới lỏng, hãy xem các khối lớp.' : '',
      unknown.length ? 'Bỏ qua mã không có trong dữ liệu: ' + unknown.join(', ') : ''].filter(Boolean).join('\n'));
  } catch (e) { say('Lỗi: ' + e.message); }
  finally { btn.disabled = false; }
}
function openAiCfg() { $('#aiKey').value = AI.key; $('#aiModel').value = AI.model; $('#aiDlg').showModal(); }
function bindAI() {
  const openAi = v => { $('#aiPanel').hidden = !v; $('#aiFab').setAttribute('aria-expanded', v); if (v) $('#aiWish').focus(); };
  $('#aiFab').addEventListener('click', () => openAi($('#aiPanel').hidden));
  $('#aiClose').addEventListener('click', () => openAi(false));
  $('#aiRun').addEventListener('click', runAI);
  $('#aiCfg').addEventListener('click', openAiCfg);
  $('#aiDlg').addEventListener('close', () => {
    if ($('#aiDlg').returnValue !== 'ok') return;
    AI.key = $('#aiKey').value.trim(); AI.model = $('#aiModel').value.trim() || DEFAULT_AI.model;
    if (!AI.key) AI.key = DEFAULT_AI.key;
    try { localStorage.setItem(LS_AI, JSON.stringify(AI)); } catch (e) { /* bỏ qua */ }
    toast('Đã lưu cài đặt Gemini.');
  });
}

/* ================= Kéo đổi độ rộng panel trái ================= */
function bindSplitter() {
  const sp = $('#splitter'), root = document.documentElement;
  let w = 400;
  const set = x => { w = Math.max(300, Math.min(760, Math.round(x))); root.style.setProperty('--side-w', w + 'px'); };
  try { const v = +localStorage.getItem(LS_W); if (v) set(v); } catch (e) { /* bỏ qua */ }
  const persist = () => { try { localStorage.setItem(LS_W, String(w)); } catch (e) { /* bỏ qua */ } };
  sp.addEventListener('pointerdown', e => {
    sp.setPointerCapture(e.pointerId); sp.classList.add('drag'); document.body.classList.add('resizing');
    const move = ev => set(ev.clientX);
    const up = () => { sp.classList.remove('drag'); document.body.classList.remove('resizing'); sp.removeEventListener('pointermove', move); sp.removeEventListener('pointerup', up); persist(); };
    sp.addEventListener('pointermove', move); sp.addEventListener('pointerup', up);
  });
  sp.addEventListener('keydown', e => {                              // bàn phím: mũi tên trái/phải
    if (e.key === 'ArrowLeft') { e.preventDefault(); set(w - 24); persist(); }
    if (e.key === 'ArrowRight') { e.preventDefault(); set(w + 24); persist(); }
  });
  sp.addEventListener('dblclick', () => { set(400); persist(); });
}

/* ================= Khởi động ================= */
function init() {
  document.querySelectorAll('.tools .btn:not([aria-label])').forEach(b => { b.title = b.textContent.trim(); b.setAttribute('aria-label', b.title); });
  let th = null; try { th = localStorage.getItem(LS_THEME); } catch (e) { /* bỏ qua */ }
  setTheme(th || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));
  load(); loadAI(); bind(); bindAI(); bindSplitter();
  S.idx = { courses: new Map(), secs: new Map(), byHp: new Map(), list: [] };
  // Giữ trạng thái đã lưu đến khi dữ liệu được nạp xong (setData sẽ khôi phục)
  S.pending = { sel: S.sel, placed: S.placed, active: S.active };
  S.sel = []; S.placed = []; S.active = null;
  renderAll();
  autoLoad();
}
init();
})();