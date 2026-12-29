const { google } = require('googleapis');
const crypto = require('crypto');

/* ===================== Mật khẩu ===================== */
const same = (a, b) => { const h = x => crypto.createHash('sha256').update(String(x)).digest(); return crypto.timingSafeEqual(h(a), h(b)); };
function deptPasswords() {
  const m = {};
  (process.env.DEPT_PASSWORDS || '').split(';').forEach(p => {
    const i = p.indexOf('=');
    if (i > 0) { const k = p.slice(0, i).trim(), v = p.slice(i + 1).trim(); if (k && v) m[k] = v; }
  });
  return m;
}
function identify(pw) {
  pw = String(pw || '').trim(); if (!pw) return null;
  const admin = (process.env.ADMIN_PASSWORD || process.env.APP_PASSWORD || '').trim();
  if (admin && same(pw, admin)) return { role: 'admin' };
  const m = deptPasswords();
  for (const k of Object.keys(m)) if (same(pw, m[k])) return { role: 'dept', dept: k };
  return null;
}
// Chống dò mật khẩu: tối đa 8 lần sai trong 10 phút cho mỗi địa chỉ IP (tính trong từng máy chủ)
const fails = {};
function tooMany(ip) { const f = fails[ip]; return f && f.n >= 8 && Date.now() - f.t < 600000; }
function noteFail(ip) { const f = fails[ip]; if (!f || Date.now() - f.t > 600000) fails[ip] = { n: 1, t: Date.now() }; else f.n++; }

/* ===================== Hằng số ===================== */
const HEAD = ['id', 'date', 'time', 'type', 'item', 'qty', 'partner', 'note', 'user'];
const CAT_TAB = '_DanhMuc', CAT_HEAD = ['code', 'name', 'min'];
const LOG_TAB = '_NhatKy', LOG_HEAD = ['time', 'dept', 'user', 'action', 'detail'];
const ROS_TAB = '_NhanSu', ROS_HEAD = ['id', 'date', 'dept', 'name', 'note', 'user', 'ot', 'kind'];
const SID = () => process.env.SHEET_ID;
// Giờ khoá danh sách của chính ngày làm việc (giờ Việt Nam). Đổi bằng biến ROSTER_CUTOFF_HOUR, mặc định 17.
const CUT = () => { const n = parseInt(process.env.ROSTER_CUTOFF_HOUR, 10); return n >= 1 && n <= 23 ? n : 17; };
const flag = n => ['1', 'true', 'yes'].includes(String(process.env[n] || '').toLowerCase());
// Khoá so khớp mã hàng: bỏ hoa thường, dấu cách, gạch ngang (A-01, a 01 và A01 là cùng một mã)
const norm = s => String(s || '').toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '');
const qt = t => `'${t.replace(/'/g, "''")}'`;
const bad = (msg, status = 400) => Object.assign(new Error(msg), { status });
const signed = r => (r.type === 'in' ? r.qty : -r.qty);

function fixKey(k) {
  k = (k || '').trim().replace(/^["']+|["',]+$/g, '').replace(/\\+n/g, '\n');
  const m = k.match(/-----BEGIN ([A-Z ]*PRIVATE KEY)-----([\s\S]*?)-----END \1-----/);
  if (!m) return k;
  const lines = m[2].replace(/\s+/g, '').match(/.{1,64}/g) || [];
  return `-----BEGIN ${m[1]}-----\n${lines.join('\n')}\n-----END ${m[1]}-----\n`;
}
function sheetsClient() {
  const auth = new google.auth.JWT({ email: process.env.GOOGLE_CLIENT_EMAIL, key: fixKey(process.env.GOOGLE_PRIVATE_KEY), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
  return google.sheets({ version: 'v4', auth });
}
function vnNow() {
  const d = new Date();
  return {
    date: d.toLocaleDateString('en-CA', { timeZone: 'Asia/Ho_Chi_Minh' }),
    time: d.toLocaleTimeString('en-GB', { timeZone: 'Asia/Ho_Chi_Minh', hour: '2-digit', minute: '2-digit' }),
    stamp: d.toLocaleString('sv-SE', { timeZone: 'Asia/Ho_Chi_Minh' }),
    hour: (+d.toLocaleTimeString('en-GB', { timeZone: 'Asia/Ho_Chi_Minh', hour: '2-digit', minute: '2-digit' }).split(':')[0]) % 24,
    tomorrow: (() => { const t = new Date(d.toLocaleDateString('en-CA', { timeZone: 'Asia/Ho_Chi_Minh' }) + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + 1); return t.toISOString().slice(0, 10); })(),
  };
}

/* ===================== Nhớ tạm để giảm số lần gọi Google ===================== */
const C = { meta: null, tabs: {}, cat: null, ros: null };
const isFresh = (e, ttl) => e && Date.now() - e.t < ttl;

async function getTitles(sheets, force) {
  if (!force && isFresh(C.meta, 300000)) return C.meta.v;
  const m = await sheets.spreadsheets.get({ spreadsheetId: SID(), fields: 'sheets.properties.title' });
  const v = m.data.sheets.map(s => s.properties.title);
  C.meta = { t: Date.now(), v }; return v;
}
async function ensureTab(sheets, name, head) {
  const titles = await getTitles(sheets);
  if (titles.includes(name)) return;
  try { await sheets.spreadsheets.batchUpdate({ spreadsheetId: SID(), requestBody: { requests: [{ addSheet: { properties: { title: name } } }] } }); }
  catch (e) { if (!/already exists/i.test(e.message || '')) throw e; }
  await sheets.spreadsheets.values.update({ spreadsheetId: SID(), range: `${qt(name)}!A1:${String.fromCharCode(64 + head.length)}1`, valueInputOption: 'RAW', requestBody: { values: [head] } });
  await getTitles(sheets, true);
}
const toRow = (v, n) => ({ id: v[0], date: v[1], time: v[2], type: v[3], item: v[4], qty: parseFloat(v[5]) || 0, partner: v[6] || '', note: v[7] || '', user: v[8] || '', _n: n });

async function readTab(sheets, tab, force) {
  const e = C.tabs[tab];
  if (!force && isFresh(e, 8000)) return e.v;
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SID(), range: `${qt(tab)}!A1:I` });
  const vals = r.data.values || [];
  let v = [];
  if (!vals.length || vals[0][0] !== 'id') {
    await sheets.spreadsheets.values.update({ spreadsheetId: SID(), range: `${qt(tab)}!A1:I1`, valueInputOption: 'RAW', requestBody: { values: [HEAD] } });
  } else {
    if (vals[0][8] !== 'user') await sheets.spreadsheets.values.update({ spreadsheetId: SID(), range: `${qt(tab)}!A1:I1`, valueInputOption: 'RAW', requestBody: { values: [HEAD] } });
    v = vals.slice(1).map((x, i) => toRow(x, i + 2)).filter(x => x.id);
  }
  C.tabs[tab] = { t: Date.now(), v }; return v;
}
async function readCat(sheets, force) {
  if (!force && isFresh(C.cat, 60000)) return C.cat.v;
  await ensureTab(sheets, CAT_TAB, CAT_HEAD);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SID(), range: `${qt(CAT_TAB)}!A1:C` });
  const v = (r.data.values || []).slice(1).map((x, i) => ({ code: String(x[0] || '').trim(), name: x[1] || '', min: parseFloat(x[2]) || 0, _n: i + 2 })).filter(c => c.code);
  C.cat = { t: Date.now(), v }; return v;
}
async function readRoster(sheets, force) {
  if (!force && isFresh(C.ros, 8000)) return C.ros.v;
  await ensureTab(sheets, ROS_TAB, ROS_HEAD);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SID(), range: `${qt(ROS_TAB)}!A1:H` });
  const vals = r.data.values || [];
  if (vals.length && (vals[0][6] !== 'ot' || vals[0][7] !== 'kind')) await sheets.spreadsheets.values.update({ spreadsheetId: SID(), range: `${qt(ROS_TAB)}!A1:H1`, valueInputOption: 'RAW', requestBody: { values: [ROS_HEAD] } });
  const v = vals.slice(1).map((x, i) => ({ id: x[0], date: x[1] || '', dept: x[2] || '', name: x[3] || '', note: x[4] || '', user: x[5] || '', ot: parseFloat(x[6]) || 0, kind: x[7] === 'half' ? 'half' : 'hc', _n: i + 2 })).filter(x => x.id);
  C.ros = { t: Date.now(), v }; return v;
}
async function log(sheets, dept, user, action, detail) {
  try {
    await ensureTab(sheets, LOG_TAB, LOG_HEAD);
    await sheets.spreadsheets.values.append({ spreadsheetId: SID(), range: `${qt(LOG_TAB)}!A:E`, valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS', requestBody: { values: [[vnNow().stamp, dept || '', user, action, String(detail).slice(0, 500)]] } });
  } catch (e) { /* nhật ký lỗi không làm hỏng thao tác chính */ }
}

/* ===================== Nghiệp vụ ===================== */
const fmtRow = r => `${r.type === 'in' ? 'Nhập' : 'Xuất'} ${r.item} x${r.qty}${r.partner ? ' | KH: ' + r.partner : ''}${r.note ? ' | ' + r.note : ''}`;

function clean(b) {
  const type = b.type === 'out' ? 'out' : 'in';
  const item = String(b.item || '').trim().slice(0, 100);
  const qty = Number(b.qty);
  if (!norm(item)) throw bad('Thiếu mã hàng hợp lệ');
  if (!(qty >= 0)) throw bad('Số lượng không hợp lệ');
  return { type, item, qty, partner: String(b.partner || '').slice(0, 200), note: String(b.note || '').slice(0, 500) };
}
function canonical(item, rows, cat) {
  const k = norm(item);
  const ce = cat.find(c => norm(c.code) === k);
  if (ce) return ce.code;
  if (flag('STRICT_CATALOG') && cat.length) throw bad(`Mã "${item}" chưa có trong danh mục mã hàng`);
  const used = rows.find(r => norm(r.item) === k);
  return used ? used.item : item;
}
function checkNegative(rows, oldRow, rec) {
  if (!flag('BLOCK_NEGATIVE')) return;
  const keys = new Set(); if (oldRow) keys.add(norm(oldRow.item)); if (rec) keys.add(norm(rec.item));
  keys.forEach(k => {
    const bal = rows.reduce((a, r) => (norm(r.item) === k ? a + signed(r) : a), 0);
    let after = bal;
    if (oldRow && norm(oldRow.item) === k) after -= signed(oldRow);
    if (rec && norm(rec.item) === k) after += signed(rec);
    if (after < 0 && after < bal) throw bad(`Không đủ tồn: sau thao tác này mã sẽ còn ${after} (tồn hiện tại ${bal})`);
  });
}
// Gộp lịch sử trước ngày "from" thành vài dòng tồn đầu kỳ để trang không phải tải toàn bộ dữ liệu
function windowRows(rows, from) {
  const win = [], agg = {};
  rows.forEach(r => {
    if (!from || r.date >= from) { win.push(r); return; }
    const k = norm(r.item), a = agg[k] || (agg[k] = { item: r.item, partner: r.partner, note: r.note, in: 0, out: 0 });
    if (r.type === 'in') a.in += r.qty; else a.out += r.qty;
  });
  const open = [];
  Object.keys(agg).forEach(k => {
    const a = agg[k];
    ['in', 'out'].forEach(t => { if (a[t]) open.push({ id: 'open-' + t + '-' + k, date: '0000-00-00', time: '', type: t, item: a.item, qty: a[t], partner: a.partner, note: a.note, user: '' }); });
  });
  return open.concat(win);
}
const pub = ({ _n, ...r }) => r;

/* ===================== Nhân sự làm việc theo ngày ===================== */
async function handleRoster({ sheets, method, q, body, tab, user, now }) {
  const date = now.date, tomorrow = now.tomorrow, cutoff = CUT(), todayOpen = now.hour < cutoff;
  const force = method !== 'GET' || q.fresh === '1';
  const all = await readRoster(sheets, force);
  const mine = all.filter(r => r.dept === tab);
  // Tên đã từng báo của bộ phận (giữ cách viết lần đầu, ghi chú/ca gần nhất) để chọn lại không cần nhập mới
  const known = {};
  mine.forEach(r => { const k = norm(r.name); if (!k) return; const e = known[k] || (known[k] = { name: r.name, note: '', kind: 'hc' }); if (r.note) e.note = r.note; e.kind = r.kind; });
  if (method === 'GET') {
    const month = /^\d{4}-\d{2}$/.test(q.month || '') ? q.month : tomorrow.slice(0, 7);
    const names = Object.values(known).map(e => e.name).sort((a, b) => a.localeCompare(b)), lastNotes = {}, lastKinds = {};
    Object.values(known).forEach(e => { lastNotes[e.name] = e.note; lastKinds[e.name] = e.kind; });
    return { today: date, tomorrow, cutoff, todayOpen, dept: tab, month, rows: mine.filter(r => r.date.startsWith(month)).map(pub), names, lastNotes, lastKinds };
  }
  const act = body.action;
  const nameOf = () => { const n = String(body.name || '').trim().replace(/\s+/g, ' ').slice(0, 60); if (!norm(n)) throw bad('Nhập tên người làm việc'); return known[norm(n)] ? known[norm(n)].name : n; };
  const note = String(body.note || '').trim().slice(0, 100);
  const kind = body.kind === 'half' ? 'half' : 'hc';  // hc = hành chính (cả ngày), half = nửa ngày
  const otN = Number(body.ot), ot = otN > 0 ? Math.min(24, Math.round(otN * 100) / 100) : 0;
  const newId = i => Date.now().toString(36) + Math.random().toString(36).slice(2, 5) + i;
  const target = /^\d{4}-\d{2}-\d{2}$/.test(String(body.date || '')) ? String(body.date) : tomorrow;
  // Báo trước 1 ngày (ngày mai), sửa được đến hết giờ khoá của chính ngày làm việc. Quá giờ khoá thì không đổi tên/ca được nữa.
  const editable = d => d === tomorrow || (d === date && todayOpen);
  const needEditable = d => {
    if (editable(d)) return;
    if (d === date) throw bad(`Đã quá ${cutoff}:00, danh sách hôm nay đã khoá, không thêm, sửa hay xoá được nữa`, 403);
    throw bad(`Chỉ báo hoặc sửa được danh sách ngày mai và hôm nay (trước ${cutoff}:00)`, 403);
  };
  const dup = (name, d, exceptId) => mine.some(r => r.date === d && norm(r.name) === norm(name) && r.id !== exceptId);
  const findRow = () => { const row = mine.find(r => r.id === body.id); if (!row) throw bad('Không tìm thấy dòng', 404); return row; };
  if (act === 'rosterAdd') {
    needEditable(target);
    const name = nameOf();
    if (dup(name, target)) throw bad('Người này đã được báo cho ngày ' + target);
    await sheets.spreadsheets.values.append({ spreadsheetId: SID(), range: `${qt(ROS_TAB)}!A:H`, valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS', requestBody: { values: [[newId(0), target, tab, name, note, user, ot, kind]] } });
    C.ros = null; await log(sheets, tab, user, 'Nhân sự: báo ngày ' + target, name + (kind === 'half' ? ' | nửa ngày' : ' | hành chính') + (note ? ' | ' + note : '') + (ot ? ' | tăng ca ' + ot + 'h' : ''));
    return { ok: true };
  }
  if (act === 'rosterEdit') {
    const row = findRow(); needEditable(row.date);
    const name = nameOf();
    if (dup(name, row.date, row.id)) throw bad('Người này đã được báo cho ngày ' + row.date);
    await sheets.spreadsheets.values.update({ spreadsheetId: SID(), range: `${qt(ROS_TAB)}!A${row._n}:H${row._n}`, valueInputOption: 'RAW', requestBody: { values: [[row.id, row.date, row.dept, name, note, row.user, ot, body.kind === undefined ? row.kind : kind]] } });
    C.ros = null; await log(sheets, tab, user, 'Nhân sự: sửa ' + row.date, `${row.name} => ${name}${note ? ' | ' + note : ''} | ${(body.kind === undefined ? row.kind : kind) === 'half' ? 'nửa ngày' : 'hành chính'} | tăng ca ${row.ot || 0}h => ${ot}h`);
    return { ok: true };
  }
  // Giờ tăng ca: nhập được suốt ngày làm việc (đến hết hôm nay) và cùng lúc báo cho ngày mai; qua ngày thì khoá
  if (act === 'rosterOt') {
    const row = findRow();
    if (!(row.date === date || row.date === tomorrow)) throw bad('Chỉ nhập được giờ tăng ca của hôm nay và ngày mai (ngày đã qua đã khoá)', 403);
    await sheets.spreadsheets.values.update({ spreadsheetId: SID(), range: `${qt(ROS_TAB)}!G${row._n}`, valueInputOption: 'RAW', requestBody: { values: [[ot]] } });
    C.ros = null; await log(sheets, tab, user, 'Nhân sự: tăng ca ' + row.date, `${row.name}: ${row.ot || 0}h => ${ot}h`);
    return { ok: true };
  }
  if (act === 'rosterKind') {
    const row = findRow(); needEditable(row.date);
    await sheets.spreadsheets.values.update({ spreadsheetId: SID(), range: `${qt(ROS_TAB)}!H${row._n}`, valueInputOption: 'RAW', requestBody: { values: [[kind]] } });
    C.ros = null; await log(sheets, tab, user, 'Nhân sự: loại công ' + row.date, `${row.name}: ${row.kind === 'half' ? 'nửa ngày' : 'hành chính'} => ${kind === 'half' ? 'nửa ngày' : 'hành chính'}`);
    return { ok: true };
  }
  if (act === 'rosterDelete') {
    const row = findRow(); needEditable(row.date);
    await sheets.spreadsheets.values.clear({ spreadsheetId: SID(), range: `${qt(ROS_TAB)}!A${row._n}:H${row._n}` });
    C.ros = null; await log(sheets, tab, user, 'Nhân sự: xoá ' + row.date, row.name);
    return { ok: true };
  }
  if (act === 'rosterCopy') {
    needEditable(target);
    const have = new Set(mine.filter(r => r.date === target).map(r => norm(r.name)));
    const prev = [...new Set(mine.filter(r => r.date < target).map(r => r.date))].sort();
    if (!prev.length) throw bad('Chưa có ngày trước để chép');
    const from = prev[prev.length - 1], add = mine.filter(r => r.date === from && !have.has(norm(r.name)));
    if (!add.length) throw bad('Danh sách ngày ' + from + ' đã có đủ trong ngày ' + target);
    await sheets.spreadsheets.values.append({ spreadsheetId: SID(), range: `${qt(ROS_TAB)}!A:H`, valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS', requestBody: { values: add.map((r, i) => [newId(i), target, tab, r.name, r.note, user, 0, r.kind]) } });
    C.ros = null; await log(sheets, tab, user, 'Nhân sự: chép từ ' + from + ' cho ' + target, add.map(r => r.name).join(', '));
    return { ok: true, copied: add.length, from };
  }
  throw bad('Thao tác không hợp lệ');
}

/* ===================== Xử lý yêu cầu ===================== */
module.exports = async (req, res) => {
  try {
    const ip = String((req.headers['x-forwarded-for'] || '')).split(',')[0].trim() || 'ip';
    if (tooMany(ip)) return res.status(429).json({ error: 'Nhập sai quá nhiều lần, thử lại sau 10 phút' });
    const who = identify(req.headers['x-password']);
    if (!who) { noteFail(ip); return res.status(401).json({ error: 'Sai mật khẩu' }); }

    const missing = ['SHEET_ID', 'GOOGLE_CLIENT_EMAIL', 'GOOGLE_PRIVATE_KEY'].filter(k => !(process.env[k] || '').trim());
    if (missing.length) return res.status(500).json({ error: 'Vercel chưa nhận được biến: ' + missing.join(', ') + '. Kiểm tra tên biến, tick Production và Redeploy.' });
    if (!/-----BEGIN [A-Z ]*PRIVATE KEY-----/.test(process.env.GOOGLE_PRIVATE_KEY)) return res.status(500).json({ error: 'GOOGLE_PRIVATE_KEY không đúng định dạng: thiếu dòng -----BEGIN PRIVATE KEY-----' });

    let user = ''; try { user = decodeURIComponent(req.headers['x-user'] || ''); } catch (e) {}
    user = user.trim().slice(0, 40) || (who.role === 'admin' ? 'Quản lý' : who.dept);

    const sheets = sheetsClient();
    const body = req.method === 'GET' ? {} : (typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {}));
    const q = req.query || {};
    const force = req.method !== 'GET' || q.fresh === '1';

    const wantEarly = String((req.method === 'GET' ? q.dept : body.dept) || '').trim();
    let titles = await getTitles(sheets, req.method === 'POST' && body.action === 'addDept');
    let depts = titles.filter(t => !t.startsWith('_'));
    if (who.role === 'dept' ? !depts.includes(who.dept) : (wantEarly && !wantEarly.startsWith('_') && !depts.includes(wantEarly))) {
      titles = await getTitles(sheets, true); depts = titles.filter(t => !t.startsWith('_'));
    }
    const adminEdit = flag('ADMIN_CAN_EDIT');
    const visible = who.role === 'admin' ? depts : depts.filter(t => t === who.dept);
    const canWrite = who.role === 'dept' || adminEdit;

    /* ---- Nhật ký (chỉ quản lý) ---- */
    if (req.method === 'GET' && q.view === 'log') {
      if (who.role !== 'admin') throw bad('Chỉ quản lý xem được nhật ký', 403);
      await ensureTab(sheets, LOG_TAB, LOG_HEAD);
      const r = await sheets.spreadsheets.values.get({ spreadsheetId: SID(), range: `${qt(LOG_TAB)}!A1:E` });
      const rows = (r.data.values || []).slice(1).filter(x => x[0]).map(x => ({ time: x[0], dept: x[1] || '', user: x[2] || '', action: x[3] || '', detail: x[4] || '' }));
      return res.status(200).json({ log: rows.slice(-300).reverse() });
    }

    /* ---- Thao tác quản lý: bộ phận, danh mục ---- */
    if (req.method === 'POST' && ['addDept', 'saveCode', 'deleteCode'].includes(body.action)) {
      if (who.role !== 'admin') throw bad('Chỉ quản lý mới làm được thao tác này', 403);
      if (body.action === 'addDept') {
        const name = String(body.name || '').trim();
        if (!name || name.length > 30 || /[\\/?*\[\]:'"!=;]/.test(name) || name.startsWith('_')) throw bad('Tên bộ phận không hợp lệ (tối đa 30 ký tự, không dùng \\ / ? * [ ] : \' " ! = ;)');
        if (titles.some(t => t.toLowerCase() === name.toLowerCase())) throw bad('Bộ phận này đã có');
        await sheets.spreadsheets.batchUpdate({ spreadsheetId: SID(), requestBody: { requests: [{ addSheet: { properties: { title: name } } }] } });
        C.meta = null; await readTab(sheets, name, true);
        await log(sheets, name, user, 'Thêm bộ phận', name);
        return res.status(200).json({ ok: true, name });
      }
      const code = String(body.code || '').trim().slice(0, 40);
      if (!norm(code)) throw bad('Mã hàng không hợp lệ');
      const cat = await readCat(sheets, true), ex = cat.find(c => norm(c.code) === norm(code));
      if (body.action === 'saveCode') {
        const name = String(body.name || '').trim().slice(0, 100), min = Math.max(0, Number(body.min) || 0);
        if (ex) await sheets.spreadsheets.values.update({ spreadsheetId: SID(), range: `${qt(CAT_TAB)}!A${ex._n}:C${ex._n}`, valueInputOption: 'RAW', requestBody: { values: [[ex.code, name, min]] } });
        else await sheets.spreadsheets.values.append({ spreadsheetId: SID(), range: `${qt(CAT_TAB)}!A:C`, valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS', requestBody: { values: [[code, name, min]] } });
        C.cat = null;
        await log(sheets, '', user, ex ? 'Sửa mã hàng' : 'Thêm mã hàng', `${ex ? ex.code : code} | ${name} | tối thiểu ${min}`);
        return res.status(200).json({ ok: true });
      }
      if (!ex) throw bad('Không tìm thấy mã trong danh mục', 404);
      await sheets.spreadsheets.values.clear({ spreadsheetId: SID(), range: `${qt(CAT_TAB)}!A${ex._n}:C${ex._n}` });
      C.cat = null;
      await log(sheets, '', user, 'Xoá mã hàng', ex.code);
      return res.status(200).json({ ok: true });
    }

    /* ---- Chọn bộ phận ---- */
    const want = String((req.method === 'GET' ? q.dept : body.dept) || '').trim();
    if (req.method !== 'GET' && !canWrite) throw bad('Tài khoản quản lý chỉ được xem', 403);
    const target = who.role === 'dept' ? who.dept : want;
    if (req.method !== 'GET' && !visible.includes(target)) throw bad('Bộ phận không tồn tại');
    const tab = visible.includes(target) ? target : visible[0];
    if (!tab) throw bad('Chưa có tab nào trong Sheet trùng tên bộ phận của bạn', 403);

    const now = vnNow(), { date, time } = now;
    if ((req.method === 'GET' && q.view === 'roster') || String(body.action || '').startsWith('roster')) {
      return res.status(200).json(await handleRoster({ sheets, method: req.method, q, body, tab, user, now }));
    }

    const all = await readTab(sheets, tab, force);
    const cat = await readCat(sheets, q.cat === '1');

    if (req.method === 'GET') {
      const from = /^\d{4}-\d{2}-\d{2}$/.test(q.from || '') ? q.from : '';
      return res.status(200).json({
        today: date, role: who.role, canWrite, depts: visible, dept: tab, from,
        strict: flag('STRICT_CATALOG'), blockNegative: flag('BLOCK_NEGATIVE'),
        catalog: cat.map(c => ({ code: c.code, name: c.name, min: c.min })),
        rows: windowRows(all, from).map(pub),
      });
    }

    if (req.method === 'POST') {
      const c = clean(body); c.item = canonical(c.item, all, cat);
      checkNegative(all, null, c);
      const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
      await sheets.spreadsheets.values.append({
        spreadsheetId: SID(), range: `${qt(tab)}!A:I`, valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS',
        requestBody: { values: [[id, date, time, c.type, c.item, c.qty, c.partner, c.note, user]] },
      });
      C.tabs[tab] = null;
      await log(sheets, tab, user, 'Thêm dòng', fmtRow(c));
      return res.status(200).json({ ok: true, id });
    }

    const row = all.find(r => r.id === body.id);
    if (!row) return res.status(404).json({ error: 'Không tìm thấy dòng' });
    if (row.date !== date) return res.status(403).json({ error: 'Ngày này đã khoá, không sửa được' });

    if (req.method === 'PUT') {
      const c = clean(body); c.item = canonical(c.item, all, cat);
      checkNegative(all, row, c);
      await sheets.spreadsheets.values.update({
        spreadsheetId: SID(), range: `${qt(tab)}!A${row._n}:I${row._n}`, valueInputOption: 'RAW',
        requestBody: { values: [[row.id, row.date, row.time, c.type, c.item, c.qty, c.partner, c.note, row.user]] },
      });
      C.tabs[tab] = null;
      await log(sheets, tab, user, 'Sửa dòng', `${fmtRow(row)}  =>  ${fmtRow(c)}`);
      return res.status(200).json({ ok: true });
    }

    if (req.method === 'DELETE') {
      checkNegative(all, row, null);
      await sheets.spreadsheets.values.clear({ spreadsheetId: SID(), range: `${qt(tab)}!A${row._n}:I${row._n}` });
      C.tabs[tab] = null;
      await log(sheets, tab, user, 'Xoá dòng', fmtRow(row));
      return res.status(200).json({ ok: true });
    }

    return res.status(405).json({ error: 'Method not allowed' });
  } catch (e) {
    const msg = e.message || '';
    const hint = /permission/i.test(msg)
      ? ' | Email máy chủ đang dùng: ' + (process.env.GOOGLE_CLIENT_EMAIL || '').trim() + ' | SHEET_ID bắt đầu bằng: ' + (process.env.SHEET_ID || '').trim().slice(0, 8) + '... Hãy chia sẻ Editor đúng email này cho đúng Sheet.'
      : '';
    const quota = /quota|rate limit|429/i.test(msg) ? ' (Google đang giới hạn số lần đọc, thử lại sau ít giây)' : '';
    return res.status(e.status || 500).json({ error: e.status ? e.message : 'Lỗi kết nối Google Sheets: ' + msg + quota + hint });
  }
};
