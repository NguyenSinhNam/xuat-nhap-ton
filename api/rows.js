const { google } = require('googleapis');
const crypto = require('crypto');

// --- Mật khẩu: mỗi bộ phận một mật khẩu, quản lý có một mật khẩu xem tất cả ---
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

const HEAD = ['id', 'date', 'time', 'type', 'item', 'qty', 'partner', 'note'];

// Chuẩn hoá khoá: bỏ ngoặc kép, đổi \n thành xuống dòng, dựng lại đúng định dạng PEM
function fixKey(k) {
  k = (k || '').trim().replace(/^["']+|["',]+$/g, '').replace(/\\+n/g, '\n');
  const m = k.match(/-----BEGIN ([A-Z ]*PRIVATE KEY)-----([\s\S]*?)-----END \1-----/);
  if (!m) return k;
  const lines = m[2].replace(/\s+/g, '').match(/.{1,64}/g) || [];
  return `-----BEGIN ${m[1]}-----\n${lines.join('\n')}\n-----END ${m[1]}-----\n`;
}

function sheetsClient() {
  const auth = new google.auth.JWT({
    email: process.env.GOOGLE_CLIENT_EMAIL,
    key: fixKey(process.env.GOOGLE_PRIVATE_KEY),
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
  return google.sheets({ version: 'v4', auth });
}

// Ngày và giờ theo múi giờ Việt Nam, do máy chủ quyết định
function vnNow() {
  const d = new Date();
  return {
    date: d.toLocaleDateString('en-CA', { timeZone: 'Asia/Ho_Chi_Minh' }),
    time: d.toLocaleTimeString('en-GB', { timeZone: 'Asia/Ho_Chi_Minh', hour: '2-digit', minute: '2-digit' }),
  };
}

const qt = t => `'${t.replace(/'/g, "''")}'`;
const toRow = (v, n) => ({ id: v[0], date: v[1], time: v[2], type: v[3], item: v[4], qty: parseFloat(v[5]) || 0, partner: v[6] || '', note: v[7] || '', _n: n });
const bad = (msg, status = 400) => Object.assign(new Error(msg), { status });

async function readAll(sheets, tab) {
  const id = process.env.SHEET_ID;
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: id, range: `${qt(tab)}!A1:H` });
  const vals = r.data.values || [];
  if (!vals.length || vals[0][0] !== 'id') {
    await sheets.spreadsheets.values.update({ spreadsheetId: id, range: `${qt(tab)}!A1:H1`, valueInputOption: 'RAW', requestBody: { values: [HEAD] } });
    return [];
  }
  return vals.slice(1).map((v, i) => toRow(v, i + 2)).filter(r => r.id);
}

function clean(b) {
  const type = b.type === 'out' ? 'out' : 'in';
  const item = String(b.item || '').trim().slice(0, 100);
  const qty = Number(b.qty);
  if (!item || !(qty >= 0)) throw bad('Thiếu mã hàng hoặc số lượng');
  return { type, item, qty, partner: String(b.partner || '').slice(0, 200), note: String(b.note || '').slice(0, 500) };
}

module.exports = async (req, res) => {
  try {
    const who = identify(req.headers['x-password']);
    if (!who) return res.status(401).json({ error: 'Sai mật khẩu' });
    const missing = ['SHEET_ID', 'GOOGLE_CLIENT_EMAIL', 'GOOGLE_PRIVATE_KEY'].filter(k => !(process.env[k] || '').trim());
    if (missing.length) return res.status(500).json({ error: 'Vercel chưa nhận được biến: ' + missing.join(', ') + '. Kiểm tra tên biến, tick Production và Redeploy.' });
    if (!/-----BEGIN [A-Z ]*PRIVATE KEY-----/.test(process.env.GOOGLE_PRIVATE_KEY)) return res.status(500).json({ error: 'GOOGLE_PRIVATE_KEY không đúng định dạng: thiếu dòng -----BEGIN PRIVATE KEY-----' });

    const sheets = sheetsClient();
    const spreadsheetId = process.env.SHEET_ID;
    const body = req.method === 'GET' ? {} : (typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {}));

    // Mỗi tab trong Sheet là một bộ phận (tab bắt đầu bằng _ bị ẩn khỏi danh sách)
    const meta = await sheets.spreadsheets.get({ spreadsheetId, fields: 'sheets.properties.title' });
    const allTitles = meta.data.sheets.map(s => s.properties.title);
    const depts = allTitles.filter(t => !t.startsWith('_'));
    const adminEdit = ['1', 'true', 'yes'].includes(String(process.env.ADMIN_CAN_EDIT || '').toLowerCase());
    const visible = who.role === 'admin' ? depts : depts.filter(t => t === who.dept);
    const canWrite = who.role === 'dept' || adminEdit;

    if (req.method === 'POST' && body.action === 'addDept') {
      if (who.role !== 'admin') throw bad('Chỉ quản lý mới thêm được bộ phận', 403);
      const name = String(body.name || '').trim();
      if (!name || name.length > 30 || /[\\/?*\[\]:'"!=;]/.test(name) || name.startsWith('_')) throw bad('Tên bộ phận không hợp lệ (tối đa 30 ký tự, không dùng \\ / ? * [ ] : \' " !)');
      if (allTitles.some(t => t.toLowerCase() === name.toLowerCase())) throw bad('Bộ phận này đã có');
      await sheets.spreadsheets.batchUpdate({ spreadsheetId, requestBody: { requests: [{ addSheet: { properties: { title: name } } }] } });
      await readAll(sheets, name); // tạo dòng tiêu đề
      return res.status(200).json({ ok: true, name });
    }

    const want = String((req.method === 'GET' ? (req.query && req.query.dept) : body.dept) || '').trim();
    if (req.method !== 'GET' && !canWrite) throw bad('Tài khoản quản lý chỉ được xem', 403);
    const target = who.role === 'dept' ? who.dept : want;
    if (req.method !== 'GET' && !visible.includes(target)) throw bad('Bộ phận không tồn tại');
    const tab = visible.includes(target) ? target : visible[0];
    if (!tab) throw bad('Chưa có tab nào trong Sheet trùng tên bộ phận của bạn', 403);

    const rows = await readAll(sheets, tab);
    const { date, time } = vnNow();

    if (req.method === 'GET') {
      return res.status(200).json({ today: date, role: who.role, canWrite, depts: visible, dept: tab, rows: rows.map(({ _n, ...r }) => r) });
    }

    if (req.method === 'POST') {
      const c = clean(body);
      const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
      await sheets.spreadsheets.values.append({
        spreadsheetId, range: `${qt(tab)}!A:H`, valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS',
        requestBody: { values: [[id, date, time, c.type, c.item, c.qty, c.partner, c.note]] },
      });
      return res.status(200).json({ ok: true, id });
    }

    const row = rows.find(r => r.id === body.id);
    if (!row) return res.status(404).json({ error: 'Không tìm thấy dòng' });
    if (row.date !== date) return res.status(403).json({ error: 'Ngày này đã khoá, không sửa được' });

    if (req.method === 'PUT') {
      const c = clean(body);
      await sheets.spreadsheets.values.update({
        spreadsheetId, range: `${qt(tab)}!A${row._n}:H${row._n}`, valueInputOption: 'RAW',
        requestBody: { values: [[row.id, row.date, row.time, c.type, c.item, c.qty, c.partner, c.note]] },
      });
      return res.status(200).json({ ok: true });
    }

    if (req.method === 'DELETE') {
      await sheets.spreadsheets.values.clear({ spreadsheetId, range: `${qt(tab)}!A${row._n}:H${row._n}` });
      return res.status(200).json({ ok: true });
    }

    return res.status(405).json({ error: 'Method not allowed' });
  } catch (e) {
    const msg = e.message || '';
    const hint = /permission/i.test(msg)
      ? ' | Email máy chủ đang dùng: ' + (process.env.GOOGLE_CLIENT_EMAIL || '').trim() + ' | SHEET_ID bắt đầu bằng: ' + (process.env.SHEET_ID || '').trim().slice(0, 8) + '... Hãy chia sẻ Editor đúng email này cho đúng Sheet.'
      : '';
    return res.status(e.status || 500).json({ error: e.status ? e.message : 'Lỗi kết nối Google Sheets: ' + msg + hint });
  }
};
