const { google } = require('googleapis');

const TAB = process.env.SHEET_TAB || 'Data';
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

const toRow = (v, n) => ({ id: v[0], date: v[1], time: v[2], type: v[3], item: v[4], qty: parseFloat(v[5]) || 0, partner: v[6] || '', note: v[7] || '', _n: n });

async function readAll(sheets) {
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: process.env.SHEET_ID, range: `${TAB}!A1:H` });
  const vals = r.data.values || [];
  if (!vals.length || vals[0][0] !== 'id') {
    await sheets.spreadsheets.values.update({ spreadsheetId: process.env.SHEET_ID, range: `${TAB}!A1:H1`, valueInputOption: 'RAW', requestBody: { values: [HEAD] } });
    return [];
  }
  return vals.slice(1).map((v, i) => toRow(v, i + 2)).filter(r => r.id);
}

function clean(b) {
  const type = b.type === 'out' ? 'out' : 'in';
  const item = String(b.item || '').trim().slice(0, 100);
  const qty = Number(b.qty);
  if (!item || !(qty >= 0)) throw Object.assign(new Error('Thiếu mã hàng hoặc số lượng'), { status: 400 });
  return { type, item, qty, partner: String(b.partner || '').slice(0, 200), note: String(b.note || '').slice(0, 500) };
}

module.exports = async (req, res) => {
  try {
    if (!process.env.APP_PASSWORD || req.headers['x-password'] !== process.env.APP_PASSWORD) {
      return res.status(401).json({ error: 'Sai mật khẩu' });
    }
    const missing = ['SHEET_ID', 'GOOGLE_CLIENT_EMAIL', 'GOOGLE_PRIVATE_KEY'].filter(k => !(process.env[k] || '').trim());
    if (missing.length) return res.status(500).json({ error: 'Vercel chưa nhận được biến: ' + missing.join(', ') + '. Kiểm tra tên biến, tick Production và Redeploy.' });
    if (!/-----BEGIN [A-Z ]*PRIVATE KEY-----/.test(process.env.GOOGLE_PRIVATE_KEY)) return res.status(500).json({ error: 'GOOGLE_PRIVATE_KEY không đúng định dạng: thiếu dòng -----BEGIN PRIVATE KEY-----' });
    const sheets = sheetsClient();
    const rows = await readAll(sheets);
    const { date, time } = vnNow();

    if (req.method === 'GET') {
      return res.status(200).json({ today: date, rows: rows.map(({ _n, ...r }) => r) });
    }

    const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});

    if (req.method === 'POST') {
      const c = clean(body);
      const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
      await sheets.spreadsheets.values.append({
        spreadsheetId: process.env.SHEET_ID, range: `${TAB}!A:H`, valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS',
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
        spreadsheetId: process.env.SHEET_ID, range: `${TAB}!A${row._n}:H${row._n}`, valueInputOption: 'RAW',
        requestBody: { values: [[row.id, row.date, row.time, c.type, c.item, c.qty, c.partner, c.note]] },
      });
      return res.status(200).json({ ok: true });
    }

    if (req.method === 'DELETE') {
      await sheets.spreadsheets.values.clear({ spreadsheetId: process.env.SHEET_ID, range: `${TAB}!A${row._n}:H${row._n}` });
      return res.status(200).json({ ok: true });
    }

    return res.status(405).json({ error: 'Method not allowed' });
  } catch (e) {
    const msg = e.message || '';
    const hint = /permission/i.test(msg)
      ? ' | Email máy chủ đang dùng: ' + (process.env.GOOGLE_CLIENT_EMAIL || '').trim() + ' | SHEET_ID bắt đầu bằng: ' + (process.env.SHEET_ID || '').trim().slice(0, 8) + '... (' + (process.env.SHEET_ID || '').trim().length + ' ký tự). Hãy chia sẻ Editor đúng email này cho đúng Sheet có ID đó.'
      : '';
    return res.status(e.status || 500).json({ error: e.status ? e.message : 'Lỗi kết nối Google Sheets: ' + msg + hint });
  }
};
