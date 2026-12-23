// Reads a client's .xlsx/.csv file and the many ways Vietnamese shops write dates, money and phone numbers.
// Nothing here touches the network or the disk, so the same code runs on this computer and inside the free web page.
import Excel from './exceljs.js';

export const key = (s) => String(s ?? '').normalize('NFC').toLowerCase().replace(/\s+/g, ' ').trim();
export const plain = (s) => key(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/[_:*.\-/()]+/g, ' ').replace(/\s+/g, ' ').trim();

function csv(text) {
  const first = text.split(/\r?\n/).slice(0, 5).join('\n');
  const sep = [';', '\t', ','].map((c) => [first.split(c).length, c]).sort((a, b) => b[0] - a[0])[0][1];
  const rows = [[]]; let cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
    else if (c === '"' && cell === '') q = true;
    else if (c === sep) { rows.at(-1).push(cell); cell = ''; }
    else if (c === '\n') { rows.at(-1).push(cell.replace(/\r$/, '')); cell = ''; rows.push([]); }
    else cell += c;
  }
  rows.at(-1).push(cell);
  return rows;
}
const value = (v) => {
  if (v == null) return '';
  if (v instanceof Date) return v;
  if (typeof v !== 'object') return v;
  if (v.richText) return v.richText.map((x) => x.text).join('');
  if ('result' in v || 'formula' in v || 'sharedFormula' in v) return value(v.result);
  if (v.text !== undefined) return value(v.text);
  return ''; // an error cell such as #REF!
};
// Returns [{ sheet, rows: [{ n, cells }] }], n being the row number the client sees in Excel.
// data: Uint8Array, name: the file name.
export async function readTables(data, name) {
  const ext = (name.match(/\.[^.\\/]+$/) || [''])[0].toLowerCase();
  if (ext === '.xls') throw new Error('File .xls đời cũ: mở bằng Excel, chọn Lưu thành > .xlsx rồi thả lại.');
  if (ext === '.csv' || ext === '.txt' || ext === '.tsv') {
    const text = new TextDecoder(data[0] === 0xff && data[1] === 0xfe ? 'utf-16le' : 'utf-8').decode(data);
    if ((text.match(/\ufffd/g) || []).length > 3) throw new Error('File CSV không phải UTF-8, chữ Việt sẽ bị lỗi. Mở bằng Excel, lưu thành .xlsx rồi thả lại.');
    return [{ sheet: name, rows: csv(text.replace(/^\ufeff/, '')).map((cells, i) => ({ n: i + 1, cells })).filter((r) => r.cells.some((c) => String(c).trim())) }];
  }
  if (ext !== '.xlsx' && ext !== '.xlsm') throw new Error(`Chưa đọc được loại file ${ext || '(không đuôi)'}. Dùng .xlsx hoặc .csv.`);
  const wb = new Excel.Workbook();
  await wb.xlsx.load(data);
  return wb.worksheets.map((ws) => {
    const rows = [];
    ws.eachRow((r, n) => { const cells = []; for (let c = 1; c <= ws.columnCount; c++) cells.push(r.getCell(c).isMerged && r.getCell(c).master !== r.getCell(c) ? '' : value(r.getCell(c).value)); if (cells.some((c) => String(c).trim())) rows.push({ n, cells }); });
    return { sheet: ws.name, hidden: ws.state !== 'visible', rows };
  }).filter((t) => t.rows.length > 1);
}

// Picks the header row and which column holds which field. Patterns are listed from most to least specific.
export function mapColumns(rows, fields) {
  let best = { hits: 0 };
  for (const [i, r] of rows.slice(0, 20).entries()) {
    const heads = r.cells.map((c) => (typeof c === 'string' ? plain(c) : '')), used = new Set(), cols = {};
    const claims = [];
    for (const [f, pats] of Object.entries(fields)) for (const [rank, p] of pats.entries()) heads.forEach((h, c) => { if (h && h.length < 60 && (h === p || h.startsWith(p + ' ') || (p.length > 4 && ` ${h} `.includes(` ${p} `)))) claims.push([rank + (h === p ? 0 : h.startsWith(p) ? 0.3 : 0.6), f, c]); });
    for (const [, f, c] of claims.sort((a, b) => a[0] - b[0])) if (!(f in cols) && !used.has(c)) { cols[f] = c; used.add(c); }
    const hits = Object.keys(cols).length;
    if (hits > best.hits) best = { hits, at: i, cols, names: Object.fromEntries(Object.entries(cols).map(([f, c]) => [f, String(r.cells[c]).trim()])) };
  }
  return best;
}

const iso = (y, m, d) => { const t = new Date(Date.UTC(y, m - 1, d)); return y > 1999 && y < 2100 && t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? t.toISOString().slice(0, 10) : ''; };
// { v: 'yyyy-mm-dd' | '', note }. Vietnamese order is day first.
export function date(x) {
  if (x instanceof Date) return { v: iso(x.getUTCFullYear(), x.getUTCMonth() + 1, x.getUTCDate()) };
  if (typeof x === 'number' || /^\d{5}(\.\d+)?$/.test(String(x).trim())) { const n = Number(x); return n > 36526 && n < 73050 ? { v: new Date(Math.round((Math.floor(n) - 25569) * 864e5)).toISOString().slice(0, 10) } : { v: '' }; }
  const s = String(x ?? '').replace(/\d{1,2}:\d{2}(:\d{2})?(\.\d+)?(\s*[ap]m)?/gi, ' ').trim();
  let m = s.match(/(?:^|\D)(20\d\d)[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)/);
  if (m) return { v: iso(+m[1], +m[2], +m[3]) };
  m = s.match(/(?:^|\D)(\d{1,2})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(20\d\d|\d\d)(?!\d)/) || s.match(/(\d{1,2})\s*tháng\s*(\d{1,2})[^\d]+(20\d\d)/i);
  if (!m) return { v: '' };
  const y = +m[3] < 100 ? 2000 + +m[3] : +m[3];
  if (+m[2] > 12 && +m[1] <= 12) return { v: iso(y, +m[1], +m[2]), note: 'Ngày ghi kiểu tháng/ngày, đã đổi lại' };
  return { v: iso(y, +m[2], +m[1]) };
}

// { v: number | null, note }. Understands 1.250.000đ, 1,250,000, 450k, 1tr2, 1,5 triệu, (50.000).
export function money(x) {
  if (typeof x === 'number') return { v: Number.isFinite(x) ? Math.round(x) : null };
  let s = plain(String(x ?? '').replace(/[.,](?=\d)/g, (c) => c === '.' ? '§' : '¤')).replace(/\b(vnd|dong)\b|(?<=\d)\s*d\b|₫/g, '').trim();
  if (!s) return { v: null };
  const raw = String(x), neg = /^\s*[-−(]/.test(raw);
  s = s.replace(/^[-−]\s*/, '').trim();
  let m = s.match(/^(\d+)\s*(?:tr|trieu|m)\s*(\d{1,3})?\s*(?:k|nghin|ngan)?$/);
  if (m) { const tail = m[2] ? +m[2] * 10 ** (6 - m[2].length) : 0; return { v: (neg ? -1 : 1) * (+m[1] * 1e6 + tail) }; }
  m = s.match(/^(\d+)[§¤](\d{1,2})\s*(k|nghin|ngan|tr|trieu|m)$/);
  if (m) return { v: (neg ? -1 : 1) * Math.round(Number(`${m[1]}.${m[2]}`) * (/^(k|n)/.test(m[3]) ? 1e3 : 1e6)) };
  m = s.match(/^(\d+)\s*(k|nghin|ngan)$/);
  if (m) return { v: (neg ? -1 : 1) * +m[1] * 1e3 };
  m = s.match(/^(\d{1,3}(?:([§¤ ])\d{3})(?:\2\d{3})*)(?:[§¤]\d{1,2})?$/);
  if (m) return { v: (neg ? -1 : 1) * Number(m[1].replace(/\D/g, '')) };
  m = s.match(/^(\d+)(?:[§¤]0{1,2})?$/);
  if (m) return { v: (neg ? -1 : 1) * +m[1] };
  return { v: null };
}
export const count = (x) => { if (typeof x === 'number') return x; const m = String(x ?? '').trim().match(/^(\d+(?:[.,]\d+)?)(?:\s*\p{L}+)?$/u); return m ? Number(m[1].replace(',', '.')) : null; };

// Prefixes of the old 11-digit mobile numbers, all replaced in 2018.
const OLD = { 162: '32', 163: '33', 164: '34', 165: '35', 166: '36', 167: '37', 168: '38', 169: '39', 120: '70', 121: '79', 122: '77', 126: '76', 128: '78', 123: '83', 124: '84', 125: '85', 127: '81', 129: '82', 186: '56', 188: '58', 199: '59' };
export function phone(x) {
  let d = String(x ?? '').replace(/\D/g, ''), note = '';
  if (!d) return { v: '' };
  if (/^(00)?84\d{9,10}$/.test(d)) d = '0' + d.replace(/^(00)?84/, '');
  if (/^[35789]\d{8}$/.test(d)) { d = '0' + d; note = 'Đã thêm số 0 bị mất ở đầu'; }
  if (/^1\d{9}$/.test(d) && OLD[d.slice(0, 3)]) d = '0' + d;
  if (/^01\d{9}$/.test(d) && OLD[d.slice(1, 4)]) { d = '0' + OLD[d.slice(1, 4)] + d.slice(4); note = 'Đã đổi đầu số 11 số sang 10 số'; }
  return /^0[35789]\d{8}$/.test(d) || /^02\d{9}$/.test(d) ? { v: d, note } : { v: '', note: 'Số điện thoại không đúng' };
}
