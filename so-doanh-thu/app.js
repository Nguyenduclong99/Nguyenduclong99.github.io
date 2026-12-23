// Everything happens in the visitor's browser. The page's security policy only allows requests to this site itself.
import { readTables } from './js/doc.js';
import { readOrders, summary } from './js/don-hang.js';
import { ordersBook } from './js/xuat.js';

// Fill in a Zalo number (digits only) to show the Zalo button.
const LIEN_HE = { zalo: '', tiktok: 'https://www.tiktok.com/@funnymedia233' };

const $ = (id) => document.getElementById(id), vnd = (n) => n.toLocaleString('vi-VN');
const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids); return e; };
const bar = (share) => { const ns = 'http://www.w3.org/2000/svg', s = document.createElementNS(ns, 'svg'), r = document.createElementNS(ns, 'rect'); s.setAttribute('viewBox', '0 0 100 18'); s.setAttribute('preserveAspectRatio', 'none'); s.setAttribute('aria-hidden', 'true'); r.setAttribute('width', String(Math.max(0, share * 100))); r.setAttribute('height', '18'); s.append(r); return s; };
const say = (text) => { $('msg').textContent = text; $('msg').hidden = !text; };
let last = null;

async function show() {
  if (!last) return;
  $('result').hidden = true; say('Đang đọc file...');
  try {
    if (last.data.length > 25e6) throw new Error('File lớn hơn 25 MB. Tách theo quý rồi thử lại.');
    const tables = await readTables(last.data, last.name), period = $('period').value;
    const found = tables.map((t) => [t.sheet, readOrders(t, { period })]).filter(([, r]) => r);
    if (!found.length) throw new Error('Không tìm thấy bảng đơn hàng. File cần một dòng tiêu đề có cột ngày và cột tiền, ví dụ "Ngày bán" và "Thành tiền".');
    say(found.length > 1 ? `File có ${found.length} trang tính có đơn hàng: ${found.map(([n]) => n).join(', ')}. Đang hiện từng trang riêng, chưa cộng chung.` : '');
    $('result').replaceChildren(...found.map(([sheet, r]) => card(r, found.length > 1 ? sheet : '')));
    $('result').hidden = false;
  } catch (e) { say(e instanceof TypeError || e instanceof RangeError ? 'Không đọc được file này. Mở bằng Excel, lưu lại thành .xlsx rồi thử lần nữa.' : e.message); }
}

function card(r, sheet) {
  const s = summary(r), max = Math.max(1, ...s.months.map((m) => m.revenue)), oneYear = new Set(s.months.map((m) => m.k.slice(0, 4))).size < 2, box = el('div');
  if (sheet) box.append(el('h2', { textContent: sheet }));
  if (!r.good.length) { box.append(el('p', { textContent: `Không có đơn nào tính được trong kỳ này. ${r.outside.length} dòng nằm ngoài kỳ, ${r.bad.length} dòng thiếu ngày hoặc tiền. Thử chọn "Tất cả các ngày".` })); return box; }
  box.append(el('div', { textContent: 'Doanh thu' }), el('div', { className: 'total', textContent: `${vnd(r.revenue)}đ` }),
    el('p', { className: 'sub', textContent: `${vnd(s.orders)} ${r.map.cols.id === undefined ? 'dòng' : 'đơn'}. Đã bỏ ${r.cancelled.length} dòng hủy hoặc hoàn, ${r.bad.length} dòng thiếu hoặc trùng${r.outside.length ? `, ${r.outside.length} dòng ngoài kỳ` : ''}.` }),
    el('ul', { className: 'months' }, ...s.months.map((m) => el('li', {}, el('span', { textContent: oneYear ? `Tháng ${+m.k.slice(5)}` : `${m.k.slice(5)}/${m.k.slice(0, 4)}` }), bar(m.revenue / max), el('b', { textContent: vnd(m.revenue) })))));
  if (r.ask.length) box.append(el('h3', { textContent: 'Bạn xem lại giúp' }), el('ul', { className: 'ask' }, ...r.ask.map((q) => el('li', { textContent: q, className: q.startsWith('QUAN TRỌNG') ? 'stop' : '' }))));
  const doubt = [...r.bad, ...r.warn];
  if (doubt.length) box.append(el('h3', { textContent: `${doubt.length} dòng cần xem${doubt.length > 8 ? ', 8 dòng đầu' : ''}` }), el('div', { className: 'scroll' }, el('table', {}, el('tr', {}, ...['Dòng', 'Sản phẩm', 'Lý do'].map((x) => el('th', { textContent: x }))), ...doubt.slice(0, 8).map((d) => el('tr', {}, ...[d.n, d.product || d.id, d.why].map((x) => el('td', { textContent: String(x) })))))));
  const names = Object.entries(r.map.names).filter(([k]) => k === 'date' || k === (r.useOrderTotal ? 'orderTotal' : 'amount' in r.map.names ? 'amount' : 'price')).sort(([k]) => (k === 'date' ? -1 : 1)).map(([, v]) => `"${v}"`);
  box.append(el('p', { className: 'sub', textContent: `Trang đang lấy ngày và tiền từ cột ${names.join(' và ')}. Nếu sai cột, đổi tên tiêu đề trong file rồi thử lại.` }));
  const btn = el('button', { type: 'button', className: 'btn', textContent: 'Tải báo cáo và sổ doanh thu (.xlsx)' });
  btn.onclick = async () => {
    btn.disabled = true;
    try { const buf = await ordersBook(r, { ten: '', file: last.name, thu: 0 }).xlsx.writeBuffer(), url = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); el('a', { href: url, download: `${last.name.replace(/\.[^.]+$/, '')}-bao-cao.xlsx` }).click(); setTimeout(() => URL.revokeObjectURL(url), 60000); }
    catch { say('Không tạo được file báo cáo. Thử lại, hoặc nhắn mình.'); }
    btn.disabled = false;
  };
  box.append(btn);
  return box;
}

const take = async (f) => { if (!f) return; last = { name: f.name, data: new Uint8Array(await f.arrayBuffer()) }; show(); };
$('file').onchange = (e) => { take(e.target.files[0]); e.target.value = ''; };
for (const t of ['dragover', 'drop']) document.addEventListener(t, (e) => e.preventDefault());
$('drop').addEventListener('dragover', () => $('drop').classList.add('over'));
$('drop').addEventListener('dragleave', () => $('drop').classList.remove('over'));
$('drop').addEventListener('drop', (e) => { $('drop').classList.remove('over'); take(e.dataTransfer.files[0]); });
$('period').onchange = show;
$('sample').onclick = async () => { try { const r = await fetch('don-hang-mau.xlsx'); if (!r.ok) throw 0; last = { name: 'don-hang-mau.xlsx', data: new Uint8Array(await r.arrayBuffer()) }; show(); } catch { say('Không tải được file mẫu. Kiểm tra mạng rồi thử lại.'); } };
$('contact').append(LIEN_HE.zalo ? el('a', { className: 'btn', href: `https://zalo.me/${LIEN_HE.zalo}`, textContent: 'Nhắn Zalo' }) : el('a', { className: 'btn', href: LIEN_HE.tiktok, textContent: 'Nhắn mình trên TikTok' }));
