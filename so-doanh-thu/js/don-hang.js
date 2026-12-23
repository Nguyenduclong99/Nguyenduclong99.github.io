// Orders file -> clean orders, monthly and product figures, the revenue ledger, and a list of what a person must check.
import { count, date, key, mapColumns, money, plain } from './doc.js';

export const FIELDS = {
  id: ['ma don hang', 'order id', 'ma hoa don', 'so hoa don', 'so chung tu', 'ma don', 'ma hd', 'so hieu', 'order no', 'ma dh', 'invoice'],
  date: ['ngay dat hang', 'thoi gian dat hang', 'created time', 'order date', 'ngay ban', 'ngay tao don', 'ngay tao', 'ngay ct', 'thoi gian tao', 'thoi gian', 'ngay thang', 'ngay', 'date'],
  product: ['ten san pham', 'product name', 'ten hang hoa', 'ten hang', 'ten mat hang', 'san pham', 'mat hang', 'hang hoa', 'product', 'dien giai', 'noi dung', 'mon'],
  qty: ['so luong', 'quantity', 'sl', 'qty'],
  price: ['gia uu dai', 'don gia', 'gia ban', 'unit price', 'gia', 'price'],
  orderTotal: ['tong gia tri don hang', 'tong tien don hang', 'khach can tra', 'order amount', 'khach da tra', 'tong thanh toan', 'gia tri don'],
  amount: ['thanh tien', 'tong gia ban san pham', 'sku subtotal after discount', 'doanh thu', 'tong tien hang', 'tong tien', 'so tien', 'tong cong', 'amount', 'total', 'tien'],
  status: ['trang thai don hang', 'order status', 'trang thai', 'tinh trang', 'status'],
};
const CANCEL = /\bhuy\b|hoan tien|hoan hang|tra hang|da hoan|cancel|return|refund|that bai|bom hang/;
const PENDING = /cho xac nhan|cho lay|cho giao|dang giao|chua giao|chua thanh toan|unpaid|to ship|shipped|in transit|awaiting/;
const TOTAL = /^(tong|tong cong|cong|total|grand total|cong don|tong thang.*|cong thang.*)$/;

// period: '' (everything), '2026', 'Q4/2026' or '12/2026'
export function inPeriod(d, period) {
  if (!period) return true;
  const m = String(period).trim().match(/^(?:(Q[1-4]|\d{1,2})[/-])?(20\d\d)$/i);
  if (!m) throw new Error(`Không hiểu kỳ "${period}". Viết 2026, Q4/2026 hoặc 12/2026.`);
  if (d.slice(0, 4) !== m[2]) return false;
  const mo = +d.slice(5, 7);
  return !m[1] ? true : /^q/i.test(m[1]) ? Math.ceil(mo / 3) === +m[1][1] : mo === +m[1];
}

export function readOrders(table, { period = '', limit = 0 } = {}) {
  const map = mapColumns(table.rows, FIELDS), c = map.cols || {};
  if (c.amount === undefined && c.orderTotal !== undefined) c.amount = undefined; // the order total stands in, once per order
  const lineMoney = c.amount !== undefined || (c.price !== undefined && c.qty !== undefined);
  if (c.date === undefined || !(lineMoney || c.orderTotal !== undefined)) return null;
  const useOrderTotal = !lineMoney, cell = (r, f) => (c[f] === undefined ? '' : r.cells[c[f]] ?? '');
  const good = [], bad = [], cancelled = [], outside = [], totals = [], warn = [], seen = new Map(), counted = new Set();
  let body = table.rows.slice(map.at + 1);
  if (limit) body = body.slice(0, limit);
  let lastDate = null, lastId = '';
  for (const r of body) {
    const text = r.cells.map((x) => (typeof x === 'string' ? plain(x) : '')).filter(Boolean);
    if (text.some((t) => TOTAL.test(t))) { totals.push({ n: r.n, v: money(cell(r, useOrderTotal ? 'orderTotal' : 'amount')).v }); continue; }
    if (text.filter((t) => Object.values(FIELDS).some((p) => p.includes(t))).length >= 3) continue; // the header printed again
    const notes = [], raw = { id: String(cell(r, 'id')).trim(), product: key(cell(r, 'product')) ? String(cell(r, 'product')).normalize('NFC').replace(/\s+/g, ' ').trim() : '' };
    let d = date(cell(r, 'date'));
    const blank = String(cell(r, 'date')).trim() === '';
    // In many files only the first line of an order carries the date and number.
    if (blank && lastDate && ((raw.id && raw.id === lastId) || (!raw.id && c.id !== undefined && raw.product))) { d = { v: lastDate }; if (!raw.id) { raw.id = lastId; notes.push('Mã đơn và ngày trống, lấy theo dòng trên'); } }
    if (d.note) notes.push(d.note);
    const qty = c.qty === undefined ? 1 : count(cell(r, 'qty')), price = money(cell(r, 'price')).v;
    const amountCell = cell(r, useOrderTotal ? 'orderTotal' : 'amount');
    let amount = money(amountCell).v;
    if (!useOrderTotal && amount === null && String(amountCell).trim() === '' && qty !== null && price !== null) { amount = Math.round(qty * price); if (c.amount !== undefined) notes.push('Thành tiền trống, tính bằng số lượng x đơn giá'); }
    const row = { n: r.n, id: raw.id, date: d.v, product: raw.product, qty: qty ?? 0, price, amount, status: String(cell(r, 'status')).trim() };
    const st = plain(row.status);
    if (CANCEL.test(st)) { (d.v && !inPeriod(d.v, period) ? outside : cancelled).push(row); if (d.v) { lastDate = d.v; lastId = raw.id; } continue; }
    const why = [!d.v && (blank ? 'Thiếu ngày' : `Không đọc được ngày "${String(cell(r, 'date')).trim()}"`), amount === null && (String(amountCell).trim() ? `Không đọc được tiền "${String(amountCell).trim()}"` : 'Thiếu số tiền')].filter(Boolean);
    if (why.length) { bad.push({ ...row, why: why.join('; ') }); continue; }
    lastDate = d.v; lastId = raw.id;
    if (!inPeriod(d.v, period)) { outside.push(row); continue; }
    if (useOrderTotal && raw.id) { if (counted.has(raw.id)) { row.amount = 0; } counted.add(raw.id); }
    const sig = [row.id, row.date, key(row.product), row.qty, row.price, row.amount].join('|');
    if (!useOrderTotal && seen.has(sig)) {
      if (row.id) { bad.push({ ...row, why: `Trùng hoàn toàn với dòng ${seen.get(sig)}, chỉ tính một lần` }); continue; }
      warn.push({ ...row, why: `Giống dòng ${seen.get(sig)} nhưng không có mã đơn, vẫn tính. Hỏi khách có nhập trùng không` });
    } else seen.set(sig, r.n);
    if (!useOrderTotal && c.amount !== undefined && qty !== null && price !== null && amount !== null && Math.abs(qty * price - amount) > 1 && String(amountCell).trim()) warn.push({ ...row, why: `Số lượng x đơn giá = ${(qty * price).toLocaleString('vi-VN')}, khác thành tiền. Đang tính theo thành tiền` });
    if (qty === null) warn.push({ ...row, why: `Không đọc được số lượng "${String(cell(r, 'qty')).trim()}"` });
    if (amount < 0) warn.push({ ...row, why: 'Số tiền âm, đang trừ vào doanh thu' });
    else if (amount > 0 && amount < 1000) warn.push({ ...row, why: 'Số tiền dưới 1.000đ, có thể file ghi theo nghìn đồng' });
    if (d.v > new Date(Date.now() + 864e5).toISOString().slice(0, 10)) warn.push({ ...row, why: 'Ngày ở tương lai' });
    for (const w of notes) warn.push({ ...row, why: w });
    good.push(row);
  }
  // One spelling per product: only case and spaces are merged, the commonest spelling wins.
  const names = new Map();
  for (const g of good) { const m = names.get(key(g.product)) ?? new Map(); m.set(g.product, (m.get(g.product) || 0) + 1); names.set(key(g.product), m); }
  for (const g of good) g.product = [...names.get(key(g.product))].sort((a, b) => b[1] - a[1])[0][0];
  const near = {}; for (const k of names.keys()) if (k) (near[plain(k)] ??= []).push(k);
  const ask = [];
  for (const v of Object.values(near)) if (v.length > 1) ask.push(`"${v.join('" và "')}" có phải cùng một sản phẩm không? Đang tính riêng.`);
  const pend = good.filter((g) => PENDING.test(plain(g.status)));
  if (pend.length) ask.push(`${pend.length} dòng ghi "${[...new Set(pend.map((x) => x.status))].slice(0, 3).join('", "')}": có tính vào doanh thu không? Đang tính.`);
  if (cancelled.length) ask.push(`${cancelled.length} dòng hủy hoặc hoàn, tổng ${cancelled.reduce((a, x) => a + (x.amount || 0), 0).toLocaleString('vi-VN')}đ, đang không tính. Đúng ý bạn không?`);
  if (useOrderTotal) ask.push(`File chỉ có tiền theo cả đơn (cột "${map.names.orderTotal}"), nên không chia được doanh thu theo từng sản phẩm.`);
  if (!useOrderTotal && c.id !== undefined && c.amount !== undefined) {
    const by = {}; for (const g of good) if (g.id) (by[g.id] ??= []).push(g);
    const same = Object.values(by).filter((v) => v.length > 1 && new Set(v.map((x) => x.amount)).size === 1 && new Set(v.map((x) => key(x.product))).size > 1);
    const multi = Object.values(by).filter((v) => v.length > 1).length;
    if (same.length >= 2 && same.length > multi * 0.6) ask.push(`QUAN TRỌNG: ở ${same.length}/${multi} đơn nhiều sản phẩm, cột "${map.names.amount}" lặp lại cùng một số. Có thể đó là tổng cả đơn, khi đó doanh thu đang bị cộng nhiều lần.`);
  }
  const revenue = good.reduce((a, g) => a + g.amount, 0);
  if (!limit && !period) for (const t of totals) if (t.v && t.v === revenue) t.ok = true;
  return { map, useOrderTotal, good, bad, cancelled, outside, totals, warn, ask, revenue, read: body.length, period };
}

export function summary(r) {
  const group = (f) => { const o = new Map(); for (const g of r.good) { const k = f(g), x = o.get(k) ?? { k, revenue: 0, qty: 0, ids: new Set(), lines: 0 }; x.revenue += g.amount; x.qty += g.qty; x.lines++; x.ids.add(g.id || `#${g.n}`); o.set(k, x); } return [...o.values()]; };
  const orders = new Set(r.good.map((g) => g.id || `#${g.n}`)).size;
  return { orders, qty: r.good.reduce((a, g) => a + g.qty, 0), months: group((g) => g.date.slice(0, 7)).sort((a, b) => a.k.localeCompare(b.k)), days: group((g) => g.date).sort((a, b) => a.k.localeCompare(b.k)), products: group((g) => g.product || '(không ghi tên)').sort((a, b) => b.revenue - a.revenue) };
}
