// Writes the workbooks the client receives. Totals are live formulas, so the client can fix a cell and see the sums change.
import Excel from './exceljs.js';
import { summary } from './don-hang.js';

const INK = 'FF1F3A34', HEAD = 'FF1F6F5C', SOFT = 'FFE8F1EE', WARN = 'FFFFF1D6', FONT = 'Arial', VND = '#,##0;[Red]-#,##0', DAY = 'dd/mm/yyyy';
const serial = (d) => new Date(d + 'T00:00:00Z');
const f = (formula, result) => ({ formula, result });
const col = (i) => String.fromCharCode(64 + i);
function sheet(wb, name, widths, { land = false, tab } = {}) {
  const ws = wb.addWorksheet(name, { properties: { tabColor: tab && { argb: tab } }, pageSetup: { paperSize: 9, orientation: land ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } } });
  ws.columns = widths.map((width) => ({ width, style: { font: { name: FONT, size: 10 }, alignment: { vertical: 'top' } } }));
  return ws;
}
const heading = (ws, text, sub) => { const r = ws.addRow([text]); r.font = { name: FONT, size: 15, bold: true, color: { argb: INK } }; r.height = 24; if (sub) { const s = ws.addRow([sub]); s.font = { name: FONT, size: 10, color: { argb: 'FF5B6B67' } }; } ws.addRow([]); };
function table(ws, heads, rows, fmt = {}, { filter = true, freeze = true } = {}) {
  const h = ws.addRow(heads);
  h.eachCell((c) => { c.font = { name: FONT, size: 10, bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEAD } }; c.alignment = { vertical: 'middle', wrapText: true, horizontal: fmt[c.col] ? 'right' : 'left' }; });
  h.height = 22;
  for (const x of rows) { const r = ws.addRow(x); r.eachCell((c) => { c.border = { bottom: { style: 'hair', color: { argb: 'FFC9D6D2' } } }; if (fmt[c.col]) { c.numFmt = fmt[c.col]; if (fmt[c.col] !== DAY) c.alignment = { horizontal: 'right', vertical: 'top' }; } else c.alignment = { wrapText: true, vertical: 'top' }; }); }
  if (filter && rows.length) ws.autoFilter = { from: { row: h.number, column: 1 }, to: { row: h.number + rows.length, column: heads.length } };
  if (freeze) ws.views = [{ state: 'frozen', ySplit: h.number, showGridLines: false }];
  return { first: h.number + 1, last: h.number + rows.length };
}
const bold = (r) => r.eachCell((c) => { c.font = { name: FONT, size: 10, bold: true }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: SOFT } }; });
const bars = (ws, ref) => ws.addConditionalFormatting({ ref, rules: [{ type: 'dataBar', priority: 1, cfvo: [{ type: 'num', value: 0 }, { type: 'max' }], color: { argb: 'FF8CC5B4' }, gradient: false }] });
const month = (k) => `T${k.slice(5, 7)}/${k.slice(0, 4)}`; // the letter keeps Excel from reading it as a date

function ledger(wb, form, r, s, ten) {
  const a = form === 'S1a', ws = sheet(wb, `Sổ ${form}-HKD`, a ? [14, 52, 20] : [18, 14, 48, 20], { tab: 'FFB8860B' }), W = a ? 3 : 4;
  const line = (t, o = {}) => { const x = ws.addRow([t]); ws.mergeCells(x.number, 1, x.number, W); x.getCell(1).font = { name: FONT, size: o.size || 10, bold: !!o.bold, italic: !!o.italic }; x.getCell(1).alignment = { horizontal: o.at || 'left', wrapText: true }; return x; };
  line(`Mẫu số ${form}-HKD`, { at: 'right', bold: true });
  line('(Kèm theo Thông tư số 152/2025/TT-BTC ngày 31 tháng 12 năm 2025 của Bộ trưởng Bộ Tài chính)', { at: 'right', italic: true, size: 8 });
  line(`HỘ, CÁ NHÂN KINH DOANH: ${ten || '......'}`, { bold: true }); line('Địa chỉ: ......'); line('Mã số thuế: ......'); ws.addRow([]);
  line('SỔ DOANH THU BÁN HÀNG HÓA, DỊCH VỤ', { at: 'center', bold: true, size: 14 });
  line('Địa điểm kinh doanh: ......', { at: 'center' }); line(`Kỳ kê khai: ${r.period || '......'}`, { at: 'center' }); line('Đơn vị tính: đồng', { at: 'right', italic: true });
  const heads = a ? ['Ngày tháng', 'Diễn giải', 'Số tiền'] : ['Chứng từ: Số hiệu', 'Chứng từ: Ngày, tháng', 'Diễn giải', 'Số tiền'];
  const box = (row) => { for (let i = 1; i <= W; i++) row.getCell(i).border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } }; };
  for (const h of [heads, a ? ['A', 'B', 1] : ['A', 'B', 'C', 1]]) { const x = ws.addRow(h); box(x); x.eachCell((c) => { c.font = { name: FONT, size: 10, bold: h === heads }; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; }); }
  const put = (v, b) => { const x = ws.addRow(v); box(x); x.getCell(W).numFmt = VND; x.getCell(a ? 1 : 2).numFmt = DAY; if (b) x.font = { name: FONT, size: 10, bold: true }; for (let i = 1; i < W; i++) x.getCell(i).alignment = { wrapText: true, vertical: 'top', horizontal: i === (a ? 1 : 2) ? 'left' : undefined }; return x; };
  if (!a) put(['', '', '1. Ngành nghề: ......', ''], true);
  const first = ws.rowCount + 1;
  if (a) for (const d of s.days) put([serial(d.k), `Doanh thu bán hàng ngày ${d.k.split('-').reverse().join('/')} (${d.ids.size} đơn)`, d.revenue]);
  else {
    const by = new Map(); for (const g of r.good) { const k = g.id ? `${g.id}|${g.date}` : `#${g.n}`, x = by.get(k) ?? { id: g.id, date: g.date, names: [], v: 0 }; x.v += g.amount; if (g.product && !x.names.includes(g.product)) x.names.push(g.product); by.set(k, x); }
    for (const x of [...by.values()].sort((p, q) => p.date.localeCompare(q.date))) put([x.id, serial(x.date), x.names.slice(0, 3).join(', ') + (x.names.length > 3 ? ` và ${x.names.length - 3} món khác` : '') || 'Bán hàng', x.v]);
  }
  const last = ws.rowCount;
  put([...Array(W - 2).fill(''), a ? 'Tổng cộng' : 'Tổng cộng (1)', f(`SUM(${col(W)}${first}:${col(W)}${last})`, r.revenue)], true);
  if (!a) for (const t of ['Thuế GTGT', 'Thuế TNCN', 'Tổng số thuế GTGT phải nộp', 'Tổng số thuế TNCN phải nộp']) put(['', '', t, ''], t.startsWith('Tổng'));
  ws.addRow([]);
  line('Ngày ... tháng ... năm ...', { at: 'right', italic: true }); line('NGƯỜI ĐẠI DIỆN HỘ KINH DOANH/ CÁ NHÂN KINH DOANH', { at: 'right', bold: true }); line('(Ký, ghi rõ họ tên, đóng dấu (nếu có))', { at: 'right', italic: true });
  ws.views = [{ showGridLines: false }];
}

export function ordersBook(r, { ten, file, thu }) {
  const wb = new Excel.Workbook(), s = summary(r), N = r.good.length;
  wb.calcProperties.fullCalcOnLoad = true;
  const top = sheet(wb, 'Tổng quan', [34, 24, 70], { tab: HEAD });
  const data = 'Dữ liệu sạch', H = 4, L = H + N, R = (c) => `'${data}'!$${c}$${H + 1}:$${c}$${Math.max(L, H + 1)}`;
  heading(top, `Báo cáo bán hàng${ten ? ` - ${ten}` : ''}${thu ? ` (làm thử ${r.read} dòng đầu)` : ''}`, `Từ file: ${file}${r.period ? ` | Kỳ: ${r.period}` : ''}${N ? ` | Từ ${s.days[0].k.split('-').reverse().join('/')} đến ${s.days.at(-1).k.split('-').reverse().join('/')}` : ''}`);
  const best = [...s.months].sort((a, b) => b.revenue - a.revenue)[0];
  const kv = (k, v, note = '', nf) => { const x = top.addRow([k, v, note]); x.getCell(1).font = { name: FONT, size: 11, color: { argb: 'FF5B6B67' } }; x.getCell(2).font = { name: FONT, size: 13, bold: true, color: { argb: INK } }; x.getCell(2).alignment = { horizontal: 'right' }; x.getCell(3).alignment = { wrapText: true, indent: 1 }; if (nf) x.getCell(2).numFmt = nf; x.height = 21; };
  kv('Doanh thu', f(`SUM(${R('F')})`, r.revenue), 'đồng, đã trừ đơn hủy và hoàn', VND);
  kv('Số đơn', s.orders, r.map.cols.id === undefined ? 'File không có mã đơn, mỗi dòng tính là một đơn' : '', '#,##0');
  if (!r.useOrderTotal) kv('Số lượng bán', f(`SUM(${R('D')})`, s.qty), '', '#,##0.##');
  kv('Trung bình một đơn', f(`IFERROR(B4/B5,0)`, s.orders ? r.revenue / s.orders : 0), 'đồng', VND);
  if (best) kv('Tháng cao nhất', month(best.k), `${best.revenue.toLocaleString('vi-VN')}đ`);
  if (!r.useOrderTotal && s.products[0]) kv('Bán được nhiều tiền nhất', s.products[0].k, `${s.products[0].revenue.toLocaleString('vi-VN')}đ`);
  const h2 = (t) => { top.addRow([]); const x = top.addRow([t]); x.font = { name: FONT, size: 12, bold: true, color: { argb: INK } }; };
  h2('Đối chiếu số dòng');
  const reprint = r.read - N - r.cancelled.length - r.bad.length - r.outside.length - r.totals.length;
  for (const [k, v, n] of [['Dòng đã đọc', r.read, ''], ['Tính vào doanh thu', N, ''], ['Hủy hoặc hoàn', r.cancelled.length, 'Không tính'], ['Không tính vì thiếu hoặc trùng', r.bad.length, 'Xem trang "Cần xem lại"'], ['Ngoài kỳ báo cáo', r.outside.length, ''], ['Dòng tổng, tiêu đề lặp có sẵn trong file', r.totals.length + reprint, r.totals.filter((t) => t.v).map((t) => `Dòng ${t.n}: ${t.v.toLocaleString('vi-VN')}${t.ok ? ' (khớp)' : ''}`).slice(0, 4).join('; ')]]) { const x = top.addRow([k, v, n]); x.getCell(2).numFmt = '#,##0'; x.getCell(2).alignment = { horizontal: 'right' }; x.getCell(3).alignment = { wrapText: true, indent: 1 }; }
  if (r.ask.length) { h2('Cần bạn xác nhận'); for (const q of r.ask) { const x = top.addRow([q]); top.mergeCells(x.number, 1, x.number, 3); x.getCell(1).alignment = { wrapText: true, vertical: 'top' }; x.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: WARN } }; x.height = 15 * Math.ceil(q.length / 105) + 4; } }
  h2('Cột đã dùng trong file gốc');
  const VN = { id: 'Mã đơn', date: 'Ngày', product: 'Sản phẩm', qty: 'Số lượng', price: 'Đơn giá', orderTotal: 'Tiền cả đơn', amount: 'Thành tiền', status: 'Trạng thái' };
  for (const [k, v] of Object.entries(r.map.names)) if (k !== 'orderTotal' || r.useOrderTotal) top.addRow([VN[k], v]);
  top.addRow([]); const foot = top.addRow(['Báo cáo chỉ sắp xếp số liệu từ file bạn gửi, không phải tư vấn thuế. Kiểm tra lại trước khi dùng để kê khai.']); top.mergeCells(foot.number, 1, foot.number, 3); foot.getCell(1).font = { name: FONT, size: 9, italic: true, color: { argb: 'FF5B6B67' } };
  top.views = [{ showGridLines: false }];

  const mo = sheet(wb, 'Theo tháng', [14, 12, 14, 20, 12], { tab: HEAD });
  heading(mo, 'Doanh thu theo tháng', 'Đơn vị: đồng');
  const a = table(mo, ['Tháng', 'Số đơn', 'Số lượng', 'Doanh thu', 'Tỷ trọng'], s.months.map((m, i) => { const n = 5 + i; return [month(m.k), m.ids.size, f(`SUMIFS(${R('D')},${R('H')},A${n})`, m.qty), f(`SUMIFS(${R('F')},${R('H')},A${n})`, m.revenue), f(`IFERROR(D${n}/SUM(D$5:D$${4 + s.months.length}),0)`, r.revenue ? m.revenue / r.revenue : 0)]; }), { 2: '#,##0', 3: '#,##0.##', 4: VND, 5: '0.0%' }, { filter: false });
  if (s.months.length) { bars(mo, `D${a.first}:D${a.last}`); const t = mo.addRow(['Tổng', f(`SUM(B${a.first}:B${a.last})`, s.months.reduce((x, m) => x + m.ids.size, 0)), f(`SUM(C${a.first}:C${a.last})`, s.qty), f(`SUM(D${a.first}:D${a.last})`, r.revenue)]); bold(t); t.getCell(4).numFmt = VND; t.getCell(3).numFmt = '#,##0.##'; }

  if (!r.useOrderTotal && r.map.cols.product !== undefined) {
    const pr = sheet(wb, 'Theo sản phẩm', [44, 14, 20, 12], { tab: HEAD });
    heading(pr, 'Sản phẩm, xếp theo doanh thu', 'Đơn vị: đồng');
    const b = table(pr, ['Sản phẩm', 'Số lượng', 'Doanh thu', 'Tỷ trọng'], s.products.map((m) => [m.k, m.qty, m.revenue, r.revenue ? m.revenue / r.revenue : 0]), { 2: '#,##0.##', 3: VND, 4: '0.0%' });
    if (s.products.length) bars(pr, `C${b.first}:C${b.last}`);
  }
  if (N) { ledger(wb, 'S1a', r, s, ten); ledger(wb, 'S2a', r, s, ten); }

  const ds = sheet(wb, data, [18, 13, 40, 11, 15, 17, 18, 11, 10], { land: true });
  heading(ds, 'Các dòng đã tính vào doanh thu', 'Cột cuối là số dòng trong file gốc');
  table(ds, ['Mã đơn', 'Ngày', 'Sản phẩm', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Trạng thái', 'Tháng', 'Dòng gốc'], r.good.map((g) => [g.id, serial(g.date), g.product, g.qty, g.price ?? '', g.amount, g.status, month(g.date), g.n]), { 2: DAY, 4: '#,##0.##', 5: VND, 6: VND, 9: '0' });

  const rv = sheet(wb, 'Cần xem lại', [10, 16, 13, 34, 17, 13, 60], { land: true, tab: 'FFD98200' });
  heading(rv, 'Dòng cần xem lại', 'Số dòng là số dòng trong file gốc');
  const row = (st) => (g) => [g.n, g.id, g.date ? serial(g.date) : '', g.product, g.amount ?? '', st, g.why || g.status];
  table(rv, ['Dòng', 'Mã đơn', 'Ngày', 'Sản phẩm', 'Số tiền', 'Đang tính?', 'Lý do'], [...r.bad.map(row('Không')), ...r.warn.map(row('Có')), ...r.cancelled.map(row('Không'))], { 1: '0', 3: DAY, 5: VND });
  return wb;
}

export function contactsBook(r, { ten, file, thu }) {
  const wb = new Excel.Workbook();
  const top = sheet(wb, 'Khách hàng', [6, 28, 16, 18, 30, 44, 24, 14], { land: true, tab: HEAD });
  heading(top, `Danh sách khách hàng${ten ? ` - ${ten}` : ''}${thu ? ` (làm thử ${r.read} dòng đầu)` : ''}`, `Từ file: ${file} | Đọc ${r.read} dòng, còn ${r.rows.length} khách, gộp ${r.merges.length} dòng trùng, ${r.review.length} dòng cần xem lại`);
  const t = table(top, ['STT', 'Họ tên', 'Điện thoại', 'Số khác', 'Email', 'Địa chỉ', 'Ghi chú', 'Dòng gốc'], r.rows.map((x, i) => [i + 1, x.name, x.phone, x.phone2, x.email, x.address, x.note, x.from.join(', ')]));
  const flagged = new Set(r.review.map((x) => x.n));
  r.rows.forEach((x, i) => { if (x.from.some((n) => flagged.has(n))) top.getRow(t.first + i).getCell(3).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: WARN } }; });
  const rv = sheet(wb, 'Cần xem lại', [10, 28, 24, 70], { tab: 'FFD98200' });
  heading(rv, 'Dòng cần xem lại', 'Số dòng là số dòng trong file gốc');
  table(rv, ['Dòng', 'Họ tên', 'Điện thoại trong file', 'Lý do'], r.review.map((x) => [x.n, x.name, x.phone, x.why]), { 1: '0' });
  const mg = sheet(wb, 'Dòng đã gộp', [10, 28, 18, 16]);
  heading(mg, 'Dòng trùng đã gộp');
  table(mg, ['Dòng', 'Họ tên', 'Điện thoại', 'Gộp vào dòng'], r.merges.map((x) => [x.n, x.name, x.phone, x.into]), { 1: '0', 4: '0' });
  return wb;
}
