// Turns raw order lines with mixed date and number formats into revenue per month and product.
// Dates with slashes are read as day/month/year. Lines that cannot be read are listed, never dropped silently.
export const columns = ['Month', 'Product', 'Units', 'Revenue (USD)'];
const names = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const valid = (y, m) => (m >= 1 && m <= 12 ? `${y}-${String(Number(m)).padStart(2, '0')}` : '');
function month(s) {
  let m;
  if ((m = s.match(/^(\d{4})-(\d\d?)-\d\d?$/))) return valid(m[1], m[2]);
  if ((m = s.match(/^\d\d?\/(\d\d?)\/(\d{4})$/))) return valid(m[2], m[1]);
  if ((m = s.match(/^\d\d? ([a-z]{3})[a-z]* (\d{4})$/i))) return valid(m[2], names.indexOf(m[1].toLowerCase()) + 1);
  return '';
}
export function run(text) {
  const lines = text.split(/\r?\n/).filter((l) => l.trim() && !/^\s*date\s*;/i.test(l)), sum = new Map(), unread = [];
  for (const line of lines) {
    const [date = '', product = '', qty = '', price = ''] = line.split(';').map((x) => x.trim());
    const when = month(date), units = qty ? Number(qty) : NaN, each = price ? Number(price.replace(/[$,\s]/g, '')) : NaN;
    if (!when || !product || !Number.isFinite(units) || !Number.isFinite(each)) { unread.push(line.trim()); continue; }
    const name = product[0].toUpperCase() + product.slice(1).toLowerCase(), key = `${when}|${name}`;
    const row = sum.get(key) || [when, name, 0, 0];
    row[2] += units; row[3] += units * each; sum.set(key, row);
  }
  const rows = [...sum.values()].sort((a, b) => a[0].localeCompare(b[0]) || b[3] - a[3]).map(([a, b, c, d]) => [a, b, String(c), d.toFixed(2)]);
  const total = rows.reduce((n, r) => n + Number(r[3]), 0);
  return { columns, rows, check: rows.map((r) => r.map(() => false)), unread, stats: [[lines.length, 'order lines in'], [`$${total.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`, 'total revenue'], [unread.length, unread.length === 1 ? 'line to check' : 'lines to check']] };
}
