// Reads product blocks from a page's HTML and returns one table. Missing values are marked, never guessed.
export const columns = ['Product', 'Price (USD)', 'Stock'];
const entities = { amp: '&', quot: '"', lt: '<', gt: '>', '#39': "'" };
const pick = (html, name) => ((html.match(new RegExp(`class="${name}"[^>]*>([^<]*)<`)) || [])[1] || '').replace(/&(#?\w+);/g, (m, e) => entities[e] ?? m).trim();
export function run(html) {
  const rows = html.split('class="product"').slice(1).map((b) => {
    const price = pick(b, 'price').replace(/[^\d.]/g, '');
    return [pick(b, 'name'), price ? Number(price).toFixed(2) : '', pick(b, 'stock')];
  });
  const check = rows.map((r) => r.map((v) => !v));
  return { columns, rows, check, stats: [[rows.length, 'products found'], [rows.filter((r) => r[1]).length, 'with a price'], [check.flat().filter(Boolean).length, 'cells to check']] };
}
