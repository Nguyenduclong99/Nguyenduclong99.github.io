// Runs every demo on its input file and writes output.csv next to it: node demos/run.js
import fs from 'node:fs';
import path from 'node:path';
const here = import.meta.dirname;
// Text that a spreadsheet would run as a formula gets a leading apostrophe.
const cell = (v) => { const s = /^[=+\-@]/.test(v) ? `'${v}` : v; return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
for (const [dir, code, input] of [['contact-cleanup', 'clean.js', 'input.csv'], ['price-table', 'extract.js', 'input.html'], ['monthly-report', 'report.js', 'input.csv']]) {
  const { run } = await import(`./${dir}/${code}`), r = run(fs.readFileSync(path.join(here, dir, input), 'utf8'));
  // The byte order mark makes Excel read accents correctly.
  fs.writeFileSync(path.join(here, dir, 'output.csv'), '\uFEFF' + [r.columns, ...r.rows].map((x) => x.map(cell).join(',')).join('\r\n') + '\r\n');
  console.log(`${dir}: ${r.stats.map((s) => s.join(' ')).join(', ')}`);
  for (const l of r.unread || []) console.log(`  check: ${l}`);
}
