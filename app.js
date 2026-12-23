import { run as clean } from './demos/contact-cleanup/clean.js';
import { run as extract } from './demos/price-table/extract.js';
import { run as report } from './demos/monthly-report/report.js';

const $ = (id) => document.getElementById(id), root = document.documentElement;
const el = (tag, text, cls) => { const e = document.createElement(tag); e.textContent = text; if (cls) e.className = cls; return e; };
const clamp = (v) => Math.max(0, Math.min(1, v)), smooth = (v) => { v = clamp(v); return v * v * (3 - 2 * v); };

/* ---- Background: loose bits of data that fall into rows. "loop" sweeps by itself, "scroll" follows the page. ---- */
const redraws = [];
function field(cv, mode) {
  const g = cv.getContext('2d'), box = cv.parentElement, words = ['0900', '14/09', '@', 'VAN', '.com', '2026', '$24.50', 'an;', '+84', ' ; ;', '1,049', 'n/a', '??', 'lamp', '39.0', '#REF'];
  const colours = ['#6f8fd8', '#b9cdff', '#ff5a93'], CW = 86, CH = 38;
  let W = 0, H = 0, cells = [], sprites = [], raf = 0, seen = false, mx = -999, my = -999;
  function size() {
    const d = Math.min(2, devicePixelRatio || 1); W = box.clientWidth; H = box.clientHeight;
    cv.width = W * d; cv.height = H * d; g.setTransform(d, 0, 0, d, 0, 0);
    sprites = colours.map((c) => words.map((w) => { // drawn once, then stamped: much cheaper than text on every frame
      const s = document.createElement('canvas'); s.width = CW * d; s.height = 24 * d; const x = s.getContext('2d');
      x.scale(d, d); x.font = '500 15px "Red Hat Mono",Consolas,monospace'; x.fillStyle = c; x.textBaseline = 'middle'; x.fillText(w, 2, 12); return s; }));
    cells = [];
    for (let y = CH / 2; y < H + CH; y += CH) for (let x = 10; x < W; x += CW) {
      const q = Math.random();
      cells.push({ x, y, w: Math.floor(Math.random() * words.length), c: q < .1 ? 2 : q < .35 ? 1 : 0, dx: (Math.random() - .5) * 190, dy: (Math.random() - .5) * 150, r: (Math.random() - .5) * 2.4, s: Math.random() * 6.3 });
    }
  }
  function draw(ms) {
    const t = ms / 1000, p = (t % 15 + 1.2) / 15 % 1;
    let edge = W + 400, loose = 0;
    if (root.classList.contains('still')) edge = W * .62;
    else if (mode === 'loop') { if (p < .5) edge = smooth(p / .5) * (W + 400) - 100; else if (p > .74) loose = smooth((p - .74) / .24); }
    else { const b = box.getBoundingClientRect(); edge = clamp((innerHeight - b.top) / (b.height + 60)) * (W + 300) - 60; }
    g.clearRect(0, 0, W, H);
    g.strokeStyle = '#8fb4ff'; g.globalAlpha = .13 * (1 - loose); g.lineWidth = 1; g.beginPath();
    for (let y = CH; y < H; y += CH) { g.moveTo(0, y); g.lineTo(Math.max(0, Math.min(W, edge)), y); } g.stroke();
    for (const k of cells) {
      const d = Math.hypot(k.x + 20 - mx, k.y - my), o = smooth((edge - k.x) / 210) * (1 - loose) * (1 - .95 * clamp(1.15 - d / 170)), m = 1 - o;
      const x = k.x + m * (k.dx + Math.sin(t * .7 + k.s) * 20), y = k.y + m * (k.dy + Math.cos(t * .55 + k.s) * 20);
      g.globalAlpha = .5 + .3 * o; g.save(); g.translate(x + 20, y); g.rotate(m * (k.r + Math.sin(t * .4 + k.s) * .25));
      g.drawImage(sprites[k.c][k.w], -20, -12, CW, 24); g.restore();
    }
    g.globalAlpha = 1 - loose;
    if (edge > -90 && edge < W + 90) { const s = g.createLinearGradient(edge - 150, 0, edge, 0); s.addColorStop(0, '#ff5a9300'); s.addColorStop(1, '#ff5a9355'); g.fillStyle = s; g.fillRect(edge - 150, 0, 150, H); g.fillStyle = '#ff5a93'; g.fillRect(edge, 0, 2, H); }
    g.globalAlpha = 1;
  }
  const loop = (ms) => { draw(ms); raf = seen && !document.hidden && !root.classList.contains('still') ? requestAnimationFrame(loop) : 0; };
  const wake = () => { if (!raf) raf = requestAnimationFrame(loop); };
  new ResizeObserver(() => { size(); draw(performance.now()); wake(); }).observe(box);
  new IntersectionObserver(([e]) => { seen = e.isIntersecting; if (seen) wake(); }).observe(box);
  document.addEventListener('visibilitychange', wake);
  box.addEventListener('pointermove', (e) => { if (e.pointerType === 'touch') return; const b = cv.getBoundingClientRect(); mx = e.clientX - b.left; my = e.clientY - b.top; });
  box.addEventListener('pointerleave', () => { mx = my = -999; });
  document.fonts?.ready.then(() => { size(); wake(); });
  redraws.push(wake);
}
const quiet = matchMedia('(prefers-reduced-motion: reduce)');
function still(on) { root.classList.toggle('still', on); $('motion').textContent = on ? 'Play animations' : 'Stop animations'; redraws.forEach((f) => f()); }
$('motion').onclick = () => still(!root.classList.contains('still'));
field($('sky'), 'loop'); field($('sky2'), 'scroll');
still(quiet.matches); quiet.addEventListener('change', () => still(quiet.matches));

/* ---- Pointer effects ---- */
const tilt = document.querySelector('.tilt');
document.querySelector('.hero').addEventListener('pointermove', (e) => {
  if (e.pointerType === 'touch' || root.classList.contains('still')) return;
  tilt.style.setProperty('--ry', `${(e.clientX / innerWidth - .5) * 16 - 5}deg`); tilt.style.setProperty('--rx', `${(.5 - e.clientY / innerHeight) * 12}deg`);
});
for (const c of document.querySelectorAll('.card')) c.addEventListener('pointermove', (e) => { const b = c.getBoundingClientRect(); c.style.setProperty('--mx', `${e.clientX - b.left}px`); c.style.setProperty('--my', `${e.clientY - b.top}px`); });

/* ---- Demos ---- */
const repo = 'https://github.com/Nguyenduclong99/Nguyenduclong99.github.io/';
const demos = [
  { tab: 'Contact list', dir: 'contact-cleanup', code: 'clean.js', file: 'input.csv', run: clean, problem: 'A contact list with mixed phone formats, random capitals and people entered twice.', method: 'Put every phone number in one format, then use it to find and merge duplicates.', result: 'One row per person. Invalid or missing details are marked for you.' },
  { tab: 'Web page to table', dir: 'price-table', code: 'extract.js', file: 'input.html', run: extract, problem: 'Prices and stock are on a web page, but you need them in a spreadsheet.', method: 'Read each product block and convert the prices to plain numbers.', result: 'One table, ready to sort. Values the page does not give are marked.' },
  { tab: 'Monthly report', dir: 'monthly-report', code: 'report.js', file: 'input.csv', run: report, problem: 'Order lines from several people, with three ways of writing dates.', method: 'Read each date format, unify product names, then add up units and revenue.', result: 'Revenue per month and product. Lines that cannot be read are listed.' },
];
let now = demos[0], last, turn = 0;
// Counts up to the final text; whatever happens, the last frame is the exact value.
function count(b, text, mine) {
  const end = Number(text.replace(/[$,]/g, '')), start = performance.now(), cents = text.includes('.');
  const step = (ms) => {
    if (mine !== turn) return;
    const p = clamp((ms - start) / 800), v = end * (1 - (1 - p) ** 3);
    b.textContent = p < 1 ? (text[0] === '$' ? '$' : '') + v.toLocaleString('en-US', { minimumFractionDigits: cents ? 2 : 0, maximumFractionDigits: cents ? 2 : 0 }) : text;
    if (p < 1) requestAnimationFrame(step);
  };
  requestAnimationFrame(step);
}
function draw(show) {
  last = now.run($('src').value); turn++;
  const num = (c) => /^(Units|Revenue|Price)/.test(last.columns[c]) ? 'n' : '', live = show && !root.classList.contains('still');
  $('nums').replaceChildren(...last.stats.map(([n, t]) => { const d = el('div', ''), b = el('b', String(n)); d.append(b, t); if (live) count(b, String(n), turn); return d; }));
  $('cols').replaceChildren(...last.columns.map((c, i) => el('th', c, num(i))));
  $('rows').replaceChildren(...last.rows.map((r, y) => { const tr = el('tr', ''); tr.style.setProperty('--i', Math.min(y, 14)); tr.append(...r.map((v, x) => last.check[y][x] ? el('td', `${v || 'missing'} (check)`, `bad ${num(x)}`) : el('td', v, num(x)))); return tr; }));
  $('unread').hidden = !last.unread?.length;
  $('unread').textContent = last.unread?.length ? `Could not read: ${last.unread.join(' | ')}` : '';
  $('wrap').classList.remove('go'); if (live) { void $('wrap').offsetWidth; $('wrap').classList.add('go'); }
}
async function show(d) {
  now = d;
  tabs.forEach((b, i) => { b.setAttribute('aria-selected', demos[i] === d); b.tabIndex = demos[i] === d ? 0 : -1; });
  $('panel').setAttribute('aria-labelledby', `tab-${d.dir}`);
  for (const k of ['problem', 'method', 'result']) $(k).textContent = d[k];
  $('code').href = `${repo}blob/main/demos/${d.dir}/${d.code}`; $('folder').href = `${repo}tree/main/demos/${d.dir}`;
  try { d.text ??= await fetch(`demos/${d.dir}/${d.file}`).then((r) => { if (!r.ok) throw r; return r.text(); }); } catch { d.text = undefined; }
  if (now !== d) return; // another tab was chosen while loading
  $('src').value = d.text ?? ''; $('src').placeholder = d.text == null ? 'The sample did not load. Paste your own rows here.' : ''; draw(true);
}
const tabs = demos.map((d) => { const b = el('button', d.tab); b.type = 'button'; b.id = `tab-${d.dir}`; b.setAttribute('role', 'tab'); b.setAttribute('aria-controls', 'panel'); b.onclick = () => show(d); return b; });
const bar = document.querySelector('.tabs'); bar.append(...tabs);
bar.onkeydown = (e) => { const s = { ArrowRight: 1, ArrowLeft: -1 }[e.key]; if (!s) return; const i = (demos.indexOf(now) + s + demos.length) % demos.length; show(demos[i]); tabs[i].focus(); };
$('src').oninput = () => draw(false); $('reset').onclick = () => show(now);
$('save').onclick = () => {
  const cell = (v) => { const s = /^[=+\-@]/.test(v) ? `'${v}` : v; return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['\uFEFF' + [last.columns, ...last.rows].map((r) => r.map(cell).join(',')).join('\r\n')], { type: 'text/csv' }));
  a.download = `${now.dir}.csv`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
};
$('copy').onclick = async () => { try { await navigator.clipboard.writeText($('brief').textContent); $('said').textContent = 'Copied'; } catch { getSelection().selectAllChildren($('brief')); $('said').textContent = 'Selected, press Ctrl+C'; } };
show(now);
