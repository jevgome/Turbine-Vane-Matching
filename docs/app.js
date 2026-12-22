'use strict';
const $ = id => document.getElementById(id);
const STORE = 'vane-matching-list', MAX = 200, SEARCH_MS = 2000;
// Made-up classes for the demo.
const EXAMPLE = [[5, 3], [7, 6], [2, 5], [4, 8], [6, 4], [3, 2], [8, 5], [5, 7], [1, 6], [6, 3], [4, 4], [9, 5],
  [5, 1], [3, 7], [7, 4], [5, 6], [2, 9], [6, 5], [4, 3], [8, 6], [5, 5], [3, 4], [6, 8], [4, 5]]
  .map(([cc, cv], i) => ({ id: `V${i + 1}`, cc, cv }));
let result = null, selected = 0, clockwise = true, busy = false;

const fmt = x => String(+x.toFixed(3));
const signed = x => (Math.abs(x) < 5e-4 ? 'average' : `${fmt(Math.abs(x))} ${x > 0 ? 'above' : 'below'} average`);
function el(tag, text, cls) {
  const e = document.createElement(tag);
  if (text !== undefined) e.textContent = text;
  if (cls) e.className = cls;
  return e;
}

// ---- Vane list ----
const rowEls = () => [...$('rows').children];
const fields = li => [...li.querySelectorAll('input')];

function addRow(v = {}) {
  const li = el('li');
  let id = v.id;
  if (id === undefined) {
    const used = new Set(rowEls().map(r => fields(r)[0].value.trim()));
    let k = rowEls().length + 1;
    while (used.has(`V${k}`)) k++;
    id = `V${k}`;
  }
  [[id, 'Vane id', 'text'], [v.cc ?? '', 'CC class', 'decimal'], [v.cv ?? '', 'CV class', 'decimal']]
    .forEach(([value, label, mode]) => {
      const input = el('input');
      input.value = value;
      input.inputMode = mode;
      input.autocomplete = 'off';
      input.maxLength = 20;
      input.enterKeyHint = 'next';
      input.setAttribute('aria-label', label);
      li.append(input);
    });
  const del = el('button', '×');
  del.type = 'button';
  del.setAttribute('aria-label', 'Remove vane');
  li.append(del);
  $('rows').append(li);
  return li;
}

function changed() {
  $('count').textContent = `${rowEls().length} total`;
  $('error').textContent = '';
  if (result) $('stale').hidden = false;
  try {
    localStorage.setItem(STORE, JSON.stringify(rowEls().map(r => {
      const [id, cc, cv] = fields(r).map(f => f.value);
      return { id, cc, cv };
    })));
  } catch { /* private browsing: the list just isn't remembered */ }
}

function setRows(list) {
  $('rows').replaceChildren();
  list.forEach(addRow);
  changed();
}

function hideResult() { result = null; $('result').hidden = true; $('stale').hidden = true; }

function readRows() {
  const seen = new Set(), vanes = [];
  let problem = null;
  const fail = (input, msg) => { input.classList.add('bad'); problem ??= { input, msg }; };
  rowEls().forEach((li, k) => {
    const inputs = fields(li);
    inputs.forEach(i => i.classList.remove('bad'));
    const [id, cc, cv] = inputs.map(i => i.value.trim());
    if (!cc && !cv) return;                  // untouched row
    if (!id) fail(inputs[0], `Row ${k + 1} needs a vane id.`);
    else if (seen.has(id)) fail(inputs[0], `Vane id ${id} is used twice.`);
    seen.add(id);
    const nums = [cc, cv].map((s, j) => {
      const x = s ? Number(s.replace(',', '.')) : NaN;
      if (!Number.isFinite(x)) fail(inputs[j + 1], `${id || `Row ${k + 1}`} needs a number for ${j ? 'CV' : 'CC'}.`);
      return x;
    });
    vanes.push({ id, cc: nums[0], cv: nums[1] });
  });
  if (!problem && vanes.length < 2) problem = { msg: 'Enter at least 2 vanes.' };
  if (!problem && vanes.length > MAX) problem = { msg: `This demo handles up to ${MAX} vanes.` };
  if (problem) {
    $('error').textContent = problem.msg;
    problem.input?.focus();
    return null;
  }
  return vanes;
}

$('rows').addEventListener('input', e => { e.target.classList.remove('bad'); changed(); });
$('rows').addEventListener('click', e => {
  if (e.target.tagName === 'BUTTON') { e.target.parentElement.remove(); changed(); }
});
$('rows').addEventListener('keydown', e => {   // Enter moves on, adding a row at the end
  if (e.key !== 'Enter' || e.target.tagName !== 'INPUT') return;
  e.preventDefault();
  const all = [...$('rows').querySelectorAll('input')], at = all.indexOf(e.target);
  if (all[at + 1]) all[at + 1].focus();
  else { fields(addRow())[1].focus(); changed(); }
});
$('add').onclick = () => { fields(addRow())[1].focus(); changed(); };
$('example').onclick = () => { hideResult(); setRows(EXAMPLE); };
$('clear').onclick = () => { hideResult(); setRows([{}, {}, {}, {}]); };
$('paste-toggle').onclick = () => {
  const open = $('paste-box').hidden;
  $('paste-box').hidden = !open;
  $('paste-toggle').setAttribute('aria-expanded', open);
  if (open) $('paste-text').focus();
};
$('paste-apply').onclick = () => {
  try {
    const list = VaneMatcher.parseList($('paste-text').value);
    if (list.length > MAX) throw new Error(`This demo handles up to ${MAX} vanes.`);
    hideResult();
    setRows(list);
    $('paste-text').value = '';
    $('paste-toggle').click();
  } catch (err) { $('error').textContent = err.message; }
};

// ---- Matching ----
function solve(cc, cv) {
  const local = () => VaneMatcher.match(cc, cv, SEARCH_MS);
  return new Promise((resolve, reject) => {
    const fallback = () => setTimeout(() => { try { resolve(local()); } catch (e) { reject(e); } }, 50);
    let worker;
    try { worker = new Worker('matcher.js'); } catch { fallback(); return; }
    worker.onmessage = e => { worker.terminate(); resolve(e.data); };
    worker.onerror = () => { worker.terminate(); fallback(); };
    worker.postMessage({ cc, cv, ms: SEARCH_MS });
  });
}

$('go').onclick = async () => {
  if (busy) return;
  $('error').textContent = '';
  const vanes = readRows();
  if (!vanes) return;
  busy = true;
  $('go').disabled = true;
  $('go').textContent = 'Matching…';
  document.activeElement?.blur();
  $('stale').hidden = true;      // edits made while matching show it again
  const previous = result;
  try {
    result = previous || {};
    const r = await solve(vanes.map(v => v.cc), vanes.map(v => v.cv));
    result = { ...r, slots: r.order.map(i => vanes[i]) };
    selected = 0;
    render();
    $('result').hidden = false;
    $('result').scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth' });
    $('result-title').focus({ preventScroll: true });
  } catch (err) {
    result = previous;
    $('error').textContent = `Matching failed: ${err.message}`;
  }
  busy = false;
  $('go').disabled = false;
  $('go').textContent = 'Match vanes';
};

// ---- Ring ----
function svg(tag, attrs) {
  const e = document.createElementNS('http://www.w3.org/2000/svg', tag);
  for (const k in attrs) e.setAttribute(k, attrs[k]);
  return e;
}

function drawRing() {
  const { slots, gaps, mean } = result, n = slots.length, dir = clockwise ? 1 : -1;
  const step = 360 / n, pitch = r => 2 * Math.PI * r / n;
  const most = Math.max(...gaps.map(g => Math.abs(g - mean)));
  const w = Math.min(16, pitch(150) * 0.75), font = Math.min(14, pitch(172) * 0.8);
  const ring = $('ring');
  ring.replaceChildren(svg('circle', { cx: 200, cy: 200, r: 119, class: 'base' }));
  slots.forEach((s, k) => {
    const angle = dir * k * step;
    const g = svg('g', { transform: `rotate(${angle} 200 200)` });
    // Crescent seen end-on. The hollow (CC) side faces the next slot.
    g.append(svg('path', { class: 'vane', d: `M200 36 Q${200 - dir * w * 1.3} 50 200 64 Q${200 - dir * w * 0.2} 50 200 36Z` }));
    // Keep labels upright at the bottom; turn them sideways when space is tight.
    const label = s.id.length > 6 ? '…' + s.id.slice(-5) : s.id;
    const tight = label.length * font * 0.6 > pitch(180);
    const a = ((angle % 360) + 360) % 360;
    const turn = tight ? (a < 180 ? -90 : 90) : (a > 90 && a < 270 ? 180 : 0);
    const size = tight ? Math.min(font, 34 / (label.length * 0.62)) : font;
    const text = svg('text', { x: 200, y: 17, 'font-size': size.toFixed(1), transform: `rotate(${turn} 200 17)` });
    text.textContent = label;
    g.append(text);
    g.dataset.slot = k;
    ring.append(g);

    const dev = gaps[k] - mean, even = Math.abs(dev) < 1e-9 * Math.max(1, Math.abs(mean));
    const len = even ? 0 : Math.max(2, 13 * Math.abs(dev) / most);
    ring.append(svg('line', {
      x1: 200, x2: 200, y1: 81, y2: even ? 81.01 : 81 - Math.sign(dev) * len,
      class: even ? 'even' : dev > 0 ? 'hi' : 'lo', 'stroke-width': Math.min(6, pitch(105) * 0.6).toFixed(1),
      'stroke-linecap': 'round', transform: `rotate(${dir * (k + 0.5) * step} 200 200)`,
    }));
  });
  $('flip').textContent = clockwise ? '↻ Clockwise' : '↺ Counterclockwise';
}

function select(k) {
  const { slots, gaps, mean } = result, n = slots.length;
  selected = (k + n) % n;
  const s = slots[selected];
  $('ring').querySelectorAll('g').forEach(g => g.classList.toggle('on', +g.dataset.slot === selected));
  [...$('list').children].forEach((tr, i) => tr.classList.toggle('on', i === selected));
  $('centre').replaceChildren(
    el('span', `Slot ${selected + 1} of ${n}`), el('strong', s.id), el('span', `CC ${fmt(s.cc)} · CV ${fmt(s.cv)}`),
    el('span', `Gap to next: ${fmt(gaps[selected])}`), el('span', signed(gaps[selected] - mean)));
}

function render() {
  const { slots, gaps, mean, std, spread, before, limit, proven } = result;
  drawRing();
  $('list').replaceChildren(...slots.map((s, k) => {
    const tr = el('tr');
    tr.append(...[k + 1, s.id, fmt(s.cc), fmt(s.cv), fmt(gaps[k])].map(x => el('td', x)));
    tr.onclick = () => select(k);
    return tr;
  }));
  $('stats').replaceChildren(...[
    ['Smallest to largest', `${fmt(Math.min(...gaps))} – ${fmt(Math.max(...gaps))}`, `range ${fmt(spread)}, was ${fmt(before.spread)}`],
    ['Standard deviation', fmt(std), `was ${fmt(before.std)} as entered`],
  ].map(([name, value, sub]) => {
    const div = el('div'), dd = el('dd', value);
    dd.append(el('small', sub));
    div.append(el('dt', name), dd);
    return div;
  }));
  $('verdict').textContent = proven
    ? 'Proven best: no order of these vanes has a lower standard deviation.'
    : `Best order found. No order can get below a standard deviation of ${limit.std.toPrecision(4)}; this one is ${std.toPrecision(4)}.`;
  select(selected);
}

function slotAt(e) {
  const box = $('ring').getBoundingClientRect();
  const x = e.clientX - box.left - box.width / 2, y = e.clientY - box.top - box.height / 2;
  if (Math.hypot(x, y) < box.width * 0.22) return null;
  const turn = Math.atan2(x, -y) / (2 * Math.PI) * (clockwise ? 1 : -1);
  return Math.round(turn * result.slots.length);
}
const pick = e => { const k = slotAt(e); if (k !== null) select(k + result.slots.length); };
$('ring').onclick = pick;
$('ring').onpointermove = e => { if (e.pointerType === 'mouse') pick(e); };
$('prev').onclick = () => select(selected - 1);
$('next').onclick = () => select(selected + 1);
$('flip').onclick = () => { clockwise = !clockwise; drawRing(); select(selected); };
$('copy').onclick = async () => {
  const rows = result.slots.map((s, k) => [k + 1, s.id, s.cc, s.cv, fmt(result.gaps[k])].join('\t'));
  try {
    await navigator.clipboard.writeText(['Slot\tVane\tCC\tCV\tGap to next', ...rows].join('\n'));
    $('copy').textContent = 'Copied';
  } catch { $('copy').textContent = 'Copy failed'; }
  setTimeout(() => { $('copy').textContent = 'Copy'; }, 1500);
};

// ---- Start with the saved list, or the example on a first visit ----
let saved = null;
try { saved = JSON.parse(localStorage.getItem(STORE)); } catch { /* ignore */ }
setRows(Array.isArray(saved) && saved.length ? saved : EXAMPLE);
