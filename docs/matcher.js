// Orders turbine vanes around a ring so the flow areas are as equal as possible.
// Same method as vane_match.py: gap[k] = cc of slot k + cv of slot k+1 (wrapping).
// Runs in the page, as a Web Worker, or in Node (tests).
(function (root) {
  'use strict';

  function stats(gaps) {
    const mean = gaps.reduce((s, x) => s + x, 0) / gaps.length;
    const std = Math.sqrt(gaps.reduce((s, x) => s + (x - mean) ** 2, 0) / gaps.length);
    return { mean, std, spread: Math.max(...gaps) - Math.min(...gaps) };
  }

  const gapsOf = (order, cc, cv) =>
    order.map((v, k) => cc[v] + cv[order[(k + 1) % order.length]]);

  function random(seed) {   // mulberry32
    return () => {
      seed = (seed + 0x6D2B79F5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }

  // Join the loops of succ into one ring using the cheapest successor swaps.
  function mergeLoops(c, v, succ) {
    const n = c.length;
    for (;;) {
      const label = new Array(n).fill(0);
      let loops = 0;
      for (let s = 0; s < n; s++) {
        if (label[s]) continue;
        loops++;
        for (let i = s; !label[i]; i = succ[i]) label[i] = loops;
      }
      if (loops === 1) break;
      let best = Infinity, a = 0, b = 0;
      for (let i = 1; i < n; i++) for (let j = 0; j < i; j++) {
        if (label[i] === label[j]) continue;
        const d = (c[i] - c[j]) * (v[succ[j]] - v[succ[i]]);
        if (d < best) { best = d; a = i; b = j; }
      }
      [succ[a], succ[b]] = [succ[b], succ[a]];
    }
    const order = [0];
    while (order.length < n) order.push(succ[order[order.length - 1]]);
    return order;
  }

  // Exchange neighbouring segments until no exchange helps.
  function descend(order, c, v, eps, deadline) {
    const n = order.length;
    while (Date.now() < deadline) {
      const a = order.map(x => c[x]);
      const b = order.map((_, k) => v[order[(k + 1) % n]]);
      let best = -eps, move = null;
      for (let i = 0; i < n - 2; i++) for (let j = i + 1; j < n - 1; j++) {
        const fixed = a[i] * (b[j] - b[i]) - a[j] * b[j];
        for (let k = j + 1; k < n; k++) {
          const d = fixed + a[j] * b[k] + a[k] * (b[i] - b[k]);
          if (d < best) { best = d; move = [i, j, k]; }
        }
      }
      if (!move) break;
      const [i, j, k] = move;
      order = [...order.slice(0, i + 1), ...order.slice(j + 1, k + 1),
        ...order.slice(i + 1, j + 1), ...order.slice(k + 1)];
    }
    return order;
  }

  function match(cc, cv, ms = 2000) {
    const n = cc.length;
    if (n < 2 || n !== cv.length) throw new Error('Need at least 2 vanes.');
    if (![...cc, ...cv].every(Number.isFinite)) throw new Error('Values must be numbers.');
    const avg = xs => xs.reduce((s, x) => s + x, 0) / n;
    const mc = avg(cc), mv = avg(cv);
    const c = cc.map(x => x - mc), v = cv.map(x => x - mv);
    const scale = [...c, ...v].reduce((s, x) => s + x * x, 0);
    const cost = o => o.reduce((s, x, k) => s + c[x] * v[o[(k + 1) % n]], 0);

    // Ideal pairing: smallest cc with largest cv, and so on. Gives the limits.
    const idx = cc.map((_, i) => i), succ = new Array(n);
    const byC = [...idx].sort((i, j) => c[i] - c[j]);
    const byV = [...idx].sort((i, j) => v[j] - v[i]);
    byC.forEach((i, k) => { succ[i] = byV[k]; });
    const bound = idx.reduce((s, i) => s + c[i] * v[succ[i]], 0);
    const limit = stats(idx.map(i => cc[i] + cv[succ[i]]));

    const deadline = Date.now() + ms, eps = 1e-12 * scale, tol = 1e-9 * scale;
    const rng = random(1);
    let best = descend(mergeLoops(c, v, succ), c, v, eps, deadline);
    let bestCost = cost(best), cur = best, curCost = bestCost;
    while (n > 3 && bestCost > bound + tol && Date.now() < deadline) {
      let trial = [...cur];
      for (let k = 1 + Math.floor(rng() * 3); k > 0; k--) {
        const i = Math.floor(rng() * n), j = (i + 1 + Math.floor(rng() * (n - 1))) % n;
        [trial[i], trial[j]] = [trial[j], trial[i]];
      }
      trial = descend(trial, c, v, eps, deadline);
      const t = cost(trial);
      if (t <= curCost || rng() < 0.05) { cur = trial; curCost = t; }
      if (t < bestCost) { best = trial; bestCost = t; }
    }
    const gaps = gapsOf(best, cc, cv);
    return {
      order: best, gaps, ...stats(gaps), before: stats(gapsOf(idx, cc, cv)),
      limit, proven: bestCost <= bound + tol,
    };
  }

  // Read pasted rows: "id cc cv" or "cc cv", split by tabs, ; , or spaces.
  function parseList(text) {
    const lines = text.split(/\r?\n/).filter(l => l.trim());
    const sep = /\t/.test(text) ? /\t/ : /;/.test(text) ? /;/ : /,/.test(text) ? /,/ : /\s+/;
    const rows = lines.map(l => l.trim().split(sep).map(x => x.trim()));
    const num = s => (s ? Number(s.replace(',', '.')) : NaN);
    let cols = null;
    if (rows.length) {
      const h = rows[0].map(x => x.toLowerCase());
      const at = [h.indexOf('id'), h.indexOf('cc'), h.indexOf('cv')];
      if (at[1] >= 0 && at[2] >= 0) { cols = at; rows.shift(); }
      else if (rows[0].length > 1 && rows[0].slice(-2).every(x => Number.isNaN(num(x)))) rows.shift();
    }
    if (!rows.length) throw new Error('No vanes found.');
    return rows.map((r, k) => {
      const [i, a, b] = cols || (r.length === 2 ? [-1, 0, 1] : [0, 1, 2]);
      const cc = num(r[a]), cv = num(r[b]);
      if (!Number.isFinite(cc) || !Number.isFinite(cv)) {
        throw new Error(`Could not read vane ${k + 1}: "${r.join(' ')}"`);
      }
      return { id: (i >= 0 && r[i]) || `V${k + 1}`, cc, cv };
    });
  }

  const api = { match, parseList, stats, gapsOf };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.VaneMatcher = api;
  if (typeof WorkerGlobalScope !== 'undefined' && root instanceof WorkerGlobalScope) {
    root.onmessage = e => root.postMessage(match(e.data.cc, e.data.cv, e.data.ms));
  }
})(typeof self !== 'undefined' ? self : globalThis);
