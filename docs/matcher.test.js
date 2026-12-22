// Run: node --test docs/matcher.test.js
const test = require('node:test'), assert = require('node:assert');
const { match, parseList, stats, gapsOf } = require('./matcher.js');
function* perms(a, k = 0) {
  if (k === a.length) yield a;
  for (let i = k; i < a.length; i++) { [a[k], a[i]] = [a[i], a[k]]; yield* perms(a, k + 1); [a[k], a[i]] = [a[i], a[k]]; }
}
test('matches brute force, with areas and tied classes', () => {
  for (let t = 0; t < 60; t++) {
    const n = 2 + t % 7, val = () => (t % 2 ? Math.random() : 1 + Math.floor(Math.random() * 9));
    const cc = Array.from({ length: n }, val), cv = Array.from({ length: n }, val);
    let best = Infinity;
    for (const p of perms([...Array(n - 1).keys()].map(i => i + 1))) best = Math.min(best, stats(gapsOf([0, ...p], cc, cv)).std);
    const r = match(cc, cv, 100);
    assert.deepEqual([...r.order].sort((a, b) => a - b), [...Array(n).keys()]);
    assert.ok(Math.abs(r.std - best) < 1e-9, `${r.std} vs ${best}`);
  }
});
test('parses pasted lists', () => {
  const want = [{ id: 'A', cc: 1.5, cv: 2 }, { id: 'B', cc: 3, cv: 4 }];
  for (const s of ['id,cc,cv\nA,1.5,2\nB,3,4', 'A 1.5 2\nB 3 4\n', 'A;1,5;2\nB;3;4', 'cv\tid\tcc\n2\tA\t1.5\n4\tB\t3', 'Name,Conc,Conv\nA,1.5,2\nB,3,4']) assert.deepEqual(parseList(s), want);
  assert.deepEqual(parseList('1 2\n3 4').map(v => v.id), ['V1', 'V2']);
  assert.throws(() => parseList('A,1,\nB,2,3'), /vane 1/);
  assert.throws(() => parseList(''), /No vanes/);
});
