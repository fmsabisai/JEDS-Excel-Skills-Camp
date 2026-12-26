/* Run with: node tests/labs.test.js
   Checks the engine against known Excel results and marks every model answer. */
const fs = require('fs'), path = require('path'), root = path.join(__dirname, '..');
global.window = {};
const XL = require('../assets/engine.js');
for (const f of ['lessons-1.js', 'lessons-2.js', 'start.js']) (0, eval)(fs.readFileSync(path.join(root, 'content', f), 'utf8'));
let bad = 0; const check = (ok, msg) => { if (!ok) { bad++; console.log('FAIL', msg); } };
const val = (f, cells) => new XL.Sheet(Object.assign({}, cells, { Z99: f })).get('Z99');
const known = [['=-3^2', 9], ['=2^3^2', 64], ['=1/2*4', 2], ['=10%', .1], ['=ROUND(2.675,2)', 2.68], ['=ROUND(-2.5,0)', -3], ['=MOD(-3,2)', 1], ['=LOG(1000)', 3],
  ['=NORM.S.INV(0.95)', 1.6448536269514722], ['=NORM.DIST(25,34,3,TRUE)', .0013498980316300933], ['=PMT(0.01,48,1000)', -26.33383540], ['=CONVERT(1,"psi","Pa")', 6894.757293168361], ['=CONVERT(100,"C","F")', 212],
  ['=IF(5<=3<=100,1,0)', 0], ['="a"&1+1', 'a2'], ['=SUM({1,2;3,4})', 10], ['=LET(a,2,b,a*3,b+1)', 7], ['=IFERROR(1/0,"x")', 'x'], ['=MDETERM({1,2;3,4})', -2], ['=SYD(100,10,5,1)', 30]];
for (const [f, e] of known) { const v = val(f); check(typeof e === 'number' ? Math.abs(v - e) < 1e-7 * Math.max(1, Math.abs(e)) : v === e, `${f} gave ${v}, expected ${e}`); }
check(XL.translate('=B$2*$A3^2/8+LOG10(A1)&"A1"', 2, 1) === '=C$2*$A5^2/8+LOG10(B3)&"A1"', 'translate ' + XL.translate('=B$2*$A3^2/8+LOG10(A1)&"A1"', 2, 1));
{ const s = new XL.Sheet({ A1: 2, B1: 0, A2: 0, B2: 4, D1: 6, D2: 8, F1: '=MMULT(MINVERSE(A1:B2),D1:D2)', G1: '=MMULT(A1:B2,F1:F2)' }); check(Math.abs(s.get('G2') - 8) < 1e-9, 'spill feeding a spill: ' + s.get('G2')); }
let labs = 0, targets = 0; const dump = [];
for (const l of [...window.START, ...window.LESSONS]) {
  l.quiz.forEach(q => check(q.a < q.o.length && q.why, `quiz ${l.id}`));
  for (const b of l.blocks) if (b.lab) {
    labs++; const cells = Object.assign({}, b.lab.cells);
    for (const t of b.lab.targets) XL.fillCells(cells, t, t.f);
    const S = new XL.Sheet(cells);
    for (const t of b.lab.targets) {
      targets++; const g = XL.grade(b.lab, t, t.f); check(g.ok, `${b.lab.id} ${t.cell} ${JSON.stringify(g)}`);
      const v = S.get(t.cell); check(!XL.isErr(v) && v !== null, `${b.lab.id} ${t.cell} is ${v}`);
      if (typeof v === 'number') check(!XL.grade(b.lab, t, v).ok, `${b.lab.id} ${t.cell}: a typed-in ${v} was accepted`);
      const loose = t.f.replace(/\$/g, ''); if (t.fill && loose !== t.f) check(!XL.grade(b.lab, t, loose).ok, `${b.lab.id} ${t.cell}: accepted without $`);
      for (const a of XL.expand(t.spill || t.fill || t.cell)) { const x = S.get(a); dump.push({ lab: b.lab.id, a, v: XL.isErr(x) ? x.c : x }); }
    }
  }
}
if (process.argv[2]) fs.writeFileSync(process.argv[2], JSON.stringify({ dump, labs: window.LESSONS.flatMap(l => l.blocks.filter(b => b.lab).map(b => ({ id: b.lab.id, cells: b.lab.cells, targets: b.lab.targets }))) }));
console.log(`${labs} labs, ${targets} tasks, ${known.length} known results, ${bad} failures`);
process.exit(bad ? 1 : 0);
