// Run: node test/evaluator.test.js
const assert = require("assert");
const F = require("../docs/formula.js");
const E = require("../docs/evaluator.js");

const cells = { B10: 446.8353, B8: 128.88, C8: 148.218, D8: 169.7373, "DRE!D12": 0.1659515, "DRE!B12": 0.1563913, A1: "abc", E1: null };
const env = {
  rangeOf(tok) {
    const ex = F.expandRange(tok.address, 1);
    if (!ex) return null;
    return { sheet: tok.sheet || "FC", address: tok.address.replace(/\$/g, ""), cells: ex.total };
  },
  cell(tok) {
    const k = (tok.sheet ? tok.sheet + "!" : "") + tok.address.replace(/\$/g, "");
    const v = cells[k];
    if (v === null || v === undefined) return Promise.resolve({ t: "empty" });
    return Promise.resolve(typeof v === "number" ? { t: "num", v } : { t: "str", v });
  },
  name() { return Promise.resolve({ t: "num", v: 0.34 }); },
  callExcel(name, args) {
    const vals = a => a.range ? ["B8", "C8", "D8"].map(c => cells[c]) : [a.value];
    if (name === "AVERAGE") { const v = vals(args[0]); return Promise.resolve({ t: "num", v: v.reduce((s, x) => s + x, 0) / v.length }); }
    if (name === "ROUND") { const m = Math.pow(10, args[1].value); return Promise.resolve({ t: "num", v: Math.round(args[0].value * m) / m }); }
    return Promise.resolve({ t: "unknown" });
  }
};

(async () => {
  const f = "=IF(B10>0,ROUND(AVERAGE(B8:D8)*(1+DRE!D12-DRE!B12),1),0)";
  const t = F.parse(f);
  const r = await E.evaluate(t, env);
  assert.deepStrictEqual(r, { t: "num", v: 150.4 });
  assert.deepStrictEqual(t.args[0].res, { t: "bool", v: true });
  assert.strictEqual(t.args[1].args[0].res.t, "num");
  assert.strictEqual(t.args[1].args[0].left.res.t, "num"); // AVERAGE
  assert.strictEqual(t.args[1].args[0].left.args[0].res.t, "range");

  const v = async s => E.evaluate(F.parse(s), env);
  assert.deepStrictEqual(await v("=1/0"), { t: "err", v: "#DIV/0!" });
  assert.deepStrictEqual(await v("=-2^2"), { t: "num", v: 4 });
  assert.deepStrictEqual(await v("=10%*3"), { t: "num", v: 0.30000000000000004 });
  assert.deepStrictEqual(await v('="a"&1.5&TRUE'), { t: "str", v: "a1.5TRUE" });
  assert.deepStrictEqual(await v('=A1="ABC"'), { t: "bool", v: true });
  assert.deepStrictEqual(await v('=A1+1'), { t: "err", v: "#VALUE!" });
  assert.deepStrictEqual(await v("=IFERROR(1/0,7)"), { t: "num", v: 7 });
  assert.deepStrictEqual(await v("=E1+2"), { t: "num", v: 2 });
  assert.deepStrictEqual(await v("=XYZFUNC(1)"), { t: "unknown" });
  assert.deepStrictEqual(await v("=IF(XYZFUNC(1),1,2)"), { t: "unknown" });
  assert.deepStrictEqual(await v("=TaxRate*100"), { t: "num", v: 34 });
  assert.deepStrictEqual(await v('=1<"a"'), { t: "bool", v: true });
  E.setDecimal(",");
  assert.deepStrictEqual(await v('="x"&10.5'), { t: "str", v: "x10,5" });
  E.setDecimal(".");
  console.log("All evaluator tests passed.");
})().catch(e => { console.error(e); process.exit(1); });
