// Run: node test/formula.test.js
const assert = require("assert");
const F = require("../docs/formula.js");

function refs(f) { return F.analyze(f).refs.map(r => (r.sheet ? r.sheet + "!" : "") + r.address); }

assert.deepStrictEqual(refs("=A1+B2"), ["A1", "B2"]);
assert.deepStrictEqual(refs("=SUM($C$5:C10)*Premissas!$B$3"), ["$C$5:C10", "Premissas!$B$3"]);
assert.deepStrictEqual(refs("='Fluxo de Caixa'!D7-'It''s'!A1"), ["Fluxo de Caixa!D7", "It's!A1"]);
assert.deepStrictEqual(refs("=SUM(A:A)+SUM(3:3)"), ["A:A", "3:3"]);
assert.deepStrictEqual(refs("=Q1!A1+LOG10(B1)"), ["Q1!A1", "B1"]);
assert.deepStrictEqual(refs('=IF(A1>0,"B2 text",C3)'), ["A1", "C3"]);
assert.deepStrictEqual(refs("=A1#"), ["A1"]);
const a = F.analyze("=Receita!C5*(1-TaxRate)*1.15+INDIRECT(\"A\"&B1)+[Book2.xlsx]Plan1!A1+Tabela1[Valor]");
assert.deepStrictEqual(a.names.map(n => n.name), ["TaxRate"]);
assert.deepStrictEqual(a.hardcodedNumbers, ["1.15"]);
assert.deepStrictEqual(a.dynamic, ["INDIRECT"]);
assert.strictEqual(a.external.length, 1);
assert.strictEqual(a.structured.length, 1);
assert.deepStrictEqual(a.funcs, ["INDIRECT"]);

assert.strictEqual(F.toSemicolons('=IF(A1>0,"a,b",SUM(B1,C1))'), '=IF(A1>0;"a,b";SUM(B1;C1))');
assert.strictEqual(F.toSemicolons("=_xlfn.XLOOKUP(A1,B:B,C:C)"), "=_xlfn.XLOOKUP(A1;B:B;C:C)");

assert.deepStrictEqual(F.splitAddressList("Sheet1!A1:B2, 'My, Sheet'!C3"), ["Sheet1!A1:B2", "'My, Sheet'!C3"]);
assert.deepStrictEqual(F.parseFullAddress("'My Sheet'!$A$1:B2"), { sheet: "My Sheet", address: "A1:B2" });
assert.deepStrictEqual(F.expandRange("B2:C3", 10), { cells: ["B2", "C2", "B3", "C3"], total: 4 });
assert.strictEqual(F.expandRange("A1:A500", 100).cells.length, 100);
assert.strictEqual(F.quoteSheet("Fluxo de Caixa"), "'Fluxo de Caixa'");
assert.strictEqual(F.quoteSheet("DRE"), "DRE");
assert.strictEqual(F.quoteSheet("A1"), "'A1'");

const lines = F.layout("=IF(SUM(Receita!C5:C10)>Premissas!B3,ROUND(DRE!B12*(1-TaxRate),2),0)", 30);
assert.ok(lines.length > 1);
// rebuilt text equals original without spaces
assert.strictEqual(lines.map(l => l.tokens.map(t => t.text).join("")).join(""), "=IF(SUM(Receita!C5:C10)>Premissas!B3,ROUND(DRE!B12*(1-TaxRate),2),0)");

console.log("All formula tests passed.");
