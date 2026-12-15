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
assert.deepStrictEqual(refs("=Preço!B18+Seção!$D$4*Ação"), ["Preço!B18", "Seção!$D$4"]);
assert.strictEqual(F.quoteSheet("Preço"), "Preço");
const ext = F.analyze("='C:\\pasta\\[Livro.xlsx]Aba 1'!A1+B2");
assert.deepStrictEqual(ext.external, ["'C:\\pasta\\[Livro.xlsx]Aba 1'!A1"]);
assert.deepStrictEqual(ext.refs.map(r => r.address), ["B2"]);
assert.ok(F.layout("=SUM(D2:D5000 Dados!D:D)+AVERAGE(A1:A9999999,B1:B99999999,C1:C99999999)", 20).some(l => l.tokens.some(t => t.type === "space")));
const a = F.analyze("=Receita!C5*(1-TaxRate)*1.15+INDIRECT(\"A\"&B1)+[Book2.xlsx]Plan1!A1+Tabela1[Valor]");
assert.deepStrictEqual(a.names.map(n => n.name), ["TaxRate"]);
assert.deepStrictEqual(a.hardcodedNumbers, ["1,15"]);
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

// ---- parser (v3) ----
function show(n) {
  switch (n.type) {
    case "func": return n.name + "(" + n.args.map(show).join(",") + ")";
    case "bin": return "[" + show(n.left) + n.op + show(n.right) + "]";
    case "un": return n.op + show(n.arg);
    case "pct": return show(n.arg) + "%";
    case "paren": return "(" + show(n.inner) + ")";
    case "range": return show(n.left) + ":" + show(n.right);
    case "ref": return n.tok.text;
    case "name": return n.tok.text;
    case "empty": return "_";
    case "other": return "?";
    default: return String(n.value);
  }
}
const f1 = "=IF(B10>0,ROUND(AVERAGE(B8:D8)*(1+DRE!D12-DRE!B12),1),0)";
assert.strictEqual(show(F.parse(f1)), "IF([B10>0],ROUND([AVERAGE(B8:D8)*([[1+DRE!D12]-DRE!B12])],1),0)");
assert.strictEqual(show(F.parse("=-2^2+3*4%")), "[[-2^2]+[3*0.04]]");
assert.strictEqual(show(F.parse("=A1&\"x\"=B1")), "[[A1&x]=B1]");
assert.strictEqual(show(F.parse("=SUM(A1:INDEX(B:B,3))")), "SUM(A1:INDEX(B:B,3))");
assert.strictEqual(show(F.parse("=IF(A1,,1)")), "IF(A1,_,1)");
assert.strictEqual(show(F.parse("=TODAY()")), "TODAY()");
assert.strictEqual(F.nodeText(f1, F.parse(f1).args[1]), "ROUND(AVERAGE(B8:D8)*(1+DRE!D12-DRE!B12);1)");
assert.strictEqual(F.parse("=SUM(1,2").type, "func"); // unbalanced does not throw
console.log("All parser tests passed.");

// v4.1: structural numbers (ROUND digits, lookup indexes) are not flagged as hard-coded
assert.deepStrictEqual(F.analyze("=ROUND(A1*1.05,2)").hardcodedNumbers, ["1,05"]);
assert.deepStrictEqual(F.analyze("=VLOOKUP(A1,B:D,3,FALSE)*12").hardcodedNumbers, ["12"]);
assert.deepStrictEqual(F.analyze("=ROUND(-A1,-3)").hardcodedNumbers, []);
console.log("Structural-number tests passed.");

// v4.4: decimal comma in displayed formulas
assert.strictEqual(F.toSemicolons("=B8*1.05+ROUND(A1,2)"), "=B8*1,05+ROUND(A1;2)");
F.setDecimal(".");
assert.strictEqual(F.toSemicolons("=B8*1.05+ROUND(A1,2)"), "=B8*1.05+ROUND(A1,2)");
F.setDecimal(",");
console.log("Decimal display tests passed.");

// function names as the user's Excel shows them (learned from formula + local formula)
F.learnLocal('=INDEX(B1:B3,MATCH("c",A1:A3,0))', '=ÍNDICE(B1:B3;CORRESP("c";A1:A3;0))');
assert.strictEqual(F.toSemicolons('=INDEX(C1:C9,MATCH(2.5,D1:D9,0))'), '=ÍNDICE(C1:C9;CORRESP(2,5;D1:D9;0))');
F.learnLocal('=SUM(A1:A3)', '=SUM(A1:A3)');   // English Excel: nothing to learn
assert.strictEqual(F.toSemicolons('=SUM(A1)'), '=SUM(A1)');
console.log("Local function name tests passed.");
