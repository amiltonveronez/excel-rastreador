// Run: npm test. Simulates Excel (jsdom + a fake Excel API) and drives the panel like a user.
// Prints each step and fails if a key expectation is not met.
const { JSDOM } = require("jsdom");
const fs = require("fs");
const path = require("path");
const site = path.join(__dirname, "..", "docs") + "/";
const F = require(site + "formula.js");
const C = (f, v, t) => ({ f, v, t: t ?? String(v) });
const book = {
  "Fluxo de Caixa": { B10: C("=DRE!G12", 500, "500") },
  Premissas: { B3: C(0.1, 0.1, "10%"), B4: C(0.34, 0.34, "34%"), B5: C(1000, 1000, "1.000") },
  Receita: { C5: C("=Premissas!B5", 1000), D5: C("=C5*(1+Premissas!$B$3)", 1100), E5: C("=D5*(1+Premissas!$B$3)", 1210), F5: C("=E5*(1+Premissas!$B$3)", 1331) },
  DRE: {}
};
"CDEF".split("").forEach(c => { book.DRE[c + "11"] = C("=Receita!" + c + "5", 1); book.DRE[c + "12"] = C("=" + c + "11*Premissas!$B$4", 0.34); });
book.DRE.G12 = C("=SUM(C12:F12)", 500);
// same logic with a fixed reference adjusted by hand on each row ($Z$8, $Z$9...)
book.Premissas.B6 = C(85, 85, "85");
book.Lista = { A1: C("a", "a"), A2: C("b", "b"), A3: C("c", "c"), B1: C(10, 10), B2: C(20, 20), B3: C(30, 30), D1: C('=INDEX(B1:B3,MATCH("c",A1:A3,0))', 30, "30"), D2: C('=VLOOKUP("b",A1:B3,2,FALSE)', 20, "20"), D3: C('=ROUND(IF(B1>INT(B2),0,SUMIFS(B1:B3,A1:A3,"Tipo A",B1:B3,">="&B1,B1:B3,"<"&(MIN(B2,INT(B3))+1)))+SUMIFS(B1:B3,A1:A3,"Tipo B",A1:A3,"Grupo"),2)', 0, "0") };
// Excel reports SUMIFS(B:B;A:A;...) as one area A:B: it must not show up as "other cells"
book.Lista.D4 = C("=SUMIFS(B:B,A:A,A1)", 10, "10"); book.Lista.D4.p = ["Lista!A:B", "Lista!A1"];
book.Acum = { B1: C("=SUM(A1:A8)+C1", 36, "36"), C1: C(0, 0, "0") };
for (let r = 1; r <= 8; r++) book.Acum["A" + r] = C(r, r, String(r));
book.Eventos = {};
[8, 9, 10, 11].forEach(r => { book.Eventos["M" + r] = C("=IF(C" + r + ",Tab!$Z$" + r + "-Premissas!$C$19+Premissas!$B$6,0)", 0, "0"); });
const colN = l => [...l].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
function r1c1(f, addr) {
  if (typeof f !== "string") return f;
  const m = /^([A-Z]+)(\d+)$/.exec(addr), c0 = colN(m[1]), r0 = +m[2];
  return F.tokenize(f).map(t => t.type !== "ref" ? t.text : (t.sheet ? t.text.slice(0, t.text.lastIndexOf("!") + 1) : "") + t.address.split(":").map(a => {
    const x = /^(\$?)([A-Z]+)(\$?)(\d+)$/.exec(a); if (!x) return a; return (x[3] ? "R" + x[4] : "R[" + (x[4] - r0) + "]") + (x[1] ? "C" + colN(x[2]) : "C[" + (colN(x[2]) - c0) + "]"); }).join(":")).join("");
}
const cellsOf = (a) => { const ex = F.expandRange(a, 100000); return ex ? ex.cells : []; };
const get = (s, c) => (book[s] || {})[c];
function precs(sheet, addr) {
  const out = new Set();
  cellsOf(addr).forEach(c => { const x = get(sheet, c); if (!x || typeof x.f !== "string") return;
    if (x.p) { x.p.forEach(p => out.add(p)); return; }   // what Excel reports, when it differs from the text
    F.analyze(x.f).refs.forEach(r => out.add(F.quoteSheet(r.sheet || sheet) + "!" + r.address.replace(/\$/g, ""))); });
  return [...out];
}
function deps(sheet, addr) {
  const t = new Set(cellsOf(addr).map(c => sheet + "!" + c)); const out = [];
  for (const s in book) for (const c in book[s]) precs(s, c).forEach(p => { const pp = F.parseFullAddress(p, s);
    if (cellsOf(pp.address).some(x => t.has(pp.sheet + "!" + x))) out.push(F.quoteSheet(s) + "!" + c); });
  return [...new Set(out)];
}
function closure(sheet, addr, fn) {
  const seen = new Set(), q = [F.quoteSheet(sheet) + "!" + addr];
  while (q.length) { const p = F.parseFullAddress(q.shift(), sheet); fn(p.sheet, p.address).forEach(a => { const pp = F.parseFullAddress(a, p.sheet);
    cellsOf(pp.address).forEach(c => { const k = F.quoteSheet(pp.sheet) + "!" + c; if (!seen.has(k)) { seen.add(k); q.push(k); } }); }); }
  return [...seen];
}
let fail = null; global.log = [];
global.cfs = [];
function cfColl() { return { load() {}, items: [] }; }
function makeRange(sheet, addr) {
  if (addr === undefined) return { conditionalFormats: cfColl() };
  addr = addr.replace(/\$/g, "");
  if (/^([A-Z]+:[A-Z]+|\d+:\d+)$/.test(addr)) return { load() {}, cellCount: 1048576, _s: sheet, _a: addr,
    get columnHidden() { const c = addr.split(":")[0]; return /^[A-Z]+$/.test(c) && (global.hiddenCols || []).some(k => k === c || k === sheet + "!" + c); },
    get rowHidden() { const r = addr.split(":")[0]; return /^\d+$/.test(r) && (global.hiddenRows || []).some(k => String(k) === r); },
    set rowHidden(v) { global.log.push("rowHidden=" + v + " " + sheet + "!" + addr); }, set columnHidden(v) { global.log.push("colHidden=" + v + " " + sheet + "!" + addr); } };
  const cells = cellsOf(addr);
  const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(addr); const c1 = colN(m[1]), r1 = +m[2], c2 = m[3] ? colN(m[3]) : c1, r2 = m[4] ? +m[4] : r1;
  const grid = fn => { const out = []; for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) { const a = F.numToCol(c) + r; row.push(fn(get(sheet, a) || C("", "", ""), a)); } out.push(row); } return out; };
  return { _s: sheet, _a: addr, load() {}, cellCount: cells.length,
    get formulas() { return grid(x => x.f); }, get formulasLocal() { return grid(x => typeof x.f === "string" ? F.toSemicolons(x.f) : x.f); },
    get formulasR1C1() { return grid((x, a) => r1c1(x.f, a)); }, get text() { return grid(x => x.t); }, get values() { return grid(x => x.v); },
    get valueTypes() { return grid(x => x.v === "" ? "Empty" : typeof x.v === "number" ? "Double" : "String"); }, address: F.quoteSheet(sheet) + "!" + addr,
    getDirectPrecedents() { const a = precs(sheet, addr); if (!a.length) fail = { code: "ItemNotFound" }; return { load() {}, addresses: a.length ? [a.join(", ")] : [] }; },
    getDirectDependents() { const a = deps(sheet, addr); if (!a.length) fail = { code: "ItemNotFound" }; return { load() {}, addresses: a.length ? [a.join(", ")] : [] }; },
    getPrecedents() { const a = closure(sheet, addr, precs); if (!a.length) fail = { code: "ItemNotFound" }; return { load() {}, addresses: a.length ? [a.join(", ")] : [] }; },
    getDependents() { const a = closure(sheet, addr, deps); if (!a.length) fail = { code: "ItemNotFound" }; return { load() {}, addresses: a.length ? [a.join(", ")] : [] }; },
    get rowHidden() { return (global.hiddenRows||[]).some(r => cells.some(c => c.replace(/[A-Z]+/, "") === String(r))); },
    set rowHidden(v) { global.log.push("rowHidden=" + v + " " + sheet + "!" + addr); },
    get columnHidden() { return (global.hiddenCols||[]).some(k => cells.some(c => c.replace(/\d+/, "") === k)); },
    set columnHidden(v) { global.log.push("colHidden=" + v + " " + sheet + "!" + addr); },
    conditionalFormats: cfColl(), select() { global.selected = sheet + "!" + addr; } };
}
const nums = r => cellsOf(r._a).map(c => (get(r._s, c) || {}).v).filter(v => typeof v === "number");
class Functions {}
Functions.prototype.sum = r => ({ load() {}, value: nums(r).reduce((a, b) => a + b, 0) });
Functions.prototype.count = r => ({ load() {}, value: nums(r).length });
Functions.prototype.countA = r => ({ load() {}, value: nums(r).length });
Functions.prototype.index = () => ({ load() {}, value: undefined });   // like Excel when it can't return the value
Functions.prototype.vlookup = () => ({ load() {}, value: 20 });
Functions.prototype.match = (v, r, t) => ({ load() {}, value: cellsOf(r._a).findIndex(c => (get(r._s, c) || {}).v === v) + 1 });
const nul = { isNullObject: true, load() {} };
const ctx = {
  sync() { if (fail) { const f = fail; fail = null; return Promise.reject(f); } return Promise.resolve(); },
  application: { cultureInfo: { numberFormat: { load() {}, numberDecimalSeparator: ",", numberGroupSeparator: "." } } },
  workbook: {
    getActiveCell() { return { load() {}, address: global.active }; },
    onSelectionChanged: { add() {} },
    worksheets: { onChanged: { add(f) { global.onChanged = f; } }, load() {}, get items() { return Object.keys(book).map(n => ({ name: n, id: n, get visibility() { return (global.hiddenSheets || {})[n] || "Visible"; }, shapes: { load() {}, items: [] }, getRange: a => makeRange(n, a) })); }, getItem(n) { if (!book[n]) throw new Error("no sheet " + n); return { load() {}, get visibility() { return (global.hiddenSheets || {})[n] || "Visible"; },
      set visibility(v) { if (global.lockStructure) { fail = { code: "AccessDenied" }; return; } global.log.push("sheet " + n + "=" + v); global.hiddenSheets = global.hiddenSheets || {}; if (v === "Visible") delete global.hiddenSheets[n]; else global.hiddenSheets[n] = v; }, getRange: a => makeRange(n, a), getRanges: a => ({ select() { global.selected = n + "!" + a; } }), activate() {}, names: { getItemOrNullObject: () => nul } }; } },
    names: { load() {}, items: [{ name: "TaxRate", type: "Range", getRangeOrNullObject() { return { load() {}, isNullObject: false, address: "Premissas!$B$4" }; } }], getItemOrNullObject: () => nul },
    functions: new Functions()
  }
};
const html = fs.readFileSync(site + "taskpane.html", "utf8").replace(/<script[^>]*><\/script>/g, "");
const dom = new JSDOM(html, { runScripts: "outside-only", url: "https://x.test/taskpane.html" + (process.argv[2] || "") });
const w = dom.window; let ready;
w.focus = () => {};
const fns = {};
w.Office = { actions: { associate(n, f) { fns[n] = f; } }, addin: { hide() { global.hidden = (global.hidden||0)+1; return Promise.resolve(); }, showAsTaskpane() { return Promise.resolve(); }, onVisibilityModeChanged() { return Promise.resolve(); } }, HostType: { Excel: "Excel" }, onReady(cb) { ready = cb; }, context: { requirements: { isSetSupported: () => true } } };
w.Excel = { run: fn => { try { return Promise.resolve(fn(ctx)); } catch (e) { return Promise.reject(e); } } };
["formula.js", "evaluator.js", "taskpane.js"].forEach(f => w.eval(fs.readFileSync(site + f, "utf8")));
const tick = () => new Promise(r => setTimeout(r, 30));
const wait = async () => { for (let k = 0; k < 15; k++) await tick(); };
const assert = require("assert");
(async () => {
  book.DRE.C8 = C("=B8*1.05", -158, "(158)"); book.DRE.B8 = C(-150, -150, "(150)");
  global.hiddenCols = ["E"];
  global.active = "Premissas!B4";
  ready({ host: "Excel" }); await wait();
  const d = w.document;
  const T = id => d.getElementById(id).textContent.replace(/\s+/g, " ").trim();
  const rows = () => [...d.querySelectorAll("#list > *")].map(r => (r.classList.contains("sel") ? "*" : "") + r.textContent.replace(/\s+/g, " ").trim());
  const key = k => d.dispatchEvent(new w.KeyboardEvent("keydown", { key: k, bubbles: true }));
  const pause = ms => new Promise(r => setTimeout(r, ms));
  // no sentence may appear twice in the same message (a repeated phrase is a text bug)
  const repeats = new Set();
  const repeatWatch = setInterval(() => {
    d.querySelectorAll("#msg, .empty, .final-h, .final-n, .hint, #preview, #editMsg").forEach(e => {
      const parts = e.textContent.split(/(?<=[.!?])\s+/).map(x => x.trim()).filter(x => x.length > 12);
      const heads = parts.map(x => x.split(/\s+/).slice(0, 5).join(" "));   // same start = said twice
      heads.forEach((x, i) => { if (x.split(" ").length === 5 && heads.indexOf(x) !== i) repeats.add(parts[i]); });
    });
  }, 50);
  console.log("1 auto tab on input (button-like start):", d.getElementById("tabDep").classList.contains("active"), rows());
  console.log("  hit bold:", [...d.querySelectorAll("#list b.hit")].map(b => b.textContent));
  assert.deepStrictEqual([...d.querySelectorAll("#list b.hit")].map(b => b.textContent), ["Premissas!$B$4"]);
  key("ArrowDown"); key("ArrowRight"); await wait();
  console.log("2 expanded:", rows());
  if (process.env.SNAP) fs.writeFileSync(process.env.SNAP + "/dep.html", d.documentElement.outerHTML.replace('href="taskpane.css?v=5.6"', 'href="' + site + 'taskpane.css"'));
  // E12 is in hidden column E: tagged before reaching it, shown automatically, hidden again on demand
  console.log("3 tag before reaching:", rows().filter(r => r.includes("E12")));
  assert.ok(rows().some(r => r.includes("E12") && (r.includes("oculta") || r.includes("reexibida"))));
  key("ArrowDown"); key("ArrowDown"); key("ArrowDown"); await wait(); await pause(350); await wait();
  console.log("  reached E12:", rows().filter(r => r[0] === "*"), global.log);
  console.log("  preview bold:", T("preview"), [...d.querySelectorAll("#preview b.hit")].map(b => b.textContent));
  assert.deepStrictEqual([...d.querySelectorAll("#preview b.hit")].map(b => b.textContent), ["Premissas!$B$4"]);
  assert.deepStrictEqual(global.log, ["colHidden=false DRE!E:E"]);
  assert.ok(!d.getElementById("btnRehide").classList.contains("hidden"));
  key("ArrowDown"); await wait(); await pause(350); await wait();
  assert.strictEqual(global.log.length, 1);   // stays visible while tracing
  key("Escape"); await wait();
  console.log("  Esc with shown column asks:", T("msg"));
  assert.ok(T("msg").includes("Enter: ocultar de novo"));
  key("Enter"); await wait();
  assert.strictEqual(global.log[1], "colHidden=true DRE!E:E");
  global.log.splice(1); global.hidden = 0;
  w.eval("void 0");
  // show it again, then Esc twice keeps it visible
  key("ArrowUp"); await wait(); await pause(350); key("ArrowDown"); await wait(); await pause(350); await wait();
  console.log("  shown again:", global.log);
  key("Escape"); await wait(); key("Escape"); await wait();
  console.log("  Esc Esc keeps:", global.log, "hidden pane:", global.hidden);
  assert.ok(!global.log.slice(2).some(x => x.startsWith("colHidden=true")));
  global.log = ["colHidden=false DRE!E:E"]; global.hidden = 0;
  // simulate showing once more for the button test
  key("ArrowUp"); await wait(); await pause(350); key("ArrowDown"); await wait(); await pause(350); await wait();
  global.log = global.log.slice(0, 1);
  d.getElementById("btnRehide").click(); await wait();
  console.log("  after 'ocultar de novo':", global.log, rows().filter(r => r.includes("E12")));
  assert.strictEqual(global.log[1], "colHidden=true DRE!E:E");
  assert.ok(rows().some(r => r.includes("E12") && r.includes("oculta")));
  // drill into F12 then back: kept state
  key("ArrowRight"); await wait(); await wait();
  console.log("4 crumbs:", T("crumbs"));
  global.log = [];
  key("ArrowLeft"); await wait(); key("ArrowLeft"); await wait(); await pause(300);
  console.log("  back crumbs:", T("crumbs"), "| sel:", rows().filter(r => r[0] === "*"), "| still expanded:", rows().some(r => r.startsWith("▾") || r.includes("▾")));
  // C8 decimal & dblclick on number
  global.active = "DRE!C8"; d.getElementById("btnUse").click(); await wait();
  console.log("5 card:", T("formulaBox"), "| hint:", T("hints"));
  assert.strictEqual(T("formulaBox"), "=B8*1,05");
  console.log("  tree:", rows());
  if (process.env.SNAP) fs.writeFileSync(process.env.SNAP + "/prec.html", d.documentElement.outerHTML.replace('href="taskpane.css?v=5.6"', 'href="' + site + 'taskpane.css"'));
  const num = [...d.querySelectorAll("#formulaBox span")].find(x => x.textContent === "1,05");
  num.dispatchEvent(new w.MouseEvent("dblclick", { bubbles: true })); await wait();
  const box = d.getElementById("editBox");
  console.log("  editor sel:", JSON.stringify(box.value.slice(box.selectionStart, box.selectionEnd)), "| value:", box.value);
  assert.strictEqual(box.value.slice(box.selectionStart, box.selectionEnd), "1,05");
  box.dispatchEvent(new w.KeyboardEvent("keydown", { key: "Escape", bubbles: true })); await wait();
  d.getElementById("formulaBox").dispatchEvent(new w.MouseEvent("dblclick", { bubbles: true })); await wait();
  console.log("  bg dblclick opens editor:", !d.getElementById("editPane").classList.contains("hidden"));
  box.dispatchEvent(new w.KeyboardEvent("keydown", { key: "Escape", bubbles: true })); await wait();
  // Final prec naming, circular none
  global.active = "'Fluxo de Caixa'!B10"; d.getElementById("btnUse").click(); await wait();
  key("f"); await wait(); await wait();
  console.log("6 final prec:", rows().slice(0, 3));
  assert.ok(rows()[1].startsWith("3 inputs"));
  console.log("  tab count:", T("cntPrec"));
  assert.strictEqual(T("cntPrec"), "(3 inputs)");
  key("Tab"); await wait(); await wait(); await wait();
  console.log("  final dep:", rows());
  key("f"); await wait();
  global.active = "Premissas!B5"; d.getElementById("btnUse").click(); await wait();
  key("Tab"); key("f"); await wait(); await wait(); await wait();
  console.log("7 final dep B5:", rows());
  // help + esc
  d.getElementById("btnHelp").click(); await wait();
  console.log("8 help open:", !d.getElementById("help").classList.contains("hidden"), "|", T("helpVer"));
  key("Escape"); await wait(); console.log("  esc closes help:", d.getElementById("help").classList.contains("hidden"), "| hide calls:", global.hidden || 0);
  key("Escape"); await wait(); console.log("  esc hides pane:", global.hidden);
  assert.strictEqual(global.hidden, 1);
  // shortcuts: other shortcut on same cell switches tab, same shortcut hides
  global.hidden = 0;
  w.document.dispatchEvent(new w.Event("visibilitychange"));
  global.active = "Premissas!B4"; d.getElementById("btnUse").click(); await wait();
  w.eval("void 0");
  await fns.RastrearDeOndeVem(); await wait();
  console.log("9 Ctrl+Q on same cell -> tab prec:", d.getElementById("tabPrec").classList.contains("active"), "| hidden:", global.hidden);
  assert.ok(d.getElementById("tabPrec").classList.contains("active")); assert.strictEqual(global.hidden, 0);
  await new Promise(r => setTimeout(r, 400));
  await fns.RastrearDeOndeVem(); await wait();
  console.log("  Ctrl+Q again -> hidden:", global.hidden);
  assert.strictEqual(global.hidden, 1);
  // new action names work, and a double call for one key press counts once
  await new Promise(r => setTimeout(r, 400));
  global.hidden = 0;
  w.document.dispatchEvent(new w.Event("visibilitychange"));
  const p1 = fns.RastreadorPrecedentes(), p2 = fns.RastreadorPrecedentes();
  await p1; await p2; await wait();
  await new Promise(r => setTimeout(r, 400));
  const p3 = fns.RastreadorPrecedentes(), p4 = fns.RastreadorPrecedentes();
  await p3; await p4; await wait();
  console.log("10 double calls: open then hide once -> hidden:", global.hidden);
  assert.strictEqual(global.hidden, 1);
  // "Até o fim" in "Para onde vai", step by step
  global.active = "Premissas!B4"; d.getElementById("btnUse").click(); await wait(); await wait();
  key("f"); for (let i = 0; i < 12; i++) await wait();
  console.log("14 final dep B4:", rows().slice(0, 4), T("cntDep"));
  assert.ok(rows()[1].includes("destino final"));
  key("f"); await wait();
  // "mesma lógica" group
  global.active = "Premissas!B6"; d.getElementById("btnUse").click(); await wait(); await wait();
  console.log("11 similar group:", rows());
  assert.ok(rows().some(r => r.includes("4 células · mesma lógica")));
  // lookups: the returned cell
  global.active = "Lista!D1"; d.getElementById("btnUse").click(); await wait(); await wait(); await wait();
  console.log("12 INDEX:", rows());
  if (process.env.SNAP) fs.writeFileSync(process.env.SNAP + "/index.html", d.documentElement.outerHTML.replace(/href="taskpane.css[^"]*"/, 'href="' + site + 'taskpane.css"'));
  assert.ok(rows()[0].includes("↳ B3") && !rows().some(r => r.includes("célula retornada")));
  global.active = "Lista!D2"; d.getElementById("btnUse").click(); await wait(); await wait(); await wait();
  console.log("  VLOOKUP:", rows());
  assert.ok(rows()[0].includes("↳ B2"));
  d.querySelector("#list .ret").click(); await wait(); await wait(); await wait();
  assert.strictEqual(T("cellAddr"), "Lista!B2");

  global.active = "Lista!D3"; d.getElementById("btnUse").click(); await wait(); await wait(); await wait();
  console.log("13 long formula lines:", d.querySelectorAll("#formulaBox .fline").length, "| button:", T("btnFmt"));
  assert.ok(d.querySelectorAll("#formulaBox .fline").length > 3);
  if (process.env.SNAP) fs.writeFileSync(process.env.SNAP + "/long.html", d.documentElement.outerHTML.replace(/href="taskpane.css[^"]*"/, 'href="' + site + 'taskpane.css"'));
  d.getElementById("btnFmt").click(); await wait();
  assert.strictEqual(d.querySelectorAll("#formulaBox .fline").length, 0);
  global.active = "Lista!D4"; d.getElementById("btnUse").click(); await wait(); await wait(); await wait();
  console.log("16 SUMIFS whole columns:", rows(), T("msg"), T("cellAddr"));
  assert.ok(!rows().some(r => r.includes("Outras células")));
  global.active = "Lista!D3"; d.getElementById("btnUse").click(); await wait(); await wait(); await wait();
  // "Até o fim": inputs side by side become one block
  global.active = "Acum!B1"; d.getElementById("btnUse").click(); await wait(); await wait();
  d.getElementById("tabPrec").click(); await wait();
  if (!d.getElementById("btnFinal").classList.contains("on")) d.getElementById("btnFinal").click();
  for (let i = 0; i < 20; i++) await wait();
  console.log("17 input block:", rows(), T("tabPrec"));
  assert.ok(rows().some(r => r.includes("A1:A8") && r.includes("8 inputs · bloco")));
  assert.ok(rows().some(r => r.startsWith("C1")));
  d.getElementById("btnFinal").click(); await wait();
  // whole column hidden: shown when the highlight reaches the range
  global.active = "Lista!D4"; d.getElementById("btnUse").click(); await wait(); await wait(); await wait();
  global.hiddenCols = ["Lista!A"]; global.log = [];
  const iA = rows().findIndex(r => r.startsWith("▸A:A"));
  d.getElementById("list").dispatchEvent(new w.KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
  d.getElementById("list").dispatchEvent(new w.KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
  for (let i = 0; i < 12; i++) await wait();
  console.log("18 whole column:", iA, global.log, T("btnRehide"));
  assert.ok(global.log.includes("colHidden=false Lista!A:A"));
  assert.ok(/coluna A/.test(T("btnRehide")));
  // rows inserted above the analyzed cell: the trail follows it (D4 becomes D6)
  global.onChanged({ changeType: "RowInserted", worksheetId: "Lista", address: "Lista!1:2" }); for (let i = 0; i < 4; i++) await wait();
  console.log("   trail after row insert:", T("crumbs"));
  assert.ok(/D6/.test(T("crumbs")));
  // a column inserted before it: the panel keeps track (A becomes B)
  global.onChanged({ changeType: "ColumnInserted", worksheetId: "Lista", address: "Lista!A:A" }); await wait();
  console.log("   after column insert:", T("btnRehide"));
  assert.ok(/coluna B/.test(T("btnRehide")));
  global.log = [];
  d.getElementById("btnRehide").click(); await wait(); await wait();
  assert.ok(global.log.includes("colHidden=true Lista!B:B"));
  global.hiddenCols = [];
  global.active = "Lista!D3"; d.getElementById("btnUse").click(); await wait(); await wait(); await wait();
  // going to a cell, and the message for a hidden sheet
  global.selected = null; d.getElementById("cellAddr").click(); await wait(); await wait();
  assert.strictEqual(global.selected, "Lista!D3");
  // hidden sheet: shown while tracing, hidden again with "ocultar de novo"
  global.hiddenSheets = { Lista: "Hidden" }; global.selected = null;
  d.getElementById("cellAddr").click(); await wait(); await wait(); await wait();
  console.log("15 hidden sheet:", global.selected, T("btnRehide"));
  assert.strictEqual(global.selected, "Lista!D3");
  assert.ok(!global.hiddenSheets.Lista);
  d.getElementById("btnRehide").click(); await wait(); await wait();
  assert.strictEqual(global.hiddenSheets.Lista, "Hidden");
  // workbook structure protected: clear message, nothing selected
  global.lockStructure = true; global.selected = null;
  d.getElementById("cellAddr").click(); await wait(); await wait(); await wait();
  console.log("   protected:", T("msg"));
  assert.strictEqual(global.selected, null);
  assert.ok(/protegida/.test(T("msg")));
  global.lockStructure = false;
  // "very hidden" sheets are not shown
  global.hiddenSheets = { Lista: "VeryHidden" }; global.selected = null;
  d.getElementById("cellAddr").click(); await wait(); await wait(); await wait();
  console.log("   very hidden:", T("msg"));
  assert.strictEqual(global.selected, null);
  assert.strictEqual(global.hiddenSheets.Lista, "VeryHidden");
  assert.ok(/muito oculta/.test(T("msg")));
  global.hiddenSheets = {};
  clearInterval(repeatWatch);
  console.log("  repeated sentences:", [...repeats]);
  assert.strictEqual(repeats.size, 0);
  console.log("UI mock tests passed.");
})().catch(e => { console.error("FAILED", e); process.exit(1); });
