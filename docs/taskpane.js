/*
 * taskpane.js: the side panel of the "Rastreador de Fórmulas" add-in (version 4.1).
 * Reads the workbook through the official Excel JavaScript API (Office.js) and never
 * sends its data anywhere. It writes to the workbook only when you ask: "Aplicar" in
 * the formula editor, and the optional lilac highlight (a temporary conditional format).
 *
 * Model:
 * - S.path (breadcrumb): cells walked through; the last one is the cell being analyzed.
 * - "De onde vem": a tree that follows the formula (function > arguments > references),
 *   with the result of every piece.
 * - "Para onde vai": list of the cells that use the analyzed cell (one per row).
 * - Moving the highlight (mouse or arrows) also selects the matching cells in Excel.
 */
(function () {
  "use strict";
  var F = window.FormulaParser, E = window.FormulaEvaluator;
  var PAGE = 50, MAX_EXPAND = 2000, MAX_INFO = 1000, FILTER_FROM = 15, MAX_CHILD_CELLS = 200;
  var SYNC_DELAY = 250;   // ms before Excel follows the highlight (avoids flicker when holding an arrow)
  var MAX_INDENT = 7;

  var S = {
    path: [], tab: "prec", follow: false, hasDeps: false, suppressUntil: 0, selTimer: null, syncTimer: null,
    busy: 0, level: null, limit: PAGE, sel: -1, filter: "", renderId: 0, rows: [],
    dec: null, grp: null, fnMap: null
  };

  // ---------- helpers ----------
  function $(id) { return document.getElementById(id); }
  function key(ref) { return ref.sheet + "!" + ref.address; }
  function cur() { return S.path[S.path.length - 1]; }
  function label(ref, sheet) { return (ref.sheet === sheet ? "" : F.quoteSheet(ref.sheet) + "!") + ref.address; }
  function fullLabel(ref) { return F.quoteSheet(ref.sheet) + "!" + ref.address; }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
  function showMsg(text, isErr) { var m = $("msg"); m.textContent = text; m.className = "msg" + (isErr ? " err" : ""); }
  function hideMsg() { $("msg").className = "msg hidden"; }
  function busy(on) { S.busy += on ? 1 : -1; $("loading").classList.toggle("hidden", S.busy <= 0); }
  function friendlyError(e) { return "Algo deu errado ao ler a planilha: " + ((e && (e.message || e.code)) || String(e)); }

  /** Number in the computer's format (decimal and thousands separators from Excel/Windows). */
  function fmtNum(n) {
    if (typeof n !== "number" || !isFinite(n)) return String(n);
    var a = Math.abs(n), dec = a >= 1000 ? 2 : a >= 1 ? 4 : 6;
    var s = Math.abs(Number(n.toPrecision(15))).toFixed(dec);
    if (s.indexOf(".") >= 0) s = s.replace(/0+$/, "").replace(/\.$/, "");
    var parts = s.split(".");
    var ds = S.dec || ",", gs = S.grp || ".";
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, gs);
    return (n < 0 ? "-" : "") + parts[0] + (parts[1] ? ds + parts[1] : "");
  }
  function fmtRes(r) {
    if (!r) return "";
    switch (r.t) {
      case "num": return fmtNum(r.v);
      case "str": return "\"" + r.v + "\"";
      case "bool": return r.v ? "TRUE" : "FALSE";
      case "err": return r.v;
      case "empty": return "(vazia)";
      default: return "—";
    }
  }

  // ---------- keyboard shortcuts in Excel (need the manifest with shared runtime) ----------
  function shortcut(tab) {
    return function () {
      var show = Office.addin && Office.addin.showAsTaskpane ? Office.addin.showAsTaskpane() : Promise.resolve();
      return Promise.resolve(show).then(function () {
        if (S.ready) analyzeSelection(tab); else S.pendingTab = tab;
      }).catch(function (e) { return e && e.code; });
    };
  }
  try {
    if (window.Office && Office.actions && Office.actions.associate) {
      Office.actions.associate("RastrearDeOndeVem", shortcut("prec"));
      Office.actions.associate("RastrearParaOndeVai", shortcut("dep"));
    }
  } catch (e) { /* older manifest: no shortcuts */ }

  // ---------- startup ----------
  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Excel) { showMsg("Este suplemento funciona apenas no Excel.", true); return; }
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.12")) {
      showMsg("Esta versão do Excel é antiga demais para o rastreamento de precedentes. Use o Microsoft 365 atualizado.", true);
      return;
    }
    S.hasDeps = Office.context.requirements.isSetSupported("ExcelApi", "1.15");
    S.ready = true;
    $("btnUse").onclick = function () { analyzeSelection("prec"); };
    $("btnEdit").onclick = function () { openEditor(); };
    $("btnApply").onclick = applyEdit;
    $("btnCancel").onclick = closeEditor;
    $("btnUndo").onclick = undoEdit;
    $("editBox").addEventListener("keydown", function (e) {
      e.stopPropagation();  // arrows move the text cursor here, not the tree
      if (e.key === "Enter" && (e.ctrlKey || !e.shiftKey)) { e.preventDefault(); applyEdit(); }
      if (e.key === "Escape") { e.preventDefault(); closeEditor(); }
    });
    $("chkFollow").onchange = function (e) { S.follow = e.target.checked; if (S.follow) analyzeSelection(); };
    $("chkPaint").onchange = function (e) {
      S.paint = e.target.checked;
      if (!S.paint) unpaintAll();
      else if (S.rows[S.sel]) goTo(S.rows[S.sel].refs);
    };
    unpaintAll(true); // remove leftovers from an earlier session (lilac fill and old v3/v4 outlines)
    $("tabPrec").onclick = function () { setTab("prec"); };
    $("tabDep").onclick = function () { setTab("dep"); };
    $("filter").oninput = function (e) { S.filter = e.target.value.trim().toLowerCase(); S.limit = PAGE; S.sel = -1; renderList(); };
    document.addEventListener("keydown", onKey);
    Excel.run(function (ctx) {
      ctx.workbook.onSelectionChanged.add(onSelectionChanged);
      return ctx.sync();
    }).catch(function () { /* optional */ });
    loadCulture().then(function () { analyzeSelection(S.pendingTab || "prec"); S.pendingTab = null; });
  });

  function loadCulture() {
    var fallback = function () {
      try {
        var parts = new Intl.NumberFormat(navigator.language).formatToParts(12345.6);
        parts.forEach(function (p) { if (p.type === "decimal") S.dec = p.value; if (p.type === "group") S.grp = p.value; });
      } catch (e) { /* keep defaults */ }
    };
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.11")) { fallback(); return Promise.resolve(); }
    return Excel.run(function (ctx) {
      var nf = ctx.application.cultureInfo.numberFormat;
      nf.load("numberDecimalSeparator,numberGroupSeparator");
      return ctx.sync().then(function () { S.dec = nf.numberDecimalSeparator; S.grp = nf.numberGroupSeparator; });
    }).catch(fallback);
  }

  function onSelectionChanged() {
    if (!S.follow || Date.now() < S.suppressUntil) return;
    clearTimeout(S.selTimer);
    S.selTimer = setTimeout(analyzeSelection, 300);
  }

  // ---------- Excel reads ----------
  function analyzeSelection(tab) {
    busy(true);
    Excel.run(function (ctx) {
      var cell = ctx.workbook.getActiveCell();
      cell.load("address");
      return ctx.sync().then(function () { return F.parseFullAddress(cell.address); });
    }).then(function (ref) {
      busy(false);
      S.path = [{ sheet: ref.sheet, address: ref.address }];
      S.tab = tab === "dep" ? "dep" : "prec";
      loadLevel();
    }).catch(function (e) { busy(false); showMsg(friendlyError(e), true); });
  }

  function fetchInfos(items) {
    if (!items.length) return Promise.resolve([]);
    return Excel.run(function (ctx) {
      var ranges = items.map(function (it) {
        var r = ctx.workbook.worksheets.getItem(it.sheet).getRange(it.address);
        r.load("cellCount");
        return r;
      });
      var extra = [];
      return ctx.sync().then(function () {
        ranges.forEach(function (r, i) {
          if (r.cellCount === 1) r.load("formulas,formulasLocal,text,values,valueTypes");
          else {
            var sum = ctx.workbook.functions.sum(r); sum.load("value,error");
            var cnt = ctx.workbook.functions.count(r); cnt.load("value,error");
            var cnta = ctx.workbook.functions.countA(r); cnta.load("value,error");
            extra[i] = { sum: sum, cnt: cnt, cnta: cnta };
          }
        });
        return ctx.sync();
      }).then(function () {
        return items.map(function (it, i) {
          var r = ranges[i];
          var info = { sheet: it.sheet, address: it.address, cells: r.cellCount };
          if (r.cellCount === 1) {
            var f = r.formulas[0][0];
            info.isFormula = typeof f === "string" && f.charAt(0) === "=";
            info.formula = info.isFormula ? f : null;
            info.formulaLocal = info.isFormula ? (r.formulasLocal ? r.formulasLocal[0][0] : F.toSemicolons(f)) : null;
            info.text = r.text[0][0];
            info.value = r.values[0][0];
            info.valueType = r.valueTypes[0][0];
          } else {
            var x = extra[i];
            info.sum = x.sum.error ? null : x.sum.value;
            info.count = x.cnt.error ? null : x.cnt.value;
            info.countA = x.cnta.error ? null : x.cnta.value;
          }
          return info;
        });
      });
    });
  }

  function fetchLinks(ref, dir) {
    if (dir === "dep" && !S.hasDeps) return Promise.resolve([]);
    return Excel.run(function (ctx) {
      var r = ctx.workbook.worksheets.getItem(ref.sheet).getRange(ref.address);
      var w = dir === "prec" ? r.getDirectPrecedents() : r.getDirectDependents();
      w.load("addresses");
      return ctx.sync().then(function () {
        var out = [], seen = {};
        w.addresses.forEach(function (group) {
          F.splitAddressList(group).forEach(function (a) {
            var p = F.parseFullAddress(a, ref.sheet);
            if (!seen[key(p)]) { seen[key(p)] = 1; out.push(p); }
          });
        });
        return out;
      });
    }).catch(function (e) {
      if (e && e.code === "ItemNotFound") return [];
      throw e;
    });
  }

  function resolveNames(nameTokens, sheet) {
    if (!nameTokens.length) return Promise.resolve([]);
    return Excel.run(function (ctx) {
      var list = nameTokens.map(function (t) {
        var local = ctx.workbook.worksheets.getItem(t.sheet || sheet).names.getItemOrNullObject(t.name);
        var global = ctx.workbook.names.getItemOrNullObject(t.name);
        local.load("type,formula,value"); global.load("type,formula,value");
        return { t: t, local: local, global: global };
      });
      return ctx.sync().then(function () {
        list.forEach(function (x) {
          x.item = !x.local.isNullObject ? x.local : (!x.global.isNullObject ? x.global : null);
          if (x.item && x.item.type === "Range") { x.range = x.item.getRangeOrNullObject(); x.range.load("address"); }
        });
        return ctx.sync();
      }).then(function () {
        return list.map(function (x) {
          var res = { token: x.t, exists: !!x.item };
          if (x.item) {
            res.formula = x.item.formula;
            if (x.range && !x.range.isNullObject) res.ref = F.parseFullAddress(x.range.address);
            else res.value = x.item.value;
          }
          return res;
        });
      });
    });
  }

  /** Lets Excel compute one function, e.g. ROUND or AVERAGE, through Office.js "functions". */
  function callExcel(name, args) {
    return callExcelOnce(name, args).catch(function () {
      return new Promise(function (r) { setTimeout(r, 150); }).then(function () { return callExcelOnce(name, args); });
    });
  }
  function buildFnMap(fns) {
    var map = {};
    function consider(k) {
      try {
        if (k !== "constructor" && k.charAt(0) !== "_" && typeof fns[k] === "function") map[k.toLowerCase()] = k;
      } catch (e) { /* some properties of Office objects cannot be read: skip them */ }
    }
    for (var o = fns; o && o !== Object.prototype; o = Object.getPrototypeOf(o)) {
      try { Object.getOwnPropertyNames(o).forEach(consider); } catch (e) { /* skip */ }
    }
    try { for (var k2 in fns) consider(k2); } catch (e) { /* skip */ }
    return map;
  }
  function callExcelOnce(name, args) {
    return Excel.run(function (ctx) {
      var fns = ctx.workbook.functions;
      if (!S.fnMap) S.fnMap = buildFnMap(fns);
      var method = S.fnMap[name.toLowerCase().replace(/\./g, "_")];
      if (!method || ["load", "tojson", "track", "untrack", "set"].indexOf(method.toLowerCase()) >= 0) return { t: "unknown" };
      var real = args.map(function (a) {
        return a.range ? ctx.workbook.worksheets.getItem(a.range.sheet).getRange(a.range.address) : a.value;
      });
      var res = fns[method].apply(fns, real);
      res.load("value,error");
      return ctx.sync().then(function () {
        if (res.error) return { t: "err", v: res.error };
        var v = res.value;
        if (typeof v === "number") return { t: "num", v: v };
        if (typeof v === "string") return { t: "str", v: v };
        if (typeof v === "boolean") return { t: "bool", v: v };
        return { t: "unknown" };
      });
    });
  }

  /** Selects one or more ranges in Excel (those on the first sheet involved). */
  function goTo(refs) {
    if (!refs) return Promise.resolve();
    if (!Array.isArray(refs)) refs = [refs];
    if (!refs.length) return Promise.resolve();
    var sheet = refs[0].sheet;
    var addrs = [], seen = {};
    refs.forEach(function (r) { if (r.sheet === sheet && !seen[r.address]) { seen[r.address] = 1; addrs.push(r.address); } });
    S.suppressUntil = Date.now() + 1200;
    var changedSheet = S.excelSheet && S.excelSheet !== sheet;
    return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets.getItem(sheet);
      ws.activate();
      if (addrs.length === 1) ws.getRange(addrs[0]).select();
      else ws.getRanges(addrs.join(",")).select();
      return ctx.sync();
    }).then(function () {
      S.excelSheet = sheet;
      // Changing the sheet can pull the keyboard to the grid: try to bring it back to the panel
      if (changedSheet) refocus();
      return S.paint ? paint(sheet, addrs) : null;
    }).catch(function (e) { showMsg(friendlyError(e), true); });
  }
  function refocus() {
    var a = document.activeElement;
    if (a && (a.id === "editBox" || a.id === "filter")) return;
    try { window.focus(); $("list").focus({ preventScroll: true }); } catch (e) { /* best effort */ }
    setTimeout(function () { try { if (document.activeElement !== $("editBox")) $("list").focus({ preventScroll: true }); } catch (e) { /* */ } }, 120);
  }

  // ---------- optional lilac highlight on the cells being looked at ----------
  // A temporary conditional format (light lilac fill) on the cells in focus. It does not
  // block clicks and does not change the cells' own formats; it is removed when the
  // highlight moves, when the option is unchecked, and when the panel opens again.
  // The rule is recognized by a marker inside its formula.
  var PAINT_MARK = "RastreadorDestaque", PAINT_COLOR = "#E4D7F5";
  var PAINT_RULE = '="' + PAINT_MARK + '"<>""';
  S.paintSheets = {};
  function clearFill(ctx, sheetNames) {
    var colls = sheetNames.map(function (n) {
      var c = ctx.workbook.worksheets.getItem(n).getRange().conditionalFormats;
      c.load("items/type");
      return c;
    });
    return ctx.sync().then(function () {
      var customs = [];
      colls.forEach(function (c) { c.items.forEach(function (cf) { if (cf.type === "Custom") { cf.custom.rule.load("formula"); customs.push(cf); } }); });
      return ctx.sync().then(function () {
        customs.forEach(function (cf) { if ((cf.custom.rule.formula || "").indexOf(PAINT_MARK) >= 0) cf.delete(); });
        return ctx.sync();
      });
    });
  }
  function paintable() { return Office.context.requirements.isSetSupported("ExcelApi", "1.6"); }
  function paint(sheet, addrs) {
    if (!paintable()) return Promise.resolve();
    var sheets = Object.keys(S.paintSheets);
    return Excel.run(function (ctx) {
      return (sheets.length ? clearFill(ctx, sheets) : ctx.sync()).then(function () {
        S.paintSheets = {};
        if (!S.paint) return null;
        var ws = ctx.workbook.worksheets.getItem(sheet);
        addrs.slice(0, 30).forEach(function (a) {
          var cf = ws.getRange(a).conditionalFormats.add(Excel.ConditionalFormatType.custom);
          cf.custom.rule.formula = PAINT_RULE;
          cf.custom.format.fill.color = PAINT_COLOR;
          try { cf.priority = 0; } catch (e) { /* optional */ }
        });
        S.paintSheets[sheet] = 1;
        return ctx.sync();
      });
    }).catch(function () { /* highlight is optional */ });
  }
  /** Removes the lilac fill. With everywhere=true, looks on every sheet (startup), and also
   *  removes the purple outline shapes that versions 3.1 and 4 could leave behind. */
  function unpaintAll(everywhere) {
    if (!paintable()) return Promise.resolve();
    return Excel.run(function (ctx) {
      var sheets = ctx.workbook.worksheets;
      sheets.load("items/name");
      return ctx.sync().then(function () {
        var names = everywhere ? sheets.items.map(function (w) { return w.name; }) : Object.keys(S.paintSheets);
        return names.length ? clearFill(ctx, names) : null;
      }).then(function () {
        S.paintSheets = {};
        if (!everywhere || !Office.context.requirements.isSetSupported("ExcelApi", "1.9")) return null;
        var colls = sheets.items.map(function (ws) { var c = ws.shapes; c.load("items/name"); return c; });
        return ctx.sync().then(function () {
          colls.forEach(function (c) { c.items.forEach(function (sh) { if (sh.name.indexOf(PAINT_MARK + "_") === 0) sh.delete(); }); });
          return ctx.sync();
        });
      });
    }).catch(function () { /* optional */ });
  }
  function syncSoon(refs) {
    clearTimeout(S.syncTimer);
    S.syncTimer = setTimeout(function () { goTo(refs); }, SYNC_DELAY);
  }

  // ---------- navigation ----------
  function drill(ref) { S.path.push({ sheet: ref.sheet, address: ref.address }); loadLevel(null, true); }
  function upTo(index) {
    if (index < 0 || index >= S.path.length - 1) return;
    var leaving = S.path[index + 1];
    S.path = S.path.slice(0, index + 1);
    loadLevel(leaving, true);
  }
  function setTab(tab) {
    if (tab === "dep" && !S.hasDeps) return;
    S.tab = tab; S.limit = PAGE; S.sel = -1; S.filter = ""; $("filter").value = "";
    renderTabs(); renderList();
    if (S.rows.length) select(0, false);
  }

  /** Loads the analyzed cell. navigated=true when reached by entering/going back: then the
   *  tab stays as it is and Excel goes to the highlighted item. */
  function loadLevel(focusRef, navigated) {
    var ref = cur();
    if (!ref) return;
    var myId = ++S.renderId;
    hideMsg(); busy(true);
    S.limit = PAGE; S.sel = -1; S.filter = ""; $("filter").value = "";
    renderCrumbs();
    Promise.all([fetchInfos([ref]), fetchLinks(ref, "prec"), fetchLinks(ref, "dep")]).then(function (res) {
      if (myId !== S.renderId) return;
      var info = res[0][0];
      var dep = buildRows(res[2], ref.sheet);
      return Promise.all([
        buildTree(info, res[1]),
        fetchInfos(dep.infoRefs.slice(0, MAX_INFO))
      ]).then(function (x) {
        if (myId !== S.renderId) return;
        var map = {};
        x[1].forEach(function (i) { map[key(i)] = i; });
        S.level = { info: info, tree: x[0], dep: dep, infoMap: map, precCount: x[0] ? x[0].precCount : 0 };
        $("main").classList.remove("hidden");
        renderCard(info);
        if (S.lastEditMsg) { showMsg(S.lastEditMsg, false); S.lastEditMsg = null; }
        // Only on a fresh analysis: a typed value has nothing in "De onde vem", so show "Para onde vai"
        if (!navigated && S.tab === "prec" && !info.isFormula && dep.cellCount > 0) S.tab = "dep";
        if (S.lastUndoKey && S.lastUndoKey !== key(ref)) $("btnUndo").classList.add("hidden");
        else if (S.undo.length) $("btnUndo").classList.remove("hidden");
        renderTabs();
        renderList();
        var idx = -1;
        if (focusRef) S.rows.forEach(function (r, i) { if (idx < 0 && r.ref && key(r.ref) === key(focusRef)) idx = i; });
        if (S.rows.length) select(Math.max(idx, 0), false);
        if (navigated) goTo(S.rows[S.sel] && S.rows[S.sel].refs.length ? S.rows[S.sel].refs : ref);
      });
    }).catch(function (e) { showMsg(friendlyError(e), true); })
      .then(function () { busy(false); });
  }

  // ---------- "De onde vem": the formula tree ----------
  function walkAst(n, fn) {
    if (!n) return;
    fn(n);
    ["inner", "arg", "left", "right", "partial"].forEach(function (k) { if (n[k]) walkAst(n[k], fn); });
    if (n.args) n.args.forEach(function (a) { walkAst(a, fn); });
  }

  /** Builds the tree of the analyzed cell's formula and computes every piece. Null when no formula. */
  function buildTree(info, precAreas) {
    if (!info.isFormula) return Promise.resolve(null);
    var formula = info.formula, sheet = info.sheet;
    var ast = F.parse(formula);
    var refToks = [], nameToks = [];
    walkAst(ast, function (n) {
      if (n.type === "ref") refToks.push(n.tok);
      if (n.type === "name") nameToks.push(n.tok);
    });
    function refOf(tok) {
      var addr = tok.address.replace(/\$/g, "").toUpperCase();
      var ex = F.expandRange(addr, 1);
      return { sheet: tok.sheet || sheet, address: addr, cells: ex ? ex.total : null };
    }
    var seenNames = {};
    var uniqueNames = nameToks.filter(function (t) { var k = t.name.toUpperCase(); if (seenNames[k]) return false; seenNames[k] = 1; return true; });

    return resolveNames(uniqueNames, sheet).then(function (resolved) {
      var nameMap = {};
      resolved.forEach(function (r) { nameMap[r.token.name.toUpperCase()] = r; });
      var refList = [], seen = {};
      refToks.forEach(function (t) { var r = refOf(t); if (!seen[key(r)]) { seen[key(r)] = 1; refList.push({ sheet: r.sheet, address: r.address }); } });
      resolved.forEach(function (r) { if (r.ref && !seen[key(r.ref)]) { seen[key(r.ref)] = 1; refList.push(r.ref); } });
      return fetchInfos(refList).then(function (infos) {
        var infoMap = {};
        infos.forEach(function (i) { infoMap[key(i)] = i; });
        var env = {
          rangeOf: function (tok) {
            var r = refOf(tok), inf = infoMap[key(r)];
            return { sheet: r.sheet, address: r.address, cells: inf ? inf.cells : (r.cells || 2) };
          },
          cell: function (tok) { return Promise.resolve(cellRes(infoMap[key(refOf(tok))])); },
          name: function (tok) {
            var n = nameMap[tok.name.toUpperCase()];
            if (!n || !n.exists) return Promise.resolve({ t: "err", v: "#NAME?" });
            if (n.ref) {
              var inf = infoMap[key(n.ref)];
              if (inf && inf.cells === 1) return Promise.resolve(cellRes(inf));
              return Promise.resolve({ t: "range", ref: n.ref });
            }
            return Promise.resolve(typeof n.value === "number" ? { t: "num", v: n.value } : { t: "unknown" });
          },
          callExcel: callExcel
        };
        return E.evaluate(ast, env).catch(function () { return null; }).then(function () {
          var C = { formula: formula, sheet: sheet, infoMap: infoMap, nameMap: nameMap, refOf: refOf };
          // The first row is the analyzed cell itself. When the formula is a single
          // reference (=DRE!C11) or name, that reference is its one child, so it can be
          // highlighted and entered like any other.
          var core = unwrap(ast);
          var kids = ["func", "bin", "un", "pct"].indexOf(core.type) >= 0 ? childAsts(core) : [ast];
          var root = {
            isRoot: true, ast: ast, parent: null, depth: 0, C: C, kind: "root", expanded: true,
            text: label({ sheet: sheet, address: info.address }, sheet),
            formulaHint: F.toSemicolons(formula), resText: info.text, info: info,
            refs: [{ sheet: sheet, address: info.address }], childAsts: kids, expandable: kids.length > 0
          };
          return childrenOf(root).then(function () {
            // Cells Excel reports as precedents but that are not written in the formula
            var covered = {};
            refList.forEach(function (r) {
              var ex = F.expandRange(r.address, MAX_EXPAND);
              if (ex) ex.cells.forEach(function (c) { covered[r.sheet + "!" + c] = 1; });
              else covered[key(r)] = 1;
            });
            var extra = [], precCount = 0;
            precAreas.forEach(function (a) {
              var ex = F.expandRange(a.address, MAX_EXPAND);
              precCount += ex ? ex.total : 1;
              (ex ? ex.cells : [a.address]).forEach(function (c) {
                if (!covered[a.sheet + "!" + c] && !covered[key(a)]) extra.push({ sheet: a.sheet, address: c });
              });
            });
            return { root: root, precCount: precCount, extra: extra };
          });
        });
      });
    });
  }

  function cellRes(inf) {
    if (!inf) return { t: "unknown" };
    switch (inf.valueType) {
      case "Double": return { t: "num", v: inf.value };
      case "String": return { t: "str", v: inf.value };
      case "Boolean": return { t: "bool", v: inf.value };
      case "Error": return { t: "err", v: inf.text };
      case "Empty": return { t: "empty" };
      default: return { t: "unknown" };
    }
  }

  function unwrap(n) { while (n && n.type === "paren") n = n.inner; return n; }

  /** Wraps an AST node for display: text, result, children, references to select in Excel. */
  function makeNode(ast, parent, depth, C) {
    var node = { ast: ast, parent: parent, depth: depth, expanded: false, C: C };
    node.text = F.nodeText(C.formula, ast);
    node.refs = collectRefs(ast, C);
    var core = unwrap(ast);
    node.kind = core.type;
    if (core.type === "ref") {
      var r = C.refOf(core.tok), inf = C.infoMap[key(r)];
      var single = inf ? inf.cells === 1 : r.cells === 1;
      node.cellRef = single ? { sheet: r.sheet, address: r.address } : null;
      node.rangeRef = single ? null : { sheet: r.sheet, address: r.address };
      node.info = inf;
      node.resText = inf ? describe(inf) : fmtRes(ast.res);
      if (single && inf && inf.isFormula) node.formulaHint = F.toSemicolons(inf.formula);
    } else if (core.type === "name") {
      var nm = C.nameMap[core.tok.name.toUpperCase()];
      if (nm && nm.ref) {
        var inf2 = C.infoMap[key(nm.ref)];
        node.resText = inf2 ? describe(inf2) : fmtRes(ast.res);
        node.nameTarget = nm.ref;
      } else node.resText = nm && nm.exists ? "constante: " + (nm.formula || nm.value) : "nome não encontrado (#NAME?)";
    } else {
      node.resText = fmtRes(ast.res);
    }
    if (core.type === "func" && (core.name === "INDIRECT" || core.name === "OFFSET")) node.dynamic = true;
    if (core.type === "empty") { node.text = "(argumento vazio)"; node.resText = ""; }
    node.childAsts = childAsts(core);
    node.expandable = node.childAsts.length > 0 || !!node.rangeRef || !!node.nameTarget;
    return node;
  }

  function childAsts(n) {
    switch (n.type) {
      case "func": return n.args;
      case "un": case "pct": return [n.arg];
      case "range": return [n.left, n.right];
      case "bin": {
        // a+b+c shows as three children instead of nested pairs
        var out = [];
        (function flat(x) {
          if (x.type === "bin" && x.op === n.op) { flat(x.left); out.push(x.right); }
          else out.push(x);
        })(n);
        return out;
      }
      case "other": return n.partial ? [n.partial] : [];
      default: return [];
    }
  }

  function collectRefs(ast, C) {
    var out = [];
    walkAst(ast, function (n) {
      if (n.type === "ref") { var r = C.refOf(n.tok); out.push({ sheet: r.sheet, address: r.address }); }
      if (n.type === "name") { var nm = C.nameMap[n.tok.name.toUpperCase()]; if (nm && nm.ref) out.push(nm.ref); }
    });
    return out;
  }

  /** Children of a tree node (computed when it is opened). */
  function childrenOf(node) {
    if (node.children) return Promise.resolve(node.children);
    if (node.kind === "extra") {
      return fetchInfos(node.refs.slice(0, MAX_CHILD_CELLS)).then(function (infos) {
        node.children = infos.map(function (inf) { return cellNode(inf, node); });
        return node.children;
      });
    }
    var C = node.C;
    if (node.childAsts && node.childAsts.length) {
      node.children = node.childAsts.map(function (a) { return makeNode(a, node, node.depth + 1, C); });
      return Promise.resolve(node.children);
    }
    var target = node.rangeRef || node.nameTarget;
    var ex = target && F.expandRange(target.address, MAX_CHILD_CELLS);
    if (!ex) { node.children = []; return Promise.resolve([]); }
    var cells = ex.cells.map(function (c) { return { sheet: target.sheet, address: c }; });
    return fetchInfos(cells).then(function (infos) {
      node.children = infos.map(function (inf) { return cellNode(inf, node); });
      if (ex.total > ex.cells.length) node.children.push({ note: "… e mais " + fmtNum(ex.total - ex.cells.length) + " células (não listadas)", depth: node.depth + 1, parent: node, refs: [] });
      return node.children;
    });
  }

  function cellNode(inf, parent) {
    var r = { sheet: inf.sheet, address: inf.address };
    return {
      parent: parent, depth: parent.depth + 1, text: label(r, cur().sheet), resText: describe(inf),
      formulaHint: inf.isFormula ? F.toSemicolons(inf.formula) : "", info: inf, cellRef: r, refs: [r],
      kind: "ref", childAsts: [], expandable: false
    };
  }

  function describe(info) {
    if (!info) return "";
    if (info.cells === 1) return info.text === "" ? "(vazia)" : info.text;
    var parts = [fmtNum(info.cells) + " células"];
    if (info.count) parts.push("soma " + fmtNum(info.sum));
    else if (info.countA) parts.push(fmtNum(info.countA) + " preenchidas");
    return parts.join(" · ");
  }

  // ---------- "Para onde vai": list ----------
  function buildRows(areas, currentSheet) {
    var bySheet = {}, order = [];
    areas.forEach(function (a) { if (!bySheet[a.sheet]) { bySheet[a.sheet] = []; order.push(a.sheet); } bySheet[a.sheet].push(a); });
    order.sort(function (x, y) { return (x === currentSheet ? -1 : 0) - (y === currentSheet ? -1 : 0); });
    var rows = [], infoRefs = [], cellCount = 0;
    order.forEach(function (sheet) {
      var sheetRows = [], sheetCells = 0;
      bySheet[sheet].forEach(function (a) {
        var ex = F.expandRange(a.address, MAX_EXPAND);
        if (ex && ex.total === 1) { sheetRows.push({ kind: "cell", ref: a }); infoRefs.push(a); sheetCells++; }
        else {
          var g = { kind: "group", ref: a, total: ex ? ex.total : null, listed: ex ? ex.cells.length : 0 };
          sheetRows.push(g); infoRefs.push(a);
          if (ex) {
            ex.cells.forEach(function (c) { var r = { sheet: sheet, address: c }; sheetRows.push({ kind: "cell", ref: r, inGroup: g }); infoRefs.push(r); });
            sheetCells += ex.total;
          }
        }
      });
      rows.push({ kind: "sheet", sheet: sheet, count: sheetCells });
      rows = rows.concat(sheetRows);
      cellCount += sheetCells;
    });
    return { rows: rows, infoRefs: infoRefs, cellCount: cellCount, sheets: order.length };
  }

  // ---------- rendering ----------
  function renderCrumbs() {
    var nav = $("crumbs");
    nav.innerHTML = "";
    S.path.forEach(function (ref, i) {
      if (i > 0) nav.appendChild(el("span", "sep", "›"));
      var isCur = i === S.path.length - 1;
      var b = el("button", "crumb" + (isCur ? " cur" : ""), i === 0 ? fullLabel(ref) : label(ref, S.path[i - 1].sheet));
      b.title = isCur ? "Célula em análise" : "Voltar para " + fullLabel(ref);
      if (!isCur) b.onclick = function () { upTo(i); };
      nav.appendChild(b);
    });
  }

  function renderTabs() {
    var L = S.level;
    $("tabPrec").classList.toggle("active", S.tab === "prec");
    $("tabDep").classList.toggle("active", S.tab === "dep");
    $("tabDep").disabled = !S.hasDeps;
    if (!S.hasDeps) $("tabDep").title = "Esta versão do Excel não informa dependentes aos suplementos (precisa do Microsoft 365 atualizado).";
    $("cntPrec").textContent = L ? "(" + (L.precCount || 0) + ")" : "";
    $("cntDep").textContent = L && S.hasDeps ? "(" + L.dep.cellCount + ")" : "";
  }

  function renderList() {
    var list = $("list");
    list.innerHTML = "";
    $("preview").textContent = "";
    S.rows = [];
    if (!S.level) return;
    if (S.tab === "prec") renderTree(list); else renderDeps(list);
  }

  function renderTree(list) {
    var L = S.level;
    $("filter").classList.add("hidden");
    if (!L.tree) {
      var empty = L.info.valueType === "Empty" ? "Nenhuma: a célula está vazia." : "Nenhuma: a célula não tem fórmula, é um valor digitado (input).";
      if (S.hasDeps && L.dep.cellCount) empty += " Em \"Para onde vai\" (tecla Tab) você vê " + (L.dep.cellCount === 1 ? "a célula que a usa." : "as " + L.dep.cellCount + " células que a usam.");
      list.appendChild(el("div", "empty", empty));
      return;
    }
    var visible = [];
    function walk(n) { visible.push(n); if (n.expanded && n.children) n.children.forEach(walk); }
    walk(L.tree.root);
    if (L.tree.extra.length) {
      if (!L.tree.extraNode) {
        L.tree.extraNode = { depth: 0, text: "Outras células usadas (detectadas pelo Excel)", resText: L.tree.extra.length + " células", refs: L.tree.extra, expandable: true, childAsts: [], kind: "extra" };
      }
      walk(L.tree.extraNode);
    }
    visible.forEach(function (n) { list.appendChild(treeRow(n)); });
  }

  function treeRow(n) {
    var row = el("div", "row trow" + (n.isRoot ? " root" : "") + (n.note ? " note" : ""));
    row.style.paddingLeft = (4 + Math.min(n.depth, MAX_INDENT) * 14) + "px";
    var tg = el("span", "tg", n.expandable ? (n.expanded ? "▾" : "▸") : "");
    tg.onclick = function (e) { e.stopPropagation(); toggle(n); };
    row.appendChild(tg);
    if (n.note) { row.appendChild(el("span", "f", n.note)); return row; }
    var txt = el("span", "x" + (n.dynamic ? " dyn" : ""), n.text);
    row.title = n.text + (n.formulaHint ? "\n" + n.formulaHint : "") + (n.resText ? "\n→ " + n.resText : "");
    row.appendChild(txt);
    if (n.formulaHint) row.appendChild(el("span", "f", n.formulaHint));
    var isInput = n.info && n.info.cells === 1 && !n.info.isFormula && n.info.valueType !== "Empty";
    if (isInput) row.appendChild(el("span", "tag", "input"));
    var cyclic = n.cellRef && S.path.some(function (p) { return key(p) === key(n.cellRef); });
    if (cyclic) row.appendChild(el("span", "tag cyc", "já na trilha"));
    row.appendChild(el("span", "v", n.resText));
    var canDrill = !!(n.cellRef && !cyclic && n.info && n.info.cells === 1 && !n.isRoot);
    var go = el("button", "go" + (canDrill ? "" : " off"), "›");
    go.title = isInput ? "Entrar nesta célula: em \"Para onde vai\" você vê onde mais ela é usada" : "Entrar nesta célula (ela passa a ser a célula analisada)";
    go.onclick = function (e) { e.stopPropagation(); if (canDrill) drill(n.cellRef); };
    row.appendChild(go);
    addRow(row, { kind: "tree", node: n, refs: n.refs, ref: n.cellRef || (n.refs && n.refs[0]), canDrill: canDrill });
    row.ondblclick = function () { if (canDrill) drill(n.cellRef); else toggle(n); };
    return row;
  }

  function toggle(n) {
    if (!n.expandable) return Promise.resolve();
    if (n.expanded) { n.expanded = false; rerenderAt(n); return Promise.resolve(); }
    busy(true);
    return childrenOf(n).then(function () {
      n.expanded = true;
      rerenderAt(n);
    }).catch(function (e) { showMsg(friendlyError(e), true); }).then(function () { busy(false); });
  }

  function rerenderAt(node) {
    renderList();
    var idx = 0;
    S.rows.forEach(function (r, i) { if (r.node === node) idx = i; });
    select(idx, false);
  }

  function renderDeps(list) {
    var L = S.level, data = L.dep;
    $("filter").classList.toggle("hidden", data.cellCount < FILTER_FROM && !S.filter);
    if (!S.hasDeps) { list.appendChild(el("div", "empty", "Esta versão do Excel não informa dependentes aos suplementos.")); return; }
    if (!data.rows.length) { list.appendChild(el("div", "empty", "Nenhuma célula usa esta. Tab volta para \"De onde vem\".")); return; }
    var shown = 0, hidden = 0, pendingSheet = null, pendingGroup = null, curSheet = cur().sheet;
    data.rows.forEach(function (row) {
      if (row.kind === "sheet") { pendingSheet = row; return; }
      var info = L.infoMap[key(row.ref)];
      if (row.kind === "group") {
        pendingGroup = row;
        if (S.filter && !matches(row, info)) return;
        flushSheet(); appendGroup(row); pendingGroup = null;
        return;
      }
      if (!matches(row, info)) return;
      if (shown >= S.limit) { hidden++; return; }
      flushSheet();
      if (row.inGroup && pendingGroup === row.inGroup) { appendGroup(row.inGroup); pendingGroup = null; }
      appendCell(row, info);
      shown++;
    });
    if (hidden) {
      var more = el("button", "more", "Mostrar mais " + Math.min(PAGE, hidden) + " (restam " + hidden + ")");
      more.onclick = function () { S.limit += PAGE; renderList(); };
      list.appendChild(more);
    }
    if (!S.rows.length) list.appendChild(el("div", "empty", "Nada encontrado com esse filtro."));

    function flushSheet() {
      if (!pendingSheet) return;
      if (data.sheets > 1 || pendingSheet.sheet !== curSheet) list.appendChild(el("div", "sheet-h", pendingSheet.sheet + " (" + pendingSheet.count + ")"));
      pendingSheet = null;
    }
    function appendGroup(g) {
      var info = L.infoMap[key(g.ref)];
      var row = el("div", "row group");
      row.appendChild(el("span", "a", g.ref.address));
      row.appendChild(el("span", "f", ""));
      var txt = g.total == null ? "intervalo inteiro (não listado)" : describe(info) || fmtNum(g.total) + " células";
      if (g.total != null && g.listed < g.total) txt += " · listadas " + g.listed;
      row.appendChild(el("span", "v", txt));
      row.appendChild(el("button", "go off", "›"));
      addRow(row, { kind: "group", ref: g.ref, refs: [g.ref], info: info });
      list.appendChild(row);
    }
    function appendCell(r, info) {
      var isInput = info && !info.isFormula && info.valueType !== "Empty";
      var cyclic = S.path.some(function (p) { return key(p) === key(r.ref); });
      var canDrill = !cyclic;
      var row = el("div", "row" + (r.inGroup ? " in-group" : "") + (isInput ? " input" : ""));
      row.appendChild(el("span", "a", r.inGroup ? r.ref.address : label(r.ref, curSheet)));
      row.appendChild(el("span", "f", info && info.isFormula ? F.toSemicolons(info.formula) : ""));
      if (isInput) row.appendChild(el("span", "tag", "input"));
      if (cyclic) row.appendChild(el("span", "tag cyc", "já na trilha"));
      row.appendChild(el("span", "v", info ? describe(info) : ""));
      var go = el("button", "go" + (canDrill ? "" : " off"), "›");
      go.title = "Entrar: ver para onde esta célula vai";
      go.onclick = function (e) { e.stopPropagation(); if (canDrill) drill(r.ref); };
      row.appendChild(go);
      row.ondblclick = function () { if (canDrill) drill(r.ref); };
      addRow(row, { kind: "cell", ref: r.ref, refs: [r.ref], info: info, canDrill: canDrill });
      list.appendChild(row);
    }
  }

  function matches(row, info) {
    if (!S.filter) return true;
    var hay = (row.ref.sheet + "!" + row.ref.address + " " + (info && info.formula ? F.toSemicolons(info.formula) : "") + " " + (info && info.text ? info.text : "")).toLowerCase();
    return hay.indexOf(S.filter) >= 0;
  }

  function addRow(rowEl, model) {
    var idx = S.rows.length;
    model.el = rowEl;
    S.rows.push(model);
    rowEl.onclick = function () { select(idx, true); $("list").focus(); };
  }

  function select(idx, navigateNow) {
    var rows = S.rows;
    if (!rows.length) return;
    idx = Math.max(0, Math.min(rows.length - 1, idx));
    if (S.sel >= 0 && rows[S.sel]) rows[S.sel].el.classList.remove("sel");
    S.sel = idx;
    var r = rows[idx];
    r.el.classList.add("sel");
    if (r.el.scrollIntoView) r.el.scrollIntoView({ block: "nearest" });
    $("preview").textContent = previewText(r);
    highlightFormula(r);
    if (navigateNow) goTo(r.refs);
  }

  /** Marks, in the formula at the top, the piece that is highlighted in the tree. */
  function highlightFormula(r) {
    var n = r && r.kind === "tree" ? r.node : null;
    while (n && !n.ast) n = n.parent;
    var a = n && !n.isRoot ? n.ast : null;
    (S.fspans || []).forEach(function (sp) {
      sp.el.classList.toggle("hl", !!a && sp.start >= a.start && sp.end <= a.end);
    });
  }

  function previewText(r) {
    if (r.kind === "tree") {
      var n = r.node;
      return n.text + (n.formulaHint ? "  " + n.formulaHint : "") + (n.resText ? "  →  " + n.resText : "");
    }
    if (r.info && r.info.isFormula) return fullLabel(r.ref) + "  " + F.toSemicolons(r.info.formula) + "  →  " + describe(r.info);
    return fullLabel(r.ref) + "  =  " + describe(r.info);
  }

  /** Moves the highlight; Excel follows a moment later. */
  function moveTo(idx) {
    var before = S.sel;
    select(idx, false);
    if (S.sel !== before && S.rows[S.sel]) syncSoon(S.rows[S.sel].refs);
  }

  function onKey(e) {
    if (!S.level) return;
    var t = e.target, tag = t && t.tagName;
    // On buttons, links and the editor, Tab and Enter keep their normal behavior
    if (tag === "TEXTAREA" || (tag === "INPUT" && t.id !== "filter")) return;
    if ((tag === "BUTTON" || tag === "A") && (e.key === "Tab" || e.key === "Enter" || e.key === " ")) return;
    var inFilter = t && t.id === "filter";
    var r = S.rows[S.sel];
    switch (e.key) {
      case "ArrowDown": e.preventDefault(); if (inFilter) $("list").focus(); moveTo(S.sel + 1); break;
      case "ArrowUp": e.preventDefault(); moveTo(S.sel - 1); break;
      case "ArrowRight":
        if (inFilter || !r) return;
        e.preventDefault();
        if (r.kind === "tree") {
          var n = r.node;
          if (n.expandable && !n.expanded) toggle(n);
          else if (n.expandable && n.expanded && n.children && n.children.length) moveTo(S.sel + 1);
          else if (r.canDrill) drill(n.cellRef);
        } else if (r.canDrill) drill(r.ref);
        break;
      case "ArrowLeft":
        if (inFilter) return;
        e.preventDefault();
        if (r && r.kind === "tree") {
          var m = r.node;
          if (m.isRoot && S.path.length > 1) { upTo(S.path.length - 2); return; }  // ← on the cell row goes straight back
          if (m.expanded) { toggle(m); return; }
          if (m.parent) {
            var pi = -1;
            S.rows.forEach(function (x, i) { if (x.node === m.parent) pi = i; });
            if (pi >= 0) { moveTo(pi); return; }
          }
        }
        upTo(S.path.length - 2);
        break;
      case "Backspace":
        if (inFilter) return;
        e.preventDefault(); upTo(S.path.length - 2); break;
      case "Enter":
        e.preventDefault(); if (r) goTo(r.refs); break;
      case "Tab":
        e.preventDefault(); setTab(S.tab === "prec" ? "dep" : "prec"); break;
    }
  }

  // ---------- editing a formula (only when you click Aplicar) ----------
  S.undo = [];
  function openEditor(selectRef) {
    var info = S.level && S.level.info;
    if (!info || !info.isFormula) return;
    $("editPane").classList.remove("hidden");
    $("formulaBox").classList.add("hidden");
    $("btnEdit").classList.add("hidden");
    $("editBefore").textContent = info.formulaLocal;
    var box = $("editBox");
    box.value = info.formulaLocal;
    box.focus();
    if (selectRef) {
      // select the clicked reference inside the text, so typing replaces it
      var toks = F.tokenize(info.formulaLocal).filter(function (t) { return t.type === "ref"; });
      var want = selectRef.toUpperCase();
      var hit = toks.filter(function (t) { return ((t.sheet ? t.sheet + "!" : "") + t.address.replace(/\$/g, "")).toUpperCase() === want || t.address.replace(/\$/g, "").toUpperCase() === want; })[0];
      if (hit) box.setSelectionRange(hit.start, hit.end);
    }
    $("editMsg").textContent = "";
  }
  function closeEditor() {
    $("editPane").classList.add("hidden");
    $("formulaBox").classList.remove("hidden");
    var info = S.level && S.level.info;
    $("btnEdit").classList.toggle("hidden", !(info && info.isFormula));
  }
  function writeFormula(ref, local) {
    return Excel.run(function (ctx) {
      var r = ctx.workbook.worksheets.getItem(ref.sheet).getRange(ref.address);
      r.formulasLocal = [[local]];
      r.load("text");
      return ctx.sync().then(function () { return r.text[0][0]; });
    });
  }
  function applyEdit() {
    var info = S.level && S.level.info;
    if (!info) return;
    var next = $("editBox").value.trim();
    if (!next) return;
    if (next.charAt(0) !== "=") next = "=" + next;
    if (next === info.formulaLocal) { closeEditor(); return; }
    var ref = { sheet: info.sheet, address: info.address };
    var before = { formula: info.formulaLocal, text: info.text };
    busy(true);
    writeFormula(ref, next).then(function (newText) {
      S.undo.push({ ref: ref, formula: before.formula });
      S.lastUndoKey = key(ref);
      $("btnUndo").classList.remove("hidden");
      $("btnUndo").title = "Voltar " + fullLabel(ref) + " para " + before.formula;
      closeEditor();
      S.lastEditMsg = "Fórmula de " + fullLabel(ref) + " alterada. Valor: " + before.text + " → " + newText + ". Para voltar, use \"Desfazer alteração\".";
      loadLevel();
    }).catch(function (e) {
      $("editMsg").textContent = "O Excel não aceitou essa fórmula, e nada foi alterado. Confira a escrita (funções e separadores como na barra de fórmulas). Detalhe: " + ((e && (e.message || e.code)) || e);
    }).then(function () { busy(false); });
  }
  function undoEdit() {
    var last = S.undo.pop();
    if (!last) return;
    busy(true);
    writeFormula(last.ref, last.formula).then(function () {
      S.lastEditMsg = "Alteração desfeita: " + fullLabel(last.ref) + " voltou para " + last.formula + ".";
      if (!S.undo.length) { $("btnUndo").classList.add("hidden"); S.lastUndoKey = null; }
      else S.lastUndoKey = key(S.undo[S.undo.length - 1].ref);
      loadLevel();
    }).catch(function (e) { showMsg(friendlyError(e), true); }).then(function () { busy(false); });
  }

  // ---------- cell card ----------
  function renderCard(info) {
    closeEditor();
    $("btnEdit").classList.toggle("hidden", !info.isFormula);
    var a = $("cellAddr");
    a.textContent = fullLabel(info);
    a.onclick = function (e) { e.preventDefault(); goTo(info); };
    var kind = $("cellKind");
    if (info.isFormula) { kind.textContent = "fórmula"; kind.className = "badge formula"; }
    else if (info.valueType === "Empty") { kind.textContent = "vazia"; kind.className = "badge"; }
    else { kind.textContent = "valor digitado"; kind.className = "badge input"; }
    $("cellValue").textContent = info.text;
    var box = $("formulaBox"), hints = [];
    box.innerHTML = "";
    S.fspans = [];
    if (info.isFormula) {
      var an = F.analyze(info.formula), colorOf = {}, ci = 0;
      F.tokenize(info.formula).forEach(function (t) {
        var span = el("span", "", F.displayText(t));
        S.fspans.push({ start: t.start, end: t.end, el: span });
        if (t.type === "ref") {
          var ref = { sheet: t.sheet || info.sheet, address: t.address.replace(/\$/g, "").toUpperCase() };
          var k = key(ref);
          if (!colorOf[k]) colorOf[k] = "c" + (ci++ % 6);
          span.className = "tok-ref " + colorOf[k];
          span.title = "Selecionar " + fullLabel(ref);
          span.onclick = function () { goTo(ref); };
          span.ondblclick = function () { openEditor(t.address.replace(/\$/g, "")); };
          span.title = "Clique: selecionar " + fullLabel(ref) + ". Duplo clique: editar esta referência.";
        } else if (t.type === "name") span.className = "tok-name";
        else if (t.type === "func") span.className = "tok-func" + (an.dynamic.indexOf(t.name) >= 0 ? " tok-dyn" : "");
        else if (t.type === "string") span.className = "tok-string";
        else if (t.type === "number") span.className = "tok-number" + (an.hardStarts[t.start] ? " hard" : "");
        else if (t.type === "error") span.className = "tok-error";
        else if (t.type === "external") span.className = "tok-ext";
        box.appendChild(span);
      });
      if (an.hardcodedNumbers.length) hints.push({ cls: "", text: "Número fixo dentro da fórmula: " + an.hardcodedNumbers.join("; ") + ". Vale conferir se deveria vir de uma célula de premissa." });
      if (an.dynamic.length) hints.push({ cls: "warn", text: "Usa " + an.dynamic.join(" e ") + ": essa função monta o endereço durante o cálculo, e o Excel não consegue rastreá-lo. \"De onde vem\" pode estar incompleto." });
      if (an.external.length) hints.push({ cls: "warn", text: "Referência a outro arquivo (" + an.external.join("; ") + "): não é rastreada." });
    }
    $("hints").innerHTML = "";
    hints.forEach(function (h) { $("hints").appendChild(el("div", "hint " + h.cls, h.text)); });
  }
})();
