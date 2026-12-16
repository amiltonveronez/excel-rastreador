/*
 * taskpane.js: the side panel of the "Rastreador de Fórmulas" add-in (version: see VERSION).
 * Reads the workbook through the official Excel JavaScript API (Office.js) and never
 * sends its data anywhere. It writes to the workbook only in two cases: a formula edited
 * and applied with "Aplicar" (or undone with "Desfazer alteração"), and hidden rows,
 * columns and sheets that it shows while you trace and hides again afterwards.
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
  var BLOCK_MIN = 5;   // inputs side by side from this many cells on become one block
  var LONG_FORMULA = 90;     // characters: longer formulas are shown one argument per line
  var PAGE = 50, MAX_EXPAND = 2000, MAX_INFO = 1000, FILTER_FROM = 15, MAX_CHILD_CELLS = 200;
  var SYNC_DELAY = 250;   // ms before Excel follows the highlight (avoids flicker when holding an arrow)
  var MAX_INDENT = 7;
  var VERSION = "5.6";
  var MANIFEST_LATEST = 4;   // must match "?mv=" in the manifest's taskpane URL
  var MAX_DEP = 10000;       // dependents read (in blocks) per level

  var S = {
    path: [], tab: "prec", follow: false, hasDeps: false, suppressUntil: 0, selTimer: null, syncTimer: null,
    busy: 0, level: null, limit: PAGE, sel: -1, filter: "", renderId: 0, rows: [],
    dec: null, grp: null, fnMap: null, cache: {}, unhidden: [], finalToken: 0, hiddenMap: {}, names: {}, sheetHidden: {}
  };

  // ---------- helpers ----------
  function $(id) { return document.getElementById(id); }
  function key(ref) { return ref.sheet + "!" + ref.address; }
  function cur() { return S.path[S.path.length - 1]; }
  function label(ref, sheet) { return (ref.sheet === sheet ? "" : F.quoteSheet(ref.sheet) + "!") + ref.address; }
  function fullLabel(ref) { return F.quoteSheet(ref.sheet) + "!" + ref.address; }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
  /** Errors stay until the next action; information goes away by itself after a few seconds
   *  (keep=true for questions that wait for a key, like the Esc prompt). */
  function showMsg(text, isErr, keep) {
    var m = $("msg"); m.textContent = text; m.className = "msg" + (isErr ? " err" : "");
    m.setAttribute("role", isErr ? "alert" : "status");
    clearTimeout(S.msgTimer);
    if (!isErr && !keep) S.msgTimer = setTimeout(function () { if (m.textContent === text) m.className = "msg hidden"; }, 8000);
  }
  /** A message with buttons; it stays until one is clicked. */
  function showAsk(text, actions) {
    var m = $("msg");
    m.textContent = text; m.className = "msg ask";
    var bar = el("div", "ask-bar");
    actions.forEach(function (a) {
      var b = el("button", "ask-btn", a.label);
      b.onclick = function () { m.className = "msg hidden"; m.textContent = ""; a.fn(); };
      bar.appendChild(b);
    });
    m.appendChild(bar);
  }
  function hideMsg() { $("msg").className = "msg hidden"; }
  function busy(on) { S.busy += on ? 1 : -1; $("loading").classList.toggle("hidden", S.busy <= 0); }
  function friendlyError(e) {
    var code = (e && e.code) || "", msg = (e && e.message) || "";
    if (code === "ItemNotFound") return "O Excel não encontrou a célula ou a aba (talvez tenha sido apagada ou renomeada). Clique em ↻ ou selecione a célula de novo.";
    if (code === "RequestPayloadSizeLimitExceeded" || code === "ResponsePayloadSizeLimitExceeded" || /payload/i.test(msg)) return "O intervalo é grande demais para o Excel entregar de uma vez. Tente uma área menor.";
    if (code === "AccessDenied" || /protegid|protected/i.test(msg)) return "A aba está protegida, e o Excel não deixou fazer isso. Desproteja a aba e tente de novo.";
    if (code === "InvalidOperationInCellEditMode") return "O Excel está no modo de edição de célula. Termine a edição (Enter ou Esc) e tente de novo.";
    return "Algo deu errado ao ler a planilha: " + (msg || code || String(e));
  }

  /** Number in the computer's format (decimal and thousands separators from Excel/Windows). */
  function fmtSecs(ms) { var t = Math.round(ms / 1000); return t < 60 ? t + " s" : Math.floor(t / 60) + " min " + (t % 60) + " s"; }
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
  // Manifest 1.4 uses new action names. The old names (manifest 1.3 and before) may still have
  // keys saved in Excel; with manifest 1.4 their calls are only logged, so they can't open the
  // wrong tab. Each call is logged (help ⓘ shows the last ones), and a repeat within 350 ms or
  // a call while another one is still running is ignored: one key press = one action.
  var ACTIONS = { RastreadorPrecedentes: "prec", RastreadorDependentes: "dep" };
  var OLD_ACTIONS = { RastrearDeOndeVem: "prec", RastrearParaOndeVai: "dep" };
  function manifestVersion() {
    try { return parseInt(new URLSearchParams(window.location.search).get("mv"), 10) || 0; } catch (e) { return 0; }
  }
  function logShortcut(tab, action, note) {
    S.lastShortcut = { tab: tab, at: new Date() };
    S.shortcutLog = (S.shortcutLog || []).concat([{ tab: tab, action: action, at: new Date(), note: note || "" }]).slice(-6);
  }
  function shortcut(tab, action, old) {
    return function () {
      var now = Date.now();
      if (old && manifestVersion() >= 4) { logShortcut(tab, action, "nome antigo, ignorado"); return Promise.resolve(); }
      if (S.keyBusy || (S.keyAt && now - S.keyAt < 350)) { logShortcut(tab, action, "repetido, ignorado"); return Promise.resolve(); }
      S.keyBusy = true; S.keyAt = now;
      setTimeout(function () { if (S.keyAt === now) S.keyBusy = false; }, 5000);   // never stuck if Excel does not answer
      logShortcut(tab, action);
      // Same shortcut again, on the same cell and tab, with the panel open: hide the panel
      // The other shortcut, on the same cell: switch tab
      var open = S.ready && S.visible && S.level && S.path.length === 1;
      var same = open ? activeRef() : Promise.resolve(null);
      return same.then(function (ref) {
        if (ref && key(ref) === key(S.path[0])) {
          if (S.tab === tab) return hidePane();
          setTab(tab); $("list").focus(); return null;
        }
        S.visible = true;
        var show = Office.addin && Office.addin.showAsTaskpane ? Office.addin.showAsTaskpane() : Promise.resolve();
        return Promise.resolve(show).then(function () {
          if (S.ready) analyzeSelection(tab); else S.pendingTab = tab;
        });
      }).catch(function (e) { return e && e.code; })
        .then(function (r) { S.keyBusy = false; return r; });
    };
  }
  function activeRef() {
    return Excel.run(function (ctx) {
      var c = ctx.workbook.getActiveCell(); c.load("address");
      return ctx.sync().then(function () { return F.parseFullAddress(c.address); });
    }).catch(function () { return null; });
  }
  /** Hides the panel (Esc). It keeps its state, and the button or a shortcut brings it back. */
  /** Esc with rows/columns shown by the panel: ask, inside the panel, what to do with them. */
  function askRehide() {
    S.askRehide = true;
    var n = S.unhidden.length;
    showMsg("O Rastreador mostrou " + n + (n === 1 ? " linha, coluna ou aba que estava oculta" : " linhas, colunas ou abas que estavam ocultas") + ". Enter: ocultar de novo e fechar. Esc: manter visíveis e fechar.", false, true);
    $("msg").classList.add("ask");
  }
  function endAsk() { S.askRehide = false; $("msg").classList.remove("ask"); hideMsg(); }
  function keepUnhidden() { endAsk(); S.unhidden = []; saveUnhidden(); refreshHiddenUi(); }
  function hidePane() {
    S.finalToken++;   // a running "Até o fim" map belongs to the previous cell
    if (!(window.Office && Office.addin && Office.addin.hide)) return Promise.resolve();
    clearTimeout(S.syncTimer); clearTimeout(S.selTimer);
    rehide();
    S.visible = false;
    return Promise.resolve(Office.addin.hide()).catch(function () { /* not available */ });
  }
  try {
    if (window.Office && Office.actions && Office.actions.associate) {
      Object.keys(ACTIONS).forEach(function (id) {
        try { Office.actions.associate(id, shortcut(ACTIONS[id], id, false)); } catch (e) { /* older manifest */ }
      });
      Object.keys(OLD_ACTIONS).forEach(function (id) {
        try { Office.actions.associate(id, shortcut(OLD_ACTIONS[id], id, true)); } catch (e) { /* newer manifest */ }
      });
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
    S.visible = document.visibilityState !== "hidden";
    document.addEventListener("visibilitychange", function () { S.visible = document.visibilityState !== "hidden"; });
    try {
      if (Office.addin && Office.addin.onVisibilityModeChanged) {
        Office.addin.onVisibilityModeChanged(function (a) { S.visible = a.visibilityMode === "Taskpane"; });
      }
    } catch (e) { /* older Office */ }
    $("btnReload").onclick = reloadPane;
    $("btnHelp").onclick = function () { toggleHelp(); };
    $("btnKeys").onclick = resetShortcuts;
    $("btnKeysClear").onclick = clearShortcuts;
    $("helpClose").onclick = function () { toggleHelp(false); };
    $("btnHelp").title = "Ajuda (Rastreador de Fórmulas, versão " + VERSION + ")";
    $("helpVer").textContent = "Versão " + VERSION;
    $("formulaBox").ondblclick = function (e) { onFormulaDblClick(e); };
    $("btnUse").onclick = function () { analyzeSelection(); };
    $("btnEdit").onclick = function () { openEditor(); };
    $("btnFmt").onclick = function () { S.fmtLines = S.fmtLines === false; if (S.level) renderCard(S.level.info); };
    $("btnApply").onclick = applyEdit;
    $("btnCancel").onclick = closeEditor;
    $("btnUndo").onclick = undoEdit;
    $("editBox").addEventListener("keydown", function (e) {
      e.stopPropagation();  // arrows move the text cursor here, not the tree
      if (e.key === "Enter" && (e.ctrlKey || !e.shiftKey)) { e.preventDefault(); applyEdit(); }
      if (e.key === "Escape") { e.preventDefault(); closeEditor(); }
    });
    $("chkFollow").onchange = function (e) { S.follow = e.target.checked; if (S.follow) analyzeSelection(); };
    $("btnFinal").onclick = function () { setFinal(!S.final); };
    checkManifest();
    $("tabPrec").onclick = function () { setTab("prec"); };
    $("tabDep").onclick = function () { setTab("dep"); };
    var filterTimer = null;
    $("filter").oninput = function (e) {
      var v = e.target.value.trim().toLowerCase();
      clearTimeout(filterTimer);
      filterTimer = setTimeout(function () { S.filter = v; S.limit = PAGE; S.sel = -1; renderList(); }, 150);
    };
    document.addEventListener("keydown", onKey);
    Excel.run(function (ctx) {
      ctx.workbook.onSelectionChanged.add(onSelectionChanged);
      return ctx.sync();
    }).catch(function () { /* optional */ });
    // When the workbook changes, levels kept in memory are no longer trustworthy
    if (Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
      Excel.run(function (ctx) {
        ctx.workbook.worksheets.onChanged.add(function (ev) { S.cache = {}; shiftUnhidden(ev); });
        return ctx.sync();
      }).catch(function () { /* optional */ });
    }
    restoreLeftovers();
    loadNames();
    $("btnRehide").onclick = function () { rehide(); };
    if (Office.addin && Office.addin.onVisibilityModeChanged) {
      try { Office.addin.onVisibilityModeChanged(function (a) { if (a.visibilityMode !== "Taskpane") rehide(); }); } catch (e) { /* */ }
    }
    document.addEventListener("visibilitychange", function () { if (document.visibilityState === "hidden") rehide(); });
    loadCulture().then(function () { analyzeSelection(S.pendingTab || null); S.pendingTab = null; });
  });

  function loadCulture() {
    var fallback = function () {
      try {
        var parts = new Intl.NumberFormat(navigator.language).formatToParts(12345.6);
        parts.forEach(function (p) { if (p.type === "decimal") S.dec = p.value; if (p.type === "group") S.grp = p.value; });
      } catch (e) { /* keep defaults */ }
    };
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.11")) { fallback(); F.setDecimal(S.dec || ","); if (E.setDecimal) E.setDecimal(S.dec || ","); return Promise.resolve(); }
    return Excel.run(function (ctx) {
      var nf = ctx.application.cultureInfo.numberFormat;
      nf.load("numberDecimalSeparator,numberGroupSeparator");
      return ctx.sync().then(function () { S.dec = nf.numberDecimalSeparator; S.grp = nf.numberGroupSeparator; });
    }).catch(fallback).then(function () { F.setDecimal(S.dec || ","); if (E.setDecimal) E.setDecimal(S.dec || ","); });
  }

  function onSelectionChanged() {
    if (!S.follow || !S.visible || Date.now() < S.suppressUntil) return;
    clearTimeout(S.selTimer);
    S.selTimer = setTimeout(analyzeSelection, 300);
  }

  // ---------- Excel reads ----------
  /** Starts from the active cell. With a tab (shortcuts), that tab is kept; without one
   *  (button, "Seguir seleção"), a typed value opens straight on "Para onde vai". */
  function analyzeSelection(tab) {
    S.finalToken++;   // a running "Até o fim" map belongs to the previous cell
    busy(true);
    Excel.run(function (ctx) {
      var cell = ctx.workbook.getActiveCell();
      cell.load("address");
      return ctx.sync().then(function () { return F.parseFullAddress(cell.address); });
    }).then(function (ref) {
      busy(false);
      S.path = [{ sheet: ref.sheet, address: ref.address }];
      S.tab = tab === "dep" ? "dep" : "prec";
      S.autoTab = !tab;
      S.final = false;
      S.cache = {};
      S.hiddenMap = {};
      rehide();
      loadNames();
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
          if (r.cellCount === 1) r.load("formulas,formulasLocal,formulasR1C1,text,values,valueTypes,rowHidden,columnHidden");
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
            if (info.isFormula) F.learnLocal(f, info.formulaLocal);
            info.r1c1 = info.isFormula && r.formulasR1C1 ? r.formulasR1C1[0][0] : null;
            info.text = r.text[0][0];
            info.value = r.values[0][0];
            info.valueType = r.valueTypes[0][0];
            info.hidden = { row: r.rowHidden === true, col: r.columnHidden === true };
            if (info.hidden.row || info.hidden.col) S.hiddenMap[key(info)] = info.hidden;
            else delete S.hiddenMap[key(info)];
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
    return autoUnhide(sheet, addrs).then(function () { return rangeUnhide(sheet, addrs); }).then(function () { return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets.getItem(sheet);
      ws.load("visibility");
      return ctx.sync().then(function () {
        if (ws.visibility === "VeryHidden") { var vh = new Error("veryhidden"); vh.hiddenSheet = "VeryHidden"; throw vh; }
        if (ws.visibility !== "Visible") {
          // Same rule as hidden rows and columns: show it while tracing, hide it again later
          var was = ws.visibility;
          ws.visibility = "Visible";
          return ctx.sync().then(function () {
            S.unhidden = S.unhidden.concat([{ sheet: sheet, kind: "sheet", id: was }]);
            saveUnhidden(); refreshHiddenUi();
            showMsg("Aba " + sheet + " reexibida. Volta a ficar oculta ao sair (ou em \"ocultar de novo\").", false);
          }, function (e) { var err = new Error("hidden"); err.hiddenSheet = was; err.cause = e; throw err; });
        }
      }).then(function () {
        ws.activate();
        S.suppressUntil = Date.now() + 1500;   // set again right before: the reads above can take a while on big files
        if (addrs.length === 1) ws.getRange(addrs[0]).select();
        else ws.getRanges(addrs.join(",")).select();
        return ctx.sync();
      });
    }); }).then(function () {
      S.suppressUntil = Math.max(S.suppressUntil, Date.now() + 600);
      S.excelSheet = sheet;
      // Changing the sheet can pull the keyboard to the grid: try to bring it back to the panel
      if (changedSheet) refocus();
    }).catch(function (e) {
      if (e && e.hiddenSheet === "VeryHidden") showMsg("A aba " + sheet + " está muito oculta (escondida pelo editor de macros); o Rastreador não a mostra. Os dados continuam aqui no painel.", false);
      else if (e && e.hiddenSheet) showMsg("A aba " + sheet + " está oculta e o Excel não deixou mostrá-la (a estrutura da pasta de trabalho pode estar protegida). O painel continua mostrando os dados.", true);
      else showMsg(friendlyError(e), true);
    });
  }
  function refocus() {
    var a = document.activeElement;
    if (a && (a.id === "editBox" || a.id === "filter")) return;
    try { window.focus(); $("list").focus({ preventScroll: true }); } catch (e) { /* best effort */ }
    setTimeout(function () { try { if (document.activeElement !== $("editBox")) $("list").focus({ preventScroll: true }); } catch (e) { /* */ } }, 120);
  }

  /** The manifest (installation file) adds the button and the shortcuts. When a newer one
   *  exists, the panel shows a note with the steps to replace it. */
  function checkManifest() {
    if (manifestVersion() >= MANIFEST_LATEST) return;
    var noteKey = "rastreador.avisoAtualizacao." + MANIFEST_LATEST;
    try { if (localStorage.getItem(noteKey)) return; } catch (x) { /* */ }
    $("updNote").classList.remove("hidden");
    $("updLink").onclick = function (e) {
      e.preventDefault();
      var url = "https://amiltonveronez.github.io/excel-rastreador/";
      try { if (Office.context.ui && Office.context.ui.openBrowserWindow) { Office.context.ui.openBrowserWindow(url); return; } } catch (x) { /* fall back */ }
      window.open(url, "_blank");
    };
    $("updClose").onclick = function () { $("updNote").classList.add("hidden"); try { localStorage.setItem(noteKey, "1"); } catch (x) { /* */ } };
  }

  function syncSoon(refs) {
    clearTimeout(S.syncTimer);
    S.syncTimer = setTimeout(function () { goTo(refs); }, SYNC_DELAY);
  }

  // ---------- navigation ----------
  function drill(ref) {
    S.finalToken++;   // a running "Até o fim" map belongs to the previous cell
    if (S.level) S.level.lastFocus = { sheet: ref.sheet, address: ref.address };
    S.final = false; S.path.push({ sheet: ref.sheet, address: ref.address }); loadLevel(null, true);
  }
  function upTo(index) {
    S.finalToken++;   // a running "Até o fim" map belongs to the previous cell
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
    hideMsg();
    S.limit = PAGE; S.sel = -1; S.filter = ""; $("filter").value = "";
    renderCrumbs();
    // A level already seen (going back) is shown from memory, as you left it
    var kept = navigated && S.cache[key(ref)];
    if (kept) { S.level = kept; S.final = false; showLevel(focusRef || kept.lastFocus, navigated); return; }
    busy(true);
    Promise.all([fetchInfos([ref]), fetchLinks(ref, "prec"), fetchLinks(ref, "dep")]).then(function (res) {
      if (myId !== S.renderId) return;
      var info = res[0][0];
      var depCells = expandAreas(res[2], MAX_DEP);
      return Promise.all([
        buildTree(info, res[1]),
        fetchBlocks(res[2], MAX_DEP)
      ]).then(function (x) {
        if (myId !== S.renderId) return;
        var map = {};
        x[1].infos.forEach(function (i) { map[key(i)] = i; });
        var dep = buildList(depCells, map, ref.sheet);
        return detectHidden(depCells.cells).then(function () {
        if (myId !== S.renderId) return;
        S.level = { ref: ref, info: info, tree: x[0], dep: dep, infoMap: map, precCount: x[0] ? x[0].precCount : 0, openClusters: {} };
        S.cache[key(ref)] = S.level;
        // Only when no tab was asked for: a typed value has nothing in "De onde vem"
        if (!navigated && S.autoTab && S.tab === "prec" && !info.isFormula && dep.cellCount > 0) S.tab = "dep";
        showLevel(focusRef, navigated);
        });
      });
    }).catch(function (e) { showMsg(friendlyError(e), true); })
      .then(function () { busy(false); });
  }

  function showLevel(focusRef, navigated) {
    var L = S.level, ref = cur(), info = L.info;
    $("main").classList.remove("hidden");
    renderCard(info);
    if (S.lastEditMsg) { showMsg(S.lastEditMsg, false); S.lastEditMsg = null; }
    if (S.lastUndoKey && S.lastUndoKey !== key(ref)) $("btnUndo").classList.add("hidden");
    else if (S.undo.length) $("btnUndo").classList.remove("hidden");
    renderTabs();
    renderList();
    var idx = -1;
    if (focusRef) S.rows.forEach(function (r, i) { if (idx < 0 && r.ref && key(r.ref) === key(focusRef)) idx = i; });
    if (S.rows.length) select(Math.max(idx, 0), false);
    if (navigated) goTo(S.rows[S.sel] && S.rows[S.sel].refs.length ? S.rows[S.sel].refs : ref);
  }

  // ---------- "De onde vem": the formula tree ----------
  function walkAst(n, fn) {
    if (!n) return;
    fn(n);
    ["inner", "arg", "left", "right", "partial"].forEach(function (k) { if (n[k]) walkAst(n[k], fn); });
    if (n.args) n.args.forEach(function (a) { walkAst(a, fn); });
  }

  /** A1# (dynamic array): Excel tells the range the array spills to now; the token then
   *  stands for that whole range (its text stays A1#). */
  function resolveSpills(toks, sheet) {
    if (!toks.length || !Office.context.requirements.isSetSupported("ExcelApi", "1.12")) return Promise.resolve();
    return Excel.run(function (ctx) {
      var rs = toks.map(function (t) {
        var r = ctx.workbook.worksheets.getItem(t.sheet || sheet).getRange(t.address.replace(/\$/g, "")).getSpillingToRangeOrNullObject();
        r.load("address");
        return r;
      });
      return ctx.sync().then(function () {
        rs.forEach(function (r, i) {
          if (r.isNullObject) return;
          var p = F.parseFullAddress(r.address, toks[i].sheet || sheet);
          toks[i].address = p.address; toks[i].kind = p.address.indexOf(":") >= 0 ? "range" : "cell";
        });
      });
    }).catch(function () { /* keeps the anchor cell */ });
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

    return resolveSpills(refToks.filter(function (t) { return t.spill; }), sheet).then(function () {
      return resolveNames(uniqueNames, sheet);
    }).then(function (resolved) {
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
            // Compared as rectangles, so Excel's A:B counts as covered by A:A and B:B in the formula
            var rects = [];
            refList.forEach(function (r) { var q = rectOf(r.address); if (q) { q.sheet = r.sheet; rects.push(q); } });
            var extra = [], precCount = 0;
            precAreas.forEach(function (a) {
              var ex = F.expandRange(a.address, MAX_EXPAND);
              precCount += ex ? ex.total : 1;
              if (!ex) { if (!areaCovered(a.sheet, rectOf(a.address), rects)) extra.push({ sheet: a.sheet, address: a.address }); return; }
              ex.cells.forEach(function (c) {
                var q = rectOf(c);
                if (!areaCovered(a.sheet, q, rects)) extra.push({ sheet: a.sheet, address: c });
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
      var fn = node.ast && unwrap(node.ast);
      if (!fn || fn.type !== "func" || !LOOKUPS[fn.name] || !(node.kind === "func" || node.isRoot)) return Promise.resolve(node.children);
      // INDEX, VLOOKUP, HLOOKUP, XLOOKUP: also show the cell the value came from
      return returnedCell(fn).then(function (r) {
        if (!r) return null;
        return fetchInfos([r]).then(function (infos) {
          var inf = infos[0], res = fn.res;
          function usable(x) { return x && x.t !== "unknown" && x.t !== "range"; }
          // Excel does not always compute INDEX for the panel: the analyzed cell's own value checks it then
          if (!usable(res) && node.isRoot) res = cellRes(node.info);
          if (!inf) return;
          if (usable(res) && !sameValue(cellRes(inf), res)) return;
          // Shown on the lookup's own row as "↳ B254", not as a row of its own
          node.returned = { ref: { sheet: inf.sheet, address: inf.address }, info: inf, checked: usable(res) };
        });
      }).catch(function () { /* optional */ }).then(function () { return node.children; });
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

  var LOOKUPS = { INDEX: 1, VLOOKUP: 1, HLOOKUP: 1, XLOOKUP: 1 };
  function sameValue(a, b) {
    if (a.t !== b.t) return false;
    if (a.t === "num") return Math.abs(a.v - b.v) <= 1e-9 * Math.max(1, Math.abs(a.v));
    return a.v === b.v;
  }
  /** Rectangle of any address, including whole columns (A:B) and whole rows (3:5). */
  function rectOf(address) {
    var s = String(address).replace(/\$/g, ""), m;
    if ((m = /^([A-Z]+):([A-Z]+)$/.exec(s))) return { r1: 1, r2: 1048576, c1: Math.min(colNum(m[1]), colNum(m[2])), c2: Math.max(colNum(m[1]), colNum(m[2])) };
    if ((m = /^(\d+):(\d+)$/.exec(s))) return { r1: Math.min(+m[1], +m[2]), r2: Math.max(+m[1], +m[2]), c1: 1, c2: 16384 };
    return bounds(s);
  }
  /** True when the rectangle is inside the union of the formula's rectangles on that sheet
   *  (checked column by column, which is enough for ranges written side by side). */
  function areaCovered(sheet, q, rects) {
    if (!q) return true;
    var mine = rects.filter(function (r) { return r.sheet === sheet; });
    for (var c = q.c1; c <= q.c2; c++) {
      var ok = mine.some(function (r) { return r.c1 <= c && c <= r.c2 && r.r1 <= q.r1 && q.r2 <= r.r2; });
      if (!ok) return false;
      if (c - q.c1 > 300) break;   // very wide areas: the first columns decide
    }
    return true;
  }
  /** Bounds of a rectangular address: first/last row and column numbers. */
  function bounds(address) {
    var m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(address);
    if (!m) return null;
    var c1 = colNum(m[1]), r1 = +m[2], c2 = m[3] ? colNum(m[3]) : c1, r2 = m[4] ? +m[4] : r1;
    return { r1: Math.min(r1, r2), r2: Math.max(r1, r2), c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
  }
  function cellAt(sheet, b, row, col) {
    if (row < 1 || col < 1 || b.r1 + row - 1 > b.r2 || b.c1 + col - 1 > b.c2) return null;
    return { sheet: sheet, address: F.numToCol(b.c1 + col - 1) + (b.r1 + row - 1) };
  }
  function argRange(a) { var r = a && unwrap(a).res; return r && r.t === "range" && r.ref ? r.ref : null; }
  function argNum(a) { var r = a && unwrap(a).res; return r && (r.t === "num" || r.t === "bool") ? +r.v : null; }
  function argVal(a) {
    var r = a && unwrap(a).res;
    if (!r || r.t === "unknown" || r.t === "range" || r.t === "err") return null;
    return { value: r.t === "empty" ? "" : r.v };
  }
  /** The cell a lookup returned, computed from its arguments (null when it can't be told). */
  function returnedCell(f) {
    var a = f.args || [], name = f.name;
    if (name === "INDEX") {
      var rg = argRange(a[0]), b = rg && bounds(rg.address);
      if (!b) return Promise.resolve(null);
      var row = argNum(a[1]), col = a.length > 2 ? argNum(a[2]) : null;
      if (row == null) return Promise.resolve(null);
      if (b.r1 === b.r2 && col == null) return Promise.resolve(cellAt(rg.sheet, b, 1, row));  // one row: the number is the column
      if (col == null && b.c1 !== b.c2) return Promise.resolve(null);  // 2D range with only a row: Excel returns the whole row
      return Promise.resolve(cellAt(rg.sheet, b, row, col == null ? 1 : col));
    }
    if (name === "VLOOKUP" || name === "HLOOKUP") {
      var t = argRange(a[1]), bt = t && bounds(t.address), look = argVal(a[0]), idx = argNum(a[2]);
      if (!bt || !look || idx == null) return Promise.resolve(null);
      // A 4th argument left empty, as in VLOOKUP(x;T;2;), counts as FALSE: exact match
      var exact = a.length > 3 ? (a[3] && a[3].type === "empty") || argNum(a[3]) === 0 : false;
      var v = name === "VLOOKUP";
      var first = v ? F.numToCol(bt.c1) + bt.r1 + ":" + F.numToCol(bt.c1) + bt.r2 : F.numToCol(bt.c1) + bt.r1 + ":" + F.numToCol(bt.c2) + bt.r1;
      return callExcel("Match", [look, { range: { sheet: t.sheet, address: first } }, { value: exact ? 0 : 1 }]).then(function (m) {
        if (!m || m.t !== "num") return null;
        return v ? cellAt(t.sheet, bt, m.v, idx) : cellAt(t.sheet, bt, idx, m.v);
      });
    }
    if (name === "XLOOKUP") {
      if (a.length > 4) return Promise.resolve(null);   // other match modes: not followed
      var la = argRange(a[1]), ra = argRange(a[2]), lv = argVal(a[0]), bl = la && bounds(la.address), br = ra && bounds(ra.address);
      if (!bl || !br || !lv) return Promise.resolve(null);
      return callExcel("Match", [lv, { range: la }, { value: 0 }]).then(function (m) {
        if (!m || m.t !== "num") return null;
        var vertical = bl.c1 === bl.c2;
        return vertical ? cellAt(ra.sheet, br, m.v, 1) : cellAt(ra.sheet, br, 1, m.v);
      });
    }
    return Promise.resolve(null);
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

  // ---------- cell lists ("Para onde vai" and "Até o fim") ----------
  /** Turns Excel's areas (A1:C3, ...) into single cells, up to max. Areas that cannot be
   *  listed (whole columns or rows) are kept apart. */
  function expandAreas(areas, max) {
    var cells = [], big = [], total = 0, seen = {};
    areas.forEach(function (a) {
      var ex = F.expandRange(a.address, Math.max(0, max - cells.length));
      if (!ex) { big.push(a); return; }
      total += ex.total;
      ex.cells.forEach(function (c) {
        var r = { sheet: a.sheet, address: c };
        if (!seen[key(r)]) { seen[key(r)] = 1; cells.push(r); }
      });
    });
    return { cells: cells, big: big, total: total };
  }

  /** Short address for a set of cells: C12:L12, or C12:L14, or "C5, C9, F12 …". */
  function compressAddrs(addrs) {
    var byRun = {};
    addrs.forEach(function (a) {
      var m = /^([A-Z]+)(\d+)$/.exec(a);
      if (!m) return;
      var row = +m[2], col = colNum(m[1]);
      (byRun[row] = byRun[row] || []).push(col);
    });
    var runs = [];
    Object.keys(byRun).forEach(function (row) {
      var cols = byRun[row].sort(function (x, y) { return x - y; }), c1 = cols[0], prev = cols[0];
      for (var i = 1; i <= cols.length; i++) {
        if (i < cols.length && cols[i] === prev + 1) { prev = cols[i]; continue; }
        runs.push({ r1: +row, r2: +row, c1: c1, c2: prev });
        if (i < cols.length) { c1 = prev = cols[i]; }
      }
    });
    runs.sort(function (x, y) { return x.c1 - y.c1 || x.c2 - y.c2 || x.r1 - y.r1; });
    var merged = [];
    runs.forEach(function (r) {
      var last = merged[merged.length - 1];
      if (last && last.c1 === r.c1 && last.c2 === r.c2 && last.r2 + 1 === r.r1) last.r2 = r.r1;
      else merged.push({ r1: r.r1, r2: r.r2, c1: r.c1, c2: r.c2 });
    });
    merged.sort(function (x, y) { return x.r1 - y.r1 || x.c1 - y.c1; });
    var out = merged.map(function (m) {
      var a = F.numToCol(m.c1) + m.r1, b = F.numToCol(m.c2) + m.r2;
      return a === b ? a : a + ":" + b;
    });
    return { list: out, text: out.length > 3 ? out.slice(0, 3).join(", ") + " …" : out.join(", ") };
  }
  function colNum(letters) { var n = 0; for (var i = 0; i < letters.length; i++) n = n * 26 + letters.charCodeAt(i) - 64; return n; }

  /** Rows of a cell list, by sheet (current sheet first). Cells with the same formula
   *  copied (identical in R1C1 notation) become one group that opens on request. */
  function buildList(ex, infoMap, currentSheet, opts) {
    opts = opts || {};
    var bySheet = {}, order = [];
    function sheetOf(n) { if (!bySheet[n]) { bySheet[n] = { cells: [], big: [] }; order.push(n); } return bySheet[n]; }
    ex.cells.forEach(function (c) { sheetOf(c.sheet).cells.push(c); });
    ex.big.forEach(function (a) { sheetOf(a.sheet).big.push(a); });
    order.sort(function (x, y) { return (x === currentSheet ? -1 : 0) - (y === currentSheet ? -1 : 0); });
    var rows = [], cellCount = 0;
    order.forEach(function (sheet) {
      var g = bySheet[sheet], items = [], clusters = {};
      g.cells.sort(function (x, y) {
        var a = /^([A-Z]+)(\d+)$/.exec(x.address), b = /^([A-Z]+)(\d+)$/.exec(y.address);
        return a && b ? (+a[2] - +b[2]) || (colNum(a[1]) - colNum(b[1])) : 0;
      });
      // Typed values (inputs) side by side, as A5:A3004, become one block that opens on request
      var blockOf = {}, inputs = g.cells.filter(function (c) { var inf = infoMap[key(c)]; return inf && !inf.isFormula && inf.valueType !== "Empty"; });
      if (inputs.length >= BLOCK_MIN) {
        var byAddr = {};
        inputs.forEach(function (c) { byAddr[c.address] = c; });
        compressAddrs(inputs.map(function (c) { return c.address; })).list.forEach(function (rg) {
          var b = bounds(rg);
          if (!b || (b.r2 - b.r1 + 1) * (b.c2 - b.c1 + 1) < BLOCK_MIN) return;
          var blk = { kind: "cluster", block: true, sheet: sheet, cells: [], id: sheet + "\u0003" + rg, label: rg, addrs: [rg] };
          for (var r = b.r1; r <= b.r2; r++) for (var cc = b.c1; cc <= b.c2; cc++) {
            var cell = byAddr[F.numToCol(cc) + r];
            if (cell) { blk.cells.push(cell); blockOf[key(cell)] = blk; }
          }
        });
      }
      g.cells.forEach(function (c) {
        var blk = blockOf[key(c)];
        if (blk) { if (blk.cells[0] === c) items.push(blk); return; }
        var inf = infoMap[key(c)];
        var k = inf && inf.isFormula && inf.r1c1 ? inf.r1c1 : null;
        if (k && clusters[k]) { clusters[k].cells.push(c); return; }
        var item = { kind: "cell", ref: c };
        if (k) { item = { kind: "cluster", sheet: sheet, r1c1: k, cells: [c], id: sheet + "\u0001" + k }; clusters[k] = item; }
        items.push(item);
      });
      items = groupSimilar(items, infoMap, sheet);
      items = items.map(function (it) {
        if (it.kind === "cluster" && it.cells.length === 1) return { kind: "cell", ref: it.cells[0] };
        if (it.block) return it;
        if (it.kind === "cluster") {
          var cmp = compressAddrs(it.cells.map(function (c) { return c.address; }));
          it.label = cmp.text; it.addrs = cmp.list;
        }
        return it;
      });
      g.big.forEach(function (a) { items.push({ kind: "group", ref: a, total: null }); });
      rows.push({ kind: "sheet", sheet: sheet, count: g.cells.length + g.big.length });
      rows = rows.concat(items);
      cellCount += g.cells.length;
    });
    var extra = Math.max(0, (ex.total || 0) - ex.cells.length);
    return { rows: rows, cellCount: cellCount + extra + ex.big.length, sheets: order.length, notListed: extra };
  }

  /** Formulas that are the same except for fixed references ($) that move with the cell,
   *  like =IF(C8;Tab!$Z$8) and =IF(C9;Tab!$Z$9): the same logic, typed or adjusted
   *  by hand instead of copied. They become one group marked "mesma lógica". */
  function r1c1Shape(f) {
    var nums = [];
    var skel = String(f).split('"').map(function (part, i) {
      if (i % 2) return part;
      return part.split("'").map(function (seg, j) {
      if (j % 2) return seg;   // a quoted sheet name, such as 'R2 Dados'
      return seg.replace(/([RC])(\d+)/g, function (m, t, v, off, str) {
        var prev = off > 0 ? str.charAt(off - 1) : "", next = str.charAt(off + m.length);
        if (/[A-Za-z(_.]/.test(next) && !(t === "R" && next === "C")) return m;
        if (t === "R" && /[A-Za-z0-9_.\]]/.test(prev)) return m;
        if (t === "C" && /[A-Za-z_.]/.test(prev) && prev !== "R") return m;
        nums.push({ t: t, v: +v });
        return t + "#";
      });
      }).join("'");
    }).join('"');
    return { skel: skel, nums: nums };
  }
  function groupSimilar(items, infoMap, sheet) {
    var bySkel = {}, cand = [];
    items.forEach(function (it, idx) {
      if (it.kind !== "cluster" || it.cells.length !== 1) return;
      var inf = infoMap[key(it.cells[0])], m = /^([A-Z]+)(\d+)$/.exec(it.cells[0].address);
      if (!inf || !inf.r1c1 || !m) return;
      var sh = r1c1Shape(inf.r1c1);
      if (!sh.nums.length) return;
      var c = { idx: idx, cell: it.cells[0], row: +m[2], col: colNum(m[1]), nums: sh.nums };
      (bySkel[sh.skel] = bySkel[sh.skel] || []).push(c);
      cand.push(c);
    });
    var groups = [];
    Object.keys(bySkel).forEach(function (sk) {
      var open = [];
      bySkel[sk].forEach(function (c) {
        var g = null;
        for (var i = open.length - 1; i >= Math.max(0, open.length - 20) && !g; i--) {   // the last 20 groups: keeps big lists fast
          var f = open[i].first, modes = open[i].modes.slice(), ok = true;
          for (var j = 0; j < c.nums.length && ok; j++) {
            var d = c.nums[j].v - f.nums[j].v, delta = c.nums[j].t === "R" ? c.row - f.row : c.col - f.col;
            if (d === 0 && delta === 0) continue;
            if (d === 0) { if (modes[j] === "move") ok = false; else modes[j] = "fix"; }
            else if (d === delta) { if (modes[j] === "fix") ok = false; else modes[j] = "move"; }
            else ok = false;
          }
          if (ok) { g = open[i]; g.modes = modes; }
        }
        if (g) g.cells.push(c); else open.push({ first: c, cells: [c], modes: c.nums.map(function () { return null; }) });
      });
      open.forEach(function (g) { if (g.cells.length > 1 && g.modes.indexOf("move") >= 0) groups.push(g); });
    });
    if (!groups.length) return items;
    var drop = {}, put = {};
    groups.forEach(function (g) {
      var first = g.cells[0];
      put[first.idx] = { kind: "cluster", similar: true, sheet: sheet, r1c1: "~" + first.cell.address, cells: g.cells.map(function (c) { return c.cell; }), id: sheet + "\u0002" + first.cell.address };
      g.cells.slice(1).forEach(function (c) { drop[c.idx] = 1; });
    });
    var out = [];
    items.forEach(function (it, idx) { if (drop[idx]) return; out.push(put[idx] || it); });
    return out;
  }

  // ---------- "Até o fim": final origins and final destinations ----------
  function setFinal(on) {
    if (!on) S.finalToken++;   // stops a calculation in progress
    var can = on ? (S.tab === "prec" ? hasApi("1.14") : hasApi("1.15")) : true;
    S.final = !!on && can;
    if (on && !can) showMsg("Esta versão do Excel não oferece essa consulta aos suplementos.", true);
    S.limit = PAGE; S.sel = -1; S.filter = ""; $("filter").value = "";
    renderTabs(); renderList();
    if (S.rows.length) select(0, false);
  }
  function hasApi(v) { return Office.context.requirements.isSetSupported("ExcelApi", v); }

  /** Reads every cell of the areas in blocks (one read per area), up to max cells. */
  function fetchBlocks(areas, max) {
    var picked = [], count = 0, skipped = 0, skippedAreas = 0;
    areas.forEach(function (a) {
      var ex = F.expandRange(a.address, 1);
      if (!ex) { skippedAreas++; return; }          // whole column or row: not read cell by cell
      var room = max - count;
      if (ex.total > room) {
        // Too big for what is left: read the first rows that fit, count the rest as not read
        var bb = bounds(a.address), width = bb ? bb.c2 - bb.c1 + 1 : 0, rows = width ? Math.floor(room / width) : 0;
        if (rows < 1) { skipped += ex.total; return; }
        var part = F.numToCol(bb.c1) + bb.r1 + ":" + F.numToCol(bb.c2) + (bb.r1 + rows - 1);
        skipped += ex.total - rows * width; count += rows * width;
        picked.push({ sheet: a.sheet, address: part });
        return;
      }
      count += ex.total; picked.push(a);
    });
    if (!picked.length) return Promise.resolve({ infos: [], skipped: skipped, skippedAreas: skippedAreas });
    return Excel.run(function (ctx) {
      var ranges = picked.map(function (a) {
        var r = ctx.workbook.worksheets.getItem(a.sheet).getRange(a.address);
        r.load("formulas,formulasLocal,formulasR1C1,text,values,valueTypes");
        return r;
      });
      return ctx.sync().then(function () {
        var infos = [];
        picked.forEach(function (a, i) {
          var r = ranges[i], m = /^([A-Z]+)(\d+)/.exec(a.address), c0 = colNum(m[1]), r0 = +m[2];
          r.formulas.forEach(function (row, y) {
            row.forEach(function (f, x) {
              var isF = typeof f === "string" && f.charAt(0) === "=";
              if (isF && r.formulasLocal && x < 3) F.learnLocal(f, r.formulasLocal[y][x]);
              infos.push({
                sheet: a.sheet, address: F.numToCol(c0 + x) + (r0 + y), cells: 1, isFormula: isF,
                formula: isF ? f : null, formulaLocal: isF ? (r.formulasLocal ? r.formulasLocal[y][x] : F.toSemicolons(f)) : null,
                r1c1: isF && r.formulasR1C1 ? r.formulasR1C1[y][x] : null,
                text: r.text[y][x], value: r.values[y][x], valueType: r.valueTypes[y][x]
              });
            });
          });
        });
        return { infos: infos, skipped: skipped, skippedAreas: skippedAreas };
      });
    });
  }

  /** Inputs: the typed values (and formulas with no reference to other cells) that feed the
   *  cell through any path. Final destinations: cells that use it, directly or not, and that
   *  no other cell uses (Excel confirms each one). */
  function computeFinal(dir, onProgress) {
    var L = S.level, ref = cur(), token = S.finalToken;
    var cacheKey = dir === "prec" ? "finalPrec" : "finalDep";
    if (L[cacheKey]) return L[cacheKey];
    L[cacheKey] = dir === "prec" ? mapPrecedents(ref, token, onProgress) : mapDependents(ref, token, onProgress);
    return L[cacheKey];
  }
  function finishList(res, keep, ref) {
    var map = {};
    keep.forEach(function (i) { map[key(i)] = i; });
    res.list = buildList({ cells: keep.map(function (i) { return { sheet: i.sheet, address: i.address }; }), big: [], total: keep.length }, map, ref.sheet);
    res.infoMap = map;
    return res;
  }

  /** "Até o fim" in "De onde vem": maps the whole chain step by step, reading the formulas
   *  (a few thousand cells per step). Excel stays free between steps, the list grows as the
   *  map advances, and turning "Até o fim" off stops it. Inputs: typed values, formulas with
   *  no reference and links to other files. Each cell is read once: a range that overlaps
   *  cells already read (running totals like SUM($B$2:B9)) reads only the new part. */
  var MAP_STEP = 4000, MAP_MAX = 500000, MAP_CHECKS = 60000000, MAP_BATCH = 400;
  function areaBounds(a) { return bounds(a.address); }
  function boundsAddr(b) { return F.numToCol(b.c1) + b.r1 + (b.r1 === b.r2 && b.c1 === b.c2 ? "" : ":" + F.numToCol(b.c2) + b.r2); }
  function mapPrecedents(ref, token, onProgress) {
    var seenArea = {}, seenCell = {}, queue = [], qi = 0, slices = [], fallback = [], inputs = [], t0 = Date.now(), checks = 0;
    var res = { scanned: 0, skipped: 0, skippedAreas: 0, circular: false, unchecked: 0, tags: {}, done: false, dynamic: 0, found: 0 };
    res.build = function () { finishList(res, inputs, ref); };
    function push(sheet, address) {
      var a = { sheet: sheet, address: String(address).replace(/\$/g, "").replace(/#$/, "").toUpperCase() }, k = key(a);
      if (seenArea[k]) return;
      seenArea[k] = 1; queue.push(a);
    }
    function addInput(inf) { inputs.push(inf); res.found = inputs.length; }
    function report() { res.elapsed = Date.now() - t0; if (onProgress) onProgress(res); }
    function takeCell(inf) {
      var k = key(inf);
      if (seenCell[k]) return;
      seenCell[k] = 1;
      res.scanned++;
      if (k === key(ref)) { res.circular = true; return; }
      if (!inf.isFormula) { if (inf.valueType !== "Empty") addInput(inf); return; }
      var an = F.analyze(inf.formula);
      if (an.external.length) { res.tags[k] = "link externo"; addInput(inf); }
      var local = an.funcs.indexOf("LET") >= 0 || an.funcs.indexOf("LAMBDA") >= 0;
      var follow = 0, needExcel = an.structured.length > 0 || an.dynamic.length > 0;
      an.refs.forEach(function (t) { push(t.sheet || inf.sheet, t.address); follow++; if (t.spill) needExcel = true; });
      an.names.forEach(function (t) {
        var nm = S.names[String(t.name).toUpperCase()];
        if (nm) { push(nm.sheet, nm.address); follow++; } else if (!local) needExcel = true;   // LET/LAMBDA names are local
      });
      if (an.dynamic.length) res.dynamic++;
      if (needExcel) fallback.push(inf);
      else if (!follow && !an.external.length) { res.tags[k] = "fórmula sem referência"; addInput(inf); }
    }
    /** The part of an area not read yet (bounding box), or null when all of it was read. */
    function unread(a) {
      var b = areaBounds(a);
      if (!b) return a;
      var u = null;
      for (var r = b.r1; r <= b.r2; r++) for (var c = b.c1; c <= b.c2; c++) {
        checks++;
        if (seenCell[a.sheet + "!" + F.numToCol(c) + r]) continue;
        if (!u) u = { r1: r, r2: r, c1: c, c2: c };
        else { u.r1 = Math.min(u.r1, r); u.r2 = Math.max(u.r2, r); u.c1 = Math.min(u.c1, c); u.c2 = Math.max(u.c2, c); }
      }
      if (!u) return null;
      return { sheet: a.sheet, address: boundsAddr(u), b: u };
    }
    function nextArea() {
      if (slices.length) return slices.pop();
      while (qi < queue.length) {
        var a = queue[qi++];
        if (qi > 50000) { queue = queue.slice(qi); qi = 0; }   // keeps the queue small
        if (!areaBounds(a)) return a;                          // whole column or row
        var u = unread(a);
        if (!u) continue;
        var cols = u.b.c2 - u.b.c1 + 1, rows = Math.max(1, Math.floor(MAP_STEP / cols));
        if ((u.b.r2 - u.b.r1 + 1) * cols <= MAP_STEP) return u;
        // big area: read it in slices of rows
        for (var r = u.b.r2; r >= u.b.r1; r -= rows) {
          var sb = { r1: Math.max(u.b.r1, r - rows + 1), r2: r, c1: u.b.c1, c2: u.b.c2 };
          slices.push({ sheet: u.sheet, address: boundsAddr(sb) });
        }
        return slices.pop();
      }
      return null;
    }
    function step() {
      if (token !== S.finalToken) return Promise.reject({ cancelled: true });
      if (res.scanned >= MAP_MAX || checks >= MAP_CHECKS) { res.partial = true; res.done = true; report(); return Promise.resolve(res); }
      var batch = [], whole = [], n = 0, a;
      while (n < MAP_STEP && batch.length + whole.length < MAP_BATCH && (a = nextArea())) {
        var ex = F.expandRange(a.address, 0);
        if (!ex) whole.push(a); else { batch.push(a); n += ex.total; }
      }
      if (!batch.length && !whole.length) {
        if (!fallback.length) { res.done = true; report(); return Promise.resolve(res); }
        // structured references, spill (#), unknown names, INDIRECT/OFFSET: Excel tells these
        return linksMany(fallback.splice(0, 40), "prec").then(function (lists) {
          lists.forEach(function (l) { if (!l) { res.unchecked++; return; } l.forEach(function (x) { push(x.sheet, x.address); }); });
          return step();
        });
      }
      return readMapBatch(batch, whole).catch(function () {
        // one bad area (a deleted sheet, for example) must not stop the map: read them one by one
        var all = batch.map(function (x) { return [[x], []]; }).concat(whole.map(function (x) { return [[], [x]]; }));
        return all.reduce(function (p, x) {
          return p.then(function () { return readMapBatch(x[0], x[1]).catch(function () { res.skippedAreas++; }); });
        }, Promise.resolve());
      }).then(function () { report(); return step(); });
    }
    function readMapBatch(batch, whole) {
      return Excel.run(function (ctx) {
        var ranges = batch.map(function (x) {
          var r = ctx.workbook.worksheets.getItem(x.sheet).getRange(x.address);
          r.load("formulas,valueTypes,text,values");
          return r;
        });
        var cuts = whole.map(function (x) {
          var ws = ctx.workbook.worksheets.getItem(x.sheet);
          var c = ws.getRange(x.address).getIntersectionOrNullObject(ws.getUsedRange(true));   // cells with values only
          c.load("address");
          return c;
        });
        return ctx.sync().then(function () {
          batch.forEach(function (x, i) {
            var r = ranges[i], b = areaBounds(x);
            r.formulas.forEach(function (row, y) {
              row.forEach(function (f, xx) {
                var isF = typeof f === "string" && f.charAt(0) === "=";
                takeCell({ sheet: x.sheet, address: F.numToCol(b.c1 + xx) + (b.r1 + y), cells: 1, isFormula: isF, formula: isF ? f : null,
                  text: r.text[y][xx], value: r.values[y][xx], valueType: r.valueTypes[y][xx] });
              });
            });
          });
          whole.forEach(function (x, i) {
            if (cuts[i].isNullObject) return;
            var p = F.parseFullAddress(cuts[i].address, x.sheet);
            F.splitAddressList(p.address).forEach(function (piece) { push(p.sheet, piece); });
          });
        });
      });
    }
    return fetchLinks(ref, "prec").then(function (direct) {
      direct.forEach(function (x) { push(x.sheet, x.address); });
      return step();
    }).then(function (r) { return detectHidden(inputs).then(function () { r.build(); return r; }); });
  }

  /** Direct precedents or dependents of many cells: one trip to Excel for all of them; if one
   *  has none (Excel then fails the whole trip), they are asked again a few at a time. */
  function linksMany(cells, dir) {
    if (!cells.length) return Promise.resolve([]);
    return Excel.run(function (ctx) {
      var ws = cells.map(function (c) {
        var r = ctx.workbook.worksheets.getItem(c.sheet).getRange(c.address);
        var w = dir === "prec" ? r.getDirectPrecedents() : r.getDirectDependents();
        w.load("addresses");
        return w;
      });
      return ctx.sync().then(function () {
        return ws.map(function (w, i) {
          var out = [];
          w.addresses.forEach(function (g) { F.splitAddressList(g).forEach(function (a) { out.push(F.parseFullAddress(a, cells[i].sheet)); }); });
          return out;
        });
      });
    }).catch(function () {
      // null = Excel did not answer for this cell (not the same as "none")
      if (cells.length <= 15) return Promise.all(cells.map(function (c) { return fetchLinks(c, dir).catch(function () { return null; }); }));
      var half = Math.ceil(cells.length / 2);
      return Promise.all([linksMany(cells.slice(0, half), dir), linksMany(cells.slice(half), dir)]).then(function (x) { return x[0].concat(x[1]); });
    });
  }

  /** "Até o fim" in "Para onde vai": walks the dependents level by level (Excel answers for
   *  each cell). A cell that no other cell uses is a final destination. Same steps, progress
   *  and stop as the map of "De onde vem". */
  function mapDependents(ref, token, onProgress) {
    var seen = {}, queue = [], qi = 0, finals = [], t0 = Date.now();
    var res = { scanned: 0, skipped: 0, skippedAreas: 0, circular: false, unchecked: 0, tags: {}, done: false, found: 0, dirDep: true };
    res.build = function () { finishList(res, finals, ref); };
    function add(list) {
      list.forEach(function (a) {
        var ex = F.expandRange(a.address, MAP_MAX);
        if (!ex) { res.skippedAreas++; return; }
        ex.cells.forEach(function (c) {
          var r = { sheet: a.sheet, address: c }, k = key(r);
          if (k === key(ref)) { res.circular = true; return; }
          if (!seen[k]) { seen[k] = 1; queue.push(r); }
        });
      });
    }
    function step() {
      if (token !== S.finalToken) return Promise.reject({ cancelled: true });
      if (res.scanned >= MAP_MAX) { res.partial = true; res.done = true; return Promise.resolve(res); }
      var part = queue.slice(qi, qi + 60);
      qi += part.length;
      if (!part.length) { res.done = true; return Promise.resolve(res); }
      return linksMany(part, "dep").then(function (lists) {
        lists.forEach(function (l, i) {
          res.scanned++;
          if (!l) { res.unchecked++; return; }
          if (!l.length) { finals.push(part[i]); res.found = finals.length; } else add(l);
        });
        res.elapsed = Date.now() - t0;
        if (onProgress) onProgress(res);
        return step();
      });
    }
    return fetchLinks(ref, "dep").then(function (direct) { add(direct); return step(); }).then(function (r) {
      // read the finals' formulas and values for the list
      var areas = finals.map(function (c) { return { sheet: c.sheet, address: c.address }; });
      var chunks = [];
      for (var i = 0; i < areas.length; i += 500) chunks.push(areas.slice(i, i + 500));
      return chunks.reduce(function (p, ch) {
        return p.then(function (acc) { return fetchBlocks(ch, MAP_MAX).then(function (g) { return acc.concat(g.infos); }); });
      }, Promise.resolve([])).then(function (keep) {
        return detectHidden(keep).then(function () { finals = keep; r.build(); r.elapsed = Date.now() - t0; return r; });
      });
    });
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
    $("tabPrec").setAttribute("aria-selected", S.tab === "prec" ? "true" : "false");
    $("tabDep").setAttribute("aria-selected", S.tab === "dep" ? "true" : "false");
    $("cntPrec").title = S.final ? "Inputs no fim da cadeia" : "Células usadas diretamente pela fórmula";
    $("cntDep").title = S.final ? "Destinos finais: células que nenhuma outra usa" : "Células que usam esta diretamente";
    $("tabDep").disabled = !S.hasDeps;
    if (!S.hasDeps) $("tabDep").title = "Esta versão do Excel não informa dependentes aos suplementos (precisa do Microsoft 365 atualizado).";
    // With "Até o fim" on, each tab counts the end of the chain (inputs / final destinations)
    var fp = L && S.final && (L.finalPrecRes || L.finalPart_prec), fd = L && S.final && (L.finalDepRes || L.finalPart_dep);
    function cnt(r) { return r.done && r.list ? r.list.cellCount : r.found || 0; }
    $("cntPrec").textContent = !L ? "" : fp ? "(" + fmtNum(cnt(fp)) + (fp.done ? "" : "…") + (cnt(fp) === 1 ? " input)" : " inputs)") : "(" + fmtNum(L.precCount || 0) + ")";
    $("cntDep").textContent = !(L && S.hasDeps) ? "" : fd ? "(" + fmtNum(cnt(fd)) + (fd.done ? "" : "…") + (cnt(fd) === 1 ? " final)" : " finais)") : "(" + fmtNum(L.dep.cellCount) + ")";
    var fb = $("btnFinal");
    fb.classList.toggle("on", !!S.final);
    fb.setAttribute("aria-pressed", S.final ? "true" : "false");
    fb.title = S.tab === "prec"
      ? "Até o fim: lista só os inputs (valores digitados) que alimentam esta célula, por qualquer caminho. Calcula ao ligar; desligar cancela."
      : "Até o fim: lista só os destinos finais (células no fim da cadeia que usam esta). Calcula ao ligar.";
  }

  function renderList() {
    var list = $("list");
    list.innerHTML = "";
    $("preview").textContent = "";
    S.rows = [];
    if (!S.level) return;
    if (S.final) renderFinal(list);
    else if (S.tab === "prec") renderTree(list);
    else renderDeps(list);
  }

  function renderTree(list) {
    var L = S.level;
    $("filter").classList.add("hidden");
    if (!L.tree) {
      appendRootRow(list);
      var empty = L.info.valueType === "Empty" ? "Nenhuma: a célula está vazia." : "Nenhuma: a célula é um input (valor digitado, sem fórmula).";
      if (S.hasDeps && L.dep.cellCount) empty += " Em \"Para onde vai\" (tecla Tab) você vê " + (L.dep.cellCount === 1 ? "a célula que a usa." : "as " + L.dep.cellCount + " células que a usam.");
      list.appendChild(el("div", "empty", empty));
      return;
    }
    var visible = [];
    function walk(n) { visible.push(n); if (n.expanded && n.children) n.children.forEach(walk); }
    walk(L.tree.root);
    if (L.tree.extra.length) {
      if (!L.tree.extraNode) {
        L.tree.extraNode = { depth: 0, text: "Outras células usadas (detectadas pelo Excel)", resText: fmtNum(L.tree.extra.length) + (L.tree.extra.length === 1 ? " célula" : " células"), refs: L.tree.extra, expandable: true, childAsts: [], kind: "extra" };
      }
      walk(L.tree.extraNode);
    }
    $("filter").classList.toggle("hidden", visible.length < FILTER_FROM && !S.filter);
    if (S.filter) {
      // keep the rows that match, and the rows above them in the tree
      var keepSet = new Set();
      visible.forEach(function (n) {
        var hay = ((n.text || "") + " " + (n.formulaHint || "") + " " + (n.resText || "") + " " + (n.cellRef ? n.cellRef.sheet : "")).toLowerCase();
        if (hay.indexOf(S.filter) >= 0) for (var p = n; p; p = p.parent) keepSet.add(p);
      });
      visible = visible.filter(function (n) { return n.isRoot || keepSet.has(n); });
      if (visible.length <= 1) { visible.forEach(function (n) { list.appendChild(treeRow(n)); }); list.appendChild(el("div", "empty", "Nada encontrado com esse filtro (procura só nas partes abertas). Esc limpa o filtro.")); return; }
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
    row.appendChild(el("span", "f", n.formulaHint || ""));
    var isInput = n.info && n.info.cells === 1 && !n.info.isFormula && n.info.valueType !== "Empty";
    if (isInput) row.appendChild(el("span", "tag", "input"));
    var cyclic = n.cellRef && S.path.some(function (p) { return key(p) === key(n.cellRef); });
    if (cyclic) row.appendChild(el("span", "tag cyc", "já na trilha"));
    if (n.cellRef) hiddenTag(row, n.cellRef, knownHidden(n.cellRef.sheet, n.cellRef.address));
    if (n.returned) row.appendChild(returnedChip(n.returned));
    var vEl = el("span", "v", n.resText);
    if (n.resText === "—") vEl.title = "Sem resultado próprio calculado aqui: abra (▸) para ver as partes.";
    row.appendChild(vEl);
    var canDrill = !!(n.cellRef && !cyclic && n.info && n.info.cells === 1 && !n.isRoot);
    var go = el("button", "go" + (canDrill ? "" : " off"), "›");
    go.title = isInput ? "Entrar nesta célula: em \"Para onde vai\" você vê onde mais ela é usada" : "Entrar nesta célula (ela passa a ser a célula analisada)";
    go.onclick = function (e) { e.stopPropagation(); if (canDrill) drill(n.cellRef); };
    row.appendChild(go);
    addRow(row, { kind: "tree", node: n, refs: n.refs, ref: n.cellRef || (n.refs && n.refs[0]), canDrill: canDrill });
    row.ondblclick = function () { if (canDrill) drill(n.cellRef); else toggle(n); };
    return row;
  }

  /** "↳ Tabela!B254": the cell an INDEX/VLOOKUP/HLOOKUP/XLOOKUP took its value from. */
  function returnedChip(rt) {
    var b = el("button", "ret" + (rt.checked ? "" : " unchecked"), "↳ " + label(rt.ref, cur().sheet) + (rt.checked ? "" : " ?"));
    b.title = (rt.checked ? "Célula retornada: o valor veio de " : "Célula indicada pela busca (o painel não conseguiu conferir o valor): ") + fullLabel(rt.ref) + " = " + rt.info.text + ". Clique (ou tecla R com a linha selecionada) para entrar nela.";
    b.onclick = function (e) { e.stopPropagation(); drill(rt.ref); };
    b.ondblclick = function (e) { e.stopPropagation(); };
    return b;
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

  /** First row of "Para onde vai" and "Até o fim": the analyzed cell itself, as in "De onde vem". */
  function appendRootRow(list) {
    var info = S.level.info, ref = cur();
    var row = el("div", "row trow root");
    row.appendChild(el("span", "tg", ""));
    row.appendChild(el("span", "x", label(ref, ref.sheet)));
    row.appendChild(el("span", "f", info.isFormula ? F.toSemicolons(info.formula) : ""));
    if (!info.isFormula && info.valueType !== "Empty") row.appendChild(el("span", "tag", "input"));
    hiddenTag(row, ref, knownHidden(ref.sheet, ref.address));
    row.appendChild(el("span", "v", describe(info)));
    row.appendChild(el("button", "go off", "›"));
    row.title = "Célula analisada. ← aqui volta ao nível anterior da trilha.";
    addRow(row, { kind: "root", ref: ref, refs: [ref], info: info });
    list.appendChild(row);
  }

  function renderDeps(list) {
    var L = S.level;
    if (S.hasDeps) appendRootRow(list);
    if (!S.hasDeps) { $("filter").classList.add("hidden"); list.appendChild(el("div", "empty", "Esta versão do Excel não informa dependentes aos suplementos.")); return; }
    if (!L.dep.rows.length) { $("filter").classList.add("hidden"); list.appendChild(el("div", "empty", "Nenhuma célula usa esta. Tab volta para \"De onde vem\".")); return; }
    renderCellList(list, L.dep, L.infoMap);
    if (L.dep.notListed) list.appendChild(el("div", "empty", "… e mais " + fmtNum(L.dep.notListed) + " células (não listadas)."));
  }

  /** "Até o fim" view, computed when switched on. Switching it off cancels. */
  function renderFinal(list) {
    $("filter").classList.add("hidden");
    var dir = S.tab, L = S.level, myId = S.renderId, resKey = dir === "prec" ? "finalPrecRes" : "finalDepRes", partKey = "finalPart_" + dir;
    appendRootRow(list);
    if (dir === "prec" && !L.info.isFormula) { list.appendChild(el("div", "empty", "A célula não tem fórmula: ela mesma é um input.")); return; }
    if (L[resKey]) return drawFinal(list, L[resKey], dir);
    if (L[partKey] && L[partKey].list) drawFinal(list, L[partKey], dir);
    else list.appendChild(el("div", "empty", "Mapeando a cadeia… " + (dir === "prec" ? "os inputs" : "os destinos finais") + " aparecem aqui à medida que são encontrados. O Excel continua livre. Para parar, desligue \"Até o fim\" (botão ou tecla F)."));
    if (L.finalBusy === dir) return;
    L.finalBusy = dir;
    busy(true);
    var lastDraw = Date.now();
    function progress(res) {
      L[partKey] = res;
      if (res.done || Date.now() - lastDraw < 1500) { if (S.final && S.tab === dir && S.level === L) renderTabs(); return; }
      lastDraw = Date.now();
      if (S.final && S.tab === dir && S.level === L) { res.build(); redrawFinal(); }
    }
    computeFinal(dir, progress).then(function (res) {
      L[resKey] = res; L[partKey] = null;
      if (S.final && S.tab === dir && S.level === L) redrawFinal();
    }).catch(function (e) {
      L[dir === "prec" ? "finalPrec" : "finalDep"] = null; L[partKey] = null;
      if (!(e && e.cancelled) && S.final) showMsg(friendlyError(e), true);
    }).then(function () {
      L.finalBusy = null; busy(false);
      // switched off and on again while it was stopping: start over
      if (S.final && S.level === L && !L[resKey] && myId === S.renderId) renderList();
    });
  }
  /** Draws the list again keeping the highlighted row (the map grows while you look at it). */
  function redrawFinal() {
    var selRef = S.rows[S.sel] && S.rows[S.sel].ref, top = $("list").scrollTop;
    renderTabs(); renderList();
    var idx = 0;
    if (selRef) S.rows.forEach(function (r, i) { if (r.ref && key(r.ref) === key(selRef)) idx = i; });
    if (S.rows.length) select(idx, false);
    $("list").scrollTop = top;
  }
  function drawFinal(list, res, dir) {
    var n = res.list ? res.list.cellCount : res.found || 0, head;
    if (dir === "prec") head = n ? fmtNum(n) + (n === 1 ? " input alimenta" : " inputs alimentam") + " esta célula, por algum caminho." : "Nenhum input encontrado.";
    else if (n) head = fmtNum(n) + (n === 1 ? " destino final" : " destinos finais") + ": células no fim da cadeia, que nenhuma outra usa.";
    else head = res.circular ? "Cadeia circular: a cadeia volta para esta célula e não tem um fim." : (res.scanned ? "Nenhum destino final encontrado." : "Nenhum destino final: nenhuma célula usa esta.");
    var notes = [];
    if (!res.done) head = "Mapeando… " + fmtNum(n) + (dir === "prec" ? (n === 1 ? " input encontrado" : " inputs encontrados") : (n === 1 ? " destino final encontrado" : " destinos finais encontrados")) + " até agora.";
    if (res.done && res.elapsed > 3000) notes.push("Mapeamento concluído em " + fmtSecs(res.elapsed) + ".");
    if (res.scanned) notes.push((res.done ? "Analisadas " : "Lidas até agora ") + fmtNum(res.scanned) + " células da cadeia.");
    if (res.partial) notes.push("Parou no limite de segurança (" + fmtNum(MAP_MAX) + " células): o resultado é parcial.");
    if (res.dynamic) notes.push(fmtNum(res.dynamic) + (res.dynamic === 1 ? " fórmula usa" : " fórmulas usam") + " INDIRECT ou OFFSET: o caminho delas pode estar incompleto.");
    if (res.skippedAreas) notes.push(dir === "prec" ? fmtNum(res.skippedAreas) + " intervalos não puderam ser lidos (por exemplo, aba que não existe mais)." : "Colunas ou linhas inteiras não foram lidas célula a célula.");
    if (res.circular && n) notes.push("A cadeia tem referência circular.");
    if (res.unchecked) notes.push("O Excel não respondeu para " + fmtNum(res.unchecked) + (res.unchecked === 1 ? " célula" : " células") + " (por exemplo, em modo de edição): o resultado pode estar incompleto.");
    if (dir === "prec") notes.push("Números escritos dentro das fórmulas não entram.");
    list.appendChild(el("div", "final-h", head));
    if (notes.length) list.appendChild(el("div", "final-n", notes.join(" ")));
    if (n) renderCellList(list, res.list, res.infoMap, res.tags);
  }

  /** Draws a cell list: sheet titles, single cells and groups of copied formulas. */
  function renderCellList(list, data, infoMap, tags) {
    tags = tags || {};
    $("filter").classList.toggle("hidden", data.cellCount < FILTER_FROM && !S.filter);
    var shown = 0, hidden = 0, pendingSheet = null, curSheet = cur().sheet;
    data.rows.forEach(function (row) {
      if (row.kind === "sheet") { pendingSheet = row; return; }
      if (row.kind === "group") {
        if (S.filter && !matches(row, null)) return;
        flushSheet(); appendBig(row); return;
      }
      if (row.kind === "cluster") {
        var hits = row.cells.filter(function (c) { return matches({ ref: c }, infoMap[key(c)]); });
        if (!hits.length) return;
        if (shown >= S.limit) { hidden += hits.length; return; }
        flushSheet();
        var open = !!S.level.openClusters[row.id] || !!S.filter;
        appendCluster(row, open);
        shown++;
        if (open) hits.forEach(function (c) {
          if (shown >= S.limit) { hidden++; return; }
          appendCell({ ref: c, inCluster: row }, infoMap[key(c)]); shown++;
        });
        return;
      }
      var info = infoMap[key(row.ref)];
      if (!matches(row, info)) return;
      if (shown >= S.limit) { hidden++; return; }
      flushSheet();
      appendCell(row, info);
      shown++;
    });
    if (hidden) {
      var more = el("button", "more", "Mostrar mais " + fmtNum(Math.min(PAGE, hidden)) + " (restam " + fmtNum(hidden) + ")");
      list.appendChild(more);
      addRow(more, { kind: "more", refs: [] });
      more.onclick = function () {
        var at = S.sel; S.limit += PAGE; renderList();
        if (S.rows.length) select(Math.min(at, S.rows.length - 1), false);
        $("list").focus();
      };
    }
    if (S.rows.length <= 1 && S.filter) list.appendChild(el("div", "empty", "Nada encontrado com esse filtro. Esc limpa o filtro."));

    function flushSheet() {
      if (!pendingSheet) return;
      if (data.sheets > 1 || pendingSheet.sheet !== curSheet) list.appendChild(el("div", "sheet-h", pendingSheet.sheet + " (" + pendingSheet.count + ")"));
      pendingSheet = null;
    }
    function appendBig(g) {
      var row = el("div", "row trow group");
      row.appendChild(el("span", "tg", ""));
      row.appendChild(el("span", "x", g.ref.address));
      row.appendChild(el("span", "f", ""));
      row.appendChild(el("span", "v", "intervalo inteiro (não listado)"));
      row.appendChild(el("button", "go off", "›"));
      addRow(row, { kind: "group", ref: g.ref, refs: [g.ref] });
      list.appendChild(row);
    }
    function appendCluster(c, open) {
      var first = infoMap[key(c.cells[0])];
      var row = el("div", "row trow cluster");
      var tg = el("span", "tg", open ? "▾" : "▸");
      tg.onclick = function (e) { e.stopPropagation(); toggleCluster(c); };
      row.appendChild(tg);
      row.appendChild(el("span", "x", (c.sheet === curSheet ? "" : F.quoteSheet(c.sheet) + "!") + c.label));
      row.appendChild(formulaEl(first, c.sheet));
      row.appendChild(el("span", "tag same" + (c.similar ? " similar" : "") + (c.block ? " block" : ""), fmtNum(c.cells.length) + (c.block ? " inputs · bloco" : " células · " + (c.similar ? "mesma lógica" : "mesma fórmula"))));
      row.appendChild(el("span", "v", ""));
      row.appendChild(el("button", "go off", "›"));
      row.title = c.block ? "Bloco de valores digitados (inputs) em " + c.label + ". ▸ ou → abre a lista." : (c.similar
        ? "Mesma lógica em " + c.addrs.join(", ") + ", mas com referências fixas ($) que mudam de uma célula para outra, como se fossem relativas. Costuma ser fórmula ajustada à mão: vale conferir."
        : "Fórmula copiada em " + c.addrs.join(", ") + ".") + " Ao lado, a fórmula da primeira célula (" + c.cells[0].address + "). ▸ ou → abre a lista.";
      row.ondblclick = function () { toggleCluster(c); };
      var refs = c.addrs.slice(0, 30).map(function (a) { return { sheet: c.sheet, address: a }; });
      addRow(row, { kind: "cluster", cluster: c, refs: refs, ref: refs[0], open: open });
      list.appendChild(row);
    }
    function appendCell(r, info) {
      var isInput = info && !info.isFormula && info.valueType !== "Empty";
      var cyclic = S.path.some(function (p) { return key(p) === key(r.ref); });
      var canDrill = !cyclic;
      var row = el("div", "row trow" + (r.inCluster ? " in-group" : ""));
      row.appendChild(el("span", "tg", ""));
      row.appendChild(el("span", "x", r.inCluster ? r.ref.address : label(r.ref, curSheet)));
      row.appendChild(formulaEl(info, r.ref.sheet));
      if (isInput) row.appendChild(el("span", "tag", "input"));
      if (tags[key(r.ref)]) row.appendChild(el("span", "tag", tags[key(r.ref)]));
      if (cyclic) row.appendChild(el("span", "tag cyc", "já na trilha"));
      hiddenTag(row, r.ref, knownHidden(r.ref.sheet, r.ref.address));
      row.appendChild(el("span", "v", info ? describe(info) : ""));
      var go = el("button", "go" + (canDrill ? "" : " off"), "›");
      go.title = "Entrar nesta célula (ela passa a ser a célula analisada)";
      go.onclick = function (e) { e.stopPropagation(); if (canDrill) drill(r.ref); };
      row.appendChild(go);
      row.ondblclick = function () { if (canDrill) drill(r.ref); };
      addRow(row, { kind: "cell", ref: r.ref, refs: [r.ref], info: info, canDrill: canDrill, cluster: r.inCluster || null });
      list.appendChild(row);
    }
  }

  /** Formula of a listed cell, with the reference to the analyzed cell in bold. */
  function formulaEl(info, sheet) {
    var span = el("span", "f");
    if (!info || !info.isFormula) return span;
    var target = cur();
    F.tokenize(info.formula).forEach(function (t) {
      var txt = F.displayText(t);
      var nm = t.type === "name" && S.names[String(t.name).toUpperCase()];
      if ((t.type === "ref" && F.refCovers(t.address, t.sheet || sheet, target)) || (nm && F.refCovers(nm.address, nm.sheet, target))) span.appendChild(el("b", "hit", txt));
      else span.appendChild(document.createTextNode(txt));
    });
    return span;
  }

  // ---------- hidden rows and columns ----------
  // When the highlight reaches a cell in a hidden row or column, the panel shows it (Excel
  // follows) and keeps it visible while you trace. Everything it showed is hidden again when
  // the panel is closed or hidden, when a new analysis starts, or with "ocultar de novo".
  // The list is also kept in the browser storage, so leftovers are hidden next time.
  function hiddenKey(sheet, kind, id) { return sheet + "|" + kind + "|" + id; }
  function cellParts(address) { var m = /^([A-Z]+)(\d+)$/.exec(address); return m ? { col: m[1], row: m[2] } : null; }
  function isShown(ref, hidden) {
    var p = cellParts(ref.address);
    if (!p || !hidden) return false;
    var keys = S.unhidden.map(function (u) { return hiddenKey(u.sheet, u.kind, u.id); });
    return (!hidden.row || keys.indexOf(hiddenKey(ref.sheet, "row", p.row)) >= 0) && (!hidden.col || keys.indexOf(hiddenKey(ref.sheet, "col", p.col)) >= 0);
  }
  function sheetShown(sheet) { return S.unhidden.some(function (u) { return u.kind === "sheet" && u.sheet === sheet; }); }
  function hiddenTag(row, ref, hidden) {
    var v0 = row.querySelector(".v");
    if (ref && (S.sheetHidden[ref.sheet] || sheetShown(ref.sheet))) {
      var on = sheetShown(ref.sheet);
      var ts = el("span", "tag hid" + (on ? " shown" : ""), on ? "aba reexibida" : "aba oculta");
      ts.title = on
        ? "A aba " + ref.sheet + " estava oculta. O Rastreador mostrou para você ver; ela volta a ficar oculta ao fechar o painel, numa nova análise ou em \"ocultar de novo\"."
        : "A aba " + ref.sheet + " está oculta no Excel. Ao chegar nesta célula, o Rastreador mostra a aba para você ver.";
      row.insertBefore(ts, v0 || null);
    }
    if (!hidden || !(hidden.row || hidden.col)) {
      // Hidden before but already shown by the panel (for example through a whole column A:A)
      var p0 = ref && cellParts(ref.address);
      if (!p0) return null;
      var byRow = S.unhidden.some(function (u) { return u.sheet === ref.sheet && u.kind === "row" && String(u.id) === p0.row; });
      var byCol = S.unhidden.some(function (u) { return u.sheet === ref.sheet && u.kind === "col" && u.id === p0.col; });
      if (!byRow && !byCol) return null;
      hidden = { row: byRow, col: byCol };
    }
    var what = hidden.row && hidden.col ? "linha e coluna ocultas" : hidden.row ? "linha oculta" : "coluna oculta";
    var shown = isShown(ref, hidden);
    var t = el("span", "tag hid" + (shown ? " shown" : ""), shown ? "reexibida" : "oculta");
    t.title = shown
      ? "Estava " + what + ". O Rastreador mostrou para você ver; volta a ficar oculta ao fechar o painel, numa nova análise ou em \"ocultar de novo\"."
      : "Está em " + what + " no Excel. Ao chegar nesta célula, o Rastreador mostra para você ver.";
    var v = row.querySelector(".v");
    row.insertBefore(t, v || null);
    return t;
  }
  function knownHidden(sheet, address) {
    var h = S.hiddenMap[sheet + "!" + address];
    return h && (h.row || h.col) ? h : null;
  }
  /** Before Excel selects a hidden cell, show its row/column. */
  function autoUnhide(sheet, addrs) {
    var todo = [];
    addrs.forEach(function (a) {
      var h = knownHidden(sheet, a), p = cellParts(a);
      if (!h || !p) return;
      if (h.row) todo.push({ sheet: sheet, kind: "row", id: p.row });
      if (h.col) todo.push({ sheet: sheet, kind: "col", id: p.col });
    });
    var have = S.unhidden.map(function (u) { return hiddenKey(u.sheet, u.kind, u.id); });
    todo = todo.filter(function (u, i) { var k = hiddenKey(u.sheet, u.kind, u.id); return have.indexOf(k) < 0 && todo.findIndex(function (x) { return hiddenKey(x.sheet, x.kind, x.id) === k; }) === i; });
    if (!todo.length) return Promise.resolve();
    return Excel.run(function (ctx) {
      // What the panel knows may be old (rows inserted since): check Excel first, and only
      // show (and remember) what is really hidden now
      var rs = todo.map(function (u) {
        var r = ctx.workbook.worksheets.getItem(u.sheet).getRange(u.id + ":" + u.id);
        r.load(u.kind === "row" ? "rowHidden" : "columnHidden");
        return r;
      });
      return ctx.sync().then(function () {
        todo = todo.filter(function (u, i) { return u.kind === "row" ? rs[i].rowHidden === true : rs[i].columnHidden === true; });
        todo.forEach(function (u) {
          var r = ctx.workbook.worksheets.getItem(u.sheet).getRange(u.id + ":" + u.id);
          if (u.kind === "row") r.rowHidden = false; else r.columnHidden = false;
        });
        return ctx.sync();
      });
    }).then(function () {
      S.unhidden = S.unhidden.concat(todo);
      saveUnhidden(); refreshHiddenUi();
    }).catch(function (e) {
      showMsg("Não foi possível mostrar a linha ou coluna oculta (a planilha pode estar protegida, ou a linha está escondida por um filtro). Detalhe: " + ((e && (e.message || e.code)) || e), true);
    });
  }
  /** Ranges (A:A, B5:B400, 3:5): shows the hidden columns and rows they cover, like a cell's. */
  function rangeUnhide(sheet, addrs) {
    var ranges = addrs.filter(function (a) { return !cellParts(a); }).map(rectOf).filter(Boolean);
    if (!ranges.length) return Promise.resolve();
    return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets.getItem(sheet), probes = [], seen = {};
      function probe(kind, id) {
        var k = kind + id;
        if (seen[k] || S.unhidden.some(function (u) { return u.sheet === sheet && u.kind === kind && String(u.id) === String(id); })) return;
        seen[k] = 1;
        var r = ws.getRange(id + ":" + id); r.load(kind === "row" ? "rowHidden" : "columnHidden");
        probes.push({ kind: kind, id: String(id), r: r });
      }
      ranges.forEach(function (q) {
        if (q.c2 - q.c1 < 60) for (var c = q.c1; c <= q.c2; c++) probe("col", F.numToCol(c));
        if (q.r2 - q.r1 < 500) for (var r = q.r1; r <= q.r2; r++) probe("row", r);
      });
      if (!probes.length) return null;
      return ctx.sync().then(function () {
        var todo = probes.filter(function (p) { return p.kind === "row" ? p.r.rowHidden === true : p.r.columnHidden === true; });
        if (!todo.length) return null;
        todo.forEach(function (p) { if (p.kind === "row") p.r.rowHidden = false; else p.r.columnHidden = false; });
        return ctx.sync().then(function () {
          S.unhidden = S.unhidden.concat(todo.map(function (p) { return { sheet: sheet, kind: p.kind, id: p.id }; }));
          saveUnhidden(); refreshHiddenUi();
          showMsg((todo.length === 1 ? unhiddenLabel({ sheet: sheet, kind: todo[0].kind, id: todo[0].id }).replace(/^./, function (c) { return c.toUpperCase(); }) + " reexibida" : todo.length + " linhas ou colunas reexibidas") + ". Volta a ficar oculto ao sair (ou em \"ocultar de novo\").", false);
        });
      });
    }).catch(function () { /* best effort: the selection still happens */ });
  }
  function rehide() {
    if (!S.unhidden || !S.unhidden.length) return Promise.resolve();
    var list = S.unhidden; S.unhidden = [];
    // One item at a time: a renamed, deleted or protected sheet must not stop the others
    var failed = [];
    var order = list.filter(function (u) { return u.kind !== "sheet"; }).concat(list.filter(function (u) { return u.kind === "sheet"; }));
    return order.reduce(function (p, u) {
      return p.then(function () {
        return Excel.run(function (ctx) {
          var ws = ctx.workbook.worksheets.getItem(u.sheet);
          if (u.kind === "row") ws.getRange(u.id + ":" + u.id).rowHidden = true;
          else if (u.kind === "col") ws.getRange(u.id + ":" + u.id).columnHidden = true;
          else ws.visibility = u.id === "VeryHidden" ? "VeryHidden" : "Hidden";
          return ctx.sync();
        }).catch(function (e) { if (!(e && e.code === "ItemNotFound")) failed.push(u); });
      });
    }, Promise.resolve()).then(function () {
      S.unhidden = failed.concat(S.unhidden);
      saveUnhidden(); refreshHiddenUi();
      if (failed.length) showMsg("Não foi possível ocultar de novo: " + failed.map(unhiddenLabel).join("; ") + " (a aba pode estar protegida). O botão \"ocultar de novo\" continua disponível.", true);
    });
  }
  function storeKey() {
    var url = "";
    try { url = (Office.context.document && Office.context.document.url) || ""; } catch (e) { /* */ }
    return url ? "rastreador.reexibidas." + url : null; // unsaved file: nothing to tie it to
  }
  function saveUnhidden() {
    var k = storeKey();
    if (!k) return;
    try { if (S.unhidden.length) localStorage.setItem(k, JSON.stringify(S.unhidden)); else localStorage.removeItem(k); } catch (e) { /* storage not available */ }
  }
  /** Hides again what an earlier session showed and could not hide (Excel closed meanwhile). */
  /** Asks before hiding what an earlier session left visible (it may be days later). */
  function restoreLeftovers() {
    var list = [], k = storeKey();
    if (!k) return;
    try { list = JSON.parse(localStorage.getItem(k) || "[]") || []; } catch (e) { return; }
    if (!list.length) return;
    S.unhidden = list;
    refreshHiddenUi();
    showAsk("Da última vez, o Rastreador deixou visível o que estava oculto: " + list.slice(0, 6).map(unhiddenLabel).join("; ") + (list.length > 6 ? "; …" : "") + ". Ocultar de novo?",
      [{ label: "Ocultar", fn: function () { rehide(); } },
       { label: "Deixar visível", fn: function () { S.unhidden = []; saveUnhidden(); refreshHiddenUi(); } }]);
  }
  /** Rows or columns inserted or deleted: the cells in the trail move with them, and the
   *  analyzed cell is read again at its new address. */
  function structureChanged(ev) {
    var sheet = S.sheetIds && S.sheetIds[ev.worksheetId], q = rectOf(String(ev.address || "").split("!").pop());
    if (!sheet || !q || !S.path.length) return;
    var isRow = ev.changeType.indexOf("Row") === 0, ins = /Inserted$/.test(ev.changeType);
    var a = isRow ? q.r1 : q.c1, b = isRow ? q.r2 : q.c2, n = b - a + 1, cut = -1, moved = false;
    S.path.forEach(function (p, i) {
      if (p.sheet !== sheet || cut >= 0) return;
      var m = /^([A-Z]+)(\d+)$/.exec(p.address);
      if (!m) return;
      var v = isRow ? +m[2] : colNum(m[1]);
      if (ins) { if (v >= a) { v += n; moved = true; } }
      else if (v >= a && v <= b) { cut = i; return; }
      else if (v > b) { v -= n; moved = true; }
      p.address = isRow ? m[1] + v : F.numToCol(v) + m[2];
    });
    if (cut === 0) { analyzeSelection(); return; }   // the analyzed cell itself was deleted: start from the selection
    if (cut > 0) { S.path = S.path.slice(0, cut); moved = true; }
    if (moved || S.path.some(function (p) { return p.sheet === sheet; })) {
      clearTimeout(S.structTimer);
      S.structTimer = setTimeout(function () { S.cache = {}; S.finalToken++; loadLevel(); }, 400);
    }
  }
  /** Rows or columns inserted or deleted while the panel keeps a list: move the numbers along. */
  function shiftUnhidden(ev) {
    var t = ev && ev.changeType;
    if (!/^(Row|Column)(Inserted|Deleted)$/.test(t || "")) return;
    S.hiddenMap = {};   // hidden marks were read by address: they no longer match
    structureChanged(ev);
    if (!S.unhidden.length) return;
    var sheet = S.sheetIds && S.sheetIds[ev.worksheetId];
    if (!sheet) return;
    var isRow = t.indexOf("Row") === 0, ins = /Inserted$/.test(t), q = rectOf(String(ev.address || "").split("!").pop());
    if (!q) return;
    var a = isRow ? q.r1 : q.c1, b = isRow ? q.r2 : q.c2, n = b - a + 1;
    S.unhidden = S.unhidden.filter(function (u) {
      if (u.sheet !== sheet || u.kind !== (isRow ? "row" : "col")) return true;
      var v = isRow ? +u.id : colNum(u.id);
      if (ins) { if (v >= a) v += n; }
      else { if (v >= a && v <= b) return false; if (v > b) v -= n; }
      u.id = isRow ? String(v) : F.numToCol(v);
      return true;
    });
    saveUnhidden(); refreshHiddenUi();
  }
  function unhiddenLabel(u) {
    if (u.kind === "sheet") return "aba " + u.sheet;
    return (u.kind === "row" ? "linha " : "coluna ") + (u.sheet === (S.level && cur().sheet) ? "" : F.quoteSheet(u.sheet) + "!") + u.id;
  }
  function refreshHiddenUi() {
    var b = $("btnRehide");
    if (b) {
      b.classList.toggle("hidden", !S.unhidden.length);
      var names = S.unhidden.map(unhiddenLabel);
      b.textContent = S.unhidden.length === 1 ? "ocultar de novo: " + names[0] : "ocultar de novo (" + S.unhidden.length + ")";
      b.title = "O Rastreador mostrou o que estava oculto: " + names.slice(0, 12).join("; ") + (names.length > 12 ? "; …" : "") + ". Clique para ocultar de novo agora.";
    }
    if (S.level) { var at = S.sel; renderList(); if (S.rows.length) select(Math.max(0, Math.min(at, S.rows.length - 1)), false); }
  }
  /** Finds which listed cells sit in hidden rows or columns (one read per row and column). */
  function detectHidden(cells) {
    var rows = {}, cols = {}, n = 0;
    cells.forEach(function (c) {
      var p = cellParts(c.address); if (!p) return;
      var rk = c.sheet + "|" + p.row, ck = c.sheet + "|" + p.col;
      if (!rows[rk] && n < 600) { rows[rk] = { sheet: c.sheet, addr: c.address }; n++; }
      if (!cols[ck] && n < 600) { cols[ck] = { sheet: c.sheet, addr: c.address }; n++; }
    });
    var rk = Object.keys(rows), ck = Object.keys(cols);
    if (!rk.length) return Promise.resolve();
    return Excel.run(function (ctx) {
      var rr = rk.map(function (k) { var x = ctx.workbook.worksheets.getItem(rows[k].sheet).getRange(rows[k].addr); x.load("rowHidden"); return x; });
      var cc = ck.map(function (k) { var x = ctx.workbook.worksheets.getItem(cols[k].sheet).getRange(cols[k].addr); x.load("columnHidden"); return x; });
      return ctx.sync().then(function () {
        var hr = {}, hc = {};
        rk.forEach(function (k, i) { if (rr[i].rowHidden === true) hr[k] = 1; });
        ck.forEach(function (k, i) { if (cc[i].columnHidden === true) hc[k] = 1; });
        cells.forEach(function (c) {
          var p = cellParts(c.address); if (!p) return;
          var h = { row: !!hr[c.sheet + "|" + p.row], col: !!hc[c.sheet + "|" + p.col] };
          if (h.row || h.col) S.hiddenMap[c.sheet + "!" + c.address] = h;
        });
      });
    }).catch(function () { /* optional */ });
  }
  /** Workbook names that point to a range, to recognize them inside formulas. */
  function loadNames() {
    return Excel.run(function (ctx) {
      var names = ctx.workbook.names;
      names.load("items/name,items/type");
      return ctx.sync().then(function () {
        var rs = names.items.filter(function (n) { return n.type === "Range"; }).map(function (n) {
          var r = n.getRangeOrNullObject(); r.load("address"); return { name: n.name, r: r };
        });
        return ctx.sync().then(function () {
          var map = {};
          rs.forEach(function (x) { if (!x.r.isNullObject) { var p = F.parseFullAddress(x.r.address); map[x.name.toUpperCase()] = p; } });
          S.names = map;
        });
      }).then(function () {
        var ws = ctx.workbook.worksheets;
        ws.load("items/name,items/visibility,items/id");
        return ctx.sync().then(function () {
          var vis = {}, ids = {};
          ws.items.forEach(function (w) { ids[w.id] = w.name; });
          S.sheetIds = ids;
          ws.items.forEach(function (w) { if (w.visibility !== "Visible") vis[w.name] = w.visibility; });
          S.sheetHidden = vis;
          if (S.level) refreshHiddenUi();
        });
      });
    }).catch(function () { /* optional */ });
  }


  function toggleCluster(c, focusChild) {
    if (S.filter) return;
    S.level.openClusters[c.id] = !S.level.openClusters[c.id];
    renderList();
    var idx = 0;
    S.rows.forEach(function (r, i) { if (r.kind === "cluster" && r.cluster === c) idx = i; });
    select(focusChild && S.level.openClusters[c.id] ? idx + 1 : idx, false);
  }

  function matches(row, info) {
    if (!S.filter) return true;
    var hay = (row.ref.sheet + "!" + row.ref.address + " " + (info && info.formula ? F.toSemicolons(info.formula) : "") + " " + (info && info.text != null ? info.text : "")).toLowerCase();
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
    showPreview(r);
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

  // ---------- shortcut diagnosis: what Excel really has for our two actions ----------
  function actionIds() { return manifestVersion() >= 4 ? ["RastreadorPrecedentes", "RastreadorDependentes"] : ["RastrearDeOndeVem", "RastrearParaOndeVai"]; }
  function defaultKeys() { var ids = actionIds(), m = {}; m[ids[0]] = "Ctrl+Q"; m[ids[1]] = "Ctrl+Shift+Q"; return m; }
  function shortcutsApi() {
    return window.Office && Office.actions && Office.actions.getShortcuts && Office.context.requirements.isSetSupported("KeyboardShortcuts", "1.1");
  }
  function errText(e) { return (e && (e.message || e.code)) || String(e); }
  function keyName(v) { return String(v).replace(/CTRL/i, "Ctrl").replace(/SHIFT/i, "Shift").replace(/ALT/i, "Alt"); }
  function shortcutLogText() {
    var log = S.shortcutLog || [];
    if (!log.length) return "Nenhum atalho recebido desde que o painel abriu.";
    return "Últimos atalhos recebidos: " + log.map(function (x) {
      return x.at.toLocaleTimeString() + " " + (x.tab === "prec" ? "De onde vem" : "Para onde vai") + (x.note ? " (" + x.note + ")" : "");
    }).join("; ") + ".";
  }
  function showShortcuts() {
    var box = $("keysNow");
    if (!box) return;
    var last = shortcutLogText(), ids = actionIds();
    if (!shortcutsApi()) { box.textContent = "Este Excel não informa os atalhos ativos ao suplemento. " + last; return; }
    box.textContent = "Consultando…";
    Promise.resolve(Office.actions.getShortcuts()).then(function (m) {
      function show(v) { return v ? keyName(v) : "nenhum (conflito resolvido a favor de outro comando)"; }
      var text = "Atalhos ativos agora: De onde vem = " + show(m[ids[0]]) + "; Para onde vai = " + show(m[ids[1]]) + ".";
      var olds = Object.keys(OLD_ACTIONS).filter(function (id) { return ids.indexOf(id) < 0 && m[id]; });
      if (olds.length) text += " Nomes antigos ainda registrados: " + olds.map(function (id) { return (OLD_ACTIONS[id] === "prec" ? "De onde vem" : "Para onde vai") + " = " + keyName(m[id]); }).join("; ") + ".";
      box.textContent = text + " " + last;
      if (!Office.actions.areShortcutsInUse) return;
      return Promise.resolve(Office.actions.areShortcutsInUse(["Ctrl+Q", "Ctrl+Shift+Q"])).then(function (r) {
        var busy = (r || []).filter(function (x) { return x && x.inUse; }).map(function (x) { return keyName(x.shortcut); });
        box.textContent = text + " Teclas também usadas por outro comando: " + (busy.length ? busy.join(", ") : "nenhuma") + ". " + last;
      }).catch(function () { /* optional */ });
    }).catch(function (e) { box.textContent = "Não consegui consultar os atalhos (" + errText(e) + "). " + last; });
  }
  function resetShortcuts() {
    if (!shortcutsApi() || !Office.actions.replaceShortcuts) { $("keysNow").textContent = "Este Excel não permite que o suplemento ajuste os atalhos."; return; }
    Promise.resolve(Office.actions.replaceShortcuts(defaultKeys())).then(function () { showShortcuts(); })
      .catch(function (e) { $("keysNow").textContent = "O Excel recusou o ajuste dos atalhos (" + errText(e) + ")."; });
  }
  /** Removes keys saved by "Ajustar" (they stay in the user's Office settings and override the manifest). */
  function clearShortcuts() {
    if (!shortcutsApi() || !Office.actions.replaceShortcuts) { $("keysNow").textContent = "Este Excel não permite que o suplemento ajuste os atalhos."; return; }
    var all = Object.keys(ACTIONS).concat(Object.keys(OLD_ACTIONS)), errs = [];
    all.reduce(function (p, id) {
      return p.then(function () {
        var m = {}; m[id] = null;
        return Promise.resolve(Office.actions.replaceShortcuts(m)).catch(function (e) { errs.push(errText(e)); });
      });
    }, Promise.resolve()).then(function () {
      showShortcuts();
      if (errs.length === all.length) $("keysNow").textContent = "O Excel não aceitou limpar os atalhos (" + errs[0] + ").";
    });
  }

  function toggleHelp(show) {
    var h = $("help"), on = show == null ? h.classList.contains("hidden") : show;
    h.classList.toggle("hidden", !on);
    if (on) showShortcuts();
    if (on) $("helpClose").focus(); else $("list").focus();
  }

  function reloadPane() {
    // Loads the panel again from the site (newest version) and restarts it, like turning it off and on.
    if (S.undo.length && !S.reloadArmed) {
      S.reloadArmed = true;
      showMsg("Recarregar apaga o \"Desfazer alteração\" do painel (o Ctrl+Z do Excel continua valendo). Clique em ↻ de novo para confirmar.", false, true);
      setTimeout(function () { S.reloadArmed = false; }, 6000);
      return;
    }
    rehide().then(function () {
      var u = new URL(window.location.href);
      u.searchParams.set("t", String(Date.now()));
      window.location.replace(u.toString());
    });
  }

  /** Bottom line. For a cell that uses the analyzed one, its reference is bold, as in the list. */
  function showPreview(r) {
    var box = $("preview");
    if (r.kind !== "root" && r.kind !== "more" && r.kind !== "cluster" && r.kind !== "tree" && r.info && r.info.isFormula) {
      box.textContent = "";
      box.appendChild(document.createTextNode(fullLabel(r.ref) + "  "));
      var f = formulaEl(r.info, r.ref.sheet); f.className = "";
      box.appendChild(f);
      box.appendChild(document.createTextNode("  →  " + describe(r.info)));
      return;
    }
    box.textContent = previewText(r);
  }
  function previewText(r) {
    if (r.kind === "root") return fullLabel(r.ref) + (r.info && r.info.isFormula ? "  " + F.toSemicolons(r.info.formula) : "") + "  =  " + describe(r.info) + "  (célula analisada)";
    if (r.kind === "more") return "Enter ou → mostra mais itens.";
    if (r.kind === "cluster") return F.quoteSheet(r.cluster.sheet) + "!" + r.cluster.addrs.join(", ") + "  ·  " + r.cluster.cells.length + " células com a mesma fórmula copiada";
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
    if (e.key === "Escape") {
      if (e.target && e.target.id === "editBox") return;
      e.preventDefault();
      if (!$("help").classList.contains("hidden")) { toggleHelp(false); return; }
      if (S.askRehide) { keepUnhidden(); hidePane(); return; }   // second Esc: keep them visible
      if (S.filter) { S.filter = ""; $("filter").value = ""; S.limit = PAGE; S.sel = -1; renderList(); if (S.rows.length) select(0, false); $("list").focus(); return; }
      if (S.unhidden.length) { askRehide(); return; }
      hidePane();
      return;
    }
    if (S.askRehide) {
      if (e.key === "Enter") { e.preventDefault(); endAsk(); hidePane(); return; }   // hidePane hides them again
      endAsk();
    }
    if (!$("help").classList.contains("hidden")) return;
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
      case "r": case "R":
        if (inFilter || !r || e.ctrlKey || e.altKey || e.metaKey) return;
        if (r.kind === "tree" && r.node.returned) { e.preventDefault(); drill(r.node.returned.ref); }
        break;
      case "ArrowRight":
        if (inFilter || !r) return;
        e.preventDefault();
        if (r.kind === "tree") {
          var n = r.node;
          if (n.expandable && !n.expanded) toggle(n);
          else if (n.expandable && n.expanded && n.children && n.children.length) moveTo(S.sel + 1);
          else if (r.canDrill) drill(n.cellRef);
        } else if (r.kind === "cluster") {
          if (!r.open) toggleCluster(r.cluster); else moveTo(S.sel + 1);
        } else if (r.kind === "more") r.el.click();
        else if (r.kind === "root") moveTo(S.sel + 1);
        else if (r.canDrill) drill(r.ref);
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
        if (r && r.kind === "cluster" && r.open && !S.filter) { toggleCluster(r.cluster); return; }
        if (r && r.kind === "cell" && r.cluster) {
          var ci = -1;
          S.rows.forEach(function (x, i) { if (x.kind === "cluster" && x.cluster === r.cluster) ci = i; });
          if (ci >= 0) { moveTo(ci); return; }
        }
        // In "Para onde vai" and "Até o fim", ← from any row goes to the analyzed cell first
        if (r && r.kind !== "tree" && r.kind !== "root" && S.rows[0] && S.rows[0].kind === "root") { moveTo(0); return; }
        upTo(S.path.length - 2);
        break;
      case "Backspace":
        if (inFilter) return;
        e.preventDefault(); upTo(S.path.length - 2); break;
      case "Enter":
        e.preventDefault();
        if (r && r.kind === "more") r.el.click();
        else if (r) goTo(r.refs);
        break;
      case "Tab":
        e.preventDefault(); setTab(S.tab === "prec" ? "dep" : "prec"); break;
      case "f": case "F":
        if (inFilter || e.ctrlKey || e.altKey || e.metaKey) return;
        e.preventDefault(); setFinal(!S.final); break;
    }
  }

  // ---------- editing a formula (only when you click Aplicar) ----------
  S.undo = [];
  /** Double click anywhere on the formula opens the editor; on a piece, that piece is selected. */
  function onFormulaDblClick(e) {
    var info = S.level && S.level.info;
    if (!info || !info.isFormula) return;
    var hit = (S.fspans || []).filter(function (sp) { return sp.el === e.target || sp.el.contains(e.target); })[0];
    var tok = hit && hit.tok && hit.tok.type !== "space" ? { start: hit.tok.start, type: hit.tok.type, address: hit.tok.address } : null;
    if (window.getSelection) try { window.getSelection().removeAllRanges(); } catch (x) { /* */ }
    openEditor(tok);
  }
  function openEditor(selectTok) {
    var info = S.level && S.level.info;
    if (!info || !info.isFormula) return;
    $("editPane").classList.remove("hidden");
    $("formulaBox").classList.add("hidden");
    $("btnEdit").classList.add("hidden");
    $("editBefore").textContent = info.formulaLocal;
    var box = $("editBox");
    box.value = info.formulaLocal;
    box.focus();
    if (selectTok) {
      // select the double-clicked piece (reference, number, function...) so typing replaces it
      var toks = F.tokenize(info.formula), pos = 0, range = null;
      toks.forEach(function (t) {
        var txt = F.displayText(t);
        if (t.start === selectTok.start) range = [pos, pos + txt.length];
        pos += txt.length;
      });
      var shown = toks.map(F.displayText).join("");
      if (range && shown === info.formulaLocal) box.setSelectionRange(range[0], range[1]);
      else if (selectTok.type === "ref") {
        var want = selectTok.address.replace(/\$/g, "").toUpperCase();
        var hit = F.tokenize(info.formulaLocal).filter(function (t) { return t.type === "ref" && t.address.replace(/\$/g, "").toUpperCase() === want; })[0];
        if (hit) box.setSelectionRange(hit.start, hit.end);
      } else box.setSelectionRange(box.value.length, box.value.length);
    } else box.setSelectionRange(box.value.length, box.value.length);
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
      r.load("text,formulasLocal");
      return ctx.sync().then(function () { S.lastWritten = r.formulasLocal[0][0]; return r.text[0][0]; });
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
    // Read the cell again first: it may have changed in Excel after the panel read it
    readFormulaLocal(ref).then(function (now) {
      if (now !== before.formula) { var ch = new Error("changed"); ch.changedTo = now; throw ch; }
      return writeFormula(ref, next);
    }).then(function (newText) {
      S.undo.push({ ref: ref, formula: before.formula, after: S.lastWritten });
      S.lastUndoKey = key(ref);
      $("btnUndo").classList.remove("hidden");
      $("btnUndo").title = "Voltar " + fullLabel(ref) + " para " + before.formula;
      closeEditor();
      S.lastEditMsg = "Fórmula de " + fullLabel(ref) + " alterada. Valor: " + before.text + " → " + newText + ". Para voltar, use \"Desfazer alteração\".";
      loadLevel();
    }).catch(function (e) {
      if (e && e.changedTo !== undefined) {
        $("editMsg").textContent = "A célula mudou no Excel depois que o painel a leu (agora: " + e.changedTo + "). Nada foi alterado. Feche o editor e confira antes de editar de novo.";
        S.cache = {};
        return;
      }
      $("editMsg").textContent = "O Excel não aceitou essa fórmula, e nada foi alterado. Confira os nomes das funções e os separadores (como na barra de fórmulas).";
      $("editMsg").title = "Detalhe técnico: " + ((e && (e.message || e.code)) || e);
    }).then(function () { busy(false); });
  }
  function undoEdit() {
    var last = S.undo[S.undo.length - 1];
    if (!last) return;
    busy(true);
    // If the cell changed after our edit (typed in Excel), ask for a second click before overwriting it
    readFormulaLocal(last.ref).then(function (now) {
      if (!last.force && last.after != null && now !== last.after) {
        last.force = true;
        showMsg("A célula " + fullLabel(last.ref) + " mudou depois da alteração feita aqui (agora: " + now + "). Clique em \"Desfazer alteração\" de novo para voltar mesmo assim para " + last.formula + ".", true);
        return null;
      }
      S.undo.pop();
      return writeFormula(last.ref, last.formula).then(function () {
      S.lastEditMsg = "Alteração desfeita: " + fullLabel(last.ref) + " voltou para " + last.formula + ".";
      if (!S.undo.length) { $("btnUndo").classList.add("hidden"); S.lastUndoKey = null; }
      else S.lastUndoKey = key(S.undo[S.undo.length - 1].ref);
      loadLevel();
      });
    }).catch(function (e) { showMsg(friendlyError(e), true); }).then(function () { busy(false); });
  }
  function readFormulaLocal(ref) {
    return Excel.run(function (ctx) {
      var r = ctx.workbook.worksheets.getItem(ref.sheet).getRange(ref.address);
      r.load("formulasLocal");
      return ctx.sync().then(function () { return r.formulasLocal[0][0]; });
    });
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
    else { kind.textContent = "input"; kind.className = "badge input"; kind.title = "Valor digitado, sem fórmula"; }
    $("cellValue").textContent = info.text;
    var box = $("formulaBox"), hints = [];
    box.innerHTML = "";
    S.fspans = [];
    if (info.isFormula) {
      var an = F.analyze(info.formula), colorOf = {}, ci = 0;
      // Long formulas: one argument per line, indented by level (button toggles it)
      var long = info.formula.length > LONG_FORMULA, lines = long && S.fmtLines !== false ? F.layout(info.formula, 46) : null;
      $("btnFmt").classList.toggle("hidden", !long);
      $("btnFmt").textContent = lines ? "Mostrar em uma linha" : "Mostrar em linhas";
      box.classList.toggle("lines", !!lines);
      var target = box;
      if (lines) {
        var toks = [];
        lines.forEach(function (ln) { ln.tokens.forEach(function (t, i) { toks.push({ t: t, line: ln, first: i === 0 }); }); });
      }
      (lines ? toks : F.tokenize(info.formula).map(function (t) { return { t: t }; })).forEach(function (item) {
        var t = item.t;
        if (item.first) { target = el("div", "fline"); target.style.paddingLeft = (item.line.indent * 14) + "px"; box.appendChild(target); }
        var span = el("span", "", F.displayText(t));
        S.fspans.push({ start: t.start, end: t.end, el: span, tok: t });
        if (t.type === "ref") {
          var ref = { sheet: t.sheet || info.sheet, address: t.address.replace(/\$/g, "").toUpperCase() };
          var k = key(ref);
          if (!colorOf[k]) colorOf[k] = "c" + (ci++ % 6);
          span.className = "tok-ref " + colorOf[k];
          span.title = "Selecionar " + fullLabel(ref);
          span.onclick = function () { goTo(ref); };
          span.title = "Clique: selecionar " + fullLabel(ref) + ". Duplo clique: editar a fórmula com esta referência marcada.";
        } else if (t.type === "name") span.className = "tok-name";
        else if (t.type === "func") span.className = "tok-func" + (an.dynamic.indexOf(t.name) >= 0 ? " tok-dyn" : "");
        else if (t.type === "string") span.className = "tok-string";
        else if (t.type === "number") span.className = "tok-number" + (an.hardStarts[t.start] ? " hard" : "");
        else if (t.type === "error") span.className = "tok-error";
        else if (t.type === "external") span.className = "tok-ext";
        target.appendChild(span);
      });
      if (an.hardcodedNumbers.length) hints.push({ cls: "", text: "Número fixo dentro da fórmula: " + an.hardcodedNumbers.join("; ") + ". Vale conferir se deveria vir de uma célula de premissa." });
      if (an.dynamic.length) hints.push({ cls: "warn", text: "Usa " + an.dynamic.join(" e ") + ": essa função monta o endereço durante o cálculo, e o Excel não consegue rastreá-lo. \"De onde vem\" pode estar incompleto." });
      if (an.external.length) hints.push({ cls: "warn", text: "Referência a outro arquivo (" + an.external.join("; ") + "): não é rastreada." });
    }
    $("hints").innerHTML = "";
    hints.forEach(function (h) { $("hints").appendChild(el("div", "hint " + h.cls, h.text)); });
  }
})();
