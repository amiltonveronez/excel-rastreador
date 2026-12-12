/*
 * taskpane.js: the side panel of the "Rastreador de Fórmulas" add-in (version 2).
 * Reads the workbook through the official Excel JavaScript API (Office.js).
 * It never sends workbook data anywhere: no network calls besides loading office.js.
 *
 * Model: a "path" (breadcrumb) of cells you walked through. The last cell of the path
 * is the cell being analyzed. The list shows ONE level: its direct precedents
 * ("De onde vem") or direct dependents ("Para onde vai"), one cell per row.
 */
(function () {
  "use strict";
  var F = window.FormulaParser;
  var PAGE = 50;              // rows shown before "Mostrar mais"
  var MAX_EXPAND = 2000;      // cells listed for one range
  var MAX_INFO = 1000;        // cells whose formula/value are loaded per level
  var FILTER_FROM = 15;       // show the filter box from this many cells

  var S = {
    path: [], tab: "prec", follow: false, hasDeps: false, suppressUntil: 0,
    selTimer: null, busy: 0, level: null, limit: PAGE, sel: -1, filter: "",
    renderId: 0, colorOf: {}
  };

  // ---------- helpers ----------
  function $(id) { return document.getElementById(id); }
  function key(ref) { return ref.sheet + "!" + ref.address; }
  function cur() { return S.path[S.path.length - 1]; }
  function label(ref, currentSheet) {
    return (ref.sheet === currentSheet ? "" : F.quoteSheet(ref.sheet) + "!") + ref.address;
  }
  function fullLabel(ref) { return F.quoteSheet(ref.sheet) + "!" + ref.address; }
  function fmtNum(n) {
    if (typeof n !== "number" || !isFinite(n)) return String(n);
    return n.toLocaleString(undefined, { maximumFractionDigits: 2 });
  }
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }
  function showMsg(text, isErr) { var m = $("msg"); m.textContent = text; m.className = "msg" + (isErr ? " err" : ""); }
  function hideMsg() { $("msg").className = "msg hidden"; }
  function busy(on) { S.busy += on ? 1 : -1; $("loading").classList.toggle("hidden", S.busy <= 0); }
  function friendlyError(e) { return "Algo deu errado ao ler a planilha: " + ((e && (e.message || e.code)) || String(e)); }

  // ---------- startup ----------
  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Excel) { showMsg("Este suplemento funciona apenas no Excel.", true); return; }
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.12")) {
      showMsg("Esta versão do Excel é antiga demais para o rastreamento de precedentes. Use o Microsoft 365 atualizado.", true);
      return;
    }
    S.hasDeps = Office.context.requirements.isSetSupported("ExcelApi", "1.15");
    $("btnUse").onclick = analyzeSelection;
    $("chkFollow").onchange = function (e) { S.follow = e.target.checked; if (S.follow) analyzeSelection(); };
    $("tabPrec").onclick = function () { setTab("prec"); };
    $("tabDep").onclick = function () { setTab("dep"); };
    $("filter").oninput = function (e) { S.filter = e.target.value.trim().toLowerCase(); S.limit = PAGE; S.sel = -1; renderList(); };
    document.addEventListener("keydown", onKey);
    Excel.run(function (ctx) {
      ctx.workbook.onSelectionChanged.add(onSelectionChanged);
      return ctx.sync();
    }).catch(function () { /* optional */ });
    analyzeSelection();
  });

  function onSelectionChanged() {
    if (!S.follow || Date.now() < S.suppressUntil) return;
    clearTimeout(S.selTimer);
    S.selTimer = setTimeout(analyzeSelection, 300);
  }

  // ---------- Excel reads ----------
  function analyzeSelection() {
    busy(true);
    Excel.run(function (ctx) {
      var cell = ctx.workbook.getActiveCell();
      cell.load("address");
      return ctx.sync().then(function () { return F.parseFullAddress(cell.address); });
    }).then(function (ref) {
      busy(false);
      S.path = [{ sheet: ref.sheet, address: ref.address }];
      S.tab = "prec";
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
          if (r.cellCount === 1) r.load("formulas,text,valueTypes");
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
            info.text = r.text[0][0];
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

  function goTo(ref) {
    S.suppressUntil = Date.now() + 1200;
    return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets.getItem(ref.sheet);
      ws.activate();
      ws.getRange(ref.address).select();
      return ctx.sync();
    }).catch(function (e) { showMsg(friendlyError(e), true); });
  }

  // ---------- navigation ----------
  function drill(ref) {
    S.path.push({ sheet: ref.sheet, address: ref.address });
    loadLevel();
  }
  function upTo(index) {
    if (index < 0 || index >= S.path.length - 1) return;
    var leaving = S.path[index + 1];
    S.path = S.path.slice(0, index + 1);
    loadLevel(leaving);
  }
  function setTab(tab) {
    if (tab === "dep" && !S.hasDeps) return;
    S.tab = tab; S.limit = PAGE; S.sel = -1; S.filter = ""; $("filter").value = "";
    renderTabs(); renderList();
    if (S.rowsVisible && S.rowsVisible.length) select(0, false);
  }

  /** Loads the current cell (last of the path): its card and both lists. */
  function loadLevel(focusRef) {
    var ref = cur();
    if (!ref) return;
    var myId = ++S.renderId;
    hideMsg(); busy(true);
    S.limit = PAGE; S.sel = -1; S.filter = ""; $("filter").value = "";
    renderCrumbs();
    var infoP = fetchInfos([ref]);
    var precP = fetchLinks(ref, "prec");
    var depP = fetchLinks(ref, "dep");
    Promise.all([infoP, precP, depP]).then(function (res) {
      if (myId !== S.renderId) return;
      var info = res[0][0];
      var prec = buildRows(res[1], ref.sheet), dep = buildRows(res[2], ref.sheet);
      var toLoad = prec.infoRefs.concat(dep.infoRefs).slice(0, MAX_INFO);
      return fetchInfos(toLoad).then(function (infos) {
        if (myId !== S.renderId) return;
        var map = {};
        infos.forEach(function (i) { map[key(i)] = i; });
        S.level = { info: info, prec: prec, dep: dep, infoMap: map };
        $("main").classList.remove("hidden");
        renderCard(info);
        // A cell without formula has no precedents: open "Para onde vai" directly.
        if (S.tab === "prec" && prec.cellCount === 0 && dep.cellCount > 0) S.tab = "dep";
        else if (S.tab === "dep" && dep.cellCount === 0 && prec.cellCount > 0) S.tab = "prec";
        renderTabs();
        renderList();
        var idx = 0;
        if (focusRef) {
          S.rowsVisible.forEach(function (r, i) { if (r.ref && key(r.ref) === key(focusRef)) idx = i; });
        }
        if (S.rowsVisible.length) select(idx, false);
        return renderComposition(info, myId);
      });
    }).catch(function (e) { showMsg(friendlyError(e), true); })
      .then(function () { busy(false); });
  }

  /** Turns Excel's list of areas into rows: one row per cell, ranges as subtitles, grouped by sheet. */
  function buildRows(areas, currentSheet) {
    var bySheet = {}, order = [];
    areas.forEach(function (a) {
      if (!bySheet[a.sheet]) { bySheet[a.sheet] = []; order.push(a.sheet); }
      bySheet[a.sheet].push(a);
    });
    order.sort(function (x, y) { return (x === currentSheet ? -1 : 0) - (y === currentSheet ? -1 : 0); });
    var rows = [], infoRefs = [], cellCount = 0;
    order.forEach(function (sheet) {
      var sheetRows = [], sheetCells = 0;
      bySheet[sheet].forEach(function (a) {
        var ex = F.expandRange(a.address, MAX_EXPAND);
        if (ex && ex.total === 1) {
          sheetRows.push({ kind: "cell", ref: a });
          infoRefs.push(a); sheetCells++;
        } else {
          var g = { kind: "group", ref: a, total: ex ? ex.total : null, listed: ex ? ex.cells.length : 0 };
          sheetRows.push(g);
          infoRefs.push(a);
          if (ex) {
            ex.cells.forEach(function (c) {
              var r = { sheet: sheet, address: c };
              sheetRows.push({ kind: "cell", ref: r, inGroup: g });
              infoRefs.push(r);
            });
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
    var firstSheet = S.path[0] && S.path[0].sheet;
    S.path.forEach(function (ref, i) {
      if (i > 0) nav.appendChild(el("span", "sep", "›"));
      var isCur = i === S.path.length - 1;
      var b = el("button", "crumb" + (isCur ? " cur" : ""), i === 0 ? fullLabel(ref) : label(ref, S.path[i - 1].sheet));
      b.title = isCur ? "Célula em análise" : "Voltar para " + fullLabel(ref);
      if (!isCur) b.onclick = function () { upTo(i); };
      nav.appendChild(b);
    });
    void firstSheet;
  }

  function renderTabs() {
    var L = S.level;
    $("tabPrec").classList.toggle("active", S.tab === "prec");
    $("tabDep").classList.toggle("active", S.tab === "dep");
    $("tabDep").disabled = !S.hasDeps;
    $("cntPrec").textContent = L ? "(" + L.prec.cellCount + ")" : "";
    $("cntDep").textContent = L ? (S.hasDeps ? "(" + L.dep.cellCount + ")" : "") : "";
  }

  function describe(info) {
    if (!info) return "";
    if (info.cells === 1) return info.text === "" ? "(vazia)" : info.text;
    var parts = [fmtNum(info.cells) + " células"];
    if (info.count) parts.push("soma " + fmtNum(info.sum));
    else if (info.countA) parts.push(fmtNum(info.countA) + " preenchidas");
    return parts.join(" · ");
  }

  function matches(row, info) {
    if (!S.filter) return true;
    var hay = (row.ref.sheet + "!" + row.ref.address + " " + (info && info.formula ? F.toSemicolons(info.formula) : "") + " " + (info && info.text ? info.text : "")).toLowerCase();
    return hay.indexOf(S.filter) >= 0;
  }

  function renderList() {
    var list = $("list");
    list.innerHTML = "";
    $("preview").textContent = "";
    S.rowsVisible = [];
    var L = S.level;
    if (!L) return;
    var data = S.tab === "prec" ? L.prec : L.dep;
    $("filter").classList.toggle("hidden", data.cellCount < FILTER_FROM && !S.filter);
    if (!data.rows.length) {
      var msg = S.tab === "prec"
        ? (L.info.isFormula ? "Nenhuma célula de origem (a fórmula usa apenas valores fixos)." : "Nenhuma: a célula não tem fórmula, é um valor digitado (input).")
        : "Nenhuma célula usa esta.";
      list.appendChild(el("div", "empty", msg));
      return;
    }
    var shownCells = 0, hidden = 0, pendingSheet = null, pendingGroup = null;
    var curSheet = cur().sheet;
    data.rows.forEach(function (row) {
      if (row.kind === "sheet") { pendingSheet = row; return; }
      var info = L.infoMap[key(row.ref)];
      if (row.kind === "group") {
        pendingGroup = row;
        if (S.filter && !matches(row, info)) return; // header printed later if a child matches
        flushSheet(); appendGroup(row); pendingGroup = null;
        return;
      }
      if (!matches(row, info)) return;
      if (shownCells >= S.limit) { hidden++; return; }
      flushSheet();
      if (row.inGroup && pendingGroup === row.inGroup) { appendGroup(row.inGroup); pendingGroup = null; }
      appendCell(row, info);
      shownCells++;
    });
    if (hidden) {
      var more = el("button", "more", "Mostrar mais " + Math.min(PAGE, hidden) + " (restam " + hidden + ")");
      more.onclick = function () { S.limit += PAGE; renderList(); };
      list.appendChild(more);
    }
    if (!S.rowsVisible.length) list.appendChild(el("div", "empty", "Nada encontrado com esse filtro."));

    function flushSheet() {
      if (!pendingSheet) return;
      if (data.sheets > 1 || pendingSheet.sheet !== curSheet) {
        list.appendChild(el("div", "sheet-h", pendingSheet.sheet + " (" + pendingSheet.count + ")"));
      }
      pendingSheet = null;
    }
    function appendGroup(g) {
      var info = L.infoMap[key(g.ref)];
      var row = el("div", "row group");
      row.appendChild(el("span", "a", g.ref.address));
      var txt = g.total == null ? "intervalo inteiro (não listado)" : describe(info) || fmtNum(g.total) + " células";
      if (g.total != null && g.listed < g.total) txt += " · listadas " + g.listed;
      row.appendChild(el("span", "f", ""));
      row.appendChild(el("span", "v", txt));
      row.appendChild(el("button", "go off", "›"));
      addRow(row, { kind: "group", ref: g.ref, info: info });
    }
    function appendCell(r, info) {
      var isInput = info && !info.isFormula && info.valueType !== "Empty";
      var cyclic = S.path.some(function (p) { return key(p) === key(r.ref); });
      var canDrill = !cyclic && (S.tab === "dep" || (info && info.isFormula));
      var row = el("div", "row" + (r.inGroup ? " in-group" : "") + (isInput ? " input" : ""));
      row.appendChild(el("span", "a", r.inGroup ? r.ref.address : label(r.ref, curSheet)));
      var f = el("span", "f", info && info.isFormula ? F.toSemicolons(info.formula) : "");
      row.appendChild(f);
      if (isInput) row.appendChild(el("span", "tag", "input"));
      if (cyclic) { var tg = el("span", "tag cyc", "já na trilha"); tg.title = "Esta célula já está no caminho percorrido (trilha no topo). Entrar nela de novo andaria em círculo."; row.appendChild(tg); }
      row.appendChild(el("span", "v", info ? describe(info) : ""));
      var go = el("button", "go" + (canDrill ? "" : " off"), "›");
      go.title = "Entrar: ver " + (S.tab === "prec" ? "de onde esta célula vem" : "para onde esta célula vai");
      go.onclick = function (e) { e.stopPropagation(); if (canDrill) drill(r.ref); };
      row.appendChild(go);
      row.ondblclick = function () { if (canDrill) drill(r.ref); };
      addRow(row, { kind: "cell", ref: r.ref, info: info, canDrill: canDrill });
    }
    function addRow(rowEl, model) {
      var idx = S.rowsVisible.length;
      model.el = rowEl;
      S.rowsVisible.push(model);
      rowEl.title = "Clique para ir até " + fullLabel(model.ref);
      rowEl.onclick = function () { select(idx, true); list.focus(); };
      list.appendChild(rowEl);
    }
  }

  function select(idx, navigate) {
    var rows = S.rowsVisible || [];
    if (!rows.length) return;
    idx = Math.max(0, Math.min(rows.length - 1, idx));
    if (S.sel >= 0 && rows[S.sel]) rows[S.sel].el.classList.remove("sel");
    S.sel = idx;
    var r = rows[idx];
    r.el.classList.add("sel");
    if (r.el.scrollIntoView) r.el.scrollIntoView({ block: "nearest" });
    var p = fullLabel(r.ref) + "  =  " + describe(r.info);
    if (r.info && r.info.isFormula) p = fullLabel(r.ref) + "  " + F.toSemicolons(r.info.formula) + "  →  " + describe(r.info);
    $("preview").textContent = p;
    if (navigate) goTo(r.ref);
  }

  function onKey(e) {
    if (!S.level) return;
    var inFilter = e.target && e.target.id === "filter";
    var rows = S.rowsVisible || [];
    switch (e.key) {
      case "ArrowDown": e.preventDefault(); if (inFilter) $("list").focus(); select(S.sel + 1, false); break;
      case "ArrowUp": e.preventDefault(); select(S.sel - 1, false); break;
      case "ArrowRight":
        if (inFilter) return;
        e.preventDefault();
        if (rows[S.sel] && rows[S.sel].canDrill) drill(rows[S.sel].ref);
        break;
      case "ArrowLeft":
      case "Backspace":
        if (inFilter) return;
        e.preventDefault(); upTo(S.path.length - 2); break;
      case "Enter":
        e.preventDefault(); if (rows[S.sel]) goTo(rows[S.sel].ref); break;
      case "Tab":
        e.preventDefault(); setTab(S.tab === "prec" ? "dep" : "prec"); break;
    }
  }

  // ---------- cell card ----------
  function refKey(t, sheet) { return (t.sheet || sheet) + "!" + t.address.replace(/\$/g, "").toUpperCase(); }

  function renderCard(info) {
    var a = $("cellAddr");
    a.textContent = fullLabel(info);
    a.onclick = function (e) { e.preventDefault(); goTo(info); };
    var kind = $("cellKind");
    if (info.isFormula) { kind.textContent = "fórmula"; kind.className = "badge formula"; }
    else if (info.valueType === "Empty") { kind.textContent = "vazia"; kind.className = "badge"; }
    else { kind.textContent = "valor digitado"; kind.className = "badge input"; }
    $("cellValue").textContent = info.text === "" ? "" : info.text;

    var box = $("formulaBox"), hints = [];
    box.innerHTML = "";
    S.colorOf = {};
    if (info.isFormula) {
      var an = F.analyze(info.formula);
      an.refs.forEach(function (t, i) { S.colorOf[refKey(t, info.sheet)] = "c" + (i % 6); });
      an.names.forEach(function (t, i) { S.colorOf["name:" + t.name.toUpperCase()] = "c" + ((an.refs.length + i) % 6); });
      box.appendChild(formulaNode(info.formula, info.sheet, an));
      if (an.hardcodedNumbers.length) hints.push({ cls: "", text: "Número fixo dentro da fórmula: " + an.hardcodedNumbers.join("; ") + ". Vale conferir se deveria vir de uma célula de premissa." });
      if (an.dynamic.length) hints.push({ cls: "warn", text: "Usa " + an.dynamic.join(" e ") + ": essa função monta o endereço durante o cálculo, e o Excel não consegue rastreá-lo. A lista \"De onde vem\" pode estar incompleta." });
      if (an.external.length) hints.push({ cls: "warn", text: "Referência a outro arquivo (" + an.external.join("; ") + "): não é rastreada." });
      if (an.structured.length) hints.push({ cls: "", text: "Referência de tabela (" + an.structured.join("; ") + "): aparece em \"De onde vem\", mas não na composição." });
    }
    $("hints").innerHTML = "";
    hints.forEach(function (h) { $("hints").appendChild(el("div", "hint " + h.cls, h.text)); });
  }

  function formulaNode(formula, sheet, analysis) {
    var frag = document.createDocumentFragment();
    var dyn = {};
    analysis.dynamic.forEach(function (d) { dyn[d] = 1; });
    F.layout(formula, 45).forEach(function (line, li) {
      if (li > 0) frag.appendChild(document.createTextNode("\n"));
      if (line.indent) frag.appendChild(document.createTextNode(new Array(line.indent + 1).join("  ")));
      line.tokens.forEach(function (t) {
        var span = el("span", "", F.displayText(t));
        if (t.type === "ref") {
          var ref = { sheet: t.sheet || sheet, address: t.address.replace(/\$/g, "").toUpperCase() };
          span.className = "tok-ref " + (S.colorOf[refKey(t, sheet)] || "");
          span.title = "Ir para " + fullLabel(ref);
          span.onclick = function () { goTo(ref); };
        } else if (t.type === "name") {
          span.className = "tok-name " + (S.colorOf["name:" + t.name.toUpperCase()] || "");
          span.title = "Nome definido";
        } else if (t.type === "func") span.className = "tok-func" + (dyn[t.name] ? " tok-dyn" : "");
        else if (t.type === "string") span.className = "tok-string";
        else if (t.type === "number") { var v = parseFloat(t.text); span.className = "tok-number" + (v === 0 || v === 1 ? "" : " hard"); }
        else if (t.type === "error") span.className = "tok-error";
        else if (t.type === "external") span.className = "tok-ext";
        frag.appendChild(span);
      });
    });
    return frag;
  }

  function renderComposition(info, myId) {
    var body = $("refsBody");
    body.innerHTML = "";
    $("refsCard").classList.toggle("hidden", !info.isFormula);
    if (!info.isFormula) return Promise.resolve();
    var a = F.analyze(info.formula);
    var rows = a.refs.map(function (t) {
      return { text: t.text, colorKey: refKey(t, info.sheet), ref: { sheet: t.sheet || info.sheet, address: t.address.replace(/\$/g, "").toUpperCase() } };
    });
    var seen = {};
    var names = a.names.filter(function (t) { var k = t.name.toUpperCase(); if (seen[k]) return false; seen[k] = 1; return true; });
    if (!rows.length && !names.length) {
      var tr0 = el("tr"); var td0 = el("td", "empty", "A fórmula não usa referências a células."); td0.colSpan = 3; tr0.appendChild(td0); body.appendChild(tr0);
      return Promise.resolve();
    }
    return resolveNames(names, info.sheet).then(function (resolved) {
      resolved.forEach(function (n) {
        var row = { text: n.token.text, colorKey: "name:" + n.token.name.toUpperCase() };
        if (!n.exists) row.note = "nome não encontrado (#NAME?)";
        else if (n.ref) { row.ref = n.ref; row.via = fullLabel(n.ref); }
        else row.note = "constante: " + (n.formula || n.value);
        rows.push(row);
      });
      var withRef = rows.filter(function (r) { return r.ref; });
      return fetchInfos(withRef.map(function (r) { return r.ref; })).then(function (infos) {
        infos.forEach(function (inf, i) { withRef[i].info = inf; });
      });
    }).then(function () {
      if (myId !== S.renderId) return;
      rows.forEach(function (r) {
        var tr = el("tr");
        var td1 = el("td", "ref " + (S.colorOf[r.colorKey] || ""), F.toSemicolons(r.text) + (r.via ? " → " + r.via : ""));
        var td2 = el("td", "v", r.info ? describe(r.info) : (r.note || ""));
        var td3 = el("td", "act");
        if (r.info && r.info.cells === 1 && r.info.isFormula) td2.title = F.toSemicolons(r.info.formula);
        if (r.ref) {
          td1.title = "Ir para " + fullLabel(r.ref);
          td1.onclick = function () { goTo(r.ref); };
          var single = r.info && r.info.cells === 1;
          var cyclic = S.path.some(function (p) { return key(p) === key(r.ref); });
          if (single && !cyclic) {
            var b = el("button", "go", "›");
            b.title = "Entrar nesta referência";
            b.onclick = function () { drill(r.ref); };
            td3.appendChild(b);
          } else if (!single) {
            td3.title = "As células deste intervalo estão listadas em \"De onde vem\"";
          }
        }
        tr.appendChild(td1); tr.appendChild(td2); tr.appendChild(td3);
        body.appendChild(tr);
      });
    });
  }
})();
