/*
 * taskpane.js: the side panel of the "Rastreador de Fórmulas" add-in.
 * Reads the workbook through the official Excel JavaScript API (Office.js).
 * It never sends workbook data anywhere: no network calls besides loading office.js.
 */
(function () {
  "use strict";
  var F = window.FormulaParser;
  var MAX_RANGE_CHILDREN = 100;   // cells listed when you open a range
  var MAX_LINKS = 200;            // areas listed per level

  var S = {
    history: [], pos: -1, suppressUntil: 0, follow: false, hasDeps: false,
    selTimer: null, busy: 0
  };

  // ---------- small helpers ----------
  function $(id) { return document.getElementById(id); }
  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function key(ref) { return ref.sheet + "!" + ref.address; }
  function label(ref, currentSheet) {
    return (ref.sheet === currentSheet ? "" : F.quoteSheet(ref.sheet) + "!") + ref.address;
  }
  function fullLabel(ref) { return F.quoteSheet(ref.sheet) + "!" + ref.address; }
  function fmtNum(n) {
    if (typeof n !== "number" || !isFinite(n)) return String(n);
    return n.toLocaleString(undefined, { maximumFractionDigits: 4 });
  }
  function showMsg(text, isErr) {
    var m = $("msg");
    m.textContent = text;
    m.className = "msg" + (isErr ? " err" : "");
  }
  function hideMsg() { $("msg").className = "msg hidden"; }
  function busy(on) {
    S.busy += on ? 1 : -1;
    $("loading").classList.toggle("hidden", S.busy <= 0);
  }
  function friendlyError(e) {
    var t = (e && (e.message || e.code)) || String(e);
    return "Algo deu errado ao ler a planilha: " + t;
  }

  // ---------- startup ----------
  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Excel) {
      showMsg("Este suplemento funciona apenas no Excel.", true);
      return;
    }
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.12")) {
      showMsg("Esta versão do Excel é antiga demais para o rastreamento de precedentes. Use o Microsoft 365 atualizado.", true);
      return;
    }
    S.hasDeps = Office.context.requirements.isSetSupported("ExcelApi", "1.15");

    $("btnUse").onclick = analyzeSelection;
    $("btnBack").onclick = function () { if (S.pos > 0) { S.pos--; render(); } };
    $("btnFwd").onclick = function () { if (S.pos < S.history.length - 1) { S.pos++; render(); } };
    $("btnOrigin").onclick = function () { if (S.history.length) { openCell(S.history[0], true); } };
    $("chkFollow").onchange = function (e) { S.follow = e.target.checked; if (S.follow) analyzeSelection(); };

    Excel.run(function (ctx) {
      ctx.workbook.onSelectionChanged.add(onSelectionChanged);
      return ctx.sync();
    }).catch(function () { /* following the selection is optional */ });

    analyzeSelection();
  });

  function onSelectionChanged() {
    if (!S.follow || Date.now() < S.suppressUntil) return;
    clearTimeout(S.selTimer);
    S.selTimer = setTimeout(analyzeSelection, 300);
  }

  // ---------- reading from Excel ----------
  function analyzeSelection() {
    busy(true);
    Excel.run(function (ctx) {
      var cell = ctx.workbook.getActiveCell();
      cell.load("address");
      return ctx.sync().then(function () { return F.parseFullAddress(cell.address); });
    }).then(function (ref) {
      busy(false);
      openCell(ref, true);
    }).catch(function (e) { busy(false); showMsg(friendlyError(e), true); });
  }

  /** Loads formula, displayed text, and (for ranges) sum and count, for a list of refs. */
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
          if (r.cellCount === 1) {
            r.load("formulas,text,values,valueTypes");
          } else {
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

  /** Direct precedents ("prec") or direct dependents ("dep") of a ref. */
  function fetchLinks(ref, dir) {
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

  /** Turns names used in a formula into the ranges they point to. */
  function resolveNames(nameTokens, sheet) {
    if (!nameTokens.length) return Promise.resolve([]);
    return Excel.run(function (ctx) {
      var list = nameTokens.map(function (t) {
        var scopeSheet = t.sheet || sheet;
        var local = ctx.workbook.worksheets.getItem(scopeSheet).names.getItemOrNullObject(t.name);
        var global = ctx.workbook.names.getItemOrNullObject(t.name);
        local.load("type,formula,value"); global.load("type,formula,value");
        return { t: t, local: local, global: global };
      });
      return ctx.sync().then(function () {
        var rangeLoads = [];
        list.forEach(function (x) {
          x.item = !x.local.isNullObject ? x.local : (!x.global.isNullObject ? x.global : null);
          if (x.item && x.item.type === "Range") {
            x.range = x.item.getRangeOrNullObject();
            x.range.load("address");
            rangeLoads.push(x.range);
          }
        });
        return ctx.sync();
      }).then(function () {
        return list.map(function (x) {
          var res = { token: x.t, exists: !!x.item };
          if (x.item) {
            res.type = x.item.type;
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

  // ---------- history ----------
  function openCell(ref, pushHistory) {
    // a range selection: analyze its first cell
    var first = F.expandRange(ref.address, 1);
    if (first && first.total > 1) ref = { sheet: ref.sheet, address: first.cells[0] };
    if (pushHistory) {
      var cur = S.history[S.pos];
      if (!cur || key(cur) !== key(ref)) {
        S.history = S.history.slice(0, S.pos + 1);
        S.history.push(ref);
        S.pos = S.history.length - 1;
      }
    }
    render();
  }

  function updateNavButtons() {
    $("btnBack").disabled = S.pos <= 0;
    $("btnFwd").disabled = S.pos >= S.history.length - 1;
    $("btnOrigin").disabled = S.history.length === 0 || S.pos === 0;
  }

  // ---------- rendering ----------
  var renderId = 0;
  function render() {
    updateNavButtons();
    var ref = S.history[S.pos];
    if (!ref) return;
    var myId = ++renderId;
    hideMsg();
    busy(true);
    fetchInfos([ref]).then(function (infos) {
      if (myId !== renderId) return;
      var info = infos[0];
      $("main").classList.remove("hidden");
      renderCellCard(info);
      renderTree($("precTree"), info, "prec");
      if (S.hasDeps) renderTree($("depTree"), info, "dep");
      else $("depTree").innerHTML = '<div class="empty">Sua versão do Excel não oferece a busca de dependentes por suplemento.</div>';
      return renderComposition(info, myId);
    }).catch(function (e) { showMsg(friendlyError(e), true); })
      .then(function () { busy(false); });
  }

  function renderCellCard(info) {
    var a = $("cellAddr");
    a.textContent = fullLabel(info);
    a.onclick = function (e) { e.preventDefault(); goTo(info); };
    var kind = $("cellKind");
    if (info.isFormula) { kind.textContent = "fórmula"; kind.className = "badge formula"; }
    else if (info.valueType === "Empty") { kind.textContent = "vazia"; kind.className = "badge"; }
    else { kind.textContent = "valor digitado"; kind.className = "badge input"; }
    $("cellValue").textContent = info.text === "" ? "(vazia)" : info.text;

    var box = $("formulaBox");
    var hints = [];
    box.innerHTML = "";
    S.colorOf = {};
    if (info.isFormula) {
      var a2 = F.analyze(info.formula);
      a2.refs.forEach(function (t, i) { S.colorOf[refKey(t, info.sheet)] = "c" + (i % 6); });
      a2.names.forEach(function (t, i) { S.colorOf["name:" + t.name.toUpperCase()] = "c" + ((a2.refs.length + i) % 6); });
      box.appendChild(formulaNode(info.formula, info.sheet, a2));
      if (a2.hardcodedNumbers.length) {
        hints.push({ cls: "", text: "Número fixo dentro da fórmula: " + a2.hardcodedNumbers.join("; ") + ". Vale conferir se deveria vir de uma célula de premissa." });
      }
      if (a2.dynamic.length) {
        hints.push({ cls: "warn", text: "Usa " + a2.dynamic.join(" e ") + ": o Excel não rastreia essas referências, então os precedentes abaixo podem estar incompletos." });
      }
      if (a2.external.length) {
        hints.push({ cls: "warn", text: "Referência a outro arquivo (" + a2.external.join("; ") + "): não é rastreada." });
      }
      if (a2.structured.length) {
        hints.push({ cls: "", text: "Referência de tabela (" + a2.structured.join("; ") + "): aparece nos precedentes, mas não na composição." });
      }
    } else if (info.valueType !== "Empty") {
      hints.push({ cls: "", text: "Sem fórmula: é um valor digitado (input). Não tem precedentes." });
    }
    $("hints").innerHTML = hints.map(function (h) { return '<div class="hint ' + h.cls + '">' + esc(h.text) + "</div>"; }).join("");
  }

  function refKey(t, sheet) { return (t.sheet || sheet) + "!" + t.address.replace(/\$/g, "").toUpperCase(); }

  /** Formula with colors, indentation for long formulas and clickable references. */
  function formulaNode(formula, sheet, analysis) {
    var frag = document.createDocumentFragment();
    var dyn = {};
    analysis.dynamic.forEach(function (d) { dyn[d] = 1; });
    var lines = F.layout(formula, 45);
    lines.forEach(function (line, li) {
      if (li > 0) frag.appendChild(document.createTextNode("\n"));
      if (line.indent) frag.appendChild(document.createTextNode(new Array(line.indent + 1).join("  ")));
      line.tokens.forEach(function (t) {
        var span = document.createElement("span");
        span.textContent = F.displayText(t);
        if (t.type === "ref") {
          var ref = { sheet: t.sheet || sheet, address: t.address.replace(/\$/g, "").toUpperCase() };
          span.className = "tok-ref " + (S.colorOf[refKey(t, sheet)] || "");
          span.title = "Ir para " + fullLabel(ref) + " (duplo clique: analisar)";
          span.onclick = function () { goTo(ref); };
          span.ondblclick = function () { openCell(ref, true); };
        } else if (t.type === "name") {
          span.className = "tok-name " + (S.colorOf["name:" + t.name.toUpperCase()] || "");
          span.title = "Nome definido";
        } else if (t.type === "func") {
          span.className = "tok-func" + (dyn[t.name] ? " tok-dyn" : "");
        } else if (t.type === "string") span.className = "tok-string";
        else if (t.type === "number") {
          var v = parseFloat(t.text);
          span.className = "tok-number" + (v === 0 || v === 1 ? "" : " hard");
        } else if (t.type === "error") span.className = "tok-error";
        else if (t.type === "external") span.className = "tok-ext";
        frag.appendChild(span);
      });
    });
    return frag;
  }

  function describe(info) {
    if (info.cells === 1) return info.text === "" ? "(vazia)" : info.text;
    var parts = [fmtNum(info.cells) + " células"];
    if (info.count) parts.push("soma " + fmtNum(info.sum));
    else if (info.countA) parts.push(fmtNum(info.countA) + " preenchidas");
    else parts.push("vazias");
    return parts.join(" · ");
  }

  /** Table with every reference of the formula and its current value. */
  function renderComposition(info, myId) {
    var body = $("refsBody");
    body.innerHTML = "";
    $("refsCard").classList.toggle("hidden", !info.isFormula);
    if (!info.isFormula) return Promise.resolve();
    var a = F.analyze(info.formula);
    var rows = [];
    a.refs.forEach(function (t) {
      rows.push({ kind: "ref", text: t.text, colorKey: refKey(t, info.sheet), ref: { sheet: t.sheet || info.sheet, address: t.address.replace(/\$/g, "").toUpperCase() } });
    });
    var seenNames = {};
    var names = a.names.filter(function (t) { var k = t.name.toUpperCase(); if (seenNames[k]) return false; seenNames[k] = 1; return true; });
    if (!rows.length && !names.length) {
      body.innerHTML = '<tr><td class="empty" colspan="3">A fórmula não usa referências a células.</td></tr>';
      return Promise.resolve();
    }
    return resolveNames(names, info.sheet).then(function (resolved) {
      resolved.forEach(function (n) {
        var row = { kind: "name", text: n.token.text, colorKey: "name:" + n.token.name.toUpperCase() };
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
      if (myId !== renderId) return;
      rows.forEach(function (r) {
        var tr = document.createElement("tr");
        var td1 = document.createElement("td");
        td1.className = "ref " + (S.colorOf[r.colorKey] || "");
        td1.textContent = F.toSemicolons(r.text) + (r.via ? "  → " + r.via : "");
        var td2 = document.createElement("td");
        td2.className = "v";
        td2.textContent = r.info ? describe(r.info) : (r.note || "");
        if (r.info && r.info.cells === 1 && r.info.isFormula) td2.title = F.toSemicolons(r.info.formula);
        var td3 = document.createElement("td");
        td3.className = "act";
        if (r.ref) {
          td1.title = "Ir para " + fullLabel(r.ref);
          td1.onclick = function () { goTo(r.ref); };
          var b = document.createElement("button");
          b.className = "icon-btn"; b.textContent = "↳"; b.title = "Analisar esta referência";
          b.onclick = function () { openCell(r.ref, true); };
          td3.appendChild(b);
        }
        tr.appendChild(td1); tr.appendChild(td2); tr.appendChild(td3);
        body.appendChild(tr);
      });
    });
  }

  // ---------- trees (precedents / dependents) ----------
  function renderTree(container, rootInfo, dir) {
    container.innerHTML = "";
    var root = { info: rootInfo, sheet: rootInfo.sheet, address: rootInfo.address, level: 0, path: {}, dir: dir };
    root.path[key(root)] = 1;
    if (dir === "prec" && !rootInfo.isFormula) {
      container.innerHTML = '<div class="empty">Nenhum: a célula não tem fórmula.</div>';
      return;
    }
    loadChildren(root, container, rootInfo.sheet);
  }

  function loadChildren(node, container, rootSheet) {
    container.innerHTML = '<div class="empty">carregando…</div>';
    var listP;
    var isRange = node.info && node.info.cells > 1;
    if (isRange) {
      var ex = F.expandRange(node.address, MAX_RANGE_CHILDREN);
      listP = Promise.resolve({
        refs: (ex ? ex.cells : []).map(function (c) { return { sheet: node.sheet, address: c }; }),
        more: ex && ex.total > MAX_RANGE_CHILDREN ? ex.total - MAX_RANGE_CHILDREN : 0,
        sameLevel: true
      });
    } else {
      listP = fetchLinks(node, node.dir).then(function (refs) {
        return { refs: refs.slice(0, MAX_LINKS), more: Math.max(0, refs.length - MAX_LINKS), sameLevel: false };
      });
    }
    busy(true);
    return listP.then(function (res) {
      return fetchInfos(res.refs).then(function (infos) { return { res: res, infos: infos }; });
    }).then(function (x) {
      container.innerHTML = "";
      if (!x.infos.length) {
        container.innerHTML = '<div class="empty">' + (node.dir === "prec" ? "Nenhum precedente." : "Nenhuma célula usa esta.") + "</div>";
      }
      x.infos.forEach(function (inf) {
        var child = {
          info: inf, sheet: inf.sheet, address: inf.address, dir: node.dir,
          level: x.res.sameLevel ? node.level : node.level + 1,
          path: Object.assign({}, node.path)
        };
        child.cyclic = !!child.path[key(child)];
        child.path[key(child)] = 1;
        container.appendChild(nodeEl(child, rootSheet));
      });
      if (x.res.more) {
        var m = document.createElement("div");
        m.className = "empty";
        m.textContent = "… e mais " + fmtNum(x.res.more) + " (não listados)";
        container.appendChild(m);
      }
    }).catch(function (e) {
      container.innerHTML = '<div class="empty">' + esc(friendlyError(e)) + "</div>";
    }).then(function () { busy(false); });
  }

  function nodeEl(node, rootSheet) {
    var wrap = document.createElement("div");
    var row = document.createElement("div");
    var inf = node.info;
    var isInput = inf.cells === 1 && !inf.isFormula;
    row.className = "node" + (isInput ? " input" : "");

    var canOpen = !node.cyclic && (inf.cells > 1 || node.dir === "dep" || inf.isFormula);
    var tg = document.createElement("span");
    tg.className = "tg" + (canOpen ? "" : " leaf");
    tg.textContent = canOpen ? "▸" : "•";
    var lv = document.createElement("span");
    lv.className = "lv";
    lv.textContent = node.level;
    lv.title = "Nível " + node.level;

    var body = document.createElement("span");
    body.className = "body";
    var html = '<span class="na">' + esc(label(node, rootSheet)) + "</span>";
    html += '<span class="nv">' + esc(describe(inf)) + "</span>";
    if (isInput && inf.valueType !== "Empty") html += '<span class="tag">input</span>';
    if (node.cyclic) html += '<span class="tag cyc">circular</span>';
    if (inf.cells === 1 && inf.isFormula) html += '<span class="nf">' + esc(F.toSemicolons(inf.formula)) + "</span>";
    body.innerHTML = html;
    body.title = "Clique para ir até " + fullLabel(node);
    body.onclick = function () { goTo(node); };

    var focus = document.createElement("button");
    focus.className = "icon-btn";
    focus.textContent = "↳";
    focus.title = "Analisar esta célula";
    focus.onclick = function (e) { e.stopPropagation(); openCell({ sheet: node.sheet, address: node.address }, true); };

    row.appendChild(tg); row.appendChild(lv); row.appendChild(body); row.appendChild(focus);
    wrap.appendChild(row);

    var kids = document.createElement("div");
    kids.className = "children hidden";
    wrap.appendChild(kids);
    var loaded = false;
    if (canOpen) {
      tg.onclick = function () {
        var open = kids.classList.contains("hidden");
        kids.classList.toggle("hidden", !open);
        tg.textContent = open ? "▾" : "▸";
        if (open && !loaded) { loaded = true; loadChildren(node, kids, rootSheet); }
      };
    }
    return wrap;
  }
})();
