/*
 * formula.js: reads the text of an Excel formula and splits it into pieces
 * (references, functions, numbers, text...). Pure logic: no access to Excel.
 * Used by the task pane and by the automated tests.
 */
(function (root) {
  "use strict";

  var CELL = "\\$?[A-Za-z]{1,3}\\$?\\d+";
  var COL = "\\$?[A-Za-z]{1,3}";
  var ROW = "\\$?\\d+";
  // A reference after "Sheet!" (or alone): range, column range, row range or single cell
  var REF_BODY = new RegExp(
    "^(?:" + CELL + ":" + CELL + "|" + COL + ":" + COL + "|" + ROW + ":" + ROW + "|" + CELL + ")(?![A-Za-z0-9_(])"
  );
  var WORD = /^[\p{L}_\\][\p{L}\p{N}_.\\]*/u;  // accents too (Preço, Seção)
  var CELL_ONLY = new RegExp("^" + CELL + "$");
  var MAX_COL = 16384;

  // Functions whose references Excel itself does not trace
  var DYNAMIC_FUNCS = { INDIRECT: 1, OFFSET: 1 };

  function colToNum(letters) {
    var n = 0;
    letters = letters.toUpperCase();
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n;
  }

  function isValidCell(text) {
    var m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(text);
    if (!m) return false;
    return colToNum(m[1]) <= MAX_COL && parseInt(m[2], 10) >= 1 && parseInt(m[2], 10) <= 1048576;
  }

  function readQuotedSheet(s, i) {
    // s[i] === "'"; returns index after the closing quote, or -1
    var j = i + 1;
    while (j < s.length) {
      if (s[j] === "'") {
        if (s[j + 1] === "'") { j += 2; continue; }
        return j + 1;
      }
      j++;
    }
    return -1;
  }

  function readBracket(s, i) {
    // s[i] === "["; handles nested brackets (structured references)
    var depth = 0;
    for (var j = i; j < s.length; j++) {
      if (s[j] === "[") depth++;
      else if (s[j] === "]") { depth--; if (depth === 0) return j + 1; }
    }
    return s.length;
  }

  function unquoteSheet(name) {
    if (name.length >= 2 && name[0] === "'" && name[name.length - 1] === "'") {
      return name.slice(1, -1).replace(/''/g, "'");
    }
    return name;
  }

  function quoteSheet(name) {
    if (/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) && !isValidCell(name)) return name;
    return "'" + name.replace(/'/g, "''") + "'";
  }

  /**
   * Splits a formula into tokens. Each token: {type, text, start, end, ...}
   * types: string, number, bool, error, ref, name, func, structured, external,
   *        array, sep, op, open, close, space, other
   * ref tokens carry: sheet (unquoted name or null), address (no sheet), kind
   */
  function tokenize(formula) {
    var s = String(formula || "");
    var tokens = [];
    var i = 0;
    if (s[0] === "=") { tokens.push({ type: "op", text: "=", start: 0, end: 1 }); i = 1; }

    function push(t) { tokens.push(t); }

    function tryRefAfterSheet(start, sheetText, afterBang) {
      var rest = s.slice(afterBang);
      var m = REF_BODY.exec(rest);
      if (sheetText.indexOf("[") >= 0) {
        // 'C:\path\[Book.xlsx]Sheet'!A1: a link to another file, not a sheet of this one
        var len = m ? m[0].length : ((WORD.exec(rest) || [""])[0].length);
        var endX = afterBang + len;
        if (s[endX] === "#") endX++;
        push({ type: "external", text: s.slice(start, endX), start: start, end: endX });
        return endX;
      }
      if (m) {
        var end = afterBang + m[0].length;
        if (s[end] === "#") end++; // spill reference A1#
        push({
          type: "ref", text: s.slice(start, end), start: start, end: end,
          sheet: unquoteSheet(sheetText), address: m[0].replace(/#$/, ""),
          kind: m[0].indexOf(":") >= 0 ? "range" : "cell", spill: s[end - 1] === "#"
        });
        return end;
      }
      var w = WORD.exec(rest);
      if (w) {
        var end2 = afterBang + w[0].length;
        push({ type: "name", text: s.slice(start, end2), start: start, end: end2, sheet: unquoteSheet(sheetText), name: w[0] });
        return end2;
      }
      return -1;
    }

    while (i < s.length) {
      var c = s[i];
      var start = i;

      if (c === '"') {
        var j = i + 1;
        while (j < s.length) {
          if (s[j] === '"') { if (s[j + 1] === '"') { j += 2; continue; } j++; break; }
          j++;
        }
        push({ type: "string", text: s.slice(i, j), start: i, end: j });
        i = j; continue;
      }

      if (c === "'") {
        var q = readQuotedSheet(s, i);
        if (q > 0 && s[q] === "!") {
          var r = tryRefAfterSheet(i, s.slice(i, q), q + 1);
          if (r > 0) { i = r; continue; }
        }
        push({ type: "other", text: c, start: i, end: i + 1 });
        i++; continue;
      }

      if (c === "[") {
        // External workbook ([Book.xlsx]Sheet!A1) or structured reference ([@Col])
        var b = readBracket(s, i);
        var tail = /^('(?:[^']|'')*'|[\p{L}\p{N}_. ]+)?!/u.exec(s.slice(b));
        if (tail) {
          var ext = b + tail[0].length;
          var m2 = REF_BODY.exec(s.slice(ext)) || WORD.exec(s.slice(ext));
          if (m2) ext += m2[0].length;
          push({ type: "external", text: s.slice(i, ext), start: i, end: ext });
          i = ext; continue;
        }
        push({ type: "structured", text: s.slice(i, b), start: i, end: b });
        i = b; continue;
      }

      if (c === "{") {
        var e = s.indexOf("}", i);
        e = e < 0 ? s.length : e + 1;
        push({ type: "array", text: s.slice(i, e), start: i, end: e });
        i = e; continue;
      }

      if (c === "#") {
        var em = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|BUSY!|CONNECT!|UNKNOWN!|PYTHON!)/i.exec(s.slice(i));
        var len = em ? em[0].length : 1;
        push({ type: "error", text: s.slice(i, i + len), start: i, end: i + len });
        i += len; continue;
      }

      if (c === "$" || /[\p{L}_\\]/u.test(c) || /\d/.test(c)) {
        var rest = s.slice(i);
        // Row range like 1:3 or $1:$3
        var rowR = new RegExp("^" + ROW + ":" + ROW + "(?![A-Za-z0-9_(])").exec(rest);
        if (rowR && /^[\d$]/.test(c)) {
          push({ type: "ref", text: rowR[0], start: i, end: i + rowR[0].length, sheet: null, address: rowR[0], kind: "range" });
          i += rowR[0].length; continue;
        }
        if (/\d/.test(c) || (c === "." && /\d/.test(s[i + 1]))) {
          var nm = /^\d*\.?\d+(?:[eE][+-]?\d+)?%?/.exec(rest);
          push({ type: "number", text: nm[0], start: i, end: i + nm[0].length });
          i += nm[0].length; continue;
        }
        // Reference without sheet ($A$1, A1:B2, A:A)
        var refm = REF_BODY.exec(rest);
        if (refm && s[i + refm[0].length] !== "!" && refm[0].split(":").every(function (p) { return isValidCell(p) || /^\$?[A-Za-z]{1,3}$/.test(p) || /^\$?\d+$/.test(p); })) {
          var end = i + refm[0].length;
          var spill = s[end] === "#";
          if (spill) end++;
          push({ type: "ref", text: s.slice(i, end), start: i, end: end, sheet: null, address: refm[0], kind: refm[0].indexOf(":") >= 0 ? "range" : "cell", spill: spill });
          i = end; continue;
        }
        var w = WORD.exec(rest);
        if (w) {
          var wend = i + w[0].length;
          if (s[wend] === "!") {
            var r2 = tryRefAfterSheet(i, w[0], wend + 1);
            if (r2 > 0) { i = r2; continue; }
          }
          if (s[wend] === "(") {
            push({ type: "func", text: w[0], start: i, end: wend, name: w[0].toUpperCase().replace(/^_XLFN\.|^_XLWS\./, "") });
            i = wend; continue;
          }
          if (s[wend] === "[") {
            var sb = readBracket(s, wend);
            push({ type: "structured", text: s.slice(i, sb), start: i, end: sb });
            i = sb; continue;
          }
          var up = w[0].toUpperCase();
          if (up === "TRUE" || up === "FALSE") push({ type: "bool", text: w[0], start: i, end: wend });
          else push({ type: "name", text: w[0], start: i, end: wend, sheet: null, name: w[0] });
          i = wend; continue;
        }
      }

      if (c === "(") { push({ type: "open", text: c, start: i, end: i + 1 }); i++; continue; }
      if (c === ")") { push({ type: "close", text: c, start: i, end: i + 1 }); i++; continue; }
      if (c === "," || c === ";") { push({ type: "sep", text: c, start: i, end: i + 1 }); i++; continue; }
      if (/\s/.test(c)) {
        var sp = /^\s+/.exec(s.slice(i))[0];
        push({ type: "space", text: sp, start: i, end: i + sp.length });
        i += sp.length; continue;
      }
      var op = /^(<>|<=|>=|[+\-*\/^&=<>%:@])/.exec(s.slice(i));
      if (op) { push({ type: "op", text: op[0], start: i, end: i + op[0].length }); i += op[0].length; continue; }
      push({ type: "other", text: c, start: start, end: i + 1 });
      i++;
    }
    return tokens;
  }

  /** Text of a token for display: commas between arguments become semicolons. */
  // Display in the computer's format. With a decimal comma (pt-BR and others), Excel shows
  // "1,05" and separates arguments with ";". With a decimal point, formulas stay as written.
  var DEC = ",";
  function setDecimal(d) { DEC = d === "." ? "." : ","; }
  // Function names as the user's Excel shows them (ÍNDICE, PROCV...), learned by comparing
  // each formula with its local version, as Excel gives both.
  var LOCAL_FN = {};
  function learnLocal(formula, local) {
    if (!formula || !local || formula === local) return;
    var a = tokenize(formula).filter(function (t) { return t.type === "func"; });
    var b = tokenize(local).filter(function (t) { return t.type === "func"; });
    if (a.length !== b.length) return;
    a.forEach(function (t, i) { if (b[i].text.toUpperCase() !== t.text.toUpperCase()) LOCAL_FN[t.name] = b[i].text; });
  }
  function displayText(t) {
    if (t.type === "func" && LOCAL_FN[t.name]) return LOCAL_FN[t.name];
    if (DEC === ",") {
      if (t.type === "sep" && t.text === ",") return ";";
      if (t.type === "number") return t.text.replace(".", ",");
    }
    return t.text;
  }

  function toSemicolons(formula) {
    return tokenize(formula).map(displayText).join("");
  }

  /** Summary of what deserves attention in a formula (auditing hints). */
  // Arguments that are structural (digits, column or row indexes, match type...), by
  // function and argument position (0-based). A literal number there is not an assumption.
  var STRUCTURAL_ARGS = {
    ROUND: [1], ROUNDUP: [1], ROUNDDOWN: [1], TRUNC: [1], FIXED: [1],
    VLOOKUP: [2, 3], HLOOKUP: [2, 3], INDEX: [1, 2, 3], MATCH: [2], XMATCH: [2, 3], XLOOKUP: [4, 5],
    OFFSET: [1, 2, 3, 4], CHOOSE: [0], LEFT: [1], RIGHT: [1], MID: [1, 2], LARGE: [1], SMALL: [1],
    RANK: [2], "RANK.EQ": [2], WEEKDAY: [1], WEEKNUM: [1], EOMONTH: [1], EDATE: [1], SUBTOTAL: [0],
    AGGREGATE: [0, 1], NETWORKDAYS: [], DATE: [0, 1, 2], CHOOSECOLS: [1, 2, 3], CHOOSEROWS: [1, 2, 3],
    TAKE: [1, 2], DROP: [1, 2], SEQUENCE: [0, 1, 2, 3], ADDRESS: [0, 1, 2], INDIRECT: [1], SORT: [1, 2, 3]
  };
  function structuralNumberStarts(formula) {
    var starts = {};
    var ast;
    try { ast = parse(formula); } catch (e) { return starts; }
    (function walk(n) {
      if (!n) return;
      if (n.type === "func" && n.args) {
        var pos = STRUCTURAL_ARGS[n.name] || [];
        n.args.forEach(function (a, i) {
          var x = a; while (x && x.type === "paren") x = x.inner;
          if (pos.indexOf(i) >= 0 && x && (x.type === "num" || (x.type === "un" && x.arg && x.arg.type === "num"))) {
            var num = x.type === "num" ? x : x.arg;
            starts[num.start] = 1;
          }
        });
      }
      ["inner", "arg", "left", "right", "partial"].forEach(function (k) { if (n[k]) walk(n[k]); });
      if (n.args) n.args.forEach(walk);
    })(ast);
    return starts;
  }

  function analyze(formula) {
    var tokens = tokenize(formula);
    var structural = structuralNumberStarts(formula);
    var out = { refs: [], names: [], funcs: [], hardcodedNumbers: [], hardStarts: {}, dynamic: [], external: [], structured: [] };
    var seenRefs = {};
    tokens.forEach(function (t, idx) {
      if (t.type === "ref") {
        var key = (t.sheet || "") + "!" + t.address.replace(/\$/g, "").toUpperCase();
        if (!seenRefs[key]) { seenRefs[key] = 1; out.refs.push(t); }
      } else if (t.type === "name") out.names.push(t);
      else if (t.type === "func") {
        if (out.funcs.indexOf(t.name) < 0) out.funcs.push(t.name);
        if (DYNAMIC_FUNCS[t.name] && out.dynamic.indexOf(t.name) < 0) out.dynamic.push(t.name);
      } else if (t.type === "number") {
        // Flag literal numbers that may be assumptions: not 0 or 1, and not a structural
        // argument such as ROUND digits or a VLOOKUP column index.
        var v = parseFloat(t.text);
        if (!(v === 0 || v === 1) && !structural[t.start]) { out.hardcodedNumbers.push(displayText(t)); out.hardStarts[t.start] = 1; }
      } else if (t.type === "external") out.external.push(t.text);
      else if (t.type === "structured") out.structured.push(t.text);
    });
    return out;
  }

  /** Splits "Sheet1!A1:B2, 'My, Sheet'!C3" into parts, respecting quotes. */
  function splitAddressList(list) {
    var parts = [], cur = "", inQ = false;
    for (var i = 0; i < list.length; i++) {
      var c = list[i];
      if (c === "'") {
        if (inQ && list[i + 1] === "'") { cur += "''"; i++; continue; }
        inQ = !inQ; cur += c; continue;
      }
      if (c === "," && !inQ) { if (cur.trim()) parts.push(cur.trim()); cur = ""; continue; }
      cur += c;
    }
    if (cur.trim()) parts.push(cur.trim());
    return parts;
  }

  /** "'My Sheet'!$A$1:B2" -> {sheet: "My Sheet", address: "A1:B2"} */
  function parseFullAddress(full, defaultSheet) {
    var idx = full.lastIndexOf("!");
    var sheet = defaultSheet || null, addr = full;
    if (idx >= 0) { sheet = unquoteSheet(full.slice(0, idx)); addr = full.slice(idx + 1); }
    return { sheet: sheet, address: addr.replace(/\$/g, "").toUpperCase() };
  }

  /** Lists the cells of a rectangular address like "B2:C4" (up to max). */
  function expandRange(address, max) {
    var m = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/.exec(address.replace(/\$/g, "").toUpperCase());
    if (!m) return null;
    var c1 = colToNum(m[1]), r1 = +m[2];
    var c2 = m[3] ? colToNum(m[3]) : c1, r2 = m[4] ? +m[4] : r1;
    var cells = [], total = (Math.abs(c2 - c1) + 1) * (Math.abs(r2 - r1) + 1);
    for (var r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
      for (var c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
        if (cells.length >= max) return { cells: cells, total: total };
        cells.push(numToCol(c) + r);
      }
    }
    return { cells: cells, total: total };
  }

  function numToCol(n) {
    var s = "";
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  /**
   * Indented layout of a long formula: each function's arguments on their own line
   * when the call is long. Returns an array of lines, each line an array of tokens
   * (with an "indent" number on the line).
   */
  function layout(formula, width) {
    width = width || 40;
    var all = tokenize(formula), tokens = all.filter(function (t, i) {
      if (t.type !== "space") return true;
      // a space between two references is Excel's intersection operator: keep it
      var a = all[i - 1], b = all[i + 1];
      return !!(a && b && /^(ref|name|close)$/.test(a.type) && /^(ref|name)$/.test(b.type));
    });
    // matching parenthesis and length of each call
    var stack = [], match = {};
    tokens.forEach(function (t, i) {
      if (t.type === "open") stack.push(i);
      else if (t.type === "close" && stack.length) { var o = stack.pop(); match[o] = i; match[i] = o; }
    });
    function spanLen(a, b) { var n = 0; for (var k = a; k <= b; k++) n += displayText(tokens[k]).length; return n; }
    var lines = [], cur = { indent: 0, tokens: [] }, depth = 0, broken = [];
    function newline(ind) { if (cur.tokens.length) lines.push(cur); cur = { indent: ind, tokens: [] }; }
    tokens.forEach(function (t, i) {
      if (t.type === "open") {
        cur.tokens.push(t);
        var close = match[i];
        var brk = close !== undefined && spanLen(i, close) > width;
        broken.push(brk);
        depth++;
        if (brk) newline(depth);
      } else if (t.type === "close") {
        var wasBroken = broken.pop();
        depth = Math.max(0, depth - 1);
        if (wasBroken) newline(depth);
        cur.tokens.push(t);
      } else if (t.type === "sep" && broken.length && broken[broken.length - 1]) {
        cur.tokens.push(t);
        newline(depth);
      } else {
        cur.tokens.push(t);
      }
    });
    newline(0);
    return lines;
  }

  /**
   * Builds a tree (AST) of a formula, following Excel's operator precedence.
   * Node: {type, start, end, ...}. Types:
   *   num, str, bool, err, ref, name, other (leaves)
   *   func {name, args[]}, bin {op, left, right}, un {op, arg}, pct {arg}, paren {inner}, range {left, right}
   * start/end are positions in the original formula text (to show each piece as written).
   * Never throws: on anything unexpected it returns a node of type "other" for the rest.
   */
  function parse(formula) {
    var s = String(formula || "");
    var toks = tokenize(s).filter(function (t) { return t.type !== "space"; });
    var p = 0;
    if (toks[0] && toks[0].type === "op" && toks[0].text === "=" && toks[0].start === 0) p = 1;
    function peek() { return toks[p]; }
    function isOp(t, list) { return t && t.type === "op" && list.indexOf(t.text) >= 0; }

    var LEVELS = [["=", "<>", "<", ">", "<=", ">="], ["&"], ["+", "-"], ["*", "/"], ["^"]];
    function binLevel(i) {
      if (i >= LEVELS.length) return unary();
      var left = binLevel(i + 1);
      while (isOp(peek(), LEVELS[i])) {
        var op = toks[p++].text;
        var right = binLevel(i + 1);
        left = { type: "bin", op: op, left: left, right: right, start: left.start, end: right.end };
      }
      return left;
    }
    function unary() {
      var t = peek();
      if (isOp(t, ["-", "+", "@"])) {
        p++;
        var arg = unary();
        if (t.text === "@") { arg.start = t.start; return arg; }
        return { type: "un", op: t.text, arg: arg, start: t.start, end: arg.end };
      }
      return postfix();
    }
    function postfix() {
      var n = primary();
      for (;;) {
        var t = peek();
        if (isOp(t, ["%"])) { p++; n = { type: "pct", arg: n, start: n.start, end: t.end }; continue; }
        if (isOp(t, [":"])) { p++; var r = primary(); n = { type: "range", left: n, right: r, start: n.start, end: r.end }; continue; }
        return n;
      }
    }
    function primary() {
      var t = peek();
      if (!t) return { type: "other", start: s.length, end: s.length };
      p++;
      switch (t.type) {
        case "number": return { type: "num", value: parseFloat(t.text) / (/%$/.test(t.text) ? 100 : 1), start: t.start, end: t.end };
        case "string": return { type: "str", value: t.text.slice(1, -1).replace(/""/g, '"'), start: t.start, end: t.end };
        case "bool": return { type: "bool", value: t.text.toUpperCase() === "TRUE", start: t.start, end: t.end };
        case "error": return { type: "err", value: t.text.toUpperCase(), start: t.start, end: t.end };
        case "ref": return { type: "ref", tok: t, start: t.start, end: t.end };
        case "name": return { type: "name", tok: t, start: t.start, end: t.end };
        case "func": {
          var args = [];
          if (peek() && peek().type === "open") p++;
          if (peek() && peek().type === "close") { var c0 = toks[p++]; return { type: "func", name: t.name, args: args, start: t.start, end: c0.end }; }
          for (;;) {
            var nt = peek();
            if (!nt) break;
            if (nt.type === "sep" || nt.type === "close") {
              args.push({ type: "empty", start: nt.start, end: nt.start });
            } else {
              args.push(binLevel(0));
            }
            var after = peek();
            if (after && after.type === "sep") { p++; continue; }
            if (after && after.type === "close") { p++; return { type: "func", name: t.name, args: args, start: t.start, end: after.end }; }
            break;
          }
          return { type: "func", name: t.name, args: args, start: t.start, end: s.length, broken: true };
        }
        case "open": {
          var inner = binLevel(0);
          var cl = peek();
          if (cl && cl.type === "close") p++;
          return { type: "paren", inner: inner, start: t.start, end: cl ? cl.end : s.length };
        }
        default:
          return { type: "other", text: t.text, start: t.start, end: t.end };
      }
    }
    var root = binLevel(0);
    if (p < toks.length) root = { type: "other", start: root.start, end: s.length, partial: root };
    return root;
  }

  /** Text of a node as written in the formula, with ";" separators. */
  function nodeText(formula, node) {
    return toSemicolons(String(formula).slice(node.start, node.end));
  }

  /** Does a reference (A1, A1:C9, C:C, 5:5) on a sheet cover the target cell? */
  function refCovers(address, sheet, target) {
    if (unquoteSheet(String(sheet)) !== target.sheet) return false;
    var t = /^([A-Z]+)(\d+)$/.exec(target.address);
    if (!t) return false;
    var tc = colToNum(t[1]), tr = +t[2];
    var parts = address.replace(/\$/g, "").toUpperCase().split(":");
    if (parts.length === 1) parts.push(parts[0]);
    function pt(x) {
      var m = /^([A-Z]*)(\d*)$/.exec(x);
      if (!m) return null;
      return { c: m[1] ? colToNum(m[1]) : null, r: m[2] ? +m[2] : null };
    }
    var a = pt(parts[0]), b = pt(parts[1]);
    if (!a || !b) return false;
    var c1 = a.c == null ? 1 : a.c, c2 = b.c == null ? 16384 : b.c;
    var r1 = a.r == null ? 1 : a.r, r2 = b.r == null ? 1048576 : b.r;
    return tc >= Math.min(c1, c2) && tc <= Math.max(c1, c2) && tr >= Math.min(r1, r2) && tr <= Math.max(r1, r2);
  }

  var api = {
    refCovers: refCovers,
    parse: parse, nodeText: nodeText,
    tokenize: tokenize, toSemicolons: toSemicolons, displayText: displayText, analyze: analyze, setDecimal: setDecimal,
    splitAddressList: splitAddressList, parseFullAddress: parseFullAddress, expandRange: expandRange,
    quoteSheet: quoteSheet, learnLocal: learnLocal, unquoteSheet: unquoteSheet, layout: layout, isValidCell: isValidCell, numToCol: numToCol
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.FormulaParser = api;
})(this);
