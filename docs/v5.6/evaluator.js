/*
 * evaluator.js: computes the result of each piece of a formula tree (from FormulaParser.parse).
 * - Cells and ranges: values come from Excel (env.cell / range descriptors).
 * - Excel functions: computed by Excel itself through env.callExcel (Office.js "functions" API).
 * - Operators (+ - * / ^ & = <> < > <= >= %) and IF / IFERROR / IFNA / NOT: computed here,
 *   following Excel's rules for the common cases.
 * - Anything it cannot compute safely gets {t: "unknown"} and is shown as "—".
 * Every node receives node.res = {t, v}. t: num, str, bool, err, empty, range, unknown.
 */
(function (root) {
  "use strict";

  var UNKNOWN = { t: "unknown" };
  function err(code) { return { t: "err", v: code }; }
  function num(v) { return isFinite(v) ? { t: "num", v: v } : err("#NUM!"); }

  function toNum(r) {
    switch (r.t) {
      case "num": return r;
      case "bool": return { t: "num", v: r.v ? 1 : 0 };
      case "empty": return { t: "num", v: 0 };
      case "str": {
        var s = r.v.trim();
        if (s !== "" && !isNaN(Number(s))) return { t: "num", v: Number(s) };
        return err("#VALUE!");
      }
      case "err": return r;
      default: return UNKNOWN;
    }
  }
  var DEC = ".";   // the decimal separator Excel uses when a number becomes text ("," in pt-BR)
  function setDecimal(d) { DEC = d || "."; }
  function excelString(v) { var t = String(Number(v.toPrecision(15))); return DEC === "." ? t : t.replace(".", DEC); }
  function toText(r) {
    switch (r.t) {
      case "str": return r;
      case "num": return { t: "str", v: excelString(r.v) };
      case "bool": return { t: "str", v: r.v ? "TRUE" : "FALSE" };
      case "empty": return { t: "str", v: "" };
      case "err": return r;
      default: return UNKNOWN;
    }
  }
  function toBool(r) {
    switch (r.t) {
      case "bool": return r;
      case "num": return { t: "bool", v: r.v !== 0 };
      case "empty": return { t: "bool", v: false };
      case "str": {
        var u = r.v.toUpperCase();
        if (u === "TRUE") return { t: "bool", v: true };
        if (u === "FALSE") return { t: "bool", v: false };
        return err("#VALUE!");
      }
      case "err": return r;
      default: return UNKNOWN;
    }
  }

  // Excel comparison order: numbers < text < logical values. Text ignores case.
  function compare(a, b) {
    if (a.t === "empty" && b.t === "empty") return 0;
    if (a.t === "empty") a = b.t === "str" ? { t: "str", v: "" } : b.t === "bool" ? { t: "bool", v: false } : { t: "num", v: 0 };
    if (b.t === "empty") b = a.t === "str" ? { t: "str", v: "" } : a.t === "bool" ? { t: "bool", v: false } : { t: "num", v: 0 };
    var rank = { num: 0, str: 1, bool: 2 };
    if (rank[a.t] !== rank[b.t]) return rank[a.t] - rank[b.t];
    var x = a.v, y = b.v;
    if (a.t === "str") { x = x.toLowerCase(); y = y.toLowerCase(); }
    if (a.t === "bool") { x = x ? 1 : 0; y = y ? 1 : 0; }
    if (a.t === "num") { x = Number(x.toPrecision(15)); y = Number(y.toPrecision(15)); }
    return x < y ? -1 : x > y ? 1 : 0;
  }

  function binary(op, a, b) {
    if (a.t === "unknown" || b.t === "unknown" || a.t === "range" || b.t === "range") return UNKNOWN;
    if (a.t === "err") return a;
    if (b.t === "err") return b;
    if (op === "&") {
      var ta = toText(a), tb = toText(b);
      if (ta.t !== "str") return ta;
      if (tb.t !== "str") return tb;
      return { t: "str", v: ta.v + tb.v };
    }
    if (["=", "<>", "<", ">", "<=", ">="].indexOf(op) >= 0) {
      var c = compare(a, b);
      var res = { "=": c === 0, "<>": c !== 0, "<": c < 0, ">": c > 0, "<=": c <= 0, ">=": c >= 0 }[op];
      return { t: "bool", v: res };
    }
    var x = toNum(a), y = toNum(b);
    if (x.t !== "num") return x;
    if (y.t !== "num") return y;
    switch (op) {
      case "+": return num(x.v + y.v);
      case "-": return num(x.v - y.v);
      case "*": return num(x.v * y.v);
      case "/": return y.v === 0 ? err("#DIV/0!") : num(x.v / y.v);
      case "^":
        if (x.v === 0 && y.v < 0) return err("#DIV/0!");
        if (x.v < 0 && Math.floor(y.v) !== y.v) return err("#NUM!");
        return num(Math.pow(x.v, y.v));
    }
    return UNKNOWN;
  }

  var ERROR_AWARE = { ISERROR: 1, ISERR: 1, ISNA: 1, IFERROR: 1, IFNA: 1, "ERROR.TYPE": 1, ISBLANK: 1, ISNUMBER: 1, ISTEXT: 1, ISLOGICAL: 1, ISNONTEXT: 1 };

  /**
   * env: {
   *   cell(tok) -> Promise<res>      value of a single-cell reference token
   *   rangeOf(tok) -> {sheet,address,cells} | null   for a reference token
   *   name(tok) -> Promise<res>      a defined name: {t:"range", ref} or a value
   *   callExcel(name, args) -> Promise<res>   args: [{range:{sheet,address}} | {value}]; res.t "unknown" if not available
   * }
   */
  function evaluate(node, env) {
    return ev(node).then(function () { return node.res; });

    function set(n, r) { n.res = r; return r; }
    function ev(n) {
      switch (n.type) {
        case "num": return Promise.resolve(set(n, { t: "num", v: n.value }));
        case "str": return Promise.resolve(set(n, { t: "str", v: n.value }));
        case "bool": return Promise.resolve(set(n, { t: "bool", v: n.value }));
        case "err": return Promise.resolve(set(n, err(n.value)));
        case "empty": return Promise.resolve(set(n, { t: "empty" }));
        case "ref": {
          var rg = env.rangeOf(n.tok);
          if (rg && rg.cells === 1) return env.cell(n.tok).then(function (r) { return set(n, r); });
          return Promise.resolve(set(n, rg ? { t: "range", ref: rg } : UNKNOWN));
        }
        case "name": return env.name(n.tok).then(function (r) { return set(n, r || UNKNOWN); });
        case "paren": return ev(n.inner).then(function (r) { return set(n, r); });
        case "un": return ev(n.arg).then(function (r) {
          if (r.t === "unknown" || r.t === "range") return set(n, UNKNOWN);
          if (n.op === "+") return set(n, r);
          var x = toNum(r);
          return set(n, x.t === "num" ? num(-x.v) : x);
        });
        case "pct": return ev(n.arg).then(function (r) {
          var x = r.t === "range" ? UNKNOWN : toNum(r);
          return set(n, x.t === "num" ? num(x.v / 100) : x);
        });
        case "bin": return ev(n.left).then(function (a) {
          return ev(n.right).then(function (b) { return set(n, binary(n.op, a, b)); });
        });
        case "func": return evFunc(n);
        default: return Promise.resolve(set(n, UNKNOWN));
      }
    }

    function evArgs(n) {
      var out = [];
      return n.args.reduce(function (p, a) {
        return p.then(function () { return ev(a).then(function (r) { out.push(r); }); });
      }, Promise.resolve()).then(function () { return out; });
    }

    function evFunc(n) {
      return evArgs(n).then(function (vals) {
        var name = n.name;
        if (n.broken) return set(n, UNKNOWN);
        if (name === "IF") {
          if (!vals.length || vals[0].t === "unknown" || vals[0].t === "range") return set(n, UNKNOWN);
          var c = toBool(vals[0]);
          if (c.t !== "bool") return set(n, c);
          var pick = c.v ? vals[1] : vals[2];
          if (!pick) return set(n, { t: "bool", v: false });
          if (pick.t === "empty") return set(n, { t: "num", v: 0 });
          return set(n, pick);
        }
        if (name === "IFERROR" || name === "IFNA") {
          var v = vals[0];
          if (!v || v.t === "unknown" || v.t === "range") return set(n, UNKNOWN);
          var isErr = v.t === "err" && (name === "IFERROR" || v.v === "#N/A");
          var out = isErr ? vals[1] : v;
          if (!out) return set(n, UNKNOWN);
          return set(n, out.t === "empty" ? { t: "num", v: 0 } : out);
        }
        if (name === "NOT" && vals.length === 1 && vals[0].t !== "range") {
          var b = toBool(vals[0]);
          return set(n, b.t === "bool" ? { t: "bool", v: !b.v } : b);
        }
        // Everything else: ask Excel to compute it.
        var args = [];
        for (var i = 0; i < n.args.length; i++) {
          var a = n.args[i], r = vals[i];
          if (r.t === "unknown") return set(n, UNKNOWN);
          if (r.t === "err" && !ERROR_AWARE[name]) return set(n, r);
          if (r.t === "err") return set(n, UNKNOWN);
          if (r.t === "empty") { if (i === n.args.length - 1) continue; return set(n, UNKNOWN); }
          if (a.type === "ref") {
            var rg = env.rangeOf(a.tok);
            if (!rg) return set(n, UNKNOWN);
            args.push({ range: rg });
          } else if (r.t === "range") {
            args.push({ range: r.ref });
          } else {
            args.push({ value: r.v });
          }
        }
        return env.callExcel(name, args).then(function (res) { return set(n, res || UNKNOWN); }, function () { return set(n, UNKNOWN); });
      });
    }
  }

  var api = { evaluate: evaluate, setDecimal: setDecimal, binary: binary, compare: compare, UNKNOWN: UNKNOWN };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.FormulaEvaluator = api;
})(this);
