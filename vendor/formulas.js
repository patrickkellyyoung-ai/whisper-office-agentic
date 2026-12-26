// Formula evaluator for the Whisper Office spreadsheet.
//
// Values: numbers, text, TRUE/FALSE, and blank (null). Errors are text such as #DIV/0!.
// Dates are serial numbers counted from 30 Dec 1899 (Excel's system, without its 1900 leap-day quirk).
//
// Syntax: numbers, "text", TRUE, FALSE, cell references (A1), ranges (A1:B3), operators
// + - * / ^ & = <> < > <= >=, unary minus, parentheses, and the functions in CATALOG.
//
// Interface
//   WhisperFormulas.evaluate(formula, lookup) -> number | string | boolean
//     formula  "=..." text
//     lookup   function(ref) -> raw cell text, a number, or undefined for an empty cell
//   WhisperFormulas.CATALOG  [{ name, example, desc }] in order of common use
(function (global) {
  "use strict";

  function XErr(code) { this.code = code; }

  var CATALOG = [
    { name: "SUM", example: "SUM(A1:A3)", desc: "Adds the numbers in a range." },
    { name: "IF", example: "IF(A1>0, 1, 0)", desc: "If the condition is true, the first value; otherwise the second." },
    { name: "VLOOKUP", example: "VLOOKUP(A1, B1:D10, 2, FALSE)", desc: "Finds a value in the first column of a table and returns a value from another column." },
    { name: "AVERAGE", example: "AVERAGE(A1:A3)", desc: "Mean of the numbers in a range." },
    { name: "COUNT", example: "COUNT(A1:A3)", desc: "Counts cells that hold numbers." },
    { name: "COUNTA", example: "COUNTA(A1:A3)", desc: "Counts cells that are not empty." },
    { name: "COUNTIF", example: "COUNTIF(A1:A3, \">5\")", desc: "Counts cells that meet a condition." },
    { name: "SUMIF", example: "SUMIF(A1:A3, \">5\", B1:B3)", desc: "Adds values where a condition holds in another range." },
    { name: "MAX", example: "MAX(A1:A3)", desc: "Largest number in a range." },
    { name: "MIN", example: "MIN(A1:A3)", desc: "Smallest number in a range." },
    { name: "IFERROR", example: "IFERROR(A1/B1, 0)", desc: "The value, or the alternative if the value is an error." },
    { name: "INDEX", example: "INDEX(A1:C3, 2, 1)", desc: "The value at a row and column inside a range." },
    { name: "MATCH", example: "MATCH(5, A1:A10, 0)", desc: "Position of a value in a range." },
    { name: "ROUND", example: "ROUND(A1, 2)", desc: "Rounds to the given decimal places." },
    { name: "CONCATENATE", example: "CONCATENATE(A1, \" \", B1)", desc: "Joins text values together." },
    { name: "CONCAT", example: "CONCAT(A1:A3)", desc: "Joins the text in a range or list." },
    { name: "TEXTJOIN", example: "TEXTJOIN(\", \", TRUE, A1:A3)", desc: "Joins text with a separator, optionally skipping blanks." },
    { name: "LEFT", example: "LEFT(A1, 3)", desc: "The first characters of a text." },
    { name: "RIGHT", example: "RIGHT(A1, 3)", desc: "The last characters of a text." },
    { name: "MID", example: "MID(A1, 2, 4)", desc: "Characters from the middle of a text." },
    { name: "LEN", example: "LEN(A1)", desc: "Number of characters in a text." },
    { name: "TRIM", example: "TRIM(A1)", desc: "Removes extra spaces from a text." },
    { name: "UPPER", example: "UPPER(A1)", desc: "Changes a text to capitals." },
    { name: "LOWER", example: "LOWER(A1)", desc: "Changes a text to lower case." },
    { name: "PROPER", example: "PROPER(A1)", desc: "Capitalises the first letter of each word." },
    { name: "FIND", example: "FIND(\"-\", A1)", desc: "Position of one text inside another (case sensitive)." },
    { name: "SEARCH", example: "SEARCH(\"-\", A1)", desc: "Position of one text inside another (ignores case)." },
    { name: "SUBSTITUTE", example: "SUBSTITUTE(A1, \"old\", \"new\")", desc: "Replaces text inside a text." },
    { name: "REPLACE", example: "REPLACE(A1, 1, 3, \"New\")", desc: "Replaces characters at a position." },
    { name: "VALUE", example: "VALUE(A1)", desc: "Converts a text that looks like a number into a number." },
    { name: "AND", example: "AND(A1>0, B1>0)", desc: "TRUE if every condition is true." },
    { name: "OR", example: "OR(A1>0, B1>0)", desc: "TRUE if any condition is true." },
    { name: "NOT", example: "NOT(A1>0)", desc: "Reverses TRUE and FALSE." },
    { name: "SUMIFS", example: "SUMIFS(C1:C9, A1:A9, \"East\", B1:B9, \">5\")", desc: "Adds values where several conditions hold." },
    { name: "COUNTIFS", example: "COUNTIFS(A1:A9, \"East\", B1:B9, \">5\")", desc: "Counts rows where several conditions hold." },
    { name: "AVERAGEIF", example: "AVERAGEIF(A1:A9, \"East\", B1:B9)", desc: "Average of the values where a condition holds." },
    { name: "AVERAGEIFS", example: "AVERAGEIFS(C1:C9, A1:A9, \"East\", B1:B9, \">5\")", desc: "Average of the values where several conditions hold." },
    { name: "MAXIFS", example: "MAXIFS(C1:C9, A1:A9, \"East\")", desc: "Largest value where a condition holds." },
    { name: "MINIFS", example: "MINIFS(C1:C9, A1:A9, \"East\")", desc: "Smallest value where a condition holds." },
    { name: "HLOOKUP", example: "HLOOKUP(A1, A1:D3, 2, FALSE)", desc: "Finds a value in the first row of a table and returns a value from another row." },
    { name: "XLOOKUP", example: "XLOOKUP(A1, B1:B9, C1:C9, \"not found\")", desc: "Finds a value in one range and returns the matching value from another." },
    { name: "CHOOSE", example: "CHOOSE(2, A1, B1, C1)", desc: "Returns the value at the given position in a list." },
    { name: "ROWS", example: "ROWS(A1:A9)", desc: "Number of rows in a range." },
    { name: "COLUMNS", example: "COLUMNS(A1:D1)", desc: "Number of columns in a range." },
    { name: "ROW", example: "ROW(A5)", desc: "Row number of a cell." },
    { name: "COLUMN", example: "COLUMN(C1)", desc: "Column number of a cell (A = 1)." },
    { name: "INT", example: "INT(A1)", desc: "Rounds a number down to a whole number." },
    { name: "MOD", example: "MOD(A1, 3)", desc: "Remainder after division." },
    { name: "ABS", example: "ABS(A1)", desc: "Absolute value of a number." },
    { name: "ROUNDUP", example: "ROUNDUP(A1, 0)", desc: "Rounds away from zero to the given decimal places." },
    { name: "ROUNDDOWN", example: "ROUNDDOWN(A1, 0)", desc: "Rounds toward zero to the given decimal places." },
    { name: "SQRT", example: "SQRT(A1)", desc: "Square root of a number." },
    { name: "POWER", example: "POWER(A1, 2)", desc: "A number raised to a power." },
    { name: "PRODUCT", example: "PRODUCT(A1:A3)", desc: "Multiplies the numbers in a range." },
    { name: "MEDIAN", example: "MEDIAN(A1:A9)", desc: "Middle value of the numbers in a range." },
    { name: "MODE", example: "MODE(A1:A9)", desc: "Most frequent number in a range." },
    { name: "STDEV", example: "STDEV(A1:A9)", desc: "Sample standard deviation of the numbers in a range." },
    { name: "LARGE", example: "LARGE(A1:A9, 2)", desc: "The k-th largest number in a range." },
    { name: "SMALL", example: "SMALL(A1:A9, 2)", desc: "The k-th smallest number in a range." },
    { name: "RANK", example: "RANK(A1, A1:A9, 0)", desc: "Position of a number in a list (0 = largest first)." },
    { name: "RAND", example: "RAND()", desc: "A random number from 0 up to, but not including, 1." },
    { name: "RANDBETWEEN", example: "RANDBETWEEN(1, 10)", desc: "A random whole number between two values." },
    { name: "TODAY", example: "TODAY()", desc: "Today's date." },
    { name: "NOW", example: "NOW()", desc: "Today's date and time." },
    { name: "DATE", example: "DATE(2026, 11, 23)", desc: "A date from a year, month and day." },
    { name: "YEAR", example: "YEAR(A1)", desc: "Year of a date." },
    { name: "MONTH", example: "MONTH(A1)", desc: "Month of a date (1 to 12)." },
    { name: "DAY", example: "DAY(A1)", desc: "Day of the month of a date." },
    { name: "WEEKDAY", example: "WEEKDAY(A1)", desc: "Day of the week (1 = Sunday)." },
    { name: "EDATE", example: "EDATE(A1, 3)", desc: "The date a number of months before or after a date." },
    { name: "PMT", example: "PMT(0.05/12, 36, 10000)", desc: "Regular payment for a loan with a fixed rate." },
    { name: "NPV", example: "NPV(0.1, B1:B5)", desc: "Net present value of future payments at a rate." },
    { name: "COUNTBLANK", example: "COUNTBLANK(A1:A9)", desc: "Counts empty cells in a range." },
    { name: "ISNUMBER", example: "ISNUMBER(A1)", desc: "TRUE if the value is a number." },
    { name: "ISTEXT", example: "ISTEXT(A1)", desc: "TRUE if the value is text." }
  ];
  var KNOWN = {};
  CATALOG.forEach(function (f) { KNOWN[f.name] = true; });

  // ------------------------------------------------------------ reading text into tokens

  function tokenise(text) {
    var tokens = [], i = 0;
    while (i < text.length) {
      var ch = text.charAt(i);
      if (/\s/.test(ch)) { i++; continue; }
      var m;
      if (ch === '"') {
        var j = i + 1, s = "";
        while (true) {
          if (j >= text.length) throw new XErr("#PARSE!");
          if (text.charAt(j) === '"') {
            if (text.charAt(j + 1) === '"') { s += '"'; j += 2; continue; }
            break;
          }
          s += text.charAt(j); j++;
        }
        tokens.push({ k: "str", v: s }); i = j + 1; continue;
      }
      if ((m = /^(\d+(\.\d+)?|\.\d+)/.exec(text.slice(i)))) {
        tokens.push({ k: "num", v: parseFloat(m[0]) }); i += m[0].length; continue;
      }
      // An optional sheet prefix: Costs!A1, or 'My Costs'!A1 (a quote inside the name is doubled).
      var sheetName = null, pre = 0;
      if ((m = /^'((?:[^']|'')+)'!|^([A-Za-z_][A-Za-z0-9_.]*)!/.exec(text.slice(i)))) {
        sheetName = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
        pre = m[0].length;
      }
      if ((m = /^\$?([A-Za-z]{1,3})\$?(\d+)(:\$?([A-Za-z]{1,3})\$?(\d+))?(?![A-Za-z0-9_(])/.exec(text.slice(i + pre)))) {
        var ref1 = m[1].toUpperCase() + m[2];
        if (m[3]) tokens.push({ k: "range", v: [ref1, m[4].toUpperCase() + m[5]], sheet: sheetName });
        else tokens.push({ k: "ref", v: ref1, sheet: sheetName });
        i += pre + m[0].length; continue;
      }
      if (pre) throw new XErr("#PARSE!");
      if ((m = /^[A-Za-z][A-Za-z0-9.]*/.exec(text.slice(i)))) {
        var name = m[0].toUpperCase();
        i += m[0].length;
        var rest = text.slice(i).replace(/^\s+/, "");
        if (rest.charAt(0) === "(") { tokens.push({ k: "fn", v: name }); continue; }
        if (name === "TRUE" || name === "FALSE") { tokens.push({ k: "bool", v: name === "TRUE" }); continue; }
        throw new XErr("#NAME?");
      }
      if ((m = /^(<>|<=|>=|[-+*\/^&()=<>,])/.exec(text.slice(i)))) {
        tokens.push({ k: "op", v: m[0] }); i += m[0].length; continue;
      }
      throw new XErr("#PARSE!");
    }
    return tokens;
  }

  // Grammar, lowest precedence first:
  //   cmp -> cat (("=" | "<>" | "<" | ">" | "<=" | ">=") cat)*
  //   cat -> add ("&" add)*
  //   add -> mul (("+" | "-") mul)*
  //   mul -> pow (("*" | "/") pow)*
  //   pow -> unary ("^" unary)*
  //   unary -> "-" unary | atom
  //   atom -> number | text | TRUE | FALSE | ref | range | fn "(" args ")" | "(" cmp ")"
  function parse(tokens) {
    var pos = 0;
    function peek() { return tokens[pos]; }
    function isOp(v) { return peek() && peek().k === "op" && peek().v === v; }
    function binary(next, ops) {
      return function () {
        var node = next();
        while (peek() && peek().k === "op" && ops.indexOf(peek().v) >= 0) {
          var op = tokens[pos++].v;
          node = { bin: op, l: node, r: next() };
        }
        return node;
      };
    }
    var cmp, cat, add, mul, pow, unary, atom;
    unary = function () {
      if (isOp("-")) { pos++; return { neg: unary() }; }
      return atom();
    };
    pow = binary(unary, ["^"]);
    mul = binary(pow, ["*", "/"]);
    add = binary(mul, ["+", "-"]);
    cat = binary(add, ["&"]);
    cmp = binary(cat, ["=", "<>", "<", ">", "<=", ">="]);
    atom = function () {
      var t = tokens[pos++];
      if (!t) throw new XErr("#PARSE!");
      if (t.k === "num") return { num: t.v };
      if (t.k === "str") return { str: t.v };
      if (t.k === "bool") return { bool: t.v };
      if (t.k === "ref") return { ref: t.v, sheet: t.sheet };
      if (t.k === "range") return { range: t.v, sheet: t.sheet };
      if (t.k === "fn") {
        if (!KNOWN[t.v]) throw new XErr("#NAME?");
        if (!isOp("(")) throw new XErr("#PARSE!");
        pos++;
        var args = [];
        if (!isOp(")")) {
          args.push(cmp());
          while (isOp(",")) { pos++; args.push(cmp()); }
        }
        if (!isOp(")")) throw new XErr("#PARSE!");
        pos++;
        return { fn: t.v, args: args };
      }
      if (t.k === "op" && t.v === "(") {
        var inner = cmp();
        if (!isOp(")")) throw new XErr("#PARSE!");
        pos++;
        return inner;
      }
      throw new XErr("#PARSE!");
    };
    var tree = cmp();
    if (pos !== tokens.length) throw new XErr("#PARSE!");
    return tree;
  }

  // ------------------------------------------------------------ values

  var BASE = Date.UTC(1899, 11, 30);
  var DAY_MS = 86400000;

  function isErrorText(v) { return typeof v === "string" && /^#[A-Z\/0-9!?]+$/.test(v); }

  function num(v) {
    if (v === null || v === undefined) return 0;
    if (typeof v === "number") return v;
    if (typeof v === "boolean") return v ? 1 : 0;
    if (typeof v === "string") {
      var s = v.trim();
      if (s !== "" && !isNaN(Number(s))) return Number(s);
    }
    throw new XErr("#VALUE!");
  }
  function txt(v) {
    if (v === null || v === undefined) return "";
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    return String(v);
  }
  function truthy(v) {
    if (typeof v === "boolean") return v;
    if (v === null || v === undefined) return false;
    if (typeof v === "number") return v !== 0;
    throw new XErr("#VALUE!");
  }
  function isNumber(v) { return typeof v === "number"; }
  function sameValue(a, b) {
    if (typeof a === "string" && typeof b === "string") return a.toLowerCase() === b.toLowerCase();
    if (typeof a === "number" && typeof b === "number") return a === b;
    if (typeof a === "boolean" && typeof b === "boolean") return a === b;
    if (typeof a === "number" && typeof b === "string" && b.trim() !== "" && !isNaN(Number(b))) return a === Number(b);
    if (typeof b === "number" && typeof a === "string" && a.trim() !== "" && !isNaN(Number(a))) return b === Number(a);
    return false;
  }
  // Orders values: numbers first, then text (case-insensitive), then booleans. Blank counts as 0 or "".
  function orderOf(v) { return typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2; }
  function compareValues(a, b) {
    if (a === null || a === undefined) a = typeof b === "string" ? "" : 0;
    if (b === null || b === undefined) b = typeof a === "string" ? "" : 0;
    if (orderOf(a) !== orderOf(b)) return orderOf(a) - orderOf(b);
    if (typeof a === "string") { a = a.toLowerCase(); b = b.toLowerCase(); }
    return a < b ? -1 : a > b ? 1 : 0;
  }

  // Criteria such as 5, ">5", "<=3", "<>x", "east", "e*" become a test for one cell value.
  function criterion(c) {
    if (typeof c === "number") return function (v) { return sameValue(v, c); };
    if (typeof c === "boolean") return function (v) { return v === c; };
    var s = txt(c);
    var m = /^(<=|>=|<>|<|>|=)?(.*)$/.exec(s);
    var op = m[1] || "=", rhs = m[2];
    var isNum = rhs.trim() !== "" && !isNaN(Number(rhs));
    if (isNum) {
      var n = Number(rhs);
      return function (v) {
        var x = typeof v === "number" ? v : (typeof v === "string" && v.trim() !== "" && !isNaN(Number(v)) ? Number(v) : null);
        if (op === "<>") return x === null || x !== n;
        if (x === null) return false;
        return op === "=" ? x === n : op === "<" ? x < n : op === ">" ? x > n : op === "<=" ? x <= n : x >= n;
      };
    }
    var pattern = new RegExp("^" + rhs.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$", "i");
    return function (v) {
      var t = txt(v);
      if (op === "<>") return !pattern.test(t);
      if (op === "=") return rhs === "" ? t === "" : pattern.test(t);
      var r = rhs.toLowerCase(), tl = t.toLowerCase();
      if (v === null) return false;
      return op === "<" ? tl < r : op === ">" ? tl > r : op === "<=" ? tl <= r : tl >= r;
    };
  }

  // ------------------------------------------------------------ evaluation

  // The cells of a range argument, row by row, each with its reference and value.
  function rangeRefs(a, b) {
    var ma = /^([A-Z]+)(\d+)$/.exec(a), mb = /^([A-Z]+)(\d+)$/.exec(b);
    var c1 = ma[1].charCodeAt(0) - 65, r1 = Number(ma[2]) - 1, c2 = mb[1].charCodeAt(0) - 65, r2 = Number(mb[2]) - 1;
    var rows = [];
    for (var r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
      var row = [];
      for (var c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) row.push(String.fromCharCode(65 + c) + (r + 1));
      rows.push(row);
    }
    return rows;
  }

  // ctx.sheet is the sheet a formula sits on; a reference without a sheet prefix means that sheet.
  function Ctx(lookup, sheet) { this.lookup = lookup; this.sheet = sheet || ""; }

  // lookup(sheet, ref) returns the raw text of a cell. A formula found there is evaluated on its own sheet.
  function cellValue(sheet, ref, ctx, depth) {
    if (depth > 50) throw new XErr("#CIRC!");
    var raw = ctx.lookup(sheet, ref);
    if (raw === undefined || raw === null) return null;
    if (typeof raw === "number" || typeof raw === "boolean") return raw;
    var s = String(raw);
    if (s.trim() === "") return null;
    if (isErrorText(s.trim())) throw new XErr(s.trim());
    if (s.charAt(0) === "=") {
      var v = evalText(s, new Ctx(ctx.lookup, sheet), depth + 1);
      if (isErrorText(v)) throw new XErr(v);
      return v;
    }
    var t = s.trim();
    if (/^[-+]?(\d+(\.\d*)?|\.\d+)$/.test(t)) return Number(t);
    if (t === "TRUE") return true;
    if (t === "FALSE") return false;
    return s;
  }

  // Evaluates a node that must give one value (a range here is an error).
  function scalar(node, ctx, depth) {
    if (node.num !== undefined) return node.num;
    if (node.str !== undefined) return node.str;
    if (node.bool !== undefined) return node.bool;
    if (node.ref !== undefined) return cellValue(node.sheet || ctx.sheet, node.ref, ctx, depth);
    if (node.range !== undefined) throw new XErr("#VALUE!");
    if (node.neg !== undefined) return -num(scalar(node.neg, ctx, depth));
    if (node.bin !== undefined) return binary(node, ctx, depth);
    if (node.fn !== undefined) return callFn(node.fn, node.args, ctx, depth);
    throw new XErr("#PARSE!");
  }

  function binary(node, ctx, depth) {
    var a = scalar(node.l, ctx, depth), b = scalar(node.r, ctx, depth);
    switch (node.bin) {
      case "+": return num(a) + num(b);
      case "-": return num(a) - num(b);
      case "*": return num(a) * num(b);
      case "/": if (num(b) === 0) throw new XErr("#DIV/0!"); return num(a) / num(b);
      case "^": return Math.pow(num(a), num(b));
      case "&": return txt(a) + txt(b);
      case "=": return sameValue(a, b) ? true : (a === null && b === null) ? true : false;
      case "<>": return !(sameValue(a, b) || (a === null && b === null));
      case "<": return compareValues(a, b) < 0;
      case ">": return compareValues(a, b) > 0;
      case "<=": return compareValues(a, b) <= 0;
      case ">=": return compareValues(a, b) >= 0;
    }
    throw new XErr("#PARSE!");
  }

  // Cells of an argument: a range gives every cell; a single value gives one cell with no reference.
  function cellsOf(node, ctx, depth) {
    if (node.range !== undefined) {
      var out = [], sh = node.sheet || ctx.sheet;
      rangeRefs(node.range[0], node.range[1]).forEach(function (row) {
        row.forEach(function (ref) { out.push({ ref: ref, v: cellValue(sh, ref, ctx, depth) }); });
      });
      return out;
    }
    return [{ ref: null, v: scalar(node, ctx, depth) }];
  }
  // Rows of cells for a two-dimensional argument.
  function gridOf(node, ctx, depth) {
    if (node.range !== undefined) {
      var gsh = node.sheet || ctx.sheet;
      return rangeRefs(node.range[0], node.range[1]).map(function (row) {
        return row.map(function (ref) { return { ref: ref, v: cellValue(gsh, ref, ctx, depth) }; });
      });
    }
    return [[{ ref: null, v: scalar(node, ctx, depth) }]];
  }
  // Numbers from a list of arguments: ranges skip text and blanks; a single value must be a number.
  function numbersOf(args, ctx, depth) {
    var out = [];
    args.forEach(function (a) {
      // A range or a cell reference contributes only its numbers, as in a spreadsheet; a typed value must be a number.
      if (a.range !== undefined || a.ref !== undefined) cellsOf(a, ctx, depth).forEach(function (c) { if (isNumber(c.v)) out.push(c.v); });
      else out.push(num(scalar(a, ctx, depth)));
    });
    return out;
  }
  // Every value from a list of arguments (ranges give their cells, blanks included).
  function valuesOf(args, ctx, depth) {
    var out = [];
    args.forEach(function (a) { cellsOf(a, ctx, depth).forEach(function (c) { out.push(c.v); }); });
    return out;
  }
  function rowOf(ref) { return Number(/\d+$/.exec(ref)[0]); }
  function colOf(ref) { return /^[A-Z]+/.exec(ref)[0].split("").reduce(function (n, ch) { return n * 26 + ch.charCodeAt(0) - 64; }, 0); }
  function serialToDate(serial) { return new Date(BASE + Math.floor(num(serial)) * DAY_MS); }
  function dateToSerial(y, m, d) { return (Date.UTC(y, m - 1, d) - BASE) / DAY_MS; }
  function nowSerial() { return (Date.now() - BASE) / DAY_MS; }

  function callFn(name, args, ctx, depth) {
    var n = args.length;
    function need(k) { if (n < k) throw new XErr("#PARSE!"); }
    function arg(i) { return scalar(args[i], ctx, depth); }
    function optional(i, dflt) { return n > i ? arg(i) : dflt; }
    function pairs() {
      if (n % 2 !== 0) throw new XErr("#PARSE!");
      var list = [];
      for (var i = 0; i < n; i += 2) list.push({ cells: cellsOf(args[i], ctx, depth), test: criterion(arg(i + 1)) });
      return list;
    }
    function matching(list) {
      var len = list[0].cells.length, hits = [];
      for (var i = 0; i < len; i++) {
        if (list.every(function (p) { return p.cells[i] && p.test(p.cells[i].v); })) hits.push(i);
      }
      return hits;
    }
    switch (name) {
      case "SUM": return numbersOf(args, ctx, depth).reduce(function (s, x) { return s + x; }, 0);
      case "PRODUCT": return numbersOf(args, ctx, depth).reduce(function (s, x) { return s * x; }, 1);
      case "AVERAGE": {
        var avg = numbersOf(args, ctx, depth);
        if (!avg.length) throw new XErr("#DIV/0!");
        return avg.reduce(function (s, x) { return s + x; }, 0) / avg.length;
      }
      case "MIN": { var mn = numbersOf(args, ctx, depth); return mn.length ? Math.min.apply(null, mn) : 0; }
      case "MAX": { var mx = numbersOf(args, ctx, depth); return mx.length ? Math.max.apply(null, mx) : 0; }
      case "MEDIAN": {
        var md = numbersOf(args, ctx, depth).sort(function (a, b) { return a - b; });
        if (!md.length) throw new XErr("#NUM!");
        var mid = Math.floor(md.length / 2);
        return md.length % 2 ? md[mid] : (md[mid - 1] + md[mid]) / 2;
      }
      case "MODE": {
        var counts = new Map(), order = [];
        numbersOf(args, ctx, depth).forEach(function (x) { if (!counts.has(x)) { counts.set(x, 0); order.push(x); } counts.set(x, counts.get(x) + 1); });
        var best = null, bestN = 1;
        order.forEach(function (x) { if (counts.get(x) > bestN) { bestN = counts.get(x); best = x; } });
        if (best === null) throw new XErr("#N/A");
        return best;
      }
      case "STDEV": {
        var sd = numbersOf(args, ctx, depth);
        if (sd.length < 2) throw new XErr("#DIV/0!");
        var mean = sd.reduce(function (s, x) { return s + x; }, 0) / sd.length;
        return Math.sqrt(sd.reduce(function (s, x) { return s + (x - mean) * (x - mean); }, 0) / (sd.length - 1));
      }
      case "LARGE":
      case "SMALL": {
        need(2);
        var lst = numbersOf([args[0]], ctx, depth).sort(function (a, b) { return name === "LARGE" ? b - a : a - b; });
        var k = num(arg(1));
        if (k < 1 || k > lst.length) throw new XErr("#NUM!");
        return lst[k - 1];
      }
      case "RANK": {
        need(2);
        var rv = num(arg(0)), rl = numbersOf([args[1]], ctx, depth), asc = n > 2 && num(arg(2)) !== 0;
        if (rl.indexOf(rv) < 0) throw new XErr("#N/A");
        return 1 + rl.filter(function (x) { return asc ? x < rv : x > rv; }).length;
      }
      case "COUNT": {
        // Counts numbers only: text and blanks are skipped, never an error.
        var cnt = 0;
        args.forEach(function (a) {
          cellsOf(a, ctx, depth).forEach(function (c) { if (isNumber(c.v)) cnt++; });
        });
        return cnt;
      }
      case "COUNTA": return valuesOf(args, ctx, depth).filter(function (v) { return v !== null; }).length;
      case "COUNTBLANK": need(1); return cellsOf(args[0], ctx, depth).filter(function (c) { return c.v === null; }).length;
      case "COUNTIF": {
        need(2);
        var cc = cellsOf(args[0], ctx, depth), t = criterion(arg(1));
        return cc.filter(function (c) { return t(c.v); }).length;
      }
      case "COUNTIFS": need(2); return matching(pairs()).length;
      case "SUMIF": {
        need(2);
        var sc = cellsOf(args[0], ctx, depth), st = criterion(arg(1));
        var sum = n > 2 ? cellsOf(args[2], ctx, depth) : sc;
        var tot = 0;
        sc.forEach(function (c, i) { if (st(c.v) && sum[i] && isNumber(sum[i].v)) tot += sum[i].v; });
        return tot;
      }
      case "SUMIFS":
      case "AVERAGEIFS":
      case "MAXIFS":
      case "MINIFS": {
        need(3);
        var valCells = cellsOf(args[0], ctx, depth);
        var rest = args.slice(1), restN = rest.length;
        var plist = [];
        if (restN % 2 !== 0) throw new XErr("#PARSE!");
        for (var i = 0; i < restN; i += 2) plist.push({ cells: cellsOf(rest[i], ctx, depth), test: criterion(scalar(rest[i + 1], ctx, depth)) });
        var hitsV = matching(plist).map(function (h) { return valCells[h].v; }).filter(isNumber);
        if (name === "SUMIFS") return hitsV.reduce(function (s, x) { return s + x; }, 0);
        if (name === "AVERAGEIFS") { if (!hitsV.length) throw new XErr("#DIV/0!"); return hitsV.reduce(function (s, x) { return s + x; }, 0) / hitsV.length; }
        if (name === "MAXIFS") return hitsV.length ? Math.max.apply(null, hitsV) : 0;
        return hitsV.length ? Math.min.apply(null, hitsV) : 0;
      }
      case "AVERAGEIF": {
        need(2);
        var ac = cellsOf(args[0], ctx, depth), at = criterion(arg(1));
        var av = n > 2 ? cellsOf(args[2], ctx, depth) : ac;
        var vals = [];
        ac.forEach(function (c, i) { if (at(c.v) && av[i] && isNumber(av[i].v)) vals.push(av[i].v); });
        if (!vals.length) throw new XErr("#DIV/0!");
        return vals.reduce(function (s, x) { return s + x; }, 0) / vals.length;
      }
      case "IF": {
        need(2);
        var cond = truthy(arg(0));
        if (cond) return arg(1);
        return n > 2 ? arg(2) : false;
      }
      case "IFERROR": {
        need(2);
        try { return arg(0); } catch (e) { if (e instanceof XErr) return arg(1); throw e; }
      }
      case "AND": { need(1); return valuesOf(args, ctx, depth).filter(function (v) { return v !== null; }).every(truthy); }
      case "OR": { need(1); return valuesOf(args, ctx, depth).filter(function (v) { return v !== null; }).some(truthy); }
      case "NOT": need(1); return !truthy(arg(0));
      case "VLOOKUP":
      case "HLOOKUP": {
        need(3);
        var key = arg(0);
        var g = gridOf(args[1], ctx, depth);
        var idx = num(arg(2));
        var exactMatch = n > 3 ? !truthy(arg(3)) : false;
        var lines = name === "VLOOKUP" ? g : g[0].map(function (_, c) { return g.map(function (row) { return row[c]; }); });
        var limit = name === "VLOOKUP" ? g[0].length : g.length;
        if (idx < 1 || idx > limit) throw new XErr("#REF!");
        var found = null;
        if (exactMatch) {
          for (var li = 0; li < lines.length; li++) if (sameValue(lines[li][0].v, key)) { found = lines[li]; break; }
        } else {
          for (var lj = 0; lj < lines.length; lj++) {
            if (compareValues(lines[lj][0].v, key) <= 0) found = lines[lj];
            else break;
          }
        }
        if (!found) throw new XErr("#N/A");
        return found[idx - 1].v;
      }
      case "XLOOKUP": {
        need(3);
        var xk = arg(0);
        var lk = cellsOf(args[1], ctx, depth), rt = cellsOf(args[2], ctx, depth);
        for (var xi = 0; xi < lk.length; xi++) {
          if (sameValue(lk[xi].v, xk)) return rt[xi] ? rt[xi].v : null;
        }
        if (n > 3) return arg(3);
        throw new XErr("#N/A");
      }
      case "INDEX": {
        need(2);
        var ig = gridOf(args[0], ctx, depth);
        var ir = num(arg(1)), ic;
        if (n > 2) ic = num(arg(2));
        else if (ig.length === 1) { ic = ir; ir = 1; }
        else ic = 1;
        if (!ig[ir - 1] || !ig[ir - 1][ic - 1]) throw new XErr("#REF!");
        return ig[ir - 1][ic - 1].v;
      }
      case "MATCH": {
        need(2);
        var mk = arg(0), ml = cellsOf(args[1], ctx, depth).map(function (c) { return c.v; });
        var mt = n > 2 ? num(arg(2)) : 1;
        var pos = -1;
        if (mt === 0) {
          for (var mi = 0; mi < ml.length; mi++) if (sameValue(ml[mi], mk)) { pos = mi; break; }
        } else if (mt > 0) {
          for (var mj = 0; mj < ml.length; mj++) { if (compareValues(ml[mj], mk) <= 0) pos = mj; else break; }
        } else {
          for (var mq = 0; mq < ml.length; mq++) { if (compareValues(ml[mq], mk) >= 0) pos = mq; else break; }
        }
        if (pos < 0) throw new XErr("#N/A");
        return pos + 1;
      }
      case "CHOOSE": {
        need(2);
        var ci = num(arg(0));
        if (ci < 1 || ci >= n) throw new XErr("#VALUE!");
        return arg(ci);
      }
      case "ROWS": need(1); return gridOf(args[0], ctx, depth).length;
      case "COLUMNS": need(1); return gridOf(args[0], ctx, depth)[0].length;
      case "ROW": need(1); if (args[0].ref) return rowOf(args[0].ref); if (args[0].range) return rowOf(args[0].range[0]); throw new XErr("#VALUE!");
      case "COLUMN": need(1); if (args[0].ref) return colOf(args[0].ref); if (args[0].range) return colOf(args[0].range[0]); throw new XErr("#VALUE!");
      case "CONCATENATE":
      case "CONCAT": return valuesOf(args, ctx, depth).map(txt).join("");
      case "TEXTJOIN": {
        need(3);
        var delim = txt(arg(0)), skipEmpty = truthy(arg(1));
        var parts = valuesOf(args.slice(2), ctx, depth);
        if (skipEmpty) parts = parts.filter(function (v) { return v !== null && txt(v) !== ""; });
        return parts.map(txt).join(delim);
      }
      case "LEFT": { var lt = txt(arg(0)), ln = num(optional(1, 1)); if (ln < 0) throw new XErr("#VALUE!"); return lt.slice(0, ln); }
      case "RIGHT": { var rt2 = txt(arg(0)), rn = num(optional(1, 1)); if (rn < 0) throw new XErr("#VALUE!"); return rn === 0 ? "" : rt2.slice(-rn); }
      case "MID": {
        need(3);
        var mt2 = txt(arg(0)), ms = num(arg(1)), mn2 = num(arg(2));
        if (ms < 1 || mn2 < 0) throw new XErr("#VALUE!");
        return mt2.substr(ms - 1, mn2);
      }
      case "LEN": need(1); return txt(arg(0)).length;
      case "TRIM": need(1); return txt(arg(0)).replace(/\s+/g, " ").trim();
      case "UPPER": need(1); return txt(arg(0)).toUpperCase();
      case "LOWER": need(1); return txt(arg(0)).toLowerCase();
      case "PROPER": need(1); return txt(arg(0)).toLowerCase().replace(/(^|[^a-z])([a-z])/g, function (m0, a, b) { return a + b.toUpperCase(); });
      case "FIND":
      case "SEARCH": {
        need(2);
        var fnd = txt(arg(0)), within = txt(arg(1)), start = num(optional(2, 1));
        if (name === "SEARCH") { fnd = fnd.toLowerCase(); within = within.toLowerCase(); }
        var at2 = within.indexOf(fnd, start - 1);
        if (at2 < 0) throw new XErr("#VALUE!");
        return at2 + 1;
      }
      case "SUBSTITUTE": {
        need(3);
        var st2 = txt(arg(0)), oldT = txt(arg(1)), newT = txt(arg(2));
        if (oldT === "") return st2;
        if (n < 4) return st2.split(oldT).join(newT);
        var which = num(arg(3)), seen = 0, from = 0;
        for (;;) {
          var hit = st2.indexOf(oldT, from);
          if (hit < 0) return st2;
          seen++;
          if (seen === which) return st2.slice(0, hit) + newT + st2.slice(hit + oldT.length);
          from = hit + oldT.length;
        }
      }
      case "REPLACE": {
        need(4);
        var rs = txt(arg(0)), rstart = num(arg(1)), rlen = num(arg(2)), rnew = txt(arg(3));
        if (rstart < 1 || rlen < 0) throw new XErr("#VALUE!");
        return rs.slice(0, rstart - 1) + rnew + rs.slice(rstart - 1 + rlen);
      }
      case "VALUE": need(1); return num(arg(0));
      case "INT": need(1); return Math.floor(num(arg(0)));
      case "MOD": {
        need(2);
        var md1 = num(arg(0)), md2 = num(arg(1));
        if (md2 === 0) throw new XErr("#DIV/0!");
        return md1 - md2 * Math.floor(md1 / md2);
      }
      case "ABS": need(1); return Math.abs(num(arg(0)));
      case "SQRT": { need(1); var sq = num(arg(0)); if (sq < 0) throw new XErr("#NUM!"); return Math.sqrt(sq); }
      case "POWER": need(2); return Math.pow(num(arg(0)), num(arg(1)));
      case "ROUND":
      case "ROUNDUP":
      case "ROUNDDOWN": {
        need(1);
        var rx = num(arg(0)), places = num(optional(1, 0)), f = Math.pow(10, places), sign = rx < 0 ? -1 : 1, ax = Math.abs(rx) * f;
        var rounded = name === "ROUND" ? Math.round(ax) : name === "ROUNDUP" ? Math.ceil(ax) : Math.floor(ax);
        return sign * rounded / f;
      }
      case "RAND": return Math.random();
      case "RANDBETWEEN": { need(2); var lo = num(arg(0)), hi = num(arg(1)); return Math.floor(lo + Math.random() * (hi - lo + 1)); }
      case "TODAY": return Math.floor(nowSerial());
      case "NOW": return nowSerial();
      case "DATE": need(3); return dateToSerial(num(arg(0)), num(arg(1)), num(arg(2)));
      case "YEAR": need(1); return serialToDate(arg(0)).getUTCFullYear();
      case "MONTH": need(1); return serialToDate(arg(0)).getUTCMonth() + 1;
      case "DAY": need(1); return serialToDate(arg(0)).getUTCDate();
      case "WEEKDAY": need(1); return serialToDate(arg(0)).getUTCDay() + 1;
      case "EDATE": {
        need(2);
        var ed = serialToDate(arg(0)), months = num(arg(1));
        var y = ed.getUTCFullYear(), mo = ed.getUTCMonth() + months, day = ed.getUTCDate();
        var lastDay = new Date(Date.UTC(y, mo + 1, 0)).getUTCDate();
        return dateToSerial(y, 1, 1) + (Date.UTC(y, mo, Math.min(day, lastDay)) - Date.UTC(y, 0, 1)) / DAY_MS;
      }
      case "PMT": {
        need(3);
        var rate = num(arg(0)), nper = num(arg(1)), pv = num(arg(2)), fv = num(optional(3, 0)), typ = num(optional(4, 0));
        if (rate === 0) return -(pv + fv) / nper;
        var fac = Math.pow(1 + rate, nper);
        return -(pv * fac + fv) * rate / ((1 + rate * typ) * (fac - 1));
      }
      case "NPV": {
        need(2);
        var nrate = num(arg(0)), flows = numbersOf(args.slice(1), ctx, depth);
        return flows.reduce(function (s, x, i) { return s + x / Math.pow(1 + nrate, i + 1); }, 0);
      }
      case "ISNUMBER": need(1); return isNumber(arg(0));
      case "ISTEXT": need(1); return typeof arg(0) === "string";
    }
    throw new XErr("#NAME?");
  }

  function evalText(formulaText, ctx, depth) {
    try {
      var tree = parse(tokenise(formulaText.slice(1)));
      var v = (tree.range !== undefined) ? (function () { throw new XErr("#VALUE!"); })() : scalar(tree, ctx, depth);
      return v === null ? 0 : v;
    } catch (e) {
      if (e instanceof XErr) return e.code;
      throw e;
    }
  }

  // home is the name of the sheet the formula is on.
  function evaluate(formula, lookup, home) {
    return evalText(String(formula), new Ctx(lookup || function () { return undefined; }, home), 0);
  }

  global.WhisperFormulas = { evaluate: evaluate, CATALOG: CATALOG };
})(window);
