// .docx reader and writer for the Whisper Office document editor, plus a PDF writer.
//
// Blocks (the body of a document, in order):
//   p    = { type:"p", align, indentLeft, indentRight, firstLine (inches), runs: [run] }
//   run  = { text, font, size (pt), color ("#RRGGBB"), fill ("#RRGGBB"), bold, italic, underline }
//   tbl  = { type:"tbl", tblPr, grid, rows: [ { trPr, cells: [ { tcPr, blocks: [...] } ] } ] }
//   img  = { type:"img", rid, bytes (Uint8Array), ext, cx, cy (EMU), align }
//   raw  = { type:"raw", xml }   anything else, written back exactly as read
//
// Reading resolves run formatting the way Word does: document defaults, then the paragraph
// style and the styles it is based on, then the run's own properties. Theme fonts resolve
// through word/theme/theme1.xml.
//
// Saving regenerates word/document.xml from the blocks, keeps every other package part
// (media, headers, numbering, settings, styles) and the body's section properties (sectPr).
// Paragraph-level Word styles and spacing are not kept on paragraphs the editor rewrote.
(function (global) {
  "use strict";

  var TWIPS_PER_INCH = 1440;
  var EMU_PER_INCH = 914400;
  var PX_PER_INCH = 96;

  function xmlEsc(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function xmlUnesc(s) {
    return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
  }
  function attr(xml, name) {
    var m = new RegExp("\\b" + name + '="([^"]*)"').exec(xml);
    return m ? m[1] : undefined;
  }
  function onOff(xml, tag) {
    var m = new RegExp("<w:" + tag + "(\\s[^>]*)?\\/>").exec(xml);
    if (!m) return undefined;
    var v = attr(m[0], "w:val");
    return !(v === "0" || v === "false");
  }
  function clean(o) {
    var out = {};
    Object.keys(o).forEach(function (k) { if (o[k] !== undefined && o[k] !== null && o[k] !== "") out[k] = o[k]; });
    return out;
  }
  function merge(base, over) { return Object.assign({}, base, clean(over)); }
  function inner(xml) { return xml.replace(/^<[^>]*>/, "").replace(/<\/[^>]+>$/, ""); }

  var HIGHLIGHT = {
    yellow: "#FFFF00", green: "#00FF00", cyan: "#00FFFF", magenta: "#FF00FF", blue: "#0000FF", red: "#FF0000",
    darkBlue: "#000080", darkCyan: "#008080", darkGreen: "#008000", darkMagenta: "#800080", darkRed: "#800000",
    darkYellow: "#808000", darkGray: "#808080", lightGray: "#C0C0C0", black: "#000000", white: "#FFFFFF"
  };
  var MIME = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", emf: "image/x-emf", wmf: "image/x-wmf" };

  // ---------------------------------------------------------------- reading

  function parseRPr(xml, theme) {
    if (!xml) return {};
    var p = {};
    var fonts = /<w:rFonts(\s[^>]*)?\/>/.exec(xml);
    if (fonts) {
      var name = attr(fonts[0], "w:ascii") || attr(fonts[0], "w:hAnsi");
      var themed = attr(fonts[0], "w:asciiTheme") || attr(fonts[0], "w:hAnsiTheme");
      if (!name && themed) name = theme[/major/i.test(themed) ? "major" : "minor"];
      if (name) p.font = name;
    }
    var b = onOff(xml, "b"); if (b !== undefined) p.bold = b;
    var i = onOff(xml, "i"); if (i !== undefined) p.italic = i;
    var u = /<w:u\s[^>]*w:val="(\w+)"/.exec(xml);
    if (u) p.underline = u[1] !== "none";
    var sz = /<w:sz\s[^>]*w:val="(\d+)"/.exec(xml);
    if (sz) p.size = Number(sz[1]) / 2;
    var color = /<w:color\s[^>]*w:val="([0-9A-Fa-f]{6})"/.exec(xml);
    if (color) p.color = "#" + color[1].toUpperCase();
    var hl = /<w:highlight\s[^>]*w:val="(\w+)"/.exec(xml);
    if (hl && HIGHLIGHT[hl[1]]) p.fill = HIGHLIGHT[hl[1]];
    var shd = /<w:shd\s[^>]*w:fill="([0-9A-Fa-f]{6})"/.exec(xml);
    if (shd) p.fill = "#" + shd[1].toUpperCase();
    return p;
  }

  function readTheme(entries) {
    var out = { major: undefined, minor: undefined };
    var t = entries.get("word/theme/theme1.xml");
    if (!t) return out;
    var xml = t.toString("utf8");
    var maj = /<a:majorFont>[\s\S]*?<a:latin typeface="([^"]*)"/.exec(xml);
    var min = /<a:minorFont>[\s\S]*?<a:latin typeface="([^"]*)"/.exec(xml);
    if (maj) out.major = maj[1];
    if (min) out.minor = min[1];
    return out;
  }

  function readStyles(entries, theme) {
    var s = entries.get("word/styles.xml");
    var result = { defaults: {}, styles: {}, defaultPara: null };
    if (!s) return result;
    var xml = s.toString("utf8");
    var dd = /<w:docDefaults>[\s\S]*?<w:rPrDefault>\s*<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(xml);
    if (dd) result.defaults = parseRPr(dd[1], theme);
    var re = /<w:style(\s[^>]*)?>([\s\S]*?)<\/w:style>/g;
    var m;
    while ((m = re.exec(xml))) {
      var id = attr(m[1] || "", "w:styleId");
      if (!id) continue;
      var basedOn = /<w:basedOn w:val="([^"]+)"/.exec(m[2]);
      var rpr = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(m[2]);
      result.styles[id] = { basedOn: basedOn ? basedOn[1] : null, rpr: parseRPr(rpr ? rpr[1] : "", theme) };
      if (/w:type="paragraph"/.test(m[1] || "") && /w:default="1"/.test(m[1] || "")) result.defaultPara = id;
    }
    return result;
  }
  function resolveStyle(styles, id, depth) {
    depth = depth || 0;
    var st = styles.styles[id];
    if (!st || depth > 8) return {};
    return merge(st.basedOn ? resolveStyle(styles, st.basedOn, depth + 1) : {}, st.rpr);
  }

  function parseRuns(pXml, base, theme) {
    var runs = [];
    var rRe = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g;
    var m;
    while ((m = rRe.exec(pXml))) {
      var rXml = m[1];
      var rPrM = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(rXml);
      var props = merge(base, parseRPr(rPrM ? rPrM[1] : "", theme));
      var text = "";
      var tRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>|<w:br(?:\s[^>]*)?\/>/g;
      var t;
      while ((t = tRe.exec(rXml))) {
        if (t[0] === "<w:tab/>") text += "\t";
        else if (t[0].indexOf("<w:br") === 0) text += "\n";
        else text += xmlUnesc(t[1]);
      }
      if (text === "") continue;
      var run = { text: text };
      ["font", "size", "color", "fill", "bold", "italic", "underline"].forEach(function (k) {
        if (props[k] !== undefined) run[k] = props[k];
      });
      runs.push(run);
    }
    return runs;
  }

  // Splits an XML fragment into its direct child elements, in order. Handles nesting.
  function topBlocks(xml) {
    var re = /<(\/?)([\w:.-]+)((?:\s[^>]*?)?)(\/?)>/g;
    var out = [], depth = 0, start = 0, name = null, m;
    while ((m = re.exec(xml))) {
      var closing = m[1] === "/", self = m[4] === "/";
      if (!closing) {
        if (depth === 0) { start = m.index; name = m[2]; }
        if (self) { if (depth === 0) out.push({ name: name, xml: m[0] }); }
        else depth++;
      } else {
        depth--;
        if (depth === 0) out.push({ name: name, xml: xml.slice(start, re.lastIndex) });
      }
    }
    return out;
  }

  // Reads a list of child elements into blocks. Property elements (tblPr, trPr, tcPr, sectPr)
  // and table rows and cells are returned in sp so the caller can use them.
  function readBlocks(xml, ctx) {
    var blocks = [], sp = { rows: [], cells: [] };
    topBlocks(xml).forEach(function (c) {
      if (c.name === "w:p") readPara(c.xml, ctx).forEach(function (b) { blocks.push(b); });
      else if (c.name === "w:tbl") blocks.push(readTable(c.xml, ctx));
      else if (c.name === "w:tr") sp.rows.push(c.xml);
      else if (c.name === "w:tc") sp.cells.push(c.xml);
      else if (c.name === "w:tblPr" || c.name === "w:tblGrid" || c.name === "w:trPr" || c.name === "w:tcPr" || c.name === "w:sectPr") {
        if (!sp[c.name]) sp[c.name] = c.xml;
      } else blocks.push({ type: "raw", xml: c.xml });
    });
    return { blocks: blocks, sp: sp };
  }

  function readPara(pXml, ctx) {
    var pStyle = /<w:pStyle w:val="([^"]+)"/.exec(pXml);
    var base = merge(ctx.styles.defaults, resolveStyle(ctx.styles, pStyle ? pStyle[1] : ctx.styles.defaultPara));
    var ind = /<w:ind\s([^>]*)\/>/.exec(pXml);
    var inch = function (name) {
      if (!ind) return 0;
      var a = new RegExp(name + '="(-?\\d+)"').exec(ind[1]);
      return a ? Math.round((Number(a[1]) / TWIPS_PER_INCH) * 1000) / 1000 : 0;
    };
    var jc = /<w:jc w:val="(\w+)"\/>/.exec(pXml);
    var align = jc ? jc[1] : "left";
    var out = [];
    var dRe = /<w:drawing>[\s\S]*?<\/w:drawing>/g;
    var d;
    while ((d = dRe.exec(pXml))) {
      var rid = /r:embed="([^"]+)"/.exec(d[0]);
      var ext = /<wp:extent\s+cx="(\d+)"\s+cy="(\d+)"/.exec(d[0]);
      if (!rid) { out.push({ type: "raw", xml: d[0] }); continue; }
      var img = { type: "img", rid: rid[1], align: align, cx: ext ? Number(ext[1]) : EMU_PER_INCH, cy: ext ? Number(ext[2]) : EMU_PER_INCH, bytes: null, ext: "png" };
      var target = ctx.rels[rid[1]];
      if (target) {
        var full = target.charAt(0) === "/" ? target.slice(1) : "word/" + target;
        var buf = ctx.entries.get(full);
        if (buf) img.bytes = new Uint8Array(buf);
        img.ext = (target.split(".").pop() || "png").toLowerCase();
      }
      out.push(img);
    }
    var runs = parseRuns(pXml, base, ctx.theme);
    if (out.length === 0 || runs.length) {
      out.push({
        type: "p", align: align,
        indentLeft: inch("w:left"), indentRight: inch("w:right"), firstLine: inch("w:firstLine"),
        runs: runs
      });
    }
    return out;
  }

  function readTable(tblXml, ctx) {
    var r = readBlocks(inner(tblXml.replace(/^<w:tbl(?:\s[^>]*)?>/, "<w:tbl>")), ctx);
    var rows = r.sp.rows.map(function (trXml) {
      var row = readBlocks(inner(trXml), ctx);
      return {
        trPr: row.sp["w:trPr"],
        cells: row.sp.cells.map(function (tcXml) {
          var cell = readBlocks(inner(tcXml), ctx);
          return { tcPr: cell.sp["w:tcPr"], blocks: cell.blocks };
        })
      };
    });
    return { type: "tbl", tblPr: r.sp["w:tblPr"], grid: r.sp["w:tblGrid"], rows: rows };
  }

  function readRels(entries) {
    var map = {};
    var r = entries.get("word/_rels/document.xml.rels");
    if (!r) return map;
    var re = /<Relationship\b[^>]*>/g, m;
    var xml = r.toString("utf8");
    while ((m = re.exec(xml))) {
      var id = attr(m[0], "Id"), target = attr(m[0], "Target");
      if (id && target) map[id] = target;
    }
    return map;
  }

  function read(bytes, zip) {
    var entries = zip.readZip(global.Buffer.from(bytes));
    var doc = entries.get("word/document.xml");
    if (!doc) throw new Error("This is not a Word document (word/document.xml is missing).");
    var theme = readTheme(entries);
    var ctx = { theme: theme, styles: readStyles(entries, theme), rels: readRels(entries), entries: entries };
    var xml = doc.toString("utf8");
    var bodyM = /<w:body>([\s\S]*)<\/w:body>/.exec(xml);
    if (!bodyM) throw new Error("This Word document has no body.");
    var body = readBlocks(bodyM[1], ctx);
    var parts = new Map();
    entries.forEach(function (buf, name) { if (name !== "word/document.xml") parts.set(name, buf); });
    return { blocks: body.blocks, parts: parts, sectPr: body.sp["w:sectPr"] || null };
  }

  // ---------------------------------------------------------------- writing

  var DEFAULT_TBLPR = '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' +
    ["top", "left", "bottom", "right", "insideH", "insideV"].map(function (s) {
      return '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>';
    }).join("") + "</w:tblBorders></w:tblPr>";
  var DEFAULT_SECTPR = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

  function runXml(r) {
    var rPr = "";
    if (r.font) rPr += '<w:rFonts w:ascii="' + xmlEsc(r.font) + '" w:hAnsi="' + xmlEsc(r.font) + '" w:cs="' + xmlEsc(r.font) + '"/>';
    if (r.bold) rPr += "<w:b/>";
    if (r.italic) rPr += "<w:i/>";
    if (r.color) rPr += '<w:color w:val="' + r.color.replace("#", "") + '"/>';
    if (r.size) rPr += '<w:sz w:val="' + Math.round(r.size * 2) + '"/>';
    if (r.underline) rPr += '<w:u w:val="single"/>';
    if (r.fill) rPr += '<w:shd w:val="clear" w:color="auto" w:fill="' + r.fill.replace("#", "") + '"/>';
    var parts = String(r.text).split("\n");
    var body = parts.map(function (seg, idx) {
      var segs = seg.split("\t").map(function (t, j) {
        return (j ? "<w:tab/>" : "") + '<w:t xml:space="preserve">' + xmlEsc(t) + "</w:t>";
      }).join("");
      return segs + (idx < parts.length - 1 ? "<w:br/>" : "");
    }).join("");
    return "<w:r>" + (rPr ? "<w:rPr>" + rPr + "</w:rPr>" : "") + body + "</w:r>";
  }

  function paragraphXml(p) {
    var pPr = "";
    var ind = "";
    if (p.indentLeft) ind += ' w:left="' + Math.round(p.indentLeft * TWIPS_PER_INCH) + '"';
    if (p.indentRight) ind += ' w:right="' + Math.round(p.indentRight * TWIPS_PER_INCH) + '"';
    if (p.firstLine) ind += ' w:firstLine="' + Math.round(p.firstLine * TWIPS_PER_INCH) + '"';
    if (ind) pPr += "<w:ind" + ind + "/>";
    var jc = { left: "left", center: "center", right: "right", both: "both" }[p.align] || "left";
    if (jc !== "left") pPr += '<w:jc w:val="' + jc + '"/>';
    var runs = p.runs && p.runs.length ? p.runs : [{ text: p.text || "" }];
    return "<w:p>" + (pPr ? "<w:pPr>" + pPr + "</w:pPr>" : "") + runs.map(runXml).join("") + "</w:p>";
  }

  function drawingXml(rid, cx, cy, n) {
    return '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:docPr id="' + n + '" name="Picture ' + n + '"/><wp:cNvGraphicFramePr/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="' + n + '" name="Picture ' + n + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
      "</a:graphicData></a:graphic></wp:inline></w:drawing>";
  }

  function writeBlocks(blocks, ctx) {
    return (blocks || []).map(function (b) {
      if (b.type === "raw") return b.xml;
      if (b.type === "tbl") {
        var cols = b.rows.length && b.rows[0].cells.length ? b.rows[0].cells.length : 1;
        var grid = b.grid || ("<w:tblGrid>" + new Array(cols + 1).join("").split("").map(function () { return '<w:gridCol w:w="' + Math.round(9360 / cols) + '"/>'; }).join("") + "</w:tblGrid>");
        return "<w:tbl>" + (b.tblPr || DEFAULT_TBLPR) + grid + b.rows.map(function (row) {
          return "<w:tr>" + (row.trPr || "") + row.cells.map(function (c) {
            return "<w:tc>" + (c.tcPr || "") + (writeBlocks(c.blocks, ctx) || "<w:p/>") + "</w:tc>";
          }).join("") + "</w:tr>";
        }).join("") + "</w:tbl>";
      }
      if (b.type === "img") {
        var rid = b.rid;
        if (!rid || !b.bytes) {
          if (!b.bytes) return "";
          var n = ++ctx.n;
          rid = "rIdWo" + n;
          var ext = (b.ext || "png").toLowerCase();
          ctx.media.set("word/media/wo" + n + "." + ext, b.bytes);
          ctx.rels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/wo' + n + "." + ext + '"/>');
          ctx.exts[ext] = MIME[ext] || "application/octet-stream";
        }
        var jc = { left: "left", center: "center", right: "right", both: "both" }[b.align] || "left";
        var pPr = jc !== "left" ? '<w:pPr><w:jc w:val="' + jc + '"/></w:pPr>' : "";
        ctx.docId = (ctx.docId || 0) + 1;
        return "<w:p>" + pPr + "<w:r>" + drawingXml(rid, Math.round(b.cx), Math.round(b.cy), 100 + ctx.docId) + "</w:r></w:p>";
      }
      return paragraphXml(b);
    }).join("");
  }

  var CONTENT_TYPES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    "</Types>";
  var RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    "</Relationships>";

  // Writes a .docx. parts and sectPr come from read(); pass nothing for a new document.
  function write(blocks, zip, parts, sectPr) {
    var entries = new Map();
    if (parts) parts.forEach(function (buf, name) { entries.set(name, buf); });
    var ctx = { n: 0, media: new Map(), rels: [], exts: {} };
    var bodyXml = writeBlocks(blocks, ctx);
    var docXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
      (bodyXml || "<w:p/>") + (sectPr || DEFAULT_SECTPR) + "</w:body></w:document>";
    if (!entries.has("_rels/.rels")) entries.set("_rels/.rels", global.Buffer.from(RELS, "utf8"));
    if (ctx.rels.length) {
      var relsName = "word/_rels/document.xml.rels";
      var relsXml = entries.has(relsName) ? entries.get(relsName).toString("utf8") :
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
      relsXml = relsXml.replace("</Relationships>", ctx.rels.join("") + "</Relationships>");
      entries.set(relsName, global.Buffer.from(relsXml, "utf8"));
    }
    ctx.media.forEach(function (bytes, name) { entries.set(name, global.Buffer.from(bytes)); });
    var ct = entries.has("[Content_Types].xml") ? entries.get("[Content_Types].xml").toString("utf8") : CONTENT_TYPES;
    Object.keys(ctx.exts).forEach(function (ext) {
      if (ct.indexOf('Extension="' + ext + '"') < 0) {
        ct = ct.replace("</Types>", '<Default Extension="' + ext + '" ContentType="' + ctx.exts[ext] + '"/></Types>');
      }
    });
    entries.set("[Content_Types].xml", global.Buffer.from(ct, "utf8"));
    entries.set("word/document.xml", global.Buffer.from(docXml, "utf8"));
    return new Uint8Array(zip.writeZip(entries));
  }

  // ---------------------------------------------------------------- PDF (text layout)
  // A plain PDF writer. Helvetica, A4 is not used: US Letter. Text only: images show as [image],
  // table rows are joined with " | ". Output is byte-exact: every xref offset is computed from the bytes written.

  function pdfText(s) {
    var out = "";
    for (var i = 0; i < s.length; i++) {
      var c = s.charCodeAt(i);
      if (c === 92 || c === 40 || c === 41) out += "\\" + s.charAt(i);
      else if (c >= 32 && c < 127) out += s.charAt(i);
      else if (c >= 160 && c < 256) out += String.fromCharCode(c);
      else out += "?";
    }
    return out;
  }

  function flatten(blocks, out) {
    (blocks || []).forEach(function (b) {
      if (b.type === "tbl") {
        b.rows.forEach(function (row) {
          var cells = row.cells.map(function (c) {
            return flatten(c.blocks, []).map(function (l) { return l.text; }).join(" / ");
          });
          out.push({ text: cells.join("  |  "), size: 11, align: "left", indentLeft: 0, indentRight: 0, firstLine: 0 });
        });
      } else if (b.type === "break") {
        out.push({ brk: true });
      } else if (b.type === "img") {
        out.push({ text: "[image]", size: 11, align: b.align || "left", indentLeft: 0, indentRight: 0, firstLine: 0 });
      } else if (b.type === "p" || !b.type) {
        var runs = b.runs && b.runs.length ? b.runs : [{ text: b.text || "" }];
        var size = runs[0].size || 11;
        out.push({
          text: runs.map(function (r) { return r.text; }).join(""), size: size,
          align: b.align || "left", indentLeft: b.indentLeft || 0, indentRight: b.indentRight || 0, firstLine: b.firstLine || 0
        });
      }
    });
    return out;
  }

  function toPdf(blocks) {
    var lines = flatten(blocks, []);
    var PAGE_W = 612, PAGE_H = 792, M = 72;
    var pages = [];
    var cur = [];
    var y = PAGE_H - M;
    function newPage() { pages.push(cur); cur = []; y = PAGE_H - M; }
    lines.forEach(function (ln) {
      if (ln.brk) { newPage(); return; }
      var size = ln.size, lead = size * 1.35;
      var width = PAGE_W - 2 * M - ln.indentLeft * 72 - ln.indentRight * 72;
      var perChar = size * 0.5;
      var maxChars = Math.max(10, Math.floor(width / perChar));
      var words = ln.text.split(/(\s+)/);
      var rows = [], row = "";
      words.forEach(function (w) {
        if ((row + w).length > maxChars && row.trim()) { rows.push(row); row = w.replace(/^\s+/, ""); }
        else row += w;
      });
      rows.push(row);
      rows.forEach(function (text, idx) {
        if (y - lead < M) newPage();
        var x = M + ln.indentLeft * 72 + (idx === 0 ? ln.firstLine * 72 : 0);
        var lineW = text.length * perChar;
        var avail = width - (idx === 0 ? ln.firstLine * 72 : 0);
        if (ln.align === "center") x += Math.max(0, (avail - lineW) / 2);
        if (ln.align === "right") x += Math.max(0, avail - lineW);
        cur.push("BT /F1 " + size + " Tf 1 0 0 1 " + x.toFixed(2) + " " + y.toFixed(2) + " Tm (" + pdfText(text) + ") Tj ET");
        y -= lead;
      });
      y -= 0;
    });
    pages.push(cur);

    // Object numbers: 1 catalog, 2 pages, 3 font, then a page object and its content stream per page.
    var n = pages.length;
    var objs = [];
    objs[1] = "<< /Type /Catalog /Pages 2 0 R >>";
    var kids = [];
    for (var k = 0; k < n; k++) kids.push((4 + 2 * k) + " 0 R");
    objs[2] = "<< /Type /Pages /Kids [" + kids.join(" ") + "] /Count " + n + " >>";
    objs[3] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
    for (var p = 0; p < n; p++) {
      var content = pages[p].join("\n");
      objs[4 + 2 * p] = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + PAGE_W + " " + PAGE_H + "] /Resources << /Font << /F1 3 0 R >> >> /Contents " + (5 + 2 * p) + " 0 R >>";
      objs[5 + 2 * p] = "<< /Length " + content.length + " >>\nstream\n" + content + "\nendstream";
    }
    var total = objs.length - 1;
    var s = "%PDF-1.4\n%âãÏÓ\n";
    var offsets = [];
    for (var i = 1; i <= total; i++) {
      offsets[i] = s.length;
      s += i + " 0 obj\n" + objs[i] + "\nendobj\n";
    }
    var xref = s.length;
    s += "xref\n0 " + (total + 1) + "\n0000000000 65535 f \n";
    for (var j = 1; j <= total; j++) s += String(offsets[j]).padStart(10, "0") + " 00000 n \n";
    s += "trailer\n<< /Size " + (total + 1) + " /Root 1 0 R >>\nstartxref\n" + xref + "\n%%EOF\n";
    var bytes = new Uint8Array(s.length);
    for (var q = 0; q < s.length; q++) bytes[q] = s.charCodeAt(q) & 255;
    return bytes;
  }

  global.WhisperDocx = {
    read: read,
    write: write,
    toPdf: toPdf,
    PX_PER_INCH: PX_PER_INCH,
    HIGHLIGHT: HIGHLIGHT,
    EMU_PER_INCH: EMU_PER_INCH
  };
})(window);
