// Writes a PowerPoint (.pptx) file from the Whisper slide show.
//
// Each slide keeps its layout, title, text lines, picture, background and text colour, font and size.
// The deck footer and logo appear on every slide. Transitions: fade and push (slide). Build-by-line
// animation is not written; the slides show all their text at once.
//
// Interface
//   WhisperPptx.write(slides, master, zip) -> Uint8Array
//     slides  [{ layout: "title"|"content"|"image", title, body, bg, fg, font, size, bold, img, trans }]
//             bg/fg are hex colours such as "#ffffff"; img is a data: URL; size is body text size in
//             the editor's units (3.2 is medium); trans is "", "fade" or "slide".
//     master  { footer: "", logo: "" (data: URL) }
//     zip     the zip module (mods["p2-qa-01"]) with writeZip(Map name -> Buffer)
(function (global) {
  "use strict";

  var EMU = 914400;
  var HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  var NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  var GRP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
  var REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

  function esc(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function hexColour(c, dflt) {
    var v = String(c || "").replace(/^#/, "").toUpperCase();
    return /^[0-9A-F]{6}$/.test(v) ? v : dflt;
  }
  function emu(inches) { return Math.round(inches * EMU); }
  function xfrm(x, y, w, h) {
    return '<a:xfrm><a:off x="' + emu(x) + '" y="' + emu(y) + '"/><a:ext cx="' + emu(w) + '" cy="' + emu(h) + '"/></a:xfrm>';
  }
  // One paragraph per line of text.
  function paragraphs(text, sz, colour, font, algn, bold) {
    return String(text).split("\n").map(function (line) {
      var run = line === "" ? "" :
        '<a:r><a:rPr lang="en-US" sz="' + sz + '"' + (bold ? ' b="1"' : '') + ' dirty="0">' +
        '<a:solidFill><a:srgbClr val="' + colour + '"/></a:solidFill><a:latin typeface="' + esc(font) + '"/></a:rPr>' +
        '<a:t>' + esc(line) + '</a:t></a:r>';
      return '<a:p><a:pPr algn="' + algn + '"/>' + run + '<a:endParaRPr lang="en-US" sz="' + sz + '" dirty="0"/></a:p>';
    }).join("");
  }
  function textBox(id, name, x, y, w, h, paras) {
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + name + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr>' + xfrm(x, y, w, h) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
      '<p:txBody><a:bodyPr wrap="square" anchor="t"><a:normAutofit/></a:bodyPr><a:lstStyle/>' + paras + '</p:txBody></p:sp>';
  }
  function picture(id, rid, name, x, y, w, h) {
    return '<p:pic><p:nvPicPr><p:cNvPr id="' + id + '" name="' + name + '"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr>' + xfrm(x, y, w, h) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  }
  function relsXml(list) {
    return HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      list.map(function (r) { return '<Relationship Id="' + r.id + '" Type="' + REL_BASE + r.type + '" Target="' + r.target + '"/>'; }).join("") +
      '</Relationships>';
  }

  // Positions come from s.boxes (percentages of the slide); they are converted to inches on the 13.333 x 7.5 in slide.
  function inches(b) { return { x: b.x * 13.333 / 100, y: b.y * 7.5 / 100, w: b.w * 13.333 / 100, h: b.h * 7.5 / 100 }; }
  function slideXml(s, rids, master) {
    var fg = hexColour(s.fg, "1D1D1F"), bg = hexColour(s.bg, "FFFFFF"), font = s.font || "Calibri";
    var sz = Math.round((s.size || 3.2) * 720); // editor units to hundredths of a point
    var box = s.boxes || {};
    var T = inches(box.title || { x: 6, y: 8, w: 88, h: 20 }), B = inches(box.body || { x: 6, y: 34, w: 88, h: 56 });
    var shapes = [], id = 2;
    if (s.layout === "title") {
      shapes.push(textBox(id++, "Title", T.x, T.y, T.w, T.h, paragraphs(s.title, 4800, fg, font, "ctr", true)));
      shapes.push(textBox(id++, "Subtitle", B.x, B.y, B.w, B.h, paragraphs(s.body, sz, fg, font, "ctr", !!s.bold)));
    } else {
      shapes.push(textBox(id++, "Title", T.x, T.y, T.w, T.h, paragraphs(s.title, 4400, fg, font, "l", true)));
      if (s.layout === "image" && rids.picture) {
        var P = inches(box.img || { x: 6, y: 30, w: 42, h: 62 });
        shapes.push(picture(id++, rids.picture, "Picture", P.x, P.y, P.w, P.h));
        shapes.push(textBox(id++, "Text", B.x, B.y, B.w, B.h, paragraphs(s.body, sz, fg, font, "l", !!s.bold)));
      } else {
        shapes.push(textBox(id++, "Text", B.x, B.y, B.w, B.h, paragraphs(s.body, sz, fg, font, "l", !!s.bold)));
      }
    }
    if (master.footer) shapes.push(textBox(id++, "Footer", 0.6, 6.95, 9, 0.4, paragraphs(master.footer, 1200, fg, font, "l", false)));
    if (rids.logo) shapes.push(picture(id++, rids.logo, "Logo", 11.9, 0.25, 1.1, 1.1));
    var trans = s.trans === "fade" ? '<p:transition spd="med"><p:fade/></p:transition>' :
      s.trans === "slide" ? '<p:transition spd="med"><p:push dir="l"/></p:transition>' : "";
    return HEAD + '<p:sld ' + NS + '><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + bg + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>' +
      '<p:spTree>' + GRP + shapes.join("") + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>' + trans + '</p:sld>';
  }
  var BLANK_LAYOUT = HEAD + '<p:sldLayout ' + NS + ' type="blank" preserve="1"><p:cSld name="Blank"><p:spTree>' + GRP +
    '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';
  var MASTER = HEAD + '<p:sldMaster ' + NS + '><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>' + GRP + '</p:spTree></p:cSld>' +
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
    '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle>' +
    '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="2400"/></a:lvl1pPr></p:bodyStyle>' +
    '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>';
  function lnStyle() { return '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'; }
  var THEME = HEAD + '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Whisper"><a:themeElements>' +
    '<a:clrScheme name="Whisper"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="1D1D1F"/></a:dk2><a:lt2><a:srgbClr val="F2F2F2"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="D5006D"/></a:accent1><a:accent2><a:srgbClr val="0E3B5C"/></a:accent2><a:accent3><a:srgbClr val="5FD3FF"/></a:accent3>' +
    '<a:accent4><a:srgbClr val="FFB36B"/></a:accent4><a:accent5><a:srgbClr val="3A1C3F"/></a:accent5><a:accent6><a:srgbClr val="7F7F7F"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
    '<a:fontScheme name="Whisper"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="Whisper"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
    '<a:lnStyleLst>' + lnStyle() + lnStyle() + lnStyle() + '</a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
    '</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';
  var ROOT_RELS = HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + REL_BASE + 'officeDocument" Target="ppt/presentation.xml"/></Relationships>';

  // Decodes a data: URL into bytes and returns its file extension.
  function decodeImage(dataUrl) {
    var m = /^data:image\/(png|jpeg|jpg|gif);base64,([A-Za-z0-9+\/=\s]*)$/.exec(String(dataUrl || ""));
    if (!m) return null;
    var bin = atob(m[2].replace(/\s+/g, ""));
    var bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return { ext: m[1] === "jpg" ? "jpeg" : m[1], bytes: bytes };
  }

  function write(slides, master, zip) {
    master = master || {};
    var entries = new Map();
    var mediaCount = 0;
    // Adds a picture to the package once and returns its file name inside ppt/media.
    function addMedia(dataUrl) {
      var img = decodeImage(dataUrl);
      if (!img) return null;
      mediaCount += 1;
      var file = "image" + mediaCount + "." + img.ext;
      entries.set("ppt/media/" + file, global.Buffer.from(img.bytes));
      return file;
    }
    if (!slides || !slides.length) throw new Error("the slide show has no slides");
    var logoFile = addMedia(master.logo);
    var overrides = [];
    var slideIds = [];
    var presRels = [{ id: "rId1", type: "slideMaster", target: "slideMasters/slideMaster1.xml" }];
    slides.forEach(function (s, i) {
      var n = i + 1;
      var rels = [{ id: "rId1", type: "slideLayout", target: "../slideLayouts/slideLayout1.xml" }];
      var rids = {}, next = 2;
      var picFile = s.layout === "image" ? addMedia(s.img) : null;
      if (picFile) { rids.picture = "rId" + next; rels.push({ id: rids.picture, type: "image", target: "../media/" + picFile }); next++; }
      if (logoFile) { rids.logo = "rId" + next; rels.push({ id: rids.logo, type: "image", target: "../media/" + logoFile }); next++; }
      entries.set("ppt/slides/slide" + n + ".xml", global.Buffer.from(slideXml(s, rids, master), "utf8"));
      entries.set("ppt/slides/_rels/slide" + n + ".xml.rels", global.Buffer.from(relsXml(rels), "utf8"));
      overrides.push('<Override PartName="/ppt/slides/slide' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>');
      presRels.push({ id: "rId" + (n + 1), type: "slide", target: "slides/slide" + n + ".xml" });
      slideIds.push('<p:sldId id="' + (255 + n) + '" r:id="rId' + (n + 1) + '"/>');
    });
    entries.set("ppt/slideLayouts/slideLayout1.xml", global.Buffer.from(BLANK_LAYOUT, "utf8"));
    entries.set("ppt/slideLayouts/_rels/slideLayout1.xml.rels", global.Buffer.from(relsXml([
      { id: "rId1", type: "slideMaster", target: "../slideMasters/slideMaster1.xml" }]), "utf8"));
    entries.set("ppt/slideMasters/slideMaster1.xml", global.Buffer.from(MASTER, "utf8"));
    entries.set("ppt/slideMasters/_rels/slideMaster1.xml.rels", global.Buffer.from(relsXml([
      { id: "rId1", type: "slideLayout", target: "../slideLayouts/slideLayout1.xml" },
      { id: "rId2", type: "theme", target: "../theme/theme1.xml" }]), "utf8"));
    entries.set("ppt/theme/theme1.xml", global.Buffer.from(THEME, "utf8"));
    entries.set("ppt/presentation.xml", global.Buffer.from(HEAD + '<p:presentation ' + NS + ' saveSubsetFonts="1">' +
      '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
      '<p:sldIdLst>' + slideIds.join("") + '</p:sldIdLst>' +
      '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>', "utf8"));
    entries.set("ppt/_rels/presentation.xml.rels", global.Buffer.from(relsXml(presRels), "utf8"));
    entries.set("_rels/.rels", global.Buffer.from(ROOT_RELS, "utf8"));
    var mediaTypes = '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/>';
    var ct = HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' + mediaTypes +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      overrides.join("") + '</Types>';
    entries.set("[Content_Types].xml", global.Buffer.from(ct, "utf8"));
    return new Uint8Array(zip.writeZip(entries));
  }

  global.WhisperPptx = { write: write };
})(window);
