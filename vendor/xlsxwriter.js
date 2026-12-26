// Writes a real Microsoft Excel (.xlsx) workbook with live formulas and cached values using WhisperZip.
(function (global) {
  "use strict";

  var HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  var COLS = ["A", "B", "C", "D", "E", "F"];

  function esc(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function write(sheetName, rawCells, evaluatedCells, zip) {
    var rowsXml = [];
    for (var r = 1; r <= 12; r++) {
      var cellsXml = [];
      for (var c = 0; c < COLS.length; c++) {
        var ref = COLS[c] + r;
        var raw = rawCells[ref];
        if (raw === undefined || raw === null || raw === "") continue;
        var sRaw = String(raw).trim();
        var ev = evaluatedCells ? evaluatedCells[ref] : raw;
        if (sRaw.startsWith("=")) {
          var fBody = esc(sRaw.slice(1));
          var vPart = (typeof ev === "number" && isFinite(ev)) ? ("<v>" + ev + "</v>") : "";
          cellsXml.push('<c r="' + ref + '"><f>' + fBody + "</f>" + vPart + "</c>");
        } else if (sRaw !== "" && isFinite(Number(sRaw))) {
          cellsXml.push('<c r="' + ref + '"><v>' + Number(sRaw) + "</v></c>");
        } else {
          cellsXml.push('<c r="' + ref + '" t="inlineStr"><is><t>' + esc(sRaw) + "</t></is></c>");
        }
      }
      if (cellsXml.length) {
        rowsXml.push('<row r="' + r + '">' + cellsXml.join("") + "</row>");
      }
    }

    var safeName = esc((sheetName || "Sheet1").replace(/[\\/?*\[\]:]/g, "").slice(0, 31) || "Sheet1");
    var sheetXml = HEAD +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      "<sheetData>" + rowsXml.join("") + "</sheetData></worksheet>";

    var wbXml = HEAD +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="' + safeName + '" sheetId="1" r:id="rId1"/></sheets></workbook>';

    var wbRels = HEAD +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      "</Relationships>";

    var rootRels = HEAD +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      "</Relationships>";

    var contentTypes = HEAD +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      "</Types>";

    var entries = new Map();
    entries.set("[Content_Types].xml", global.Buffer.from(contentTypes, "utf8"));
    entries.set("_rels/.rels", global.Buffer.from(rootRels, "utf8"));
    entries.set("xl/workbook.xml", global.Buffer.from(wbXml, "utf8"));
    entries.set("xl/_rels/workbook.xml.rels", global.Buffer.from(wbRels, "utf8"));
    entries.set("xl/worksheets/sheet1.xml", global.Buffer.from(sheetXml, "utf8"));
    return new Uint8Array(zip.writeZip(entries));
  }

  global.WhisperXlsx = { write: write };
})(window);
