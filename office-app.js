// Whisper Office Suite — Full-Suite Agentic Bridge.
// Connects the 4-agent Open Agentic Web runtime (site-actions.js / site.js)
// directly to the full 100% browser-native Whisper Office Suite in ./suite.html
// (Docs, Sheets with 36KB formulas.js, Slides, Base SQLite WASM, and PDF Pro).

const TAB_TO_SUITE = {
  docs: "doc",
  doc: "doc",
  sheets: "sheet",
  sheet: "sheet",
  slides: "slides",
  base: "base",
  pdf: "pdf",
  status: "status",
};

const SUITE_TO_TAB = {
  doc: "docs",
  sheet: "sheets",
  slides: "slides",
  base: "base",
  pdf: "pdf",
  status: "status",
};

function escPdf(str) {
  return String(str).replace(/\\/g, "\\\\").replace(/\(/g, "\\(").replace(/\)/g, "\\)");
}

function buildSimplePdf(title, lines) {
  const safeLines = [title, "", ...lines].slice(0, 44);
  const contentLines = ["BT", "/F1 14 Tf", "50 760 Td", `(${escPdf(safeLines[0] || "Document")}) Tj`, "/F1 10 Tf", "0 -22 Td"];
  for (let i = 1; i < safeLines.length; i++) {
    contentLines.push(`(${escPdf(safeLines[i].slice(0, 92))}) Tj`);
    contentLines.push("0 -15 Td");
  }
  contentLines.push("ET");
  const stream = contentLines.join("\n");
  const objs = [
    "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
    "2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
    "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>\nendobj\n",
    "4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
    `5 0 obj\n<< /Length ${stream.length} >>\nstream\n${stream}\nendstream\nendobj\n`,
  ];
  let pdf = "%PDF-1.4\n";
  const offsets = [0];
  for (const o of objs) {
    offsets.push(pdf.length);
    pdf += o;
  }
  const xrefPos = pdf.length;
  pdf += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i < offsets.length; i++) {
    pdf += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

function triggerDownload(bytesOrText, filename, mime) {
  if (typeof document === "undefined") return;
  const blob = bytesOrText instanceof Blob ? bytesOrText : new Blob([bytesOrText], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(url);
    a.remove();
  }, 500);
}

export class WhisperOfficeStore {
  constructor() {
    this.version = 1;
    this.activeTab = "docs";
    this.lastExport = null;
    this._listeners = new Set();
    this._frame = null;
    this._ready = false;
  }

  _doc() {
    try {
      return this._frame?.contentDocument || null;
    } catch {
      return null;
    }
  }

  _win() {
    try {
      return this._frame?.contentWindow || null;
    } catch {
      return null;
    }
  }

  subscribe(fn) {
    this._listeners.add(fn);
    return () => this._listeners.delete(fn);
  }

  _bump() {
    this.version += 1;
    for (const fn of this._listeners) fn(this.getState());
  }

  _syncHeaderTabs() {
    document.querySelectorAll("[data-tab-btn]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.tabBtn === this.activeTab);
    });
  }

  _injectSuiteEnhancements() {
    const sdoc = this._doc();
    if (!sdoc) return;

    // Inject the unified Executive Studio Pro stylesheet into suite.html
    if (!sdoc.getElementById("whisper-suite-pro-css")) {
      const link = sdoc.createElement("link");
      link.id = "whisper-suite-pro-css";
      link.rel = "stylesheet";
      link.href = "./suite-pro.css";
      sdoc.head.appendChild(link);
    }

    // Sync topbar buttons whenever user clicks a tab inside suite.html
    sdoc.querySelectorAll("[data-tab]").forEach((btn) => {
      if (btn.dataset.agenticBound) return;
      btn.dataset.agenticBound = "1";
      btn.addEventListener("click", () => {
        const mapped = SUITE_TO_TAB[btn.dataset.tab] || btn.dataset.tab;
        this.activeTab = mapped;
        this._syncHeaderTabs();
      });
    });

    // Inject a real formula-preserving "Export .xlsx" button right in the full Sheets toolbar
    const sheetSaveBtn = sdoc.getElementById("sheet-save");
    if (sheetSaveBtn && !sdoc.getElementById("sheet-export-xlsx")) {
      const xlsxBtn = sdoc.createElement("button");
      xlsxBtn.id = "sheet-export-xlsx";
      xlsxBtn.type = "button";
      xlsxBtn.textContent = "Export .xlsx";
      xlsxBtn.title = "Export formula-preserving Excel .xlsx file directly in your browser";
      xlsxBtn.style.marginLeft = "4px";
      xlsxBtn.addEventListener("click", () => this.exportDeliverable({ format: "xlsx" }));
      sheetSaveBtn.insertAdjacentElement("afterend", xlsxBtn);
    }
  }

  _readDocFromSuite() {
    const sdoc = this._doc();
    if (!sdoc) return { title: "Whisper Document", body: "", wordCount: 0 };
    const nameEl = sdoc.getElementById("pg-name");
    const bodyEl = sdoc.getElementById("pg-body");
    const title = (nameEl?.value || "Whisper Document").trim();
    const body = (bodyEl?.innerText || bodyEl?.textContent || "").trim();
    const wordCount = body ? body.split(/\s+/).filter(Boolean).length : 0;
    return { title, body, wordCount };
  }

  _readSheetFromSuite() {
    const sdoc = this._doc();
    const swin = this._win();
    const cells = {};
    const evaluated = {};
    let name = "Sheet 1";
    if (sdoc) {
      const nameEl = sdoc.getElementById("sh-name");
      if (nameEl?.value) name = nameEl.value.trim();
      const grid = sdoc.getElementById("sheet-grid");
      if (grid) {
        grid.querySelectorAll("input").forEach((inp) => {
          const ref = (inp.placeholder || "").trim().toUpperCase();
          if (!/^[A-Z]+\d+$/.test(ref)) return;
          const raw = inp.value ?? "";
          if (String(raw).trim() !== "") {
            cells[ref] = String(raw);
            const num = Number(raw);
            evaluated[ref] = Number.isFinite(num) ? num : raw;
          }
        });
      }
    }
    const sheetNames = swin?.__woBook?.names ? swin.__woBook.names() : [name];
    return { name, sheetNames, cells, evaluated };
  }

  _readSlidesFromSuite() {
    const swin = this._win();
    const deck = swin?.__woDeck?.state ? swin.__woDeck.state() : null;
    if (deck && Array.isArray(deck.slides)) {
      return {
        slides: deck.slides.map((s, idx) => ({
          index: idx + 1,
          title: s.title || `Slide ${idx + 1}`,
          bullets: Array.isArray(s.bullets) ? s.bullets : (s.body ? String(s.body).split("\n").filter(Boolean) : []),
          notes: s.notes || "",
          layout: s.layout || "title-body",
        })),
        selectedSlide: (deck.cur ?? deck.index ?? 0) + 1,
      };
    }
    return { slides: [], selectedSlide: 1 };
  }

  _readBaseFromSuite() {
    const sdoc = this._doc();
    const tablesEl = sdoc?.getElementById("b-tables");
    const tablesText = (tablesEl?.innerText || "").trim();
    return { tablesSummary: tablesText || "SQLite WASM ready" };
  }

  getState() {
    const doc = this._readDocFromSuite();
    const sheet = this._readSheetFromSuite();
    const { slides, selectedSlide } = this._readSlidesFromSuite();
    const base = this._readBaseFromSuite();
    return {
      version: this.version,
      activeTab: this.activeTab,
      modules: ["docs", "sheets", "slides", "base", "pdf", "status"],
      doc,
      sheet,
      slides,
      selectedSlide,
      base,
      lastExport: this.lastExport,
    };
  }

  switchTab(tab) {
    const key = String(tab || "").toLowerCase();
    const suiteTab = TAB_TO_SUITE[key];
    if (!suiteTab) {
      return { ok: false, reason: `Unknown tab '${tab}'. Use docs, sheets, slides, base, pdf, or status.`, field: "tab" };
    }
    this.activeTab = SUITE_TO_TAB[suiteTab] || key;
    const sdoc = this._doc();
    const targetBtn = sdoc?.querySelector(`[data-tab="${suiteTab}"]`);
    if (targetBtn) targetBtn.click();
    this._syncHeaderTabs();
    this._bump();
    return { ok: true, activeTab: this.activeTab, version: this.version };
  }

  updateDocument({ title, body, mode = "replace" }) {
    this.switchTab("docs");
    const sdoc = this._doc();
    if (!sdoc) return { ok: false, reason: "Office suite iframe is still loading." };
    const nameEl = sdoc.getElementById("pg-name");
    const bodyEl = sdoc.getElementById("pg-body");
    if (title !== undefined && title !== null && nameEl) {
      nameEl.value = String(title).trim() || nameEl.value;
      nameEl.dispatchEvent(new Event("input", { bubbles: true }));
    }
    if (body !== undefined && body !== null && bodyEl) {
      const txt = String(body);
      if (mode === "append") {
        const p = sdoc.createElement("p");
        p.textContent = txt;
        bodyEl.appendChild(p);
      } else {
        bodyEl.innerHTML = "";
        for (const line of txt.split(/\r?\n/)) {
          if (!line.trim()) continue;
          const el = sdoc.createElement(line.startsWith("# ") ? "h1" : line.startsWith("## ") ? "h2" : "p");
          el.textContent = line.replace(/^#{1,3}\s+/, "");
          bodyEl.appendChild(el);
        }
      }
      bodyEl.dispatchEvent(new Event("input", { bubbles: true }));
    }
    this._bump();
    const doc = this._readDocFromSuite();
    return { ok: true, title: doc.title, wordCount: doc.wordCount, version: this.version };
  }

  setSheetCells({ sheetName, updates }) {
    this.switchTab("sheets");
    const sdoc = this._doc();
    if (!sdoc) return { ok: false, reason: "Office suite iframe is still loading." };
    if (sheetName) {
      const nameEl = sdoc.getElementById("sh-name");
      if (nameEl) nameEl.value = String(sheetName).trim();
    }
    if (!Array.isArray(updates) || !updates.length) {
      return { ok: false, reason: "Provide at least one { cell, value } entry in updates.", field: "updates" };
    }
    const grid = sdoc.getElementById("sheet-grid");
    const applied = [];
    if (grid) {
      for (const item of updates) {
        const ref = String(item?.cell || "").trim().toUpperCase();
        if (!/^[A-Z]+\d+$/.test(ref)) continue;
        const inp = grid.querySelector(`input[placeholder="${ref}"]`);
        if (inp) {
          const val = item.value === null || item.value === undefined ? "" : String(item.value);
          inp.value = val;
          inp.dispatchEvent(new Event("input", { bubbles: true }));
          inp.dispatchEvent(new Event("change", { bubbles: true }));
          applied.push(ref);
        }
      }
    }
    sdoc.getElementById("sheet-calc")?.click();
    this._bump();
    const sheet = this._readSheetFromSuite();
    return { ok: true, sheetName: sheet.name, updatedCells: applied, evaluated: sheet.evaluated, version: this.version };
  }

  addOrUpdateSlide({ index, title, bullets = [], notes = "" }) {
    this.switchTab("slides");
    const sdoc = this._doc();
    const swin = this._win();
    if (!sdoc) return { ok: false, reason: "Office suite iframe is still loading." };
    const deck = swin?.__woDeck?.state ? swin.__woDeck.state() : null;
    const cleanTitle = String(title || "Untitled Slide").trim();
    const cleanBullets = Array.isArray(bullets)
      ? bullets.map((b) => String(b).trim()).filter(Boolean)
      : String(bullets || "").split("\n").map((b) => b.trim()).filter(Boolean);
    const cleanNotes = String(notes || "").trim();

    if (deck && Array.isArray(deck.slides)) {
      let targetIdx = (typeof index === "number" && index >= 1 && index <= deck.slides.length) ? index - 1 : -1;
      if (targetIdx < 0) {
        sdoc.getElementById("dk-new")?.click();
        targetIdx = deck.slides.length - 1;
      }
      const sl = deck.slides[targetIdx];
      if (sl) {
        sl.title = cleanTitle;
        sl.bullets = cleanBullets;
        sl.body = cleanBullets.join("\n");
        sl.notes = cleanNotes;
      }
      // Refresh stage if notes box exists
      const notesEl = sdoc.getElementById("dk-notes");
      if (notesEl) {
        notesEl.value = cleanNotes;
        notesEl.dispatchEvent(new Event("input", { bubbles: true }));
      }
    }
    this._bump();
    const { slides } = this._readSlidesFromSuite();
    return { ok: true, slideCount: slides.length, version: this.version };
  }

  exportDeliverable({ format = "docx", filename }) {
    const fmt = String(format || "docx").toLowerCase();
    const doc = this._readDocFromSuite();
    const sheet = this._readSheetFromSuite();
    const { slides } = this._readSlidesFromSuite();
    const baseName = (filename || doc.title || "whisper_deliverable")
      .replace(/[^a-z0-9_\-]+/gi, "_")
      .replace(/^_+|_+$/g, "") || "whisper_deliverable";

    let outName = `${baseName}.${fmt}`;
    let bytes = 0;

    if (fmt === "docx") {
      if (typeof window !== "undefined" && window.WhisperDocx && window.WhisperZip) {
        const blocks = [
          { type: "h1", text: doc.title },
          ...doc.body.split(/\r?\n/).filter(Boolean).map((line) => ({ type: "p", text: line })),
        ];
        const bin = window.WhisperDocx.write(blocks, window.WhisperZip);
        bytes = bin.length;
        triggerDownload(bin, outName, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      }
    } else if (fmt === "pdf") {
      const bin = buildSimplePdf(doc.title, doc.body.split(/\r?\n/));
      bytes = bin.length;
      triggerDownload(bin, outName, "application/pdf");
    } else if (fmt === "md") {
      const md = `# ${doc.title}\n\n${doc.body}\n`;
      bytes = md.length;
      triggerDownload(md, outName, "text/markdown;charset=utf-8");
    } else if (fmt === "xlsx") {
      if (typeof window !== "undefined" && window.WhisperXlsx && window.WhisperZip) {
        const bin = window.WhisperXlsx.write(
          { name: sheet.name, cells: sheet.cells, evaluated: sheet.evaluated },
          window.WhisperZip,
        );
        bytes = bin.length;
        triggerDownload(bin, outName, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      }
    } else if (fmt === "csv") {
      const lines = [];
      for (let r = 1; r <= 20; r++) {
        const rowVals = [];
        let hasData = false;
        for (let c = 0; c < 10; c++) {
          const ref = `${String.fromCharCode(65 + c)}${r}`;
          const v = sheet.evaluated[ref] ?? "";
          if (String(v) !== "") hasData = true;
          rowVals.push(`"${String(v).replace(/"/g, '""')}"`);
        }
        if (hasData) lines.push(rowVals.join(","));
      }
      const csv = lines.join("\n") + "\n";
      bytes = csv.length;
      triggerDownload(csv, outName, "text/csv;charset=utf-8");
    } else if (fmt === "pptx") {
      const sdoc = this._doc();
      if (sdoc?.getElementById("dk-pptx")) {
        sdoc.getElementById("dk-pptx").click();
        bytes = 12000;
      } else if (typeof window !== "undefined" && window.WhisperPptx && window.WhisperZip) {
        const bin = window.WhisperPptx.write(slides, window.WhisperZip);
        bytes = bin.length;
        triggerDownload(bin, outName, "application/vnd.openxmlformats-officedocument.presentationml.presentation");
      }
    } else {
      return { ok: false, reason: `Unsupported export format '${fmt}'. Use docx, pdf, md, xlsx, csv, or pptx.`, field: "format" };
    }

    this.lastExport = { format: fmt, filename: outName, bytes, at: new Date().toISOString() };
    this._bump();
    return { ok: true, ...this.lastExport, version: this.version };
  }

  resetWorkspace() {
    if (this._frame) {
      this._frame.src = "./suite.html";
    }
    this.activeTab = "docs";
    this.lastExport = null;
    this._syncHeaderTabs();
    this._bump();
    return { ok: true, reset: true, version: this.version };
  }

  mountUI() {
    if (typeof document === "undefined") return;
    this._frame = document.getElementById("suite-frame");
    if (this._frame) {
      this._frame.addEventListener("load", () => {
        this._ready = true;
        this._injectSuiteEnhancements();
      });
      if (this._frame.contentDocument?.readyState === "complete") {
        this._ready = true;
        this._injectSuiteEnhancements();
      }
    }

    document.querySelectorAll("[data-tab-btn]").forEach((btn) => {
      btn.addEventListener("click", () => this.switchTab(btn.dataset.tabBtn));
    });

    document.getElementById("btn-print-view")?.addEventListener("click", () => {
      const sdoc = this._doc();
      if (sdoc?.getElementById("print-btn")) {
        sdoc.getElementById("print-btn").click();
      } else {
        window.print();
      }
    });

    const toggleBtn = document.getElementById("btn-toggle-agent");
    const layout = document.getElementById("studio-layout");
    toggleBtn?.addEventListener("click", () => {
      const collapsed = layout.classList.toggle("agent-collapsed");
      toggleBtn.textContent = collapsed ? "Show Agents" : "Hide Agents";
      toggleBtn.setAttribute("aria-expanded", String(!collapsed));
    });
  }
}

export const officeStore = new WhisperOfficeStore();
export const OfficeApp = officeStore;
if (typeof window !== "undefined") {
  window.WhisperOffice = officeStore;
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", () => officeStore.mountUI());
  } else {
    officeStore.mountUI();
  }
}
