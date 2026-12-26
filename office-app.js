// Whisper Office Suite — Browser-native Docs, Sheets (with live formulas), and Slides engine.
// Shared by the page UI and site-actions.js so human edits and agent actions share one source of truth.

const STORAGE_KEY = "whisper_office_agentic_v1";
const COLS = ["A", "B", "C", "D", "E", "F"];
const ROWS = 12;

function defaultState() {
  return {
    version: 1,
    activeTab: "docs",
    doc: {
      title: "Q1 Product Launch Brief",
      body:
        "# Executive Summary\n\n" +
        "Whisper Office Suite runs 100% in your browser with a 4-agent Open Agentic Web network " +
        "(Office Concierge, Doc Writer, Sheet Analyst, and Slide Designer).\n\n" +
        "## Key Objectives\n" +
        "- Keep all document, spreadsheet, and slide data local-first in the browser.\n" +
        "- Let visitors bring their own LLM provider (Otari, OpenAI, Gemini, or local Whisper ATLAS).\n" +
        "- Allow external Open Agentic Web peers to collaborate on structured deliverables.\n",
    },
    sheet: {
      name: "Q1 Launch Budget",
      cells: {
        A1: "Category",
        B1: "Q1 Budget ($)",
        C1: "Actual ($)",
        D1: "Variance ($)",
        A2: "Cloud Hosting",
        B2: "1200",
        C2: "950",
        D2: "=B2-C2",
        A3: "Design Assets",
        B3: "2400",
        C3: "2100",
        D3: "=B3-C3",
        A4: "Community Grants",
        B4: "3500",
        C4: "3200",
        D4: "=B4-C4",
        A5: "QA & Testing",
        B5: "1500",
        C5: "1450",
        D5: "=B5-C5",
        A6: "Total",
        B6: "=SUM(B2:B5)",
        C6: "=SUM(C2:C5)",
        D6: "=SUM(D2:D5)",
        A7: "Average",
        B7: "=AVERAGE(B2:B5)",
        C7: "=AVERAGE(C2:C5)",
        D7: "=AVERAGE(D2:D5)",
      },
    },
    slides: [
      {
        title: "Whisper Office Suite",
        bullets: [
          "100% browser-native Docs, Sheets, and Slides",
          "4-agent Open Agentic Web specialist network",
          "Zero backend lock-in & Bring-Your-Own-LLM",
        ],
        notes: "Open with why local-first agentic productivity matters for the Open Agentic Web.",
      },
      {
        title: "Q1 Launch Budget Snapshot",
        bullets: [
          "Planned Q1 budget: $8,600 across 4 categories",
          "Actual spend tracking under budget with positive variance",
          "Live formula engine recalculates in real time",
        ],
        notes: "Reference the live Sheets tab and show how Sheet Analyst updates totals.",
      },
    ],
    selectedSlide: 0,
    lastExport: null,
  };
}

function expandRange(rangeStr) {
  const m = /^([A-F])(\d+):([A-F])(\d+)$/i.exec(rangeStr.trim());
  if (!m) return [];
  const c1 = COLS.indexOf(m[1].toUpperCase());
  const r1 = parseInt(m[2], 10);
  const c2 = COLS.indexOf(m[3].toUpperCase());
  const r2 = parseInt(m[4], 10);
  if (c1 < 0 || c2 < 0) return [];
  const out = [];
  for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
    for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
      out.push(`${COLS[c]}${r}`);
    }
  }
  return out;
}

function evalCell(ref, cells, stack = new Set()) {
  const raw = cells[ref];
  if (raw === undefined || raw === null || raw === "") return "";
  const str = String(raw).trim();
  if (!str.startsWith("=")) {
    const num = Number(str);
    return Number.isFinite(num) && str !== "" ? num : str;
  }
  if (stack.has(ref)) return "#CYCLE!";
  const nextStack = new Set(stack);
  nextStack.add(ref);
  let expr = str.slice(1).trim();

  // Aggregate functions: SUM, AVERAGE, MIN, MAX
  expr = expr.replace(/\b(SUM|AVERAGE|AVG|MIN|MAX)\s*\(([^)]+)\)/gi, (_all, fn, arg) => {
    const vals = [];
    for (const part of arg.split(",")) {
      const p = part.trim();
      const refs = p.includes(":") ? expandRange(p) : [p.toUpperCase()];
      for (const r of refs) {
        const v = evalCell(r, cells, nextStack);
        const n = Number(v);
        if (v !== "" && Number.isFinite(n)) vals.push(n);
      }
    }
    if (!vals.length) return "0";
    const name = fn.toUpperCase();
    if (name === "SUM") return String(vals.reduce((a, b) => a + b, 0));
    if (name === "AVERAGE" || name === "AVG") return String(vals.reduce((a, b) => a + b, 0) / vals.length);
    if (name === "MIN") return String(Math.min(...vals));
    if (name === "MAX") return String(Math.max(...vals));
    return "0";
  });

  // Replace cell references A1..F12
  expr = expr.replace(/\b([A-F])(\d{1,2})\b/gi, (_m, col, row) => {
    const target = `${col.toUpperCase()}${row}`;
    const v = evalCell(target, cells, nextStack);
    const n = Number(v);
    return Number.isFinite(n) ? String(n) : "0";
  });

  // Safe arithmetic evaluation only
  if (!/^[\d\s+\-*/().]+$/.test(expr)) return "#ERR!";
  try {
    const val = Function(`"use strict"; return (${expr});`)();
    return Number.isFinite(val) ? Math.round(val * 10000) / 10000 : "#ERR!";
  } catch {
    return "#ERR!";
  }
}

function downloadBlob(filename, content, mime) {
  try {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  } catch {
    // Headless/non-DOM fallback
  }
}

export class OfficePage {
  constructor() {
    this.state = this._load();
    this._listeners = new Set();
  }

  _load() {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (parsed && parsed.doc && parsed.sheet && Array.isArray(parsed.slides)) {
          return parsed;
        }
      }
    } catch {
      // ignore storage errors
    }
    return defaultState();
  }

  _save() {
    this.state.version = (this.state.version || 0) + 1;
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(this.state));
    } catch {
      // ignore storage quota errors
    }
    this.render();
    for (const fn of this._listeners) fn(this.state);
  }

  evaluatedSheet() {
    const out = {};
    for (const ref of Object.keys(this.state.sheet.cells)) {
      out[ref] = evalCell(ref, this.state.sheet.cells);
    }
    return out;
  }

  getState() {
    const words = (this.state.doc.body || "").trim().split(/\s+/).filter(Boolean).length;
    return {
      version: this.state.version,
      activeTab: this.state.activeTab,
      doc: {
        title: this.state.doc.title,
        body: this.state.doc.body,
        wordCount: words,
      },
      sheet: {
        name: this.state.sheet.name,
        cells: { ...this.state.sheet.cells },
        evaluated: this.evaluatedSheet(),
      },
      slides: this.state.slides.map((s, idx) => ({ index: idx + 1, ...s })),
      selectedSlide: this.state.selectedSlide + 1,
      lastExport: this.state.lastExport,
    };
  }

  switchTab(tab) {
    if (!["docs", "sheets", "slides"].includes(tab)) {
      return { ok: false, reason: `Unknown tab '${tab}'. Use docs, sheets, or slides.`, field: "tab" };
    }
    this.state.activeTab = tab;
    this._save();
    return { ok: true, activeTab: tab, version: this.state.version };
  }

  updateDocument({ title, body, mode = "replace" }) {
    if (title !== undefined && title !== null) {
      this.state.doc.title = String(title).trim() || this.state.doc.title;
    }
    if (body !== undefined && body !== null) {
      const txt = String(body);
      if (mode === "append") {
        this.state.doc.body = (this.state.doc.body ? this.state.doc.body.trimEnd() + "\n\n" : "") + txt;
      } else {
        this.state.doc.body = txt;
      }
    }
    this.state.activeTab = "docs";
    this._save();
    return {
      ok: true,
      title: this.state.doc.title,
      wordCount: (this.state.doc.body || "").trim().split(/\s+/).filter(Boolean).length,
      version: this.state.version,
    };
  }

  setSheetCells({ sheetName, updates }) {
    if (sheetName) this.state.sheet.name = String(sheetName).trim();
    if (!Array.isArray(updates) || !updates.length) {
      return { ok: false, reason: "Provide at least one cell update in updates[].", field: "updates" };
    }
    const updated = {};
    for (const item of updates) {
      const ref = String(item.cell || "").trim().toUpperCase();
      if (!/^[A-F](?:[1-9]|1[0-2])$/.test(ref)) {
        return { ok: false, reason: `Invalid cell '${ref}'. Allowed range is A1:F12.`, field: "updates" };
      }
      const val = item.value === null || item.value === undefined ? "" : String(item.value);
      if (val === "") {
        delete this.state.sheet.cells[ref];
      } else {
        this.state.sheet.cells[ref] = val;
      }
      updated[ref] = val;
    }
    this.state.activeTab = "sheets";
    this._save();
    return {
      ok: true,
      sheetName: this.state.sheet.name,
      updated,
      evaluated: this.evaluatedSheet(),
      version: this.state.version,
    };
  }

  addOrUpdateSlide({ index, title, bullets, notes = "" }) {
    if (!title || !String(title).trim()) {
      return { ok: false, reason: "Slide title is required.", field: "title" };
    }
    const cleanBullets = Array.isArray(bullets)
      ? bullets.map((b) => String(b).trim()).filter(Boolean).slice(0, 8)
      : [];
    const slide = {
      title: String(title).trim(),
      bullets: cleanBullets,
      notes: String(notes || "").trim(),
    };
    if (Number.isInteger(index) && index >= 1 && index <= this.state.slides.length) {
      this.state.slides[index - 1] = slide;
      this.state.selectedSlide = index - 1;
    } else {
      this.state.slides.push(slide);
      this.state.selectedSlide = this.state.slides.length - 1;
    }
    this.state.activeTab = "slides";
    this._save();
    return {
      ok: true,
      slideNumber: this.state.selectedSlide + 1,
      totalSlides: this.state.slides.length,
      slide,
      version: this.state.version,
    };
  }

  exportDeliverable({ format }) {
    const fmt = String(format || "").toLowerCase();
    const slug = (this.state.doc.title || "whisper_office").toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "") || "deliverable";
    if (fmt === "docx") {
      const blocks = [
        { type: "p", runs: [{ text: this.state.doc.title || "Untitled", bold: true, size: 18, font: "Calibri" }] },
        ...String(this.state.doc.body || "").split("\n").map((line) => ({
          type: "p",
          runs: [{ text: line, bold: line.startsWith("#"), size: line.startsWith("#") ? 14 : 11, font: "Calibri" }],
        })),
      ];
      if (typeof window !== "undefined" && window.WhisperDocx && window.WhisperZip) {
        const bytes = window.WhisperDocx.write(blocks, window.WhisperZip);
        const filename = `${slug}.docx`;
        downloadBlob(filename, bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
        this.state.lastExport = { format: "docx", filename, at: new Date().toISOString() };
        this._save();
        return { ok: true, format: "docx", filename, bytes: bytes.length };
      }
      return { ok: false, reason: "WhisperDocx binary writer not loaded.", field: "format" };
    }
    if (fmt === "pdf") {
      const blocks = [
        { type: "p", runs: [{ text: this.state.doc.title || "Untitled", bold: true, size: 16 }] },
        ...String(this.state.doc.body || "").split("\n").map((line) => ({
          type: "p",
          runs: [{ text: line, size: 11 }],
        })),
      ];
      if (typeof window !== "undefined" && window.WhisperDocx) {
        const bytes = window.WhisperDocx.toPdf(blocks);
        const filename = `${slug}.pdf`;
        downloadBlob(filename, bytes, "application/pdf");
        this.state.lastExport = { format: "pdf", filename, at: new Date().toISOString() };
        this._save();
        return { ok: true, format: "pdf", filename, bytes: bytes.length };
      }
      return { ok: false, reason: "WhisperDocx PDF writer not loaded.", field: "format" };
    }
    if (fmt === "pptx") {
      if (typeof window !== "undefined" && window.WhisperPptx && window.WhisperZip) {
        const mapped = this.state.slides.map((s, idx) => ({
          layout: idx === 0 ? "title" : "content",
          title: s.title,
          body: (s.bullets || []).map((b) => "• " + b).join("\n"),
          bg: "#0F172A",
          fg: "#F8FAFC",
          font: "Calibri",
          size: 3.2,
          bold: false,
          trans: "fade",
        }));
        const bytes = window.WhisperPptx.write(mapped, { footer: "Whisper Office Suite — Open Agentic Web" }, window.WhisperZip);
        const filename = `${slug}.pptx`;
        downloadBlob(filename, bytes, "application/vnd.openxmlformats-officedocument.presentationml.presentation");
        this.state.lastExport = { format: "pptx", filename, at: new Date().toISOString() };
        this._save();
        return { ok: true, format: "pptx", filename, bytes: bytes.length, slides: mapped.length };
      }
      return { ok: false, reason: "WhisperPptx binary writer not loaded.", field: "format" };
    }
    if (fmt === "xlsx") {
      if (typeof window !== "undefined" && window.WhisperXlsx && window.WhisperZip) {
        const bytes = window.WhisperXlsx.write(
          this.state.sheet.name,
          this.state.sheet.cells,
          this.evaluatedSheet(),
          window.WhisperZip
        );
        const filename = `${slug}_sheet.xlsx`;
        downloadBlob(filename, bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        this.state.lastExport = { format: "xlsx", filename, at: new Date().toISOString() };
        this._save();
        return { ok: true, format: "xlsx", filename, bytes: bytes.length };
      }
      return { ok: false, reason: "WhisperXlsx binary writer not loaded.", field: "format" };
    }
    if (fmt === "md") {
      const content = `# ${this.state.doc.title}\n\n${this.state.doc.body}\n`;
      const filename = `${slug}.md`;
      downloadBlob(filename, content, "text/markdown;charset=utf-8");
      this.state.lastExport = { format: "md", filename, at: new Date().toISOString() };
      this._save();
      return { ok: true, format: "md", filename, bytes: content.length };
    }
    if (fmt === "csv") {
      const evalMap = this.evaluatedSheet();
      const lines = [];
      for (let r = 1; r <= ROWS; r++) {
        const rowVals = COLS.map((c) => {
          const v = evalMap[`${c}${r}`];
          const s = v === undefined ? "" : String(v);
          return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
        });
        if (rowVals.some(Boolean)) lines.push(rowVals.join(","));
      }
      const csv = lines.join("\n") + "\n";
      const filename = `${slug}_sheet.csv`;
      downloadBlob(filename, csv, "text/csv;charset=utf-8");
      this.state.lastExport = { format: "csv", filename, at: new Date().toISOString() };
      this._save();
      return { ok: true, format: "csv", filename, bytes: csv.length };
    }
    if (fmt === "slides_html" || fmt === "pptx_outline") {
      const html =
        `<!doctype html><meta charset="utf-8"><title>${this.state.doc.title} — Slides</title>` +
        `<style>body{font-family:system-ui,sans-serif;background:#0f172a;color:#f8fafc;padding:32px}section{background:#1e293b;border-radius:14px;padding:28px;margin-bottom:24px;max-width:840px}</style>` +
        this.state.slides
          .map(
            (s, i) =>
              `<section><h2>${i + 1}. ${s.title}</h2><ul>${s.bullets.map((b) => `<li>${b}</li>`).join("")}</ul>` +
              (s.notes ? `<p><small>Notes: ${s.notes}</small></p>` : "") +
              `</section>`
          )
          .join("");
      const filename = `${slug}_deck.html`;
      downloadBlob(filename, html, "text/html;charset=utf-8");
      this.state.lastExport = { format: fmt, filename, at: new Date().toISOString() };
      this._save();
      return { ok: true, format: fmt, filename, slides: this.state.slides.length };
    }
    return { ok: false, reason: `Unsupported format '${fmt}'. Use docx, pdf, md, xlsx, csv, or pptx.`, field: "format" };
  }

  resetWorkspace() {
    this.state = defaultState();
    this._save();
    return { ok: true, message: "Workspace reset to starter template.", version: this.state.version };
  }

  mount() {
    // Tab switches
    document.querySelectorAll("[data-tab-btn]").forEach((btn) => {
      btn.addEventListener("click", () => this.switchTab(btn.dataset.tabBtn));
    });

    // Docs inputs
    const docTitle = document.getElementById("doc-title");
    const docBody = document.getElementById("doc-body");
    if (docTitle) {
      docTitle.addEventListener("input", () => {
        this.state.doc.title = docTitle.value;
        this._save();
      });
    }
    if (docBody) {
      docBody.addEventListener("input", () => {
        this.state.doc.body = docBody.value;
        this._save();
      });
    }

    // Export & reset buttons
    document.getElementById("btn-export-docx")?.addEventListener("click", () => this.exportDeliverable({ format: "docx" }));
    document.getElementById("btn-export-pdf")?.addEventListener("click", () => this.exportDeliverable({ format: "pdf" }));
    document.getElementById("btn-export-md")?.addEventListener("click", () => this.exportDeliverable({ format: "md" }));
    document.getElementById("btn-export-xlsx")?.addEventListener("click", () => this.exportDeliverable({ format: "xlsx" }));
    document.getElementById("btn-export-csv")?.addEventListener("click", () => this.exportDeliverable({ format: "csv" }));
    document.getElementById("btn-export-pptx")?.addEventListener("click", () => this.exportDeliverable({ format: "pptx" }));
    document.getElementById("btn-add-slide")?.addEventListener("click", () => {
      this.addOrUpdateSlide({
        title: `Slide ${this.state.slides.length + 1}`,
        bullets: ["Key insight", "Supporting metric", "Next milestone"],
        notes: "",
      });
    });

    this.render();
  }

  render() {
    if (typeof document === "undefined") return;
    // Tabs
    document.querySelectorAll("[data-tab-btn]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.tabBtn === this.state.activeTab);
    });
    document.querySelectorAll("[data-tab-panel]").forEach((panel) => {
      panel.hidden = panel.dataset.tabPanel !== this.state.activeTab;
    });

    // Docs
    const docTitle = document.getElementById("doc-title");
    const docBody = document.getElementById("doc-body");
    const docStats = document.getElementById("doc-stats");
    if (docTitle && docTitle.value !== this.state.doc.title) docTitle.value = this.state.doc.title;
    if (docBody && docBody.value !== this.state.doc.body) docBody.value = this.state.doc.body;
    if (docStats) {
      const words = (this.state.doc.body || "").trim().split(/\s+/).filter(Boolean).length;
      docStats.textContent = `${words} words · v${this.state.version}`;
    }

    // Sheets
    const tbody = document.getElementById("sheet-tbody");
    const sheetTitle = document.getElementById("sheet-title");
    if (sheetTitle) sheetTitle.textContent = this.state.sheet.name;
    if (tbody) {
      const evalMap = this.evaluatedSheet();
      tbody.innerHTML = "";
      for (let r = 1; r <= ROWS; r++) {
        const tr = document.createElement("tr");
        const th = document.createElement("th");
        th.textContent = String(r);
        tr.appendChild(th);
        for (const c of COLS) {
          const ref = `${c}${r}`;
          const td = document.createElement("td");
          const inp = document.createElement("input");
          const raw = this.state.sheet.cells[ref] ?? "";
          const shown = evalMap[ref] ?? "";
          inp.value = String(shown);
          inp.title = raw.startsWith("=") ? `Formula: ${raw}` : ref;
          if (raw.startsWith("=")) inp.classList.add("formula-cell");
          inp.addEventListener("focus", () => { inp.value = raw; });
          inp.addEventListener("blur", () => {
            if (inp.value !== raw) {
              this.setSheetCells({ updates: [{ cell: ref, value: inp.value }] });
            } else {
              inp.value = String(evalMap[ref] ?? "");
            }
          });
          inp.addEventListener("keydown", (e) => {
            if (e.key === "Enter") inp.blur();
          });
          td.appendChild(inp);
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
    }

    // Slides
    const slideList = document.getElementById("slide-list");
    const slideStage = document.getElementById("slide-stage");
    if (slideList) {
      slideList.innerHTML = "";
      this.state.slides.forEach((s, i) => {
        const btn = document.createElement("button");
        btn.className = "slide-thumb" + (i === this.state.selectedSlide ? " active" : "");
        btn.innerHTML = `<strong>${i + 1}. ${s.title.replace(/</g, "&lt;")}</strong><span>${s.bullets.length} bullets</span>`;
        btn.addEventListener("click", () => {
          this.state.selectedSlide = i;
          this.render();
        });
        slideList.appendChild(btn);
      });
    }
    if (slideStage) {
      const cur = this.state.slides[this.state.selectedSlide] || this.state.slides[0];
      if (cur) {
        slideStage.innerHTML = `
          <div class="slide-badge">Slide ${this.state.selectedSlide + 1} of ${this.state.slides.length}</div>
          <h3>${cur.title.replace(/</g, "&lt;")}</h3>
          <ul>${cur.bullets.map((b) => `<li>${b.replace(/</g, "&lt;")}</li>`).join("")}</ul>
          ${cur.notes ? `<div class="slide-notes"><strong>Speaker Notes:</strong> ${cur.notes.replace(/</g, "&lt;")}</div>` : ""}
        `;
      }
    }
  }
}

export class OfficeApp {
  static page = new OfficePage();
}

if (typeof document !== "undefined") {
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", () => OfficeApp.page.mount());
  } else {
    OfficeApp.page.mount();
  }
}
