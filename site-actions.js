// Registers Whisper Office Suite's typed browser actions with the Open Agentic Web runtime.
import { OfficeApp } from "./office-app.js";

class SiteActions {
  static registerActions(actions) {
    actions.register(SiteActions.getWorkspaceStateAction());
    actions.register(SiteActions.updateDocumentAction());
    actions.register(SiteActions.setSheetCellsAction());
    actions.register(SiteActions.addOrUpdateSlideAction());
    actions.register(SiteActions.switchTabAction());
    actions.register(SiteActions.exportDeliverableAction());
    actions.register(SiteActions.resetWorkspaceAction());
  }

  static getWorkspaceStateAction() {
    return {
      name: "get_workspace_state",
      description: "Read the full Whisper Office Suite state: activeTab, Docs (title, body, wordCount), Sheets (raw cells and evaluated formula values), Slides (titles, bullets, speaker notes), and version.",
      effect: "read",
      inputSchema: {
        type: "object",
        properties: {},
        additionalProperties: false,
      },
      execute: () => OfficeApp.page.getState(),
    };
  }

  static updateDocumentAction() {
    return {
      name: "update_document",
      description: "Update the live Whisper Docs title and/or body (mode: 'replace' or 'append') and switch to the Docs tab.",
      effect: "write",
      inputSchema: {
        type: "object",
        additionalProperties: false,
        properties: {
          title: { type: "string", description: "Document title." },
          body: { type: "string", description: "Document body text or Markdown." },
          mode: { type: "string", enum: ["replace", "append"], description: "Whether to replace or append to body." },
        },
      },
      execute: (args) => OfficeApp.page.updateDocument(args),
    };
  }

  static setSheetCellsAction() {
    return {
      name: "set_sheet_cells",
      description: "Write values or live formulas (e.g. =SUM(B2:B5), =AVERAGE(B2:B5), =B2-C2) into Whisper Sheets cells A1:F12 and return recalculated values.",
      effect: "write",
      inputSchema: {
        type: "object",
        additionalProperties: false,
        required: ["updates"],
        properties: {
          sheetName: { type: "string", description: "Optional sheet title." },
          updates: {
            type: "array",
            minItems: 1,
            items: {
              type: "object",
              additionalProperties: false,
              required: ["cell", "value"],
              properties: {
                cell: { type: "string", description: "Cell reference in A1:F12 (e.g. B6)." },
                value: { type: "string", description: "Plain text, number, or formula starting with '='." },
              },
            },
          },
        },
      },
      execute: (args) => OfficeApp.page.setSheetCells(args),
    };
  }

  static addOrUpdateSlideAction() {
    return {
      name: "add_or_update_slide",
      description: "Create a new slide or update an existing 1-based slide index in Whisper Slides with title, bullet points, and optional speaker notes.",
      effect: "write",
      inputSchema: {
        type: "object",
        additionalProperties: false,
        required: ["title", "bullets"],
        properties: {
          index: { type: "integer", minimum: 1, description: "Optional 1-based slide index to overwrite; omit to append." },
          title: { type: "string", description: "Slide headline." },
          bullets: {
            type: "array",
            items: { type: "string" },
            description: "Concise slide bullet points (3-5 recommended).",
          },
          notes: { type: "string", description: "Optional speaker notes." },
        },
      },
      execute: (args) => OfficeApp.page.addOrUpdateSlide(args),
    };
  }

  static switchTabAction() {
    return {
      name: "switch_tab",
      description: "Switch the visible Whisper Office Suite workspace tab to docs, sheets, or slides.",
      effect: "write",
      inputSchema: {
        type: "object",
        additionalProperties: false,
        required: ["tab"],
        properties: {
          tab: { type: "string", enum: ["docs", "sheets", "slides"] },
        },
      },
      execute: (args) => OfficeApp.page.switchTab(args.tab),
    };
  }

  static exportDeliverableAction() {
    return {
      name: "export_deliverable",
      description: "Download a real deliverable file directly from the browser workspace (docx, pdf, or md for Docs; xlsx or csv for Sheets; pptx for Slides).",
      effect: "irreversible",
      inputSchema: {
        type: "object",
        additionalProperties: false,
        required: ["format"],
        properties: {
          format: { type: "string", enum: ["docx", "pdf", "md", "xlsx", "csv", "pptx"] },
        },
      },
      execute: (args) => OfficeApp.page.exportDeliverable(args),
    };
  }

  static resetWorkspaceAction() {
    return {
      name: "reset_workspace",
      description: "Reset Docs, Sheets, and Slides back to the starter template.",
      effect: "irreversible",
      inputSchema: {
        type: "object",
        properties: {},
        additionalProperties: false,
      },
      execute: () => OfficeApp.page.resetWorkspace(),
    };
  }
}

export const registerActions = SiteActions.registerActions;
