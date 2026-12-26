// Boots the Open Agentic Web browser runtime inside Whisper Office Suite.
import { ChatFollow } from "./chat-follow.js";

export class AssistantMount {
  static GREETING =
    "I'm your Whisper Office Concierge. I coordinate Doc Writer, Sheet Analyst, and Slide Designer directly in your browser — ask me to draft memos, build formula-driven budgets, create slide decks, or export deliverables.";

  static DIALOGS = {
    export_deliverable: {
      title: "Export deliverable file?",
      sentence: "This will download the selected deliverable file directly from your browser workspace.",
      confirm: "Download file",
      decline: "Cancel",
    },
    reset_workspace: {
      title: "Reset entire workspace?",
      sentence: "This will replace your current Docs, Sheets, and Slides with the default starter template.",
      confirm: "Reset workspace",
      decline: "Keep my work",
    },
  };

  static async start() {
    const status = document.querySelector("#assistant-status");
    const siteBase = new URL("./", import.meta.url).href;
    try {
      const { boot } = await import("./runtime/index.js");
      const booted = await boot("#agent-app", {
        originUrl: siteBase,
        sandboxWorkerUrl: new URL("runtime/sandbox-worker.js", siteBase).href,
      });
      AssistantMount.engine = booted.engine;
      AssistantMount.defaultReview = booted.engine.onActionConfirm;
      booted.engine.onActionConfirm = AssistantMount.review;
      ChatFollow.start(document.querySelector("#agent-app"));
      const needsKey = AssistantMount.needsKey(booted.engine);
      if (status) {
        status.textContent = needsKey
          ? "Bring your own LLM key in AI model settings below (Otari, OpenAI, Gemini, or local Whisper ATLAS)."
          : "4-agent Open Agentic network connected locally in your browser.";
      }
      if (!needsKey) AssistantMount.greet();
      return booted.engine;
    } catch (error) {
      if (status) status.textContent = "Assistant failed to boot; you can still edit Docs, Sheets, and Slides directly.";
      console.error("Assistant startup failed", error);
      return null;
    }
  }

  static needsKey(engine) {
    if (!engine?.manifest) return false;
    const router = engine.manifest.llm_router || {};
    if (router.mock) return false;
    return !engine.byok?.isConfigured?.();
  }

  static greet() {
    const log = document.querySelector("#agent-app .chat-log, #agent-app [role='log']");
    if (log && !log.children.length) {
      const p = document.createElement("p");
      p.className = "assistant-greeting";
      p.textContent = AssistantMount.GREETING;
      log.appendChild(p);
    }
  }

  static async review(request) {
    const copy = AssistantMount.DIALOGS[request?.action?.name];
    if (!copy) return AssistantMount.defaultReview ? AssistantMount.defaultReview(request) : true;
    const ok = window.confirm(`${copy.title}\n\n${copy.sentence}\n\nArgs: ${JSON.stringify(request.args || {})}`);
    return ok;
  }
}

AssistantMount.start();
