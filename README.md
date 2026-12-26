# Whisper Office Suite — Open Agentic Web Studio

An open-source, 100% browser-native **Open Agentic Web** Office Suite (**Docs**, **Sheets** with live formula evaluation, and **Slides**) powered by a declarative **4-agent specialist network** conforming to the **Worldwide Agentic Web MVP Profile 0.3** specification.

## Architecture
- **Declarative 4-Agent Network ([`whisper_office.network.json`](whisper_office.network.json))**:
  - `office_concierge` *(front agent)* — coordinates tasks, workspace switching, and exports
  - `doc_writer` — drafts, edits, and structures documents in Whisper Docs
  - `sheet_analyst` — writes values and live formulas (`=SUM`, `=AVERAGE`, `=MIN`, `=MAX`, arithmetic) in Whisper Sheets
  - `slide_designer` — generates executive presentation slides and speaker notes in Whisper Slides
- **7 Typed Browser Site Actions ([`site-actions.js`](site-actions.js))**:
  - `get_workspace_state` (`read`), `update_document` (`write`), `set_sheet_cells` (`write`), `add_or_update_slide` (`write`), `switch_tab` (`write`), `export_deliverable` (`irreversible`, confirmation-gated), `reset_workspace` (`irreversible`, confirmation-gated)
- **Zero Backend / Zero Host LLM Cost**:
  - Executes 100% in the visitor's browser using the Open Agentic Web browser `runtime/` with Bring-Your-Own-Key (Mozilla Otari, OpenAI, Gemini, OpenRouter, or local OpenAI-compatible servers like Whisper ATLAS).
- **Stage 1 Conformance**:
  - Verified with `node conformance/check_site.mjs http://127.0.0.1:8088/ --local-site --scripted-only` → **`Result: PASS`**.

## Run Locally
```bash
python -m http.server 8088
# Open http://127.0.0.1:8088/
```

## License
MIT
