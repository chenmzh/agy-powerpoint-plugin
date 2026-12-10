# PowerPoint Live

Inspect, edit, and build template-aware presentation slides directly inside an open **Microsoft PowerPoint** deck on **Windows (Microsoft 365 Apps for business / Office 2021+)** and **macOS**.

## What is included

* **MCP Server (`powerpoint-live_office`)**: Cross-platform Node.js stdio MCP server that connects to your local PowerPoint Live Bridge and exposes 14 live Office.js tools: slide/table/group inspection, surgical shape & table cell editing, native table insertion, slide management, and template-aware `.pptx` slide insertion (`insertSlidesFromBase64`).
* **Skill (`/powerpoint-live`)**: Structured presentation co-authoring workflow that inspects the active deck and slide masters before making edits.
* **Custom Agent (`slide-coauthor`)**: Dedicated presentation specialist agent (`agy --agent slide-coauthor`) used by the PowerPoint sidebar and available in CLI/App sessions.
* **Guardrails Rule (`presentation-guardrails`)**: Enforces read-before-write discipline, native editable shapes, and destination-theme preservation.

## Compliance & Security

* Uses Google's official `agy acp` (Agent Client Protocol) and standard Antigravity plugin/MCP primitives—never reads, caches, or proxies Google OAuth tokens.
* Communicates exclusively over localhost (`127.0.0.1` / `localhost`) authenticated with a per-session random bearer token.

## Quick start

1. Start the local bridge in your workspace (`npm start`).
2. Open Microsoft PowerPoint (Windows or macOS) and click **Home -> PowerPoint Live -> Open Sidebar**.
3. Chat directly inside the PowerPoint sidebar or invoke `/powerpoint-live` from Antigravity.
