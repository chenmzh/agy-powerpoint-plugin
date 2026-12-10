# PowerPoint Live — Portable Multi-Agent & Cross-OS Guide

Deliver either ZIP archive from `dist/`:

* **`powerpoint-live-offline.zip`** *(Recommended for sharing)*: Bundles pure-JS production dependencies (`ws`, `pptxgenjs`) with **zero native binaries** and **zero `npm install` needed** on Windows, macOS, and Linux.
* **`powerpoint-live-portable.zip`**: Lightweight source package (runs `npm install --omit=dev` automatically on first launch).

---

## 1. System Requirements

* **Node.js `>= 20`** (`https://nodejs.org/`) — the only required runtime. No Python, no OpenSSL, no Xcode/MSVC build tools, no administrator/sudo privileges required.
* **Microsoft PowerPoint**:
  * **Windows**: Microsoft 365 Apps for business (`O365BusinessRetail`, tested for `16.0.20625.20174+` x64 `en-US` Current Channel) or Office 2021+.
  * **macOS**: Microsoft PowerPoint for Mac (Microsoft 365 / Office 2021+).
  * **Linux / Any OS**: PowerPoint for the Web (`https://www.office.com/launch/powerpoint`).

---

## 2. One-Click Start by OS

### Windows (PowerShell / Double-click)
1. Unzip the archive anywhere (e.g., `C:\Tools\powerpoint-live\`).
2. Double-click **`start.bat`** (or run `.\start.bat` in PowerShell).
3. On first run, it automatically:
   * Generates a pure-Node 2-cert PKI (Local Root CA `ca.crt` + `CA:FALSE` leaf `localhost.crt` with SAN) and trusts the Root CA in your **Windows CurrentUser Root store** (`certutil -user`, click **Yes** on the Windows prompt — no admin required).
   * Sideloads the add-in into Office `16.0` (`HKCU\Software\Microsoft\Office\16.0\WEF\Developer`).
   * Starts the Bridge.
4. Open **Microsoft PowerPoint** → **Home** → **PowerPoint Live** → **Open Sidebar**.

### macOS
1. Unzip the archive anywhere.
2. Double-click **`start.command`** (or run `./start.sh` in Terminal).
3. Approve the macOS Keychain prompt once (adds `ca.crt` to your user `login.keychain-db`, no `sudo` needed).
4. Open **Microsoft PowerPoint** → **Home** → **PowerPoint Live** → **Open Sidebar**.

### Linux (PowerPoint for the Web)
1. Unzip and run `./start.sh`.
2. Trust the generated `~/.powerpoint-live/certs/ca.crt` in Chrome/Edge/Firefox (`certutil -d sql:$HOME/.pki/nssdb -A -t "CT,," -n "PowerPoint Live Local Root CA" -i ~/.powerpoint-live/certs/ca.crt`).
3. Open **PowerPoint for the Web** → **Home** → **Add-ins** → **More Add-ins** → **Upload My Add-in** → pick `addin/manifest.xml`.

---

## 3. Connect ANY AI Agent (Zero Vendor Lock-In)

Run `node scripts/cli.mjs register all` to print exact paths tailored to your unzipped folder, or pass a specific agent name:

| Agent | Integration Mode | Command |
| --- | --- | --- |
| **Google Antigravity (`agy`)** | Full sidebar chat (`agy acp`) + Native AGY Plugin | `node scripts/cli.mjs register antigravity --apply` |
| **Claude Code** | Standard MCP stdio (`powerpoint-live`) + Live sidebar monitor | `node scripts/cli.mjs register claude-code --apply` |
| **OpenAI Codex CLI** | Standard MCP stdio (`powerpoint-live`) + Live sidebar monitor | `node scripts/cli.mjs register codex --apply` |
| **Gemini CLI** | Standard MCP stdio (`~/.gemini/settings.json`) | `node scripts/cli.mjs register gemini-cli` |
| **Cursor** | Standard MCP stdio (`.cursor/mcp.json`) | `node scripts/cli.mjs register cursor --apply` |
| **Windsurf** | Standard MCP stdio (`mcp_config.json`) | `node scripts/cli.mjs register windsurf` |
| **VS Code Copilot** | Standard MCP stdio (`.vscode/mcp.json`) | `node scripts/cli.mjs register vscode --apply` |
| **Any ACP v1 Agent** | Full sidebar chat over ACP v1 (`--backend acp`) | `node scripts/cli.mjs start --backend acp --acp-cmd <bin> --acp-args "<args>"` |

### Backend Selection Flags
* **Auto (`--backend auto`, default)**: Uses `agy acp` if Antigravity CLI is installed; otherwise seamlessly enters **Universal MCP Bridge Mode** so Claude Code, Codex, Cursor, Windsurf, Gemini CLI, and VS Code Copilot work with zero `agy` dependency!
* **Force Universal MCP Bridge Mode**: `start.bat --backend mcp-only` / `./start.sh --backend mcp-only`
* **Custom Port**: `node scripts/cli.mjs sideload install --port 39443` then `node scripts/cli.mjs start --port 39443`

---

## 4. Optional Curated Companion Skills (Selective Mount)

Both portable archives include an `optional-skills/` pack that is **not** forced onto users by default — recipients can inspect and mount any subset for their preferred AI agent (Antigravity, Claude Code, Codex, Gemini CLI, Cursor, Windsurf, OpenCode, or project-local `.agents/skills/`):

| Skill ID | Group | Purpose |
| --- | --- | --- |
| `design-skill` | `aesthetic` | High-craft optical materials, obsidian/porcelain editorial palettes, 3D scroll worlds & blind-critic Cook QA |
| `motion-craft-studio` | `aesthetic` | Zero-dependency 60fps WebGL2/Canvas2D optical shaders & jewelry-grade micro-interactions |
| `tudoujie` | `engineering` | Radical LOC minimization, O(1) hot-path optimization & formal property-based verification |
| `post-completion-audit` | `engineering` | Independent blind subagent post-completion audit (P0/P1/P2 defects & metric recomputation) |

```bash
# List bundled optional skills and mount status
node scripts/cli.mjs skills list

# Mount all 4 optional skills into detected agents (or specify --target agy|claude|codex|gemini|agents|project|all)
node scripts/cli.mjs skills mount all --target agy

# Mount only aesthetic skills for Claude Code, or pick individual skills
node scripts/cli.mjs skills mount aesthetic --target claude
node scripts/cli.mjs skills mount design-skill tudoujie post-completion-audit --target auto

# Mount as live symlinks/junctions instead of copying, or mount into a custom directory
node scripts/cli.mjs skills mount all --mode symlink --target agy
node scripts/cli.mjs skills mount design-skill --dir /path/to/custom/skills

# Unmount cleanly anytime (never touches your other skills)
node scripts/cli.mjs skills unmount tudoujie --target agy
```

---

## 5. Compliance & Privacy Guarantees

* **Zero private token access**: Each agent uses its own official CLI/editor sign-in (`agy acp` for Antigravity, standard MCP stdio for Claude Code / Codex / Cursor / Gemini CLI).
* **100% local loopback**: HTTPS/WSS (`https://localhost:38443`, strict `Origin` + session CSRF token) and internal MCP plane (`http://127.0.0.1`, 256-bit random Bearer token with `0600` file permissions).
