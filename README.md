# PowerPoint Live for Antigravity

A cross-platform **Microsoft PowerPoint Sidebar Add-in (Office.js)** paired with a **Google Antigravity Plugin** (`powerpoint-live`), bringing Claude/ChatGPT-for-PowerPoint style live slide collaboration directly to your local Antigravity (`agy`) agent on **Windows** and **macOS**.

## Compatibility

* **Windows**: Verified against **Microsoft 365 Apps for business (`O365BusinessRetail`)**, version **16.0.20625.20174+**, 64-bit (`x64`), English (`en-US`) & Chinese (`zh-CN`), **Current Channel** (WebView2).
* **macOS**: Microsoft PowerPoint for Mac (Microsoft 365 / Office 2021+, WKWebView).
* **PowerPoint for the Web**: Supported via manifest upload (`PowerPointApi 1.5+`).
* **Runtime**: Node.js `>= 20` and Google Antigravity CLI (`agy`).

## Google Compliance & Security Architecture

* **Official `agy acp` protocol only**: The PowerPoint sidebar communicates with local Antigravity exclusively via Google's official **Agent Client Protocol (`agy acp`)** subprocess. It **never** extracts, caches, or proxies Google internal OAuth tokens.
* **Official Antigravity Plugin Spec**: `plugin/` strictly follows `https://antigravity.google/schemas/v1/plugin.json`, official naming guidelines (no prohibited prefixes/suffixes), zero external `node_modules` inside `plugin/`, and passes `agy plugin validate --strict` with 0 errors and 0 warnings.
* **Strict Loopback Isolation**:
  * PowerPoint sidebar server binds only to loopback (`https://localhost:38443`, dual-stack `127.0.0.1` + `::1`) with strict `Origin` checking and per-session CSRF/WebSocket token.
  * Internal MCP control plane binds strictly to `127.0.0.1` with a 32-byte random Bearer token saved in `~/.powerpoint-live/bridge.json` (`0600`).
  * Interactive **Allow / Deny** permission approval cards render inside the PowerPoint sidebar whenever Antigravity requests authorization.

## Project Layout

```text
agy-powerpoint-plugin/
├── plugin/                         # Standalone Google Antigravity Plugin (`agy plugin install ./plugin`)
│   ├── plugin.json                 # Official v1 manifest (passes --strict)
│   ├── mcp_config.json             # Cross-platform Node.js stdio MCP definition
│   ├── assets/logo.svg             # 1:1 light/dark adaptive icon
│   ├── scripts/mcp-server.mjs      # Zero-dependency Node.js MCP server (23 live PowerPoint tools)
│   ├── skills/powerpoint-live/SKILL.md
│   ├── agents/slide-coauthor.md
│   └── rules/presentation-guardrails.md
├── bridge/                         # Pure core (core.mjs) + Local Bridge + Official `agy acp` client + PptxGenJS renderer
├── addin/                          # Microsoft Office.js PowerPoint Taskpane Add-in
│   ├── manifest.xml                # Validated Office Add-in manifest (en-US default + zh-CN override)
│   └── public/                     # Sidebar UI + O(1) batched Office.js bridge + streaming Markdown + PNG icons
└── scripts/                        # Unified cross-platform CLI (cli.mjs) + Windows 16.0 sideload script (windows-sideload.ps1)
```

## Quick Start (Windows & macOS)

### 1. Prerequisites
Ensure you have signed into Antigravity CLI once:
```bash
agy --version
# If not signed in yet:
agy
```

### 2. Install dependencies & run setup
```bash
npm install
npm run setup
```
`npm run setup` will:
1. Generate a pure-Node 2-cert local PKI (Local Root CA `ca.crt` + `CA:FALSE` leaf `localhost.crt` with SAN) and trust the Root CA in your user certificate store (Windows `certutil -user`, macOS `login.keychain-db` — no admin/sudo required).
2. Run `agy plugin validate --strict ./plugin` and install the plugin via `agy plugin install ./plugin` (if `agy` is installed).
3. Validate `addin/manifest.xml` with Microsoft `office-addin-manifest`.

### 3. Sideload into Microsoft PowerPoint

**macOS:**
```bash
npm run sideload
```
*(Copies `addin/manifest.xml` to `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/`.)*

**Windows (Microsoft 365 Apps for business `16.0.20625.20174` x64 `en-US`):**
```powershell
npm run sideload
```
*(Registers the manifest directly in `HKCU\Software\Microsoft\Office\16.0\WEF\Developer`—no SMB share required. To use a Trusted Add-in Catalog share instead, run `node scripts/cli.mjs sideload install --method TrustedCatalog`. Add `--clear-cache` to clear `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef` after manifest edits.)*

### 4. Start the Bridge & Open the Sidebar
```bash
npm start
```
Then open **Microsoft PowerPoint**:
* Go to **Home** -> **PowerPoint Live** -> **Open Sidebar** (or **Home** -> **Add-ins** -> **Developer Add-ins / My Add-ins** -> **PowerPoint Live**).

## Available Live MCP Tools (23 Tools)

| Tool | Capability |
| --- | --- |
| `ppt_get_status` | Bridge & PowerPoint connection status, OS, host build, PowerPointApi sets |
| `ppt_get_deck_overview` | All slides, titles, previews, recursive table counts, and active selection |
| `ppt_get_selection` | Currently selected slide IDs, selected shapes (ID + geometry), and selected text (`PowerPointApi 1.5+`) |
| `ppt_get_slide_detail` | Every shape's ID, geometry (pt), text, font, native `table` matrix, and grouped `children` |
| `ppt_get_slide_image` | Render live PNG screenshot of a slide as multimodal MCP `image` content for visual self-check (`PowerPointApi 1.8+`) |
| `ppt_inspect_slide_ooxml` | Deep-read slide dimensions, corporate theme color palette & fonts, speaker notes, and native chart series data (`PowerPointApi 1.8+`) |
| `ppt_read_table` | Read native PowerPoint tables (`rowCount`, `columnCount`, 2D `rows` matrix, merged-cell safe) |
| `ppt_update_table_cells` | Batch-update existing native table cells (top-level or grouped) by 0-based `(row, col)` |
| `ppt_add_table` | Insert a new native editable table directly onto an existing slide |
| `ppt_get_masters` | Available Slide Masters and Layout IDs |
| `ppt_update_shape_text` | Surgical in-place text & uniform font styling update by `shapeId` (top-level or grouped) |
| `ppt_format_text_range` | Format partial substring runs (`start`, `length`), alignment, and bullets without clobbering surrounding styles |
| `ppt_update_shape_geometry` | Move/resize shapes (top-level or grouped) in PowerPoint points |
| `ppt_update_shape_style` | Modify fill color/transparency/no-fill, border weight/color/dashStyle/transparency, and rotation (`1.10+`) in place |
| `ppt_set_shape_zorder` | Change layering order (`bringToFront`, `sendToBack`, `bringForward`, `sendBackward`) (`PowerPointApi 1.8+`) |
| `ppt_add_textbox` / `ppt_add_shape` | Add native editable textboxes and geometric shapes |
| `ppt_add_line` | Add native straight/elbow/curve connector lines onto an existing slide |
| `ppt_add_image` | Insert a local file (`path`) or Base64 image onto an existing slide (Win/Mac/Web Common API) |
| `ppt_group_shapes` | Group 2+ shapes into a native PowerPoint Group (`addGroup`) or ungroup a top-level/nested Group (`PowerPointApi 1.8+`) |
| `ppt_delete_shape` | Remove a specific shape (top-level or grouped) by `shapeId` |
| `ppt_manage_slide` | Add (using master/layout), lossless `duplicate`, `apply_layout`, select, reorder (`move`), or delete slides |
| `ppt_insert_rich_slides` | Compile native editable `.pptx` (presets + `custom` blank canvas, native `<p:grpSp>` groups, linear/radial OOXML gradients, multi-run rich text, rounded/cropped images, KPI grids, tables, native charts, speaker notes; supports `insertAtStart` & `replaceSlideId`) |

## Optional Companion Skills Pack (`optional-skills/`)

Four curated companion skills (`design-skill`, `motion-craft-studio`, `tudoujie`, `post-completion-audit`) are bundled in both release archives for opt-in mounting across Antigravity, Claude Code, Codex, Gemini CLI, Cursor, Windsurf, and OpenCode:

```bash
npm run skills -- list
npm run skills -- mount aesthetic --target agy
npm run skills -- mount all --target auto
npm run skills -- unmount tudoujie --target agy
```
