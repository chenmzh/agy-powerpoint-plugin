---
name: powerpoint-live
description: >-
  Inspect, edit, and create slides directly inside an open Microsoft PowerPoint
  presentation via the PowerPoint Live Bridge. Use when the user asks to read,
  review, rewrite, style, restructure, or add slides in their currently open
  PowerPoint deck.
---

# PowerPoint Live Workflow

Use the `powerpoint-live_office` MCP tools to collaborate directly inside the user's open Microsoft PowerPoint presentation.

## Mandatory Read-Before-Write Protocol

1. **Check Bridge Connectivity First**:
   Call `ppt_get_status` if you are unsure whether a PowerPoint desktop/web window is connected. If disconnected, tell the user clearly to open PowerPoint and launch the **PowerPoint Live** sidebar from the **Home** tab.
2. **Inspect Context Before Editing**:
   - Call `ppt_get_deck_overview` to see slide count, titles, IDs, table counts, and the currently selected slide(s).
   - Call `ppt_get_selection` when the user says "these selected shapes" / "the highlighted text" to identify exact selected `shapeId`s and selected text.
   - Call `ppt_get_slide_detail` on the target slide(s) to obtain exact `shapeId`s, text content, native `table` matrices, grouped `children`, positions, and dimensions.
   - Call `ppt_get_slide_image` to visually inspect a rendered PNG screenshot of the slide (for overflow, overlap, or visual polish checks — both before and after major edits!).
   - Call `ppt_inspect_slide_ooxml` when you need the deck's real corporate theme color palette, major/minor fonts, exact slide dimensions, speaker notes, or underlying native chart data series.
   - Call `ppt_read_table` when you need exact 2D `rows` data for specific or all tables on a slide.
   - Call `ppt_get_masters` before creating new slides so you can match existing corporate slide masters and layouts.

## Choosing the Right Editing Strategy

### Strategy A: Surgical In-Place Edits (Preserve Exact Formatting)
Use direct Office.js tools (coordinates in **points**, 1 in = 72 pt; all shape mutation tools work on both top-level and grouped child shapes):
- `ppt_update_shape_text`: Replace full text or apply uniform font styling on a specific `shapeId`.
- `ppt_format_text_range`: Format a specific substring (`start`, `length`) with bold/italic/underline/color/size, toggle bullets, or adjust horizontal/vertical alignment without destroying surrounding run formatting.
- `ppt_update_shape_style`: Modify fill color/transparency/clear, border color/weight/dashStyle/transparency, or rotation (`PowerPointApi 1.10+`) in place.
- `ppt_set_shape_zorder`: Reorder layering (`bringToFront`, `sendToBack`, `bringForward`, `sendBackward`).
- `ppt_update_table_cells` / `ppt_add_table`: Batch-update cells (`row`, `col`, `text`, 0-based) or insert a new native editable table.
- `ppt_update_shape_geometry`: Move or resize a shape (`left`, `top`, `width`, `height` in points).
- `ppt_add_textbox` / `ppt_add_shape` / `ppt_add_line` / `ppt_add_image`: Add callout boxes, geometric shapes, connector lines, or local/Base64 images directly onto an existing slide.
- `ppt_group_shapes`: Group 2+ shapes into a native PowerPoint group (`operation: "group"`, `shapeIds`, optional `name`) or ungroup an existing group (`operation: "ungroup"`, `shapeId`).
- `ppt_delete_shape`: Remove redundant or obsolete elements only when clearly requested or redundant.
- `ppt_manage_slide`: Add a blank/layout slide, `duplicate` a slide losslessly, `apply_layout`, select, reorder (`move`), or delete a slide.

### Strategy B: Template-Aware Rich Slide Creation (`ppt_insert_rich_slides`)
Use `ppt_insert_rich_slides` whenever the user asks to:
- Build one or more new structured slides (multi-column cards, comparison tables, KPI grids, native bar/line/pie charts, timelines, executive summaries) or high-craft `layoutPreset: "custom"` editorial slides with `backgroundGradient`, `fillGradient`, multi-run `paragraphs`, rounded/cropped `kind: "image"`, and native `<p:grpSp>` `kind: "group"` clusters (note: `elements` coordinates are in **inches**, `13.333 × 7.5` for 16:9).
- Redesign a messy slide from scratch into a crisp visual layout (use `replaceSlideId` when explicitly asked to replace an existing slide in place).

Set `formatting: "UseDestinationTheme"` by default so inserted slides automatically inherit the active presentation's corporate theme, fonts, and color palette while remaining 100% native and editable in PowerPoint. Pass `afterSlideId` (or `insertAtStart: true`) to control placement, and call `ppt_get_slide_image` afterward to visually verify zero overflow or overlap.

## Presentation Craft Standards

- **Zero Text Overflow**: Keep slide titles under 12 words, bullets concise (max 4–6 bullets per column, ≤ 15 words each), and leave generous margins (`>= 0.5 in` / `36 pt`).
- **Native Editable Objects Only**: Never flatten text or tables into static raster images when native PowerPoint text frames, tables, shapes, or charts can represent them.
- **Non-Destructive by Default**: Unless the user explicitly asks to delete slides or overwrite the whole deck, limit edits to the selected slide(s) or insert new slides alongside existing ones so the user can review and undo effortlessly (`Ctrl+Z` / `Cmd+Z`).
- **Confirm What Changed**: After applying changes, concisely report which slide numbers/IDs were updated or inserted so the user can immediately verify them in PowerPoint.
