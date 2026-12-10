---
trigger: model_decision
description: Guardrails for inspecting, editing, and generating slides inside a live Microsoft PowerPoint deck via PowerPoint Live MCP tools.
---

- Always inspect the target slide's shapes and IDs with `ppt_get_slide_detail` (and `ppt_get_selection` when the user refers to selected items) before calling any shape mutation tool (`ppt_update_shape_text`, `ppt_format_text_range`, `ppt_update_shape_style`, `ppt_set_shape_zorder`, `ppt_update_shape_geometry`, `ppt_update_table_cells`, `ppt_group_shapes`, `ppt_delete_shape`).
- Use `ppt_get_slide_image` after substantive layout edits or new slide insertions to visually verify zero text overflow, overlap, or contrast issues.
- When creating new multi-element slides with `ppt_insert_rich_slides`, default to `formatting: "UseDestinationTheme"` so the active deck's corporate master theme is preserved unless the user requests custom styling (`KeepSourceFormatting`).
- Never silently delete existing slides outside the user's explicit scope; prefer inserting revised slides next to the original when doing a major redesign.
- Keep all generated slides 100% native and editable (textboxes, shapes, native tables, native charts, native `<p:grpSp>` groups).
- Coordinate units: direct Office.js tools use **points** (`1 in = 72 pt`; 16:9 is `960 × 540 pt`, 4:3 is `720 × 540 pt`); `ppt_insert_rich_slides` `elements` use **inches** (`13.333 × 7.5 in` for 16:9).
