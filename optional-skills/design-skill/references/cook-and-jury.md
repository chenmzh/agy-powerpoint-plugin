# Cook Loop & Blind Jury Visual QA Protocol (Lane D)

## 1. Blind Evaluation Rule
Authoring agents inflate self-scores by `+1.0 to +1.8` because they judge intent instead of rendered pixels. Every formal score MUST use a fresh, zero-context AGY `invoke_subagent` receiving ONLY:
- Desktop (`1280×800`), mobile (`390×700`), and reduced-motion PNG screenshots
- Side-by-side reference comparisons (when matching references)
- `qa_harness.mjs` JSON telemetry + rubric below
**NEVER** pass source code, `DESIGN.md`, author rationale, prior scorecards (anchoring bias), or calibration offsets.

## 2. Persistent State Ledger (`cook/`)
| Path | Contents |
| :--- | :--- |
| `cook/BRIEF.md` | Deliverable, numeric bar per dimension, round/time cap, rules (written once). |
| `cook/SHOTS.md` | Per-reference camera framing, lighting direction, palette anchors, materials, timings. |
| `cook/ROUNDS.md` | Append-only log: focus, surgical change, telemetry, calibrated scores, keep/rollback. |
| `cook/refs/` & `cook/stills/rNN/` | Reference images (`R01.png`) and round `NN` captured stills. |

## 3. Evidence-Only Rubric (Start Every Category at 6.0 / 10)
Every point above or below `6.0` MUST cite a screenshot file or telemetry field:
- **Design (40%)**: Visual POV, lighting/material believability, type scale/contrast, negative space, poster-grade still.
- **Usability (30%)**: 3s clarity, focus rings, genuine 390px mobile composition, 0 overflow, legibility over optics/3D.
- **Creativity (20%)**: One unforgettable signature moment, original subject-derived world, continuous transitions.
- **Content (10%)**: Honest domain copy, sharp assets, zero placeholder/fake-telemetry clutter.
- **Targets**: SOTD bar `>= 7.5` calibrated critic overall; reference match clears every dimension in `BRIEF.md`.

## 4. Autonomous Cook Loop (Per Round)
1. **Pick ONE Focus**: Open user feedback first, else weakest dimension in weakest shot (depth over breadth).
2. **Surgical Fix & Capture**: Apply minimal reviewable change -> run `qa_harness.mjs` (use `--reuse-ws` across rounds for sub-second capture). Verify `allOk: true` before invoking critic.
3. **Blind Critic & Monotonic Rollback**: Spawn fresh `invoke_subagent`. Log to `cook/ROUNDS.md`. If errors/overflow appear or weighted score regresses `> 0.3` on a passing shot without compensating gain, revert hunk immediately.
4. **Stop Gate**: Stop ONLY when `allOk: true` AND every dimension clears `BRIEF.md` via fresh blind critic, OR hard round/time cap hits (report any unmet gaps plainly).

## 5. AGY Blind Critic Prompt Template
```text
You are a strict independent visual jury scoring rendered screenshots from evidence alone (no source code).
Inspect via read_file: Screenshots=[<paths>], QA_JSON=<metrics>, References=[<optional>].
Start Design(40%), Usability(30%), Creativity(20%), Content(10%) at 6.0/10; every delta must cite a PNG or metric.
Apply the Frozen Product Photograph Gate (call out muddy blurs, flat lighting, weak shadows, low contrast, broken 390px layout, AI tropes).
Output: (1) 1-sentence reading of the page, (2) weighted score table, (3) Top 3 fixes ranked by score gain with exact viewport + target + concrete numeric/material change.
```
