---
name: post-completion-audit
description: >-
  Spawn an independent blind evaluator subagent via invoke_subagent after completing a substantive
  implementation, refactor, experiment, or benchmark run to verify primary files, recompute
  metrics/statistics, uncover P0/P1/P2 defects, and surface its full reasoning chain and verdict
  before finalizing the reply. Use when the user asks to audit completed work with an independent
  agent, requests post-completion review ("拉agent审核", "拉一个agent来评估",
  "每次结束以后都拉一个agent来评估", "independent audit", "post-run review"), or activates
  mandatory end-of-task evaluation for the current conversation.
---

# Independent Post-Completion Audit

Run a blind, adversarial-yet-fair independent audit subagent after completing any substantive milestone before presenting final conclusions to the user.

## Core Rules

1. **Zero self-grading**: Never declare a complex implementation, refactor, or benchmark "verified" solely from your own summary. Spawn a separate subagent (`invoke_subagent`) with fresh context.
2. **Primary sources & neutral framing**: Give the auditor exact file paths, run directories, git diffs, and raw manifests/logs without leading/self-justifying bias — instruct it NOT to trust prior narrative summaries and to recompute key metrics independently.
3. **Read-only auditor & no recursion**: When using `TypeName: "self"`, explicitly instruct the auditor NOT to modify any project/workspace files (temporary analysis scripts belong only in `/tmp` or the scratch dir) and **NEVER** to spawn another recursive `post-completion-audit` subagent.
4. **Zero sugarcoating**: Surface the auditor's actual **Reasoning Chain**, **P0/P1/P2 Findings**, and **Verdict** directly to the user. Never omit or soften negative findings.
5. **Standing conversation rule & loop cap**: If the user requests this audit "after every completion in this conversation", treat it as a mandatory final gate before every subsequent milestone reply (skip only pure factual Q&A or mid-flight progress pings). Cap fix→re-audit sign-off loops at **1–2 rounds** before escalating remaining trade-offs to the user.

## Workflow

### Step 1: Identify Audit Scope
Collect the concrete primary artifacts produced by the just-completed work:
- Modified/created source and config file paths
- Verification outputs (test commands, build logs, exit codes)
- Experiment/benchmark output directories (manifests, CSVs, ledgers, session traces)
- Any hard user constraints (model allowlists, budget/cost limits, policy/security rules)

### Step 2: Launch Independent Auditor Subagent
Call `invoke_subagent` with:
- `TypeName`: `"self"` (needs read + command execution to inspect files and recompute numbers; use `"research"` only if no shell recomputation is needed)
- `Model`: `"inherit"`
- `Role`: `"Independent Post-Completion Auditor"` (or milestone-specific title)
- `Prompt`: Customize the prompt template in [references/audit-prompt-template.md](./references/audit-prompt-template.md) with the exact paths and constraints from Step 1.

Do **not** poll in a loop; end the turn or perform non-overlapping work until the subagent delivers its report.

### Step 3: Triage Findings Before Finalizing
Review the auditor's returned report:
- **P0 (Blocker / Correctness / Policy / Data Integrity)**: Fix immediately if clearly within scope and re-verify (or report the exact blocker honestly without claiming success).
- **P1 (Significant Flaw / Design Gap / Unverified Edge Case)**: Highlight prominently to the user with concrete remediation options.
- **P2 (Minor Polish / Low-Risk Tech Debt)**: Summarize briefly without clutter.

### Step 4: Deliver Transparent Report to User
Include in the user-facing response:
1. Clickable `file://` links to all audited primary files and reports.
2. A concise summary of the auditor's **independent reasoning process** (what it checked and recomputed).
3. The auditor's **quantified findings, P0/P1/P2 issues, and final verdict** verbatim in spirit (never spun).
4. Concrete next-step options if P0/P1 issues or strategic decisions remain.
