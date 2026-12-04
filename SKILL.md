---
name: software-tutorial-ppt
description: >-
  Creates beginner-friendly, zero-skip, step-by-step hands-on software tutorial
  PowerPoint decks (e.g., ArcGIS/ArcMap, QGIS, ENVI, Origin, SPSS, Excel,
  RStudio, PowerPoint) from user-supplied raw student data and a target outcome
  reference image or spec. Runs a structured "grill-me" clarification interview
  when requirements are ambiguous, enforces authentic data processing inside the
  target desktop software (never faking outputs with code), drives GUIs via fast
  deterministic Win32/UIA control coordinates plus optional software-native
  layout APIs (strictly forbidding slow Vision Computer Use), captures full-window
  red-box annotated screenshots, authors zero-skip micro-step instructions, and
  builds and visually QAs a template-driven PPTX deck.
metadata:
  version: "1.0.0"
  license: "MIT"
  compatibility: "Antigravity, Claude Code, Codex CLI, Cursor, Gemini CLI, OpenCode"
---

# Hands-on software tutorial PowerPoint

## Overview

Use this skill for a practical lesson a learner can reproduce from raw inputs
in the named software. Deliver an editable PPTX, full-window evidence of
the essential dialogs, and a finished result the learner can compare with theirs.
Use a separate lecture or paper-summary workflow for conceptual teaching slides.

The build and annotation tools work from files. Live desktop capture and
Win32 driving require an interactive Windows session with the teaching
software and its required extensions installed.

## Non-negotiable core rules

### 1. Grill-me intake before acting

Confirm the workflow to teach, the reference outcome or exact output
specification, and the raw data students will receive. If any of these are
unclear or missing, use the [intake interview](references/grill_me_intake.md)
before running the tutorial. Skip questions already answered in the brief.

### 2. Process the raw data in the teaching software

Start from the same inputs the class will open. Use the target application's
actual tools to create each intermediate and final result. Standalone scripts
must never pre-generate clipped, classified, analyzed, or otherwise derived
student outputs. Check the output and tool status before proceeding.

### 3. Drive the GUI deterministically

**Generic slow Vision Computer Use is prohibited.** Never run blue mouse
halo automation or one-click-per-turn vision loops. Use
`scripts/win_gui_helper.py`, Win32 control handles and measured coordinates,
or `pywinauto` UIA and `win32gui` for controls the helper cannot enumerate.
Batch verified actions and wait for observable state changes.

Use software-native layout APIs such as `arcpy.mapping`, PyQGIS layout APIs,
or Office COM only for fine styling, alignment, and layout after authentic
raw-data processing in the teaching software. See
[deterministic GUI automation](references/deterministic_gui_automation.md).

### 4. Capture full windows and write every intermediate action

Capture the full maximized teaching application, including its menus,
toolbars, panes, and visible dialogs. Guard foreground PID before each
capture. Keep the uncropped raw frame and a separate annotated copy.
Use 5 px `#E52521` red boxes and numbered badges offset from field contents.

Use the exact software labels. Document each menu, submenu, field, value,
confirmation, and observable result a first-time learner needs. Match text
callouts to the corresponding screenshot badges. See
[zero-skip copy and layout](references/zero_skip_copy_and_layout.md).

### 5. Follow the template and inspect rendered slides

Resolve the explicit or uploaded template first, then the environment
override, then the private local template, then the bundled academic template.
Preserve the selected archetypes and leave room for the lesson content.
Use the bundled template explicitly when preparing a public example.

Run `export-qa` and inspect all rendered slides for overflow, clipping,
backdrop collisions, and unreadable screenshots. Fix the source JSON,
template mapping, or screenshot placement and render again.

## Phase 1 · Intake and alignment

1. Identify the supported software version, UI language, required license
   or extension, and the learner's starting skill level.
2. Confirm the exact raw files and the final reference or acceptance criteria.
3. Record required file names, units, dimensions, and export format or DPI.
4. Resolve the template and confirm the requested deliverables and destination.
5. Identify the checkpoints that need a screenshot or result preview.

When the supplied screen and reference use different versions, verify the
labels against the installed version and keep the taught path coherent.

## Phase 2 · Prepare a clean workspace

Use a short ASCII workspace, for example `C:\Tutorial_Workspace\` on Windows
or `./workspace/` elsewhere. Keep an untouched source copy and perform
the lesson in a dedicated working copy. Preserve required sidecar files and
confirm the source datasets open in the target app.

Keep raw inputs, in-app outputs, raw captures, annotated captures, and QA
exports in separate folders. A useful layout is:

```text
workspace/
  raw/
  outputs/
  screenshots/raw/
  screenshots/annotated/
  deck_content.json
  _qa/
```

Check any extension dependencies before starting the capture pass.
Confirm the target window handle and the display's physical pixel geometry.

## Phase 3 · Execute and capture

1. Launch the target app and maximize its main window. Record its PID and HWND.
2. Inspect controls using Win32. Use UIA when a ribbon, browser-hosted pane,
   or custom control lacks a usable HWND.
3. Start with the first student-facing input. Batch deterministic clicks and
   Unicode pastes and check dialog or result state after each batch.
4. For each checkpoint, capture the full app while the dialog or result is
   visible. Name the paired raw and annotated images with the same step ID,
   such as `S01_open_data.png`.
5. Read the saved frame at full resolution. Verify the complete title bar,
   panes, field values, buttons, and state needed to continue the lesson.
6. Verify each output inside the application and spot-check the final export
   against the agreed result before writing the closing slide.

Keep the parent app guarded while photographing owned dialogs. If a workflow
or secure system dialog needs human input, pause at that exact state.

## Phase 4 · Author the deck JSON

1. Open with the lesson title and the authentic final outcome, if available.
2. Group the workflow into meaningful modules in execution order.
3. Put one coherent transaction on each operation slide. Include all actions
   required to move from the previous visible state to the next checkpoint.
4. Use `S01`, `S02`, and onward. Use `①` through `⑤` for movements that
   correspond to red screenshot badges.
5. Add a short recovery or verification tip when it helps the learner.
6. End with the required files and the checks a learner should perform.

Build from [the deck schema](references/deck_schema.md). Keep image paths
relative to the JSON directory or supply `--base-dir`. Review any public
screenshots at full size for exposed personal details and local paths.

## Phase 5 · Build and review

Run schema validation first. Address any error before building. Choose
the archetypes by their one-based slide numbers when the template order
differs from the default mapping.

Export a PNG of every slide and generate 3×3 contact sheets for long decks.
Review the contact sheets for continuity, layout shifts, and duplicated
images. Open each slide at presentation size to check full-width titles,
text boxes, tables, screenshot edges, badge pairing, and final exports.
Check the QA summary and verify that the presentation opens cleanly.

Deliver the final PPTX and any other requested artifacts. Keep QA scratch
files and private template material out of public deliverables.

## Utility commands

Use `uv run` from the skill folder. With dependencies installed, use
`python` in place of `uv run`.

```sh
uv run scripts/win_gui_helper.py list-windows --output _qa/windows.json
uv run scripts/win_gui_helper.py guard-window --hwnd 0x12345 --output _qa/target.json
uv run scripts/win_gui_helper.py inspect-controls --hwnd 0x12345 --output _qa/controls.json
uv run scripts/annotate_shot.py capture --hwnd 0x12345 --require-foreground --raw-output _qa/raw.png --output _qa/S01.png --box 1 200 140 510 190
uv run scripts/build_tutorial_ppt.py make-default-template --output _qa/default_template.pptx
uv run scripts/build_tutorial_ppt.py validate-schema --content deck_content.json --output _qa/schema.json
uv run scripts/build_tutorial_ppt.py build --content deck_content.json --output tutorial.pptx
uv run scripts/build_tutorial_ppt.py export-qa --pptx tutorial.pptx --output-dir _qa/rendered --contact-sheets
```

Use `--no-local-template` for a reproducible bundled-template build.
See [the minimal example](examples/minimal_demo/sample_deck_content.json)
for a runnable five-slide input.

## References

- [Intake interview](references/grill_me_intake.md) for missing inputs and outcome decisions.
- [Deterministic GUI automation](references/deterministic_gui_automation.md) for driving windows and capturing evidence.
- [Zero-skip copy and layout](references/zero_skip_copy_and_layout.md) for paired screenshots, instructions, and slide review.
- [Deck schema](references/deck_schema.md) for JSON fields, aliases, and archetype mapping.
- [ArcGIS study-area case study](references/case_study_arcgis_study_area.md) for a complete classroom workflow.
- [Examples](examples/) for runnable input and the 73-slide flagship deck.

## Common mistakes

| Mistake | Correction |
| --- | --- |
| Blue-halo Vision Computer Use burns time on each click | Inspect UI controls and batch Win32 or UIA actions. |
| Another application covers the maximized target | Check visibility and foreground PID before capture, then inspect the saved frame. |
| Sending Escape dismisses the active dialog or aborts a tool | Verify state and choose the explicit button for the intended action. |
| Pre-generating derived student outputs via a script | Run the actual teaching-software tools from the student-facing raw inputs. |
| A legacy GIS tool breaks on Chinese or long paths | Move the working copy to a short ASCII path and reconnect it in the app. |
| The map export defaults to screen resolution | Set and verify 300 DPI when the publication spec calls for it. |
