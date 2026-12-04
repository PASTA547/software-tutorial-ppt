# software-tutorial-ppt

[简体中文](README_zh.md) · [Skill instructions](SKILL.md)

![Agent Skill](https://img.shields.io/badge/Agent-Skill-162B50)
[![License: MIT](https://img.shields.io/badge/License-MIT-F5CB1E)](LICENSE)
![Cross-Agent](https://img.shields.io/badge/Cross--Agent-6_hosts-162B50)

Build editable PowerPoint lessons that beginners can follow from raw data
to a verified result. Teach the real software workflow, capture its full
windows, and put every essential action next to the screen students see.

## Showcase gallery

[Download the 73-slide ArcGIS 10.8 and PowerPoint tutorial](examples/arcgis_study_area_demo/ArcGIS10.8_StudyArea_Tutorial_Demo.pptx?raw=true) ·
[Read the case study](references/case_study_arcgis_study_area.md)

| Cover | Course overview |
| --- | --- |
| ![Slide 1, cover of the ArcGIS study-area tutorial](examples/arcgis_study_area_demo/previews/slide_01_cover.png) | ![Slide 2, course objectives and finished Henan map](examples/arcgis_study_area_demo/previews/slide_02_overview.png) |
| **S18 · Reclassify** | **Final Henan composite** |
| ![Slide 27, ArcMap Reclassify dialog with numbered red boxes](examples/arcgis_study_area_demo/previews/slide_27_reclassify_step.png) | ![Slide 69, finished locator, elevation, and land-use panels](examples/arcgis_study_area_demo/previews/slide_69_final_composite.png) |

## Workflow

```mermaid
flowchart LR
    A["Grill-Me Intake"] --> B["Authentic Software Execution + Win32/UIA Capture"]
    B --> C["Zero-Skip Copy"]
    C --> D["Template PPTX Build"]
    D --> E["Rendered Visual QA"]
```

The skill applies to practical tasks in ArcMap, QGIS, ENVI, Origin, SPSS,
Excel, RStudio, and PowerPoint. The target app processes the student data.
The scripts capture screens, annotate images, assemble the deck, and render
slides for review.

## Why the workflow forbids Vision Computer Use

| | Slow blue-halo Computer Use | Deterministic Win32/UIA and native layout APIs |
| --- | --- | --- |
| Control targeting | Visual guesses and a fresh turn per click | Inspectable handles, selectors, and physical coordinates |
| Run speed | Sequential one-click interactions | Batches with checks at dialog and output boundaries |
| Capture | A screenshot can include an accidental overlay | Maximized app with a foreground PID guard |
| Layout polish | Repeated manual nudging | Native layout APIs after the target app processes the raw inputs |

See the [automation guide](references/deterministic_gui_automation.md) for
the actual procedure.

## Install in your agent

From the project that will use the skill, choose one or more agents with `-a`:

```sh
npx skills add PASTA547/software-tutorial-ppt --skill software-tutorial-ppt -a codex
```

| Agent | Flag after `-a` |
| --- | --- |
| Antigravity | `antigravity` |
| Claude Code | `claude-code` |
| Codex CLI | `codex` |
| Cursor | `cursor` |
| Gemini CLI | `gemini-cli` |
| OpenCode | `opencode` |

The installer also accepts a path to a clean local clone. For a manual
install, place the whole `software-tutorial-ppt` directory in the agent's
skill directory so relative references and assets resolve. Start a new
agent session and ask it to use the skill for your hands-on tutorial.
See the [Skills CLI](https://github.com/vercel-labs/skills) and its
[agent directory reference](https://github.com/vercel-labs/skills/blob/main/docs/agents.md).

## Quick start

Run these commands from the skill folder. `uv` resolves the per-script
dependencies. For standard Python 3.10+, install `python-pptx` and `Pillow`
with `python -m pip install "python-pptx>=1.0.2,<2" "Pillow>=10.1"`.
Install `pywin32` on Windows for live capture, GUI control, and PowerPoint
COM. Then replace `uv run` with `python`.

```sh
uv run scripts/build_tutorial_ppt.py make-default-template --output _qa/default_academic_template.pptx
uv run scripts/annotate_shot.py self-test --output _qa/annotate_self_test.png
uv run scripts/build_tutorial_ppt.py validate-schema --content examples/minimal_demo/sample_deck_content.json --output _qa/minimal_schema.json
uv run scripts/build_tutorial_ppt.py build --content examples/minimal_demo/sample_deck_content.json --no-local-template --output _qa/minimal_demo.pptx
uv run scripts/build_tutorial_ppt.py export-qa --pptx _qa/minimal_demo.pptx --output-dir _qa/minimal_qa --contact-sheets
```

The minimal demo has five slides and two synthetic images. The last
command uses desktop PowerPoint on Windows or LibreOffice and `pdftoppm`
on macOS/Linux. Rendering time depends on the renderer and its startup.
For Chinese decks, install a CJK font such as Microsoft YaHei or Noto Sans
CJK for consistent rendering. See the [deck schema](references/deck_schema.md)
when authoring your own input.

## Keep a private template local

The builder checks `--template`, then an existing file set by
`SOFTWARE_TUTORIAL_PPT_TEMPLATE`, then
`~/.config/software-tutorial-ppt/local_template.pptx`, then the
[bundled academic template](assets/default_academic_template.pptx).
Use the home-directory location or environment variable for branded
university and lab templates. Use `--no-local-template` to reproduce a
public deck from the bundled navy-and-gold template.

The default template has editable cover, divider, and content archetypes
and no institution logos. The default mapping is **1 / 2 / 3**, or
**1 / 2 / 5** for an eight-slide template. Use `--cover-slide`,
`--divider-slide`, and `--content-slide` to choose other archetypes.

## License

The skill code and documentation use the [MIT License](LICENSE).
The showcase contains software interface captures and attributed map
reference material. Their original rights and attribution apply.
