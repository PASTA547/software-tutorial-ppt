# software-tutorial-ppt

[English](README.md) · [技能入口](SKILL.md)

![Agent Skill](https://img.shields.io/badge/Agent-Skill-162B50)
[![License: MIT](https://img.shields.io/badge/License-MIT-F5CB1E)](LICENSE)
![Cross-Agent](https://img.shields.io/badge/Cross--Agent-6_hosts-162B50)

制作零基础学生能照着操作的可编辑 PowerPoint 课件。从学生拿到的原始数据开始，
在教学软件里实际完成处理，把完整窗口截图和每一步操作并列呈现，最后核对成品。

## 案例预览

[下载 73 页 ArcGIS 10.8 + PowerPoint 实操课件](examples/arcgis_study_area_demo/ArcGIS10.8_StudyArea_Tutorial_Demo.pptx?raw=true) ·
[阅读案例说明](references/case_study_arcgis_study_area.md)

| 封面 | 课程总览 |
| --- | --- |
| ![第 1 页，研究区概况图实操教程封面](examples/arcgis_study_area_demo/previews/slide_01_cover.png) | ![第 2 页，课程目标与河南省三联图预览](examples/arcgis_study_area_demo/previews/slide_02_overview.png) |
| **S18 · 土地利用重分类** | **河南省三联成图** |
| ![第 27 页，带红框编号的 Reclassify 工具对话框](examples/arcgis_study_area_demo/previews/slide_27_reclassify_step.png) | ![第 69 页，区位图、高程图和土地利用图最终成果](examples/arcgis_study_area_demo/previews/slide_69_final_composite.png) |

## 工作流程

```mermaid
flowchart LR
    A["Grill-Me 需求澄清"] --> B["软件内实操与 Win32/UIA 截图"]
    B --> C["编写逐步操作说明"]
    C --> D["套用模板生成 PPTX"]
    D --> E["逐页渲染与检查"]
```

适用于 ArcMap、QGIS、ENVI、Origin、SPSS、Excel、RStudio 和 PowerPoint
等软件的实操教学。教学软件负责处理原始数据，配套脚本负责截图、加注、组装
课件和导出检查图。

## 为什么禁用低速视觉点击

| 环节 | 蓝色鼠标光晕式视觉操作 | Win32/UIA 确定性操作与软件原生排版 API |
| --- | --- | --- |
| 控件定位 | 依靠视觉判断，每次点击都重新操作 | 查询句柄、自动化选择器和屏幕像素坐标 |
| 执行节奏 | 一轮一次点击 | 批量执行，在对话框和输出节点核验状态 |
| 截图识别 | 其他应用可能覆盖目标窗口 | 最大化窗口并校验前台进程 PID |
| 布局微调 | 反复拖拽对齐 | 软件内完成原始数据处理后，用原生 API 微调 |

具体操作见[确定性 GUI 自动化指南](references/deterministic_gui_automation.md)。

## 安装到 Agent

在使用技能的项目中运行以下命令。通过 `-a` 选择 Agent，可重复添加该参数：

```sh
npx skills add PASTA547/software-tutorial-ppt --skill software-tutorial-ppt -a codex
```

| Agent | `-a` 参数值 |
| --- | --- |
| Antigravity | `antigravity` |
| Claude Code | `claude-code` |
| Codex CLI | `codex` |
| Cursor | `cursor` |
| Gemini CLI | `gemini-cli` |
| OpenCode | `opencode` |

安装工具也接受干净的本地仓库副本路径。手动安装时，请把完整的
`software-tutorial-ppt` 目录放入 Agent 的技能目录，保留脚本、模板和文档的相对
位置。开启新会话后，可直接要求 Agent 使用该技能制作实操课件。安装参数和目录
见 [Skills CLI](https://github.com/vercel-labs/skills) 及
[Agent 目录说明](https://github.com/vercel-labs/skills/blob/main/docs/agents.md)。

## 命令行快速开始

在技能目录中执行以下命令。`uv` 会按脚本声明安装依赖。使用 Python 3.10+
时，可先运行 `python -m pip install "python-pptx>=1.0.2,<2" "Pillow>=10.1"`。
Windows 上的现场截图、GUI 操作和 PowerPoint COM 还需 `pywin32`。依赖安装后，
可用 `python` 替换 `uv run`。

```sh
uv run scripts/build_tutorial_ppt.py make-default-template --output _qa/default_academic_template.pptx
uv run scripts/annotate_shot.py self-test --output _qa/annotate_self_test.png
uv run scripts/build_tutorial_ppt.py validate-schema --content examples/minimal_demo/sample_deck_content.json --output _qa/minimal_schema.json
uv run scripts/build_tutorial_ppt.py build --content examples/minimal_demo/sample_deck_content.json --no-local-template --output _qa/minimal_demo.pptx
uv run scripts/build_tutorial_ppt.py export-qa --pptx _qa/minimal_demo.pptx --output-dir _qa/minimal_qa --contact-sheets
```

最小示例包含五页和两张合成演示图。Windows 可用桌面版 PowerPoint 导出检查图，
macOS 或 Linux 可用 LibreOffice 和 `pdftoppm`。实际渲染耗时取决于软件启动与导出
速度。中文课件建议安装微软雅黑或 Noto Sans CJK。编写自己的 JSON 时可查阅
[课件字段说明](references/deck_schema.md)。

## 在本地使用私有模板

模板查找顺序为命令行 `--template`，环境变量
`SOFTWARE_TUTORIAL_PPT_TEMPLATE` 指向的现有文件，
`~/.config/software-tutorial-ppt/local_template.pptx`，最后是
[仓库自带的学术模板](assets/default_academic_template.pptx)。高校或课题组的带标识
模板可以存放在用户目录内，或者通过环境变量指定。复现公开版本时可使用
`--no-local-template` 直接选择仓库自带模板。

默认模板采用海军蓝配金色，无院校标志，提供可编辑的封面、章节过渡页和内容页。
默认选用 **1 / 2 / 3** 页，八页模板默认选用 **1 / 2 / 5** 页。可通过
`--cover-slide`、`--divider-slide` 和 `--content-slide` 调整页码。

## 许可

技能代码与文档采用 [MIT 许可](LICENSE)。案例中的软件界面截图与注明来源的
地图参考资料适用其原有权利和署名要求。
