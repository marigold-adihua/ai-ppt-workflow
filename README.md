# 生图模型制作可编辑 PPT

一套从项目资料到完整视觉设计、再到可编辑 PowerPoint 的两阶段工作流。只需提交参考风格图片和 PPT 展示内容，就可以从第一阶段开始。Codex 负责阅读资料、规划整套页数和逐页内容、调用生图模型制作页面设计图，继而执行第二阶段拆解复原。

开始前请自备想要模仿的 PPT 风格案例，例如样例页、截图或模板，并准备项目书或上屏资料。

```mermaid
flowchart TB
    A[参考风格图 + 项目书 / 展示资料] --> B[阶段一：确定页数、叙事、风格与逐页内容]
    B --> C{人工核验策划}
    C -- 修改 --> B
    C -- 通过 --> D[逐页调用生图模型，生成完整页面设计图]
    D --> E{用户看图后是否满意}
    E -- 提出修改意见 --> D
    E -- 确认整套设计图 --> F[阶段二：逐页分析、拆解、独立生成资产]
    F --> G[组装可编辑单页与合并 PPTX]
    G --> H[渲染并逐页对照设计图]
    H -- 有偏差 --> F
    H -- 通过 --> I[可编辑 PPTX 与预览]
```

## 第一阶段 · PPT 内容策划与视觉设计

输入目标风格样图和项目资料。基于听众、展示目的、时间或篇幅限制，确定页数、页面比例、叙事顺序与统一视觉风格，并为每页给出真实资料支撑的完整上屏文字、构图、主视觉及证据位置。

将整套策划提交人工核验。获得通过后调用生图模型，按获准策划逐页生成完整设计图。每页图片保留实际使用的提示词、模型和来源，并核对构图、风格、内容。阶段一的交付物为整套策划、逐页完整设计图、设计图画廊、单页视觉稿 PPTX 及版本交接记录。

## 第二阶段 · 可编辑 PPT 实现

以第一阶段的每张完整设计图为直接参考，识别并拆解成完整背景、独立主体、原生文字、矢量图标、框体和真实证据图。重新生成完整背景及遮挡区域，对图标和框体独立矢量化，原生重建主要文字，再分层组装。

输出每页可编辑 PPTX 和合并版本。渲染实际交付文件，与第一阶段设计图逐页对照、修正偏差，保留独立素材和验收记录。

## 用 Codex 执行

在仓库目录启动 Codex，参考 [Skill 入口](skills/imagegen-ppt-workflow/SKILL.md)。将参考图和资料放入项目目录后，可直接提出如下要求：

> 按 imagegen-ppt-workflow 的完整两阶段流程，分析我提供的参考风格图与项目书，规划整套 PPT 的页数、叙事、风格及每页上屏稿。策划提交我审核，收到通过后调用生图模型生成全部页面设计图。完成第一阶段交接，再拆解复原为可编辑 PPTX，并渲染逐页对照。

Codex 应主动完成策划和生图工作。仅当使用单独的命令行工具而没有支持图像生成的 agent 时，才需要操作者自行调用模型。完整工作流默认从第一阶段开始。用户已明确提供最终设计图且只要求复原时，可从第二阶段的交接准备开始。

## 命令行与产物

需要 Node.js 20.9+、Python 3.9+。脚本提供策划审阅、阶段关卡、逐页提示词、设计图登记、PPTX 组装和对照工具。图像由可用的生图模型生成，脚本不内置模型 API 或密钥。

### 第一阶段

```bash
npm install
python scripts/workflow.py init work/my-deck
```

将资料及参考图存入 `inputs/`，由 Codex 根据实际资料生成 `plan.json`。初始模板只提供字段结构。`review` 会输出可阅读的 `build/plan-review.md` 以及绑定具体策划和输入文件的摘要。审稿人核对后批准当前摘要。

```bash
python scripts/workflow.py review work/my-deck
python scripts/workflow.py approve work/my-deck --reviewer "审稿人姓名" --digest "审阅时显示的完整摘要"
python scripts/workflow.py prompts work/my-deck
```

根据 `build/prompts/` 的各页提示词，携带实际参考图调用生图模型，将最终选定的原始输出保存为 `design/S01.png` 等文件。每完成一页，登记实际模型与提示词。`--model` 与 `--prompt` 应填写实际使用值。

```bash
python scripts/workflow.py record-design work/my-deck --slide S01 --prompt build/prompts/S01.md --model "实际模型名称"
python scripts/workflow.py review-design work/my-deck
python scripts/workflow.py approve-design work/my-deck --reviewer "审稿人姓名" --digest "用户确认的图稿摘要"
python scripts/workflow.py handoff work/my-deck
```

`review-design` 生成画廊和图稿摘要。请用户查看设计图并确认满意程度。用户可以指出具体页面和问题、描述想要的结果或追加案例，按反馈迭代后再次确认。用户明确同意当前整套图后再运行 `approve-design` 和 `handoff`。交接产物含 `design/handoff.json`、画廊和 `build/drafts/` 下的单页 PPTX。

### 第二阶段

```bash
python scripts/workflow.py check work/my-deck --stage rebuild
```

读取交接文件及第一阶段设计图，填写独立素材与 `layers.json`（每页填 `designSha256`），随后组装和检查。

```bash
python scripts/workflow.py build work/my-deck --mode final
python scripts/workflow.py verify work/my-deck
```

`build --mode final` 生成 `build/editable/` 单页文件和 `build/deck.pptx`。调试某一页可加 `--slide S01`。Windows 安装 PowerPoint 后可以渲染最终文件：

```powershell
pwsh -File scripts/render-powerpoint.ps1 -Deck work/my-deck/build/deck.pptx -OutputDir work/my-deck/build/rendered
python scripts/workflow.py compare work/my-deck
```

打开 `build/compare.html` 逐页对照设计图与渲染图，记录修改和结果。在其他环境中，可使用支持 PPTX 的渲染器，按页编号将 PNG 保存至 `build/rendered/`。

更多细节见[制作操作手册](docs/workflow.md)和[生图提示词](docs/prompts.md)。运行 `python scripts/smoke.py` 可验证完整两阶段流程。Windows 上可加 `--powerpoint` 实际渲染虚构示例。示例使用程序生成的测试图片，不代表生图质量验收。

## 许可证

仓库代码与自制示例按 [MIT](LICENSE) 发布。项目资料、用户参考图和实际演示稿保存在本地 `work/`。
