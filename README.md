# 生图模型制作可编辑 PPT

项目发起与维护者为 [marigold-adihua](https://github.com/marigold-adihua)。[原始仓库](https://github.com/marigold-adihua/ai-ppt-workflow) · [v0.2.0 发布版](https://github.com/marigold-adihua/ai-ppt-workflow/releases/tag/v0.2.0) · [MIT 许可证](LICENSE) · [开发沿革](docs/provenance.md)

一套面向科研汇报、竞赛答辩和项目路演的 PPT 制作工作流。它以用户提供的风格案例为参照，先设计完整页面，再将确认过的设计稿拆成文字、图片、图形等独立对象，交付可编辑的 PowerPoint。

## 工作流适合什么场景

每套演示稿都可以按用户提供的案例确定视觉风格。整页设计允许使用复杂主视觉、细致图解和高密度信息版式。交付的 PPTX 可以继续修改、替换配图，也可以作为同风格演示稿的复用模板。动画和页面切换由用户在 PowerPoint 中设置。

固定模板适合快速排出结构相近的页面，HTML 适合在浏览器中展示。本工作流适合对视觉还原、复杂构图和 PowerPoint 后续编辑都有要求的任务。逐页生图、图层拆分和渲染核对会增加制作时间，因此更适合值得投入时间打磨的高要求页面。

## 使用前准备

- **自备风格案例和展示资料。** 可以提交样例页、截图或模板，以及项目书、逐页大纲或上屏文案。
- **选择具有图像生成能力的 AI 环境。** 可在具备相关能力的 ChatGPT、Antigravity、豆包等环境中使用。需要运行本仓库脚本时，还要有能读写文件并执行命令的环境。整页设计和素材复原的效果会随模型与工具能力而变化。

> **关于 AI 内容策划**
>
> AI 拟定的叙事、页序和内容取舍未必适合你的汇报。你可以先定好大纲、页序和逐页文案，再交给工作流制作。也可以让 AI 先做初稿，审核后继续制作，拿到可编辑 PPTX 后自行改稿。

## 生图前必须确认的三项

| 确认项 | 用户已有安排 | 委托 AI 起草 |
| --- | --- | --- |
| 目标风格 | 指定风格或选定一张案例 | AI 分析用户提供的案例，说明将采用的配色、排版、字号层级和图像处理方式 |
| 总页数 | 给出总页数或页数上限 | AI 根据汇报时长和资料量建议具体页数，注明封面、目录等是否计入 |
| 逐页安排 | 提供页序、标题或逐页上屏文案 | AI 给出按页编号的策划，包括每页主题、核心信息和建议呈现方式 |

三项可以混合选择。AI 汇总成一份策划，在对话中请用户确认或提出修改。即使三项都由 AI 起草，也要等用户明确通过当前方案，才开始正式生图。生图完成后，用户再确认视觉稿是否可以进入拆解。

```mermaid
flowchart TB
    A[用户提供风格案例与展示资料] --> B[用户指定或 AI 拟定风格、总页数和逐页安排]
    B --> C{用户确认当前策划}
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

> 按 imagegen-ppt-workflow 的完整两阶段流程，分析我提供的风格案例与项目书。把目标风格、总页数和逐页安排发给我确认，通过后生成设计图。把整套设计图发给我看，经我确认后再拆解为可编辑 PPTX，并渲染逐页对照。

AI 助手按用户已定的内容制作，或根据资料主动拟定策划。仅使用命令行脚本时，操作者可在具备生图能力的环境中生成图片并导入。完整工作流默认从第一阶段开始。用户已明确提供最终设计图且只要求复原时，可从第二阶段的交接准备开始。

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
