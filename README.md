# 生图模型制作可编辑 PPT

从目标风格样图与项目书出发，先锁定逐页内容，再用生图模型逐页做视觉稿，拆成独立资产，并组装为可编辑 PowerPoint。流程和提示词可独立使用，也提供 Codex Skill、版本核验和组装脚本。

| 步骤 | 怎么做 | 产物 |
| --- | --- | --- |
| 1. 投喂目标风格样品 | 给参考图注明版式、色彩、材质或字体用途。提炼可复用风格与禁用元素 | `plan.json` 的 `style`、`references` |
| 2. 根据文档规划每页内容 | 从文档或项目书提炼每页结论、确认稿文字和证据定位。暂不确定的数据列为待核验 | `plan.json` 的 `sources`、`slides` |
| 3. 人工核验后生成单页 PPT | 人工确认当前版本后，一页一图生成视觉稿，再为每张图输出单页视觉稿 PPTX | `approval.json`、逐页设计图、`build/drafts/` |
| 4. 拆解并重建 | 模型重新生成完整背景和被遮挡处，分别制作文字、SVG 图标和框体，记录位置、叠放顺序和来源 | `layers.json`、独立素材 |
| 5. 组装并验收 | 先导出可编辑单页，再导出合并稿。渲染实际 PPTX，与设计图逐页对照，定位修改后复查 | `build/editable/`、`build/deck.pptx`、渲染和对照页 |

详见[制作操作手册](docs/workflow.md)和[生图提示词](docs/prompts.md)。Codex 可直接读取 [`SKILL.md`](skills/imagegen-ppt-workflow/SKILL.md) 执行。默认只有原稿审批准入，视觉验收记录在交付阶段填写。

## 本地运行

需要 Node.js 20.9+、Python 3.9+。在可用的生图模型中生成素材并保存实际输出；脚本负责流程记录与 PPTX 组装。

```bash
npm install
python scripts/workflow.py init work/my-deck
```

填好 `work/my-deck/plan.json`，并将样图与源文档放入该项目目录。审稿人检查 `review` 输出并确认当前摘要后执行 `approve`。下面的摘要和姓名换成实际值。

```bash
python scripts/workflow.py review work/my-deck
python scripts/workflow.py approve work/my-deck --reviewer "审稿人姓名" --digest "审阅时显示的完整摘要"
python scripts/workflow.py check work/my-deck --stage generate
```

`check` 是生图前的关卡。按 `plan.json` 指定位置逐页保存视觉稿后，依次生成单页视觉稿 PPTX、填写拆解清单、组装成品。

```bash
python scripts/workflow.py build work/my-deck --mode draft
python scripts/workflow.py build work/my-deck --mode final
python scripts/workflow.py verify work/my-deck
```

调试某一页时，`build` 可加 `--slide S01`。全部页面就绪后运行全量 `final` 生成合并稿。Windows 安装 PowerPoint 时，可从仓库目录渲染实际文件并生成本地对照页。

```powershell
pwsh -File scripts/render-powerpoint.ps1 -Deck work/my-deck/build/deck.pptx -OutputDir work/my-deck/build/rendered
python scripts/workflow.py compare work/my-deck
```

用浏览器打开 `work/my-deck/build/compare.html`，逐页检查。在没有 PowerPoint 的环境中，可以用其他能打开 PPTX 的渲染器，把按页编号的 PNG 放到 `build/rendered/`。

运行 `python scripts/smoke.py` 可用仓库内的虚构示例验证流程。Windows 上安装 PowerPoint 后，可加 `--powerpoint` 在验证中实际渲染双页示例。示例由代码生成测试用图片，实际项目需要提供生图模型输出和人工核验。
