# ai-ppt-workflow 开发沿革

项目由 marigold-adihua 发起和维护，使用 Codex 协助开发和验证。工作流的定位、样稿范围、策划与视觉确认要求由维护者提出或确认。此记录根据现存 Git 提交和本地试做资料整理。

## 公开提交记录

| 日期 | 开发内容 | 对应提交 |
| --- | --- | --- |
| 2026-12-17 | 建立从风格参考和展示资料到可编辑 PPTX 的流程，加入策划核验、组装脚本、模板和虚构示例。 | [`af4ddfe`](https://github.com/marigold-adihua/ai-ppt-workflow/commit/af4ddfeffa69028c7f097fa2317cf2d35a3354f8) |
| 2026-12-18 | 将逐页策划和整页设计图明确为独立阶段，登记实际生图结果和提示词，再将设计图交给拆解阶段。 | [`77f7054`](https://github.com/marigold-adihua/ai-ppt-workflow/commit/77f7054505364cdbd574c8c3323c4a30d2bd70a7) |
| 2026-12-20 | 把看图确认加入工作流和命令行校验，将确认绑定到当前图稿和提示词版本。同一提交加入 MIT 许可证。 | [`eaea022`](https://github.com/marigold-adihua/ai-ppt-workflow/commit/eaea0228015b3c6132a3dafa4b95e4c41c27c65f) |
| 2026-12-20 | 将“用户先定内容”与“AI 起草策划”写为两种入口，说明使用场景、模型能力和制作成本。 | [`35bb15a`](https://github.com/marigold-adihua/ai-ppt-workflow/commit/35bb15aa96431abfdde4dfbadb34350e80ca7d4c) |
| 2026-12-20 | 明确要求在正式生图前，和用户确认目标风格、总页数和逐页安排。三项均允许由用户指定或由 AI 根据资料拟定。 | [`7a7bac3`](https://github.com/marigold-adihua/ai-ppt-workflow/commit/7a7bac39b14b2eeadbd0d6251e759b929fec2658) |

日期为 Git 提交所记录的本地日期。发布版本所对应的提交与发布时间见 [GitHub Release](https://github.com/marigold-adihua/ai-ppt-workflow/releases/tag/v0.2.0)。

## 两次确认如何形成

- **看图后确认。** 首轮三种风格的试做封面出图后，维护者认为审美、信息量和设计感均需加强。经过沟通，重新确认了六页策划，为三组加入摄影分层、建筑图解和产品换图案例。维护者从生成结果中选定了要复原的页面。由此明确将生图前的策划核验与看图后的视觉确认分开，并要求图稿变更后再次确认。
- **生图前确认。** 维护者随后明确提出，目标风格、总页数和逐页安排既可以由用户指定，也可以让 AI 根据案例与资料拟定，但与用户对齐的交互必须发生。Skill 和操作手册因此加入三项策划清单及明确确认要求。

## AI 辅助与项目试做

Codex 协助撰写策划、提示词、文档和脚本，调用 ImageGen 生成设计图和补绘素材，并将确认的页面复原为 PowerPoint。维护者提供风格参考、审阅方案、指出不足、确认迭代方向，并选择需要复原的页面。实作中使用 PowerPoint 渲染对照，并在临时副本中试改文字和移动独立图片。

试做原图、首轮策划、补绘提示词、可编辑稿及验收记录保存在本地项目目录。公开分发包包含源代码、Skill、文档、模板、虚构示例和 MIT 许可证。
