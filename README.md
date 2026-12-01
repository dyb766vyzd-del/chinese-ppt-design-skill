# PPT Design Skill

把论文、项目材料和参考模板整理成可编辑的中文汇报 PPT。流程覆盖证据提炼、逐页大纲、版式选型、配图来源和成稿检查，适用于科研汇报、课题申报和项目复盘。

[查看制作示例](examples/mes-agent-report/demo.pptx) · [读案例材料与大纲](examples/mes-agent-report/outline.md) · [复制通用提示词](prompts/prompt-template.md)

![MES 质检工单汇报案例的八页预览](examples/mes-agent-report/preview.png)

## 四份原始 PPT 模板

[下载模板 0、1、2、3](https://github.com/dyb766vyzd-del/ppt-design-skill/releases/tag/v1.0.0)。Release 提供四份原始 PPTX，下载文件名 `template-0.pptx` 至 `template-3.pptx` 与原始模板编号相同。

## 使用

将 `SKILL.md`、`agents/`、`prompts/` 和 `references/` 置于个人 Skill 目录下同一个 `ppt-design-skill` 文件夹。上传内容材料和自己的参考 PPT，在支持 Skill 的环境中调用：

> 使用 $ppt-design-skill。根据我提供的项目材料，为技术评审制作一份八页、约七分钟的项目复盘。参考附件模板，保留可编辑图表和数据出处。

也可直接复制 [提示词](prompts/prompt-template.md)。参考模板随任务提供。版式说明来自四份参考稿的共性，案例视觉由公开素材和新制作的可编辑元素组成。

## 示例怎么复现

[案例说明](examples/mes-agent-report/source/case-brief.md)给出用例口径、受众和限制。[原始评估快照](examples/mes-agent-report/source/benchmark.json)包含逐用例结果以及代表性原始记录，可以对照上游 [MES Agent Lab](https://github.com/dyb766vyzd-del/mes-agent-lab) 的离线评估命令。

- 用 Skill 读取案例说明、评估数据和 [逐页大纲](examples/mes-agent-report/outline.md)，即可按相同证据复做。
- 在提供 `@oai/artifact-tool` 的 Node.js 环境运行 `node examples/mes-agent-report/build-deck.mjs build/demo.pptx` 可以复用示例排版。运行时仅提供模块入口路径时，可设置 `ARTIFACT_TOOL_MODULE` 为该入口的绝对路径。仓库自带可直接打开的 `demo.pptx`，其中的表格和图表可编辑。

## 设计选择

- **同一主题，不同页面结构。** 蓝色侧栏目录承接两章。三步流程用编号卡片，两个用例并排比较，评估用条形图，四种故障逐行列出。
- **结果跟着证据走。** 评估页数值来自快照。14 条合成用例中 3 条生成草稿、11 条转人工复核。示例标明离线评估范围，后续实测计划单独一页。

代码、原创提示词和示例文案使用 MIT 许可证。配图各自适用其原许可，见 [配图来源](examples/mes-agent-report/assets/ATTRIBUTION.md)。
