# 云协办公 AI 助手

在 Word、Excel、PPT 或 PDF 编辑器右下角点击 **AI 助手**。顶部显示当前文件、所在目录和你的文档权限。Excel 会同时显示工作表和选区。点击顶部的 **配置模型** 可选择服务端默认模型、本地 Ollama 或自带密钥的模型。

## 对话与上下文

助手默认打开 **对话**。向上滚动可回看最近 30 轮提问与答复。每轮标出专家、当时的 Excel 选区和变更状态。展开 **处理过程** 可检查读取和校验步骤。点击右上角的放大按钮可扩大阅读区域。

**上下文** 显示下次发送给当前模型的历史问答。最多携带最近 4 轮有效问答，每条最多 1500 字。停止或请求失败的对话不随下次请求发送。当前指令、文件信息和工具读取的资料另行提供。点击 **清空对话** 可以重新开始。

对话只保存在当前打开的文档会话内存中。关闭助手再打开可继续查看，刷新页面或重新打开文件后清除。关闭助手会停止进行中的请求，未确认的方案不会写入或恢复。切换专家可接续问答，调整 MCP 读取范围或「仅传表头」后，之前的记录仍可回看，后续请求不会携带它们。

## 在 Excel 中制作图表

例如，输入「帮我在利润表里多做几个图表」。助手会请求模型按实际数据提交多张图表，并在副本上校验。只收到进度说明或连续读取用尽 8 轮时，助手会追加一次只允许提交方案的请求。若未获得完整方案，会提示 **未执行**，可重试或补充数据范围。

默认先检查 **变更预览** 中的工作表、图表位置与数据范围，点击 **确认应用** 后才写入。点击 **放弃** 则保留原文档。应用后可以展开 **变更明细** 查看图表位置。单纯询问适合用哪类图表时可直接得到建议。

### 导出可编辑图表

在在线工作簿里选择 **导出 Excel**（Ctrl+Shift+E）。手动创建和 AI 插入的九种图表都会优先使用原生图表，保留工作表引用。打开下载的文件后，修改引用范围内的金额或公式，图表会随计算结果更新。新数据超出原范围时，可在 Excel 或 WPS 里使用「选择数据」调整范围。

导出会按金额的实际显示格式加宽过窄的列，并保留已有的合并区域。若数据源失效，导出提示会分别列出仅保留图片和未导出的数量。单独下载 PNG 仍会得到静态图片。旧文件里的图片没有数据源，需要从仍保留图表配置的在线工作簿重新导出。

## 专家库

点击 **专家库** 打开卡片网格。可以按名称、介绍或技能标签搜索，例如「环比」「交接」「转场」。点击卡片可多选，再点一次或点击底部标签的 × 即可移除。**恢复默认** 只保留该文件类型的默认专家。点击 **完成选择** 返回对话。如果取消全部勾选，返回后会自动使用默认专家。

同一模型会在一次任务中综合所选专家的方法，共享读取结果，给出一份回答或变更预览。例如，选中 **公式专家、差异分析专家、图表专家** 后输入「核对利润表的合计公式，对比本期和上期的变化，在利润表插入两张图表」。助手会记录这轮使用的专家。变更仍需预演，打开「自动应用」后低风险修改才可直接执行。当前文档权限、MCP 读取范围和「仅传表头」保持有效。

| 文件 | 专家 | 适用任务 | ID |
| --- | --- | --- | --- |
| Excel | Excel 专家 | 汇总、格式、看板 | `sheet` |
| Excel | 图表专家 | 选择图表类型和数据区域，一次制作多张图 | `charts` |
| Excel | 公式专家 | 检查相邻公式、错误引用、合计范围 | `formulas` |
| Excel | 数据清洗专家 | 核对重复记录、空值和格式，按要求清理 | `cleaning` |
| Excel | 差异分析专家 | 预算与实际、两期数据对照和差额公式 | `variance` |
| Word | Word 专家 | 摘要、目录和表格 | `word` |
| Word | 会议纪要专家 | 提取决议，整理分歧并追加跟进表 | `minutes` |
| Word | 文档润色专家 | 精简句子，保留原意，按要求局部修订 | `polish` |
| Word | 流程编写专家 | 编写操作步骤、检查点和交接条件 | `sop` |
| PPT | PPT 专家 | 逐页提纲、演讲备注、总结页 | `slide` |
| PPT | 演示策划专家 | 分析叙事顺序，拟写标题，补充决策页 | `story` |
| PPT | 演讲稿专家 | 分配时间，把口播稿和转场句写入备注 | `speaker` |
| PPT | 版式审查专家 | 根据元素坐标和尺寸提出对齐、遮挡与越界建议 | `layout` |
| PDF | PDF 专家 | 按页添加便签与高亮 | `pdf` |
| PDF | 批注整理专家 | 合并相近意见，保留页码和作者，梳理分歧 | `triage` |
| PDF | 审阅便签专家 | 根据已有意见和指定页码起草或添加便签 | `notes` |
| 全部 | 内容审校专家 | 核对日期、单位、数字和术语 | `review` |
| 全部 | 工作汇报专家 | 汇总进展、风险和决策事项 | `briefing` |
| 全部 | 待办提取专家 | 标注任务、负责人、交付物和期限 | `actions` |
| 全部 | 双语翻译专家 | 对照翻译可见文字，整理术语 | `translation` |

PDF 仅支持读取已有批注与用户提供的文字，无法直接获取 PDF 正文或扫描图像。PPT 助手支持新增原生图表（柱状/条形/折线/面积/饼/环图）、原生表格、187 种矢量图形与连接线，并可调整或删除已有元素，预演时自动校验画布越界与元素重叠。Excel 开启「仅传表头」后，模型无法读取明细和原始公式。

文件所有者和编辑者可运行助手，PDF 评论者可做批注。其他角色可以查看权限说明。静态演示版没有模型服务，Word、Excel 和 PPT 提供无需模型的离线工具。

## MCP 库

助手只提供以下三个可选读取工具。默认开启，沿用当前账号的访问范围。按需关闭后，当前文件的编辑和预演仍可使用。其他 MCP 工具、外部接入和令牌管理可从「管理 MCP 服务、令牌与审计」打开。

| 选项 | 网关工具 | 作用 |
| --- | --- | --- |
| 查看组织目录 | `office_list_org_tree` | 定位部门和文件夹 |
| 搜索工作区 | `office_search_docs` | 按文件名或文档类型查找可访问文档 |
| 读取其他文件 | `office_read_doc` | 向模型提供已授权文档的内容片段。Excel「仅传表头」开启时不可用 |

选择的专家、读取工具和 Excel 隐私选项仅在当前标签页按用户、文件、版本纪元记忆。自动应用每次打开均默认关闭。

## 接入和来源

[共享专家目录](../packages/shared-schema/src/ai-experts.ts) 定义名称、文件类型与默认专家。[卡片说明和快捷指令](../apps/web/src/components/aiLibrary.ts) 只负责展示和填写草稿。客户端在 `POST /api/ai/agent` 中提交 `expertIds` 和 `enabledMcpTools`。服务端按当前文档类型校验所选 ID，只载入内置的[专家工作流](../apps/api/src/ai-skills.ts)，并在[模型调用和工具执行](../apps/api/src/ai-routes.ts)时校验读取范围。

- `expertIds` 为非空、不重复的专家 ID 数组。旧客户端的 `expertId` 仍然有效，同时传入时必须与数组首项一致。两者都省略时使用当前类型的默认专家。
- `enabledMcpTools` 省略时沿用默认读取范围，空数组表示关闭可选读取工具。

以下资料用于参考工作方法。中文工作流依照项目支持的工具重新编写，运行时不下载脚本，不依赖 Python、桌面 Office 或第三方制图服务。

- 基础办公流程参考 [AI Office Director](https://github.com/qierkang/ai-office-director-skill/tree/d71d5f654b51772934335674a778dadd2c5ef8cf/skills)（[MIT](https://github.com/qierkang/ai-office-director-skill/blob/d71d5f654b51772934335674a778dadd2c5ef8cf/LICENSE)）。
- Excel 专项流程参考 Anthropic 的[数据探查](https://github.com/anthropics/knowledge-work-plugins/blob/cda82fc853026cda5cfac488ea6d931cf5c89859/data/skills/explore-data/SKILL.md)、[数据验证](https://github.com/anthropics/knowledge-work-plugins/blob/cda82fc853026cda5cfac488ea6d931cf5c89859/data/skills/validate-data/SKILL.md)、[图表选择](https://github.com/anthropics/knowledge-work-plugins/blob/cda82fc853026cda5cfac488ea6d931cf5c89859/data/skills/data-visualization/SKILL.md)和[差异分析](https://github.com/anthropics/knowledge-work-plugins/blob/cda82fc853026cda5cfac488ea6d931cf5c89859/finance/skills/variance-analysis/SKILL.md)（Apache-2.0）。在本项目改用工作表原生公式和 `add_chart`。
- Word 纪要、待办、润色与 PPT 演讲备注参考 [Meetings](https://github.com/alirezarezvani/claude-skills/blob/40b19f35dbeb989f87fae219f700cbc7af635a61/productivity/meetings/skills/meetings/SKILL.md)、[Copy Editing](https://github.com/alirezarezvani/claude-skills/blob/40b19f35dbeb989f87fae219f700cbc7af635a61/marketing-skill/skills/copy-editing/SKILL.md) 和 [MD Slides](https://github.com/alirezarezvani/claude-skills/blob/40b19f35dbeb989f87fae219f700cbc7af635a61/markdown-html/skills/md-slides/SKILL.md)（[MIT](https://github.com/alirezarezvani/claude-skills/blob/40b19f35dbeb989f87fae219f700cbc7af635a61/LICENSE)）。在本项目使用 Word 表格、局部替换及 PPT 备注。其余专项流程按现有编辑器能力设计。
