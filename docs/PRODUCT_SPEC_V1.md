# PaperFit 产品定义与研发方案 v1

日期：2026-12-26

## 1. 产品定位

PaperFit 是一个由 Agent 调用的论文文档生产工具。它帮助 Agent 把研究内容、已有初稿和排版要求，变成可编辑、可审计、可继续修改的 Word 文档。

PaperFit 不替代论文写作 Agent，也不要求用户理解 Python、命令行、JSON 或 OOXML。Agent 负责理解用户意图、生成或修改论文内容、判断体裁、选择模板和处理需要用户决定的事项。PaperFit 负责读取材料、理解模板约束、执行文档生成、渲染预览、检查结构并交付副本。

产品成功的最小闭环是：

```text
自然语言任务
  -> Agent 生成或整理论文内容
  -> 选择内置模板或导入用户模板
  -> PaperFit 生成排版计划
  -> Agent 复核计划和待确认项
  -> PaperFit 生成可编辑 Word
  -> 渲染、审计、必要时修复
  -> 交付新文件并保留原稿
```

## 2. 用户旅程

### 2.1 没有特殊模板

用户上传资料，告诉 Agent 论文主题、体裁、语言和交付要求。Agent 生成或整理论文内容，PaperFit 自动选择内置中文或英文模板，生成 Word、预览和审计结果。用户可以继续说“把摘要压缩”“把图放在本节后面”“目录重新更新”，Agent 再次调用 PaperFit 修改副本。

### 2.2 用户提供学校模板

Agent 读取学校模板，提取页面、样式、章节、封面字段、页眉页脚、目录、题注和编号约束，生成一个本地模板包。能确定的映射自动使用，存在不确定性的地方由 Agent 结合用户任务判断，必要时只问一次具体问题。模板包经过审计后，后续论文可以重复使用。

### 2.3 用户已有论文初稿

Agent 先判断文稿是课程报告、学位论文、研究报告还是其他体裁。PaperFit 将已有 DOCX 作为内容来源，保留原稿、公式、图表、脚注、引用和可编辑对象，按内置或外部模板生成新的副本。内容改变和格式改变要在结果中分别记录。

## 3. 产品边界

PaperFit 的核心任务是文档生产和验证。

- Agent 负责内容理解、写作、改写、章节组织、事实核对、用户沟通和最终判断。
- PaperFit 负责文档输入、模板理解、排版计划、DOCX 生成、预览、结构审计、可编辑性检查和产物管理。
- Harness 负责会话、文件访问、权限、命令执行和文件返回。
- Microsoft Word 或 LibreOffice 是渲染和人工打开验证的适配器，不是默认执行依赖。

不把学校模板解析器、固定 JSON、单次 CLI 或某个学校的封面规则当成产品本身。

## 4. 模板产品策略

### 4.1 内置模板

内置模板是正式产品资产，不是测试样例。MVP 至少提供：

- 中文学术论文模板
- 英文学术论文模板
- 中文课程报告模板

每套模板都必须有版本号、结构化角色映射、页面约束、封面字段、目录策略、题注和编号策略、示例论文、Golden DOCX、渲染基准和变更记录。

没有特殊模板时，Agent 自动选择内置模板。用户不需要上传模板，也不需要填写配置文件。

### 4.2 外部模板

外部模板导入不是简单的“通过或阻止”。产品状态分为：

- `FULL_TEMPLATE` 已提取并核对关键结构，可以按模板完整生成
- `ASSISTED_TEMPLATE` 已提取部分结构，Agent 需要确认少量字段或规则
- `REFERENCE_ONLY` 只能作为参考，不能承诺完整套用
- `INVALID_INPUT` 文件损坏、受保护或无法读取

“诊断通过”只代表文件可以分析。它不能作为用户交付成功率。“保守排版”只能作为安全兜底，并且要明确标记为部分完成。

## 5. Agent 与 PaperFit 的协作接口

PaperFit 面向 Agent 提供任务级接口。底层 CLI 继续存在，但不直接暴露给普通用户。

### 5.1 统一任务请求

```json
{
  "task": "create_or_format_paper",
  "intent": "按学校模板整理成可编辑 Word，保留原稿",
  "source_files": ["draft.docx"],
  "reference_files": ["school-template.docx"],
  "language": "zh-CN",
  "genre": "thesis",
  "output": {"docx": true, "pdf_preview": true},
  "constraints": {"preserve_content": true, "preserve_original": true}
}
```

### 5.2 Agent 可调用工具

- `paperfit.manuscript.ingest` 读取 DOCX、Markdown 或结构化稿件
- `paperfit.manuscript.validate` 检查论文 IR 的内容和结构完整性
- `paperfit.template.list` 列出内置和当前项目模板
- `paperfit.template.inspect` 分析外部模板并返回证据、风险和字段候选
- `paperfit.template.import` 生成项目级模板包
- `paperfit.document.plan` 结合稿件和模板生成排版计划
- `paperfit.document.render` 生成新的可编辑 DOCX
- `paperfit.document.preview` 使用受支持的渲染器生成 PDF 或页面图
- `paperfit.document.audit` 检查结构、引用、对象和模板约束
- `paperfit.document.repair` 根据明确问题生成新副本
- `paperfit.document.export` 返回最终文件、预览、审计和待处理事项

每个工具都返回结构化结果，至少包含 `status`、`artifacts`、`evidence`、`warnings`、`questions` 和 `next_action`。工具调用可以分步进行，Agent 可以观察结果后继续决定，而不是被迫执行黑箱流水线。

### 5.3 计划与执行分离

`plan` 只读取材料并提出排版计划，不修改原文件。`render` 只生成新副本。每个结果保留任务 ID、输入哈希、模板版本、工具版本和审计摘要。已有文件不能被覆盖。

## 6. Manuscript IR

Agent 不直接操作 OOXML。它生成 PaperFit 可验证的论文中间表示 Manuscript IR，至少描述：

- 标题、作者、单位、导师和日期等元数据
- 中文摘要、英文摘要和关键词
- 章节、标题层级和附录
- 普通段落、列表、表格、图片和题注
- 公式及其原生格式要求
- 引用键、参考文献和交叉引用
- 用户明确要求、模板约束和待确认项

PaperFit 负责把 IR 映射到 Word 原生结构。公式、编号、目录和引用都要保持可编辑和可更新，不能静默替换为图片或普通文本。

## 7. 质量模型

产品指标必须反映完整用户体验，而不是只反映解析器状态。

| 指标 | 说明 |
|---|---|
| 端到端成功率 | Agent 从自然语言任务到可交付 Word 的成功比例 |
| 首轮可交付率 | 不需要人工修复即可交付的比例 |
| 内容保真率 | 原稿中事实、对象、公式、引用和脚注的保留情况 |
| 模板遵循度 | 页面、样式、封面、目录、页眉页脚和编号的符合程度 |
| Word 可打开率 | 实际 Word 或兼容适配器能够打开并继续编辑 |
| 渲染稳定性 | 同一输入在受支持环境中的页数和关键页面差异 |
| Agent 工具正确率 | Agent 是否选择了正确的模板、工具和修复路径 |
| 人工修复次数 | 用户为得到可交付结果所需的额外干预次数 |

## 8. 测试体系

### 单元测试

覆盖 IR 校验、DOCX 解析、样式映射、字段识别、目录、引用、编号、公式对象和安全文件操作。

### 契约测试

固定每个 Agent 工具的输入输出 JSON、错误分类、幂等性、保留原稿和产物清单。

### Golden 文件测试

固定 IR、模板包和期望结果，比较 DOCX 结构、对象哈希、关键样式、页数和页面截图。Golden 文件只使用合成材料和获得授权的模板。

### 场景测试

至少覆盖：

1. 无模板的中文课程报告
2. 无模板的完整中文论文
3. 无模板的英文论文
4. 用户提供学校模板的论文
5. 已有 DOCX 的保守重排
6. 含公式、图表、脚注、引用和目录的论文
7. 模板存在复杂封面或不确定字段
8. Windows 和 Linux 的安装、调用和文件交付

### Agent 评测

记录任务轨迹，包括 Agent 判断、工具选择、工具参数、返回证据、修复次数和最终产物。把失败任务转成固定回归样例，检查中间调用和最终文件，不能只看最终脚本退出码。

### Harness 验收

真实 Windows Harness 中完成一次从自然语言到 Word 的全流程。验收包括新会话发现、无模板默认模板、外部模板导入、文件交付、原稿保留和 Agent 多轮修复。真实 Harness 未通过前，不宣称端到端完成。

## 9. 研发流程

每个版本遵循以下顺序：

1. 产品需求和成功标准
2. Agent 工具契约
3. Golden 样本和失败样本
4. 确定性引擎实现
5. 单元、契约和集成测试
6. Windows CI
7. 真实 Harness smoke test
8. 人工视觉和 Word 编辑验收
9. 发布候选、变更记录和回滚方案

## 10. 版本路线

### P0 产品重构

- 建立任务级 `run` 接口和统一结果 manifest
- 将内置中英文模板提升为正式模板包
- 把现有 CLI 能力封装成 Agent 工具
- 把状态改成完整、需确认、仅参考和输入无效
- 保留当前 Windows CI 修复，不重复历史排版实验

### P1 默认模板完整闭环

- Agent 生成或整理 Manuscript IR
- 默认中文和英文论文从 IR 到 DOCX、预览、审计、交付完整可用
- 课程报告和完整论文自动区分
- 目录、页码、引用、图表、公式和原稿保留通过 Golden 测试

### P2 外部模板导入

- 模板提取为项目级 Template Package
- 支持字段确认和一次性用户澄清
- 先完成一个陌生模板的 FULL_TEMPLATE 端到端案例
- 对复杂模板提供 ASSISTED_TEMPLATE 和 REFERENCE_ONLY 的清晰交付语义

### P3 Agent/Harness 验收

- 真实 Windows Harness 新会话自动发现
- 自然语言调用完整链路
- Agent 根据预览和审计结果自动修复一轮
- Word 或受支持适配器完成打开、编辑和保存检查

## 11. 当前代码的重新归类

| 当前能力 | 新产品中的位置 |
|---|---|
| `build`、`format`、`reformat` | Document Engine 执行层 |
| `template diagnose`、`auto-inspect` | Template Understanding 工具 |
| `auto-fit`、`rich_fit` | Render/Repair 实现层 |
| `audit`、`fidelity`、`check-toc` | Validation 层 |
| `START.md`、`SKILL.md` | Harness Adapter 和 Agent 使用说明 |
| 当前保守排版 | 外部模板的安全兜底模式 |
| 当前陌生模板实验 | Template Understanding 回归集，不能当产品成功率 |

## 12. 同类产品启示

Microsoft Copilot in Word 允许从模板或已有文档开始，由用户用自然语言描述目标，再生成并审阅内容。Google Gemini in Docs 支持引用其他文件、理解上下文并迭代修改。Claude 的文件能力把可下载文档作为对话中的产物，并支持继续修改。它们共同的产品形态是对话式 Agent、可编辑中间产物、持续反馈和最终导出，而不是一次性调用脚本生成文件。

PaperFit 应沿用这种分工。Agent 负责意图和判断，PaperFit 负责稳定的文档生产和验证，Harness 负责运行环境和文件交付。

## 13. 任务状态和产物清单

每次调用都作为一个可追踪任务，而不是一组没有关系的 CLI 命令。

```text
INTAKE
  -> MANUSCRIPT_READY
  -> TEMPLATE_RESOLVED
  -> PLAN_READY
  -> BUILT
  -> AUDITED
  -> DELIVERED
```

需要用户判断时进入 `REVIEW_REQUIRED`。输入损坏、权限不足或无法安全生成时进入 `BLOCKED`，并返回可操作的原因和建议。任何失败都保留中间证据和原稿，不覆盖已有文件。

任务 manifest 至少记录：

- 原稿和模板的摘要哈希
- Agent 任务意图和已确认决策
- 选择的模板及版本
- 排版计划和未决问题
- 生成的 DOCX、PDF 和页面图路径
- 结构、对象、引用和模板审计结果
- 失败、修复和用户反馈记录

这些信息供 Agent 继续工作，普通用户只看到清晰的结果和必要的待确认事项。

## 14. 本轮决策

当前 Windows CI 修复保留为工程基线，PR 仍需维护者决定是否合并。陌生模板实验保留为模板理解回归集，但不再用“5/5 诊断通过”或“3/5 保守排版通过”描述产品成功。下一轮开发优先实现任务级编排和默认模板纵向闭环，再验证外部模板。
