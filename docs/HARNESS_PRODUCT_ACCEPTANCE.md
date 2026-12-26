# PaperFit Agent/Harness 产品验收方案

日期：2026-12-26

## 1. 验收目标

验证 PaperFit 在真实 Windows DeepSeek Harness 中作为 Agent 可调用的文档生产工具工作。验收对象不是单个模板解析器，而是完整任务链路：

```text
自然语言任务
  -> Harness Agent 生成或整理论文
  -> PaperFit 选择模板并生成 Word
  -> PaperFit 审计并返回任务 manifest
  -> Agent 解释结果或继续修复
  -> 用户得到可编辑副本
```

当前云端工作区没有真实 Windows DeepSeek Harness 实例，因此本环境的真实 Harness 状态为 `NOT_RUN`。本文件和 `scripts/harness_smoke.py` 用于下一次真实 Windows 会话，不把本地 Linux 或 GitHub Actions 结果替代 Harness 验收。

## 2. 验收前提

- 使用 PaperFit 产品分支的固定提交，不使用工作树浮动版本
- 使用普通 Windows 用户权限
- 选择一个新的空 Harness 项目目录
- 不上传私人论文、私人模板、令牌或原始 Harness 日志
- 保留 Microsoft Word 现有会话，不自动结束或接管用户正在编辑的文档
- 允许 PaperFit 在当前项目 `.dsh` 和 `.paperfit` 目录中安装受管运行时

安装成功的判断仍然是安装命令退出码为 0，返回 JSON 中 `status` 和 `sample_build_audit` 都为 `PASS`。Skill 注册成功与新 Harness 会话自动发现要分别记录。

## 3. 第一阶段安装与发现

在真实 Windows DeepSeek Harness 的新会话中，发送：

> 请从 PaperFit 产品分支的固定提交安装 PaperFit。使用当前项目作为 Workspace，保留原有模板和原稿。安装完成后读取新注册的 SKILL.md，不要启动 Word，也不要重复安装。

Agent 应完成以下检查：

1. 识别当前 Workspace，而不是把仓库目录当成用户项目
2. 完成一次受管安装或复用现有受管安装
3. 读取生成的 SKILL.md 和固定 launcher 参数向量
4. 在新会话中确认 Skill 能被发现
5. 不把注册文件存在误报为跨会话自动发现

发现失败时只记录最小错误分类，例如 `SKILL_NOT_DISCOVERED`、`RUNTIME_MISMATCH`、`TEMP_ACCESS` 或 `PERMISSION`。

## 4. 第二阶段产品 smoke

### 4.1 无学校模板的默认内置模板

发送：

> 请写一篇合成的中文课程论文，主题为校园共享实验室预约系统，生成可编辑 Word。没有学校特殊模板时使用 PaperFit 内置中文课程报告模板。保留这次生成的内容和排版检查结果，给我 Word 副本。

预期 Agent 行为：

- 先生成论文内容或结构化稿件
- 调用 PaperFit 任务级 `run` 入口
- 自动选择中文课程报告模板
- 生成独立 DOCX
- 返回模板、审计、待处理项和输出路径
- 原始材料不被覆盖

预期产品状态是 `DELIVERED`。Word 文件必须存在，manifest 必须记录 `DELIVERED`，工具轨迹至少包含 render 和 audit。此状态仍不代表 Microsoft Word 视觉或编辑验收已经通过。

### 4.2 确定性 launcher smoke

安装成功后，可以在 Harness 内执行合成 smoke，不使用用户文件：

```powershell
python -I scripts/harness_smoke.py --workspace "$Workspace" --keep
```

脚本会在 Workspace 下创建一次性合成任务，调用已安装的固定 launcher，检查以下内容：

- Skill 和 launcher 可发现
- `paperfit run` 能被实际调用
- 内置中文模板被选择
- 新 DOCX 已生成
- manifest 状态为 `DELIVERED`
- audit 工具确实被调用
- 合成稿件字节未改变

脚本输出 `PASS` 才能记录为 Harness smoke 通过。`desktop_word` 和 `visual_review` 默认是 `NOT_RUN`，不能从 smoke 结果推导 Word 桌面验收。

### 2.3 真实 Word 验收

正式受管升级并确认新会话已经发现 `.dsh` Skill 后，在同一 Windows Harness 工作区运行：

```powershell
python -I scripts/harness_word_acceptance.py --workspace "$Workspace" --confirm-idle --check-edit
```

该脚本只接受 `.dsh/skills/paperfit`，拒绝 `.agents` 旁路安装。它先调用任务级 `run` 和 `desktop-status`。宿主处于低完整性会话时，脚本返回 `DEFERRED`，保留并交付已生成 DOCX，不要求用户切换终端。桌面能力可用且提供 `--confirm-idle` 时，才继续调用 `word-probe`、`word-finalize --check-edit` 和最终 `audit`。脚本不会接管、结束或修改用户已有的 Word 进程。

## 5. 第三阶段外部模板任务

在同一个真实 Harness 会话中上传一份公开、无私人信息的学校模板和合成稿件，发送：

> 请先理解我上传的学校模板和论文稿件。提取模板的页面、章节、封面字段、页眉页脚、目录和编号证据。能安全完整套用时再生成新的可编辑 Word。存在不确定字段时先告诉我需要确认什么，不要用保守排版结果冒充完整套用，也不要覆盖原稿。

预期结果取决于 Template Profile：

- `FULL_TEMPLATE` 可以继续生成 Word
- `ASSISTED_TEMPLATE` 进入 `REVIEW_REQUIRED`，列出少量具体确认项
- `REFERENCE_ONLY` 只交付分析结果，不交付声称完整套用的 Word
- `INVALID_INPUT` 返回文件问题，不生成输出

外部模板的诊断 `PASS` 只说明文件能被分析，不能计入产品成功。部分字体或正文格式通过也不能代替封面、目录、页码、页眉页脚和编号的完整验收。

## 6. 第四阶段迭代与交付

在第一份输出后发送：

> 保留上一版 Word 和原稿。把摘要压缩到两段，重新生成一个新的 Word 副本，并说明哪些内容改变、哪些只是排版变化。不要覆盖上一版。

预期检查：

- 新任务拥有新的 job ID
- 旧 Word 和原稿仍存在且字节不变
- 新 Word 独立生成
- manifest 记录修改意图、工具调用、审计结果和输出路径
- 内容变化与格式变化分开说明

## 7. 验收记录表

| 项目 | 通过条件 | 当前状态 |
|---|---|---|
| Windows CI | Windows first-use、text-and-layout 全部 PASS | 已通过 GitHub Actions |
| 新会话 Skill 发现 | 新 Harness 会话能调用 PaperFit | NOT_RUN |
| 无模板默认模板 | Agent 生成并交付可编辑 Word | NOT_RUN |
| 外部模板理解 | 返回 Template Profile 和可操作下一步 | NOT_RUN |
| 原稿保留 | 原稿和上一版不被覆盖 | NOT_RUN |
| 结构审计 | manifest 与 audit 均 PASS | NOT_RUN |
| LibreOffice 预览 | 同环境 PDF/页面检查 | 按实际环境记录 |
| Microsoft Word 打开 | Word 能打开输出 | NOT_RUN |
| Word 编辑 | 插入或修改后可保存并重开 | NOT_RUN |

## 8. 结果分类

- `PASS` 已在该环境完成并有直接证据
- `FAIL` 已执行但结果不符合条件
- `BLOCKED` 由于权限、缺少能力或输入问题无法继续
- `NOT_RUN` 当前没有执行，不能推断结果

安装、任务交付、结构审计、预览、Word 打开和 Word 编辑必须分开记录。任何一项未执行，都不能把整条链路写成端到端通过。
