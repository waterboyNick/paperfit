# dev13 Windows / DeepSeek Harness 私有验收

目标：确认 **已安装的 dev11 → dev13** 正式维护流程、真实模板保留、新会话 Skill 发现和 Word 可编辑性。当前 Linux 侧已完成结构验证，Windows 未执行。需在维护者明确批准的新源码固定提交下操作，不能仅凭本地测试报告自动升级。

## 1. 保留工作环境

- 确认当前安装实际版本、workspace 与 skill-root、安装回执确认 mode=created、旧 Python 3.11.9（或用户批准且已成功预检的解释器）、原 wheelhouse。
- 停止其他 PaperFit 任务；不结束用户 Word 进程。记录 template list、默认模板、模板库/旧 Skill 哈希及旧运行环境身份，留在本机。不得上传原始日志、私有文档或路径。
- 正式升级前使用独立测试工作区学习新版计划；旧版不能读取新 plan schema。若旧库默认已设置为完整论文计划，当前维护器默认报告探针可能阻断，先报告该条件并停止，不擅自切换默认。

## 2. 显式升级

按照 [MAINTENANCE.md](MAINTENANCE.md) 从已核对的 dev13 源码执行，以下为参数形式；由 Agent 按实际路径和选定 Python 代入：

```powershell
& $Python scripts/install.py --workspace $Workspace --skill-root $SkillRoot --preflight
& $Python scripts/maintenance.py upgrade --workspace $Workspace --skill-root $SkillRoot --wheelhouse $Wheelhouse --confirm-idle
```

预检实际 PASS 后执行一次正式维护；BLOCKED 时停止并保留真实 phase/code/child_diagnostics/cleanup，不重装或修改注册表、权限、PATH。PASS/UPGRADED 后记录真实 transaction，确认 version=0.1.0.dev13、templates_preserved、default_preserved、旧运行环境与 previous 备份仍在，维护锁清理。检查原默认模板实际构建。旧的安装文件不覆盖式修改。

## 3. 新会话验收

打开全新的 Harness 会话，在同一 workspace 触发已注册 PaperFit Skill；读取其实际固定 launcher 参数向量，不直接调用其它解释器。用 launcher 运行 doctor、template list、原默认模板合成纯文字 Word build/audit，记录实际 JSON 和退出码，确认没有重新安装。单独确认 Skill 发现，不能从旧会话成功推断。

在用户另行授权的隔离测试区（或先完成回退演练后再经批准写入真实库），用给定真实参考 DOCX 依次 roles-inspect、roles-learn 新命名正文、thesis-plan-inspect、thesis-plan 经核对的 plan/2。使用 `examples/benchmark_v1/windows_text.json`（不含公式/图像依赖的合成稿）或用户明确提供的纯文字内容，执行 build --template NAME --out NEW.docx 与 audit。不得学习未核对的规则，不覆盖原件/旧模板，不擅自改默认。缺失 MathType 时保留纯文字模式；另外授权及正式数学环境探测后才运行公式验收。

## 4. 实际 Word 视觉与编辑

用 Microsoft Word 打开新稿；不通过 COM 批量杀进程。先看封面字段和日期、声明及中英文摘要、目录、各级标题、表格、参考文献与附录。打开格式标记时注意区分空格标记与真正字符。更新整个目录及域，核对页码跨区的延续/重启，检查标题编号是否自动、是否有静态重复编号；检查双栏字段表填写线和表格跨页、固定行距下是否裁切。保存副本并重新打开，试插入一级/二级标题后更新目录，确认编号重排和字段仍可编辑，保留原验收 DOCX 不变。若 Word 不可用，desktop_word=NOT_RUN。

## 5. 回退与记录

在没有新 schema 模板写入真实模板库之前才做独立回退演练，且需要另行明确回退授权；使用真实事务编号与 maintenance rollback --confirm-idle。若新 plan 模板已进入真实库，旧版不能读取时应安全 BLOCKED，禁止删除新模板或修改默认来强制回退。

交付状态区分 INSTALL/UPGRADE、TEMPLATES、DEFAULT、NEW_SESSION_SKILL、BUILD/AUDIT、WORD_VISUAL、WORD_EDIT_REOPEN、MATH、ROLLBACK。每项只能依据实际执行标 PASS/FAIL/BLOCKED/NOT_RUN。不要上传模板、个人文稿或机器路径。结构审核通过不等于学校正式认证。
