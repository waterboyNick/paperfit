# dev14：Windows Word 自动化验收入口

前置：Windows 桌面 Microsoft Word 已正常安装并能由当前用户直接打开；
保存所有文档并由用户自行退出所有 Word 窗口后，再显式确认空闲。
不杀 Word 进程，不修改 Office/注册表/加载项/系统权限，不绕过 PowerShell 执行策略。

使用已安装 Skill 的固定 launcher 向量（下文用 paperfit 表示）：

```powershell
paperfit word-probe --workspace .\word-probe --confirm-idle
paperfit word-finalize .\out\draft.docx --out .\out\draft-word.docx --confirm-idle
```

1. 首先在用户自己的交互式 Windows 会话运行 probe，然后从同一个 Harness
   执行 launcher 的 probe。probe 创建独立 Word COM 实例，创建空文档，
   写入固定文本，保存 DOCX，关闭、只读重开并验证内容，退出自建实例。
2. 若直接用户会话通过、Harness 调用失败，分别记录实际 Windows 用户、
   进程会话 ID、是否交互式、Office 位数、Word 版本及异常 HRESULT/phase；
   进一步定位 Harness 的进程环境、权限隔离或 COM apartment 差异。
   这些线索不会自动判定 Word 安装损坏。
3. probe 通过后再执行 finalize：使用已生成、纯文字和静态图片 DOCX 的副本，
   检查安全字段语法、禁止外部关系/嵌入对象、更新各 story 的域，
   更新 TOC 和分页，保存、关闭、只读重开，再检查主文档非域内容、
   章节数、媒体摘要、源文件摘要及 cross-reference 审计。
   只在上述检查通过后发布新的路径。目录缓存须含阿拉伯或罗马页码。
4. 用户在真实 Word 中核对封面、双语摘要、目录页码、标题编号、
   页眉页脚、表格和题注；在副本中插入一级标题、更新目录、另存重开，
   确认标题出现与页码更新。视觉及插入编辑测试仍需独立验收。

`BLOCKED` 的 `phase`（idle-check、activate、configure-instance、
new-document、open、fields、toc、save、reopen、cleanup、worker、verify）
表示具体阶段；错误提供 HRESULT 和消息（若 COM 提供）。
若超时，不终止 Word 进程；由用户检查是否有自建的 Word 窗口未退出。
禁止无证据声明 Word 已损坏，禁止用 LibreOffice 或 XML 审计冒充 Word。

当前实现仅接受 PaperFit 使用的受限原生域（TOC、PAGE、REF、SEQ、PAGEREF）；
不支持外部链接、OLE/MathType 或其他活动内容的 Word 后处理。
Linux 测试只能覆盖输入门禁、主机门禁和受控结果解析。
**Windows COM 真机验收尚未执行；功能开发完成不代表 Word 自动化已通过。**

API 依据：
- https://learn.microsoft.com/en-us/office/vba/api/word.application.automationsecurity
- https://learn.microsoft.com/en-us/office/vba/api/word.fields.update
- https://learn.microsoft.com/en-us/office/vba/api/word.tableofcontents.updatepagenumbers
