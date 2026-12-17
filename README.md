# PaperFit

把学校的 Word 模板和论文初稿交给 AI，拿回一份能继续编辑的 Word。原稿保留。

## 在 DeepSeek Harness 里安装

在存放论文的项目里，新开对话，发送这一句。

> 请从 https://github.com/waterboyNick/paperfit/tree/dev/format-core 安装 PaperFit 到当前项目，按仓库的 START.md 自动配好并验证。

装好后，上传两个文件，告诉它：

> 参考《学校模板.docx》给《论文初稿.docx》排版，保留原稿，另存一份 Word。告诉我哪些格式还需要核对。

不用自己装依赖或填写路径。首次安装需要联网，宿主可能要求确认安装权限。当前是私有预览版，仅有仓库读取权限的人可用。新会话须在同一项目打开。

## 能做什么

- 按参考 Word 学习格式，保存并复用模板，也可以生成新文档。
- 本地生成、重排和检查 DOCX。模板中复杂封面、浮动对象、公式和多节内容需要逐项确认。
- Windows 桌面版 Word 可用时，可在用户确认已保存并关闭 Word 后刷新受支持文稿的目录和引用。未刷新时会保留可编辑副本。

首次安装不启动 Word，不自动安装 MathType。PaperFit 本地处理文件，使用第三方 AI 时仍需留意该平台的文件传输和隐私设置。

[给安装助手的指引](START.md) · [使用参考模板](docs/TEMPLATE_DIAGNOSIS.md) · [论文结构](docs/THESIS.md) · [已有文档重排](docs/REFORMAT.md)
