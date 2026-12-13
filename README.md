# PaperFit

**让你的 AI 学会论文排版。**

PaperFit 将可编辑 Word 排版、参考 Word 的格式学习、原生 MathType 和引文处理封装为本地 Agent Skill。不需要自建网站、云端服务或模型 API。

> 当前为私有开发版 0.1.0.dev1，未正式发布。通用排版基线已迁入；任意 Word 重排、完整毕业论文多节模板、GB/T 7714、自动安装及 DeepSeek Harness 实机验证仍在研发范围内。开发分支中的功能以实际运行测试为准。

## 开发者验证

Python 3.10+，建议独立虚拟环境。以下是研发命令，最终面向普通用户的入口是 AI 对话和 Skill。

```sh
python -m pip install .
paperfit doctor
paperfit self-test
paperfit build examples/report.json --builtin --out report.docx
paperfit template learn report.docx --name my-report
paperfit template default my-report
paperfit build examples/report.json --out report-styled.docx
paperfit audit report-styled.docx
```

公式功能按需安装，不要求纯文字报告安装数学包或 TeX：

```sh
python -m pip install ".[math]"
paperfit self-test --math
paperfit math examples/equations.json --out equations.docx
```

MathType 编辑需要用户电脑上的 Word 与相应 MathType 软件。支持的 LaTeX 语法以公开发行的 [Academic MathType Engine](https://github.com/waterboyNick/academic-mathtype-engine) 为准；复杂公式预览可能需要 TeX。任何公式错误都会阻止生成，不会用图片或 OMML 静默替代。

数字编号引文可使用结构化元数据（CSL JSON 或 BibTeX）和受支持的本地 CSL 文件，需要安装 Pandoc：

```sh
paperfit build manuscript.json --metadata references.json --csl numeric.csl --out cited.docx
```

当前支持首次出现顺序的单括号数字制；并非任意 CSL 兼容。不会查证文献真实性或编造元数据。已学习模板保存在本地 `~/.paperfit/templates`，可以通过 `PAPERFIT_HOME` 选择其他本地目录。默认模板跨进程复用。

## 使用边界

- 当前输入为结构化文稿 JSON；Agent 根据文章原文生成该中间文件。见 [输入契约](docs/INPUT.md)。
- 参考 Word 必须是可信单节、单栏 DOCX。提取部分排版属性和样式角色，不复制参考正文、嵌入对象、页眉页脚或宏。未观察到的角色及规范化会在审计中标出；仍需目视确认。
- `build` 生成新文档。此版本尚无任意现有 Word 的重排命令；不会假装已经保留其所有复杂内容。
- `audit` 只做所声明的结构和交叉引用检查，不证明学校格式认证或桌面编辑验收。
- 普通 DeepSeek 网页版在维护者本次测试中缺少执行能力；Harness 和其他 Agent 需要实际安装、注册、自测、跨对话使用测试后才列为支持平台。

[Skill](skills/paperfit/SKILL.md) · [路线图](docs/ROADMAP.md) · [迁移台账](docs/MIGRATION_LEDGER.md)

本仓库在开源许可证和分发授权正式确认之前维持私有状态。
