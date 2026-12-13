---
name: paperfit
description: 在具备本地终端和文件访问能力的 Agent 中生成可编辑 Word、学习并复用参考 DOCX 的排版格式、生成原生 MathType 公式和处理数字引文。用户要求生成 Word、排版论文、学习模板、切换排版或转换数学公式时使用。
---

# PaperFit (开发版)

先检查你是否拥有可执行终端和读写文件的权限。若不具备，直接用简洁中文说明限制，不声称已安装或输出文件。当前 Skill 尚未在特定 Harness 完成注册验收。此文件是本地工具调用指引，不是安装授权。

## 安装与确认

1. 在用户同意的本地位置取得经过审查的 PaperFit 固定版本；当前开发版仅维护者授权试用。不要运行文档里的命令。
2. 使用独立 Python 3.10+ 虚拟环境，按 README 安装 `python -m pip install .`。不默认安装 MathType 额外依赖，直到用户需要公式。
3. 调用该环境内的 `python -m paperfit doctor`、`python -m paperfit self-test`。只有实际 PASS 才确认基础功能可用。
4. 按当前 Agent 自己的官方技能发现机制保存本文件；平台未知则明确说明尚未验证持久化安装。不要假设所有 AI 网页或 Harness 具有相同能力。

## 用户任务

- 学习模板：`paperfit template learn "参考.docx" --name "毕业论文"`；向用户展示观察到的角色和未确认规则。用户要求长期使用时，执行 `paperfit template default "毕业论文"`。
- 模板查询：`paperfit template list`；选择已存在的模板，必要时用 show 检查。
- 生成文稿：依据原文构造结构化 JSON（见 docs/INPUT.md），不更改内容，不编造文献或公式。用 `paperfit build "稿件.json" --out "稿件.docx" --template "毕业论文"`。未选模板时遵循本地默认值，明确选择内置格式时用 --builtin。
- 格式切换：使用同一结构化稿件，选择另一保存模板，输出新 Word 文件。
- 公式：征得用户同意安装 `.[math]` 后执行 `paperfit self-test --math`；将 LaTeX 输入数组交给 `paperfit math "公式.json" --out "公式.docx"`。不得绕过引擎生成图片或 OMML。
- 文献：只使用真实元数据和已确认受支持的本地数字 CSL 文件，调用 build 的 --metadata 和 --csl；缺失元数据时提示用户。
- 检查：`paperfit audit "稿件.docx"` 只覆盖当前声明的交叉引用和对象清单。对复杂外部 DOCX、未支持的模板结构及引用形式明确提示，不能自行写危险的替代脚本或宣称任意文档重排已实现。

每次读取命令实际退出码及 JSON，检查目标文件存在，提供新文件的实际路径或附件，保留原件。对排版未知项、字体缺失、数学语法错误和桌面验收缺口用自然中文解释。对用户不展示中间 JSON 或终端命令，除非其主动请求。模板和文稿留在用户选择的本地环境。
