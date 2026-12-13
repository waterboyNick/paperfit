---
name: paperfit
description: 在具备本地终端和文件访问能力的 Agent 中生成可编辑 Word、学习并复用参考 DOCX 的排版格式、保守重排已有 Word、生成原生 MathType 公式和处理数字引文。用户要求生成 Word、排版论文、学习模板、切换排版或转换数学公式时使用。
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
- 多节参考 Word：先运行 `paperfit template inspect "参考.docx"`，依据实际分节及用户意图选择单栏代表节，再 `paperfit template learn "参考.docx" --section 2 --name "毕业论文正文"`。序号为示例；不要盲选第二节或声称整本毕业论文版式已学习。
- 模板查询：`paperfit template list`；选择已存在的模板，必要时用 show 检查。
- 生成文稿：依据原文构造结构化 JSON（见 docs/INPUT.md），不更改内容，不编造文献或公式。用 `paperfit build "稿件.json" --out "稿件.docx" --template "毕业论文"`。未选模板时遵循本地默认值，明确选择内置格式时用 --builtin。
- 格式切换：使用同一结构化稿件，选择另一保存模板，输出新 Word 文件。
- 已有 Word 重排：使用 `paperfit inspect "原件.docx"` 检查段落角色与分节。根据实际情况选择模板，运行 `paperfit reformat "原件.docx" --template "毕业论文正文" --out "排版稿.docx"`。多节原件可指定 `--section`；仅在单节单栏且用户需要页面设置时考虑 `--page-layout`。不能直接重写原件或把整篇 Word 转为 Markdown 后再生成。遇到歧义，使用 docs/REFORMAT.md 中的哈希绑定角色映射，确认后再处理。
- 公式：征得用户同意安装 `.[math]` 后执行 `paperfit self-test --math`；将 LaTeX 输入数组交给 `paperfit math "公式.json" --out "公式.docx"`。不得绕过引擎生成图片或 OMML。
- 文献：只使用真实元数据和已确认受支持的本地数字 CSL 文件，调用 build 的 --metadata 和 --csl；缺失元数据时提示用户。
- 检查：`paperfit audit "稿件.docx"` 只覆盖当前声明的交叉引用和对象清单。对重排结果说明保留的段落与原因；不声称完整学校格式一致。公式/图像段、目录、列表、未观察角色、复杂字符样式及页眉页脚等保留原有结构；不能自行写危险替代脚本。

每次读取命令实际退出码及 JSON，检查目标文件存在，提供新文件的实际路径或附件，保留原件。对排版未知项、字体缺失、数学语法错误和桌面验收缺口用自然中文解释。对用户不展示中间 JSON 或终端命令，除非其主动请求。模板和文稿留在用户选择的本地环境。
