# 结构化文稿接口（0.1）

这是 Agent 与排版内核之间的接口，普通用户不必手写 JSON。内容事实、数学含义、引用身份须由用户或其 Agent 确定。

根对象：`schema_version: "2.0"`，`profile: "CN_REPORT" | "CN_PAPER" | "EN_PAPER"`，`title`，`blocks`。前两项省略时分别默认 2.0、CN_REPORT。

| block type | Required / optional |
|---|---|
| heading | text; level 1–4（默认1，不跳级；第四级正文标题保留输入的印刷编号，通用毕业论文目录仍为1–3级） |
| paragraph | content; style body/abstract/keywords/reference/note |
| equation | id, latex; numbered 默认 true |
| table | id, caption, rows（首行表头）；widths 可选，各列比例之和为1；note 可选 |
| figure | id, caption, path（文稿同目录下 PNG/JPEG）；width 可选，0.1–1 |
| pagebreak | 无其他必需字段 |

content 为字符串或片段数组。片段可以是字符串、`{"math":"x_i","id":"inline_x"}`、`{"ref":"eq1"}`、`{"cite":"source1"}`、`{"cite":["source1","source2"]}`、`{"bold":"强调"}`、`{"italic":"术语"}`。数学表达式、引用和图表 ID 应稳定且唯一；ID 为 ASCII 字母开头的字母、数字、下划线，最多37字符。图表引用时在相邻普通文本中使用“图”“表”“式（”等与实际对象匹配的前缀。

可提供人工核对过的静态参考文献数组 `references: [{"id":"source1","text":"..."}]`，所有引用键都必须有定义且被引用。若使用 --metadata 与 --csl，就不要同时提供手工 references。可参考 examples/report.json；示例是合成数据而非真实引文。

引用键与文章中引用位置必须来自原文或用户提供的真实文献；信息缺失时明确提示。不自动补写出版信息。不要把整篇稿件交给 Pandoc 转换，以保护 MathType 和原生交叉引用。

## 毕业论文与国标引文

可选根对象 `thesis` 用于通用毕业论文封面、摘要、目录及页码组装，见 docs/THESIS.md。引用可选择内置国标数字样式或自定义 CSL；程序按 citeproc 实际输出保留统一上标。
