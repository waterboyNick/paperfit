# 毕业论文组装与国标引文（0.1.0.dev6）

这是中文毕业论文的开发版。dev6 新增经角色核对的三节论文版式学习，支持分别复用封面、前置页与正文的有限格式。复杂学校专属封面、声明、动态章级页眉、目录选项和任意多节迁移仍需研究。只使用用户给出的内容；不补写作者、学号、导师、调查数据或参考文献。普通代表节模板应用正文；三节模板另外应用已学习的前置页及简单页眉页脚格式。

## 生成新稿

在现有 schema 2.0 的文稿 JSON 中增加 `thesis` 对象；`blocks` 仍是正文。参见 `examples/thesis.json`（合成示例）。支持字段：

- `cover`（必需）：`institution`（可选），`label`（可选，缺省毕业论文），`fields`（可选，按顺序提供 label/value 对象）；根对象 `title` 用于封面题目。
- `abstract`、`abstract_en`（可选）：`paragraphs` 非空字符串数组，可加 `keywords` 字符串数组。不重复放入正文 blocks；不自动翻译或补写。
- `toc`（可选布尔值，默认 true）：原生 TOC 域，覆盖正文一级至三级标题及实际参考文献、致谢。缓存保留实际标题，未运行分页时不虚构页码。
- `body_header`（可选）：用户提供的正文页眉文字。
- `acknowledgements`（可选）：致谢段落字符串数组，在正文参考文献之后另页输出。

```sh
paperfit build examples/thesis.json --builtin --metadata examples/thesis_references.json --citation-style gbt7714-2025 --out thesis.docx
```

如需学习的正文样式，替换 `--builtin` 为 `--template NAME`。前三节分别为封面（无页码）、前置页（罗马数字 I 开始）、正文（阿拉伯数字 1 开始），使用独立页眉、页脚。生成时先完成正文、图表、引用与原生公式，再组装。原始正文 XML 除迁移至封面的标题外保持规范化比较一致；原有 OLE、图片等包部件、非页眉页脚关系和核心元数据保持不变。生成后重新执行交叉引用与原生公式验证。封面长度、实际分页、字体替换仍需目视检查；本功能仅适用于新生成的单栏正文，不能用作任意多节既有论文合并工具。

### 目录刷新

`thesis.toc_state=UPDATE_REQUIRED` 表示原生 TOC 域和标题缓存已生成，实际页码尚未刷新。Word 可能按 updateFields 设置提示刷新；若未自动更新，可在 Word 中选中目录右键「更新域」并选择更新整个目录。不得将未刷新缓存称作最终目录。开发测试在独立 LibreOffice 实例中真实刷新目录，并读取实际页码；不将重保存的文件用于替换原生 MathType 文档。该过程暂不作为生产依赖。Word 实机更新及保存回归仍待验收。

## GB/T 7714

国家标准 GB/T 7714—2025 已于 2026-07-01 实施并代替 2015 版（https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=C6CE52E55AC09B9C79A20AEA77CEDD14）。学校可能仍明确要求旧版。Agent 依学校要求选择 `gbt7714-2015` 或 `gbt7714-2025`；不擅自切换，不推断作者年份或 DOI。两种命名样式使用固定上游 CSL 社区实现、原始 CC BY-SA 3.0 授权和哈希校验（见 `src/paperfit/styles/NOTICE.md`）。不是国家标准符合性认证。

命令需要本地可运行的 Pandoc citeproc、用户提供的 BibTeX 或 CSL JSON，以及正文稳定 cite 键。首次出现排序、连续组折叠、上标与文末标签一致性由程序检查。参考文献源信息必须由用户确认。自定义受支持 CSL 用 `--csl FILE`，不能与 `--citation-style` 同时指定。仅支持首次出现顺序、方括号数字编号（统一上标或基线）；著者—年份制、注释制、引文定位页码、缺失元数据自动补齐及 Zotero 动态字段不在本轮范围。2025 样式的部分新文献类型尚未全面验收。

## 三节版式学习（dev6）

### Agent 调用流程

~~~sh
paperfit template thesis-inspect reference.docx > review.json
# Agent 按 reference.docx 的实际内容核对 role_samples 与段落索引，确认后将 review_status 改为 APPROVED。
paperfit template thesis-learn reference.docx --name my-thesis --review review.json
paperfit template default my-thesis
paperfit build manuscript.json --template my-thesis --out new-thesis.docx
~~~

生成稿必须使用正常的 thesis 对象及真实新稿内容。未提供 thesis 对象时，只应用已学习的正文 profile；已有 Word 的 reformat 仍为原有保守重排功能，不整篇替换多节版式。普通用户无需手写 JSON 或命令，Agent 负责核对映射；遇到歧义向用户确认。review.json 中的短文本预览只留在用户授权工作区，不上传，不作为已学习模板的一部分。保留 source_sha256，不得将未审阅的建议直接冒充已确认映射。role_samples 的索引为从0开始的封面/前置页非空直接段落编号；角色和节必须对应，每个角色可选一个或多个一致的代表段落。不同格式的样本不要强行平均。模板重名不覆盖。

### 当前可学习的范围

- 三个连续的下一页分节，按封面、前置页（双语摘要、目录）、正文排列；纵向、单栏。独立页面宽高及七项边距。封面题目、学校/类型/字段，双语摘要的标题、正文、关键词，目录标题及 TOC 1–3 文字样式；可学习有限字体、字号、段距、缩进、行距、对齐及统一强调样式。
- 仅支持单段默认页眉页脚，前置页/正文分别使用独立的单 PAGE 域页脚，页码从1开始。前置页允许大写或小写罗马数字及十进制；正文十进制。正文页眉由用户提供新内容。参考页眉与作者内容不复制。目录沿用生成器的1–3级原生 TOC、点引导符和页面刷新规则，调整页码制表位；不宣称学习全部目录域选项。
- 正文仍由代表节引擎先完成，组装后只调整前置页、封面和简单页眉页脚格式。非正文/样式/页眉页脚部件逐字节核验，正文块 XML 保持不变，最终再次检查原生公式及交叉引用。未映射的角色使用现有通用格式并在 generic_roles、unmapped_front_paragraphs 及 reference_warnings 中报告。已保存的模板只包括格式参数、统计/范围及哈希，不保留参考正文、段落预览、原作者、原页眉文字、图像或学校标志。字体名是排版参数。

### 已知限制

不支持有复杂封面表格、学校标志、内容控件式目录、首页特殊页眉、奇偶页不同页眉、动态正文页眉、多栏、多于或少于三节、特殊页码起始值及复杂字符级格式的参考稿。空白段落组成的精确封面布局、声明页、特殊版心及全部目录参数没有复刻；遇到不支持的结构需明确提示，改用代表节或在用户授权下人工排版。实际校规符合性、桌面 Word/MathType 编辑与刷新、真实学校模板和 Harness 尚未验收。不要将生成状态 PASS 解释为学校格式认证。
