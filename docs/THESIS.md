# 毕业论文组装与国标引文（0.1.0.dev9）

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

## 三节版式学习（dev7）

### Agent 调用流程

~~~sh
paperfit template thesis-inspect reference.docx > review.json
# Agent 按 reference.docx 的实际内容核对 role_samples 与段落索引，确认后将 review_status 改为 APPROVED。
paperfit template thesis-learn reference.docx --name my-thesis --review review.json
paperfit template default my-thesis
paperfit build manuscript.json --template my-thesis --out new-thesis.docx
~~~

生成稿必须使用正常的 thesis 对象及真实新稿内容。未提供 thesis 对象时，只应用已学习的正文 profile；已有 Word 的 reformat 仍为原有保守重排功能，不整篇替换多节版式。普通用户无需手写 JSON 或命令，Agent 负责核对映射；遇到歧义向用户确认。review.json 中的短文本预览只留在用户授权工作区，不上传，不作为已学习模板的一部分。保留 source_sha256，不得将未审阅的建议直接冒充已确认映射。role_samples 的索引为从0开始的 inspect 返回的封面/前置页非空段落编号（包括受支持目录控件中的普通段落；字段表按单独审阅处理）；角色和节必须对应，每个角色可选一个或多个一致的代表段落。不同格式的样本不要强行平均。模板重名不覆盖。

### 当前可学习的范围

- 三个连续的下一页分节，按封面、前置页（双语摘要、目录）、正文排列；纵向、单栏。独立页面宽高及七项边距。封面题目、学校/类型/字段，双语摘要的标题、正文、关键词，目录标题及 TOC 1–3 文字样式；可学习有限字体、字号、段距、缩进、行距、对齐及统一强调样式。
- 仅支持单段默认页眉页脚，前置页/正文分别使用独立的单 PAGE 域页脚，页码从1开始。前置页允许大写或小写罗马数字及十进制；正文十进制。正文页眉由用户提供新内容。参考页眉与作者内容不复制。目录沿用生成器的1–3级原生 TOC、点引导符和页面刷新规则，调整页码制表位；不宣称学习全部目录域选项。
- 正文仍由代表节引擎先完成，组装后只调整前置页、封面和简单页眉页脚格式。非正文/样式/页眉页脚部件逐字节核验，正文块 XML 保持不变，最终再次检查原生公式及交叉引用。未映射的角色使用现有通用格式并在 generic_roles、unmapped_front_paragraphs 及 reference_warnings 中报告。已保存的模板只包括格式参数、统计/范围及哈希，不保留参考正文、段落预览、原作者、原页眉文字、图像或学校标志。字体名是排版参数。

### 已知限制

支持范围内的双列字段表和目录控件见下节。仍不支持复杂封面表格、学校标志、其他内容控件、首页特殊页眉、奇偶页不同页眉、动态正文页眉、多栏、多于或少于三节、特殊页码起始值及复杂字符级格式的参考稿。空白段落组成的精确封面布局、声明页、特殊版心及全部目录参数没有复刻；遇到不支持的结构需明确提示，改用代表节或在用户授权下人工排版。实际校规符合性、桌面 Word/MathType 编辑与刷新、真实学校模板和 Harness 尚未验收。不要将生成状态 PASS 解释为学校格式认证。

## 双列封面字段表与 Word 目录控件（dev7）

- `template thesis-inspect` 额外返回 `cover_table_review`（若无字段表则为 null）及 `native_toc_control`。表格审阅包括真实列宽、对齐与显式边框和各行短预览。审阅文件只留在本地，核对确为左列字段标签、右列填写值后将该对象的 `approved` 设为 true；不得改写 geometry 或自动批准含义不明的表格。总审阅状态与原件哈希仍须满足原有要求。封面普通字段段落与字段表不能混合迁移。
- 仅支持一个位于封面标题等普通段落之后的双列表，1–10 个参考行，每格一个普通段落、无合并和域、明确一致的 dxa 列宽，同列样式一致。学习固定列宽、左右或居中对齐、支持的显式单线/无边框和两列文字排版。隐式表格样式、行高和单元格边距不迁移；缺失边框用无边框重建，并报告限制。浮动表、特殊单元格及过宽表格会被拒绝。
- `build` 读取新稿自身的 `thesis.cover.fields`；每个 label/value 对成为一行，行数可随新稿的字段变化。重建前对比已生成的新稿字段文本，防止覆盖错误内容。字段为空时不插入表。模板不保存参考表格标签和值、校徽、任何参考稿私人内容或原始表格 XML。参考表的字号与列宽可以复用，学校具体必填字段和封面准确性仍须用户核对。
- 前置页支持一个标记为 Table of Contents/目录 且包含 TOC 域的简单块级内容控件。只从内部普通段落学习已观察的 TOC 1–3 等样式；不迁移源控件、旧目录项、旧页码缓存或全部目录域选项。新稿仍生成独立原生 TOC，需更新整个目录。其他内容控件、复杂嵌套、修订及嵌入对象拒绝学习。
- 当前仅改变新生成论文的封面与前置页版式，不把该路径用于整本已有 Word 的重排。最终报告含 cover_table 状态与 reference_warnings；原正文、原生公式载荷、交叉引用按现有保护规则验收。

## 先做兼容性诊断（dev8）

推荐先执行 `paperfit template diagnose REFERENCE.docx`，不用先猜参考稿的结构。诊断实际运行已支持三节的建议映射预检、各节的代表格式提取与基本页宽/编号检查，但不批准或保存任何模板。若三节路径阻塞，可按真实内容选择候选正文节；对于直接格式化的标题和短正文，可使用独立的样本确认流程。详见 [模板诊断](TEMPLATE_DIAGNOSIS.md)。原有三节学习流程与审阅门禁不变。

## dev9 跨节文字角色

`roles-learn` 生成普通命名格式 profile，先应用于生成的单节正文。三节论文组装仍使用通用封面和前置页（除非采用另一个已支持的三节模板）；跨节角色学习不等于完整学校前置页迁移。标题、摘要和关键词的普通报告角色不自动变成三节前置页专用样式。正文支持第四级标题，通用目录的原生域和初始标题缓存仍严格限制1–3级，第四级标题保留在正文。原生目录刷新、Word 实机、完整四级编号迁移尚未验收。参见 TEMPLATE_DIAGNOSIS.md。

## Reviewed thesis composition plan

Use `template roles-inspect` and `template roles-learn` to learn a reviewed body-only role template. Then use `template thesis-plan REFERENCE --base BODY_TEMPLATE --name THESIS_TEMPLATE --review REVIEW.json`. This review uses `paperfit-thesis-plan/1`, the reference SHA-256, `review_status: APPROVED`, selected one-based source `sections` (`cover`, `front`, `body`), `body_title`, `reference_new_page`, and `styles` with all 23 roles from `paperfit.thesis_plan.ROLES`. Each role has `values` (typed rules from `role_learning.RULE_FIELDS`) and `evidence` mapping each property to `rule`, `sample`, or `default`. Use the actual source and written requirements to review values. Defaults must be disclosed; a passed plan audit is not school certification.

Build with the named plan and a manuscript containing the `thesis` object. Optional `thesis.declarations` and `thesis.appendices` contain objects with `title` and `paragraphs`; declaration content must come from the user or be clearly marked as a synthetic benchmark. The plan independently formats the cover, declaration, bilingual abstracts, keywords, TOC, bibliography heading, appendices, acknowledgements, headers and footers. The engine preserves the existing native equation and cross-reference checks. It checks the output plan's properties before publication. No source logo, signed declaration, or school-specific page is copied. Only three output section zones, top-level TOC 1–3, and printed heading prefixes are supported here. Grid definition is retained with snapping disabled. The native TOC requires an actual field update. Existing unplanned report and thesis flows remain available. Do not overwrite a saved template; plan templates have a separate schema and are not accepted by the conservative reformat path.
