# 毕业论文组装与国标引文（0.1.0.dev5）

这是通用中文毕业论文的开发版，学校专属封面、前置页样式、声明、目录选项、章级页眉与完整多节模板学习仍需逐校研究。默认只使用用户给出的真实内容；不补写作者、学号、导师、调查数据或参考文献。已学习模板先应用于正文，前置页使用本模块的通用样式及正文页面几何。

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
