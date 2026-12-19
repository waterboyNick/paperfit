# 已有 Word 保守重排与分节学习（开发版）

PaperFit 的 `build` 根据结构化文稿生成新 Word。`reformat` 则直接调整现有 DOCX 的有限排版属性，不将原稿重新转写或拼装。适用于可信的常见中文或英文 Word；仍需核对视觉效果。没有指定格式时，只需提供原稿。Agent 自动执行以下命令，使用生成新稿时同一套中文样式。

```sh
paperfit format draft.docx
```

基础版使用 CN_REPORT。适合调整的单节稿件使用 A4，按版心约束行内图片和简单数据表。已有复杂分页、浮动对象、特殊表格或不可安全缩放的内容会保留相应设置并报告。单节且无特殊页脚设置时补页码。保留脚注与公式对象，关联明确的图表题注和引用。完整论文可分离声明、摘要、目录和正文，正文重新从 1 编页，独立的未编号原生公式采用全文连续编号。已有目录、分节或无法判断的结构优先保留。

### 由助手处理例外

先看文稿用途、原始突出标记、表头和上下文。需要裁决时用 `inspect 稿件.docx` 获取文档摘要值、段落索引和表格首行。使用原返回中的 schema、source_sha256 和 overrides，按需加入以下可选键，再交给 `format 稿件.docx --review 复核.json`。索引均从 0 起，换原件后需重新检查。

- `structure` 默认为 `auto`。用户希望保留已有结构时选 `preserve`。确认有独立封面、摘要、正文一级标题和参考文献时可选 `thesis`，仍检查分节与原生对象。指定受保护段落或保留标题时保留原结构。
- `layout` 可分别设置 paper、headings 为 auto 或 preserve，tables 还支持 three_line。table_overrides 按顶层表格索引覆盖默认值。例如保留实验色阶表，仅调整后面的数据表时使用 `{"tables":"preserve","table_overrides":{"1":"three_line"}}`。单张表仍受合并、嵌套及对象检查约束。
- `format` 只交初稿时使用中文基础版，自动选择新的文件名。需要只做保守文字迁移时用 `reformat --builtin`。底层 reformat 命令省略 --builtin 与 --template 时仍遵循个人默认模板。

## 分节模板

```sh
paperfit template inspect reference.docx
paperfit template learn reference.docx --section 2 --name thesis-body
paperfit template default thesis-body
```

`template inspect` 返回 1 起始节号、页面尺寸、边距、栏数、非空段落和表格计数、样式分布与前三个段落的短预览。多节文档必须显式选取单栏代表节，不能假设正文必定在第二节。学习只在选中节的段落及表格中统计样式；正文、公式、图像、页眉页脚、其他节和原始编号 ID 不会复制。模板 JSON 记录整个参考稿哈希和选中节号，不存段落预览。未观察角色和复杂样式仍需补充。学习一个正文节不等同于复刻整本毕业论文。

## 无损重排的范围

```sh
paperfit inspect draft.docx
paperfit reformat draft.docx --template thesis-body --out styled.docx
paperfit reformat draft.docx --template thesis-body --section 2 --out chapter-styled.docx
```

`inspect` 提供从 0 开始的正文段落索引、所属节、原段落样式名称、建议角色、识别原因、短文本预览和源文件哈希。预览可能包含私有稿件内容，只在用户授权的本地环境使用，不提交 Git。可直接重排已明确识别、在参考模板中有观察样本的角色；正文允许使用默认正文格式。

`reformat` 当前仅调整：
- 正文、标题、摘要、关键词、题注、表格单元格、参考文献及注释等已识别角色的段落间距、行距、缩进和对齐方式。
- 普通文字 run 的中英文字体与字号。保持加粗、斜体、颜色、原有字符样式、明确的上下标相对字号。符号字体和字符样式 run 保守保留。

完整保留原样式 ID、列表/编号、图片、OLE/OMML、域代码及缓存文本、书签、关系、表格结构和边框、页眉页脚、脚注及非正文 XML。含图像或数学对象的段落、目录、文本框、内容控件、修订、嵌套表格、特殊列表、无法识别的角色与没有参考样本的角色保守跳过。保留原文引用的格式种类，不会自动切换文献格式、修复静态编号或更新域。对原有字段的实际 Word/Zotero 操作须另行验收。

多节目标默认可对明确角色进行文字排版，也可指定 `--section` 限定处理范围（如只改正文、保护封面）。页面尺寸与页边距默认保留。显式 `--page-layout` 仅允许单节单栏、可用页面宽度合理且无危险浮动对象的情况；若缩窄页面且存在表格、公式或图片则阻止修改。现有对象尺寸不自动缩放。完整封面、目录、页码体系和多节布局迁移尚未实现。

## 角色纠正

`paperfit inspect draft.docx` 的 JSON 输出可保存为本地 review.json，Agent 根据实际原文与用户确认修改 `overrides`，例如：

```json
{"schema":"paperfit-reformat-review/1","source_sha256":"实际 inspect 返回的 SHA-256","overrides":{"5":"heading1","9":"reference","12":"preserve"}}
```

示例索引和哈希占位符不得直接使用。然后运行 `paperfit reformat draft.docx --template thesis-body --review review.json --out styled.docx`。允许角色为 title/body/abstract/keywords/heading1/heading2/heading3/caption/cell/reference/note/preserve。索引与原件哈希绑定；不可强制覆盖受保护结构、公式段、原生列表等不支持的内容。若模板缺少相应角色，仍保留并报告。不要将每段标题或引用从文本形状强行推断为特定角色。

## 输出保护与验收

每次在新的输出路径生成。对实际触及的段落和 run，只屏蔽允许变化的排版属性，使用规范化 XML 比较其余全部内容；新增页码时仅允许增加页脚及对应关系、内容类型和分节引用。自动关联的题注和引用须通过结构复核并保持可见文字一致。逐字节核对其余附件。原稿哈希必须保持不变。受保护、签名、含宏、非超链接外部资源关联或 altChunk 的文档拒绝处理；这不构成恶意文档安全沙箱，仅用于可信输入。审计 PASS 表示约定的结构不变量满足，仍需检查字体替代、分页、长表和视觉一致性。未知角色与未学到的模板规则必须向用户说明。
