# 模板兼容性诊断及手工样本学习（dev8）

## 目标

现实中的参考 Word 不一定使用标准标题样式、固定三个分节或我们的封面结构。先检查，再选择能够可靠学习的范围；模板学习和输出不得复制用户原文。纯文字功能不需要 MathType 或 TeX。

## 只读诊断

```sh
paperfit template diagnose REFERENCE.docx
```

status=PASS 表示诊断执行完毕，不能解释为学校模板认证。full_thesis.status 为 REVIEW_REQUIRED 或 BLOCKED；建议映射的实际预检包括三节结构、已支持的封面表格、页码、页眉页脚及样式参数。预检不创建模板，不批准角色或字段表。sections 逐节报告段落/表格/对象数、观察到的角色和正文样本数量，或具体阻塞原因。CANDIDATE 表示提取到观察样本并通过基本页宽和编号构造检查，LIMITED 表示正文样本不足。body_candidates 是备选节，仍需核对实际内容，不能直接将最后一节或最长节视为正文。推荐操作：

- REVIEW_THESIS：按 THESIS.md 进行实际角色与封面表审阅，再保存三节模板。
- REVIEW_BODY_SECTION / CHOOSE_BODY_SECTION：核对候选节，选择真正的正文代表节。普通自动学习或明确确认样本均可。
- REVIEW_SAMPLES_OR_USE_BUILTIN：没有可靠自动候选；可检查手工样本，或使用内置格式并说明限制。

诊断不输出段落正文预览。错误原因可能含格式或解析信息；诊断报告与参考文件留在本地。对于不支持的参考布局，不自动假装完整迁移成功。

## 经确认的正文样本

```sh
paperfit template body-inspect REFERENCE.docx --section 1
paperfit template learn REFERENCE.docx --name MY_TEMPLATE --review REVIEW.json
paperfit template default MY_TEMPLATE
paperfit build NEW.json --out NEW.docx
```

节序号仅为例。Agent 将 body-inspect 的实际 JSON 留在本地：它包含 schema、原件 SHA-256、分节、非空直接段落索引、短预览、建议角色与 eligible 标记；初始 role_samples 为空，review_status 为 REVIEW_REQUIRED。实际核对后填写 role_samples，如 {"body":[5],"heading1":[3]} 并确认 APPROVED。索引必须取自实际输出；不得凭例子编造。用户不用理解命令或 JSON。

支持明确正文、题目、三级标题、摘要、关键词、题注及文献条目的普通段落样本；至少有正文。提取已有段落样式、直接格式化的中西文字体/字号、统一加粗斜体及有限段落属性。对同一角色的多个样本要求学习属性一致；排除混合字符样式、字符样式引用、域、超链接、图像、公式、修订、原生列表编号等复杂结构。手工确认标题时，保留新稿给出的印刷标题前缀，禁用从其他原生标题推断的新列表。其它角色仍沿用原有启发式/通用补充，必须报告，不宣称所有格式已明确确认。模板只存格式、角色、来源哈希及范围，不存短预览或原文、原始样式名称。拒绝陈旧/重复/越界映射及模板重名覆盖。

## 仍未支持

旧 DOC 文件请在可信 Word 中另存为 DOCX；不直接运行宏。任意多节完整迁移、特殊封面、页脚、校徽、章级编号、脚注和精确校规符合性仍需专项开发及真实样本确认。正文样本学习不是完整三节模板。生成后仍检查实际字体、分页、目录、公式显示；在真实 Word 中完成最终编辑和回存。


## 跨分节角色学习与规范核对（dev9）

此路径与原来的代表节及三节论文学习并存。适合真实两节、五节等参考 Word 的正文与普通报告文字排版。Agent 读取实际参考文档，核对角色、书面要求和冲突，程序只执行确定性的格式学习及有类型约束的规则。没有从自然语言自动解析/确认学校规范的能力。

~~~sh
paperfit template roles-inspect REFERENCE.docx
paperfit template roles-learn REFERENCE.docx --name NAME --review REVIEW.json
paperfit template default NAME
paperfit build NEW.json --out NEW.docx
~~~

将实际 roles-inspect JSON 保留在本地。schema=paperfit-role-review/1；保留 source_sha256；geometry_section 明确填写实际单栏页面几何所在节（1起）；paragraphs 列出各节的直接块索引（block 从0起，包含空白、表格等块的序号，不能把显示行号当作 block）、短预览和可用直接文字 run 索引。role_samples 示例：{"body":[{"section":2,"block":9}],"abstract":[{"section":1,"block":2,"runs":[1]}]}。所有索引均需根据实际原文核对，不能使用示例值。至少一个 body 样本必须明确选择；支持 title、abstract、keywords、heading1–4、caption、cell、reference。cell 仅可选择经确认的直接文字样本或提供规则，当前不扫描表格内部样本。每个样本段落只能用于一个角色，多个样本格式必须一致。普通段落可含无害书签和缓存分页标记；对混合强调、附带脚注标记或图形说明的段落，仅可明确选择 eligible_runs 中真实普通文字作为有限排版样本；不迁移其它 run、标注或对象。域、修订、公式及复杂结构仍拒绝。编号段落仅在实际核对为标题时可学习文字格式，原列表编号不复制，生成稿保留新稿给出的编号前缀。

rules 由实际审阅者填写，例如 {"heading3":{"source":"reference_instructions","values":{"first_line_chars":2,"left_indent_chars":0,"right_indent_chars":0}}}。来源为 reference_instructions 或 user_confirmed；必须实际查阅依据，不能仅凭模板看起来像某学校就构造规则。支持 east_asia_font、latin_font、font_pt（6–72，0.5pt精度）、bold、italic、align（left/center/right/both）、first_line_chars/left_indent_chars/right_indent_chars（修正任意缩进时须三项同时明确，0–20，0.01字符精度；同时写入对应字符与按当前字号折算的 twip，替换旧缩进组）、line_spacing（{"mode":"multiple","value":1.5} 或 {"mode":"exact_pt","value":20}，受范围及底层精度约束）、before_pt、after_pt。没有样本的角色至少给出中文字体和字号；其余采用明确标记的引擎默认/正文派生值。经过核对后才设置 review_status=APPROVED；不能伪造用户确认或自动批准存在歧义的要求。保留用户或书面要求与样本的冲突及修正前后属性。

模板记录 role_provenance：REVIEWED_SAMPLE、SAMPLE_AND_RULE、RULE_ONLY（未指定项仍使用默认）、UNCONFIRMED_FALLBACK。build 的 layout.role_provenance 与 unconfirmed_roles_used 仅描述实际生成的单节正文阶段，不能当作整个三节论文封面/前置页均符合学校要求；普通摘要/关键词样式也不自动应用到 thesis 前置页。模板不保存正文预览、源标题、个人信息、原始对象或列表定义。只有选定节的页面几何；文档网格对齐仍默认禁用。尚未支持脚注格式、混合标签/正文字符样式、复杂校徽封面、完整动态页眉页脚、完整多节复刻和四级原生列表/目录；已有 Word 保守 reformat 的角色和属性范围不随本入口扩大，规则专属角色不能假设已在 reformat 应用。实际学校模板验收仍需 Word 视觉及页码核对。

真实模板试用见 LOCAL_VALIDATION_PHASE9.md。已安装的 dev8 不自动升级；不得删除工作中的模板或重装来宣称完成升级。
