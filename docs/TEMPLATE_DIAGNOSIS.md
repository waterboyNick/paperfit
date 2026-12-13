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
