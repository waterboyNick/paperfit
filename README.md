# PaperFit

**让你的 AI 学会论文排版。**

PaperFit 将可编辑 Word 排版、参考 Word 的格式学习、原生 MathType 和引文处理封装为本地 Agent Skill。不需要自建网站、云端服务或模型 API。

> 当前为私有开发版 0.1.0.dev11，未正式发布。通用排版基线和已有 DOCX 保守重排已通过本地合成样稿回归。可选择多节参考文档中的正文节学习格式；通用毕业论文组装、GB/T 7714 两版顺序编码制已通过本地合成文稿回归；经核对的三节参考模板（包括有限双列字段表与目录控件的样式学习）已进入本地专项验收；dev8 已在一台 Windows DeepSeek Harness 通过纯文字离线依赖安装、Skill 实际发现及真实学校代表节学习；dev9 新增跨节角色样本、经确认的书面规则和四级标题。dev10 增加真实临时目录预检、分阶段依赖获取和显式升级/回退。当前维护层专项测试通过；复杂学校前置页、完整新版本回归和 Windows 实际升级验收仍待完成。

## 环境检查与受限工作区

开发版新增实际工作区、输出目录、依赖版本和安装器检查，以及分式/矩阵独立渲染探测。由 Agent 在用户已经授权的私有工作区内执行：

```sh
paperfit doctor
paperfit doctor --math --workspace /authorized/work --output-dir /authorized/output
```

以上路径为示意，必须使用宿主实际授权的现有目录。可通过 `PAPERFIT_WORK_DIR` 设置实际运行暂存目录、`PAPERFIT_HOME` 设置本地模板库、`PAPERFIT_CACHE_DIR` 设置可选的数学字体缓存目录。Windows 使用正常继承的工作区权限；不修改 ACL 或绕过宿主权限。`--workspace` 等 doctor 参数只指定本次探测路径，不能代替实际运行配置。

`doctor --math` 会使用正式发行包真正生成分式和矩阵，并核验原生载荷、预览可见墨迹与尺寸。若 TeX 已被发现但不可运行，或 MathText 不支持矩阵，明确报告 BLOCKED；不自动隐藏 TeX 或换用临时绘图。数学构建报告区分原生结构、预览生成与未执行的视觉/桌面验收。上游 1.1.0 的内部临时目录和后端选择机制仍未改变，受限 Windows Harness 兼容性及自动安装仍待实测。详见 [运行环境与诊断](docs/RUNTIME.md)。

## Skill 安装（开发测试）

新增本地安装入口，使用已经授权的工作区和当前 Agent 实际识别的技能目录。现阶段请仅在维护者批准的测试环境中使用。安装器创建独立 venv，正常调用 pip（可指定本地 wheelhouse），先检查实际运行环境和自检，再注册技能文件；不修改全局 PATH 或宿主设置。也可显式接入匹配版本的已有隔离 Python 环境。模板保存在工作区内的 .paperfit/home。

参见 [安装器与 DeepSeek 适配测试](docs/INSTALL.md)。dev8 已有一台真实 Windows 的安装和 Skill 发现证据；dev10 本地维护层验证通过，但尚未在该电脑升级。使用现有 dev8 的用户暂时保留运行环境。显式升级和回退仅按 [维护流程](docs/MAINTENANCE.md) 进行，不直接覆盖旧 Skill 或模板。

## 无 TeX 预览研究

[候选渲染器实验](docs/PREVIEW_RESEARCH.md) 比较了官方 TeX、MathText 和离线 MathJax SVG + Sharp。146 个原生可编码公式中，候选 MathJax 生成 146 个非空预览，MathText 生成 123 个。研究暴露了部分数学字形及行内样式一致性问题。候选后端暂不进入生产路径，正常生成仍使用官方 MathType 1.1.0。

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
paperfit doctor --math
paperfit self-test --math
paperfit math examples/equations.json --out equations.docx
```

MathType 编辑需要用户电脑上的 Word 与相应 MathType 软件。支持的 LaTeX 语法以公开发行的 [Academic MathType Engine](https://github.com/waterboyNick/academic-mathtype-engine) 为准；复杂公式预览可能需要可实际运行的 TeX。维护者的 Windows DeepSeek Harness 实测发现依赖/临时目录权限、TeX 运行失败及矩阵初始预览异常，原生矩阵编辑成功但不代表全部预览或平台兼容。当前公式功能仍处开发验收阶段，不能靠占位图、手工临时渲染或 OMML 降级完成交付。详见 [Harness 兼容性专项](docs/HARNESS_COMPATIBILITY.md)。

数字编号引文可使用结构化元数据（CSL JSON 或 BibTeX）和受支持的本地 CSL 文件，需要安装 Pandoc：

```sh
paperfit build manuscript.json --metadata references.json --csl numeric.csl --out cited.docx
```

当前支持首次出现顺序的单括号数字制；并非任意 CSL 兼容。不会查证文献真实性或编造元数据。已学习模板保存在本地 `~/.paperfit/templates`，可以通过 `PAPERFIT_HOME` 选择其他本地目录。默认模板跨进程复用。

## 通用毕业论文与国标参考文献

新增封面、中英文摘要、原生 TOC、独立分节页眉页脚、罗马数字及正文页码。可使用已学习的正文模板；学校专属前置页尚未学习。GB/T 7714-2015 和 2025 顺序编码制由固定上游 CSL 实现，2025 已于 2026-07-01 实施，按实际校规选择版本。

```sh
paperfit build examples/thesis.json --builtin --metadata examples/thesis_references.json --citation-style gbt7714-2025 --out thesis.docx
```

目录生成后须在 Word 中更新整个目录；未刷新时不虚构页码。参见 [毕业论文与国标引文](docs/THESIS.md) 及 [dev5 本地验收](docs/LOCAL_VALIDATION_PHASE5.md)。

## 学习多节模板与重排已有 Word

```sh
paperfit template inspect 学校模板.docx
paperfit template learn 学校模板.docx --section 2 --name 毕业论文正文
paperfit inspect 已有论文.docx
paperfit reformat 已有论文.docx --template 毕业论文正文 --out 已排版.docx
```

以上分节序号仅为示例，由 Agent 根据实际模板选择。`reformat` 直接调整已识别段落和普通文字的字体、字号、行距、缩进、对齐方式；原始文件保持不变。多节目标可用 `--section` 仅调整所选节，避免误改封面。默认保留页面布局；单节单栏且风险可控时可显式 `--page-layout`。对未识别角色可使用源文件哈希绑定的 `--review` 映射。详细规则见 [保守重排](docs/REFORMAT.md)。

## 使用边界

- 当前输入为结构化文稿 JSON；Agent 根据文章原文生成该中间文件。见 [输入契约](docs/INPUT.md)。
- 参考 Word 必须是可信 DOCX；支持单栏代表节，多节参考需要选择节。提取部分排版属性和样式角色，不复制参考正文、嵌入对象、页眉页脚或宏。未观察到的角色及规范化会在审计中标出；仍需目视确认。
- `build` 生成新文档；`reformat` 保守调整已有文档的文字格式，保留所有非正文部件与非排版 XML。公式段、图片段、目录、复杂结构和未确认段落保留原样；不承诺任意文档的完整模板一致性。
- `audit` 只做所声明的结构和交叉引用检查，不证明学校格式认证或桌面编辑验收。
- 普通 DeepSeek 网页版在维护者本次测试中缺少执行能力；Harness 和其他 Agent 需要实际安装、注册、自测、跨对话使用测试后才列为支持平台。

[Skill](skills/paperfit/SKILL.md) · [路线图](docs/ROADMAP.md) · [迁移台账](docs/MIGRATION_LEDGER.md)

本仓库在开源许可证和分发授权正式确认之前维持私有状态。

## 跨分节角色学习与书面规范修正（dev9）

当真实参考 Word 不符合固定三节结构时，可以先诊断，再用 `paperfit template roles-inspect REFERENCE.docx` 获取全篇直接段落和普通文字样本，明确选择页面几何所在节，核对角色及必要的书面格式修正后执行 `paperfit template roles-learn REFERENCE.docx --name NAME --review REVIEW.json`。新稿使用原有模板入口；报告区分样本、规则、两者组合及未确认兜底。四级标题在新稿正文中可使用，原生目录仍为1–3级。此路径只迁移文字排版，不复刻学校封面、原生列表定义、前置页、网格、脚注或复杂多节结构。详见 [角色审阅契约](docs/TEMPLATE_DIAGNOSIS.md) 和 [真实模板专项验收](docs/LOCAL_VALIDATION_PHASE9.md)。

## 模板兼容性诊断与手工样式学习（dev8）

先对可信参考 Word 执行 `paperfit template diagnose REFERENCE.docx`。该命令只读，检查完整三节学习的建议映射及各节代表格式，报告具体阻塞原因和可选正文候选节。诊断成功不代表全部模板可用；不自动选择正文节、不批准映射、不写模板。遇到未使用 Word 标题样式的手工排版文件，可运行 `paperfit template body-inspect REFERENCE.docx --section N`，经核对选择实际正文/标题样本，使用 `paperfit template learn REFERENCE.docx --name NAME --review REVIEW.json` 保存。详见 [模板诊断与样本学习](docs/TEMPLATE_DIAGNOSIS.md)。

## 三节毕业论文模板学习（dev8）

提供可信的封面、前置页、正文三节参考 DOCX 后，Agent 调用 `paperfit template thesis-inspect`，核对本地角色映射，再用 `paperfit template thesis-learn` 保存模板。普通的 `--template NAME` 或默认模板即可生成采用该版式的新论文。已学习模板包含独立封面、双语摘要、目录文字、页面几何、简单页眉页脚样式和页码格式，不复制参考文稿内容。dev7 新增单个双列字段表的列宽、对齐、显式边框和两列文字格式学习，以及 Word TOC 内容控件中已观察的目录样式学习。字段表须核对用途和几何后明确批准；新稿用自身字段重建，不复制参考内容。复杂封面、校徽、合并单元格、任意多节结构仍不支持；限制和使用命令见 [THESIS.md](docs/THESIS.md)。

## dev10 完整验证补充

完整97项回归已在互补环境通过，实际 dev8/dev10 Linux 升级与回退保留模板和默认设置（依赖使用既有测试夹具）。见 [完整验收](docs/LOCAL_VALIDATION_FULL_DEV10.md)。真实 Windows/Harness 升级与干净依赖获取仍待验收；现有用户仅在明确授权后按维护指南试用。

## dev11 Windows 维护路径修复

维护试验目录缩短 62 个字符，增加真实嵌套路径探针并保留自检子进程诊断。完整 101 项互补环境回归通过；真实 Windows 升级仍须验证。见 [修复验收](docs/LOCAL_VALIDATION_PHASE11.md)。
