# 本地验收：运行环境探测与公式执行保护

版本 0.1.0.dev3；基线 799f570d4776b20e9cf13afae8c49a4bb886b672。面向 2026-12-13 维护者的 Windows DeepSeek Harness 交接。只修改 PaperFit 私有开发分支。正式 MathType 1.1.0 wheel SHA-256 223edbeddc8090a2eea7606a9c6fa96943e851b1354bbdc973f48c4c388bbe0e 核验一致，原生编译器未修改。

## 运行与回归

Linux，Python 3.13.5，python-docx 1.2.0，lxml 6.1.1，Pillow 12.3.0，Pandoc 3.1.11.1，TeX / dvipng 可执行；本地正式 wheel 安装。源码回归 37 项，原有 23 项均保持。

| 环境 | 通过 | 有意跳过 |
|---|---:|---:|
| 无 MathType | 30 | 7 |
| 有 MathType 1.1.0 | 35 | 2 |

互补覆盖 37 项不同测试，无失败。新增 14 项包括实际目录读写/替换/清理、缺失目录保护、Windows mkdir 策略的 mock、模拟权限及上游 tempfile 阻断、纯文本隔离、依赖缺失/版本、空白预览、工作进程超时/失败后不发布及清理失败保留原始原因、缺失后端、真实正常 TeX、POSIX 测试夹具中可发现但退出失败的 TeX、以及实际 MathText 分式通过/矩阵拒绝。权限、清理和超时等故障注入不等同真实 Windows 沙箱实测。模拟故障 TeX 的实际可执行夹具仅调用一次；第二探测未执行。无 TeX 测试由隔离测试环境的 PATH 驱动真实官方 MathText；矩阵返回 PREVIEW_UNSUPPORTED，混合公式任务未生成最终文件。生产路径不改变 PATH、不回退。

另外在独立目标目录使用 --no-index --no-deps --no-build-isolation 安装 PaperFit，并安装已核验的官方 MathType wheel，使用已有 Python 依赖；从安装包而非源码运行 doctor --math、独立四公式合集、正文构建、四公式 self-test --math 均 PASS。以上不是新电脑全依赖安装验收。

## 四公式复现

使用交接中的精确四式，不改写数学表达。重新编译记录长度与交接一致：107、67、61、156 bytes。独立公式合集与正文样稿各 1 页，经 LibreOffice 渲染并目视检查，分式、积分、矩阵与求和均可见，矩阵变量斜体、括号与行列结构正常；正文编号 (1)–(4) 及指向矩阵的 REF 正常。以下是本地正常 TeX 环境的实际合集预览数据，不等同于 Word 实机的视觉对照。

| 公式 | PNG 像素（宽×高） | 对象宽×高（pt） |
|---|---:|---:|
| 求根公式 | 527×142 | 105.4×28.4 |
| 定积分 | 284×154 | 56.8×30.8 |
| 矩阵 | 183×152 | 36.6×30.4 |
| 求和公式 | 658×169 | 131.6×33.8 |

原生二进制逐式与同一输入的公开 pack_ole/compile_latex 结果匹配，官方结构校验通过，报告生成后端为 tex，预览生成和非空检查通过。实际页面查看是本轮独立人工验收；代码中的 preview_quality 与 desktop_editing 仍为 NOT_RUN。未提供新 Word/MathType 编辑记录。真实 Windows 和受限 Harness、自动安装、TeX 替代选型均未验收；上游 1.1.0 内部 tempfile 和后端选择未修复。宿主 Actions 仍因计费限制不执行，本轮使用 [skip ci]，CI 原生公式任务补充 TeX 依赖及 doctor --math 以便后续实际回归。没有修改上游仓库、复制私人日志或上传原始文稿。
