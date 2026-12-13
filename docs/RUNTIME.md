# 运行环境、真实探测与公式交付（0.1.0.dev3）

适用范围：PaperFit 本地 Agent 调用。仍使用官方 academic-mathtype-engine==1.1.0；没有修改 MTEF/CFB 编码器或已发行 wheel。此次改动用于减少排错和明确阻塞，不是 Windows Harness 兼容性认证。

## 私有且已经授权的目录

| 环境变量 | 含义 |
|---|---|
| PAPERFIT_WORK_DIR | 工作暂存根目录，默认当前工作目录；必须是已经授权、存在且适合保存私人稿件的目录 |
| PAPERFIT_HOME | 本地模板与设置目录，原有持久化机制保留，默认 ~/.paperfit |
| PAPERFIT_CACHE_DIR | 可选、已授权且存在的 Matplotlib 字体缓存目录；不设置时使用任务暂存缓存 |

输出暂存与最终文件在同一输出父目录，参考文稿保持只读。PaperFit 自身不再依赖系统默认 TemporaryDirectory，使用正常 mkdir 创建随机名子目录、按任务清理；POSIX 使用 0700，Windows 继承授权父目录权限。Python 3.12.4 的 Windows 0700 特殊 ACL 行为可见 [What's New in Python 3.12](https://docs.python.org/3.12/whatsnew/3.12.html#os)（gh-118486）。禁止擅自修改系统 ACL 或降低目录本身的保护要求；工作区必须由宿主正常授权并适合保存用户的私人文稿。

正式公式构建使用相同解释器的本地工作进程；只为该进程设置 TMP/TEMP/TMPDIR、MPLCONFIGDIR 和无 GUI 的 Matplotlib 后端。上游仍使用其正常 tempfile API；先在实际默认临时目录与实际输出父目录测试创建、写入、回读和清理，若失败则停止。没有修改标准库、PATH、TeX 安全配置或宿主权限。子进程无 shell、无自动重试；上游每个 TeX 子进程限时 20 秒，外层根据公式数量有界运行。清理失败明确报告；若同时出现原始错误，保留原始错误及清理阻断信息。任何宿主授权需求使用其正式流程。

## 检查

```sh
paperfit doctor
paperfit doctor --math --workspace /authorized/work --output-dir /authorized/output --template-dir /authorized/templates
paperfit self-test
paperfit self-test --math
```

示例目录不能原样使用，应由 Agent 按用户授权的实际路径替换。doctor 参数只测试这些目录；实际运行仍使用环境变量与所选输出路径。检查不创建缺失的根目录，不联网，不安装依赖。执行器可使用同一解释器的 `python -m paperfit`。

基础 doctor 真实检查工作目录、输出目录（可选模板目录）的子目录创建、写/读、同文件系统替换及清理，导入并核对三项基础 Python 依赖版本，实际执行 pip --version 并列出 TeX/Pandoc 路径。安装器状态单列，pip 缺失不代表已安装的纯文本功能不可用。当前不执行 Pandoc citeproc 全能力预检，不保证 pip 能下载安装。未请求 math 时不载入 MathType。

doctor --math 使用官方 1.1.0 分别生成合成求根分式及二阶矩阵。分式失败后不重复触发矩阵，报告 NOT_RUN；分式通过、矩阵失败时表明只验证了有限能力，完整探测状态 BLOCKED。上游的 TeX/PATH 选择规则没有修改；当前不自动降级或隐藏 TeX。self-test --math 现使用交接中的四式（求根、积分、矩阵、求和），生成新稿及模板复用稿。

## 错误与交付

| 代码 | 含义与处理 |
|---|---|
| MISSING_PATH / PERMISSION_DENIED | 目录不存在或权限被拒绝；使用已经批准的目录或正式授权 |
| UPSTREAM_TEMP_FAILED | 上游实际需要的 tempfile 操作失败；不能靠修改 ACL、猴子补丁或替换路径掩盖 |
| MISSING_DEPENDENCY / DEPENDENCY_VERSION_MISMATCH | 使用正式安装流程核对版本与依赖 |
| TEX_EXECUTION_FAILED | TeX 在 PATH 中，但真实编译/预览失败 |
| PREVIEW_UNSUPPORTED | 当前官方 MathText 后端无法处理表达式 |
| TIMEOUT / WORKER_FAILED | 有界子进程失败或未返回有效报告 |
| NATIVE_PAYLOAD_MISMATCH / NATIVE_VALIDATION_FAILED | 原生对象核验失败 |
| PREVIEW_BLANK / PREVIEW_INVALID | PNG 无可见墨迹或无效尺寸等 |
| CLEANUP_FAILED | 暂存清理失败；不擅自改变目录权限 |

调用方必须读取退出码和 JSON。相同根因最多一次有实质条件变化的重试；禁止自制公式预览和未经授权系统操作。无满足实际表达式的官方后端时明确阻塞。若只需简单公式，可以在有限能力已明确且实际公式正常生成和核验时执行该范围，但不可宣称完整平台兼容。当前仍需单独解决上游渲染与 tempfile 缺陷。

math/build 统一通过受控公式执行路径，原生结构校验后，将每个 OLE 与同一 LaTeX 使用公开编译和封装 API 的结果逐字节比较，验证 PNG 非空墨迹及正值对象尺寸。报告 `math_rendering` 记录每个公式 ID、后端（1.1.0 已知选择规则）、无回退标记、像素尺寸、墨迹包围盒、预览 SHA-256、原生 SHA-256、donor 对象尺寸；正文构建另记录最终对象尺寸，并检查哈希与正文 manifest 一致。公式工作进程先产生暂存文件，父进程仅在成功报告后接收，不把失败的工作文件当成正式文档。此路径保留现有 VML 归一化及原生对象完整性回归。

`native_structure=PASS`、`native_payload=PASS`、`preview_generated=PASS` 与 `preview_quality=NOT_RUN`、`desktop_editing=NOT_RUN` 分开报告。尺寸和墨迹检查不能证明矩阵间距、数学字体或数学语义完全正确；正式视觉验收须目视检查生成页面，实际桌面编辑回存另行验证。不要把程序通过等同于真实 Windows Word 和 Harness 通过。
