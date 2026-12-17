# dev16 独立 Word 试验

这是免安装的桌面诊断包。仅在自己的 Windows 桌面、普通权限下手动运行。使用已验证的原始 Python 3.11 和 Windows PowerShell COM，新建一份仅含测试文字的文档。无需启动 DeepSeek，不修改 PaperFit、系统权限或执行策略。

1. 将 ZIP 全部解压到可写目录。保存文档并退出所有 Word 窗口。
2. 双击 run_word_trial16.cmd。确认空闲后按 Y，等待结果。若系统阻止运行，停止并保留提示，不改变安全设置。
3. 结果保存在同目录 word-result-*.json。仅需查看本次新文件。文件可能含用户名、解释器路径和错误路径，分享前可打码。
4. 若出现 WORD_ALREADY_RUNNING，先检查未保存文档和后台窗口。若出现 WORD_DIALOG 或 WORD_TIMEOUT，请记录弹窗文字并自行处理。程序不结束 Word，超时可能留下进程或临时文件。

双击入口固定使用 %LOCALAPPDATA% 下 Programs/Python/Python311/python.exe。没有匹配解释器时停止。命令行也可使用已核对的原始 Python 直接运行 paperfit_word_trial16.py --confirm-idle。命令行直接运行时 JSON 输出到控制台。

PASS 仅表示该桌面上下文通过用户临时目录探测、Word 新建、保存、关闭、只读重开、测试文字回读及 DOCX 校验。尚未验证 Harness 权限、真实论文目录刷新或版式。此试验不会升级已安装的 PaperFit。Word worker 沿用 dev15 的 35 秒监控预算。双击入口的用户确认和系统启动时间另计。

## dev16.1

退出 Word 时传入引用参数，清理步骤分别标记。前一次 Windows 测试已完成新建、保存和只读重开，退出失败。修正后仍需 Windows 实测。请解压至新文件夹，确认结果中 source_version 为 dev16.1-trial。
