# dev15 Windows 本地验证

只做一次独立探针。无需先升级，无需重建模板，保留 dev14 和原候选文档。
用户自行保存文档并关闭全部 Word 窗口。确认空闲后，读取现有 Skill 的 install.json，
取 python 字段中的实际运行时解释器。下例在已解压的 dev15 源码根目录运行。
$Python 是上述解释器，$Workspace 是现有已授权工作区。

~~~powershell
& $Python -I scripts/word_trial.py --workspace $Workspace --confirm-idle
~~~

这个入口使用指定运行时现有依赖和 dev15 源码，返回 installation=NOT_RUN。
如 Windows 用户会话已具备执行条件，可先直接测试。需要比较宿主时，
在相同机器、同一解释器及同一源码下另做一次 Harness 测试。不能把两个
同一宿主内的子进程视为两种环境。不要针对同一故障反复请求授权。
不要修改执行策略、ACL 或注册表，不结束 Word，不自动重试。
如果沙箱拒绝读取或写入用户临时目录，记录具体阻断并停止。

## 结果解读

- WORD_TEMP_UNUSABLE 表示用户 LocalAppData 下 Temp 的存在性或创建、
  写入、回读、重命名、删除检查失败。检查使用随机探针文件，未清理任何旧文件。
- WORD_ALREADY_RUNNING 表示检测到 Word。先让用户确认是否有未保存文稿。
- WORD_DIALOG 表示观察到 Word 的可见标准对话框持续约一秒。保留窗口供用户查看。
  不读取文稿，不操作对话框。其他窗口类型、其他桌面和不可见弹窗可能只能由超时发现。
- WORD_TIMEOUT 的 phase 表示最后收到的操作。probe 总预算 35 秒，
  激活 15 秒，新建 12 秒，清理 10 秒。finalize 总预算 120 秒，较大文档可能超时。
  仅停止独立的 PowerShell 子进程。Word 可能仍在运行，PIDs 只是观察结果，
  无法单凭它认定进程归属，不应据此自动结束进程。
- phases 给出各阶段开始时相对的毫秒数，elapsed_ms 是监控时间。
  COM 返回的 HRESULT 随首个错误保留。cleanup_errors 或 cleanup_failure 独立记录。
  宿主自身的权限审批记录需由宿主提供。日志可能含本机路径，只在本地保存。
- 未写临时 ps1。使用 Windows PowerShell 的固定内置命令和 COM，路径只通过子进程
  环境传递。保留系统策略，仍可能被应用控制、受限语言或宿主阻断。
  TEMP/TMP/TMPDIR 仅对子进程设为用户 Temp。COM 服务端的实际环境可能不同，
  仅凭探针成功无法断定 dev14 的唯一根因。

## 后续验收

探针通过后再由维护者按 docs/MAINTENANCE.md 明确执行升级，核对版本、
原模板与默认设置。用已安装 launcher 再运行 word-probe，确认真实调用路径。
在确认空闲时用 word-finalize INPUT.docx --out NEW.docx --confirm-idle
处理 dev14 已生成的两份待定稿副本，使用新文件名。核对目录页码、分节、
自动编号、交叉引用、插入标题后更新目录与另存重开。视觉和编辑验收独立记录。
本版本不自动升级，不修改原稿，不支持含 OLE、外部关系或不支持的域的自动定稿。

## 2026-12-16 本地验证

Linux Python 3.12、python-docx 1.2.0、lxml 6.1.1。首次系统 Pillow 13 超出
项目范围，影响两个 doctor 测试。使用隔离的 Pillow 12.3 后运行 132 项，
120 项通过，12 项可选公式后端测试跳过，零失败。纯文字 self-test 通过。
7 项新增测试含模拟时钟、进程和窗口，未启动真实 Word。四份用户提供的
dev14 合成文档摘要与报告一致，通过本地 DOCX 输入检查和结构审计。
独立试验入口在 Linux 返回 WINDOWS_REQUIRED。Windows PowerShell 实际执行、
Word COM、Harness 授权次数、实际用时、目录更新与桌面编辑仍待实测。
