# dev18 独立运行环境（Windows 本机候选）

本机入口由用户从可信的离线分发目录启动。仅支持原始 Python 3.11.9 x64、普通用户桌面、受管纯文字 dev17 和指定的三个模板。先退出所有 Word，停止其他 PaperFit 作业。不得用管理员身份运行，不修改完整性标签和权限。Desktop 的审批模式和 Windows 的完整性级别分别检查。

脚本 scripts/desktop_setup.py 供离线包使用。分发时将 src/paperfit/desktop.py 和 word_watch.py 同步到包内 scripts，附带 install.py、maintenance.py、四份技能文档、sample.json、两份经授权的本地验收样稿、固定 wheel 集和 SHA-256 清单。样稿和原始图形不得提交。交付包完整性依赖独立提供的摘要，包内清单只能检测意外变更。

运行环境位于 %LOCALAPPDATA%/PaperFit/runtimes 下。Skill 仅含说明和回执，不从工作区导入 Python 文件。launcher 使用固定向量调用安装在该环境内的 paperfit.desktop，绑定原工作区。升级包由用户手动解压到工作区外，不能从低完整性目录启动。保留原有文件 ACL、系统策略和沙箱。安装时使用新环境的 desktop-check 确认进程完整性与用户临时目录。Word 只在普通用户进程且用户确认空闲后执行。若宿主仍受限或提升，停止并记录实际结果。禁止由插件自行变更权限。

迁移依次执行离线安装、doctor、自检、默认模板生成与审计、空白 Word、新旧样稿比对所需的两校 Word 更新和临时副本插入测试。全部通过后用同卷重命名切换 Skill，复查失败尝试恢复。保留旧环境。切换不抵御断电，不支持并发。遇到恢复错误必须保留 transaction 和 previous，不得自动重试。
回退只支持当前安装与备份匹配、模板数据未改变的情况。回退保留 dev18 环境，恢复旧入口，不重写模板。新环境维护使用本独立安装器，不调用旧版 maintenance.py 的 upgrade/rollback 命令。
安装器通过与 Harness 实际调用分别验收。新会话发现、普通用户权限以及 Word 目视检查需要单独记录。
