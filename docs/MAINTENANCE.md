# PaperFit dev10 显式升级和回退（私有开发测试）

## 范围

目前仅支持同一已授权 workspace 下由 PaperFit 安装器创建的独立 venv（receipt mode=created），从 dev8 或更高旧开发版显式升级到更高版本。已有 adopt 模式、非托管/已修改的 Skill、迁移工作区、跨文件系统目录切换、并行任务与自动更新不属于支持范围。此工具不升级正在运行的会话，不安装/转换数学依赖模式，不删除旧运行环境，不迁移模板 schema。使用前须取得用户对升级操作的明确批准，并结束其它 PaperFit 任务；维护锁仅防止另一个维护进程，不阻止普通 launcher 任务。目录切换存在两个 rename，不能宣传为断电安全或并发原子替换。真实 Windows/Harness 尚未验收。

## 预检与升级

在新的、经维护者批准的源码目录，用用户明确选择且经预检的 Python 3.10+ 执行下列命令；所有占位路径须替换为真实已授权路径。旧版 workspace/skill-root 必须与实际安装一致。建议先运行：

~~~sh
python scripts/install.py --workspace WORKSPACE --skill-root SKILL_ROOT --preflight
~~~

预检使用实际 tempfile 写读及清理，解释器清单不等于自动确认兼容性。失败时按宿主正式审批流程处理，或明确选择经授权的其它兼容 Python。不要修改 ACL、关闭沙箱或使用管理员权限强制完成。对于已有可用的 wheelhouse（须匹配选择的 Python/平台且包含完整运行/构建依赖），使用显式离线升级：

~~~sh
python scripts/maintenance.py upgrade --workspace WORKSPACE --skill-root SKILL_ROOT --wheelhouse WHEELHOUSE --confirm-idle
~~~

省略 --wheelhouse 时采用 dev10 的有界下载、再离线安装流程。请先核对依赖来源与环境；不承诺一次联网安装一定成功。旧模板、默认设置与 Skill 的文件哈希先被检查。维护器在独立事务下建立本地临时模板库副本（普通文件和目录；64 MiB / 5000 项上限，拒绝重定向路径），旧/新运行环境分别执行 identity/doctor/self-test、读取全部模板列表及默认模板、实际用已有默认模板生成一份合成报告并检查 DOCX ZIP。只有列表/默认项与模板副本哈希保持一致才进入切换。该测试不能保证每个模板的完整视觉等价；无默认模板时跳过默认报告测试。验证后清理副本，再用同一工作区原有 home 生成新的 Skill 回执。旧 Skill 移到 .paperfit/upgrade-.../previous，且原 venv 保留；新的 Skill 通过第二次 rename 发布。事务记录包含版本、回执摘要及本地路径，留在本机；不能上传私有日志/模板/回执。只有返回 PASS/UPGRADED 才表示本地切换与数据核验成功。保存返回的 transaction；若 lock_cleanup=BLOCKED，应停止后续维护并核查实际状态。skill_discovery/desktop_word 仍 NOT_RUN。

## 回退和失败处理

明确指定实际事务编号，使用同一已批准的新源码，不重新安装：

~~~sh
python scripts/maintenance.py rollback --workspace WORKSPACE --skill-root SKILL_ROOT --transaction TRANSACTION --confirm-idle
~~~

回退先核对事务、当前与旧 Skill 回执及旧运行环境，在当前模板库副本验证旧版能读取/生成，再切回旧 Skill。升级后新建的模板与新默认设置仍保留；如果旧版无法读取或生成，回退会停止，不强行改写用户数据。旧版可读取不等于支持所有新版特有样式。新 Skill 保留为 retired，新/旧 venv 都保留。当前工具不执行历史运行环境的垃圾回收。

切换前失败只尝试清理本次自己创建的候选目录；旧安装保持原样。切换第二步失败时尝试恢复旧 Skill；如果恢复也失败，明确返回 RECOVERY_REQUIRED 和事务编号及备份位置。若当前 Skill 缺失但旧备份仍在，可在确认无其它任务、权限恢复后按上面的 rollback 操作恢复，不改动用户模板；遇到其它不匹配或中断状态时先核对实际回执和目录，不能盲目重跑、重新安装或删除备份。断电/强制终止可能留有维护锁，需要人工确认没有运行维护进程之后才能处理。任何清理/权限阻塞按宿主正常授权，不使用权限绕过。

## 实机验收

当前 dev10 只完成 Linux 维护层专项和合成包实际 venv/pip 生命周期测试。真实 PaperFit 完整当前源码回归、干净 Windows 依赖获取、用户真实模板升级、Windows 目录切换、实际新会话 Skill 发现及 Word/MathType 视觉编辑仍为验收项。用户现有 dev8 保持使用；维护者确认完整新版本后再授权在该环境试用。详见 LOCAL_VALIDATION_PHASE10.md。

## 补充验收：完整 dev10 源码（2026-12-14）

完整固定提交的78个文件已通过 Git tree 核验；97项回归在纯文字87通过/10条件跳过、含公式95通过/2条件跳过，互补全部通过。实际 dev8 与 dev10 运行包在 Linux 独立环境完成纯文字及公式模式升级和回退，旧模板/default 哈希、新增模板及旧 Skill 备份均保留。依赖采用预装 Linux 包的明确测试夹具，不能据此宣布干净环境安装成功。详见 [完整验收](LOCAL_VALIDATION_FULL_DEV10.md)。允许维护者在明确授权后继续既有 Windows dev8 的私有升级试用；保持同一工作区、实际 Skill 根及经预检的解释器，优先使用此前成功的本地 wheelhouse，不自动修改现有环境。真实 Windows 目录切换、新对话与桌面显示仍待验收。

## dev11 Windows 路径修复

维护副本位于原有工作区的 .paperfit/.v-<16 hex>，工作子目录 w，避免多层事务路径。切换前增加已知嵌套深度的实际文件读写、替换和清理探针。原工作区与永久模板库、运行环境、技能根目录保持不变。若路径预算或探针失败，停止维护，不迁移当前安装或修改系统设置；保留错误细节供维护者排查。完整回归见 LOCAL_VALIDATION_PHASE11.md。
