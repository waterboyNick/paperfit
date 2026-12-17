# PaperFit private DeepSeek Harness acceptance trial

This guide is for maintainer-approved private testing, not a public installer announcement. Use the fixed dev8 source with the complete verification record. No website, external service or user account is required by PaperFit. Actual host permission and supported Python/dependency setup are required. Do not upload private papers or templates to unapproved services.

## First trial: text-only

1. The maintainer downloads the private reviewed source snapshot from GitHub and extracts it in an approved local workspace. The agent uses only that supplied checkout; it must not guess credentials or recreate the engine from snippets. The optional math package is deliberately excluded initially.
2. Give the agent the prompt below. It must read docs/INSTALL.md, skills/paperfit/SKILL.md and the installer help. Use actual host-documented skill directory and existing authorized workspace. Invoke scripts/install.py with the actual required arguments and no --math. Do not guess a global skill folder. The installer reports REGISTERED or REUSED only after actual doctor and self-test success. If dependency setup fails, report the classified blocker; use the host approval process and at most one evidence-based retry, without permission bypass.
3. Verify real skill discovery in a fresh conversation. Ask the agent to learn a trusted school DOCX, save its name, and set it as default if requested. Use template diagnose, followed by actual reviewed mapping as described in the installed docs. Check it reports whether it learned the full supported three-section layout, a representative section, or only confirmed samples. Avoid approving ambiguous roles or inventing content.
4. In a separate new conversation, ask for a short synthetic course report or thesis using the stored template. Include genuine supplied bibliographic metadata if testing citations. Confirm the launcher actually ran and a new DOCX exists. Inspect in Word; refresh the native TOC if needed. Check reference author/old content absent, original untouched, and template still available.
5. Repeat installation only as a controlled reuse test; compare local template and receipt hashes. Never delete the previous skill/runtime or overwrite existing templates to force a successful trial. Automatic upgrade remains unsupported.

## Copy-paste private trial prompt

请使用我提供的 PaperFit 私有开发版源码文件夹，按照其中的 docs/INSTALL.md 和 skills/paperfit/SKILL.md 安装论文排版技能。请先确认当前 DeepSeek Harness 的真实技能发现目录、已有授权工作区和 Python 环境，再调用项目自带 scripts/install.py 完成纯文字版安装（本次不要安装数学公式额外依赖）。我没有编程基础，请自行处理技术步骤，必要的权限使用 Harness 正式授权流程。不要修改系统权限、绕过沙箱、临时重写排版程序或反复安装。安装后实际运行 doctor 与 self-test，并确认技能文件已注册。若遇到阻塞，请简明说明原因，不要声称已经安装成功。保留我已有的文件和模板。下一次新对话我会提供参考 Word，测试模板学习、保存和复用。

## Separate optional math trial

Only after the text-only workflow works, use a separate approved test workspace and skill root for a math-enabled install with the pinned official dependency. Existing text registrations must not be overwritten or converted in place. Exercise actual fraction/matrix probes and the four handoff formulas, record backend and error codes. Open the generated document with Word/MathType, inspect previews before editing, double-click each equation, edit/save/close/reopen. No COM process killing, no placeholder render, no source reconstruction. If TeX or upstream tempfile is blocked, preserve the classified result rather than substituting another implementation.

## Record the actual result

Record host version, Windows/Python version, install mode, dependency failures, approval prompts, real skill discovery, new-chat default-template reuse, generated file and Word observations. Separate install/structural/visual/desktop results. Do not send raw private logs, author information, local paths or template contents to GitHub. Redact and share a concise technical report. Actual user machine acceptance remains open until these steps are performed.

## Existing installation: future dev10 maintenance trial

Do not run the fresh-install prompt above against an existing installation. After full current-version regression and maintainer approval, follow MAINTENANCE.md from the reviewed new source checkout. Reuse the actual existing workspace and skill root, explicitly approve the compatible Python and wheelhouse, stop all other PaperFit tasks, and retain both runtimes and transaction backups. Verify current template names/default and a synthetic report in a fresh real Harness conversation after the switch. The dev10 maintenance lifecycle has been tested with synthetic packages on Linux; the real Windows upgrade remains pending. Do not replace the currently working dev8 registration until the maintainer authorizes that test.

## dev10 complete-regression follow-up

The complete source archive at cfaa063efdb4f670a088977db27889eb1d2eac4d has now passed the full 97-case complementary regression. Actual dev8/dev10 engines have completed both Linux text and math upgrade/rollback trials with existing dependency fixtures. See LOCAL_VALIDATION_FULL_DEV10.md. The maintainer may explicitly authorize a Windows private upgrade using this fixed source, previous verified compatible Python, actual same workspace and skill root, and the previously successful compatible wheelhouse. Run real preflight, then maintenance.py upgrade with --confirm-idle only when the other PaperFit tasks have stopped. Record results, transaction and template/default preservation, then test discovery and generation in a new conversation. No automatic update, forced retry, cleanup of the old environment or Windows success claim before the actual trial.
