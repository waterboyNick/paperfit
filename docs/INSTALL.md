# Local Skill bootstrap — 0.1.0.dev10

## Scope and permission

This is a private development entrypoint, not yet a public one-prompt release. It is intended for an Agent with Python 3.10+, a trusted reviewed source checkout, an authorized existing workspace and an existing skill discovery parent that the host actually reads. The Agent must obtain any host permission through its normal approval flow. The installer does not discover host identity, modify profiles or system ACLs, set a global PATH, or install a separate desktop application.

DeepSeek Harness documents project discovery under .dsh/skills and .agents/skills and user-level discovery under its actual configured homes. Inspect the installed version's official documentation first; never infer the desktop data path from an unrelated third-party application. The repository's developer documentation is at https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/subsystems/skills.md and the official desktop site is https://www.deepseek.com/harness/en/. Discovery order and actual platform behavior require a real session test.

## Entry

~~~sh
python scripts/install.py --workspace <authorized-existing-workspace> --skill-root <authorized-existing-skill-parent>
~~~

Placeholders must be replaced with real authorized paths. The optional --math argument requests the official 1.1.0 backend and full math doctor/self-test. A local --wheelhouse directory uses normal pip with --no-index and --find-links; it must contain the complete authorized build and runtime dependencies. Without it, dev10 first acquires compatible binary wheels for the declared build and runtime requirements from PyPI, with bounded retries and timeouts, and then runs an offline --no-index installation from the acquired wheelhouse. There is no source reconstruction, silent downgrade, or hidden retry. Full wheelhouse packaging, hashes/locks for transitive dependencies, and clean successful install remain release work.

Developers may explicitly provide --adopt-python <existing-matching-isolated-python> instead of creating/installing a venv. No dependency installation occurs in adoption mode. The source version and interpreter identity are checked before actual doctor and self-test. A developer's approved pre-existing environment is not proof of a clean installation.

## Behavior

- Runtime, work, local template home, cache and temp directories are separate under workspace/.paperfit. New runtime uses a unique directory, normal venv/pip, bounded subprocesses. On failed installation, only the newly created runtime/stage is removed; existing user state is retained.
- The installer writes a skill only after doctor and self-test succeed. It copies a concise SKILL.md, launcher, local input/reformat docs and a receipt into the explicitly chosen skill parent. Launcher calls the fixed interpreter with -I and configures the stable local template home; does not modify host or global configuration.
- Same matching registration can be reused after file/receipt/path checks and actual revalidation, without reinstalling packages. Adoption requires explicit confirmation of the same interpreter. Unmanaged, changed or version-mismatched skills are blocked without overwriting. Routine installation never upgrades an existing skill. Explicit side-by-side maintenance is documented separately in MAINTENANCE.md; concurrent/untrusted local filesystem use is not supported.
- REGISTERED means Skill files created; REUSED means matching existing configuration validated. Both retain skill_discovery=NOT_RUN and desktop_word=NOT_RUN. Agent must test real discovery in a new conversation; no claim of global discovery or new-session platform integration.
- Keep .paperfit and installed skills out of Git. Any user data or paths remain local.

## Local evidence

Linux test of the actual installed dev4 wheel in a test venv populated with existing dependencies (test-only .pth fixture, not the production installer). Text and optional official MathType 1.1.0 registrations passed actual doctor/self-test. The text registration used Chinese and spaces in the workspace path, then the generated fixed launcher from a different working directory built Word, learned and set a default template, and reused the default in a separate process. Repeat setup returned REUSED; the original saved template and installation receipt SHA-256 were unchanged. A pre-existing unrelated skill was protected. A real venv installation with an intentionally empty offline wheelhouse blocked at pip_install, removed the new runtime and did not publish a skill. Six additional unit tests cover registration/reuse, collision, explicit adoption, modified files, failed probe, and cleanup after pip failure. The pre-existing 37 core cases also passed across complementary math/no-math environments.

The preceding paragraph is historical dev4 evidence. dev8 subsequently passed a single real Windows DeepSeek Harness text-only private installation using Python 3.11.9 and a local wheelhouse; actual Skill discovery and a real report build were recorded. dev10 has not yet passed clean production dependency acquisition or real Windows upgrade validation.

## dev10 — preflight and bounded installation

Run the installer with the intended Python and --preflight, using the actual authorized workspace and existing skill-root arguments. This runs a real isolated subprocess to import venv/ensurepip and create, write, read and clean up a private temporary directory in the approved workspace; it does not create a venv or register a skill. PATH and the Windows py launcher provide an inventory of possible interpreters only. A candidate is not deemed compatible without a real probe. The operator chooses an approved interpreter explicitly; never attempt automatic fallback or alter ACLs. Python 3.12.14 failed this class of operation on the tested Windows Harness, while the separately installed Python 3.11.9 passed there; this is host-specific evidence, not a universal Python-version restriction.

Fresh created runtimes always execute the preflight before venv creation. Online acquisition uses a bounded pip download of binary wheels for setuptools, wheel, python-docx, lxml and Pillow, plus the official pinned MathType dependency only if requested. Transitive dependencies are resolved by pip. Download and offline installation are separate phases; --wheelhouse uses an already approved complete wheelhouse and skips download. Each subprocess is bounded; no hidden retry of the whole installation. Dependency acquisition still requires a trusted source, appropriate wheel tags and a compatible Python. Hash-locked complete release bundles are not yet provided. Phase, error classification hints and cleanup failures are reported separately so a cleanup error cannot replace the primary error. Failed new installations may leave their own files if cleanup is denied; do not force removal of unrelated paths.

For existing dev8/dev9 created installations, only the explicit maintenance entrypoint can switch versions. Read [MAINTENANCE.md](MAINTENANCE.md) first. The historical installer receipt schema is unchanged. Keep existing working environments until the current complete source and actual host have passed acceptance.
