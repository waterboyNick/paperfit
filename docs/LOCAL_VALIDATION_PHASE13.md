# Phase 13 — independent thesis zones and cross-school benchmark

Candidate version `0.1.0.dev13`, preserving plan/1 and the existing ordinary report path. The reviewed plan/2 adds independent active zones, page number policy, inline or separate abstracts, optional abstract title/metadata, a constrained two-column cover table, and fresh native heading numbering. The managed launcher and runtime/maintenance mechanics are unchanged; only the installed Skill guidance is extended.

## Local regression

Actual runs on Linux, Python 3.12.16, python-docx 1.2.0, lxml 6.1.1 and Pillow 12.2.0 (within the package's pin), with existing Pandoc. The available host Pillow 13 was outside the pin; a compatible existing local dependency was isolated for testing. No system modifications or clean install performed.

- Text-only: 117 tests, 105 passed, 12 conditional skips, 0 failures, 23.649 s.
- Optional official academic-mathtype-engine 1.1.0 wheel: 117 tests, 113 passed, 3 conditional skips, 1 error, 51.576 s. The unchanged `test_standalone_math_collection_preview_and_native_payloads` matrix preview fails because the host lacks the required TeX preview toolchain (latex, amsmath, amssymb, dvipng). The same test on the exact dev12 baseline fails with the same UnsupportedFormula error. This is an environment-limited regression; do not claim the full math suite passed.
- Nine added structure cases include invalid review/role rejection, absent zones, continuation, native numbering and plan/1 compatibility, table and page-policy tamper detection, and native OLE preservation. All new cases passed with the math backend; its native preservation case skips without math.

## Real-reference benchmarks (local only)

Reused the fixed synthetic library-seat study and user-provided Hebei Normal University and Sichuan University references. Reference documents and raw reviewed profiles are not tracked. The source documents were unchanged. Explicit reviewed values and disclosed defaults were used; no official emblem or signed declaration was reproduced.

| Output | Plan audit | Active zones | Native numbering | Page numbers | Rendered pages |
| --- | --- | ---: | --- | --- | ---: |
| Hebei Normal | PASS (798 checks) | 6 | chinese4 | front Roman I–III, body Arabic restart 1 | 12 |
| Sichuan | PASS (863 checks) | 5 | decimal3, fourth level unnumbered | Arabic continuous across front/body | 11 |

Both outputs include the bilingual abstracts, 15 TOC cache headings, four heading levels, one table, one figure, one native MathType formula, 3 SEQ fields, 4 REF fields, two synthetic bibliography entries, appendix and acknowledgements. Cross-reference and native payload checks passed. The Sichuan plan additionally uses the reviewed bracketed inline abstract labels, independent bilingual title/metadata roles, cover table with value lines and 20 pt body leading. The Hebei demonstration declaration is synthetic. The independent pure-text benchmark (`examples/benchmark_v1/windows_text.json`) built with both reviewed profiles and passed 453/459 plan checks, respectively, without a formula.

LibreOffice rendered both final documents; all 23 pages were reviewed as contact sheets and PDF text bounds were inside each page. No obvious visual clipping in the previews. Font substitution, short synthetic back matter and larger source-derived heading spacing remain visible; no pixel-level matching or institution certification. TOC starts with computed heading text and intentionally has no unverified page numbers; its native field requires Word refresh. An additional synthetic regression exercises six-zone composition; a third real school reference was not obtained (candidate public attachments required CAPTCHA).

## Outstanding acceptance

- A third authentic school DOCX and reviewed plan are needed before claiming wider cross-school generalization.
- Actual Windows dev11 → dev13 upgrade, template/default preservation on the user host, new Harness-session Skill discovery, desktop Word field refresh/edit/reopen and desktop MathType all NOT_RUN. See [Windows acceptance procedure](WINDOWS_ACCEPTANCE_DEV13.md).
- Plan/2 has restricted structural patterns. Complex covers, official declarations/logos, arbitrary page zones, grid snapping and footnotes remain outside scope. A plan template is not suitable as the default for the maintenance report probe; keep existing defaults and learn new schema in a disposable workspace for rollback tests.
- Hosted CI not run. No user installation, reference, default template or working runtime was changed. This is a candidate validation record, not release acceptance.

## Phase 13 follow-up — full complementary Linux acceptance (2026-12-15)

Tested the unchanged dev13 runtime at `97c8b55e1c8d924304e4c6b32f07d4e1e432eee0`. All 48 tracked files under src, tests, scripts, skills and pyproject.toml matched the remote Git blob identities. No engine, test assertions, dependency pin, or installed user runtime was modified.

The earlier matrix error and skipped real-TeX probe were resolved by repairing the **isolated local test environment**. Existing TeX Live 2025/dev binaries and AMS resources were present, but the host lacked generated format/index data and dvipng. A scoped, standard APT download from the configured signed Debian snapshot obtained `dvipng=1.18-1` (SHA-256 `26d06fb4ebb3777ee9281a44e60c32383ec593ae7efd6171f64c35dab3d50f28`); the package was extracted into the workspace and its shared libraries resolved. After the first attempt reported a certificate-verification error, the environment-provided trusted CA was used for one successful retry (TLS and signed package/index verification retained). Built the LaTeX format from existing TeX Live sources with the bundled US language configuration, and scoped the TeX data path and format/cache directories to this run. No system-wide install, permission change, security downgrade or substitute preview renderer. The matrix rendered directly via `latex -no-shell-escape` and actual `dvipng`, and visual inspection confirmed both rows and delimiters; the raw dvipng probe warned that the host font map was missing, but generated a nonblank, legible preview. This does not certify Windows fonts or desktop rendering.

Python 3.12.16, python-docx 1.2.0, lxml 6.1.1, isolated Pillow 12.2.0, verified official academic-mathtype-engine 1.1.0 wheel (SHA-256 `223edbeddc8090a2eea7606a9c6fa96943e851b1354bbdc973f48c4c388bbe0e`). Actual runs:

| Test mode | Cases | Passed | Conditional skips | Failed | Seconds |
| --- | ---: | ---: | ---: | ---: | ---: |
| Targeted native collection and real fraction/matrix probe | 2 | 2 | 0 | 0 | 3.191 |
| Text-only (backend absent) | 117 | 105 | 12 | 0 | 15.398 |
| Math-enabled (real TeX and dvipng) | 117 | 115 | 2 | 0 | 32.151 |

All 117 distinct unittest IDs were compared across the two full runs; **117/117 passed at least once, with zero uncovered cases or failures**. The 12 text-only skips are covered by the math-enabled run; the two math-mode skips deliberately test missing-backend behavior and both passed in the text-only run. These are complementary modes, not 234 distinct tests.

Built and installed the unchanged PaperFit package into an independent local target with no dependency installation/network fetch during the package build (`--no-index --no-deps --no-build-isolation`, existing controlled dependencies). Verified the installed import and metadata version 0.1.0.dev13. Both installed CLI `doctor` and `self-test` passed with and without math; math self-test generated 4 native equations, and doctor reported the actual fraction and matrix probes PASS with `preview_backend=tex` and `native_payload=PASS`. Text self-test generated 0 equations. No desktop Word/MathType was opened.

The previous incomplete Linux math results above are historical and superseded for this unchanged code by this follow-up. Windows actual upgrade, template/default preservation on the user machine, new-session Harness discovery, desktop Word/MathType edit/refresh/reopen and third authentic school validation remain NOT_RUN. Hosted CI remains unverified for dev13; the last recorded run is the previously documented billing-blocked run, and no payment/visibility changes were made. This follow-up is a documentation-only validation record and does not increment the version or approve publication. See [Windows acceptance procedure](WINDOWS_ACCEPTANCE_DEV13.md).
