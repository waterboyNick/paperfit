# Initial CI run record

Commit `708b2ad54ce558d34a1b9ac627c32b1140f358c3`:

- Push workflow run [49079623779](https://github.com/waterboyNick/paperfit/actions/runs/49079623779) returned failure for all three jobs.
- Pull request workflow run [49079644536](https://github.com/waterboyNick/paperfit/actions/runs/49079644536) returned failure for all three jobs.
- Job steps were unavailable/empty through the GitHub connector. A requested job log returned 404 BlobNotFound. Therefore the execution stage and failure cause are unconfirmed. Do not mark tests passed or claim an infrastructure-specific cause.
- A static follow-up addresses explicit font overrides vs inherited theme selectors in reference learning, and rejects dependent/DTD-bearing CSL styles before citeproc.
- A fresh CI run and actual logs are required to verify the follow-up. Desktop editing and Agent tests are not run.


## Billing confirmation and local validation — 2026-12-13

The maintainer supplied the Actions summary for run [49079753162](https://github.com/waterboyNick/paperfit/actions/runs/49079753162). Its annotations explicitly say the jobs were not started due to failed account payments or a spending limit. The exact allowance remaining is unknown. The screenshots are not committed.

The maintainer supplied a source archive whose ZIP comment identifies commit `4fb7bfbdec13d6ec20b8fed558e893f8da66d1c6`. Local Linux validation used Python 3.13.5, python-docx 1.2.0, lxml 6.1.1, Pillow 12.3.0 and Pandoc 3.1.11.1; existing dependencies were used. Baseline: 6 passed, 2 skipped. Offline package build/install without dependencies and installed CLI self-test passed.

A same-source template sample showed two visible differences: invented heading list formatting and fallback table-cell spacing. The patch learns dominant data-cell paragraph formatting, retains printed heading prefixes unless a supported native numbering level was observed, and rejects overwriting an existing output via the style API. Three regressions cover these behaviors and the missing MathType dependency failure path. After repair: 9 passed, 2 skipped (11 total). Compileall and self-test passed. The generated built-in, same-template and alternate-template single-page synthetic samples were rendered with LibreOffice and inspected; same-source spacing and heading formatting were restored and alternate typography/margins changed. The local font environment substitutes fonts; actual Microsoft Word font rendering is unverified. No real university templates or arbitrary DOCX reformatting were tested.

The optional official MathType package 1.1.0 could not be obtained in this runtime: pip reported no matching distribution and the direct download failed. Both native MathType tests were skipped. The missing-dependency path was tested; no partial DOCX was emitted. Do not substitute a reconstructed encoder or claim native formula testing passed. The exact release wheel is required for further local testing.

The tested patch is synchronized using the original blob base, and readback must match these locally computed Git blob IDs:

- `src/paperfit/style_extraction.py`: `5ca02fd636a8b6d3a974368e5907527e791ca929`
- `tests/test_core.py`: `62a3d3d56a920a8e59f946d442ce590303e76f96`

This commit uses `[skip ci]` during the confirmed billing block, without disabling permanent workflows. The PR stays draft, private and unmerged. Restore standard automated acceptance after billing/publication review. Desktop Word/MathType, actual reference formats (including GB/T 7714) and Agent/Harness acceptance remain outstanding.


## Official MathType wheel and local end-to-end regression — 2026-12-13

The maintainer supplied the exact PyPI wheel academic_mathtype_engine-1.1.0-py3-none-any.whl. SHA-256 matched the frozen release identity: `223edbeddc8090a2eea7606a9c6fa96943e851b1354bbdc973f48c4c388bbe0e`. Installed offline into an isolated target with pre-existing dependencies (Python 3.13.5, python-docx 1.2.0, lxml 6.1.1, Pillow 12.3.0, Matplotlib 3.10.8, Pandoc 3.1.11.1, latex and dvipng). The official doctor reported version 1.1.0, independent backend, native round trip passed. No wheel or proprietary assets are committed.

At parent `42f1306b3ad32d038f555f1dbc65e3e3e15803ee`, the math-enabled suite passed 10 tests with 1 intentionally skipped missing-backend test, and the installed CLI math self-test passed. Both previously blocked native math tests were exercised.

Extended synthetic smoke test: the same manuscript generated under the built-in and an alternate learned template contained 4 display and 2 inline MathType objects (all Equation.DSMT4), 0 OMML, 5 numbered equation/table fields and native REF fields. All six OLE parts were byte-identical across the two independent builds and a direct migration of the original manuscript. The direct migration preserved 27 non-edited package parts byte-for-byte. Both one-page manuscripts rendered successfully in LibreOffice, with visible quadratic, integral, matrix and summation equations and correct displayed numbering. Actual Windows Word/MathType edit-save-reopen is NOT_RUN.

An additional four-formula standalone collection passed native validation but its original unfilled VML path caused blank previews in LibreOffice. PaperFit now shares its existing manuscript preview normalization with the standalone collection path. The adapter changes only four shape attributes in document.xml, preserves the image and OLE bindings, verifies all other package parts byte-for-byte, and invokes the official native validator before and after normalization. It does not modify the upstream MathType package or its formula encoder. An intermediate test exposed mutable ZipInfo offsets during archive rewrite; fixed by copying each ZipInfo. After the patch, the one-page four-formula collection was rendered again and inspected; all four previews were visible.

Final local suites:
- Without optional backend: 9 passed, 3 skipped (only native math tests).
- With verified wheel: 11 passed, 1 skipped (only missing-backend test).
- Across complementary runs: all 12 distinct test cases passed; math-enabled CLI self-test passed.
- Linux fonts may be substituted in rendered previews; no Windows desktop, actual school template, GB/T 7714 or Agent/Harness acceptance yet.

Exact locally tested source blobs:
- `src/paperfit/released_math.py`: `146108fdf11762c2682b787e1db23ba2f798355f`
- `src/paperfit/cli.py`: `eeb28acbb6aff9a2f03e2ab37a96c738b82cea61`
- `tests/test_core.py`: `13376b4379f1492ae994fc14a8444a26210546e4`

The new commit is marked [skip ci] under the existing billing block. Draft PR remains private and unmerged; automated hosted CI and platform acceptance remain separate gates.
