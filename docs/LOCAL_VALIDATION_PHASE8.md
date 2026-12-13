# dev8: scoped template diagnosis and manual-style learning verification

Parent: 4cd252641cd375d58f1f2708c23da738fb3a9f7f. Local Linux Python 3.13.5, python-docx 1.2.0, lxml 6.1.1, Pillow 12.3.0, Matplotlib 3.10.8, Pandoc and TeX available. Math tests use the earlier installed official academic-mathtype-engine 1.1.0 with wheel SHA-256 223edbeddc8090a2eea7606a9c6fa96943e851b1354bbdc973f48c4c388bbe0e. No upstream change.

## Actual tests

The recovered dev7 working directory contains 8 earlier core tests, 8 thesis-layout tests, 5 front-structure tests and 8 new diagnosis tests. Final local runs of python -m unittest discover -s tests -v:
- With MathType: 29 passed, no failures or skips (18.576 s).
- Without MathType: 25 passed, 4 intentional optional-native skips (10.096 s).
The local source matches the previous remote runtime modules where inspected; the test_core.py snapshot is older than the complete current remote version. The full historical 64 cases plus the 8 new cases have not been rerun in one complete checkout; no 72/72 claim.

New test cases: read-only full template dry-run including table approval protection and no source-text sentinel in diagnosis; actual unsupported page start detected before saving; direct-format short body/title mapping with new content and 16 pt bold centered heading, 12 pt 1.5-line body; stale, duplicate, conflicting, mixed and out-of-range sample rejection; complex field rejection; four-section/multicolumn fallback; actual CLI commands across processes with Chinese and space paths, persistent default and new DOCX generation; legacy DOC rejection. All new tests pass in both environments. No new visual sample is claimed; tests inspect actual generated Word structure and existing native equation/cross-reference regressions. Full desktop and Harness acceptance not run.

Tested source Git blobs:
- src/paperfit/template_diagnosis.py 08cc3e02a534eed4ed932153bd3f454ffd77215b
- src/paperfit/thesis_layout.py f9479acc053d32d8f166354783d760a09ebcdb3d
- src/paperfit/cli.py b34e53d10fb4ffe1559618f10e467e5cf8c0d6f9
- tests/test_template_diagnosis.py f13809ad8f6d855fc81d42f2e119d4fc153dd015

## University-source research and actual acquisition blockers (2026-12-13)

Official university pages selected for future authorized reference-file tests:
- Jiangsu University 2026: https://jwc.ujs.edu.cn/info/1241/29371.htm — separate science/engineering and humanities/law/business/art Word templates listed. Attachment downloads both required CAPTCHA in the web reader.
- Henan Agricultural University economics and management: https://jgxy.henau.edu.cn/info/1021/3613.htm — DOCX listed in public search result; direct web page could not be opened by the available reader.
- Zhengzhou University journalism: https://www5.zzu.edu.cn/xinwen/info/1080/7805.htm — public formatting rules and Word template; attachment requires CAPTCHA. Written rules demonstrate needs beyond current engine, including per-page footnotes and up to four heading levels. No claim of support or replica.
- University of Chinese Academy of Sciences 2024: https://cre.ucas.edu.cn/index.php/zh-CN/bkyd/bkxwgg/11344-2024-02-23-02-55-01 — public Word attachment listed; reader could not fetch the file, local download encountered DNS/network access failure.

None of these university DOCX bytes were obtained or analyzed. Public access does not imply permission to redistribute; do not commit logos/templates or use school names to advertise certification. Future actual file-based assessment requires authorized originals. The compatibility changes were tested on synthetic fixtures and the existing synthetic dev7 reference, not real university DOCX. No CAPTCHA bypass, cloud upload, or hosted CI. Installer instruction text updated; installer code path not independently rerun in this round. Keep draft private, [skip ci].
