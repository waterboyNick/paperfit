# Complete dev8 offline regression and installed-package private trial

Baseline commit: 1c72d494389e26c075f366cac6e1058efa8cacc6; version 0.1.0.dev8. This is verification of the existing runtime, not a new runtime release.

## Exact source and complete test matrix

Reconstructed the local snapshot from an earlier partial checkout and restored missing files from the fixed GitHub tree. The manifest in validation/dev8-baseline.json records Git blob IDs for all 35 src/tests entries, the installer, pyproject.toml and the four installed documentation files (41 total). All 41 match. The full historical repository is not claimed to be a byte-exact local checkout outside that scope. During baseline execution docs/INPUT.md had a punctuation-only transcription difference in its identifier description; corrected to the exact Git blob before the installed-package trial. Runtime code, tests, CSL assets and installer were exact.

Linux Python 3.13.5, python-docx 1.2.0, lxml 6.1.1, Pillow 12.3.0, Matplotlib 3.10.8, Pandoc 3.1.11.1, working TeX/dvipng. Official academic-mathtype-engine 1.1.0 wheel SHA-256 223edbeddc8090a2eea7606a9c6fa96943e851b1354bbdc973f48c4c388bbe0e; math run uses the earlier isolated verified wheel installation.

- Text-only: 72 discovered, 62 passed, 10 conditional skips, 0 failures; 18.530 s.
- Math-enabled: 72 discovered, 70 passed, 2 conditional skips (missing-dependency tests), 0 failures; 46.360 s.
- All 72 distinct cases passed in at least one of the two complementary environments. Case results in the manifest are from actual test logs. The first combined run timed out during math execution; the complete separate rerun succeeded. The full math and non-math results above are the completed runs.

Reproduction: use verified dependencies, Pandoc and TeX as required, and two isolated environments (one without MathType and one with the pinned official backend). Run python scripts/check_snapshot.py --manifest validation/dev8-baseline.json from the fixed baseline tree with the checker/manifest added, then python -m unittest discover -s tests -v with the baseline package installed or src on PYTHONPATH. The checker validates listed file identity only. It correctly blocks the previous partial snapshot (26/41 matches), and six synthetic controls checked exact, changed, missing, symlink, extra test file and unsafe traversal cases. These controls are not included in the 72 test count.

## Installed-package workflow

Built a local PaperFit dev8 wheel, 91,456 bytes, SHA-256 cba645548b4faf3650f90e86634a9217043fda04bc1d3645a85f3e37e836b21a. Wheel build used existing build dependencies, --no-index --no-deps --no-build-isolation. A direct source install in a test venv first failed because the build backend was not inherited from the available dependency environment. Installed the built wheel in two independent virtual environments using pip --no-index --no-deps, with an explicit test-only .pth fixture providing existing dependencies. The fixture is not an end-user installation method. Installed the verified MathType wheel only in the math environment. Confirmed imported PaperFit comes from installed venv, not source checkout.

Actual scripts/install.py adoption with matching existing isolated interpreters, separate Chinese/space-containing workspaces and approved skill directories, passed real doctor and self-test and returned REGISTERED for text and math. From a different current directory, invoked the generated launcher in independent processes. Text workflow: synthetic two-column/TOC reference diagnosis, checked role/table mapping, named thesis template learning, default selection, new manuscripts with both GB/T 7714-2015 and 2025 metadata-backed citeproc. Both passed; table APPLIED, citation groups [1–3] and [1,3], no OLE, ZIP CRC valid, new author content retained and reference author/advisor text absent. TOC state UPDATE_REQUIRED. Repeated registration returned REUSED and preserved template and receipt SHA-256 values. Math workflow: actual four-formula installer self-test, then three-formula collection via launcher; official validation and audit passed with three Equation.DSMT4 objects and zero OMML.

No new visual renders or actual desktop editing this round. No clean dependency acquisition, Windows/Harness discovery or real new-conversation acceptance. No upgrade test. These are installed-package trials with pre-existing dependency fixtures, not certification that a clean computer can install successfully.

## Current tree privacy and licensing review

Inspected all 67 baseline tracked blobs: regular text files (code, documents, configuration, tests, synthetic examples, two CSL assets), no tracked Word/PDF/font/embedded binary or symlink. Limited content-pattern scan for private research project identifiers, common API token/key markers, local private paths and email addresses found no listed private research/credential/path patterns; only the original public contributor emails in the two upstream CSL styles. This is not exhaustive secret detection or an all-history audit. No private user document or test output uploaded.

The two CSL files retain their existing CC BY-SA 3.0 notices and fixed upstream provenance. The official MathType package remains a separate pinned dependency. PaperFit has no approved project-wide license yet; migrated source ownership, third-party dependency and code/asset licensing, historical content and author metadata need separate approval and review. Do not make the private development branch public based on these checks alone.

## Remaining release gates

Actual authorized university DOCX templates; clean Windows environment dependency acquisition (including optional Pandoc and formula renderer); DeepSeek Harness registration/discovery and new-chat invocation; real Word display, TOC refresh, MathType editing/save/reopen; controlled upgrade retaining user templates; complete historical/redistribution audit and owner permission. The formula runtime remains official 1.1.0 with known restricted-sandbox and renderer limitations. No new upstream changes or dependency workaround. Preserve private Draft PR, skip hosted CI due to confirmed billing restriction.
