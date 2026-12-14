# Complete dev10 regression and actual installed-engine maintenance verification

Fixed runtime baseline: cfaa063efdb4f670a088977db27889eb1d2eac4d (0.1.0.dev10).
Maintainer supplied its complete source archive. Safe local extraction and Git write-tree reproduced the exact remote tree 57eb3075571ac381965c85a745b001b20e288493, 78 tracked files. The 45 relevant runtime/test/installation files and all 97 case results are frozen in validation/dev10-baseline.json. The snapshot checker reports 45/45 matching, no missing or extra test files.

## Full complementary regression

Actual Linux Python 3.13.5 with python-docx 1.2.0, lxml 6.1.1, Pillow 12.3.0, Matplotlib 3.10.8, working Pandoc, latex and dvipng. Optional official academic-mathtype-engine 1.1.0 wheel SHA-256 223edbeddc8090a2eea7606a9c6fa96943e851b1354bbdc973f48c4c388bbe0e verified and installed offline into a dedicated target. Text run used no optional math backend. Ran python -m unittest discover -s tests -v against the exact current source tree.

| Environment | Discovered | Passed | Conditional skips | Failures | Elapsed |
|---|---:|---:|---:|---:|---:|
| Text only | 97 | 87 | 10 | 0 | 23.004 s |
| Official MathType | 97 | 95 | 2 | 0 | 49.937 s |

The same 97 case identities occur in both logs; each passes in at least one environment. All 72 historical dev8 case outcomes match the new runs, and all 25 additional dev9/dev10 cases pass in both environments. Conditional skips are expected for optional-native or missing-dependency tests. This is a full 97-case complementary regression, not 97 passes in either single run. No source modification was required to obtain these results.

## Actual installed-engine lifecycle, dev8 to dev10 and rollback

Recovered the dev8 runtime/test/installer snapshot from the exact current archive, prior supplied session export, and fixed GitHub source differences. All 41 entries in validation/dev8-baseline.json matched their original hashes. The old installer and current install/maintenance code were unchanged. Unlike the earlier synthetic-package test, this trial installed and exercised both actual PaperFit source packages.

Clean dependency acquisition was attempted with bounded pip download; this local environment could not resolve even the required python-docx wheel from its configured index or explicit PyPI. Therefore the lifecycle test uses a clearly separated **test-only dependency fixture**: during the pip_install subprocess phase, expose the existing Linux dependency site-packages via a .pth in each new isolated venv and use --no-build-isolation with actual pip --no-index. The optional verified official MathType wheel is installed offline only for the math trial. The two actual PaperFit distributions are installed into their own venvs, verified by package version, import location and interpreter identity. Neither engine nor maintenance implementation was substituted; normal venv creation, preflight, receipt registration, runtime checks, template-copy validation, directory switch, recovery record and rollback execute real code. This fixture does not certify clean production wheelhouse acquisition, isolated dependency resolution, or a Windows installation. It is not an end-user workaround.

Two independent workspaces with Chinese/space paths:
- Text-only: actual dev8 created registration, locally learned representative sections from both maintainer-provided real university DOCX references, set one as default, and built a real report. Actual dev10 maintenance upgraded to a separate venv and validated both existing profiles. An independent launcher from a different cwd generated a new report and passed cross-reference audit. Learned one additional backwards-compatible template with dev10; rollback restored the original dev8 skill tree and retained all three templates plus the original default setting.
- Math-enabled: actual dev8 created registration and a synthetic report template. Both old and new runtimes executed real doctor and four-native-formula self-test during maintenance; new runtime generated an additional three-equation native MathType collection using the official backend, then audit counted three MathType ProgIDs. A new compatible template was saved, rollback returned to dev8 and retained both templates.

Both trials: REGISTERED -> UPGRADED -> ROLLED_BACK, lock cleanup PASS, old/new actual venvs retained, original template/default bytes unchanged, extra template preserved, restored old skill tree byte-identical, one active registered skill directory. Actual reports before upgrade, after upgrade and after rollback had identical paragraph/table text and successful generation; no byte-equality or visual-equivalence claim for the generated reports. Both new builds passed cross-reference audit. Old/current source files, user templates, reference assets, machine paths and receipts remain local; no private materials added to Git.

## Acceptance boundary

The prior full-regression and actual-engine upgrade gates are now satisfied on Linux with the disclosed dependency fixture. Clean dependency acquisition/install, actual Windows/Harness upgrade and rollback, real new-chat Skill discovery and final desktop Word/MathType appearance are still separate gates. No auto-upgrade, old runtime pruning, permission change, upstream MathType change, hosted CI, merge, release or visibility change. Use the fixed dev10 source already supplied by the maintainer for the next approved private Windows trial. Existing working dev8 must not be modified without explicit authorization. Use the previous successful compatible Python and approved complete wheelhouse where available; perform actual preflight first and follow MAINTENANCE.md. Stop if a blocked status occurs; preserve the original error and all recovery evidence.
