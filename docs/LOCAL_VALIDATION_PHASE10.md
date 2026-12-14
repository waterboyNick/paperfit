# dev10 scoped installer and maintenance verification

Parent 835577fe525e69f60fece5bf523adfd49c34f9ba. The earlier uploaded dev8 Windows session export contains the numbered installer source; recovered it locally, matched exact Git blob c0ba0025283ba40f6e5b8db571924184ab19eb93, applied the dev9 installed-Skill guidance change and matched exact dev9 blob 42875ca3a3e13fd7302e20f4ff8e5429032ecf49. Original six installer tests matched blob 933df0e5f68fe80948efdc7c3cdff059d55364dd. No private log, profile, host path or template was committed.

## Executed tests

Linux Python 3.13.5. Restored the actual installer and created new maintenance module and tests. Ran python -m unittest discover -s tests -v in a scoped fixture checkout (only the two installer/maintenance suites; local synthetic docs and project metadata for the test harness). Final run: 23 passed, 0 failures, 0 skips (6 existing installer tests and 17 new tests). The new cases include real tempfile write/cleanup, injected permission failure before venv, bounded download vs offline command construction, preservation of primary failure after cleanup failure, redacted category hints, successful side-by-side upgrade and rollback preserving an additional new template, failed candidate installation, mismatched template list, modified candidate copy, failed switch with compensation, double failure and later recovery, tampered/unmanaged skill, idle confirmation/maintenance lock, blocked incompatible rollback, invalid transaction and redirected data directory. Failure cases are controlled local injections, not real Windows ACL tests. The previous 72-case dev8 and 8-case dev9 suite results are historical; the full current 97-case suite (72 + 8 + 17) has not been run. No claim of 97/97.

## Actual venv/pip lifecycle with synthetic packages

Separately ran the unchanged exact dev8 bootstrap and the new dev10 maintenance scripts in a fresh Chinese/space-containing local workspace. Used two deliberately minimal synthetic packages named paperfit with dev8/dev10 metadata, fixture docs and a local setuptools wheel (78.1.1) to exercise real venv creation, build and pip --no-index installs, interpreter identity, launcher registration and separate-process calls. Fixture commands implement synthetic doctor/self-test, actual JSON template listing and default selection, and a minimal ZIP with a word/document.xml marker; this is not an actual generated PaperFit Word document or real engine acceptance. Added a synthetic saved template and default setting. Actual commands returned REGISTERED, UPGRADED with lock_cleanup PASS, and ROLLED_BACK with lock_cleanup PASS. Verified independent launcher calls after switching and rollback; original template bytes and default preserved; exactly one discovered skill directory, both actual venvs retained. Ran again after final code changes and passed. Explicit offline wheelhouse path exercised; online download command order only covered by tests. No real dependency acquisition, no actual Windows/Harness upgrade, no MathType or full formatting-engine run in this round.

## Tested source Git blobs

- scripts/install.py 826501a8dbb39581744dc849812a90da5e75ba5a
- scripts/maintenance.py 749de745146ea5c9163987dad459a8f89c9bf7a1
- tests/test_maintenance.py eca5a464e8c0cec832f83734734e63ee96491108
- tests/test_install.py unchanged, as above.

## Remaining gates

The local source archive available in this session is an older snapshot; the complete current runtime/test tree is not locally restored. Obtain the latest full private source ZIP (including this commit), verify it against GitHub, and rerun the full complementary matrix with official MathType. Test actual clean production wheelhouse acquisition/installation and actual Windows upgrade with the existing dev8 project-scoped registration, including real user-template reuse, new-session skill discovery, Word and optional MathType. Keep user installation unchanged pending explicit approval. Two renames plus compensation are not a concurrent/power-loss-atomic transaction; maintenance requires other tasks to be stopped. A failed compensation requires explicit recovery and keeps all backups. No automatic upgrade, runtime pruning, ACL modification, sandbox bypass, published release or hosted CI. No upstream MathType change.
