# Validation protocol

The private development branch has only synthetic regression fixtures. No school or user document is checked in. Run:

```sh
python -m pip install .
python -m unittest discover -s tests -v
paperfit self-test
python -m pip install ".[math]"
paperfit self-test --math
```

Pandoc is required for the CSL test; without it the test is skipped. MathType tests are skipped when the optional distribution is absent; the math CI job explicitly checks its release version and runs a math-enabled self-test. The synthetic CSL fixture is an original testing style, not an official academic reference format. CI runs text/layout tests on Ubuntu and Windows and native payload structure tests on Ubuntu. These are not desktop Word editing tests.

Tests cover script-specific fonts, size, line spacing, table/REF numbering, reference-format extraction, two local named templates and persistent defaults, template switching, source-only text exclusion, input/output integrity, unsupported multisection templates, missing references, manual citation ordering, synthetic citeproc and MathType payload preservation. CI results must be read from the actual run; a workflow definition is not a passing result.

Before public release, test Word and MathType editing/save/reopen on named real desktop versions; render and inspect all pages, check actual font substitution and pagination; test school-specific template roles and user-approved CSL; execute the copy-paste installation workflow and template reuse across new conversations on a real supported Agent. Record failures and limitations.
