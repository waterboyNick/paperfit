# dev7 front-structure scoped regression

Parent e6b2bc9e1846ecb41047e5252b1e2e52fb76d03d. Local Linux, Python 3.13.5, python-docx 1.2.0, lxml 6.1.1, Pillow 12.3.0, Matplotlib 3.10.8. The runtime uses the previously hash-verified official MathType 1.1.0 wheel when math is enabled. No upstream engine change. Test source modules used were restored from the earlier verified dev6 baseline and modified locally; the full historic repository and all 51 dev5 tests were not reconstructed/executed.

## Executed tests

- Existing tests/test_thesis_layout.py: math 8 passed; no-math 7 passed, 1 conditional native skip.
- New tests/test_front_structures.py: math 5 passed; no-math 4 passed, 1 conditional native skip. Combined targeted results: math 13/13; no-math 11 passed, 2 skips. No failures in these executed suites. The 51 historical cases plus 13 scoped cases are 64 registered cases, not a 64/64 dev7 pass claim.
- The five new cases cover extraction and reuse of a synthetic two-column fixed-width field table plus TOC SDT, new values/labels including colons and changed row count, column styles and observed TOC 1/2 font sizes, explicit source-bound table approval and altered geometry rejection, merged cell and unknown control rejection, field mismatch/oversize prevention, and original native OLE equality and cross-reference audit across generic and learned builds.

## Rendered synthetic sample

A reference with a two-column field table and a native TOC wrapped in a simple content control was constructed from a synthetic thesis. The reference field columns are 1944 and 4824 twips, left and right text 13 and 15 pt; observed TOC 1/2 are 10 and 9 pt. A different manuscript uses three new cover rows, independent front matter, new heading cache and one actual native equation. All five resulting pages were rendered and inspected in LibreOffice. Cover table, two abstracts, TOC cache, header, body numbering and formula visible; no invented page numbers. Report: cover_table APPLIED, body_xml_preserved true, 20 unchanged package parts for final layout stage, cross-reference gate PASS. Original native equation preserved and official validator exercised by the CLI. TOC remains UPDATE_REQUIRED. Both reference and output are synthetic local artifacts, not committed.

## Tested source identities

- src/paperfit/front_structures.py b8a6f8278b8fe7058dea719a76c05562c76d1a67
- src/paperfit/thesis_layout.py 8851b1bd6c356257947d1ea68b09f8dd77d10e70
- src/paperfit/cli.py 9ce130b8315abb4990cc0806a6eb7572df2973ed
- tests/test_front_structures.py 7c5fba82b8c02ff035ff8e66b7cc6d97add01511

## Boundaries

Three sections and approved simple field table only; no logos, merged cells, inherited table styles/row heights/cell margins, complex school layout or arbitrary SDT reproduction. TOC extraction is limited to supported observed styles, not source cache or all field options. Real university templates, desktop Word/MathType editing and refresh, actual Windows/Harness install and full clean regression remain open. Version metadata, docs and installed Skill instructions are not independent clean installation evidence. Private draft, [skip ci] under known billing block; no release or publication.
