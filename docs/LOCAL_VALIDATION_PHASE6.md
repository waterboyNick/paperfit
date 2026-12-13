# dev6 scoped validation — reviewed three-section layouts

Base commit 99da30a88c360879c60fc6c9a994295b82e75bbf. Local Linux Python 3.13.5, python-docx 1.2.0, lxml 6.1.1; the previously supplied MathType 1.1.0 wheel SHA-256 matched the official release 223edbeddc8090a2eea7606a9c6fa96943e851b1354bbdc973f48c4c388bbe0e and was installed offline in an isolated target. Existing source archive was reconstructed for the required dev5 modules using GitHub content/deltas; Git blob hashes matched dev5 for CLI before the patch, word_engine, bibliography, crossref_gate, runtime, _math_worker, released_math, style_extraction, templates and thesis. New code/tests were actually executed against those modules; the complete 51-case dev5 suite and full clean installation were not rerun because the working archive predates the full current repository. Other unchanged modules were reused from that archive.

## New tests (tests/test_thesis_layout.py)

- MathType environment: 7 passed, 0 skipped; no-MathType environment: 6 passed, 1 intentional optional native test skip. All 7 distinct new cases pass.
- Named profiles switch and default reuse, independent cover title sizes and margins, separate abstract font sizes, Roman page numbering and original reference content sentinel exclusion.
- Stale/unconfirmed review, duplicate/cross-section mapping and existing template rejection.
- Unmapped role explicitly uses a generic format; unsupported multi-column layout and non-one page start rejected.
- Final front-matter application preserves body XML and all non-modified package parts; original file and existing output protection; out-of-range geometry rejected.
- Real native equation and SEQ/REF end-to-end through two builds, verified one embedded payload byte-identical and final official validator + crossref audit passed.

## Actual sample

Used the previously delivered synthetic seven-page dev5 thesis as reference, modified only synthetic typography, geometry and sentinel content, learned a new layout, and generated a different synthetic five-page manuscript containing one actual native MathType equation. Cover left margin 1.4 in, front left/right 1.1 in, body approximately 0.98 in, title 18 pt, Chinese abstract 14 pt, English abstract 11 pt, body header 9 pt, front lowercase Roman i/ii/iii, body page 1. Native validate_docx(...,1) and final crossref gate passed. Report recorded 20 preserved package parts during final front-matter application, 15 learned role categories and no generic roles in the sample. Five rendered LibreOffice pages were inspected; formula and numbering visible, user-provided new header only. TOC cache still UPDATE_REQUIRED; no invented pages and no desktop Word or Harness claim. Actual sample and reference remain outside Git.

## Scope

Three-section generated thesis only, trusted portrait single-column references, simple native PAGE footers and paragraph-based front matter. Reference role mapping requires actual review. School-specific logos, complex cover tables, content-control TOC, mixed front layouts and arbitrary existing thesis conversion remain unsupported. No renderer/MathType upstream change, no CI execution (billing blocked), no license or visibility change. Code and test blobs to match local: thesis_layout.py a22bc36459236ee3bf37db7c5269c6df506fffea; cli.py d2e0634a40e9084e6139466a8e2cfc16e13d5b6f; test_thesis_layout.py d20d6db152d584f1893c6d7051685077574868f0. Changes to version metadata and installation guidance are not a separate clean installer acceptance.
