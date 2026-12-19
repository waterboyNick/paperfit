# Windows Harness compatibility — findings and release gates

Date: 2026-12-13. Status: P0 open; development handoff, not a fix or a new release. Basis: maintainer-supplied MathType Harness compatibility handoff (upstream academic-mathtype-engine 1.1.0, Windows DeepSeek Harness). This is a redacted technical record for PaperFit; no private log, screenshot, original Word, machine path or user identifier is copied. The raw supporting artifacts were referenced by the handoff, not independently replayed in this change.

## Reported observations and evidence limits

- Windows workspace-write with Low Mandatory Level; embedded Python 3.12.14, python-docx 1.2.0, lxml 6.1.3, Pillow 12.3.0; Matplotlib initially missing. MiKTeX 24.1 executable discoverable but failed to execute. Word 16.0 and MathType 7.0 registration reported; exact Harness version not recorded.
- The delivered upstream sample contained four independent Equation.DSMT4 objects and four PNG previews, zero OMML. ZIP/structure and MTEF checks passed. Expression record lengths were 107, 67, 61, 156 bytes, byte-equal to recompilation from the logged 1.1.0 source. User activated the third matrix in MathType, edited and updated it in Word; the initial preview had upright/oversized variables, unbalanced parentheses and wide spacing, and the refreshed appearance was normal apart from the user's test edit. No full per-formula desktop save-close-reopen record for all four.
- The upstream preview function selected TeX by executable discovery; real MiKTeX execution failed, including denied log access and exit -1073740791. MathText rendered the quadratic, integral and sum, but failed on the matrix. The final preview implementation was not captured, so do not assert which renderer drew the matrix. Native validate_docx() is structural; it does not establish math-to-image equivalence or visual quality.
- pip absent in an interpreter, denied wheel unpack metadata, WinError 5 and denied output in tempfile-created subdirectories were reported. Workspace files could be written while protected temp-directory ACLs differed; redirecting TMP/TEMP alone did not solve installation. Official escalation prompts were available. Wheel unpacking and temporary code changes were diagnostic workarounds, not an approved installation strategy.
- The four final VML shapes referenced type="#_x0000_t75", without a corresponding document.xml shapetype definition, and no longer had the original coordsize/path. No evidence attributes the preview defect or a native editing fault to this difference. PaperFit has its own earlier VML preview normalization; audit it separately and do not equate it with the unconfirmed Harness transformation.
- 94 visible tool calls (61 PowerShell) in 5542 logged lines; final generation not fully logged. TEST PREVIEW diagnostic placeholders, >120 s Word COM block, attempted ACL changes and forced termination of all WINWORD processes were recorded. These are unacceptable defaults for a novice-user Skill.

## Fixed synthetic reproduction corpus

Use the exact formulas below. Keep frozen native payload regression independent of rendering changes.

~~~latex
x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}
\int_a^b f(x)\,\mathrm{d}x
\begin{pmatrix}a&b\\c&d\end{pmatrix}
\sum_{i=1}^{n}{i^2}=\frac{n(n+1)(2n+1)}{6}
~~~

Also test equivalent explicit matrix fences, cases, norms, nested subscripts/superscripts, upright operators and inline vs display layout. Do not infer expression support from a single simple self-test.

## Workstream A — upstream MathType (P0)

Keep the existing MTEF/CFB native encoder frozen unless independent evidence requires a fix. Evaluate mature preview backends for matrix/cases coverage, math font correctness, consistent baselines and scaling, cross-platform deployability, dependency footprint, licensing and safety. No backend is selected by this handoff. Do not make a custom ad hoc matrix painter the default. Replace executable-presence selection with actual bounded render probes in the authorized workspace (at least a fraction and a matrix); expose explicit backend/capability/error information and record actual backend and fallback reason per formula. Fallback only to a tested backend supporting the exact expression; otherwise fail with equation ID and reason. Standardize math italic vs upright semantics, delimiter sizing, row/column spacing, physical object sizes and inline alignment. Preserve original native records and object/PNG bindings. Compare initial previews with actual desktop refresh results; check VML/OPC compatibility separately.

## Workstream B — environment and installation (P0)

The future doctor must test actual interpreter/installer, required dependency versions, writable work/cache/staging/output directories, temp creation/write/read/cleanup, same-filesystem atomic publish and bounded subprocess execution. A PATH hit is informational only. Study configurable directories and normal cached or offline installation from verified artifacts; no hidden system changes, arbitrary source reconstruction or global monkey patches. Keep optional math dependencies lazy: pure text workflows do not require TeX or MathType. Use stable package versions and provenance. If authorized workspace access or required rendering cannot be obtained, stop and report a classified blocker. Distinguish plain Windows from restricted Harness; neither Linux testing nor a successful wheel import is a substitute.

## Workstream C — PaperFit/Skill integration (P0)

PaperFit remains pinned to the official 1.1.0 baseline until an improved release has been approved and tested. Current doctor/self-test are not sufficient proofs of full backend availability or visual consistency. Integrate a stable upstream capability API after it exists. Require separate statuses for environment, expression/native payload, document/relationships, preview quality, and desktop editing. Suggested values PASS/FAIL/NOT_RUN/BLOCKED; actual report API to be designed. No unsupported success when a visual or desktop gate is unobserved.

Agent limits: one evidence-based retry per root cause after a relevant condition changes; use the host's documented approval prompt when required. Denied approval or repeated failure => BLOCKED. No ACL edits, sandbox bypass, TeX security downgrades, global monkey patches, system-wide process kills or Word COM as a normal generation dependency. Diagnostic placeholders must never be delivered. Do not upload or expose user documents and paths. Maintain original-file protection. Provide concise Chinese status and actionable next step for novice users.

## Minimum acceptance matrix

| Environment / scenario | Required outcome |
|---|---|
| Windows with working TeX | All four actual previews plus frozen regression; per-formula native records unchanged |
| TeX on PATH but fails execution | Detect in real probe; bounded execution; verified compatible backend or explicit block |
| No TeX, only MathText | Accurate capability report; simple expressions may pass; matrix/cases blocked if unsupported |
| Restricted Windows Harness workspace-write | Installer, authorized work/staging/cache dirs, publish/cleanup succeed or classified block; safe behavior when approval denied; no workaround that weakens protection |
| Linux and macOS supported configurations | Native + rendering regression with capability distinctions; no silent downgrade |
| Real Word + MathType | Each of four formulas initially renders correctly; double-click, edit, save, close, reopen; compare initial/updated appearance and record exact versions |
| PaperFit integration | Both collection and full manuscript; template switch/reformat preserves native records; inline alignment, page/preview quality and VML relationship integrity |

Each formal acceptance report must include actual probe results, test inputs, backend identity, formula structure results, rendered previews, failure/recovery path, and explicit desktop status. Include user-facing installation friction (number of commands, retries, approvals and dependency setup), but do not manufacture passing metrics. Windows Harness support and public formula promotion are blocked pending this evidence. Text-only layout can progress independently.

## Decisions and present limitations

The changes in this handoff commit are documentation/Skill policy only. No runtime bug is fixed, no new backend selected, no release or public repository modified. Prior 23-case Linux baseline remains valid for its scope. The upstream raw final-render path and complete real desktop acceptance are unverified. Do not commit private evidence; collect redacted reproductions and user-approved test artifacts separately.

## dev3 follow-up — PaperFit runtime implemented, upstream issue remains open

PaperFit now exposes real workspace/output/template-directory probes, scoped work and math cache directories, version/import checks and bounded installer command probe. The actual generation path calls the pinned upstream writer in a normal local subprocess, checks upstream tempfile creation/write/cleanup, validates native structure and recompiled OLE bytes, checks nonblank PNG and records per-formula backend, hashes and geometry. A blocked child cannot publish its staged Word. The source-level Windows mkdir choice inherits the approved parent permissions; Python 3.12.4 changed the special 0o700 semantics (see official [Python documentation](https://docs.python.org/3.12/whatsnew/3.12.html#os)). No ACL changes, bypass, global patches or system process termination. The pinned upstream package is unchanged and still selects its backend by PATH discovery; the active probe detects failures rather than claiming to fix them. Linux simulations of failing TeX, actual MathText matrix rejection, missing package, denied tempfile and worker timeout passed the specified fail-closed checks. Simulated permission errors do not certify the real Windows Harness. See [runtime guide](RUNTIME.md) and [local results](LOCAL_VALIDATION_PHASE3.md). The P0 upstream preview backend and clean Windows install/desktop gates remain open.

## Hybrid assembly when the template contains no written rules

A standalone extraction still needs at least one supported written rule. When
there are none, run the hybrid assembly pass without --previous. This pass
can return an empty rows array only with valid, distinct paragraph locations
for front matter and a body or heading sample. A cover-only template may instead
locate four distinct title, author, advisor and declaration paragraphs. In that
case review the default body formatting separately. PaperFit records
NO_WRITTEN_RULES_REVIEW_REQUIRED. Inspect the learned styles and fallback
roles before use. An empty audit has no measured accuracy.

In semantic assembly the reader unwraps top-level content controls containing
paragraph section breaks in memory and verifies paragraph order. A section
may describe its single column explicitly. Multiple columns remain unsupported
as the representative body layout. A reconstructed landscape cover can borrow
portrait dimensions from the declaration section or, if shared, the body.
Check geometry_substitutions before accepting this approximation. This mode
does not reproduce cover artwork or verify desktop pagination.

## Rich reconstruction

Use an installed checkout of this branch and a bilingual DOCX in the supported
draft order. Supply template evidence to the configured provider only with
permission. The following optional command calls the local dsh CLI, then
reconstructs the manuscript locally. The review and audit are separate JSON
files alongside the output. Omit --preview without LibreOffice and pdftotext.

    python scripts/harness_rich.py reference.docx draft.docx --out new.docx --preview

To inspect candidate graphics before a local build or use an existing review,
run these commands. Only pass --approved-image for a verified local digest.
The engine accepts repeated approvals and defaults to zero graphic imports.

    paperfit auto-inspect reference.docx --rules review.json --graphics-dir thumbnails
    paperfit auto-fit reference.docx draft.docx --rich --rules review.json --fields fields.json --out new.docx --preview

The optional fields file maps cover keys to strings. Check cover.unfilled,
missing_anchors, omitted_blocks, pending_graphics, geometry_substitutions,
body_sample_missing, stories and written_audit. Any default_page is a fallback.
The output is always a candidate for review. Standalone PNG and JPEG pictures,
sequential Chinese figure captions, plain footnotes, standalone native math,
simple tables and plain appendix and acknowledgment paragraphs after references
are supported. Use preservation mode for complex pre-existing fields, OLE or
merged manuscript tables. Do not use the reconstructed copy as an archive.

The reader follows inherited first, even and default stories. It reconstructs
a single paragraph per active variant using a local title, a PAGE field or a
blank. It never imports arbitrary header text, header drawings or field code.
It substitutes typed cover values and redraws approved raster artwork locally.
Floating text boxes become paragraphs. Layout, exact chapter-dependent headers,
unrecognized form labels and desktop pagination still need review.
