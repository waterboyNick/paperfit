# Local acceptance — dev5 thesis assembly and national numeric CSL styles

Baseline PaperFit `f6d8a761a903c98993aab3736983312b6a8ec307`. Synthetic examples only. No upstream MathType modifications, no hosted CI.

## Features and scope

- New `thesis` assembly runs after existing body build and optional learned body style. The title is deliberately relocated to the generic cover; remaining original body XML, existing non-story relationship targets and unrelated package bytes are checked. Separate cover/front matter/body sections, no cover page number, I-start Roman and 1-start decimal PAGE fields, optional two abstracts/keywords, native TOC, optional header and acknowledgements.
- Use exact unmodified community CSL GB/T 7714-2015 and 2025 numeric files from fixed upstream commit `3e7cf0b65bafe78080e78beba9050a7b7acf7d6e`, with hashes and independent CC BY-SA 3.0 notices. SAMR confirms 2025 took effect 2026-07-01. Explicit style choice, local Pandoc 3.1.11.1, original citation order, range and discrete clusters, actual superscript properties and bibliography labels checked. Only the supported numeric style route; no full national-standard or institutional conformity certification.

## Test evidence

51 distinct tests (43 earlier plus 8 new): without optional MathType 43 pass / 8 intentional skips; with verified official 1.1.0 49 pass / 2 intentional skips. New cases include the three sections, native TOC, optional front matter, invalid config, duplicate abstract rejection, learned body style, original native payload preservation, both real CSL files and exclusive style selection. Text suite and all new math-enabled tests repeated after final relationship invariant and TOC tab-stop refinements. Local Linux only. Installed dev5 wheel built offline with no dependency installation; contained thesis code, both unchanged CSL assets and notice. Installed CLI generated 2015-style thesis with verified superscript and update-required TOC.

Seven-page final synthetic 2025-style Word rendered with LibreOffice; inspected cover, Chinese/English abstracts, TOC, two body pages with native table REF and superscript citations, references, acknowledgements. Actual rendered footer labels absent / I / II / III / 1 / 2 / 3. In isolated read-only LibreOffice instance, document index update recognized one native TOC and calculated the six actual heading page labels: 1, 1, 1, 2, 2, 3. The refreshed layout was exported only for independent verification; original delivered DOCX retains native field with heading cache, `UPDATE_REQUIRED`, and no guessed page numbers. This is not Word desktop field-refresh acceptance. Actual school-specific front matter styles, whole-document template learning, existing multisection reformat, desktop MathType, Windows/Harness and automatic upgrades remain open. Linux font substitutions apply. Public release/license audit remains mandatory.

Final complete math-enabled suite rerun after all code refinements: 49 passed, 2 intentional skips, exit 0 (29.496 s).
