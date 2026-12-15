# dev14 local validation, 2026-12-15

Development candidate; no release/merge or Windows installation is implied.

- Regression suite: all 125 distinct test IDs passed across two independent
  environments (text-only 113 passed, 12 optional skips; math-enabled 123
  passed, 2 missing-backend tests skipped). No failures. Math-enabled Linux run
  used the controlled optional MathType engine and working TeX from the prior
  validated environment, not desktop Word/MathType. Eight new synthetic cases
  cover reviewed image/block/field mapping, missing inputs, duplicate drawing
  IDs against preserved body graphics, direct exact-line clipping detection,
  tampered geometry, safe Word input and explicit host/consent gates, and
  **simulated** worker publication/content-change rejection.
- Independent audit of previously supplied dev13 output reproduced exact
  line height 20 pt vs 28 pt cover-label font: new audit BLOCKED with
  FIXED_LINE_BELOW_FONT instead of structural PASS.
- Two authentic, privately supplied school references: user-authorized
  confirmed institutional graphics used only in private local specimens;
  selected source files unchanged. Reviewed cover fields 6 and 5 respectively,
  explicit institutional graphics 2 and 1. Cover blocks matched and actual
  plan audits PASS with 870 and 796 checks, 0 failures; both cross-reference
  gates PASS. LibreOffice rendered 11 and 12 pages respectively; individual
  first-page previews checked for readable titles, fields, date and single-page
  cover. Contact sheets checked for major pagination problems. Unpopulated TOC
  page numbers still UPDATE_REQUIRED. Gap height is a reviewed approximation;
  one multi-form template deliberately selects the actual thesis cover and
  excludes other administrative forms and formatting annotation graphics.
  Not a school-wide compliance certification; no source graphics, source
  manuscripts, source template files or generated DOCX committed.
- Windows Word probe and finalize are new explicit interfaces. Linux probe
  returned BLOCKED/WINDOWS_REQUIRED as designed. Word COM activation,
  actual fields/TOC refresh and cache, native save/reopen, visually reviewed
  Word output, title insertion, Harness-host parity and Windows dev13->dev14
  managed upgrade are all NOT_RUN. No new Office dependencies, registry,
  permissions or system settings changed. The actual reported prior Harness
  failure is unresolved pending native probe evidence. See WORD_DESKTOP_DEV14.md.
- Hosted CI not run; prior billing block remains. No billing or visibility
  changes. Existing managed Skill file set retained to allow dev13 upgrade.
