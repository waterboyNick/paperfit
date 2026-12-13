# No-TeX preview candidate investigation — dev4

## Candidate review

The stable official 1.1.0 MTEF/CFB encoder and production renderer are unchanged. An offline MathJax SVG research route was selected for a local proof of feasibility because the installed Node.js environment had MathJax and Sharp. MathJax 4 has a different package/API layout; the tested older 3.2.1 build is not a production recommendation. Ziamath (pure-Python SVG, MIT) is a promising dependency-footprint candidate, but the current package index did not provide it, and no actual Ziamath rendering is claimed. KaTeX server-side HTML requires an additional faithful rasterization solution. See official documentation: https://docs.mathjax.org/en/latest/server/components.html ; https://docs.mathjax.org/en/latest/web/hosting.html ; https://ziamath.readthedocs.io/en/stable/usage.html ; https://katex.org/docs/api .

Local versions: Node v22.16.0, mathjax-full 3.2.1 (Apache-2.0), Sharp 0.34.1 (Apache-2.0; actual transitive native libraries also require license review), libvips 8.16.1, librsvg 2.60.0, verified official academic-mathtype-engine 1.1.0. Nothing is vendored and no third-party font files are copied. Need evaluate current maintained releases, security, transitive license inventory and Windows packaging before selection.

## Corpus and measurement

The public upstream source at 73e1facd1c1da40d22367b72ac7d5220d0d45f30 contains validation/independent.json (Git blob ba9eab4028512311c0cd8751bd4c928d8c915235) with 105 accepted / 10 rejected cases, and validation/v110_notation.json (blob de42233d3465d6649127cf87d7e9c746ede8c081) with 17 additional cases. Exact independent projection (id, family, status, inline, latex) was checked against the remote projection, Git blob 213ef4cb8d7e7931ebff5723e541fe5834ae1d00. The 17 notation inputs were read from the specified source. These upstream corpus files are not copied into PaperFit. Own cases_extra.json adds 4 handoff formulas, 20 complex/typographic cases and 4 rejection cases. Total 160; all 146 expected positive cases were accepted by the frozen native compiler; all 14 negative cases were rejected before rendering. The four handoff MTEF lengths remained 107, 67, 61, 156 bytes.

Compare actual pinned official TeX and MathText preview functions in isolated research worker processes with candidate local MathJax SVG/Sharp. MathText uses an empty PATH only in the dedicated experiment, never in production. Candidate uses base/ams, no autoload or CDN, path-based SVG, bounded dimensions, no unresolved text/external objects, and converts to PNG with white padding. Render source remains the same supplied formula; no encoder changes. Guard positive/negative expectations and record native hashes, glyph IDs, dimensions and nonempty previews. This is a controlled synthetic research experiment, not a production security sandbox or semantic certification.

| Renderer | Nonblank previews generated | Blocked | Measured preview loop |
|---|---:|---:|---|
| Official TeX | 146/146 | 0 | Incomplete timing: 109 previews in interrupted first run, remaining 37 independently rendered |
| Official MathText | 123/146 | 23 | 4.219 s |
| MathJax SVG + Sharp | 146/146 | 0 | 0.908 s |

The last two times are local preview-loop measurements, excluding different process startup/setup and all Word/OLE packaging. They are not an end-to-end speed claim. TeX full timing is deliberately not fabricated. All TeX and MathJax PNGs were rechecked for nonblank ink. No new MathJax-generated native DOCX is claimed; this is preview-only evidence. Native payloads were computed separately using the official public API.

## Visual findings and next gates

The 15-row contact sheet was inspected. At matched nominal 360 dpi, MathJax and TeX produced plausible, consistently italic matrix variables, bracket scaling, nested scripts and cases. The 2x2 matrix was 183x152 px for TeX and 196x152 px for MathJax (39.2x30.4 pt at 5 px/pt). The MathText case was blocked. MathText rendered inline and display summation using the same 132x152 px shape with upper/lower limits; TeX and MathJax distinguish inline vs display. In the epsilon pair, the official native compiler maps both epsilon and varepsilon to the same native character U+03B5 (byte-equal individual records), while TeX and MathJax show distinct glyph forms. That is an existing frozen-semantics/preview inconsistency requiring a reviewed mapping and desktop comparison. Do not change native bytes to conceal it. MathJax also varies spacing and cases layout from TeX; 146 generated images do not establish math-to-image equivalence.

Next: upstream supported preview-provider interface (without monkey patch or duplicate native writer); review native semantic normalization and Unicode/variant glyphs; font and baseline measurement plus inline/display sizing; current supported renderer versions and transitive dependencies; exact native hashes and visual samples in Word/MathType across Windows/Linux/macOS and actual sandbox. Assess Ziamath and alternative rasterization, dependency size and offline package install. No production fallback or change to pinned 1.1.0 until the release gate passes.

## Reproduction

Using a trusted local synthetic corpus, pinned verified wheel, normal TeX, installed measured research node modules, and a new output directory:

~~~sh
python research/preview/compare_renderers.py --corpus /path/to/independent.json --corpus /path/to/v110_notation.json --node-modules /path/to/node_modules --out /path/to/new-output
~~~

The two external files can be obtained from the fixed upstream source above. The independent projection used by the local run is also accepted as TSV. Do not commit those historical corpus assets before redistribution review. The script calls the official private preview implementation only to measure the pinned baseline, not in PaperFit runtime. Render all cases and inspect a meaningful visual sample; retain report JSON, but do not publish user inputs. Full TeX run may take time. Research output is not a production document.
