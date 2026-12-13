# PaperFit migration ledger (private development, release blocked)

Baseline: Word Engine v0.15.0, commit `bfa7e919bb5ef60105203a2007aa28861c2fd9f2`. Candidate files from a fixed read-only source snapshot. This table records migration provenance, not redistribution approval. No private research data, manuscripts, writing profiles, historic frozen formula binaries, or third-party font/CSL assets are included. The published MathType package is used by dependency. The original repositories are unchanged. Before making this repository public, review every migrated file for ownership and third-party rights, confirm licensing with the owner, and scan **all** repository history and artifacts. Do not publish this development snapshot.

| Source path | Original blob | Target | Changes / status |
|---|---|---|---|
| `word_engine.py` | `280b1e709bbd0c7b717cdeff91dcb3b6e12d6e78` | `src/paperfit/word_engine.py` | Remove legacy encoder, revision hooks; relative imports; redistribution review pending |
| `style_extraction.py` | `94aac4c28f0cbfe62692b665184d5ee007371d5f` | `src/paperfit/style_extraction.py` | Rename documentation; scope unchanged; redistribution review pending |
| `released_math.py` | `1313b6b4e135e9200bd0dc9e359647bb536c2438` | `src/paperfit/released_math.py` | Published package only; revise installation hint; redistribution review pending |
| `mathtype_release.py` | `650cc7b41186beab46f43a6e89faf39c436bb0eb` | `src/paperfit/mathtype_release.py` | Retained or package-relative imports; redistribution review pending |
| `citation_keys.py` | `d8b5fde7a1cf0c69aafcf85e1269aa24cb150bd5` | `src/paperfit/citation_keys.py` | Retained or package-relative imports; redistribution review pending |
| `crossref_gate.py` | `e6ac0ca001a56bf5f62ab74dae45645f12ccc8cc` | `src/paperfit/crossref_gate.py` | Retained or package-relative imports; redistribution review pending |
| `report_layout.py` | `7018e13a9d65bf813a704684e9e4f32a6ea473f1` | `src/paperfit/report_layout.py` | Remove project finalization and private reference profile; redistribution review pending |
| `foundation/numbering.py` | `534e5e6ec2295295a1e6d023682a417385805b46` | `src/paperfit/foundation/numbering.py` | Retained or package-relative imports; redistribution review pending |
| `foundation/__init__.py` | `0982dfea93149101e74279b39af602bbfbb7d1b5` | `src/paperfit/foundation/__init__.py` | Retained or package-relative imports; redistribution review pending |
| `profiles/cn_report.json` | `f3a614552f7017fd0bd651d0c4c68a87485cadd8` | `src/paperfit/profiles/cn_report.json` | Retained or package-relative imports; redistribution review pending |
| `bibliography.py` | `11f8831520eb8707e5eab0177d60f37922051097` | `src/paperfit/bibliography.py` | Generic local CSL; remove private journal-specific settings and verification ledger; redistribution review pending |

## Third-party assets

No CSL file is bundled in this first migration. Users supply a trusted local CSL file; future bundled styles must retain their source and license notices. The MathType distribution license covers the approved upstream inventory only. No global PaperFit license is assigned before owner approval. No historic templates are copied.
