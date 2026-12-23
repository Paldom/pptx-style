# Changelog

All notable changes to this repository's skills are documented here.
Format: [Keep a Changelog](https://keepachangelog.com/en/1.1.0/);
versioning: [SemVer](https://semver.org) on the plugin manifest
(breaking skill-interface change → major, new skill → minor, fix → patch).

## [Unreleased]

## [0.2.0] - 2026-12-23

### Security
- `pptx-style-build` never overwrites a file it did not write. Before, an `output` that named your
  template, another deck, or the base deck in different capitals was replaced without a word. An
  output is now replaced only if an earlier build wrote it and nobody changed it since; `--force`
  overrides that, but never for the base deck or the template.
- A 3 MB zip bomb made the profiler use 3.8 GB of memory. Such files, XML parts with a DTD, and
  macro-enabled decks as the base of an edit are now refused.
- `render.py --out` deleted every `slide-*.png` in the folder, yours included.
- STYLE.md: a layout name can no longer add table cells or headings, and the file says that quoted
  template text is data.

### Fixed
- Pictures: replacing one whose template version also has an SVG kept showing the old picture.
  Editing a picture on a kept slide wrote invalid XML. Pictures in a placeholder kept the crop of the
  sample, JPEGs with a long header were stretched, and a web page saved as `.png` was accepted. Image
  paths are now relative to the spec, like all others.
- Charts: number categories (years) wrote invalid XML. Scatter charts kept the sample data. `0%`
  became `General`, so 25% showed as 0.25. An unfilled chart shipped the sample numbers silently.
- SmartArt, video, embedded objects and newer chart types are now reported, as the skill always
  claimed. They shipped the sample's content without a word; now a build must keep or delete them.
- Text overflow was missed when the insets come from the layout, and reported by mistake for text in
  two columns; vertical text was measured as if it were horizontal. Tables whose rows grow into the
  footer are now an error.
- A failed render showed the picture of the previous one. The label said "fonts OK" without
  `--contract`, and when LibreOffice had used another font.
- Tables with cells merged across rows broke when rows were added, and text for a covered cell was
  lost. Both are refused with a reason.
- Colour or font keys inside a paragraph were ignored; they are refused now. A crash returned exit
  code 1, which means "built, with lint errors"; it is 2.
- Soft line breaks copied from PowerPoint glued two words together.
- Valid Spanish and Portuguese text with the word "todo" was reported as a leftover.
- A copy of a hidden sample slide was hidden too.
- Decks that failed to build: slide ids at the upper limit, themes with a picture fill and no notes
  master, files with `ns0:` prefixes.
- Deleted charts and replaced pictures left the sample's file inside the deck.

### Added
- `lang` in the build spec sets the language of new text and notes, for spell check and screen
  readers. New layout slides were always marked as US English.
- `"title"` in a chart fill; other sample text left in a chart is reported.
- STYLE.md shows table sizes, chart types with the number of series, text capacity per slot, and the
  notes on sample slides.
- One graded quality case per skill, and 12 acceptance tests for the points above.

### Changed
- Chart slots need a value: data, `null` to delete, or `true` to keep the sample. Specs that left a
  chart out are rejected.
- Ids and folder names keep letters outside English: `Ütemterv` is `utemterv` (was `temterv`), and
  two templates with Chinese or Russian names no longer share one folder. If your template has such
  titles, profile it again and update the pattern ids in your specs.
- README rewritten around what you get, with limits and when another tool fits better.
- skillskit 0.4 tooling: live evals against a real agent and stricter checks.

## [0.1.0] - 2026-10-26

### Added
- `pptx-style-profile`: profiles a .pptx/.potx template into `contract.json` (layouts,
  placeholders with prompt-only detection, theme, master/layout chrome, sample-slide
  patterns with tagged slots and repeat groups, derived rules with evidence, per-part
  hashes) plus a generated `STYLE.md` and an AI-readiness audit; `diff.py` classifies
  template changes as breaking, changed or additive.
- `pptx-style-build`: builds or edits native decks inside a contract from a JSON spec:
  real layouts, cloned sample slides (charts and workbooks copied per clone), run-level
  text, speaker notes, preview gate, edit mode with byte-identical passthrough and
  explicit removals; fit checks with real font metrics, contract lint (also for decks
  made elsewhere), LibreOffice render with contact sheet.
- Generated brand-free test fixtures (`tests/fixtures/make_fixtures.py`) and the
  acceptance suite `tests/test_pptx_style.py`, run by `make test` and CI without
  LibreOffice; trigger-eval ratchet set to 85 % rank-1.
- `docs/setup-prompt.md`: a paste-ready `/goal` that runs profile → plan → preview →
  build → review with a gate per skill.
- README demo as code: `demo/demo.tape` (VHS) and `demo/render-sheet.sh` with their
  committed renders.
- Repository scaffolded from the skills template.
