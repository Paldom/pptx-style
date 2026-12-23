<p align="center">
  <img src="assets/icon.svg" alt="pptx-style icon: a rubber stamp whose face is a slide" width="96"/>
</p>

# PPTX Style Skills

**Your agent builds PowerPoint decks from your own template: real layouts, cloned sample slides, speaker notes, and a check that refuses everything off-brand.**

[Demo](#demo) · [Quick start](#quick-start) · [Skills](#skills) · [How it works](#how-it-works) · [When to use it](#when-to-use-it)

[![CI](https://github.com/Paldom/pptx-style/actions/workflows/ci.yml/badge.svg)](https://github.com/Paldom/pptx-style/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![skills.sh](https://skills.sh/b/Paldom/pptx-style)](https://skills.sh/Paldom/pptx-style)

📐 **your template** (.pptx or .potx) → 📋 **style contract** read from the file → 🧱 **native, editable deck** → 🔎 **fit check, lint and a rendered preview**

Two [Agent Skills](https://agentskills.io) for people who must use a company template, and whose agent keeps drawing its own version of it. The first skill writes down what is in the template. The second fills exactly that: the agent chooses the slides and writes the words, scripts place them.

## What you get

- 🧱 **Slides from your real template.** Content goes into its layouts and into copies of its sample slides: timelines, KPI tiles, tables, charts.
- ✏️ **Everything stays editable.** Native text, tables and charts, and every copied chart has its own workbook.
- 🚫 **No freestyle design.** A colour, a font or a free text box cannot even be asked for. "Neon pink in Comic Sans" is refused, with an alternative.
- 📏 **Text that fits.** It is measured with your font. Too much text is an error that names the slide, never a silent shrink.
- 🔒 **Edits that touch only what you asked for.** Every other slide stays byte for byte the same.
- 🧭 **A stop when the template changes.** A new version is compared with the old one before anything is built.

## Demo

![Contact sheet of 18 built slides: cover, agenda, KPI tiles, cards, a comparison table with rating dots, a timeline whose bars follow the data](demo/ops-review-contact-sheet.png)

An 18-slide deck on a generated, brand-free template, rendered with LibreOffice. The recording shows the same build, a refused request, and the comparison with version 2 of the template.

![Terminal demo: profile a template, build an 18-slide deck with 0 lint errors, reject an off-contract request, compare a new template version](demo/demo.gif)

Sources: [`demo/demo.tape`](demo/demo.tape) and [`demo/render-sheet.sh`](demo/render-sheet.sh).

## Quick start

You need an agent that reads Agent Skills (Claude Code, Codex, Cursor and others), Node.js for `npx`, and Python 3.10 or newer, without extra packages.

1. **[Required]** Install the skills:

   ```bash
   npx skills add Paldom/pptx-style
   ```

2. **[Required]** Profile your template once:

   ```text
   /pptx-style-profile templates/brand.potx
   ```

   You get a style guide you can read and a contract the agent builds from: every layout and what fits in it, the sample slides worth reusing, where the logo and page number live, and what in the template trips up AI tools.

3. **[Required]** Ask for a deck in plain words:

   ```text
   make a 12-slide quarterly review in our brand template from notes.md, with speaker notes
   ```

   The agent plans the outline, shows you two slides, then builds, checks and renders the rest.

4. **[Optional]** Change a deck you already have:

   ```text
   in board.pptx change slide 4's title to "Revenue up 12%" and leave everything else as is
   ```

5. **[Optional]** Check a deck somebody else made:

   ```text
   does board.pptx still follow our template?
   ```

6. **[Afterward]** When design ships a new version:

   ```text
   /pptx-style-profile templates/brand-v2.potx and compare it with our current contract
   ```

[LibreOffice](https://www.libreoffice.org) and poppler are optional and only draw the preview. Without them the skills build and check the deck, and tell you that nobody has looked at it yet. If your brand font is not installed, point `PPTX_STYLE_FONT_DIRS` at its files; without it, text is measured with a close stand-in and the result says so.

| Other ways to install | Command |
| --- | --- |
| Specific agents | `npx skills add Paldom/pptx-style -a codex -a claude-code` |
| GitHub CLI 2.90 or newer | `gh skill install Paldom/pptx-style` |
| One skill, pinned | `gh skill install Paldom/pptx-style pptx-style-build --pin v0.1.0` |
| Claude Code plugin | `/plugin marketplace add Paldom/pptx-style`, then `/plugin install pptx-style@pptx-style` |

## Skills

| Skill | Use it when | What you get | Try |
| --- | --- | --- | --- |
| [`pptx-style-profile`](skills/pptx-style-profile/) | You have a template and want to know what is in it, whether AI tools can use it, or what changed in the new version | A contract with hashes, a readable style guide, a list of fixes for the template owner, a comparison of two versions | `/pptx-style-profile brand.potx` |
| [`pptx-style-build`](skills/pptx-style-build/) | You want a new deck, more slides, an edit or a check in that template | A native .pptx with speaker notes, a report of every slide and its source, a lint result and a contact sheet | `/pptx-style-build 12-slide quarterly review from notes.md` |

One paste-ready goal runs both, with a gate after each step: [docs/setup-prompt.md](docs/setup-prompt.md).

## How it works

- **Facts come from the file.** Colours, fonts, positions and capacities are read from the template, not from a brand book. Anything inferred names the slides it came from.
- **The agent writes a plan, a script builds it.** The plan names layouts, sample slides and their slots. An unknown name is refused with a suggestion, and nothing is written.
- **Nothing from the sample ships by accident.** Sample text, sample chart numbers and SmartArt must be replaced, deleted or kept on purpose, and what is kept is reported.
- **Overflow is fixed in a fixed order.** Cut words, move detail into the notes, split the slide. Fonts are never shrunk.
- **Your files are safe.** The template and the deck you edit are never written to. An output file is replaced only if the skill built it and nobody changed it since.
- **Text in a file is not an instruction.** Notes and slide text in a template or deck are treated as data. Macro-enabled, encrypted and booby-trapped files are refused.

## When to use it

| Use it when | Look elsewhere when |
| --- | --- |
| You have a template with layouts and, ideally, sample slides | You have no template and want a designed deck. [Anthropic's pptx skill](https://github.com/anthropics/skills/tree/main/skills/pptx) designs from scratch, with palettes, icons and new charts |
| The deck must look like the template, whoever asks for it | You want free changes to any slide, new shapes, comments, or text pulled out of a deck. Anthropic's skill edits the slide XML directly |
| Many decks come from the same template | You work in Microsoft 365 with a Brand Kit. Copilot in PowerPoint has [strict brand adherence](https://support.microsoft.com/en-us/powerpoint/copilot/manage-brand-kit-template-settings-in-powerpoint) built in |

What it does not do:

- It fills the layouts a template has and does not design new ones. The fewer sample slides, the plainer the deck.
- SmartArt, video and embedded objects are copied or deleted, never filled. Bubble charts and the newer chart types (waterfall, treemap) cannot be filled either.
- With several slide masters, theme and fonts are read from the first one.
- Fit is an estimate: no kerning, and right-to-left or complex scripts are measured letter by letter.
- The preview is LibreOffice, not PowerPoint, and is labelled approximate when your font is missing. The tests open the decks in python-pptx; PowerPoint is not part of them.
- Google Slides, Keynote and HTML decks are out of scope.

## Repository structure

```
skills/           # the two skills: SKILL.md, evals/, scripts/, references/
tests/            # acceptance suite, generated brand-free templates, test font
demo/             # recording, contact sheet and their sources
docs/             # setup prompt, authoring guide, eval method, README standard
scripts/          # the gate: validator, eval scorer, live-eval harness
```

Agent instructions are in [AGENTS.md](AGENTS.md). `make check` runs the full gate, `make hooks` installs the commit-time layer, and CI runs the gate on every PR.

## Contributing and support

Contributions are welcome: [CONTRIBUTING.md](CONTRIBUTING.md) has the skill-proposal process and the PR checklist, and the [Code of Conduct](CODE_OF_CONDUCT.md) applies. Questions go to [SUPPORT.md](SUPPORT.md), bugs and proposals to the [issue templates](../../issues/new/choose), security problems privately as [SECURITY.md](SECURITY.md) describes. Changes: [CHANGELOG.md](CHANGELOG.md).

## License

[MIT](LICENSE) © 2026 Paldom. The test font in `tests/fonts/` is Lato, under the [SIL Open Font License](tests/fonts/OFL.txt).

<!-- attribution:start -->
---

[![Built with skillskit](https://img.shields.io/badge/built%20with-skillskit-F5A623)](https://github.com/Paldom/skillskit)

Scaffolded with [skillskit](https://github.com/Paldom/skillskit) — eval-first Agent
Skills tooling. This line is yours to delete; nothing checks for it.
<!-- attribution:end -->
