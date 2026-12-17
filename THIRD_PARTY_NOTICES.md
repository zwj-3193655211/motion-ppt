# Third-party notices

## ppt-master 7.2.0

The following files in `scripts/` are adapted from or redistributed from
`https://github.com/hugohe3/ppt-master` (version 7.2.0):

- `pptx_animations.py`
- `pptx_transitions.py`
- `pptx_sounds.py`
- `pptx_animation_presets.json`

Local changes:

- removed the `console_encoding`/private guard dependency from
  `pptx_animations.py`;
- kept the preset registry, OOXML writers, read-back, transition/Morph
  generation, and validators as a stable local snapshot;
- added the `motion_ppt.py` direct-PPTX editing layer, spec format, safety
  checks, tests, and skill documentation in this directory.

Upstream license: MIT, Copyright (c) 2025-2026 Hugo He. The full upstream
license text is stored in `LICENSE-ppt-master.txt`.

## GordenPPTSkill

`scripts/pptx_decks.py` adapts the template selection, text replacement,
capacity-lint, and original-design concepts from the user's local
`GordenPPTSkill` repository. GordenPPTSkill's source code is MIT licensed,
Copyright (c) 2026 GordenSun. The full license is stored in
`LICENSE-GordenPPTSkill.txt`.

Local changes include:

- resolving built-in and external template packs plus direct `.pptx` inputs;
- generating editable `edits.json` scaffolds;
- deterministic auto-analysis for arbitrary user-provided `.pptx` templates;
- strict editable-slot/todo coverage checks while keeping overflow warnings
  advisory unless explicitly requested;
- atomic output writing and protection of source template/edits files;
- original chart data/title replacement;
- integrating static composition with `auto-plan`, native motion, and Morph.

### Template assets are not bundled

This repository does **not** ship the GordenPPTSkill template packs (nor their
`template.pptx`, `preview.png`, `intro.md`, or capacity metadata). Those visual
assets carry a separate **non-commercial, personal-study-only, no-redistribution**
restriction from the upstream project, so they are loaded locally at runtime
via `--library` or `MOTION_PPT_TEMPLATE_LIBRARIES` instead.

The source-code MIT license does **not** grant commercial rights to template
visual assets. motion-ppt does not claim ownership of any template artwork
and does not grant commercial rights.

## User-supplied reference decks

The user's reference `.pptx` files and animation analysis were used to derive
structural findings, timing ranges, and design rules. Their artwork, slide
XML, media, and template pages are not copied into this skill directory.
