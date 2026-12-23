# Third-party notices

## ppt-master (v7.2.0 baseline + v8.0.1 MCE fix)

The following files in `scripts/` are adapted from or redistributed from
`https://github.com/hugohe3/ppt-master` (v7.2.0 baseline):

- `pptx_animations.py`
- `pptx_transitions.py`
- `pptx_sounds.py`
- `pptx_animation_presets.json`

Local changes:

- removed the `console_encoding`/private guard dependency from
  `pptx_animations.py`;
- kept the preset registry, OOXML writers, read-back, transition/Morph
  generation, and validators as a stable local snapshot;
- kept the locally measured `direction` option contract (ORIGIN edge:
  `left = From Left`, etc.), which differs from the upstream's note text;
- merged `_shape_index()` from upstream v8.0.1 so `mc:AlternateContent`
  Choice/Fallback branches may reuse shape IDs while duplicate IDs inside a
  branch or against the surrounding `spTree` are still rejected, and shape ID
  validation runs on every slide;
- added the `motion_ppt.py` direct-PPTX editing layer, spec format, safety
  checks, tests, and skill documentation in this directory.

`scripts/pptx_visual_audit.py` adapts the advisory visual-craft rule ideas from
ppt-master v8.x `scripts/svg_quality/text_containers.py`, `panel_spacing.py`,
`line_geometry.py`, and `scripts/typography_summary.py` (MIT), rewritten for
PresentationML native shapes with group transforms and host-panel inference.

`scripts/svg_assets.py` is local code and does **not** redistribute upstream
`svg_slide.py` or `diagram_layout/*`. The upstream uses SVG as a whole-slide
intermediate representation; motion-ppt keeps slides as native editable
PresentationML and uses SVG only as a portable diagram/illustration asset
source (SVG source plus Pillow-rendered PNG twin), with a documented SVG subset.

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
