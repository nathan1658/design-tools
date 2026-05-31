# design-tools

A collection of design / presentation **Claude Code skills**, kept together so they
can travel with a project. Each lives under [`.claude/skills/`](.claude/skills/) and is
auto-discovered by Claude Code when you work inside this repo (or copy/symlink a skill
into another project's `.claude/skills/`).

## Skills

| Skill | What it does | Source |
|-------|--------------|--------|
| [`deck-builder`](.claude/skills/deck-builder) | Orchestrates `editable-pptx-builder` + `guizang-ppt-skill` behind a short interview to ship a PPTX or HTML deck (+ optional speaker-notes DOCX). | local |
| [`editable-pptx-builder`](.claude/skills/editable-pptx-builder) | Builds fully-editable `.pptx` with python-pptx in Swiss International Typographic style, with a PIL-based overflow validator. | local |
| [`guizang-ppt-skill`](.claude/skills/guizang-ppt-skill) | Generates horizontal-swipe web PPT (single HTML) — "e-magazine × e-ink" and "Swiss Style" templates. | [op7418/guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill) |
| [`guizang-social-card-skill`](.claude/skills/guizang-social-card-skill) | Generates Guizang-style social card sets and WeChat cover pairs (小红书图文 / 公众号封面). | [op7418/guizang-social-card-skill](https://github.com/op7418/guizang-social-card-skill) |

## Usage

Working inside this repo, Claude Code picks the skills up automatically. To use one
elsewhere, copy or symlink its folder into that project's `.claude/skills/`, e.g.:

```bash
ln -s "$PWD/.claude/skills/deck-builder" /path/to/project/.claude/skills/deck-builder
```

## Attribution

`guizang-ppt-skill` and `guizang-social-card-skill` are from
[op7418](https://github.com/op7418); each retains its upstream `LICENSE`.
