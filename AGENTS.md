# AGENTS.md

This repository provides the self-contained Agent Skill `jp-slide-craft` under `skills/jp-slide-craft/`.

## Authoring & Maintenance Rules

- Keep `skills/jp-slide-craft/` 100% self-contained: never link outside `skills/jp-slide-craft/` from `SKILL.md` or `reference/*.md`.
- Never commit third-party corporate/product logo files, personal names, client decks, or proprietary screenshots.
- Keep scripts OS-agnostic (Windows, macOS, Linux) and AI-agnostic (no vendor-specific skill syntax or private runtime paths).
- Run `skills/jp-slide-craft/scripts/audit_deck.py` and `render_preview.py` to verify any template or script changes.
