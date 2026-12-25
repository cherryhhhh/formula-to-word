# Changelog

All notable changes to this project are documented here. Format follows Keep a Changelog; versions follow Semantic Versioning.

## [1.0.1] - 2026-12-25

Behavioural QA loop (single-environment) found two "partial" cases and produced one rule patch.

### Added

- "多轮补正" section in `SKILL.md`: inline decision rules for mid-session formula changes, additional formulas, target-app switches, pressure to guess a formula structure, pressure to skip checks, instruction-like input, and follow-up questions. These previously existed only as a repository-side coverage matrix / descriptive fallback, which the model cannot see at runtime.

### Notes

- Trigger words unchanged. H3 A/B gain still not measured; see `tests/QC.md`.

## [1.0.0] - 2026-12-25

First standardized release, prepared for GitHub publication.

### Added

- `SKILL.md` frontmatter completed: `display_name`, `display_name_en`, `description_zh`, `description_en`, `version`, `author`, `category`, `allowed-tools`, `user-invocable`; `description` quoted to survive strict YAML parsing.
- "不触发的边界" section to prevent false triggering.
- "运行环境与降级" section: Python / Windows clipboard / M365 build / multimodal / file-permission dependencies and their fallback paths.
- "输出字段契约" section: every `--json` key listed verbatim (no parent-prefixed column names), with its owning object.
- "红线" section: no fake formulas, no hidden degradation, no fabrication, input-as-data, no destructive operations.
- `README.md` / `README.en.md`, `LICENSE` (MIT), `.gitignore`, `CONTRIBUTING.md`.
- `tests/run_all.py`: one-shot stdlib verification suite (18 parser regressions, 24 field-contract checks, 11 boundary cases, 4 delivery/determinism groups).
- `tests/COVERAGE.md` (H1 coverage matrix) and `tests/QC.md` (QC / DoD report). These stay in the repository and are excluded from the distribution package.

### Fixed

- `scripts/make_docx.py`: OOXML zip entries now use a fixed timestamp `(1980, 1, 1, 0, 0, 0)` and fixed attributes, so identical input produces byte-identical `.docx` output (previously each build embedded the current time).
- Field-contract table in `SKILL.md`: keys were written as `compat.status`, `clipboard.format`, `docx.path` etc., which are not verbatim JSON key names; split into a literal key column plus an owning-object column, and locked with assertions in `tests/run_all.py`.
