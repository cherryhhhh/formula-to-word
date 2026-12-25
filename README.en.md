# formula-to-word · Math Formulas as Editable Word / WPS Equations

[中文 README](README.md) · [Changelog](CHANGELOG.md) · [Contributing](CONTRIBUTING.md)

Turn a math formula into an **editable equation object that pastes into Word or WPS with no manual fix-up**. For agents it is a standard Agent Skills package; for humans it is a zero-dependency CLI.

## Why

Word and WPS store equations as **OMML** (Office Math Markup Language). Pasting raw LaTeX usually yields plain text such as `\frac{a}{b}`, and Unicode lookalikes (`x²+y²=z²`) are ordinary text, not editable equation objects.

| Target | What to deliver |
|---|---|
| Recent Microsoft 365 (Windows 2606+ / Mac 16.110+) | Delimited LaTeX, `$...$` / `\[...\]`; Ctrl+V auto-imports it |
| Any Word on Windows | Clipboard `CF_HTML` + MathML 3 + `CF_UNICODETEXT` |
| **WPS / older Word / safest route** | A `.docx` with native OMML equations; open and copy the equation |

See [`references/word-wps-compat.md`](references/word-wps-compat.md) for the version matrix, clipboard mechanics and troubleshooting.

## Install as an Agent Skill

Drop this directory into your framework's skills directory (`SKILL.md` must be at the skill root):

| Agent / framework | Directory |
|---|---|
| WorkBuddy / CodeBuddy | `~/.workbuddy/skills/formula-to-word/` |
| Claude Code / Claude Desktop | `~/.claude/skills/formula-to-word/` |
| Generic Agent Skills | `~/.agents/skills/formula-to-word/` |

If the framework does not auto-load skills, paste [`SKILL.md`](SKILL.md) into the conversation and ask the agent to follow its workflow. A slim distribution package (only `SKILL.md` / `references/` / `scripts/`) is available as `dist/formula-to-word.zip` in the parent project; it excludes this repository's development files.

## CLI

Python 3.7+, **standard library only**. No pip install, no network, no external converter.

```bash
python scripts/formula_to_word.py --latex '\frac{1}{2}' --check --json
python scripts/formula_to_word.py --latex '\frac{1}{2}' --pasteable
python scripts/formula_to_word.py --latex '\sum_{i=1}^n i' --clipboard   # Windows only
python scripts/formula_to_word.py --latex 'x^2+y^2=z^2' --docx ./eq.docx --display
python scripts/formula_to_word.py --file answer.md --docx ./answer.docx
```

`--json` emits structured output. The field contract (key names verbatim-aligned with the implementation) is in the "输出字段契约" section of [`SKILL.md`](SKILL.md).

## Layout

```
formula-to-word/
├── SKILL.md                  # trigger conditions -> workflow -> output format -> red lines
├── references/               # stable knowledge: version matrix, LaTeX cheat sheet
├── scripts/                  # runtime actions: parser, docx, clipboard, CLI, regression
├── tests/                    # repository-only verification suite and coverage matrix
├── README.md / README.en.md
├── CHANGELOG.md
├── CONTRIBUTING.md
├── LICENSE                   # MIT
└── .gitignore
```

Stable knowledge goes to `references/`, runtime actions to `scripts/`, reusable skeletons to `templates/` (not needed here). No file is more than one directory level below the package root, which also satisfies the platform's directory-depth constraint.

## Verification

```bash
python tests/run_all.py
```

The suite covers 18 parser regressions, 23 verbatim field-contract checks, 11 boundary cases (empty input, unsupported / lossy commands, unbalanced braces, Unicode normalization, very long input, injection-like text, non-ASCII), and 4 delivery-channel / byte-reproducibility groups. Current real run: **44 assertions, 0 failures, EXIT 0**. Details in [`tests/QC.md`](tests/QC.md); coverage matrix in [`tests/COVERAGE.md`](tests/COVERAGE.md).

## Known limitations

- Clipboard channel is Windows-only; use `--docx` or `--pasteable` elsewhere.
- MathType OLE / MTEF objects cannot be generated and are not produced.
- Officially unsupported commands (`\cancel`, `\sideset`, `\SI`, ...) degrade to literal text or require rewriting; lossy commands (`\tag`, `\label`, `\color`, ...) raise explicit warnings rather than being silently dropped.
- Complex formulas (multi-line `align`, custom macros, commutative diagrams, complex `\ce`) still deserve a visual check of alignment and radical scope.
- Reading formula screenshots depends on the host agent's multimodal capability; otherwise supply text or LaTeX.

## License

MIT, see [LICENSE](LICENSE). Zero third-party dependencies; all code in this repository is original.
