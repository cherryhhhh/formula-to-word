# formula-to-word · 数学公式转 Word / WPS 可编辑公式

[English README](README.en.md) · [变更日志](CHANGELOG.md) · [贡献指南](CONTRIBUTING.md)

把一段数学公式变成**粘贴进 Word / WPS 就能直接编辑、不用再改**的公式对象。给 Agent 用是一个符合通用 Agent Skills 规范的技能包，给人用是一个零依赖的命令行工具。

## 为什么需要它

Word / WPS 用 **OMML**（Office Math Markup Language）存公式，LaTeX 源码直接粘过去通常只会得到 `\frac{a}{b}` 这样的纯文本；看起来像公式的 Unicode 文本（`x²+y²=z²`）也只是普通文字，不是可编辑的公式对象。

| 目标 | 可行的交付物 |
|---|---|
| 较新 Microsoft 365（Windows 2606+ / Mac 16.110+） | 带分隔符的 LaTeX，`$...$` / `\[...\]`，Ctrl+V 自动转成公式 |
| 任意 Word（Windows） | 剪贴板 `CF_HTML` + MathML 3 + `CF_UNICODETEXT` 双轨 |
| **WPS / 老版 Word / 最稳妥** | 含 OMML 原生公式的 `.docx`，打开后复制公式到目标文档 |

版本矩阵、剪贴板机制与故障排查见 [`references/word-wps-compat.md`](references/word-wps-compat.md)。

## 作为 Agent Skill 安装

把整个目录放进对应框架的 skills 目录即可（`SKILL.md` 必须在技能根目录）：

| Agent / 框架 | 目录 |
|---|---|
| WorkBuddy / CodeBuddy | `~/.workbuddy/skills/formula-to-word/` |
| Claude Code / Claude Desktop | `~/.claude/skills/formula-to-word/` |
| 通用 Agent Skills | `~/.agents/skills/formula-to-word/` |

不会自动加载 skill 的框架，把本目录的 [`SKILL.md`](SKILL.md) 贴进对话让 Agent 按其中的工作流执行即可，效果一致。分发用的精简包（只含 `SKILL.md` / `references/` / `scripts/`）见本项目的 `dist/formula-to-word.zip`，不含本仓库的开发文件。

## 命令行用法

要求 Python 3.7+，**只用标准库**，无需 pip install、无需联网、无需外部转换工具。

```bash
# 兼容性检查
python scripts/formula_to_word.py --latex '\frac{1}{2}' --check --json

# 三种交付通道
python scripts/formula_to_word.py --latex '\frac{1}{2}' --pasteable
python scripts/formula_to_word.py --latex '\sum_{i=1}^n i' --clipboard   # 仅 Windows
python scripts/formula_to_word.py --latex 'x^2+y^2=z^2' --docx ./公式.docx --display

# 整段 AI 回答 / 混排文字与多个公式
python scripts/formula_to_word.py --file answer.md --docx ./answer.docx
```

`--json` 输出结构化结果，字段契约（键名逐字对齐实现）写在 [`SKILL.md`](SKILL.md) 的「输出字段契约」章节。

## 目录结构

```
formula-to-word/
├── SKILL.md                  # 技能定义：触发条件 → 工作流 → 输出格式 → 红线
├── references/               # 稳定知识：版本矩阵、LaTeX 速查
├── scripts/                  # 运行期动作：解析器、docx、剪贴板、CLI、回归
├── tests/                    # 源码仓库的验证集与覆盖矩阵（不进分发包）
├── README.md / README.en.md
├── CHANGELOG.md
├── CONTRIBUTING.md
├── LICENSE                   # MIT
└── .gitignore
```

口诀：稳定的知识放 `references/`，动态的动作放 `scripts/`，可复用的骨架放 `templates/`（本技能暂无）。包内文件相对包根不超过一级，这样也能满足平台上架时的目录层级约束。

## 验证

```bash
python tests/run_all.py
```

一键验证集覆盖：18 例解析回归、23 条字段契约逐字对齐、11 个边界用例（空输入 / 不支持命令 / 有损命令 / 括号不配对 / Unicode 归一化 / 超长输入 / 注入式文本 / 中文）、4 组交付通道与字节可复现性。当前实跑结果：**44 条断言，0 失败，EXIT 0**。明细见 [`tests/QC.md`](tests/QC.md)，覆盖矩阵见 [`tests/COVERAGE.md`](tests/COVERAGE.md)。

## 已知限制

- 剪贴板通道仅支持 Windows；其他平台请用 `--docx` 或 `--pasteable`。
- MathType 的 OLE / MTEF 专有对象无法用脚本生成，本技能不产出。
- 官方不支持的命令（`\cancel`、`\sideset`、`\SI` 等）会降级为字面文本或被告知改写；`\tag` / `\label` / `\color` 等有损行为会明确告警，不静默丢弃。
- 复杂公式（多行 `align`、自定义宏、交换图、复杂 `\ce`）仍建议目视检查对齐与根号范围。
- 公式截图的识别依赖宿主 Agent 是否支持多模态读图；不支持时请改用文字或 LaTeX 输入。

## 许可证

MIT，见 [LICENSE](LICENSE)。零第三方依赖，全部代码为本仓库原创实现。
