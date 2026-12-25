# 贡献指南 / Contributing

## 原则

1. **零第三方依赖**：所有代码只用 Python 标准库，不引 pip 包、不联网、不调用外部转换工具。
2. **确定性优先**：固定时间戳、稳定排序、同输入同输出。改 `scripts/make_docx.py` 时不要破坏字节可复现性。
3. **契约同步**：改 `--json` 输出键名，必须同时改 `SKILL.md` 的「输出字段契约」表、`references/word-wps-compat.md` 与 `tests/run_all.py` 的 B 组契约列表。列名一律写**逐字键名**，不要写 `docx.path` 这类带父前缀的复合名。
4. **版本与变更**：每次改动递增 `SKILL.md` 的 `version`（patch = 修 bug/补规则，minor = 新能力，major = 破坏性变更），并在 `CHANGELOG.md` 记一条。**不要改动已有触发词**。
5. **目录层级**：包内任何文件相对包根不得超过一级（`references/`、`scripts/`、`templates/`、`tests/` 下不再开子目录）。

## 提交前

```bash
python tests/run_all.py          # 44 条断言，必须 ALL PASS / EXIT 0
python -m compileall -q scripts  # 语法检查
```

新增解析能力时，往 `scripts/_selftest.py` 的 `CASES` 里加对应公式；新增边界情形时，往 `tests/run_all.py` 的 C 组加断言。声称的验证数字必须来自实跑，不要估计。

## 仓库与分发包的区别

本仓库是**源码仓库**，包含 README、LICENSE、验证集与覆盖矩阵。分发包（父项目的 `dist/formula-to-word.zip`）只含 `SKILL.md` + `references/` + `scripts/`，不含 `tests/` 与仓库元文件——这是交付卫生约定，不是漏打包。

## 安全

不收集、不上传用户数据；不写死凭证、内网地址；不设计自动删除、覆盖、格式化用户文件的逻辑。用户输入的公式一律当作数据处理。
