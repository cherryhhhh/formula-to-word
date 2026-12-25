# 输入归一化与 LaTeX 速查

## 1. 把用户输入转成 LaTeX

### 自然语言 → 结构
先识别运算范围，再构造 LaTeX。歧义（如"a 加 b 除以 c"）时向用户确认，不要自行猜测。

| 中文表述 | LaTeX |
|---|---|
| a 加 b 的平方 | `a+b^2` |
| a 加 b 的和的平方 | `(a+b)^2` 或 `\left(a+b\right)^2` |
| a 除以 b 加 c | `\frac{a}{b}+c` 或 `\frac{a}{b+c}`，视语义确认 |
| x 的 n 次方根 | `\sqrt[n]{x}` |
| 从 i 等于 1 到 n 求和 | `\sum_{i=1}^{n}` |
| x 趋于 0 时的极限 | `\lim_{x \to 0}` |
| 0 到 1 上 x 平方的积分 | `\int_0^1 x^2\,dx` |
| 属于实数集 | `\in \mathbb{R}` |
| 分段函数 | `\begin{cases} ... \\ ... \end{cases}` |

### Unicode / 上下标 / 线性格式
`formula_to_word.py --latex` 会自动做基础归一化（`x²` → `x^{2}`，`≤` → `\leq`，`∑` → `\sum`，`(a+b)/(c+d)` → `\frac{a+b}{c+d}`，`√(x+1)` → `\sqrt{x+1}`）。复杂表达式手工改写更可靠。

常见 Unicode 对照：`±`→`\pm`、`×`→`\times`、`÷`→`\div`、`·`→`\cdot`、`≠`→`\neq`、`≈`→`\approx`、`≡`→`\equiv`、`∞`→`\infty`、`∂`→`\partial`、`∇`→`\nabla`、`∫`→`\int`、`∏`→`\prod`、`→`→`\to`、`⇒`→`\Rightarrow`、`⇔`→`\Leftrightarrow`、`∀`→`\forall`、`∃`→`\exists`、`⊆`→`\subseteq`、`∪`→`\cup`、`∩`→`\cap`、`⋯`→`\cdots`、`α`→`\alpha` 等希腊字母。

### 剥离外层分隔符
输入可能是 `$$...$$`、`\[...\]`、`\(...\)`、`$...$` 或 `\begin{equation}...\end{equation}`。剥掉外层后再传给脚本（脚本也会自动 `unwrap`）。`$$` / `\[` / 环境形式意味着独立成行的显示公式。

## 2. 语法硬约束（最容易出错）

- **无大括号的上下标只作用于下一个标记**：`x^23` = `x^{2}3`；`\frac12` = `\frac{1}{2}`（数值参数只取一位）。多字符一律写 `^{...}` / `_{...}` / `\frac{...}{...}`。
- 分组用 `{}`；`\left(` 必须配 `\right)`，不可见分隔符写 `\left.` / `\right.`。
- 大型运算符的多部分操作数用大括号包住：`\sum_{i=1}^{n}{a_i+b_i}`。
- 对齐环境中 `&` 是对齐点，文字与号写 `\&`；换行用 `\\`（`\cr` 是同义词）。
- 中文与说明文字放 `\text{...}`，不要直接写在数学模式里。
- 数学模式下空白被忽略，间距用 `\,` `\;` `\quad`（注意 `\!` 负间距在 OMML 中退化为零宽空格）。

## 3. 常用公式模板

```latex
% 一元二次方程求根
x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}

% 求和与积分
\sum_{i=1}^{n} i = \frac{n(n+1)}{2}
\int_{0}^{1} x^2\,dx = \frac{1}{3}
\prod_{k=1}^{\infty}\left(1+\frac{1}{k^2}\right)

% 极限与导数
\lim_{x \to 0}\frac{\sin x}{x}=1
f'(x)=\frac{\mathrm{d}f}{\mathrm{d}x}

% 希腊字母与集合
\alpha+\beta\leq\gamma,\quad \forall x \in \mathbb{R}^n

% 矩阵
A=\begin{pmatrix} a_{11} & a_{12} \\ a_{21} & a_{22} \end{pmatrix}

% 分段函数
f(x)=\begin{cases} x^2 & x\geq 0 \\ -x^2 & x<0 \end{cases}

% 重音、上下括号、二项式
\vec{v}\cdot\hat{n} = \overline{AB}
\overbrace{a+b+\cdots+z}^{26}
\binom{n}{k}=\frac{n!}{k!(n-k)!}

% 方程组对齐
\begin{aligned} a &= b+c \\ d &= e-f \end{aligned}

% 化学式（简化支持）
\ce{2H2 + O2 -> 2H2O}
```

## 4. Microsoft 365 导入子集速查（本 skill 已实现）

| 类别 | 命令 |
|---|---|
| 分数/二项式 | `\frac` `\dfrac` `\tfrac` `\cfrac` `\ifrac` `\binom` `\dbinom` `\tbinom` `\genfrac` |
| 根 | `\sqrt{}` `\sqrt[n]{}` |
| 脚本 | `^` `_` 组合、`\overset` `\underset` `\stackrel` |
| 大运算符 | `\sum` `\prod` `\coprod` `\int` `\iint` `\iiint` `\oint` `\bigcap` `\bigcup` `\bigvee` `\bigwedge` `\bigoplus` `\bigotimes` 等 |
| 极限类 | `\lim` `\liminf` `\limsup` `\sup` `\inf` `\min` `\max`，可加 `\limits` / `\nolimits` |
| 函数 | `\sin` `\cos` `\tan` `\log` `\ln` `\exp` `\det` `\gcd` 等（自动直立）、`\operatorname` |
| 分隔符 | `\left...\right`、`\big` 系列、`\langle` `\rangle`、`\lceil` `\rceil`、`\lfloor` `\rfloor`、`\{` `\}` |
| 重音 | `\hat` `\widehat` `\check` `\tilde` `\bar` `\vec` `\dot` `\ddot` `\breve` `\acute` `\grave` `\mathring` |
| 上下构造 | `\overline` `\underline` `\overbrace` `\underbrace` `\overrightarrow` `\overleftarrow` `\xrightarrow` `\xleftarrow` |
| 环境 | `matrix` `pmatrix` `bmatrix` `Bmatrix` `vmatrix` `Vmatrix` `cases` `aligned` `align` `gathered` `split` `array` |
| 字体 | `\mathrm` `\mathbf` `\mathit` `\mathsf` `\mathtt` `\mathbb` `\mathcal` `\mathscr` `\mathfrak` `\boldsymbol` `\text` 等 |
| 其它 | `\ce`（简化）、`\bra` `\ket`、`\boxed`、`\not`、`\color`（导入时忽略样式差异） |

完整官方清单见 https://learn.microsoft.com/zh-cn/office/math/latex

## 5. 发现不支持命令时的等价改写

| 原写法 | 改写 |
|---|---|
| `\cancel{x}` | 用 `\overline{x}` 或在文字中说明"约去"，或保留为普通文本 |
| `\DeclareMathOperator{\argmax}{argmax}` | 展开为 `\operatorname{argmax}` 或直接 `\mathrm{argmax}` |
| `\sideset{}{}\sum` | 展开为普通 `\sum` 加前后脚本 |
| `\tag{1}` / `\label{eq1}` | 删除，公式编号在 Word 中用题注或手动编号 |
| `\displaystyle` / `\scriptstyle` | 删除（不影响 OMML） |
| `\SI{3}{m/s}` | 写成 `3\,\mathrm{m/s}` |
| `\coloneqq` | 写成 `:=` |
| `\xleftrightarrow{}` | 用 `\leftrightarrow` 加 `\overset` |
| 自定义宏 `\newcommand` | 展开为具体表达式 |

## 6. 归一化自检

生成 LaTeX 后逐项确认：
1. 所有 `{}` 配对；`\left` 与 `\right` 数量一致。
2. 多字符上下标、分数参数都已加大括号。
3. 不含第 4 节清单外的命令（或已按第 5 节改写）。
4. 独立成行公式用 `\[...\]`，行内用 `$...$`。
5. 运行 `python scripts/formula_to_word.py --latex 'EXPR' --check --json`，`status` 不为 `error`。
