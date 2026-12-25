# Word / WPS 公式兼容机制与交付决策

## 1. 版本能力矩阵

| 环境 | 粘贴 `$...$` LaTeX | 粘贴 CF_HTML + MathML | 打开含 OMML 的 docx | 公式编辑器内 LaTeX 输入 |
|---|---|---|---|---|
| Microsoft 365 Windows 2606+ / Mac 16.110+ | 自动转公式 | 转可编辑公式 | 支持 | 支持（切换输入格式为 LaTeX） |
| 较早的 Microsoft 365 | 仅纯文本 | 转可编辑公式 | 支持 | 部分支持 |
| Word 2016 / 2019 / 2021 | 仅纯文本 | 转可编辑公式 | 支持 | 部分支持 |
| WPS Office（各版本） | 仅纯文本 | 视版本而定，不保证 | **支持（最可靠）** | 新版支持 LaTeX 输入 |
| 记事本 / 微信 / 飞书 | 纯文本 | 纯文本兜底 | 不适用 | 不适用 |

判断依据：Microsoft 官方文档《Microsoft 365 中的 LaTeX 支持》明确说明，LaTeX 通过 `CF_UNICODETEXT` / `CF_TEXT` 复制进 Office 时，**仅当文本被 `$...$`、`$$...$$`、`\(...\)`、`\[...\]` 或 `\begin{environment}...\end{environment}` 包裹才被识别为 LaTeX 并转成 Office Math**；否则作为普通文本插入。功能完整支持要求 Windows M365 2606（内部版本 20131.20000）/ Mac 16.110 及以上。

WPS 不能直接识别粘贴的 LaTeX 源码，但能打开标准 OOXML 的 `.docx`，其中的 `m:oMath` 是 Word 原生公式格式，WPS 会作为可编辑公式渲染。

## 2. 三条技术通道的原理

### 通道 A：带分隔符的 LaTeX 纯文本
适用于 M365 新版。输出 `$x^2$`（行内）或 `\[x^2\]`（独立成行）。用户复制后直接 Ctrl+V，Office 自动导入为 LaTeX 并转 OMML。
- 公式编辑器内用"插入 > 公式"再切换"LaTeX"输入格式时，不需要分隔符，但走的是手工流程，不符合"无需修改"。
- 未加分隔符时，Word 会插入普通文本；此时可选中它再执行"插入 > 公式"补救。

### 通道 B：Windows 剪贴板 `CF_HTML` + MathML 3
`clipboard_win.py` 同时写两条轨道：
- `HTML Format`（注册格式，CF_HTML）：片段中是 `<math xmlns="http://www.w3.org/1998/Math/MathML">...</math>`。Word 粘贴时优先读取 CF_HTML，并把 Presentation MathML 转成可编辑的 OMML 公式对象。
- `CF_UNICODETEXT`：带分隔符的 LaTeX，供 M365 与纯文本软件兜底。

CF_HTML 头部 `Version:0.9` 的 `StartHTML` / `EndHTML` / `StartFragment` / `EndFragment` 必须是 **UTF-8 字节偏移**，不是字符下标；含中文或希腊字母时用字符长度计算会截断。脚本已按字节计算并验证 `EndHTML == len(payload)`。

MathML 要求：`<math>` 根必须声明命名空间；不要带 `<semantics>` / `<annotation>`；`mfrac` 恰好 2 个内容节点、`msub`/`msup` 2 个、`msubsup` 3 个，超过一个节点时用 `<mrow>` 包裹；不要在剪贴板 MathML 里塞 OMML 的 `m:nor`、`m:rPr`（OneNote 会把 run 拆成普通文本）。

浏览器 Clipboard API 无法写 Word 的私有公式剪贴板格式，所以"复制富文本"类网页工具常丢公式；本机脚本通过 Win32 API 绕过这个限制。

### 通道 C：`.docx` 内的原生 OMML
`make_docx.py` 用 zipfile 手写最小 OOXML 包（`[Content_Types].xml`、`_rels/.rels`、`word/document.xml`、`word/styles.xml` 等），`word/document.xml` 中：
- 行内公式：`<m:oMath>` 与 `<w:r>` 并列放在 `<w:p>` 内；
- 独立公式：`<m:oMathPara>` 作为 `<w:p>` 子元素。

这是唯一对 WPS 与所有 Word 版本都确定的路径。用户打开 docx，选中公式 Ctrl+C，再 Ctrl+V 到目标文档，Word/WPS 会保留公式对象。

**关于 MathType**：MathType 公式在 Word 中是 OLE 复合对象（私有 MTEF 二进制），需要本机安装正版 MathType 并通过 COM 自动化生成，python-docx / pandoc / 本 skill 都写不出这种对象。已装 MathType 的用户可在 Word 里用"转换方程式"把 OMML 批量转成 MathType 对象。

## 3. 交付决策树

```
目标软件是否确定？
├─ Microsoft 365 新版 → --pasteable（最快），复杂公式可加 --clipboard
├─ Word（Windows，版本未知）→ --clipboard，同时给 --docx 兜底
├─ WPS / 老版 Word → --docx（必须）
└─ 不确定 → --docx + --clipboard 一起给

输入是整段文字（含多个公式/表格/标题）？
└─ --file INPUT --docx OUT.docx（只用 docx 通道；--clipboard 仅支持单公式）
```

## 4. 官方不支持 / 有损转换的命令

**不支持，导入时显示为字面文本**（发现后必须改写）：
`\smash` `\ensuremath` `\mathnormal` `\mathord` `\mathbin` `\mathopen` `\mathclose` `\mathpunct` `\mathinner` `\strut` `\mathstrut` `\rule` `\raisebox` `\above` `\overwithdelims` `\atopwithdelims` `\abovewithdelims` `\let` `\providecommand` `\edef` `\DeclareMathOperator` `\sideset` `\intertext` `\shortintertext` `\shoveleft` `\shoveright` `\hdotsfor` `\xleftrightarrow` `\xhookleftarrow` `\xhookrightarrow` `\xmapsto` `\nobreakdash` `\displaybreak` `\numberwithin` `\raisetag` `\sout` `\uline` `\uuline` `\underbracket` `\overbracket` `\prescript` `\coloneqq` `\eqqcolon` `\dv` `\pdv` `\braket` `\SI` `\tensor` `\cancel` `\bcancel` `\xcancel`。

**解析但静默丢弃**：`\tag` `\label` `\notag` `\ref` `\eqref` `\nonumber`。

**保真度损失**：
- `\dfrac` / `\tfrac` 与 `\frac` 完全相同；`\dbinom` / `\tbinom` 与 `\binom` 相同；`\cfrac[l]` / `\cfrac[r]` 丢失对齐。
- `\big` 系列只产生自动调整大小的 Office Math 分隔符，不保留尺寸等级。
- `\mathcal` / `\cal` 仅支持大写字母；`\mathscr` 与 `\mathcal` 相同。
- `\begin{smallmatrix}` 与 `matrix` 相同；数组列对齐在 PowerPoint/Excel 中不支持。
- `\displaystyle` `\textstyle` `\scriptstyle` `\scriptscriptstyle` 与字号命令不影响 OMML。
- 颜色保存在 OMML 中，但导出回 LaTeX 时丢失。
- `\begin{align}` 类环境生成方程数组，保留对齐点但视觉布局可能与 LaTeX 不同。
- `\overparen` / `\underparen` 会以 `\overbrace` / `\underbrace` 形式构建。
- 负间距（`\!`、`\mskip -3mu`）映射为 U+200B 零宽空格，OMML 无负宽度空格字符。

**宏**：支持 `\newcommand` `\renewcommand` `\def`（最多 9 参数、500 次展开、全局作用域、无可选参数），但建议展开为等价表达式以避免歧义。

## 5. 故障排查

| 现象 | 原因 | 处理 |
|---|---|---|
| 粘贴后是 `\frac{a}{b}` 源码 | 缺 LaTeX 分隔符，或 Word/WPS 版本不支持 LaTeX 导入 | 改用 `--clipboard` 或 `--docx` |
| 粘贴后是 `x2+y2` 压平的文字 | 来自 PDF/AI 回答的线性文本，没有结构 | 先归一化为 LaTeX 再转换 |
| 公式显示为方框或空白 | 粘贴时选了"只保留文本"，或缺少 Cambria Math 字体 | 选"保留源格式"；安装/修复 Cambria Math |
| 公式变成图片 | 从网页/截图复制得到的是图像 | 用本 skill 重新生成，不复制图片 |
| 少数符号不对 | 冷门 LaTeX 命令不在导入子集内 | 运行 `--check`，换成等价 Unicode 或标准命令 |
| WPS 中公式不能编辑 | 打开的是图片型公式或 MathType 对象 | 用 `--docx` 生成 OMML 公式 |
| 剪贴板写入失败 | 其它程序占用剪贴板、非 Windows 系统 | 脚本已重试 8 次；仍失败则退回 `--docx` |
| 多行 align 布局错位 | OMML 方程数组与 LaTeX 排版规则不同 | 拆成多个独立公式，或改用 `cases` / `matrix` |
| docx 打开报"文件损坏" | OOXML 包不完整 | 用 `scripts/make_docx.py` 的 `verify_docx` 检查；本 skill 生成的包已含全部必需部件 |

## 6. 验收清单

1. 归一化的 LaTeX 通过 `--check`，无 `error` 级问题。
2. 产出的 `oMath_count` 与输入公式条数一致。
3. 用 pandoc 或其它 OOXML 读取器打开 `.docx`，公式能被还原成 LaTeX（本 skill 已用 pandoc 回归验证）。
4. 剪贴板通道读回时，`HTML Format` 轨道含 `<math xmlns="http://www.w3.org/1998/Math/MathML">`，`CF_UNICODETEXT` 轨道含带分隔符的 LaTeX。
5. 交付给用户时明确说明粘贴动作与目标软件。
