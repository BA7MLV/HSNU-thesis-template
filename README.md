# 韩山师范学院本科毕业论文模板

按《韩山师范学院本科毕业论文撰写规范》（学校 OA 附件「表十二」及其后附式样）做的 LaTeX、Word 两套模板。内容是一篇示例论文《基于深度学习的中文文本情感分析方法研究》，换成自己的文字即可。

- 示例 PDF：[`preview/main.pdf`](preview/main.pdf)
- 模板用字：**宋体、黑体、楷体_GB2312、Times New Roman**。仓库不分发专有字体文件，预览版 PDF 使用开源的等价字体（见[字体](#四字体与交稿检查)）。

## 目录

- [一、快速开始](#一快速开始)
- [二、LaTeX](#二latex)
- [三、Word](#三word)
- [四、字体与交稿检查](#四字体与交稿检查)
- [五、与规范的对应](#五与规范的对应)
- [六、可调项](#六可调项)
- [七、常见问题](#七常见问题)

```
HSNU-thesis-template/
├── latex/
│   ├── hstc-thesis.cls       页面、字体、标题层次、封面、摘要、目录、参考文献等
│   ├── ctex-fontset-hstc.def 原字体检测与预览字体映射
│   ├── main.tex              论文信息、摘要、关键词，\input 各章
│   └── chapters/01…05.tex    五章示例：四级标题、①②分项、公式、三线表、插图、页末注
├── word/
│   └── hstc-thesis-template.docx  样式、页边距、页码、三线表、脚注都已排好
├── preview/main.pdf          示例 PDF
├── build/
│   ├── build_docx.py         生成 Word 模板
│   └── check_latex.py        LaTeX 静态校验（括号、环境、宏参数）
└── ci/70-hstc-fonts.conf     CI 预览用的替代字体映射
```

## 一、快速开始

| 我想…… | 用这个 | 先做 |
| --- | --- | --- |
| 用 LaTeX 写 | `latex/main.tex` | 安装 XeLaTeX 和中文支持，然后编译两遍 |
| 用 Word 写 | `word/hstc-thesis-template.docx` | 打开后 `Ctrl+A`、`F9` 更新目录 |
| 只看看排出来什么样 | `preview/main.pdf` | 无需安装字体 |
| 交稿 | 任意一种 | 安装四款原字体，按[第四节](#四字体与交稿检查)核对 PDF |

## 二、LaTeX

编译（目录与交叉引用要第二遍）：

```bash
cd latex
xelatex main.tex
xelatex main.tex
```

论文信息集中填在 `main.tex` 顶部，封面、摘要、正文标题自动生成：

```latex
\hstcyear{2026}
\hstctitlezh{论文题目}   \hstcsubtitle{——副标题}   \hstctitleen{English Title}
\hstccollege{学院}       \hstcmajor{专业}          \hstcclass{班级}
\hstcauthor{姓名}        \hstcstudentid{学号}      \hstcsupervisor{指导教师}
\hstcsignature{签名}     \hstcsigndate{日期}
```

常用命令：

| 用途 | 写法 |
| --- | --- |
| 一～四级标题 | `\section{}`、`\subsection{}`、`\subsubsection{}`、`\subsubsubsection{}` |
| 页末注（①②③） | `\footnote{注文}` |
| 编号公式 | `\begin{equation} … \label{eq:x} \end{equation}`，正文引 `式~\eqref{eq:x}` |
| 三段式表头 | `\hstctablehead[计量单位：人]{表名}`；省略方括号只有表号与表名 |
| 三线表 | `booktabs`：`\toprule[1.5pt]`、`\midrule`（表头 0.5 磅）、`\bottomrule[1.5pt]` |
| 插图 | `\begin{figure}…\includegraphics…\caption{…}\end{figure}`，图题在图下 |
| 参考文献条目 | `\hstcref{[1] 作者. 篇名[M]. 出版地: 出版社, 年. 页码.}` |
| 附录项目 | `\hstcappendixheading{附录}`，再 `\hstcappendixtitle{附录 A}{题名}` |
| 致谢 | `\hstcacknowledgement` |

改模板时可以顺手跑一遍静态检查（需要 `pylatexenc`）：

```bash
pip install pylatexenc
python3 build/check_latex.py
```

## 三、Word

1. **生成目录**：打开文档，`Ctrl+A` 后按 `F9`，选「更新整个目录」。
2. **改封面与摘要**：直接改文字，字体和字号已随样式设好。
3. **写字用样式，别手调字号**：「开始 → 样式」里选 `正文`（小四宋体、首行缩进两字、1.25 倍行距）、`标题 1`～`标题 4`（小四黑体、顶格）、`图表题注`（五号宋体居中）、`参考文献条目`（小四宋体、悬挂缩进）。
4. **脚注**：`引用 → 插入脚注`，在「自定义标记」里填 ①、②、③；Word 没有带圈的自动编号。
5. **表格**：复制三线表示例，文字套用 `表格文字` 样式；表题在表上方，图题在图下方。
6. **页码**：「正文起 1、页面底端居中」，前置部分不编页码。增删分节后检查页脚是否仍「链接到前一节」。

文档的东亚语言设为简体中文（中国大陆）。`.docx` 不嵌入字体；交稿前安装原字体，再核对导出的 PDF。

改了内容后重新生成模板：

```bash
pip install python-docx
python3 build/build_docx.py
```

## 四、字体与交稿检查

规范指定四款字体，模板都按它们设好了：

| 字体 | 主要用在 | 从哪来 |
| --- | --- | --- |
| 宋体（SimSun） | 正文、正文首标题、中文摘要、目录条目 | Windows 自带；macOS 的「宋体-简」不是同一款 |
| 黑体（SimHei） | 封面中文题与填写项、目录标题等 | Windows；没有时在「设置 → 可选功能」添加「简体中文补充字体」 |
| 楷体_GB2312 | 诚信声明标题（二号）与正文（小三） | 需另外安装；Office 里的「楷体（KaiTi）」不是它 |
| Times New Roman | 封面英文题、英文摘要与关键词 | Windows 自带；macOS 可在「字体册」中启用 |

- **预览字体**：仓库和 CI 生成的 PDF 用 Noto Serif/Sans CJK SC、文鼎楷体（AR PL KaitiM GB）等开源字体，**只用于看版式，不是交稿版本**。
- **交稿前**：装齐四款原字体，再把 `main.tex` 的文档类改成 `\documentclass[strictfonts]{hstc-thesis}`，用 `xelatex -halt-on-error main.tex` 编译两遍。缺字体或有字排不出来会直接报错。
- **检查实际字体**：用 PDF 阅读器的「文档属性 → 字体」，或在命令行跑 `pdffonts main.pdf`，确认正文、封面、声明、英文摘要都没被替换。字体名可能显示为 `TimesNewRomanPSMT` 这类 PostScript 名，或带子集前缀。
- 除特殊需要，论文用简体中文。

Microsoft 的[字体再分发说明](https://learn.microsoft.com/zh-cn/typography/fonts/font-faq)区分「本机安装使用」「文档嵌入」和「公开分发字体文件」：能下载安装，不等于可以上传到公开仓库。所以本仓库只保留字体配置，不放 `.ttf`、`.otf` 等字库文件。

## 五、与规范的对应

| 规范要求 | LaTeX | Word |
| --- | --- | --- |
| A4 纵向；上/下 2.5 cm、左 3 cm、右 2 cm | `geometry` | 节页面设置 |
| 1.25 倍行距，正文小四宋体通栏 | `\baselinestretch{1.25}` | `Normal`/`正文` 样式 |
| 页码自正文起、底端居中 1, 2, 3 | `\pagenumbering{arabic}` | 正文节 `PAGE` 域 + 起始页码 1 |
| 封面：中文题黑体三号加粗，英文题 Times New Roman 四号 | `\hstcmakecover` | 封面各样式 |
| 诚信声明：楷体_GB2312 二号标题、小三正文 | `\hstcmakedeclaration` | `声明标题`/`声明正文` |
| 摘要/关键词四号宋体缩进两字、关键词空一行；Abstract 四号 Times New Roman | `\hstcabstract` / `\hstcabstracten` | 摘要各样式 |
| 目录：黑体小二，只列一、二级标题，页码带（） | `tocdepth=2` | `TOC \o "1-2"`，页码需手工补括号 |
| 正文标题宋体小二、副标题三号 | `\hstcmaketitlebody` | `论文题目` 样式 |
| 四级标题 1. / 1.1 / 1.1.1 / 1.1.1.1 顶格、单独占行 | `secnumdepth=4` | `标题 1`～`标题 4` |
| 公式居中、编号「（1）」靠右 | `equation` | `公式` 样式 + 制表位 |
| 三线表上下 1.5 磅、表头 0.5 磅、左右不封口 | `booktabs` 线宽 | 单元格边框 12/4/12 |
| 图题「图1 ××图」五号宋体居中在图下，编号与名称间不留空格 | `captionsetup` | `图表题注` 样式 |
| 页末注、带圈数字、小五宋体 | `\footnote` + ①—⑩ | 脚注 `sz 18` |
| 参考文献小四黑体加粗左对齐，条目小四宋体 | `\hstcreferenceheading` | `参考文献标题`/`参考文献条目` |
| 附录小二黑体加粗居中；项目名四号黑体加粗顶格 | `\hstcappendixheading` | `附录标题`/`附录项目` |
| 致谢小二黑体加粗居中，内容小四宋体 | `\hstcacknowledgement` | `致谢标题` |

## 六、可调项

- **各级标题字体**：规范没有规定，模板取小四黑体。LaTeX 改 `\hstcheadingformat`，Word 改 `标题 1`～`标题 4` 样式。
- **目录页码括号**：LaTeX 已排成「……（1）」；Word 的目录域不支持给页码加括号，需要的话用「引用 → 目录 → 自定义目录」后手工补。
- **英语专业**：规范要求英文摘要排在中文摘要之前，对调 `\hstcabstracten` 与 `\hstcabstract` 即可。
- **旧的字体选项**：`fontset=windows`、`fontset=mac`、`fontset=fandol` 仍可显式指定，但不能和 `strictfonts` 一起用。

## 七、常见问题

**编译报错说缺字体？** 这是预览模式在提醒你。装好原字体，或按提示换用开源字体；交稿必须用原字体。

**日志提示用了替代字体，PDF 却看起来正常？** 预览 PDF 本来就用替代字体，版式一致、字形不同。用 `pdffonts` 核对实际嵌入的字体。

**Word 打开后字体变成别的？** 本机没装对应字体，Word 会替换。装好后重新打开；导出 PDF 前再核对一次字体。

**改动需要重新生成预览 PDF 吗？** GitHub Actions 会编译两套模板并检查嵌入字体；仓库里的 `preview/main.pdf` 需要手动替换成新的样例。

**一个中文字排不出来（显示成方框）？** 当前字体没有这个字，常见于 GB2312 以外的生僻字。换成收录更全的字体，`strictfonts` 下会直接报错。

## 许可

示例文字与模板配置可自由修改使用。用到的开源字体（Fandol、Noto CJK、文鼎字体）遵循各自的许可；学校指定的四款字体请自行通过授权渠道获取。
