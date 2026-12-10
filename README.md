# 韩山师范学院本科毕业论文模板

按《韩山师范学院本科毕业论文撰写规范》做的两套模板，内容是同一篇示例论文
（《基于深度学习的中文文本情感分析方法研究》），把文字换成自己的即可。

| 模板 | 位置 | 说明 |
| --- | --- | --- |
| LaTeX | `latex/` | `hstc-thesis.cls` + `main.tex` + `chapters/`，用 **XeLaTeX** 编译 |
| Word | `word/hstc-thesis-template.docx` | 样式、页边距、页码、三线表、脚注都已排好 |

示例 PDF 见 `preview/main.pdf`。最新预览和实际嵌入的字体清单见 GitHub Actions；CI 预览使用开源替代字体，不作为交稿版本。

```
latex/
├── hstc-thesis.cls          页面、字体、标题层次、封面、摘要、目录、参考文献等
├── ctex-fontset-hstc.def    中文原字体检测与预览字体映射
├── main.tex                 填写论文信息、摘要、关键词，\input 各章
└── chapters/01…05.tex       五章示例：四级标题、①②分项、公式、三线表、插图、页末注

word/hstc-thesis-template.docx
build/build_docx.py          Word 模板生成脚本
build/check_latex.py         LaTeX 静态校验（括号、环境、宏参数）
ci/70-hstc-fonts.conf         CI 用：Word 转 PDF 的替代字体映射
```

## 一、LaTeX

```bash
cd latex
xelatex main.tex
xelatex main.tex        # 目录与交叉引用需要第二遍
```

默认优先使用系统已安装的 **宋体（SimSun）、黑体（SimHei）、楷体_GB2312 和 Times New Roman**。
未安装时，编译日志会逐项提示替代字体；无需改模板即可生成预览。最小安装的 TeX Live 如果缺少依赖，请安装 `ctex`、`fandol`、`tex-gyre`、`titlesec` 等所需宏包或字体包。

交稿时请先通过授权渠道安装上述字体，再将 `main.tex` 的文档类改为：

```latex
\documentclass[strictfonts]{hstc-thesis}
```

用 `xelatex -halt-on-error main.tex` 编译两遍。缺少原字体或有字符无法排印时会报错；普通「楷体（KaiTi）」也不等于「楷体_GB2312」。以往的 `fontset=windows`、`fontset=mac`、`fontset=fandol` 仍可显式使用，但不要与 `strictfonts` 混用。

仓库不分发专有字体文件。两套模板的 CI 预览使用明确面向简体中文的 Noto Serif CJK SC、Noto Sans CJK SC 和文鼎简体楷体（AR PL KaitiM GB）；西文分别使用 TeX Gyre Termes 和 Liberation Serif。LaTeX 优先建议安装 Noto 的独立简体 `OTF`（非多地区集合），也可使用系统 `SC` 字族或 TeX Live 的 Fandol 预览。可用 `pdffonts main.pdf` 查看导出 PDF 实际嵌入的字体，而不只看模板声明的字体名。除特殊需要，论文文字使用简体中文。

论文信息集中填在 `main.tex` 顶部，封面与正文标题自动生成：

```latex
\hstcyear{2026}
\hstctitlezh{……}  \hstcsubtitle{——……}  \hstctitleen{……}
\hstccollege{……}  \hstcmajor{……}  \hstcclass{……}
\hstcauthor{……}   \hstcstudentid{……}  \hstcsupervisor{……}
\hstcsignature{……} \hstcsigndate{……}
```

常用命令：

| 用途 | 命令 |
| --- | --- |
| 一～四级标题 | `\section{}` `\subsection{}` `\subsubsection{}` `\subsubsubsection{}` |
| 页末注（①②③） | `\footnote{注文}` |
| 编号公式 | `\begin{equation} … \label{eq:x} \end{equation}`，引用 `式~\eqref{eq:x}` |
| 三线表 | `booktabs`：`\toprule[1.5pt]` `\midrule` `\bottomrule[1.5pt]` |
| 表号左／表名中／单位右 | `\hstctablehead[计量单位：人]{表名}`，省略方括号则只有表号与表名 |
| 插图 | `\begin{figure}…\includegraphics…\caption{…}\end{figure}` |
| 参考文献条目 | `\hstcref{[1] 作者. 篇名[M]. 出版地: 出版社, 年. 页码.}` |
| 附录 / 致谢 | `\hstcappendixheading{附录}` + `\hstcappendixtitle{附 录 A}{题名}` / `\hstcacknowledgement` |

## 二、Word

1. 打开文档，`Ctrl+A` 后 `F9`（或允许更新域），目录按正文标题生成。
2. 改封面各项与摘要、关键词。
3. 用「开始 → 样式」写字，不要手工调字号：`正文`（小四宋体、首行缩进两字、1.25 倍行距）、
   `标题 1`～`标题 4`（小四黑体、顶格）、`图表题注`（五号宋体居中）、
   `参考文献条目`（小四宋体、悬挂缩进）。
4. 注释：`引用 → 插入脚注`，在「自定义标记」里填 ①、②、③（Word 没有带圈自动编号）。
5. 表格是三线表，复制后套用 `表格文字` 样式；表题在表上方、图题在图下方。
6. 页码已设「正文起 1、页面底端居中」，前置部分不编页码；增删分节后检查页脚是否
   「链接到前一节」。

Word 的东亚正文和主题语言均设为简体中文（中国大陆），样式保留学校要求的字体：诚信声明用「楷体_GB2312」，封面英文题目、英文摘要和关键词用四号 Times New Roman。`.docx` 不嵌入字体；交稿前请安装原字体，并核对导出的 PDF 是否发生替换。

改内容后重新生成 docx：

```bash
pip install python-docx
python3 build/build_docx.py
```

## 三、与规范的对应

| 规范要求 | 实现 |
| --- | --- |
| A4 纵向，上/下 2.5cm、左 3cm、右 2cm | `geometry` 选项、Word 节页面设置 |
| 多倍行距 1.25、正文小四宋体通栏 | `\baselinestretch{1.25}`、`Normal`/`正文` 样式 |
| 页码自正文起、底端居中 1,2,3 | `\pagenumbering{arabic}`、正文节 `PAGE` 域 + `pgNumType start=1` |
| 封面：中文题黑体三号加粗、英文题 Times New Roman 四号 | `\hstcmakecover`、封面各样式 |
| 诚信声明：楷体_GB2312 二号标题、小三正文 | `\hstcmakedeclaration`、Word 的 `声明标题`/`声明正文` |
| 摘要/关键词四号宋体缩进两字、关键词空一行；Abstract 四号 Times New Roman | `\hstcabstract` / `\hstcabstracten` |
| 目录：黑体小二，只列一、二级标题，页码带（） | `tocdepth=2`、`TOC \o "1-2"`（Word 域无法加括号） |
| 正文标题宋体小二、副标题三号 | `\hstcmaketitlebody`、`论文题目` 样式 |
| 四级标题 1. / 1.1 / 1.1.1 / 1.1.1.1 顶格单独占行 | `secnumdepth=4`、`Heading 1`～`4` |
| 公式居中、编号「（1）」靠右 | `equation`、`公式` 样式 + 制表位 |
| 三线表上下 1.5 磅、表头 0.5 磅、左右不封口 | `booktabs` 线宽、单元格边框 12/4/12 |
| 图题「图1 ××图」五号宋体居中在图下，编号与名称间不留空格 | `captionsetup`、`图表题注` 样式 |
| 页末注、带圈数字、小五宋体 | `\footnote` + ①—⑩、脚注 `sz 18` |
| 参考文献小四黑体加粗左对齐，条目小四宋体 | `\hstcreferenceheading`、`参考文献标题`/`参考文献条目` |
| 附录小二黑体加粗居中；项目名四号黑体加粗顶格 | `\hstcappendixheading`、`附录标题`/`附录项目` |
| 致谢小二黑体加粗居中，内容小四宋体 | `\hstcacknowledgement`、`致谢标题` |

## 四、可调项

* 各级标题字体规范未规定，模板取小四黑体：LaTeX 改 `\hstcheadingformat`，Word 改
  `标题 1`～`标题 4` 样式。
* 目录页码括号：LaTeX 已按式样排成「……（1）」；Word 的目录域不支持给页码加括号，
  需要的话用「引用 → 目录 → 自定义目录」后手工补。
* 英语专业按规范把中文摘要排在英文摘要之后：对调 `\hstcabstracten` 与 `\hstcabstract`。
