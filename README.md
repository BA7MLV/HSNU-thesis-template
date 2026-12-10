# 韩山师范学院本科毕业论文模板（LaTeX + Word）

依据《韩山师范学院本科毕业论文撰写规范》制作的两套示例模板：

| 模板 | 位置 | 说明 |
| --- | --- | --- |
| LaTeX | `latex/` | `hstc-thesis.cls` + `main.tex` + `chapters/`，用 **XeLaTeX** 编译 |
| Word | `word/韩山师范学院本科毕业论文模板.docx` | 已排好样式、页边距、页码、三线表、脚注，直接改内容即可 |

两套模板收录的是一篇完整的示例论文（虚构题目：《基于深度学习的中文文本情感分析
方法研究》），已演示：封面、诚信声明、中英文摘要与关键词、目录、四级标题层次、
分项层次（1）（2）与 ①②、公式编号、三线表、插图题注、页末注、参考文献、
附录、致谢。**把示例文字换成自己的内容即可。**

## 一、LaTeX 模板

```
latex/
├── hstc-thesis.cls            文档类：页面、字体、标题层次、封面、摘要、目录、参考文献等
├── main.tex                   主文件：填写论文信息、摘要、关键词，\input 各章
└── chapters/
    ├── 01-introduction.tex    第一章（含页末注示例）
    ├── 02-related-work.tex    第二章（含公式）
    ├── 03-method.tex          第三章（含三级/四级标题、插图）
    ├── 04-experiment.tex      第四章（含三线表、对比实验）
    └── 05-conclusion.tex      第五章
```

改完源码建议先跑一遍静态校验（无需 TeX，只需 `pip install pylatexenc`）：

```bash
python3 build/check_latex.py          # 校验括号、环境配对、自定义命令参数个数、\input 目标
```

编译（需要 TeX Live 2021 及以上，含 `ctex` 宏包）：

```bash
cd latex
xelatex main.tex
xelatex main.tex        # 目录与交叉引用需要第二遍
xelatex main.tex        # 稳定页码，第三遍可选
```

### 字体开关

`main.tex` 第一行的 `\documentclass[fontset=windows]{hstc-thesis}`：

* `fontset=windows`：Windows 的宋体、黑体、楷体（交稿打印用这个）
* `fontset=mac`：macOS 系统字体
* `fontset=fandol`：Linux 或无中文字体的环境，TeX Live 自带 Fandol 字体

### 论文信息

`main.tex` 顶部集中填写，封面与正文标题自动生成：

```latex
\hstcyear{2026}
\hstctitlezh{……}   \hstcsubtitle{——……}   \hstctitleen{……}
\hstccollege{……}   \hstcmajor{……}   \hstcclass{……}
\hstcauthor{……}    \hstcstudentid{……}   \hstcsupervisor{……}
\hstcsignature{……} \hstcsigndate{……}
```

### 常用排版命令

| 用途 | 命令 |
| --- | --- |
| 一级～四级标题 | `\section{}` `\subsection{}` `\subsubsection{}` `\subsubsubsection{}` |
| 页末注（①②③） | `\footnote{注文}` |
| 编号公式 | `\begin{equation} … \label{eq:x} \end{equation}`，正文引用 `式~\eqref{eq:x}` |
| 三线表 | `booktabs` 的 `\toprule[1.5pt]` `\midrule` `\bottomrule[1.5pt]` |
| 三段式表头（表号左／表名中／单位右） | `\hstctablehead[计量单位：人]{2026 届各专业毕业生人数统计表}` |
| 插图 | `\begin{figure}…\includegraphics…\caption{…}\end{figure}`（图题自动排在图下） |
| 参考文献条目 | `\hstcref{[1] 作者. 篇名[M]. 出版地: 出版社, 年. 页码.}` |
| 附录 | `\hstcappendixheading{附录}` + `\hstcappendixtitle{附录 A  ……}` |
| 致谢 | `\hstcacknowledgement` |

`\hstccontents` 生成的目录只排一、二级标题，与规范一致。

## 二、Word 模板

`word/韩山师范学院本科毕业论文模板.docx`

### 使用步骤

1. 用 Word 打开，按 `Ctrl+A` 后 `F9`（或“是”允许更新域），目录即按正文标题生成
   ——目录域已设为打开时更新，多数情况下会自动生成。
2. 改封面（学院、专业、班级、姓名、学号、指导教师、中英文题目）。
3. 用“开始 → 样式”里的样式写字，不要手工调字号：
   * `正文`：小四宋体、首行缩进两字符、1.25 倍行距
   * `Heading 1`～`Heading 4`（标题 1～标题 4）：小四黑体、顶格、单独占行
   * `论文题目` / `论文副标题`：宋体小二 / 宋体三号（正文首页用）
   * `图表题注`：五号宋体居中；`参考文献条目`：小四宋体、悬挂缩进
4. 注释：`引用 → 插入脚注`，在“自定义标记”里填 ①、②、③……（规范要求带圈数字，
   Word 无此自动编号格式）；注文已是小五号宋体。
5. 表格：三位线表已用「上下端线 1.5 磅、表头线 0.5 磅、左右不封口」做好，
   复制表格后套用 `表格文字` 样式；表题用 `图表题注`（表上方）、图题在图下方。
6. 页码：正文节已设“起始页码 1、页面底端居中”，前置部分（封面～目录）不编页码。
   若增删了分节，检查 `布局 → 页面设置 → 版式` 与页脚“链接到前一节”状态。

`build/build_docx.py` 是生成该文档的脚本，改内容后可重新生成：

```bash
pip install python-docx
python3 build/build_docx.py
```

## 三、与撰写规范的对应关系

| 规范要求 | LaTeX 实现 | Word 实现 |
| --- | --- | --- |
| A4 纵向，上/下 2.5cm、左 3cm、右 2cm | `geometry` 选项 | 节页面设置 |
| 多倍行距 1.25 | `\baselinestretch{1.25}` | `Normal` 样式行距 1.25 |
| 正文小四宋体、通栏 | `zihao=-4` + `宋体` | `正文` 样式（12 磅） |
| 页码自正文起、底端居中、1,2,3 | `\pagenumbering{arabic}` + `plain` | 正文节 `PAGE` 域、`pgNumType start=1` |
| 封面：标题黑体三号加粗、英文题目 Times New Roman 四号、教务部制 | `\hstcmakecover` | 封面各段样式 |
| 诚信声明：楷体二号标题、小三正文 | `\hstcmakedeclaration` | `声明标题`/`声明正文` |
| 摘要/关键词：四号宋体，缩进两字符，关键词空一行 | `\hstcabstract{}{}` | `摘要正文` 样式 |
| Abstract/Key words：四号 Times New Roman | `\hstcabstracten{}{}` | `英文摘要正文` 样式 |
| 目录：黑体小二，内容宋体小四，只到二级标题 | `\hstccontents` + `tocdepth=1` | 目录标题 + `TOC \o "1-2"` |
| 正文标题宋体小二、副标题三号、空一行进正文 | `\hstcmaketitlebody` | `论文题目`/`论文副标题` |
| 四级标题 1. / 1.1 / 1.1.1 / 1.1.1.1，顶格、单独占行 | `secnumdepth=4` + `\ctexset` | `Heading 1`～`Heading 4` |
| 分项层次（1）（2）…①②… | 直接输入 | 直接输入 |
| 公式居中、编号右侧「（1）」 | `equation` 环境 | `公式` 样式 + 居中/右对齐制表位 |
| 三线表：上下 1.5 磅、表头 0.5 磅、左右不封口 | `booktabs` 线宽设置 | 单元格边框（12/4/12） |
| 图题「图1 ××图」五号宋体居中在图下 | `caption`+`captionsetup` | `图表题注` 样式 |
| 页末注、带圈数字、小五宋体 | `\footnote` + `pifont` | 脚注 + 自定义标记 |
| 参考文献：小四黑体加粗左对齐；条目小四宋体 | `\hstcreferenceheading` + `\hstcref` | `参考文献标题`/`参考文献条目` |
| 附录：小二黑体加粗居中；项目名称四号黑体加粗顶格 | `\hstcappendixheading` | `附录标题`/`附录项目` |
| 致谢：小二黑体加粗居中，内容小四宋体 | `\hstcacknowledgement` | `致谢标题` |

## 四、可调项

* **标题字体**：规范未规定各级标题字体，模板取「小四黑体」。若要改成宋体加粗，
  LaTeX 改 `hstc-thesis.cls` 里的 `\hstcheadingformat`，Word 改 `Heading 1-4` 样式字体。
* **目录页码加括号**（式样里是「……（1）」）：LaTeX 在 `hstc-thesis.cls` 的
  `\titlecontents` 最后一组参数里把 `\contentspage` 改成带括号的形式即可；Word 目录
  域不支持，可手工改或用「引用 → 目录 → 自定义目录」。
* **英文专业**：按规范，中文摘要与关键词排在英文摘要之后，把 `main.tex` 里
  `\hstcabstracten` 与 `\hstcabstract` 的顺序对调；Word 里对调那两页即可。

## 五、校验状态

| 部分 | 结果 |
| --- | --- |
| LaTeX | ✅ **CI 真实编译通过**：`.github/workflows/latex.yml` 用 `xu-cheng/latex-action@v4` 跑 xelatex（TeX Live 2026 + Fandol 字体），产物 13 页、`main.pdf` 与 `main.log` 作为 artifact 上传 |
| LaTeX 内容核对 | 用 OCR 逐页核对：封面、诚信声明、中英文摘要、目录（一、二级标题 + 页码 1–8）、四级标题 `3.2.2.1`、页末注 ①、公式 (1)(2)(3)、三线表、图 1 题注、参考文献 6 条、附录 A/B、致谢 |
| Word | ⚠️ 只做 OOXML 结构校验（分节与页码域、`footnotes.xml` 部件与关系、`TOC1/TOC2` 样式 ID、页面尺寸与页边距、样式清单），尚未在 Word 中打开渲染 |
| 静态校验 | `build/check_latex.py`：括号/环境配对、43 个自定义命令的参数个数、`\input` 目标；并用 8 个注入错误的用例验证脚本本身会报错 |

### CI 怎么跑

```yaml
- run: sed -i 's/fontset=windows/fontset=fandol/' latex/main.tex
- uses: xu-cheng/latex-action@v4
  with: { working_directory: latex, root_file: main.tex, latexmk_use_xelatex: true }
```

CI 里没有宋体/黑体/楷体，所以把 `fontset=windows` 换成 `fontset=fandol`（TeX Live 自带），
本地交稿仍用 `fontset=windows`。`main.pdf`、`main.log` 在工作流页面可下载。

### 真编译暴露并已修掉的三个问题

1. **四级标题**：ctex 并不认识 `subsubsubsection` 这一级（其源码里没有该名字），但它给
   `\@startsection` 打了补丁，会去取 `\CTEX@<标题名>@numbering`、`\CTEX@runin`、
   `\CTEX@afterindent` 等内部宏，于是 6 个参数位全部读到未定义控制序列，报
   `Missing number, treated as zero`，写目录时再报 `Undefined control sequence`。
   现改为手工排版该级标题（`\refstepcounter` + 顶格 + 编号空格标题 + `\@afterheading`），
   不依赖 ctex 内部机制。
2. **目录缺二级标题**：article 类里 `section` 是第 1 级，`tocdepth=1` 只放行一级标题；
   规范要求列一、二级，故为 `tocdepth=2`。
3. **带圈数字缺字**：`Missing character: There is no ① (U+2460) in font [lmroman12-regular]`
   —— xeCJK 默认不把 ①—⑩ 当中文，落到了拉丁字体上。现用
   `\xeCJKDeclareCharClass{CJK}{"2460->"24FF}` 划入 CJK 字符类，脚注标记也改用中文字体
   里的 ①—⑩（不再用 pifont 的 `\ding`）。

## 六、使用提醒

* Word 目录是域，页数变化后需重新更新（`F9`）；脚注的带圈标记需在插入脚注时手工
  填写，Word 没有 ①②③ 的自动编号格式。
* `build/check_latex.py` 只查结构与接口，不查排版效果；字号、行距、页面参数以
  `hstc-thesis.cls` 与 docx 样式表里的数值为准。
