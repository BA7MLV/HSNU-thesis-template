%% =====================================================================
%%  hstc-thesis.cls
%%  韩山师范学院本科毕业论文 LaTeX 文档类
%%
%%  依据：韩山师范学院本科毕业论文撰写规范
%%  编译：xelatex 编译 2~3 次（含目录）
%%  用法见 main.tex 与 ../README.md
%% =====================================================================
\NeedsTeXFormat{LaTeX2e}
\ProvidesClass{hstc-thesis}
  [2026/05/01 v1.0 Hanshan Normal University undergraduate thesis class]

%% 默认用本仓库的字体配置，仍允许显式选择其他 CTeX fontset。
\newif\ifhstc@strictfonts
\DeclareOption{strictfonts}{\hstc@strictfontstrue}
\PassOptionsToClass{fontset=hstc}{ctexart}
\DeclareOption*{\PassOptionsToClass{\CurrentOption}{ctexart}}
\ProcessOptions*\relax

\newcommand{\hstc@missingfont}[2]{%
  \ifhstc@strictfonts
    \ClassError{hstc-thesis}{Required font '#1' not found}%
      {Install the licensed original font. Remove strictfonts only for drafts.}%
  \else
    \ClassWarningNoLine{hstc-thesis}{Font '#1' not found; using '#2' for preview}%
  \fi}

\LoadClass[UTF8,a4paper,zihao=-4,scheme=chinese]{ctexart}

\ifhstc@strictfonts
  \@ifundefined{hstc@fontsetloaded}{%
    \ClassError{hstc-thesis}{strictfonts requires fontset=hstc}%
      {Remove the fontset override to check the school fonts.}}{}%
  \tracinglostchars=3\relax % 交稿模式不允许静默漏字
\fi

%% 与 Word 一致；包括封面英文题目、英文摘要和关键词。数学字体不改。
\RequirePackage{fontspec}
\IfFontExistsTF{Times New Roman}{%
  \setmainfont{Times New Roman}%
}{%
  \hstc@missingfont{Times New Roman}{TeX Gyre Termes}%
  \setmainfont{texgyretermes-regular.otf}[
    BoldFont=texgyretermes-bold.otf,
    ItalicFont=texgyretermes-italic.otf,
    BoldItalicFont=texgyretermes-bolditalic.otf]%
}

%% ---------------------------------------------------------------------
%% 1. 页面设置：A4 纵向，上/下 2.5cm，左 3cm，右 2cm，装订线在左
%% ---------------------------------------------------------------------
\RequirePackage[a4paper,top=2.5cm,bottom=2.5cm,left=3cm,right=2cm]{geometry}

%% ---------------------------------------------------------------------
%% 2. 行距：多倍行距，1.25
%% ---------------------------------------------------------------------
\renewcommand{\baselinestretch}{1.25}

%% ---------------------------------------------------------------------
%% 3. 宏包
%% ---------------------------------------------------------------------
\RequirePackage{graphicx}
\RequirePackage{amsmath}
\RequirePackage{amssymb}
\RequirePackage{booktabs}
\RequirePackage{array}
\RequirePackage{tabularx}
\RequirePackage{caption}
\RequirePackage{titletoc}
\RequirePackage{hyperref}
\hypersetup{
  hidelinks,
  bookmarksnumbered   = true,
  bookmarksopen       = true,
  bookmarksdepth      = 3,
  pdfsubject          = {韩山师范学院本科毕业论文},
  pdfcreator          = {XeLaTeX}
}

\makeatletter

%% 带圈数字 ①—⑩（U+2460—U+24FF）默认按西文处理，会落到拉丁字体上而缺字，
%% 这里划入 CJK 字符类，正文与脚注标记都用中文字体的带圈数字。
\@ifundefined{xeCJKDeclareCharClass}{}{%
  \xeCJKDeclareCharClass{CJK}{"2460->"24FF}}

%% ---------------------------------------------------------------------
%% 4. 标题层次：1. / 1.1 / 1.1.1 / 1.1.1.1，各层单独占行、顶格
%% ---------------------------------------------------------------------
\newcommand{\hstcheadingformat}{\zihao{-4}\heiti\raggedright}
\newcommand{\hstcaftername}{\hspace{1em}}

\ctexset{
  section = {
    name      = {,},
    number    = \arabic{section}.,
    format    = \hstcheadingformat,
    aftername = \hstcaftername,
    beforeskip = 0.6ex plus 0.1ex minus 0.1ex,
    afterskip  = 0.6ex plus 0.1ex minus 0.1ex,
  },
  subsection = {
    name      = {,},
    number    = \arabic{section}.\arabic{subsection},
    format    = \hstcheadingformat,
    aftername = \hstcaftername,
    beforeskip = 0.5ex plus 0.1ex minus 0.1ex,
    afterskip  = 0.5ex plus 0.1ex minus 0.1ex,
  },
  subsubsection = {
    name      = {,},
    number    = \arabic{section}.\arabic{subsection}.\arabic{subsubsection},
    format    = \hstcheadingformat,
    aftername = \hstcaftername,
    beforeskip = 0.5ex plus 0.1ex minus 0.1ex,
    afterskip  = 0.5ex plus 0.1ex minus 0.1ex,
  },
}

%% 四级标题 1.1.1.1
%% 注意：ctex 给 \@startsection 打了补丁，会去取 \CTEX@<标题名>@numbering、
%% \CTEX@runin、\CTEX@afterindent 等内部宏；而 ctex 并不认识 subsubsubsection
%% 这一级（源码里没有该名字），直接用 \@startsection 就会报
%% “Missing number, treated as zero <to be read again> \CTEX@afterindent”。
%% 因此这里手工排版该级标题：单独占行、顶格、编号 + 空一格 + 标题，不进目录。
\@ifundefined{c@subsubsubsection}
  {\newcounter{subsubsubsection}[subsubsection]}{}
\renewcommand{\thesubsubsubsection}%
  {\thesubsubsection.\arabic{subsubsubsection}}
\newcommand{\subsubsubsection}[1]{%
  \par\addvspace{0.6ex}%
  \refstepcounter{subsubsubsection}%
  \noindent{\hstcheadingformat\thesubsubsubsection\hspace{1em}#1}%
  \par\nobreak\addvspace{0.4ex}%
  \@afterindentfalse\@afterheading}

%% 四级标题层次全部编号；目录只排到二级标题
\setcounter{secnumdepth}{4}
%% 目录只列一、二级标题：article 类中 section 是第 1 级，故 tocdepth=2
\setcounter{tocdepth}{2}

%% ---------------------------------------------------------------------
%% 5. 正文：小四号宋体，首行缩进两字符
%% ---------------------------------------------------------------------
\setlength{\parindent}{2em}

%% ---------------------------------------------------------------------
%% 6. 图表题注：五号宋体
%%   图：图下方居中，“图1  图名”； 表：表上方，“表1  表名”
%% ---------------------------------------------------------------------
\DeclareCaptionFont{hstcw}{\zihao{5}}
%% 规范式样：编号与名称之间不留空格，如“图1”“表1”
\DeclareCaptionLabelFormat{hstc}{#1#2}
\captionsetup{
  font           = hstcw,
  labelfont      = hstcw,
  labelformat    = hstc,
  labelsep       = space,
  skip           = 4pt,
  justification  = centering,
}
\captionsetup[table]{
  position       = top,
  name           = 表,
  justification  = centering,
}
\captionsetup[figure]{
  position       = bottom,
  name           = 图,
  justification  = centering,
}
\renewcommand{\thetable}{\arabic{table}}
\renewcommand{\thefigure}{\arabic{figure}}
\renewcommand{\theequation}{\arabic{equation}}

%% 三线表：上下端线 1.5 磅，表头线 0.5 磅，左右不封口
\setlength{\heavyrulewidth}{1.5pt}
\setlength{\lightrulewidth}{0.5pt}

%% 需要“表号居左、表名居中、计量单位居右”的三段式表头时使用：
%%   \hstctablehead[计量单位：人]{2026 届各专业毕业生人数统计表}
%% 省略方括号中的计量单位时只排“表号 + 表名”。
\newcommand{\hstctablehead}[2][\@empty]{%
  \par\refstepcounter{table}%
  \noindent\makebox[\linewidth][s]{%
    \zihao{5}表\thetable\hfill \zihao{5}#2\hfill \zihao{5}#1}%
  \par}

%% ---------------------------------------------------------------------
%% 7. 注释：页末注，带圈阿拉伯数字，注文小五号宋体
%% ---------------------------------------------------------------------
\newcommand{\hstc@circled}[1]{%
  \ifcase#1\or ①\or ②\or ③\or ④\or ⑤\or ⑥\or ⑦\or ⑧\or ⑨\or ⑩\fi}
\renewcommand{\thefootnote}{\hstc@circled{\value{footnote}}}
\renewcommand{\footnotesize}{\fontsize{9pt}{11pt}\selectfont}
\setlength{\skip\footins}{1.2\baselineskip}

%% ---------------------------------------------------------------------
%% 8. 目录：黑体小二，只列一、二级标题及后置部分
%% ---------------------------------------------------------------------
\titlecontents{section}
  [0pt]
  {\zihao{-4}\songti}
  {\contentslabel{2.2em}}
  {\hspace*{-2.2em}}
  {\titlerule*[0.5em]{.}（\contentspage）}
\titlecontents{subsection}
  [2.2em]
  {\zihao{-4}\songti}
  {\contentslabel{2.6em}}
  {\hspace*{-2.6em}}
  {\titlerule*[0.5em]{.}（\contentspage）}

\newcommand{\hstccontents}{%
  \clearpage
  \thispagestyle{empty}%
  \begin{center}
    {\zihao{-2}\heiti 目\quad 录}
  \end{center}%
  \vspace{0.8ex}%
  \@starttoc{toc}%
}

%% ---------------------------------------------------------------------
%% 9. 封面信息接口
%% ---------------------------------------------------------------------
\newcommand{\hstc@titlezh}{}
\newcommand{\hstc@subtitle}{}
\newcommand{\hstc@titleen}{}
\newcommand{\hstc@year}{}
\newcommand{\hstc@college}{}
\newcommand{\hstc@major}{}
\newcommand{\hstc@class}{}
\newcommand{\hstc@author}{}
\newcommand{\hstc@studentid}{}
\newcommand{\hstc@supervisor}{}
\newcommand{\hstc@signature}{}
\newcommand{\hstc@signdate}{}

\newcommand{\hstctitlezh}[1]{\renewcommand{\hstc@titlezh}{#1}}
\newcommand{\hstcsubtitle}[1]{\renewcommand{\hstc@subtitle}{#1}}
\newcommand{\hstctitleen}[1]{\renewcommand{\hstc@titleen}{#1}}
\newcommand{\hstcyear}[1]{\renewcommand{\hstc@year}{#1}}
\newcommand{\hstccollege}[1]{\renewcommand{\hstc@college}{#1}}
\newcommand{\hstcmajor}[1]{\renewcommand{\hstc@major}{#1}}
\newcommand{\hstcclass}[1]{\renewcommand{\hstc@class}{#1}}
\newcommand{\hstcauthor}[1]{\renewcommand{\hstc@author}{#1}}
\newcommand{\hstcstudentid}[1]{\renewcommand{\hstc@studentid}{#1}}
\newcommand{\hstcsupervisor}[1]{\renewcommand{\hstc@supervisor}{#1}}
\newcommand{\hstcsignature}[1]{\renewcommand{\hstc@signature}{#1}}
\newcommand{\hstcsigndate}[1]{\renewcommand{\hstc@signdate}{#1}}

%% ---------------------------------------------------------------------
%% 10. 封面：标题黑体三号加粗（副标题黑体小三），英文题目 Times New Roman 四号
%% ---------------------------------------------------------------------
\newcommand{\hstccoverfield}[2]{%
  {\zihao{3}\heiti\bfseries #1}\hspace{0.8em}%
  {\zihao{3}\heiti\bfseries #2}\par}

\newcommand{\hstcmakecover}{%
  \begin{titlepage}
    \thispagestyle{empty}%
    \centering
    %% OA 封面式样：校名 26 磅加粗，论文类型 36 磅，届别 26 磅。
    \vspace*{0.6cm}
    \begingroup
      \setlength{\baselineskip}{49bp}%
      {\fontsize{26bp}{49bp}\selectfont\heiti\bfseries
       韩\enspace 山\enspace 师\enspace 范\enspace 学\enspace 院}\par
      {\fontsize{36bp}{49bp}\selectfont\heiti\mdseries
       学\enspace 生\enspace 毕\enspace 业\enspace 论\enspace 文}\par
      {\fontsize{26bp}{49bp}\selectfont\heiti\mdseries
       \xeCJKsetup{CJKecglue=\hskip0pt\relax}% 届别内不插入中西文间距
       （\hstc@year{}届）}\par
    \endgroup
    \vspace{3cm}

    {\zihao{3}\heiti\bfseries 题目（中文）\hspace{1em}\hstc@titlezh\par}
    \vspace{0.4cm}
    \ifx\hstc@subtitle\@empty
    \else
      {\zihao{-3}\heiti\bfseries \hspace{7.2em}\hstc@subtitle\par}
      \vspace{0.4cm}
    \fi
    {\zihao{4}\rmfamily
     （英文）\hstc@titleen\par}

    \vspace{1.8cm}
    %% 每行信息整体相对版心居中；双字段仍排在同一行。
    \begin{tabular}{@{}c@{}}
      \hstccoverfield{学\hspace{1em}院：}{\hstc@college} \\[0.9em]
      \hstccoverfield{专\hspace{1em}业：}{\hstc@major}%
      \hspace{2em}\hstccoverfield{班\hspace{1em}级：}{\hstc@class} \\[0.9em]
      \hstccoverfield{姓\hspace{1em}名：}{\hstc@author}%
      \hspace{2em}\hstccoverfield{学\hspace{1em}号：}{\hstc@studentid} \\[0.9em]
      \hstccoverfield{指导教师：}{\hstc@supervisor} \\
    \end{tabular}

    \vfill
    {\zihao{3}\heiti\bfseries 韩山师范学院教务部制\par}
    \vspace{0.6cm}
  \end{titlepage}%
}

%% ---------------------------------------------------------------------
%% 11. 诚信声明：标题楷体二号，内容楷体小三号
%% ---------------------------------------------------------------------
\newcommand{\hstcmakedeclaration}{%
  \clearpage
  \thispagestyle{empty}%
  \begin{center}
    {\zihao{2}\kaishu 诚\hspace{0.3em}信\hspace{0.3em}声\hspace{0.3em}明\par}
  \end{center}
  \vspace{1.2cm}
  {\zihao{-3}\kaishu\setlength{\parindent}{2em}%
   我声明，所呈交的毕业论文是本人在老师指导下进行的研究工作及取得的研究成果。
   据我查证，除了文中特别加以标注和致谢的地方外，论文中不包含其他人已经发表或撰写
   过的研究成果，我承诺，论文中的所有内容均真实、可信。\par}
  \vspace{3cm}
  \begin{flushright}
    {\zihao{-3}\kaishu
     毕业论文作者签名：\hstc@signature\hspace{1.5em}%
     签名日期：\hstc@signdate\par}
  \end{flushright}
}

%% ---------------------------------------------------------------------
%% 12. 中文摘要：四号宋体，“摘要”前缩进两字符，回行顶格
%% ---------------------------------------------------------------------
\newcommand{\hstcabstract}[2]{%
  \clearpage
  \thispagestyle{empty}%
  \begingroup
  \zihao{4}\songti
  \setlength{\parindent}{0pt}%
  \noindent\hspace{2em}摘要：#1\par
  \vspace{1.2\baselineskip}
  \noindent\hspace{2em}关键词：#2\par
  \endgroup
}

%% 英文摘要：四号 Times New Roman
\newcommand{\hstcabstracten}[2]{%
  \clearpage
  \thispagestyle{empty}%
  \begingroup
  \zihao{4}\rmfamily
  \setlength{\parindent}{0pt}%
  \noindent\hspace{2em}Abstract：#1\par
  \vspace{1.2\baselineskip}
  \noindent\hspace{2em}Key words:#2\par
  \endgroup
}

%% ---------------------------------------------------------------------
%% 13. 正文首页标题：宋体小二，副标题宋体三号
%% ---------------------------------------------------------------------
\newcommand{\hstcmaketitlebody}{%
  \begingroup
  \centering
  {\zihao{-2}\songti\hstc@titlezh\par}
  \ifx\hstc@subtitle\@empty
  \else
    \vspace{0.3em}
    {\zihao{3}\songti\hstc@subtitle\par}
  \fi
  \par\endgroup
  \vspace{0.8\baselineskip}%
  \par
}

%% ---------------------------------------------------------------------
%% 14. 参考文献、附录、致谢
%% ---------------------------------------------------------------------
\newcommand{\hstcreferenceheading}{%
  \clearpage
  \phantomsection
  \addcontentsline{toc}{section}{参考文献}%
  \noindent{\zihao{-4}\heiti\bfseries 参考文献}\par
  \vspace{0.4ex}%
  \begingroup
  \zihao{-4}\songti
  \setlength{\parindent}{0pt}%
  \setlength{\parskip}{0pt}%
}
\newcommand{\hstcreferenceend}{\par\endgroup}

%% 单条参考文献：[序号] 内容
\newcommand{\hstcref}[1]{%
  \par\noindent\hangindent=2.2em\hangafter=1 #1\par}

\newcommand{\hstcappendixheading}[1]{%
  \clearpage
  \phantomsection
  \addcontentsline{toc}{section}{#1}%
  \begin{center}
    {\zihao{-2}\heiti\bfseries #1\par}
  \end{center}
  \vspace{0.6ex}%
}

%% 附录项目：项目名称四号黑体加粗、左顶格；
%% 另起一行缩进两字符，小四号宋体标注序号与题名（规范三·（五））
\newcommand{\hstcappendixtitle}[2]{%
  \par\noindent{\zihao{4}\heiti\bfseries #1}\par
  \noindent\hspace{2em}{\zihao{-4}\songti #2}\par}

\newcommand{\hstcacknowledgement}{%
  \clearpage
  \phantomsection
  \addcontentsline{toc}{section}{致谢}%
  \begin{center}
    {\zihao{-2}\heiti\bfseries 致谢\par}
  \end{center}
  \vspace{0.6ex}%
  \zihao{-4}\songti\par
}

%% ---------------------------------------------------------------------
%% 15. 正文页码：从 1 开始，页面底端居中
%% ---------------------------------------------------------------------
\newcommand{\hstcbodybegin}{%
  \clearpage
  \pagenumbering{arabic}%
  \pagestyle{plain}%
}

\makeatother

\endinput
