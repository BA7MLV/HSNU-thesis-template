# -*- coding: utf-8 -*-
"""LaTeX 源码静态校验（pylatexenc 解析 + 宏参数个数检查）。

用法：python3 build/check_latex.py
退出码：0 通过，1 有问题
"""

import glob
import os
import re
import sys

from pylatexenc.latexwalker import (LatexWalker, LatexWalkerError,
                                    LatexEnvironmentNode, LatexMacroNode,
                                    LatexGroupNode)

ROOT = (os.path.abspath(sys.argv[1]) if len(sys.argv) > 1
        else os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
CLS = os.path.join(ROOT, "latex", "hstc-thesis.cls")
FILES = [os.path.join(ROOT, "latex", "main.tex")] + sorted(
    glob.glob(os.path.join(ROOT, "latex", "chapters", "*.tex")))


def strip_comments(text):
    out = []
    for line in text.split("\n"):
        buf, i = "", 0
        while i < len(line):
            if line[i] == "\\" and i + 1 < len(line):
                buf += line[i:i + 2]
                i += 2
                continue
            if line[i] == "%":
                break
            buf += line[i]
            i += 1
        out.append(buf)
    return "\n".join(out)


def macro_defs(text):
    """从 .cls 中抽取 \\newcommand 的参数个数与可选参数。"""
    defs = {}
    pattern = re.compile(
        r"\\newcommand\s*\{\\([A-Za-z@]+)\}\s*"
        r"(?:\[(\d)\])?\s*(?:\[([^\]]*)\])?", re.S)
    for m in pattern.finditer(text):
        name, nargs, opt = m.group(1), m.group(2), m.group(3)
        defs[name] = (int(nargs) if nargs else 0, opt is not None)
    return defs


def check_file(path, defs, problems):
    raw = open(path, encoding="utf-8").read()
    text = strip_comments(raw)
    name = os.path.relpath(path, ROOT)

    # 1) 解析：括号/环境/数学模式是否配对
    walker = LatexWalker(text, tolerant_parsing=False)
    try:
        nodes, _, _ = walker.get_latex_nodes()
    except LatexWalkerError as exc:
        problems.append((name, "解析失败（多为花括号不配对）：%s" % exc))
        return

    # 2) 环境嵌套与同名配对
    def walk(node_list):
        for node in node_list:
            if isinstance(node, LatexEnvironmentNode):
                if node.envname not in KNOWN_ENVS:
                    problems.append((name, "未知环境 %s" % node.envname))
                walk(node.nodelist)
            elif isinstance(node, LatexMacroNode):
                if node.nodeargd and node.nodeargd.argnlist:
                    walk([a for a in node.nodeargd.argnlist if a is not None])
            elif isinstance(node, LatexGroupNode):
                walk(node.nodelist)

    KNOWN_ENVS = {
        "document", "figure", "table", "tabular", "tabularx", "equation",
        "titlepage", "center", "flushright", "verbatim", "itemize",
        "enumerate", "description", "abstract", "minipage",
    }
    walk(nodes)

    # 3) 自定义宏的参数个数
    for node in _iter_macros(nodes):
        mac = node.macroname
        if mac not in defs:
            continue
        nargs, has_opt = defs[mac]
        need = nargs - (1 if has_opt else 0)
        given = 0
        pos = node.pos + len(mac) + 1
        # 可选参数
        while pos < len(text) and text[pos] in " \t\n":
            pos += 1
        if has_opt and pos < len(text) and text[pos] == "[":
            end = _match_bracket(text, pos)
            if end is None:
                problems.append((name, "\\%s 的方括号参数未闭合" % mac))
                continue
            pos = end + 1
        # 必选参数
        while given < need:
            while pos < len(text) and text[pos] in " \t\n":
                pos += 1
            if pos < len(text) and text[pos] == "{":
                end = _match_brace(text, pos)
                if end is None:
                    problems.append((name, "\\%s 的第 %d 个参数未闭合"
                                     % (mac, given + 1)))
                    break
                pos = end + 1
                given += 1
            else:
                problems.append((name, "\\%s 需要 %d 个必选参数，只给了 %d 个"
                                 % (mac, need, given)))
                break

    # 4) 未定义的 \hstc... 命令
    used = set(re.findall(r"\\(hstc[A-Za-z]+)", text))
    unknown = sorted(u for u in used if u not in defs)
    if unknown:
        problems.append((name, "未定义的自定义命令：%s" % ", ".join(unknown)))

    # 5) \\input 目标存在
    for inc in re.findall(r"\\input\{([^}]+)\}", text):
        target = os.path.join(ROOT, "latex", inc)
        if not os.path.exists(target if target.endswith(".tex")
                              else target + ".tex"):
            problems.append((name, "\\input 目标不存在：%s" % inc))

    # 6) # 号只应出现在类文件的宏定义里
    if "#" in text:
        problems.append((name, "正文中出现了宏定义的 # 号"))


def _iter_macros(nodes):
    for node in nodes:
        if isinstance(node, LatexMacroNode):
            yield node
            if node.nodeargd and node.nodeargd.argnlist:
                for arg in node.nodeargd.argnlist:
                    if arg is not None:
                        yield from _iter_macros(getattr(arg, "nodelist", []))
        elif isinstance(node, LatexEnvironmentNode):
            yield from _iter_macros(node.nodelist)
        elif isinstance(node, LatexGroupNode):
            yield from _iter_macros(node.nodelist)


def _match_brace(text, pos):
    depth = 0
    i = pos
    while i < len(text):
        ch = text[i]
        if ch == "\\":
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return i
        i += 1
    return None


def _match_bracket(text, pos):
    depth_brace = 0
    i = pos + 1
    while i < len(text):
        ch = text[i]
        if ch == "\\":
            i += 2
            continue
        if ch == "{":
            depth_brace += 1
        elif ch == "}":
            depth_brace -= 1
        elif ch == "]" and depth_brace == 0:
            return i
        i += 1
    return None


def main():
    cls_text = strip_comments(open(CLS, encoding="utf-8").read())
    defs = macro_defs(cls_text)
    problems = []

    walker = LatexWalker(cls_text, tolerant_parsing=False)
    try:
        walker.get_latex_nodes()
    except LatexWalkerError as exc:
        problems.append(("latex/hstc-thesis.cls", "解析失败：%s" % exc))

    for path in FILES:
        check_file(path, defs, problems)

    print("检查文件：%d 个（含 .cls）；自定义命令 %d 个"
          % (len(FILES) + 1, len(defs)))
    if problems:
        print("\n发现问题：")
        for name, msg in problems:
            print("  - %-28s %s" % (name, msg))
        return 1
    print("未发现问题：括号与环境配对、自定义命令参数个数、"
          "\\input 目标、数学模式均正常。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
