#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
回归自检：只验证转换结果，不碰剪贴板。

    python _selftest.py

覆盖两类曾经踩过的坑：
  1. 正文里的 $ 被当成公式吞掉（并错位包成 <code>）
  2. CRLF 经 lxml 变成 \\r\\r\\n，代码块每行之间多空行
"""

import io
import os
import re
import sys

from onemark import (
    md_to_html_fragment,
    enrich_html,
    build_cf_html,
    looks_like_bare_code,
    split_math,
    render_math_png,
    _is_bare_math_line,
    _is_label_line,
    preprocess_markdown,
)

HERE = os.path.dirname(os.path.abspath(__file__))
_ok = True


def check(name, cond, detail=""):
    global _ok
    if cond:
        print("  PASS   " + name)
    else:
        _ok = False
        print("  FAIL   " + name + (("   [" + detail + "]") if detail else ""))


def convert(fname):
    md = io.open(os.path.join(HERE, fname), encoding="utf-8").read()
    return md, enrich_html(md_to_html_fragment(md), HERE)


def check_cfhtml(fragment):
    raw = build_cf_html(fragment).encode("utf-8")

    def off(name):
        m = re.search(name.encode() + rb":(\d+)", raw[:400])
        return int(m.group(1)) if m else None

    sf, ef = off("StartFragment"), off("EndFragment")
    if sf is None or ef is None:
        return False, "头部缺字段"
    if raw[sf - 20:sf] != b"<!--StartFragment-->":
        return False, "StartFragment 错位"
    if raw[ef:ef + 18] != b"<!--EndFragment-->":
        return False, "EndFragment 错位"
    try:
        raw[sf:ef].decode("utf-8")
    except UnicodeDecodeError:
        return False, "片段不是合法 UTF-8"
    return True, ""


def main():
    print("[1] $ 与 shell 变量必须原样保留")
    md, html = convert("_test_dollar.md")
    pre = re.search(r"<pre.*?</pre>", html, re.S)
    pre = pre.group(0) if pre else ""
    src_block = md.split("```bash")[1].split("```")[0]
    check("代码块内 $ 数量一致", src_block.count("$") == pre.count("$"),
          "%d vs %d" % (src_block.count("$"), pre.count("$")))
    check("代码块内 ${PATH:-} 完整", "${PATH:-}" in pre)
    check("代码块内 $1 完整", "$1" in pre)
    check("裸文本 $5 未被当公式", "$5" in html)
    check("裸文本单独的 $ 保留", "结尾还有一个单独的 $" in html)
    check("正文没有被误包成 <code>",
          "价格是 <code" not in html)

    print("[2] 换行符不应膨胀")
    check("无 \\r\\r\\n", "\r\r" not in html)
    check("代码块内无连续空行", "\n\n" not in pre)

    print("[3] 结构元素")
    md2, html2 = convert("_sample.md")
    check("表格有 border 属性", 'border="1"' in html2)
    check("表头有 inline 样式", "<th style=" in html2)
    check("标题未被 font-size 覆盖",
          not re.search(r"<h[1-6][^>]*font-size", html2))
    check("行内代码有样式", "<code style=" in html2)

    print("[4] --code 模式：无围栏的代码")
    md_raw = io.open(os.path.join(HERE, "_test_bare_code.md"), encoding="utf-8").read()
    wrapped = "```\n" + md_raw.strip("\n") + "\n```\n"
    html_code = enrich_html(md_to_html_fragment(wrapped), HERE)
    check("$ 全部保留", html_code.count("$") == md_raw.count("$"),
          "%d vs %d" % (html_code.count("$"), md_raw.count("$")))
    check("无中文弯引号", "\u201c" not in html_code and "\u201d" not in html_code)
    check("无 <em> 误判", "<em>" not in html_code)
    check("能识别裸代码", looks_like_bare_code(md_raw))
    check("普通文档不误判", not looks_like_bare_code(md2))

    print("[5] 公式提取")
    md_math = io.open(os.path.join(HERE, "_test_math.md"), encoding="utf-8").read()
    _, mitems = split_math(md_math)
    texis = [t for _, t, _ in mitems]
    check("提取 6 个公式", len(mitems) == 6, "got %d" % len(mitems))
    check("代码块 $PATH 未被提取", not any("PATH" in t for t in texis))
    check("行内代码 $x$ 未被提取", "x" not in texis)
    check("跨行 \\[...\\] 被识别", any("N_{\\text{states}}" in t for t in texis))
    check("跨行 $$...$$ 被识别", any("\\int" in t for t in texis))
    check("价格 $5 未被误判", "5" not in texis)
    got = render_math_png(r"N_{\text{states}}=2^n")
    check("mathtext 渲染成功", got is not None and len(got[0]) > 100)

    print("[6] 中文公式")
    check("\text{中文} 的行算裸公式",
          _is_bare_math_line(r"\boxed{ \text{读取} \rightarrow \text{时间对齐} }"))
    got = render_math_png(r"\boxed{ \text{读取} \rightarrow \text{时间对齐} }")
    check("中文公式走 xelatex 出图", got is not None and len(got[0]) > 200)

    print("[7] TSV 表格")
    tsv = "时间\twind\n00:00\t5\n00:10\t6\n"
    conv = preprocess_markdown(tsv)
    check("Tab 行转成 pipe table", "| 时间 | wind |" in conv and "| 00:00 | 5 |" in conv)
    check("表格前后补空行", conv.strip().startswith("| ") and conv.strip().endswith(" |"))

    print("[8] 标签判定")
    check("\\[ 不是标签", not _is_label_line("\\[") and not _is_label_line("\\]"))
    check("转换对象 是标签", _is_label_line("转换对象"))

    t = preprocess_markdown("$$\nx=1\n$$\n")
    check("$$ 块内不重复嵌套", t.count("$$") == 2)
    t2 = preprocess_markdown("总部：\n\[\ny=1\n\]\n", heal=True)
    check("\\[...\\] 块内不被加 $$", t2.count("$$") == 0)
    t3 = preprocess_markdown("正文段落。\n---\n下一行。\n", heal=True)
    check("分隔线前后补空行", "正文段落。\n\n---\n\n下一行。" in t3)
    t4 = preprocess_markdown("正文\n> 引用\n", heal=True)
    check("引用块前补空行", "正文\n\n> 引用" in t4)

    print("[9] CF_HTML 头部")
    good, why = check_cfhtml(html2)
    check("偏移量按 UTF-8 字节对齐", good, why)

    print()
    print("结果：" + ("全部通过" if _ok else "有失败项"))
    return 0 if _ok else 1


if __name__ == "__main__":
    sys.exit(main())
