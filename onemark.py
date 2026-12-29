#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
onemark —— 把 Markdown 变成 OneNote 能认的富文本，直接塞进剪贴板。

用法:
    python onemark.py                读剪贴板里的 md  -> 写回剪贴板(富文本)
    python onemark.py note.md        读文件
    python onemark.py - --out a.html 读 stdin，只导出 html 不碰剪贴板
    python onemark.py note.md --open 顺便用浏览器预览生成的 html

设计要点(详见 README.md):
  OneNote 的富文本入口只有剪贴板，且它只认 Windows 原生 "HTML Format"
  (CF_HTML) 这个数据格式。CF_HTML 不是普通 HTML 文本 —— 它要求一个
  带字节偏移量的头部，并且偏移量按 UTF-8 字节算(中文一个字 3 字节)。
  头部算错 = OneNote 收到一片空白，这是绝大多数同类脚本失败的地方。
"""

import sys

if sys.platform != "win32":
    raise SystemExit(
        "onemark 依赖 Windows 剪贴板格式 CF_HTML，只能在 Windows 上运行。"
    )

import argparse
import base64
import ctypes
import ctypes.wintypes as wt
import html as htmllib
import io
import os
import re
import shutil
import struct
import subprocess

# --------------------------------------------------------------------------
# 1. 剪贴板底层：直接用 Win32 API，不依赖 pywin32 / 不依赖 STA
# --------------------------------------------------------------------------
user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

user32.OpenClipboard.argtypes = [wt.HWND]
user32.OpenClipboard.restype = wt.BOOL
user32.CloseClipboard.restype = wt.BOOL
user32.EmptyClipboard.restype = wt.BOOL
user32.GetClipboardData.argtypes = [wt.UINT]
user32.GetClipboardData.restype = wt.HANDLE
user32.SetClipboardData.argtypes = [wt.UINT, wt.HANDLE]
user32.SetClipboardData.restype = wt.HANDLE
user32.RegisterClipboardFormatW.argtypes = [wt.LPCWSTR]
user32.RegisterClipboardFormatW.restype = wt.UINT

kernel32.GlobalAlloc.argtypes = [wt.UINT, ctypes.c_size_t]
kernel32.GlobalAlloc.restype = wt.HGLOBAL
kernel32.GlobalLock.argtypes = [wt.HGLOBAL]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalUnlock.argtypes = [wt.HGLOBAL]
kernel32.GlobalUnlock.restype = wt.BOOL
kernel32.GlobalSize.argtypes = [wt.HGLOBAL]
kernel32.GlobalSize.restype = ctypes.c_size_t

CF_UNICODETEXT = 13
GMEM_MOVEABLE = 0x0002


def _alloc_global(data: bytes):
    """把 bytes 放进一块可交给系统的 HGLOBAL。"""
    h = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(data) + 1)
    if not h:
        raise OSError("GlobalAlloc failed")
    p = kernel32.GlobalLock(h)
    if not p:
        raise OSError("GlobalLock failed")
    ctypes.memmove(p, data, len(data))
    ctypes.memset(p + len(data), 0, 1)
    kernel32.GlobalUnlock(h)
    return h


def read_clipboard_text() -> str:
    """读剪贴板纯文本(CF_UNICODETEXT)。"""
    if not user32.OpenClipboard(None):
        raise OSError("打不开剪贴板(是否被别的程序占用?)")
    try:
        h = user32.GetClipboardData(CF_UNICODETEXT)
        if not h:
            return ""
        p = kernel32.GlobalLock(h)
        if not p:
            return ""
        try:
            return ctypes.wstring_at(p)
        finally:
            kernel32.GlobalUnlock(h)
    finally:
        user32.CloseClipboard()


def write_clipboard(html: str, plain: str) -> None:
    """同时写入 HTML Format 和纯文本，OneNote 取前者，记事本取后者。"""
    fmt_html = user32.RegisterClipboardFormatW("HTML Format")
    if not fmt_html:
        raise OSError("注册 HTML Format 失败")

    if not user32.OpenClipboard(None):
        raise OSError("打不开剪贴板(是否被别的程序占用?)")
    try:
        user32.EmptyClipboard()
        # 顺序有讲究：先放富文本，再放纯文本，纯文本作为回退
        h1 = _alloc_global(html.encode("utf-8"))
        if not user32.SetClipboardData(fmt_html, h1):
            raise OSError("写入 HTML Format 失败")
        h2 = _alloc_global(plain.encode("utf-16-le") + b"\x00\x00")
        if not user32.SetClipboardData(CF_UNICODETEXT, h2):
            raise OSError("写入纯文本失败")
    finally:
        user32.CloseClipboard()


# --------------------------------------------------------------------------
# 2. CF_HTML 头部构造 —— 全流程最容易翻车的地方
# --------------------------------------------------------------------------
CF_HTML_HEADER = (
    "Version:0.9\r\n"
    "StartHTML:{:010d}\r\n"
    "EndHTML:{:010d}\r\n"
    "StartFragment:{:010d}\r\n"
    "EndFragment:{:010d}\r\n"
)

DOC_PREFIX = (
    '<html>\r\n<head>\r\n<meta http-equiv="Content-Type" '
    'content="text/html; charset=utf-8">\r\n</head>\r\n<body>\r\n'
    "<!--StartFragment-->"
)
DOC_SUFFIX = "<!--EndFragment-->\r\n</body>\r\n</html>"


def build_cf_html(fragment: str) -> str:
    """把 body 片段包成符合 CF_HTML 规范的字符串。

    偏移量全部按 UTF-8 字节计。头部占位符宽度固定(10 位十进制)，
    所以可以先算头部长度，再回填真实值，不需要迭代。
    """
    header_len = len(CF_HTML_HEADER.format(0, 0, 0, 0).encode("utf-8"))
    prefix_b = DOC_PREFIX.encode("utf-8")
    frag_b = fragment.encode("utf-8")
    suffix_b = DOC_SUFFIX.encode("utf-8")

    start_html = header_len
    start_frag = header_len + len(prefix_b)
    end_frag = start_frag + len(frag_b)
    end_html = end_frag + len(suffix_b)

    header = CF_HTML_HEADER.format(start_html, end_html, start_frag, end_frag)
    return (
        header
        + DOC_PREFIX
        + fragment
        + DOC_SUFFIX
    )


# --------------------------------------------------------------------------
# 3. Markdown -> HTML
# --------------------------------------------------------------------------
PANDOC_INPUT = (
    "markdown"
    "-smart"
    "+pipe_tables+task_lists+tex_math_dollars+definition_lists"
    "+footnotes+strikeout+autolink_bare_uris"
    # -smart：pandoc 的 markdown 方言默认就开 smart（" → “”、-- → –），
    # 只写 markdown 是不够的，必须显式 -smart 才能留住直引号。
)


_CODE_HINTS = re.compile(
    r"(\$\{?\w|\$\(|;;\s*$|\b(?:esac|fi|done|then|do)\b"
    r"|\b[a-zA-Z_]\w*\s*\(\)\s*\{|<<<|\|\||&&)",
    re.M,
)


def looks_like_bare_code(md: str) -> bool:
    """粗判这段文字是不是"没加围栏的代码"。

    只看代码特征行的占比，宁可漏报也不误报 —— 误判会把正常笔记整体包成代码块。
    """
    if re.search(r"^\s*(```|~~~)", md, re.M):
        return False
    lines = [l for l in md.splitlines() if l.strip()]
    if len(lines) < 3:
        return False
    hits = sum(1 for l in lines if _CODE_HINTS.search(l))
    return hits >= 2 and hits / len(lines) >= 0.4


def warn_bare_code() -> None:
    print(
        "[警告] 输入看起来是代码，但没有围栏。\n"
        "       Markdown 会把它当正文：$ 被当公式吃掉、* 变成斜体、换行被合并。\n"
        "       请用 ``` 包裹，或加 --code 参数。",
        file=sys.stderr,
    )


def find_pandoc() -> str:
    p = shutil.which("pandoc")
    if p:
        return p
    for c in (
        os.path.expanduser(r"~\anaconda3\Scripts\pandoc.exe"),
        r"C:\Program Files\Pandoc\pandoc.exe",
    ):
        if os.path.isfile(c):
            return c
    return ""


def md_to_html_fragment(md: str) -> str:
    pandoc = find_pandoc()
    if pandoc:
        cmd = [
            pandoc, "-f", PANDOC_INPUT, "-t", "html5",
            "--wrap=none", "--no-highlight",
        ]
        try:
            r = subprocess.run(
                cmd, input=md.encode("utf-8"),
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=120,
            )
            if r.returncode == 0:
                return r.stdout.decode("utf-8", "replace")
            raise RuntimeError(r.stderr.decode("utf-8", "replace")[:400])
        except FileNotFoundError:
            pass
    # 回退：python-markdown
    try:
        import markdown as mdlib
        return mdlib.markdown(md, extensions=["tables", "fenced_code", "sane_lists"])
    except Exception as e:
        raise SystemExit("转换失败：既没有 pandoc，python-markdown 也不可用 (%s)" % e)


# --------------------------------------------------------------------------
# 4. 样式注入 —— OneNote 只认 inline style，且只认其中一小部分
# --------------------------------------------------------------------------
FONT = "font-family:'Microsoft YaHei UI','Segoe UI',sans-serif;"
MONO = "font-family:Consolas,'Courier New',monospace;"

STYLES = {
    "body": FONT + "font-size:14px;line-height:1.65;color:#1a1a1a;",
    "code": MONO + "font-size:12px;background-color:#f1f3f4;color:#b4261a;"
            "padding:1px 4px;border-radius:2px;",
    "pre": MONO + "font-size:12px;line-height:1.5;background-color:#f6f8fa;"
           "border:1px solid #d0d7de;padding:8px 10px;white-space:pre-wrap;",
    "blockquote": "border-left:3px solid #c8ccd0;margin:6px 0;padding:2px 0 2px 12px;"
                  "color:#555;",
    "table": "border-collapse:collapse;margin:8px 0;",
    "th": "border:1px solid #b8bcc0;padding:5px 10px;background-color:#eef1f4;"
          "font-weight:bold;text-align:left;",
    "td": "border:1px solid #b8bcc0;padding:5px 10px;",
    "hr": "border:none;border-top:1px solid #d0d7de;",
    "img": "max-width:100%;",
}

# 注意：h1~h6 故意不加 font-size。OneNote 靠标签本身映射成大纲标题，
# 一旦被 inline 字号覆盖，就变成"大号正文"，大纲层级丢失。


# --------------------------------------------------------------------------
# 3.5 数学公式 -> PNG
# --------------------------------------------------------------------------
#
# OneNote 不认 MathML / KaTeX，也吃不下 MathJax 排出来的 HTML，但它认 <img>。
# 所以把公式本地渲染成 PNG，base64 内嵌进 HTML。（实测 file:/// 也能出图，
# 但 base64 自包含：不怕缓存被清，--out 导出的文件也能单独分享。）
#
# 为什么要"先占位"：如果让 pandoc 先看到公式，_ 会被当强调、$ 会被当公式
# 定界符、N_{\text{...}} 里的反斜杠也可能被动。先把公式换成 @@OM_MATH_0@@
# 这种纯文本标记，pandoc 转完再换回 <img>。

MATH_DPI = 220                 # 渲染分辨率
MATH_DISPLAY_DPI = 150         # 显示折算基准：按 96 折会明显偏小，150 接近正文视觉大小
# 占位符必须避开所有 Markdown 元字符：@ 是 pandoc 的引文语法，
# $ * _ [ ] < > 各有含义。只用大写字母和数字最安全。
MATH_PLACEHOLDER = "ONEMARKMATH%dX"

_BLOCK_MATH = re.compile(r"\$\$(.+?)\$\$|\\\[(.+?)\\\]", re.S)
_INLINE_MATH = re.compile(
    r"(?<![\\$])\$(?!\s)([^$\n]{1,400}?)(?<!\s)\$(?!\d)"
    r"|\\\((.+?)\\\)"
)
_FENCE_LINE = re.compile(r"^\s*(`{3,}|~{3,})")
_INLINE_CODE = re.compile(r"`[^`\n]+`")


# 裸 LaTeX 抢救：
# 从渲染过的界面复制文本时，$ 定界符往往已经丢了，只剩 \begin{...} 这类命令。
# pandoc 会把它们当 raw TeX **直接丢弃** —— 内容是凭空消失的，不是显示难看。
# 所以先把"整行都是 LaTeX"的行包回 $$...$$，再交给公式渲染。

_BARE_MATH_SAFE = re.compile(r"[0-9A-Za-z{}\[\]()_^&.,\-+*/=|:;'\"\s]*")


def _is_bare_math_line(s):
    s = s.strip()
    if len(s) < 4 or "\\" not in s:
        return False
    if "{" not in s or "}" not in s:      # C:\Users 这类路径没有花括号，排除
        return False
    # \text{中文} 里的中文不算"正文"：把 \text{...} 整段抠掉再看
    probe = re.sub(r"\\text\{[^{}]*\}", "", s)
    if re.search(r"[\u4e00-\u9fff]", probe):
        return False
    rest = re.sub(r"\\[A-Za-z]+", "", probe)   # 去掉 \xxx 命令后只剩数学符号
    return bool(_BARE_MATH_SAFE.fullmatch(rest))


def heal_bare_latex(md):
    """把整行都是裸 LaTeX 的行包成 $$...$$。已处在 \\[...\\] 块内的行不动。"""
    if not md:
        return md
    out = []
    in_bracket = False
    in_dollars = False
    for line in md.split("\n"):
        s = line.strip()
        # $$ 独占一行：开/关一个块级公式
        if s == "$$":
            in_dollars = not in_dollars
            out.append(line)
            continue
        if in_dollars:
            out.append(line)
            continue
        # \[ 单独一行、或 \[ formula \] 同行
        if "\\[" in s and "\\]" not in s:
            in_bracket = True
            out.append(line)
            continue
        if in_bracket:
            out.append(line)
            if "\\]" in s:
                in_bracket = False
            continue
        if _is_bare_math_line(line):
            out.append("$$" + s + "$$")
        else:
            out.append(line)
    return "\n".join(out)


def convert_tsv_tables(md):
    """把连续的 Tab 分隔行（从 Excel / 网页表格复制来的常见形态）转成 pipe table。

    pandoc 只认 | 开头的 pipe table，纯 TSV 会被当成普通段落、几行合并成一行。
    """
    if not md or "\t" not in md:
        return md

    lines = md.split("\n")
    out = []
    i = 0
    in_fence = False
    while i < len(lines):
        line = lines[i]
        if re.match(r"^\s*(`{3,}|~{3,})", line):
            in_fence = not in_fence
            out.append(line)
            i += 1
            continue
        if in_fence or "\t" not in line:
            out.append(line)
            i += 1
            continue

        # 收集连续的 Tab 行
        j = i
        block = []
        while j < len(lines) and lines[j].strip() and "\t" in lines[j]:
            block.append(lines[j])
            j += 1

        ncols = len(block[0].split("\t"))
        ok = (
            len(block) >= 2
            and ncols >= 2
            and all(len(b.split("\t")) == ncols for b in block)
        )
        if not ok:
            out.append(line)
            i += 1
            continue

        def cell(c):
            return c.strip().replace("|", "\\|")

        # pipe table 前面必须是空行，否则会被上一段吞掉
        if out and out[-1].strip():
            out.append("")
        header = [cell(c) for c in block[0].split("\t")]
        out.append("| " + " | ".join(header) + " |")
        out.append("|" + "|".join(["---"] * ncols) + "|")
        for b in block[1:]:
            out.append("| " + " | ".join(cell(c) for c in b.split("\t")) + " |")
        if j < len(lines) and lines[j].strip():
            out.append("")
        i = j

    return "\n".join(out)


_LANG_TAGS = {"python", "bash", "shell", "sh", "sql", "json", "yaml", "yml",
              "text", "java", "c", "cpp", "js", "javascript", "html", "css",
              "r", "matlab", "go", "rust"}
_SENT_PUNCT = "。，；：？！、,;:?!"


def _is_label_line(s):
    """形如「转换对象」「为什么转换」「Python 实现」的短标签行。"""
    if not (2 <= len(s) <= 16):
        return False
    if any(p in s for p in _SENT_PUNCT):
        return False
    if s.startswith(("-", "*", "#", "|", ">", "`")):
        return False
    if re.match(r"^\d+[.)]\s", s):
        return False
    # 只允许汉字、字母、数字、空格：排除 \[ \] $ { } = ( ) 这类符号行
    if not re.fullmatch(r"[A-Za-z0-9\u4e00-\u9fff ]{2,16}", s):
        return False
    return True


def _looks_like_code(s):
    s = s.strip()
    if not s:
        return False
    if s.startswith("#"):
        return True
    if re.search(r"[\u4e00-\u9fff]", s):
        return False
    return bool(re.search(r"[=()\[\]{}_.]", s))


def normalize_rules(md):
    """单独的 --- / *** / ___ 前后都补空行。

    - 前面没空行：pandoc 当 setext 标题下划线，把上一行吃成 H2
    - 后面没空行：pandoc 的 simple table 会把上一段当表头、下一行当表格数据
    """
    if not md:
        return md
    lines = md.split("\n")
    out = []
    for idx, line in enumerate(lines):
        if line.strip() in ("---", "***", "___"):
            if out and out[-1].strip():
                out.append("")
            out.append(line)
            nxt = lines[idx + 1] if idx + 1 < len(lines) else ""
            if nxt.strip():
                out.append("")
            continue
        # 引用块前必须有空行，否则 ">" 被当成普通文字
        if line.lstrip().startswith(">") and out and out[-1].strip() and not out[-1].lstrip().startswith(">"):
            out.append("")
        out.append(line)
    return "\n".join(out)


def recover_plain_structure(md):
    """从渲染后复制的纯文本里恢复基本结构：
    - 单独成行的短标签（转换对象 / 为什么转换）-> ### 标题
    - 语言标记行（python / bash）后面的连续代码行 -> ``` 代码块
    - 编号小节（2. xxx）-> ### 标题
    """
    if not md:
        return md
    lines = md.split("\n")
    out = []
    i = 0
    while i < len(lines):
        raw = lines[i]
        s = raw.strip()

        # 1) 语言标记 + 连续代码行
        if s.lower() in _LANG_TAGS:
            j = i + 1
            code = []
            while j < len(lines):
                if not lines[j].strip():
                    # 代码块内的空行：后面一行还是代码就继续
                    k = j + 1
                    while k < len(lines) and not lines[k].strip():
                        k += 1
                    if k < len(lines) and _looks_like_code(lines[k]):
                        code.extend(lines[j:k])
                        j = k
                        continue
                    break
                nxt = lines[j].strip()
                if nxt.lower() in _LANG_TAGS:
                    break
                if _is_label_line(nxt) and not any(c in nxt for c in "=()[]{}_"):
                    break
                if not _looks_like_code(nxt):
                    break
                code.append(lines[j])
                j += 1
            if code:
                out.append("")
                out.append("```" + s.lower())
                out.extend(code)
                out.append("```")
                out.append("")
                i = j
                continue

        # 2) 编号小节（下一行是空行/短标签时才算标题，避免误伤普通编号列表）
        m = re.match(r"^(\d+)\.\s+(.{2,40})$", s)
        if m and not s.endswith(("。", "，")):
            nxt = lines[i + 1].strip() if i + 1 < len(lines) else ""
            if nxt == "" or _is_label_line(nxt) or nxt.startswith("#"):
                out.append("")
                out.append("### " + s)
                out.append("")
                i += 1
                continue

        # 3) 短标签
        if _is_label_line(s):
            out.append("")
            out.append("### " + s)
            out.append("")
            i += 1
            continue

        out.append(raw)
        i += 1
    return "\n".join(out)


def split_math(md):
    """把公式抽出来换成占位符，返回 (新文本, [(占位符, tex, is_display)])。

    围栏代码块（``` / ~~~）和行内代码（`x`）里的内容一律不动 ——
    shell 代码里 $ 太密，这个坑上午刚踩过。
    """
    items = []

    def add(tex, display):
        ph = MATH_PLACEHOLDER % len(items)
        tex = tex.strip()
        # \_ 是"字面下划线"，不是下标。导出工具常把 _ 转义成 \_，
        # 于是 \underbrace{O}_{...} 变成 \underbrace{O}\_{...}，
        # 渲染出来就成了「字母 + 大括号 + 右边一个字面下划线」。
        tex = tex.replace("\\_", "_")
        # 防御：如果公式里层被多包了 $ 或 $$（heal 误伤时会出现），剥掉
        while len(tex) > 2 and tex.startswith("$") and tex.endswith("$"):
            tex = tex.strip("$").strip()
        items.append((ph, tex, display))
        return ph

    lines = md.split("\n")
    in_fence = False
    flags = []
    for line in lines:
        if _FENCE_LINE.match(line):
            flags.append(True)          # 围栏标记行本身也算代码
            in_fence = not in_fence
        else:
            flags.append(in_fence)

    # 把连续同类的行合并成一块：代码块整块保留，文本整段处理。
    # 必须合并 —— 否则跨行的 $$...$$ 和 \[...\] 会被行边界切断。
    chunks = []
    buf = []
    cur = None
    for line, is_code in zip(lines, flags):
        if cur is None:
            cur, buf = is_code, [line]
        elif is_code == cur:
            buf.append(line)
        else:
            chunks.append((cur, "\n".join(buf)))
            cur, buf = is_code, [line]
    if buf:
        chunks.append((cur, "\n".join(buf)))

    out = []
    for is_code, content in chunks:
        if is_code:
            out.append(content)
            continue

        # 有些导出工具会把 \( 写成 \\(，导致提取出来的公式尾部多一个反斜杠。
        # 只在正文块里规范化，代码块不动。
        content = (content
                   .replace("\\\\(", "\\(").replace("\\\\)", "\\)")
                   .replace("\\\\[", "\\[").replace("\\\\]", "\\]"))

        # 行内代码先占位，免得 `$x$` 被当公式
        slots = []

        def keep(m):
            slots.append(m.group(0))
            return "\x00C%d\x00" % (len(slots) - 1)

        content = _INLINE_CODE.sub(keep, content)

        content = _BLOCK_MATH.sub(
            lambda m: "\n\n" + add(m.group(1) or m.group(2), True) + "\n\n",
            content,
        )
        content = _INLINE_MATH.sub(
            lambda m: add(m.group(1) or m.group(2), False),
            content,
        )

        for i, s in enumerate(slots):
            content = content.replace("\x00C%d\x00" % i, s)
        out.append(content)

    return "\n".join(out), items


def _render_mathtext(tex):
    """matplotlib mathtext：快（10~30ms），但只支持 LaTeX 子集。"""
    try:
        import matplotlib
        matplotlib.use("Agg")
        matplotlib.rcParams["savefig.transparent"] = True
        matplotlib.rcParams["savefig.facecolor"] = "none"
        from matplotlib import mathtext
    except Exception:
        return None

    buf = io.BytesIO()
    try:
        mathtext.math_to_image("$" + tex + "$", buf, dpi=MATH_DPI, format="png")
    except Exception:
        return None

    data = buf.getvalue()
    if len(data) < 24:
        return None
    w, h = struct.unpack(">II", data[16:24])   # PNG 的 IHDR 里就存着宽高
    return data, w * MATH_DISPLAY_DPI / MATH_DPI, h * MATH_DISPLAY_DPI / MATH_DPI


LATEX_TEMPLATE = (
    "\\documentclass[12pt]{article}\n"
    "\\usepackage{amsmath,amssymb}\n"
    "\\pagestyle{empty}\n"
    "\\begin{document}\n"
    "\\begin{equation*}\n"
    "%s\n"
    "\\end{equation*}\n"
    "\\end{document}\n"
)


def _render_latex(tex):
    """系统 LaTeX + dvipng 兜底：慢（几百 ms 起），但 \begin{bmatrix} 这类环境它能吃。"""
    latex = shutil.which("latex")
    dvipng = shutil.which("dvipng")
    if not latex or not dvipng:
        return None

    import tempfile

    try:
        with tempfile.TemporaryDirectory() as d:
            with open(os.path.join(d, "m.tex"), "w", encoding="utf-8") as f:
                f.write(LATEX_TEMPLATE % tex)
            r = subprocess.run(
                [latex, "-interaction=nonstopmode", "-halt-on-error", "m.tex"],
                cwd=d, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=90,
            )
            if r.returncode != 0:
                return None
            dvi = os.path.join(d, "m.dvi")
            png = os.path.join(d, "m.png")
            if not os.path.exists(dvi):
                return None
            r = subprocess.run(
                [dvipng, "-T", "tight", "-D", str(MATH_DPI),
                 "-bg", "Transparent", "-o", png, dvi],
                cwd=d, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=90,
            )
            if r.returncode != 0 or not os.path.exists(png):
                return None
            with open(png, "rb") as f:
                data = f.read()
    except Exception:
        return None

    if len(data) < 24:
        return None
    w, h = struct.unpack(">II", data[16:24])
    return data, w * MATH_DISPLAY_DPI / MATH_DPI, h * MATH_DISPLAY_DPI / MATH_DPI


# 这些命令 mathtext 要么不支持、要么排版是错的（\underbrace 的下标会跑到右边），
# 直接交给 LaTeX，不浪费一次尝试。
_LATEX_ONLY = re.compile(r"\\(?:underbrace|overbrace|begin|end|boxed|substack)\b")


_CJK = re.compile(r"[\u4e00-\u9fff]")

LATEX_CJK_TEMPLATE = (
    "\\documentclass[border=3pt]{standalone}\n"
    "\\usepackage[fontset=windows]{ctex}\n"
    "\\usepackage{amsmath,amssymb}\n"
    "\\begin{document}\n"
    "$\\displaystyle %s$\n"
    "\\end{document}\n"
)


def _render_latex_cjk(tex):
    """含中文的公式：xelatex + ctex 编译，再用 PyMuPDF 转透明 PNG。"""
    xelatex = shutil.which("xelatex")
    if not xelatex:
        return None
    try:
        import fitz
    except Exception:
        return None

    import tempfile

    try:
        with tempfile.TemporaryDirectory() as d:
            with open(os.path.join(d, "m.tex"), "w", encoding="utf-8") as f:
                f.write(LATEX_CJK_TEMPLATE % tex)
            r = subprocess.run(
                [xelatex, "-interaction=nonstopmode", "-halt-on-error", "m.tex"],
                cwd=d, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=300,
            )
            pdf = os.path.join(d, "m.pdf")
            if r.returncode != 0 or not os.path.exists(pdf):
                return None
            doc = fitz.open(pdf)
            try:
                pix = doc[0].get_pixmap(dpi=MATH_DPI, alpha=True)
                data = pix.tobytes("png")
            finally:
                doc.close()
    except Exception:
        return None

    if len(data) < 24:
        return None
    w, h = struct.unpack(">II", data[16:24])
    return data, w * MATH_DISPLAY_DPI / MATH_DPI, h * MATH_DISPLAY_DPI / MATH_DPI


def render_math_png(tex):
    """中文走 xelatex；其中带环境/大括号命令的走 pdflatex；其余先试 mathtext。"""
    if _CJK.search(tex):
        return _render_latex_cjk(tex)
    if not _LATEX_ONLY.search(tex):
        got = _render_mathtext(tex)
        if got:
            return got
    return _render_latex(tex)


def inject_math_images(frag, items):
    """把 HTML 里的占位符换成 <img>；渲染失败的降级成等宽原文。"""
    if not items:
        return frag

    failed = 0
    for ph, tex, display in items:
        got = render_math_png(tex)
        if not got:
            failed += 1
            frag = frag.replace(
                ph,
                '<code style="%s">%s</code>'
                % (STYLES["code"], htmllib.escape(tex)),
            )
            continue

        data, cw, ch = got
        src = "data:image/png;base64," + base64.b64encode(data).decode("ascii")

        if display:
            tag = (
                '<div style="text-align:center;margin:8px 0;">'
                '<img src="%s" width="%.0f" height="%.0f"></div>' % (src, cw, ch)
            )
            # 块级公式会被 pandoc 包成 <p>占位符</p>，整段换成 div
            frag = re.sub(r"<p>\s*%s\s*</p>" % re.escape(ph), tag, frag, count=1)
            frag = frag.replace(ph, tag)
        else:
            tag = (
                '<img src="%s" width="%.0f" height="%.0f"'
                ' style="vertical-align:middle;">' % (src, cw, ch)
            )
            frag = frag.replace(ph, tag)

    if failed:
        print(
            "[警告] %d 个公式 mathtext 渲染失败，已保留 LaTeX 原文。" % failed,
            file=sys.stderr,
        )
    return frag


# 反斜杠丢失的 LaTeX 无法恢复：\in 变 in、\times 变 times、\mathbb{R} 变 mathbb{R，
# 既分不清哪些是命令，也定不了公式边界。硬猜会改坏正文里的英文单词。
# 能做的只有认出来并告诉你。
_BROKEN_MARKERS = ("mathbb{", "mathrm{", "mathcal{", "begin{", "end{", "frac{", "quad")


def scan_broken_latex(frag):
    """统计正文里疑似丢了反斜杠的 LaTeX 命令（代码块与正常公式区内不算）。"""
    t = re.sub(r"<pre.*?</pre>", "", frag, flags=re.S)
    t = re.sub(r'<span class="math[^"]*">.*?</span>', "", t, flags=re.S)
    t = re.sub(r"<math.*?</math>", "", t, flags=re.S)
    t = re.sub(r"<[^>]+>", "", t)
    return sum(t.count(k) for k in _BROKEN_MARKERS)


def _style_tag(tag, style):
    if not style:
        return
    old = tag.get("style", "")
    tag["style"] = (old + ";" if old else "") + style


def enrich_html(fragment: str, base_dir: str = "") -> str:
    from bs4 import BeautifulSoup

    # pandoc 在 Windows 上输出 CRLF。lxml 解析时会把 "\r\n" 里的 \r 当普通字符
    # 留着，序列化时又把 \n 补成 \r\n，结果是 "\r\r\n" —— 在 OneNote 里代码块
    # 每行之间都会多一个空行。先归一化成 \n，序列化后就是干净的单个换行。
    fragment = fragment.replace("\r\n", "\n").replace("\r", "\n")

    soup = BeautifulSoup("<div id='__root__'>" + fragment + "</div>", "lxml")
    root = soup.find("div", id="__root__")

    _style_tag(root, STYLES["body"])

    for el in root.find_all("code"):
        if el.parent and el.parent.name == "pre":
            continue
        _style_tag(el, STYLES["code"])
    for el in root.find_all("pre"):
        _style_tag(el, STYLES["pre"])
        inner = el.find("code")
        if inner:
            inner["style"] = STYLES["pre"]
    for el in root.find_all("blockquote"):
        _style_tag(el, STYLES["blockquote"])

    for el in root.find_all("table"):
        el["border"] = "1"
        el["cellspacing"] = "0"
        el["cellpadding"] = "0"
        _style_tag(el, STYLES["table"])
    for el in root.find_all("th"):
        _style_tag(el, STYLES["th"])
    for el in root.find_all("td"):
        _style_tag(el, STYLES["td"])
    for el in root.find_all("hr"):
        _style_tag(el, STYLES["hr"])

    # 图片：相对路径 -> 绝对 file:/// URI，OneNote 才有机会读到
    for img in root.find_all("img"):
        src = img.get("src", "")
        if src.startswith("data:"):
            continue
        if re.match(r"^[a-zA-Z]+://", src):
            continue
        p = src
        if base_dir and not os.path.isabs(p):
            p = os.path.join(base_dir, p)
        p = os.path.abspath(p).replace("\\", "/")
        if os.path.isfile(p):
            img["src"] = "file:///" + p
        _style_tag(img, STYLES["img"])

    # 这里刻意不对 $ 做任何替换。
    #
    # 曾经的写法是在整个 HTML 字符串上跑 re.sub，把 $...$ 包成 <code>。
    # 两个致命后果：
    #   1. 正则在已渲染的 HTML 上跑，会连 <pre><code> 里的 shell 变量
    #      （$1、${PATH:-}）一起匹配，把 $ 吞掉；
    #   2. 相邻的 $ 会两两配对，把跨越句子的正文错位包成 <code>。
    # 合法公式 pandoc 已经转成 <span class="math">，根本不需要兜底。
    # 若将来真要做，必须在文本节点层面处理，并跳过 pre / code。
    return root.decode_contents()


def md_to_plain(md: str) -> str:
    """给纯文本回退用：去掉 markdown 标记，保留可读内容。"""
    t = md
    t = re.sub(r"```.*?```", "", t, flags=re.S)
    t = re.sub(r"^#{1,6}\s*", "", t, flags=re.M)
    t = re.sub(r"(\*\*|__)(.*?)\1", r"\2", t)
    t = re.sub(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", r"\1", t)
    t = re.sub(r"`([^`]*)`", r"\1", t)
    t = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", t)
    t = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", t)
    return t.strip()


# --------------------------------------------------------------------------
# 5. CLI
# --------------------------------------------------------------------------
def main(argv=None):
    ap = argparse.ArgumentParser(
        prog="onemark",
        description="Markdown -> OneNote 富文本(经剪贴板)",
    )
    ap.add_argument("input", nargs="?", help="md 文件路径；留空则读剪贴板；'-' 读 stdin")
    ap.add_argument("--out", help="把生成的完整 HTML 存到文件，同时仍写剪贴板")
    ap.add_argument("--open", action="store_true", help="用默认浏览器打开生成的 HTML 预览")
    ap.add_argument("--code", action="store_true",
                    help="把整段输入当作代码块处理(用于没有围栏的代码)")
    ap.add_argument("--no-math", action="store_true",
                    help="不把公式渲染成图片(默认开启，失败自动降级为 LaTeX 原文)")
    ap.add_argument("--no-heal", action="store_true",
                    help="不抢救裸 LaTeX 行(默认开启，避免被 pandoc 当 raw TeX 丢弃)")
    ap.add_argument("--plain", action="store_true", help="只写纯文本，不写富文本(调试用)")
    ap.add_argument("--debug", action="store_true",
                    help="打印识别到的公式清单和渲染结果，不改变输出")
    args = ap.parse_args(argv)

    base_dir = ""
    if args.input and args.input != "-":
        if not os.path.isfile(args.input):
            print("找不到文件: %s" % args.input, file=sys.stderr)
            return 2
        with open(args.input, "r", encoding="utf-8") as f:
            md = f.read()
        base_dir = os.path.dirname(os.path.abspath(args.input))
        src_desc = args.input
    elif args.input == "-":
        md = sys.stdin.read()
        src_desc = "<stdin>"
    else:
        md = read_clipboard_text()
        src_desc = "<clipboard>"

    if not md.strip():
        print("输入是空的。先把 Markdown 文本复制到剪贴板，或指定 md 文件。", file=sys.stderr)
        return 1

    # 纯文本回退必须用原始输入：--code 会给整段套围栏，而 md_to_plain 会把围栏块整段删掉
    raw_md = md
    if args.code:
        md = "```\n" + md.strip("\n") + "\n```\n"
    elif looks_like_bare_code(md):
        warn_bare_code()

    # 有些导出工具会把空格写成 HTML 实体，还原成普通空格
    md = md.replace("&#x20;", " ").replace("&nbsp;", " ")

    # Tab 分隔的表格 -> pipe table（pandoc 只认 | 表格）
    md = convert_tsv_tables(md)

    # 分隔线前补空行（否则 --- 会变成 setext 标题）
    md = normalize_rules(md)

    # 从渲染后复制的纯文本里恢复标题 / 代码块
    md = recover_plain_structure(md)

    # 裸 LaTeX 抢救必须在提取公式之前：从渲染过的界面复制时 $ 已丢
    if not args.no_heal:
        md = heal_bare_latex(md)

    math_items = []
    if not args.no_math:
        md, math_items = split_math(md)

    frag = md_to_html_fragment(md)
    if math_items:
        frag = inject_math_images(frag, math_items)
    frag = enrich_html(frag, base_dir)

    broken = scan_broken_latex(frag)
    if broken:
        print(
            "[警告] 输出里有 %d 处疑似丢了反斜杠的 LaTeX（如 mathbb{ / times / begin{）。\n"
            "       这类文本已经无法可靠恢复 —— 请用「复制 Markdown」重新获取原文，\n"
            "       那种方式能保住 $ 和 \\，公式才会真的变成图。" % broken,
            file=sys.stderr,
        )

    if args.debug:
        print("[debug] 输入 %d 字符，识别到 %d 个公式" % (len(raw_md), len(math_items)),
              file=sys.stderr)
        for _, tex, display in math_items:
            got = render_math_png(tex)
            print("  %-4s %-46s -> %s"
                  % ("块级" if display else "行内", tex[:46], "图" if got else "降级"),
                  file=sys.stderr)
        if not math_items:
            print("  (没有识别到任何公式：检查输入里是否还有 $...$ 或 \\[...\\])",
                  file=sys.stderr)
    cf = build_cf_html(frag)

    if args.out:
        doc = (
            '<!DOCTYPE html>\n<html>\n<head>\n<meta charset="utf-8">\n'
            "<title>onemark</title>\n</head>\n<body>\n" + frag + "\n</body>\n</html>\n"
        )
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(doc)
        print("HTML 已保存: %s" % os.path.abspath(args.out))
        if args.open:
            os.startfile(os.path.abspath(args.out))

    if args.input == "-" and not args.out:
        # stdin 模式下没有 out 就没意义，直接输出到 stdout
        sys.stdout.write(frag)
        return 0

    if args.plain:
        write_clipboard_plain = md_to_plain(raw_md)
        if not user32.OpenClipboard(None):
            print("打不开剪贴板", file=sys.stderr)
            return 3
        try:
            user32.EmptyClipboard()
            h = _alloc_global(write_clipboard_plain.encode("utf-16-le") + b"\x00\x00")
            user32.SetClipboardData(CF_UNICODETEXT, h)
        finally:
            user32.CloseClipboard()
        print("已写入纯文本。")
        return 0

    write_clipboard(cf, md_to_plain(raw_md))
    n_char = len(md)
    print("源: %s  (%d 字符)" % (src_desc, n_char))
    print("已写入剪贴板(富文本 + 纯文本回退)。")
    print("现在切到 OneNote，Ctrl+V 粘贴。")
    return 0


if __name__ == "__main__":
    # --hold 由 bat 注入：脚本结束后把窗口留住几秒，否则双击时黑窗一闪就没了
    _argv = sys.argv[1:]
    _hold = "--hold" in _argv
    _argv = [a for a in _argv if a != "--hold"]
    _rc = main(_argv)
    if _hold:
        import time
        time.sleep(3 if _rc == 0 else 12)
    sys.exit(_rc)
