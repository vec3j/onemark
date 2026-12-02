# -*- coding: utf-8 -*-
"""验证剪贴板里的 CF_HTML：解析头部偏移，按字节切片，看是否切在正确位置。"""
import ctypes
import ctypes.wintypes as wt
import re
import sys

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
user32.OpenClipboard.argtypes = [wt.HWND]
user32.GetClipboardData.argtypes = [wt.UINT]
user32.GetClipboardData.restype = wt.HANDLE
user32.RegisterClipboardFormatW.argtypes = [wt.LPCWSTR]
user32.RegisterClipboardFormatW.restype = wt.UINT
kernel32.GlobalLock.argtypes = [wt.HGLOBAL]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalUnlock.argtypes = [wt.HGLOBAL]
kernel32.GlobalSize.argtypes = [wt.HGLOBAL]
kernel32.GlobalSize.restype = ctypes.c_size_t


def get_html_fmt():
    fmt = user32.RegisterClipboardFormatW("HTML Format")
    if not user32.OpenClipboard(None):
        raise SystemExit("打不开剪贴板")
    try:
        h = user32.GetClipboardData(fmt)
        if not h:
            raise SystemExit("剪贴板里没有 HTML Format —— OneNote 粘贴出来会是纯文本")
        size = kernel32.GlobalSize(h)
        p = kernel32.GlobalLock(h)
        try:
            return ctypes.string_at(p, size)
        finally:
            kernel32.GlobalUnlock(h)
    finally:
        user32.CloseClipboard()


def main():
    raw = get_html_fmt()
    print("总字节数:", len(raw))
    head = raw[:400].decode("ascii", "replace")
    print("--- 头部 ---")
    for line in head.split("\r\n")[:6]:
        print("  " + line)

    def off(name):
        m = re.search(name.encode() + rb":(\d+)", raw[:400])
        return int(m.group(1)) if m else None

    sh, eh = off("StartHTML"), off("EndHTML")
    sf, ef = off("StartFragment"), off("EndFragment")
    print("\nStartHTML=%s EndHTML=%s StartFragment=%s EndFragment=%s" % (sh, eh, sf, ef))
    if None in (sh, eh, sf, ef):
        raise SystemExit("头部缺字段")

    ok = True
    if raw[sh:sh + 6] != b"<html>":
        print("!! StartHTML 处不是 <html>: %r" % raw[sh:sh + 20]); ok = False
    if raw[sf - 20:sf] != b"<!--StartFragment-->":
        print("!! StartFragment 前不是注释标记: %r" % raw[sf - 30:sf]); ok = False
    if raw[ef:ef + 18] != b"<!--EndFragment-->":
        print("!! EndFragment 处不是注释标记: %r" % raw[ef:ef + 20]); ok = False
    if raw[eh - 7:eh] != b"</html>":
        print("!! EndHTML 处不是 </html>: %r" % raw[eh - 10:eh]); ok = False

    frag = raw[sf:ef]
    try:
        text = frag.decode("utf-8")
        print("\n--- Fragment 解码成功 (%d 字节 / %d 字符) ---" % (len(frag), len(text)))
        print(text[:160].replace("\n", "\\n"))
        if "\ufffd" in text:
            print("!! 出现替换字符，UTF-8 边界被切坏"); ok = False
    except UnicodeDecodeError as e:
        print("!! Fragment 不是合法 UTF-8:", e); ok = False

    print("\n结论:", "PASS 偏移全对，OneNote 能正确解析" if ok else "FAIL 有偏移错误")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
