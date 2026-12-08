# -*- coding: utf-8 -*-
"""探针：把同一张公式图用两种方式嵌进 CF_HTML，看 OneNote 认哪种。"""
import base64
import os
import struct
import sys
import tempfile

import matplotlib
matplotlib.use("Agg")
matplotlib.rcParams["savefig.transparent"] = True
matplotlib.rcParams["savefig.facecolor"] = "none"
from matplotlib import mathtext

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from onemark import build_cf_html, write_clipboard

DPI = 220


def png_size(path):
    with open(path, "rb") as f:
        head = f.read(24)
    return struct.unpack(">II", head[16:24])


def main():
    tex = r"$N_{\mathrm{states}}=2^n$"
    d = os.path.join(tempfile.gettempdir(), "mathtest")
    os.makedirs(d, exist_ok=True)
    png = os.path.join(d, "probe.png")
    mathtext.math_to_image(tex, png, dpi=DPI, format="png")

    w, h = png_size(png)
    cw, ch = w * 96 / DPI, h * 96 / DPI
    print("png: %dx%d px  ->  css %.0fx%.0f px" % (w, h, cw, ch))

    b64 = base64.b64encode(open(png, "rb").read()).decode("ascii")
    uri = "file:///" + png.replace("\\", "/")

    html = (
        '<p style="font-family:Microsoft YaHei UI;font-size:14px;">'
        "<b>① 本地文件 file:///</b></p>"
        '<p><img src="%s" width="%d" height="%d"></p>'
        '<p style="font-family:Microsoft YaHei UI;font-size:14px;">'
        "<b>② data URI 内嵌</b></p>"
        '<p><img src="data:image/png;base64,%s" width="%d" height="%d"></p>'
        '<p style="font-family:Microsoft YaHei UI;font-size:14px;">'
        "<b>③ 对照组：纯文字</b></p>"
        "<p>N_states = 2^n</p>"
        % (uri, cw, ch, b64, cw, ch)
    )

    write_clipboard(build_cf_html(html), "onemark 图片嵌入测试")
    print("已写入剪贴板")
    print("file:///  ->", uri)


if __name__ == "__main__":
    main()
