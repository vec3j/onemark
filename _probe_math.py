# -*- coding: utf-8 -*-
"""探针：验证两条公式渲染路线对常见语法的支持度与耗时。"""
import time
import os
import tempfile

import matplotlib
matplotlib.use("Agg")
from matplotlib import mathtext

CASES = [
    ("basic", r"$N_{\text{states}}=2^n$"),
    ("mathrm", r"$N_{\mathrm{states}}=2^n$"),
    ("greek", r"$\rho q_v w$"),
    ("frac", r"$\frac{\partial q}{\partial t}$"),
    ("int", r"$\int_0^{z}\rho q_v w\,dz$"),
    ("subsup", r"$x_i^2$"),
    ("sqrt", r"$\sqrt{\frac{a}{b}}$"),
]

out = os.path.join(tempfile.gettempdir(), "mathtest")
os.makedirs(out, exist_ok=True)

print("=== matplotlib mathtext ===")
for name, tex in CASES:
    p = os.path.join(out, name + ".png")
    t0 = time.time()
    try:
        mathtext.math_to_image(tex, p, dpi=200)
        dt = (time.time() - t0) * 1000
        size = os.path.getsize(p) if os.path.exists(p) else 0
        print("  %-8s OK    %6.0f ms  %5d B" % (name, dt, size))
    except Exception as e:
        print("  %-8s FAIL  %s" % (name, type(e).__name__ + ": " + str(e)[:80]))
