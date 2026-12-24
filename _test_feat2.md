4. 10 m 风：u/v 分量 → 风速 + 风向环形编码
转换对象
10u, 10v（m/s，10 m 风的东向/北向分量） → ws10（风速）+ wd10_sin, wd10_cos（风向 sin/cos）

为什么转换
模型可以直接学 (u, v)，但转成风速和风向语义更清晰。

Python 实现

python
def wsdir(u: pd.Series, v: pd.Series):
    ws = np.sqrt(u * u + v * v)
    wd = (270.0 - np.degrees(np.arctan2(v, u))) % 360.0
    rad = np.radians(wd)
    return ws, np.sin(rad), np.cos(rad)

out["ws10"], out["wd10_sin"], out["wd10_cos"] = wsdir(interp["10u"], interp["10v"])
