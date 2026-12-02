# 倾角 55° 情景下的水汽输送

这是**加粗**、*斜体*、`inline code` 和 [一个链接](https://example.com)。

## 关键结论

1. 2-bar 情景下，Margaritifer Sinus 的降水增加约 **3.2 倍**
2. 1.5-bar 情景下增幅收窄
   - 子项 A：纬向风加强
   - 子项 B：经向输送受限

> 引用块：所有数值基于 LMD Mars GCM 的 10 年气候态。

| 参数 | 10° | 55° | 变化 |
|---|---|---|---|
| 地表气压 (bar) | 2.0 | 1.5 | -25% |
| 年均降水 (mm) | 1.4 | 4.5 | +221% |

```python
def moisture_flux(q, u):
    return q * u   # kg/(m*s)
```

行内公式示例：$q = \rho q_v u$ 以及一个较长的公式 $$\int_0^{z} \rho q_v w \, dz$$
