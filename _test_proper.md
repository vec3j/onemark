## 1. 先理解偏置项 b 是什么

原文中的公式：

\[ O=XW+b \]

其中：

- \(X\)：输入数据矩阵。
- \(W\)：权重矩阵。
- \(b\)：偏置向量（Bias）。

在这个例子中：

\[ X\in\mathbb{R}^{256\times784} \]

表示有 256 张图片。偏置例如：

\[ b= \begin{bmatrix} 0.2&-0.1&0.5&0.3&0.1 \end{bmatrix} \]

## 4. 用 PyTorch 验证

```python
import torch
XW = torch.tensor([[1., 2., 3.]])
b = torch.tensor([0.1, 0.2, 0.3])
O = XW + b
```

最终：

\[ \boxed{ O= \begin{bmatrix} 1.1&2.2&3.3\\ 4.1&5.2&6.3 \end{bmatrix} } \]

\[ \underbrace{O}_{256\times10} = \underbrace{X}_{256\times784} \underbrace{W}_{784\times10} + \underbrace{b}_{10} \]
