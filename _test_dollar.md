## 围栏代码块

```bash
_path_prepend() {
    case ":${PATH:-}:" in
        *":$1:"*) ;;
        *) PATH="$1:${PATH:-}" ;;
    esac
}
```

## 裸行内（无围栏）

价格是 $5，变量是 $1，默认值是 ${PATH:-}，结尾还有一个单独的 $。

## 公式

行内：$q = \rho q_v u$

块级：

$$
\int_0^z \rho q_v w \, dz
$$
