# onemark：Markdown → OneNote 富文本

把 AI 输出的 Markdown 一步变成 OneNote 能认的富文本，跳过「存 md → VSCode → Markdown Preview Enhanced → 导出 HTML → 浏览器打开 → 全选复制 → 粘贴」这一长串。

---

## 一、先说清楚：你原来那套为什么必须绕那么远

这不是 OneNote 笨，是三个机制叠在一起的结果。

### 1. 剪贴板不是一个东西，是一堆"格式"

当你按 Ctrl+C，程序放进剪贴板的是一组**平行数据**，每种格式一份：

| 格式 | 内容 |
|---|---|
| `CF_UNICODETEXT` (13) | 纯文本 |
| `HTML Format` (注册名) | 带标签和样式的 HTML 片段 |
| `CF_RTF` | RTF |
| `CF_BITMAP` | 位图 |

粘贴时，目标程序**自己挑**它认识的最富的那个。OneNote 挑的是 `HTML Format`；记事本只认纯文本。

所以「粘贴 md 文本到 OneNote 变成一坨纯文本」的原因是：你复制的是纯文本，剪贴板里压根没有 HTML 那一份。

### 2. `HTML Format` 不是普通 HTML，它有一个字节偏移头部

Windows 的 `HTML Format`（俗称 CF_HTML）长这样：

```
Version:0.9
StartHTML:0000000105
EndHTML:0000003050
StartFragment:0000000227
EndFragment:0000003014
<html><head>...</head><body><!--StartFragment-->正文<!--EndFragment--></body></html>
```

四个数字是**字节偏移**，不是字符偏移。中文一个字占 3 个 UTF-8 字节 —— 如果按字符数算，偏移会一路错位，OneNote 收到的片段就是空的或者乱码。

**这是绝大多数"自己写脚本往剪贴板塞 HTML"失败的唯一原因。** 本项目里 `build_cf_html()` 严格按 `len(s.encode('utf-8'))` 累加，并且有独立校验脚本（见第五节）。

### 3. OneNote 不解析 `<style>` 块，只认 inline style，而且只认一部分

这是为什么你需要「浏览器打开 HTML」这一步。

浏览器渲染页面时，会把外部 CSS 算成每个元素的实际样式；你复制时，**浏览器把这个计算结果写成 inline style 塞进剪贴板**。OneNote 拿到的是"已经算好的样式 + 语义标签"，所以能显示。

如果直接把 HTML 文件的内容塞进剪贴板，OneNote 遇到 `<style>` 会整块丢掉 —— 然后你就得到一个有结构、没样式的白板。

所以本项目的做法是：**不依赖浏览器，自己把样式内联到元素上**（`enrich_html()`）。

还有一条：`<h1>`~`<h6>` 故意**不加** `font-size`。因为 OneNote 靠标签本身映射成大纲标题；一旦用 inline 字号覆盖，它就变成"大号正文"，笔记的大纲层级就废了。

---

## 二、怎么用

### 入口 A：剪贴板来回（最常用）

1. 在 AI 对话里选中回答，Ctrl+C
2. 双击 `onemark.bat`
3. 切到 OneNote，Ctrl+V

剪贴板被原地替换成富文本，你复制的那份 md 不会留文件。

### 入口 B：指定文件

```bash
onemark.bat D:\notes\draft.md
# 或
python onemark.py D:\notes\draft.md
```

### 入口 C：先看效果再粘

```bash
python onemark.py draft.md --out preview.html --open
```

生成 HTML 并用浏览器打开。**注意**：这个 HTML 用的是 inline style，在浏览器里看和粘进 OneNote 看，效果基本一致，可以用来预判。

### 参数

| 参数 | 作用 |
|---|---|
| 无参数 | 读剪贴板 |
| `xxx.md` | 读文件 |
| `-` | 读 stdin |
| `--out a.html` | 同时导出完整 HTML |
| `--open` | 用浏览器打开导出的 HTML |
| `--plain` | 只写纯文本（排障用） |

---

## 三、依赖

| 组件 | 状态 | 说明 |
|---|---|---|
| Python 3 | 已有（anaconda） | 需要 `beautifulsoup4`、`lxml` |
| pandoc | 已有（anaconda 2.12） | 没有也能跑，会回退到 python-markdown，但对表格/脚注支持差 |
| pywin32 | **不需要** | 剪贴板直接用 ctypes 调 Win32 API |
| VSCode / 浏览器 | **不需要** | |

为什么不用 pywin32？因为它要装包，而且同样要处理 CF_HTML 头部。ctypes 是标准库，零安装。
为什么不用 `powershell Set-Clipboard -AsHtml`？PowerShell 5.1 没有这个参数（7.0+ 才有），而且它同样不会自动补头部。

---

## 四、已知限制（诚实版）

| 项目 | 现状 | 原因 |
|---|---|---|
| **Link** | 保留可点击 | `<a href>` 原生支持 |
| **表格** | 边框、表头底色保留 | 同时给了 `border="1"` 属性和 inline style，双保险 |
| **标题层级** | 保留，映射成 OneNote 大纲 | 故意不加 font-size |
| **代码块** | 等宽字体保留，**背景色/边框可能丢** | OneNote 对 `<pre>` 的背景支持不稳定。行内代码的底色一般能保留 |
| **代码语法高亮** | **没有** | skylighting 输出的是 class，OneNote 不认 CSS 类。要做需要逐 token 内联颜色，第一版没做 |
| **数学公式** | 变成"斜体 + 上下标"的可读文本，**不是真公式** | OneNote 不认 MathML/KaTeX。要真公式得本地渲染成图片 |
| **本地图片** | 转成 `file:///` URI，**能否加载未验证** | OneNote 对本地文件引用行为不稳定，需实测 |
| **网络图片** | 保留 URL，**大概率不下载** | 粘贴是同步的，不会等网络 |

公式和图片如果要做好，正确路线是：本地把公式渲染成 PNG（matplotlib mathtext 可做），图片转成内嵌资源。这是一次单独的增强，需要时再加。

---

## 五、验证方法（不用猜）

### 1. 结构校验

```bash
python _verify_cfhtml.py
```

它从剪贴板取回 `HTML Format`，解析头部四个偏移，按**字节**切片，检查：
- `StartHTML` 处是不是 `<html>`
- `StartFragment` 前是不是 `<!--StartFragment-->`
- `EndFragment` 处是不是 `<!--EndFragment-->`
- 片段能否按 UTF-8 干净解码（没有替换字符）

输出 `PASS` 才说明 OneNote 能正确解析。**如果你看到中文笔记粘出来是空白，先跑这个。**

### 2. 肉眼校验

粘到 OneNote 后看三件事：
- 标题有没有变成 OneNote 的标题样式（左侧大纲面板能看到层级）
- 表格有没有边框
- 中文有没有乱码

### 3. 常见故障对照

| 现象 | 原因 | 处理 |
|---|---|---|
| 粘出来是纯文本 | 剪贴板里没有 HTML Format | 跑 `_verify_cfhtml.py`，多半是脚本没跑成功 |
| 粘出来空白 | 头部偏移错位 | 同上，看 PASS/FAIL |
| 中文变乱码 | 输入源编码被破坏 | 见下面的坑 |
| 有结构没样式 | 只塞了裸 HTML，没内联 | 用本项目，别自己塞 |

---

## 六、踩过的坑

**`type file.md | clip` 会把中文毁掉。**
`clip.exe` 按系统 ANSI 代码页（GBK）解释输入字节，而 md 文件是 UTF-8。结果剪贴板里是乱码，脚本读到的也是乱码。
→ 要么用 `onemark.bat file.md` 直接读文件，要么用 `Set-Clipboard -Value (Get-Content -Raw -Encoding UTF8 file.md)`。

**`.bat` 必须存成「纯 ASCII + CRLF」，否则双击报一堆"不是内部或外部命令"。**

实测踩过：bat 用 UTF-8 存中文、换行是 LF，双击后 cmd 报
`'硶锛?rem' 不是内部或外部命令`、`'o' 不是内部或外部命令`、`系统找不到指定的路径`。
两个原因叠加：

1. **cmd 只认 CRLF 换行。** 纯 LF 的文件会被按错误边界解析，多行粘成一行。
2. **cmd 按当前代码页（简体中文 = GBK/936）读文件字节。** UTF-8 的中文（`——` 是 `E2 80 94`）
   在 GBK 下是乱码，其中某些字节被当成命令分隔符，把后面的 `set "RC=..."` 也拆坏。

→ 正确做法：**bat 里只写 ASCII，中文提示交给 Python**。Python 3.6+ 往 Windows 控制台
写 Unicode 走 `WriteConsoleW`，不经过代码页，所以中文正常显示，**不需要 `chcp 65001`**。
（加了 `chcp` 反而更糟：切换代码页后 cmd 对同一文件的读取位置会错乱。）

验证：`od -c onemark.bat | head -3` 应看到 `\r \n`，且全文没有 `0x80` 以上的字节。

**双击两次会降级。**
第一次双击后剪贴板被换成富文本；如果没去粘贴、又双击一次，脚本读到的已经是降级后的纯文本，
再转一次格式更少。→ **每次都重新复制源 md，再双击。**

**`timeout` 可能被 Git Bash 的同名命令抢走。**
如果从 Git Bash 里调 bat，`timeout /t 3` 会走到 GNU 版并报
`invalid time interval '/t'`。双击（explorer 启动）不受影响。
现在的版本干脆不用 `timeout`：Python 侧 `--hold` 参数自己 sleep 3 秒再退出，跨环境一致。

**OneNote 的 COM 接口在这台机器上不通。**
`OneNote.Application` 的 ProgID 和 CLSID 都注册了，但类型库加载报 `TYPE_E_CANTLOADLIBRARY (0x80029C4A)` —— Office ClickToRun 的 64 位注册视图问题。所以"程序直接往 OneNote 写页面"这条路走不了，剪贴板是唯一可靠入口。
（就算打通，OneNote 的 `UpdatePageContent` XML 也只能写很有限的格式，不如 HTML 剪贴板。）

---

## 七、文件清单

| 文件 | 作用 |
|---|---|
| `onemark.py` | 主程序 |
| `onemark.bat` | 双击入口 / 命令行包装 |
| `_verify_cfhtml.py` | 剪贴板格式校验器 |
| `_sample.md` | 覆盖各元素的测试样例 |
