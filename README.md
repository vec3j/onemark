# onemark

> 把 Markdown 变成 OneNote 能直接粘贴的富文本。

复制一段 Markdown → 跑一条命令 → 在 OneNote 里 `Ctrl+V`。标题、表格、加粗、列表、代码块都保留。

不需要 VSCode，不需要 Markdown Preview Enhanced，不需要「导出 HTML → 浏览器打开 → 全选复制」那一整套。

**Windows 10/11 · Python 3.8+ · 零 GUI 依赖**

---

## 它解决的问题

把 AI 对话里的 Markdown 直接粘进 OneNote，得到的是一坨带 `##` 和 `**` 的纯文本 —— 因为剪贴板里只有纯文本那一份数据，OneNote 想要的是 HTML。

常见的绕法是：存成 `.md` → VSCode 打开 → Markdown Preview Enhanced 导出 HTML → 浏览器打开 → 全选复制 → 粘贴。

这条链路里 VSCode 和浏览器的唯一作用，是**把 Markdown 渲染成带样式的 HTML**。onemark 自己做完这件事，所以整条链路缩成一次命令。

---

## 快速开始

### 1. 安装

```bash
git clone https://github.com/vec3j/onemark.git
cd onemark
pip install beautifulsoup4 lxml
```

`pandoc` 可选但推荐，它处理表格、脚注、任务列表更准：

```bash
winget install --id JohnMacFarlane.Pandoc
```

没有 pandoc 也能跑，会退回 Python 的 `markdown` 库（需要 `pip install markdown`），但复杂表格和脚注支持会弱一些。

### 2. 先看效果（不碰剪贴板）

```bash
python onemark.py _sample.md --out preview.html --open
```

`_sample.md` 覆盖了标题、列表、表格、代码块、引用、公式，用浏览器打开就能看到转换结果。

### 3. 日常用法

**方式 A：剪贴板来回（最常用）**

```text
1. 选中任意 Markdown 文本，Ctrl+C
2. python onemark.py        ← 或者双击 onemark.bat
3. 切到 OneNote，Ctrl+V
```

脚本读出剪贴板里的 Markdown，转成富文本，**覆盖写回同一个剪贴板**，你再去粘贴。中间不产生任何文件。

> 顺序不能反：必须先复制、再运行。剪贴板里始终只有一份数据，被覆盖后原来那份纯文本就没了。

**方式 B：指定文件**

```bash
python onemark.py path/to/draft.md
```

**方式 C：只看不做**

```bash
python onemark.py path/to/draft.md --out out.html --open
```

### 命令行参数

| 参数 | 作用 |
|---|---|
| 无参数 | 读剪贴板 |
| `xxx.md` | 读文件 |
| `-` | 读 stdin |
| `--code` | 把整段输入当作代码块（贴的是无围栏代码时用这个） |
| `--no-math` | 不渲染公式，保留 LaTeX 原文 |
| `--out out.html` | 导出完整 HTML（同时仍写剪贴板） |
| `--open` | 用浏览器打开导出的 HTML |
| `--plain` | 只写纯文本，不写富文本（排障用） |

Windows 用户如果习惯双击，`onemark.bat` 已经处理好了编码和等待逻辑；Python 不在 PATH 里的话，改 bat 里的 `PY` 变量。

---

## 为什么不能直接把 HTML 塞进剪贴板

有三个机制叠加，绕不开。

### 1. 剪贴板是一组平行数据，不是一个字符串

按 `Ctrl+C` 时，程序放入的是多份数据：`CF_UNICODETEXT`（纯文本）、`HTML Format`（带标签的片段）、`CF_RTF`、`CF_BITMAP` 等。**粘贴时由目标程序自己挑**它认识的最富的那份 —— OneNote 挑 `HTML Format`，记事本只认纯文本。

### 2. `HTML Format`（CF_HTML）有一个字节偏移头部

```text
Version:0.9
StartHTML:0000000105
EndHTML:0000003050
StartFragment:0000000227
EndFragment:0000003014
<html><head>…</head><body><!--StartFragment-->正文<!--EndFragment--></body></html>
```

四个数字是**字节偏移**，不是字符偏移。中文一个字占 3 个 UTF-8 字节 —— 按字符数算，偏移一路错位，OneNote 收到的是空白或乱码。

这是绝大多数「自己写脚本往剪贴板塞 HTML」失败的原因。本项目里 `build_cf_html()` 严格按 UTF-8 字节累加，并且附带独立校验脚本。

### 3. OneNote 不解析 `<style>` 块，只认 inline style

浏览器那一步的真正作用：渲染时把外部 CSS 算成每个元素的实际样式，复制时写进剪贴板。OneNote 拿到的是「算好的样式 + 语义标签」。

直接塞原始 HTML 文件，OneNote 会把 `<style>` 整块丢掉，得到有结构、没样式的白板。

所以 `enrich_html()` 自己把样式内联到元素上，不依赖浏览器。

还有一个反直觉的点：`<h1>`~`<h6>` **故意不加** `font-size`。OneNote 靠标签本身映射成大纲标题，一旦被 inline 字号覆盖，就退化成「大号正文」，笔记的大纲层级会丢。

---

## 数学公式

行内 `$...$`、`\(...\)`，块级 `$$...$$`、`\[...\]`，默认都会渲染成图片嵌入笔记。

| 写法 | 类型 |
|---|---|
| `$E=mc^2$` | 行内，随文字走 |
| `\(E=mc^2\)` | 行内 |
| `$$E=mc^2$$` | 块级，居中 |
| `\[E=mc^2\]` | 块级，居中 |

渲染用 matplotlib 的 mathtext，**不需要装 LaTeX**。`\frac`、`\int`、`\sum`、`\sqrt`、`\text{}`、希腊字母、上下标都支持；220 dpi 渲染、透明背景，显示时按 96/220 折算尺寸。

超出 mathtext 子集的语法（`\begin{aligned}`、部分 `\mathbb`、自定义宏）会**降级成等宽原文并打印警告**，内容不会丢。整个功能可以 `--no-math` 关掉。

**代码块和行内代码里的 `$` 不会被当成公式** —— 这是硬要求，shell 脚本里 `$` 太密。

## 转换效果

| 元素 | 效果 | 说明 |
|---|---|---|
| 标题 h1–h6 | ✅ 映射成 OneNote 大纲层级 | 左侧大纲面板可见 |
| 表格 | ✅ 边框 + 表头底色 | `border` 属性与 inline style 双保险 |
| 加粗 / 斜体 / 删除线 | ✅ | |
| 有序 / 无序 / 嵌套列表 | ✅ | |
| 链接 | ✅ 可点击 | |
| 行内代码 | ✅ 等宽 + 浅底 | |
| 代码块 | ✅ 等宽字体与内容原样保留，背景色可能丢 | `$`、`${VAR}` 等字符不做任何替换，shell 代码不会被破坏 |
| 代码语法高亮 | ❌ 无 | OneNote 不认 CSS class，需要逐 token 内联颜色 |
| 数学公式 | ✅ 本地渲染成 PNG 后嵌入 | matplotlib mathtext，无需装 LaTeX；超出子集的语法降级为原文 |
| 本地图片 | ⚠️ 转成 `file:///` 引用，加载行为不稳定 | 未做广泛验证 |
| 网络图片 | ❌ 大概率不下载 | 粘贴是同步的，不会等网络 |

如果你需要真公式，正确路线是本地把公式渲染成 PNG（matplotlib mathtext 可以）再嵌入，属于单独增强。

---

## 平台说明

**仅支持 Windows。** 原因不是偷懒，是 CF_HTML 本身就是 Windows 剪贴板格式，macOS / Linux 没有等价的原生富文本剪贴板协议（macOS 的 `NSPasteboard` 有 `public.html`，但 OneNote 在 macOS 上走的是另一套，不通用）。

不用 `pywin32`：剪贴板直接用标准库 `ctypes` 调 Win32 API，少一个依赖，也避免版本不匹配。也不用 `Set-Clipboard -AsHtml`：PowerShell 5.1 没这个参数，且它同样不会补 CF_HTML 头部。

---

## 验证它有没有真的写对

先跑纯转换自检，不碰剪贴板，几秒钟：

```bash
python _selftest.py
```

它检查：`$` 与 shell 变量是否原样保留、换行有没有膨胀、表格和标题结构、CF_HTML 偏移是否对齐。

再校验剪贴板里的真实数据：

```bash
python _verify_cfhtml.py
```

从剪贴板取回 `HTML Format`，解析四个偏移，按字节切片，检查：

- `StartHTML` 处是不是 `<html>`
- `StartFragment` 前是不是 `<!--StartFragment-->`
- `EndFragment` 处是不是 `<!--EndFragment-->`
- 片段能否按 UTF-8 干净解码（无替换字符）

输出 `PASS` 才表示 OneNote 能正确解析。**粘出来空白时先跑这个**，比反复重试有效。

---

## 常见问题

**粘出来还是纯文本**

剪贴板里没有 `HTML Format`，通常是脚本没跑成功。跑 `_verify_cfhtml.py` 看结果。

**粘出来是空白**

CF_HTML 头部偏移算错。同上，看校验输出。

**中文变乱码**

输入源编码被破坏。最常见的来源是用 `clip.exe` 喂数据：

```powershell
# 错误：clip 按 GBK 解释 UTF-8 字节，中文必乱
type draft.md | clip
```

改成直接传文件：`python onemark.py draft.md`，或者用 PowerShell 的 `Set-Clipboard -Value (Get-Content -Raw -Encoding UTF8 draft.md)`。

**代码粘进去以后 `$` 没了、引号变弯、`*` 也不见了**

分两种情况：

- **代码用 ``` 围栏包着** → 不会。围栏内部不做任何 Markdown 解析。
- **代码是裸贴的（没有围栏）** → 会。Markdown 把它当正文处理，四件事同时发生：
  `$...$` 被当公式吃掉 `$`、`"` 变成 `“ ”`、`*...*` 变成斜体、所有换行被合并成一段。

解决办法是给围栏，或者告诉脚本这段是代码：

```bash
python onemark.py script.sh --code
```

脚本检测到"像代码但没围栏"时会在 stderr 打一条警告，不会擅自改变输出。

（早期版本还有一个额外 bug：在已生成的 HTML 上跑正则兜底公式，连围栏内的 `$` 也一起吞掉。那段逻辑已删除，`_selftest.py` 里锁了这条。）

**连续跑两次会降级**

第一次跑完剪贴板已经是富文本；不粘贴又跑一次，读到的是降级后的纯文本，再转格式更少。**每次都重新复制源 Markdown。**

**能不能直接写入 OneNote，不用 Ctrl+V**

理论上 OneNote 有 COM 接口（`UpdatePageContent`），但它只能写很有限的格式，而且实际环境里经常因为 Office 的注册视图问题加载不了类型库（`TYPE_E_CANTLOADLIBRARY`）。剪贴板是唯一稳定、保真度最高的入口。

**`.bat` 双击报「不是内部或外部命令」**

如果你改过 bat：cmd 只认 CRLF 换行，且按当前代码页（中文系统是 GBK）读文件字节。含 UTF-8 中文的 bat 会被解析错位。本仓库的 `.gitattributes` 已用 `*.bat -text` 锁定按原样存储，别用编辑器把它转成 LF 或加 BOM。

---

## 项目结构

| 文件 | 作用 |
|---|---|
| `onemark.py` | 主程序：md → HTML → 内联样式 → CF_HTML → 剪贴板 |
| `onemark.bat` | Windows 双击入口，纯 ASCII + CRLF |
| `_verify_cfhtml.py` | 剪贴板格式校验器 |
| `_sample.md` | 覆盖各元素的测试样例 |
| `_test_dollar.md` | 含 `$` / shell 变量的回归样例 |
| `_test_bare_code.md` | 无围栏的 shell 代码，测 `--code` |
| `_test_math.md` | 各类公式定界符，测渲染与代码块隔离 |
| `_selftest.py` | 回归自检，不碰剪贴板 |
| `sample_output.html` | 转换结果示例，可直接浏览器打开看 |

---

## License

暂未指定。如果要在项目里使用，先开 issue 说一声。
