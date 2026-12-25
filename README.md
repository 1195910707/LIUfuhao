# WebMath2Word

**把网页上的 LaTeX / KaTeX / MathJax 公式变成真正适合论文写作的 Word 排版，以及把网页/PDF/任意软件里的公式一键抓取为 MathType 源码。**

> 专为 Windows + Microsoft Word / MathType 6.9+ 论文写作打造，完全免费、本地运行、无需任何在线 API Key。

---

## 为什么做这个工具？

从 ChatGPT、Gemini、DeepSeek、Claude、知乎、arXiv 等网页复制带公式的段落直接粘贴到 Word 时，通常会遇到两个痛点：
1. **变成原始 LaTeX 源码**：例如 `If \(\mu=b_--\|\mathbf H\|_2\rho>0\) ...`，无法直接交稿。
2. **插成 Word 内置公式框会撑开行距**：论文正文里的行内符号（如 $\theta^*$、$E_k$、$b_+$）如果插成 Word 公式对象，会导致字体回退为 Cambria Math 并把上下行距撑得很丑。
3. **重敲复杂公式太慢**：看到网页或 PDF 里的复杂公式想用 **MathType** 编辑，却找不到干净源码。

**WebMath2Word** 在一个轻量级托盘工具里同时解决这两个问题。

---

## 核心功能

### 1. 网页公式 → Word 论文排版（主标签页）
提供 3 种渲染模式，按论文规范自由切换：
- **论文纯文字模式（默认，推荐）**：
  - 行内公式自动转为 **Word 普通富文本字符 + 斜体 / 加粗 / 真上下标**（零公式框、跟随正文 Times New Roman 字体、**完全不撑开上下行距**）。
  - 自动将 `∗`、`⋅` 及数学专用 Unicode 块字符（`𝐇`、`𝜽`）还原为 Times New Roman 原生字形 + 加粗/斜体属性。
  - 独立行间公式（`$$...$$`、`\[...\]`、`\begin{align*}`）和矩阵/分段函数等二维公式自动保留为 Word 原生公式（OMML）。
- **强制全纯文字模式（零公式框）**：无论行内还是行间公式全部展平为纯文字上下标。
- **全部 Word 原生公式（OMML）**：所有公式均转为 Word 内置可编辑公式对象。
- 支持 **自动监听剪贴板**（复制网页内容后直接切到 Word 按 `Ctrl+V`）、全局快捷键以及直接 **导出 `.docx`**。

### 2. 网页双击 & 任意软件截图 → 静默复制 MathType 源码（第二标签页）
- **网页双击直接抓源码（Chrome / Edge 插件）**：
  - 支持 KaTeX、MathJax v2/v3、ChatGPT、Gemini、DeepSeek、知乎、Wikipedia、arXiv 等。
  - 鼠标悬停公式显示蓝色虚线提示框，**双击整个公式**即可静默复制源码，不选中单个字母、不弹出网页划词菜单。
- **任意软件框选截图识别（`Alt+Q` 本地离线免费 OCR）**：
  - 在 PDF、CAJ、PPT、图片等任意桌面软件界面按 **`Alt+Q`**（若被占用自动回退为 `Ctrl+Alt+Q`），拖拽框选公式松开，即由本地离线 ONNX 模型（`pix2text-mfr-1.5`）自动识别并静默复制（支持深色模式自动反色）。
- **专为 MathType 6.9 优化的默认输出**：
  - 默认输出 **纯 ASCII 实体编码的 MathML**（自动将 `\mathbf{H}`、`\boldsymbol\theta` 转为标准 `mathvariant="bold"` / `"bold-italic"`，并**自动剔除公式末尾编号如 `(21)`、`\tag{21}` 与前后多余空格/占位框**，贴进 MathType 6.9 零报错、无乱码）；下拉框也可切换为 **纯 LaTeX**、**`$...$`**、**`\[...\]`**。

---

## 快速开始（3 分钟上手）

### 第 1 步：准备基础环境
- Windows 10 / 11
- 已安装 **Microsoft Office (Word)**（以及可选的 **MathType**）
- 已安装 [Python 3.9+](https://www.python.org/downloads/)（安装时勾选 *Add Python to PATH*）
- 已安装 [Node.js (LTS)](https://nodejs.org/)

### 第 2 步：一键安装依赖
克隆或下载本仓库后，双击运行：
```bat
install.bat
```
它会自动安装 `requirements.txt` 中的 Python 依赖与本地 `temml` 公式引擎。

### 第 3 步：启动工具
- **日常使用（无黑框后台托盘运行，推荐）**：双击 `start_silent.vbs`
- **调试启动（显示终端输出）**：双击 `start.bat`

### 第 4 步：安装 Chrome / Edge 浏览器插件（用于网页双击抓公式）
1. 打开扩展管理页：Chrome 访问 `chrome://extensions`，Edge 访问 `edge://extensions`
2. 打开右上角 **「开发者模式」**
3. 点击 **「加载已解压的扩展程序」**，选择本项目的 `browser_extension` 文件夹即可

> **提示**：首次使用 `Alt+Q` 截图识公式时，程序会自动从 Hugging Face 下载约 114 MB 的离线 OCR 模型到 `models/` 目录（若直连超时会自动切换国内镜像 `hf-mirror.com`），之后即可 100% 离线免费使用。

---

## 快捷键一览

| 快捷键 | 作用 |
| :--- | :--- |
| `Alt+Q`（冲突时自动改为 `Ctrl+Alt+Q`） | 在任意软件/屏幕上框选截图并离线识别公式，静默复制 MathType 源码 |
| `Ctrl+Shift+M` | 手动转换当前剪贴板中的网页公式 |
| `Ctrl+Alt+V` | 一键转换当前剪贴板并直接粘贴到当前光标所在窗口（如 Word） |

---

## 轻量化与性能表现

本工具针对长期后台驻留做了专项内存与 CPU 优化：
- **待机内存仅约 `75 MB`**（0% 闲置 CPU 占用）：启动时不预加载 OCR 模型，不常驻 `node.exe`。
- **按需无感加载**：按下 `Alt+Q` 拉起截图遮罩的同时后台并行加载 OCR 模型（约 `0.9s`，恰好被框选鼠标动作掩盖）。
- **闲置自动释放**：OCR 模型超过 **3 分钟**未使用自动卸载释放 ~270 MB 内存；`node.exe` 超过 **5 分钟**未使用自动关闭释放 ~74 MB 内存。
- **剪贴板 O(1) 快速短路**：复制普通文本或超大表格时毫秒级跳过，绝不拖慢日常复制粘贴。

---

## 常见问题（FAQ）

1. **双击网页公式没反应，或者只选中了单个字母？**
   - 请确认已在 `chrome://extensions` / `edge://extensions` 中加载（或刷新 ↻）`browser_extension`。鼠标悬停在公式上出现**蓝色虚线框**即表示插件已生效。
2. **为什么建议复制 MathML 贴进 MathType 6.9？**
   - MathType 6.9 对部分现代 LaTeX 宏（如 `\boldsymbol`、`\text`、`\begin{aligned}`）直接粘贴容易报错；转为纯 ASCII 实体编码的 MathML 后可完美兼容。若你使用新版 MathType 7 或希望直接贴 LaTeX，可在第二标签页下拉框切换为 `LaTeX 纯源码` 或 `$...$`。
3. **运行提示找不到 `MML2OMML.XSL`？**
   - 仅「全部 Word 原生公式 (OMML)」及含行间复杂公式的模式需要 Office 自带的 `MML2OMML.XSL`。工具会自动在注册表和常见 Office 目录查找；如安装路径特殊，可设置环境变量 `MML2OMML_XSL` 指向该文件。

---

## 本地测试

运行完整自动化测试套件（包含 Word COM 粘贴校验、MathType MathML 校验、离线 OCR 推理、本地桥接与插件 JS 语法校验）：
```bash
python -u test_verify.py
```

## 开源协议与致谢

本项目基于 [MIT License](LICENSE) 开源。
- 公式解析与 MathML 转换基于 [Temml](https://temml.org/)
- 离线公式 OCR 模型来自 [breezedeus/pix2text-mfr-1.5](https://huggingface.co/breezedeus/pix2text-mfr-1.5)
