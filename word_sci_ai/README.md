# WordSciAI — SCI 论文写作专属 Word 插件

专为 **Microsoft Word (Windows 64-bit)** 打造的 SCI 论文写作 AI 助手：
- **Word 顶部原生「SCI AI」选项卡**：包含「打开/隐藏侧边栏」「一键修订润色」「审稿批注审查」「API 与术语设置」。
- **自动贴靠 Word 右侧的现代侧边栏**：仅在 Word 或侧边栏激活时置顶，不遮挡文献阅读器或浏览器。
- **引文与公式绝对保护**：自动识别并锁定 **Zotero / EndNote 引文域代码**、**MathType 6 公式**、**Word 原生公式 (OMath)**、图片与脚注，模型输出后逐一校验占位符完整性。
- **原生修订模式（Track Changes）**：以词级红线对比写入 Word 修订模式，并包裹在单个 `UndoRecord` 中（支持 `Ctrl+Z` 一键整体撤销）。
- **审稿人视角批注**：不改原文，直接在对应句子旁插入 Word 原生批注。
- **OpenAI 兼容接口**：支持 DeepSeek、OpenAI、硅基流动、各类中转及本地 Ollama，支持自定义领域术语表（Glossary）。

## 快速开始

1. 双击运行 `install.bat`（自动编译 64 位 Word Ribbon 加载项并注册到当前用户 `HKCU`，无需管理员权限）。
2. 重启 Microsoft Word，即可在顶部菜单栏看到 **「SCI AI」** 选项卡。
3. 点击任意按钮即可自动拉起侧边栏（也可手动双击 `start_silent.vbs` 无黑框启动，或 `start.bat` 调试启动）。
4. 在「⚙ 设置与术语」中填入你的 API Key 并点击「测试连接」和「保存配置」。

## 卸载

双击运行 `uninstall.bat` 即可清除注册表中的 Word 选项卡配置。
