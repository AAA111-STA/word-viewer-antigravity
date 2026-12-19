<p align="center">
  <img src="./assets/cover.jpg" alt="Word Viewer for Antigravity" width="100%" />
</p>

<h1 align="center">Word Viewer for Antigravity</h1>

<p align="center">
  在 <strong>Antigravity</strong> 内直接查看、搜索、导航与实时预览 Microsoft Word（<code>.docx</code>）文档的正式插件（Plugin + MCP App + Sidecar Web UI）。
</p>

<p align="center">
  <a href="https://github.com/AAA111-STA/word-viewer-antigravity/releases"><img src="https://img.shields.io/badge/version-1.1.0-2563eb?style=flat-square" alt="Version 1.1.0" /></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-10b981?style=flat-square" alt="MIT License" /></a>
  <img src="https://img.shields.io/badge/Node.js-%E2%89%A520-339933?style=flat-square" alt="Node.js >= 20" />
  <img src="https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-64748b?style=flat-square" alt="Cross Platform" />
</p>

---

## 核心特性

- **双引擎高保真排版 + 学术公式增强**：
  - **分页模式（`docx-preview`）**：还原 Word 真实纸张、页边距、页眉页脚、表格与图片，自动适应侧边栏宽度。
  - **流式阅读模式（`mammoth`）**：适合窄侧边栏和深色主题流畅阅读。
  - **完整 OMML → MathML 数学公式渲染**：支持分式、求和/积分上下限、同时上下标（$M_k^2$）、顶标（$\hat{y}_i$）、根号、矩阵与定界符，分页与流式模式均可清晰呈现学术数学字体。
- **点击聊天胶囊直达右侧预览（`sidecar://`）**：
  - 内置 Sidecar Web UI 与插件常驻规则，启用后 AI 在对话中引用、生成或修改 `.docx` 文件时会自动输出可点击的 `sidecar://word-viewer/viewer/?file=...` 胶囊，点一下即可在右侧直接打开对应文档（支持定位到指定章节）。
- **与 AI 双向联动（MCP App 模式）**：
  - AI 调用 `open_word_document` 可主动在右侧打开或跳转章节；
  - 选中文档正文中的任意段落，一键 **「添加到对话框」**（挂载为输入框上下文胶囊）或直接发送给 AI **「解读 / 润色」**。
- **编辑实时热刷新（Live Watch）**：
  - 基于文件指纹（`mtime + size + 头尾哈希`）轻量监听变更；当结合 Word 编辑工具（如 `word-mcp-live`、`microsoft-wps-live`、`python-docx`）或外部 Word/WPS 保存文档后，右侧自动原位刷新并保持滚动进度。
- **打开电脑上任意 Word 文档**：
  - 支持顶部直接输入任意本机绝对路径、内置全盘符/文件夹浏览器（支持 Windows `C:\`、`F:\` 等盘符与 macOS/Linux 目录），以及直接**拖拽 / 上传 `.docx`** 离线查看。
- **章节大纲、页内搜索、批注与修订审阅**：
  - 自动解析中英文 Word 标题大纲，支持目录跳转、关键词搜索高亮（`Ctrl+F`）以及批注与修订（插入/删除）审阅面板。
- **Markdown / 对话一键生成规范 Word（`.docx`）**：
  - 内置 `export_markdown_to_docx` 工具与界面「新建 / Markdown 转 Word」弹窗，自动将 Markdown 标题、表格、代码块及 LaTeX 公式（`$...$` / `$$...$$`）转换为 **Word 原生可编辑 OMML 公式**与**标准学术三线表**，生成后自动在右侧预览。
- **全格式导出 & 审阅报告导出**：
  - 顶部「导出」菜单支持将当前 `.docx` 导出为 **PDF**（自动检测本机 Word/WPS/LibreOffice 直出，或优雅回退到打印另存 PDF）、**另存 `.docx` 副本**、**Markdown（保留 LaTeX 公式与表格）**、**独立离线 HTML**；
  - 一键将文档大纲、批注（Comments）与修订记录（Track Changes）打包导出为 **审阅报告（`.docx` / `.md`）**。
- **零运行依赖开箱即用**：
  - 构建产物为单文件 MCP Server、单文件离线 MCP App 和静态 Sidecar 资源，终端用户无需 `npm install`。

---

## 快速安装（推荐普通用户）

前置要求：电脑已安装 **Node.js ≥ 20**。

1. 前往 [Releases](https://github.com/AAA111-STA/word-viewer-antigravity/releases) 下载最新的 `word-viewer-v1.1.0.zip` 并解压。
2. 运行一键安装脚本：
   - **Windows（PowerShell）**：
     ```powershell
     powershell -ExecutionPolicy Bypass -File .\install.ps1
     ```
   - **macOS / Linux**：
     ```bash
     bash ./install.sh
     ```
   *(或手动将解压出的 `word-viewer/` 目录复制到 `~/.gemini/config/plugins/word-viewer/`，Windows 为 `%USERPROFILE%\.gemini\config\plugins\word-viewer\`。)*
3. **重启一次 Antigravity** 以启动 Word Viewer Sidecar，即可直接使用！

---

## 从源码构建与本地开发

```bash
# 1. 安装依赖
npm install
npm --prefix server install
npm --prefix web install

# 2. 类型检查、构建与端到端测试
npm run typecheck
npm run build
npm test

# 3. 一键同步安装到本机 Antigravity 插件目录
npm run install:local

# 4. 生成可分发的 Release 压缩包 (release/word-viewer-v1.1.0.zip)
npm run package
```

---

## 项目结构

```text
word-viewer-antigravity/
├── assets/                  # GitHub 封面图
├── demo/                    # 演示用 .docx（含表格、OMML 公式、批注与修订）
├── plugin/                  # 自包含的 Antigravity 插件目录
│   ├── plugin.json          # 插件清单
│   ├── mcp_config.json      # MCP Server 启动配置
│   ├── assets/logo.svg      # 插件图标
│   ├── rules/AGENTS.md      # 常驻规则：为 .docx 自动输出可点击 sidecar:// 胶囊
│   ├── skills/word-viewer/  # 指导 AI 打开/刷新 Word 预览的 Skill
│   ├── sidecars/viewer/     # Sidecar Web UI（点击聊天胶囊右侧直达）
│   └── dist/                # 构建产物（server.mjs + app.html）
├── server/                  # MCP Server 与 Sidecar 后端源码 (TypeScript)
├── web/                     # React + Vite 前端查看器与 OMML→MathML 引擎
└── scripts/                 # 构建、本地安装与 Release 打包脚本
```

## License

[MIT](./LICENSE) © [AAA111-STA](https://github.com/AAA111-STA)
