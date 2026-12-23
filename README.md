# PPT 侧栏预览 (antigravity-ppt-preview)

专为 **Google Antigravity** 打造的本地 PowerPoint 侧栏预览插件（基于 MCP App）。支持在生成或修改 `.pptx` / `.ppt` / `.potx` 演示文稿后，**自动在侧栏弹出并实时刷新高清预览**，无需手动打开文件所在位置。

## 核心特性

- **生成后自动侧栏预览**：内置常驻插件规则（`rules/AGENTS.md`），每次由 Google Antigravity 创建、生成或修改本地 PPT 后，自动触发侧栏渲染与刷新。
- **侧栏原生入口**：同时注册右侧栏 `+` 菜单入口（`aux_pane`）与左侧导航入口（`global`），随时可直接点击打开面板。
- **支持最大 50 MB 大型演示文稿**：采用高质量 JPEG 导出、单页自动体积压缩守卫（保障每页传输稳定低于 MCP 1 MiB 限制）、元数据动态裁剪及前端并发限流 + LRU 内存缓存，轻松预览含大量高清图表与显微照片的 20–50 MB 大文件。
- **高保真多引擎渲染**：
  - Windows 优先调用本机 **Microsoft PowerPoint COM** 无窗口静默导出高清 JPEG（1440–1600px），完整保留中文字体、图表、SmartArt 与复杂排版。
  - 自动降级兼容 **WPS Presentation COM** 与 `python-pptx` 纯文本大纲兜底。
- **智能磁盘缓存**：基于文件路径、修改时间和大小自动缓存渲染结果（自动管理缓存上限 ≤ 500 MB），再次打开毫秒级响应；支持工具栏一键强制刷新。
- **丰富浏览与 AI 联动体验**：
  - **三种视图模式**：单页演示 / 连续垂直滚动 / 缩略图网格总览 + 可折叠底部缩略图胶片条
  - **便捷打开方式**：支持直接弹出 Windows 原生文件选择对话框选择本地 PPT，或粘贴文件路径回车打开，自动记录最近打开历史
  - **演讲者备注与全文检索**：折叠面板查看/复制演讲者备注，支持按关键词检索幻灯片标题、正文与备注
  - **对话上下文联动**：支持将当前页正文与演讲者备注一键「引用此页」附加到下一条对话消息，便于直接让 AI 优化该页排版与内容

## 快速安装（开箱即用）

本仓库已包含预编译的单文件构建产物（`dist/server.cjs` 与 `dist/app.html`），无需安装依赖或重新构建即可直接使用：

1. 将本仓库克隆（或下载解压）到 Google Antigravity 插件目录：

   **Windows (PowerShell)：**
   ```powershell
   git clone https://github.com/zhuofan347-ux/antigravity-ppt-preview.git "$env:USERPROFILE\.gemini\config\plugins\ppt-preview"
   ```

   **macOS / Linux：**
   ```bash
   git clone https://github.com/zhuofan347-ux/antigravity-ppt-preview.git ~/.gemini/config/plugins/ppt-preview
   ```

2. Google Antigravity 会自动发现并启用 `ppt-preview` 插件（若桌面端侧栏 `+` 菜单暂未显示，刷新界面或重启桌面端即可）。

> **运行环境要求**：
> - 已安装 [Node.js](https://nodejs.org/)（v20+）
> - Windows 下推荐安装 Microsoft PowerPoint 或 WPS Office 以获得 100% 高保真渲染

## 快捷键一览

| 按键 | 功能 |
| :--- | :--- |
| `←` / `↑` / `PageUp` | 上一页 |
| `→` / `↓` / `PageDown` / `Space` | 下一页 |
| `Home` / `End` | 跳转首页 / 末页 |
| `+` / `-` / `0` | 放大 / 缩小 / 适应窗口 |
| `Ctrl` + 滚轮 | 自由缩放（放大后可拖拽平移） |
| `1` / `2` / `3` 或 `G` | 切换 单页 / 滚动 / 网格总览 |
| `N` | 展开/收起演讲者备注 |
| `Ctrl + F` | 页内全文检索 |

## 二次开发与本地构建

如需修改源码并重新打包：

```bash
npm install
npm run build
```

构建脚本（`scripts/build.mjs`）会将前端界面打包内联为单文件 `dist/app.html`，并将 MCP 服务端打包为自包含单文件 `dist/server.cjs`。

## 目录结构

```text
ppt-preview/
├── plugin.json             # 插件清单与元信息
├── mcp_config.json         # MCP 服务器启动配置
├── assets/logo.svg         # 插件图标
├── rules/AGENTS.md         # 生成/修改 PPT 后自动触发侧栏预览的常驻规则
├── skills/ppt-preview/     # 配套技能说明
├── dist/                   # 预编译单文件产物（server.cjs & app.html）
├── src/
│   ├── server.ts           # MCP App 服务端入口
│   ├── renderer.ts         # 多引擎 PPT 渲染与智能缓存层
│   └── ui/                 # 侧栏交互式前端界面源码
└── scripts/build.mjs       # esbuild 单文件打包脚本
```
