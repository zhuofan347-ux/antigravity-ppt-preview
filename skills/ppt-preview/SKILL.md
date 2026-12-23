---
name: ppt-preview
description: 在 Google Antigravity 侧栏中打开并预览本地 PowerPoint (.pptx/.ppt/.potx) 演示文稿。当用户要求预览 PPT、查看幻灯片、在侧栏打开演示文稿，或检查刚生成的 PPT 视觉效果时使用。
---

# PPT 侧栏预览技能

当用户希望预览本地 `.pptx`、`.ppt` 或 `.potx` 文件时，使用 `ppt-preview_ppt_preview` MCP 服务器提供的 `open_ppt_preview` 工具，直接在侧栏中展示高清幻灯片视图。

## 使用方法

1. 如果用户指定了本地 PPT 文件路径，调用 `open_ppt_preview` 并传入 `filePath`（必要时可传入 `slideNumber` 跳转到指定页，以及 `forceRefresh: true` 强制刷新刚修改过的文件）：
   - `filePath`: 本地 `.pptx` / `.ppt` / `.potx` 的绝对路径。
   - `slideNumber`: （可选）初始跳转的页码（从 1 开始）。
   - `forceRefresh`: （可选）布尔值，刚修改完文件需要忽略缓存重新渲染时设为 `true`。
2. 如果用户只是想打开预览面板自己选文件或查看最近打开的记录，直接以空参数 `{}` 调用 `open_ppt_preview`。
3. 在生成或修改完 `.pptx` 文件后，主动调用 `open_ppt_preview(filePath=..., forceRefresh=true)` 即可实时刷新侧栏中的预览画面。
