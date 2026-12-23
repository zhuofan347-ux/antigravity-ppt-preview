import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { z } from 'zod';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  registerAppResource,
  registerAppTool,
  RESOURCE_MIME_TYPE,
} from '@modelcontextprotocol/ext-apps/server';
import {
  type DeckManifest,
  formatBytes,
  MAX_FILE_SIZE_MB,
  PptRendererStore,
  pickLocalPptFile,
} from './renderer';

const APP_URI = 'ui://ppt-preview/app.html';

/**
 * 解析命令行参数中的持久化数据目录（支持 --data-dir=... 和 --data_dir=...）
 */
function resolveDataDir(argv: string[]): string {
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg.startsWith('--data-dir=')) {
      return arg.slice('--data-dir='.length);
    }
    if (arg.startsWith('--data_dir=')) {
      return arg.slice('--data_dir='.length);
    }
    if ((arg === '--data-dir' || arg === '--data_dir') && argv[i + 1]) {
      return argv[i + 1];
    }
  }
  return path.join(os.homedir(), '.gemini', 'config', 'plugin-data', 'ppt-preview');
}

/**
 * 读取单文件 HTML 视图（支持环境变量 PPT_PREVIEW_APP_HTML 便于开发热重载）
 */
async function readAppHtml(): Promise<string> {
  const overridePath = process.env.PPT_PREVIEW_APP_HTML;
  const htmlPath = overridePath
    ? path.resolve(overridePath)
    : path.join(__dirname, 'app.html');
  return fs.readFile(htmlPath, 'utf8');
}

/**
 * 按总页数动态裁剪演示文稿元数据，保证哪怕 200 页、50 MB 大文件，
 * CallToolResult 体积也严格远低于 1 MiB 上限；完整正文与备注在按页加载时补全
 */
function toClientDeckSummary(manifest: DeckManifest) {
  const count = Math.max(1, manifest.slideCount);
  // 控制所有页面文本+备注总字符数在 ~120K 以内（UTF-8 < 360 KB）
  const perSlideTextLimit = Math.min(1200, Math.max(120, Math.floor(60_000 / count)));
  const perSlideNotesLimit = Math.min(1200, Math.max(120, Math.floor(60_000 / count)));

  return {
    deckId: manifest.deckId,
    filePath: manifest.filePath,
    fileName: manifest.fileName,
    fileSize: manifest.fileSize,
    mtimeMs: manifest.mtimeMs,
    slideCount: manifest.slideCount,
    widthPt: manifest.widthPt,
    heightPt: manifest.heightPt,
    aspectRatio: manifest.aspectRatio,
    engine: manifest.engine,
    renderedAt: manifest.renderedAt,
    slides: manifest.slides.map((s) => ({
      index: s.index,
      title: s.title.length > 160 ? `${s.title.slice(0, 160)}…` : s.title,
      text: s.text.length > perSlideTextLimit ? `${s.text.slice(0, perSlideTextLimit)}…` : s.text,
      notes: s.notes.length > perSlideNotesLimit ? `${s.notes.slice(0, perSlideNotesLimit)}…` : s.notes,
      hasImage: Boolean(s.imageFile),
      hasNotes: Boolean(s.notes && s.notes.trim().length > 0),
    })),
  };
}

async function main() {
  const dataDir = resolveDataDir(process.argv.slice(2));
  const store = new PptRendererStore(dataDir);
  await store.init();

  const server = new McpServer(
    {
      name: 'ppt-preview',
      version: '1.1.0',
    },
    {
      capabilities: {
        tools: {},
        resources: {},
      },
    },
  );

  // 1. 注册侧栏交互式 HTML 资源
  registerAppResource(
    server,
    'PPT 预览界面',
    APP_URI,
    {
      description: '本地 PowerPoint 演示文稿侧栏交互式预览视图',
      mimeType: RESOURCE_MIME_TYPE,
      _meta: {
        ui: {
          prefersBorder: false,
        },
      },
    },
    async () => {
      const html = await readAppHtml();
      return {
        contents: [
          {
            uri: APP_URI,
            mimeType: RESOURCE_MIME_TYPE,
            text: html,
            _meta: {
              ui: {
                prefersBorder: false,
              },
            },
          },
        ],
      };
    },
  );

  // 2. 主入口工具：同时暴露给模型、侧栏 "+" 菜单与左侧全局入口
  registerAppTool(
    server,
    'open_ppt_preview',
    {
      title: 'PPT 预览',
      description:
        `在侧栏中打开本地 PowerPoint (.pptx/.ppt/.potx/.ppsx/.pptm) 演示文稿预览面板（支持最大 ${MAX_FILE_SIZE_MB} MB 文件）。所有参数均可省略：不传 filePath 时打开欢迎页与最近浏览列表。`,
      inputSchema: {
        filePath: z
          .string()
          .optional()
          .describe('本地 PPT 文件的绝对路径（可选，不传则打开预览面板主页）'),
        slideNumber: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe('初始跳转的页码，从 1 开始（可选）'),
        forceRefresh: z
          .boolean()
          .optional()
          .describe('是否忽略缓存强制重新渲染（文件刚被修改时建议设为 true）'),
      },
      _meta: {
        ui: {
          resourceUri: APP_URI,
        },
        'com.google.antigravity/ui': {
          entrypoints: [
            {
              type: 'aux_pane',
              title: 'PPT 预览',
              hideFloatingComposer: true,
            },
            {
              type: 'global',
              title: 'PPT 预览',
            },
          ],
        },
      },
    },
    async (args) => {
      const recent = await store.listRecent();
      const rawPath = args?.filePath?.trim();

      if (!rawPath) {
        return {
          content: [
            {
              type: 'text',
              text:
                recent.length > 0
                  ? `已打开 PPT 侧栏预览面板（最近记录 ${recent.length} 份）。可在侧栏直接选择本地 PPT 文件，或传入 filePath 打开指定文档。`
                  : '已打开 PPT 侧栏预览面板。可在侧栏点击“选择本地 PPT”按钮打开文件，或在对话中提供文件路径。',
            },
          ],
          structuredContent: {
            mode: 'home',
            recent,
          },
        };
      }

      try {
        const manifest = await store.loadDeck(rawPath, Boolean(args?.forceRefresh));
        const targetSlide = Math.min(
          Math.max(1, args?.slideNumber ?? 1),
          Math.max(1, manifest.slideCount),
        );
        await store.updateLastSlide(manifest.filePath, targetSlide);
        const updatedRecent = await store.listRecent();

        return {
          content: [
            {
              type: 'text',
              text: `已在侧栏加载《${manifest.fileName}》（${formatBytes(manifest.fileSize)}，共 ${manifest.slideCount} 页，当前定位第 ${targetSlide} 页，渲染引擎：${manifest.engine}）。`,
            },
          ],
          structuredContent: {
            mode: 'deck',
            deck: toClientDeckSummary(manifest),
            initialSlide: targetSlide,
            recent: updatedRecent,
          },
        };
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        return {
          isError: true,
          content: [{ type: 'text', text: `打开 PPT 失败：${msg}` }],
          structuredContent: {
            mode: 'error',
            error: msg,
            attemptedPath: rawPath,
            recent,
          },
        };
      }
    },
  );

  // 3. App-Only 工具：加载/刷新指定 PPT
  registerAppTool(
    server,
    'ppt_load_deck',
    {
      title: '加载演示文稿',
      description: '内部工具：由侧栏 UI 调用以加载或刷新本地 PPT。',
      inputSchema: {
        filePath: z.string().min(1),
        forceRefresh: z.boolean().optional(),
        slideNumber: z.number().int().min(1).optional(),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async ({ filePath, forceRefresh, slideNumber }) => {
      const manifest = await store.loadDeck(filePath, Boolean(forceRefresh));
      const recent = await store.listRecent();
      const targetSlide = Math.min(
        Math.max(1, slideNumber ?? 1),
        Math.max(1, manifest.slideCount),
      );
      return {
        content: [{ type: 'text', text: `Loaded ${manifest.fileName}` }],
        structuredContent: {
          deck: toClientDeckSummary(manifest),
          initialSlide: targetSlide,
          recent,
        },
      };
    },
  );

  // 4. App-Only 工具：按页获取高清图或缩略图（避免一次性传输超 1 MiB）
  registerAppTool(
    server,
    'ppt_get_slide',
    {
      title: '获取单页幻灯片',
      description: '内部工具：按页返回高清 PNG 或缩略图及演讲者备注。',
      inputSchema: {
        deckId: z.string().min(1),
        slideIndex: z.number().int().min(1),
        thumbnail: z.boolean().optional(),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async ({ deckId, slideIndex, thumbnail }) => {
      const asset = await store.getSlideAsset(deckId, slideIndex, Boolean(thumbnail));
      return {
        content: [{ type: 'text', text: `Slide ${slideIndex}` }],
        structuredContent: asset as unknown as Record<string, unknown>,
      };
    },
  );

  // 5. App-Only 工具：弹出系统原生文件选择对话框
  registerAppTool(
    server,
    'ppt_pick_file',
    {
      title: '选择本地 PPT 文件',
      description: '内部工具：调用操作系统原生文件选择对话框选择本地 PPT 文件。',
      inputSchema: {},
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async () => {
      const selectedPath = await pickLocalPptFile();
      return {
        content: [{ type: 'text', text: selectedPath ?? '' }],
        structuredContent: {
          cancelled: !selectedPath,
          filePath: selectedPath,
        },
      };
    },
  );

  // 6. App-Only 工具：获取最近打开列表
  registerAppTool(
    server,
    'ppt_list_recent',
    {
      title: '获取最近打开列表',
      description: '内部工具：获取最近预览过的 PPT 文件记录。',
      inputSchema: {},
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async () => {
      const recent = await store.listRecent();
      return {
        content: [{ type: 'text', text: `${recent.length} recent decks` }],
        structuredContent: { recent },
      };
    },
  );

  // 7. App-Only 工具：移除一条最近记录
  registerAppTool(
    server,
    'ppt_remove_recent',
    {
      title: '移除最近记录',
      description: '内部工具：从最近预览历史中删除指定条目。',
      inputSchema: {
        filePath: z.string().min(1),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async ({ filePath }) => {
      const recent = await store.removeRecent(filePath);
      return {
        content: [{ type: 'text', text: 'Removed' }],
        structuredContent: { recent },
      };
    },
  );

  // 8. App-Only 工具：持久化当前浏览页码
  registerAppTool(
    server,
    'ppt_update_last_slide',
    {
      title: '保存浏览进度',
      description: '内部工具：保存当前停留页码以便下次继续查看。',
      inputSchema: {
        filePath: z.string().min(1),
        slideNumber: z.number().int().min(1),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async ({ filePath, slideNumber }) => {
      await store.updateLastSlide(filePath, slideNumber);
      return {
        content: [{ type: 'text', text: 'Saved' }],
        structuredContent: { ok: true },
      };
    },
  );

  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error('[ppt-preview] Fatal startup error:', err);
  process.exit(1);
});
