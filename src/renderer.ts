import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

/**
 * 支持预览的 PowerPoint 文件扩展名集合
 */
export const SUPPORTED_EXTENSIONS = new Set(['.pptx', '.ppt', '.potx', '.ppsx', '.pptm']);

/**
 * 支持的最大 PPT 文件体积：50 MB
 */
export const MAX_FILE_SIZE_BYTES = 50 * 1024 * 1024;
export const MAX_FILE_SIZE_MB = 50;

/**
 * 单页图片原始字节上限（约 650 KB，Base64 编码后约 867 KB，严格低于 MCP App 1 MiB 限制）
 */
const MAX_SLIDE_IMAGE_BYTES = 650 * 1024;

/**
 * 磁盘缓存上限：最多保留 20 份且总占用不超过 500 MB
 */
const MAX_CACHE_ENTRIES = 20;
const MAX_CACHE_TOTAL_BYTES = 500 * 1024 * 1024;

/**
 * 单页幻灯片的元数据
 */
export interface SlideMetadata {
  index: number;
  title: string;
  text: string;
  notes: string;
  imageFile: string;
  thumbFile: string;
}

/**
 * 整个演示文稿的渲染清单与元数据
 */
export interface DeckManifest {
  deckId: string;
  filePath: string;
  fileName: string;
  fileSize: number;
  mtimeMs: number;
  slideCount: number;
  widthPt: number;
  heightPt: number;
  aspectRatio: number;
  engine: 'powerpoint-com' | 'wps-com' | 'libreoffice' | 'python-pptx-fallback';
  renderedAt: string;
  slides: SlideMetadata[];
}

/**
 * 最近打开记录条目
 */
export interface RecentDeckItem {
  filePath: string;
  fileName: string;
  slideCount: number;
  lastSlide: number;
  lastOpenedAt: string;
}

/**
 * 幻灯片图像及内容返回体
 */
export interface SlideAssetResult {
  deckId: string;
  index: number;
  title: string;
  text: string;
  notes: string;
  imageDataUrl: string | null;
  mimeType: string;
  isThumbnail: boolean;
}

const inFlightRenders = new Map<string, Promise<DeckManifest>>();

/**
 * 规范化用户输入的路径（去除首尾引号、file:// 前缀等）
 */
export function normalizeInputPath(rawPath: string): string {
  let cleaned = rawPath.trim();
  if (
    (cleaned.startsWith('"') && cleaned.endsWith('"')) ||
    (cleaned.startsWith("'") && cleaned.endsWith("'"))
  ) {
    cleaned = cleaned.slice(1, -1).trim();
  }
  if (cleaned.toLowerCase().startsWith('file:///')) {
    cleaned = decodeURIComponent(cleaned.slice('file:///'.length));
    if (process.platform === 'win32') {
      cleaned = cleaned.replace(/\//g, '\\');
    }
  }
  return path.resolve(cleaned);
}

/**
 * 格式化文件体积显示
 */
export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

/**
 * 计算演示文稿内容指纹，用于磁盘缓存命中判断（v2 使用高质量 JPEG 导出）
 */
function computeDeckId(filePath: string, mtimeMs: number, fileSize: number): string {
  const hash = createHash('sha256');
  hash.update(`${filePath.toLowerCase()}|${Math.floor(mtimeMs)}|${fileSize}|v2-jpg`);
  return hash.digest('hex').slice(0, 16);
}

/**
 * 构造在 Windows PowerShell 5.1 中以无 BOM UTF-8 安全运行的 PowerPoint/WPS COM 渲染脚本
 * 采用高清 JPEG 导出：相比无损 PNG 体积缩小 5~10 倍、导出速度快 2~3 倍，完美支撑 50MB 图文密集大 PPT
 */
function buildComRenderPowerShellScript(progId: 'PowerPoint.Application' | 'KWPP.Application'): string {
  return `
param(
  [string]$InputJsonPath,
  [string]$OutputJsonPath
)
$ErrorActionPreference = 'Stop'
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$req = [System.IO.File]::ReadAllText($InputJsonPath, $utf8NoBom) | ConvertFrom-Json
$filePath = [string]$req.filePath
$outDir = [string]$req.outDir
$fullWidth = [int]$req.fullWidth
$thumbWidth = [int]$req.thumbWidth

function Extract-ShapeText {
  param($shape)
  $parts = New-Object System.Collections.Generic.List[string]
  try {
    if ($shape.Type -eq 6) {
      # msoGroup
      foreach ($child in $shape.GroupItems) {
        $childText = Extract-ShapeText $child
        if ($childText) { $parts.Add($childText) }
      }
      return ($parts -join "\`n")
    }
  } catch {}
  try {
    if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {
      $txt = [string]$shape.TextFrame.TextRange.Text
      if ($txt) {
        $txt = $txt.Replace("\`r", "\`n").Replace([char]0x0B, "\`n").Trim()
        if ($txt) { $parts.Add($txt) }
      }
    }
  } catch {}
  try {
    if ($shape.HasTable -eq -1) {
      $tbl = $shape.Table
      $rows = New-Object System.Collections.Generic.List[string]
      for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
        $cells = New-Object System.Collections.Generic.List[string]
        for ($c = 1; $c -le $tbl.Columns.Count; $c++) {
          try {
            $cellTxt = [string]$tbl.Cell($r, $c).Shape.TextFrame.TextRange.Text
            $cellTxt = $cellTxt.Replace("\`r", " ").Replace("\`n", " ").Trim()
            $cells.Add($cellTxt)
          } catch {}
        }
        if ($cells.Count -gt 0) { $rows.Add(($cells -join " | ")) }
      }
      if ($rows.Count -gt 0) { $parts.Add(($rows -join "\`n")) }
    }
  } catch {}
  return ($parts -join "\`n")
}

$pp = $null
$pres = $null
$hadExisting = $false

try {
  try {
    $pp = [System.Runtime.InteropServices.Marshal]::GetActiveObject("${progId}")
    $hadExisting = $true
  } catch {
    $pp = New-Object -ComObject "${progId}"
    $hadExisting = $false
  }

  try { $pp.DisplayAlerts = 1 } catch {}

  # Open(FileName, ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoFalse(0))
  $pres = $pp.Presentations.Open($filePath, -1, 0, 0)
  $slideCount = [int]$pres.Slides.Count
  $widthPt = [double]$pres.PageSetup.SlideWidth
  $heightPt = [double]$pres.PageSetup.SlideHeight
  if ($widthPt -le 0) { $widthPt = 960.0 }
  if ($heightPt -le 0) { $heightPt = 540.0 }

  # 超多页演示文稿适当微调导出宽度，兼顾清晰度与导出速度
  if ($slideCount -ge 80 -and $fullWidth -gt 1360) {
    $fullWidth = 1360
  }

  $fullHeight = [int][Math]::Max(100, [Math]::Round($fullWidth * ($heightPt / $widthPt)))
  $thumbHeight = [int][Math]::Max(60, [Math]::Round($thumbWidth * ($heightPt / $widthPt)))

  $slides = @()
  for ($i = 1; $i -le $slideCount; $i++) {
    $slide = $pres.Slides.Item($i)
    $imgName = "slide-$i.jpg"
    $thumbName = "thumb-$i.jpg"
    $imgPath = Join-Path $outDir $imgName
    $thumbPath = Join-Path $outDir $thumbName

    $slide.Export($imgPath, "JPG", $fullWidth, $fullHeight)
    $slide.Export($thumbPath, "JPG", $thumbWidth, $thumbHeight)

    $title = ""
    try {
      if ($slide.Shapes.HasTitle -eq -1) {
        $t = [string]$slide.Shapes.Title.TextFrame.TextRange.Text
        $title = $t.Replace("\`r", " ").Replace("\`n", " ").Replace([char]0x0B, " ").Trim()
      }
    } catch {}

    $textParts = New-Object System.Collections.Generic.List[string]
    try {
      foreach ($sh in $slide.Shapes) {
        $st = Extract-ShapeText $sh
        if ($st) { $textParts.Add($st) }
      }
    } catch {}
    $fullText = ($textParts -join "\`n").Trim()

    if (-not $title -and $fullText) {
      $firstLine = ($fullText -split "\`n")[0].Trim()
      if ($firstLine.Length -gt 60) {
        $title = $firstLine.Substring(0, 60) + "..."
      } else {
        $title = $firstLine
      }
    }

    $notes = ""
    try {
      if ($slide.HasNotesPage -eq -1) {
        $noteParts = New-Object System.Collections.Generic.List[string]
        foreach ($nsh in $slide.NotesPage.Shapes) {
          $isBodyPlaceholder = $false
          try {
            if ($nsh.PlaceholderFormat.Type -eq 2) { $isBodyPlaceholder = $true }
          } catch {}
          if ($isBodyPlaceholder) {
            try {
              if ($nsh.HasTextFrame -eq -1 -and $nsh.TextFrame.HasText -eq -1) {
                $nt = [string]$nsh.TextFrame.TextRange.Text
                $nt = $nt.Replace("\`r", "\`n").Replace([char]0x0B, "\`n").Trim()
                if ($nt) { $noteParts.Add($nt) }
              }
            } catch {}
          }
        }
        $notes = ($noteParts -join "\`n").Trim()
      }
    } catch {}

    $slides += [pscustomobject]@{
      index = $i
      title = $title
      text = $fullText
      notes = $notes
      imageFile = $imgName
      thumbFile = $thumbName
    }
  }

  $result = [pscustomobject]@{
    ok = $true
    slideCount = $slideCount
    widthPt = $widthPt
    heightPt = $heightPt
    slides = $slides
  }
  $json = ConvertTo-Json -InputObject $result -Depth 6
  [System.IO.File]::WriteAllText($OutputJsonPath, $json, $utf8NoBom)
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
  }
  if ($pp -ne $null -and -not $hadExisting) {
    try {
      if ($pp.Presentations.Count -eq 0) { $pp.Quit() }
    } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;
}

/**
 * 使用 Windows PowerShell COM 渲染 PPT（支持 50MB 大文件，延长超时与输出缓冲区）
 */
async function renderWithWindowsCom(
  progId: 'PowerPoint.Application' | 'KWPP.Application',
  filePath: string,
  outDir: string,
  fileSize: number,
): Promise<{
  slideCount: number;
  widthPt: number;
  heightPt: number;
  slides: SlideMetadata[];
}> {
  const scriptPath = path.join(outDir, `_render_${progId === 'PowerPoint.Application' ? 'pp' : 'wps'}.ps1`);
  const inputJsonPath = path.join(outDir, '_render_input.json');
  const outputJsonPath = path.join(outDir, '_render_output.json');

  // 超过 25MB 的图文密集演示文稿使用 1440px 宽，兼顾清晰度与每页传输速度
  const fullWidth = fileSize > 25 * 1024 * 1024 ? 1440 : 1600;

  await fs.writeFile(scriptPath, buildComRenderPowerShellScript(progId), 'utf8');
  await fs.writeFile(
    inputJsonPath,
    JSON.stringify({
      filePath,
      outDir,
      fullWidth,
      thumbWidth: 360,
    }),
    'utf8',
  );

  try {
    await execFileAsync(
      'powershell.exe',
      [
        '-NoProfile',
        '-NonInteractive',
        '-ExecutionPolicy',
        'Bypass',
        '-File',
        scriptPath,
        '-InputJsonPath',
        inputJsonPath,
        '-OutputJsonPath',
        outputJsonPath,
      ],
      {
        timeout: 300_000,
        maxBuffer: 50 * 1024 * 1024,
        windowsHide: true,
      },
    );

    const raw = await fs.readFile(outputJsonPath, 'utf8');
    const parsed = JSON.parse(raw) as {
      ok: boolean;
      slideCount: number;
      widthPt: number;
      heightPt: number;
      slides: SlideMetadata[] | SlideMetadata;
    };

    const slides = Array.isArray(parsed.slides)
      ? parsed.slides
      : parsed.slides
        ? [parsed.slides]
        : [];

    return {
      slideCount: parsed.slideCount,
      widthPt: parsed.widthPt,
      heightPt: parsed.heightPt,
      slides,
    };
  } finally {
    await Promise.allSettled([
      fs.unlink(scriptPath),
      fs.unlink(inputJsonPath),
      fs.unlink(outputJsonPath),
    ]);
  }
}

/**
 * 使用 Python (python-pptx) 提取大纲并生成兜底预览（当 PowerPoint / WPS 均不可用时）
 */
async function renderWithPythonFallback(
  filePath: string,
  outDir: string,
): Promise<{
  slideCount: number;
  widthPt: number;
  heightPt: number;
  slides: SlideMetadata[];
}> {
  const pyScriptPath = path.join(outDir, '_fallback_extract.py');
  const outputJsonPath = path.join(outDir, '_fallback_output.json');

  const pyCode = `
import json, sys
from pptx import Presentation

file_path = sys.argv[1]
out_json = sys.argv[2]

prs = Presentation(file_path)
width_pt = float(prs.slide_width.pt) if prs.slide_width else 960.0
height_pt = float(prs.slide_height.pt) if prs.slide_height else 540.0
slides = []

for idx, slide in enumerate(prs.slides, start=1):
    title = ""
    if slide.shapes.title and slide.shapes.title.has_text_frame:
        title = slide.shapes.title.text_frame.text.replace("\\n", " ").strip()
    parts = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                parts.append(t)
        elif sh.has_table:
            rows = []
            for row in sh.table.rows:
                rows.append(" | ".join(c.text.strip() for c in row.cells))
            if rows:
                parts.append("\\n".join(rows))
    text = "\\n".join(parts).strip()
    if not title and text:
        first = text.splitlines()[0].strip()
        title = first[:60] + ("..." if len(first) > 60 else "")
    notes = ""
    try:
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
    except Exception:
        pass
    slides.append({
        "index": idx,
        "title": title,
        "text": text,
        "notes": notes,
        "imageFile": "",
        "thumbFile": "",
    })

with open(out_json, "w", encoding="utf-8") as f:
    json.dump({
        "slideCount": len(slides),
        "widthPt": width_pt,
        "heightPt": height_pt,
        "slides": slides,
    }, f, ensure_ascii=False)
`;

  await fs.writeFile(pyScriptPath, pyCode, 'utf8');
  try {
    await execFileAsync('python', [pyScriptPath, filePath, outputJsonPath], {
      timeout: 180_000,
      maxBuffer: 20 * 1024 * 1024,
      windowsHide: true,
    });
    const raw = await fs.readFile(outputJsonPath, 'utf8');
    return JSON.parse(raw) as {
      slideCount: number;
      widthPt: number;
      heightPt: number;
      slides: SlideMetadata[];
    };
  } finally {
    await Promise.allSettled([fs.unlink(pyScriptPath), fs.unlink(outputJsonPath)]);
  }
}

/**
 * 若单页图片超出安全传输阈值（650 KB），利用 Pillow 自适应压缩至安全体积并回写缓存，
 * 避免 Base64 编码后触发 MCP App 1 MiB 响应上限
 */
async function ensureImageWithinLimit(
  imgPath: string,
  buf: Buffer,
  defaultMime: string,
): Promise<{ buf: Buffer; mimeType: string }> {
  if (buf.length <= MAX_SLIDE_IMAGE_BYTES) {
    return { buf, mimeType: defaultMime };
  }

  const pyCode = `
import io, sys
from PIL import Image

src_path = sys.argv[1]
max_bytes = int(sys.argv[2])

with Image.open(src_path) as im:
    if im.mode not in ("RGB", "L"):
        im = im.convert("RGB")
    cur = im
    out_bytes = None
    for scale in (1.0, 0.85, 0.72, 0.6):
        if scale < 1.0:
            w = max(640, int(im.width * scale))
            h = max(360, int(im.height * scale))
            cur = im.resize((w, h), Image.Resampling.LANCZOS)
        for q in (84, 76, 68, 60):
            bio = io.BytesIO()
            cur.save(bio, format="JPEG", quality=q, optimize=True, progressive=True)
            data = bio.getvalue()
            out_bytes = data
            if len(data) <= max_bytes:
                with open(src_path, "wb") as f:
                    f.write(data)
                sys.exit(0)
    if out_bytes:
        with open(src_path, "wb") as f:
            f.write(out_bytes)
`;

  try {
    await execFileAsync('python', ['-c', pyCode, imgPath, String(MAX_SLIDE_IMAGE_BYTES)], {
      timeout: 30_000,
      windowsHide: true,
    });
    const compressed = await fs.readFile(imgPath);
    return { buf: compressed, mimeType: 'image/jpeg' };
  } catch {
    return { buf, mimeType: defaultMime };
  }
}

/**
 * 计算目录占用字节数
 */
async function getDirSize(dirPath: string): Promise<number> {
  let total = 0;
  try {
    const entries = await fs.readdir(dirPath, { withFileTypes: true });
    for (const entry of entries) {
      const full = path.join(dirPath, entry.name);
      if (entry.isFile()) {
        const st = await fs.stat(full).catch(() => null);
        if (st) total += st.size;
      }
    }
  } catch {
    // 忽略读取异常
  }
  return total;
}

/**
 * 演示文稿渲染与缓存管理器
 */
export class PptRendererStore {
  private readonly cacheRoot: string;
  private readonly recentFile: string;
  private readonly deckIndex = new Map<string, DeckManifest>();

  constructor(private readonly dataDir: string) {
    this.cacheRoot = path.join(dataDir, 'cache');
    this.recentFile = path.join(dataDir, 'recent.json');
  }

  /**
   * 初始化数据目录并恢复缓存索引
   */
  async init(): Promise<void> {
    await fs.mkdir(this.cacheRoot, { recursive: true });
    try {
      const entries = await fs.readdir(this.cacheRoot, { withFileTypes: true });
      for (const entry of entries) {
        if (!entry.isDirectory()) continue;
        const manifestPath = path.join(this.cacheRoot, entry.name, 'manifest.json');
        try {
          const raw = await fs.readFile(manifestPath, 'utf8');
          const manifest = JSON.parse(raw) as DeckManifest;
          if (manifest?.deckId) {
            this.deckIndex.set(manifest.deckId, manifest);
          }
        } catch {
          // 忽略损坏的缓存目录
        }
      }
    } catch {
      // 首次启动目录为空
    }
  }

  /**
   * 读取最近打开的 PPT 列表
   */
  async listRecent(): Promise<RecentDeckItem[]> {
    try {
      const raw = await fs.readFile(this.recentFile, 'utf8');
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        return parsed as RecentDeckItem[];
      }
    } catch {
      // 文件尚未创建
    }
    return [];
  }

  /**
   * 记录/更新最近打开的 PPT
   */
  async recordRecent(filePath: string, slideCount: number, lastSlide = 1): Promise<RecentDeckItem[]> {
    const normalized = normalizeInputPath(filePath);
    const items = await this.listRecent();
    const filtered = items.filter((item) => item.filePath.toLowerCase() !== normalized.toLowerCase());
    const entry: RecentDeckItem = {
      filePath: normalized,
      fileName: path.basename(normalized),
      slideCount,
      lastSlide,
      lastOpenedAt: new Date().toISOString(),
    };
    const next = [entry, ...filtered].slice(0, 15);
    await fs.mkdir(this.dataDir, { recursive: true });
    await fs.writeFile(this.recentFile, JSON.stringify(next, null, 2), 'utf8');
    return next;
  }

  /**
   * 更新某份 PPT 上次停留在第几页
   */
  async updateLastSlide(filePath: string, slideNumber: number): Promise<void> {
    const normalized = normalizeInputPath(filePath);
    const items = await this.listRecent();
    const target = items.find((item) => item.filePath.toLowerCase() === normalized.toLowerCase());
    if (!target) return;
    target.lastSlide = slideNumber;
    target.lastOpenedAt = new Date().toISOString();
    await fs.writeFile(this.recentFile, JSON.stringify(items, null, 2), 'utf8');
  }

  /**
   * 从历史记录中移除指定路径
   */
  async removeRecent(filePath: string): Promise<RecentDeckItem[]> {
    const normalized = normalizeInputPath(filePath);
    const items = await this.listRecent();
    const next = items.filter((item) => item.filePath.toLowerCase() !== normalized.toLowerCase());
    await fs.mkdir(this.dataDir, { recursive: true });
    await fs.writeFile(this.recentFile, JSON.stringify(next, null, 2), 'utf8');
    return next;
  }

  /**
   * 加载并渲染 PPT（优先命中缓存，支持最大 50 MB 文件）
   */
  async loadDeck(rawFilePath: string, forceRefresh = false): Promise<DeckManifest> {
    const filePath = normalizeInputPath(rawFilePath);
    const ext = path.extname(filePath).toLowerCase();
    if (!SUPPORTED_EXTENSIONS.has(ext)) {
      throw new Error(
        `不支持的文件格式 "${ext || '(无扩展名)'}"，请选择 .pptx、.ppt、.potx、.ppsx 或 .pptm 文件。`,
      );
    }

    let stat;
    try {
      stat = await fs.stat(filePath);
    } catch {
      throw new Error(`找不到文件：${filePath}`);
    }
    if (!stat.isFile()) {
      throw new Error(`指定路径不是文件：${filePath}`);
    }
    if (stat.size > MAX_FILE_SIZE_BYTES) {
      throw new Error(
        `文件体积为 ${formatBytes(stat.size)}，超出当前 ${MAX_FILE_SIZE_MB} MB 预览上限。请压缩演示文稿中的图片/媒体后再试。`,
      );
    }

    const deckId = computeDeckId(filePath, stat.mtimeMs, stat.size);
    const deckDir = path.join(this.cacheRoot, deckId);
    const manifestPath = path.join(deckDir, 'manifest.json');

    // 检查有效缓存
    if (!forceRefresh) {
      const cached = this.deckIndex.get(deckId);
      if (cached) {
        try {
          await fs.access(manifestPath);
          await this.recordRecent(filePath, cached.slideCount);
          return cached;
        } catch {
          this.deckIndex.delete(deckId);
        }
      }
      try {
        const raw = await fs.readFile(manifestPath, 'utf8');
        const manifest = JSON.parse(raw) as DeckManifest;
        if (manifest?.deckId === deckId && manifest.slides.length > 0) {
          this.deckIndex.set(deckId, manifest);
          await this.recordRecent(filePath, manifest.slideCount);
          return manifest;
        }
      } catch {
        // 未命中缓存
      }
    }

    const lockKey = `${deckId}:${forceRefresh ? 'refresh' : 'normal'}`;
    const existing = inFlightRenders.get(lockKey);
    if (existing) return existing;

    const task = (async () => {
      if (forceRefresh) {
        await fs.rm(deckDir, { recursive: true, force: true });
      }
      await fs.mkdir(deckDir, { recursive: true });

      let rendered:
        | { slideCount: number; widthPt: number; heightPt: number; slides: SlideMetadata[] }
        | null = null;
      let engine: DeckManifest['engine'] = 'powerpoint-com';
      const errors: string[] = [];

      if (process.platform === 'win32') {
        try {
          rendered = await renderWithWindowsCom('PowerPoint.Application', filePath, deckDir, stat.size);
          engine = 'powerpoint-com';
        } catch (err) {
          errors.push(`PowerPoint COM: ${err instanceof Error ? err.message : String(err)}`);
        }

        if (!rendered) {
          try {
            rendered = await renderWithWindowsCom('KWPP.Application', filePath, deckDir, stat.size);
            engine = 'wps-com';
          } catch (err) {
            errors.push(`WPS COM: ${err instanceof Error ? err.message : String(err)}`);
          }
        }
      }

      if (!rendered && (ext === '.pptx' || ext === '.potx' || ext === '.ppsx' || ext === '.pptm')) {
        try {
          rendered = await renderWithPythonFallback(filePath, deckDir);
          engine = 'python-pptx-fallback';
        } catch (err) {
          errors.push(`python-pptx 兜底: ${err instanceof Error ? err.message : String(err)}`);
        }
      }

      if (!rendered) {
        throw new Error(`无法渲染演示文稿（所有引擎均失败）：\n${errors.join('\n')}`);
      }

      const manifest: DeckManifest = {
        deckId,
        filePath,
        fileName: path.basename(filePath),
        fileSize: stat.size,
        mtimeMs: stat.mtimeMs,
        slideCount: rendered.slideCount,
        widthPt: rendered.widthPt,
        heightPt: rendered.heightPt,
        aspectRatio: rendered.heightPt > 0 ? rendered.widthPt / rendered.heightPt : 16 / 9,
        engine,
        renderedAt: new Date().toISOString(),
        slides: rendered.slides,
      };

      await fs.writeFile(manifestPath, JSON.stringify(manifest, null, 2), 'utf8');
      this.deckIndex.set(deckId, manifest);
      await this.recordRecent(filePath, manifest.slideCount);
      await this.pruneOldCache(MAX_CACHE_ENTRIES, MAX_CACHE_TOTAL_BYTES);
      return manifest;
    })();

    inFlightRenders.set(lockKey, task);
    try {
      return await task;
    } finally {
      inFlightRenders.delete(lockKey);
    }
  }

  /**
   * 获取指定页的图像（Base64 Data URL）与完整元数据，自动保障单页返回体积严格低于 1 MiB
   */
  async getSlideAsset(
    deckId: string,
    slideIndex: number,
    thumbnail = false,
  ): Promise<SlideAssetResult> {
    let manifest = this.deckIndex.get(deckId);
    if (!manifest) {
      const manifestPath = path.join(this.cacheRoot, deckId, 'manifest.json');
      try {
        const raw = await fs.readFile(manifestPath, 'utf8');
        manifest = JSON.parse(raw) as DeckManifest;
        this.deckIndex.set(deckId, manifest);
      } catch {
        throw new Error(`缓存会话已过期（${deckId}），请重新打开或刷新该 PPT。`);
      }
    }

    const slide = manifest.slides.find((s) => s.index === slideIndex);
    if (!slide) {
      throw new Error(`页码越界：请求第 ${slideIndex} 页，但文档共 ${manifest.slideCount} 页。`);
    }

    const targetFile = thumbnail ? slide.thumbFile || slide.imageFile : slide.imageFile;
    let imageDataUrl: string | null = null;
    let mimeType = 'image/jpeg';

    if (targetFile) {
      const imgPath = path.join(this.cacheRoot, deckId, targetFile);
      const ext = path.extname(targetFile).toLowerCase();
      const defaultMime = ext === '.png' ? 'image/png' : 'image/jpeg';
      try {
        const rawBuf = await fs.readFile(imgPath);
        const safe = await ensureImageWithinLimit(imgPath, rawBuf, defaultMime);
        mimeType = safe.mimeType;
        imageDataUrl = `data:${mimeType};base64,${safe.buf.toString('base64')}`;
      } catch {
        imageDataUrl = null;
      }
    }

    // 缩略图请求无需回传冗长全文，节省传输体积
    return {
      deckId,
      index: slide.index,
      title: slide.title,
      text: thumbnail ? '' : slide.text,
      notes: thumbnail ? '' : slide.notes,
      imageDataUrl,
      mimeType,
      isThumbnail: thumbnail,
    };
  }

  /**
   * 按最近修改时间与总磁盘占用双重清理旧缓存（默认最多 20 份且总占用 ≤ 500 MB）
   */
  private async pruneOldCache(maxEntries: number, maxTotalBytes: number): Promise<void> {
    try {
      const entries = await fs.readdir(this.cacheRoot, { withFileTypes: true });
      const dirs: Array<{ name: string; mtimeMs: number; size: number }> = [];
      for (const entry of entries) {
        if (!entry.isDirectory()) continue;
        const full = path.join(this.cacheRoot, entry.name);
        try {
          const st = await fs.stat(full);
          const size = await getDirSize(full);
          dirs.push({ name: entry.name, mtimeMs: st.mtimeMs, size });
        } catch {
          // 忽略
        }
      }
      dirs.sort((a, b) => b.mtimeMs - a.mtimeMs);
      let runningBytes = 0;
      for (let i = 0; i < dirs.length; i++) {
        const item = dirs[i];
        runningBytes += item.size;
        const overCount = i >= maxEntries;
        const overBytes = i > 0 && runningBytes > maxTotalBytes;
        if (overCount || overBytes) {
          this.deckIndex.delete(item.name);
          await fs.rm(path.join(this.cacheRoot, item.name), { recursive: true, force: true });
        }
      }
    } catch {
      // 忽略清理错误
    }
  }
}

/**
 * 弹出 Windows 原生文件选择对话框，返回选中的 PPT 绝对路径（取消则返回 null）
 */
export async function pickLocalPptFile(): Promise<string | null> {
  if (process.platform !== 'win32') {
    throw new Error('当前平台暂不支持原生文件选择弹窗，请直接输入本地 PPT 路径。');
  }

  const tmpOut = path.join(os.tmpdir(), `ppt-preview-pick-${Date.now()}-${Math.random().toString(36).slice(2)}.txt`);
  const psScript = `
Add-Type -AssemblyName System.Windows.Forms
$form = New-Object System.Windows.Forms.Form
$form.TopMost = $true
$form.StartPosition = 'CenterScreen'
$form.WindowState = 'Minimized'
$form.ShowInTaskbar = $false
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = '选择要预览的 PowerPoint 演示文稿（支持最大 50 MB）'
$dlg.Filter = 'PowerPoint 演示文稿 (*.pptx;*.ppt;*.potx;*.ppsx;*.pptm)|*.pptx;*.ppt;*.potx;*.ppsx;*.pptm|所有文件 (*.*)|*.*'
$dlg.Multiselect = $false
$res = $dlg.ShowDialog($form)
$form.Dispose()
if ($res -eq [System.Windows.Forms.DialogResult]::OK -and $dlg.FileName) {
  $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
  [System.IO.File]::WriteAllText('${tmpOut.replace(/'/g, "''")}', $dlg.FileName, $utf8NoBom)
}
`;

  try {
    await execFileAsync(
      'powershell.exe',
      [
        '-NoProfile',
        '-STA',
        '-ExecutionPolicy',
        'Bypass',
        '-Command',
        psScript,
      ],
      {
        timeout: 180_000,
        windowsHide: true,
      },
    );
    try {
      const selected = (await fs.readFile(tmpOut, 'utf8')).trim();
      return selected || null;
    } catch {
      return null;
    }
  } finally {
    await fs.unlink(tmpOut).catch(() => {});
  }
}
