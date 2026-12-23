import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';

interface SlideSummary {
  index: number;
  title: string;
  text: string;
  notes: string;
  hasImage: boolean;
  hasNotes: boolean;
}

interface DeckSummary {
  deckId: string;
  filePath: string;
  fileName: string;
  fileSize: number;
  mtimeMs: number;
  slideCount: number;
  widthPt: number;
  heightPt: number;
  aspectRatio: number;
  engine: string;
  renderedAt: string;
  slides: SlideSummary[];
}

interface RecentDeckItem {
  filePath: string;
  fileName: string;
  slideCount: number;
  lastSlide: number;
  lastOpenedAt: string;
}

interface SlideAsset {
  deckId: string;
  index: number;
  title: string;
  text: string;
  notes: string;
  imageDataUrl: string | null;
  mimeType: string;
  isThumbnail: boolean;
}

type ViewMode = 'single' | 'scroll' | 'grid';

// DOM 元素快捷引用
const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

const els = {
  docTitle: $('doc-title'),
  enginePill: $('engine-pill'),
  btnHome: $<HTMLButtonElement>('btn-home'),
  btnPickFile: $<HTMLButtonElement>('btn-pick-file'),
  btnTogglePath: $<HTMLButtonElement>('btn-toggle-path'),
  btnRefresh: $<HTMLButtonElement>('btn-refresh'),
  deckTools: $('deck-tools'),
  modeSingle: $<HTMLButtonElement>('mode-single'),
  modeScroll: $<HTMLButtonElement>('mode-scroll'),
  modeGrid: $<HTMLButtonElement>('mode-grid'),
  btnSearch: $<HTMLButtonElement>('btn-search'),
  btnNotes: $<HTMLButtonElement>('btn-notes'),
  notesDot: $('notes-dot'),
  btnAttachContext: $<HTMLButtonElement>('btn-attach-context'),

  pathBar: $('path-bar'),
  inputPath: $<HTMLInputElement>('input-path'),
  btnOpenPath: $<HTMLButtonElement>('btn-open-path'),
  btnClosePath: $<HTMLButtonElement>('btn-close-path'),

  searchBar: $('search-bar'),
  inputSearch: $<HTMLInputElement>('input-search'),
  searchCount: $('search-count'),
  btnSearchPrev: $<HTMLButtonElement>('btn-search-prev'),
  btnSearchNext: $<HTMLButtonElement>('btn-search-next'),
  btnCloseSearch: $<HTMLButtonElement>('btn-close-search'),

  toast: $('toast'),
  viewHome: $('view-home'),
  btnHomePick: $<HTMLButtonElement>('btn-home-pick'),
  homeInputPath: $<HTMLInputElement>('home-input-path'),
  btnHomeOpen: $<HTMLButtonElement>('btn-home-open'),
  recentSection: $('recent-section'),
  recentList: $('recent-list'),

  viewError: $('view-error'),
  errorMessage: $('error-message'),
  btnErrorRetry: $<HTMLButtonElement>('btn-error-retry'),
  btnErrorPick: $<HTMLButtonElement>('btn-error-pick'),

  viewSingle: $('view-single'),
  btnNavPrev: $<HTMLButtonElement>('btn-nav-prev'),
  btnNavNext: $<HTMLButtonElement>('btn-nav-next'),
  stageViewport: $('stage-viewport'),
  stageCanvas: $('stage-canvas'),
  slideImage: $<HTMLImageElement>('slide-image'),
  slideFallback: $('slide-fallback'),
  slideSpinner: $('slide-spinner'),

  viewScroll: $('view-scroll'),
  scrollList: $('scroll-list'),

  viewGrid: $('view-grid'),
  gridContainer: $('grid-container'),

  loadingOverlay: $('loading-overlay'),
  loadingTitle: $('loading-title'),
  loadingSub: $('loading-sub'),

  notesDrawer: $('notes-drawer'),
  notesSlideNum: $('notes-slide-num'),
  notesContent: $('notes-content'),
  btnCopyNotes: $<HTMLButtonElement>('btn-copy-notes'),
  btnCloseNotes: $<HTMLButtonElement>('btn-close-notes'),

  filmstrip: $('filmstrip'),
  filmstripTrack: $('filmstrip-track'),

  footer: $('footer'),
  btnToggleFilmstrip: $<HTMLButtonElement>('btn-toggle-filmstrip'),
  slideTitleFooter: $('slide-title-footer'),
  btnFirst: $<HTMLButtonElement>('btn-first'),
  btnPrev: $<HTMLButtonElement>('btn-prev'),
  inputPage: $<HTMLInputElement>('input-page'),
  totalPages: $('total-pages'),
  btnNext: $<HTMLButtonElement>('btn-next'),
  btnLast: $<HTMLButtonElement>('btn-last'),
  btnZoomOut: $<HTMLButtonElement>('btn-zoom-out'),
  btnZoomFit: $<HTMLButtonElement>('btn-zoom-fit'),
  btnZoomIn: $<HTMLButtonElement>('btn-zoom-in'),
};

// 全局状态
const state = {
  deck: null as DeckSummary | null,
  recent: [] as RecentDeckItem[],
  currentSlide: 1,
  viewMode: 'single' as ViewMode,
  zoom: 'fit' as 'fit' | number,
  showNotes: false,
  showFilmstrip: false,
  lastAttemptedPath: '',
  searchMatches: [] as number[],
  searchCursor: -1,
  canUpdateContext: false,
};

// 分级 LRU 内存缓存（避免 50MB / 超多页演示文稿在侧栏 iframe 中占用过多内存）
const MAX_FULL_CACHE = 35;
const MAX_THUMB_CACHE = 160;
const fullAssetCache = new Map<string, SlideAsset>();
const thumbAssetCache = new Map<string, SlideAsset>();
const pendingAssetRequests = new Map<string, Promise<SlideAsset>>();

// 并发请求调度器：严格限制同时在飞的 ppt_get_slide 请求数 <= 6（远低于宿主 24 并发上限）
const MAX_CONCURRENT_ASSET_CALLS = 6;
let activeAssetCalls = 0;
const assetQueue: Array<() => void> = [];

function enqueueAssetCall<T>(task: () => Promise<T>): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const run = () => {
      activeAssetCalls++;
      task()
        .then(resolve, reject)
        .finally(() => {
          activeAssetCalls--;
          const next = assetQueue.shift();
          if (next) next();
        });
    };
    if (activeAssetCalls < MAX_CONCURRENT_ASSET_CALLS) {
      run();
    } else {
      assetQueue.push(run);
    }
  });
}

function getCachedAsset(key: string, thumbnail: boolean): SlideAsset | undefined {
  const store = thumbnail ? thumbAssetCache : fullAssetCache;
  const hit = store.get(key);
  if (hit) {
    // 刷新 LRU 顺序
    store.delete(key);
    store.set(key, hit);
  }
  return hit;
}

function putCachedAsset(key: string, asset: SlideAsset, thumbnail: boolean): void {
  const store = thumbnail ? thumbAssetCache : fullAssetCache;
  const limit = thumbnail ? MAX_THUMB_CACHE : MAX_FULL_CACHE;
  if (store.has(key)) store.delete(key);
  store.set(key, asset);
  while (store.size > limit) {
    const oldest = store.keys().next().value;
    if (oldest !== undefined) store.delete(oldest);
    else break;
  }
}

function clearDeckAssetCache(deckId: string): void {
  for (const store of [fullAssetCache, thumbAssetCache]) {
    for (const key of Array.from(store.keys())) {
      if (key.startsWith(`${deckId}:`)) {
        store.delete(key);
      }
    }
  }
}
let scrollObserver: IntersectionObserver | null = null;
let gridObserver: IntersectionObserver | null = null;
let filmObserver: IntersectionObserver | null = null;
let toastTimer: number | null = null;
let saveProgressTimer: number | null = null;

// 初始化 MCP App SDK 实例
const app = new App({ name: 'PPT 侧栏预览', version: '1.0.0' }, {});

function showToast(message: string, duration = 2200) {
  els.toast.textContent = message;
  els.toast.classList.remove('hidden');
  if (toastTimer !== null) {
    window.clearTimeout(toastTimer);
  }
  toastTimer = window.setTimeout(() => {
    els.toast.classList.add('hidden');
    toastTimer = null;
  }, duration);
}

function setLoading(visible: boolean, title = '正在渲染演示文稿…', sub = '') {
  els.loadingTitle.textContent = title;
  els.loadingSub.textContent =
    sub || '首次打开需要导出高清页面，随后将自动缓存秒开';
  els.loadingOverlay.classList.toggle('hidden', !visible);
}

function formatEngineLabel(engine: string): string {
  switch (engine) {
    case 'powerpoint-com':
      return 'PowerPoint 高清渲染';
    case 'wps-com':
      return 'WPS 渲染';
    case 'libreoffice':
      return 'LibreOffice 渲染';
    case 'python-pptx-fallback':
      return '大纲兜底模式';
    default:
      return engine;
  }
}

function formatFileSize(bytes: number): string {
  if (!bytes || bytes <= 0) return '';
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * 调用服务端 app-only 工具的统一封装
 */
async function callTool<T>(name: string, args: Record<string, unknown> = {}): Promise<T> {
  const result = await app.callServerTool({
    name,
    arguments: args,
  });
  if (result.isError) {
    const errText =
      result.content
        ?.map((c) => ('text' in c && typeof c.text === 'string' ? c.text : ''))
        .join('\n') || '调用服务端工具失败';
    throw new Error(errText);
  }
  return (result.structuredContent ?? {}) as T;
}

/**
 * 获取单页图片资源（带分级 LRU 内存缓存、并发队列限流与请求合并）
 */
async function fetchSlideAsset(
  deckId: string,
  slideIndex: number,
  thumbnail = false,
): Promise<SlideAsset> {
  const versionTag =
    state.deck && state.deck.deckId === deckId ? state.deck.renderedAt : '';
  const key = `${deckId}:${versionTag}:${slideIndex}:${thumbnail ? 't' : 'f'}`;
  const cached = getCachedAsset(key, thumbnail);
  if (cached) return cached;

  const inflight = pendingAssetRequests.get(key);
  if (inflight) return inflight;

  const req = enqueueAssetCall(() =>
    callTool<SlideAsset>('ppt_get_slide', {
      deckId,
      slideIndex,
      thumbnail,
    }),
  )
    .then((asset) => {
      putCachedAsset(key, asset, thumbnail);
      return asset;
    })
    .finally(() => {
      pendingAssetRequests.delete(key);
    });

  pendingAssetRequests.set(key, req);
  return req;
}

/**
 * 渲染最近打开列表
 */
function renderRecentList() {
  if (!state.recent || state.recent.length === 0) {
    els.recentSection.classList.add('hidden');
    els.recentList.innerHTML = '';
    return;
  }

  els.recentSection.classList.remove('hidden');
  els.recentList.innerHTML = '';

  for (const item of state.recent) {
    const row = document.createElement('div');
    row.className = 'recent-item';
    row.innerHTML = `
      <div class="recent-icon">P</div>
      <div class="recent-info">
        <div class="recent-name">${escapeHtml(item.fileName)}</div>
        <div class="recent-meta">${item.slideCount} 页 · 上次看到第 ${item.lastSlide || 1} 页 · ${escapeHtml(item.filePath)}</div>
      </div>
      <button class="recent-remove" title="从历史中移除" aria-label="移除">✕</button>
    `;

    row.addEventListener('click', (e) => {
      if ((e.target as HTMLElement).closest('.recent-remove')) return;
      void openDeckByPath(item.filePath, false, item.lastSlide || 1);
    });

    const removeBtn = row.querySelector('.recent-remove') as HTMLButtonElement;
    removeBtn.addEventListener('click', async (e) => {
      e.stopPropagation();
      try {
        const res = await callTool<{ recent: RecentDeckItem[] }>('ppt_remove_recent', {
          filePath: item.filePath,
        });
        state.recent = res.recent || [];
        renderRecentList();
      } catch (err) {
        showToast(`移除失败：${err instanceof Error ? err.message : String(err)}`);
      }
    });

    els.recentList.appendChild(row);
  }
}

/**
 * 切换到首页空状态
 */
function showHomeView() {
  state.deck = null;
  els.docTitle.textContent = 'PPT 侧栏预览';
  els.docTitle.title = '';
  els.enginePill.classList.add('hidden');
  els.btnRefresh.classList.add('hidden');
  els.deckTools.classList.add('hidden');
  els.searchBar.classList.add('hidden');
  els.notesDrawer.classList.add('hidden');
  els.filmstrip.classList.add('hidden');
  els.footer.classList.add('hidden');
  els.viewError.classList.add('hidden');
  els.viewSingle.classList.add('hidden');
  els.viewScroll.classList.add('hidden');
  els.viewGrid.classList.add('hidden');
  els.viewHome.classList.remove('hidden');
  renderRecentList();
}

/**
 * 切换到错误视图
 */
function showErrorView(message: string, attemptedPath = '') {
  state.lastAttemptedPath = attemptedPath;
  els.errorMessage.textContent = message;
  els.viewHome.classList.add('hidden');
  els.viewSingle.classList.add('hidden');
  els.viewScroll.classList.add('hidden');
  els.viewGrid.classList.add('hidden');
  els.viewError.classList.remove('hidden');
  els.btnErrorRetry.classList.toggle('hidden', !attemptedPath);
}

/**
 * 计算单页舞台的精确尺寸（支持适应窗口与自定义百分比缩放）
 */
function updateStageSize() {
  if (!state.deck || state.viewMode !== 'single') return;
  const aspect = state.deck.aspectRatio || 16 / 9;
  const vpRect = els.stageViewport.getBoundingClientRect();
  const padX = vpRect.width < 520 ? 28 : 56;
  const padY = vpRect.width < 520 ? 20 : 36;
  const availW = Math.max(160, vpRect.width - padX);
  const availH = Math.max(120, vpRect.height - padY);

  let fitW = availW;
  let fitH = fitW / aspect;
  if (fitH > availH) {
    fitH = availH;
    fitW = fitH * aspect;
  }

  let targetW = fitW;
  let targetH = fitH;
  if (state.zoom !== 'fit') {
    targetW = fitW * state.zoom;
    targetH = fitH * state.zoom;
  }

  els.stageCanvas.style.width = `${Math.round(targetW)}px`;
  els.stageCanvas.style.height = `${Math.round(targetH)}px`;

  const isOverflow = targetW > availW + 4 || targetH > availH + 4;
  els.stageViewport.classList.toggle('pannable', isOverflow);
  els.btnZoomFit.textContent =
    state.zoom === 'fit' ? '适应' : `${Math.round(state.zoom * 100)}%`;
}

/**
 * 渲染当前页（单页模式 + 同步演讲者备注 + 同步底部状态栏）
 */
async function renderCurrentSlide() {
  const deck = state.deck;
  if (!deck) return;

  const slideIndex = Math.min(Math.max(1, state.currentSlide), deck.slideCount);
  state.currentSlide = slideIndex;
  const meta = deck.slides[slideIndex - 1];

  // 更新底部导航控件与备注指示点
  els.inputPage.value = String(slideIndex);
  els.inputPage.max = String(deck.slideCount);
  els.totalPages.textContent = String(deck.slideCount);
  els.slideTitleFooter.textContent = meta?.title || `第 ${slideIndex} 页`;
  els.btnFirst.disabled = slideIndex <= 1;
  els.btnPrev.disabled = slideIndex <= 1;
  els.btnNavPrev.disabled = slideIndex <= 1;
  els.btnNext.disabled = slideIndex >= deck.slideCount;
  els.btnLast.disabled = slideIndex >= deck.slideCount;
  els.btnNavNext.disabled = slideIndex >= deck.slideCount;

  // 演讲者备注状态
  const hasNotes = Boolean(meta?.notes && meta.notes.trim().length > 0);
  els.notesDot.classList.toggle('hidden', !hasNotes);
  els.notesSlideNum.textContent = String(slideIndex);
  if (hasNotes) {
    els.notesContent.textContent = meta.notes;
    els.notesContent.classList.remove('empty');
  } else {
    els.notesContent.textContent = '当前页没有演讲者备注。';
    els.notesContent.classList.add('empty');
  }

  // 同步高亮胶片条和网格卡片
  syncActiveHighlights(slideIndex);

  // 防抖保存当前浏览页码
  if (saveProgressTimer !== null) {
    window.clearTimeout(saveProgressTimer);
  }
  saveProgressTimer = window.setTimeout(() => {
    if (state.deck) {
      void callTool('ppt_update_last_slide', {
        filePath: state.deck.filePath,
        slideNumber: state.currentSlide,
      }).catch(() => {});
    }
  }, 500);

  if (state.viewMode !== 'single') return;

  updateStageSize();

  const requestDeckId = deck.deckId;
  const cached = getCachedAsset(`${requestDeckId}:${deck.renderedAt}:${slideIndex}:f`, false);
  if (!cached) {
    els.slideSpinner.classList.remove('hidden');
  }

  try {
    const asset = await fetchSlideAsset(requestDeckId, slideIndex, false);
    if (!state.deck || state.deck.deckId !== requestDeckId || state.currentSlide !== slideIndex) {
      return;
    }

    // 用按页返回的完整文本与演讲者备注回填摘要（防止超大演示文稿被初始裁剪）
    const slideEntry = state.deck.slides[slideIndex - 1];
    if (slideEntry) {
      if (asset.text) slideEntry.text = asset.text;
      if (typeof asset.notes === 'string') {
        slideEntry.notes = asset.notes;
        slideEntry.hasNotes = asset.notes.trim().length > 0;
        els.notesDot.classList.toggle('hidden', !slideEntry.hasNotes);
        if (slideEntry.hasNotes) {
          els.notesContent.textContent = slideEntry.notes;
          els.notesContent.classList.remove('empty');
        }
      }
    }

    els.slideSpinner.classList.add('hidden');
    if (asset.imageDataUrl) {
      els.slideImage.src = asset.imageDataUrl;
      els.slideImage.classList.remove('hidden');
      els.slideFallback.classList.add('hidden');
    } else {
      els.slideImage.classList.add('hidden');
      els.slideFallback.classList.remove('hidden');
      els.slideFallback.innerHTML = `
        <h3>${escapeHtml(asset.title || `第 ${slideIndex} 页`)}</h3>
        <pre>${escapeHtml(asset.text || '（本页无可提取文本）')}</pre>
      `;
    }

    // 静默预加载相邻页，保证键盘翻页丝滑无等待
    if (slideIndex + 1 <= deck.slideCount) {
      void fetchSlideAsset(requestDeckId, slideIndex + 1, false).catch(() => {});
    }
    if (slideIndex - 1 >= 1) {
      void fetchSlideAsset(requestDeckId, slideIndex - 1, false).catch(() => {});
    }
  } catch (err) {
    els.slideSpinner.classList.add('hidden');
    showToast(`加载第 ${slideIndex} 页失败：${err instanceof Error ? err.message : String(err)}`);
  }
}

function syncActiveHighlights(slideIndex: number) {
  els.filmstripTrack.querySelectorAll<HTMLElement>('.film-item').forEach((item) => {
    const isActive = Number(item.dataset.index) === slideIndex;
    item.classList.toggle('active', isActive);
    if (isActive && state.showFilmstrip) {
      item.scrollIntoView({ behavior: 'smooth', block: 'nearest', inline: 'center' });
    }
  });

  els.gridContainer.querySelectorAll<HTMLElement>('.grid-card').forEach((card) => {
    card.classList.toggle('active', Number(card.dataset.index) === slideIndex);
  });

  els.scrollList.querySelectorAll<HTMLElement>('.scroll-slide-card').forEach((card) => {
    card.classList.toggle('active', Number(card.dataset.index) === slideIndex);
  });
}

/**
 * 构建底部横向缩略图胶片条（懒加载）
 */
function buildFilmstrip() {
  filmObserver?.disconnect();
  els.filmstripTrack.innerHTML = '';
  const deck = state.deck;
  if (!deck) return;

  const aspect = deck.aspectRatio || 16 / 9;
  const itemW = Math.round(66 * aspect);

  filmObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const el = entry.target as HTMLElement;
        const idx = Number(el.dataset.index);
        filmObserver?.unobserve(el);
        void fetchSlideAsset(deck.deckId, idx, true)
          .then((asset) => {
            if (!state.deck || state.deck.deckId !== deck.deckId) return;
            if (asset.imageDataUrl) {
              const img = el.querySelector('img');
              if (img) img.src = asset.imageDataUrl;
            }
          })
          .catch(() => {});
      }
    },
    { root: els.filmstrip, rootMargin: '180px' },
  );

  for (const slide of deck.slides) {
    const item = document.createElement('div');
    item.className = `film-item${slide.index === state.currentSlide ? ' active' : ''}`;
    item.dataset.index = String(slide.index);
    item.style.width = `${itemW}px`;
    item.title = slide.title ? `${slide.index}. ${slide.title}` : `第 ${slide.index} 页`;
    item.innerHTML = `<img alt="第 ${slide.index} 页缩略图" /><span class="film-num">${slide.index}</span>`;
    item.addEventListener('click', () => {
      goToSlide(slide.index);
    });
    els.filmstripTrack.appendChild(item);
    filmObserver.observe(item);
  }
}

/**
 * 构建连续滚动视图（按需懒加载高清图）
 */
function buildScrollView() {
  scrollObserver?.disconnect();
  els.scrollList.innerHTML = '';
  const deck = state.deck;
  if (!deck) return;

  const aspect = deck.aspectRatio || 16 / 9;

  scrollObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const card = entry.target as HTMLElement;
        const idx = Number(card.dataset.index);
        if (card.dataset.loaded === '1') continue;
        card.dataset.loaded = '1';
        void fetchSlideAsset(deck.deckId, idx, false)
          .then((asset) => {
            if (!state.deck || state.deck.deckId !== deck.deckId) return;
            const frame = card.querySelector('.scroll-slide-frame') as HTMLElement;
            if (!frame) return;
            if (asset.imageDataUrl) {
              frame.innerHTML = `<img src="${asset.imageDataUrl}" alt="第 ${idx} 页" />`;
            } else {
              frame.innerHTML = `<div class="slide-fallback"><h3>${escapeHtml(
                asset.title || `第 ${idx} 页`,
              )}</h3><pre>${escapeHtml(asset.text)}</pre></div>`;
            }
          })
          .catch(() => {
            card.dataset.loaded = '0';
          });
      }
    },
    { root: els.viewScroll, rootMargin: '400px 0px' },
  );

  for (const slide of deck.slides) {
    const card = document.createElement('div');
    card.className = `scroll-slide-card${slide.index === state.currentSlide ? ' active' : ''}`;
    card.dataset.index = String(slide.index);
    card.innerHTML = `
      <div class="scroll-slide-header">
        <span>第 ${slide.index} 页${slide.title ? ' · ' + escapeHtml(slide.title) : ''}</span>
        <span>${slide.hasNotes ? '含演讲者备注' : ''}</span>
      </div>
      <div class="scroll-slide-frame" style="aspect-ratio: ${aspect.toFixed(4)};">
        <div class="slide-spinner"><div class="spinner"></div></div>
      </div>
    `;
    card.addEventListener('click', () => {
      state.currentSlide = slide.index;
      void renderCurrentSlide();
    });
    card.addEventListener('dblclick', () => {
      state.currentSlide = slide.index;
      setViewMode('single');
    });
    els.scrollList.appendChild(card);
    scrollObserver.observe(card);
  }
}

/**
 * 构建网格总览视图（懒加载缩略图）
 */
function buildGridView() {
  gridObserver?.disconnect();
  els.gridContainer.innerHTML = '';
  const deck = state.deck;
  if (!deck) return;

  const aspect = deck.aspectRatio || 16 / 9;

  gridObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const card = entry.target as HTMLElement;
        const idx = Number(card.dataset.index);
        gridObserver?.unobserve(card);
        void fetchSlideAsset(deck.deckId, idx, true)
          .then((asset) => {
            if (!state.deck || state.deck.deckId !== deck.deckId) return;
            const thumb = card.querySelector('.grid-thumb') as HTMLElement;
            if (!thumb) return;
            if (asset.imageDataUrl) {
              thumb.innerHTML = `<img src="${asset.imageDataUrl}" alt="第 ${idx} 页" />`;
            } else {
              thumb.textContent = asset.title || `第 ${idx} 页`;
            }
          })
          .catch(() => {});
      }
    },
    { root: els.viewGrid, rootMargin: '250px' },
  );

  for (const slide of deck.slides) {
    const card = document.createElement('div');
    card.className = `grid-card${slide.index === state.currentSlide ? ' active' : ''}`;
    card.dataset.index = String(slide.index);
    card.innerHTML = `
      <div class="grid-thumb" style="aspect-ratio: ${aspect.toFixed(4)};">加载中…</div>
      <div class="grid-caption">
        <span class="grid-num">${slide.index}</span>
        <span class="grid-title" title="${escapeHtml(slide.title)}">${escapeHtml(
      slide.title || `第 ${slide.index} 页`,
    )}</span>
      </div>
    `;
    card.addEventListener('click', () => {
      state.currentSlide = slide.index;
      setViewMode('single');
    });
    els.gridContainer.appendChild(card);
    gridObserver.observe(card);
  }
}

/**
 * 切换视图模式：single / scroll / grid
 */
function setViewMode(mode: ViewMode) {
  state.viewMode = mode;
  els.modeSingle.classList.toggle('active', mode === 'single');
  els.modeScroll.classList.toggle('active', mode === 'scroll');
  els.modeGrid.classList.toggle('active', mode === 'grid');

  els.viewSingle.classList.toggle('hidden', mode !== 'single');
  els.viewScroll.classList.toggle('hidden', mode !== 'scroll');
  els.viewGrid.classList.toggle('hidden', mode !== 'grid');

  if (!state.deck) return;

  if (mode === 'single') {
    void renderCurrentSlide();
  } else if (mode === 'scroll') {
    if (els.scrollList.children.length !== state.deck.slideCount) {
      buildScrollView();
    }
    const target = els.scrollList.querySelector<HTMLElement>(
      `.scroll-slide-card[data-index="${state.currentSlide}"]`,
    );
    target?.scrollIntoView({ behavior: 'instant' as ScrollBehavior, block: 'start' });
    void renderCurrentSlide();
  } else if (mode === 'grid') {
    if (els.gridContainer.children.length !== state.deck.slideCount) {
      buildGridView();
    }
    applySearchHighlightsToGrid();
    void renderCurrentSlide();
  }
}

/**
 * 跳转到指定页
 */
function goToSlide(targetIndex: number) {
  if (!state.deck) return;
  const clamped = Math.min(Math.max(1, targetIndex), state.deck.slideCount);
  state.currentSlide = clamped;
  void renderCurrentSlide();

  if (state.viewMode === 'scroll') {
    const card = els.scrollList.querySelector<HTMLElement>(
      `.scroll-slide-card[data-index="${clamped}"]`,
    );
    card?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
}

/**
 * 激活演示文稿到界面中
 */
function applyLoadedDeck(deck: DeckSummary, initialSlide = 1) {
  state.deck = deck;
  state.currentSlide = Math.min(Math.max(1, initialSlide), Math.max(1, deck.slideCount));
  state.zoom = 'fit';
  state.searchMatches = [];
  state.searchCursor = -1;

  els.docTitle.textContent = deck.fileName;
  els.docTitle.title = deck.filePath;
  const sizeLabel = formatFileSize(deck.fileSize);
  els.enginePill.textContent = sizeLabel
    ? `${sizeLabel} · ${formatEngineLabel(deck.engine)}`
    : formatEngineLabel(deck.engine);
  els.enginePill.classList.remove('hidden');

  els.btnRefresh.classList.remove('hidden');
  els.deckTools.classList.remove('hidden');
  els.footer.classList.remove('hidden');
  els.viewHome.classList.add('hidden');
  els.viewError.classList.add('hidden');
  els.inputPath.value = deck.filePath;

  // 清空旧模式的 DOM，按需重建
  els.scrollList.innerHTML = '';
  els.gridContainer.innerHTML = '';
  if (state.showFilmstrip) {
    buildFilmstrip();
  }

  setViewMode(state.viewMode);
}

/**
 * 按路径请求服务端加载/渲染 PPT
 */
async function openDeckByPath(filePath: string, forceRefresh = false, slideNumber = 1) {
  const cleaned = filePath.trim();
  if (!cleaned) {
    showToast('请输入本地 PPT 文件路径');
    return;
  }
  state.lastAttemptedPath = cleaned;
  setLoading(
    true,
    forceRefresh ? '正在重新渲染演示文稿…' : '正在加载演示文稿…',
    cleaned,
  );

  try {
    const res = await callTool<{
      deck: DeckSummary;
      initialSlide?: number;
      recent?: RecentDeckItem[];
    }>('ppt_load_deck', {
      filePath: cleaned,
      forceRefresh,
      slideNumber,
    });

    if (res.recent) {
      state.recent = res.recent;
    }
    if (forceRefresh && res.deck) {
      clearDeckAssetCache(res.deck.deckId);
    }
    els.pathBar.classList.add('hidden');
    applyLoadedDeck(res.deck, res.initialSlide ?? slideNumber);
    if (forceRefresh) {
      showToast('已重新渲染最新版本');
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    showErrorView(msg, cleaned);
  } finally {
    setLoading(false);
  }
}

/**
 * 弹出系统原生文件选择框并加载选中 PPT
 */
async function handlePickFile() {
  try {
    const res = await callTool<{ cancelled: boolean; filePath: string | null }>('ppt_pick_file');
    if (!res.cancelled && res.filePath) {
      await openDeckByPath(res.filePath, false, 1);
    }
  } catch (err) {
    showToast(`打开文件选择器失败：${err instanceof Error ? err.message : String(err)}`);
  }
}

/**
 * 页内全文搜索
 */
function runSearch(query: string) {
  const deck = state.deck;
  if (!deck) return;
  const q = query.trim().toLowerCase();
  if (!q) {
    state.searchMatches = [];
    state.searchCursor = -1;
    els.searchCount.textContent = '';
    applySearchHighlightsToGrid();
    return;
  }

  const matches: number[] = [];
  for (const slide of deck.slides) {
    const haystack = `${slide.title}\n${slide.text}\n${slide.notes}`.toLowerCase();
    if (haystack.includes(q)) {
      matches.push(slide.index);
    }
  }
  state.searchMatches = matches;
  if (matches.length > 0) {
    state.searchCursor = 0;
    els.searchCount.textContent = `1 / ${matches.length}`;
    goToSlide(matches[0]);
  } else {
    state.searchCursor = -1;
    els.searchCount.textContent = '0 处匹配';
  }
  applySearchHighlightsToGrid();
}

function stepSearch(delta: number) {
  if (state.searchMatches.length === 0) return;
  state.searchCursor =
    (state.searchCursor + delta + state.searchMatches.length) % state.searchMatches.length;
  const slideIdx = state.searchMatches[state.searchCursor];
  els.searchCount.textContent = `${state.searchCursor + 1} / ${state.searchMatches.length}`;
  goToSlide(slideIdx);
}

function applySearchHighlightsToGrid() {
  const matchSet = new Set(state.searchMatches);
  els.gridContainer.querySelectorAll<HTMLElement>('.grid-card').forEach((card) => {
    card.classList.toggle('matched', matchSet.has(Number(card.dataset.index)));
  });
}

/**
 * 将当前幻灯片文本与演讲者备注附加到宿主对话上下文
 */
async function attachCurrentSlideToContext() {
  if (!state.deck || !state.canUpdateContext) return;
  const slide = state.deck.slides[state.currentSlide - 1];
  if (!slide) return;

  const lines = [
    `PPT 文件：${state.deck.filePath}`,
    `当前页码：第 ${slide.index} / ${state.deck.slideCount} 页`,
    slide.title ? `标题：${slide.title}` : '',
    slide.text ? `\n页面正文：\n${slide.text}` : '',
    slide.notes ? `\n演讲者备注：\n${slide.notes}` : '',
  ].filter(Boolean);

  try {
    await app.updateModelContext({
      content: [
        {
          type: 'text',
          text: lines.join('\n'),
          _meta: {
            'com.google.antigravity/ui': {
              label: `${state.deck.fileName} · 第 ${slide.index} 页`,
              description: slide.title || `第 ${slide.index} 页内容与演讲者备注`,
            },
          },
        } as unknown as { type: 'text'; text: string },
      ],
    });
    showToast(`已将第 ${slide.index} 页引用到下一条对话`);
  } catch (err) {
    showToast(`附加失败：${err instanceof Error ? err.message : String(err)}`);
  }
}

/**
 * 缩放控制
 */
function adjustZoom(delta: number) {
  const current = state.zoom === 'fit' ? 1 : state.zoom;
  const next = Math.min(3, Math.max(0.5, Math.round((current + delta) * 10) / 10));
  state.zoom = Math.abs(next - 1) < 0.05 ? 'fit' : next;
  updateStageSize();
}

/**
 * 绑定所有交互事件
 */
function bindEvents() {
  els.btnHome.addEventListener('click', async () => {
    try {
      const res = await callTool<{ recent: RecentDeckItem[] }>('ppt_list_recent');
      state.recent = res.recent || [];
    } catch {
      // 使用内存缓存列表
    }
    showHomeView();
  });

  els.btnPickFile.addEventListener('click', () => void handlePickFile());
  els.btnHomePick.addEventListener('click', () => void handlePickFile());
  els.btnErrorPick.addEventListener('click', () => void handlePickFile());

  els.btnTogglePath.addEventListener('click', () => {
    const willShow = els.pathBar.classList.contains('hidden');
    els.pathBar.classList.toggle('hidden', !willShow);
    if (willShow) {
      els.searchBar.classList.add('hidden');
      els.inputPath.focus();
      els.inputPath.select();
    }
  });

  els.btnClosePath.addEventListener('click', () => els.pathBar.classList.add('hidden'));
  els.btnOpenPath.addEventListener('click', () => void openDeckByPath(els.inputPath.value));
  els.inputPath.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') void openDeckByPath(els.inputPath.value);
    if (e.key === 'Escape') els.pathBar.classList.add('hidden');
  });

  els.btnHomeOpen.addEventListener('click', () => void openDeckByPath(els.homeInputPath.value));
  els.homeInputPath.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') void openDeckByPath(els.homeInputPath.value);
  });

  els.btnRefresh.addEventListener('click', () => {
    if (!state.deck) return;
    void openDeckByPath(state.deck.filePath, true, state.currentSlide);
  });

  els.btnErrorRetry.addEventListener('click', () => {
    if (state.lastAttemptedPath) {
      void openDeckByPath(state.lastAttemptedPath, true, 1);
    }
  });

  // 视图切换
  els.modeSingle.addEventListener('click', () => setViewMode('single'));
  els.modeScroll.addEventListener('click', () => setViewMode('scroll'));
  els.modeGrid.addEventListener('click', () => setViewMode('grid'));

  // 搜索抽屉
  els.btnSearch.addEventListener('click', () => {
    const willShow = els.searchBar.classList.contains('hidden');
    els.searchBar.classList.toggle('hidden', !willShow);
    els.btnSearch.classList.toggle('active', willShow);
    if (willShow) {
      els.pathBar.classList.add('hidden');
      els.inputSearch.focus();
      els.inputSearch.select();
    } else {
      els.inputSearch.value = '';
      runSearch('');
    }
  });

  els.btnCloseSearch.addEventListener('click', () => {
    els.searchBar.classList.add('hidden');
    els.btnSearch.classList.remove('active');
    els.inputSearch.value = '';
    runSearch('');
  });

  els.inputSearch.addEventListener('input', () => runSearch(els.inputSearch.value));
  els.inputSearch.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      stepSearch(e.shiftKey ? -1 : 1);
    } else if (e.key === 'Escape') {
      els.btnCloseSearch.click();
    }
  });
  els.btnSearchPrev.addEventListener('click', () => stepSearch(-1));
  els.btnSearchNext.addEventListener('click', () => stepSearch(1));

  // 演讲者备注抽屉
  const toggleNotes = () => {
    state.showNotes = !state.showNotes;
    els.notesDrawer.classList.toggle('hidden', !state.showNotes);
    els.btnNotes.classList.toggle('active', state.showNotes);
    window.requestAnimationFrame(() => updateStageSize());
  };
  els.btnNotes.addEventListener('click', toggleNotes);
  els.btnCloseNotes.addEventListener('click', toggleNotes);
  els.btnCopyNotes.addEventListener('click', async () => {
    const slide = state.deck?.slides[state.currentSlide - 1];
    if (!slide?.notes) {
      showToast('当前页暂无备注可复制');
      return;
    }
    try {
      await navigator.clipboard.writeText(slide.notes);
      showToast('已复制演讲者备注');
    } catch {
      showToast('当前环境不允许直接写入剪贴板');
    }
  });

  // 引用此页到对话上下文
  els.btnAttachContext.addEventListener('click', () => void attachCurrentSlideToContext());

  // 缩略图胶片条开关
  els.btnToggleFilmstrip.addEventListener('click', () => {
    state.showFilmstrip = !state.showFilmstrip;
    els.filmstrip.classList.toggle('hidden', !state.showFilmstrip);
    els.btnToggleFilmstrip.classList.toggle('active', state.showFilmstrip);
    if (state.showFilmstrip && state.deck) {
      if (els.filmstripTrack.children.length !== state.deck.slideCount) {
        buildFilmstrip();
      }
      syncActiveHighlights(state.currentSlide);
    }
    window.requestAnimationFrame(() => updateStageSize());
  });

  // 翻页控制
  els.btnFirst.addEventListener('click', () => goToSlide(1));
  els.btnPrev.addEventListener('click', () => goToSlide(state.currentSlide - 1));
  els.btnNavPrev.addEventListener('click', () => goToSlide(state.currentSlide - 1));
  els.btnNext.addEventListener('click', () => goToSlide(state.currentSlide + 1));
  els.btnNavNext.addEventListener('click', () => goToSlide(state.currentSlide + 1));
  els.btnLast.addEventListener('click', () => {
    if (state.deck) goToSlide(state.deck.slideCount);
  });

  els.inputPage.addEventListener('change', () => {
    const val = parseInt(els.inputPage.value, 10);
    if (!Number.isNaN(val)) goToSlide(val);
  });

  // 缩放控制
  els.btnZoomOut.addEventListener('click', () => adjustZoom(-0.2));
  els.btnZoomIn.addEventListener('click', () => adjustZoom(0.2));
  els.btnZoomFit.addEventListener('click', () => {
    state.zoom = 'fit';
    updateStageSize();
  });

  // Ctrl + 滚轮缩放；单页未缩放时滚轮翻页
  let wheelLock = 0;
  els.stageViewport.addEventListener(
    'wheel',
    (e) => {
      if (!state.deck || state.viewMode !== 'single') return;
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault();
        adjustZoom(e.deltaY < 0 ? 0.15 : -0.15);
        return;
      }
      if (state.zoom === 'fit') {
        const now = Date.now();
        if (now - wheelLock < 220) return;
        if (Math.abs(e.deltaY) > 18) {
          wheelLock = now;
          goToSlide(state.currentSlide + (e.deltaY > 0 ? 1 : -1));
        }
      }
    },
    { passive: false },
  );

  // 放大后的画布拖拽平移
  let isPanning = false;
  let panStartX = 0;
  let panStartY = 0;
  let scrollStartLeft = 0;
  let scrollStartTop = 0;

  els.stageViewport.addEventListener('mousedown', (e) => {
    if (!els.stageViewport.classList.contains('pannable')) return;
    isPanning = true;
    panStartX = e.clientX;
    panStartY = e.clientY;
    scrollStartLeft = els.stageViewport.scrollLeft;
    scrollStartTop = els.stageViewport.scrollTop;
    els.stageViewport.classList.add('panning');
  });

  window.addEventListener('mousemove', (e) => {
    if (!isPanning) return;
    els.stageViewport.scrollLeft = scrollStartLeft - (e.clientX - panStartX);
    els.stageViewport.scrollTop = scrollStartTop - (e.clientY - panStartY);
  });

  window.addEventListener('mouseup', () => {
    if (!isPanning) return;
    isPanning = false;
    els.stageViewport.classList.remove('panning');
  });

  // 窗口尺寸变化自动重算单页适配大小
  const resizeObserver = new ResizeObserver(() => {
    updateStageSize();
  });
  resizeObserver.observe(els.stageViewport);

  // 全局键盘快捷键
  window.addEventListener('keydown', (e) => {
    const tag = (e.target as HTMLElement)?.tagName;
    const isInput = tag === 'INPUT' || tag === 'TEXTAREA';

    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
      if (state.deck) {
        e.preventDefault();
        els.searchBar.classList.remove('hidden');
        els.btnSearch.classList.add('active');
        els.inputSearch.focus();
        els.inputSearch.select();
      }
      return;
    }

    if (isInput || !state.deck) return;

    switch (e.key) {
      case 'ArrowRight':
      case 'ArrowDown':
      case 'PageDown':
      case ' ':
        e.preventDefault();
        goToSlide(state.currentSlide + 1);
        break;
      case 'ArrowLeft':
      case 'ArrowUp':
      case 'PageUp':
        e.preventDefault();
        goToSlide(state.currentSlide - 1);
        break;
      case 'Home':
        e.preventDefault();
        goToSlide(1);
        break;
      case 'End':
        e.preventDefault();
        goToSlide(state.deck.slideCount);
        break;
      case '+':
      case '=':
        e.preventDefault();
        adjustZoom(0.2);
        break;
      case '-':
        e.preventDefault();
        adjustZoom(-0.2);
        break;
      case '0':
        e.preventDefault();
        state.zoom = 'fit';
        updateStageSize();
        break;
      case 'g':
      case 'G':
        e.preventDefault();
        setViewMode(state.viewMode === 'grid' ? 'single' : 'grid');
        break;
      case 'n':
      case 'N':
        e.preventDefault();
        els.btnNotes.click();
        break;
      case '1':
        setViewMode('single');
        break;
      case '2':
        setViewMode('scroll');
        break;
      case '3':
        setViewMode('grid');
        break;
    }
  });
}

/**
 * 同步宿主深浅主题与样式变量
 */
function syncHostTheme() {
  const ctx = app.getHostContext();
  if (!ctx) return;
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
    document.documentElement.setAttribute('data-theme', ctx.theme);
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
}

/**
 * 处理主工具 open_ppt_preview 返回的结果
 */
function handleToolResult(structured: Record<string, unknown> | undefined) {
  setLoading(false);
  if (!structured) {
    showHomeView();
    return;
  }

  if (Array.isArray(structured.recent)) {
    state.recent = structured.recent as RecentDeckItem[];
  }

  const mode = structured.mode as string | undefined;
  if (mode === 'deck' && structured.deck) {
    const deck = structured.deck as DeckSummary;
    const initialSlide =
      typeof structured.initialSlide === 'number' ? structured.initialSlide : 1;
    applyLoadedDeck(deck, initialSlide);
  } else if (mode === 'error') {
    showErrorView(
      String(structured.error || '加载 PPT 时发生未知错误'),
      String(structured.attemptedPath || ''),
    );
  } else {
    showHomeView();
  }
}

async function bootstrap() {
  bindEvents();

  // 在 connect() 前注册全部生命周期回调，防止漏收首包消息
  app.ontoolinput = ({ arguments: args }) => {
    const filePath = typeof args?.filePath === 'string' ? args.filePath : '';
    if (filePath.trim()) {
      setLoading(true, '正在渲染演示文稿…', filePath);
    }
  };

  app.ontoolresult = (result) => {
    handleToolResult(result.structuredContent as Record<string, unknown> | undefined);
  };

  app.ontoolcancelled = () => {
    setLoading(false);
  };

  app.onhostcontextchanged = (ctx) => {
    if (ctx.theme) {
      applyDocumentTheme(ctx.theme);
      document.documentElement.setAttribute('data-theme', ctx.theme);
    }
    if (ctx.styles?.variables) {
      applyHostStyleVariables(ctx.styles.variables);
    }
  };

  await app.connect();
  syncHostTheme();

  // 检查宿主是否支持将当前页附加到对话上下文（全局全屏视图无对话上下文，自动隐藏按钮）
  const caps = app.getHostCapabilities();
  state.canUpdateContext = Boolean(caps?.updateModelContext);
  els.btnAttachContext.classList.toggle('hidden', !state.canUpdateContext);
}

bootstrap().catch((err) => {
  console.error('[ppt-preview-ui] Init error:', err);
  showErrorView(`初始化侧栏预览组件失败：${err instanceof Error ? err.message : String(err)}`);
});
