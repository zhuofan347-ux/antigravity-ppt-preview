import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const distDir = path.join(rootDir, 'dist');

async function build() {
  await fs.mkdir(distDir, { recursive: true });

  // 1. 打包前端交互脚本为内存 IIFE，并内联到单文件 dist/app.html（满足 MCP App 默认 CSP 要求）
  const uiBundle = await esbuild.build({
    entryPoints: [path.join(rootDir, 'src', 'ui', 'app.ts')],
    bundle: true,
    write: false,
    format: 'iife',
    platform: 'browser',
    target: ['es2022'],
    minify: true,
  });

  const jsCode = uiBundle.outputFiles[0].text;
  const cssCode = await fs.readFile(path.join(rootDir, 'src', 'ui', 'style.css'), 'utf8');
  const htmlTemplate = await fs.readFile(path.join(rootDir, 'src', 'ui', 'index.html'), 'utf8');

  const singleFileHtml = htmlTemplate
    .replace('/*__INLINE_CSS__*/', () => cssCode)
    .replace('/*__INLINE_JS__*/', () => jsCode);

  await fs.writeFile(path.join(distDir, 'app.html'), singleFileHtml, 'utf8');

  // 2. 打包 MCP 服务端为自包含 CommonJS 单文件，启动零外部依赖隐患
  await esbuild.build({
    entryPoints: [path.join(rootDir, 'src', 'server.ts')],
    bundle: true,
    outfile: path.join(distDir, 'server.cjs'),
    format: 'cjs',
    platform: 'node',
    target: ['node20'],
    minify: false,
    sourcemap: false,
  });

  const htmlStat = await fs.stat(path.join(distDir, 'app.html'));
  const srvStat = await fs.stat(path.join(distDir, 'server.cjs'));
  console.log(
    `Build succeeded:\n  dist/app.html (${(htmlStat.size / 1024).toFixed(1)} KB)\n  dist/server.cjs (${(srvStat.size / 1024).toFixed(1)} KB)`,
  );
}

build().catch((err) => {
  console.error('Build failed:', err);
  process.exit(1);
});
