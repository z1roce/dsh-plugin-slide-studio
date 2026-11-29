import { existsSync, readdirSync } from 'node:fs';
import fs from 'node:fs/promises';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
export const PLUGIN_ROOT = path.resolve(__dirname, '..');

const localRequire = createRequire(import.meta.url);

async function loadPackageWithFallback(pkgName, subPath = '') {
  try {
    return await import(pkgName);
  } catch {}
  try {
    return localRequire(pkgName);
  } catch {}
  // 开发环境回退：若本地存在运行时缓存则自动加载
  const cacheRoot = path.join(os.homedir(), '.cache', 'codex-runtimes');
  if (existsSync(cacheRoot)) {
    for (const entry of readdirSync(cacheRoot, { withFileTypes: true })) {
      if (!entry.isDirectory()) continue;
      const cand = path.join(cacheRoot, entry.name, 'dependencies', 'node', 'node_modules', pkgName, subPath);
      if (existsSync(cand)) {
        return import(pathToFileURL(cand).href);
      }
    }
  }
  throw new Error(
    `缺少依赖包 "${pkgName}"。请在 dsh-plugin-slide-studio 目录运行 "npm install" 安装纯 JS 依赖。`
  );
}

const pptxMod = await loadPackageWithFallback('pptxgenjs', 'dist/pptxgen.es.js');
export const PptxGenJS = pptxMod.default || pptxMod;

const pwMod = await loadPackageWithFallback('playwright-core', 'index.mjs');
export const playwrightCore = pwMod.default || pwMod;

const zipMod = await loadPackageWithFallback('jszip', 'lib/index.js');
export const JSZip = zipMod.default || zipMod;

export function expandUserPath(inputPath, baseDir = process.cwd()) {
  if (!inputPath) return null;
  let p = String(inputPath).trim();
  if (p === '~') return os.homedir();
  if (p.startsWith('~/') || p.startsWith('~\\')) {
    p = path.join(os.homedir(), p.slice(2));
  }
  return path.isAbsolute(p) ? path.normalize(p) : path.resolve(baseDir, p);
}

export function resolveBrowserExecutable() {
  if (process.env.SLIDE_STUDIO_BROWSER && existsSync(process.env.SLIDE_STUDIO_BROWSER)) {
    return process.env.SLIDE_STUDIO_BROWSER;
  }

  const candidates = [
    'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
    path.join(process.env.LOCALAPPDATA || '', 'Google\\Chrome\\Application\\chrome.exe'),
    'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
    'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
    '/Applications/Chromium.app/Contents/MacOS/Chromium',
    '/usr/bin/google-chrome',
    '/usr/bin/google-chrome-stable',
    '/usr/bin/microsoft-edge',
    '/usr/bin/chromium-browser',
    '/usr/bin/chromium',
  ];

  for (const c of candidates) {
    if (c && existsSync(c)) return c;
  }

  const pwDirs = [
    path.join(process.env.LOCALAPPDATA || '', 'ms-playwright'),
    path.join(os.homedir(), 'Library', 'Caches', 'ms-playwright'),
    path.join(os.homedir(), '.cache', 'ms-playwright'),
  ];
  for (const root of pwDirs) {
    if (!root || !existsSync(root)) continue;
    for (const d of readdirSync(root).filter((n) => n.startsWith('chromium')).sort().reverse()) {
      for (const rel of [
        ['chrome-win', 'chrome.exe'],
        ['chrome-win64', 'chrome.exe'],
        ['chrome-linux', 'chrome'],
        ['chrome-mac', 'Chromium.app', 'Contents', 'MacOS', 'Chromium'],
      ]) {
        const exe = path.join(root, d, ...rel);
        if (existsSync(exe)) return exe;
      }
    }
  }

  throw new Error(
    '未检测到本机 Chrome 或 Edge 浏览器。Windows 10/11 默认自带 Edge，也可安装 Chrome 或设置环境变量 SLIDE_STUDIO_BROWSER。'
  );
}

export function normalizeFontFace(fontStack, fallback = 'Microsoft YaHei') {
  if (!fontStack) return fallback;
  const first = String(fontStack)
    .split(',')[0]
    .trim()
    .replace(/^['"]|['"]$/g, '');
  if (!first || /^(sans-serif|serif|monospace|system-ui|-apple-system)$/i.test(first)) {
    return fallback;
  }
  const map = {
    'Microsoft YaHei UI': 'Microsoft YaHei',
    'PingFang SC': 'Microsoft YaHei',
    'Hiragino Sans GB': 'Microsoft YaHei',
    'Noto Sans SC': 'Microsoft YaHei',
    'Source Han Sans SC': 'Microsoft YaHei',
    'Noto Serif SC': 'SimSun',
    'Source Han Serif SC': 'SimSun',
    'Songti SC': 'SimSun',
  };
  return map[first] || first;
}

/**
 * 纯无头浏览器 Canvas 合成高质感缩略图矩阵 contact-sheet.png（零原生 C++ skia-canvas 编译依赖）
 */
export async function buildContactSheetInPage(page, slideBase64Pngs, outPath, { cols = 2, tileWidth = 600 } = {}) {
  if (!slideBase64Pngs?.length) return null;
  const dataUrl = await page.evaluate(
    async ({ images, colsCount, tileW }) => {
      const slideW = 1280;
      const slideH = 720;
      const rows = Math.ceil(images.length / colsCount);
      const pad = 28;
      const gapX = 24;
      const gapY = 36;
      const labelH = 22;
      const tileH = Math.round((tileW * slideH) / slideW);
      const cw = pad * 2 + colsCount * tileW + (colsCount - 1) * gapX;
      const ch = pad * 2 + rows * (tileH + labelH) + (rows - 1) * gapY;

      const cv = document.createElement('canvas');
      cv.width = cw;
      cv.height = ch;
      const ctx = cv.getContext('2d');
      ctx.fillStyle = '#E2E8F0';
      ctx.fillRect(0, 0, cw, ch);

      const loadImg = (src) =>
        new Promise((res, rej) => {
          const im = new Image();
          im.onload = () => res(im);
          im.onerror = rej;
          im.src = src;
        });

      for (let i = 0; i < images.length; i += 1) {
        const col = i % colsCount;
        const row = Math.floor(i / colsCount);
        const x = pad + col * (tileW + gapX);
        const y = pad + row * (tileH + labelH + gapY);

        ctx.fillStyle = '#334155';
        ctx.font = 'bold 13px "Microsoft YaHei UI", system-ui, sans-serif';
        ctx.fillText(`Slide ${String(i + 1).padStart(2, '0')}`, x + 2, y + 15);

        const imgY = y + labelH;
        ctx.save();
        ctx.shadowColor = 'rgba(15, 23, 42, 0.12)';
        ctx.shadowBlur = 14;
        ctx.shadowOffsetY = 4;
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(x, imgY, tileW, tileH);
        ctx.restore();

        const im = await loadImg(images[i]);
        ctx.drawImage(im, x, imgY, tileW, tileH);

        ctx.strokeStyle = '#CBD5E1';
        ctx.lineWidth = 1;
        ctx.strokeRect(x, imgY, tileW, tileH);
      }
      return cv.toDataURL('image/png');
    },
    { images: slideBase64Pngs, colsCount: cols, tileW: tileWidth }
  );

  const b64 = dataUrl.replace(/^data:image\/png;base64,/, '');
  await fs.mkdir(path.dirname(outPath), { recursive: true });
  await fs.writeFile(outPath, Buffer.from(b64, 'base64'));
  return outPath;
}
