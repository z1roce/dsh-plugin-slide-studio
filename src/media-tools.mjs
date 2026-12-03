/**
 * media-tools.mjs
 * 免密高清配图搜索 (Openverse + Wikimedia Commons) 与纯无头浏览器 Canvas 焦点裁切（零 C++ 编译依赖）
 */

import fs from 'node:fs/promises';
import path from 'node:path';
import { expandUserPath, playwrightCore, resolveBrowserExecutable } from './browser-runtime.mjs';

export async function searchFreeMedia(query, limit = 6, { signal = null } = {}) {
  signal?.throwIfAborted?.();
  const results = [];
  const q = String(query || '').trim();
  if (!q) return results;
  const combineSignal = (ms) => (signal ? AbortSignal.any([signal, AbortSignal.timeout(ms)]) : AbortSignal.timeout(ms));

  // 1. Openverse 免密公开 API
  try {
    const ovUrl = `https://api.openverse.org/v1/images/?q=${encodeURIComponent(q)}&page_size=${Math.min(20, limit * 2)}`;
    const res = await fetch(ovUrl, {
      headers: { 'User-Agent': 'DSH-SlideStudio/2.1' },
      signal: combineSignal(8000),
    });
    if (res.ok) {
      const data = await res.json();
      for (const item of data.results || []) {
        if (!item.url || (item.width && item.width < 500)) continue;
        results.push({
          title: item.title || q,
          url: item.url,
          thumbnail: item.thumbnail || item.url,
          width: item.width || null,
          height: item.height || null,
          license: item.license || 'cc',
          source: 'openverse',
        });
        if (results.length >= limit) return results;
      }
    }
  } catch (err) {
    if (signal?.aborted) throw err;
  }

  // 2. Wikimedia Commons 免密回退
  try {
    const wmUrl = `https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrnamespace=6&gsrsearch=${encodeURIComponent(q)}&gsrlimit=${Math.min(15, limit * 2)}&prop=imageinfo&iiprop=url|size|mime&iiurlwidth=1280&format=json&origin=*`;
    const res = await fetch(wmUrl, {
      headers: { 'User-Agent': 'DSH-SlideStudio/2.1' },
      signal: combineSignal(8000),
    });
    if (res.ok) {
      const data = await res.json();
      const pages = Object.values(data.query?.pages || {});
      for (const p of pages) {
        const info = p.imageinfo?.[0];
        if (!info || !/^image\/(jpeg|png|webp)$/i.test(info.mime || '')) continue;
        if (info.width && info.width < 500) continue;
        results.push({
          title: String(p.title || '').replace(/^File:/i, ''),
          url: info.thumburl || info.url,
          originalUrl: info.url,
          width: info.thumbwidth || info.width,
          height: info.thumbheight || info.height,
          license: 'wikimedia-commons',
          source: 'wikimedia',
        });
        if (results.length >= limit) break;
      }
    }
  } catch (err) {
    if (signal?.aborted) throw err;
  }

  return results;
}

export async function fetchAndCropImage({
  url,
  outputPath,
  width = 800,
  height = 500,
  focus = 'center',
  cwd = process.cwd(),
  signal = null,
}) {
  signal?.throwIfAborted?.();
  const absOut = expandUserPath(outputPath, cwd);
  const fetchSignal = signal ? AbortSignal.any([signal, AbortSignal.timeout(15000)]) : AbortSignal.timeout(15000);
  const res = await fetch(url, {
    headers: { 'User-Agent': 'Mozilla/5.0 DSH-SlideStudio/2.1' },
    signal: fetchSignal,
  });
  if (!res.ok) {
    throw new Error(`下载图片失败 (${res.status}): ${url}`);
  }
  const contentType = res.headers.get('content-type') || 'image/jpeg';
  const buf = Buffer.from(await res.arrayBuffer());
  const dataUri = `data:${contentType.split(';')[0]};base64,${buf.toString('base64')}`;

  const browser = await playwrightCore.chromium.launch({
    executablePath: resolveBrowserExecutable(),
    headless: true,
    args: ['--no-sandbox', '--disable-gpu'],
  });
  const onAbort = () => {
    browser.close().catch(() => {});
  };
  signal?.addEventListener?.('abort', onAbort, { once: true });

  try {
    const page = await browser.newPage();
    const croppedDataUrl = await page.evaluate(
      async ({ src, tw, th, focusMode }) => {
        const im = await new Promise((resolve, reject) => {
          const i = new Image();
          i.onload = () => resolve(i);
          i.onerror = reject;
          i.src = src;
        });
        const cv = document.createElement('canvas');
        cv.width = tw;
        cv.height = th;
        const ctx = cv.getContext('2d');

        const scale = Math.max(tw / im.naturalWidth, th / im.naturalHeight);
        const sw = tw / scale;
        const sh = th / scale;
        let sx = (im.naturalWidth - sw) / 2;
        let sy = (im.naturalHeight - sh) / 2;
        if (focusMode === 'top') sy = 0;
        else if (focusMode === 'bottom') sy = im.naturalHeight - sh;
        else if (focusMode === 'left') sx = 0;
        else if (focusMode === 'right') sx = im.naturalWidth - sw;

        ctx.drawImage(im, sx, sy, sw, sh, 0, 0, tw, th);
        return cv.toDataURL('image/png');
      },
      { src: dataUri, tw: Math.round(width), th: Math.round(height), focusMode: focus }
    );

    const pngBase64 = croppedDataUrl.replace(/^data:image\/png;base64,/, '');
    await fs.mkdir(path.dirname(absOut), { recursive: true });
    await fs.writeFile(absOut, Buffer.from(pngBase64, 'base64'));
    return {
      ok: true,
      outputPath: absOut,
      width: Math.round(width),
      height: Math.round(height),
    };
  } finally {
    signal?.removeEventListener?.('abort', onAbort);
    await browser.close().catch(() => {});
  }
}
