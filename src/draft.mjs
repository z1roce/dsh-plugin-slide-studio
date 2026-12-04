import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { randomUUID } from 'node:crypto';
import { expandUserPath } from './browser-runtime.mjs';
import { validateWorld } from './guide.mjs';

const storageName = '.slide-studio-v2';
const metadataName = 'draft.json';
const tagPattern = /<!--[\s\S]*?-->|<\/?([A-Za-z][\w:-]*)\b(?:[^>"']|"[^"]*"|'[^']*')*>/gi;

function singleSlide(input) {
  if (typeof input !== 'string') throw new Error('html 需要包含一页完整的 <section class="slide">。');
  const html = input.trim();
  let depth = 0;
  let seen = false;
  let cursor = 0;
  const tags = new RegExp(tagPattern);
  let match;
  while ((match = tags.exec(html))) {
    if (!depth && html.slice(cursor, match.index).trim()) break;
    cursor = tags.lastIndex;
    const [tag, rawName] = match;
    if (!rawName) continue;
    const name = rawName.toLowerCase();
    const closing = tag.startsWith('</');
    const attrs = [...tag.matchAll(/\s+([^\s"'=<>/]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g)];
    const classAttr = attrs.find(attr => attr[1].toLowerCase() === 'class');
    const isSlide = (classAttr?.slice(2).find(value => value !== undefined) || '').split(/\s+/).includes('slide');
    if (!depth) {
      if (seen || name !== 'section' || closing || !isSlide) break;
      seen = true;
      depth = 1;
    } else if (isSlide) {
      throw new Error('每次 upsert_slide 只能传一页，不可嵌套 .slide。');
    } else if (name === 'section') {
      depth += closing ? -1 : 1;
    } else if (!closing && ['script', 'style', 'textarea', 'title'].includes(name)) {
      const endTag = new RegExp('</' + name + '\\s*>', 'ig');
      endTag.lastIndex = cursor;
      if (!endTag.exec(html)) break;
      tags.lastIndex = cursor = endTag.lastIndex;
    }
    if (!depth && !html.slice(cursor).trim()) return html;
  }
  throw new Error('页面不完整。请传入恰好一个完整且闭合的 <section class="slide">…</section>。');
}

function validKey(page) {
  let num = page;
  if (typeof page === 'string') {
    const trimmed = page.trim();
    if (/^[1-9]\d*(?:\.0+)?$/.test(trimmed)) num = Number(trimmed);
  }
  if (!Number.isSafeInteger(num) || num < 1) throw new Error('page 必须是从 1 开始的整数。');
  return num;
}

function escapeHtml(value) {
  return value.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

function resolveDraft(draftDir, cwd = process.cwd(), allowAutoTemp = false) {
  if (typeof draftDir !== 'string' || !draftDir.trim()) {
    if (allowAutoTemp) {
      return path.join(os.tmpdir(), 'slide-studio-drafts', `draft-${randomUUID().slice(0, 8)}`);
    }
    throw new Error('缺少 draftDir。');
  }
  return expandUserPath(draftDir, cwd);
}

async function readMetadata(storage) {
  let raw;
  try {
    raw = await fs.readFile(path.join(storage, metadataName), 'utf8');
  } catch (err) {
    if (err.code === 'ENOENT') throw new Error('找不到草稿，请先调用 init。');
    throw err;
  }
  const meta = JSON.parse(raw);
  if (meta.version !== 2 || typeof meta.title !== 'string') throw new Error('不支持的草稿格式。');
  validateWorld(meta.world);
  return meta;
}

async function initialize(root, storage, title, world) {
  const desiredWorld = validateWorld(world ?? 'editorial-print');
  const desiredTitle = title ?? '演示文稿';
  if (typeof desiredTitle !== 'string' || !desiredTitle.trim()) throw new Error('title 应为非空标题。');
  await fs.mkdir(root, { recursive: true });
  // Publish a complete directory in one rename. A concurrent/retried init keeps the winner's metadata.
  const staging = await fs.mkdtemp(path.join(root, '.slide-init-'));
  try {
    await fs.writeFile(path.join(staging, metadataName), JSON.stringify({ version: 2, title: desiredTitle, world: desiredWorld }));
    try {
      await fs.rename(staging, storage);
    } catch (err) {
      if (!['EEXIST', 'ENOTEMPTY', 'EPERM', 'EACCES'].includes(err.code)) throw err;
      if (!(await fs.stat(storage).catch(() => null))?.isDirectory()) throw err;
    }
  } finally {
    // The staging directory only contains our own metadata file.
    await fs.rm(path.join(staging, metadataName), { force: true });
    await fs.rmdir(staging).catch(err => { if (err.code !== 'ENOENT') throw err; });
  }
  const meta = await readMetadata(storage);
  if ((world !== undefined && meta.world !== world) || (title !== undefined && meta.title !== title)) {
    throw new Error('已有草稿的 title 或 world 不同。沿用其原参数，或另选 draftDir。');
  }
  return meta;
}

async function listKeys(storage) {
  const files = await fs.readdir(storage, { withFileTypes: true });
  return files.filter(file => file.isFile() && /^([1-9]\d*)\.html$/.test(file.name))
    .map(file => Number.parseInt(file.name, 10)).sort((a, b) => a - b);
}

export async function cleanDraftDir(draftDir, { cwd = process.cwd(), preservePaths = [] } = {}) {
  const root = resolveDraft(draftDir, cwd, false);
  const storage = path.join(root, storageName);
  // 校验目录中确实包含本工具生成的合法草稿元数据，防止误删用户目录
  await readMetadata(storage);
  const protectedFiles = [...preservePaths];
  // clean is also callable directly, so detect completed PPTX files without caller hints.
  async function findPptx(dir) {
    for (const entry of await fs.readdir(dir, { withFileTypes: true })) {
      const candidate = path.join(dir, entry.name);
      if (entry.isDirectory()) await findPptx(candidate);
      else if (/\.pptx$/i.test(entry.name)) protectedFiles.push(candidate);
    }
  }
  await findPptx(root);
  for (const output of protectedFiles) {
    const rel = path.relative(root, expandUserPath(output, cwd));
    if (!rel || (!rel.startsWith('..' + path.sep) && rel !== '..' && !path.isAbsolute(rel))) {
      throw new Error('草稿目录内包含输出成品，拒绝清理以保护 PPTX；请先将成品移至目标目录。');
    }
  }
  await fs.rm(root, { recursive: true, force: true });
  return { ok: true, cleaned: true, draftDir: root };
}

export async function manageDraft({ action, draftDir, page, html, title, world, cwd = process.cwd() } = {}) {
  if (action === 'clean') {
    return cleanDraftDir(draftDir, { cwd });
  }
  const root = resolveDraft(draftDir, cwd, action === 'init');
  const storage = path.join(root, storageName);
  const meta = action === 'init' ? await initialize(root, storage, title, world) : await readMetadata(storage);
  if (action === 'upsert_slide') {
    const target = path.join(storage, validKey(page) + '.html');
    const source = singleSlide(html);
    const tmp = path.join(storage, '.' + randomUUID() + '.tmp');
    try {
      await fs.writeFile(tmp, source, { flag: 'wx' });
      await fs.rename(tmp, target);
    } finally {
      await fs.rm(tmp, { force: true });
    }
  } else if (action === 'remove_slide') {
    await fs.rm(path.join(storage, validKey(page) + '.html'), { force: true });
  } else if (action !== 'list' && action !== 'init') {
    throw new Error('action 应为 init、upsert_slide、remove_slide、list 或 clean。');
  }
  const pages = await listKeys(storage);
  return { ok: true, draftDir: root, title: meta.title, world: meta.world, pages, slideCount: pages.length };
}

export async function withDraftHtml(draftDir, callback, { cwd = process.cwd() } = {}) {
  const root = resolveDraft(draftDir, cwd);
  const storage = path.join(root, storageName);
  const meta = await readMetadata(storage);
  // Retry if a page is removed during the snapshot. Atomic page renames prevent partial reads.
  for (let attempt = 0; attempt < 3; attempt++) {
    const pages = await listKeys(storage);
    if (!pages.length) throw new Error('草稿目前为空。先用 upsert_slide 写入一页。');
    let fragments;
    try {
      fragments = await Promise.all(pages.map(page => fs.readFile(path.join(storage, page + '.html'), 'utf8')));
    } catch (err) {
      if (err.code === 'ENOENT') continue;
      throw err;
    }
    const html = '<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>' + escapeHtml(meta.title)
      + '</title><link rel="stylesheet" href="@slide-studio/assets/slide-base.css">'
      + '<script defer src="@slide-studio/assets/slide-player.js"></script></head><body data-theme="' + meta.world + '">\n'
      + fragments.join('\n') + '\n</body></html>';
    const inputFile = path.join(root, '.slide-render-' + randomUUID() + '.html');
    try {
      await fs.writeFile(inputFile, html, { flag: 'wx' });
      return await callback(inputFile, pages);
    } finally {
      await fs.rm(inputFile, { force: true });
    }
  }
  throw new Error('渲染期间草稿页持续被删除，请重试。');
}
