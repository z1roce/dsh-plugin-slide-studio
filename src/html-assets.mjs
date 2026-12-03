import fs from 'node:fs/promises';
import path from 'node:path';
import { parseLooseJson } from './json.mjs';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ASSETS = [
  ['link[rel~="stylesheet"][href]', 'href', 'sheet'],
  ['style', null, 'css'],
  ['[style]', 'style', 'css'],
  ['img[src], source[src]', 'src', 'file'],
  ['img[srcset], source[srcset]', 'srcset', 'srcset'],
  ['script[src]', 'src', 'script'],
  ['[data-optical-bg]', 'data-optical-bg', 'file'],
  ['[data-optical-lens]', 'data-optical-lens', 'file'],
  ['script[data-optical-layers]', null, 'layers'],
];
const MIME_TYPES = {
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
  '.webp': 'image/webp', '.gif': 'image/gif', '.avif': 'image/avif',
  '.svg': 'image/svg+xml', '.ico': 'image/x-icon',
  '.woff': 'font/woff', '.woff2': 'font/woff2', '.ttf': 'font/ttf', '.otf': 'font/otf',
  '.js': 'text/javascript', '.mjs': 'text/javascript',
};
const CSS_URL = /url\(\s*(?:"([^"]*)"|'([^']*)'|([^\s)]+))\s*\)/gi;
const CSS_IMPORT = /@import\s+(?:url\(\s*(?:"([^"]*)"|'([^']*)'|([^\s)]+))\s*\)|"([^"]*)"|'([^']*)')/gi;

async function replaceAllAsync(text, regex, replace) {
  const matches = [...text.matchAll(regex)];
  const replacements = await Promise.all(matches.map(replace));
  let at = 0;
  let result = '';
  for (let i = 0; i < matches.length; i += 1) {
    const { index, 0: original } = matches[i];
    result += text.slice(at, index) + replacements[i];
    at = index + original.length;
  }
  return result + text.slice(at);
}

const toDataUri = (bytes, mime) => 'data:' + mime + ';base64,' + Buffer.from(bytes).toString('base64');

export async function bundleStandaloneHtml(page, raw, filename, assets) {
  const htmlUrl = pathToFileURL(filename);
  const source = await page.evaluate(({ raw, fields }) => {
    const doc = new DOMParser().parseFromString(raw, 'text/html');
    return {
      baseHref: doc.querySelector('base[href]')?.getAttribute('href'),
      baseStyleIndex: Array.from(doc.querySelectorAll('style')).findIndex((el) =>
        el.hasAttribute('data-slide-studio-base') || /^\s*\/\* Slide Studio Base Design System\b/.test(el.textContent)),
      markedPlayerIndex: Array.from(doc.querySelectorAll('script[src]')).findIndex((el) =>
        el.hasAttribute('data-slide-studio-player')),
      values: fields.map(([selector, attr]) => Array.from(doc.querySelectorAll(selector), (el) =>
        attr ? el.getAttribute(attr).trim() : el.textContent)),
    };
  }, { raw, fields: ASSETS });
  const base = source.baseHref ? new URL(source.baseHref, htmlUrl) : htmlUrl;
  const dependencies = new Map();
  const localUrl = (reference, owner) => {
    const url = new URL(reference, owner);
    if (url.protocol !== 'file:') {
      throw new Error('独立网页版需要本地资源，无法封装 ' + reference);
    }
    return url;
  };
  const read = (url) => {
    const file = fileURLToPath(url);
    if (!dependencies.has(file)) {
      dependencies.set(file, fs.readFile(file).catch((error) => {
        throw new Error('无法读取网页资源 ' + file + '（' + (error.code ?? error.message) + '）');
      }));
    }
    return dependencies.get(file);
  };
  const embedFile = async (reference, owner) => {
    if (!reference || /^(?:data:|#)/i.test(reference)) return reference;
    if (/^https?:/i.test(reference)) return reference;
    const url = localUrl(reference, owner);
    const mime = MIME_TYPES[path.extname(url.pathname).toLowerCase()] ?? 'application/octet-stream';
    return toDataUri(await read(url), mime) + url.hash;
  };

  const embedCss = async (css, owner, imports = []) => {
    const withImports = await replaceAllAsync(css, CSS_IMPORT, async ([original, ...groups]) => {
      const reference = groups.slice(0, 5).find((value) => value !== undefined);
      if (!reference || /^data:/i.test(reference)) return original;
      const url = localUrl(reference, owner);
      if (imports.includes(url.href)) throw new Error('样式循环引用：' + url.href);
      const embedded = await embedCss((await read(url)).toString('utf8'), url, [...imports, url.href]);
      return '@import url("' + toDataUri(embedded, 'text/css') + '")';
    });
    return replaceAllAsync(withImports, CSS_URL, async ([original, quoted, single, bare]) => {
      const reference = quoted ?? single ?? bare;
      if (!reference || /^(?:data:|#)/i.test(reference)) return original;
      return 'url("' + await embedFile(reference, owner) + '")';
    });
  };

  const sheets = source.values[0];
  const scripts = source.values[5];
  const isBaseCss = (url) => /(?:^|\/)slide-base\.css(?:[?#]|$)/i.test(url);
  const isPlayer = (url) => {
    if (/(?:^|\/)slide-player\.js(?:[?#]|$)/i.test(url)) return true;
    const embedded = /^data:text\/javascript;base64,([a-z0-9+/=]{48,192})/i.exec(url);
    return embedded && Buffer.from(embedded[1], 'base64').toString('utf8')
      .includes('Slide Studio Next-Gen Interactive Web Showcase Engine');
  };
  const playerIndex = source.markedPlayerIndex >= 0 ? source.markedPlayerIndex : scripts.findIndex(isPlayer);
  const values = await Promise.all(source.values.map((elements, index) => Promise.all(elements.map(async (value) => {
    switch (ASSETS[index][2]) {
      case 'sheet': {
        if (isBaseCss(value)) return embedCss(assets.css, pathToFileURL(assets.cssPath));
        if (/^(data:|https?:)/i.test(value)) return null;
        const url = localUrl(value, base);
        return embedCss((await read(url)).toString('utf8'), url, [url.href]);
      }
      case 'css':
        return embedCss(value, base);
      case 'srcset':
        return replaceAllAsync(value, /(?<=^|,)\s*(data:\S+|[^\s,]+)([^,]*)/gi,
          async ([, reference, descriptor]) => ' ' + await embedFile(reference, base) + descriptor);
      case 'layers': {
        const layers = parseLooseJson(value);
        if (Array.isArray(layers)) await Promise.all(layers.map(async (layer) => {
          if (layer?.src) layer.src = await embedFile(layer.src, base);
        }));
        return JSON.stringify(layers).replace(/</g, '\\u003c');
      }
      case 'script':
        if (isPlayer(value) || scripts[playerIndex] === value) return toDataUri(assets.player, 'text/javascript');
        return embedFile(value, base);
      default:
        return embedFile(value, base);
    }
  }))));

  return page.evaluate(({ raw, fields, values, baseIndex, baseStyleIndex, playerIndex, defaultCss, defaultPlayer }) => {
    const doc = new DOMParser().parseFromString(raw, 'text/html');
    const matches = fields.map(([selector]) => Array.from(doc.querySelectorAll(selector)));
    const setCss = (node, css) => { node.textContent = css.replace(/<\/style/gi, '<\\/style'); };
    for (let i = 0; i < fields.length; i += 1) {
      const [, attr, kind] = fields[i];
      matches[i].forEach((el, index) => {
        const value = values[i][index];
        if (value === null) return;
        if (kind === 'sheet') {
          const style = doc.createElement('style');
          if (index === baseIndex) style.setAttribute('data-slide-studio-base', '');
          for (const name of ['id', 'media', 'title']) {
            if (el.hasAttribute(name)) style.setAttribute(name, el.getAttribute(name));
          }
          setCss(style, value);
          el.replaceWith(style);
        } else if (kind === 'layers') {
          el.textContent = value;
        } else if (attr) {
          el.setAttribute(attr, value);
          if (kind === 'script') {
            el.removeAttribute('integrity');
            if (index === playerIndex) el.setAttribute('data-slide-studio-player', '');
          }
        } else {
          setCss(el, value);
          if (kind === 'css' && index === baseStyleIndex) el.setAttribute('data-slide-studio-base', '');
        }
      });
    }
    if (defaultCss) {
      const style = doc.createElement('style');
      style.setAttribute('data-slide-studio-base', '');
      setCss(style, defaultCss);
      doc.head.prepend(style);
    }
    if (defaultPlayer) {
      const player = doc.createElement('script');
      player.setAttribute('data-slide-studio-player', '');
      player.src = defaultPlayer;
      player.defer = true;
      doc.head.append(player);
    }
    doc.documentElement.setAttribute('data-slide-studio-standalone', '');
    return '<!doctype html>\n' + doc.documentElement.outerHTML;
  }, {
    raw, fields: ASSETS, values,
    baseIndex: sheets.findIndex(isBaseCss), baseStyleIndex: source.baseStyleIndex, playerIndex,
    defaultCss: sheets.some(isBaseCss) || source.baseStyleIndex >= 0 ? '' : await embedCss(assets.css, pathToFileURL(assets.cssPath)),
    defaultPlayer: playerIndex >= 0 ? '' : toDataUri(assets.player, 'text/javascript'),
  });
}
