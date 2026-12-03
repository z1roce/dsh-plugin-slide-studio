import fs from 'node:fs/promises';
import path from 'node:path';
import { randomUUID } from 'node:crypto';
import { JSZip, expandUserPath, playwrightCore, resolveBrowserExecutable } from './browser-runtime.mjs';

// Runs in a blank Chromium document, with XML parsed as inert package data.
function inspectOrFill({ parts, fills }) {
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const parse = (part) => {
    if (!parts[part]) throw new Error('Missing template part: ' + part);
    const doc = new DOMParser().parseFromString(parts[part], 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('Invalid XML: ' + part);
    return doc;
  };
  const all = (el, ns, tag) => Array.from(el.getElementsByTagNameNS(ns, tag));
  const rels = parse('ppt/_rels/presentation.xml.rels');
  const paths = new Map(Array.from(rels.documentElement.children)
    .filter(r => r.getAttribute('Type')?.endsWith('/slide') && r.getAttribute('TargetMode') !== 'External')
    .map(r => [r.getAttribute('Id'), decodeURI(new URL(r.getAttribute('Target'), 'https://package/ppt/presentation.xml').pathname.slice(1))]));
  const order = all(parse('ppt/presentation.xml'), P, 'sldId');
  const changes = {};
  const slides = order.map((item, index) => {
    const page = index + 1;
    const part = paths.get(item.getAttributeNS(R, 'id'));
    const doc = parse(part);
    const slots = all(doc, P, 'sp').flatMap(shape => {
      const ph = all(shape, P, 'ph')[0];
      if (!ph) return [];
      const prop = all(shape, P, 'cNvPr')[0];
      const body = all(shape, P, 'txBody')[0];
      if (!body) return [];
      const text = all(body, A, 'p').map(p => all(p, A, 't').map(t => t.textContent).join('')).join('\n');
      return [{ body, id: +prop.getAttribute('id'), name: prop.getAttribute('name'),
        type: ph.getAttribute('type') || 'obj', idx: Number(ph.getAttribute('idx') || 0), text }];
    });
    const used = new Set();
    for (const fill of fills.filter(f => f.page === page)) {
      const slot = slots.find(s => s.id === fill.id);
      if (!slot || used.has(slot.id)) throw new Error('Missing or duplicate placeholder: page ' + page + ', id ' + fill.id);
      used.add(slot.id);
      const body = slot.body;
      const paragraphs = Array.from(body.children).filter(c => c.namespaceURI === A && c.localName === 'p');
      // Preserve paragraph, run and end-of-paragraph formatting. New lines
      // inherit the last existing paragraph; retain run boundaries where possible.
      const lines = fill.text.replace(/\r\n?/g, '\n').split('\n');
      const model = paragraphs.at(-1)?.cloneNode(true);
      for (const [i, line] of lines.entries()) {
        const p = paragraphs[i] || model?.cloneNode(true) || doc.createElementNS(A, 'a:p');
        if (!p.parentNode) body.append(p);
        for (const child of Array.from(p.children)) {
          if (['br', 'fld'].includes(child.localName)) child.remove();
        }
        let texts = all(p, A, 't');
        if (!texts.length) {
          const run = doc.createElementNS(A, 'a:r');
          const t = doc.createElementNS(A, 'a:t');
          run.append(t);
          p.insertBefore(run, all(p, A, 'endParaRPr')[0] || null);
          texts = [t];
        }
        const chars = Array.from(line);
        for (const [j, t] of texts.entries()) {
          t.textContent = chars.splice(0, j === texts.length - 1 ? chars.length : Array.from(t.textContent).length).join('');
        }
      }
      paragraphs.slice(lines.length).forEach(p => p.remove());
      slot.text = lines.join('\n');
    }
    if (used.size) changes[part] = new XMLSerializer().serializeToString(doc);
    return { page, part, placeholders: slots.map(({ body, ...s }) => s) };
  });
  if (fills.some(f => f.page > slides.length)) throw new Error('Template page out of range');
  return { slides, changes };
}

export async function processTemplate(input, { output, fills = [] } = {}) {
  const source = expandUserPath(input);
  const target = expandUserPath(output);
  if (target && path.relative(source, target) === '') throw new Error('请为填好的演示稿指定独立输出文件。');
  if (!Array.isArray(fills) || fills.some(f => !f || !Number.isInteger(f.page) || f.page < 1 ||
    !Number.isInteger(f.id) || f.id < 1 || typeof f.text !== 'string')) throw new Error('每项替换必须包含 page、id 和 text。');
  if (fills.length && !target) throw new Error('缺少输出 .pptx 路径。');
  const zip = await JSZip.loadAsync(await fs.readFile(source));
  const files = zip.file(/^ppt\/(?:presentation\.xml|_rels\/presentation\.xml\.rels|slides\/[^/]+\.xml)$/);
  const parts = Object.fromEntries(await Promise.all(files.map(async f => [f.name, await f.async('string')])));
  const browser = await playwrightCore.chromium.launch({ executablePath: resolveBrowserExecutable() });
  let result;
  try {
    const page = await browser.newPage();
    result = await page.evaluate(inspectOrFill, { parts, fills });
  } finally { await browser.close(); }
  if (target) {
    for (const [part, xml] of Object.entries(result.changes)) zip.file(part, xml);
    await fs.mkdir(path.dirname(target), { recursive: true });
    const tmp = path.join(path.dirname(target), '.' + randomUUID() + '.pptx');
    try {
      await fs.writeFile(tmp, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }), { flag: 'wx' });
      await fs.rename(tmp, target);
    } finally { await fs.rm(tmp, { force: true }); }
  }
  return { slides: result.slides, changedParts: Object.keys(result.changes), output: target };
}
