import fs from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { opticalLayers } from './optical-layers.mjs';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const escapeXml = value => String(value).replace(/[&<>"']/g, ch => (
  { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[ch]
));

function number(value, label, minimum = -Infinity, maximum = Infinity) {
  const n = Number(value);
  if (!Number.isFinite(n) || n < minimum || n > maximum) throw new Error(`Invalid optical ${label}: ${value}`);
  return n;
}

function rgb(value) {
  let hex = String(value).replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{3}$/.test(hex)) hex = [...hex].map(ch => ch + ch).join('');
  if (!/^[0-9A-F]{6}$/.test(hex)) throw new Error(`Invalid optical color: ${value}`);
  return hex;
}

const color = (hex, alpha) => `<a:srgbClr val="${rgb(hex)}"><a:alpha val="${Math.round(number(alpha, 'opacity', 0, 100) * 1000)}"/></a:srgbClr>`;
const solid = (hex, alpha) => `<a:solidFill>${color(hex, alpha)}</a:solidFill>`;
const pt = v => Math.round(number(v, 'point length', 0) * 12700);
const angle = v => Math.round(number(v, 'rotation') * 60000);

function transform(layer, group = false) {
  const x = Math.round(number(layer.x, 'x') * 9525);
  const y = Math.round(number(layer.y, 'y') * 9525);
  const w = Math.round(number(layer.w, 'width', Number.EPSILON) * 9525);
  const h = Math.round(number(layer.h, 'height', Number.EPSILON) * 9525);
  const pos = `x="${x}" y="${y}"`;
  const size = `cx="${w}" cy="${h}"`;
  return `<a:xfrm rot="${angle(layer.rot ?? 0)}"><a:off ${pos}/><a:ext ${size}/>${group ? `<a:chOff ${pos}/><a:chExt ${size}/>` : ''}</a:xfrm>`;
}

function geometry(layer) {
  const preset = layer.prst || 'rect';
  const adjustments = { ...layer.avMap };
  if (preset === 'roundRect' && layer.roundAdj != null && adjustments.adj == null) adjustments.adj = layer.roundAdj;
  const guides = Object.entries(adjustments).map(([k, v]) =>
    `<a:gd name="${escapeXml(k)}" fmla="val ${Math.round(number(v, 'shape adjustment'))}"/>`
  ).join('');
  return `<a:prstGeom prst="${escapeXml(preset)}"><a:avLst>${guides}</a:avLst></a:prstGeom>`;
}

function effects(layer) {
  if (!(layer.shadow ?? Boolean(layer.shadowOpts))) return '';
  const opt = layer.shadowOpts || {};
  const blur = pt(opt.blur_pt ?? opt.blurPt ?? 4);
  const dist = pt(opt.dist_pt ?? opt.distPt ?? 3);
  const dir = ((angle(opt.angle_deg ?? opt.angleDeg ?? 0) % 21600000) + 21600000) % 21600000;
  const clr = color(opt.color || '000000', 100 - (opt.transparency_pct ?? opt.transparencyPct ?? 60));
  return `<a:effectLst><a:outerShdw blurRad="${blur}" dist="${dist}" dir="${dir}" algn="ctr" rotWithShape="0">${clr}</a:outerShdw></a:effectLst>`;
}

function gradient(layer) {
  const dir = { left: 0, top: 5400000, right: 10800000, bottom: 16200000 }[layer.side || 'left'];
  if (dir === undefined) throw new Error(`Invalid optical gradient side: ${layer.side}`);
  const stops = [[0, layer.opacityMax ?? 90], [48000, layer.opacityMid ?? 55], [100000, layer.opacityMin ?? 0]];
  const gs = stops.map(([pos, a]) => `<a:gs pos="${pos}">${color(layer.color || '0B182E', a)}</a:gs>`).join('');
  return `<a:gradFill rotWithShape="1"><a:gsLst>${gs}</a:gsLst><a:lin ang="${dir}" scaled="1"/></a:gradFill>`;
}

// DrawingML srcRect uses thousandths of one percent, independently on each side.
export function coverCrop(iw, ih, w, h, panBiasX = 0.5) {
  const sourceAspect = iw / ih;
  const boxAspect = w / h;
  if (sourceAspect > boxAspect) {
    const cut = Math.round((1 - boxAspect / sourceAspect) * 100000);
    const left = Math.round(cut * Math.max(0, Math.min(1, number(panBiasX, 'pan bias'))));
    return [left, 0, cut - left, 0];
  }
  const cut = Math.round((1 - sourceAspect / boxAspect) * 100000);
  const top = Math.round(cut / 2);
  return [0, top, 0, cut - top];
}

function picture(layer, asset) {
  const [l, t, r, b] = coverCrop(asset.width, asset.height, layer.w, layer.h, layer.panBiasX);
  return `<a:blipFill rotWithShape="1"><a:blip r:embed="${asset.target}"/><a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`;
}

function labelBody(layer) {
  const sz = Math.round(number(layer.sizePt ?? 18, 'font size', 1, 4000) * 100);
  const textColor = solid(layer.color || 'FFFFFF', layer.alpha ?? 95);
  const paragraphs = String(layer.text ?? '').split(/\r?\n/).map(line =>
    `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-CN" sz="${sz}" b="1">${textColor}<a:latin typeface="Microsoft YaHei UI"/><a:ea typeface="Microsoft YaHei UI"/></a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`
  ).join('');
  return `<p:txBody><a:bodyPr wrap="none" lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>${paragraphs}</p:txBody>`;
}

async function renderLayer(layer, getAsset, names) {
  if (layer.name.startsWith('!!')) {
    if (names.has(layer.name)) throw new Error(`Duplicate optical Morph name: ${layer.name}`);
    names.add(layer.name);
  }
  // A slide-local unique shape ID is allocated when this fragment joins the foreground.
  const cnv = `<p:cNvPr id="0" name="${escapeXml(layer.name)}"/>`;
  if (layer.kind === 'group') {
    const groupChildren = [];
    for (const child of layer.children) groupChildren.push(await renderLayer(child, getAsset, names));
    return `<p:grpSp><p:nvGrpSpPr>${cnv}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${transform(layer, true)}</p:grpSpPr>${groupChildren.join('')}</p:grpSp>`;
  }
  let fill;
  switch (layer.kind) {
    case 'image': fill = picture(layer, await getAsset(layer.imagePath || layer.src)); break;
    case 'gradient': fill = gradient(layer); break;
    case 'label': fill = '<a:noFill/>'; break;
    default: fill = layer.fill === 'none' ? '<a:noFill/>' : solid(layer.fill || '0F1F4B', layer.alpha ?? 100);
  }
  const line = layer.stroke && layer.stroke !== 'none'
    ? `<a:ln w="${pt(layer.strokePt ?? 1)}">${solid(layer.stroke, layer.strokeAlpha ?? 55)}</a:ln>`
    : '<a:ln><a:noFill/></a:ln>';
  return `<p:sp><p:nvSpPr>${cnv}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${transform(layer)}${geometry(layer)}${fill}${line}${effects(layer)}</p:spPr>${layer.kind === 'label' ? labelBody(layer) : ''}</p:sp>`;
}

function detectImage(data) {
  if (data.subarray(0, 8).equals(Buffer.from([137,80,78,71,13,10,26,10]))) return ['png', 'image/png'];
  if (data[0] === 255 && data[1] === 216) return ['jpg', 'image/jpeg'];
  if (/^GIF8[79]a$/.test(data.toString('ascii', 0, 6))) return ['gif', 'image/gif'];
  if (data.toString('ascii', 0, 4) === 'RIFF' && data.toString('ascii', 8, 12) === 'WEBP') return ['webp', 'image/webp'];
  throw new Error('Optical images must be PNG, JPEG, GIF or WebP');
}

export async function prepareOptical(zip, configs, page) {
  const sources = new Map();
  const byHash = new Map();
  const types = {};
  async function getAsset(source) {
    if (typeof source !== 'string' || !source.trim()) throw new Error('Optical image is missing its src');
    if (sources.has(source)) return sources.get(source);
    const inline = /^data:image\/[\w.+-]+;base64,([A-Za-z0-9+/=\s]+)$/i.exec(source);
    const bytes = inline ? Buffer.from(inline[1], 'base64') : await fs.readFile(source);
    const hash = createHash('sha256').update(bytes).digest('hex');
    if (!byHash.has(hash)) {
      let [ext, mime] = detectImage(bytes);
      // The same Chromium instance used for layout decodes the actual bytes, including EXIF
      // orientation. WebP becomes lossless PNG so older PowerPoint versions can draw it.
      const meta = await page.evaluate(async ({ base64, mime }) => {
        const input = Uint8Array.from(atob(base64), ch => ch.charCodeAt(0));
        const bitmap = await createImageBitmap(new Blob([input], { type: mime }));
        try {
          const { width, height } = bitmap;
          let png;
          if (mime === 'image/webp') {
            const canvas = document.createElement('canvas');
            canvas.width = width;
            canvas.height = height;
            canvas.getContext('2d').drawImage(bitmap, 0, 0);
            png = canvas.toDataURL('image/png').split(',')[1];
          }
          return { width, height, png };
        } finally { bitmap.close(); }
      }, { base64: bytes.toString('base64'), mime });
      let payload = bytes;
      if (meta.png) {
        ext = 'png';
        mime = 'image/png';
        payload = Buffer.from(meta.png, 'base64');
      }
      const filename = `optical_${hash}.${ext}`;
      zip.file(`ppt/media/${filename}`, payload);
      types[ext] = mime;
      byHash.set(hash, { width: meta.width, height: meta.height, target: '../media/' + filename });
    }
    const asset = byHash.get(hash);
    sources.set(source, asset);
    return asset;
  }
  const fragments = {};
  for (const [index, cfg] of configs.entries()) {
    if (!cfg?.optical) continue;
    try {
      const names = new Set();
      const nodes = [];
      for (const layer of opticalLayers(cfg.optical)) nodes.push(await renderLayer(layer, getAsset, names));
      fragments[index] = `<p:spTree xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${R}">${nodes.join('')}</p:spTree>`;
    } catch (error) {
      throw new Error(`Slide ${index + 1} (${cfg.optical.mode}): ${error.message}`, { cause: error });
    }
  }
  return { fragments, types };
}
