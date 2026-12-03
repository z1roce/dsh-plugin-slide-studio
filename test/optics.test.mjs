import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { PptxGenJS, JSZip, playwrightCore, resolveBrowserExecutable } from '../src/browser-runtime.mjs';
import { runPureNodeOoxmlPostprocess } from '../src/ooxml-postprocess.mjs';
import { coverCrop } from '../src/optical-ooxml.mjs';

test('cover crop retains aspect ratio on both axes and clamps horizontal focus', () => {
  assert.deepEqual(coverCrop(400, 200, 100, 100, 0.25), [12500, 0, 37500, 0]);
  assert.deepEqual(coverCrop(200, 400, 100, 100), [0, 25000, 0, 25000]);
  assert.deepEqual(coverCrop(200, 100, 100, 50), [0, 0, 0, 0]);
  assert.deepEqual(coverCrop(400, 200, 100, 100, 2), [50000, 0, 0, 0]);
});

test('PowerPoint package contains editable native optical layers, valid image parts and preserved animation targets', async t => {
  const tmp = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-studio-optical-'));
  t.after(() => fs.rm(tmp, { recursive: true, force: true }));
  const browser = await playwrightCore.chromium.launch({ executablePath: resolveBrowserExecutable(), headless: true });
  t.after(() => browser.close());
  const page = await browser.newPage();
  const files = await page.evaluate(() => {
    const canvas = document.createElement('canvas');
    canvas.width = 400;
    canvas.height = 200;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#123C42';
    ctx.fillRect(0, 0, 400, 200);
    const png = canvas.toDataURL();
    const webp = canvas.toDataURL('image/webp');
    canvas.width = 200;
    canvas.height = 400;
    return { png, webp, jpeg: canvas.toDataURL('image/jpeg') };
  });
  const bgPath = path.join(tmp, 'scene.png');
  await fs.writeFile(bgPath, Buffer.from(files.png.split(',')[1], 'base64'));
  const dial = { mode: 'orbital-dial', bgPath, labels: ['研发 & 市场', '测试', '运行', '复盘'] };
  const prism = { mode: 'parallax-prism', bgPath };
  const pan = { mode: 'cinematic-pan', bgPath: files.webp };
  const custom = rot => ({ mode: 'custom', durationMs: 1380, layers: [
    { kind: 'shape', morph: 'curtain', x: -150, y: -20, w: 600, h: 900, prst: 'parallelogram', avMap: { adj: 31000 }, fill: '#ABC', alpha: 92 },
    { kind: 'image', morph: '!!fan', src: files.webp, prst: 'roundRect', roundAdj: 7800, rot, x: 50, y: 120, w: 200, h: 200, panBiasX: 0.25, stroke: '#FFFFFF',
      shadowOpts: { blur_pt: 4, dist_pt: 3, angle_deg: -45, transparency_pct: 60 } },
    { kind: 'gradient', morph: 'veil', side: 'bottom', color: '#123456', opacityMax: 79, opacityMid: 40, opacityMin: 5 },
    { kind: 'label', morph: 'tag', text: 'A < B & C', sizePt: 20, rot: -5 },
  ] });
  const configs = [
    { optical: { ...dial, index: 0 } }, { optical: { ...dial, index: 1 } },
    { optical: { mode: 'aperture-iris', bgPath, lensPath: files.jpeg, irisX: 80, irisY: 90, irisSize: 320, irisRot: 18 } },
    { optical: { ...prism, prismFocus: 0 } }, { optical: { ...prism, prismFocus: 2, prismSide: 'right' } },
    { optical: { ...pan, panX: 0 } }, { optical: { ...pan, panX: -320 } },
    { optical: custom(-14), morphRenames: { heading: '!!title' }, animations: [{ objectName: 'heading', effect: 'float-up' }] },
    { optical: custom(0) },
  ];
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  for (const _ of configs) pptx.addSlide().addText('可编辑前景', { objectName: 'heading', x: 1, y: 1, w: 5, h: 1 });
  const out = path.join(tmp, 'optics.pptx');
  await pptx.writeFile({ fileName: out });
  const original = await JSZip.loadAsync(await fs.readFile(out));
  const firstPart = 'ppt/slides/slide1.xml';
  const input = await original.file(firstPart).async('string');
  const before = await page.evaluate(xml => {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    return doc.querySelector('[name="heading"]').getAttribute('id');
  }, input);
  original.file(firstPart, input.replace('</p:sld>', `<p:timing><p:bldLst><p:bldP spid="${before}" grpId="0"/></p:bldLst></p:timing></p:sld>`));
  await fs.writeFile(out, await original.generateAsync({ type: 'nodebuffer' }));
  await runPureNodeOoxmlPostprocess(out, { slides: configs }, page);
  const zip = await JSZip.loadAsync(await fs.readFile(out));
  const media = Object.keys(zip.files).filter(p => p.startsWith('ppt/media/optical_'));
  assert.equal(media.length, 3); // Two distinct PNG payloads (one transcoded WebP), one original JPEG.
  for (const file of media) {
    const bytes = await zip.file(file).async('nodebuffer');
    if (file.endsWith('.png')) assert.equal(bytes.toString('ascii', 1, 4), 'PNG');
    else assert.equal(bytes.readUInt16BE(0), 0xffd8);
  }
  const types = await zip.file('[Content_Types].xml').async('string');
  assert.match(types, /Extension="png" ContentType="image\/png"/);
  assert.match(types, /Extension="jpg" ContentType="image\/jpeg"/);
  const states = [];
  for (let i = 1; i <= configs.length; i++) {
    const xml = await zip.file(`ppt/slides/slide${i}.xml`).async('string');
    const rels = await zip.file(`ppt/slides/_rels/slide${i}.xml.rels`).async('string');
    const info = await page.evaluate(({ xml, rels }) => {
      const parse = input => new DOMParser().parseFromString(input, 'application/xml');
      const doc = parse(xml);
      const relDoc = parse(rels);
      if (doc.querySelector('parsererror') || relDoc.querySelector('parsererror')) throw new Error('Malformed OOXML');
      const all = (root, tag) => Array.from(root.getElementsByTagNameNS('*', tag));
      const first = (root, tag) => all(root, tag)[0];
      const props = all(doc, 'cNvPr');
      const shapes = {};
      const embedIds = [];
      for (const cnv of props) {
        const shape = cnv.parentNode.parentNode;
        const xfrm = first(shape, 'xfrm');
        const pick = (el, attrs) => el ? attrs.map(attr => Number(el.getAttribute(attr))) : null;
        const guide = first(shape, 'gd');
        const shade = first(shape, 'outerShdw');
        shapes[cnv.getAttribute('name')] = {
          id: cnv.getAttribute('id'), rot: Number(xfrm?.getAttribute('rot')), off: pick(xfrm && first(xfrm, 'off'), ['x', 'y']),
          size: pick(xfrm && first(xfrm, 'ext'), ['cx', 'cy']), geom: first(shape, 'prstGeom')?.getAttribute('prst'),
          crop: pick(first(shape, 'srcRect'), ['l', 't', 'r', 'b']), guide: guide?.getAttribute('fmla'),
          shade: pick(shade, ['blurRad', 'dist', 'dir']), text: first(shape, 't')?.textContent, grad: pick(first(shape, 'lin'), ['ang']),
        };
      }
      for (const blip of all(doc, 'blip')) embedIds.push(blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'));
      const relMap = Object.fromEntries(Array.from(relDoc.documentElement.children).map(e => [e.getAttribute('Id'), e.getAttribute('Target')]));
      const tree = first(doc, 'spTree');
      return {
        shapes, ids: props.map(p => p.getAttribute('id')), targets: embedIds.map(rid => relMap[rid]),
        order: Array.from(tree.children).map(el => first(el, 'cNvPr')?.getAttribute('name')),
        morph: first(doc, 'morph')?.getAttribute('option'), duration: first(doc, 'transition')?.getAttributeNS('http://schemas.microsoft.com/office/powerpoint/2010/main', 'dur'),
        animationIds: all(doc, 'spTgt').map(e => e.getAttribute('spid')), buildIds: all(doc, 'bldP').map(e => e.getAttribute('spid')),
      };
    }, { xml, rels });
    assert.equal(info.ids.length, new Set(info.ids).size);
    assert.ok(info.ids.every(id => Number(id) > 0));
    for (const target of info.targets) assert.ok(target && zip.file(path.posix.join('ppt/slides', target)));
    assert.equal(info.morph, 'byObject');
    assert.equal(info.duration, i >= 8 ? '1380' : '1050');
    assert.equal(info.order.at(-1), i === 8 ? '!!title' : 'heading');
    states.push(info);
  }
  assert.equal(states[0].shapes.heading.id, before);
  assert.deepEqual(states[0].buildIds, [before]);
  assert.equal(states[0].shapes['optical-dial-label-1'].text, '研发 & 市场');
  assert.equal(states[1].shapes['!!optical-dial-outer'].rot, -90 * 60000);
  assert.equal(states[1].shapes['!!optical-dial-inner'].rot, 90 * 60000);
  assert.equal(states[1].shapes['optical-cross-1'].rot, 45 * 60000);
  assert.equal(states[1].shapes['optical-cross-2'].rot, 135 * 60000);
  assert.deepEqual(states[2].shapes['!!optical-iris-lens'].crop, [0, 25000, 0, 25000]);
  assert.equal(states[2].shapes['!!optical-iris-lens'].rot, -9 * 60000);
  assert.deepEqual(states[4].shapes['!!optical-prism-3'].off, [(1280 - 262 - 416) * 9525, 44 * 9525]);
  assert.equal(states[3].shapes['!!optical-prism-3'].guide, 'val 8000');
  assert.equal(states[4].shapes['!!optical-prism-3'].guide, 'val 4500');
  assert.equal(states[5].shapes['!!optical-pan-bg'].off[0], 0);
  assert.equal(states[6].shapes['!!optical-pan-bg'].off[0], -320 * 9525);
  const fan = states[7].shapes['!!fan'];
  assert.equal(fan.geom, 'roundRect');
  assert.equal(fan.guide, 'val 7800');
  assert.equal(fan.rot, -14 * 60000);
  assert.deepEqual(fan.crop, [12500, 0, 37500, 0]);
  assert.deepEqual(fan.shade, [4 * 12700, 3 * 12700, 315 * 60000]);
  assert.equal(states[8].shapes['!!fan'].rot, 0);
  assert.equal(states[7].shapes['!!curtain'].guide, 'val 31000');
  assert.deepEqual(states[7].shapes['!!veil'].grad, [270 * 60000]);
  assert.equal(states[7].shapes['!!tag'].text, 'A < B & C');
  assert.ok(states[7].animationIds.length > 0);
  assert.ok(states[7].animationIds.every(id => id === states[7].shapes['!!title'].id));
});
