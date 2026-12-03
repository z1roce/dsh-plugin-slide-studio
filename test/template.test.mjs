import assert from 'node:assert/strict';
import { test } from 'node:test';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { JSZip, PptxGenJS } from '../src/browser-runtime.mjs';
import { processTemplate } from '../src/template.mjs';

test('inspect and fill slide placeholders while retaining all other package parts', async (t) => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'studio-template-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  const source = path.join(dir, 'master.pptx');
  const output = path.join(dir, 'filled.pptx');
  const pptx = new PptxGenJS();
  pptx.defineSlideMaster({ title: 'School', objects: [{ placeholder: {
    text: 'Title', options: { name: 'heading', type: 'title', x: 1, y: 1, w: 7, h: 1 }
  } }] });
  const slide = pptx.addSlide('School');
  slide.addText('Template', { placeholder: 'heading' });
  pptx.addSlide();
  await pptx.writeFile({ fileName: source });
  const inventory = await processTemplate(source);
  const slot = inventory.slides[0].placeholders.find(p => p.text === 'Template');
  assert.ok(slot);
  await processTemplate(source, { output, fills: [{ page: 1, id: slot.id, text: '校级 & 作品\n二〇二六' }] });
  const a = await JSZip.loadAsync(await fs.readFile(source));
  const b = await JSZip.loadAsync(await fs.readFile(output));
  for (const name of Object.keys(a.files).filter(n => !a.files[n].dir && n !== inventory.slides[0].part)) {
    assert.deepEqual(await a.file(name).async('nodebuffer'), await b.file(name).async('nodebuffer'), name);
  }
  assert.equal((await processTemplate(output)).slides[0].placeholders.find(p => p.id === slot.id).text, '校级 & 作品\n二〇二六');
  await assert.rejects(processTemplate(source, { output: source, fills: [] }));
});
