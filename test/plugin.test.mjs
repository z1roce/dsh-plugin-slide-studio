import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { apply } from '../index.js';
import JSZip from 'jszip';
import { convertHtmlToPptx } from '../src/html2pptx-core.mjs';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

function createMockCtx() {
  const tools = new Map();
  const providers = [];
  const ctx = {
    tools: {
      register(spec) {
        tools.set(spec.name, spec);
      },
    },
    inject(_deps, cb) {
      cb({
        skills: {
          registerProvider(factory) {
            providers.push(factory());
          },
        },
      });
    },
  };
  apply(ctx, { enabled: true });
  return { tools, providers };
}

function assertFlatSchema(toolName, params) {
  assert.ok(params && typeof params === 'object' && !Array.isArray(params), `${toolName} parameters 应为对象`);
  const forbidden = new Set(['oneOf', 'anyOf', 'allOf', '$ref', 'properties', 'additionalProperties']);
  for (const [key, def] of Object.entries(params)) {
    assert.ok(def && typeof def === 'object', `${toolName}.${key} 应为参数定义对象`);
    assert.ok(['string', 'number', 'boolean'].includes(def.type), `${toolName}.${key} 只能是扁平基本类型，实际为 ${def.type}`);
    for (const bad of forbidden) {
      assert.equal(Object.hasOwn(def, bad), false, `${toolName}.${key} 禁止包含 ${bad}`);
    }
  }
}

test('registers all 4 flat-schema tools and concise bundled slide-studio skill', async () => {
  const { tools, providers } = createMockCtx();
  assert.deepEqual(
    [...tools.keys()].sort(),
    ['slide_studio_draft', 'slide_studio_guide', 'slide_studio_media', 'slide_studio_render']
  );
  for (const [name, spec] of tools) {
    assertFlatSchema(name, spec.parameters);
  }
  assert.equal(providers.length, 1);
  const list = await providers[0].list();
  assert.equal(list.length, 1);
  assert.equal(list[0].name, 'slide-studio');
  const skill = await providers[0].get();
  assert.equal(skill.resourceBase?.kind, 'directory');
  assert.equal(typeof skill.resourceBase?.path, 'string');
  assert.ok(skill.content.split(/\r?\n/).length <= 150, 'SKILL.md 应保持精简高信噪比');
  assert.doesNotMatch(skill.content, /00 \/ ROADSHOW|01 \/ 核心洞察|\.eyebrow/);
});

test('slide_studio_guide returns on-demand guidance for all worlds, transitions, chart and svg', async () => {
  const { tools } = createMockCtx();
  const guide = tools.get('slide_studio_guide');
  const overview = await guide.execute({});
  assert.match(overview, /editorial-print/);
  assert.match(overview, /swiss-grid/);
  assert.match(overview, /keynote-black/);
  assert.match(overview, /museum-book/);

  const customTrans = await guide.execute({ transition: 'custom' });
  assert.match(customTrans, /data-optical="custom"/);
  assert.match(customTrans, /data-optical-layers/);
  assert.match(customTrans, /parallelogram/);

  const chart = await guide.execute({ section: 'chart' });
  assert.match(chart, /data-ppt-chart/);
  assert.match(chart, /dataLabelFontSize/);

  const svg = await guide.execute({ section: 'svg' });
  assert.match(svg, /svg data-ppt-native/);
  assert.match(svg, /data-from=/);

  const layouts = await guide.execute({ section: 'layouts' });
  assert.match(layouts, /split-stage/);
  assert.match(layouts, /compare-row--hero/);
  assert.match(layouts, /tier-grid/);
});

test('resolves relative paths against DSH workingDirectory service instead of process.cwd()', async (t) => {
  const sessionDir = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-studio-dsh-cwd-'));
  t.after(() => fs.rm(sessionDir, { recursive: true, force: true }));
  const tools = new Map();
  const ctx = {
    tools: { register(spec) { tools.set(spec.name, spec); } },
    inject(deps, cb) {
      if (deps.includes('workingDirectory')) {
        cb({
          workingDirectory: {
            async ensure(agent) {
              assert.equal(agent.id, 'session-agent');
              return sessionDir;
            },
          },
        });
      }
    },
  };
  apply(ctx, { enabled: true });

  const draft = tools.get('slide_studio_draft');
  const render = tools.get('slide_studio_render');
  const exec = { agent: { id: 'session-agent' } };

  const initRes = JSON.parse(await draft.execute({ action: 'init', draftDir: 'my-draft', title: '工作目录测试', world: 'editorial-print' }, exec));
  assert.equal(initRes.draftDir, path.join(sessionDir, 'my-draft'));

  await draft.execute({
    action: 'upsert_slide',
    draftDir: 'my-draft',
    page: '1.0',
    html: '<section class="slide opening" data-role="cover" data-notes="验证会话工作目录解析。"><h1>会话目录隔离验证</h1><p class="deck-lead">相对路径应严格落盘到当前会话目录。</p></section>',
  }, exec);

  const rendered = JSON.parse(await render.execute({ draftDir: 'my-draft', outputPptxPath: 'out/deck.pptx' }, exec));
  assert.equal(rendered.ok, true, JSON.stringify(rendered.issues));
  assert.equal(rendered.pptxPath, path.join(sessionDir, 'out', 'deck.pptx'));
  assert.equal((await fs.stat(path.join(sessionDir, 'out', 'deck.pptx'))).size > 10000, true);
});

test('slide_studio_draft and slide_studio_render complete incremental authoring and clean audit', async (t) => {
  const { tools } = createMockCtx();
  const draft = tools.get('slide_studio_draft');
  const render = tools.get('slide_studio_render');

  const tmp = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-studio-plugin-'));
  t.after(() => fs.rm(tmp, { recursive: true, force: true }));
  const draftDir = path.join(tmp, 'deck-draft');
  const outPptx = path.join(tmp, 'deck.pptx');

  const initRes = JSON.parse(await draft.execute({
    action: 'init',
    draftDir,
    title: '城市通勤观测',
    world: 'editorial-print',
  }));
  assert.equal(initRes.ok, true);
  assert.equal(initRes.world, 'editorial-print');

  await draft.execute({
    action: 'upsert_slide',
    draftDir,
    page: '1',
    html: '<section class="slide opening" data-role="cover" data-notes="先交代通勤样本范围。"><h1>早高峰的八分钟去哪了</h1><p class="deck-lead">对三条主干道 120 份行程记录的对照观察。</p></section>',
  });
  await draft.execute({
    action: 'upsert_slide',
    draftDir,
    page: 3,
    html: '<section class="slide story" data-notes="这是临时页，随后会删除。"><h2>临时草稿页</h2><p>用于验证 remove_slide 行为。</p></section>',
  });
  await draft.execute({
    action: 'upsert_slide',
    draftDir,
    page: 2,
    html: '<section class="slide story" data-notes="核对核心数值。"><h2>换乘等候占总延误的六成</h2><p class="metric">61%</p><p>集中发生在早八点至八点半的站厅换乘口，单次平均额外等待 4.9 分钟，明显高于路段行车波动。</p><p>三条观测线路中，二号线西厅因安检与闸机并口导致排队外溢最为突出。</p></section>',
  });

  const listed = JSON.parse(await draft.execute({ action: 'list', draftDir }));
  assert.deepEqual(listed.pages, [1, 2, 3]);

  const afterRemove = JSON.parse(await draft.execute({ action: 'remove_slide', draftDir, page: 3 }));
  assert.deepEqual(afterRemove.pages, [1, 2]);

  const rendered = JSON.parse(await render.execute({ draftDir, outputPptxPath: outPptx }));
  assert.equal(rendered.ok, true, JSON.stringify(rendered.issues));
  assert.equal(rendered.error_count, 0, JSON.stringify(rendered.issues));
  assert.equal(rendered.warning_count, 0, JSON.stringify(rendered.issues));
  assert.deepEqual(rendered.draftPageKeys, [1, 2]);
  assert.equal(rendered.pages.length, 2);
  assert.ok(rendered.pages[0].minFontPt >= 15);
  assert.equal((await fs.stat(outPptx)).size > 10000, true);
  assert.equal((await fs.stat(rendered.contactSheetPath)).size > 1000, true);
});

test('produces only pure .pptx in output directory by default and cleans temporary draft via cleanupSource', async (t) => {
  const { tools } = createMockCtx();
  const draft = tools.get('slide_studio_draft');
  const render = tools.get('slide_studio_render');

  const outDir = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-studio-pure-out-'));
  t.after(() => fs.rm(outDir, { recursive: true, force: true }));
  const outPptx = path.join(outDir, 'pure-deck.pptx');

  // init 省略 draftDir 时自动落在系统临时目录，不在用户输出目录产生草稿文件夹
  const initRes = JSON.parse(await draft.execute({
    action: 'init',
    title: '纯净单文件交付测试',
    world: 'swiss-grid',
  }));
  t.after(() => fs.rm(initRes.draftDir, { recursive: true, force: true }));
  assert.equal(initRes.ok, true);
  assert.equal(path.dirname(initRes.draftDir).includes('slide-studio-drafts'), true);
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAIAAAD8GO2jAAAAKklEQVR4nGM4E6pEU8QwasGoBaMWjFowasGoBaMWjFowasGoBaMWDBULAD9TDEz0uMxwAAAAAElFTkSuQmCC', 'base64');
  await fs.mkdir(path.join(initRes.draftDir, 'assets'));
  await fs.writeFile(path.join(initRes.draftDir, 'assets', 'local.png'), png);

  await draft.execute({
    action: 'upsert_slide',
    draftDir: initRes.draftDir,
    page: 1,
    html: '<section class="slide opening" data-role="cover" data-optical="custom" data-notes="验证输出目录无任何多余 HTML 或预览残留。"><script type="application/json" data-optical-layers>[{"kind":"image","morph":"local-image","src":"./assets/local.png","x":900,"y":140,"w":180,"h":180}]</script><h1>纯净输出验证</h1><p class="deck-lead">最终输出目录仅保留唯一可编辑 PPTX 文件。</p></section>',
  });

  const rendered = JSON.parse(await render.execute({
    draftDir: initRes.draftDir,
    outputPptxPath: outPptx,
    cleanupSource: true,
  }));
  assert.equal(rendered.ok, true, JSON.stringify(rendered.issues));
  assert.equal(rendered.standaloneHtmlPath, null);
  assert.equal(rendered.cleanedDraft, true);

  // 输出目录中必须有且仅有 pure-deck.pptx 一个文件（无 -web.html、无 previews 目录、无草稿文件）
  const outEntries = await fs.readdir(outDir);
  assert.deepEqual(outEntries, ['pure-deck.pptx']);

  const zip = await JSZip.loadAsync(await fs.readFile(outPptx));
  const media = Object.values(zip.files).filter(f => /^ppt\/media\//.test(f.name) && !f.dir);
  assert.ok(media.length > 0);
  assert.ok((await Promise.all(media.map(f => f.async('nodebuffer')))).some(b => b.equals(png)), '本地 PNG 必须完整内嵌后才能删除源图');

  // 临时草稿目录也已被自动清理
  await assert.rejects(() => fs.stat(initRes.draftDir));
});


test('cleanupSource retains HTML when warning or error needs revision', async (t) => {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'studio-retain-'));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  for (const kind of ['warning', 'error']) {
    const htmlPath = path.join(root, kind + '.html');
    const bad = kind === 'error' ? 'style="position:absolute;left:1400px"' : '';
    await fs.writeFile(htmlPath, '<!doctype html><html><head><link rel="stylesheet" href="@slide-studio/assets/slide-base.css"></head><body data-theme="swiss-grid"><section class="slide opening" data-role="cover"><h1 ' + bad + '>保留返修源稿</h1></section></body></html>');
    const result = await convertHtmlToPptx({ htmlPath, outputPptxPath: path.join(root, kind + '.pptx'), cleanupSource: true });
    t.after(() => result.contactSheetPath && fs.rm(path.dirname(result.contactSheetPath), { recursive: true, force: true }));
    assert.ok(kind === 'warning' ? result.warning_count > 0 : result.error_count > 0, JSON.stringify(result.issues));
    assert.ok((await fs.stat(htmlPath)).isFile(), '返修时不得删除源 HTML');
  }
});

test('draft with warnings stays available for revision with cleanupSource', async (t) => {
  const { tools } = createMockCtx();
  const draft = tools.get('slide_studio_draft');
  const init = JSON.parse(await draft.execute({ action: 'init' }));
  t.after(() => fs.rm(init.draftDir, { recursive: true, force: true }));
  const out = await fs.mkdtemp(path.join(os.tmpdir(), 'studio-warning-out-'));
  t.after(() => fs.rm(out, { recursive: true, force: true }));
  await draft.execute({ action: 'upsert_slide', draftDir: init.draftDir, page: 1, html: '<section class="slide opening" data-role="cover"><h1>保留待修草稿</h1></section>' });
  const result = JSON.parse(await tools.get('slide_studio_render').execute({ draftDir: init.draftDir, outputPptxPath: path.join(out, 'deck.pptx'), cleanupSource: true }));
  t.after(() => result.contactSheetPath && fs.rm(path.dirname(result.contactSheetPath), { recursive: true, force: true }));
  assert.ok(result.warning_count > 0, JSON.stringify(result.issues));
  assert.notEqual(result.cleanedDraft, true);
  assert.deepEqual(JSON.parse(await draft.execute({ action: 'list', draftDir: init.draftDir })).pages, [1]);
});

test('cleanup never deletes a PPTX exported inside its draft directory', async (t) => {
  const { tools } = createMockCtx();
  const draft = tools.get('slide_studio_draft');
  const init = JSON.parse(await draft.execute({ action: 'init' }));
  t.after(() => fs.rm(init.draftDir, { recursive: true, force: true }));
  await draft.execute({ action: 'upsert_slide', draftDir: init.draftDir, page: 1, html: '<section class="slide opening" data-role="cover" data-notes="验证不得误删成品"><h1>保留最终成品</h1></section>' });
  const out = path.join(init.draftDir, 'deck.pptx');
  const result = JSON.parse(await tools.get('slide_studio_render').execute({ draftDir: init.draftDir, outputPptxPath: out, cleanupSource: true }));
  t.after(() => result.contactSheetPath && fs.rm(path.dirname(result.contactSheetPath), { recursive: true, force: true }));
  assert.ok((await fs.stat(out)).size > 10000, '成品位于草稿目录时必须保留');
  assert.notEqual(result.cleanedDraft, true);
  assert.match(result.cleanupError, /PPTX|输出|成品/);
});

test('CLI help reports package version 2.1.1', async () => {
  const pkg = JSON.parse(await fs.readFile(new URL('../package.json', import.meta.url)));
  assert.equal(pkg.version, '2.1.1');
  const help = execFileSync(process.execPath, [fileURLToPath(new URL('../cli.js', import.meta.url)), '--help'], { encoding: 'utf8', windowsHide: true });
  assert.match(help, new RegExp('v' + pkg.version.replaceAll('.', '\\.')));
});


test('inline HTML source uses system temp and is removed even on conversion failure', async (t) => {
  const out = await fs.mkdtemp(path.join(os.tmpdir(), 'studio-inline-out-'));
  t.after(() => fs.rm(out, { recursive: true, force: true }));
  let source;
  await assert.rejects(() => convertHtmlToPptx({ html: '<!doctype html><h1>No slides</h1>', outputPptxPath: path.join(out, 'deck.pptx') }), err => {
    source = err.message.split(': ').at(-1);
    assert.ok(path.relative(os.tmpdir(), source).startsWith('slide-studio-source-'), err.message);
    return true;
  });
  await assert.rejects(() => fs.stat(path.dirname(source)), { code: 'ENOENT' });
  assert.deepEqual(await fs.readdir(out), []);
});
