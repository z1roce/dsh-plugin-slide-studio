import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { JSZip } from '../src/browser-runtime.mjs';
import { convertHtmlToPptx } from '../src/html2pptx-core.mjs';

const shell = (sections) => `<!doctype html><meta charset="utf-8"><style>*{box-sizing:border-box}
.slide{width:1280px;height:720px;position:relative;background:white;color:#171717;padding:50px;font:24px Arial}
h1{margin:0;font-size:48px} p{margin:12px 0}.chart{width:550px;height:300px}</style>${sections}`;
const slide = (body) => `<section class="slide" data-role="cover" data-notes="Explain the evidence.">${body}</section>`;
const vector = `<svg data-ppt-native width="600" height="120" viewBox="0 0 600 120">
<rect id="one" width="100" height="80" fill="#eeeeee" data-morph="first"/>
<circle id="two" cx="270" cy="40" r="40" fill="orange"/>
<line x1="100" y1="40" x2="230" y2="40" stroke="black" data-from="one" data-to="two"/>
<path d="M 320 10 q 10 100 40 0 z" fill="red"/><text x="4" y="45" font-size="20">Input</text></svg>`;

async function render(t, html) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-studio-test-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  return convertHtmlToPptx({ html, outputPptxPath:path.join(dir,'deck.pptx') });
}

test('editable SVG and bound connectors, charts, notes and cross-slide Morph survive the final package', async (t) => {
  const chart = `<div class="chart" data-ppt-chart='{“categories”:[“Alpha”,“Beta”,],“series”:[{“name”:“Trial”,“values”:[2,5]}],“catAxisLabelColor”:“#aa2200”,}'></div>`;
  const result = await render(t, shell(slide('<h1>One</h1>'+vector+chart)+slide('<h1>Two</h1>'+vector)));
  assert.equal(result.ok,true,JSON.stringify(result.issues));
  assert.deepEqual(result.issues,[]);
  assert.equal(result.pages[0].objects.connectors,1);
  assert.equal(result.pages[0].objects.nativeSvgObjects,5);
  assert.equal(result.pages[0].objects.charts,1);
  assert.equal(result.pages[0].minFontPt,13);
  assert.equal(result.pages[0].maxFontPt,36);
  assert.deepEqual(result.morphMatches[0].matched,['!!first']);
  assert.equal(result.morphMatches[0].transition,'morph');
  const zip = await JSZip.loadAsync(await fs.readFile(result.pptxPath));
  const xml = await zip.file('ppt/slides/slide1.xml').async('string');
  const chartXml = await zip.file('ppt/charts/chart1.xml').async('string');
  assert.match(chartXml,/sz="1400"/);
  assert.match(chartXml,/val="AA2200"/);
  assert.match(xml,/<p:cxnSp>/);
  const id = (name) => xml.match(new RegExp('<p:cNvPr id="(\\d+)" name="'+name+'"'))[1];
  assert.match(xml,new RegExp('<a:stCxn id="'+id('!!first')+'" idx="3"'));
  assert.match(xml,new RegExp('<a:endCxn id="'+id('ss-s1-svg1-2-two')+'" idx="2"'));
  assert.match(xml,/<a:custGeom>/);
  assert.match(xml,/<a:quadBezTo>/);
  assert.match(await zip.file('ppt/notesSlides/notesSlide1.xml').async('string'), /Explain the evidence/);
});

test('reports actionable preflight issues and clears them after local HTML repair', async (t) => {
  const bad = await render(t,shell(slide('<p style="font-size:13px">CORE INSIGHT</p><p style="font-size:18px">This paragraph is long enough for a classroom reading check</p><p style="position:absolute;left:1270px">Overflow</p><p style="color:white">Invisible</p>')));
  assert.equal(bad.ok,false);
  const codes = bad.issues.map((i) => i.code);
  for (const key of ['projection-font-too-small','projection-body-small','ai-ui-kicker','text-contrast','slide-overflow']) assert.ok(codes.includes(key),key);
  assert.ok(bad.issues.every((i) => i.page === 1 && i.text && i.message));
  assert.equal(bad.pages[0].source,'html-preflight');
  const fixed = await render(t,shell(slide('<h1>核心证据</h1><p>调整字号后，后排可以清楚阅读这些文字。</p>')));
  assert.equal(fixed.error_count,0);
  assert.equal(fixed.warning_count,0);
});

test('preserves flat doughnut layout, horizontalBar order/decimals, and clamped card/list bounds', async (t) => {
  const html = `<!doctype html><meta charset="utf-8"><style>*{box-sizing:border-box}
  .slide{width:1280px;height:720px;position:relative;background:#F6F4EF;color:#141413;padding:44px;font:20px "Microsoft YaHei",Arial}
  .box{width:460px;padding:18px 20px;background:#fff;border:1px solid #ddd;border-radius:12px}
  ul{margin:8px 0 0 22px;padding:0} li{margin-bottom:8px;line-height:1.45}
  </style>
  <section class="slide" data-notes="验证圆环图、横条图与列表边界。">
    <div style="display:flex;gap:32px;align-items:flex-start;">
      <div class="box">
        <p style="margin:0 0 10px;font-weight:700;">卡片边界与列表测试</p>
        <ul>
          <li>第一条较长中文要点测试文本，确认在卡片内精确悬挂缩进且不冲出卡片右边框。</li>
          <li>第二条要点确认行距自然，不会发生上下压行或错位。</li>
        </ul>
      </div>
      <div style="width:520px;display:flex;flex-direction:column;gap:20px;">
        <div style="width:520px;height:260px;" data-ppt-chart='{"type":"doughnut","labels":["装修 30%","设备 23%","流动 20%","房租 17%","合规 10%"],"values":[30,23,20,17,10],"colors":["#1948D4","#D97706","#059669","#64748B","#CBD5E1"],"centerLabel":"¥30万","centerSubLabel":"种子轮"}'></div>
        <div style="width:520px;height:220px;" data-ppt-chart='{"type":"horizontalBar","categories":["第一项","第二项","第三项"],"series":[{"name":"占比","values":[91.67,58.33,66.67],"color":"#1948D4"}],"valueSuffix":"%"}'></div>
      </div>
    </div>
  </section>`;
  const res = await render(t, html);
  assert.equal(res.ok, true, JSON.stringify(res.issues));
  assert.equal(res.pages[0].objects.charts, 2);
  const zip = await JSZip.loadAsync(await fs.readFile(res.pptxPath));
  const chartFiles = Object.keys(zip.files).filter((k) => /^ppt\/charts\/chart\d+\.xml$/i.test(k)).sort();
  assert.equal(chartFiles.length, 2, `charts found: ${JSON.stringify(Object.keys(zip.files).filter((k) => k.includes('chart')))}`);
  const chartXmls = await Promise.all(chartFiles.map((k) => zip.file(k).async('string')));
  const doughnutXml = chartXmls.find((x) => x.includes('doughnutChart')) || '';
  const barXml = chartXmls.find((x) => x.includes('barChart')) || '';
  assert.match(doughnutXml, /<c:manualLayout>/);
  assert.match(barXml, /<c:orientation val="maxMin"\/>/);
  assert.match(barXml, /0\.0&quot;%&quot;|0\.0"%"/);
});
