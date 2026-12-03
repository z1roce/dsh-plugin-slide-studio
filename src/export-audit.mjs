import fs from 'node:fs/promises';
import path from 'node:path';
import { JSZip } from './browser-runtime.mjs';

function collectText(spec) {
  const items = [];
  for (const block of spec.textBlocks) {
    const runs = block.runs.filter((r) => r.text?.trim());
    if (!runs.length) continue;
    items.push({
      text: block.plainText,
      sizes: runs.map((r) => r.fontSizePx * 0.75),
      minRun: runs.reduce((a, b) => a.fontSizePx <= b.fontSizePx ? a : b).text.trim(),
      exempt: block.allowSmall,
      caption: Boolean(block.isCaption),
    });
  }
  for (const cell of spec.tables.flatMap((t) => t.rows.flat())) {
    if (cell.text) items.push({ text: cell.text, sizes: [cell.fontSizePx * 0.75], exempt: cell.allowSmall });
  }
  for (const item of spec.nativeSvg.filter((o) => o.kind === 'text')) {
    items.push({ text: item.text, sizes: [item.size * 0.75], exempt: item.allowSmall });
  }
  for (const { spec: chart } of spec.charts) {
    const point = (text, size) => items.push({ text: String(text), sizes: [Number(size)], chart: true });
    const labels = chart.categories ?? chart.labels;
    const radial = ['pie', 'doughnut'].includes(chart.type);
    if (!radial) {
      point(labels[0], chart.catAxisLabelFontSize || 13);
      point(chart.series[0].name || '数值坐标轴', chart.valAxisLabelFontSize || 13);
    }
    if (chart.showValue !== false || chart.showPercent) point(chart.series[0].values[0], chart.dataLabelFontSize || 14);
    if (chart.title) point(chart.title, chart.titleFontSize || 16);
    if (chart.showLegend ?? (radial ? labels.length > 1 : chart.series.length > 1)) {
      point(radial ? labels[0] : chart.series[0].name || '图例', chart.legendFontSize || 13);
    }
    if (chart.centerLabel) point(chart.centerLabel, chart.centerLabelSize || 20);
    if (chart.centerSubLabel) point(chart.centerSubLabel, chart.centerSubLabelSize || 13.5);
  }
  return items;
}

export function projectionFindings(spec) {
  const issues = [];
  const page = spec.slideIndex + 1;
  for (const item of collectText(spec)) {
    if (item.exempt) continue;
    const minPt = Math.min(...item.sizes);
    const size = minPt / 0.75;
    const text = (item.minRun || item.text).slice(0, 48);
    const add = (code, tip) => issues.push({ severity: 'warning', page, code, text,
      message: `第 ${page} 页“${text}”为 ${Number(size.toFixed(1))}px（${Number(minPt.toFixed(1))}pt）。${tip}` });
    if (size < 16) add('projection-font-too-small', '精简文字，将标注提高至 18px，正文提高至 20–24px。');
    else if (!item.chart && !item.caption && item.text.trim().length >= 14 && size < 19) {
      add('projection-body-small', '将正文提高至 20–24px，保留论据、数据与结论。');
    }
    const title = item.text.trim();
    if (!item.chart && size <= 16 && (title.match(/[A-Z]/g) || []).length >= 4 && /^[A-Z\d\s·&/\-•.:]+$/.test(title)) {
      add('ai-ui-kicker', '删除重复英文眉标，或将有信息量的内容写入标题。');
    }
  }
  for (const { rect, spec: chart } of spec.charts) {
    if (chart.type === 'doughnut' && chart.centerLabel) {
      const labels = chart.categories ?? chart.labels ?? [];
      const showLegend = chart.showLegend ?? labels.length > 1;
      const legendPos = chart.legendPos || 'b';
      if (showLegend && (legendPos === 'b' || legendPos === 't') && rect.height < 210 && labels.length >= 3) {
        issues.push({
          severity: 'warning',
          page,
          code: 'doughnut-too-cramped',
          text: String(chart.centerLabel),
          message: `第 ${page} 页圆环图高度仅 ${Math.round(rect.height)}px 且含 ${labels.length} 项图例，容易挤压中心指标“${chart.centerLabel}”。请将图表高度提高至 240px 以上或改用 legendPos:"r"。`,
        });
      }
    }
  }
  return issues;
}

function fontRange(sizes) {
  const valid = sizes.filter((v) => Number.isFinite(v) && v > 0);
  return { minFontPt: valid.length ? Math.min(...valid) : null, maxFontPt: valid.length ? Math.max(...valid) : null };
}

export function preflightSummary(specs) {
  return {
    pages: specs.map((s) => ({ page: s.slideIndex + 1, source: 'html-preflight',
      ...fontRange(collectText(s).flatMap((t) => t.sizes)),
      objects: { textBoxes: s.textBlocks.length + s.nativeSvg.filter((n) => n.kind === 'text').length,
        tables: s.tables.length, charts: s.charts.length, nativeSvgObjects: s.nativeSvg.length,
        connectors: s.nativeSvg.filter((o) => o.kind === 'line').length },
    })),
    morphMatches: [],
  };
}

// This function runs inside Chromium's namespace-aware XML DOM. Connector targets
// use postprocessing's final shape IDs, including when multiple slides reuse a Morph name.
function inspectSlide({ xml, relsXml, charts, wanted, number }) {
  const p = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const c = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const parse = (source) => {
    const doc = new DOMParser().parseFromString(source, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('第 ' + number + ' 页 XML 无效');
    return doc;
  };
  const find = (host, ns, local) => [...host.getElementsByTagNameNS(ns, local)];
  const doc = parse(xml);
  const props = find(doc, p, 'cNvPr');
  const named = new Map(props.map((o) => [o.getAttribute('name'), o]));
  const issues = [];
  const error = (text, message) => issues.push({ severity: 'error', page: number, text, code:'pptx-structure',
    message: `第 ${number} 页“${text}”${message}` });
  const shapeIds = props.map((el) => el.getAttribute('id'));
  if (new Set(shapeIds).size !== shapeIds.length) error('对象 ID', '存在重复，无法唯一绑定连接线。');
  const rename = (original, ns, tag) => {
    const fresh = doc.createElementNS(ns, tag);
    for (const attr of [...original.attributes]) fresh.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
    while (original.firstChild) fresh.append(original.firstChild);
    original.replaceWith(fresh);
    return fresh;
  };
  let modified = false;
  for (const item of wanted) {
    const props = named.get(item.objectName);
    if (!props) { error(item.objectName, '缺少预期原生 SVG 对象。'); continue; }
    if (item.kind !== 'line') continue;
    const nv = props.parentNode;
    const shape = nv.parentNode;
    if (shape.localName === 'cxnSp') continue;
    const line = rename(shape, p, 'p:cxnSp');
    rename(nv, p, 'p:nvCxnSpPr');
    const [old] = find(line, p, 'cNvSpPr');
    const meta = rename(old, p, 'p:cNvCxnSpPr');
    meta.removeAttribute('txBox');
    for (const [side, tag] of [['from','stCxn'],['to','endCxn']]) {
      if (!item[side]) continue;
      const target = named.get(item[side].objectName);
      if (!target) { error(item.objectName, '找不到连接线端点 ' + item[side].objectName); continue; }
      const end = doc.createElementNS(a, 'a:' + tag);
      end.setAttribute('id', target.getAttribute('id'));
      end.setAttribute('idx', String(item[side].port));
      meta.append(end);
    }
    find(line, a, 'prstGeom')[0].setAttribute('prst','straightConnector1');
    find(line, p, 'txBody')[0]?.remove();
    modified = true;
  }
  for (const end of [...find(doc,a,'stCxn'), ...find(doc,a,'endCxn')]) {
    if (!shapeIds.includes(end.getAttribute('id'))) error('连接线', '存在失效端点。');
  }
  const morphNames = props.map((o) => o.getAttribute('name')).filter((name) => name?.startsWith('!!'));
  for (const name of new Set(morphNames)) {
    if (morphNames.filter((n) => n === name).length > 1) error(name, '同一页 Morph 名称重复，请赋予唯一名称。');
  }
  const shapes = find(doc,p,'sp');
  const hasText = (el) => find(el,a,'t').some((n) => n.textContent.trim());
  const texts = shapes.filter(hasText);
  const frames = find(doc,c,'chart');
  const sizes = [];
  const recordSize = (element) => {
    const size = Number(element?.getAttribute('sz')) / 100;
    if (Number.isFinite(size) && size > 0) sizes.push(size);
  };
  for (const run of [...find(doc,a,'r'), ...find(doc,a,'fld')]) {
    if (!hasText(run)) continue;
    const style = find(run, a, 'rPr')[0];
    recordSize(style?.hasAttribute('sz') ? style : find(run.parentNode, a, 'defRPr')[0]);
  }
  if (frames.length && relsXml) {
    const relationships = [...parse(relsXml).getElementsByTagNameNS('*', 'Relationship')];
    for (const chart of frames) {
      const target = relationships.find((rel) => rel.getAttribute('Id') === chart.getAttributeNS(r,'id'))?.getAttribute('Target');
      const chartXml = charts[target];
      if (!chartXml) { error('图表', '缺少关联的图表 XML。'); continue; }
      const chartDoc = parse(chartXml);
      for (const style of [...find(chartDoc,a,'defRPr'), ...find(chartDoc,a,'rPr')]) recordSize(style);
    }
  }
  const transitionNode = find(doc,p,'transition')[0];
  const transition = find(doc,'http://schemas.microsoft.com/office/powerpoint/2015/09/main','morph').length
    ? 'morph' : transitionNode?.firstElementChild?.localName || 'none';
  const nativeSvgNames = wanted.map((obj) => obj.objectName);
  return { xml: modified ? new XMLSerializer().serializeToString(doc) : null, issues, info: {
    page: number, source: 'pptx-xml', transition, morphNames, sizes,
    objects: { textBoxes: texts.length, shapes: shapes.length - texts.length, pictures: find(doc,p,'pic').length,
      groups: find(doc,p,'grpSp').length, connectors: find(doc,p,'cxnSp').length,
      tables: find(doc,a,'tbl').length, charts: frames.length,
      nativeSvgObjects: nativeSvgNames.length ? nativeSvgNames.filter((name) => named.has(name)).length :
        props.filter((o) => /^ss-s\d+-svg\d+-/.test(o.getAttribute('name'))).length },
  }};
}

export async function inspectPptx(filename, page, specs = []) {
  const zip = await JSZip.loadAsync(await fs.readFile(filename));
  const read = (key) => zip.file(key)?.async('string');
  const order = await page.evaluate(({ presentation, rels }) => {
    const parse = (str) => new DOMParser().parseFromString(str, 'application/xml');
    const links = new Map([...parse(rels).getElementsByTagNameNS('*','Relationship')].map((r) =>
      [r.getAttribute('Id'),r.getAttribute('Target')]));
    return [...parse(presentation).getElementsByTagNameNS('*','sldId')].map((s) =>
      links.get(s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')));
  }, { presentation: await read('ppt/presentation.xml'), rels: await read('ppt/_rels/presentation.xml.rels') });
  const resolvePart = (dir, target) => path.posix.normalize(target.startsWith('/') ? target.slice(1) : path.posix.join(dir, target));
  const pages = [], issues = [], morphMatches = [];
  let changed = false;
  for (const [index, target] of order.entries()) {
    const slidePart = resolvePart('ppt', target);
    const dir = path.posix.dirname(slidePart);
    const relsXml = await read(dir + '/_rels/' + path.posix.basename(slidePart) + '.rels') || '';
    const chartTargets = relsXml ? await page.evaluate((xml) =>
      [...new DOMParser().parseFromString(xml,'application/xml').getElementsByTagNameNS('*','Relationship')]
        .filter((rel) => rel.getAttribute('Type')?.endsWith('/chart')).map((rel) => rel.getAttribute('Target')), relsXml) : [];
    const charts = Object.fromEntries(await Promise.all(chartTargets.map(async (target) =>
      [target, await read(resolvePart(dir, target))])));
    const wanted = (specs[index]?.nativeSvg ?? []).map(({objectName,kind,from,to}) => ({objectName,kind,from,to}));
    const report = await page.evaluate(inspectSlide, { xml: await read(slidePart), relsXml, charts, wanted, number:index + 1 });
    if (report.xml) { zip.file(slidePart, report.xml); changed = true; }
    const { sizes, ...info } = report.info;
    if (index > 0) {
      const previous = pages[index - 1].morphNames;
      morphMatches.push({ fromPage: index, toPage: index + 1, transition: info.transition,
        matched: info.morphNames.filter((n) => previous.includes(n)),
        entering: info.morphNames.filter((n) => !previous.includes(n)),
        leaving: previous.filter((n) => !info.morphNames.includes(n)) });
    }
    pages.push({ ...info, ...fontRange(sizes) });
    issues.push(...report.issues);
  }
  if (changed) await fs.writeFile(filename, await zip.generateAsync({type:'nodebuffer', compression:'DEFLATE'}));
  return { pages, morphMatches, issues };
}
