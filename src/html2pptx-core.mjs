#!/usr/bin/env node
/**
 * html2pptx.mjs
 * 高保真双层混合转录引擎：HTML5/CSS3/SVG -> 无头 Chrome DOM 精确几何测量 -> 原生可编辑 PowerPoint (.pptx)
 *
 * 架构原理：
 * 1. 释放大模型最强的前端设计统治力（CSS Grid/Flexbox、渐变光影、毛玻璃、花窗纹样、内联精致 SVG 插画与图标）。
 * 2. 使用本机无头 Chrome 在 1280x720 (96 DPI -> 13.333x7.5 in) 标准视口下精确测量每个文本块、表格与图表槽位的真实坐标。
 * 3. 智能分层转录：
 *    - 视觉底衬层 (2x Retina 2560x1440)：隐藏前景文字字形（保留徽章胶囊底色、卡片光影、渐变、边框及全部 SVG 插画），无损锁定网页级视觉。
 *    - 前景可编辑层 (100% Native OOXML)：零边距像素级对齐写入原生富文本 TextBox、原生可编辑 Table、原生内嵌数据表 Chart 与演讲备注。
 * 4. 真机闭环复核：使用 @oai/artifact-tool 重新解析最终 .pptx，渲染真实幻灯片缩略图矩阵 contact-sheet.png 并输出体检报告。
 */

import fs from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import {
  PptxGenJS,
  buildContactSheetInPage,
  expandUserPath,
  normalizeFontFace,
  playwrightCore,
  resolveBrowserExecutable,
} from './browser-runtime.mjs';
import { runPureNodeOoxmlPostprocess } from './ooxml-postprocess.mjs';

import { collectNativeSvg, addNativeSvgObject } from './native-svg.mjs';
import { parseLooseJson } from './json.mjs';
import { inspectPptx, preflightSummary, projectionFindings } from './export-audit.mjs';
import { bundleStandaloneHtml } from './html-assets.mjs';

const SLIDE_W = 1280;
const SLIDE_H = 720;
const PX_PER_INCH = 96;

const CHART_TYPES = {
  bar: 'BAR', column: 'BAR', horizontalBar: 'BAR', line: 'LINE',
  pie: 'PIE', doughnut: 'DOUGHNUT', radar: 'RADAR', area: 'AREA',
};

const pxToIn = (px) => Number((px / PX_PER_INCH).toFixed(4));
const pxToPt = (px) => Number((px * 0.75).toFixed(1));

function parseCssColor(cssColor, defaultHex = '0F172A') {
  if (!cssColor || cssColor === 'transparent' || cssColor === 'none') {
    return { hex: defaultHex, alpha: 0, transparency: 100 };
  }
  const hexMatch = String(cssColor).trim().match(/^#([0-9a-f]{3,8})$/i);
  if (hexMatch) {
    let h = hexMatch[1];
    if (h.length === 3) h = h.split('').map((c) => c + c).join('');
    if (h.length === 6) return { hex: h.toUpperCase(), alpha: 1, transparency: 0 };
    if (h.length === 8) {
      const alpha = parseInt(h.slice(6, 8), 16) / 255;
      return {
        hex: h.slice(0, 6).toUpperCase(),
        alpha,
        transparency: Math.round((1 - alpha) * 100),
      };
    }
  }
  const rgbaMatch = String(cssColor).match(/rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:[,/\s]+([\d.]+))?\s*\)/i);
  if (rgbaMatch) {
    const r = Math.min(255, Math.max(0, Math.round(Number(rgbaMatch[1]))));
    const g = Math.min(255, Math.max(0, Math.round(Number(rgbaMatch[2]))));
    const b = Math.min(255, Math.max(0, Math.round(Number(rgbaMatch[3]))));
    const a = rgbaMatch[4] !== undefined ? Math.min(1, Math.max(0, Number(rgbaMatch[4]))) : 1;
    const hex = [r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
    return { hex, alpha: a, transparency: Math.round((1 - a) * 100) };
  }
  return { hex: defaultHex, alpha: 1, transparency: 0 };
}

// 缩略图矩阵已交由 browser-runtime.mjs 的 buildContactSheetInPage 纯浏览器 Canvas 合成（零 C++ 编译依赖）

/**
 * 在浏览器页面上下文中对单个 .slide 执行 DOM 几何与样式提取
 */
async function extractSlideDomSpec(page, slideIndex, allowPetrolGreen = false, animateMode = 'auto') {
  return page.evaluate(({ idx, allowPetrol, animMode, chartTypes }) => {
    const slides = Array.from(document.querySelectorAll('section.slide, .slide'));
    const totalSlides = slides.length;
    const slideEl = slides[idx];
    if (!slideEl) throw new Error(`未找到第 ${idx + 1} 页 .slide 元素`);

    // 清理上一轮残留临时标记
    document.querySelectorAll('[data-h2p-slice-id]').forEach((el) => el.removeAttribute('data-h2p-slice-id'));
    document.querySelectorAll('[data-h2p-morph-nav]').forEach((el) => el.removeAttribute('data-h2p-morph-nav'));

    // 自动给未显式声明跳转目标的顶部章节胶囊绑定对应页码 (通常对应第 2..N 页)
    const navPills = Array.from(slideEl.querySelectorAll('.nav-pills .nav-pill'));
    if (navPills.length >= 2 && navPills.length <= totalSlides - 1) {
      navPills.forEach((pill, pIdx) => {
        const targetPage = pIdx + 2;
        if (!pill.hasAttribute('data-goto-slide') && targetPage <= totalSlides) {
          pill.setAttribute('data-goto-slide', String(targetPage));
        }
      });
    }

    // 仅隐藏其他页，完整保留当前 .slide 自身的 display: flex / grid / block 布局模式
    let isolationStyle = document.getElementById('__h2p_slide_isolation');
    if (!isolationStyle) {
      isolationStyle = document.createElement('style');
      isolationStyle.id = '__h2p_slide_isolation';
      document.head.appendChild(isolationStyle);
    }
    isolationStyle.textContent = `
      [data-h2p-inactive="1"] { display: none !important; }
      [data-h2p-active="1"] {
        position: fixed !important;
        left: 0px !important;
        top: 0px !important;
        width: 1280px !important;
        height: 720px !important;
        margin: 0px !important;
        z-index: 99999 !important;
      }
    `;
    slides.forEach((s, i) => {
      if (i === idx) {
        s.removeAttribute('data-h2p-inactive');
        s.setAttribute('data-h2p-active', '1');
      } else {
        s.removeAttribute('data-h2p-active');
        s.setAttribute('data-h2p-inactive', '1');
      }
    });

    const slideRect = slideEl.getBoundingClientRect();
    const toRelRect = (r) => ({
      x: r.left - slideRect.left,
      y: r.top - slideRect.top,
      width: r.width,
      height: r.height,
      right: r.right - slideRect.left,
      bottom: r.bottom - slideRect.top,
    });

    const isVisible = (el) => {
      if (!(el instanceof Element)) return false;
      const cs = window.getComputedStyle(el);
      if (cs.display === 'none' || cs.visibility === 'hidden' || Number(cs.opacity) === 0) return false;
      const r = el.getBoundingClientRect();
      return r.width > 0.5 && r.height > 0.5;
    };

    const hasOwnVisualBox = (el) => {
      const cs = window.getComputedStyle(el);
      const bg = cs.backgroundColor;
      const hasBg = bg && bg !== 'rgba(0, 0, 0, 0)' && bg !== 'transparent';
      const hasBgImg = cs.backgroundImage && cs.backgroundImage !== 'none';
      const hasBorder =
        parseFloat(cs.borderTopWidth) > 0 ||
        parseFloat(cs.borderBottomWidth) > 0 ||
        parseFloat(cs.borderLeftWidth) > 0 ||
        parseFloat(cs.borderRightWidth) > 0;
      const disp = cs.display;
      const isPillOrBlock = disp === 'inline-block' || disp === 'inline-flex' || disp === 'flex' || disp === 'grid' || disp === 'block' || disp === 'list-item' || disp === 'table';
      return (hasBg || hasBgImg || hasBorder) && isPillOrBlock;
    };

    const INLINE_TEXT_TAGS = new Set([
      'SPAN', 'STRONG', 'B', 'EM', 'I', 'U', 'S', 'MARK', 'CODE', 'SMALL', 'SUB', 'SUP', 'A', 'BR', 'ABBR', 'TIME', 'CITE', 'Q',
    ]);

    const preflightIssues = [];

    const issue = (severity, code, message) =>
      preflightIssues.push({ severity, code, message: `Slide ${idx + 1} ${message}` });

    const jumpSelector = '[data-goto-slide], a[href^="#slide-" i]';
    const jumpTarget = (el) => {
      const raw = (el.getAttribute('data-goto-slide') ?? el.getAttribute('href')?.slice(7) ?? '').trim();
      const target = Number(raw);
      return /^\d+$/.test(raw) && target >= 1 && target <= totalSlides ? target : null;
    };
    const jumpHosts = Array.from(slideEl.querySelectorAll(jumpSelector)).filter(isVisible);
    for (const el of jumpHosts) {
      if (jumpTarget(el) === null) {
        const label = el.getAttribute('data-goto-slide') ?? el.getAttribute('href');
        issue('error', 'invalid-slide-target', `跳转目标 “${label}” 应为 1–${totalSlides} 内的页码。`);
      }
    }

    const visibleImages = Array.from(slideEl.querySelectorAll('img')).filter((el) =>
      el.getClientRects().length > 0 && getComputedStyle(el).visibility !== 'hidden');
    for (const image of visibleImages) {
      if (image.naturalWidth === 0) {
        const source = image.currentSrc || image.getAttribute('src') || image.getAttribute('srcset') || '未指定';
        issue('error', 'missing-image', `图片无法加载：${source}`);
      }
    }

    const rgba = (value) => {
      const match = /^rgba?\(([^)]*)\)$/.exec(value);
      if (!match) return null;
      const parts = match[1].split(/[\s,/]+/).map(Number);
      return parts.length >= 3 && parts.every(Number.isFinite)
        ? { rgb: parts.slice(0, 3), alpha: parts[3] ?? 1 }
        : null;
    };
    const luminance = (rgb) => rgb.reduce((sum, component, index) => {
      const channel = component / 255;
      const linear = channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4;
      return sum + linear * [0.2126, 0.7152, 0.0722][index];
    }, 0);
    const checkTextContrast = (el, label, rect, styles) => {
      if (!label || el.closest('[data-decorative="true"], [aria-hidden="true"]')) return;
      let surface = null;
      let background = null;
      for (let node = el; node && slideEl.contains(node); node = node.parentElement) {
        const style = getComputedStyle(node);
        if (style.backgroundImage !== 'none' || style.opacity !== '1' ||
            style.mixBlendMode !== 'normal' || style.filter !== 'none') return;
        const fill = rgba(style.backgroundColor);
        if (!fill || (fill.alpha !== 0 && fill.alpha !== 1)) return;
        if (fill.alpha === 1) {
          surface = node;
          background = fill.rgb;
          break;
        }
      }
      if (el.closest('[data-optical]') && surface === slideEl) {
        // An optical slide is painted by native layers in PowerPoint.
        // Use its actual opaque canvas only when no images, veil or custom shapes cover it.
        const explicit = slideEl.getAttribute('data-optical-canvas');
        if (!explicit || slideEl.querySelector('script[data-optical-layers]') ||
            slideEl.hasAttribute('data-optical-bg') || slideEl.hasAttribute('data-optical-lens') ||
            slideEl.hasAttribute('data-optical-veil')) return;
        const hex = /^#?([0-9a-f]{6})$/i.exec(explicit);
        if (!hex) return;
        background = [0,2,4].map((offset) => parseInt(hex[1].slice(offset,offset+2),16));
      }
      if (!surface) return;
      const base = luminance(background);
      const weak = styles.map((style) => {
        const foreground = rgba(style.color);
        if (!foreground || foreground.alpha !== 1) return null;
        const light = luminance(foreground.rgb);
        return (Math.max(base, light) + 0.05) / (Math.min(base, light) + 0.05);
      }).filter((ratio) => ratio !== null);
      const ratio = Math.min(...weak);
      if (ratio >= 3) return;
      // A separately positioned photo or decoration can sit between text and its CSS ancestor.
      const midX = rect.left + rect.width / 2;
      const midY = rect.top + rect.height / 2;
      for (const layer of document.elementsFromPoint(midX, midY)) {
        if (layer === surface) break;
        if (layer.contains(el) || el.contains(layer)) continue;
        const style = getComputedStyle(layer);
        if (layer.matches('img, svg, canvas, video') ||
            style.backgroundImage !== 'none' || (rgba(style.backgroundColor)?.alpha ?? 0) > 0) return;
      }
      issue(ratio < 1.5 ? 'error' : 'warning', 'text-contrast',
        `“${label.slice(0, 24)}”与可判断的纯色底对比度仅 ${ratio.toFixed(2)}:1，请加深前景色或调整底色。`);
    };

    // 1. 提取演讲备注
    const asideNote = slideEl.querySelector('aside.notes, .speaker-notes');
    const notes = (slideEl.getAttribute('data-notes') || asideNote?.textContent || '').trim();
    const slideRole = slideEl.getAttribute('data-role') || (idx === 0 ? 'cover' : 'content');

    // 2. 提取原生图表槽位 [data-ppt-chart]
    const charts = [];
    const chartEls = Array.from(slideEl.querySelectorAll('[data-ppt-chart]'));
    chartEls.forEach((el, cIdx) => {
      if (!isVisible(el)) return;
      el.setAttribute('data-h2p-chart-id', String(cIdx));
      const rect = toRelRect(el.getBoundingClientRect());
      let spec;
      try {
        spec = window.__slideStudioParseJson(el.getAttribute('data-ppt-chart'));
      } catch (err) {
        issue('error', 'invalid-chart-json', `图表 ${cIdx + 1} 的 JSON 解析失败：${err.message}`);
        return;
      }
      const type = spec?.type ?? 'bar';
      if (!chartTypes.includes(type)) {
        issue('error', 'invalid-chart-type', `图表 ${cIdx + 1} 类型 “${String(type)}” 无效，可用类型：${chartTypes.join('、')}。`);
        return;
      }
      const labels = spec?.categories ?? spec?.labels;
      let series = spec?.series;
      if ((!Array.isArray(series) || !series.length) && Array.isArray(spec?.values)) {
        series = [{ name: spec.seriesName || spec.title || '数据', values: spec.values }];
        spec = { ...spec, series };
      }
      if (!Array.isArray(labels) || !labels.length || !Array.isArray(series) || !series.length ||
          series.some((item) => !Array.isArray(item?.values) || item.values.length !== labels.length ||
            item.values.some((value) => value !== null && !Number.isFinite(value)))) {
        issue('error', 'invalid-chart-data', `图表 ${cIdx + 1} 需要分类和数据系列，每个系列的值数必须等于分类数，数值或空值才可写入。`);
        return;
      }
      charts.push({ rect, spec, fontFamily: getComputedStyle(el).fontFamily });
    });

    // 3. 提取原生表格 table:not([data-visual-only="true"])
    const tables = [];
    const tableEls = Array.from(slideEl.querySelectorAll('table:not([data-visual-only="true"])'));
    tableEls.forEach((tbl, tIdx) => {
      if (!isVisible(tbl)) return;
      tbl.setAttribute('data-h2p-table-id', String(tIdx));
      const tblRect = toRelRect(tbl.getBoundingClientRect());
      const rows = Array.from(tbl.querySelectorAll('tr')).filter(isVisible);
      if (!rows.length) return;

      // 计算列宽（找没有 colspan 的基准行或按首行拆分）
      let colWidths = [];
      for (const r of rows) {
        const cells = Array.from(r.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH');
        if (cells.length > 0 && cells.every((c) => (parseInt(c.getAttribute('colspan') || '1', 10) === 1))) {
          colWidths = cells.map((c) => c.getBoundingClientRect().width);
          break;
        }
      }
      if (!colWidths.length) {
        const firstCells = Array.from(rows[0].children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH');
        colWidths = firstCells.map((c) => c.getBoundingClientRect().width);
      }

      const rowHeights = [];
      const matrix = [];

      rows.forEach((tr) => {
        const trRect = tr.getBoundingClientRect();
        rowHeights.push(trRect.height);
        const trBg = window.getComputedStyle(tr).backgroundColor;
        const rowData = [];
        const cells = Array.from(tr.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH');
        cells.forEach((cell) => {
          const cs = window.getComputedStyle(cell);
          const cellBg = cs.backgroundColor;
          const effectiveBg =
            cellBg && cellBg !== 'rgba(0, 0, 0, 0)' && cellBg !== 'transparent'
              ? cellBg
              : trBg && trBg !== 'rgba(0, 0, 0, 0)' && trBg !== 'transparent'
                ? trBg
                : null;

          const parseBorder = (side) => {
            const w = parseFloat(cs[`border${side}Width`]) || 0;
            const style = cs[`border${side}Style`];
            const color = cs[`border${side}Color`];
            if (w <= 0 || style === 'none' || style === 'hidden') return { type: 'none' };
            return { type: style === 'dashed' ? 'dash' : 'solid', pt: Math.max(0.5, Number((w * 0.75).toFixed(2))), color };
          };

          rowData.push({
            text: (cell.innerText || '').trim(),
            isHeader: cell.tagName === 'TH',
            colspan: parseInt(cell.getAttribute('colspan') || '1', 10),
            rowspan: parseInt(cell.getAttribute('rowspan') || '1', 10),
            bg: effectiveBg,
            color: cs.color,
            fontFamily: cs.fontFamily,
            fontSizePx: parseFloat(cs.fontSize) || 14,
            bold: cell.tagName === 'TH' || parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === 'bold',
            align: cs.textAlign === 'center' ? 'center' : cs.textAlign === 'right' || cs.textAlign === 'end' ? 'right' : 'left',
            valign: cs.verticalAlign === 'top' ? 'top' : cs.verticalAlign === 'bottom' ? 'bottom' : 'middle',
            paddingPx: [
              parseFloat(cs.paddingTop) || 6,
              parseFloat(cs.paddingRight) || 10,
              parseFloat(cs.paddingBottom) || 6,
              parseFloat(cs.paddingLeft) || 10,
            ],
            borders: [parseBorder('Top'), parseBorder('Right'), parseBorder('Bottom'), parseBorder('Left')],
          });
        });
        matrix.push(rowData);
      });

      tables.push({ rect: tblRect, colWidths, rowHeights, rows: matrix });
    });

    // 4. 提取所有原子富文本块
    const SKIP_CONTAINERS = new Set(['SVG', 'SCRIPT', 'STYLE', 'NOSCRIPT', 'ASIDE', 'TABLE', 'CANVAS', 'IMG', 'VIDEO']);
    const textBlocks = [];
    let markSeq = 0;

    const normalizeWs = (str, preservePre) => {
      if (preservePre) return str.replace(/\r\n/g, '\n');
      return str.replace(/[\t\f\r ]+/g, ' ').replace(/\s*\n\s*/g, ' ');
    };

    const collectRuns = (rootEl, preservePre) => {
      const runs = [];
      const walkRuns = (node) => {
        if (node.nodeType === Node.TEXT_NODE) {
          const raw = node.nodeValue || '';
          const text = normalizeWs(raw, preservePre);
          if (!text) return;
          const parentEl = node.parentElement || rootEl;
          const cs = window.getComputedStyle(parentEl);
          runs.push({
            text,
            fontFamily: cs.fontFamily,
            fontSizePx: parseFloat(cs.fontSize) || 16,
            bold: parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === 'bold',
            italic: cs.fontStyle === 'italic' || cs.fontStyle === 'oblique',
            underline: cs.textDecorationLine.includes('underline'),
            color: cs.color,
            letterSpacingPx: parseFloat(cs.letterSpacing) || 0,
          });
          return;
        }
        if (node.nodeType === Node.ELEMENT_NODE) {
          const el = node;
          const upTag = el.tagName.toUpperCase();
          if (upTag === 'BR') {
            runs.push({ breakLine: true });
            return;
          }
          if (el instanceof SVGElement || !isVisible(el) || SKIP_CONTAINERS.has(upTag)) return;
          for (const child of el.childNodes) walkRuns(child);
        }
      };
      walkRuns(rootEl);

      // 清理非 pre 模式下首尾及紧邻 <br> 的多余空格
      if (!preservePre && runs.length > 0) {
        for (let i = 0; i < runs.length; i += 1) {
          if (runs[i].text) {
            if (i === 0 || runs[i - 1]?.breakLine) runs[i].text = runs[i].text.replace(/^\s+/, '');
            if (i === runs.length - 1 || runs[i + 1]?.breakLine) runs[i].text = runs[i].text.replace(/\s+$/, '');
          }
        }
      }
      return runs.filter((r) => r.breakLine || (r.text && r.text.length > 0));
    };

    const canTreatAsAtomicTextBlock = (el) => {
      if (el instanceof SVGElement) return false;
      const cs = window.getComputedStyle(el);
      const childEls = Array.from(el.children).filter(isVisible);
      // Flex / Grid 容器若有多个子项（如左右两端对齐页脚、键值行），必须拆分为各自独立定位的文本块
      if (
        (cs.display === 'flex' || cs.display === 'inline-flex' || cs.display === 'grid' || cs.display === 'inline-grid') &&
        childEls.length >= 2
      ) {
        return false;
      }
      for (const ch of childEls) {
        if (ch instanceof SVGElement) return false;
        const chTag = ch.tagName.toUpperCase();
        if (SKIP_CONTAINERS.has(chTag)) return false;
        if (ch.hasAttribute('data-ppt-chart') || ch.getAttribute('data-visual-only') === 'true') return false;
        if (!INLINE_TEXT_TAGS.has(chTag)) return false;
        if (hasOwnVisualBox(ch)) return false;
        const chDisp = window.getComputedStyle(ch).display;
        if (chDisp === 'block' || chDisp === 'flex' || chDisp === 'grid' || chDisp === 'list-item') return false;
        if (!canTreatAsAtomicTextBlock(ch)) return false;
      }
      return true;
    };

    const recordAtomicElement = (el) => {
      const cs = window.getComputedStyle(el);
      const preservePre = cs.whiteSpace.startsWith('pre');
      const runs = collectRuns(el, preservePre);
      const plainText = runs.map((r) => (r.breakLine ? '\n' : r.text || '')).join('').trim();
      if (!plainText) return;

      const range = document.createRange();
      range.selectNodeContents(el);
      const inkRect = toRelRect(range.getBoundingClientRect());
      if (inkRect.width < 0.5 || inkRect.height < 0.5) return;

      const elRect = toRelRect(el.getBoundingClientRect());
      const bLeft = parseFloat(cs.borderLeftWidth) || 0;
      const bRight = parseFloat(cs.borderRightWidth) || 0;
      const bTop = parseFloat(cs.borderTopWidth) || 0;
      const bBottom = parseFloat(cs.borderBottomWidth) || 0;
      const pLeft = parseFloat(cs.paddingLeft) || 0;
      const pRight = parseFloat(cs.paddingRight) || 0;
      const pTop = parseFloat(cs.paddingTop) || 0;
      const pBottom = parseFloat(cs.paddingBottom) || 0;

      const contentBox = {
        x: elRect.x + bLeft + pLeft,
        y: elRect.y + bTop + pTop,
        width: Math.max(inkRect.width, elRect.width - bLeft - bRight - pLeft - pRight),
        height: Math.max(inkRect.height, elRect.height - bTop - bBottom - pTop - pBottom),
      };

      const fontSizePx = parseFloat(cs.fontSize) || 16;
      const lineHeightPx = parseFloat(cs.lineHeight) || fontSizePx * 1.38;
      const alignRaw = cs.textAlign;
      const align =
        alignRaw === 'center'
          ? 'center'
          : alignRaw === 'right' || alignRaw === 'end'
            ? 'right'
            : alignRaw === 'justify'
              ? 'justify'
              : 'left';

      // 处理 CSS ::before 伪元素生成的列表圆点或标签符号（若 list-style-type 存在）
      const isListItem = cs.display === 'list-item' && cs.listStyleType !== 'none' && cs.listStylePosition === 'outside';

      const id = `tb-${markSeq++}`;
      el.setAttribute('data-h2p-text-id', id);

      checkTextContrast(el, plainText, range.getBoundingClientRect(), runs.filter((r) => !r.breakLine));
      // 溢出画布检查（排除装饰元素）
      if (!el.closest('[data-decorative="true"], [aria-hidden="true"]')) {
        if (inkRect.bottom > 719 || inkRect.right > 1279 || inkRect.x < -2 || inkRect.y < -2) {
          preflightIssues.push({
            severity: 'error',
            code: 'slide-overflow', text: plainText.slice(0, 48),
            message: `Slide ${idx + 1} 文本 "${plainText.slice(0, 24)}" 超出 1280x720 安全画布 (rect: ${Math.round(inkRect.x)},${Math.round(inkRect.y)} -> ${Math.round(inkRect.right)},${Math.round(inkRect.bottom)})`,
          });
        }
      }

      // 计算祖先视觉容器（卡片/面板/条带等）内边界 + 同排右侧兄弟元素边界，防止文本框在 PowerPoint 中扩宽冲出卡片右边框
      let containerLeftPx = 4;
      let containerRightPx = 1276;
      let anc = el.parentElement;
      while (anc && anc !== slideEl) {
        const acs = window.getComputedStyle(anc);
        if (hasOwnVisualBox(anc) || acs.overflowX === 'hidden' || acs.overflowX === 'clip') {
          const ar = toRelRect(anc.getBoundingClientRect());
          const aLeft = ar.x + (parseFloat(acs.borderLeftWidth) || 0) + (parseFloat(acs.paddingLeft) || 0);
          const aRight = ar.right - (parseFloat(acs.borderRightWidth) || 0) - (parseFloat(acs.paddingRight) || 0);
          if (aRight > aLeft + 12) {
            containerLeftPx = Math.max(containerLeftPx, aLeft);
            containerRightPx = Math.min(containerRightPx, aRight);
          }
        }
        anc = anc.parentElement;
      }
      let maxRightPx = Math.min(1276, containerRightPx + 3);
      if (el.parentElement) {
        for (const sib of el.parentElement.children) {
          if (sib === el || !isVisible(sib)) continue;
          const sr = toRelRect(sib.getBoundingClientRect());
          const vOverlap = Math.min(elRect.bottom, sr.bottom) - Math.max(elRect.y, sr.y);
          if (vOverlap > 4 && sr.x >= elRect.right - 2) {
            maxRightPx = Math.min(maxRightPx, sr.x - 4);
          }
        }
      }

      // 提取超链接（支持 data-goto-slide="N"、a[href="#slide-N"] 页内跳页及外链）
      let hyperlink = null;
      const linkHost = el.closest('[data-goto-slide], a[href]');
      if (linkHost && slideEl.contains(linkHost)) {
        const gotoAttr = linkHost.getAttribute('data-goto-slide');
        const hrefAttr = linkHost.getAttribute('href') || '';
        const slideMatch = gotoAttr ? [null, gotoAttr] : hrefAttr.match(/^#slide-(\d+)$/i);
        if (slideMatch) {
          const targetSlide = parseInt(slideMatch[1], 10);
          if (Number.isFinite(targetSlide) && targetSlide >= 1 && targetSlide <= totalSlides) {
            hyperlink = {
              slide: targetSlide,
              tooltip: linkHost.getAttribute('title') || `跳转至第 ${targetSlide} 页`,
              keepNoUnderline: !runs.some((r) => r.underline),
            };
          }
        } else if (/^(https?:|mailto:)/i.test(hrefAttr)) {
          hyperlink = {
            url: hrefAttr,
            tooltip: linkHost.getAttribute('title') || hrefAttr,
            keepNoUnderline: !runs.some((r) => r.underline),
          };
        }
      }

      textBlocks.push({
        id,
        objectName: `ss-s${idx + 1}-${id}`,
        plainText,
        runs,
        inkRect,
        contentBox,
        elRect,
        containerLeftPx,
        containerRightPx,
        maxRightPx,
        align,
        fontSizePx,
        lineHeightPx,
        fontFamily: cs.fontFamily,
        preservePre,
        isListItem,
        hyperlink,
        singleLine: !plainText.includes('\n') && inkRect.height <= lineHeightPx * 1.45,
        isCaption: Boolean(el.closest('.story-kicker, .story-foot, .stat-note, .tier-meta, .quote-author, figcaption, caption, small')),
      });
    };

    const walkDom = (el) => {
      if (!isVisible(el)) return;
      if (el instanceof SVGElement) return;
      const upTag = el.tagName.toUpperCase();
      if (SKIP_CONTAINERS.has(upTag)) return;
      if (el.hasAttribute('data-ppt-chart') || el.getAttribute('data-visual-only') === 'true') return;
      if (el.classList.contains('notes') || el.classList.contains('speaker-notes')) return;

      // 检查非装饰卡片容器自身是否超出 720px 底边
      if (!el.closest('[data-decorative="true"], [aria-hidden="true"]') && el !== slideEl && hasOwnVisualBox(el)) {
        const r = toRelRect(el.getBoundingClientRect());
        if (r.bottom > 722 || r.right > 1282 || r.x < -2 || r.y < -2) {
          preflightIssues.push({
            severity: 'error',
            code: 'container-overflow', text: (el.innerText || el.className || el.tagName).trim().slice(0, 48),
            message: `Slide ${idx + 1} 容器 (${el.tagName}.${el.className}) 超出 1280x720 边界 (bottom=${Math.round(r.bottom)}px, right=${Math.round(r.right)}px)`,
          });
        }
      }

      if (el !== slideEl && (el.innerText || '').trim().length > 0 && canTreatAsAtomicTextBlock(el)) {
        recordAtomicElement(el);
        return;
      }

      // 处理混合容器中的直接散装文本节点 + 子元素
      for (const child of el.childNodes) {
        if (child.nodeType === Node.TEXT_NODE) {
          const txt = normalizeWs(child.nodeValue || '', false).trim();
          if (txt) {
            const range = document.createRange();
            range.selectNodeContents(child);
            const r = toRelRect(range.getBoundingClientRect());
            if (r.width > 0.5 && r.height > 0.5) {
              const cs = window.getComputedStyle(el);
              const spanWrap = document.createElement('span');
              spanWrap.setAttribute('data-h2p-temp-wrap', '1');
              child.parentNode.insertBefore(spanWrap, child);
              spanWrap.appendChild(child);
              recordAtomicElement(spanWrap);
            }
          }
        } else if (child.nodeType === Node.ELEMENT_NODE) {
          walkDom(child);
        }
      }
    };

    walkDom(slideEl);
    for (const cell of slideEl.querySelectorAll('table:not([data-visual-only="true"]) td, table:not([data-visual-only="true"]) th')) {
      if (isVisible(cell)) checkTextContrast(cell, cell.innerText.trim(), cell.getBoundingClientRect(), [getComputedStyle(cell)]);
    }

    const totalChars =
      textBlocks.reduce((acc, b) => acc + b.plainText.replace(/\s+/g, '').length, 0) +
      tables.reduce((acc, t) => acc + t.rows.flat().reduce((s, c) => s + c.text.length, 0), 0);

    if (!notes) {
      preflightIssues.push({
        severity: 'warning',
        code: 'missing-notes',
        message: `Slide ${idx + 1} 未提供 data-notes 演讲备注。`,
      });
    }
    const containsVisual = slideEl.querySelector('svg[data-ppt-native], img, [data-optical-layers]') || slideEl.hasAttribute('data-optical');
    if (slideRole === 'content' && totalChars < 60 && !charts.length && !tables.length && !containsVisual) {
      issue('warning', 'low-density', '正文有效信息量偏少，请补充关键论据或数据。');
    }

    // 反暗墨青绿 (Petrol / Dark Teal) 全 DOM 树面积加权门禁 + 伪图表色条门禁 + 卡片空洞检查
    const parseRgbTuple = (str) => {
      const m = String(str || '').match(/rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:[,/\s]+([\d.]+))?/i);
      if (!m) return null;
      const a = m[4] !== undefined ? Number(m[4]) : 1;
      if (a < 0.08) return null;
      return [Number(m[1]), Number(m[2]), Number(m[3])];
    };
    const hexToTuple = (hexStr) => {
      const h = hexStr.replace('#', '');
      const full = h.length === 3 ? h.split('').map((c) => c + c).join('') : h.slice(0, 6);
      return [parseInt(full.slice(0, 2), 16), parseInt(full.slice(2, 4), 16), parseInt(full.slice(4, 6), 16)];
    };
    const rgbToHsl = ([r255, g255, b255]) => {
      const r = r255 / 255;
      const g = g255 / 255;
      const b = b255 / 255;
      const max = Math.max(r, g, b);
      const min = Math.min(r, g, b);
      const d = max - min;
      const l = (max + min) / 2;
      if (d < 0.04) return { h: 0, s: 0, l };
      const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      let h = 0;
      if (max === r) h = ((g - b) / d) % 6;
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h = Math.round(h * 60);
      if (h < 0) h += 360;
      return { h, s, l };
    };
    const isPetrolTealTuple = (tuple) => {
      if (!tuple) return false;
      const { h, s, l } = rgbToHsl(tuple);
      if (s < 0.12) return false;
      // 放行鲜亮天蓝/电光蓝 (如 #0EA5E9, #38BDF8) 与鲜活翠绿 (h < 154)
      if (h >= 196 && s >= 0.72 && l >= 0.44) return false;
      return h >= 156 && h <= 204 && l >= 0.06 && l <= 0.46;
    };
    const isMintGrayTuple = (tuple) => {
      if (!tuple) return false;
      const { h, s, l } = rgbToHsl(tuple);
      return h >= 135 && h <= 198 && s >= 0.06 && s <= 0.42 && l >= 0.86 && l <= 0.98;
    };

    if (!allowPetrol) {
      let petrolArea = 0;
      let petrolCount = 0;
      const slideCs = window.getComputedStyle(slideEl);
      const slideBgTuple = parseRgbTuple(slideCs.backgroundColor);
      let hasMintCanvas = isMintGrayTuple(slideBgTuple);

      const allNodes = [slideEl, ...Array.from(slideEl.querySelectorAll('*'))];
      for (const node of allNodes) {
        if (!isVisible(node)) continue;
        const r = node.getBoundingClientRect();
        const area = Math.min(1280 * 720, r.width * r.height);
        if (area < 400) continue;
        const cs = window.getComputedStyle(node);
        const candidates = [];
        const bgT = parseRgbTuple(cs.backgroundColor);
        if (bgT) candidates.push(bgT);
        const bgImg = cs.backgroundImage || '';
        for (const hm of bgImg.matchAll(/#([0-9a-fA-F]{3,8})\b/g)) candidates.push(hexToTuple(hm[0]));
        for (const rm of bgImg.matchAll(/rgba?\([^)]+\)/gi)) {
          const rt = parseRgbTuple(rm[0]);
          if (rt) candidates.push(rt);
        }
        if (node instanceof SVGElement) {
          const fillAttr = node.getAttribute('fill');
          if (fillAttr && fillAttr.startsWith('#')) candidates.push(hexToTuple(fillAttr));
        }
        if (node === slideEl && candidates.some(isMintGrayTuple)) hasMintCanvas = true;
        if (candidates.some(isPetrolTealTuple)) {
          petrolArea += area;
          petrolCount += 1;
        }
      }

      if (petrolArea > 1280 * 720 * 0.06 || petrolCount >= 2 || (hasMintCanvas && petrolCount >= 1)) {
        preflightIssues.push({
          severity: 'error',
          code: 'banned-petrol-green-bias',
          message: `Slide ${idx + 1} 触发反暗墨青绿偏置拦截 (命中色块=${petrolCount}, 面积占比=${Math.round((petrolArea / (1280 * 720)) * 100)}%)！严禁使用沉闷石油绿/暗青绿 (#102E33/#0F3842/#0E625E/#146C68 配灰绿底)；请直接使用 data-theme="cobalt-pitch" (皇家钴蓝)、"academic-indigo"、"coral-editorial"、"burgundy-ivory" 或 "xuan-ink"（用户明确指定要墨绿色时方可传 --allow-petrol-green）。`,
        });
      }
    }

    // 拦截手搓简陋纯色窄条冒充数据图表 + 检查主卡片内部断层大白板
    if (slideRole === 'content') {
      if (charts.length === 0 && tables.length === 0) {
        const barLikeDivs = Array.from(slideEl.querySelectorAll('div, span')).filter((el) => {
          if (!isVisible(el) || el.children.length > 2) return false;
          const r = el.getBoundingClientRect();
          const cs = window.getComputedStyle(el);
          const bg = parseRgbTuple(cs.backgroundColor);
          if (!bg) return false;
          const isWhiteish = bg[0] > 242 && bg[1] > 242 && bg[2] > 242;
          return !isWhiteish && r.width >= 180 && r.height >= 16 && r.height <= 58 && (el.innerText || '').trim().length <= 18;
        });
        if (barLikeDivs.length >= 3) {
          // 检查是否有至少3条左边缘对齐但宽度不等，或完全等高堆叠的伪条形图
          const lefts = barLikeDivs.map((el) => Math.round(el.getBoundingClientRect().left));
          const alignedBars = lefts.filter((lx) => lefts.filter((x) => Math.abs(x - lx) <= 6).length >= 3);
          const emptyBars = barLikeDivs.filter((el) => (el.innerText || '').trim().length === 0);
          if (emptyBars.length >= 2 || (alignedBars.length >= 3 && totalChars < 130)) {
            preflightIssues.push({
              severity: 'error',
              code: 'fake-bar-chart-detected', text: (barLikeDivs[0].parentElement.innerText.trim() || barLikeDivs[0].outerHTML).slice(0, 64),
              message: `Slide ${idx + 1} 检测到使用简陋 <div> 色条冒充数据图表！请改用 <div data-ppt-chart='{...}'></div> 原生图表或 <table class="data-table"> 原生表格承载完整数据。`,
            });
          }
        }
      }

      // 检查大型卡片是否存在严重纵向空洞（排除刻意留白的杂志级分屏舞台与阶梯色卡）
      const bigCards = Array.from(slideEl.querySelectorAll('.card, div, article')).filter((el) => {
        if (!isVisible(el) || el === slideEl || el.classList.contains('slide-body')) return false;
        if (el.matches('.stage-dark, .stage-light, .tier-card, .split-stage')) return false;
        if (!hasOwnVisualBox(el)) return false;
        const r = el.getBoundingClientRect();
        return r.height >= 330 && r.width >= 360 && r.width <= 1200 && el.children.length >= 2;
      });
      for (const card of bigCards) {
        const cr = card.getBoundingClientRect();
        const cs = window.getComputedStyle(card);
        const availH = cr.height - (parseFloat(cs.paddingTop) || 0) - (parseFloat(cs.paddingBottom) || 0);
        const visKids = Array.from(card.children).filter(isVisible);
        const kidsH = visKids.reduce((sum, k) => sum + k.getBoundingClientRect().height, 0);
        if (availH > 280 && kidsH < availH * 0.48) {
          preflightIssues.push({
            severity: 'warning',
            code: 'card-vertical-void',
            message: `Slide ${idx + 1} 卡片内容纵向填充率仅 ${Math.round((kidsH / availH) * 100)}%（中间留出大片白板），建议增加分析维度、调整表格行高或补充指标说明。`,
          });
        }
      }
    }

    // 提取页面切换过渡模式、跨页 Morph 灵动元素与卡片级动画分层切片
    const slideTransitionAttr = (slideEl.getAttribute('data-transition') || '').trim().toLowerCase();

    // 1) 右上角激活导航胶囊自动升级为原生 !!morph-active-nav 灵动滑块
    let activeNavMorph = null;
    const activePillEl = slideEl.querySelector('.nav-pills .nav-pill.active:not([data-morph="none"])');
    if (activePillEl && isVisible(activePillEl)) {
      const pr = toRelRect(activePillEl.getBoundingClientRect());
      const pcs = window.getComputedStyle(activePillEl);
      activePillEl.setAttribute('data-h2p-morph-nav', '1');
      activeNavMorph = {
        rect: pr,
        bgColor: pcs.backgroundColor,
        borderColor: pcs.borderTopColor,
      };
    }

    // 2) 自定义跨页 Morph 元素 (如获奖 PPT 招牌圆环扩散门户 data-morph="portal-ring")
    const morphSlices = [];
    const morphEls = Array.from(slideEl.querySelectorAll('[data-morph]:not([data-morph="none"])')).filter(isVisible);
    morphEls.forEach((mel, mIdx) => {
      if (mel.closest('svg[data-ppt-native]')) return;
      const morphKey = mel.getAttribute('data-morph').trim();
      if (!morphKey) return;
      const r = toRelRect(mel.getBoundingClientRect());
      const bleed = 8;
      const cx = Math.max(0, Math.floor(r.x - bleed));
      const cy = Math.max(0, Math.floor(r.y - bleed));
      const cr = Math.min(1280, Math.ceil(r.right + bleed));
      const cb = Math.min(720, Math.ceil(r.bottom + bleed));
      if (cr - cx > 2 && cb - cy > 2) {
        const sliceId = `morph-${idx}-${mIdx}`;
        mel.setAttribute('data-h2p-slice-id', sliceId);
        morphSlices.push({
          sliceId,
          objectName: `ss-s${idx + 1}-morph-${mIdx}`,
          morphName: `!!morph-${morphKey}`,
          clipRect: { x: cx, y: cy, width: cr - cx, height: cb - cy },
        });
      }
    });

    // 3) 整卡级跳转透明点击热区 (如封面 KPI 卡片或目录卡挂载了 data-goto-slide="3")
    const clickHotspots = [];
    Array.from(slideEl.querySelectorAll('[data-goto-slide]')).filter(isVisible).forEach((hel, hIdx) => {
      if (hel.hasAttribute('data-h2p-text-id')) return; // 原子文本自身已带超链接，无需重复铺热区
      const targetSlide = parseInt(hel.getAttribute('data-goto-slide'), 10);
      if (!Number.isFinite(targetSlide) || targetSlide < 1 || targetSlide > totalSlides) return;
      const r = toRelRect(hel.getBoundingClientRect());
      if (r.width > 8 && r.height > 8) {
        clickHotspots.push({
          objectName: `ss-s${idx + 1}-hotspot-${hIdx}`,
          rect: r,
          slide: targetSlide,
          tooltip: hel.getAttribute('title') || `跳转至第 ${targetSlide} 页`,
        });
      }
    });

    // 4) 智能卡片分层切片 (Smart Card Slicing: 连圆角阴影带文字整体丝滑浮现，杜绝“底图先露空框”)
    const animSlices = [];
    if (animMode !== 'none' && slideTransitionAttr !== 'none') {
      const selector =
        slideRole === 'cover'
          ? '[data-anim]:not([data-anim="none"]), .card--glass:not([data-anim="none"])'
          : '.card:not([data-anim="none"]), .callout-banner:not([data-anim="none"]), [data-anim]:not([data-anim="none"])';
      const rawCandidates = Array.from(slideEl.querySelectorAll(selector)).filter((el) => {
        if (!isVisible(el) || el.hasAttribute('data-h2p-slice-id')) return false;
        if (el.classList.contains('cover-bleed-right')) return false;
        const r = el.getBoundingClientRect();
        return r.width >= 80 && r.height >= 36;
      });
      // 仅保留顶层动画容器（除非内层元素单独指定了 click 触发）
      const topCandidates = rawCandidates.filter(
        (el) =>
          el.getAttribute('data-anim-trigger') === 'click' ||
          !rawCandidates.some((other) => other !== el && other.contains(el))
      );
      // 按视觉阅读顺序（先上后下、同行先左后右）排序编排阶梯延迟
      topCandidates.sort((a, b) => {
        const ra = a.getBoundingClientRect();
        const rb = b.getBoundingClientRect();
        if (Math.abs(ra.top - rb.top) > 36) return ra.top - rb.top;
        return ra.left - rb.left;
      });

      topCandidates.forEach((cel, cIdx) => {
        const r = toRelRect(cel.getBoundingClientRect());
        const bleed = 14; // 保留卡片柔和阴影边缘，绝不一刀切平
        const cx = Math.max(0, Math.floor(r.x - bleed));
        const cy = Math.max(0, Math.floor(r.y - bleed));
        const cr = Math.min(1280, Math.ceil(r.right + bleed));
        const cb = Math.min(720, Math.ceil(r.bottom + bleed));
        if (cr - cx > 4 && cb - cy > 4) {
          const sliceId = `card-${idx}-${cIdx}`;
          cel.setAttribute('data-h2p-slice-id', sliceId);
          animSlices.push({
            sliceId,
            objectName: `ss-s${idx + 1}-card-${cIdx}`,
            boxRect: r,
            clipRect: { x: cx, y: cy, width: cr - cx, height: cb - cy },
            effect: cel.getAttribute('data-anim') || 'float-up',
            trigger: cel.getAttribute('data-anim-trigger') === 'click' ? 'click' : 'auto',
            customDelayMs: cel.hasAttribute('data-anim-delay') ? parseInt(cel.getAttribute('data-anim-delay'), 10) : null,
          });
        }
      });
    }

    const opticalMode = (slideEl.getAttribute('data-optical') || '').trim().toLowerCase();
    let optical = null;
    if (opticalMode) {
      const irisParts = (slideEl.getAttribute('data-iris-rect') || '').split(',').map((v) => parseFloat(v.trim()));
      const veilOp = (slideEl.getAttribute('data-optical-veil-opacity') || '').split(',').map((v) => parseInt(v.trim(), 10));
      let customLayers = null;
      const layerScript = slideEl.querySelector('script[data-optical-layers]');
      if (layerScript && layerScript.textContent.trim()) {
        try {
          customLayers = window.__slideStudioParseJson(layerScript.textContent);
        } catch (err) {
          preflightIssues.push({ severity: 'error', code: 'optical-layers-json', message: `Slide ${idx + 1} data-optical-layers JSON 解析失败：${err.message}` });
        }
      }
      const explicitCanvas = (slideEl.getAttribute('data-optical-canvas') || '').trim();
      let inferredCanvas = null;
      if (!explicitCanvas && opticalMode === 'custom') {
        const bgStr = getComputedStyle(slideEl).backgroundColor || '';
        const m = bgStr.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)/i);
        if (m && (m[4] === undefined || parseFloat(m[4]) > 0.05)) {
          inferredCanvas = [m[1], m[2], m[3]].map((v) => Math.max(0, Math.min(255, parseInt(v, 10))).toString(16).padStart(2, '0')).join('').toUpperCase();
        }
      }
      optical = {
        mode: opticalMode,
        layers: customLayers,
        durationMs: parseInt(slideEl.getAttribute('data-transition-dur') || '1050', 10) || 1050,
        index: parseFloat(slideEl.getAttribute('data-optical-index') || '0') || 0,
        labels: (slideEl.getAttribute('data-optical-labels') || '').split('|').map((s) => s.trim()).filter(Boolean),
        bgSrc: (slideEl.getAttribute('data-optical-bg') || '').trim() || null,
        lensSrc: (slideEl.getAttribute('data-optical-lens') || '').trim() || null,
        veilColor: (slideEl.getAttribute('data-optical-veil') || '').trim() || null,
        veilSide: (slideEl.getAttribute('data-optical-veil-side') || '').trim() || null,
        veilMax: Number.isFinite(veilOp[0]) ? veilOp[0] : undefined,
        veilMid: Number.isFinite(veilOp[1]) ? veilOp[1] : undefined,
        veilMin: Number.isFinite(veilOp[2]) ? veilOp[2] : undefined,
        canvasColor: explicitCanvas || inferredCanvas || null,
        irisX: Number.isFinite(irisParts[0]) ? irisParts[0] : undefined,
        irisY: Number.isFinite(irisParts[1]) ? irisParts[1] : undefined,
        irisSize: Number.isFinite(irisParts[2]) ? irisParts[2] : undefined,
        irisRot: parseFloat(slideEl.getAttribute('data-iris-rot') || '0') || 0,
        ringStroke: (slideEl.getAttribute('data-iris-stroke') || '').trim() || null,
        ringFill: (slideEl.getAttribute('data-iris-fill') || '').trim() || null,
        prismFocus: parseInt(slideEl.getAttribute('data-prism-focus') || '0', 10) || 0,
        prismSide: (slideEl.getAttribute('data-prism-side') || '').trim() || 'left',
        panX: parseFloat(slideEl.getAttribute('data-pan-x') || '0') || 0,
        panY: parseFloat(slideEl.getAttribute('data-pan-y') || '-20'),
        panWidth: parseFloat(slideEl.getAttribute('data-pan-width') || '1960') || 1960,
        panHeight: parseFloat(slideEl.getAttribute('data-pan-height') || '760') || 760,
      };
    }

    return {
      optical,
      slideIndex: idx,
      slideRole,
      slideTransitionAttr,
      notes,
      totalChars,
      charts,
      tables,
      textBlocks,
      activeNavMorph,
      morphSlices,
      animSlices,
      clickHotspots,
      preflightIssues,
    };
  }, { idx: slideIndex, allowPetrol: allowPetrolGreen, animMode: animateMode, chartTypes: Object.keys(CHART_TYPES) });
}

/**
 * 单独截取某张卡片或 Morph 元素的 2x 纯透明背景视觉切片（保留自身圆角、渐变、毛玻璃、阴影与内部 SVG，剔除文字与外部背景）
 */
async function captureIsolatedSlice(page, slideIndex, sliceId, clipRect) {
  await page.evaluate(({ idx, sid }) => {
    const slideEl = Array.from(document.querySelectorAll('section.slide, .slide'))[idx];
    const target = slideEl.querySelector(`[data-h2p-slice-id="${sid}"]`);
    if (!target) return;

    // 标记从 slideEl 到 target 的直系祖先链
    document.querySelectorAll('[data-h2p-slice-anc]').forEach((el) => el.removeAttribute('data-h2p-slice-anc'));
    let cur = target.parentElement;
    while (cur && cur !== document.body) {
      cur.setAttribute('data-h2p-slice-anc', '1');
      cur = cur.parentElement;
    }
    target.setAttribute('data-h2p-slice-focus', '1');

    let st = document.getElementById('__h2p_slice_isolation');
    if (!st) {
      st = document.createElement('style');
      st.id = '__h2p_slice_isolation';
      document.head.appendChild(st);
    }
    st.textContent = `
      html, body, [data-h2p-active="1"], [data-h2p-slice-anc="1"] {
        background: transparent !important;
        background-image: none !important;
        border-color: transparent !important;
        box-shadow: none !important;
      }
      [data-h2p-active="1"] *:not([data-h2p-slice-anc="1"]):not([data-h2p-slice-focus="1"]):not([data-h2p-slice-focus="1"] *) {
        visibility: hidden !important;
      }
      [data-h2p-active="1"]::before, [data-h2p-active="1"]::after,
      [data-h2p-slice-anc="1"]::before, [data-h2p-slice-anc="1"]::after {
        display: none !important;
      }
      [data-h2p-text-id], [data-h2p-text-id] *,
      [data-h2p-text-id]::before, [data-h2p-text-id]::after {
        color: transparent !important;
        -webkit-text-fill-color: transparent !important;
        text-shadow: none !important;
        text-decoration-color: transparent !important;
      }
      [data-h2p-native-svg] { opacity: 0 !important; }
      [data-h2p-table-id], [data-h2p-chart-id] {
        visibility: hidden !important;
      }
    `;
  }, { idx: slideIndex, sid: sliceId });

  const pngBytes = await page.screenshot({
    type: 'png',
    omitBackground: true,
    clip: clipRect,
  });

  await page.evaluate(() => {
    document.getElementById('__h2p_slice_isolation')?.remove();
    document.querySelectorAll('[data-h2p-slice-anc]').forEach((el) => el.removeAttribute('data-h2p-slice-anc'));
    document.querySelectorAll('[data-h2p-slice-focus]').forEach((el) => el.removeAttribute('data-h2p-slice-focus'));
  });

  return `data:image/png;base64,${pngBytes.toString('base64')}`;
}

/**
 * 在截取 2x 视觉底衬前隐藏前景文字、原生表格/图表占位及已独立切片的动画卡片/Morph图层
 */
async function hideForegroundForBackdrop(page, slideIndex) {
  await page.evaluate((idx) => {
    const slideEl = Array.from(document.querySelectorAll('section.slide, .slide'))[idx];
    let styleTag = document.getElementById('__h2p_backdrop_mask');
    if (!styleTag) {
      styleTag = document.createElement('style');
      styleTag.id = '__h2p_backdrop_mask';
      document.head.appendChild(styleTag);
    }
    styleTag.textContent = `
      [data-h2p-text-id], [data-h2p-text-id] * {
        color: transparent !important;
        -webkit-text-fill-color: transparent !important;
        text-shadow: none !important;
        text-decoration-color: transparent !important;
      }
      [data-h2p-text-id]::before, [data-h2p-text-id]::after {
        color: transparent !important;
      }
      [data-h2p-native-svg] { opacity: 0 !important; }
      [data-h2p-table-id], [data-h2p-chart-id], [data-h2p-slice-id] {
        visibility: hidden !important;
      }
      [data-h2p-morph-nav="1"] {
        background: var(--surface, #FFFFFF) !important;
        border-color: var(--border, #DBEAFE) !important;
      }
    `;
    return Boolean(slideEl);
  }, slideIndex);
}

async function restoreForeground(page) {
  await page.evaluate(() => {
    const styleTag = document.getElementById('__h2p_backdrop_mask');
    if (styleTag) styleTag.remove();
  });
}

function compactCjkMixedSpaces(str) {
  if (!str || !/[\u4e00-\u9fff]/.test(str)) return str;
  // 消除中文/全角符号与数字/拉丁字母之间的盘古半角空格，防止 Skia / OpenXML 贪心断行器在空格处把后续整串汉字提前折到下一行
  return str
    .replace(/([\u4e00-\u9fff\u3000-\u303f\uff00-\uffef《（“‘【])[ \t\u00A0]+([A-Za-z0-9+\-<>≤≥≈¥$])/g, '$1$2')
    .replace(/([A-Za-z0-9+%°℃.,])[ \t\u00A0]+([\u4e00-\u9fff\u3000-\u303f\uff00-\uffef》）”’】])/g, '$1$2');
}

function splitCjkGraphemesWithKinsoku(text) {
  // 将开标点与后一字粘连、闭标点与前一字粘连，既实现多样式跨 Run 逐字自然流式折行，又彻底杜绝中文标点落行首/行尾
  const regex = /[（《“‘【]+[\u4e00-\u9fffA-Za-z0-9][，。、；：！？）》”’】%]*|[\u4e00-\u9fff][，。、；：！？）》”’】%]*|[A-Za-z0-9_.\-+:/]+[，。、；：！？）》”’】%]*|\s+|./gu;
  return text.match(regex) || [text];
}

function addExtractedTextBlock(pptSlide, block) {
  const {
    runs,
    inkRect,
    contentBox,
    containerLeftPx = 4,
    maxRightPx = SLIDE_W - 4,
    align,
    fontSizePx,
    lineHeightPx,
    fontFamily,
    singleLine,
    preservePre,
    isListItem,
  } = block;
  const baseFontFace = normalizeFontFace(fontFamily);
  const baseFontPt = pxToPt(fontSizePx);

  let xPx;
  let wPx;
  let listMarkerGapPx = 0;
  if (align === 'center') {
    const cx = inkRect.x + inkRect.width / 2;
    wPx = Math.max(contentBox.width, inkRect.width) + 20;
    xPx = cx - wPx / 2;
  } else if (align === 'right') {
    const rx = Math.min(maxRightPx, contentBox.x + contentBox.width);
    wPx = Math.max(contentBox.width, inkRect.width) + 14;
    xPx = Math.max(containerLeftPx, rx - wPx);
  } else {
    xPx = inkRect.x;
    if (isListItem) {
      const targetGap = Math.round(Math.max(12, Math.min(20, fontSizePx * 0.92)));
      const availableLeft = Math.max(0, inkRect.x - Math.max(4, containerLeftPx - 2));
      listMarkerGapPx = availableLeft >= 8 ? Math.min(targetGap, availableLeft) : 0;
      xPx = inkRect.x - listMarkerGapPx;
    }
    const extraW = preservePre ? 24 : singleLine ? 14 : 6;
    const contentAvailW = contentBox.width - (inkRect.x - contentBox.x);
    const desiredW = Math.max(contentAvailW, inkRect.width) + listMarkerGapPx + extraW;
    const hardMaxW = Math.max(16, Math.min(maxRightPx, SLIDE_W - 4) - xPx);
    wPx = Math.min(hardMaxW, Math.max(inkRect.width + listMarkerGapPx + 2, desiredW));
  }

  let yPx;
  let hPx;
  let valign;
  if (singleLine) {
    const cy = inkRect.y + inkRect.height / 2;
    hPx = Math.max(inkRect.height, fontSizePx * 1.32) + 8;
    yPx = cy - hPx / 2;
    valign = 'middle';
  } else {
    yPx = inkRect.y - 2;
    hPx = Math.max(inkRect.height, contentBox.height) + Math.max(12, fontSizePx * 0.65);
    valign = 'top';
  }

  // 先将跨 Run 紧跟在加粗/行内标签后的前导闭标点吸附到前一文本末尾，并清理多行跨 Run 中英边界半角空格
  const hasCjkInBlock = !preservePre && !singleLine && /[\u4e00-\u9fff]/.test(block.plainText || '');
  const normalizedRuns = runs.map((r) => ({
    ...r,
    text: r.text && hasCjkInBlock ? compactCjkMixedSpaces(r.text) : r.text,
  }));
  if (!preservePre && normalizedRuns.length > 1) {
    for (let i = 1; i < normalizedRuns.length; i += 1) {
      const prev = normalizedRuns[i - 1];
      const curr = normalizedRuns[i];
      if (prev.text && curr.text) {
        if (hasCjkInBlock) {
          if (/[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef《（“‘【][ \t]+$/.test(prev.text) && /^[A-Za-z0-9+\-<>≤≥≈¥$]/.test(curr.text)) {
            prev.text = prev.text.replace(/[ \t]+$/, '');
          } else if (/[A-Za-z0-9+%°℃][ \t]+$/.test(prev.text) && /^[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef》）”’】]/.test(curr.text)) {
            prev.text = prev.text.replace(/[ \t]+$/, '');
          }
          if (/[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef《（“‘【]$/.test(prev.text) && /^[ \t]+[A-Za-z0-9+\-<>≤≥≈¥$]/.test(curr.text)) {
            curr.text = curr.text.replace(/^[ \t]+/, '');
          } else if (/[A-Za-z0-9+%°℃]$/.test(prev.text) && /^[ \t]+[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef》）”’】]/.test(curr.text)) {
            curr.text = curr.text.replace(/^[ \t]+/, '');
          }
        }
        const leadPunct = curr.text.match(/^[，。、；：！？）》”’】]+/);
        if (leadPunct) {
          prev.text += leadPunct[0];
          curr.text = curr.text.slice(leadPunct[0].length);
        }
      }
    }
  }

  const hasMultiStyledInline =
    !preservePre && !singleLine && normalizedRuns.filter((r) => r.text && r.text.length > 0).length > 1;

  const pptRuns = [];
  for (const r of normalizedRuns) {
    if (r.breakLine) {
      pptRuns.push({ text: '', options: { breakLine: true } });
      continue;
    }
    if (!r.text) continue;
    const parsedColor = parseCssColor(r.color, '0F172A');
    const baseOpts = {
      fontFace: normalizeFontFace(r.fontFamily, baseFontFace),
      fontSize: pxToPt(r.fontSizePx || fontSizePx),
      bold: Boolean(r.bold),
      italic: Boolean(r.italic),
      color: parsedColor.hex,
    };
    if (parsedColor.transparency > 0 && parsedColor.transparency < 100) {
      baseOpts.transparency = parsedColor.transparency;
    }
    if (r.underline) baseOpts.underline = { style: 'sng' };
    if (block.hyperlink) {
      baseOpts.hyperlink = block.hyperlink.slide
        ? { slide: block.hyperlink.slide, tooltip: block.hyperlink.tooltip }
        : { url: block.hyperlink.url, tooltip: block.hyperlink.tooltip };
    }
    if (r.letterSpacingPx && Math.abs(r.letterSpacingPx) >= 0.4) {
      baseOpts.charSpacing = Number((r.letterSpacingPx * 0.75).toFixed(1));
    }
    if (preservePre && r.text.includes('\n')) {
      const lines = r.text.split('\n');
      lines.forEach((line, lIdx) => {
        pptRuns.push({
          text: line.length ? line : ' ',
          options: lIdx < lines.length - 1 ? { ...baseOpts, breakLine: true } : { ...baseOpts },
        });
      });
    } else if (hasMultiStyledInline && /[\u4e00-\u9fff]/.test(r.text)) {
      for (const token of splitCjkGraphemesWithKinsoku(r.text)) {
        pptRuns.push({ text: token, options: { ...baseOpts } });
      }
    } else {
      pptRuns.push({ text: r.text, options: baseOpts });
    }
  }

  if (isListItem && pptRuns.length > 0 && !pptRuns[0].options?.bullet) {
    const indentPt = listMarkerGapPx >= 8
      ? Number((listMarkerGapPx * 0.75).toFixed(1))
      : Number(Math.max(9, Math.min(13, baseFontPt * 0.85)).toFixed(1));
    pptRuns[0].options.bullet = { indent: indentPt };
  }

  const lineRatio = lineHeightPx / fontSizePx;
  const lineSpacingMultiple = singleLine
    ? undefined
    : Number(Math.min(1.65, Math.max(1.0, lineRatio / 1.14)).toFixed(2));

  const textOpts = {
    objectName: block.objectName,
    x: pxToIn(Math.max(0, xPx)),
    y: pxToIn(Math.max(0, yPx)),
    w: pxToIn(Math.max(16, wPx)),
    h: pxToIn(Math.max(12, hPx)),
    margin: 0,
    align,
    valign,
    fontFace: baseFontFace,
    fontSize: baseFontPt,
    wrap: !singleLine || wPx < SLIDE_W * 0.9,
  };
  if (lineSpacingMultiple) textOpts.lineSpacingMultiple = lineSpacingMultiple;

  pptSlide.addText(pptRuns, textOpts);
}

function addExtractedTable(pptSlide, tbl) {
  const { rect, colWidths, rowHeights, rows } = tbl;
  const pptRows = rows.map((row) =>
    row.map((cell) => {
      const textColor = parseCssColor(cell.color, '0F172A');
      const bgParsed = cell.bg ? parseCssColor(cell.bg, 'FFFFFF') : null;
      const borderArr = cell.borders.map((b) => {
        if (b.type === 'none') return { type: 'none' };
        const bc = parseCssColor(b.color, 'CBD5E1');
        return { type: b.type, pt: b.pt, color: bc.hex };
      });
      const cellOpts = {
        colspan: cell.colspan > 1 ? cell.colspan : undefined,
        rowspan: cell.rowspan > 1 ? cell.rowspan : undefined,
        color: textColor.hex,
        fontFace: normalizeFontFace(cell.fontFamily),
        fontSize: pxToPt(cell.fontSizePx),
        bold: cell.bold,
        align: cell.align,
        valign: cell.valign,
        margin: cell.paddingPx.map((p) => pxToPt(p)),
        border: borderArr,
      };
      if (bgParsed && bgParsed.alpha > 0.03) {
        cellOpts.fill = {
          color: bgParsed.hex,
          transparency: bgParsed.transparency,
        };
      }
      return { text: compactCjkMixedSpaces(cell.text), options: cellOpts };
    })
  );

  pptSlide.addTable(pptRows, {
    x: pxToIn(rect.x),
    y: pxToIn(rect.y),
    w: pxToIn(rect.width),
    colW: colWidths.length ? colWidths.map(pxToIn) : undefined,
    rowH: rowHeights.length ? rowHeights.map(pxToIn) : undefined,
    autoPage: false,
  });
}

function addExtractedChart(pres, pptSlide, chartItem) {
  const { rect, spec, fontFamily } = chartItem;
  const fontFace = normalizeFontFace(spec.fontFace || fontFamily);
  const chartType = pres.charts[CHART_TYPES[spec.type ?? 'bar']];
  const isRadial = chartType === pres.charts.DOUGHNUT || chartType === pres.charts.PIE;
  const categories = spec.categories || spec.labels || [];
  const rawSeries = spec.series || [];
  const chartData = rawSeries.map((s) => ({
    name: s.name || '系列',
    labels: categories,
    values: s.values || [],
  }));
  const sliceColors = (spec.colors || rawSeries[0]?.colors || [])
    .map((c) => (c ? parseCssColor(c).hex : null))
    .filter(Boolean);
  const seriesColors = rawSeries
    .map((s) => (s.color ? parseCssColor(s.color).hex : null))
    .filter(Boolean);
  const resolvedColors = sliceColors.length
    ? sliceColors
    : seriesColors.length
      ? seriesColors
      : ['2563EB', 'F59E0B', '0EA5E9', '8B5CF6', 'EC4899', '14B8A6'];

  const showLegend = spec.showLegend ?? (isRadial ? categories.length > 1 : rawSeries.length > 1);
  // 宽而矮的容器承载 4 项以上环形图时，自动采用右侧图例，避免底部多行图例挤压圆环并遮挡中心字
  const autoRightLegend =
    isRadial &&
    !spec.legendPos &&
    showLegend &&
    categories.length >= 4 &&
    rect.width >= rect.height * 1.35;
  const legendPos = spec.legendPos || (autoRightLegend ? 'r' : 'b');
  const adaptiveLegendPt =
    spec.legendFontSize ||
    (isRadial && showLegend && (rect.height < 235 || categories.length >= 4) ? 11 : 13);

  const opts = {
    x: pxToIn(rect.x),
    y: pxToIn(rect.y),
    w: pxToIn(rect.width),
    h: pxToIn(rect.height),
    objectName: chartItem.objectName,
    chartColors: resolvedColors,
    showTitle: Boolean(spec.title),
    title: spec.title || '',
    titleFontFace: fontFace,
    titleFontSize: spec.titleFontSize || 16,
    titleColor: spec.titleColor ? parseCssColor(spec.titleColor).hex : '141413',
    showLegend,
    legendPos,
    legendFontFace: fontFace,
    legendFontSize: adaptiveLegendPt,
    legendColor: spec.legendColor ? parseCssColor(spec.legendColor).hex : '334155',
    showValue: spec.showPercent ? false : (spec.showValue ?? true),
    showPercent: Boolean(spec.showPercent),
    dataLabelFontFace: fontFace,
    dataLabelFontSize: spec.dataLabelFontSize || (isRadial && rect.height < 210 ? 11 : 14),
    dataLabelFontBold: true,
    dataLabelColor: spec.dataLabelColor ? parseCssColor(spec.dataLabelColor).hex : '141413',
    catAxisLabelFontFace: fontFace,
    catAxisLabelFontSize: spec.catAxisLabelFontSize || 13,
    catAxisLabelColor: spec.catAxisLabelColor ? parseCssColor(spec.catAxisLabelColor).hex : '1E293B',
    valAxisLabelFontFace: fontFace,
    valAxisLabelFontSize: spec.valAxisLabelFontSize || 13,
    valAxisLabelColor: spec.valAxisLabelColor ? parseCssColor(spec.valAxisLabelColor).hex : '475569',
    valGridLine: { color: spec.gridColor ? parseCssColor(spec.gridColor).hex : 'E2E0D8', size: 0.5 },
    catGridLine: { style: 'none' },
  };

  if (spec.type === 'horizontalBar' || spec.barDir === 'bar') {
    opts.barDir = 'bar';
    opts.catAxisOrientation = spec.catAxisOrientation || 'maxMin';
  } else if (chartType === pres.charts.BAR) {
    opts.barDir = 'col';
  }
  if (spec.barGrouping) opts.barGrouping = spec.barGrouping;
  if (chartType === pres.charts.DOUGHNUT) opts.holeSize = spec.holeSize || 62;
  if (spec.dataLabelPosition) opts.dataLabelPosition = spec.dataLabelPosition;
  if (spec.lineSmooth !== undefined) opts.lineSmooth = Boolean(spec.lineSmooth);
  if (spec.dataLabelFormatCode) {
    opts.dataLabelFormatCode = spec.dataLabelFormatCode;
  } else if (!isRadial && opts.showValue && !opts.showPercent) {
    const allNums = rawSeries.flatMap((s) => (s.values || []).filter((v) => typeof v === 'number' && Number.isFinite(v)));
    const hasDecimal = allNums.some((v) => Math.abs(v - Math.round(v)) > 0.005);
    const suffix = typeof spec.valueSuffix === 'string' && spec.valueSuffix
      ? `"${spec.valueSuffix.replace(/"/g, '')}"`
      : '';
    if (hasDecimal || suffix) {
      opts.dataLabelFormatCode = `${hasDecimal ? '#,##0.0' : '#,##0'}${suffix}`;
    }
  }

  // 圆环图精确锁定 plotArea，避免多行图例把圆环推高后与 centerLabel 错位叠字
  let radialLayout = null;
  if (chartType === pres.charts.DOUGHNUT && spec.centerLabel) {
    const legFontPt = opts.legendFontSize || 13;
    let legendFrac = 0;
    if (showLegend && (legendPos === 'b' || legendPos === 't')) {
      const avgLabelUnits = categories.length
        ? categories.reduce((acc, c) => acc + [...String(c || '')].reduce((s, ch) => s + (/[\u4e00-\u9fff]/.test(ch) ? 1.0 : 0.6), 0), 0) / categories.length
        : 6;
      const itemW = Math.max(76, avgLabelUnits * (legFontPt / 0.75) * 1.08 + 34);
      const perRow = Math.max(1, Math.floor(Math.max(120, rect.width - 20) / itemW));
      const legendRows = Math.min(4, Math.ceil(Math.max(1, categories.length) / perRow));
      const estLegendPx = legendRows * Math.max(20, (legFontPt / 0.75) * 1.55) + 14;
      legendFrac = Math.min(0.46, Math.max(0.16, estLegendPx / Math.max(120, rect.height)));
    }
    const titleFrac = spec.title ? Math.min(0.18, 28 / Math.max(120, rect.height)) : 0.04;
    const plotTop = titleFrac + (showLegend && legendPos === 't' ? legendFrac : 0);
    const plotBottom = showLegend && legendPos === 'b' ? legendFrac : 0.05;
    const plotH = Math.max(0.42, 1 - plotTop - plotBottom);
    const plotW = showLegend && (legendPos === 'l' || legendPos === 'r') ? 0.48 : 0.90;
    const plotX = showLegend && legendPos === 'l' ? 0.48 : showLegend && legendPos === 'r' ? 0.03 : (1 - plotW) / 2;
    radialLayout = {
      x: Number(plotX.toFixed(3)),
      y: Number(plotTop.toFixed(3)),
      w: Number(plotW.toFixed(3)),
      h: Number(plotH.toFixed(3)),
    };
    opts.layout = radialLayout;
  }

  pptSlide.addChart(chartType, chartData, opts);

  // 原生圆环中心 KPI 标注框（严格对齐锁定后的 plotArea 几何中心，并按内洞直径动态夹紧字号）
  if (chartType === pres.charts.DOUGHNUT && spec.centerLabel && radialLayout) {
    const plotWPx = radialLayout.w * rect.width;
    const plotHPx = radialLayout.h * rect.height;
    const cx = rect.x + (radialLayout.x + radialLayout.w / 2) * rect.width;
    const cy = rect.y + (radialLayout.y + radialLayout.h / 2) * rect.height;
    const outerDiamPx = Math.min(plotWPx, plotHPx);
    const innerDiamPx = outerDiamPx * ((opts.holeSize || 62) / 100);
    const boxW = Math.max(48, Math.min(180, innerDiamPx * 0.92));
    const boxH = Math.max(36, Math.min(96, innerDiamPx * 0.86));

    const labelStr = String(spec.centerLabel);
    const labelUnits = [...labelStr].reduce((s, ch) => s + (/[\u4e00-\u9fff]/.test(ch) ? 1.0 : 0.62), 0);
    const maxMainByWidthPt = ((innerDiamPx * 0.82) / Math.max(1.5, labelUnits)) * 0.75;
    const maxMainByHeightPt = innerDiamPx * (spec.centerSubLabel ? 0.25 : 0.32) * 0.75;
    const mainFontPt = Number(Math.max(10, Math.min(spec.centerLabelSize || 20, maxMainByWidthPt, maxMainByHeightPt)).toFixed(1));

    const centerRuns = [
      {
        text: labelStr,
        options: {
          fontFace,
          fontSize: mainFontPt,
          bold: true,
          color: spec.centerLabelColor ? parseCssColor(spec.centerLabelColor).hex : resolvedColors[0] || '1E3A8A',
          breakLine: Boolean(spec.centerSubLabel),
        },
      },
    ];
    if (spec.centerSubLabel) {
      const subStr = String(spec.centerSubLabel);
      const subUnits = [...subStr].reduce((s, ch) => s + (/[\u4e00-\u9fff]/.test(ch) ? 1.0 : 0.6), 0);
      const maxSubByWidthPt = ((innerDiamPx * 0.86) / Math.max(2.0, subUnits)) * 0.75;
      const subFontPt = Number(Math.max(8.5, Math.min(spec.centerSubLabelSize || 13.5, mainFontPt * 0.62, maxSubByWidthPt)).toFixed(1));
      centerRuns.push({
        text: subStr,
        options: {
          fontFace,
          fontSize: subFontPt,
          bold: false,
          color: spec.legendColor ? parseCssColor(spec.legendColor).hex : '64748B',
        },
      });
    }
    const centerObjName = `${chartItem.objectName || 'ss-chart'}-center`;
    chartItem.centerObjectName = centerObjName;
    pptSlide.addText(centerRuns, {
      objectName: centerObjName,
      x: pxToIn(cx - boxW / 2),
      y: pxToIn(cy - boxH / 2),
      w: pxToIn(boxW),
      h: pxToIn(boxH),
      margin: 0,
      align: 'center',
      valign: 'middle',
      wrap: true,
    });
  }
}

function pointInBox(px, py, box) {
  return px >= box.x - 4 && px <= box.right + 4 && py >= box.y - 4 && py <= box.bottom + 4;
}

/**
 * 主转换与真机验证管线
 */
export async function convertHtmlToPptx({
  html = null,
  htmlPath = null,
  outputPptxPath,
  standaloneHtmlPath = null,
  previewDir,
  cols = 2,
  tileWidth = 600,
  allowPetrolGreen = false,
  animate = 'auto',
  cleanupSource = false,
  cwd = process.cwd(),
  signal = null,
} = {}) {
  signal?.throwIfAborted?.();
  if (!outputPptxPath) {
    throw new Error('缺少必填参数 outputPptxPath');
  }
  const absOut = expandUserPath(outputPptxPath, cwd);
  await fs.mkdir(path.dirname(absOut), { recursive: true });

  let tempSourceHtml = null;
  let tempSourceDir = null;
  try {
  let absHtml = htmlPath ? expandUserPath(htmlPath, cwd) : null;
  if (typeof html === 'string' && html.trim().length > 0) {
    if (!absHtml) {
      tempSourceDir = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-studio-source-'));
      tempSourceHtml = path.join(tempSourceDir, 'deck.html');
      // Preserve the inline API's resource base while isolating its generated source.
      if (!/<base\b/i.test(html)) {
        const base = `<base href="${pathToFileURL(path.dirname(absOut) + path.sep).href}">`;
        html = /<head\b[^>]*>/i.test(html) ? html.replace(/<head\b[^>]*>/i, '$&' + base) : base + html;
      }
      absHtml = tempSourceHtml;
    }
    await fs.mkdir(path.dirname(absHtml), { recursive: true });
    await fs.writeFile(absHtml, html, 'utf8');
  }
  if (!absHtml || !existsSync(absHtml)) {
    throw new Error(`未找到输入 HTML 文件（请传入 html 源码字符串或存在的 htmlPath）: ${absHtml || ''}`);
  }

  // 默认仅导出纯净 .pptx，不自动派生 -web.html（仅当显式传入非空 standaloneHtmlPath 字符串时才输出独立网页版）
  const resolvedStandalone =
    typeof standaloneHtmlPath === 'string' && standaloneHtmlPath.trim().length > 0
      ? expandUserPath(standaloneHtmlPath, cwd)
      : null;

  const previewKey = `${path.basename(absOut, path.extname(absOut))}-${createHash('sha1').update(absOut).digest('hex').slice(0, 8)}`;
  const absPreviewDir =
    typeof previewDir === 'string' && previewDir.trim().length > 0
      ? expandUserPath(previewDir, cwd)
      : path.join(os.tmpdir(), 'slide-studio-previews', previewKey);
  const animateMode = animate === false || animate === 'none' ? 'none' : 'auto';
  const skillAssetsDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', 'assets');
  const baseCssPath = path.join(skillAssetsDir, 'slide-base.css');
  const playerJsPath = path.join(skillAssetsDir, 'slide-player.js');
  const baseCssText = existsSync(baseCssPath) ? await fs.readFile(baseCssPath, 'utf8') : '';
  const playerJsText = existsSync(playerJsPath) ? await fs.readFile(playerJsPath, 'utf8') : '';

  const browserExe = resolveBrowserExecutable();
  const browser = await playwrightCore.chromium.launch({
    executablePath: browserExe,
    headless: true,
    args: ['--no-sandbox', '--disable-gpu', '--font-render-hinting=medium'],
  });
  const onAbort = () => {
    browser.close().catch(() => {});
  };
  signal?.addEventListener?.('abort', onAbort, { once: true });

  const allIssues = [];
  let slideSpecs = [];
  const backdrops = [];
  const fullSlidePreviewBytes = [];

  try {
    const page = await browser.newPage({
      viewport: { width: SLIDE_W, height: SLIDE_H }, deviceScaleFactor: 2,
    });
    // 支持 @slide-studio/slide-base.css 与 @slide-studio/slide-player.js 跨机器虚拟路径解析
    await page.route('**/*slide-base.css*', async (route) => {
      if (baseCssText) await route.fulfill({ status: 200, contentType: 'text/css', body: baseCssText });
      else await route.continue();
    });
    await page.route('**/*slide-player.js*', async (route) => {
      if (playerJsText) await route.fulfill({ status: 200, contentType: 'application/javascript', body: playerJsText });
      else await route.continue();
    });
    // 告知双栖网页播放器当前处于 PPTX 静态导出测量模式，禁止介入舞台缩放
    await page.addInitScript({ content: `window.__slideStudioParseJson = ${parseLooseJson.toString()};` });
    await page.addInitScript(() => {
      window.__H2P_EXPORT__ = true;
    });
    await page.goto(pathToFileURL(absHtml).href, { waitUntil: 'networkidle' });

    // 若页面声明了 data-theme 或使用了内置布局类但未显式引入 slide-base.css，自动作为最底层基础样式注入
    if (baseCssText) {
      await page.evaluate((cssContent) => {
        const hasThemeAttr = Boolean(document.querySelector('[data-theme], [data-world]'));
        const hasBaseClass = Boolean(document.querySelector('.slide-header, .slide-body, .data-table, .kpi-grid'));
        const rootVar = getComputedStyle(document.documentElement).getPropertyValue('--bg-canvas').trim();
        if ((hasThemeAttr || hasBaseClass) && !rootVar) {
          const st = document.createElement('style');
          st.id = '__h2p_base_theme_css';
          st.textContent = cssContent;
          document.head.insertBefore(st, document.head.firstChild);
        }
      }, baseCssText);
    }

    await page.evaluate(() => document.fonts.ready);

    const slideCount = await page.evaluate(() => document.querySelectorAll('section.slide, .slide').length);
    if (slideCount === 0) {
      throw new Error(`HTML 文件中未找到任何 <section class="slide"> 元素: ${absHtml}`);
    }

    for (let i = 0; i < slideCount; i += 1) {
      signal?.throwIfAborted?.();
      const spec = await extractSlideDomSpec(page, i, allowPetrolGreen, animateMode);
      const vectors = await page.evaluate(collectNativeSvg, i);
      spec.nativeSvg = vectors.objects;
      spec.preflightIssues.push(...vectors.issues);
      spec.preflightIssues.push(...projectionFindings(spec));
      const title = spec.textBlocks[0]?.plainText?.slice(0, 48) || `第 ${i + 1} 页`;
      for (const issue of spec.preflightIssues) {
        issue.page = i + 1;
        issue.text ||= issue.message.match(/[“"]([^”"]+)[”"]/)?.[1] || title;
        if (issue.code.endsWith('overflow')) issue.message += ' 请缩短文字或调整对象的位置与尺寸。';
      }
      slideSpecs.push(spec);
      allIssues.push(...spec.preflightIssues);

      // 若存在错误则无需耗时截切片
      if (spec.preflightIssues.some((x) => x.severity === 'error')) {
        backdrops.push(null);
        continue;
      }

      // 在截取整页预览图前先将当前页的 [data-ppt-chart] 静态绘出，避免 contact-sheet 出现图表大白板
      if (spec.charts.length > 0 && playerJsText) {
        await page.evaluate(({ idx, scriptBody }) => {
          if (typeof window.__slideStudioRenderChartsStatic !== 'function') {
            const s = document.createElement('script');
            s.textContent = scriptBody;
            document.head.appendChild(s);
          }
          const slideEl = Array.from(document.querySelectorAll('section.slide, .slide'))[idx];
          if (slideEl && typeof window.__slideStudioRenderChartsStatic === 'function') {
            window.__slideStudioRenderChartsStatic(slideEl);
          }
        }, { idx: i, scriptBody: playerJsText });
      }

      const fullLoc = page.locator('section.slide, .slide').nth(i);
      fullSlidePreviewBytes.push(await fullLoc.screenshot({ type: 'png' }));

      for (const ms of spec.morphSlices) {
        ms.dataUri = await captureIsolatedSlice(page, i, ms.sliceId, ms.clipRect);
      }
      for (const as of spec.animSlices) {
        as.dataUri = await captureIsolatedSlice(page, i, as.sliceId, as.clipRect);
      }

      if (spec.optical) {
        const resolveImage = (ref) => {
          if (!ref || /^data:image\//i.test(ref)) return ref;
          return /^file:/i.test(ref) ? fileURLToPath(ref) : expandUserPath(ref, path.dirname(absHtml));
        };
        spec.optical.bgPath = resolveImage(spec.optical.bgSrc);
        spec.optical.lensPath = resolveImage(spec.optical.lensSrc);
        for (const layer of Array.isArray(spec.optical.layers) ? spec.optical.layers : []) {
          if (layer?.src) layer.imagePath = resolveImage(layer.src);
        }
        backdrops.push(null);
        continue;
      }
      await hideForegroundForBackdrop(page, i);
      const slideLocator = page.locator('section.slide, .slide').nth(i);
      const pngBytes = await slideLocator.screenshot({ type: 'png' });
      backdrops.push(`data:image/png;base64,${pngBytes.toString('base64')}`);
      await restoreForeground(page);
    }


    const errorCount = allIssues.filter((x) => x.severity === 'error').length;
    if (errorCount > 0) {
      return {
        ok: false, ...preflightSummary(slideSpecs),
        pptxPath: absOut,
        error_count: errorCount,
        warning_count: allIssues.filter((x) => x.severity === 'warning').length,
        issues: allIssues,
      };
    }

    if (resolvedStandalone) {
      const raw = await fs.readFile(absHtml, 'utf8');
      const bundled = await bundleStandaloneHtml(page, raw, absHtml, {
        css: baseCssText, cssPath: baseCssPath, player: `window.__slideStudioParseJson = ${parseLooseJson.toString()};\n${playerJsText}`,
      });
      await fs.mkdir(path.dirname(resolvedStandalone), { recursive: true });
      await fs.writeFile(resolvedStandalone, bundled, 'utf8');
    }

  // 组装原生可编辑 PPTX + 生成 OOXML 动效/Morph/超链接后处理清单
  const pres = new PptxGenJS();
  pres.layout = 'LAYOUT_WIDE';
  pres.author = 'Slide Studio (HTML2PPTX Hybrid Engine)';

  const postManifest = { slides: [] };

  for (let i = 0; i < slideSpecs.length; i += 1) {
    const spec = slideSpecs[i];
    const prevSpec = i > 0 ? slideSpecs[i - 1] : null;
    const pptSlide = pres.addSlide();

    const morphRenames = {};
    const cleanHyperlinkObjects = [];
    const animations = [];

    // 1. 铺设 2x 超清纯净底衬（已剥离独立动画卡片与 Morph 图层，绝无空框残影）
    if (backdrops[i]) pptSlide.addImage({
      objectName: `ss-s${i + 1}-backdrop`,
      data: backdrops[i],
      x: 0,
      y: 0,
      w: pxToIn(SLIDE_W),
      h: pxToIn(SLIDE_H),
    });

    // 2. 铺设跨页自定义 Morph 切片（如获奖 PPT 圆环展开门户 !!morph-portal-ring）
    for (const ms of spec.morphSlices) {
      pptSlide.addImage({
        objectName: ms.objectName,
        data: ms.dataUri,
        x: pxToIn(ms.clipRect.x),
        y: pxToIn(ms.clipRect.y),
        w: pxToIn(ms.clipRect.width),
        h: pxToIn(ms.clipRect.height),
      });
      morphRenames[ms.objectName] = ms.morphName;
    }

    // 3. 铺设右上角灵动岛激活章节胶囊底色块 (!!morph-active-nav，位于文字下层)
    if (spec.activeNavMorph) {
      const navObjName = `ss-s${i + 1}-active-nav`;
      const fillParsed = parseCssColor(spec.activeNavMorph.bgColor, '2563EB');
      const r = spec.activeNavMorph.rect;
      pptSlide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        objectName: navObjName,
        x: pxToIn(r.x),
        y: pxToIn(r.y),
        w: pxToIn(r.width),
        h: pxToIn(r.height),
        rectRadius: 0.9,
        fill: { color: fillParsed.hex, transparency: fillParsed.transparency },
        line: { color: fillParsed.hex, width: 0 },
      });
      morphRenames[navObjName] = '!!morph-active-nav';
    }

    // 4. 铺设智能分层动画卡片透明底切片 (带柔和阴影、边框与内部 SVG)
    for (const as of spec.animSlices) {
      pptSlide.addImage({
        objectName: as.objectName,
        data: as.dataUri,
        x: pxToIn(as.clipRect.x),
        y: pxToIn(as.clipRect.y),
        w: pxToIn(as.clipRect.width),
        h: pxToIn(as.clipRect.height),
      });
    }

    for (const item of spec.nativeSvg) addNativeSvgObject(pptSlide, item);

    // 5. 写入原生可编辑表格
    spec.tables.forEach((tbl, tIdx) => {
      tbl.slotName = `@table:${tIdx}`;
      addExtractedTable(pptSlide, tbl);
    });

    // 6. 写入原生可编辑数据图表（圆环图自动生成中心指标框）
    spec.charts.forEach((ch, cIdx) => {
      ch.slotName = `@chart:${cIdx}`;
      ch.objectName = `ss-s${i + 1}-chart-${cIdx}`;
      addExtractedChart(pres, pptSlide, ch);
    });

    // 7. 写入全部原生可编辑富文本框（含页内跳转/外链超链接）
    for (const tb of spec.textBlocks) {
      if (tb.hyperlink?.keepNoUnderline) {
        cleanHyperlinkObjects.push(tb.objectName);
      }
      addExtractedTextBlock(pptSlide, tb);
    }

    // 8. 铺设整卡级透明跳转热区
    for (const hs of spec.clickHotspots) {
      pptSlide.addShape(pres.shapes.RECTANGLE, {
        objectName: hs.objectName,
        x: pxToIn(hs.rect.x),
        y: pxToIn(hs.rect.y),
        w: pxToIn(hs.rect.width),
        h: pxToIn(hs.rect.height),
        fill: { color: 'FFFFFF', transparency: 100 },
        line: { color: 'FFFFFF', transparency: 100, width: 0 },
        hyperlink: { slide: hs.slide, tooltip: hs.tooltip },
      });
    }

    // 9. 决策页面空间镜头模式与切换过渡 (突破内置死板单一切换：采用无空档画外视差组合 Camera Rig Morph)
    const PX_TO_EMU = 9525; // 914400 EMU/in ÷ 96 px/in
    const RIG_PRESETS = ['bento-assemble', 'stagger-rise', 'parallax-slide'];
    const cameraRigGroups = [];
    let transition = { type: 'none', durationMs: 720 };
    let rigMode = null;

    if (animateMode !== 'none' && spec.slideTransitionAttr !== 'none') {
      const explicit = spec.slideTransitionAttr;
      if (i === 0) {
        transition = { type: explicit && ['fade', 'zoom', 'push', 'wipe'].includes(explicit) ? explicit : 'fade', durationMs: 650 };
      } else if (spec.optical) {
        transition = { type: ['zoom', 'push', 'wipe', 'fade'].includes(explicit) ? explicit : 'morph', durationMs: spec.optical.durationMs };
      } else if (['zoom', 'push', 'wipe', 'fade'].includes(explicit)) {
        transition = { type: explicit, durationMs: 700 };
      } else {
        // 默认及 bento-assemble / parallax-slide / stagger-rise / morph 均走零空档空间视差镜头
        rigMode = RIG_PRESETS.includes(explicit) ? explicit : RIG_PRESETS[(i - 1) % RIG_PRESETS.length];
        transition = { type: 'morph', durationMs: 780 };
      }
    }

    // 10. 编排空间视差卡片组 (Camera Rig) 与图表动态生长时间轴
    if (animateMode !== 'none' && spec.slideTransitionAttr !== 'none') {
      const animatedObjs = new Set();

      spec.animSlices.forEach((as, cardIdx) => {
        const innerTables = spec.tables.filter((t) =>
          pointInBox(t.rect.x + t.rect.width / 2, t.rect.y + t.rect.height / 2, as.boxRect)
        );
        const innerCharts = spec.charts.filter((c) =>
          pointInBox(c.rect.x + c.rect.width / 2, c.rect.y + c.rect.height / 2, as.boxRect)
        );
        const innerTexts = spec.textBlocks.filter((tb) =>
          pointInBox(tb.inkRect.x + tb.inkRect.width / 2, tb.inkRect.y + tb.inkRect.height / 2, as.boxRect)
        );

        // 在空间视差镜头页 (rigMode 启用且非点击触发) 中：
        // 将卡片底框与内部文字打包为 <p:grpSp>，并在上一页画布外侧预置不可见起始分身，
        // 彻底消灭传统入场动画在切换期间造成的 0.8s 空白屏空档！
        if (rigMode && i >= 1 && as.trigger !== 'click') {
          const clip = as.clipRect;
          const cx = as.boxRect.x + as.boxRect.width / 2;
          let dxPx = 0;
          let dyPx = 0;

          if (rigMode === 'bento-assemble') {
            if (as.boxRect.width < 860 && cx < 590) {
              dxPx = -(clip.x + clip.width + 70 + cardIdx * 40); // 从左侧画外磁吸滑入
            } else if (as.boxRect.width < 860 && cx >= 590) {
              dxPx = (SLIDE_W - clip.x) + 70 + cardIdx * 40; // 从右侧画外磁吸滑入
            } else {
              dyPx = (SLIDE_H - clip.y) + 65 + cardIdx * 35; // 全宽横幅从底部画外升起
            }
          } else if (rigMode === 'parallax-slide') {
            dxPx = (SLIDE_W - clip.x) + 80 + cardIdx * 210; // 多级景深差速从右侧追赶滑入
          } else {
            dyPx = (SLIDE_H - clip.y) + 65 + cardIdx * 135; // 瀑布流阶梯从底部升起
          }

          cameraRigGroups.push({
            groupName: `!!morph-rig-s${i + 1}-c${cardIdx}`,
            memberObjectNames: [as.objectName, ...innerTexts.map((tb) => tb.objectName)],
            dxEmu: Math.round(dxPx * PX_TO_EMU),
            dyEmu: Math.round(dyPx * PX_TO_EMU),
            scale: 1.0,
          });
          animatedObjs.add(as.objectName);
          innerTexts.forEach((tb) => animatedObjs.add(tb.objectName));

          // 无法打包进 grpSp 的原生表格在卡片飞入落位瞬间柔和淡入
          for (const tbl of innerTables) {
            animations.push({
              objectName: tbl.slotName,
              effect: 'fade',
              delayMs: 160,
              durationMs: 380,
              trigger: 'auto',
            });
            animatedObjs.add(tbl.slotName);
          }
        } else {
          // 封面页或显式非 Morph 页：保留页内微上浮入场
          const baseDelay = as.customDelayMs !== null && Number.isFinite(as.customDelayMs)
            ? as.customDelayMs
            : cardIdx * 120;
          const cardEffect = innerTables.length > 0 && as.effect === 'float-up' ? 'fade' : as.effect;
          animations.push({
            objectName: as.objectName,
            effect: cardEffect,
            delayMs: baseDelay,
            durationMs: 460,
            trigger: as.trigger,
          });
          animatedObjs.add(as.objectName);

          for (const tbl of innerTables) {
            animations.push({
              objectName: tbl.slotName,
              effect: 'fade',
              delayMs: baseDelay,
              durationMs: 460,
              trigger: as.trigger,
            });
            animatedObjs.add(tbl.slotName);
          }

          for (const tb of innerTexts) {
            animations.push({
              objectName: tb.objectName,
              effect: cardEffect,
              delayMs: baseDelay,
              durationMs: 460,
              trigger: as.trigger,
            });
            animatedObjs.add(tb.objectName);
          }
        }

        // 卡片内原生图表：在卡片滑入到位后触发 360° 轮辐旋转刷出 (wheel) 或条形生长 (wipe)
        const chartBaseDelay = rigMode ? 220 : cardIdx * 120 + 80;
        for (const ch of innerCharts) {
          const isRadial = ch.spec?.type === 'doughnut' || ch.spec?.type === 'pie';
          const isHoriz = ch.spec?.type === 'horizontalBar' || ch.spec?.barDir === 'bar';
          animations.push({
            objectName: ch.slotName,
            effect: isRadial ? 'wheel' : isHoriz ? 'wipe-right' : 'wipe-up',
            delayMs: chartBaseDelay,
            durationMs: isRadial ? 780 : 620,
            trigger: as.trigger,
          });
          animatedObjs.add(ch.slotName);
          if (ch.centerObjectName) {
            animations.push({
              objectName: ch.centerObjectName,
              effect: 'fade',
              delayMs: chartBaseDelay + 180,
              durationMs: 420,
              trigger: as.trigger,
            });
            animatedObjs.add(ch.centerObjectName);
          }
        }
      });

      // 未包含在切片卡片内的独立图表也自动挂载动态展开特效
      for (const ch of spec.charts) {
        if (animatedObjs.has(ch.slotName)) continue;
        const isRadial = ch.spec?.type === 'doughnut' || ch.spec?.type === 'pie';
        const isHoriz = ch.spec?.type === 'horizontalBar' || ch.spec?.barDir === 'bar';
        animations.push({
          objectName: ch.slotName,
          effect: isRadial ? 'wheel' : isHoriz ? 'wipe-right' : 'wipe-up',
          delayMs: 180,
          durationMs: isRadial ? 780 : 620,
          trigger: 'auto',
        });
        if (ch.centerObjectName) {
          animations.push({
            objectName: ch.centerObjectName,
            effect: 'fade',
            delayMs: 340,
            durationMs: 420,
            trigger: 'auto',
          });
        }
      }
    }

    // 11. 写入演讲备注
    if (spec.notes) {
      pptSlide.addNotes(spec.notes);
    }

    postManifest.slides.push({
      optical: spec.optical,
      transition,
      rigMode,
      morphRenames,
      cameraRigGroups,
      cleanHyperlinkObjects,
      animations,
    });
  }

    await fs.mkdir(path.dirname(absOut), { recursive: true });
    await pres.writeFile({ fileName: absOut });

    // 纯 Node + 浏览器原生 XML DOM 执行 OOXML 动效与避头尾后处理（零 Python 依赖）
    await runPureNodeOoxmlPostprocess(absOut, postManifest, page);
    const audit = await inspectPptx(absOut, page, slideSpecs);
    allIssues.push(...audit.issues);

    // 写出各页高清预览图并使用浏览器原生 Canvas 合成缩略图矩阵（零 C++ skia-canvas 编译依赖）
    await fs.mkdir(path.join(absPreviewDir, 'slides'), { recursive: true });
    const slideImages = [];
    const slideDataUrls = [];
    for (let i = 0; i < fullSlidePreviewBytes.length; i += 1) {
      const pngPath = path.join(absPreviewDir, 'slides', `slide-${String(i + 1).padStart(2, '0')}.png`);
      await fs.writeFile(pngPath, fullSlidePreviewBytes[i]);
      slideImages.push(pngPath);
      slideDataUrls.push(`data:image/png;base64,${fullSlidePreviewBytes[i].toString('base64')}`);
    }
    const contactSheetPath = path.join(absPreviewDir, 'contact-sheet.png');
    await buildContactSheetInPage(page, slideDataUrls, contactSheetPath, { cols, tileWidth });
    const ok = !allIssues.some((i) => i.severity === 'error');
    if (ok && !allIssues.some(i => i.severity === 'warning') && cleanupSource && absHtml && !tempSourceHtml && path.resolve(absHtml) !== path.resolve(absOut)) {
      await fs.rm(absHtml, { force: true });
    }

    return {
      ok,
      pages: audit.pages, morphMatches: audit.morphMatches,
      pptxPath: absOut,
      standaloneHtmlPath: resolvedStandalone,
      contactSheetPath,
      slideImages,
      slideCount: slideSpecs.length,
      editableStats: {
        textBlocks: slideSpecs.reduce((s, p) => s + p.textBlocks.length, 0),
        nativeSvgObjects: slideSpecs.reduce((s, p) => s + p.nativeSvg.length, 0),
        nativeTables: slideSpecs.reduce((s, p) => s + p.tables.length, 0),
        nativeCharts: slideSpecs.reduce((s, p) => s + p.charts.length, 0),
        hyperlinks: slideSpecs.reduce((s, p) => s + p.textBlocks.filter((t) => t.hyperlink).length + p.clickHotspots.length, 0),
        animatedCards: slideSpecs.reduce((s, p) => s + p.animSlices.length, 0),
        cameraRigGroups: postManifest.slides.reduce((s, p) => s + p.cameraRigGroups.length, 0),
        transitions: postManifest.slides.map((s) => (s.rigMode ? `morph:${s.rigMode}` : s.transition.type)),
      },
      error_count: allIssues.filter((i) => i.severity === 'error').length,
      warning_count: allIssues.filter((x) => x.severity === 'warning').length,
      issues: allIssues,
    };
  } finally {
    signal?.removeEventListener?.('abort', onAbort);
    await browser.close().catch(() => {});
    if (tempSourceHtml) await fs.rm(tempSourceHtml, { force: true });
  }
  } finally {
    if (tempSourceDir) await fs.rm(tempSourceDir, { recursive: true, force: true });
  }
}

async function cli() {
  const { values } = parseArgs({
    options: {
      html: { type: 'string' },
      out: { type: 'string' },
      'standalone-html': { type: 'string' },
      'preview-dir': { type: 'string' },
      cols: { type: 'string' },
      'tile-width': { type: 'string' },
      'allow-petrol-green': { type: 'boolean' },
      animate: { type: 'string' },
      'no-animate': { type: 'boolean' },
      'cleanup-source': { type: 'boolean' },
      help: { type: 'boolean' },
    },
    strict: true,
  });

  if (values.help || !values.html || !values.out) {
    console.log(
      '用法: node src/html2pptx-core.mjs --html <deck.html> --out <output.pptx> [--cleanup-source] [--preview-dir <dir>] [--standalone-html <web.html>] [--animate auto|none]'
    );
    if (!values.help) process.exitCode = 1;
    return;
  }

  const res = await convertHtmlToPptx({
    htmlPath: values.html,
    outputPptxPath: values.out,
    standaloneHtmlPath: values['standalone-html'] || null,
    previewDir: values['preview-dir'],
    cols: values.cols ? parseInt(values.cols, 10) : 2,
    tileWidth: values['tile-width'] ? parseInt(values['tile-width'], 10) : 600,
    allowPetrolGreen: Boolean(values['allow-petrol-green']),
    animate: values['no-animate'] ? 'none' : values.animate || 'auto',
    cleanupSource: Boolean(values['cleanup-source']),
  });

  console.log(JSON.stringify(res, null, 2));
  if (!res.ok) process.exitCode = 1;
}

if (import.meta.url === pathToFileURL(process.argv[1] || '').href) {
  cli().catch((err) => {
    console.error(err);
    process.exitCode = 1;
  });
}
