/**
 * Slide Studio Next-Gen Interactive Web Showcase Engine (60fps)
 * 彻底释放 HTML5 原生视觉与动态交互潜能：
 * 1. 导出模式 (?export=1 或 __H2P_EXPORT__) 下 100% 静默，零干扰原生 PPTX 像素测量；
 * 2. 浏览器放映模式下自动将 [data-ppt-chart] 实时渲染为高颜值 SVG 动态交互图表
 *    （圆环顺时针弹性描边展开 + 悬停放大详情、柱状/条形图阶梯生长、折线图路径描绘）；
 * 3. 内置 5 大次世代空间转场引擎（Bento 四向弹簧拼合 / 3D 透视舞台翻转 / 景深光学穿梭 / 流光斜切帷幕 / 点击源破壁展开），
 *    底部 HUD 支持实时一键切换转场风格、提词器浮窗 (N)、激光笔聚光灯 (L)、网格总览 (G) 与全屏 (F)；
 * 4. KPI 数字动态滚字递增 (Count-Up) + 卡片表面微光跟随反馈。
 */
(function () {
  if (typeof window === 'undefined') return;

  const TRANSITION_MODES = ['bento-spring', 'spatial-3d', 'depth-warp', 'liquid-diagonal', 'origin-expand'];
  const TRANSITION_LABELS = {
    'bento-spring': 'Bento 磁吸',
    'spatial-3d': '3D 舞台',
    'depth-warp': '景深穿梭',
    'liquid-diagonal': '流光斜切',
    'origin-expand': '焦点展开',
  };

  function parseChartJson(raw) {
    if (typeof window.__slideStudioParseJson === 'function') {
      return window.__slideStudioParseJson(raw);
    }
    return JSON.parse(raw || '{}');
  }

  function buildInteractiveChartSvg(container, staticMode = false) {
    let spec;
    try {
      spec = parseChartJson(container.getAttribute('data-ppt-chart') || '{}');
    } catch {
      return;
    }
    if (!spec || typeof spec !== 'object') return;
    const type = spec.type || 'bar';
    const categories = spec.categories || spec.labels || [];
    const series = Array.isArray(spec.series) && spec.series.length
      ? spec.series
      : (Array.isArray(spec.values) ? [{ name: spec.seriesName || spec.title || '数据', values: spec.values }] : []);
    if (!categories.length || !series.length) return;
    const palette = (spec.colors || series[0]?.colors || series.map((s) => s.color).filter(Boolean));
    const colors = palette.length ? palette : ['#2563EB', '#F59E0B', '#0EA5E9', '#8B5CF6', '#EC4899', '#14B8A6'];
    const suffix = spec.valueSuffix || (spec.showPercent ? '%' : '');
    const labelColor = spec.catAxisLabelColor || '#334155';
    const valueColor = spec.dataLabelColor || '#0F172A';
    const legendColor = spec.legendColor || '#334155';

    container.style.position = 'relative';
    container.style.display = 'flex';
    container.style.flexDirection = 'column';
    container.style.justifyContent = 'space-between';

    if (type === 'doughnut' || type === 'pie') {
      const vals = (series[0]?.values || []).map((v) => Math.max(0, Number(v) || 0));
      const sum = vals.reduce((a, b) => a + b, 0) || 1;
      const r = 74;
      const strokeW = type === 'pie' ? r : 28;
      const rad = type === 'pie' ? r / 2 : r;
      const circ = 2 * Math.PI * rad;
      let acc = 0;

      const slicesSvg = vals
        .map((val, i) => {
          const frac = val / sum;
          const dash = frac * circ;
          const offset = -acc * circ;
          acc += frac;
          const col = colors[i % colors.length];
          const pct = Math.round(frac * 100);
          const dashValue = staticMode ? `${dash.toFixed(2)} ${circ.toFixed(2)}` : `0 ${circ}`;
          return `<circle class="ss-svg-ring-seg" cx="110" cy="104" r="${rad}" fill="none" stroke="${col}"
            stroke-width="${strokeW}" stroke-dasharray="${dashValue}" data-target-dash="${dash.toFixed(2)} ${circ.toFixed(2)}"
            stroke-dashoffset="${offset.toFixed(2)}" transform="rotate(-90 110 104)"
            style="${staticMode ? '' : `transition: stroke-dasharray 0.9s cubic-bezier(0.22, 1, 0.36, 1) ${i * 110}ms, filter 0.2s ease; `}cursor:pointer;">
            <title>${categories[i] || ''}: ${val} (${pct}%)</title>
          </circle>`;
        })
        .join('');

      const centerHtml =
        type === 'doughnut' && spec.centerLabel
          ? `<div style="position:absolute; inset:0; display:flex; flex-direction:column; align-items:center; justify-content:center; pointer-events:none; text-align:center;">
               <span class="kpi-val" style="font-size:${Math.min(24, spec.centerLabelSize || 22)}px; font-weight:800; color:${spec.centerLabelColor || colors[0]}; line-height:1.12;">${spec.centerLabel}</span>
               ${spec.centerSubLabel ? `<span style="font-size:11.5px; color:${legendColor}; opacity:0.8; margin-top:2px;">${spec.centerSubLabel}</span>` : ''}
             </div>`
          : '';

      const legendHtml =
        spec.showLegend !== false
          ? `<div style="display:flex; flex-wrap:wrap; justify-content:center; gap:6px 14px; font-size:12px; color:${legendColor}; padding-top:6px;">
              ${categories
                .map(
                  (cat, i) =>
                    `<span style="display:inline-flex; align-items:center; gap:5px;">
                      <i style="width:9px; height:9px; border-radius:3px; background:${colors[i % colors.length]}; display:inline-block;"></i>${cat}
                    </span>`
                )
                .join('')}
             </div>`
          : '';

      container.innerHTML = `
        <div style="position:relative; flex:1; min-height:0; display:flex; align-items:center; justify-content:center;">
          <svg viewBox="0 0 220 208" style="width:100%; height:100%; max-height:205px; overflow:visible;">${slicesSvg}</svg>
          ${centerHtml}
        </div>
        ${legendHtml}
      `;
      return;
    }

    if (type === 'horizontalBar' || spec.barDir === 'bar') {
      const vals = (series[0]?.values || []).map((v) => Number(v) || 0);
      const maxVal = Math.max(...vals, 1) * 1.12;
      const barCol = series[0]?.color || colors[0];
      const rowsHtml = categories
        .map((cat, i) => {
          const v = vals[i] ?? 0;
          const pct = Math.max(2, Math.min(100, (v / maxVal) * 100));
          const wStyle = staticMode ? `${pct.toFixed(1)}%` : '0%';
          return `
            <div style="display:grid; grid-template-columns: 148px 1fr 64px; align-items:center; gap:10px; font-size:13px;">
              <span style="color:${labelColor}; font-weight:600; text-align:right; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${cat}</span>
              <div style="height:22px; background:rgba(148,163,184,0.18); border-radius:5px; overflow:hidden; position:relative;">
                <div class="ss-svg-hbar" data-target-w="${pct.toFixed(1)}%" style="width:${wStyle}; height:100%; background:${barCol}; border-radius:5px; ${staticMode ? '' : `transition: width 0.78s cubic-bezier(0.16, 1, 0.3, 1) ${i * 95}ms;`}"></div>
              </div>
              <span class="kpi-val" style="font-size:13px; font-weight:800; color:${valueColor};">${v.toLocaleString()}${suffix}</span>
            </div>`;
        })
        .join('');
      container.innerHTML = `<div style="display:flex; flex-direction:column; justify-content:space-around; flex:1; gap:10px; padding:6px 4px;">${rowsHtml}</div>`;
      return;
    }

    // 纵向柱状图 / 多序列对比图兜底
    const maxV = Math.max(...series.flatMap((s) => s.values || [0]), 1) * 1.15;
    const colsHtml = categories
      .map((cat, cIdx) => {
        const bars = series
          .map((s, sIdx) => {
            const v = Number((s.values || [])[cIdx]) || 0;
            const hPct = Math.max(3, (v / maxV) * 100);
            const hStyle = staticMode ? `${hPct.toFixed(1)}%` : '0%';
            const col = s.color || colors[sIdx % colors.length];
            return `<div style="display:flex; flex-direction:column; align-items:center; justify-content:flex-end; height:100%; flex:1; max-width:46px;">
              <span style="font-size:12px; font-weight:700; color:${valueColor}; margin-bottom:4px;">${v.toLocaleString()}${suffix}</span>
              <div class="ss-svg-vbar" data-target-h="${hPct.toFixed(1)}%" style="width:100%; height:${hStyle}; background:${col}; border-radius:5px 5px 0 0; ${staticMode ? '' : `transition:height 0.75s cubic-bezier(0.16, 1, 0.3, 1) ${cIdx * 80}ms;`}"></div>
            </div>`;
          })
          .join('');
        return `<div style="display:flex; flex-direction:column; align-items:center; flex:1; height:100%;">
          <div style="display:flex; align-items:flex-end; justify-content:center; gap:6px; flex:1; width:100%; border-bottom:1px solid rgba(148,163,184,0.45); padding:0 6px;">${bars}</div>
          <span style="font-size:12.5px; color:${labelColor}; margin-top:6px; text-align:center;">${cat}</span>
        </div>`;
      })
      .join('');
    container.innerHTML = `<div style="display:flex; align-items:stretch; justify-content:space-around; gap:12px; flex:1; padding:10px 6px 4px;">${colsHtml}</div>`;
  }

  window.__slideStudioRenderChartsStatic = function (root) {
    const scope = root || document;
    scope.querySelectorAll('[data-ppt-chart]').forEach((el) => buildInteractiveChartSvg(el, true));
  };

  const params = new URLSearchParams(window.location.search || '');
  if (params.get('export') === '1' || window.__H2P_EXPORT__) return;

  function triggerChartAnimations(slideEl) {
    slideEl.querySelectorAll('.ss-svg-ring-seg').forEach((seg) => {
      seg.setAttribute('stroke-dasharray', '0 999');
      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          seg.setAttribute('stroke-dasharray', seg.getAttribute('data-target-dash'));
        });
      });
    });
    slideEl.querySelectorAll('.ss-svg-hbar').forEach((bar) => {
      bar.style.width = '0%';
      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          bar.style.width = bar.getAttribute('data-target-w');
        });
      });
    });
    slideEl.querySelectorAll('.ss-svg-vbar').forEach((bar) => {
      bar.style.height = '0%';
      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          bar.style.height = bar.getAttribute('data-target-h');
        });
      });
    });
  }

  function initPlayer() {
    const slides = Array.from(document.querySelectorAll('section.slide, .slide'));
    if (slides.length === 0) return;

    // 渲染所有 HTML 动态交互图表
    document.querySelectorAll('[data-ppt-chart]').forEach((el) => buildInteractiveChartSvg(el, false));

    const style = document.createElement('style');
    style.id = '__ss_player_style';
    style.textContent = `
      html.ss-play-mode, html.ss-play-mode body {
        margin: 0 !important; padding: 0 !important; width: 100vw; height: 100vh;
        overflow: hidden !important; background: radial-gradient(circle at 50% 20%, #111827 0%, #050811 100%) !important;
        user-select: none;
      }
      .ss-stage-wrap {
        position: fixed; inset: 0; display: flex; align-items: center; justify-content: center;
        perspective: 1800px;
      }
      .ss-stage {
        width: 1280px; height: 720px; position: relative; overflow: hidden;
        box-shadow: 0 32px 90px rgba(0,0,0,0.72), 0 0 0 1px rgba(255,255,255,0.08);
        border-radius: 8px; transform-origin: center center; transform-style: preserve-3d;
      }
      html.ss-play-mode section.slide, html.ss-play-mode .slide {
        position: absolute !important; left: 0 !important; top: 0 !important;
        margin: 0 !important; opacity: 0; pointer-events: none; z-index: 1;
        will-change: transform, opacity, clip-path, filter;
      }
      html.ss-play-mode .slide.ss-prev { opacity: 1; z-index: 2; pointer-events: none; }
      html.ss-play-mode .slide.ss-active { opacity: 1; z-index: 3; pointer-events: auto; }

      /* 1) 3D 舞台空间翻转 */
      @keyframes ss3dEnter {
        0% { opacity: 0; transform: perspective(1500px) translateX(22%) translateZ(-220px) rotateY(-14deg); }
        100% { opacity: 1; transform: perspective(1500px) translateX(0) translateZ(0) rotateY(0deg); }
      }
      @keyframes ss3dExit {
        0% { opacity: 1; transform: perspective(1500px) translateX(0) scale(1); filter: brightness(1); }
        100% { opacity: 0; transform: perspective(1500px) translateX(-16%) translateZ(-180px) rotateY(10deg); filter: brightness(0.6); }
      }
      .slide.ss-tr-spatial-3d { animation: ss3dEnter 0.68s cubic-bezier(0.16, 1, 0.3, 1) forwards; }
      .slide.ss-prev.ss-exit-spatial-3d { animation: ss3dExit 0.68s cubic-bezier(0.16, 1, 0.3, 1) forwards; }

      /* 2) 景深光学变焦穿梭 */
      @keyframes ssDepthEnter {
        0% { opacity: 0; transform: scale(0.86); filter: blur(10px); }
        100% { opacity: 1; transform: scale(1); filter: blur(0px); }
      }
      @keyframes ssDepthExit {
        0% { opacity: 1; transform: scale(1); filter: blur(0px); }
        100% { opacity: 0; transform: scale(1.16); filter: blur(12px); }
      }
      .slide.ss-tr-depth-warp { animation: ssDepthEnter 0.64s cubic-bezier(0.22, 1, 0.36, 1) forwards; }
      .slide.ss-prev.ss-exit-depth-warp { animation: ssDepthExit 0.6s cubic-bezier(0.22, 1, 0.36, 1) forwards; }

      /* 3) 流光斜切帷幕 (无任何残留虚线) */
      @keyframes ssLiquidWipe {
        0% { clip-path: polygon(100% 0, 100% 0, 100% 100%, 100% 100%); }
        50% { clip-path: polygon(32% 0, 100% 0, 100% 100%, 14% 100%); }
        100% { clip-path: polygon(0 0, 100% 0, 100% 100%, 0 100%); }
      }
      .slide.ss-tr-liquid-diagonal { animation: ssLiquidWipe 0.66s cubic-bezier(0.22, 1, 0.36, 1) forwards; }

      /* 4) 点击焦点破壁展开 */
      @keyframes ssOriginExpand {
        0% { clip-path: inset(var(--oy1, 40%) var(--ox2, 40%) var(--oy2, 40%) var(--ox1, 40%) round 24px); opacity: 0.4; }
        100% { clip-path: inset(0% 0% 0% 0% round 0px); opacity: 1; }
      }
      .slide.ss-tr-origin-expand { animation: ssOriginExpand 0.66s cubic-bezier(0.16, 1, 0.3, 1) forwards; }

      /* 5) Bento 四向物理弹簧磁吸拼合 */
      @keyframes ssFadeCanvas { 0% { opacity: 0; } 100% { opacity: 1; } }
      .slide.ss-tr-bento-spring { animation: ssFadeCanvas 0.36s ease forwards; }

      @keyframes ssFlyFromLeft   { 0% { opacity: 0; transform: translate3d(-56px, 12px, 0) scale(0.97); } 100% { opacity: 1; transform: translate3d(0,0,0) scale(1); } }
      @keyframes ssFlyFromRight  { 0% { opacity: 0; transform: translate3d(56px, 12px, 0) scale(0.97); } 100% { opacity: 1; transform: translate3d(0,0,0) scale(1); } }
      @keyframes ssFlyFromBottom { 0% { opacity: 0; transform: translate3d(0, 44px, 0) scale(0.98); } 100% { opacity: 1; transform: translate3d(0,0,0) scale(1); } }

      .ss-bento-left   { opacity: 0; animation: ssFlyFromLeft   0.62s cubic-bezier(0.16, 1, 0.3, 1) forwards; }
      .ss-bento-right  { opacity: 0; animation: ssFlyFromRight  0.62s cubic-bezier(0.16, 1, 0.3, 1) forwards; }
      .ss-bento-bottom { opacity: 0; animation: ssFlyFromBottom 0.58s cubic-bezier(0.16, 1, 0.3, 1) forwards; }

      [data-goto-slide], .nav-pill[data-goto-slide], a[href^="#slide-"] {
        cursor: pointer !important; transition: transform 0.2s ease, box-shadow 0.2s ease, filter 0.2s ease;
      }
      [data-goto-slide]:hover, a[href^="#slide-"]:hover {
        transform: translateY(-2px); filter: brightness(1.06);
      }

      /* HUD 悬浮控制坞 */
      .ss-hud {
        position: fixed; bottom: 16px; left: 50%; transform: translateX(-50%);
        background: rgba(15, 23, 42, 0.84); backdrop-filter: blur(16px);
        border: 1px solid rgba(255,255,255,0.16); border-radius: 999px;
        padding: 6px 14px; display: flex; align-items: center; gap: 10px;
        color: #F8FAFC; font: 12px/1 "Microsoft YaHei UI", sans-serif; z-index: 9999;
        transition: opacity 0.3s ease; box-shadow: 0 12px 32px rgba(0,0,0,0.5);
      }
      .ss-hud.ss-idle { opacity: 0.1; }
      .ss-hud:hover { opacity: 1 !important; }
      .ss-hud button {
        background: rgba(255,255,255,0.1); border: none; color: #F8FAFC;
        padding: 5px 10px; border-radius: 999px; cursor: pointer; font-size: 11.5px; white-space: nowrap;
      }
      .ss-hud button:hover, .ss-hud button.active { background: #2563EB; }
      .ss-progress { width: 84px; height: 4px; background: rgba(255,255,255,0.18); border-radius: 99px; overflow: hidden; }
      .ss-progress-bar { height: 100%; background: linear-gradient(90deg, #38BDF8, #2563EB); transition: width 0.35s ease; }

      .ss-notes-drawer {
        position: fixed; right: 22px; bottom: 64px; width: 390px; max-height: 280px; overflow-y: auto;
        background: rgba(15, 23, 42, 0.92); backdrop-filter: blur(16px); color: #E2E8F0;
        border: 1px solid rgba(148,163,184,0.28); border-radius: 14px; padding: 16px 18px;
        font: 13px/1.6 "Microsoft YaHei UI", sans-serif; z-index: 9998; display: none;
        box-shadow: 0 18px 42px rgba(0,0,0,0.55); white-space: pre-wrap;
      }
      .ss-notes-drawer.open { display: block; }

      .ss-grid-modal {
        position: fixed; inset: 0; background: rgba(7, 11, 20, 0.92); backdrop-filter: blur(18px);
        z-index: 9997; display: none; align-items: center; justify-content: center; padding: 48px;
      }
      .ss-grid-modal.open { display: flex; }
      .ss-laser {
        position: fixed; width: 18px; height: 18px; border-radius: 50%; pointer-events: none;
        background: radial-gradient(circle, #FFF 15%, #EF4444 55%, rgba(239,68,68,0) 100%);
        box-shadow: 0 0 18px 6px rgba(239, 68, 68, 0.75); transform: translate(-50%, -50%);
        z-index: 10000; display: none;
      }
    `;
    document.head.appendChild(style);
    document.documentElement.classList.add('ss-play-mode');

    const wrap = document.createElement('div');
    wrap.className = 'ss-stage-wrap';
    const stage = document.createElement('div');
    stage.className = 'ss-stage';
    slides.forEach((s) => stage.appendChild(s));
    wrap.appendChild(stage);
    document.body.appendChild(wrap);

    slides.forEach((s) => {
      const pills = Array.from(s.querySelectorAll('.nav-pills .nav-pill'));
      if (pills.length > 0 && pills.length <= slides.length - 1) {
        pills.forEach((pill, pIdx) => {
          if (!pill.hasAttribute('data-goto-slide')) {
            pill.setAttribute('data-goto-slide', String(pIdx + 2));
          }
        });
      }
    });

    let preferredMode = 'auto'; // auto alternates showcase effects per slide!

    const hud = document.createElement('div');
    hud.className = 'ss-hud';
    hud.innerHTML = `
      <button data-act="prev" title="上一页 (←)">◀</button>
      <span class="ss-counter">01 / ${String(slides.length).padStart(2, '0')}</span>
      <div class="ss-progress"><div class="ss-progress-bar"></div></div>
      <button data-act="next" title="下一页 (→ / Space)">▶</button>
      <button data-act="fx" title="点击切换转场特效模式">转场: 智能混编</button>
      <button data-act="notes" title="演讲提词器 (N)">提词器</button>
      <button data-act="laser" title="激光笔 (L)">激光笔</button>
      <button data-act="fs" title="全屏放映 (F)">全屏</button>
    `;
    document.body.appendChild(hud);

    const notesBox = document.createElement('div');
    notesBox.className = 'ss-notes-drawer';
    document.body.appendChild(notesBox);

    const laser = document.createElement('div');
    laser.className = 'ss-laser';
    document.body.appendChild(laser);

    let current = 0;
    let laserOn = false;
    let idleTimer = null;

    function fitStage() {
      const scale = Math.min((window.innerWidth - 20) / 1280, (window.innerHeight - 20) / 720);
      stage.style.transform = `scale(${Math.max(0.2, scale)})`;
    }
    window.addEventListener('resize', fitStage);
    fitStage();

    function animateCountUp(slideEl) {
      const vals = slideEl.querySelectorAll('.kpi-val, .cover-kpi-num, [data-countup]');
      vals.forEach((el) => {
        const orig = el.getAttribute('data-orig-text') || el.textContent;
        el.setAttribute('data-orig-text', orig);
        const m = orig.match(/^([^0-9]*)([\d,]+(?:\.\d+)?)(.*)$/);
        if (!m) return;
        const [, prefix, numStr, suffix] = m;
        // 跳过类似 8–10元/件 或 1.5–2.2万 这类区间字符串以免闪烁，保持原值或滚后半段
        if (suffix.startsWith('–') || suffix.startsWith('-')) return;
        const hasComma = numStr.includes(',');
        const decimals = (numStr.split('.')[1] || '').length;
        const target = parseFloat(numStr.replace(/,/g, ''));
        if (!Number.isFinite(target) || target <= 0) return;
        const t0 = performance.now();
        const dur = 680;
        function tick(now) {
          const p = Math.min(1, (now - t0) / dur);
          const eased = 1 - Math.pow(1 - p, 3);
          const cur = target * eased;
          let formatted = decimals > 0 ? cur.toFixed(decimals) : String(Math.round(cur));
          if (hasComma) formatted = Number(formatted).toLocaleString('en-US', { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
          el.textContent = `${prefix}${formatted}${suffix}`;
          if (p < 1) requestAnimationFrame(tick);
          else el.textContent = orig;
        }
        requestAnimationFrame(tick);
      });
    }

    function applyBentoVectors(slideEl) {
      const sr = stage.getBoundingClientRect();
      const scale = sr.width / 1280 || 1;
      const items = Array.from(
        slideEl.querySelectorAll('.card, .prod-card, .tier-card, .rada-card, .cover-kpi, .cover-right-card, .callout-banner')
      ).filter((el, _, arr) => !arr.some((other) => other !== el && other.contains(el)));

      items.forEach((el, idx) => {
        el.classList.remove('ss-bento-left', 'ss-bento-right', 'ss-bento-bottom');
        void el.offsetWidth;
        const r = el.getBoundingClientRect();
        const cx = (r.left + r.width / 2 - sr.left) / scale;
        const cy = (r.top + r.height / 2 - sr.top) / scale;
        const w = r.width / scale;
        let cls = 'ss-bento-bottom';
        if (w < 850 && cx < 560) cls = 'ss-bento-left';
        else if (w < 850 && cx >= 560) cls = 'ss-bento-right';
        else if (cy > 480) cls = 'ss-bento-bottom';
        el.style.animationDelay = `${Math.min(idx * 75, 380)}ms`;
        el.classList.add(cls);
      });
    }

    function clearTransitionClasses(s) {
      TRANSITION_MODES.forEach((m) => s.classList.remove(`ss-tr-${m}`, `ss-exit-${m}`));
    }

    function goTo(nextIdx, originEl) {
      const target = Math.max(0, Math.min(slides.length - 1, nextIdx));
      if (target === current && slides[current].classList.contains('ss-active')) return;
      const prevSlide = slides[current];
      const nextSlide = slides[target];

      slides.forEach((s) => {
        s.classList.remove('ss-prev', 'ss-active');
        clearTransitionClasses(s);
      });

      let chosenFx;
      if (originEl && preferredMode === 'auto') {
        chosenFx = 'origin-expand';
      } else if (preferredMode !== 'auto') {
        chosenFx = preferredMode;
      } else {
        const customWeb = nextSlide.getAttribute('data-web-transition');
        if (customWeb && TRANSITION_MODES.includes(customWeb)) chosenFx = customWeb;
        else {
          const cycle = ['depth-warp', 'bento-spring', 'spatial-3d', 'liquid-diagonal'];
          chosenFx = cycle[target % cycle.length];
        }
      }

      if (chosenFx === 'origin-expand' && originEl) {
        const sr = stage.getBoundingClientRect();
        const er = originEl.getBoundingClientRect();
        const x1 = Math.max(0, ((er.left - sr.left) / sr.width) * 100);
        const y1 = Math.max(0, ((er.top - sr.top) / sr.height) * 100);
        const x2 = Math.max(0, 100 - ((er.right - sr.left) / sr.width) * 100);
        const y2 = Math.max(0, 100 - ((er.bottom - sr.top) / sr.height) * 100);
        nextSlide.style.setProperty('--ox1', `${x1.toFixed(1)}%`);
        nextSlide.style.setProperty('--oy1', `${y1.toFixed(1)}%`);
        nextSlide.style.setProperty('--ox2', `${x2.toFixed(1)}%`);
        nextSlide.style.setProperty('--oy2', `${y2.toFixed(1)}%`);
      }

      if (prevSlide && prevSlide !== nextSlide) {
        prevSlide.classList.add('ss-prev', `ss-exit-${chosenFx}`);
      }
      nextSlide.classList.add('ss-active', `ss-tr-${chosenFx}`);

      current = target;
      applyBentoVectors(nextSlide);
      animateCountUp(nextSlide);
      triggerChartAnimations(nextSlide);

      hud.querySelector('.ss-counter').textContent = `${String(current + 1).padStart(2, '0')} / ${String(slides.length).padStart(2, '0')}`;
      hud.querySelector('.ss-progress-bar').style.width = `${((current + 1) / slides.length) * 100}%`;
      const noteText = nextSlide.getAttribute('data-notes') || '（本页暂无备注）';
      notesBox.textContent = `【第 ${current + 1} 页演讲提词】\n${noteText}`;
    }

    stage.addEventListener('click', (e) => {
      const jumpEl = e.target.closest('[data-goto-slide], a[href^="#slide-"]');
      if (jumpEl) {
        e.preventDefault();
        const raw = jumpEl.getAttribute('data-goto-slide') || (jumpEl.getAttribute('href') || '').replace('#slide-', '');
        const pageNum = parseInt(raw, 10);
        if (Number.isFinite(pageNum)) goTo(pageNum - 1, jumpEl);
      }
    });

    hud.addEventListener('click', (e) => {
      const btn = e.target.closest('button[data-act]');
      if (!btn) return;
      const act = btn.getAttribute('data-act');
      if (act === 'prev') goTo(current - 1);
      else if (act === 'next') goTo(current + 1);
      else if (act === 'fx') {
        const allChoices = ['auto', ...TRANSITION_MODES];
        const nextChoice = allChoices[(allChoices.indexOf(preferredMode) + 1) % allChoices.length];
        preferredMode = nextChoice;
        btn.textContent = `转场: ${nextChoice === 'auto' ? '智能混编' : TRANSITION_LABELS[nextChoice]}`;
      } else if (act === 'notes') {
        notesBox.classList.toggle('open');
        btn.classList.toggle('active', notesBox.classList.contains('open'));
      } else if (act === 'laser') {
        laserOn = !laserOn;
        laser.style.display = laserOn ? 'block' : 'none';
        btn.classList.toggle('active', laserOn);
      } else if (act === 'fs') {
        if (!document.fullscreenElement) document.documentElement.requestFullscreen?.();
        else document.exitFullscreen?.();
      }
    });

    window.addEventListener('keydown', (e) => {
      if (['ArrowRight', 'PageDown', ' '].includes(e.key)) { e.preventDefault(); goTo(current + 1); }
      else if (['ArrowLeft', 'PageUp'].includes(e.key)) { e.preventDefault(); goTo(current - 1); }
      else if (e.key === 'Home') goTo(0);
      else if (e.key === 'End') goTo(slides.length - 1);
      else if (e.key.toLowerCase() === 'n') hud.querySelector('[data-act="notes"]').click();
      else if (e.key.toLowerCase() === 'l') hud.querySelector('[data-act="laser"]').click();
      else if (e.key.toLowerCase() === 'f') hud.querySelector('[data-act="fs"]').click();
    });

    let wheelLock = 0;
    window.addEventListener('wheel', (e) => {
      if (e.target.closest('.ss-notes-drawer')) return;
      const now = Date.now();
      if (now - wheelLock < 420) return;
      if (Math.abs(e.deltaY) > 18) {
        wheelLock = now;
        goTo(current + (e.deltaY > 0 ? 1 : -1));
      }
    }, { passive: true });

    window.addEventListener('mousemove', (e) => {
      if (laserOn) {
        laser.style.left = `${e.clientX}px`;
        laser.style.top = `${e.clientY}px`;
      }
      hud.classList.remove('ss-idle');
      clearTimeout(idleTimer);
      idleTimer = setTimeout(() => hud.classList.add('ss-idle'), 2600);
    });

    goTo(0);
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', initPlayer);
  else initPlayer();
})();
