const worlds = {
  'editorial-print': {
    material: '品牌杂志：瓷白纸面、浓墨与钴蓝。以跨栏大标题开篇，后页用一张现场照片或一个核心数字。',
    example: '<section class="slide opening" data-notes="从现场的一次等候讲起，再解释记录方法。"><h1>从一张车票，<br>看见整段旅程</h1><p class="deck-lead">沿着乘车人的步行路线，记录每一次换乘。</p></section>',
  },
  'swiss-grid': {
    material: '工程与实验：暖灰、黑色粗体、信号橙。共享一条左对齐轴；图区与结论错位，让坐标、单位、测量口径清楚可读。',
    example: '<section class="slide opening" data-notes="交代输入规模、测量设备与重复次数。"><h1>一次请求<br>在哪里等待？</h1><p class="deck-lead">把端到端延迟拆到每个处理阶段。</p></section>',
  },
  'keynote-black': {
    material: '极简剧场：炭黑底、白色大字、少量琥珀色。聚焦一个实物、一束光或一个揭示结果的数字，留足暗场。',
    example: '<section class="slide opening" data-notes="先让观众观察明暗边界，再引入实验。"><h1>让阴影显形</h1><p class="deck-lead">改变光源的位置，观察同一物体的轮廓。</p></section>',
  },
  'museum-book': {
    material: '美术馆画册：宣纸、墨黑衬线、朱砂。标题如扉页题字，作品完整展示，作品名、年代、出处用一条题注。',
    example: '<section class="slide opening" data-notes="引导观众先看路径的转折，再看远处的框景。"><h1>庭院深处</h1><p class="deck-lead">循一条游线，读园林的开合。</p></section>',
  },
};

export function validateWorld(name) {
  if (!Object.hasOwn(worlds, name)) throw new Error('world 可选 ' + Object.keys(worlds).join('、') + '。');
  return name;
}

const transitions = {
  'orbital-dial': 'data-optical-index="0" data-optical-labels="起点|过程|验证|结论" data-optical-bg="./assets/scene.jpg" data-optical-veil="F6F4EF"',
  'aperture-iris': 'data-optical-bg="./assets/scene.jpg" data-optical-lens="./assets/detail.jpg" data-iris-rect="620,110,420" data-iris-rot="0" data-optical-veil="F5F1E8" data-optical-veil-side="left"',
  'parallax-prism': 'data-optical-bg="./assets/scene.jpg" data-prism-focus="0" data-prism-side="right" data-optical-canvas="0B0B0C"',
  'cinematic-pan': 'data-optical-bg="./assets/wide.jpg" data-pan-x="0" data-pan-width="1960" data-optical-veil="F6F4EF" data-optical-veil-side="left"',
  custom: null,
};

function transitionGuide(name) {
  if (!name) return '按物象选择运动：orbital-dial 适合章节旋转，aperture-iris 适合细节聚焦，parallax-prism 适合分面观察，cinematic-pan 适合长卷，custom 可自编斜幕或折扇。传 transition 获取该模式的单页片段。';
  if (!Object.hasOwn(transitions, name)) throw new Error('transition 可选 ' + Object.keys(transitions).join('、') + '。');
  if (name === 'custom') return [
    '同一块实体在相邻页使用相同 morph 名。第二页让 curtain.x 从 920 变为 1110，rot 从 -7 变为 0。导出名自动加 !!。',
    '<section class="slide opening" data-optical="custom" data-transition-dur="950">',
    '<script type="application/json" data-optical-layers>[{"kind":"shape","morph":"curtain","prst":"parallelogram","x":920,"y":-60,"w":520,"h":840,"rot":-7,"fill":"#1A4BFF","avMap":{"adj":18000},"shadowOpts":{"blur_pt":12,"dist_pt":4,"transparency_pct":85}}]</script>',
    '<h1>从现场出发</h1></section>',
    '图层可用 shape、image、gradient、label。图片使用 src、prst、roundAdj 定义裁切。x/y/w/h 使用画布像素，rot 使用角度。把正文放在自由几何以外的净空区。',
  ].join('\n');
  return '<section class="slide opening" data-optical="' + name + '" ' + transitions[name]
    + ' data-transition-dur="1050"><h1>本页结论</h1></section>\n'
    + '替换示例文件为实际图片；在相邻两页沿用此模式，改变 index、iris-rect、prism-focus 或 pan-x 中对应的参数。';
}

const chartGuide = [
  '图形必须可追溯到数据。把下列示例数值替换成实测值，在备注说明单位、样本及来源。',
  '<div style="width:760px;height:340px" data-ppt-chart=\'{"type":"horizontalBar","categories":["核心痛点","常规场景"],"series":[{"name":"占比","values":[75.4,24.6],"color":"#1948D4"}],"valueSuffix":"%","dataLabelFontSize":14,"catAxisLabelFontSize":13,"valAxisLabelFontSize":13}\'></div>',
  '圆环图支持 {"type":"doughnut","labels":["项A","项B"],"values":[72,28],"colors":["#1948D4","#D6D3CB"],"centerLabel":"72%","centerSubLabel":"核心占比"}，含多行图例时高度建议 >= 250px 或设 legendPos:"r"。暗底请显式设 dataLabelColor / catAxisLabelColor / legendColor。',
].join('\n');

const layoutGuide = [
  '避免连续页堆砌同类白底圆角框和冗长圆点列表，交替使用以下高定杂志版式（均已内置于 slide-base.css）：',
  '1) 左暗右亮破框对比页（适合痛点拆解/竞品对比）：',
  '<section class="slide story flush" data-notes="左暗场亮核心痛点数据，右纸面用三条横向对比带突出己方方案。"><div class="split-stage"><div class="stage-dark"><div><p class="story-kicker">核心痛点</p><p class="metric">75%</p><p>3,000 人中 2,250 人存在痛点</p></div><div><p><span class="accent-val">65%</span> 常规高频需求</p><p><span class="accent-val">30%</span> 复杂场景需定制</p></div></div><div class="stage-light"><h2>现有方案全部错位，新方案一次打通</h2><div class="compare-stack"><div class="compare-row"><div><h3>旧方案 A</h3><p>门槛高、体验割裂</p></div><span class="compare-val">高成本</span></div><div class="compare-row compare-row--hero"><div><h3>我们的方案</h3><p>安全可控、即来即用、单次低门槛</p></div><span class="compare-val">¥59 / 次</span></div></div></div></div></section>',
  '2) 三阶质感递进色卡（白 → 暖灰 → 炭黑，适合三阶段路线图/三层方案）：',
  '<section class="slide story" data-notes="三阶段逐层递增，最后一张炭黑卡锁定终态目标。"><h2>三阶段推进，用实单验证复制能力</h2><div class="tier-grid"><div class="tier-card tier-card--paper"><div><p class="tier-step">01 · 第 1–4 周</p><h3>快闪验证</h3><p>校园周边快闪，收回真实复购与问卷样本。</p></div><div><p class="tier-num">200+</p><p class="tier-meta">有效样本与种子用户</p></div></div><div class="tier-card tier-card--warm"><div><p class="tier-step">02 · 第 5–8 周</p><h3>首店跑通</h3><p>先开核心模块，验证单店月度盈亏平衡。</p></div><div><p class="tier-num">¥4 万</p><p class="tier-meta">单店月度经营盈余</p></div></div><div class="tier-card tier-card--ink"><div><p class="tier-step">03 · 第 9–12 周</p><h3>区域复制</h3><p>标准化 SOP 与团体渠道，扩店至 3–5 家。</p></div><div><p class="tier-num">500 万</p><p class="tier-meta">三年目标年营收</p></div></div></div></section>',
  '3) 无框落纸指标横带 + 拉页金句（适合市场规模/用户访谈）：',
  '<section class="slide story" data-notes="先引一句真实用户原话，再落三组核心数据。"><h2>市场规模与用户原声双重印证</h2><div class="quote-block"><p class="quote-text">“要是有一个安全、不被评判的地方能宣泄一下就好了。”</p><p class="quote-author">—— 校园深度访谈记录（2026.09）</p></div><div class="stat-band"><div class="stat-item"><p class="stat-val">2.72万亿</p><p class="stat-label">情绪经济大盘</p><p class="stat-note">2025E，CAGR 约 13.5%</p></div><div class="stat-item"><p class="stat-val">27%</p><p class="stat-label">心理服务年增速</p><p class="stat-note">轻量化线下供给稀缺</p></div><div class="stat-item"><p class="stat-val">4846万</p><p class="stat-label">高校在学规模</p><p class="stat-note">核心高密度首发客群</p></div></div></section>',
].join('\n');

const svgGuide = [
  '使用 svg[data-ppt-native]。节点有稳定 id，line 用 data-from、data-to 绑定节点；标签用 SVG text。',
  '<svg data-ppt-native width="720" height="260" viewBox="0 0 720 260" xmlns="http://www.w3.org/2000/svg">',
  '<rect id="source" x="30" y="80" width="220" height="90" fill="#EFEDE8"/><rect id="target" x="460" y="80" width="220" height="90" fill="#EFEDE8"/>',
  '<line x1="250" y1="125" x2="460" y2="125" data-from="source" data-from-port="right" data-to="target" data-to-port="left" stroke="#343432" stroke-width="3"/>',
  '<text x="140" y="134" text-anchor="middle" font-size="26" fill="#141413">数据入口</text><text x="570" y="134" text-anchor="middle" font-size="26" fill="#141413">校验队列</text></svg>',
].join('\n');

export function getGuide({ world, transition, section } = {}) {
  if (world !== undefined) validateWorld(world);
  const selected = section || (transition ? 'transition' : world ? 'world' : 'overview');
  switch (selected) {
    case 'overview':
      return [
        '每页 1280×720，只保留一个核心结论与 2–3 组硬证据；严禁连续页堆砌同类白底圆角框和密密麻麻圆点列表。正文 20–24px，题注至少 18px；把详尽论证放进 data-notes。',
        ...Object.entries(worlds).map(([key, info]) => key + ' — ' + info.material),
        '调用 draft(action="init",title,world) 自动在系统临时目录建草稿（不污染用户工作区），配图存入 <返回的draftDir>/assets/，再用 upsert_slide 逐页传 page 与 html，最后 render(draftDir,outputPptxPath,cleanupSource=true) 纯净导出唯一 .pptx。guide 的 section 可选 world、layouts、transition、chart、svg（强烈建议开工前调一次 layouts 获取高定杂志版式）。',
      ].join('\n');
    case 'world': {
      const key = validateWorld(world ?? 'editorial-print');
      return key + ' — ' + worlds[key].material + '\n' + worlds[key].example
        + '\n后续页面用 <section class="slide story">，交替选用高定杂志组件：.split-stage（左暗右亮对比）、.compare-stack（横向高亮对比带）、.tier-grid（白/暖灰/炭黑三阶卡）、.stat-band（无框落纸大数）、.media-split（实景图文）与 .quote-block（拉页金句）。调用 section:"layouts" 查看完整 HTML 片段。';
    }
    case 'layouts': return layoutGuide;
    case 'transition': return transitionGuide(transition);
    case 'chart': return chartGuide;
    case 'svg': return svgGuide;
    default: throw new Error('section 可选 overview、world、layouts、transition、chart、svg。');
  }
}
