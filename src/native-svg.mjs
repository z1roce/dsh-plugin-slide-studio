import { normalizeFontFace } from './browser-runtime.mjs';

// Playwright serializes this function into Chromium. The browser resolves the CSS cascade,
// SVG lengths, nested transforms, viewBox scaling and text bounds at the actual export size.
export function collectNativeSvg(slideIndex) {
  const slide = document.querySelectorAll('section.slide, .slide')[slideIndex];
  const origin = slide.getBoundingClientRect();
  const objects = [];
  const issues = [];
  const epsilon = 0.00001;
  const close = (a, b) => Math.abs(a - b) < epsilon;
  const fail = (message) => { throw new Error(message); };
  const bbox = (points) => {
    const x = Math.min(...points.map((p) => p.x));
    const y = Math.min(...points.map((p) => p.y));
    return { x, y, width: Math.max(...points.map((p) => p.x)) - x, height: Math.max(...points.map((p) => p.y)) - y };
  };
  const paint = (value, opacity) => {
    if (value === 'none' || value === 'transparent') return null;
    const match = /^rgba?\(([^)]+)\)$/.exec(value);
    if (!match) fail('不支持的颜色或颜料 ' + value + '，请用纯色。');
    const channels = match[1].split(/[, /]+/).map(Number);
    if (channels.length < 3 || !channels.every(Number.isFinite)) fail('颜色格式无效：' + value);
    return { color: channels.slice(0, 3).map((v) => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase(),
      transparency: Math.round(100 * (1 - opacity * (channels[3] ?? 1))) };
  };
  // Older Chromium versions do not expose SVGPathElement.getPathData. Parse the compact
  // number grammar and preserve original Bézier control points in DrawingML.
  function pathPoints(d, transform) {
    const tokenPattern = /[a-zA-Z]|[-+]?(?:\d*\.\d+|\d+\.?\d*)(?:[eE][-+]?\d+)?/g;
    if (!d || d.replace(tokenPattern, '').replace(/[\s,]/g, '')) fail('path 的 d 属性无效。');
    const tokens = d.match(tokenPattern) || [];
    let x = 0, y = 0, startX = 0, startY = 0, i = 0, command, previous, control;
    const result = [];
    const sizes = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2 };
    while (i < tokens.length) {
      if (/^[a-z]$/i.test(tokens[i])) command = tokens[i++];
      if (!command || (!result.length && command.toUpperCase() !== 'M')) fail('path 必须以 M/m 开始。');
      const type = command.toUpperCase();
      const relative = type !== command;
      if (type === 'Z') {
        result.push({ close: true });
        x = startX; y = startY; command = null; previous = 'Z'; continue;
      }
      const count = sizes[type];
      if (!count) fail('尚不支持 path 命令 ' + command + '，请改为直线或 Bézier 曲线。');
      const args = tokens.slice(i, i + count).map(Number);
      if (args.length !== count || !args.every(Number.isFinite)) fail('path 命令 ' + command + ' 的坐标无效。');
      i += count;
      const px = (k) => args[k] + (relative ? x : 0);
      const py = (k) => args[k] + (relative ? y : 0);
      const nextX = type === 'V' ? x : px(type === 'H' ? 0 : count - 2);
      const nextY = type === 'H' ? y : py(count - 1);
      const point = transform(nextX, nextY);
      if (type === 'M') {
        point.moveTo = true;
        startX = nextX; startY = nextY; command = relative ? 'l' : 'L';
      } else if (['C', 'S', 'Q', 'T'].includes(type)) {
        const cubic = type === 'C' || type === 'S';
        const smooth = type === 'S' || type === 'T';
        const reflect = smooth && (cubic ? ['C', 'S'] : ['Q', 'T']).includes(previous);
        const c1 = smooth ? { x: reflect ? 2*x-control.x : x, y: reflect ? 2*y-control.y : y } : { x: px(0), y: py(1) };
        const c2 = cubic ? { x: px(count-4), y: py(count-3) } : c1;
        point.controls = cubic ? [transform(c1.x, c1.y), transform(c2.x, c2.y)] : [transform(c1.x, c1.y)];
        control = c2;
      }
      result.push(point); x = nextX; y = nextY; previous = type;
    }
    return result;
  }
  function markerType(value, svg) {
    if (!value || value === 'none') return undefined;
    const ref = /#([^#)"']+)["']?\)$/.exec(value);
    const marker = ref && [...svg.querySelectorAll('defs marker')].find((node) => node.id === decodeURIComponent(ref[1]));
    if (!marker) fail('箭头 marker 引用无效：' + value);
    const declared = marker.getAttribute('data-ppt-arrow');
    if (!['triangle','arrow','stealth','diamond','oval'].includes(declared)) fail('marker #' + marker.id + ' 需要 data-ppt-arrow 指定 PowerPoint 箭头类型。');
    return declared;
  }
  const svgs = [...slide.querySelectorAll('svg[data-ppt-native]')];
  svgs.forEach((svg, svgIndex) => {
    const prefix = 'ss-s' + (slideIndex + 1) + '-svg' + (svgIndex + 1) + '-';
    const nodes = [];
    const ids = new Map();
    const sources = new Map();
    let source = svg;
    const sliceId = svg.closest('[data-h2p-slice-id]')?.getAttribute('data-h2p-slice-id');
    try {
      if (svg.parentElement.closest('svg')) fail('请将 data-ppt-native 标记在最外层 SVG。');
      if (svg.closest('table,[data-ppt-chart]')) fail('同一内容只能属于一个原生表格、图表或 SVG 容器。');
      if (svg.closest('aside.notes,.speaker-notes')) return;
      const svgBox = svg.getBoundingClientRect();
      if (!svgBox.width || !svgBox.height || getComputedStyle(svg).display === 'none') return;
      function visit(el) {
        source = el;
        const tag = el.localName;
        if (['defs','title','desc','metadata','style'].includes(tag)) return;
        const cs = getComputedStyle(el);
        if (cs.display === 'none' || cs.opacity === '0') return;
        if (cs.filter !== 'none' || cs.clipPath !== 'none' || cs.maskImage !== 'none' || cs.mixBlendMode !== 'normal') fail('滤镜、裁切、蒙版与混合模式需要视觉层。');
        if (el === svg || tag === 'g') {
          if (Number(cs.opacity) !== 1) fail('组透明度会改变重叠区域，请将透明度设置在单个图元。');
          if (el === svg && (cs.backgroundColor !== 'rgba(0, 0, 0, 0)' || cs.backgroundImage !== 'none' || cs.boxShadow !== 'none' || parseFloat(cs.borderTopWidth))) fail('请将 SVG 外框的背景、边框或阴影改成独立图元。');
          for (const child of el.children) visit(child);
          return;
        }
        if (cs.visibility !== 'visible') return;
        if (!['rect','circle','ellipse','line','polygon','polyline','path','text'].includes(tag)) fail('尚不支持 <' + tag + '>。');
        const m = el.getScreenCTM();
        if (!m) fail('无法取得坐标变换。');
        const transform = (x, y) => ({ x: m.a*x + m.c*y + m.e - origin.left, y: m.b*x + m.d*y + m.f - origin.top });
        const sx = Math.hypot(m.a,m.b), sy = Math.hypot(m.c,m.d);
        if (['rect','circle','ellipse','text'].includes(tag) && (!close(m.b,0) || !close(m.c,0) || m.a <= 0 || m.d <= 0)) fail('该图元支持平移和正向缩放，旋转或倾斜请改为 path。');
        const b = el.getBBox();
        const rect = bbox([transform(b.x,b.y), transform(b.x+b.width,b.y), transform(b.x,b.y+b.height), transform(b.x+b.width,b.y+b.height)]);
        if (cs.fillRule === 'evenodd' && ['path','polygon','polyline'].includes(tag)) fail('暂不支持 evenodd 填充规则。');
        const fill = paint(cs.fill, Number(cs.opacity)*Number(cs.fillOpacity));
        const stroke = paint(cs.stroke, Number(cs.opacity)*Number(cs.strokeOpacity));
        if (stroke && !close(sx,sy) && cs.vectorEffect !== 'non-scaling-stroke') fail('非等比变换的描边请使用 non-scaling-stroke。');
        const width = parseFloat(cs.strokeWidth) * (cs.vectorEffect === 'non-scaling-stroke' ? 1 : sx);
        if (stroke && cs.strokeDasharray !== 'none') fail('暂不支持 SVG 自定义虚线。');
        if (cs.markerMid !== 'none') fail('暂不支持 marker-mid。');
        const startArrow = markerType(cs.markerStart,svg), endArrow = markerType(cs.markerEnd,svg);
        if ((startArrow || endArrow) && !['line','polyline','path'].includes(tag)) fail('箭头需标记在 line、polyline 或 path 上。');
        const morphKey = el.getAttribute('data-morph')?.trim();
        const objectName = morphKey && morphKey !== 'none'
          ? `!!${morphKey}`
          : prefix + (nodes.length + 1) + (el.id ? '-' + el.id.replace(/[^a-zA-Z0-9_\-\u4e00-\u9fff]/g,'_') : '');
        const item = { objectName, kind: tag, rect, sliceId, fill, stroke, width, startArrow, endArrow };
        if (el.id) {
          if (ids.has(el.id)) fail('SVG 内 id 重复：' + el.id);
          ids.set(el.id,item);
        }
        if (tag === 'rect') {
          const radius = (value, length) => value === 'auto' ? null : value.endsWith('%') ? parseFloat(value)*length/100 : parseFloat(value);
          const rx = radius(cs.rx,svg.viewBox.baseVal.width || svgBox.width);
          const ry = radius(cs.ry,svg.viewBox.baseVal.height || svgBox.height);
          const horizontal = Math.min((rx ?? ry ?? 0)*sx, rect.width/2);
          const vertical = Math.min((ry ?? rx ?? 0)*sy, rect.height/2);
          if (!close(horizontal,vertical)) fail('椭圆圆角请改成 path，或为 rx/ry 指定等大的屏幕半径。');
          item.radius = horizontal;
        } else if (tag === 'line') {
          item.start = transform(el.x1.baseVal.value,el.y1.baseVal.value);
          item.end = transform(el.x2.baseVal.value,el.y2.baseVal.value);
          item.rect = bbox([item.start,item.end]);
          for (const side of ['from','to']) {
            const ref = el.getAttribute('data-' + side);
            const port = el.getAttribute('data-' + side + '-port');
            if (port && !['top','left','bottom','right'].includes(port)) fail('未知端口 ' + port);
            if (port && !ref) fail('端口缺少对应的节点引用 data-' + side);
            if (ref) item[side] = { ref, port };
          }
        } else if (tag === 'path') {
          const path = /^path\("(.*)"\)$/.exec(cs.d);
          item.points = pathPoints(path ? path[1] : el.getAttribute('d'),transform);
        } else if (tag === 'polygon' || tag === 'polyline') {
          item.points = Array.from(el.points, (pt) => transform(pt.x,pt.y));
          if (tag === 'polygon') item.points.push({close:true});
        } else if (tag === 'text') {
          if (!close(sx,sy) || el.childElementCount || ['rotate','textLength'].some((a) => el.hasAttribute(a)) ||
              [el.x,el.y,el.dx,el.dy].some((v) => v.baseVal.numberOfItems > 1) ||
              cs.writingMode !== 'horizontal-tb' || cs.direction !== 'ltr' || cs.textDecorationLine !== 'none' || stroke ||
              (cs.letterSpacing !== 'normal' && parseFloat(cs.letterSpacing) !== 0)) fail('文字需为水平、等比、单行纯文本，允许 text-anchor 与统一字形。');
          item.text = el.textContent.replace(/\s+/g,' ').trim();
          item.font = cs.fontFamily; item.size = parseFloat(cs.fontSize)*sy;
          item.bold = parseInt(cs.fontWeight,10) >= 600; item.italic = cs.fontStyle !== 'normal';
          item.align = { start:'left',middle:'center',end:'right' }[cs.textAnchor] || 'left';
        }
        if ((item.points && item.points.length < 2) || (tag === 'text' && (!item.text || !fill))) return;
        nodes.push(item);
        sources.set(item,el);
      }
      visit(svg);
      for (const item of nodes.filter((entry) => entry.kind === 'line')) {
        source = sources.get(item);
        for (const [side, point] of [['from',item.start],['to',item.end]]) {
          if (!item[side]) continue;
          const node = ids.get(item[side].ref);
          if (!node || !['rect','circle','ellipse'].includes(node.kind)) fail('连接线 ' + item.objectName + ' 的 ' + side + ' 节点缺失或不支持：' + item[side].ref);
          const r = node.rect;
          const ports = [[r.x+r.width/2,r.y],[r.x,r.y+r.height/2],[r.x+r.width/2,r.y+r.height],[r.x+r.width,r.y+r.height/2]];
          const nearest = ports.map(([x,y]) => Math.hypot(point.x-x,point.y-y));
          const port = item[side].port ? ['top','left','bottom','right'].indexOf(item[side].port) : nearest.indexOf(Math.min(...nearest));
          // Ellipse has an additional diagonal connection site between each cardinal site.
          item[side] = { objectName:node.objectName, port:node.kind === 'rect' ? port : port*2 };
        }
      }
      svg.setAttribute('data-h2p-native-svg','1');
      objects.push(...nodes);
    } catch (error) {
      issues.push({ severity:'error', code:'native-svg', message:'Slide ' + (slideIndex + 1) + ' SVG ' + (svg.id || svgIndex + 1) + ' <' + source.localName + (source.id ? '#' + source.id : '') + '>：' + error.message });
    }
  });
  return { objects, issues };
}

export function addNativeSvgObject(slide, item) {
  const inch = (px) => px/96;
  const r = item.rect;
  const options = { objectName:item.objectName, x:inch(r.x), y:inch(r.y), w:inch(r.width), h:inch(r.height) };
  if (item.kind === 'text') {
    // Extra horizontal breathing room avoids line breaks from font substitution.
    const pad = Math.max(2,item.size*0.14);
    options.x -= inch(item.align === 'right' ? pad : item.align === 'center' ? pad/2 : 0);
    slide.addText(item.text, { ...options, w:inch(r.width+pad), margin:0, wrap:false, valign:'mid', align:item.align,
      fontFace:normalizeFontFace(item.font), fontSize:item.size*0.75, bold:item.bold, italic:item.italic,
      color:item.fill.color, transparency:item.fill.transparency, breakLine:false });
    return;
  }
  options.fill = item.fill || { type:'none' };
  options.line = item.stroke && item.width > 0 ?
    { ...item.stroke, width:item.width*0.75, beginArrowType:item.startArrow, endArrowType:item.endArrow } : { type:'none', transparency:100 };
  let shape = item.kind;
  if (item.kind === 'line') {
    options.flipH = item.start.x > item.end.x;
    options.flipV = item.start.y > item.end.y;
    options.fill = {type:'none'};
  } else if (item.kind === 'rect' && item.radius > 0) {
    shape = 'roundRect'; options.rectRadius = inch(item.radius);
  } else if (item.kind === 'circle') {
    shape = 'ellipse';
  } else if (item.points) {
    shape = 'custGeom';
    // DrawingML requires positive path extents, including perfectly horizontal polylines.
    options.w = Math.max(options.w,1/914400); options.h = Math.max(options.h,1/914400);
    const relative = (p) => ({x:inch(p.x-r.x), y:inch(p.y-r.y)});
    options.points = item.points.map((p) => {
      if (p.close) return {close:true};
      const point = relative(p);
      if (p.moveTo) point.moveTo = true;
      if (p.controls) {
        const controls = p.controls.map(relative);
        point.curve = { type:controls.length === 1 ? 'quadratic' : 'cubic', x1:controls[0].x,y1:controls[0].y };
        if (controls[1]) Object.assign(point.curve,{x2:controls[1].x,y2:controls[1].y});
      }
      return point;
    });
  }
  slide.addShape(shape,options);
}
