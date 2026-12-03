// Optical stage coordinates use the same 1280 × 720 viewport as the HTML renderer.
const stage = { x: 0, y: 0, w: 1280, h: 720 };
const white = 'FFFFFF';

function image(name, source, box, options = {}) {
  return { kind: 'image', name, imagePath: source, ...box, ...options };
}

function veil(name, cfg, color, side, max, mid, min) {
  return {
    kind: 'gradient', name, ...stage, color: cfg.veilColor || color, side: cfg.veilSide || side,
    opacityMax: cfg.veilMax ?? max, opacityMid: cfg.veilMid ?? mid, opacityMin: cfg.veilMin ?? min,
  };
}

function shadow(blur_pt, dist_pt, angle_deg, transparency_pct) {
  return { shadow: true, shadowOpts: { blur_pt, dist_pt, angle_deg, transparency_pct } };
}

function orbital(cfg) {
  const layers = [];
  const { bgPath, labels = [], index = 0, cx = 140, cy = 360, outerDiameter = 820, innerDiameter = 460 } = cfg;
  const circle = d => ({ x: cx - d / 2, y: cy - d / 2, w: d, h: d });
  const outer = circle(outerDiameter);
  const children = [];
  if (bgPath) {
    layers.push(image('ss-optical-bg', bgPath, stage), veil('!!optical-dial-veil', cfg, '0A1324', 'right', 86, 56, 18));
    children.push(image('optical-dial-ring-bg', bgPath, outer, {
      prst: 'ellipse', panBiasX: 0.25, stroke: white, strokeAlpha: 52, strokePt: 1, ...shadow(4, 3, 0, 60),
    }));
  }
  [45, 135].forEach((rot, i) => children.push({
    kind: 'shape', name: `optical-cross-${i + 1}`, x: cx - (outerDiameter - 20) / 2, y: cy - 0.6,
    w: outerDiameter - 20, h: 1.2, rot, fill: white, alpha: 45,
  }));
  const radius = (outerDiameter + innerDiameter) / 4;
  [[radius, 0], [0, radius], [-radius, 0], [0, -radius]].forEach(([dx, dy], i) => children.push({
    kind: 'label', name: `optical-dial-label-${i + 1}`, text: labels?.[i] || `PART 0${i + 1}`,
    x: cx + dx - 78, y: cy + dy - 20, w: 156, h: 40, rot: 90 * i, sizePt: 15, alpha: 92,
  }));
  layers.push({ kind: 'group', name: '!!optical-dial-outer', ...outer, rot: -90 * index, children });
  if (bgPath) layers.push(image('!!optical-dial-inner', bgPath, circle(innerDiameter), {
    prst: 'ellipse', rot: 90 * index, stroke: white, strokeAlpha: 38, strokePt: 0.85, panBiasX: 0.35,
    ...shadow(5, 3.5, 0, 55),
  }));
  return layers;
}

function iris(cfg) {
  const layers = [];
  if (cfg.bgPath) layers.push(image('ss-optical-iris-bg', cfg.bgPath, stage), veil('!!optical-iris-veil', cfg, 'F7F1E4', 'right', 94, 72, 15));
  const { irisX: x = 60, irisY: y = 70, irisSize: size = 580, irisRot: rot = 0 } = cfg;
  const pad = Math.max(14, size * 0.045);
  layers.push({
    kind: 'shape', name: '!!optical-iris-ring', prst: 'ellipse', x: x - pad, y: y - pad, w: size + 2 * pad,
    h: size + 2 * pad, rot, fill: cfg.ringFill || white, alpha: 14, stroke: cfg.ringStroke || white,
    strokeAlpha: 68, strokePt: 1.25, ...shadow(8, 4, 45, 70),
  });
  const lens = cfg.lensPath || cfg.bgPath;
  if (lens) layers.push(image('!!optical-iris-lens', lens, { x, y, w: size, h: size }, {
    prst: 'ellipse', rot: -rot / 2, stroke: white, strokeAlpha: 85, strokePt: 2.5, ...shadow(10, 5, 45, 62),
  }));
  return layers;
}

function prisms(cfg) {
  const layouts = [
    [[36, 48, 390, 624], [446, 86, 128, 548], [594, 124, 92, 472], [706, 158, 68, 404]],
    [[36, 120, 96, 480], [152, 44, 412, 632], [584, 96, 114, 528], [718, 148, 72, 424]],
    [[36, 152, 74, 416], [130, 102, 112, 516], [262, 44, 416, 632], [698, 106, 98, 508]],
    [[36, 158, 68, 404], [124, 124, 92, 472], [236, 86, 128, 548], [384, 44, 410, 632]],
  ];
  const focus = ((Math.trunc(cfg.prismFocus || 0) % 4) + 4) % 4;
  const right = cfg.prismSide === 'right';
  const canvas = cfg.canvasColor || '071022';
  const layers = [{ kind: 'shape', name: 'ss-prism-canvas', ...stage, fill: canvas }];
  if (cfg.bgPath) layouts[focus].forEach(([left, y, w, h], i) => {
    const active = i === focus;
    layers.push(image(`!!optical-prism-${i + 1}`, cfg.bgPath, { x: right ? stage.w - left - w : left, y, w, h }, {
      prst: 'roundRect', roundAdj: active ? 4500 : 8000, stroke: active ? '38BDF8' : white,
      strokeAlpha: active ? 65 : 22, strokePt: active ? 1.5 : 0.75,
      panBiasX: [0.15, 0.38, 0.62, 0.85][i], ...shadow(active ? 12 : 6, 6, 45, 52),
    }));
  });
  layers.push(veil('!!optical-prism-veil', cfg, canvas, right ? 'left' : 'right', 92, 68, 10));
  return layers;
}

function panorama(cfg) {
  const layers = [];
  if (cfg.bgPath) layers.push(image('!!optical-pan-bg', cfg.bgPath, {
    x: cfg.panX ?? 0, y: cfg.panY ?? -20, w: cfg.panWidth ?? 1960, h: cfg.panHeight ?? 760,
  }));
  layers.push(veil('!!optical-pan-veil', cfg, '0D2419', 'left', 90, 58, 0));
  return layers;
}

export function opticalLayers(cfg) {
  switch (cfg.mode) {
    case 'orbital-dial': return orbital(cfg);
    case 'aperture-iris': return iris(cfg);
    case 'parallax-prism': return prisms(cfg);
    case 'cinematic-pan': return panorama(cfg);
    case 'custom': {
      if (!Array.isArray(cfg.layers)) throw new Error('data-optical-layers must contain a JSON array');
      const customLayers = cfg.layers.map((layer, i) => {
        if (!layer || typeof layer !== 'object' || Array.isArray(layer)) throw new Error(`Invalid optical layer ${i + 1}`);
        const kind = layer.kind || 'shape';
        if (!['image', 'shape', 'label', 'gradient'].includes(kind)) throw new Error(`Unsupported optical layer kind: ${kind}`);
        const match = String(layer.morph || '').trim().replace(/^!!/, '');
        return { ...stage, ...layer, kind, name: match ? '!!' + match : layer.name || `ss-custom-${i + 1}` };
      });
      if (cfg.canvasColor) {
        return [{ kind: 'shape', name: 'ss-custom-canvas', ...stage, fill: cfg.canvasColor }, ...customLayers];
      }
      return customLayers;
    }
    default: throw new Error(`Unknown optical mode: ${cfg.mode}`);
  }
}
