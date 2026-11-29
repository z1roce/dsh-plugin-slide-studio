/**
 * dsh-plugin-slide-studio (Cordis Plugin Entry for DeepSeek Harness)
 *
 * 专为本地安装的 DeepSeek Harness (dsh) 打造：
 * - 即使在空白、未配置 bash 或 write_file 工具的 dsh 环境中，模型也可直接调用本插件注册的
 *   slide_studio_guide / slide_studio_media / slide_studio_render 原生工具闭环生成：
 *   1) 100% 原生可编辑 PowerPoint (.pptx，含画布外群组摄像机平滑 Morph 与原生图表生长动画)
 *   2) 60fps 自包含交互网页放映版 (.html，含 5 种空间转场、动态 SVG 图表、激光笔 L、提词器 N)
 * - 若宿主已启用 @deepseek-ai/dsh-skill，同时自动注册 /slide-studio 技能到全局技能目录。
 */

import fs from 'node:fs/promises';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { PLUGIN_ROOT } from './src/browser-runtime.mjs';
import { convertHtmlToPptx } from './src/html2pptx-core.mjs';
import { fetchAndCropImage, searchFreeMedia } from './src/media-tools.mjs';

let dshDefineTool = (spec) => spec;
try {
  const toolsPkg = await import('@deepseek-ai/dsh-tools');
  if (typeof toolsPkg.defineTool === 'function') {
    dshDefineTool = toolsPkg.defineTool;
  }
} catch {
  // 允许在独立 Node 测试环境无 @deepseek-ai/dsh-tools 时原样返回结构化规范
}

let bundledSkillRank = 50;
try {
  const skillPkg = await import('@deepseek-ai/dsh-skill');
  if (typeof skillPkg.BUNDLED_SKILL_RANK === 'number') {
    bundledSkillRank = skillPkg.BUNDLED_SKILL_RANK;
  }
} catch {}

const SKILL_DIR = path.join(PLUGIN_ROOT, 'skills', 'slide-studio');
const SKILL_MD_PATH = path.join(SKILL_DIR, 'SKILL.md');

const STARTER_RECIPE = `# Slide Studio (DSH 原生双栖 PPT 制作速查指南)

## 1. 标准 HTML 起手骨架（1280×720 锁定视口，直接传给 slide_studio_render 的 html 参数）
\`\`\`html
<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <title>演示文稿标题</title>
  <link rel="stylesheet" href="@slide-studio/assets/slide-base.css">
  <script defer src="@slide-studio/assets/slide-player.js"></script>
</head>
<body data-theme="cobalt-pitch">
  <!-- 封面页 -->
  <section class="slide slide--cover" data-transition="bento-spring" data-notes="开场白逐字提词...">
    <span class="eyebrow">00 / ROADSHOW</span>
    <h1 style="font-size:44px; font-weight:800; line-height:1.18; color:#FFFFFF;">主标题控制在两行以内</h1>
    <p style="font-size:16px; color:rgba(255,255,255,0.88); max-width:720px;">副标题提炼核心价值与量化亮点</p>
  </section>

  <!-- 正文页：支持 bento-assemble / parallax-slide / stagger-rise 三种 PowerPoint 摄像机平滑转场 -->
  <section class="slide" data-transition="spatial-3d" data-ppt-rig="bento-assemble" data-notes="本页讲解要点...">
    <header class="slide-header">
      <div>
        <span class="eyebrow">01 / 核心洞察</span>
        <h2 class="slide-title">观点句标题：用一句话直接亮出本页核心结论</h2>
      </div>
      <span class="slide-sub">数据口径说明</span>
    </header>
    <div class="slide-body">
      <div class="kpi-grid kpi-grid--4">
        <div class="kpi-card"><div class="kpi-value">99.2%</div><div class="kpi-label">核心指标说明</div></div>
        <div class="kpi-card"><div class="kpi-value">¥9.9</div><div class="kpi-label">单件均价</div></div>
        <div class="kpi-card"><div class="kpi-value">48h</div><div class="kpi-label">履约时效</div></div>
        <div class="kpi-card"><div class="kpi-value">46.5%</div><div class="kpi-label">稳态毛利率</div></div>
      </div>
      <div class="grid-2" style="flex:1;">
        <div class="card card--accent-left">
          <h3 class="card-title">模块化要点卡片</h3>
          <ul>
            <li><strong>关键机制一：</strong>精炼阐述具体业务闭环与证据</li>
            <li><strong>关键机制二：</strong>每张卡片控制在 2～3 条，杜绝溢出 720px 底边</li>
          </ul>
        </div>
        <div class="card">
          <h3 class="card-title">原生可编辑环形图示例</h3>
          <div style="height:220px;" data-ppt-chart='{"type":"doughnut","labels":["核心项A","项B","项C"],"values":[58,27,15],"colors":["#2563EB","#F97316","#94A3B8"],"centerLabel":"58%","centerSubLabel":"核心占比"}'></div>
        </div>
      </div>
    </div>
  </section>
</body>
</html>
\`\`\`

## 2. 七套高对比度主题 (写入 <body data-theme="...">，非植物林业课题严禁使用暗墨青绿底色！)
- \`cobalt-pitch\`：深海钴蓝 + 电光橙（创业路演、软件工程、互联网产品、医疗洁净）
- \`academic-indigo\`：学术群青 + 琥珀金（课程答辩、开题汇报、算法实验）
- \`coral-editorial\`：珊瑚暖橙 + 暖白卡纸（校园服务、消费洞察、文创社科）
- \`burgundy-ivory\`：绛红鎏金 + 象牙米白（人文历史、政策解读、经典导读）
- \`xuan-ink\`：宣纸暖米 + 徽墨朱砂（传统建筑、古典文学、非遗艺术）
- \`obsidian-cyber\`：深邃黑曜 + 霓虹青紫（仅用于网络安全、底层终端、AI 算力基建）
- \`fresh-emerald\`：清润竹青 + 晨雾白（仅用于农林生态、湿地植物、双碳环保）

## 3. 原生图表与表格铁律（严禁用空 div 涂背景色伪造进度条或柱子！）
- 柱状/横向条形图：\`<div style="height:230px" data-ppt-chart='{"type":"bar","categories":["Q1","Q2","Q3","Q4"],"series":[{"name":"收入","values":[12,24,38,56],"color":"#2563EB"},{"name":"净利","values":[3,8,15,24],"color":"#F97316"}]}'></div>\`（横向条形将 type 设为 \`"horizontalBar"\`）
- 数据对比与测算表一律使用 \`<table class="data-table"><thead><tr><th>...</th></tr></thead><tbody><tr><td>...</td></tr></tbody></table>\`。
`;

export const name = 'slide-studio';
export const inject = ['tools'];

export function apply(ctx, config = {}) {
  if (config && config.enabled === false) return;

  // 1. 注册设计规范速查工具（确保即使空白 dsh 未开启 skills 子系统，模型也能一键获取完整 CSS 类名与图表契约）
  ctx.tools.register(
    dshDefineTool({
      name: 'slide_studio_guide',
      description:
        '获取 Slide Studio 双栖演示文稿设计规范、7 套明快主题色板列表、1280x720 Bento 布局类名、原生可编辑图表 JSON 契约及标准 HTML 起手模板。开始制作 PPT 前建议先调用一次。',
      parameters: {},
      output: {
        schema: { type: 'string' },
        render: (_args, value) => [{ type: 'text', text: String(value) }],
      },
      async execute() {
        return STARTER_RECIPE;
      },
    })
  );

  // 2. 注册免密高清配图检索与焦点裁切工具
  ctx.tools.register(
    dshDefineTool({
      name: 'slide_studio_media',
      description:
        '为幻灯片搜索免密商用高清配图（action="search"）或下载指定 URL 图片并按目标卡片像素宽高智能焦点裁切保存为本地 PNG（action="fetch"）。',
      parameters: {
        action: {
          type: 'string',
          required: true,
          description: '操作类型："search"（关键词搜图）或 "fetch"（下载并裁切图片）',
        },
        query: {
          type: 'string',
          description: '当 action="search" 时的英文或中文搜索关键词，例如 "laboratory science clean"',
        },
        limit: {
          type: 'number',
          description: '当 action="search" 时返回的最大候选数量（默认 6）',
        },
        url: {
          type: 'string',
          description: '当 action="fetch" 时要下载的高清图片 URL',
        },
        outputPath: {
          type: 'string',
          description: '当 action="fetch" 时保存裁切后 PNG 的本地路径，例如 "./assets/cover.png"',
        },
        width: {
          type: 'number',
          description: '目标裁切宽度 px（默认 800）',
        },
        height: {
          type: 'number',
          description: '目标裁切高度 px（默认 500）',
        },
        focus: {
          type: 'string',
          description: '裁切焦点："center"（默认）、"top"、"bottom"、"left"、"right"',
        },
      },
      output: {
        schema: { type: 'string' },
        render: (_args, value) => [{ type: 'text', text: String(value) }],
      },
      async execute(args) {
        if (args.action === 'search') {
          const items = await searchFreeMedia(args.query || '', args.limit || 6);
          return JSON.stringify({ ok: true, count: items.length, candidates: items }, null, 2);
        }
        if (args.action === 'fetch') {
          if (!args.url || !args.outputPath) {
            throw new Error('action="fetch" 需要同时提供 url 与 outputPath 参数');
          }
          const res = await fetchAndCropImage({
            url: args.url,
            outputPath: args.outputPath,
            width: args.width || 800,
            height: args.height || 500,
            focus: args.focus || 'center',
          });
          return JSON.stringify(res, null, 2);
        }
        throw new Error(`未知 action "${args.action}"，请使用 "search" 或 "fetch"`);
      },
    })
  );

  // 3. 注册核心双栖 HTML -> 原生可编辑 PPTX + 60fps 独立网页版渲染引擎工具
  ctx.tools.register(
    dshDefineTool({
      name: 'slide_studio_render',
      description:
        '将 1280x720 HTML 幻灯片源码直接编译为 100% 原生可编辑 PowerPoint (.pptx，含摄像机平滑 Morph 转场、原生可编辑图表与表格、演讲备注) 并同步输出单文件离线 60fps 交互网页版 (.html) 与缩略图矩阵。可直接传入 html 字符串，无需依赖外部文件写入或终端工具。若返回 error_count > 0，请根据 issues 修改 HTML 后重新调用。',
      parameters: {
        html: {
          type: 'string',
          description: '完整的 HTML 演示文稿源码字符串（推荐直接传入，无需预先写盘）',
        },
        htmlPath: {
          type: 'string',
          description: '可选：若已将 HTML 保存在磁盘，也可传入本地 .html 文件路径',
        },
        outputPptxPath: {
          type: 'string',
          required: true,
          description: '输出的 .pptx 文件路径（支持 ~/Desktop/汇报.pptx 或相对工作区路径）',
        },
        standaloneHtmlPath: {
          type: 'string',
          description: '可选：单文件离线 60fps 网页版 .html 输出路径（省略时默认在 .pptx 同目录生成 <文件名>-web.html）',
        },
        animate: {
          type: 'string',
          description: '动效模式："auto"（默认，开启画布外摄像机群组 Morph 与图表动态展开）或 "none"',
        },
        allowPetrolGreen: {
          type: 'boolean',
          description: '仅当课题明确为农林植物/湿地生态需深青绿底色时设为 true（默认 false 自动拦截暗墨青绿）',
        },
      },
      output: {
        schema: { type: 'string' },
        render: (_args, value) => [{ type: 'text', text: String(value) }],
      },
      async execute(args) {
        const result = await convertHtmlToPptx({
          html: args.html || null,
          htmlPath: args.htmlPath || null,
          outputPptxPath: args.outputPptxPath,
          standaloneHtmlPath: args.standaloneHtmlPath || undefined,
          animate: args.animate || 'auto',
          allowPetrolGreen: Boolean(args.allowPetrolGreen),
        });
        return JSON.stringify(result, null, 2);
      },
    })
  );

  // 4. 若宿主启用了 @deepseek-ai/dsh-skill，自动将 /slide-studio 注册进全局技能目录
  const registerBundledSkill = (skillService) => {
    if (!skillService || typeof skillService.registerProvider !== 'function') return;
    const providerName = 'dsh-plugin-slide-studio';
    const resourceBase = pathToFileURL(SKILL_DIR + path.sep).href;
    const candidate = {
      name: 'slide-studio',
      description:
        '双栖高颜值演示文稿工作台：制作或美化 PPT，同步导出原生可编辑 .pptx（含平滑摄像机转场与原生图表）与 60fps 交互网页版 .html。',
      invocation: {
        modelInvocable: true,
        userInvocable: true,
      },
      provider: providerName,
      source: 'bundled',
      resourceBase,
      rank: bundledSkillRank,
      locator: SKILL_MD_PATH,
    };

    skillService.registerProvider(() => ({
      name: providerName,
      list: () => Promise.resolve([candidate]),
      async get() {
        const raw = await fs.readFile(SKILL_MD_PATH, 'utf8');
        const body = raw.replace(/^---[\s\S]*?---\s*/, '');
        return {
          name: candidate.name,
          description: candidate.description,
          invocation: candidate.invocation,
          provider: providerName,
          source: 'bundled',
          resourceBase,
          content: body,
        };
      },
    }));
  };

  if (ctx.skills) {
    registerBundledSkill(ctx.skills);
  } else if (typeof ctx.inject === 'function') {
    ctx.inject(['skills'], (subCtx) => {
      registerBundledSkill(subCtx.skills);
    });
  }
}

export default { name, inject, apply };
