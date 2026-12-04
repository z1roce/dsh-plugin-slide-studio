import fs from 'node:fs/promises';
import path from 'node:path';
import { PLUGIN_ROOT, expandUserPath } from './src/browser-runtime.mjs';
import { convertHtmlToPptx } from './src/html2pptx-core.mjs';
import { fetchAndCropImage, searchFreeMedia } from './src/media-tools.mjs';
import { cleanDraftDir, manageDraft, withDraftHtml } from './src/draft.mjs';
import { getGuide } from './src/guide.mjs';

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

export const name = 'slide-studio';
export const inject = ['tools'];

const arg = (type, description, required = false) => required ? { type, description, required } : { type, description };

export function apply(ctx, config = {}) {
  if (config.enabled === false) return;
  let workingDirectoryService = null;
  ctx.inject(['workingDirectory'], (subCtx) => {
    if (subCtx?.workingDirectory && typeof subCtx.workingDirectory.ensure === 'function') {
      workingDirectoryService = subCtx.workingDirectory;
    }
  });

  async function resolveSessionCwd(execution) {
    if (workingDirectoryService && execution?.agent) {
      try {
        const dir = await workingDirectoryService.ensure(execution.agent, execution.signal);
        if (typeof dir === 'string' && dir.trim()) return dir;
      } catch {}
    }
    if (typeof execution?.cwd === 'string' && execution.cwd.trim()) return execution.cwd;
    return process.cwd();
  }

  function register(name, description, parameters, handler) {
    ctx.tools.register(dshDefineTool({
      name, description, parameters,
      output: {
        schema: { type: 'string' },
        render: (_args, value) => [{ type: 'text', text: String(value) }],
      },
      async execute(args = {}, execution = undefined) {
        const cwd = await resolveSessionCwd(execution);
        const signal = execution?.signal || null;
        signal?.throwIfAborted?.();
        const result = await handler(args, { cwd, signal, execution });
        return typeof result === 'string' ? result : JSON.stringify(result);
      },
    }));
  }

  register('slide_studio_guide', '按需获取视觉主题、高定杂志版式范本、可编辑图表、原生 SVG 或光学转场示例。无参数返回简要流程。', {
    world: arg('string', 'editorial-print、swiss-grid、keynote-black 或 museum-book。'),
    transition: arg('string', 'orbital-dial、aperture-iris、parallax-prism、cinematic-pan 或 custom。'),
    section: arg('string', 'overview、world、layouts、transition、chart 或 svg。'),
  }, (args) => getGuide(args));

  register('slide_studio_draft', '按页创建、修补或清理草稿。init 时可省略 draftDir 自动在系统临时目录建草稿（不污染用户工作区），upsert_slide 传单页，list 列页键，remove_slide 删单页，clean 在交付后彻底删除草稿目录。', {
    action: arg('string', 'init、upsert_slide、remove_slide、list 或 clean。', true),
    draftDir: arg('string', '草稿目录路径（init 时省略则自动在系统临时目录创建并返回路径；其余操作传入该路径）。'),
    title: arg('string', 'init 时指定演示稿标题。'),
    world: arg('string', 'init 时指定视觉主题，默认 editorial-print。'),
    page: arg('number', 'upsert_slide/remove_slide 的稳定正整数页键，从 1 开始，按大小放映。'),
    html: arg('string', 'upsert_slide 的完整单页 <section class="slide">…</section> 源码。'),
  }, (args, { cwd }) => manageDraft({ ...args, cwd }));

  const toOptInt = (v) => {
    if (typeof v === 'number' && Number.isFinite(v)) return Math.round(v);
    if (typeof v === 'string') {
      const m = v.trim().match(/^(\d+(?:\.\d+)?)\s*(?:px)?$/i);
      if (m) return Math.round(Number(m[1]));
    }
    return v;
  };
  const toBool = (v) => {
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    if (typeof v === 'string') return /^(?:true|1|yes|on)$/i.test(v.trim());
    return Boolean(v);
  };

  register('slide_studio_media', '检索公开配图，或下载指定图片并按目标宽高裁切保存为本地 PNG。', {
    action: arg('string', 'search 或 fetch。', true),
    query: arg('string', 'search 的关键词。'),
    limit: arg('number', 'search 最多返回的候选数量，默认 6。'),
    url: arg('string', 'fetch 使用的图片 URL。'),
    outputPath: arg('string', 'fetch 写入 PNG 的文件路径。'),
    width: arg('number', '裁切宽度，默认 800 像素。'),
    height: arg('number', '裁切高度，默认 500 像素。'),
    focus: arg('string', 'center、top、bottom、left 或 right。'),
  }, async (args, { cwd, signal }) => {
    if (args.action === 'search') {
      const candidates = await searchFreeMedia(args.query || '', toOptInt(args.limit) ?? 6, { signal });
      return { ok: true, count: candidates.length, candidates };
    }
    if (args.action !== 'fetch' || !args.url || !args.outputPath) throw new Error('search 需要 query；fetch 需要 url 和 outputPath。');
    return fetchAndCropImage({
      ...args,
      width: toOptInt(args.width),
      height: toOptInt(args.height),
      outputPath: expandUserPath(args.outputPath, cwd),
      cwd,
      signal,
    });
  });

  register('slide_studio_render', '从 draftDir、htmlPath 或 html 纯净导出原生可编辑 PPTX 并执行逐页排版体检（默认不生成网页版，预览图自动写入系统临时目录供自检）。', {
    draftDir: arg('string', '分步工具创建的草稿目录。'),
    htmlPath: arg('string', '已有的完整 HTML 路径。'),
    html: arg('string', '完整 HTML 源码，支持 v1 调用方式。'),
    outputPptxPath: arg('string', '输出 .pptx 路径，支持相对路径、Windows 路径、~。', true),
    standaloneHtmlPath: arg('string', '可选。仅当用户明确索要网页版时传入路径；默认不生成任何 HTML 文件。'),
    previewDir: arg('string', '可选。自定义预览目录；默认写入系统临时目录，保持 PPTX 目录纯净。'),
    officePreview: arg('boolean', '设为 true 时额外使用 Windows PowerPoint 桌面版生成实机预览至临时目录。'),
    cleanupSource: arg('boolean', '设为 true 时，若导出零错误且零告警，自动清理 draftDir 草稿目录或源 htmlPath 文件。'),
    animate: arg('string', 'auto 或 none，默认 auto。'),
    allowPetrolGreen: arg('boolean', '题材需要深青绿色时可启用。'),
  }, async (args, { cwd, signal }) => {
    const { draftDir, officePreview, allowPetrolGreen, cleanupSource, ...rest } = args;
    const shouldCleanup = toBool(cleanupSource);
    const options = {
      ...rest,
      allowPetrolGreen: toBool(allowPetrolGreen),
      cleanupSource: false,
      cwd,
      signal,
    };
    if (draftDir && (options.html || options.htmlPath)) throw new Error('draftDir 与 html/htmlPath 请择一传入。');
    if (!options.outputPptxPath?.trim()) throw new Error('缺少 outputPptxPath。');
    const result = draftDir
      ? await withDraftHtml(draftDir, async (htmlPath, draftPageKeys) => ({
        ...(await convertHtmlToPptx({ ...options, htmlPath })), draftPageKeys,
      }), { cwd })
      : await convertHtmlToPptx(options);
    if (result.ok && toBool(officePreview)) {
      const { renderPowerPoint } = await import('./src/office-preview.mjs');
      const officeDir = path.join(path.dirname(result.contactSheetPath), 'powerpoint');
      try {
        result.officeContactSheetPath = await renderPowerPoint(result.pptxPath, officeDir, { cwd, signal });
      } catch (error) {
        result.officePreviewError = error.message;
      }
    }
    if (shouldCleanup && result.ok && !result.officePreviewError && result.error_count === 0 && result.warning_count === 0) {
      try {
        if (draftDir) {
          await cleanDraftDir(draftDir, { cwd, preservePaths: [result.pptxPath, result.standaloneHtmlPath].filter(Boolean) });
          result.cleanedDraft = true;
        } else if (options.htmlPath) {
          const absInput = expandUserPath(options.htmlPath, cwd);
          if (path.resolve(absInput) !== path.resolve(result.pptxPath)) {
            await fs.rm(absInput, { force: true });
            result.cleanedSourceHtml = true;
          }
        }
      } catch (error) {
        result.cleanupError = error.message;
      }
    }
    return result;
  });

  const registerBundledSkill = (skillService) => {
    if (!skillService || typeof skillService.registerProvider !== 'function') return;
    const providerName = 'dsh-plugin-slide-studio';
    const resourceBase = { kind: 'directory', path: SKILL_DIR };
    const candidate = {
      name: 'slide-studio',
      description:
        '按页制作、检查并纯净导出原生可编辑 PowerPoint（.pptx），含可编辑图表、原生 SVG 与光学 Morph 转场。',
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

  ctx.inject(['skills'], (subCtx) => {
    registerBundledSkill(subCtx.skills);
  });
}

export default { name, inject, apply };
