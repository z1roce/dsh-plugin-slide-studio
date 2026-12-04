#!/usr/bin/env node
import fs from 'node:fs/promises';
import path from 'node:path';
import { parseArgs } from 'node:util';
import { PLUGIN_ROOT, expandUserPath } from './src/browser-runtime.mjs';
import { convertHtmlToPptx } from './src/html2pptx-core.mjs';
import { cleanDraftDir, withDraftHtml } from './src/draft.mjs';
import { renderPowerPoint } from './src/office-preview.mjs';

async function main() {
  const [subcmd, ...rest] = process.argv.slice(2);

  if (subcmd === 'install-skill') {
    const { values } = parseArgs({
      args: rest,
      options: {
        target: { type: 'string' },
      },
      strict: false,
    });
    const destDir = expandUserPath(values.target || path.join(process.cwd(), '.agents', 'skills', 'slide-studio'));
    await fs.mkdir(destDir, { recursive: true });
    await fs.cp(path.join(PLUGIN_ROOT, 'skills', 'slide-studio'), destDir, { recursive: true, force: true });
    console.log(`✅ 已将 slide-studio 技能安装至: ${destDir}`);
    return;
  }

  if (subcmd === 'render') {
    const { values } = parseArgs({
      args: rest,
      options: {
        html: { type: 'string' },
        draft: { type: 'string' },
        out: { type: 'string' },
        'standalone-html': { type: 'string' },
        'preview-dir': { type: 'string' },
        'office-preview': { type: 'boolean' },
        animate: { type: 'string' },
        'allow-petrol-green': { type: 'boolean' },
        'cleanup-source': { type: 'boolean' },
      },
      strict: false,
    });
    if ((!values.html && !values.draft) || !values.out) {
      console.error('用法: dsh-slide-studio render (--html <deck.html> | --draft <draftDir>) --out <output.pptx> [--cleanup-source] [--office-preview]');
      process.exitCode = 1;
      return;
    }
    const common = {
      outputPptxPath: values.out,
      standaloneHtmlPath: values['standalone-html'] || null,
      previewDir: values['preview-dir'],
      animate: values.animate || 'auto',
      allowPetrolGreen: Boolean(values['allow-petrol-green']),
      cleanupSource: false,
    };
    const res = values.draft
      ? await withDraftHtml(values.draft, async (htmlPath, draftPageKeys) => ({
          ...(await convertHtmlToPptx({ ...common, htmlPath })),
          draftPageKeys,
        }))
      : await convertHtmlToPptx({ ...common, htmlPath: values.html });

    if (res.ok && values['office-preview']) {
      const officeDir = path.join(path.dirname(res.contactSheetPath), 'powerpoint');
      try {
        res.officeContactSheetPath = await renderPowerPoint(res.pptxPath, officeDir);
      } catch (error) {
        res.officePreviewError = error.message;
      }
    }

    if (res.ok && values['cleanup-source'] && !res.officePreviewError && res.error_count === 0 && res.warning_count === 0) {
      try {
        if (values.draft) {
          await cleanDraftDir(values.draft, { preservePaths: [res.pptxPath, res.standaloneHtmlPath].filter(Boolean) });
          res.cleanedDraft = true;
        } else if (values.html) {
          await fs.rm(expandUserPath(values.html), { force: true });
          res.cleanedSourceHtml = true;
        }
      } catch (error) {
        res.cleanupError = error.message;
      }
    }
    console.log(JSON.stringify(res, null, 2));
    if (!res.ok) process.exitCode = 1;
    return;
  }

  const pkg = JSON.parse(await fs.readFile(new URL('./package.json', import.meta.url), 'utf8'));
  console.log(`dsh-plugin-slide-studio v${pkg.version} CLI
用法:
  1. 在 DeepSeek Harness (dsh) 中作为原生插件挂载（推荐，包含工具与技能）：
     dsh plugin --profile web add "${PLUGIN_ROOT}"

  2. 仅复制 SKILL.md 到当前项目的 .agents/skills/ 目录：
     npx dsh-slide-studio install-skill [--target ./.agents/skills/slide-studio]

  3. 命令行直接编译 HTML 或草稿目录为纯净可编辑 PPTX：
     npx dsh-slide-studio render --html deck.html --out output.pptx [--cleanup-source] [--office-preview]
     npx dsh-slide-studio render --draft ./draft --out output.pptx [--cleanup-source] [--office-preview]`);
}

main().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
