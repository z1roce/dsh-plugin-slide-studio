#!/usr/bin/env node
import fs from 'node:fs/promises';
import path from 'node:path';
import { parseArgs } from 'node:util';
import { PLUGIN_ROOT, expandUserPath } from './src/browser-runtime.mjs';
import { convertHtmlToPptx } from './src/html2pptx-core.mjs';
import { withDraftHtml } from './src/draft.mjs';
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
      },
      strict: false,
    });
    if ((!values.html && !values.draft) || !values.out) {
      console.error('用法: dsh-slide-studio render (--html <deck.html> | --draft <draftDir>) --out <output.pptx> [--office-preview]');
      process.exitCode = 1;
      return;
    }
    const common = {
      outputPptxPath: values.out,
      standaloneHtmlPath: values['standalone-html'] || undefined,
      previewDir: values['preview-dir'],
      animate: values.animate || 'auto',
      allowPetrolGreen: Boolean(values['allow-petrol-green']),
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

    console.log(JSON.stringify(res, null, 2));
    if (!res.ok) process.exitCode = 1;
    return;
  }

  console.log(`dsh-plugin-slide-studio v2.0.0 CLI
用法:
  1. 在 DeepSeek Harness (dsh) 中作为原生插件挂载（推荐，包含工具与技能）：
     dsh plugin --profile web add "${PLUGIN_ROOT}"

  2. 仅复制 SKILL.md 到当前项目的 .agents/skills/ 目录：
     npx dsh-slide-studio install-skill [--target ./.agents/skills/slide-studio]

  3. 命令行直接编译 HTML 或草稿目录为可编辑 PPTX + 60fps 网页版：
     npx dsh-slide-studio render --html deck.html --out output.pptx [--office-preview]
     npx dsh-slide-studio render --draft ./draft --out output.pptx [--office-preview]`);
}

main().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
