import fs from 'node:fs/promises';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import {
  playwrightCore,
  resolveBrowserExecutable,
  buildContactSheetInPage,
  expandUserPath,
} from './browser-runtime.mjs';

const execFileAsync = promisify(execFile);

const RENDER_PS1 = [
  'param([string]$Deck, [string]$OutDir, [int]$Width = 1600)',
  "$ErrorActionPreference = 'Stop'",
  '$source = (Get-Item -LiteralPath $Deck).FullName',
  '$target = [IO.Path]::GetFullPath($OutDir)',
  '[IO.Directory]::CreateDirectory($target) | Out-Null',
  '$hadPowerPoint = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0',
  '$office = New-Object -ComObject PowerPoint.Application',
  '$presentation = $null',
  'try {',
  '  $presentation = $office.Presentations.Open($source, -1, 0, 0)',
  '  $height = [int][Math]::Round($Width * $presentation.PageSetup.SlideHeight / $presentation.PageSetup.SlideWidth)',
  '  $rendered = @()',
  '  foreach ($slide in $presentation.Slides) {',
  "    $image = Join-Path $target ('slide-{0:d2}.png' -f [int]$slide.SlideIndex)",
  "    $slide.Export($image, 'PNG', $Width, $height)",
  '    if (-not (Test-Path -LiteralPath $image) -or (Get-Item -LiteralPath $image).Length -le 0) {',
  '      throw "PowerPoint 未输出页图 $image"',
  '    }',
  '    $rendered += $image',
  '  }',
  '  [pscustomobject]@{ renderer = "Microsoft PowerPoint $($office.Version)"; width = $Width; height = $height; slides = $rendered } | ConvertTo-Json -Compress',
  '} finally {',
  '  if ($null -ne $presentation) { try { $presentation.Close() } catch {} }',
  '  if ($null -ne $presentation) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) } catch {} }',
  '  if (-not $hadPowerPoint) { try { if ($office.Presentations.Count -eq 0) { $office.Quit() } } catch {} }',
  '  try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($office) } catch {}',
  '  [GC]::Collect(); [GC]::WaitForPendingFinalizers()',
  '}',
].join('\n');

export async function renderPowerPointDetailed(pptxPath, outputDir, { width = 1600, cols = 2, tileWidth = 600, cwd = process.cwd(), signal = null } = {}) {
  signal?.throwIfAborted?.();
  if (process.platform !== 'win32') {
    throw new Error('officePreview 仅支持已安装 Microsoft PowerPoint 桌面版的 Windows 环境。');
  }
  const absPptx = expandUserPath(pptxPath, cwd);
  const absDir = expandUserPath(outputDir, cwd);
  const slidesDir = path.join(absDir, 'slides');
  await fs.mkdir(slidesDir, { recursive: true });

  const encoded = Buffer.from(RENDER_PS1, 'utf16le').toString('base64');
  // Execute via a small wrapper script command so arguments pass cleanly with Unicode paths.
  const invokeScript = `& ([ScriptBlock]::Create([Text.Encoding]::Unicode.GetString([Convert]::FromBase64String('${encoded}')))) -Deck $env:SS_DECK -OutDir $env:SS_OUTDIR -Width ${Math.max(640, Math.min(3840, Number(width) || 1600))}`;
  let stdout;
  try {
    const res = await execFileAsync(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', invokeScript],
      {
        env: { ...process.env, SS_DECK: absPptx, SS_OUTDIR: slidesDir },
        windowsHide: true,
        timeout: 120000,
        maxBuffer: 8 * 1024 * 1024,
        signal: signal || undefined,
      }
    );
    stdout = String(res.stdout || '').trim();
  } catch (err) {
    const detail = (err.stderr || err.stdout || err.message || '').toString().trim();
    throw new Error(`Windows PowerPoint 实机渲染失败：${detail.slice(0, 400)}`);
  }

  const jsonLine = stdout.split(/\r?\n/).reverse().find((line) => line.trim().startsWith('{'));
  if (!jsonLine) {
    throw new Error(`PowerPoint 导出未返回有效元数据：${stdout.slice(0, 240)}`);
  }
  const meta = JSON.parse(jsonLine);
  const slideImages = Array.isArray(meta.slides) ? meta.slides : (meta.slides ? [meta.slides] : []);
  if (!slideImages.length) {
    throw new Error('PowerPoint 未导出任何页面 PNG。');
  }

  const dataUrls = await Promise.all(
    slideImages.map(async (imgPath) => {
      const buf = await fs.readFile(imgPath);
      return `data:image/png;base64,${buf.toString('base64')}`;
    })
  );

  const contactSheetPath = path.join(absDir, 'contact-sheet.png');
  const browser = await playwrightCore.chromium.launch({
    executablePath: resolveBrowserExecutable(),
    headless: true,
    args: ['--no-sandbox', '--disable-gpu'],
  });
  try {
    const page = await browser.newPage({ viewport: { width: 1280, height: 720 } });
    await buildContactSheetInPage(page, dataUrls, contactSheetPath, { cols, tileWidth });
  } finally {
    await browser.close();
  }

  return {
    renderer: meta.renderer,
    width: meta.width,
    height: meta.height,
    slideImages,
    contactSheetPath,
  };
}

export async function renderPowerPoint(pptxPath, outputDir, options = {}) {
  const details = await renderPowerPointDetailed(pptxPath, outputDir, options);
  return details.contactSheetPath;
}
