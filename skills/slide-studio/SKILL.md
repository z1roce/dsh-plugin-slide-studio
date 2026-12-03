---
name: slide-studio
description: 在 DeepSeek Harness 中按页制作、修改和检查演示文稿，导出可编辑 PowerPoint、离线网页版与投影预览。用于路演、答辩、实验和策展汇报，或显式调用 /slide-studio。
user-invocable: true
---

# Slide Studio

## 选世界，反模板味

从用户材料提取每页唯一核心结论、硬核数字与来源，把详尽口语讲稿与备查口径写入 `data-notes`。比较数据用原生图表，架构与流程用 `svg[data-ppt-native]`，精确查数用 HTML 表格。

开工前先按题材选 `world`，再调用 `slide_studio_guide({section:"layouts"})` 获取内置高定杂志版式：

| 世界 | 适用材料与气质 |
| --- | --- |
| editorial-print | 品牌、校园消费、创业路演。暖瓷白纸面、浓墨炭黑舞台、单一高亮主色。 |
| swiss-grid | 工程架构、实验数据。暖灰底、极粗黑字、信号橙，严格左对齐轴线。 |
| keynote-black | 硬件发布、光影场景、核心揭示。炭黑暗场、纯白大字、琥珀金焦点。 |
| museum-book | 建筑、人文、策展导读。宣纸米白、墨色衬线、朱砂点睛，留足展墙空白。 |

### 高定审美红线
1. **禁止全篇卡片墙**：绝不连续两页都用“白底圆角框 + 细边框 + 密密麻麻 `<ul>` 列表”。交替使用内置高定组件：`.split-stage`（左暗右亮破框舞台）、`.compare-stack`（横向高对比度比较条带，推荐项用 `.compare-row--hero`）、`.tier-grid`（白 → 暖灰 → 炭黑三阶递进色卡）、`.stat-band`（无框落纸大数横带）、`.quote-block`（拉页金句）与 `.media-split`（实景摄影分栏）。
2. **克制色板与大字反差**：遵循 60/30/10 原则，高饱和主色每页只给 1 个视觉焦点。封面标题 `58–76px`、内页结论标题 `38–46px`、核心数字 `52–88px`、正文 `20–24px`、脚注至少 `18px`。单页控制在 3–4 组短句信息块，留足呼吸空白。
3. **主动配图或光学转场**：封面与至少 1–2 页关键场景调用 `slide_studio_media` 检索并裁切实景图存到草稿 `./assets/`，或配合 `data-optical`（`orbital-dial` / `aperture-iris` / `parallax-prism` / `cinematic-pan` / `custom`）营造电影级跨页平滑转场。

## 逐页建稿，稳态防截断

1. 调用 `slide_studio_draft`，传 `action:"init"`、`draftDir`、`title` 与 `world`。
2. 每次 `upsert_slide` 只传 `page`、`draftDir` 和一页完整闭合的 `<section class="slide ...">…</section>`。本地图片以草稿目录为基准引用（如 `./assets/hero.png`）。
3. 需要可编辑图表或节点绑定连接线时，调用 `slide_studio_guide` 的 `section:"chart"` 或 `section:"svg"`。横条图自动保持从上到下顺序，可用 `valueSuffix:"%"` 保留百分号与小数；圆环图带 `centerLabel` 与多行图例时高度至少 `250px` 或设 `legendPos:"r"`。

## 渲染体检与验收闭环

1. 调用 `slide_studio_render`，传 `draftDir` 和 `outputPptxPath`（Windows 上需要 PowerPoint 实机渲染图时传 `officePreview:true`）。
2. 仔细阅读返回的 `pages`（字号范围、原生对象统计）、`morphMatches` 与 `issues`（页码、定位文本、修复建议）。按 `draftPageKeys` 反查页键，局部 `upsert_slide` 修复并重渲染，直到 `error_count` 与 `warning_count` 均为 `0`。
3. **视觉核验（兼容纯文本模型）**：若当前模型支持看图，调用图像读取核验 `contactSheetPath`（或 `officeContactSheetPath`）；**若当前模型不支持图像输入（如 `read_image` 提示不支持），不要重复报错重试**——直接依据零告警的结构化体检报告完成修复，并在 Windows 上开启 `officePreview:true` 一并交付 `officeContactSheetPath` 供用户打开复核。
