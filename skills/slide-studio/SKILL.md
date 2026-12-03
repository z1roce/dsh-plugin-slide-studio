---
name: slide-studio
description: 在 DeepSeek Harness 中按页制作、修改和检查演示文稿，导出可编辑 PowerPoint、离线网页版与投影预览。用于路演、答辩、实验和策展汇报，或显式调用 /slide-studio。
user-invocable: true
---

# Slide Studio

## 选版式，定证据

从用户材料提取每页要讲的结论、数字、来源和要展示的物体。把支撑推理与自然讲稿写入页面的 `data-notes`。比较数据优先用原生图表，架构与流程用 `svg[data-ppt-native]`，精确查数用 HTML 表格。

按题材选择 `world`，可用 `slide_studio_guide({world:"swiss-grid"})` 取得该世界的单页起稿示例。

| 世界 | 适用材料与构图 |
| --- | --- |
| editorial-print | 品牌和路演。暖瓷白、浓墨、单一主色，用大幅摄影、跨栏标题、落纸的大数字组织内容。 |
| swiss-grid | 架构和实验。暖灰、极粗黑字、信号橙，结论、单位和图区围绕共同轴线对齐。 |
| keynote-black | 光影、硬件和数据揭示。炭黑舞台、纯白主标题，让一个实物或数字占据焦点。 |
| museum-book | 建筑和人文。宣纸米白、墨色衬线字、朱砂，整幅作品与题注留有距离。 |

1280×720 画布上，封面标题 58–76px、内页标题 38–48px、正文 20–24px、标注至少 18px。长句提炼成可讲短语，给图片和文字留足空白。单页保留一个视觉焦点，连续页可在实景、巨型指标、图表与题注之间换节奏。

## 选运动，逐页落盘

1. 用空间变化解释内容。例如，连续观察一处细节可用 `aperture-iris`，章节旋转可用 `orbital-dial`，分面观察可用 `parallax-prism`，展开长卷可用 `cinematic-pan`。传 `transition:"custom"` 给 guide 可获得相邻页共用斜切幕布的原语范例。
2. 调用 `slide_studio_draft`，传 `action:"init"`、`draftDir`、`title` 与 `world`。留出资源目录。需要摄影时可调用 `slide_studio_media` 的 search/fetch，把图片保存到草稿的 assets 子目录；在讲稿中保留来源。
3. 每次 `upsert_slide` 只传该页的 `page`、`draftDir` 和一整个闭合的 `<section class="slide story" data-notes="…">…</section>`。以草稿目录为基准引用本地图片，如 `./assets/scene.jpg`。重复使用同一页键即可更新该页。
4. `list` 返回按数字升序排列的页键。键可留空档。用 `remove_slide` 删除指定键，其余页键保持稳定；实际投影页码按排序连续排列。
5. 需要可编辑图表或节点绑定的连接线时，按需调用 guide 的 `section:"chart"` 或 `section:"svg"`。数据标签默认 14pt，坐标轴默认 13pt。暗底图表显式设置对应的文字颜色。

## 渲染与修页

调用 `slide_studio_render`，传 `draftDir` 和 `outputPptxPath`。已有完整演示网页时可直接传 `htmlPath` 或 `html`。需要 Windows 桌面 PowerPoint 实机渲染时添加 `officePreview:true`。

阅读返回的 `pages`（页码、字号范围、原生对象）、`morphMatches`（相邻页的同名对象）、`issues`（页码、文本与修复建议）。草稿来源的 `draftPageKeys` 把放映页码映射回页键，例如第 3 页对应数组第三项。对照修复目标页，沿用原键 upsert 后重渲染，检查 error_count 和 warning_count 均为 0。对仍需人工判断的问题如实说明。

核对 `contactSheetPath` 与单页图；若要求实机验收，打开 `officeContactSheetPath`，检查实际 PowerPoint 的字体、裁切和叠放。交付实际生成的 PPTX、离线网页和所需预览路径。
