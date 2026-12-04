---
name: slide-studio
description: 在 DeepSeek Harness 中按页制作、修改和检查演示文稿，纯净导出唯一原生可编辑 PowerPoint（.pptx）。用于路演、答辩、实验和策展汇报，或显式调用 /slide-studio。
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
3. **主动配图或光学转场**：封面与至少 1–2 页关键场景调用 `slide_studio_media` 检索并裁切实景图存到 `<draftDir>/assets/`（导出后图片已内嵌进 `.pptx`，随草稿清理不在用户工作区残留），或配合 `data-optical`（`orbital-dial` / `aperture-iris` / `parallax-prism` / `cinematic-pan` / `custom`）营造电影级跨页平滑转场。

## 逐页建稿，稳态防截断（零垃圾文件残留）

1. 调用 `slide_studio_draft` 传 `action:"init"`、`title` 与 `world`（**省略 `draftDir`**，工具会自动在系统临时目录分配隔离草稿目录并返回 `draftDir` 路径，绝不污染用户工作区）。
2. 每次 `upsert_slide` 只传 `page`、上一步返回的 `draftDir` 和一页完整闭合的 `<section class="slide ...">…</section>`。本地图片统一存放在 `<draftDir>/assets/` 并用相对路径（如 `./assets/hero.png`）引用。
3. 需要可编辑图表或节点绑定连接线时，调用 `slide_studio_guide` 的 `section:"chart"` 或 `section:"svg"`。横条图自动保持从上到下顺序，可用 `valueSuffix:"%"` 保留百分号与小数；圆环图带 `centerLabel` 与多行图例时高度至少 `250px` 或设 `legendPos:"r"`。

## 渲染体检、清理与纯净单文件交付

1. 调用 `slide_studio_render`，传 `draftDir`、`outputPptxPath` （最终定稿编译时可加 `cleanupSource:true`，需看图返修时先保留草稿）（**禁止传 `standaloneHtmlPath`**，除非用户明确要求同时导出网页版；Windows 上如需 PowerPoint 实机自检可传 `officePreview:true`，预览图默认写入系统临时目录）。
2. 仔细阅读返回的 `pages`（字号范围、原生对象统计）、`morphMatches` 与 `issues`。若存在告警，`cleanupSource:true` 会保留草稿以便局部 `upsert_slide` 修复并重渲染，直到 `error_count` 与 `warning_count` 均为 `0`（零告警定稿时会自动清理临时草稿目录）。
3. **视觉核验与唯一交付物契约**：若当前模型支持看图，读取临时目录中的 `contactSheetPath`（或 `officeContactSheetPath`）自检排版；若不支持看图，勿重复报错重试，直接依据零告警结构化体检报告定稿。若验收后草稿目录仍在，调用 `slide_studio_draft({action:"clean", draftDir})` 清理；再删除本次临时预览目录与下载配图，不删除用户原始素材。**最终向用户汇报时，目标目录与回复中只保留并只呈交唯一 `.pptx` 文件，严禁将中间 HTML、网页版或预览拼图一并呈上！**
