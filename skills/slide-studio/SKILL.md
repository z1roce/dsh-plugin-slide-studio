---
name: slide-studio
description: 使用双栖 HTML2PPTX 引擎在 DeepSeek Harness (dsh) 中制作、美化演示文稿，一键同步生成原生可编辑 PowerPoint (.pptx，含摄像机平滑 Morph 与图表动态生长) 及 60fps 独立交互网页版 (.html)。当用户提及做 PPT、幻灯片、路演、答辩课件或调用 /slide-studio 时触发。
user-invocable: true
---

# Slide Studio for DeepSeek Harness (`dsh`)

本技能与 `dsh-plugin-slide-studio` 原生工具深度绑定。**即使当前 `dsh` 会话未启用 bash 终端或文件写入工具，你也只需直接调用以下原生工具即可独立完成从配图到导出 `.pptx` 与 `.html` 的全闭环**。

---

## 一、标准三步工具流（优先使用原生工具）

1. **查阅视觉组件与起手骨架（可选）**：
   - 调用 `slide_studio_guide` 获取内置 `slide-base.css` 常用 Bento 类名、7 套无脏墨绿明快主题变量及标准 HTML 起手模板。
2. **智能配图（按需）**：
   - 当封面、产品场景或人物案例需要真实摄影图时，调用 `slide_studio_media`（`action: "search"` 检索候选图，`action: "fetch"` 下载并按目标宽高裁切保存为本地 PNG），在 HTML `<img>` 中引用返回的本地路径。
3. **一键渲染与排版门禁闭环（核心必调）**：
   - 编写完整的 `1280×720` HTML 演示文稿源码，直接传给 `slide_studio_render` 工具的 `html` 参数，并指定 `outputPptxPath`（例如 `~/Desktop/课题答辩.pptx`）。
   - `slide_studio_render` 会自动在后台完成：
     - 像素级 DOM 测量与全树质量体检（拦截垂直溢出 `720px`、元素遮挡重叠、未授权暗墨青绿底色、空 `div` 伪造图表）；
     - 输出 **100% 原生可编辑 `.pptx`**（含画布外群组摄像机平滑 `Camera Rig Morph`、原生图表 `wheel/wipe` 生长动效、原生表格与演讲备注）；
     - 同步输出**单文件离线 60fps 交互网页版 `.html`**（内联全部 CSS/JS 与 Base64 图片，支持 5 种空间转场、激光笔 `L`、提词器 `N`、全屏 `F`）及 `contact-sheet.png` 缩略图总览。
   - **自检循环**：若 `slide_studio_render` 返回 `ok: false`（`error_count > 0`），必须依据返回的 `issues` 精确删减或调整对应页的字号/卡片间距，再次调用 `slide_studio_render` 直至 `error_count === 0`！

---

## 二、7 套高颜值明快主题路由（严禁脏暗墨绿底色！）

根据课题具体物象在 `<body data-theme="主题名">` 中声明（非农林湿地植物课题严禁使用青绿/墨绿底色）：

| `data-theme` 值 | 视觉色调 | 适用题材 |
| :--- | :--- | :--- |
| `cobalt-pitch` | 深海钴蓝封面 + 冷白底 + 电光橙强调 | 创业路演、软件工程系统、医疗洁净、互联网产品 |
| `academic-indigo` | 学术群青 + 灰白底 + 琥珀金强调 | 课程设计答辩、开题汇报、算法实验 |
| `coral-editorial` | 珊瑚暖橙 + 暖白卡纸 + 天青点缀 | 校园生活服务、消费洞察、文创策划、社科调研 |
| `burgundy-ivory` | 绛红鎏金 + 象牙米白 | 人文历史、公共政策、名著导读 |
| `xuan-ink` | 宣纸暖米 + 徽墨 + 朱砂印泥 | 古典文学、园林建筑、非遗传统美学 |
| `obsidian-cyber` | 深邃黑曜 + 霓虹青紫 | 仅限网络安全、底层终端、大模型算力基建 |
| `fresh-emerald` | 清润竹青 + 晨雾白 | 仅限农林生态、湿地环保、双碳新能源 |

---

## 三、字号金字塔、原生图表与双栖动效契约

1. **引入内置设计系统与放映器**：
   在 `<head>` 中直接写虚拟路径（`slide_studio_render` 会自动解析并在独立 `.html` 中内联打包）：
   ```html
   <link rel="stylesheet" href="@slide-studio/assets/slide-base.css">
   <script defer src="@slide-studio/assets/slide-player.js"></script>
   ```
2. **科学字号与防溢出铁律**：
   - 画布严格 `1280px × 720px`（`section.slide { padding: 30px 48px 24px; }`）；
   - 封面标题 `40-46px`，内页观点型标题 `.slide-title` `26-28px`（单行），卡片标题 `.card-title` `17-18.5px`，正文列表 `13.5-14.5px`（每张卡片最多 2-3 条精炼要点），KPI 大数 `.kpi-val` `28-34px`；单页卡片不超过 5 张。
3. **原生可编辑图表与表格（严禁用空 `div` 涂色伪造进度条/柱子！）**：
   - 环形图：`<div style="height:220px" data-ppt-chart='{"type":"doughnut","labels":["项A","项B","项C"],"values":[58,27,15],"colors":["#2563EB","#F97316","#94A3B8"],"centerLabel":"58%","centerSubLabel":"核心占比"}'></div>`
   - 柱状/条形图：`<div style="height:220px" data-ppt-chart='{"type":"bar","categories":["Q1","Q2","Q3","Q4"],"series":[{"name":"营收","values":[18,32,51,76],"color":"#2563EB"},{"name":"净利","values":[4,11,22,35],"color":"#F97316"}]}'></div>`
   - 对比与财务测算明细一律使用 `<table class="data-table">`。
4. **双栖转场与提词**：
   - 每页 `<section class="slide">` 添加 `data-transition="bento-spring|spatial-3d|depth-warp|liquid-diagonal"`、`data-ppt-rig="bento-assemble|parallax-slide|stagger-rise"` 及 `data-notes="口语化演讲逐字稿"`（严禁画任何虚线圆环或遮挡性装饰框）。
