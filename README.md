# `dsh-plugin-slide-studio` (v2.1.1) — DeepSeek Harness (`dsh`) 原生可编辑 PPTX 插件

专为本地 **[DeepSeek Harness (`@deepseek-ai/dsh`)](https://github.com/deepseek-ai/deepseek-harness)** 打造的 **Cordis 原生插件 + 内嵌技能包**。

坚持 **100% 纯 Node.js + 系统自带浏览器（Edge / Chrome）**、**零 Python、零 C++ 原生编译依赖**，普通用户 `dsh plugin add` 装完即用；同时全面升级至最新 `slide-studio` 的杂志级视觉美学、原生光学/自由原语 Morph 转场、原生可编辑 SVG 架构图、教室投影字号体检与多模型防截断分步建稿工具链。

---

## v2.1.1 纯净单文件交付

默认只交付唯一原生可编辑 `.pptx`。HTML、临时 `assets/`、静态预览与 PowerPoint 实机渲染均为系统临时目录中的内部编译/自检中间物，验收后清理；只有用户当次明确要求网页版时才传 `standaloneHtmlPath` / `--standalone-html`。

`cleanupSource: true` / `--cleanup-source` 仅在零错误、零告警且所请求的 Office 验收成功后删除草稿目录（含本地配图），HTML 路径入口只删除源文件；其余临时构建与预览目录由调用方在验收完成后清理。失败时保留返修源稿，清理失败返回 `cleanupError`，草稿内的 PPTX 成品受保护。

## v2.1.0 功能基础

1. **DSH 会话集成与多模型兼容性**：
   - 接入 DSH `workingDirectory` 服务，相对路径按当前会话目录解析，并传递 `execution.signal` 中止信号；
   - 容忍多模型传入的字符串数字、布尔值与整数页键等弱类型参数；补充非视觉模型的结构化体检与内部预览自检指引；
   - `officePreview` 在本次新建的 PowerPoint COM 实例完成渲染后自动退出并释放引用，避免预览进程残留，同时保留用户原有 PowerPoint 会话。
2. **HTML → PPT 文本边界与原生图表修复**：
   - 修复 `<li>` 二次缩进、列表压行及文本框越出卡片右边界；
   - 圆环图通过 `<c:manualLayout>` 锁定绘图区并对齐中心文字，宽容器中的多项图例自动适配至右侧；
   - 横条图保持从上到下的原始顺序，保留小数与单位格式；兼容扁平 `{labels, values}` 图表数据；
   - 默认预览图 `contact-sheet.png` 静态绘制图表，避免导出模式下出现空白图表区域。
3. **内置高定杂志版式组件库**：
   - 新增 `.split-stage`、`.compare-stack`、`.tier-grid`、`.stat-band`、`.quote-block` 与 `.media-split`，覆盖分屏舞台、比较条带、阶梯色卡、指标横带、引语与图文分栏；
   - 调用 `slide_studio_guide({ section: "layouts" })` 即可获取版式示例，与现有四套视觉世界和逐页建稿流程配合使用。

---

## v2.0.0 基础能力

1. **纯 Node.js 零 Python 光学镜头与自由原语 Morph 引擎**：
   - 仅依赖 `pptxgenjs`、`playwright-core`、`jszip` 三个纯 JS 包，无需 Python / Pillow / lxml；
   - 支持 4 种经典光学平滑转场模式：`orbital-dial`（同心光学刻度圆环 + 斜交象限线 + 微阴影）、`aperture-iris`（光圈聚焦镜头）、`parallax-prism`（分面视差棱镜）、`cinematic-pan`（宽幅全景推镜）；
   - 完整支持 **`data-optical="custom"` + `<script type="application/json" data-optical-layers>`** 自由原语编排：支持 PowerPoint 原生几何 `prst`（`parallelogram`、`roundRect`、`ellipse`、`hexagon`、`diamond`、`trapezoid`、`donut` 等）、任意旋转角 `rot`、调节点 `avMap`/`roundAdj`、柔阴影 `shadowOpts`、线性渐变遮罩、自定义转场时长 `data-transition-dur` 及自动 `!!` 跨页 Morph 匹配与等比 `cover` 裁切（`<a:srcRect>`）。
2. **原生 SVG 架构图与可选 `.pptx` 母版占位符保真填页**：
   - 支持 `svg[data-ppt-native]` 导出为 PowerPoint 原生可编辑形状、文本框与节点绑定连接线（`<p:cxnSp>` + `<a:stCxn>`/`<a:endCxn>`）；
   - 内置纯 JS（`jszip`）`.pptx` 母版占位符探查与保真填页模块（`src/template.mjs`）。
3. **彻底去 AI-UI 味 + 4 套真人级视觉世界 + 教室投影字号硬红线**：
   - 内置 4 套克制高质感的真人级视觉世界：`editorial-print`（现代品牌杂志画册）、`swiss-grid`（瑞士工业网格）、`keynote-black`（极简炭黑剧场）、`museum-book`（美术馆策展画册）；
   - 强制教室投影可读性体检：自动检测并定位 `projection-font-too-small`（`<16px`）、`projection-body-small`（长文 `<19px`）、`ai-ui-kicker`（小号全大写英文眉标）、低对比度、画布溢出与伪造图表，返回精确到页码与文本的修复建议；
   - 原生图表数据标签默认 `14pt`、坐标轴 `13pt`，支持自定义颜色与字号。
4. **面向多模型兼容的扁平工具链 + 分步防截断建稿**：
   - 全部工具采用扁平基本类型 Schema（无 `oneOf`/`anyOf`/`allOf`/`$ref` 或深层嵌套），稳定兼容 `kimi-k3.1-pro`、`qwen4-max`、`glm-5.3`、`deepseek-v4.1-flash-1017` 等 OpenAI 兼容模型；
   - 新增 `slide_studio_draft` 分步按页管理草稿（`init` / `upsert_slide` / `remove_slide` / `list`），改单页无需重吐整份 HTML；
   - `slide_studio_render` 支持 `draftDir` / `htmlPath` / `html` 三种入口，返回结构化纯文本体检回执（每页 `minFontPt`/`maxFontPt`、原生对象统计、`morphMatches`、`issues`）+ 预览图矩阵，并可选开启 `officePreview: true` 调用 Windows PowerPoint 桌面版实机渲染。

---

## 🚀 安装与快速上手（只需 Node.js 18+ 与 `dsh`）

### 方式一：通过 npm 安装

```bash
dsh plugin --profile web add dsh-plugin-slide-studio
```

### 方式二：从 GitHub 克隆本地挂载

```bash
git clone https://github.com/z1roce/dsh-plugin-slide-studio.git
cd dsh-plugin-slide-studio
npm install
dsh plugin --profile web add ./
```

### 命令行独立渲染

```bash
# 编译单个 HTML 演示稿
npx dsh-slide-studio render --html "$TEMP/slide-build/deck.html" --out output.pptx --cleanup-source

# 编译分步草稿目录并附加 Windows PowerPoint 实机渲染预览
npx dsh-slide-studio render --draft "$TEMP/slide-build/draft" --out output.pptx --office-preview --cleanup-source

# 仅安装精简版 /slide-studio 技能到项目目录
npx dsh-slide-studio install-skill --target ./.agents/skills/slide-studio
```

---

## 🔧 插件注入的工具与技能清单

| 类型 | 标识符 | 作用说明 |
| :--- | :--- | :--- |
| **Tool** | `slide_studio_guide` | 按需返回 4 套视觉世界、高定杂志版式（`layouts`）、光学/自由原语转场、原生图表或原生 SVG 示例，避免上下文冗余 |
| **Tool** | `slide_studio_draft` | 按页创建、列出、修补、删除和交付后清理演示稿草稿（`init` / `upsert_slide` / `remove_slide` / `list` / `clean`），默认落入系统临时目录不污染工作区 |
| **Tool** | `slide_studio_media` | 免密检索公开配图，并按目标宽高裁切保存为本地 PNG |
| **Tool** | `slide_studio_render` | 接收 `draftDir`、`htmlPath` 或 `html`，默认仅导出纯净可编辑 `.pptx`（预览图写入系统临时目录，支持 `cleanupSource` 定稿自动清理草稿），并返回结构化逐页体检报告 |
| **Skill** | `/slide-studio` | 自动注入精简高信噪比的工作流指南，引导模型完成“选视觉世界 → 定物理转场 → 分步写页 → 渲染体检 → 局部修页至零告警” |

---

## 🧪 本地自测

```bash
npm test
```

---

## 📄 License

[MIT](./LICENSE)
