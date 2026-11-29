# `dsh-plugin-slide-studio` — DeepSeek Harness (`dsh`) 专属双栖演示文稿插件

专为在本地电脑安装使用 **[DeepSeek Harness (`@deepseek-ai/dsh`)](https://github.com/deepseek-ai/deepseek-harness)** 的用户量身打造的 **Cordis 原生插件 + 内嵌技能包**。

针对刚安装完 `dsh` 的**空白环境痛点**（电脑上没有 Python、没有 C++ 编译环境、甚至当前 `dsh` profile 未开启 bash 终端或文件写入工具），本插件采用 **100% 纯 Node.js + 系统自带浏览器（Edge / Chrome）** 架构，通过 `ctx.tools` 与 `ctx.skills` 直接为 `dsh` 注入全闭环 PPT 渲染能力。

---

## ✨ 为什么专为 `dsh` 重新设计？

1. **空白 `dsh` 装上即用（自带原生模型工具）**：
   - 即使你的 `dsh` 没有配置命令行或文件读写工具，模型也可直接把生成的 HTML 源码字符串传给内置工具 `slide_studio_render`，一键在指定路径（如桌面 `~/Desktop/答辩.pptx`）生成双栖成果。
2. **零 Python 依赖、零原生 C++ 编译依赖**：
   - `npm install` 仅安装 `pptxgenjs`、`playwright-core`、`jszip` 三个纯 JS 包（3 秒装完，永不卡 `node-gyp` 编译）；
   - 自动调用系统自带的 **Microsoft Edge**（Windows 10/11 预装）或 **Google Chrome** 完成像素级 DOM 测量、原生 OOXML XML DOM 动画后处理与高清缩略图矩阵合成。
3. **满血双栖输出（可编辑 `.pptx` + 60fps 独立网页 `.html`）**：
   - **PowerPoint 端**：原生可编辑富文本、原生数据表 (`<a:tbl>`)、原生图表 (`doughnut` / `pie` / `bar` / `horizontalBar` / `line`)、画布外群组摄像机平滑转场 (`Camera Rig Morph`: 四向拼合 / 视差推镜 / 阶梯升起) 与图表轮盘生长动效；
   - **网页放映端**：默认同步生成单文件离线 `*-web.html`（内联 CSS/JS 与 Base64 图片），双击即享 5 种 60fps 空间转场、激光笔 (`L`)、提词器 (`N`) 与全屏演示 (`F`)；
   - **内置质量硬门禁**：自动拦截文字超出 `720px` 画布、元素重叠、未授权暗墨青绿底色与空 `div` 伪造图表，并将精确修复坐标反馈给 DeepSeek 模型自动重排。

---

## 🚀 极速安装（电脑只需装好 Node.js 18+ 与 `dsh`）

### 方式一：通过 npm 安装（若已发布至 npm 公共源，支持插件市场直接搜索）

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
*(若在其他目录执行，请将 `./` 替换为 `dsh-plugin-slide-studio` 的绝对路径。)*

### 3. 启动 `dsh` 直接对话制作 PPT！

```bash
npx @deepseek-ai/dsh web
```

打开 `http://127.0.0.1:3080` 后，直接输入 `/slide-studio` 或用大白话对 DeepSeek 说：
> “帮我做一份 6 页的《校园二手教材流转小程序》课程答辩 PPT，配色明快清爽，包含业务架构、单件经济测算表和增长图表，保存到 `~/Desktop/二手书答辩.pptx`。”

---

## 🔧 插件注入的能力清单

| 类型 | 标识符 | 作用说明 |
| :--- | :--- | :--- |
| **Tool** | `slide_studio_guide` | 向模型提供 7 套明快主题色板、`1280×720` Bento 布局类名、原生图表 JSON 规范与起手模板 |
| **Tool** | `slide_studio_media` | 免密检索 Openverse / Wikimedia Commons 高清商用图，并按目标像素框执行焦点居中裁切 |
| **Tool** | `slide_studio_render` | 直接接收 `html` 字符串或路径，输出原生可编辑 `.pptx` + 独立离线 `*-web.html` + `contact-sheet.png` 并返回排版体检报告 |
| **Skill** | `/slide-studio` | 当宿主启用 `@deepseek-ai/dsh-skill` 时自动注册进技能目录（也支持运行 `npx dsh-slide-studio install-skill` 写入项目 `.agents/skills/`） |

---

## 📄 License

[MIT](./LICENSE)
