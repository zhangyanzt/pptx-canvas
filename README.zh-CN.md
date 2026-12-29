# pptx-canvas

**高精度、零框架依赖的纯浏览器端 OOXML PowerPoint（`.pptx`）→ HTML5 Canvas 2D 渲染引擎。**

[English](./README.md) | 简体中文

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Zero Framework](https://img.shields.io/badge/Framework-None%20(Vanilla%20JS)-14b8a6.svg)](#架构设计)
[![ECMA-376 Preset Shapes](https://img.shields.io/badge/ECMA--376%20Shapes-186-2563eb.svg)](#核心特性)
[![Production Showcase](https://img.shields.io/badge/线上实战应用-SlidesVideo.com-0f172a.svg)](https://slidesvideo.com)
[![Online Demo](https://img.shields.io/badge/在线体验-GitHub%20Pages%20Demo-2563eb.svg)](https://zhangyanzt.github.io/pptx-canvas/demo/)

`pptx-canvas` 直接在用户浏览器内解析 `.pptx` 文件，并将每一页幻灯片高保真渲染为高清 HTML5 `<canvas>`——完整还原 **母版与版式继承、品牌主题配色、186 种 ECMA-376 预设矢量图形、嵌套旋转组合、表格、图表、SmartArt 与富文本排版**，同时自动提取每页的 **PowerPoint 演讲者备注（Speaker Notes）** 与结构化正文文本。

无需部署 LibreOffice 渲染服务器，无需 Headless Chrome 容器，文件不离开用户电脑，且不绑定任何前端框架（无 React / Vue 依赖）。

> **真实线上应用场景：** `pptx-canvas` 抽离自并持续运行于 **[SlidesVideo.com](https://slidesvideo.com)** —— 一款隐私优先的免费在线 [PPT / 幻灯片转视频工具](https://slidesvideo.com)，直接在浏览器内将 PowerPoint、Google Slides 与 PDF 演示文稿转换为带配音与 `.srt` 字幕的 1080p MP4/WebM 视频。

---

## 真实生产场景：[SlidesVideo.com](https://slidesvideo.com)

市面上大多数「PPT 转视频」网站有两个常见痛点：要么把用户的商业计划书/内部培训课件上传到远端 LibreOffice 集群转换（隐私风险高、服务器成本高），要么用 AI 强行把用户精心排好的品牌幻灯片替换成千篇一律的公版模板。

**[SlidesVideo.com](https://slidesvideo.com)** 以 `pptx-canvas` 作为底层浏览器渲染引擎，一次性解决了隐私、成本与品牌还原三大难题：

| 链路层级 | 职责 | 技术实现 |
|---|---|---|
| **1. 高保真本地渲染** | 在访客浏览器内解包 `.pptx`，计算 4 层 OOXML 主题/母版/版式继承，直接输出 1080p Canvas 画面，保留原品牌配色、Logo、矢量图形、表格与图表 | **`pptx-canvas`**（本项目） |
| **2. 讲稿与演讲者备注提取** | 自动读取每页内置演讲者备注（`notesSlide*.xml`）与可见幻灯片文字（`titleText` + `bodyLines`），直接填充逐页口播讲稿与字幕编辑器 | **`pptx-canvas`** + [SlidesVideo.com](https://slidesvideo.com/ppt-to-video) |
| **3. AI 生成讲稿与多语种配音** | 仅传输纯文本大纲/讲稿即可一键生成自然口语讲稿与 8 语种 AI 配音，或直接在浏览器内逐页录制麦克风 / 上传 MP3 音轨 | [SlidesVideo.com](https://slidesvideo.com) |
| **4. 1080p 视频与 `.SRT` 导出** | 直接将 `pptx-canvas` 渲染出的 Canvas 帧流（`captureStream()`）与 Web Audio 音轨、淡入淡出转场、烧录字幕合成为可下载的 1080p MP4/WebM 视频 | [SlidesVideo.com](https://slidesvideo.com) |

### 在线体验真实效果
- **[Slides to Video Converter（综合版）](https://slidesvideo.com/)** — 直接拖入任意 `.pptx`、`.pdf` 或幻灯片图片，实时预览 `pptx-canvas` 的渲染效果。
- **[PowerPoint 转视频（PPTX to MP4）](https://slidesvideo.com/ppt-to-video)** — 体验母版/版式还原、演讲者备注自动导入与 1080p 带声视频导出。
- **[Google Slides 转视频](https://slidesvideo.com/google-slides-to-video)** — 无需付费 Workspace 订阅，直接在浏览器会话中导出公开或私有 Google Slides 并转为视频。
- **[PDF 转视频（Keynote / Canva / Beamer）](https://slidesvideo.com/pdf-to-video)** — 当 PPT 使用了本机未安装的商业专有字体时，可先导出 PDF 以 100% 锁定字形。

---

## 为什么做 Canvas 2D 原生渲染引擎？

常见的浏览器端 PPTX 解析方案通常把幻灯片翻译成多层嵌套的 HTML `<div>`，容易出现 CSS 盒模型偏移、多层嵌套旋转错位、预设矢量图形缺失，且在做 PNG/视频导出时极易遇到 `html2canvas` 跨域污染与字体截断问题。

| 方案对比 | 服务器成本 | 数据隐私 | 嵌套旋转与 186 种矢量图形 | 视频流 / PNG 直接导出 | 框架绑定 |
|---|---|---|---|---|---|
| **服务端 LibreOffice + FFmpeg** | 高（高内存/CPU 容器） | 需上传文件至服务器 | 高 | 需维护服务端转码队列 | 无 |
| **HTML / DOM 渲染方案** | 无 | 纯前端 | 部分支持（CSS 近似） | 脆弱（依赖截图库，易偏位） | 常绑定特定框架 |
| **`pptx-canvas`（Canvas 2D OOXML）** | **零服务器成本** | **100% 本地浏览器运行** | **原生 Canvas 仿射矩阵 + 186 种 ECMA-376 Path2D** | **原生 `toDataURL()` / `captureStream()`** | **零依赖（纯 Vanilla JS）** |

---

## 核心特性

- **1:1 逻辑点坐标系**：严格按 PowerPoint EMU 单位（`12700 EMU = 1 pt`）建立逻辑画布并等比缩放至 720p / 1080p / 4K Canvas，彻底消除文字与形状累积错位。
- **完整 4 层 OOXML 样式继承**：按 `presentation.xml`（`defaultTextStyle`）→ `slideMaster`（`txStyles`、`clrMap`、母版装饰元素与占位符）→ `slideLayout`（`clrMapOvr`、`showMasterSp`、版式占位符位置与样式）→ `slide`（`spTree`）逐层解析覆盖。
- **全套 186 种 ECMA-376 预设图形 + `custGeom` 公式引擎**：内置根据 ISO/IEC 29500-1 Annex D 编译的紧凑图形表（`data/preset-shapes.json`）及实时几何公式求值器（支持 `avLst`/`gdLst`/`pathLst`/`arcTo` 360° 弧拆分、多路径明暗填充模式、`stroke="false"` 标记及图形专属 `<rect>` 内接文本框）。
- **原生 Canvas 仿射矩阵栈（`p:grpSp`）**：精确支持任意层级的嵌套组合坐标系（`chOff`/`chExt`）、旋转（`rot`）与水平/垂直翻转（`flipH`/`flipV`）。
- **完整 OOXML 色彩与变换引擎**：支持 `srgbClr`、`schemeClr`（结合 `clrMap` 与 `phClr`）、`prstClr`、`sysClr`、`scrgbClr`、`hslClr`，以及 `lumMod`/`lumOff`、`satMod`/`satOff`、`hueMod`/`hueOff`、`tint`/`shade`、`alpha`、`p:style` 引用、线性/径向渐变与外阴影。
- **高精度富文本排版（`a:txBody`）**：基于真实 `fontBoundingBoxAscent`/`Descent` 字形度量，支持 `bodyPr` 内边距、垂直对齐、`anchorCtr`、`normAutofit` 自动缩放、`wrap="none"`、悬挂项目符号（`marL`/`indent`）、自动编号、中日韩/西文混排避头尾换行、多字号基线对齐、主题字体解析（`+mj-lt`/`+mn-lt`/`+mj-ea`/`+mn-ea`）与竖排文字。
- **复杂对象支持**：
  - **图片**：`srcRect` 裁切/留白、拉伸/平铺填充，以及任意预设/自定义图形蒙版裁剪。
  - **表格（`a:tbl`）**：合并单元格（`gridSpan`/`rowSpan`）、`tableStyles.xml` 斑马纹与主题表头、独立四边框与单元格富文本排版。
  - **图表（`c:chart`）**：可选配合 Chart.js v4 渲染柱状图、堆叠柱图、折线图、面积图、饼图、环形图、雷达图、散点图并继承主题色板。
  - **SmartArt（`diagrams/drawing*.xml`）**：自动读取 PowerPoint 预计算好的 DrawingML 几何图形直接渲染。
- **演讲者备注与文本摘要提取**：自动提取 `ppt/notesSlides/notesSlide*.xml` 演讲者备注以及每页 `titleText`、`bodyLines`，天然适配视频字幕、检索索引或 AI 讲稿工作流。

---

## 架构设计

```mermaid
flowchart LR
  A[".pptx 文件 / ArrayBuffer"] --> B["JSZip 本地解包与路径索引"]
  B --> C["OOXML 4 层继承解析\n(presentation -> master -> layout -> slide)"]
  C --> D["主题配色与色彩变换引擎\n(clrMap, schemeClr, lumMod, tint/shade)"]
  C --> E["几何公式引擎\n(186 种 ECMA-376 图形 + custGeom -> Path2D)"]
  C --> F["富文本排版引擎\n(字形度量、自动缩放、CJK/西文混排)"]
  C --> G["表格、图表 (Chart.js)、图片与 SmartArt"]
  D & E & F & G --> H["HTML5 Canvas 2D\n(仿射变换矩阵栈)"]
  H --> I["RenderResult\n(高清 Canvas[]、演讲者备注、标题与正文)"]
  I --> J["上层应用场景\n(在线预览、导出 PNG、\n或 SlidesVideo.com 1080p 视频合成)"]
```

---

## 快速上手

### 1. 浏览器直接引入（零构建）

```html
<input id="picker" type="file" accept=".pptx" />
<div id="stage"></div>

<script src="https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js"></script>
<!-- 可选：需要渲染 PPT 内嵌图表时引入 Chart.js v4 -->
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<script src="./dist/pptx-canvas.min.js"></script>

<script>
  document.getElementById('picker').addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const result = await window.PptxCanvas.parseAndRender(file, {
      maxWidth: 1920,
      shapesUrl: './data/preset-shapes.json',
      onProgress: (idx, total, msg) => console.log(`[${idx + 1}/${total}] ${msg}`),
    });

    const stage = document.getElementById('stage');
    stage.innerHTML = '';
    for (const slide of result.slides) {
      stage.appendChild(slide.canvas);
      if (slide.notes) console.log(`第 ${slide.slideNumber} 页演讲者备注：`, slide.notes);
    }
  });
</script>
```

### 2. ES Module 引入（Vite / Next.js / React / 现代前端工程）

```js
import JSZip from 'jszip';
import Chart from 'chart.js/auto'; // 可选
import { parseAndRender } from 'pptx-canvas';
import presetShapes from 'pptx-canvas/preset-shapes.json';

export async function renderDeck(pptxFile) {
  return parseAndRender(pptxFile, {
    maxWidth: 1920,
    maxSlides: 120,
    jszip: JSZip,
    chart: Chart,
    presetShapes, // 打包内联，无需额外网络请求
    onProgress: (idx, total, msg) => console.log(idx + 1, total, msg),
  });
}
```

### 3. 将渲染结果接入浏览器端视频合成

每页输出都是标准 `HTMLCanvasElement`，可直接接入 `canvas.captureStream(30)` + `MediaRecorder` 合成 1080p 视频（即 **[SlidesVideo.com](https://slidesvideo.com)** 的核心底层链路），完整极简示例见 [`examples/slides-to-video-canvas.js`](./examples/slides-to-video-canvas.js)。

### 4. 本地运行交互式 Demo 与测试

```bash
npm test
npm run demo
# 浏览器打开 http://localhost:3000/demo/ 拖入任意 .pptx 即可测试
```

---

## 已知边界与工程取舍

1. **专有桌面字体**：浏览器只能使用用户本机已安装或通过 `@font-face` 加载的字体（引擎已内置常见 Office/中文字体映射栈）。若 PPT 使用了未安装的商业专有字体，建议先导出为 PDF 再进行像素级渲染（可参考 [SlidesVideo PDF 转视频方案](https://slidesvideo.com/pdf-to-video)）。
2. **旧版二进制 `.ppt`**：仅支持现代 OOXML `.pptx` 格式，旧版 `.ppt` 需先在 PowerPoint / Google Slides / LibreOffice 中另存为 `.pptx`。
3. **动态动画与内嵌视频**：聚焦静态高清帧渲染（适用于缩略图、文档预览、PNG 导出与逐页配音视频制作），不回放 PowerPoint 时间轴动画（`p:timing`）或页面内嵌视频。
4. **3D 立体效果与艺术滤镜**：高级 3D 镜头/材质（`a:sp3d`）会降级为干净的 2D 平面图形渲染。

---

## 开源协议

基于 [MIT License](./LICENSE) 开源。由 **[SlidesVideo.com](https://slidesvideo.com)** 抽离并维护，欢迎提交 Issue、最小复现 `.pptx` 样本与 PR！
