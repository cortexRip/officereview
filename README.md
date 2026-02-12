# OfficeView

一个基于 Vue 3 + TypeScript + Vite 的本地文档预览项目，支持浏览器内预览：

- PPTX（含切页、缩略图、放映模式、部分动画、音频）
- DOCX（文档内容与目录）
- PDF（分页渲染与缩放）

> 说明：本项目目标是提供可用的在线预览体验，不是 Microsoft Office / WPS 的完整渲染引擎。

---

## 功能特性

### 文档上传

- 支持拖拽上传和点击上传
- 支持文件类型：`.pptx`、`.docx`、`.pdf`

### PPTX 预览

- 幻灯片缩略图导航
- 主视图翻页（按钮、鼠标滚轮、键盘）
- 放映模式（全屏、工具栏、快捷键）
- 已实现的基础动画与切换效果（部分）
- 解析并播放 PPT 关联音频（若存在）

### DOCX 预览

- 使用 `docx-preview` 渲染文档
- 支持缩放与翻页感知
- 支持目录提取与侧栏导航（基于标题/样式识别）

### PDF 预览

- 使用 `pdfjs-dist` 渲染
- 支持缩放、分页、滚动预览
- 大文档场景下的按需渲染优化

---

## 技术栈

- Vue 3 (Composition API)
- TypeScript
- Vite
- JSZip（解析 `.pptx` 压缩包）
- pdfjs-dist（PDF 渲染）
- docx-preview（DOCX 渲染）

---

## 快速开始

### 1. 安装依赖

```bash
npm install
```

### 2. 启动开发环境

```bash
npm run dev
```

### 3. 生产构建

```bash
npm run build
```

### 4. 本地预览构建产物

```bash
npm run preview
```

---

## 项目结构

```text
.
├─ public/
├─ src/
│  ├─ components/
│  │  ├─ SlideRenderer.vue
│  │  ├─ WordViewer.vue
│  │  └─ PdfViewer.vue
│  ├─ utils/
│  │  └─ pptxParser.ts
│  ├─ types/
│  │  └─ pptx.ts
│  ├─ App.vue
│  └─ main.ts
├─ package.json
└─ vite.config.ts
```

---

## 已知限制（重要）

由于 PPTX 规范复杂度较高，当前版本与 WPS/Office 仍存在差异，典型包括：

- 部分高级动画（强调、退出、路径动画、触发器）未完全支持
- 少量复杂版式在字体、行高、对齐上可能存在偏差
- SmartArt、图表、OLE、部分矢量格式（如 EMF/WMF）支持有限
- 高级视觉效果（部分 3D、发光、倒影等）未完整覆盖

如果你有复现文件，欢迎提 Issue（附文件或截图 + 页码 + 期望效果）。

---

## Roadmap

- [ ] 完善占位符与母版样式继承
- [ ] 增强图片裁剪与填充策略
- [ ] 增强文本排版一致性（字号、行距、对齐）
- [ ] 扩展动画支持矩阵
- [ ] 提升复杂文档渲染性能

---

## 贡献指南

欢迎 PR / Issue：

1. Fork 本仓库
2. 新建分支：`feat/xxx` 或 `fix/xxx`
3. 提交变更并说明影响范围
4. 发起 Pull Request

建议在提交前执行：

```bash
npm run build
```

---

## License

当前仓库暂未添加 LICENSE 文件。若你计划对外开源，建议尽快补充（如 MIT）。

