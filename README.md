<div align="center">

# Online Edit Office · 云协办公

**100% 纯宽松开源协议（MIT / Apache-2.0 / BSD）的多人实时协同办公全家桶（Word / Excel / PPT / PDF）**

[简体中文](./README.md) | [English](./README.en.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Node.js](https://img.shields.io/badge/Node.js-22%2B%20%7C%2024-339933.svg)](https://nodejs.org/)
[![TypeScript](https://img.shields.io/badge/TypeScript-5.x-3178C6.svg)](https://www.typescriptlang.org/)
[![Yjs CRDT](https://img.shields.io/badge/CRDT-Yjs%20%2B%20Hocuspocus-7C3AED.svg)](https://yjs.dev/)

</div>

---

## 项目简介

**Online Edit Office（云协办公）** 是一套面向企业与团队自托管的高性能在线多人协同办公平台，完整覆盖 **Word 文档、Excel 电子表格、PPT 演示文稿、PDF 批注阅读器** 四大办公引擎。

全栈严格选用 **纯宽松开源协议（MIT / Apache-2.0 / BSD-3-Clause / ISC / PostgreSQL License）**，零 AGPL/GPL/SSPL 传染风险与商业插件绑定；以 **本机桌面软件级 1:1 高保真排版还原与 60FPS 流畅度** 为核心目标，内置 CRDT 无冲突协同、独立 Web Worker 公式计算、10 套开源企业级 Excel 模板、历史快照与纪元号（Epoch）防污染安全回滚。

---

## 核心特性

### 1. 四大高保真协同办公引擎

- **Word 协同文档（TipTap OSS + 自研高保真 `.docx` 解析/导出）**
  - 支持真实 **A4 纸张视图** / 流式视图切换、缩放（75%–150%）、可折叠 **左侧文档大纲**（点击平滑跳转）与实时字数统计。
  - 原生 OOXML `.docx` 高保真导入与导出，保留样式继承、字体/字号/文字色/荧光高亮、下划线/上下标、段落对齐/首行缩进/行距、超链接、分页符、合并单元格（`colspan`/`rowspan`）与底纹表格、内嵌高清图片（转存 S3）。
  - 结合 CSS `content-visibility: auto` 与节流大纲解析，十万字长文档多人并发编辑仍流畅不卡顿。
- **Excel 协同表格（Univer OSS + 独立公式 Web Worker + 10 套开源企业模板）**
  - 公式引擎运行于独立 **Web Worker** 线程，结合 `requestAnimationFrame` 增量帧同步，五万单元格 + 万级动态公式下滚动与输入保持桌面级响应。
  - 支持 `.xlsx` 高保真导入与导出（保留填充色、字体、对齐、边框、数字/货币格式、列宽、行高与冻结窗格）。
  - **内置 10 套纯 MIT 开源中文企业级多表公式模板**：项目进度甘特图、年度部门预算看板、团队 OKR/KPI 考核、销售漏斗 CRM、仓储安全库存预警、研发 Bug 追踪、员工考勤薪资表、商业项目报价单、产线 OEE 日报、团队周排班表（含跨表 `SUMIF`/`COUNTIF`/`IF` 动态公式）。
- **PPT 协同演示（自研 Yjs 矢量幻灯片引擎 + 1:1 `.pptx` 解析/导出）**
  - 完整还原真实 `.pptx` 宽屏版式、母版/主题色、矢量形状（六边形/箭头/圆角卡片/流程连线）、内嵌柱状图 SVG、图片裁剪（`srcRect`）、合并单元格表格与逐边边框、页内超链接跳转与演讲者备注。
  - 支持左侧微缩预览条、快捷键操控、**F5 全屏演示放映** 与标准 `.pptx` 导出。
- **PDF 协同阅读与批注（PDF.js + `pdf-lib` 矢量固化导出）**
  - **连续多页视口虚拟化滚动**（`IntersectionObserver` 按需挂载画布，百页 PDF 仅常驻 2–4 个活跃画布）+ 单页模式切换。
  - 左侧懒加载 **缩略图导航**（带每页批注数角标）与 **原生书签目录**、**原生文本层（`TextLayer`）划选复制**、`Ctrl+F` 跨页全文检索、适应宽度、`Ctrl+滚轮` 缩放、90° 旋转。
  - 支持多人实时高亮、手绘墨迹（Ramer-Douglas-Peucker 路径抽稀）与中文便利贴批注，并提供 **无批注原件 PDF / 含协同批注 PDF** 双模式导出。

### 2. 企业级多人协同与数据可靠性架构

- **统一 `Y.Doc` 契约与单人隔离撤销**：所有引擎共用单根 `Y.Doc`（`prosemirror` / `workbook` / `slides` / `pdfLayers` / `comments`），基于 `Y.UndoManager` 实现互不干扰的单人撤销/重做。
- **服务端字段级 RBAC 防越权**：支持 `所有者 / 编辑者 / 评论者 / 仅查看` 四级权限；服务端 `beforeHandleMessage` 实时解析 Yjs 更新包，严禁评论者越权篡改正文。
- **L1 微批 WAL + L2 Zstd 压缩快照 + Epoch 安全回滚**：高频写入经微批 WAL 落盘与自动 Zstd 压实；版本回滚时自动创建保护点并晋升文档纪元号（Epoch），广播强制在线客户端平滑切换，杜绝离线旧缓存覆盖回滚结果。
- **离线编辑与自动保存感知**：集成 `y-indexeddb` 按用户隔离本地缓存，顶部实时展示「已自动保存 / 同步中 / 离线已存本地」状态，支持 `Ctrl+S` 主动打点与全套桌面快捷键。
- **批量导入与回收站**：支持 `.docx` / `.xlsx` / `.pptx` / `.pdf` 拖拽批量上传解析，以及软删除、回收站恢复与永久清理。

---

## 技术栈与纯宽松协议清单

| 模块 | 核心组件 | 开源协议 |
| :--- | :--- | :--- |
| 前端框架与构建 | React 19 + TypeScript + Vite 6 | MIT |
| 协同 CRDT 与同步 | Yjs + Hocuspocus OSS + y-indexeddb | MIT |
| Word 引擎 | TipTap OSS + ProseMirror + JSZip + Saxes | MIT / ISC |
| Excel 引擎 | Univer OSS (`@univerjs/presets`) + ExcelJS | Apache-2.0 / MIT |
| PPT 引擎 | 自研 Yjs 矢量引擎 + PptxGenJS + JSZip + Saxes | MIT / ISC |
| PDF 引擎 | PDF.js (`pdfjs-dist`) + `pdf-lib` | Apache-2.0 / MIT |
| 后端 API 与存储 | Fastify 5 + PostgreSQL 16 + Valkey 8 + SeaweedFS (S3) | MIT / PostgreSQL / BSD-3-Clause / Apache-2.0 |

---

## 多人并发压测表现

在单机开发环境下执行 [multi-user-complex-stress.mjs](benchmarks/multi-user-complex-stress.mjs)（25 人并发 × 复杂重负载文档）的实测数据：

| 引擎 | 压测复杂数据规模 | 并发人数 | 吞吐 (ops/s) | 端到端 p50 延迟 | 端到端 p95 延迟 | 100% 状态收敛 |
| :--- | :--- | :---: | :---: | :---: | :---: | :---: |
| **Word** | 150 富文本段落 + 10 表格（约 1.6 万字） | 25 | 1,136.3 | **3.67 ms** | 7.45 ms | ✅ |
| **Excel** | 50,000+ 单元格 + 10,000+ 动态公式（2 表） | 25 | 1,327.5 | **1.32 ms** | 2.18 ms | ✅ |
| **PPT** | 20 页 × 40 矢量元素（800+ 节点） | 25 | 209.2 | **7.35 ms** | 10.23 ms | ✅ |
| **PDF** | 预置 600 条高亮与中文便利贴批注 | 25 | 1,111.3 | **1.22 ms** | 2.24 ms | ✅ |

> 在 URL 后追加 `?perf=1`（如 `http://localhost:4120/?perf=1`）可开启内置实时性能探针，实时查看帧率（FPS）、主线程长任务（>50ms）、远端同步帧与 JS 堆内存。

---

## 目录结构

```text
online-edit-office/
├── apps/
│   ├── api/                 # Fastify API：文档 CRUD、RBAC 权限、高保真文件导入、快照与 Epoch 回滚
│   ├── collab/              # Hocuspocus 协同节点：鉴权防越权、L1 微批 WAL、L2 Zstd 压实、Valkey 广播
│   └── web/                 # React + Vite 协同工作台（默认端口 4120）与独立公式 Web Worker
├── packages/
│   └── shared-schema/       # 统一 Y.Doc 契约、Univer/Slide/PDF 桥接模型、10 套 Excel 模板与权限校验
├── infra/
│   ├── docker-compose.yml   # PostgreSQL 16 + Valkey 8 + SeaweedFS (S3)
│   ├── migrations/          # SQL 数据库初始化与升级迁移脚本
│   └── scripts/             # 数据库迁移与本地基础设施启停脚本
└── benchmarks/              # 四引擎多人并发压测与重负载种子数据脚本
```

---

## 快速开始

### 环境要求

- **Node.js 22+（推荐 Node.js 24，原生支持 Zstandard 压缩）**
- **Docker & Docker Compose**（或本地 PostgreSQL 16 + SeaweedFS S3，Valkey 可选）

### 一键启动

```bash
# 1. 克隆仓库并安装依赖
git clone https://github.com/Alvin0209/online-edit-office.git
cd online-edit-office
npm ci

# 2. 生成本地环境变量配置（请勿将包含生产密钥的 .env 提交至仓库）
cp .env.example .env

# 3. 启动基础设施（PostgreSQL 16 + Valkey 8 + SeaweedFS S3）
npm run infra:up

# 4. 执行数据库迁移
npm run db:migrate

# 5. 构建共享模块并同时启动 Web / API / Collab 服务
npm run dev
```

启动完成后，打开浏览器访问 **[http://localhost:4120](http://localhost:4120)**。

> 提示：可同时打开多个浏览器标签页，并在左侧切换演示身份（所有者 / 编辑者 / 评论者 / 仅查看），直接体验多人实时光标跟随、评论者防越权拦截、断网离线续写与历史版本安全回滚。

### 构建、测试与压测

```bash
# 全量 TypeScript 编译与前端生产打包
npm run build

# 运行共享内核 Vitest 单元测试
npm test

# 运行四引擎 25 人并发复杂数据压测（需先启动服务）
node benchmarks/multi-user-complex-stress.mjs

# 停止 Docker 基础设施
npm run infra:down
```

---

## 开源协议

本项目基于 [MIT License](./LICENSE) 开源，可自由用于学习、二次开发与商业项目部署。
