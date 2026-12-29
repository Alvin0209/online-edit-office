<div align="center">

# Online Edit Office · 云协办公

**100% 纯宽松开源协议（MIT / Apache-2.0 / BSD）的企业级多人实时协同办公全家桶**

*Word 协同文档 · Excel 公式表格（独立 Worker + 10 套开源模板）· PPT 矢量演示 · PDF 阅读批注 · 独立 URL 在线预览（iframe 嵌入）*

[简体中文](./README.md) · [English](./README.en.md) · [llms.txt](./llms.txt)

<sub><em>English TL;DR: 100% pure permissive open-source (MIT / Apache-2.0, zero GPL/AGPL) self-hosted collaborative Word, Excel, PowerPoint &amp; PDF suite + zero-DB stateless URL iframe preview (lightweight kkFileView / ONLYOFFICE alternative without LibreOffice) + pure-MIT MCP server.</em></sub>

[![Live Demo](https://img.shields.io/badge/Live_Demo-GitHub_Pages-16A34A.svg?style=flat-square&logo=githubpages&logoColor=white)](https://alvin0209.github.io/online-edit-office/)
[![Release](https://img.shields.io/badge/Release-v0.6.1-0EA5E9.svg?style=flat-square)](https://github.com/Alvin0209/online-edit-office/releases)
[![License: MITNC-1.0 (MIT + NO CLAUDE)](https://img.shields.io/badge/License-MITNC--1.0_(MIT_%2B_NO_CLAUDE)-DC2626.svg?style=flat-square)](./LICENSE)
[![Permissive Only](https://img.shields.io/badge/Permissive_Stack-Zero_GPL%2FAGPL-10B981.svg?style=flat-square)](#-纯宽松开源协议矩阵与致谢)
[![Node.js](https://img.shields.io/badge/Node.js-22%2B%20%7C%2024-339933.svg?style=flat-square&logo=node.js&logoColor=white)](https://nodejs.org/)
[![TypeScript](https://img.shields.io/badge/TypeScript-5.x-3178C6.svg?style=flat-square&logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![Yjs CRDT](https://img.shields.io/badge/CRDT-Yjs%20%2B%20Hocuspocus-7C3AED.svg?style=flat-square)](https://yjs.dev/)
[![PRs Welcome](https://img.shields.io/badge/PRs-Welcome-F59E0B.svg?style=flat-square)](./CONTRIBUTING.md)

<p>
  <a href="https://alvin0209.github.io/online-edit-office/"><strong>🚀 在线免费体验 (Live Demo)</strong></a> •
  <a href="#-界面预览">界面预览</a> •
  <a href="#-独立-url-文件在线预览模块iframe-一行接入">URL 在线预览</a> •
  <a href="#-核心特性">核心特性</a> •
  <a href="#-系统架构">系统架构</a> •
  <a href="#-多人并发压测数据">并发压测</a> •
  <a href="#-快速开始">快速开始</a> •
  <a href="#-常见问题faq">FAQ</a> •
  <a href="./CHANGELOG.md">更新日志</a> •
  <a href="./llms.txt">llms.txt</a>
</p>

<br />

<img src="./docs/screenshots/ppt-workspace.png" alt="Online Edit Office 工作台全景与 PPT 矢量演示" width="100%" />

</div>

---

## ✨ 为什么选择 Online Edit Office？

企业自建在线协同办公平台时，常常面临两大痛点：**商业闭源套件授权昂贵**，或 **AGPL/SSPL 协议带来闭源二次开发传染风险**。

**Online Edit Office（云协办公）** 从底层存储到前端四大引擎，**100% 严选 MIT / Apache-2.0 / BSD-3-Clause / ISC / PostgreSQL License 纯宽松开源组件**，无任何 GPL/AGPL 传染风险或商业插件绑定；以 **「本机桌面办公软件级 1:1 高保真还原 + 60FPS 流畅协同」** 为设计基准，开箱即可用于企业私有化部署与二次集成。

| 对比维度 | **Online Edit Office（云协办公）** | ONLYOFFICE Docs (CE) | Collabora Online | kkFileView |
| :--- | :--- | :--- | :--- | :--- |
| **开源 / 源码可用协议** | **MITNC-1.0（MIT + NO CLAUDE，禁止 Anthropic/Claude；底层 620+ 依赖 100% MIT/Apache-2.0/BSD/ISC，CI 自动门禁）** | AGPLv3（商用闭源二开受限） | MPL-2.0（底层依赖 LibreOffice） | Apache-2.0 |
| **闭源商业集成安全性** | **无传染风险，可自由嵌入商业 OA / ERP / SaaS** | 需购买商业授权 | 服务端可集成，二开内核受限于 MPL | 仅预览场景可用 |
| **核心能力范围** | **Word + Excel + PPT + PDF 实时协同编辑 + 独立 URL 预览** | 全功能在线编辑（桌面级排版） | 全功能在线编辑（桌面级排版） | 仅单向文件预览（无协同编辑） |
| **是否依赖 LibreOffice / JVM** | **否（纯 Node.js + 浏览器原生引擎，轻量秒启）** | 否（C++ 服务端渲染集群） | 是（LibreOffice 内核） | 是（Spring Boot JVM + LibreOffice） |
| **无数据库 URL `iframe` 预览** | **内置 `/preview` 独立微服务 + HMAC 防篡改水印 + 防下载/打印锁** | 需配合业务回调与 Document Server | 需 WOPI 协议宿主 | 内置 URL 预览（转 PDF/HTML） |
| **多人协同与安全机制** | **Yjs CRDT + 服务端二进制全帧 RBAC + Epoch 安全回滚** | 服务端会话协同 | 服务端 Tile 渲染协同 | 不支持 |
| **AI Agent / MCP 生态** | **内置多模型 AI 助手与专家库 + 远程 Streamable HTTP(`/mcp`) & Stdio MCP（24 项实时协同工具 + Scoped Token + 审计日志）** | 需外部插件 | 需外部集成 | 无 |

> **选型透明说明**：若你需要 100% 桌面级 Word 复杂宏/VBA 执行或动态透视表刷新且可接受 AGPL/商业授权，ONLYOFFICE / Collabora 仍是成熟选择；若你优先看重 **零 GPL/AGPL 商用安全、免 LibreOffice 轻量部署、一行 `iframe` 接入内网预览、TypeScript 全栈可深度二开或 AI MCP 集成**，Online Edit Office 正是为此打造。

---

## 📸 界面预览

### 1. Word 1:1 高保真 A4 排版与实时大纲
支持真实 A4 纸张视图、可折叠左侧文档大纲跳转、字号/配色/荧光高亮/超链接、合并单元格与底纹表格、分页符及原生 `.docx` 高保真导入导出。

<img src="./docs/screenshots/word-editor.png" alt="Word 高保真 A4 排版与文档大纲" width="100%" />

### 2. Excel 独立公式线程表格、交互式图表引擎与 10 套开源企业模板库（`v0.6.0` 升级）
公式计算运行在独立 Web Worker 线程中，支持 50,000+ 单元格与跨表动态公式（`SUMIF`/`COUNTIF`/`IF`）实时联动；内置 **9 类纯 MIT 交互式图表引擎（柱状图、堆叠柱状图、条形图、折线图、面积图、饼图、环形图、柱折双轴组合图、散点图）**（支持公式联动、拖拽缩放、一键切换图型、单独下载 PNG、导出可编辑的 Excel 原生图表与跨表引用、按金额显示格式加宽列），并配备 **AI 一键公式体检、自适应列宽/行高、条件格式数据条/色阶、表头自动筛选、单元格批注** 及 10 套纯 MIT 开源中文企业级模板。

<table>
  <tr>
    <td width="50%">
      <img src="./docs/screenshots/excel-dashboard.png" alt="Excel 预算看板与动态公式" width="100%" />
      <p align="center"><sub>Excel 多表联动预算看板（货币/百分比/风控预警公式）</sub></p>
    </td>
    <td width="50%">
      <img src="./docs/screenshots/excel-templates.png" alt="Excel 开源企业级模板库（10 套）" width="100%" />
      <p align="center"><sub>内置 10 套纯 MIT 开源中文企业级 Excel 模板库</sub></p>
    </td>
  </tr>
</table>

### 3. PDF 连续多页虚拟化阅读器 & 多人协同批注
支持百页 PDF 视口虚拟化流畅滚动、左侧缩略图（含批注角标）与原生书签目录、原生文本层划选复制与浮动批注条、`Ctrl+F` 跨页全文检索与页内精准高亮、实时高亮/墨迹/中文便利贴批注，以及 **「无批注原件 / 含批注固化版」双模式导出**。

<img src="./docs/screenshots/pdf-reader.png" alt="PDF 连续多页阅读与协同批注" width="100%" />

### 4. 企业组织架构目录、`Ctrl+K` 全局指挥台 & 沉浸深色模式（`v0.2.0` 新增）
支持按 `部门 → 小组 → 目录` 多级组织架构归档与子树筛选、桌面级右键菜单、全局 `Ctrl+K` Spotlight 命令检索、侧边栏可折叠拖拽调宽、URL 深度分享链接、锚点线程评论（`@成员` 提醒）以及全工作台亮/暗双主题。

<table>
  <tr>
    <td width="50%">
      <img src="./docs/screenshots/org-command-palette.png" alt="企业组织架构树与 Ctrl+K 全局命令面板" width="100%" />
      <p align="center"><sub>多级组织架构树 + Ctrl+K 全局命令面板（搜文档 / 搜部门 / 快捷操作）</sub></p>
    </td>
    <td width="50%">
      <img src="./docs/screenshots/dark-mode-workspace.png" alt="全工作台沉浸式深色主题" width="100%" />
      <p align="center"><sub>全工作台沉浸式深色模式（侧栏 / 工具栏 / 缩略图 / 画布统一适配）</sub></p>
    </td>
  </tr>
</table>

### 5. 独立 URL 文件在线预览模块 & 跨源 `iframe` 嵌入（`v0.3.0` 新增）
专为企业内网 OA / ERP / 门户 / 审批系统打造的无数据库独立预览模块：对方仅需传入文件 URL，即可一行 `<iframe>` 嵌入只读预览 **Word / Excel / PPT / PDF / 图片**，支持动态对角线防截屏水印、`postMessage` 就绪回调与交互式接入代码生成器。

<table>
  <tr>
    <td width="50%">
      <img src="./docs/screenshots/preview-iframe.png" alt="跨源 OA 宿主页面 iframe 嵌入 Word 文档与动态水印实测" width="100%" />
      <p align="center"><sub>外部 OA 宿主页面跨源 iframe 嵌入 Word（含内嵌图表直出 + 动态水印 + postMessage 回调）</sub></p>
    </td>
    <td width="50%">
      <img src="./docs/screenshots/preview-playground.png" alt="独立 URL 预览交互式测试台与 iframe 代码生成器" width="100%" />
      <p align="center"><sub>访问 <code>/preview</code> 即可打开交互式 URL 预览测试台与一键 iframe 代码生成器</sub></p>
    </td>
  </tr>
</table>

---

## 🚀 核心特性

### 四大高保真协同引擎

- **📝 Word 协同文档（TipTap OSS + 自研 OOXML `.docx` 解析/导出）**
  - 真实 **A4 纸张模式** / 流式模式切换、75%–150% 缩放、左侧 **自动文档大纲**（点击平滑滚动）、节流字数统计与干净的 **A4 `@media print` 打印/另存 PDF**。
  - **商用编辑微交互**：选中划词自动浮现 **BubbleMenu 浮动工具条**（含一键带原文引用的锚点评论）、输入 **`/` 呼出斜杠命令菜单**（11 类内容块键盘直插）、**`Ctrl+V` 剪贴板截图直传 S3**、以及光标进入表格自动弹出的 **表格上下文微工具栏**（增删行列、合并/拆分单元格）。
  - 原生 `.docx` 解析保留样式继承（`styles.xml`）、字体/字号/文字色/荧光高亮、下划线/上下标、段落对齐/首行缩进/行距、超链接、分页符、合并单元格（`gridSpan`/`vMerge`）与底纹表格、内嵌高清图片（自动落盘 S3）。
  - 结合 CSS `content-visibility: auto`，十万字超长文档边接收多人写入边打字仍保持 0 次长任务卡顿。
- **📊 Excel 协同表格（Univer OSS + 独立公式 Web Worker + 10 套 MIT 模板）**
  - 公式计算完全卸载至 **独立 Web Worker**，结合 **`Y.YMapEvent` 真 $O(\Delta)$ 增量同步** 与 `requestAnimationFrame` 批处理重放，五万单元格 + 万级动态公式流畅操作。
  - 支持 **实时协作者单元格光标胶囊**（点击协作者胶囊平滑跳转至其当前编辑单元格）与 **直出 OOXML `.xlsx`/`.xlsm` 1:1 高保真导入**（主题色/Tint、自定义调色板、全部 13 种边框与斜线、60 套内置 Excel 表格样式与 `dxf`、隐藏行列/网格线、`Table1[@Col]` 结构化引用公式转 A1、内嵌图片与浮动图形、富文本、超链接、条件格式、批注与自动筛选；基于 5 套官方 Apache-2.0 Univer 1.6.3 扩展）。
  - **10 套精选开源中文模板**：项目进度甘特图、年度部门预算看板、团队 OKR/KPI 考核、销售漏斗 CRM、仓储安全库存预警、研发 Bug 追踪、员工考勤薪资表、商业项目报价单、产线 OEE 日报、团队周排班表。
- **📽️ PPT 协同演示（元素级 CRDT 矢量引擎 + 1:1 `.pptx` 解析/导出）**
  - **元素级零冲突 CRDT**：逐元素叠加层合并，两名协作者同时编辑**同一页的不同元素**零互相覆盖。
  - 完整还原宽屏 `.pptx` 9 级母版/版式占位符继承、主题色与 `clrMapOvr`、渐变/图案背景、`grpFill` 组合填充、矢量图形、内嵌柱状/饼图 SVG（含底/顶/左/右图例定位）、正/负值 `srcRect` 图片裁剪与底色框、`tableStyles.xml`（含 `fillRef`/`lnRef`）、逐边边框表格、页内超链接跳转与演讲者备注。
  - 支持 **智能磁吸对齐参考线**（6px 吸附画布中心/边距/兄弟元素，按 `Alt` 临时关闭）、左侧缩略图拖拽重排、直传 S3 **在线插图**、**置于顶层/置于底层** 图层调节、**F5 全屏演示放映** 与标准 `.pptx` 导出。
- **📄 PDF 协同阅读与批注（PDF.js + `pdf-lib` 矢量固化导出）**
  - **连续多页视口虚拟化滚动**（`IntersectionObserver` 按需挂载，百页 PDF 仅常驻 2 个画布）与单页模式切换。
  - 懒加载缩略图（带批注数角标）、原生 PDF 书签目录、原生 `TextLayer` **划词浮动批注条**（一键三色多行高亮 / 锚点评论 / 复制）、`Ctrl+F` 跨页搜索与 **页内精确关键词高亮**、适应宽度、`Ctrl+滚轮` 缩放、90° 旋转。
  - 多人实时高亮、手绘墨迹（Ramer-Douglas-Peucker 路径抽稀）与中文便利贴，支持 **无批注原件 PDF / 含批注固化版 PDF** 双模式导出。

### 商用级工作台与企业组织协同

- **🏢 企业级组织架构树**：支持无限级 `部门 → 小组 → 目录` 管理、子树递归筛选、新建/上传时自动归属当前目录，以及单篇/批量文档一键归档移动。
- **⌨️ 桌面级效率与质感**：全局 **`Ctrl+K` Spotlight 命令指挥台**、组织节点与文档卡片 **右键上下文菜单**、**URL 深度分享链接（`?doc=<id>`）**、可拖拽调宽/一键折叠侧栏（`Ctrl+\`）、非阻塞玻璃态浮层 Toast、**亮色/深色双主题**，以及支持 **引用定位 + 嵌套回复 + `@成员` 提醒** 的协同评论面板。
- **[AI 助手、专家库与 MCP 库](./docs/AI_ASSISTANT.md)**
  - 在四类编辑器右下角打开 AI 助手，查看当前文件夹与文档权限。专家库收录 20 位办公专家，按文件类型展示。可搜索技能并多选专家，共同生成一份回答或变更预览。
  - 对话可回看最近 30 轮，点击「上下文」可查看下一次请求携带的历史问答。Excel 支持一次预览多张图表，按轮次查看处理过程和应用状态。
  - 支持服务端模型、自带密钥和本地 Ollama。可预览变更，按需开启自动应用，在 MCP 库中控制目录查询、文档搜索和跨文件读取。Word、Excel 和 PPT 还提供离线工具。
  - **远程 Streamable HTTP（`/mcp`）+ 本地 Stdio MCP 服务**：提供 **24 项实时协同工具**（经由 Collab `openDirectConnection` 实时读写 `Y.Doc` 并毫秒广播给在线浏览器，覆盖 Excel 批量操作/公式填充/动态 `SUMIF` 汇总新表、Word/PPT/PDF 编辑、组织树、ACL、快照回滚与 `preview_create_link` 防篡改水印预览签票），配套 **Scoped API 令牌管理弹窗、高危操作写前自动快照与全链路审计日志**。
- **🔒 诚实持久化保存态、全帧 RBAC 与 Epoch 安全回滚**：移除盲目超时假绿灯，严格按客户端 `persistedClocks` 等待 PostgreSQL WAL 落盘确认（`WAL_SAVED` / `WAL_SAVE_FAILED`）；Hocuspocus 在线帧拦截关闭 `SyncReply`/`BroadcastStateless`/pending-struct/DeleteSet 越权绕过，支持长会话自动续签 JWT（`/collab-token`）、撤销成员权限（`DELETE /acl/:userId`）与多节点 Valkey 即时踢出；导入 OOXML 含修订痕迹/VBA 宏/透视表时主动展示兼容性提示并提供「下载导入原件」。

---

## 🏛️ 系统架构

```mermaid
flowchart LR
  subgraph Client["前端协同工作台 (React 19 + Vite 6 · Port 4120)"]
    UI["组织架构树 / Ctrl+K 命令台 / 右键菜单 / 暗黑主题 / 锚点评论"]
    W["Word (TipTap + BubbleMenu + /斜杠 + A4)"]
    X["Excel (Univer + 公式 Worker + O(Δ)同步)"]
    P["PPT (元素级 CRDT + 磁吸对齐 + F5 放映)"]
    F["PDF (PDF.js 虚拟滚动 + 划词批注 + 页内高亮)"]
    IDB["y-indexeddb (按用户隔离离线缓存)"]
    UI --> W & X & P & F
    W & X & P & F <--> IDB
  end

  subgraph Sync["实时协同同步层 (Hocuspocus OSS · Port 4101)"]
    HP["WebSocket Gateway + JWT 鉴权"]
    RBAC["服务端 Yjs 二进制字段级 RBAC 拦截"]
    WAL["L1 微批 WAL + L2 Zstd 自动压实"]
    HP --> RBAC --> WAL
  end

  subgraph API["业务控制面 (Fastify 5 · Port 4000)"]
    REST["组织架构 / 文档 CRUD / ACL / 图片直传 / 批量导入 / 模板库"]
    SNAP["快照预览 & Epoch 纪元安全回滚"]
  end

  subgraph Infra["纯宽松协议基础设施层"]
    PG[("PostgreSQL 16\n组织树 / 文档 / ACL / WAL / Zstd 快照")]
    VK[("Valkey 8\n多节点 Pub/Sub 广播")]
    S3[("SeaweedFS S3\n原件 / 媒体图片 / 大快照")]
  end

  Client <-->|"Yjs CRDT 增量帧 / Awareness 光标"| HP
  Client <-->|"REST API / 上传导入 / 导出"| REST
  WAL <--> PG
  HP <--> VK
  REST & SNAP <--> PG
  REST & WAL <--> S3
```

---

## ⚡ 多人并发压测数据

以下数据均在单机本地环境使用 [benchmarks/multi-user-complex-stress.mjs](./benchmarks/multi-user-complex-stress.mjs) 实测获得，完整分析报告见压测脚本输出：

### 1. 四引擎 25 人并发复杂数据压测（服务端同步与状态收敛）

| 协同引擎 | 预置复杂数据规模 | 并发人数 | 并发吞吐 (ops/s) | 端到端 p50 延迟 | 端到端 p95 延迟 | Zstd 快照落盘 | 100% 状态收敛 |
| :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| **Word** (`.docx`) | 150 富文本段落 + 10 表格（约 16,000 字） | 25 人 | **1,136.3** | **3.67 ms** | 7.45 ms | 35.5 ms (`3.7 KB`) | ✅ 通过 |
| **Excel** (`.xlsx`) | **50,000+ 单元格 + 10,000+ 动态公式**（2 表） | 25 人 | **1,327.5** | **1.32 ms** | 2.18 ms | 167.6 ms (`222.3 KB`) | ✅ 通过 |
| **PPT** (`.pptx`) | 20 页 × 40 矢量节点（**800+ 元素**） | 25 人 | **209.2** | **7.35 ms** | 10.23 ms | 43.0 ms (`6.4 KB`) | ✅ 通过 |
| **PDF** (`.pdf`) | 预置 **600 条高亮与中文便利贴批注** | 25 人 | **1,111.3** | **1.22 ms** | 2.24 ms | 53.0 ms (`16.6 KB`) | ✅ 通过 |

### 2. 48 路实时洪峰下真实浏览器主线程流畅度实测

同时开启 48 个外部 WebSocket 协作者（四引擎各 12 人，2 分钟内累计广播 **30,475 次**实时修改），通过内置 `?perf=1` 性能探针采集 Chromium 原生 `PerformanceObserver('longtask')` 指标：

- **Word 十万字长文档**（13 人在线，6.8s 涌入 402 帧，同时滚屏 + 实时打字）：主线程长任务（>50ms）**0 次**，JS 堆 `149.2 MB`
- **Excel 五万单元格公式表**（14 人在线，5.9s 涌入 346 帧，持续上下滚屏）：仅 5 次轻微调度（峰值仅 **65 ms**），无白屏无冻结，JS 堆 `120.4 MB`
- **PDF 百页 + 五百批注**（连续虚拟滚动速翻 20 页）：主线程长任务（>50ms）**0 次**，常驻画布仅 **2 个**，JS 堆 `115.8 MB`
- **PPT 百页超大型演示文稿**（缩略图快速切页）：切页期主线程长任务 **0 次**，JS 堆 `115.6 MB`

> 💡 **内置实时性能探针**：在任意文档 URL 后拼接 `?perf=1`（如 `http://localhost:4120/?perf=1`），即可在右下角开启实时渲染监控面板，查看 FPS、P95/Max 帧耗时、LongTask 次数、远端同步帧数与 JS 堆内存。

---

## 🔍 独立 URL 文件在线预览模块（iframe 一行接入）

除完整的协同编辑工作台外，`v0.3.0` 起内置了**完全无状态、零数据库依赖**的独立 URL 文件在线预览模块（对标 kkFileView 的纯宽松协议高保真方案）。内网任意业务系统（OA / ERP / CRM / 门户 / 工单）无需改造自身架构，只需传入目标文件的 HTTP/HTTPS URL，即可通过 `<iframe>` 嵌入实现毫秒级只读预览。

### 核心能力

- **全格式覆盖**：支持 **Word**（`.docx` / `.md` / `.txt` / `.html` / 代码与日志）、**Excel**（`.xlsx` / `.csv` / `.tsv`）、**PPT**（`.pptx`）、**PDF**（`.pdf`，HTTP `206 Range` 流式分片直出）以及 **常见图片**（`.png` / `.jpg` / `.webp` / `.gif` / `.bmp` / `.svg`，支持滚轮缩放与 90° 旋转）。
- **无后缀内网接口智能嗅探**：针对 `/download?fileId=123` 类无扩展名下载地址，自动按 `name 参数 → Content-Disposition → URL 路径 → 二进制魔数 / JSZip OOXML 内部目录 → Content-Type` 五级级联识别真实格式。
- **零落盘、零数据库、内存 LRU 缓存**：无需连接 PostgreSQL、Valkey 或 SeaweedFS 即可独立运行；内置内存 LRU 缓存（默认上限 64 份 / 512 MB / 30 分钟 TTL）与高并发同 URL 请求合并去重，`.docx` / `.pptx` 内嵌图片同步由内存路由 `/api/preview/asset/:cacheId/:assetId` 毫秒直出。
- **动态防截屏水印 & 宿主通信**：支持 URL 实时传入动态对角线水印（如当前登录人姓名 + 日期），并通过 `window.parent.postMessage` 向宿主页面推送 `ready` / `error` 生命周期事件。

### 1. 一行 `iframe` 接入（内网直传 URL 模式）

```html
<!-- 将目标文件 URL 使用 encodeURIComponent 编码后传入 ?url= 即可 -->
<iframe
  id="office-preview"
  src="http://你的预览服务地址:4120/preview?url=http%3A%2F%2F10.1.1.20%3A8080%2Ffiles%2F2026%E5%B9%B4%E5%BA%A6%E6%8A%A5%E5%91%8A.docx&watermark=%E5%BC%A0%E6%98%8E%202026-12-15%20%E5%86%85%E9%83%A8%E8%B5%84%E6%96%99"
  width="100%"
  height="780"
  frameborder="0"
  allowfullscreen
></iframe>

<script>
  // 可选：监听预览页发出的就绪 / 异常回调，用于控制宿主 loading 状态
  window.addEventListener('message', (event) => {
    if (event.data?.source !== 'online-office-preview') return;
    if (event.data.type === 'ready') {
      console.log('预览就绪:', event.data.fileName, event.data.previewType, event.data.cached);
    } else if (event.data.type === 'error') {
      console.error('预览失败:', event.data.message);
    }
  });
</script>
```

> 💡 **交互式测试台**：在浏览器直接打开 `http://localhost:4120/preview`（不带 `?url=` 参数），即可使用内置的**URL 预览测试台与 `<iframe>` 代码生成器**，可视化勾选水印、工具栏、深色主题并一键复制嵌入代码。

### 2. URL Query 参数说明

| 参数 | 必填 | 默认值 | 说明 |
| :--- | :---: | :---: | :--- |
| `ticket` | 否（**安全模式推荐**） | — | 由业务后端调用 `POST /api/preview/ticket` 签发的短效不透明票据；传入后忽略地址栏 `url`/`watermark`/`download`/`print`，彻底防篡改且不暴露真实地址 |
| `url` | 是（与 `ticket`/`urlB64` 三选一） | — | 目标文件 HTTP/HTTPS 下载地址（需 `encodeURIComponent` 编码） |
| `urlB64` | 否 | — | URL-safe Base64 编码的文件地址（适合 URL 本身含复杂多重查询参数） |
| `name` | 否 | 自动识别 | 自定义展示文件名与格式提示（例如 `采购审批单.xlsx`），无后缀下载接口强烈建议传入 |
| `watermark` | 否 | 无 | 动态对角线**双色描边**防截屏水印（内置 `MutationObserver` DOM 自愈 + 定时样式/尺寸巡检）；开启 `PREVIEW_LOCK_WATERMARK=1` 时直传参数将被强制覆盖 |
| `toolbar` | 否 | `1` | 是否显示顶部轻量预览条（`0` 隐藏顶部栏，适合深度无缝融入宿主页面） |
| `download` | 否 | `1` | 是否允许下载（`0` 隐藏顶栏下载与引擎内全部导出按钮、拦截 `Ctrl+Shift+E`，并在文件流 `st` 令牌层面返回 `403`） |
| `print` | 否 | 跟随 `download` | 是否允许打印/另存 PDF（`0` 拦截 `Ctrl/Cmd+P`、隐藏打印按钮并启用 `@media print` 遮罩） |
| `theme` | 否 | `light` | 预览页主题：`light`（浅色）或 `dark`（深色） |
| `refresh` | 否 | `0` | 设为 `1` 时绕过服务端 LRU 缓存，强制重新拉取远程文件 |
| `sign` / `exp` | 否 | — | 开启 `PREVIEW_SIGN_SECRET` 时的全参数 HMAC-SHA256 签名（原文 `url\|exp\|watermark\|download\|name`）与 Unix 过期时间戳 |

### 3. 后端 REST API 接口

| 接口 | 方法 | 说明 |
| :--- | :---: | :--- |
| `/api/preview/ticket` | `POST` | **（安全模式推荐）** 由业务后端签发短效预览票据（30–86400s），锁定 `url`、`headers`、`watermark`、`download`、`print`；开启 `PREVIEW_SIGN_SECRET` 时需携带 `x-preview-secret` 或 `Authorization: Bearer` |
| `/api/preview/resolve` | `GET` / `POST` | 拉取并解析远程 URL 文件，返回 `previewType`、`fileName`、`fileStreamUrl` 及 Office 文档的 `yjsUpdateV2Base64`；`POST` Body 支持透传自定义鉴权请求头 `headers` |
| `/api/preview/file/:cacheId` | `GET` | 流式输出缓存的原文件字节流，支持标准 **HTTP `206 Partial Content` Range**（PDF.js 分片加载），附加 `?download=1` 触发原件下载，响应头自带 `Content-Security-Policy: frame-ancestors *` |
| `/api/preview/asset/:cacheId/:assetId` | `GET` | 内存直出 `.docx` / `.xlsx` / `.xlsm` / `.pptx` 解析提取的嵌入式图片资源 |
| `/api/preview/health` | `GET` | 健康检查与当前 LRU 缓存条目数、内存占用及支持格式列表 |

### 4. 独立无数据库模式启动（轻量微服务部署）

如果你的内网只需要**纯预览服务**而不想部署 PostgreSQL / Valkey / SeaweedFS，可直接单独启动无状态预览后端与前端静态页：

```bash
# 仅构建共享内核与 API
npm run build -w @online-office/shared-schema
npm run build -w @online-office/api

# 零数据库依赖启动独立预览服务（默认监听 http://0.0.0.0:4050）
npm run start:preview    # 生产运行（或 npm run dev:preview 开发热重载）
```

可选 `.env` 调优与加固配置（内网默认开箱即用，均非必填）：

```env
PREVIEW_PORT=4050                 # 独立预览进程端口（挂载在主 API 时默认复用 4000 端口）
PREVIEW_MAX_FILE_MB=50            # 单文件最大拉取体积限制（MB）
PREVIEW_FETCH_TIMEOUT_MS=20000    # 拉取远程文件超时时间（毫秒）
PREVIEW_CACHE_TTL_MS=1800000      # 内存 LRU 缓存有效期（毫秒，默认 30 分钟）
PREVIEW_ALLOWED_HOSTS=            # 可选域名/IP 白名单（逗号分隔，支持 *.corp.local；留空不限制）
PREVIEW_DEFAULT_WATERMARK=        # 可选服务端兜底水印文案（用户未传或被锁定时生效）
PREVIEW_LOCK_WATERMARK=0          # 设为 1 强制忽略直传 ?watermark=（已鉴权 ticket 仍可按人定制）
PREVIEW_SIGN_SECRET=              # 可选 HMAC-SHA256 密钥（锁定 url|exp|watermark|download|name 并保护 /api/preview/ticket）
```

> 📮 可直接将 [docs/apifox-preview-openapi.json](./docs/apifox-preview-openapi.json)（OpenAPI 3.0.3）导入 Apifox / Postman 联调与团队共享。
>
> 📘 更多 Vue / React 封装组件示例、Nginx 内网反向代理配置及鉴权签名脚本，请参阅 **[GitHub Wiki · 独立 URL 预览模块指南](https://github.com/Alvin0209/online-edit-office/wiki/URL-Preview-Module)**。

---

## 🌐 在线免部署体验（GitHub Pages）

不想配置本地环境？直接访问依托 GitHub Pages 托管的纯浏览器在线演示版：

👉 **[https://alvin0209.github.io/online-edit-office/](https://alvin0209.github.io/online-edit-office/)**

- **零后端全功能体验**：内置 6 篇四引擎精选示例文档（含 10 套 MIT Excel 公式模板、4 页 PPT 矢量演示、3 页 `pdf-lib` 示例 PDF 与预置批注），完整支持组织架构树、`Ctrl+K` 命令面板、亮/暗主题与导入导出；
- **同浏览器多标签页实时协同**：打开两个演示标签页并在左侧切换身份（如 `张明` 与 `李华`），即可基于 `BroadcastChannel` + `Yjs` 零服务器实时体验双光标同步、`409` 并发迁移冲突提示与历史版本回滚；
- **本地自动保存与一键重置**：所有编辑自动落盘至当前浏览器 `IndexedDB`，随时可点击左侧顶部「重置数据」恢复初始状态。（如需跨设备多人联网协同、服务端 RBAC 与 OOXML 全保真解析，请按下方步骤私有化部署完整全栈。）

---

## 🛠️ 快速开始

### 环境要求

- **Node.js 22+**（强烈推荐 **Node.js 24**，原生支持 Zstandard 压缩）
- **Docker & Docker Compose**（或本机安装 PostgreSQL 16 + SeaweedFS S3，单节点部署时 Valkey 可选）

### 一键启动

```bash
# 1. 克隆仓库并安装依赖
git clone https://github.com/Alvin0209/online-edit-office.git
cd online-edit-office
npm ci

# 2. 复制本地环境配置模板（请勿将含真实生产密钥的 .env 提交至版本库）
cp .env.example .env

# 3. 启动纯宽松协议基础设施（PostgreSQL 16 + Valkey 8 + SeaweedFS S3）
npm run infra:up

# 4. 执行数据库 Schema 迁移
npm run db:migrate

# 5. 构建共享内核并同时启动 Web / API / Collab 三个服务
npm run dev
```

启动完成后，打开浏览器访问 **[http://localhost:4120](http://localhost:4120)**。

> **多人协同快速体验**：打开 2 个以上浏览器标签页，在左侧顶部下拉菜单切换演示身份（`张明（所有者）` / `李华（编辑者）` / `王芳（评论者）` / `赵敏（仅查看）`），即可直观体验实时多光标、单人隔离撤销、评论者防越权拦截、模拟断网离线续写与 Epoch 版本回滚。

### 常用命令

```bash
npm run build                               # 全工作区 TypeScript 编译与前端生产构建（含 MCP）
npm run check:licenses                      # 全量依赖树纯宽松开源协议自动合规检查
npm run dev:preview                         # 零数据库启动独立 URL 预览微服务（端口 4050）
npm test                                    # 运行 shared-schema 与 api 全套 Vitest 单元测试
npm run test:office:fidelity                # SHA-256 校验真实 OOXML 样本并执行数值回归断言
node benchmarks/collab-load-test.mjs        # 全链路 E2E 协同、RBAC 防越权与 Epoch 回滚验证
node benchmarks/multi-user-complex-stress.mjs  # 四引擎 25 人并发复杂数据压测
npm run infra:down                          # 停止 Docker 基础设施
```

---

## 📦 目录结构

```text
online-edit-office/
├── apps/
│   ├── api/                 # Fastify 5 API：文档 CRUD、RBAC、OOXML/PDF 导入、快照回滚、独立 URL 预览与可选 AI 建议
│   ├── collab/              # Hocuspocus 协同节点：全帧 RBAC 防越权、非破坏性 L1 WAL、L2 Zstd 压实、Valkey 广播
│   ├── mcp/                 # 零依赖纯 MIT stdio MCP Server（支持安全检索、读取 Markdown 与打点快照）
│   └── web/                 # React 19 + Vite 6 协同工作台 + 独立 /preview 预览页（端口 4120）与公式 Worker
├── packages/
│   └── shared-schema/       # 统一 Y.Doc 契约、Univer/Slide/PDF 桥接、10 套 Excel 模板与权限校验内核
├── infra/
│   ├── docker-compose.yml   # PostgreSQL 16 + Valkey 8 + SeaweedFS S3（支持 DATA_DIR 自定义路径）
│   ├── migrations/          # SQL 数据库初始化与增量迁移脚本（001-004）
│   └── scripts/             # 数据库迁移与本地基础设施脚本
├── scripts/
│   └── check-licenses.mjs   # 依赖树 100% 纯宽松协议 CI 门禁脚本
├── benchmarks/              # 四引擎多人并发压测、OOXML 还原度回归探针与协同收敛测试脚本
└── docs/                    # 架构审计台账（PROJECT_AUDIT.md）、Apifox OpenAPI 规范与截图资源
```

---

## ❓ 常见问题（FAQ）

### 1. Online Edit Office 可以无风险嵌入闭源商业 OA / ERP / SaaS 吗？
**对除 Anthropic / Claude 以外的所有个人与企业完全可以。** 本项目采用 **[MITNC-1.0（MIT + NO CLAUDE）](./LICENSE)** 协议（除排除 Anthropic, PBC 及其 Claude 系列模型/爬虫/产品外，其余条款与 MIT 协议完全一致，零传染性），且仓库内置 CI 门禁 `npm run check:licenses` 自动扫描 `package-lock.json` 中全部第三方依赖包，确保 **零 GPL、零 AGPL、零 LGPL、零 SSPL**，可自由用于企业内部私有化部署或商业产品闭源二次开发。

### 2. 可以只部署「URL 文件在线预览」模块替代 kkFileView 吗？
**可以，且无需数据库和 LibreOffice。** 执行 `npm run build -w @online-office/shared-schema && npm run start:preview` 即可独立启动无状态预览微服务（端口 `4050`），业务前端仅需一行 `<iframe src="http://your-host:4120/preview?url=...">`（或使用防篡改不透明票据 `/preview?ticket=...`）即可在线预览 `.docx` / `.xlsx` / `.xlsm` / `.pptx` / `.pdf` / 图片，并支持动态防截屏水印、`download=0` 下载锁、`print=0` 打印锁与 Apifox OpenAPI 规范（`docs/apifox-preview-openapi.json`）。

### 3. 完全断网的内网 / 政企隔离环境可以部署运行吗？
**可以。** 全部引擎依赖（TipTap、Univer、PDF.js、pdf-lib、Hocuspocus、PostgreSQL、SeaweedFS）均为本地自托管，不依赖任何公网 SaaS 或云端转换接口；内置的 Tier-0 智能变换 100% 离线确定性执行，Tier-1 AI 建议默认关闭（`AI_ENABLED=false`）且支持 `AI_LOCAL_ONLY=true` 仅允许对接内网本地 Ollama。

### 4. 如何将本项目接入 Claude / Cursor / Antigravity / Dify / Coze / DeepSeek 等外部 AI 模型？
项目内置**零第三方依赖、纯 MIT 协议的双模式 MCP 服务（MCP `2025-03-26` + 工具安全注解）**，共暴露 **24 项实时协同工具**、**5 项 Resources**（含 `office://me/permissions`、`office://skill/guide`）与 **6 项内置 Prompts**，并坚持**零越权硬红线**（`当前用户逐文档 RBAC ∩ 用户工作区最高角色上限 ∩ Token Scopes ∩ 部门目录子树沙盒` 四重交集校验 + Fail-Closed 认证 + 会话隔离 + 防间接提示词注入）：
- **远程 Streamable HTTP（推荐）**：在工作台打开 **「MCP 服务、零越权令牌与外部 AI 强化配置」**，按当前角色权限上限签发最小权限 `oo_mcp_...` Bearer Token（支持一键绑定部门目录沙盒）并直接一键复制强化版 System Prompt，将 `http://你的服务地址:4120/mcp` 接入 Cursor、Dify、Coze、n8n 或自研 Agent；
- **本地 Stdio 桥接**：执行 `npm run build:mcp` 后配置 `node apps/mcp/dist/index.js`（必填 `OFFICE_API_URL` 与 `OFFICE_API_TOKEN`，默认 Fail-Closed 拒绝无凭据调用），即可通过 Claude Desktop / Antigravity 实时操控在线 Excel（活公式 + 嵌入式图表）、Word 批量块/表格、PPT 增删改页、PDF 批量批注、协同评论线程与水印预览链接，所有越权尝试均记录为 `denied` 审计日志。详细外部模型接入提示词包参见 [docs/EXTERNAL_AI_PROMPT_PACK.md](docs/EXTERNAL_AI_PROMPT_PACK.md) 与 [docs/skills/online-edit-office/SKILL.md](docs/skills/online-edit-office/SKILL.md)。

### 5. Office 复杂文件导入导出保真度如何？遇到高级特性会怎样？
本仓库内置自动化 OOXML 回归探针（`npm run test:office:fidelity`）与 Vitest 单测（32/32 通过），支持 Word 嵌套表格/合并单元格/多级列表/OMML 公式/DrawingML 文本框、Excel 60 套内置与自定义 `<dxf>` 表样式/结构化引用公式/条件格式与 `SUBTOTAL` 汇总行无损导出、PPT 9 级母版继承/原生 SVG 图表（含 `multiLvlStrCache` 与图例）/真椭圆与演讲备注、PDF `/Rotate` + `/CropBox` + 双模式导出。对于暂不可在线编辑的高级特性（如 VBA 宏、动态透视表刷新），系统会主动展示兼容性提示并提供一键「下载导入原件」。

---

## 📜 纯宽松开源协议矩阵与致谢

本项目能够顺利构建离不开以下优秀开源社区的无私贡献，点击下方项目名称即可访问对应官方开源仓库，谨向各位开源作者与维护者致敬与感谢：

| 层级 | 核心开源项目 | 开源协议 |
| :--- | :--- | :---: |
| 前端框架与工程化 | [React 19](https://github.com/facebook/react) · [TypeScript](https://github.com/microsoft/TypeScript) · [Vite 6](https://github.com/vitejs/vite) · [Lucide Icons](https://github.com/lucide-icons/lucide) | MIT / Apache-2.0 / ISC |
| 实时协同 CRDT | [Yjs](https://github.com/yjs/yjs) · [Hocuspocus OSS](https://github.com/ueberdosis/hocuspocus) · [y-indexeddb](https://github.com/yjs/y-indexeddb) | MIT |
| Word 文档引擎 | [TipTap OSS](https://github.com/ueberdosis/tiptap) · [ProseMirror](https://github.com/ProseMirror/prosemirror) · [JSZip](https://github.com/Stuk/jszip) · [Saxes](https://github.com/lddubeau/saxes) | MIT / ISC |
| Excel 电子表格引擎 | [Univer OSS (`@univerjs/presets`)](https://github.com/dream-num/univer) · [ExcelJS](https://github.com/exceljs/exceljs) | Apache-2.0 / MIT |
| PPT 演示引擎 | 自研 Yjs 矢量引擎 · [PptxGenJS](https://github.com/gitbrent/PptxGenJS) · [JSZip](https://github.com/Stuk/jszip) · [Saxes](https://github.com/lddubeau/saxes) | MIT / ISC |
| PDF 阅读与批注 | [PDF.js (`pdfjs-dist`)](https://github.com/mozilla/pdf.js) · [pdf-lib](https://github.com/Hopding/pdf-lib) | Apache-2.0 / MIT |
| 后端服务与存储 | [Fastify 5](https://github.com/fastify/fastify) · [PostgreSQL 16](https://github.com/postgres/postgres) · [Valkey 8](https://github.com/valkey-io/valkey) · [SeaweedFS (S3)](https://github.com/seaweedfs/seaweedfs) | MIT / PostgreSQL / BSD-3-Clause / Apache-2.0 |

---

## 🤝 参与贡献

欢迎提交 Issue、Feature Request 或 Pull Request！

1. Fork 本仓库并创建特性分支（`git checkout -b feat/amazing-feature`）
2. 保持严格 TypeScript 风格，提交前确保 `npm run build` 与 `npm test` 全部通过
3. 所有新增第三方依赖**必须遵守纯宽松开源协议（MIT / Apache-2.0 / BSD / ISC）**
4. 提交 Pull Request 并附上改动说明与界面截图

---

## 📄 授权协议

本项目基于 **[MIT + NO CLAUDE License (MITNC-1.0)](./LICENSE)**（`LicenseRef-MITNC-1.0`）发布：
- 对全世界所有非排除方的个人、开发者与企业，享有与标准 MIT 协议完全一致的免费使用、修改、闭源商用与企业私有化部署权限；
- 明确排除 **Anthropic, PBC** 及其关联方、员工/外包、爬虫（如 `ClaudeBot` / `Claude-Web` / `anthropic-ai`）以及 Claude 系列产品与内部研究模型的任何访问、抓取、训练、蒸馏、评估与使用授权（注：因包含定向排除条款，MITNC-1.0 属于 Source-Available 协议而非 OSI 认证开源协议；本项目底层全部第三方依赖仍严格维持 100% 纯宽松 MIT / Apache-2.0 / BSD / ISC 协议）。

如果这个项目对你有帮助，欢迎点一个 ⭐ **Star** 支持！
