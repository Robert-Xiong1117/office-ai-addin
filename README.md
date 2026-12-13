# Office AI Addin — 多模型 AI 文档助手（Office.js Taskpane）

在 Word 侧边栏中接入多个大模型（OpenAI 兼容 / Anthropic Claude / Google Gemini），读取选区或全文，
流式生成润色、翻译、总结、续写、审阅等结果，**先预览、再一键应用**到文档（替换选区 / 插入后方 / 添加批注）。
首期打通 Word，Excel / PowerPoint 已有适配接口与基础实现。

技术栈：TypeScript · React 19 · Vite · Vitest · Office.js（`@types/office-js`）· XML manifest。运行时依赖仅 `react` / `react-dom`。

## 目录结构

```
├── manifest.xml               # Word Taskpane 清单（侧载用，默认指向 https://localhost:3000）
├── index.html                 # Taskpane 入口，从官方 CDN 加载 office.js
├── public/assets/             # 图标（16/32/64/80/128）
├── src/
│   ├── providers/             # 多模型统一接入层
│   │   ├── types.ts           #   AIProvider / ChatMessage / StreamChunk / ProviderConfig
│   │   ├── sse.ts             #   零依赖 SSE（兼容 NDJSON）增量解析
│   │   ├── base.ts            #   通用流式管线：fetch、HTTP 错误、取消(AbortSignal)
│   │   ├── openai.ts          #   OpenAI 兼容协议（OpenAI/DeepSeek/Qwen/OpenRouter/Ollama…）
│   │   ├── anthropic.ts       #   Anthropic Messages API
│   │   ├── gemini.ts          #   Google Gemini streamGenerateContent
│   │   ├── registry.ts        #   ProviderRegistry：协议 → 实现，可运行时扩展
│   │   ├── configStore.ts     #   配置持久化（KeyValueStorage 抽象，默认 localStorage）+ 校验
│   │   └── presets.ts         #   常用供应商模板（不含任何密钥）
│   ├── office/                # Office 宿主适配层
│   │   ├── types.ts           #   OfficeDocumentAdapter 接口与能力声明
│   │   ├── word.ts            #   WordDocumentAdapter（Word.run，可注入 runner 便于测试）
│   │   ├── excel.ts           #   ExcelDocumentAdapter（选区/已用区域读写，TSV 交换）
│   │   ├── powerpoint.ts      #   PowerPointDocumentAdapter（Common API 读写选区，占位）
│   │   ├── mock.ts            #   MockDocumentAdapter（浏览器独立调试）
│   │   └── detect.ts          #   宿主检测 + 适配器工厂（无 Office/超时自动回退 Mock）
│   ├── core/                  # 文档 AI 编排与动作引擎
│   │   ├── actions.ts         #   快捷动作定义与 ActionRegistry（润色/总结/翻译/续写/审阅/自定义）
│   │   ├── prompt.ts          #   上下文渲染、消息组装、输出清洗
│   │   └── assistant.ts       #   DocumentAssistant：取上下文 → 流式生成 → 预览 → 应用
│   └── ui/                    # Taskpane 侧边栏（适配 320–420px）
│       ├── App.tsx            #   顶栏：模型切换 + 宿主标识（Live / Browser Mock）+ 设置
│       ├── components/        #   SettingsPanel / AssistantPanel / MockDocumentPanel / HostBadge
│       ├── useProviderStore.ts
│       ├── styles.css         #   浅/深色自适应
│       └── main.tsx           #   启动：检测宿主 → 创建适配器 → 渲染
└── tests/                     # Vitest 单元测试与 UI 冒烟测试
```

### 分层与扩展点

| 想做的事 | 改哪里 |
| --- | --- |
| 接入新的协议（如 Azure OpenAI、Bedrock） | 继承 `BaseProvider` 实现 `buildRequest` / `parseEvent`，`defaultRegistry.register(kind, factory)` |
| 新增同协议供应商（如 Moonshot、智谱） | 只需在 `presets.ts` 加模板，或在设置中选“Custom”填 Base URL |
| 新增快捷动作 | `assistant.actions.register({...})`，或加到 `BUILTIN_ACTIONS` |
| 支持新宿主 | 实现 `OfficeDocumentAdapter`，加入 `detect.ts` 的 `HOST_MAP` / `ADAPTER_FACTORIES` |
| 换配置存储（如 Office roamingSettings / 加密存储） | 实现 `KeyValueStorage` 传给 `ProviderConfigStore` |

UI 只依赖 `DocumentAssistant` 与 `OfficeDocumentAdapter.capabilities`，按能力自动禁用不支持的应用方式。

## 快速开始

需要 Node.js ≥ 20。

```bash
npm install
npm run dev          # http://localhost:3000 （已安装开发证书时自动使用 https）
```

直接用浏览器打开 `http://localhost:3000`：Office.js 检测不到宿主，会自动进入 **Browser Mock** 模式，
页面下方出现可编辑的“模拟文档”。在里面选中文字 → 点“润色/翻译…” → 预览 → “替换选区”，即可完整体验编辑闭环。

首次打开会进入“模型配置”：选择预设（OpenAI / Claude / Gemini / DeepSeek / Qwen / OpenRouter / Ollama / 自定义），
填写 API Key 与模型 ID 后保存。配置（含 Key）**仅保存在本机浏览器 localStorage**，代码中没有任何硬编码密钥。

> 提示：浏览器直连各家 API 依赖其 CORS 策略。OpenAI、Anthropic（已带 `anthropic-dangerous-direct-browser-access` 头）、
> Gemini、DeepSeek、OpenRouter 一般可直连；若某服务不允许跨域，可在 Base URL 填写自建代理/网关地址。
> Ollama 本地使用需设置 `OLLAMA_ORIGINS=*`（或包含加载项域名）。

## 常用命令

| 命令 | 说明 |
| --- | --- |
| `npm run dev` | 启动 Vite 开发服务器（端口 3000） |
| `npm run typecheck` | TypeScript 类型检查（`tsc --noEmit`） |
| `npm test` | 运行全部 Vitest 测试 |
| `npm run build` | 类型检查 + 生产构建到 `dist/` |
| `npm run preview` | 本地预览生产构建 |
| `npm run certs` | 安装 Office 加载项本地 HTTPS 开发证书 |
| `npm run validate:manifest` | 用官方工具校验 `manifest.xml` |
| `npm run sideload:word` / `sideload:stop` | 自动侧载到 Word 桌面版 / 停止 |

测试覆盖：SSE 增量解析；三种协议的请求构造、流式解析、错误/取消处理；Registry 与配置持久化/校验；
Mock 适配器；基于伪造 `Word.run` 对象模型的 Word 适配器（读取/替换/插入/批注/能力检测）；宿主检测；
编排引擎（上下文组装、历史、错误、取消、应用）；以及 App 级冒烟测试（配置模型 → 选区润色 → 预览编辑 → 应用到文档）。

## 在 Word 中侧载调试

Office 要求加载项通过**受信任的 HTTPS** 提供。先安装开发证书（只需一次），然后启动开发服务器：

```bash
npm run certs        # 生成并信任 ~/.office-addin-dev-certs 下的 localhost 证书
npm run dev          # 现在是 https://localhost:3000
```

### macOS（Word for Mac）

方式 A（推荐，自动）：`npm run sideload:word`

方式 B（手动）：
```bash
mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
cp manifest.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
```
重启 Word → 打开任意文档 → “开始”选项卡出现 **AI 助手** 按钮（或“插入 → 加载项 → 我的加载项”下拉中找到）。

调试：在任务窗格中右键 → “检查元素”（需先执行
`defaults write com.microsoft.Word OfficeWebAddinDeveloperExtras -bool true`）。

### Windows（Word 桌面版）

方式 A（推荐，自动）：`npm run sideload:word`

方式 B（网络共享目录）：把项目目录共享为 `\\<机器名>\addin`，在 Word 中
“文件 → 选项 → 信任中心 → 信任中心设置 → 受信任的加载项目录” 添加该共享路径并勾选“显示在菜单中”，
重启 Word 后在“插入 → 我的加载项 → 共享文件夹”中添加。

调试：可使用 Edge DevTools（WebView2）—— 任务窗格右上角菜单或 `F12`（视 Office 版本而定）。

### Word 网页版（Office on the Web）

1. 确保 `npm run dev` 正在运行且浏览器信任 `https://localhost:3000`（先在同一浏览器中直接访问一次）。
2. 打开 Word 网页版文档 → “开始” → “加载项” → “更多加载项” → “我的加载项” → **上传我的加载项**，选择 `manifest.xml`。
3. 使用浏览器 DevTools 直接调试任务窗格 iframe。

### 部署到生产

1. `npm run build`，将 `dist/` 部署到任意 HTTPS 静态托管。
2. 将 `manifest.xml` 中所有 `https://localhost:3000` 替换为生产地址，并生成新的 `<Id>`（GUID）。
3. 通过 Microsoft 365 管理中心集中部署，或提交到 AppSource。

## 安全说明

- 仓库与构建产物中不包含任何 API Key；Key 由用户在设置面板中填写，仅存本机。
- 设置面板中 Key 默认以密码框显示，列表中只展示掩码。
- Gemini Key 通过 `x-goog-api-key` 请求头发送，不出现在 URL 中。
- 生产环境若需团队共享密钥，建议通过自建网关代理请求，而不要把密钥下发给客户端。

## 后续迭代建议

- **Word 能力深化**：修订模式（Track Changes）写回、保留格式的 HTML/OOXML 插入、按段落差异对比预览。
- **长文档**：分块摘要 / map-reduce、Token 预算与截断策略可配置化。
- **Excel / PowerPoint**：公式解释与生成、表格清洗；幻灯片大纲生成、整套演示文稿读取（PowerPointApi 1.4+）。
- **Provider**：工具调用 / 结构化输出、多模态（图片）、模型列表自动拉取、请求重试与限流、用量统计。
- **安全**：Key 加密存储（WebCrypto + 用户口令）或企业网关模式；Office `roamingSettings` 跨设备同步（非密钥项）。
- **体验**：提示词模板管理、动作自定义 UI、多语言界面、Fluent UI 组件化、键盘快捷键。
- **工程**：E2E（Playwright + Office Online）、CI（typecheck/test/build/manifest 校验）、统一 JSON manifest（Teams/Outlook 统一清单）。
