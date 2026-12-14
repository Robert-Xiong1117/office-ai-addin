# Office AI Addin — 多模型 AI 文档助手（Office.js Taskpane）

在 Word、Excel 与 PowerPoint 侧边栏中提供**多轮聊天窗口**，接入多个大模型连接器（OpenAI / Claude / Gemini / DeepSeek / 阿里百炼 /
OpenRouter / Ollama / 任意 OpenAI 兼容端点）。可挂载选区或全文作为上下文，流式生成润色、翻译、总结、续写、审阅等结果，
并在每条回答下**一键写回**文档（替换选区 / 插入后方 / 添加批注）。自带**本地轻量 CORS 代理**，解决 Office WebView 跨域问题。
支持 Word 文档编辑、Excel 结构化表格/公式读写、PowerPoint 幻灯片大纲读取与生成。

技术栈：TypeScript · React 19 · Vite · Vitest · Office.js（`@types/office-js`）· XML manifest。运行时依赖仅 `react` / `react-dom`。

## 目录结构

```
├── manifest.xml               # Word / Excel / PowerPoint Taskpane 清单（侧载用，默认指向 https://localhost:3000）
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
│   │   ├── configStore.ts     #   连接器持久化（启用/复制/状态/代理地址）+ 校验
│   │   ├── connectivity.ts    #   连通性测试、模型列表拉取与解析、错误分类（401/404/CORS/超时…）
│   │   ├── proxy.ts           #   本地代理客户端：按连接器模式改写 fetch、代理健康检查
│   │   └── presets.ts         #   8 个供应商预设（不含任何密钥）
│   ├── office/                # Office 宿主适配层
│   │   ├── types.ts           #   OfficeDocumentAdapter 接口、能力声明（含 trackChanges / manageRevisions）、WriteOptions
│   │   ├── revisions.ts       #   DocumentRevision / RevisionManager、结构化错误、Word TrackedChange（WordApi 1.6）实现
│   │   ├── word.ts            #   WordDocumentAdapter（Word.run，可注入 runner；修订模式写入并恢复原开关；逐条修订管理）
│   │   ├── excel.ts           #   ExcelDocumentAdapter（结构化读写、公式、相邻插入与批注）
│   │   ├── powerpoint.ts      #   PowerPointDocumentAdapter（选区、整套文本大纲、文本框与新建页）
│   │   ├── mock.ts            #   MockDocumentAdapter（浏览器独立调试，记录修订写入，支持逐条接受/拒绝）
│   │   ├── mockPowerPoint.ts  #   MockPowerPointDocumentAdapter（内存演示稿，复用 PowerPointDocumentAdapter 读写与新建页逻辑）
│   │   └── detect.ts          #   宿主检测 + 适配器工厂（无 Office/超时自动回退 Mock；`?mockHost=` 选择模拟宿主）
│   ├── core/                  # 文档 AI 编排、多轮对话与动作引擎
│   │   ├── actions.ts         #   快捷动作定义与 ActionRegistry（润色/总结/翻译/续写/审阅/自定义）
│   │   ├── prompt.ts          #   上下文渲染、消息组装、输出清洗
│   │   ├── assistant.ts       #   DocumentAssistant：取上下文 / 写回文档（按宿主能力）
│   │   ├── conversations.ts   #   ConversationStore：多会话 + 消息历史持久化（KeyValueStorage 抽象）、本地会话搜索、会话级/全局参数
│   │   ├── chat.ts            #   ChatController：发送 / 快捷动作回合 / 停止 / 重新生成 / 附件（含长文分段）/ 写回
│   │   ├── diff.ts            #   零依赖文本 Diff（Myers，段落/词/字三级、中英文混排、复杂度上限）
│   │   ├── chunking.ts        #   长文档结构感知分块、首尾窗口、Token 粗估与上下文预算
│   │   ├── mapReduce.ts       #   长文档跨分段 Map-Reduce：并发/重试/取消/递归归约/进度回调、写入会话
│   │   ├── promptTemplates.ts #   Prompt 模板库：内置办公模板 + 自定义模板 CRUD（容错 localStorage，配额/脏数据降级）、安全变量插值
│   │   ├── exportConversation.ts # 会话导出 Markdown（标题/时间/模型/多轮消息/附件元信息，API Key 脱敏）
│   │   └── markdown.ts        #   零依赖安全 Markdown 解析（AST）+ 纯文本转换（写回文档用）
│   └── ui/                    # Taskpane 侧边栏（适配 320–420px）
│       ├── App.tsx            #   顶栏：连接器 + 模型快速切换、宿主标识、连接器入口；宿主诊断（ⓘ）入口；对话 / 长文汇总 / 修订审阅 标签
│       ├── components/
│       │   ├── ChatPanel.tsx        # 聊天窗口：消息列表、快捷动作、附件、输入框、停止
│       │   ├── MessageItem.tsx      # 单条消息：Markdown、模型标识、复制/重新生成/对比差异/应用到文档
│       │   ├── DiffPreview.tsx      # 写回前差异对比预览（红删绿增、+N / -M 字、修订替换/直接替换/取消）
│       │   ├── LongContentPicker.tsx # 超长全文/选区的分段挂载选择（第 i/N 段、首尾摘要窗口、预算）
│       │   ├── MapReducePanel.tsx   # 长文汇总：模板/自定义提示词、预算与并发、分段进度、可折叠中间结果、取消、写回
│       │   ├── RevisionPanel.tsx    # 修订审阅：新增/删除样式、作者与时间、单条接受/拒绝、全部接受/拒绝、刷新
│       │   ├── ConversationList.tsx # 历史会话：标题/正文即时搜索、切换、重命名、删除
│       │   ├── SessionParamsPanel.tsx # 输入区「参数」浮层：附加系统提示词、Temperature、Max Tokens（当前会话 / 全局默认）
│       │   ├── TemplatePicker.tsx   # 输入区「模板」弹层：按宿主筛选选择模板、管理自定义模板
│       │   ├── ExportMenu.tsx       # 聊天顶栏「导出」：下载 .md / 复制 Markdown
│       │   ├── Markdown.tsx         # 用 React 元素渲染 AST（无 innerHTML），代码块一键复制
│       │   ├── ConnectorPanel.tsx   # 连接器卡片列表 + 本地代理设置
│       │   ├── ConnectorEditor.tsx  # 新增/编辑表单、拉取模型（可筛选）、测试连接
│       │   ├── HostDiagnostics.tsx  # 宿主诊断面板：运行时、HTTPS/混合内容、WordApi 1.3~1.6 矩阵、代理 /health 检测与脱敏复制
│       │   └── HostBadge / MockHostSwitcher / MockDocumentPanel / MockExcelPanel / MockPowerPointPanel
│       ├── hooks.ts           #   store 订阅、剪贴板（含 WebView 兜底）
│       ├── preferences.ts     #   界面偏好（修订开关、上下文预算）安全持久化，localStorage 异常时降级为内存
│       ├── styles.css         #   浅/深色自适应，窄屏布局
│       ├── tools.css          #   长文汇总 / 修订审阅面板与标签栏样式（380px 窄屏）
│       ├── ux.css             #   模拟宿主切换条、PPT 模拟面板、会话搜索、参数浮层样式（380px 窄屏）
│       └── main.tsx           #   启动：检测宿主 → 创建适配器 → 渲染
├── server/
│   ├── proxy.ts               # 本地 CORS 代理（仅 Node 内置模块，node 直接运行 TS）
│   └── devCerts.ts            # 共享的 HTTPS 开发证书查找/检查（缺失时回退 HTTP）
├── scripts/
│   ├── doctor.ts              # npm run doctor：只读环境体检（证书有效期/剩余天数、清单完整性、一键修复命令）
│   ├── word-launch.ts         # npm run word:start：一键 HTTPS 联调（证书校验 → 清单 → sideload:mac → Vite + HTTPS 代理 → 就绪探测）
│   ├── sideload-mac.ts        # npm run sideload:mac / unsideload:mac
│   └── manifest.ts            # manifest.xml 离线检查（SourceLocation、IconUrl、HTTPS 一致性与 PNG 尺寸）
├── docs/
│   └── word-sideload-checklist.md # Word for Mac 真机侧载与 HTTPS 实测验收清单
└── tests/                     # Vitest 单元测试与 UI 冒烟测试
```

### 分层与扩展点

| 想做的事 | 改哪里 |
| --- | --- |
| 接入新的协议（如 Azure OpenAI、Bedrock） | 继承 `BaseProvider` 实现 `buildRequest` / `parseEvent`，`defaultRegistry.register(kind, factory)` |
| 新增同协议供应商（如 Moonshot、智谱） | 只需在 `presets.ts` 加模板，或在设置中选“Custom”填 Base URL |
| 新增快捷动作（自动出现在聊天窗口快捷栏） | `assistant.actions.register({...})`，或加到 `BUILTIN_ACTIONS` |
| 新协议的模型列表 / 连通性测试 | `connectivity.ts` 的 `modelsEndpoint` 与 `parseModelList` 各加一个分支 |
| 支持新宿主 | 实现 `OfficeDocumentAdapter`，加入 `detect.ts` 的 `HOST_MAP` / `ADAPTER_FACTORIES` |
| 换配置 / 会话存储（如 Office roamingSettings / IndexedDB / 加密存储） | 实现 `KeyValueStorage` 传给 `ProviderConfigStore` / `ConversationStore` |

UI 只依赖 `ChatController`（内部使用 `DocumentAssistant`）与 `OfficeDocumentAdapter.capabilities`，按宿主能力自动禁用不支持的写回方式。

## 快速开始

需要 Node.js ≥ 22.18（本地代理直接用 Node 运行 TypeScript）。

```bash
npm install
npm run dev          # http://localhost:3000 （已安装开发证书时自动使用 https）
npm run dev:proxy    # 同上，并在同一进程中启动本地 CORS 代理（http://127.0.0.1:8787）
```

直接用浏览器打开 `http://localhost:3000`：Office.js 检测不到宿主，会自动进入 **Browser Mock** 模式，
页面下方出现可编辑的“模拟文档”。在里面选中文字 → 点聊天窗口下方的“润色 / 翻译…” → 在回答下点“替换选区”，即可完整体验编辑闭环。

首次打开会进入“模型连接器”：选择预设、填写 API Key 后可**测试连接**、**拉取模型**再保存。
配置默认（含 Key）保存在本机浏览器 localStorage，代码中没有任何硬编码密钥。连接器编辑器可开启 **仅本次会话保存密钥**：Key 仅在内存中使用，不写入 localStorage；刷新或关闭页面后需重新输入，其他配置仍会保存。关闭该选项则恢复明文本地保存。

## 多轮聊天窗口

| 能力 | 说明 |
| --- | --- |
| 多会话 | 顶部 ☰ 打开历史会话：切换、重命名、删除；“＋ 新建”创建会话，“清空”清除当前会话消息（二次确认，不依赖 Office WebView 中被禁用的 `confirm`）。会话与消息持久化在 `localStorage`（键 `office-ai-addin.conversations.v1`），首条消息自动作为标题，最多保留 50 个会话，配额不足时自动丢弃最旧会话。 |
| 会话搜索 | 历史会话抽屉顶部的搜索框按**标题与消息正文**即时过滤（本地、不区分大小写，空格分隔的多个关键词需同时命中），显示「命中 N / M 个会话」与正文片段；无结果时提示“没有匹配的会话”，× 或 Esc 一键清空。 |
| 会话参数 | 输入区「参数」按钮展开紧凑浮层，可为**当前会话**或**全局默认**设置：附加系统提示词（追加在内置提示词与连接器提示词之后，不替换办公规则）、Temperature（0.0–2.0，滑块 + 数值）、Max Tokens（1–200,000 整数）。留空即沿用连接器设置；会话值优先于全局默认，「跟随全局」清除会话覆盖。发送、快捷动作与重新生成都会把生效参数透传给 OpenAI 兼容（`temperature` / `max_tokens`）、Anthropic（`temperature` / `max_tokens`）与 Gemini（`generationConfig`）适配器。参数随会话保存在同一 `localStorage` 键中，读取时逐字段校验（越界温度夹到 0–2，非法 Token 丢弃），配额不足时沿用会话存储的降级逻辑并在内存中继续生效。按钮上的 “•” 表示存在自定义参数。 |
| 消息 | 用户 / AI 角色、每条回答标注 **连接器 · 模型**、生成中 / 已停止 / 出错状态、token 用量；“停止生成”保留已生成内容；最后一条回答支持“重新生成”，出错时为“重试”；“复制”复制原始 Markdown。 |
| Markdown | 自研零依赖解析器：标题、粗体/斜体/删除线、有序/无序/嵌套列表、引用、行内代码、带“复制”按钮的代码块、表格（含对齐）、分隔线、链接。渲染**只生成 React 元素、从不使用 `innerHTML`**：模型输出中的 `<script>`、`<img onerror>` 等 HTML 一律按文本显示；链接仅允许 `http/https/mailto`（拦截 `javascript:`、`data:` 等），并带 `rel="noopener noreferrer"`。流式输出中未闭合的代码块也能正常显示。 |
| 键盘与滚动 | Enter 发送、Shift+Enter 换行（输入法组字时不误发）；流式输出自动跟随到底部，用户向上滚动后不再抢滚动条，发送新消息时恢复跟随。 |
| 文档上下文 | “+ 选区（N 字）”/“+ 全文”把当前选区或全文快照挂为附件（显示字数、≈Token 估算、截断提示，可单独移除），附件随该回合保存，可在消息中展开查看。较早回合的附件会被截短以节省 token，最新回合完整发送。超出单次预算的长文见下文“长文档分段挂载”。 |
| 快捷动作 | 润色 / 总结 / 翻译（可选目标语言）/ 续写 / 审阅 作为对话回合运行，自动附带所需上下文（选区 + 前后文或全文），流式输出到聊天窗口。 |
| 写回文档 | 每条回答下方“替换选区 / 插入后方 / 添加批注”，按宿主能力启用（不支持时置灰并提示），快捷动作的建议方式高亮；结果以内联状态反馈（✓ 已替换选区 / 失败原因）。Word 普通对话回答先转为纯文本；Excel / PowerPoint 保留表格与大纲语法供宿主解析。 |
| 修订模式写入 | 输入区上方的「修订模式写入」开关（偏好持久化在 `office-ai-addin.prefs.trackChanges.v1`，存储不可用时仅本次会话生效）。开启后“替换选区 / 插入后方”以 Word 修订（Track Changes）写入，按钮带 ✎ 标记，反馈为“✓ 已以修订模式替换选区”。不支持的宿主下开关置灰并悬停提示原因。 |
| 写回前对比 | 回答下方「对比差异」展开预览：对比**当前选区**与 AI 建议内容（无选区时回退到该回合挂载的选区快照并提示先重新选中；两者都没有时明确提示将插入到光标处），红色删除线 / 绿色新增、`+N / -M 字` 统计，可切换 词 / 字 / 段落 粒度；面板内直接「修订模式替换」「直接替换」或「取消」。所有内容以纯文本节点渲染。 |

### Word 修订模式（Track Changes）回写

- `OfficeDocumentAdapter.capabilities.trackChanges` 声明能力；`replaceSelection(text, { trackChanges })` / `insertAfterSelection(text, { trackChanges })` 接收写回选项。
- `WordDocumentAdapter` 通过 `Office.context.requirements.isSetSupported('WordApi', '1.5')` 检测支持。修订写入时先读取并保存 `document.changeTrackingMode`，切换到 `Word.ChangeTrackingMode.trackAll` 后写入，并在 `try / finally` 中恢复原值；若同一批次中的恢复同步失败，会在新的 `Word.run` 中再尝试一次，尽力避免改动用户文档的修订开关。
- 宿主不支持（Word < WordApi 1.5、Excel、PowerPoint）时抛出结构化的 `TrackChangesUnsupportedError`（`code: 'TRACK_CHANGES_UNSUPPORTED'`、`host`、`requirement`），**不会静默降级为普通写入**。
- Browser Mock 会把修订写入记录为修订条目（替换/插入、删除原文、插入新文、作者、时间戳），在“模拟文档”面板的「修订记录」中以红色删除线 / 绿色高亮展示；点击条目可选中对应文本，后续写入会同步平移条目位置。

### Excel / PowerPoint 宿主能力

| 宿主 | 读取与写回 | API 门槛 |
| --- | --- | --- |
| Excel | 选区地址、工作表名、values/formulas 矩阵与 Markdown 表格；活动表 UsedRange 摘要；公式、Markdown/TSV/JSON 二维表格写回；选区下方/右侧插入；首单元格批注 | 基础读写 ExcelApi 1.2（范围缩放）；UsedRange 空对象读取 1.4；批注 1.10 |
| PowerPoint | 选中文字或文本形状、当前页大纲、全演示文稿页码与文本概览；替换选中文字、当前页追加文本框；JSON/分页大纲新建页并写标题与要点 | Common API 选中文字；文本形状和新建页 1.4（slides.add 本身为 1.3）；当前页/形状选区 1.5 |

快捷动作自动切换：Excel「生成公式 / 清洗表格 / 解释数据」，PowerPoint「提炼要点 / 生成讲稿 / 扩充大纲」。Word 原有动作不变。旧版 Office 不支持的操作会禁用或返回所需 API 版本，不静默丢弃内容。

Excel 写回从选区左上角开始，不能超出当前选区；较小结果只更新对应子区域，保留其余单元格。不规则二维表格补空值；每次最多 10,000 个单元格、每格最多 32,767 字符。相邻区域必须为空，公式结果为空的已有单元格也不会覆盖。默认插入下方；适配器支持 `insertAfterSelection(text, { placement: 'right' })`。表格中以 `= + - @` 开头的字符串按文本写入，JSON 数值保留数值类型；独立 `=SUM(B2:B3)` 为明确公式输入。`allowFormulas: true` 可显式开启表格公式；外部工作簿引用、DDE 及常见外部数据函数会被拒绝，该检查不是完整公式沙箱。结构化读取最多采样前 100 行、50 列并标记截断，不代表读取整个大表。

PowerPoint「追加文本 / 新建页」将普通文字写入当前页文本框；JSON 或 `#` / `##` 标题、`---` 分页大纲创建新页。例如：

```json
[{ "title": "研究结果", "bullets": ["发现一", "发现二"] }]
```

每次最多 30 页，每页最多 20 个要点。标题摘要取首个非空文本形状；不读取图片 OCR、图表、表格、分组形状或备注页。讲稿写入文本框，非演讲者备注。文本框使用固定位置，可能与已有形状重叠，需在 PowerPoint 中调整排版；新建页使用宿主默认布局。多批次宿主写入不是事务，Office 中途报错可能留下部分新建页。未进行真实 Excel / PowerPoint 桌面端实测。

浏览器调试 Excel：运行开发服务器后打开 `http://localhost:3000/?mockHost=excel`（启用证书时使用 HTTPS），页面下方「Excel 模拟表格」可设置选区、写入数据并刷新结果。模拟器复用实际 Excel 适配器和表格解析逻辑，只保存公式，不计算结果；无 Office 宿主时才启用，不会覆盖真实宿主。

浏览器调试 PowerPoint：打开 `http://localhost:3000/?mockHost=powerpoint`。`MockPowerPointDocumentAdapter` 内置 3 页示例演示稿，继承真实 `PowerPointDocumentAdapter`，大纲读取、当前页、追加文本框与 `createSlides`（JSON / `#` 标题 / `---` 分页）都走生产代码，只把 `Office.context.document` 的文本选区模拟在内存里。页面下方「PowerPoint 模拟演示稿」可切换页码、点击文本框或输入文字选中、替换选区、追加文本框、按大纲新建幻灯片，并读取选区 / 当前页大纲 / 全部概览；聊天中的快捷动作与“应用到文档”写回会实时反映在面板里。

**三宿主一键切换**：浏览器 Mock 模式（非真实 Office）下，顶栏下方出现一条细的「模拟宿主 Word / Excel / PPT」切换条，点击即切换适配器并同步地址栏 `?mockHost=`（不刷新页面；各宿主的模拟文档在本次页面内保留各自状态）。`?mockHost=word` 或不带参数为 Word 模拟文档。在真实 Office 宿主中切换条不显示，查询参数也不会覆盖真实宿主。

### 长文档分段挂载与上下文预算

- 挂载全文或选区时给出字符数与粗略 Token 估算（中日韩字符≈1 token、其他文本≈4 字符/token）。
- 文本超过单次预算（默认 12,000 字，可选 4k / 8k / 12k / 20k / 32k，偏好持久化）时不会直接整段塞给模型，而是弹出分段选择：按标题（Markdown `#`、“第X章”、“一、”、“1.2 …”等）与段落边界做结构感知分块；单段超长时优先在句末切分，必要时硬切，但**绝不劈开 Unicode 代理对**。
- 可选择「第 i/N 段」（显示起始标题、字数、≈Token）或「首尾摘要窗口」（开头约 60% + 结尾约 40%，中间以“中间省略 N 字”标注）。附件徽标显示如“全文 · 第 2/5 段 · 11,980 / 58,000 字”，发送给模型时会附带【挂载范围】说明，提醒模型未提供部分不要臆测。全文读取上限为 2,000,000 字。

### 长文档 Map-Reduce 自动汇总

顶栏下方切换到「长文汇总」标签（或在“+ 全文”弹出的分段选择中点「Map-Reduce 全文汇总」）即可对整篇文档逐段处理并自动合成：

- **任务模板**：全局摘要、关键要点 / 行动项、全文问题审阅，或自定义 Map / Reduce 提示词。
- **Map 阶段**：复用结构感知分块（分段预算与“长文档分段挂载”共用偏好），用当前激活的连接器逐段请求；并发度可选 1（顺序）/ 2（默认）/ 3 / 4，避免触发限流。单段失败会按退避重试（默认 1 次），仍失败则跳过并在最终结果中注明，全部失败时报错。
- **Reduce 阶段**：按原文顺序汇总各段结果送入最终合成请求；若中间结果仍超过预算，会分组递归归约（每轮分组至少两项，保证收敛），并有轮次上限（默认 4 轮）——到达上限时按比例截断中间结果后完成最终合成并给出提示，杜绝死循环。
- **可观测 / 可控**：进度条与“Map 阶段：已完成 k/N 段 / Reduce 阶段：第 r 轮”实时显示，每个分段显示 等待 / 处理中 / 重试中 / 完成 / 失败 状态，可展开查看中间结果；「取消」通过 `AbortSignal` 立即中止进行中的请求、不再发起后续分段。
- **输出**：最终结果自动写入当前聊天会话（可在会话中继续追问，或用消息上的“插入后方 / 替换选区 / 添加批注”写回），面板内也可一键「插入到文档」（遵循“修订模式写入”偏好）。
- 引擎 `runMapReduce()`（`src/core/mapReduce.ts`）只依赖 `complete()`，可脱离 UI 单独使用与测试。

### Word 逐条修订审阅（接受 / 拒绝）

「修订审阅」标签列出当前文档所有待处理修订：新增（绿色下划线）/ 删除（红色删除线）/ 格式等其他变更分色显示，并展示作者、时间与摘要；每条可单独「接受 / 拒绝」，顶部支持「全部接受 / 全部拒绝 / 刷新」并给出操作反馈（含处理条数）。

- 适配器可选能力：`capabilities.manageRevisions` + `listRevisions()` / `acceptRevision(id)` / `rejectRevision(id)` / `acceptAllRevisions()` / `rejectAllRevisions()`（`src/office/revisions.ts` 中的 `supportsRevisions()` 统一判断）。
- Word：基于 WordApi 1.6 `body.getTrackedChanges()`、`TrackedChange.accept()/reject()`、`TrackedChangeCollection.acceptAll()/rejectAll()`。修订 id 由序号 + 类型/作者/文本指纹组成，文档在两次操作间变化时返回 `RevisionNotFoundError`（提示刷新）而不会误处理其他修订。宿主不支持 WordApi 1.6 时抛出结构化 `RevisionsUnsupportedError`（`code: 'REVISIONS_UNSUPPORTED'`、`requirement: 'WordApi 1.6'`），面板显示明确提示而不崩溃。
- Browser Mock：修订模式写入产生的“替换”拆为一条删除 + 一条插入（与 Word 一致）。接受插入保留新文本、拒绝插入回滚新文本；接受删除保持删除、拒绝删除在原位置恢复原文；其余修订位置与选区同步平移，模拟文档与面板实时更新。

## 模型连接器

点击顶栏 ⚙ 打开“模型连接器”。每个连接器是一张卡片：状态点（已连接 / 异常 / 未测试）、当前模型、直连 / 代理徽标、Key 掩码，
以及“测试连接 / 拉取模型 / 设为当前 / 编辑 / 复制 / 启用开关 / 删除”。聊天窗口顶栏可快速切换**已启用**的连接器与其模型。

| 预设 | 协议 | 默认 Base URL | 说明 |
| --- | --- | --- | --- |
| OpenAI | OpenAI 兼容 | `https://api.openai.com/v1` | |
| Anthropic Claude | Anthropic Messages | `https://api.anthropic.com` | 已带 `anthropic-dangerous-direct-browser-access` 头，可直连 |
| Google Gemini | Gemini | `https://generativelanguage.googleapis.com/v1beta` | Key 走 `x-goog-api-key` 头，不进 URL |
| DeepSeek | OpenAI 兼容 | `https://api.deepseek.com/v1` | |
| 阿里百炼 / 通义千问 | OpenAI 兼容 | `https://dashscope.aliyuncs.com/compatible-mode/v1` | 国际站用 `dashscope-intl`；默认“经本地代理” |
| OpenRouter | OpenAI 兼容 | `https://openrouter.ai/api/v1` | |
| Ollama（本地） | Ollama | `http://localhost:11434/v1` | 无需 Key；直连需 `OLLAMA_ORIGINS=*`，或使用代理 |
| 自定义 | OpenAI 兼容 | 自填 | vLLM、LM Studio、Moonshot、智谱、One API 等 |

配置项：名称、协议类型、Base URL、API Key（可选）、默认模型与可用模型列表、连接模式（直连 / 经本地代理）、温度、最大输出 Token、系统提示词。

- **测试连接**：调用各协议的模型列表接口（不消耗 token），返回“连接成功 · 延迟 ms · N 个模型”，若当前模型不在列表中会给出警告；
  OpenAI 兼容网关没有 `/models` 时自动退化为 1 token 的对话探测。失败时给出分类：鉴权失败（401/403）、模型或路径不存在（404）、
  请求过于频繁（429）、服务端错误（5xx）、请求超时、网络不可达、**疑似 CORS 跨域拦截**、本地代理不可用、配置无效，并附处理建议。
- **拉取模型**：OpenAI 兼容 `GET /models`、Anthropic `GET /v1/models`、Gemini `GET /v1beta/models`（仅保留支持 `generateContent` 的模型）、
  Ollama `GET /api/tags`。拉取结果可筛选、点击选为默认模型，也可直接手动输入模型 ID。
- 直连测试或对话出现 CORS / 网络受阻时，卡片和聊天错误中会提示 **“切换为本地代理”**，一键切换。

## 本地 CORS 代理

Office 任务窗格是浏览器 WebView，受 CORS 限制；部分服务（如 DashScope、自建网关、Ollama 默认配置）不返回跨域头。
`server/proxy.ts` 是一个只用 Node 内置模块的轻量代理：

```bash
npm run proxy                 # http://127.0.0.1:8787   （单独运行）
npm run dev:proxy             # 与 Vite 开发服务器一起启动
PROXY_HTTPS=1 npm run proxy   # 复用 ~/.office-addin-dev-certs，监听 https://localhost:8787
```

然后在连接器中选择“经本地代理”，并在“本地 CORS 代理”区域确认地址后点“检测代理”。
前端会把请求发到 `{代理地址}/proxy`，真实目标放在 `x-target-url` 请求头中；方法、请求头（含鉴权）、请求体原样转发，响应（含 SSE / chunked 流）逐块透传。

> Word for Mac 的 WebView 会拦截 https 页面访问 http 地址，请使用 `PROXY_HTTPS=1`（先 `npm run certs`），并把代理地址设为 `https://localhost:8787`。

| 环境变量 | 默认 | 说明 |
| --- | --- | --- |
| `PROXY_PORT` | `8787` | 端口 |
| `PROXY_HOST` | `127.0.0.1` | 只允许 `127.0.0.1` / `localhost` / `::1`，其他地址拒绝启动 |
| `PROXY_ALLOWED_ORIGINS` | `http(s)://localhost:3000`、`http(s)://127.0.0.1:3000` | 允许调用代理的页面来源，逗号分隔；`*` 表示任意（不推荐）。生产部署时加入加载项的实际域名 |
| `PROXY_ALLOWED_HOSTS` | （空 = 默认安全过滤） | 可选的上游主机白名单，如 `api.deepseek.com,*.aliyuncs.com`；仅显式匹配的白名单可放行元数据/链路本地地址 |
| `PROXY_MAX_RESPONSE_BYTES` | `33554432`（32 MiB） | 解码后响应总字节上限；超限立即取消上游并断开下游，`0` 禁用 |
| `PROXY_STREAM_IDLE_TIMEOUT_MS` | `120000`（120 秒） | 等待上游下一块数据的空闲超时；不计下游背压等待，`0` 禁用 |
| `PROXY_HTTPS` | 关 | `1` 时使用 Office 开发证书提供 https |

安全边界：

- **仅监听回环地址**，局域网无法访问；不在白名单中的浏览器来源返回 403（防止任意网页把它当作跳板）。
- **仅转发 `http:` / `https:` 目标**，拒绝 `file:`、`data:` 等协议、带用户名密码的 URL，以及指向代理自身的循环请求；请求体上限 20 MB。
- 请求的 `Host` 必须为 loopback；不自动跟随上游重定向，避免绕过主机白名单或将鉴权头转发到其他服务。遇到重定向请将连接器 Base URL 改为最终 API 地址。
- **日志只记录方法、目标的 origin + path、状态码与耗时**：不记录请求头、请求体和查询串，API Key 永不落日志（测试中有断言）。
- 不转发 `Cookie` / `Origin` / `Referer` / `Sec-*` 等浏览器头，不回传上游的 `Set-Cookie`，CORS 头由代理自行设置；支持 Chrome/Edge 的 Private Network Access 预检。
- **取消传播**：浏览器中点“停止生成”或断开连接时，代理立即中止上游请求；上游无响应头超过 60 秒返回 504。代理自身产生的错误带 `x-proxy-error` 头，前端据此区分“代理问题”和“服务商返回的错误”。

## 常用命令

| 命令 | 说明 |
| --- | --- |
| `npm run dev` | 启动 Vite 开发服务器（端口 3000） |
| `npm run dev:proxy` | 开发服务器 + 本地 CORS 代理 |
| `npm run proxy` | 单独启动本地 CORS 代理（127.0.0.1:8787） |
| `npm run typecheck` | TypeScript 类型检查（`tsc --noEmit`） |
| `npm test` | 运行全部 Vitest 测试 |
| `npm run build` | 类型检查 + 生产构建到 `dist/` |
| `npm run preview` | 本地预览生产构建 |
| `npm run doctor` | **只读**环境体检：Node、HTTPS 证书（存在/有效期与剩余天数/钥匙串 CA）、Word、`wef` 目录、`manifest.xml` 路径与 HTTPS 一致性、端口 3000/8787 及一键修复命令 |
| `npm run word:start` | **一键联调**：校验 HTTPS 证书（缺失快失败不降级）→ 校验清单 → `sideload:mac` → 并行启动 Vite HTTPS + `PROXY_HTTPS=1` 代理 → 就绪探测（支持 `--dry-run` / `--no-sideload` / `--http-only`） |
| `npm run certs` | 安装 Office 加载项本地 HTTPS 开发证书（会弹系统授权，需手动运行） |
| `npm run validate:manifest` | 用官方工具校验 `manifest.xml` |
| `npm run build:manifest -- --url <https://...>` | 生成生产清单（默认 `dist/manifest.prod.xml`，支持 `--out` / `--dry-run`），见「部署到生产」 |
| `npm run sideload:mac` / `unsideload:mac` | 把清单写入 / 移出 Office for Mac 的 `wef` 目录（`--host word\|excel\|powerpoint\|all`，默认 `word`；只动 `office-ai-addin.manifest.xml`） |
| `npm run sideload:word` / `sideload:stop` | 用 office-addin-debugging 自动侧载到 Word 桌面版 / 停止 |

测试覆盖：SSE 增量解析与取消；三种协议的请求构造、流式解析、错误/取消处理；Registry 与连接器持久化（启用/复制/状态/代理地址）/校验；
多会话存储（增删改、持久化恢复、流式不落盘、配额回收）；ChatController（多轮历史、附件、快捷动作回合、停止、重新生成、错误提示、写回）；
Markdown 解析与 **XSS 用例**（脚本/事件属性/`javascript:` 链接/表格与代码块中的 HTML）；各协议模型列表解析、连通性测试与错误分类
（401/403/404/429/5xx/超时/CORS/本地服务/代理错误）；**本地代理**（真实 socket：转发、SSE 逐块透传、客户端取消中止上游、非法协议/来源/超大请求/循环拦截、
日志与错误不泄露 Key、主机白名单、拒绝非回环绑定、端到端 provider → 代理 → 上游）；以及聊天窗口与连接器面板的 UI 交互测试
（Enter/Shift+Enter、Markdown 渲染、快捷动作写回与内联反馈、附件挂载与移除、停止/滚动跟随/重新生成、会话管理、顶栏切换、
测试连接 → CORS 提示 → 切换代理、拉取并筛选模型、复制/禁用/删除、代理健康检查）。

## 在 Word 中侧载调试

Office 要求加载项通过**受信任的 HTTPS** 提供。`vite.config.ts` 与 `server/proxy.ts` 共用 `server/devCerts.ts`：
`~/.office-addin-dev-certs/localhost.{key,crt}` 存在时以 HTTPS 启动，缺失时**自动回退 HTTP**（仅浏览器 Mock 调试可用）。
证书目录可用 `OFFICE_ADDIN_DEV_CERTS_DIR` 覆盖。

### macOS（Word for Mac）实测步骤

> 完整图文/逐项验收步骤见 **[docs/word-sideload-checklist.md](docs/word-sideload-checklist.md)**（含首次证书信任、一键联调、任务窗格内「宿主诊断」自检与常见问题排查）。

```bash
npm run doctor                     # 0. 只读体检：看缺什么（不写文件、不弹窗、不启动 Word）
npx office-addin-dev-certs install # 1. 仅首次：生成并信任证书（会弹钥匙串/管理员授权，需本人确认）
npm run word:start                 # 2. 一键：校验清单 → sideload:mac → 并行启动 HTTPS 前端(3000) + HTTPS 代理(8787) 并等待就绪
```
（也可用 `npm run word:start -- --dry-run` 预览执行计划，或分步执行 `npm run dev` + `npm run sideload:mac` + `PROXY_HTTPS=1 npm run proxy`。）
4. **重启 Word** → 打开任意文档 → “开始”选项卡的 **AI 助手** 按钮（或“插入 → 加载项 → 我的加载项”）。
5. 首次进入建议点击侧边栏顶栏 **「ⓘ 宿主诊断」**，确认宿主类型（`Word`）、HTTPS 协议、`WordApi 1.3 / 1.4 / 1.5` 能力矩阵以及 `https://localhost:8787/health` 代理连通状态（Word for Mac 的 WebView 会拦截 https 页面访问 http 代理）。

`sideload:mac` 的安全约定：只写一个独立文件名 `office-ai-addin.manifest.xml`；同名文件若属于其他加载项（`<Id>` 不同）则拒绝覆盖；
`unsideload:mac` 只删除这一文件且校验 `<Id>`；从不改动 `wef` 中的其他清单，也不启动/关闭 Word。
可用 `--wef-dir <dir>` 或环境变量 `OFFICE_ADDIN_WEF_DIR` 指定目标目录，`--dry-run` 只预览。
备选：`npm run sideload:word`（office-addin-debugging，会自动启动 Word）。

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

### Excel / PowerPoint 侧载

同一份 `manifest.xml` 包含 Document、Workbook、Presentation 三个宿主及各自的「开始 → AI 助手」入口；不再全局要求 WordApi。先安装开发证书并启动 HTTPS 开发服务器，再选择目标宿主。

Windows / 支持自动调试的桌面环境：

```bash
npx --yes office-addin-debugging start manifest.xml desktop --app excel
npx --yes office-addin-debugging start manifest.xml desktop --app powerpoint
```

macOS：先安装并启动一次目标 Office 应用，再用 `--host` 选择宿主（默认 `word`，与旧用法完全兼容）：

```bash
npm run sideload:mac -- --host excel        # ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef
npm run sideload:mac -- --host powerpoint   # ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef
npm run sideload:mac -- --host all          # Word + Excel + PowerPoint；未安装/未启动过的应用自动跳过
npm run unsideload:mac -- --host all        # 逐个宿主校验 <Id> 归属后移除，属于其他加载项的同名文件不删
```

| `--host` | macOS 沙箱 `wef` 目录 |
| --- | --- |
| `word`（默认） | `~/Library/Containers/com.microsoft.Word/Data/Documents/wef` |
| `excel` | `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` |
| `powerpoint`（别名 `ppt`） | `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef` |

`--wef-dir` / `OFFICE_ADDIN_WEF_DIR` 仍可用，但只能配合单个宿主（`--host all` 时会拒绝执行，避免把多个宿主写进同一目录）。
重启目标应用，打开工作簿/演示文稿，从「开始 → AI 助手」或「插入 → 我的加载项」进入。网页版在 Excel/PowerPoint 中打开文件，通过「加载项 → 我的加载项 → 上传我的加载项」选择 XML；租户策略需允许开发侧载。参考 [微软 Mac 侧载说明](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac) 与 [官方调试 CLI](https://github.com/OfficeDev/Office-Addin-Scripts/blob/master/packages/office-addin-debugging/README.md)。

建议验收：Excel 选 A1:B3 → 读取选区 → 清洗表格 → 写入选区 → 在空白下方生成公式 → 给首单元格批注；PowerPoint 选中文字 → 提炼要点 → 追加文本框 → 扩充大纲 → 新建页。生成内容先在聊天中检查，宿主 API/布局差异仍需在目标桌面版本验证。

### 部署到生产

1. `npm run build`，将 `dist/` 部署到任意 HTTPS 静态托管。
2. 生成生产清单（源 `manifest.xml` 不会被修改）：

   ```bash
   npm run build:manifest -- --url https://addin.example.com --dry-run   # 预览替换摘要
   npm run build:manifest -- --url https://addin.example.com             # 写入 dist/manifest.prod.xml
   npm run build:manifest -- --url https://cdn.example.com/office --out release/manifest.xml
   npx --yes office-addin-manifest validate dist/manifest.prod.xml
   ```

   - `--url` 严格校验：必须是 `https://`、完整域名（拒绝 localhost/回环地址）、不含查询参数 `?`、片段 `#`、用户名/密码凭证及需要 XML 转义的字符；可带路径前缀。
   - 只精确替换属性值与 `<AppDomain>` 中的 `https://localhost:3000`（`https://localhost:30001` 等相似地址不会误替换），`<AppDomains>` 同步为生产源（路径前缀不进入 AppDomain）。
   - 写入前自检：XML 闭合/单根、`<Id>`/`<Version>`、全部 HTTPS 且同源、无残留开发地址；任何一项失败都不写文件并以非零码退出。
   - 生产发布前建议为生产清单另行生成新的 `<Id>`（GUID），与开发侧载区分。
3. 通过 Microsoft 365 管理中心集中部署，或提交到 AppSource。

## 持续集成（GitHub Actions）

`.github/workflows/ci.yml` 在 `push` 到 `main` 与所有 `pull_request` 时运行（Ubuntu，Node 22.18 LTS，`npm ci` 并缓存 npm）：

1. `npm run typecheck` → 2. `npm test` → 3. `npm run build` → 4. `npm run validate:manifest`
→ 5. `npm run build:manifest -- --url https://addin.example.com --dry-run` → 6. `npm run doctor`（Linux 无 Word/证书，只校验无硬失败退出）→ 7. `git diff --check`。

## Prompt 模板库与会话导出

- **模板**：聊天输入区附件行的「模板」按钮打开轻量弹层（适配 320–420px 窄屏），按当前宿主筛选，点击即填充输入框（不自动发送，可继续编辑）。
  内置「学术/商务润色」「会议纪要结构化」「英汉对照翻译」「公式解释与排错」「PPT 逐页讲稿」；「管理自定义」可新增/编辑/删除模板（名称、分类、适用宿主、可选系统/角色模板、指令模板）。
  **模板变量**：模板指令中可写 `{{selection}}`（当前选中文本）、`{{host}}`（Word / Excel / PowerPoint）、`{{date}}`（YYYY-MM-DD）、`{{time}}`（HH:mm），选用模板时自动填入；名称不区分大小写、允许内部空格（`{{ Selection }}`）。替换是一次性的纯文本替换：值中的 `$&`、正则字符、`{{host}}` 等都按原文保留，不会再次展开，也不做任何 `eval` / 代码执行；无选区或宿主未知时填入清晰提示（`【未选中文本】` / `【未知宿主】`），不认识的占位符原样保留；单个变量最多 8,000 字。弹层顶部有简短变量说明。
  自定义模板保存在 `localStorage`（`office-ai-addin.promptTemplates.v1`）：损坏/字段不合法的条目逐条丢弃，存储配额不足或被禁用时仍在本次会话内存中生效并给出提示。内置模板只读。
- **导出 Markdown**：聊天顶栏「导出」→「下载 .md 文件」或「复制 Markdown」（Office WebView 禁止下载时改用复制）。
  内容包括标题、创建/更新/导出时间、宿主、模型标识（连接器 · 模型）、每轮用户与 AI 消息、出错/停止状态与 token 用量、附件**元信息**（类型、字数、分段、截断）。
  附件原文不导出；已配置连接器的 API Key 按原文精确脱敏，另对 `sk-…`/`AIza…`/`Bearer …`/`api_key=…` 等常见密钥格式统一替换为 `«已脱敏»`。

## 安全说明

- 仓库与构建产物中不包含任何 API Key；Key 由用户在连接器面板中填写，仅存本机。
- Key 默认以密码框显示，卡片上只展示掩码。
- Gemini Key 通过 `x-goog-api-key` 请求头发送，不出现在 URL 中（模型列表接口同样如此）。
- 聊天中的 Markdown 不使用 `innerHTML` 渲染，链接协议白名单，杜绝模型输出导致的 XSS；差异预览与修订记录同样只渲染纯文本节点。
- 本地代理只监听本机、限制来源与协议、不记录密钥（见上文“本地 CORS 代理”）。
- 生产环境若需团队共享密钥，建议通过自建网关代理请求，而不要把密钥下发给客户端。

## 后续迭代建议

- **Word 能力深化**：保留格式的 HTML/OOXML 插入、修订定位跳转（选中修订所在范围）、批注线程回复。
- **长文档**：多段同时挂载、按模型上下文窗口自动推荐预算、Map-Reduce 结果按分段溯源与断点续跑。
- **Excel / PowerPoint**：图表、格式保留与表格对象；幻灯片主题布局、备注页、分组形状和表格内容读取。
- **Provider**：工具调用 / 结构化输出、多模态（图片）、请求重试与限流、用量统计与费用估算、Azure OpenAI / Bedrock 协议。
- **聊天**：会话搜索与导出（Markdown / Word）、回答对比（多模型并行）、消息编辑后重发、长会话自动摘要压缩、IndexedDB 存储大附件。
- **安全**：Key 加密存储（WebCrypto + 用户口令）或企业网关模式；Office `roamingSettings` 跨设备同步（非密钥项）。
- **体验**：提示词模板管理、动作自定义 UI、多语言界面、Fluent UI 组件化、键盘快捷键。
- **工程**：E2E（Playwright + Office Online）、CI（typecheck/test/build/manifest 校验）、统一 JSON manifest（Teams/Outlook 统一清单）。

代理默认拒绝 `169.254.0.0/16`、`fe80::/10`、IPv4-mapped IPv6 对应地址、AWS IPv6 元数据地址 `fd00:ec2::254` 和 `metadata.google.internal` / `metadata.goog`（403），保留 localhost / 127.0.0.1 / ::1 与公网 API。此过滤基于 URL 主机，不做 DNS 地址固定或网络出站隔离，不能视作通用 SSRF 沙箱。两个新增限制变量须为非负整数；连续有数据的 SSE 不受总时长限制，但仍受总字节上限约束。
