# 独立 QA 与安全审查报告

日期：2026-12-13。工作树 / 分支：`codex-qa`。审查基线：`4ca06fb`。

## 总体结论

本轮完成代码审查、真实本地 HTTP 联调、Orca 内置浏览器端到端交互及修复回归。确认并修复 **13 项问题：高 1、中 9、低 3**；严重级别为本轮风险判断，不是正式 CVSS 评分。首轮 **15 个测试文件、191 项测试全部通过**（原有套件 144 项，新增 47 项）；残余风险加固后共 **202 项测试通过**，类型检查、生产构建、清单验证及 doctor 均成功退出。

所有模型请求均指向本机 Mock 服务，使用假 Key，未调用真实收费模型 API。实际浏览器包含 OpenAI 兼容、Anthropic、Gemini、Ollama 四种连接器；不是仅用 fetch stub 或 DOM 单元测试代替浏览器操作。

**交付边界：**真实 Word 宿主加载不在“通过”结论之内。本机 Word 已安装，但缺少开发 HTTPS 证书；本轮完成 Word 适配器的 fake Word.run 回归、清单验证、doctor 和侧载 dry-run，未安装证书、未改动用户 Word 的侧载目录。

修复提交号与本地 main 快进合并结果由最终交付消息提供，也可通过 `git log -1 --format=%h` 查看；不推送远端。

## 已确认问题及修复

| 编号 | 级别 | 模块 / 根因与复现 | 修复与回归 |
| --- | --- | --- | --- |
| QA-01 | 高 | `server/proxy.ts` 自动跟随重定向。仅检查初始 URL；允许主机可重定向到白名单外，且 `x-api-key` 等自定义鉴权头可能被继续携带。 | 禁止自动重定向；需配置最终 API 地址。真实 302 测试验证只访问原始端点一次，返回 502，不访问跳转地址。 |
| QA-02 | 中 | 代理未验证 HTTP Host；允许无 Origin 的请求时，绑定 loopback 本身不足以构成 DNS rebinding 防线。 | Host 必须为 loopback；真实 socket 用 `Host: attacker.test` 得到 403。 |
| QA-03 | 中 | 上游 fetch 异常消息未经处理写日志并回传，异常可能含完整 URL/查询 Key。 | 只返回固定连接失败说明；注入含假 Key 的 fetch 异常，验证响应、日志均不含 Key。拒绝 Origin 的日志也不回显任意 Origin 字符串。 |
| QA-04 | 中 | SSE 在 chunk 最后一个字符是 CR 时立即当作完整换行，下一块 LF 被当作空行；多行 data 提前派发，event 名丢失。 | 缓冲末尾 CR；对 CRLF 消息每一个切分位置逐一测试，多行 data 和 event 保持一致。 |
| QA-05 | 中 | `readSSE` 在 DONE、错误事件或消费方提前 break 后仅 releaseLock，没有 cancel 底层流。 | finally 中取消 reader 并释放锁；回归验证提前退出会触发底层 cancel，四协议中止均到达上游 socket。 |
| QA-06 | 中 | 连接测试在收到响应头后清除超时与取消监听；响应体永不结束时 UI 一直等待；已中止的 signal 未立即传播。 | 将探测响应体读取纳入同一超时窗口，并处理预先 aborted 的 signal。四协议分别验证慢响应头、慢响应体超时及预取消。 |
| QA-07 | 中 | 模型列表字段是对象时 for-of 抛出未处理异常；null/标量响应也可能被误报连接成功。 | 校验模型数组结构及 JSON 顶层类型，返回 `bad_request`；覆盖四协议错误结构以及 null、数字、字符串。 |
| QA-08 | 中 | 配置持久化 setItem 配额异常直接抛出；两个 store 的 getItem 在 try 外；部分结构损坏的合法 JSON 可进入 UI 并导致 `.trim()` / React 渲染异常。 | 存储失败降级到可用内存，仍通知订阅者；clear 容错；过滤不合法的连接器、状态、消息及附件字段。覆盖读/写/删除拒绝、配额和结构损坏。 |
| QA-09 | 中 | Markdown blockquote/list 无递归深度限制。基线对 `'> '.repeat(10000)` 实际抛 `RangeError: Maximum call stack size exceeded`。 | 深度达到 64 后安全显示为文本；回归保留内容、转义 HTML，并限制嵌套层数。 |
| QA-10 | 中 | `unsideload` 找不到源清单或源清单无 Id 时跳过归属校验，仍删除目标同名清单。 | 无法确认本项目 Id 就拒绝删除；临时目录中验证缺失、无效、未传源清单均不会删除外国清单。 |
| QA-11 | 低 | Mock 替换/插入后光标收起但未通知选区订阅者，浏览器仍显示“选区 8 字”；CRLF 插入也与 Word 不一致。 | 文档编辑及写回通知选区变化，插入时归一换行。浏览器复测显示“+ 选区”；长文本、中文特殊字符、CRLF、空选区与 fake Word 结果一致。 |
| QA-12 | 低 | 编辑器测试成功后改变 URL/Key/连接模式仍可保存旧成功状态；异步旧请求也可覆盖新草稿状态。 | 草稿变更清除测试状态，用 revision 丢弃过期异步结果。两个专用 UI 回归；既有测试纠正为切换路径后应“未测试”。浏览器修改 URL 后状态立即消失。 |
| QA-13 | 低 | 手工从 OpenAI 预设切换协议后保留 presetId，卡片仍显示 OpenAI。浏览器四协议配置实测中发现。 | 改协议时清除不匹配预设；卡片兼容已持久化的旧错误 presetId，展示实际协议。两项 UI 回归；浏览器确认 Anthropic Messages / Google Gemini / Ollama 正确显示。 |

主要新增回归文件：`tests/qa-integration.test.ts`、`tests/qa-boundaries.test.ts`、`tests/qa-editor.test.tsx`。`tests/mock-upstream.ts` 是纳入测试的可复用本地 HTTP fixture；没有遗留临时测试脚本到工作区。

## 其他审查检查点

- **代理：**只监听 loopback；拒绝非法协议、URL 内嵌凭据、缺少目标、未知路径、异源请求及超大请求体；可配置主机白名单。移除 Cookie/Origin/Referer、hop-by-hop 头、上游 Set-Cookie 和上游 CORS；保留协议所需鉴权头。pipeline 以流式方式传递响应，验证 2 MiB 响应完整传输及上游异常断流终止。客户端取消触发 AbortController，计时器释放。
- **协议：**检查 OpenAI messages/stream/max_tokens、Anthropic system 合并与消息路径/鉴权版本、Gemini systemInstruction/contents/模型名编码与 header Key、Ollama `/api/tags` 模型发现和 `/v1/chat/completions` 对话。既有测试覆盖 SSE 粘包、DONE、错误事件、usage、无效 JSON 和协议解析。
- **Markdown：**React 元素渲染而非 innerHTML；HTML/SVG/onerror 原样显示，链接协议白名单，HTML 序列化转义，代码块不能逃逸。真实回复攻击载荷见下节。
- **存储：**损坏 JSON、缺字段、错误字段类型、容量不足及禁用存储已回归；默认 Key 存于本机 localStorage；可选 ephemeralKey 仅保存于页面内存，不是加密凭据库。
- **Office/脚本：**读取选区、全文、上下文、替换、逐段插入、空选区批注拒绝、WordApi 1.4 批注能力判断；长文本和特殊字符。doctor 只读；sideload 保留其他插件，支持重复安装、不同 Id 拒绝、dry-run 与临时目录隔离回归。Excel/PowerPoint 仍是早期适配层，本次未做其真实宿主交互认证。

## 四协议 × 真实代理联调矩阵

自动化使用临时随机端口；浏览器使用 Mock `19341`、代理 `19342`、Vite `19343`。代理为真实 `server/proxy.ts`，模型端为本地 Node HTTP 服务。

| 协议 | 连接正常 / 401 / 404 | 响应头/体超时 / 不可达 | 自动拉取模型 | SSE 实时分片 / 中途取消 | 代理安全拒绝 |
| --- | --- | --- | --- | --- | --- |
| OpenAI 兼容 | 通过；auth / not_found | 通过；timeout / network | `GET /openai/v1/models` | 通过；上游观察到关闭 | 共用代理路径通过 |
| Anthropic | 通过；auth / not_found | 通过；timeout / network | `GET /anthropic/v1/models?limit=1000` | 通过；上游观察到关闭 | 共用代理路径通过 |
| Gemini | 通过；auth / not_found | 通过；timeout / network | `GET /gemini/v1/models?pageSize=1000` | 通过；上游观察到关闭 | 共用代理路径通过 |
| Ollama | 通过；auth / not_found | 通过；timeout / network | `GET /ollama/api/tags` | 通过；上游观察到关闭 | 共用代理路径通过 |

OpenAI 的模型列表 404 会尝试 1-token 非流式 chat fallback；失败路径的 mock 同时对 chat 返回 404，验证最终分类。其他 fallback 行为由既有 connectivity 测试覆盖。安全用例针对共同代理入口执行一次完整矩阵，而不是声称为每个协议重复独立实现相同防护：file/ftp/javascript/data/gopher、无效/缺少目标、嵌入凭据、Host、Origin、主机白名单、重定向、请求体上限、自环。实际代理 stdout/stderr 中假 Key `qa-FAKE-KEY-never-log` 的匹配数为 **0**。

## Orca 浏览器 E2E 实测

使用单个隔离端口来源的新标签页；未使用 `--focus`。操作通过 Orca click/fill/select 等命令；选区范围与 DOM 安全/持久化结果通过 Orca eval 检查。

| 路径 | 实测结果 |
| --- | --- |
| 代理设置 | UI 填入 19342，检测代理成功；实际 GET /health 200。 |
| 连接器 CRUD/激活 | 新增 OpenAI，编辑名称，开启代理，测试连接成功，拉取并点击 mock-model；禁用卡片后点击“启用并设为当前”恢复；其余三种协议分别新增、测试、拉模型、激活并聊天。 |
| 多轮/上下文 | 模拟文档设置中文和特殊字符，选择 8 字；挂载选区后润色；后续挂载全文 301 字并发送第二轮，持久化消息包含附件。 |
| 流式/取消/重生成 | 正常回复逐块渲染；重新生成替换最后 AI 回复；SLOW 模式中途停止，保存 partial content 与 aborted 状态，代理日志记录 client aborted。 |
| XSS | 回复包含 `<img src=x onerror=alert(1)>`、`[x](javascript:alert(1))`、`<svg onload=alert(1)>` 和代码块内 `</code><script>alert(1)</script>`；无对话框，`.md` 内危险元素/属性/链接计数 0，code 文本保留。 |
| 文档写回 | 添加批注后 DOM 中 1 条批注，anchor 为原 8 字；替换后模拟文档实质改变；插入后文档长度为 301，包含两次回复内容。不是只检查成功 toast。修复后写回光标收起且选区按钮不再保留 8 字。 |
| 会话 | 新建空会话、重命名旧会话为 QA-持久化、确认删除空会话、切换旧会话。reload 后保留 6 条消息，末条 aborted；后续四协议配置及 4 个会话（6/2/2/2 条消息）均恢复，当前 QA-ollama。 |
| 380×820 | 聊天和四张连接器卡片截图人工检查通过；document.scrollWidth=innerWidth=380，可见表单按钮无越界。 |
| 900×820 | 聊天截图人工检查通过；document.scrollWidth=innerWidth=900，无严重错位。 |
| Console/Network | 累计捕获 323 个网络请求，未截断，HTTP >=400 为 0（含 404 为 0）；console error 级别为 0，未观察到未捕获 JS 异常。 |

Console **并非零输出**：Office.js 在非 Office 浏览器中产生预期 warning（含 `externalNativeFunctionExists is not a function` 的诊断文本），以及“loaded outside of Office client”；另有 React DevTools 提示和修改源码期间 Vite HMR debug。这些没有被误报为本应用未捕获异常。故意的 HTTP 401/404 等负向测试在 Node 集成测试中执行，未混入上述正常浏览器路径的“零 404”统计。

## 首轮自动化验证（加固前）

| 命令 | 真实输出摘要 |
| --- | --- |
| `npm install` | added 91 packages，audited 92，found 0 vulnerabilities；提示 fsevents 安装脚本未被 allowScripts 覆盖，未额外批准。 |
| `npm run typecheck` | `tsc --noEmit`，退出 0，无诊断。 |
| `npm test` | `Test Files 15 passed (15)`；`Tests 191 passed (191)`；约 3.78 秒。 |
| `npm run build` | 48 modules transformed；index.html 0.81 kB、CSS 12.31 kB、JS 302.13 kB / gzip 94.77 kB；退出 0。 |
| `npm run validate:manifest` | XML schema、HTTPS URL、资源与平台检查通过；最终 `The manifest is valid.`；退出 0。 |
| `npm run doctor` | Node v26.14.0；Word 16.115.3；5 个本地引用资源及 4 张图标正确；退出 0。开发证书缺失 warning，wef 尚不存在；默认端口 3000/8787 空闲。 |
| `npm run sideload:mac -- --dry-run` | 报告将写入 Word wef 目录，同时明确 dry-run 未改动；退出 0。 |
| `git diff --check` | 通过，无空白错误。 |

`package-lock.json` 同步补上 package.json 原已声明的 Node engines 元数据；没有升级依赖版本。

## 清理及残余风险

- 测试标签页已关闭；Mock/代理进程与 Vite 收到 SIGTERM 后退出；检查 19341、19342、19343 不再监听，主动重新绑定验证释放。临时驱动程序位于 `/tmp` 并删除；复用 fixture 留在 `tests/`，由 `npm test` 自动启动和清理。
- 真正的 Word WebView、HTTPS mixed-content 与证书信任、真实 Word 选区/批注 API 仍需用户准备证书后做宿主验收；本报告没有把 fake Word 测试等同真实 Word 实测。
- 默认代理已拒绝已知元数据/链路本地 URL 主机，保留本地 Ollama 与公网 API；它不是通用 SSRF 沙箱。需要进一步收窄目标时配置 `PROXY_ALLOWED_HOSTS`；没有实现 DNS 地址固定或网络层出站隔离。不要把 `PROXY_ALLOWED_ORIGINS=*` 当默认部署方案。
- 禁止重定向是有意兼容性变化；部分网关需要填写最终规范 API 地址。Key 默认明文保存在用户 localStorage，可开启仅本次会话保存以避免密钥持久化；刷新或关闭后需重新输入。存储不可用时内存会话可继续操作，但跨刷新保存无法保证。
- 大响应体保留背压传输，并默认限制为 32 MiB、上游读空闲 120 秒；可配置或禁用。未进行操作系统内存压力破坏性压测。
- 四协议 Mock 证实了本项目的协议构造、解析和传输；不证明每个真实供应商账号权限、区域配额或其最新线上模型行为。

## 残余风险收口（基线 f74c3cb）

本轮新增 11 项测试，共 15 个文件、202 项测试全部通过；未访问真实模型服务，新增 UI 验证为 React/jsdom 回归，不另声称真实 Word 或浏览器 E2E。

| 风险 | 实现 | 回归证据 |
| --- | --- | --- |
| 无界响应与中途停滞 | PROXY_MAX_RESPONSE_BYTES 默认 33554432（解码后字节），PROXY_STREAM_IDLE_TIMEOUT_MS 默认 120000；0 可禁用。超限/超时取消 reader、AbortController 和下游连接，并释放计时器；空闲计时仅覆盖 reader.read，排除背压等待。 | 超限断流及上游 socket 关闭、首块/中途停滞取消、精确字节边界与中文、多块 SSE、8 MiB 慢下游暂停、正常完成无延迟 abort；环境变量非法值拒绝。 |
| 默认元数据/链路本地访问 | 拒绝 169.254/16、fe80::/10、IPv4-mapped IPv6、fd00:ec2::254、metadata.google.internal / metadata.goog；规范化大小写/尾点/IPv6，只允许显式白名单覆盖。 | URL 单测含十六进制 IPv4 与 mapped IPv6；真实代理返回 403 且 fetch 未执行，显式放行成功，本地/公网目标仍通过。 |
| API Key 持久化 | 连接器新增默认关闭的 ephemeralKey；开启时所有配置持久化路径把 apiKey 写为空字符串，运行期保留于内存，刷新清空。编辑器说明默认明文保存与会话生命周期。 | 默认兼容、持久转会话、复制/切模型/激活仍不落 Key、关闭选项恢复持久化；UI 勾选后切预设不丢选项，保存前后鉴权与测试连接可用，localStorage 无密钥且新 store 密钥为空。 |

本轮最终验证：`npm run typecheck`、`npm test`（202/202）、`npm run build`（48 modules，JS 302.79 kB / gzip 94.99 kB）、`npm run validate:manifest`（The manifest is valid.）、`npm run doctor`、`git diff --check` 均退出 0。doctor 仍提示缺少 HTTPS 开发证书，用户需本机手动运行 `npx office-addin-dev-certs install` 并完成系统授权；本轮未安装证书。
