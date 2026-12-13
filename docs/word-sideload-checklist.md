# Word for Mac 真机侧载与 HTTPS 实测验收清单

本指南面向 **macOS + Microsoft Word 桌面版** 的真机联调与验收，涵盖：首次安装信任开发证书、一键启动 HTTPS 联调环境、在 Word 中打开加载项、使用任务窗格内「宿主诊断」排查环境，以及逐项功能验证与卸载清理。

> **本机前置检查结论（自动体检基线）**：
> - Node.js：`v26.14.0`（满足 `>=22.18`）
> - Microsoft Word for Mac：已安装 `16.115.3`（`/Applications/Microsoft Word.app`），沙盒文档目录已就绪
> - `manifest.xml`：通过离线资源/HTTPS 一致性检查与官方 XSD 校验
> - HTTPS 开发证书：`~/.office-addin-dev-certs` 尚未安装（**首次实测前仅需运行下文第 1 步一条命令**）

---

## 一、首次准备：安装并信任本地 HTTPS 开发证书（仅需一次）

Word for Mac 强制要求任务窗格与本地代理均运行在**受系统信任的 HTTPS** 下。请在你的本机终端中手动执行以下命令（会弹出 macOS 管理员密码 / 钥匙串信任授权框，需本人确认）：

```bash
npx office-addin-dev-certs install
```

执行完成后，运行只读体检确认证书状态、有效期剩余天数与钥匙串 CA 信任状态均为 `✓`：

```bash
npm run doctor
```

> **提示**：证书有效期通常为 30 天。日后若 `npm run doctor` 提示证书即将过期或已过期，可运行：
> ```bash
> npx office-addin-dev-certs uninstall && npx office-addin-dev-certs install
> ```

---

## 二、一键启动 HTTPS 联调环境

确认证书就绪后，日常实测只需一条命令：

```bash
npm run word:start
```

该命令会按序自动执行：
1. **检查 HTTPS 开发证书**：若缺失或已过期，立即以退出码 `2` 快速失败并打印安装命令，**绝不静默降级为 Word 无法加载的 HTTP**；
2. **校验 `manifest.xml`**：确认 GUID、`<SourceLocation>` 与全部 `<IconUrl>` / `<bt:Image>` 文件存在且统一为 `https://`；
3. **侧载清单（`sideload:mac`）**：安全写入 `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/office-ai-addin.manifest.xml`（绝不改动其他加载项清单）；
4. **并行启动服务**：同时启动 Vite HTTPS 前端（`https://localhost:3000`）与 `PROXY_HTTPS=1` 本地 CORS 代理（`https://localhost:8787`）；
5. **就绪探测**：轮询验证 `https://localhost:3000/index.html` 与 `https://127.0.0.1:8787/health` 均返回成功后再打印 Word 打开指引；
6. **优雅退出**：按 `Ctrl+C`（`SIGINT` / `SIGTERM`）自动停止 Vite 与代理子进程，不留僵尸进程。

### 常用可选参数

| 命令 | 说明 |
| --- | --- |
| `npm run word:start -- --dry-run` | 仅预览执行计划（不启动进程、不改动 `wef` 目录），适合排障 |
| `npm run word:start -- --no-sideload` | 跳过写入 `wef` 目录（已侧载且清单未变更时可用） |
| `npm run word:start -- --no-proxy` | 仅启动 Vite HTTPS 前端，不启动本地代理 |
| `npm run word:start -- --http-only` | 显式以纯 HTTP 启动（仅限浏览器 Mock 调试，Word 桌面版无法加载） |

---

## 三、在 Word for Mac 中打开加载项

1. **完全退出并重新打开 Word**：按 `Command + Q` 完全退出 Microsoft Word 后重新启动，使 Word 重新读取 `wef` 目录中的清单。
2. 新建或打开任意 Word 文档。
3. 在顶部功能区点击 **「开始」→「加载项」**（部分版本在 **「插入」→「加载项」→「我的加载项」**），选择 **「AI 文档助手」**（或直接点击「开始」选项卡右侧的 **「AI 助手」** 按钮）。
4. （可选）如需在任务窗格右键使用 **“检查元素”** 调试 WebView，可在终端执行一次：
   ```bash
   defaults write com.microsoft.Word OfficeWebAddinDeveloperExtras -bool true
   ```

---

## 四、真机逐项验收清单

打开侧边栏后，建议按以下顺序逐项确认：

### 1. 宿主诊断自检（首屏必做）
- [ ] 点击顶栏 **「ⓘ 宿主诊断」** 按钮打开诊断面板，确认 380px 窄屏下无横向溢出、排版清晰。
- [ ] **宿主类型**：显示 `Word · Mac`（绿色 Live 徽标），而非 `Browser Mock`。
- [ ] **Office.js**：显示 `已初始化（Office.onReady 就绪）`。
- [ ] **页面协议**：显示 `HTTPS ✓`（`https://localhost:3000`），无 HTTP 警告条。
- [ ] **WordApi 能力检测矩阵**：确认 `WordApi 1.3`（选区读写）、`1.4`（批注）、`1.5`（修订模式）均为 `✓ 支持`；`1.6`（逐条修订管理，「修订审阅」标签依赖）在较新版 Word 上应为 `✓ 支持`，旧版为 `✗ 不支持` 时修订审阅会给出降级提示。
- [ ] **本地代理连通性**：先在顶栏 `⚙` 连接器面板 →「本地 CORS 代理」中把代理地址设为 `https://localhost:8787`，再回到「宿主诊断」点击 **「检测本地代理连通性（/health）」**，确认显示 `✓ 本地代理连通正常`。
- [ ] **脱敏复制**：点击 **「复制诊断信息」** 粘贴到记事本核对，确认包含宿主、协议、能力矩阵与代理状态，且**不含任何 API Key 或文档正文**。

### 2. 模型连接器与流式对话
- [ ] 在顶栏 `⚙` 添加或编辑一个模型连接器（需要跨域代理的服务商选择「经本地代理」）。
- [ ] 点击 **「测试连接」** 与 **「拉取模型」**，确认成功返回模型列表且耗时正常。
- [ ] 发送一条普通聊天消息，确认流式增量渲染、Markdown 排版、代码块复制与 **「停止生成」** 正常。

### 3. 文档读取与写回闭环
- [ ] 在 Word 文档中选中一段文字，确认输入框上方出现 `+ 选区（N 字）` 按钮并能挂载为附件。
- [ ] 运行快捷动作（如 **润色 / 翻译 / 总结**），确认回答下方出现写回按钮。
- [ ] 点击 **「对比差异」**，确认红删绿增 Diff 预览与字数统计正常。
- [ ] **直接写回**：分别验证 **「替换选区」**、**「插入后方」** 与 **「添加批注」**，确认文档内容与批注即时生效。
- [ ] **修订模式（Track Changes）写入**：开启 **「修订模式写入」** 开关，执行替换选区 / 插入后方，确认 Word 中记录为修订条目，且**操作完成后文档原有的“修订”开关状态未被意外改动**。

### 4. 长文档与会话持久化
- [ ] 在较长文档中点击 `+ 全文`，确认超过单次预算时弹出分段挂载选择器（第 `i/N` 段 / 首尾摘要窗口）。
- [ ] 关闭并重新打开任务窗格，确认历史会话列表与连接器配置正常保留（如勾选「仅本次会话保存密钥」，确认重启后 Key 未落盘）。

---

## 五、常见问题排查

| 现象 | 原因 | 解决方法 |
| --- | --- | --- |
| `npm run word:start` 报错退出码 `2` | 缺少或过期的 HTTPS 开发证书 | 运行 `npx office-addin-dev-certs install` 并在弹窗中授权 |
| 任务窗格空白或提示证书错误 | 钥匙串未信任 Office Dev CA，或证书已过期 | 运行 `npm run doctor` 检查；必要时执行 `npx office-addin-dev-certs uninstall && npx office-addin-dev-certs install` 后重启 Word |
| 「宿主诊断」提示 **混合内容（Mixed Content）** | HTTPS 任务窗格请求了 `http://127.0.0.1:8787` | 使用 `npm run word:start`（或 `PROXY_HTTPS=1 npm run proxy`），并将代理地址改为 `https://localhost:8787` |
| Word 中出现两个「AI 文档助手」条目 | `wef` 目录残留了旧的同 `<Id>` 清单 | 运行 `npm run doctor` 查看重复文件名，清理旧清单后重启 Word |
| 端口 `3000` 或 `8787` 被占用 | 已有旧 dev/proxy 进程未退出 | 运行 `lsof -nP -iTCP:3000 -sTCP:LISTEN` 或 `:8787` 找到并结束旧进程 |

---

## 六、测试结束与卸载清理

1. 在运行 `npm run word:start` 的终端按 `Ctrl+C` 优雅关闭 Vite 与本地代理。
2. 如需从 Word for Mac 移除侧载清单（仅删除 `office-ai-addin.manifest.xml`，不动其他插件）：
   ```bash
   npm run unsideload:mac
   ```
3. 重启 Word 后加载项条目即消失。
