# 送货单 → Excel 自动识别（delivery-ocr）

上传送货单图片，调用视觉大模型自动识别，生成**固定表头** Excel。提供两种形态：

- **网页版**（本目录）：纯前端静态站点（GitHub Pages），无服务器、无运行成本，全部在浏览器本地完成。
- **本地版**（`local/` 目录）：纯本地 Python 脚本，零网页、零 CORS 限制，兼容 Windows 7 / 10，可批量识别整个文件夹。详见 [`local/打包说明.md`](local/打包说明.md)。

---

## 一、网页版（GitHub Pages）

### 功能
- 多图上传（3–4 张，自动压缩至 ≤2000px / JPEG q85，10MB→约 1–2MB）
- 调用 **OpenAI 兼容** 视觉大模型（预设见下表）
- 严格提示词约束输出固定 JSON 字段
- 一键生成 Excel：固定表头（含台头公司名称）+ 数据 + 金额合计
- **日期列固化格式（2026-08-16）**：日期转为真实日期值并锁定单元格格式 `yyyy-mm-dd`（如 `2026-08-05`），微信 / QQ / Excel / WPS / 手机表格打开显示一致，不再出现 QQ 打开日期变样的问题
- **执行总耗时实时计时**：「③ 识别结果预览」标题右侧徽章，从点击识别开始实时跳秒，完成/失败定格

固定表头：

```
单据编号 | 日期 | 台头公司名称 | 名称及规格 | 规格型号/颜色 | 数量 | 单位 | 单价 | 金额 | 备注 | 客户/收货单位
```

### 模型预设（网页版）
页面下拉直接切换，**顺序即优先级，失败自动按序降级**：**商汤经自有 CF 代理；Agnes 国内需系统代理；硅基流动直连**：

| 顺序 | 预设 | Key 框 | 端点 | 视觉? | 费用/备注 |
|---|---|---|---|---|---|
| **① 首选** | **商汤日日新 6.8-Flash-Lite** | 商汤 Key | `token.sensenova.cn/v1/chat/completions` | ✅ | 积分制（260K 上下文/最大输出 64K）·**实测最快最好** |
| **② 备用** | **Agnes 3.0-Flash** | Agnes Key | `apihub.agnes-ai.com/v1/chat/completions` | ✅ | 免费（512K/64K）·国内需系统代理 |
| **③ 备用** | **硅基流动 GLM-5.3-Flash** | 硅基流动 Key | `api.siliconflow.cn/v1/chat/completions` | ✅ | 便宜·浏览器直连 |

> 🗑️ **智谱 GLM-4.6v 已于 2026-12-14 移除**：用户实测不可用（疑似免费额度不足/不给用），预设/下拉/Key 框一并删除。

### 关闭思考（Thinking）——三家官方写法不同，均已按官方文档对齐
| 模型 | 官方关闭方式 | 实测效果 |
|---|---|---|
| 商汤 6.8-Flash-Lite | `reasoning_effort: "none"`（默认 `medium`；官方唯一开关） | ✅ 生效（关掉后最快） |
| Agnes 3.0-Flash | `chat_template_kwargs: { "enable_thinking": false }`（官方 OpenAI 兼容格式；Anthropic 格式为 `thinking:{type:...}`） | ✅ 默认本就不思考（实测 reasoning 字数 0） |
| 硅基流动 GLM-5.3-Flash | **顶层** `enable_thinking: false`（官方推荐；另有 `thinking_budget` 控制思维链长度，官方注明仅 Qwen3 系列严格遵守） | ⚠️ **该模型不遵守**：关掉仍输出 reasoning_content（实测 264–1858 字），属模型侧强制思考 |

> **关思考确实更快**：思考阶段的 token 纯属额外延迟。实测（同一张图、流式、硅基流动 GLM-5.3-Flash）：带约 900 字 reasoning 时首字 4.8s / 总 5.7s；Agnes 关思考后首字 **1.2s** / 总 1.5s。**结论：结构化的 OCR 抽取不需要思考，关掉更快也更省 token。**
> ⚠️ 注意：早期版本把 `enable_thinking` 放在 `chat_template_kwargs` 里发给硅基流动，**位置不对**（官方要求顶层），等于没发；现已改为各预设独立 `think` 字段，按上表官方写法发送。
> 默认预设为 **商汤日日新 6.8-Flash-Lite**；三者均设 `max_tokens:8192`，避免 JSON 被截断。
> 🌐 **通道可达性核查（2026-12-14）**：**Agnes 域名在国内已遭 DNS 污染/封禁**——`apihub.agnes-ai.com` 被解析到 Facebook 段 IP（`2a03:2880:…face:b00c`、`31.13.75.5`）及投毒 IP，TCP 直连 20s 全超时；本机开系统代理（clash 等）时实测 200 OK / 2s。**无代理时它会自动降级到其他通道**。硅基流动 GLM-5.3-Flash 直连正常。**商汤原生 OPTIONS 预检返回 404 → 浏览器无法直连，故走自有 CF 代理**（`proxy.hellohopo.dpdns.org`，转发实测正常）。
> ⚡ **SSE 流式 + 超时降级（2026-08-08 起）**：识别改为流式输出（内容边生成边在「③ 识别结果预览」上方滚动显示，体感提速）；**空闲超时 40s**（**指"连续 40s 零数据"而非总时长上限**——一旦收到任何输出就重置计时，慢但持续吐字的批次不会被误切；只有 40s 内一点数据都没有——含"有响应头但无正文"的情况——才中断并自动切换下一个有 Key 的模型）；**最多 3 轮循环切换**（每个有 Key 的模型按顺序反复尝试，任意一轮成功即停，可点「停止」按钮随时中止）；**网络级失联的通道在本次识别后续轮次自动跳过**（打印「⏭️ 跳过已失联通道」，避免每轮白等连接超时）；模型偶发输出 JSON 对象而非数组时会自动归一化为数组。
> 💡 **报错定位**：每个通道失败都会打印「✗ 通道名 失败：原因」；**401 = Key 无效/已注销**（需到平台重新生成并填入），**403 = 无权限/余额/积分不足**。
> 🔄 **Agnes 升级（2026-09-19）**：原 `agnes-2.0-flash` 已被官方标记 **Deprecated（下线）**，本项目已迁移到 **`agnes-3.0-flash`**（同一 Base URL / 端点 / 参数结构，仅改 model 名；实测支持 base64 内联图 + SSE 流式）。官方推荐的迁移目标为 `agnes-2.5-flash`，3.0 若异常可退此档。
> 历史上曾内置「硅基流动 Qwen3.5-397B-A17B」「硅基流动 Qwen3.5-35B-A3B」「商汤 SenseNova（旧版）」「智谱 GLM-4.6v」预设，均已换代或移除。

### 使用
1. GitHub Pages 打开站点（页面底部会显示「脚本版本」，用于确认是否为最新版）
2. 选择模型预设 → 在对应 Key 框填入 API Key（只需填 1 次，永久记住；框下方会出现「✅ 已保存到本机」）
3. 上传送货单图片（可多选）
4. 点「识别并生成 Excel」→ 右侧徽章实时显示耗时 → 预览表格 → 点「下载 Excel」
5. API Key 存浏览器 localStorage（仅本机可见，不上传任何服务器）

### 部署（GitHub Pages）
- 仓库根目录即站点根；Settings → Pages → Source 选 `main` 分支 `/ (root)`
- 推送后自动生效，无需构建

### 页面缓存与版本（重要，2026-12-14 起）
GitHub Pages 对静态资源的强缓存策略实测为：`index.html` → **10 分钟**，`js/*.js` → **4 小时**。
曾因此踩坑：改完代码后浏览器仍在跑旧版 `app.js`，表现为「新界面 + 旧逻辑」——
- 日志里模型名还是已删除的旧预设（如「硅基流动 Qwen3.5-35B-A3B」）；
- 选新预设（`glm53` / `sensenova`）点识别**毫无反应**（旧脚本里没有这两个预设，处理函数静默抛错）；
- 新加的 Key 输入框输入内容后刷新即清空（旧脚本没给它挂保存监听）。

**现有规避措施**：
1. `index.html` 用内联脚本为 `js/prompt.js` / `js/excel.js` / `js/app.js` 拼上 `?v=<时间戳>` → **每次打开都拿最新代码，永不复发**（仅 `vendor/xlsx.full.min.js` 保留长缓存）。
2. 页面底部显示「脚本版本 …」，识别日志第一行也会打印同一版本号 → 一眼判断是否旧缓存。
3. 防御提示：预设不存在时明确提示「页面脚本是旧版本，请 Ctrl+F5 强制刷新」；缺 Key 时在日志里醒目提示并自动聚焦到对应 Key 框。

**判断/处理**：日志第一行没有「页面脚本版本 …」＝还在跑旧缓存 → **Ctrl+F5** 强制刷新；手机端可换无痕窗口、或在网址后加 `?x=1` 绕过。

### 关于 CORS（重要）
- **硅基流动** 实测支持浏览器直连：OPTIONS 预检返回 `Access-Control-Allow-Origin` 及 `Allow-Headers`（含 `Authorization`、`Content-Type`），浏览器可直接 `fetch`，**无需代理**。
- **Agnes 直连（CORS 没问题，问题在网络）**：`apihub.agnes-ai.com` 预检实测返回 `Access-Control-Allow-Origin: *`，浏览器可直连；但 **2026-12-14 起国内 DNS 被污染/封禁**（解析到 Facebook 段 IP、TCP 超时），必须开系统代理才能用。自有 CF 代理 `proxy.hellohopo.dpdns.org` → Agnes 仍被 Cloudflare 限流（**429 / code 1015**，秒回），故不给 Agnes 挂代理，改为靠系统代理 + 自动降级。
- **Agnes 端点域名注意**：必须用 `apihub.agnes-ai.com`（实测 OPTIONS 预检 `Access-Control-Allow-Origin: *`）。其另一域名 `api.agnes-ai.com` 预检返回 404、**无 CORS 头**，浏览器直连会失败，切勿使用。Agnes 3.0-Flash 实测**支持 base64 `data:` 内联图片 + SSE 流式**（与本项目发送方式一致），512K 上下文、免费。
- **商汤 SenseNova 不能浏览器直连，已改为经自有 CF 代理**：其 `token.sensenova.cn` OPTIONS 预检返回 **404**（无 CORS），但**经 `proxy.hellohopo.dpdns.org` 转发实测正常**（转发后 401 = 通）。故 `sensenova` 预设在 `MODEL_PRESETS` 里挂了 `proxy`，浏览器侧由代理补 CORS。
- 早期曾从 Cloudflare Workers（国内被墙）切换为国内厂商直连；现在仅商汤一家需要代理（因其无 CORS），其余直连。

---

## 二、本地版（local/，可选）

适合不想开网页、要批量处理、或需使用商汤等模型的场景。纯本地 Python，逻辑与网页版一致（同提示词 / 表头 / 合计 / 解析容错）。

| 项目 | 说明 |
|------|------|
| 形态 | 命令行 / Tkinter 桌面 GUI，输出 `送货单_日期.xlsx` |
| 系统 | Windows 7（需 Python 3.9）/ Windows 10（Python 3.9 或 3.11）/ **Android（Termux，直接跑源码）** |
| CORS | 无限制，商汤亦可接 |
| 打包 | PyInstaller 打成 exe 双击运行（见 `local/打包说明.md`） |

> **打包一次、两套通用**：用 **Python 3.9** 打的 exe（可在 Win10 上装 3.9 打包），**Win7 与 Win10 都能直接双击用**，Win7 端无需安装 Python。切勿用 Python 3.11 打包（Win7 跑不了）。
> **安卓**：用 Termux 终端直接跑 `ocr_delivery.py`（无需打包），商汤等任意模型可接；步骤见 `local/打包说明.md` 第五节。

入口与完整用法见 **[`local/打包说明.md`](local/打包说明.md)**。

---

## 文件结构
```
delivery-ocr/
├── index.html                 # 页面 UI（含执行总耗时计时徽章）
├── css/style.css
├── js/app.js                  # 主流程：压缩→调API→解析→生成→计时
├── js/prompt.js               # 严格提示词（固定表头字段）
├── js/excel.js                # SheetJS 封装（台头+表头+数据+合计）
├── vendor/xlsx.full.min.js    # 内置 SheetJS（不走 CDN）
├── local/                     # 本地 Python 版（零网页、零CORS，兼容 Win7）
│   ├── ocr_delivery.py        #   命令行主程序（单文件）
│   ├── gui_delivery.py        #   桌面 GUI 窗口版（Tkinter，零额外依赖）
│   ├── requirements.txt       #   依赖（锁 Win7/Py3.9 兼容版本）
│   ├── .env.example           #   密钥模板
│   ├── .gitignore
│   └── 打包说明.md            #   使用 + exe 打包指南
└── README.md
```

## 安全说明
- API Key 由你手动填入：网页版仅存本机 localStorage；本地版仅存同目录 `.env`，**均不写进代码、不上传服务器**。
- 网页版识别过程全部为浏览器**直连**模型 API，不经过任何代理或第三方服务器。
- 页面 / 工具仅供个人自用，勿公开分享链接。

## 自定义
- 改表头/提示词：编辑 `js/prompt.js` 与 `js/excel.js` 的 `EXCEL_HEADERS`（本地版在 `local/ocr_delivery.py` 内同步定义）
- 换模型接口：网页版 UI 填对应 Base URL / Key / Model；本地版改 `local/ocr_delivery.py` 的 `MODEL_PRESETS`
