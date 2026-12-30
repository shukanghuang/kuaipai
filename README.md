# 快排助手 · Word / WPS 一键排版插件

参照「思享排版助手 4.0.1」参数界面实现的文字快排插件：**WPS 文字加载项（主）+ Microsoft Word Office 加载项（同内核）**，共享同一套参数模板、段落识别、清理规则与设置界面。

![设置界面](docs/screenshot-settings.png)

## 一、功能对照

| 需求 | 实现 |
|---|---|
| 1. 一键排版 / 选中区域快排 | 功能区「一键排版」按当前模板重排全文；「选中快排」只重排选中的段落，不改页面设置与页码；支持一键撤销（自定义 UndoRecord） |
| 2. 排版参数模板，支持新增模板 | 设置窗口底部「当前模板」下拉：系统默认（只读）+ 自定义模板；支持新建、保存并设为当前、切换、重命名、删除、还原；WPS 端持久化到加载项目录 `kuaipai_config.json` |
| 3. 默认参数模板 | 完全按参考截图取值（见下表），写在 `src/core/core.js` 的 `defaultParams()` |
| 4. 自动设置文件红头 | 「自动红头」自动识别文首的机关标志 / 发文字号 / 签发人并套红（幂等，不重复插入）；文首没有红头时按「红头设置」生成红色机关标志、文号、签发人、红色分隔线（可设线宽、线后空行）。「红头设置」表单默认预填可直接编辑的示例：`XX政府文件` / `XX政府〔2027〕XX号` / 签发人 `XXX`（清空则不生成）。「一键排版」也会自动识别已有红头并套用红头样式 |

### 默认模板（系统默认，对应截图）

- 页边距：上 3.7、下 3.5、左 2.8、右 2.6、页眉距 1.5、页脚距 2.5（厘米）
- 复选项：标准网格设置（22×28）否；修正分号否；落款加盖公章（印章居中）否
- 字体参数（行距单位为磅，首行缩进单位为字符）：

| 文本类型 | 字体 | 字号 | 加粗 | 行距 | 首行缩进 |
|---|---|---|---|---|---|
| 主标题 | 方正小标宋简体 | 二号 (22pt) | 不加粗 | 32 | 0 |
| 一级标题 | 黑体 | 三号 (16pt) | 不加粗 | 28 | 2 |
| 二级标题 | 楷体_GB2312 | 三号 (16pt) | 不加粗 | 28 | 2 |
| 三级标题 | 仿宋_GB2312 | 三号 (16pt) | 加粗 | 28 | 2 |
| 正文 | 仿宋_GB2312 | 三号 (16pt) | 不加粗 | 28 | 2 |
| 页码字体 | 宋体 | 四号 (14pt) | 不加粗 | — | — |

- 英文和数字：Times New Roman
- 关键词加粗：一是至十是 = 整句加粗；一要至十要 = 整句加粗；第一至第十 = 不加粗
- 页码设置：对齐 = 奇偶不同；开启 = 是；左/右符号 = `—`（生成 `— 1 —`，单页居右空一字、双页居左空一字）
- 清理选项：删除 AI 符号（`#` `*` `---`）= 是；删除空格（英文文档请选否）= 是；英文和数字字体 = 是

「仅关键词加粗」是界面额外提供的第三档（截图只有整句加粗/不加粗两档）。

### 排版识别规则（`src/core/core.js` → `classify`）

按顺序识别，表格内段落始终跳过（WPS 版）：

1. **红头块**：文首的「机关名（含 文件/委员会/政府/办公室/局/委/公司 等后缀）」→「发文字号（如 `X政发〔2026〕1号`）」→「签发人：XXX」，套红头样式（机关标志红色小标宋居中，文号仿宋三号居中，签发人楷体居右）。
2. **主标题**：红头之后首个非空、无句读、无序号、非主送机关的段落，套主标题样式（居中、固定行距、无缩进）；多行居中标题（依赖宿主提供对齐）一并识别。
3. **主送机关**：主标题之后、正文之前以冒号结尾的短段（排除「……如下：」这类引导句），楷体三号、顶格。
4. **落款**：文末识别成文日期（`2026年12月30日`、`2026年12月`、`二〇二六年十二月三十日`，以及公文里常见的待填写法：`XXXX年X月X日`、`XX年XX月XX日`、`2026年X月X日`、`2026年　月　日`）与它上一段署名。按真实公文样本（`w:jc=right`、`w:ind right=640`＝2 字 × 16pt）排版：**署名与日期均为仿宋_GB2312 三号、右对齐、右空二字、无首行缩进、固定行距 28 磅**（与正文的首行缩进/两端对齐区分开）；勾选「落款加盖公章（印章居中）」后署名与日期居中。
5. **层级标题**：`一、`→一级（黑体）；`（一）`→二级（楷体）；`1.` / `1、` / `（1）`→三级（仿宋加粗）。**标题句截止**：标题段若在句号 `。` 后（或手动换行 `Shift+Enter` 后）还有正文，只把开头的标题句（含句号）套标题字体，其后内容恢复为正文字体（如 `（一）提高政治站位。各部门要……` 中只有“（一）提高政治站位。”是楷体）；整段无句号/换行的标题保持整段标题样式；关键词加粗只作用于句号后的正文部分。
6. **附件**：`附件：` / `附件1` 开头段落，正文同字体但顶格左对齐、无首行缩进。
7. **正文**：其余非空段落，两端对齐、首行缩进 2 字符、固定行距 28 磅。
8. **关键词加粗**：正文/标题段落中按句（`。；！？` 分句）匹配关键词，整句或关键词加粗；「第一至第十」不会误伤「第十一」。
9. **清理**：先删除 `#` `*` 及连续 2 个以上 `-`，再按选项删除半角/全角空格（会先清理再识别，避免空格破坏 `一、` 等识别）；「修正分号」开启时把 `。二是`/`，三是` 等改为 `；二是`。

## 二、安装与使用

### WPS 版（推荐，开箱即用，完全离线）

发行包：`dist/快排助手_WPS版_v1.0.0.zip`

1. 解压后双击 `安装_WPS版.bat`（脚本会把 `jsaddons\kuaipai_1.0.0` 复制到 `%APPDATA%\kingsoft\wps\jsaddons\`，并在 `publish.xml` 追加 `<jsplugin name="kuaipai" ... type="wps" version="1.0.0" />`，保留已有条目；同时登记 HKCU Run 自启项 `KuaiPaiAddonServer` 并立即启动随加载项安装的本机参数服务 `server.ps1`——仅监听 `127.0.0.1:38471`，为设置弹窗提供页面与配置读写）。
   说明：参考项目实测 WPS 弹窗直接加载本地 `file://` 页面会空白，因此设置窗口改为由本机回环 HTTP 服务提供（`http://127.0.0.1:38471/settings.html`）；即使服务未启动，一键排版 / 选中快排 / 自动红头 也不依赖它（按钮会在需要时提示并尝试拉起）。
2. 完全退出 WPS 后重新打开 WPS 文字，功能区出现「快排助手」选项卡：
   - **一键排版**：全文排版
   - **选中快排**：只排选中区域
   - **自动红头**：套红 / 生成红头（未配置红头时自动打开红头设置窗口）
   - **红头设置**：打开设置窗口的红头页签
   - **参数设置**：打开「一键排版自定义参数设置」窗口（与截图同布局，新增了「红头设置」页签）
3. 手动安装、卸载与排错见 `安装说明.txt`（随压缩包）。

> 当前这台电脑已执行过安装：加载项位于 `%APPDATA%\kingsoft\wps\jsaddons\kuaipai_1.0.0`，重启 WPS 后即可在「快排助手」选项卡看到全部按钮。

### Word 版（Office.js 任务窗格）

发行包：`dist/快排助手_Word版_v1.0.0.zip`，解压后详见 `README_Word版.txt`。

- 结构：`manifest.xml`（WordApi 1.3，单一「打开快排助手」功能区按钮 + 任务窗格）、`taskpane.html`（内嵌同一套设置界面 + 任务栏按钮：一键排版 / 选中快排 / 自动红头）、`commands.html/js`、`server.js`（本机 `https://localhost:3443` 静态服务）、自签证书与导入脚本、`assets` 图标。
- 快速开始：安装 Node.js → 运行 `导入证书.bat` → 运行 `启动Word版服务器.bat` → `npx office-addin-debugging start manifest.xml desktop`（或按 README 用共享文件夹受信任目录旁加载）。
- 能力边界：页面边距、各级字体字号、固定行距、缩进、对齐、清理、关键词、页码（页脚 OOXML `PAGE` 域）、红头（OOXML，同样带 `XX政府文件` 等默认示例）均已实现；Office.js 未开放「标准网格 22×28」与红头横向缩放，Word 版忽略这两项；Word 版关键词按整段加粗；表格内文字未排除；标题句内嵌正文的「句号/换行截止」切分目前只在 WPS 版生效（Word 版标题段整段用标题字体）。

## 三、目录结构

```
kuaipai/
├─ README.md
├─ docs/                        界面截图
├─ src/
│  ├─ core/core.js              纯逻辑内核（默认参数、模板、识别、关键词、清理、红头识别）
│  ├─ ui/                       设置界面模板：settings.template.html / dialog.css / dialog.js
│  ├─ wps/                      WPS 加载项源码：ribbon.xml、js/main|util|ribbon|engine-wps、server.ps1、images/
│  └─ word/                     Word 加载项源码：manifest.xml、taskpane 模板、engine-word.js、word-bridge.js、server.js、证书、图标
├─ tests/
│  ├─ core.test.js              核心规则单元测试（node:test）
│  ├─ engine-wps.test.js        WPS 引擎逻辑测试（自建 WPS 对象模型 mock）
│  ├─ mock-wps.js               模拟 WPS/Word COM 对象模型
│  └─ ui_dialog_test.py         Playwright + Edge 真实浏览器交互回归
│  └─ ui_server_test.py         本机参数服务（127.0.0.1:38471）端到端界面回归
├─ scripts/
│  ├─ build_wps.py              生成 dist/jsaddons、settings.html、WPS 压缩包与安装脚本
│  └─ build_word.py             生成 dist/word、taskpane.html、Word 压缩包
└─ dist/
   ├─ 快排助手_WPS版_v1.0.0.zip
   ├─ 快排助手_Word版_v1.0.0.zip
   ├─ jsaddons/kuaipai_1.0.0/
   ├─ word/
   └─ 快排助手_设置界面预览.html   （纯浏览器预览，localStorage 演示）
```

### 技术要点

- **界面**：`dialog.css` + `dialog.js` 只写一份，由构建脚本分别内联进 WPS 的 `settings.html`（`Application.ShowDialog` 弹窗）与 Word 的 `taskpane.html`（Office.js 任务窗格）。浏览器预览为 localStorage 演示模式。
- **WPS 通信**：设置弹窗优先由随加载项安装的本机服务 `server.ps1` 提供（`http://127.0.0.1:38471/settings.html`，页面内联 `core.js` + `engine-wps.js` + `dialog.js`），读写 `/api/config`（落盘到加载项目录 `kuaipai_config.json`）。`ribbon.js` 打开窗口前先 `/ping`：在线用 `Application.ShowDialog(服务地址)`；不在线时**静默**改用加载项目录下的 `settings.html`（本地页面）打开，不弹任何阻断提示。弹窗页里「应用到文档」直接调用页面自身的 `SXWps.applyRedhead(wpsApp().ActiveDocument, state)`；`util.js` 的 `loadState/saveState` 顺序为 HTTP `/api/config` → `Application.FileSystem` → `localStorage`，主加载项每次动作都重新读取当前模板，因此「打开设置 → 保存 → 一键排版」立即生效。
- **Word 通信**：`word-bridge.js` 提供 `window.SXBridge`，设置保存在任务窗格 localStorage；操作栏按钮调用 `SXWordEngine`（`Word.run` 批处理）。
- **样式实现（WPS）**：`CharacterUnitFirstLineIndent` 真字符缩进，失败回退磅值；字体分设 `NameFarEast / NameAscii / NameOther`；行距 `LineSpacingRule=wdLineSpaceExactly(4)`；页码用 `Fields.Add(range, 33, '', false)` 插入 PAGE 域并清空旧页脚；红头分隔线用段落底边框（失败降级红色横线字符）；落款用右缩进（字号×字数）；操作包在 `UndoRecord.StartCustomRecord/EndCustomRecord` 中。

## 四、开源参考与差异（写作前的同类项目调研）

调研时检索到的主要同类项目（均为公开仓库/页面）：

1. **xkonglong/gw（小恐龙公文排版助手，GitHub ≈317 star，2026-10 起 MIT 开源）**：Word/WPS 的 C# VSTO 插件 + 30 个 VBA 脚本；按 GB/T 9704 提供页面版式、标题样式、红头红线版记插入、副本/盖章、VBA 脚本扩展。主体为闭源安装包，2026 年开源。优点：功能全面、国标细节到位；不足：安装需信任自签证书、WPS 需开第三方 COM、参数不可按模板整套切换。
2. **jxyang2025/gw（小恐龙 fork）**：新增国标配置版 VBA 与**纯 WPSJS 加载项**，仓库里记录了多条真机结论：WPS 12.1.0.21915 下 `ShowDialog` 加载本地 `file://` 页面会空白、`CreateTaskPane` 不渲染、WPS 自动生成 `index.html` 引入 `js/main.js`、`FileSystem` 只接受纯文件名、`publish.xml` 注册格式等。本次的 WPS 打包结构、FileSystem 用法、PAGE 域与段落底边框写法都参考并复用了这些经验。
3. **bdlover3/autoformat（WPS 公文自动格式化插件，Vue3 + Vite + WPS JSAPI）**：一键格式化（A4、页边距、标题/正文字体、行距、页码），本地持久化设置；功能偏「固定国标一套参数」，无多模板与红头生成。
4. **思享排版助手 4.0.1（官网 sxpaiban.cn，商业闭源）**：本次需求的 UI 与默认参数来源（仅作为交互与默认值参照，未解包/复用其代码）。
5. 其他：Word 侧常见方案还有 VSTO ClickOnce、VBA `.dotm` 模板；WPS 侧以 WPSJS 加载项与 WebOffice 为主。

**本项目的差异点**：
- 把截图中的完整参数面板做成**可多模板管理**：系统默认只读 + 自定义模板增删改查与即时切换，参数含页边距、6 类文本字体/字号/加粗/行距/缩进、关键词三组规则、页码对齐与符号、清理选项。
- 同一内核/UI 双端复用：WPS JSAPI（离线安装）与 Microsoft Word Office.js（任务窗格），默认值、识别与清理逻辑完全一致。
- 红头除了插入生成，还支持对已有红头要素的自动识别与就地套红（幂等），并与一键排版联动。
- 纯离线、无自签 ClickOnce、无 COM 注册；源码为可读的 JS，规则集中在 `core.js` 便于二次定制。

## 五、验证记录

- `node --test tests/core.test.js tests/engine-wps.test.js`：**27 项全部通过**（默认参数对照截图、参数钳制、模板 CRUD、各类段落识别、关键词范围、清理、红头识别/默认示例/插入/就地套红/幂等、标题句截止切分、落款占位/待填日期识别与右空二字样式、一键排版各角色样式与页面/页码/清理调用、选中快排边界）。
- 真实公文样本核对：解析本机 `Downloads` 中 3 份实际公文（答复/汇报/申请书）的 `document.xml`，确认落款署名与日期段落均为 `jc=right`、`ind right=640`（2 字）、仿宋三号；据此修正了日期识别（`2026年　月　日`、`XXXX年X月X日` 原本会被误判为正文）与日期右缩进（4 字 → 2 字）。
- `python tests/ui_dialog_test.py`（Playwright 驱动本机 Edge，headless）：**全部通过**，覆盖默认参数回显、默认模板只读、新建/保存/刷新持久化/删除/切换/重命名、红头页签保存与刷新保留、360px 窄屏无横向溢出、无 JS 报错。
- 真机 WPS COM（`kwps.Application 12.1.0.26373`，隐藏实例）实测段内子区间字体：对 `（一）提高政治站位。各部门要深刻认识。` 的句号后子区间单独设置 `Font.NameFarEast = 仿宋_GB2312` 成功（标题句区间不受影响），与 `inlineHeadingSplit` 的偏移算法一致。
- 真机 WPS COM（`kwps.Application 12.1.0.26373`，隐藏实例）逐项验证了引擎使用的真实 API：`PageSetup` 各边距/网格属性、`CharacterUnitFirstLineIndent`、`Font.NameFarEast/NameAscii`、`Borders.Enable/Item(-3)`、`Find.Execute`（Wrap=0 + ReplaceAll，含通配符 `-{2,}`）、`Footers` + `Fields.Add(PAGE)` 生成 `— 1 —`、`UndoRecord`、`Paragraphs` 插入。
- 安装脚本已在本机实际执行：加载项已复制到 `%APPDATA%\kingsoft\wps\jsaddons\kuaipai_1.0.0`，`publish.xml` 注册正确。
- 本机参数服务 `server.ps1`（127.0.0.1:38471）：实测 `/ping`、`GET/POST /api/config`（落盘 `kuaipai_config.json`、非法 JSON 返回 400）、`settings.html` 静态页（含 CORS `*`、路径穿越 404）。`python tests/ui_server_test.py` 通过 Playwright 打开 `http://127.0.0.1:38471/settings.html`：**全部通过**（默认回显、新建模板保存后服务端 JSON 与落盘文件同步更新、忽略脏 localStorage 从服务端回读、外部修改服务端配置刷新即回显、`#redhead` 直达红头页签、红头保存入服务端、页面内联 `SXWps`）。
- 安装脚本重新执行后：`%APPDATA%\kingsoft\wps\jsaddons\kuaipai_1.0.0` 含 `server.ps1`、`settings.html`（内联引擎）、`启动服务.bat`；`HKCU:\Software\Microsoft\Windows\CurrentVersion\Run` 已写入 `KuaiPaiAddonServer`，参数服务从安装目录启动并响应 `/api/config`。
- 安装/卸载全流程实测：`uninstall_wps.ps1 -Silent` 可停止参数服务、移除 `KuaiPaiAddonServer` 自启项、删除加载项目录并从 `publish.xml` 摘除条目（`/ping` 随之 404/连接失败）；再次 `install_wps.ps1 -Silent` 重新注册、自启并拉起服务（`/ping` → `pong`）。对已安装目录的 `http://127.0.0.1:38471/settings.html` 用 Playwright 只读打开：标题、默认模板「系统默认」、上边距 3.7、`SXWps.formatAll` 可用、无 JS 报错。
- 说明：本机未安装 Microsoft Word，Word 版未做真机点击测试（引擎按 Office.js WordApi 1.3 文档实现，逻辑与 WPS 版共享并通过单测）；WPS 加载项在重启 WPS 后的功能区点击未在本会话内人工点击验证（避免打断当前正在编辑的 WPS 文档）。如重启后遇到界面/弹窗问题，可按 `安装说明.txt` 排查。

## 六、已知限制与可扩展点

- 设置弹窗优先走本机参数服务 `http://127.0.0.1:38471`（安装脚本登记登录自启并立即启动；若首次启动仍不成功会再用 WMI 尝试脱离安装进程启动一次）。服务未运行时弹窗会自动改用加载项目录下的 `settings.html` 打开，功能不受影响、不再弹提示框；想让配置服务生效，双击加载项目录（`%APPDATA%\kingsoft\wps\jsaddons\kuaipai_1.0.0`）下的「启动服务.bat」即可（无需重装）。排版引擎本身不依赖该服务。
- 若 WPS 版本连 `ShowDialog` 的 http 地址也受限，可先用浏览器打开 `dist/快排助手_设置界面预览.html` 查看界面与参数（纯浏览器模式仅保存到浏览器本地 localStorage，不写回 WPS）。
- 红头机关标志字体若本机未安装「方正小标宋简体」，WPS/Word 会自动回退显示字体；可在红头设置里改成「方正小标宋_GBK / 宋体」等。
- 自动识别基于文本与对齐规则，特殊版式（竖排、文本框、多栏、合并行标题）可能需要用「选中快排」局部修正。
- Word 版受 Office.js 限制的差异见上文；`标准网格 22×28`、横向缩放尚未在 Word 实现。
