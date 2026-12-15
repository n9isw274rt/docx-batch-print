# 开发说明

面向需要修改代码的开发者。使用者请参阅 [README](../README.md)。

## 目录结构

```
src/
├─ Program.cs      入口：单实例互斥、DPI 设置、全局异常处理、--selftest 与更新器模式
├─ MainForm.cs     界面（纯代码构建，无 designer 文件）
├─ PrintPlan.cs    打印规则/分段计划：日常整份、封面/内容分打（纯逻辑，可单测）
├─ PrintEngine.cs  打印引擎：STA 线程、WPS COM 调用、分段送印、卡死看门狗
├─ Spooler.cs      winspool 互操作：枚举打印机、读取队列、清空队列；后台状态位映射
├─ PrinterStatus.cs 打印机状态探测：PJL INFO STATUS/PAGECOUNT、面板文字映射、端口解析
├─ UpdateService.cs  版本检查与更新包下载
├─ UpdateInstaller.cs  就地更新（解压、覆盖、重启）
├─ SettingsForm.cs   设置对话框：打印与队列 / 日志与配置 / 更新，恢复默认与目录入口
├─ UpdateForm.cs     更新确认/下载/安装弹窗（唯一安装入口）
├─ ReleaseNotesFormatter.cs  更新说明 Markdown → RichTextBox 轻量排版
├─ AboutForm.cs      关于对话框：版本、运行环境、目录、诊断复制、链接、检查更新入口
├─ AppDiagnostics.cs 运行环境/诊断文本（系统、.NET、WPS 注册表、目录；不建 COM）
├─ AppInfo.cs      名称、版本与仓库地址
└─ AppSettings.cs  配置读写（%LOCALAPPDATA%\DocxPrint\settings.json）
```

## 线程模型

```
UI 线程 ──创建──▶ STA 线程（PrintEngine.RunCore）
   │                    │
   │◀── IProgress ──────┘  进度回调，Progress<T> 自动切回 UI 线程
   │
   └─ BeginInvoke ──▶ 后台探测打印机状态后的界面刷新
```

三条约定，违反会直接导致故障：

1. WPS 的 COM 对象只能在 STA 线程上使用。`Task.Run` 使用 MTA 线程池，
   在其中创建 COM 实例会抛出异常，因此引擎显式创建 STA 线程。
2. UI 线程不执行阻塞操作：不调用 COM、不查询打印机状态、不读写大文件。
   打印机状态探测放在 `Task.Run` 中，完成后经 `PostToUi()` 回到 UI 线程。
3. 取消操作表示“不再提交新任务”，当前文档仍会送出，以免在打印机中留下半份作业。

## 完成判定

`PrintOut` 仅表示作业已交给打印后台，并不代表打印完成。
实测 WPS 约 500 ms 即返回，`BackgroundPrintingStatus` 随即归零。

实际判定依赖轮询 `EnumJobs`：

```
送出 → 队列中出现作业 → 队列排空 → 该份完成
```

作业刚送出时队列可能尚未反映，因此设置 2.5 秒宽限期；
`TimeoutSec`（默认 180 秒）用于应对离线打印机。

## 卡死看门狗

WPS 遇到加密文档、损坏文件、字体缺失、宏警告时会弹出模态窗口，
此时 `Documents.Open` / `PrintOut` 不会返回，也无法安全中断。

`HangWatchdog` 的处理方式：超过 `HangSeconds`（默认 120 秒）无心跳，即结束
**本程序启动的** `wps.exe` 进程，使 COM 调用抛出异常，随后重建实例并重试该文档。

仅在实例由本程序创建时执行（启动时依据 `Documents.Count == 0` 判断）。
若连接的是用户正在使用的 WPS 实例，看门狗不会终止进程，只记录日志。

## 清空队列的权限

`PRINTER_CONTROL_PURGE` 属于打印机级操作，需要管理员权限（实测普通权限一律返回 5）。
实现策略为：先尝试 PURGE，失败后逐条调用 `SetJob(JOB_CONTROL_CANCEL)`，
可取消当前用户提交的作业，其余作业失败并如实报告。

## 打印方案与规则框架（2026-12-15）

队列级打印规则，所有规则共享同一队列；设计目标：以后加规则只加定义和表单，不再改主界面。详见 `AGENTS.md`「打印方案、规则与封面分打约定」。

- **规则定义** `src/PrintRuleCatalog.cs`：`PrintRuleDefinition`（Id/Name/Fields/Hint/Apply/PlanNote）；`RuleField(Key,Label,Unit,Min,Max,Default)`；`Apply` 返回 `RuleApplyResult(Rule,Copies,Summary,Error)`。内置 `daily` / `cover` / `page-grouped`，原名「日常打印 / 封面/内容分打 / 封皮按页分打」。
- **主界面**：`打印方案` 下拉 + 蓝色摘要 + `参数…` + `另存为…`，下一行提示；`ApplySchemeUi` 只刷新摘要/提示/提示条；切换方案立即保存 `SelectedSchemeId` 并 `SyncLegacy`，启动日志 `打印方案：{名称}（{摘要}）。`。
- **方案存储** `src/AppSettings.cs`：`Schemes`（内置 3 条 + 自定义 `custom-xxxxxxxx`）+ `SelectedSchemeId`；`EnsureSchemes` 首次/缺方案时由旧 `PrintMode` 与旧参数迁移；校验规则/参数、clamp、内置排前；`SyncLegacy` 回写 `PrintMode`/`Copies`/`CoverCopies`/`ContentCopies`/`PageCoverPages`/`PageCoverCopies`/`PageContentCopies`，旧版本字段不删。`Load()` 会调用 `EnsureSchemes()`。
- **参数弹窗** `src/RuleParamsForm.cs`：按 `Fields` 生成 `NumericUpDown`；标题 `参数 — {方案名}`（自定义方案追加规则名），不单独显示规则类型行；padding 12/8、输入框 72、紧凑按钮，实测 416×212（旧 496×264）；错误红字 + 禁用确定；`恢复默认` 只改表单；确定后主窗口更新方案并保存。`SchemeNameForm` 校验非空/≤24 字/重名，用于另存为（未改，仍 436×204）。
- **启动/打印**：`StartPrintingAsync` 从当前方案 `Apply` 得到 `PrintRule?` + `Copies` + `Summary`；`Rule=null` 时按日常整份；`_runDefinition/_runValues` 供完成提示 `PlanNote`；日志/完成页数不再按 `PrintMode` 分支。
- **以后加规则**：① 在 `PrintRuleCatalog.All` 加定义（字段/校验/摘要/可选 `PlanNote`）；② 在 `EnsureSchemes` 加内置方案；③ 若分页算法是全新的，扩展 `PrintRule`/`PrintPlanBuilder`/`PrintEngine`（UI/弹窗不用改）。字段目前只支持整数数字框；枚举/文本/开关需扩展 `RuleField` 与 `RuleParamsForm`。
- **测试**：`PrintRuleCatalogTests`（默认值/校验/摘要/PlanNote/clamp/旧模式映射）+ `AppSettingsTests`（旧配置迁移、自定义保留与选中、非法规则清理、clamp、`SyncLegacy`）；共 99 个测试通过。UI 实测见 AGENTS；自定义方案删除/重命名/排序未做。
- **自定义方案**：当前支持另存、选中、改参数、重启记忆；不支持删除/重命名/排序。不要删除或重命名内置方案。

## 封面/内容分打（皮内打印）

队列级打印规则之一（内置方案 `cover`，默认走日常整份 `daily`）。设计见 `docs/design/cover-content-print.md`，要点：

- UI：主界面 `打印方案` 下拉选「封面/内容分打」，`参数…` 弹窗改封皮/内容；共享同一队列；持久化走 `Schemes`（旧字段兼容）。
- 规则参数默认封皮 4 / 内容 3；旧配置由 `EnsureSchemes` 迁移。
- 规则：`PrintPlanBuilder`（`src/PrintPlan.cs`，纯逻辑）把 `PrintRule.Cover(P,N)` 编译成 `PrintSegment[]`：
  `P > N` → `[第1页 × (P-N), 全部 × N]`；`P == N` → `[全部 × N]`；`P < N`、1 页文档 `P > N` 报错。
- 引擎：每个任务先打开文档取页数 → 解析计划 → 两段连续 `PrintOut` → 最后等一次队列；停止只在文件边界生效；部分送出标失败、不自动重打整行；`--selftest` 的页码范围也走同一 `PageRange`。
- **WPS 坑**：`PrintOut` 第 9 参 `Pages` 不生效；必须 `Range=3` + `From`/`To` 才能只打某几页（`MapPageRange`）。
- 封面模式日志/tooltip：`封皮 P + 内容 N×(L-1) = 实际页数`；列表页数列仍是逻辑页数。
- 测试：`tests/DocxPrint.Tests/PrintPlanTests.cs`；Phase 0 实测记录见设计文档 6.4；真实打印机单面物理顺序仍需真机验证（Xerox 离线时不得拿 priPrinter/PDF 冒充）。

## 封皮按页分打（多页封皮）

内置方案 `page-grouped`（「封皮按页分打」），与旧封面规则并存；参数默认 `coverPages=3`、`coverCopies=4`、`contentCopies=1`（旧配置由 `EnsureSchemes` 迁移；可在 `参数…` 里改并按「另存为…」存自定义方案）。设计见 `docs/design/page-grouped-cover.md`。

- 规则：前 K 页封皮，每页各打 P 份并按页分组；第 K+1～L 页内容整份打 N 份；不要求 `P >= N`，要求 `1 <= K < L`；单面。
- 计划：`PrintSegment` 带 `Collate`，新模式固定两段：
  `Exact(1,K) × P, Collate=false` + `Exact(K+1,L) × N, Collate=true`；
  物理页数 `P*K + N*(L-K)`。
- **WPS 第 12 参 Collate**：`Range=1..3, Copies=4` 默认按套 `123 123 123 123`，传 `Collate=false` 才是 `1111 2222 3333`（Phase 0 用 Microsoft Print to PDF 验证）。引擎 `PrintOut` 必须传第 12 参；不要改回只传 11 参。
- 队列实测：封皮作业 TotalPages=K、内容作业 TotalPages=L-K，顺序正确；真机物理顺序待验证（Xerox 离线）。
- 部分失败：封皮已送出/内容未送出时提示“封皮已送出，内容未送出”。
- 测试：`PrintPlanTests` 增加新模式的订单/页数/边界/`Collate`/P<N 用例；共 70 个测试通过（1.3.1 时为 58 个）。

## 共享打印机与打印队列

当前实现把每个文件作为一个 WPS `PrintOut` 作业送进本机 spooler，`WaitDrain` 只轮询本机队列是否为空：

- **“完成”的边界**：`PrintOut` 返回 + 本机队列空（或超时警告）；直连 TCP/IP 网络打印机时，本机队列清空通常只代表作业已交给打印机，不代表纸张已经打完。
- **本机 vs 他机**：本机其他程序/用户的作业会进入同一本地队列，`WaitDrain` 会等整个队列；其他电脑直接发给同一台网络打印机的作业本机看不到，可能在打印机内部插到我们的作业/两段之间。
- **不做的改进**（用户已确认，见 README/AGENTS）：开始前队列提示、job 级追踪、批量连续提交、独占/暂停打印机、单作业合并、修改“完成”/“清空打印队列”文案或加确认。
- **封面/内容分打**：两段连续提交、最后只等一次队列；仍不保证外部作业不插入；严格连续需专用打印机/错峰。
- `停止` 只停止后续提交，已进入队列的作业仍会打印；`清空打印队列` 只清本机队列，管理员权限下可能清掉本机其他人的作业。

## 自动更新

更新包永远只有**一个主程序 exe**。更新过程不复制、不备份、不删除安装目录里的其他文件：

```
%TEMP%\DocxPrint-update-<时间>-<pid>-<随机>\     （只保留一天）
├─ update.bin       下载的原始文件（可能随后被 Prepare 复制成 new\DocxPrint.exe）
├─ new\DocxPrint.exe  校验后的新版主程序
├─ updater\<当前 exe 文件名>   当前版本的最小副本，作为更新器进程
└─ backup\<当前 exe 文件名>    旧版主程序（唯一的备份）
```

流程：

1. 主程序下载并用 `SHA256SUMS.txt` 校验更新包，`Prepare` 只取出其中一个 exe（zip 也只提取 exe；拒绝非 PE 文件）。
2. 把当前 exe 复制到 `updater\`（单文件发布只复制 exe；开发构建才附带 dll / deps / runtimeconfig），以 `--apply-update` 启动更新器，然后退出。
3. 更新器等父进程退出（最多 30 秒）后，只替换安装目录里的**主程序 exe**：
   先清除目标 exe 的只读属性（微信接收文件常带只读；不清会报 `Access to the path is denied.`），
   新 exe 先复制到目标目录旁的 `.tmp` 并核对哈希 → 备份旧 exe 到 `backup\` → 同目录改名覆盖。
   覆盖不了就重试；仍失败则旧 exe 原样保留。替换后启动新 exe 失败会用备份还原，还原同样清只读。
4. 新程序启动后，后台清理 `%TEMP%\DocxPrint-update-*`：旧版（1.2.2 及更早）遗留的 `app/` 整目录副本立即删除；新版临时目录保留一天。

更新资产选择（`UpdateService.ScoreUpdateAsset`，兼容 1.3.1 及更早的历史带运行时版）：

- 运行中的 exe ≥16MB 判定为带运行时版（`IsRunningSelfContained`），优先选 `*selfcontained*.exe`；
- 框架依赖版优先选普通 `.exe`；类型不匹配 +4 分只作兜底；预发布 tag 不参与；
- **从 1.4.0 起不再发布 `selfcontained` 资产**（用户明确），选择逻辑保留仅为了兼容历史版本；不要重新加入带运行时构建/上传；
- 1.3.1 带运行时版升级到 1.4.0 时没有匹配资产，会兜底选到框架依赖版（需要 .NET 8 运行时）；README/release notes 已提示。

### 更新交互（2026-12-15 改版，详见 `docs/design/update-ux.md`）

- **检查**：启动后后台查一次，运行期间每 30 分钟复查；**已去掉 24 小时节流**（用户明确要求；不要再加 `LastUpdateCheckUtc`）。自动检查失败安静；手动检查（状态入口/右键）失败才显示重试。手动检查发现新版本会直接打开更新弹窗；自动检查发现新版本则按设置决定是否后台自动下载。
- **状态**：底部入口显示 `检查更新` / `已是最新版本 X` / `发现新版本 vX，点此查看` / `正在下载 vX… N%` / `新版本 vX 已就绪，点此查看` / `vX 下载失败/校验失败，点此重试` / `已跳过 vX`。入口位于「关于」左侧，固定宽度 `Sc(220)`、右对齐、`AutoEllipsis` + ToolTip 全文；状态文字变化不会推动任何按钮（实测 880 宽度下「关于」X 坐标不变）。
- **安装确认**：`UpdateForm` 是唯一安装入口；自动下载只准备包，不自动安装。已自动下载时弹窗显示“已下载并校验”，直接准备/重启；未下载时在弹窗内下载并显示进度。`MainForm` 不再有直通 `ApplyDownloadedUpdate`。
- **弹窗内容**：抬头（新版本、当前→新版本、包大小）、`ReleaseNotesFormatter` 排版的说明、状态/进度、`立即更新并重启` / `稍后` / `跳过此版本` + `打开发布页`。打印中可打开查看，但安装按钮禁用。失败保留弹窗，可重试/手动下载；关闭取消下载并清理临时目录。
- **跳过**：只抑制自动提醒；手动检查忽略 `SkippedVersion`，看到后清除跳过记录。`UpdateService.CheckAsync(CancellationToken)` 不再接收 skipped 参数，由 `MainForm` 判断；自动检查遇到跳过版本只显示“已跳过 X”，点击仍可打开弹窗更新。
- **并发/清理**：`_updateChecking` / `_updateDownloading` / `_updateDialogOpen` 防重复检查、并发下载和弹窗期间自动检查；下载途中被跳过后，完成时不能把状态改回“已就绪”；跳过/稍后/失败以 `_pendingZip` 文件和临时目录为准同步。
- `ReleaseNotesFormatterTests` 覆盖标题/列表/引用/代码块/粗体/行内代码/链接渲染；`AppDiagnosticsTests` 覆盖诊断文本与环境描述；`PrinterStatusTests` 覆盖 PJL 解析/面板映射/后台状态位/虚拟端口；`PrintRuleCatalogTests` 覆盖规则定义/校验/摘要/页数说明；`AppSettingsTests` 覆盖方案迁移/自定义方案/兼容字段；共 99 个测试通过。

### 打印机状态显示（2026-12-15）

- 顶部设备行「刷新」左侧 `设备：xxx` 固定宽度 90、右对齐、AutoEllipsis + ToolTip；点击重探。打印机下拉吃掉剩余宽度；已验证 880 下 `设备：就绪` 完整显示且按钮不移动。
- **2026-12-15 紧凑布局重做 → 方案化 → 去掉列表工具条**：设备行（打印机/状态/刷新 + 开始打印/停止）→ 固定高度「打印设置」（`打印方案` 下拉 + `参数…` + `另存为…` + 蓝色摘要；下一行提示；切换只换摘要/提示，不改变高度）→ **直接是文件列表**（文件列表工具条已删，`_btnAdd`/`_btnClear` 已删）→ 日志 → 底部（进度/当前文件 + 更新状态 + 关于 + 设置 + 更多）。添加文件：整窗拖放 / `Ctrl+O` / 双击空列表 / 右键「添加文件…」；清空列表：右键菜单（`_list` 与 `_lblEmpty` 共用 `ContextMenuStrip`）。「日志目录」「清空打印队列」收进更多。已删旧的模式单选/内联参数控件（`_rbMode*`/`_num*`/`_dailyParams` 等）；打印中 `_lblProgress` 显示 `i/N · 正在打印：短文件名`（`ShortName` 12 字）。方案/规则见上节。
- **整窗文件拖放**：`EnableWholeWindowDrop(this)` 递归给 Form 及全部子控件挂 `OnDragEnter/DragLeave/DragDrop`；`DragAcceptFiles(Handle,true)` + `WM_DROPFILES` 兜底内嵌子窗口；行拖拽排序只允许 `sender == _list`，且 `DragEnter`/`DragDrop` 校验；`AddPaths` 去重。空状态提示改为“拖到窗口任意位置”。外部拖放源实测：日志区、参数数字框、设置按钮均可添加；拖到已有文件/下拉去重（拖放实现早于方案化，方案化后未改动拖放）。
- 验证：1000/880 宽下日常/封面/按页方案 + 参数弹窗截图；方案切换后列表顶部位置不变；杀进程重启自定义方案/摘要恢复；`另存为…` 建方案；封面 P<N 红字+禁用确定、恢复默认、取消；priPrinter 5 页文档封皮按页分打 `3/4/1` 完成 14 页；`PrintRuleCatalogTests` + `AppSettingsTests` 共 99 个测试通过。截图：`docs/screenshot.png`、`screenshot-cover.png`、`screenshot-page-grouped.png`、`screenshot-params.png`、`screenshot-saveas.png`、`screenshot-scheme-custom.png`。
- `PrinterEntry.SpoolerStatusText` 映射 `PRINTER_INFO_2.Status`；`PrinterStatusProbe.ProbeAsync` 刷新后台状态 + 仅对当前选中、在线、TCP/IP 打印机做 PJL 只读探测（9100，`@PJL INFO STATUS` + `PAGECOUNT`；连接 1.2s / 读 0.7s）；`TryResolvePjlHost` 从标准 TCP/IP 端口注册表取 HostName（如 `192.168.1.27_1` → `192.168.1.27`）；虚拟（priPrinter/PORTPROMPT）和离线不探测。
- 短状态优先级：离线/后台异常位 > PJL 面板映射 > 后台打印中/处理中 > 未知；虚拟→`虚拟`。Tooltip 含后台状态、设备/面板原文、在线、累计页数、探测方式/时间与“看不到其他电脑作业”的提示。
- 刷新：启动/选中/刷新/点击标签触发（显示“检测中…”）+ 10 秒定时器（`showProgress:false` 静默刷新，避免每 10 秒闪一下）；本机打印期间 `_running` 跳过探测并显示 `设备：打印中`，finally 里静默重新探测；`_statusSeq`/`_statusCts` 丢弃过期结果。旧结果/旧选择不能覆盖新状态。
- 顺带修复：打印 finally 曾把 `_updateTimer` Stop/Dispose，导致自动更新复查永久停止；已移除，更新定时器只在 Dispose 释放。
- 验证：HP 在线 → `设备：就绪`（tooltip 累计页数 53514、面板“就绪”）；离线 Xerox → `设备：离线`；priPrinter → `设备：虚拟`；880/1000 截图。`PrinterStatusTests` 12 个；测试总数 86。`正在打印` 未在真实他人打印时验证（映射有单测）。

### 设置（2026-12-15 重做）

- 分组与文案见 README「设置」；数值范围/步长不变（超时 10–3600/10s，卡死 10–3600/10s，日志 0–3650/5 天），滚轮一格一步不变。
- 关闭自动检查 → 自动下载 checkbox 置灰（`AutoInstallUpdate` 保留勾选值；主窗口日志用 `AutoCheckUpdate && AutoInstallUpdate` 记录实际生效值）。
- 「恢复默认」只重置字段并写状态行，不保存；确定才应用。默认值来自 `new AppSettings()`。
- 紧凑布局：去掉旧版空余高度；`ClientSize=560x560`，约 576x599；验证了恢复默认、自动下载联动、取消关闭、文案不裁切。截图 `docs/screenshot-settings.png`。
- 按钮顺序：左下「打开配置与日志目录」「恢复默认」，右下「确定」「取消」（确定在左、取消在右，经典 Win32 顺序；`FlowDirection.LeftToRight`，`AcceptButton`/`CancelButton` 保持）。

### 关于与诊断（2026-12-15）

- `AboutForm`：图标/名称/版本、说明与免责声明、运行环境（系统 / .NET / WPS / 程序目录 / 数据目录）、链接行、状态行、复制诊断/检查更新/关闭。`检查更新…` 通过 `CheckUpdateRequested` 关闭后调主窗口 `OpenUpdateDialog()`，不复用/复制更新逻辑。
- `AppDiagnostics`：只读 `KWPS.Application` 注册与 `HKCU/HKLM\Software\Kingsoft\Office\6.0\Common` 版本的 `WPS` 状态；不创建 WPS COM、不枚举打印机；诊断文本不含文档内容/文件名/打印机列表。
- 产品名统一 `AppInfo.DisplayName`（文印助手）；单实例提示已从旧名改为 `AppInfo.DisplayName`。
- 验证：真实窗口截图、复制诊断（剪贴板内容）、检查更新关闭 About 后底部显示“已是最新版本 1.4.1”；`docs/screenshot-about.png`。

设计约束：

- **不要**整目录复制 `AppContext.BaseDirectory`，也不要整目录备份安装目录。安装目录可能是“下载”“桌面”甚至盘根，里面任何文件都不该进入临时目录或被动过。
- 更新器必须是**当前版本**的副本：`--apply-update` 的参数格式由启动它的旧版本自己决定，新版本只作为被动安装的文件，不承担更新逻辑。
- 临时文件必须与目标 exe 同目录（同卷）才能原子改名；`.tmp` 用当前 exe 名作前缀，启动时清理一天前的残留。
- 更新只认当前 exe 的文件名（`Environment.ProcessPath`），安装后仍以同名重启；不要写死 `DocxPrint.exe`。
- `--apply-update` 只接受临时目录内的新 exe、纯文件名，且目标 exe 必须存在；不要把参数校验去掉。
- **不要移除 `ClearReadOnly`**：微信接收的 exe 常带只读，只读目标会让 `File.Move/File.Copy` 覆盖报 `Access to the path is denied.`（1.3.1 修复）。
- **资产选择兼容历史部署方式**：代码按 exe 体积区分，保留以兼容 1.3.1 及更早带运行时版；但 **1.4.0 起不再发布带运行时资产**，当前 Release 只有精简 exe。不要把“发布 selfcontained”加回来。

2026-12 的 1.2.2 及更早版本仍会把整个安装目录复制到 `app/` 并整目录备份；从 1.2.3 起按上述设计执行。

## 构建

```powershell
dotnet build   src/DocxPrint.csproj -c Release -warnaserror
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false `
  -p:PublishSingleFile=true -o publish
```

产出约 300 KB 的框架依赖单文件，需目标机器安装 .NET 8 桌面运行时。

**从 1.4.0 起不再构建/发布带运行时（`selfcontained`）版本**（用户明确；1.3.1 是最后一个）。
不要再把 `--self-contained true` 的发布步骤或 `*-selfcontained.exe` 资产加回 workflow / Release。

推送 `v*` 标签会触发 `.github/workflows/release.yml`：构建框架依赖单文件、生成 `SHA256SUMS.txt` 并创建 Release；
`workflow_dispatch` 只需输入 tag，同样只构建这一个资产。

## 测试

```powershell
dotnet test tests/DocxPrint.Tests/DocxPrint.Tests.csproj -c Release
```

目前覆盖 `UpdateService` 的版本解析、历史资产选择（按部署方式匹配）与自包含体积判断，`UpdateInstaller` 的更新包准备/替换/还原/校验（含只读目标、只读新文件），以及 `PrintPlanBuilder` 的日常/旧封面/新按页分打分段、页数公式、`Collate`、页码范围解析与校验；`PrintRuleCatalog` 的规则定义/校验/摘要/页数说明；`AppSettings` 的方案迁移/自定义方案/兼容字段。共 99 个测试通过。纯逻辑改动应补用例；测试项目是唯一允许引用第三方 NuGet 包的地方。

## 发布流程

> **默认只在本地 commit，不自动 push。发版必须得到用户明确确认**；未确认时不要 `git tag`、不要 `git push`、不要创建 Release。

1. 改 `src/DocxPrint.csproj` 的 `<Version>`
2. 在 `CHANGELOG.md` 顶部写条目
3. 新建 `docs/release-notes/vX.Y.Z.md`
4. 提交（`release: 文印助手 X.Y.Z`）→ 打 tag `vX.Y.Z`
5. 仅在用户明确同意发版后：`git push origin main --tags`（同时推送 main 与 tag）
6. CI 自动出 `DocxPrint-vX.Y.Z-win-x64.exe` 与 `SHA256SUMS.txt`
7. 用 `gh release edit vX.Y.Z --notes-file docs/release-notes/vX.Y.Z.md --latest` 写入正式说明

从 1.4.0 起每次发布只提供框架依赖单文件；不再附带带运行时版本（1.3.1 为最后一个）。接手说明见根目录 `AGENTS.md`。

## 自检模式

```powershell
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1
```

无界面执行完整链路，退出码 0 表示全部成功。修改打印相关代码后建议先运行自检。

## 设计取舍

- 不使用 `System.Printing`：.NET 5+ 已移除该类库，改为直接调用 winspool，也不引入 WMI
- 不引入第三方 NuGet 包：保持零依赖，构建快、供应链简单
- 不做静默自动安装：自动下载可选（默认开），但替换/重启必须由用户在更新弹窗点「立即更新并重启」；先下载到临时目录、由独立进程完成覆盖
- 不实现打印预览：WPS 自带预览，工具无需重复实现
- 串行为硬性约束：并发提交会打乱打印机作业顺序，属于正确性问题而非性能问题

