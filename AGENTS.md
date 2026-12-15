# 文印助手 — 开发交接说明

本文件写给**接手这个仓库的人或下一个会话**。目标是让你在不开历史对话的情况下，十分钟内知道怎么改、怎么测、怎么发版。

## 项目一句话

Windows 桌面小工具（WinForms / .NET 8），把一批 `.docx` 串行送进指定打印机。通过 WPS 的 COM 接口送印（`KWPS.Application`），**不依赖 Word**。

- 仓库：https://github.com/n9isw274rt/docx-batch-print
- 当前版本：见 `src/DocxPrint.csproj` 的 `<Version>` 与最新 tag

## 常用命令

```powershell
# 构建（必须零警告）
dotnet build src/DocxPrint.csproj -c Release

# 发布单文件（约 260 KB，框架依赖）
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false `
  -p:PublishSingleFile=true -o out

# 自检：无界面跑完整打印链路（先装 WPS，拿虚拟打印机试）
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1

# 提交：默认只在本地 commit，不要自动 push
git add -A; git commit -m "fix: ..."

# 只有用户明确要求“推送/发版”时才执行下面两步
# git push origin main

# 发版：得到明确发版指令后，改版本号 + 写 CHANGELOG + 写 release notes
# → 提交 → 打 tag → 推送 main 与 tag
git commit -am "release: 文印助手 1.1.2"
git tag v1.1.2
# git push origin main --tags
gh release edit v1.1.2 --repo n9isw274rt/docx-batch-print `
  --notes-file docs/release-notes/v1.1.2.md --title "v1.1.2 — 摘要" --latest
```

## 目录与职责

```
src/                  全部代码（无第三方依赖）
  Program.cs          入口：--selftest、--apply-update、单实例互斥、DPI
  MainForm.cs         主界面 + 更新流程 + 设置/关于对话框调用
  PrintPlan.cs        打印规则与分段计划（日常/封面内容分打）
  PrintEngine.cs      STA 打印引擎、分段送印、卡死看门狗
  Spooler.cs          winspool P/Invoke（枚举打印机、读队列、清空队列）
  UpdateService.cs    版本检查、下载、SHA256 校验
  UpdateInstaller.cs  就地更新（Prepare/Apply/临时目录清理）
  SettingsForm.cs / UpdateForm.cs / AboutForm.cs
  AppDiagnostics.cs   关于/诊断信息：系统、.NET、WPS（只读注册表）、目录、复制文本
  AppInfo.cs          名称、版本、仓库地址（改名只改这里）
  AppSettings.cs      配置读写（%LOCALAPPDATA%\DocxPrint\settings.json）
docs/                 DEVELOPMENT（开发）、design/（功能设计草案）、release-notes/（每版说明）、screenshot.png
.github/              issue 模板、PR 模板、workflows
tools/make-icon.ps1   生成 src/app.ico
```

配置与日志：`%LOCALAPPDATA%\DocxPrint\settings.json` 和 `logs\yyyyMMdd.log`，不写注册表。

## 改动前必须知道的约束

1. **WPS COM 只能在 STA 线程**。引擎自己建 STA 线程，UI 线程不碰 COM；进度靠 `IProgress<T>` 回传。
2. **完成判定**：`PrintOut` 返回 ≠ 打完。用 `EnumJobs` 轮询队列排空，超时 `TimeoutSec` 兜底。
3. **串行**是正确性要求，不是性能问题：并发会让打印机作业顺序错乱。
4. **看门狗**只杀本轮新建的 `wps.exe` PID；连的是用户已有实例时只标记不杀。`WaitDrain` 期间要 `Beat()`，否则会被误判卡死。
5. **更新资产是单个可执行程序**。`UpdateService` 按评分选资产：与当前部署方式匹配优先（框架依赖版选精简 exe，带运行时版选 `selfcontained` exe；`IsRunningSelfContained` 按当前 exe >16MB 粗判），类型不匹配仅作兜底；预发布 tag 不作为升级目标；`UpdateInstaller.Prepare` 只接受单个 exe，zip 也只提取其中唯一的 exe，包内其他文件一律不铺进安装目录；下载后过 `SHA256SUMS.txt`（失败降级为 PE 头校验）。**不要**把资产选择改成“永远优先精简版”（历史带运行时版需要匹配）；但 1.4.0 起不再发布带运行时资产，当前 Release 只有精简版，旧带运行时版会作为兜底选到精简版。
6. **更新只替换主程序 exe，绝不整目录复制/备份**。更新器是当前 exe 的最小临时副本（单文件发布只复制 exe；开发构建才带 `DocxPrint.dll` / deps / runtimeconfig）；临时目录只有 `updater`、`new`、`backup` 三样。备份只存旧 exe（`backup\<当前 exe 名>`）；新 exe 先复制到目标目录旁的 `.tmp` 并核对哈希，再同卷改名覆盖；启动失败用备份还原。**替换/还原前必须清目标 exe 的只读属性**（`ClearReadOnly`）——微信接收的 exe 常带只读，只读目标是 `Access to the path is denied.` 的根因；不要移除。**不要**把 `CopyDirectory(AppContext.BaseDirectory, …)` 或整目录备份加回来——1.2.2 及更早的自动更新会因此把所在目录的全部文件（下载、桌面、甚至盘根目录）复制进 `%TEMP%`。
7. **更新器必须从临时副本启动**，用 `ProcessStartInfo.ArgumentList` 传参（手工拼引号会被目录末尾反斜杠转义）。`--apply-update` 参数为：`<newExe> <targetDir> <parentPid> <tempRoot> <exeName>`；`newExe` 必须在 `tempRoot` 内、`exeName` 必须是纯文件名。
8. **从临时目录运行（如压缩包里直接双击）时禁用自动更新**，`IsRunningFromTemp` 判定。
9. `JOB_CONTROL_DELETE = 5`；`PRINTER_CONTROL_PURGE` 需要 `PRINTER_ALL_ACCESS` 权限句柄，失败才回退逐条删除。
10. **不要假设 exe 文件名叫 `DocxPrint.exe`**。用户直接运行下载的 `DocxPrint-vX.Y.Z-win-x64.exe` 很常见，更新器必须用当前进程的实际文件名（`Environment.ProcessPath`），安装后仍以同名文件重启。
11. 启动时在后台清理 `%TEMP%\DocxPrint-update-*`：带 `app/` 的旧版整目录副本立即清掉；新版临时目录保留一天。清理必须跳过当前程序所在目录，且不能在 `--apply-update` 模式里执行（会删掉更新器自己）。

## 打印机状态显示约定（2026-12-15，用户确认只做显示）

- **范围**：只做状态显示，不做开始前等待/拦截、不做批中暂停、不做互斥锁/独占、不合单作业、不改共享队列；不要宣称“能防止别人打印”。其他电脑直连打印机的作业本机看不到；`设备：正在打印` 不区分来源。
- **位置**：`设备：xxx` 在顶部设备行、「刷新」左边，固定宽度 `Sc(90)`、右对齐、`AutoEllipsis` + ToolTip 全文；点击可重新探测。打印机下拉吃掉设备行剩余宽度，状态文字变化不能推动刷新/开始/停止；**880 最小宽度下必须完整显示 `设备：就绪` 且不挤掉控件**（2026-12-15 紧凑布局后重新验证）。
- **状态来源**：`PrinterEntry.SpoolerStatusText` 完整映射 `PRINTER_INFO_2.Status`（离线/卡纸/缺纸/门开/纸路异常/错误/暂停/输出箱满/需人工/缺粉/打印中/处理中/就绪）；`PrinterStatus.cs` 的 PJL 只读探测（`@PJL INFO STATUS` + `PAGECOUNT`，TCP 9100，连接 1.2s / 读 0.7s 超时）。只探测**当前选中**的 TCP/IP 打印机；虚拟/离线不探测；失败回退“未知”，不能谎报“就绪”。
- **解析与映射**：`PjlStatusParser` 纯逻辑可单测；面板文字按中英文关键词映射为 `卡纸/缺纸/门开/纸路异常/缺粉/错误/正在打印/预热/处理中/离线/就绪`，不认识但较短的原文保留，过长显示“未知”；tooltip 保留面板原文、ONLINE、累计页数、探测时间。
- **刷新策略**：启动/选中/「刷新」（F5）/点击标签触发（显示“检测中…”）；定时器 10 秒**静默**刷新（`showProgress:false`，不闪“检测中…”）；本机 `_running` 期间取消探测、显示 `设备：打印中`，不往 9100 发查询；打印结束 finally 里静默重新探测。`_statusSeq` + `_statusCts` 防旧结果覆盖新选择；不要去查全部打印机。
- **偶发修复**：打印 finally 里原来会 `_updateTimer.Stop()/Dispose()`，导致自动更新复查永久停掉；已移除（更新定时器只在 `Dispose` 释放，Tick 本身用 `_running` 守卫）。
- **额外信息**：不支持 SNMP/WMI（本机 HP SNMP 161 无响应；WMI 只到粗粒度）。PJL 查询走 9100 打印通道，本机实测只读 INFO 不增加页数，但别人打印时轮询的影响未逐一验证；间隔 10 秒、只在空闲时查询。`正在打印` 状态未在真实他人打印时实测（映射有单测）。
- **测试/文档**：`PrinterStatusTests`（PJL 解析/面板映射/后台状态位/虚拟端口解析）共 12 个；测试总数 86。文档 `README` 打印机状态；截图重截（含 `设备：就绪`）。

## 关于/诊断/命名约定（2026-12-15）

- 对外产品名统一用 `AppInfo.DisplayName`（**文印助手**）；窗口标题、单实例提示、关于页都用它。`docx 批量打印工具` 只作副标题/描述，不要再把旧名 `docx 批量打印` 当产品名（`Program` 单实例提示已改）。
- `AboutForm` 展示：图标、名称、版本、运行环境（系统 / .NET / WPS）、程序目录、数据目录与「打开」链接；链接行（发布页 / 问题反馈 / 开源许可 MIT / 打开日志目录）；「复制诊断信息」「检查更新…」「关闭」。
  - 「检查更新…」只设置 `CheckUpdateRequested` 并关闭 About；由 `MainForm` 调 `OpenUpdateDialog()` 走统一更新流程，**不要**在 About 里复制一套检查/下载/安装逻辑。
  - 「复制诊断信息」/打开目录/打开链接失败时在 About 的状态行提示，不弹 MessageBox。
- `AppDiagnostics` 只读注册表和运行时，**不创建 WPS COM 实例、不枚举打印机**（避免拖慢/触发弹窗）；WPS 可用性看 `KWPS.Application` 注册，版本读 `HKCU/HKLM\Software\Kingsoft\Office\6.0\Common` 的 `Version`。诊断文本包含版本/构建/系统/运行时/WPS/程序/数据/日志目录，不包含文档内容、文件名或打印机列表。
- `AppDiagnosticsTests` 覆盖诊断文本与环境描述；测试总数随 About 改动从 72 变 74（当前共 99）。About 截图：`docs/screenshot-about.png`；关于/诊断交互已用真实窗口和剪贴板验证（复制文本、检查更新关闭 About 并显示「已是最新版本」）。
- **主界面底部**：更新状态固定在「关于」左侧，固定宽度 `Sc(220)`、`AutoEllipsis` + ToolTip 全文；顺序为 `更新状态 / 关于 / 设置 / 更多▾`；「日志目录」「清空打印队列」收进「更多」菜单。**不要**把状态改回 AutoSize 或放到「关于」右侧——那会让「关于」随文字长短左右跳；`_updateTip` 在 Dispose 释放。「更多」里的「清空打印队列」在打印中禁用。

## 设置约定（2026-12-15 重做）

- `SettingsForm` 分组：**打印与队列**（队列等待超时、WPS 卡死判定）、**日志与配置**（日志保留天数、配置/日志目录提示）、**更新**（启动后检查更新、自动下载）。文案要解释“默认值/生效时机”，别只写字段名。
- **自动下载依赖自动检查**：关闭「启动后检查更新」时「发现新版本后自动下载」置灰；但 `AutoInstallUpdate` 属性保留用户的勾选值（重新开启自动检查后恢复），不要把它强制写成 false。`MainForm.OpenSettings` 记录日志时用 `AutoCheckUpdate && AutoInstallUpdate` 表示实际生效值。
- 「恢复默认」只重置本页字段并显示状态“已恢复默认值；点「确定」保存后生效”，**不自动保存、不弹确认框**；`取消`/`Esc` 丢弃。默认值来自 `new AppSettings()`：180 秒 / 120 秒 / 30 天 / 自动检查开 / 自动下载开。
- 数字框保持滚轮一格一步；`AccessibleName` 要设置（队列等待超时、WPS 卡死判定、日志保留天数）；不要加开始前确认、清空队列确认等与既有约束冲突的东西。
- 目录提示直接展示 `AppSettings.DataDir`；左下「打开配置与日志目录」+「恢复默认」，右下「确定」「取消」——**确定在左、取消在右**（经典 Win32 顺序，`FlowDirection.LeftToRight`；不要改回 RightToLeft 的「取消」「确定」）；`AcceptButton`/`CancelButton` 保留。截图 `docs/screenshot-settings.png`。
- 已验证：初始值、关闭自动检查后自动下载变灰、恢复默认后重新启用并显示状态、取消不保存、Dialog 尺寸/文案不裁切（576x599）。设置改动本身无新增单测（当时 74 个；加打印机状态/模式记忆测试后共 99 个）。

## 更新交互约定（2026-12-15 改版）

- **用户明确：去掉 24 小时节流**。不要再加回 `LastUpdateCheckUtc`/节流逻辑；启动后后台检查一次，运行期间每 30 分钟复查，手动检查随时可用（手动检查失败才显示“检查更新失败，点此重试”；自动检查失败安静，不打扰）。
- **安装永远要用户确认**：所有更新入口统一经过 `UpdateForm`；`MainForm` 不得再出现“点一下就替换重启”的直通路径（原 `ApplyDownloadedUpdate` 已删除）。自动下载（`AutoInstallUpdate`，默认开）只负责准备安装包，绝不自动安装；安装仍由用户点「立即更新并重启」。
- 底部入口是状态 + 弹窗入口：`检查更新` / `已是最新版本 X` / `发现新版本 vX，点此查看` / `正在下载 vX… N%` / `新版本 vX 已就绪，点此查看` / `vX 下载失败，点此重试` / `vX 校验失败，点此重试`。自动下载进度要显示百分比；已就绪时点击必须打开弹窗，不能直接安装。
- **跳过语义**：`跳过此版本` 只抑制自动提醒；用户主动点「检查更新」（状态入口/右键）时忽略 `SkippedVersion`，仍可看到该版本（手动看到后清除跳过记录，避免“稍后”后自动检查又把它当跳过）。跳过/稍后/安装结果要同步清理 `_pendingZip`、`_pendingUpdate`、底部状态和临时目录；下载途中跳过时要保证下载完成不会把状态改回“已就绪”。
- `UpdateService.CheckAsync(CancellationToken)` 不做跳过过滤，`SkippedVersion` 由 `MainForm` 判断；不要改回“手动检查也永远看不到已跳过版本”。
- **更新弹窗（`UpdateForm`）**：抬头显示新版本、当前版本→新版本、更新包大小；更新说明用 `ReleaseNotesFormatter` 排版（标题/列表/引用/代码块/粗体/行内代码/链接，不引第三方 Markdown 库）；按钮 `立即更新并重启` / `稍后` / `跳过此版本` + `打开发布页`。
  - 已自动下载（传入 `preDownloadedPath` 且文件存在）：状态“已下载并校验”，点击直接准备并重启，不再下载；
  - 未下载：点击后显示下载/校验进度再准备重启；关闭窗口/取消会清理临时目录；
  - 失败：弹窗保留，显示中文原因 + 「重试」+「打开发布页」手动下载，不退出程序；
  - **打印中**：允许打开弹窗查看说明，但安装按钮禁用并提示本批结束后再更新；
  - 失败/关闭后以 `_pendingZip` 文件是否还存在为准同步底部状态；跳过/清理要删临时目录。
- 更新检查/下载的并发保护：`_updateChecking`、`_updateDownloading`、`_updateDialogOpen` 不要拆掉；自动检查在更新弹窗打开、已下载就绪、打印中不重复触发（定时器原就不在打印中检查）；自动下载期间用户不能直接再开弹窗/再下载。
- 测试：`ReleaseNotesFormatterTests` 覆盖排版；更新流程人工/UI 验证（弹窗正常/打印中/最新版本状态）。设计文档：`docs/design/update-ux.md`。

## 打印方案、规则与封面分打约定

- 这是**队列级打印方案**，不是每行规则：主界面「打印设置」组 = `打印方案` 下拉 + 摘要（当前参数）+ `参数…` + `另存为…`，下面一行固定提示；列表不加列、不加右键菜单（打印规则相关）；不做顶部一排快捷预设按钮（方案走下拉/另存为）；不做通用表达式/脚本规则引擎。
- **内置三条规则/方案**（`PrintRuleCatalog`）：`daily` 日常打印（份数，默认 1）/ `cover` 封面/内容分打（封皮 4、内容 3）/ `page-grouped` 封皮按页分打（封皮页数 3、封皮每页 4、内容 1）；三者共享队列，切换不清空、不改顺序/状态；打印中禁用方案/参数/另存为。旧 `PrintMode` 0/1/2 仍保留为兼容字段，由 `SyncLegacy` 同步。
- **规则定义驱动 UI（2026-12-15 用户确认方向）**：`src/PrintRuleCatalog.cs` 的 `PrintRuleDefinition` 含 `Id/Name/Fields(RuleField: Key,Label,Unit,Min,Max,Default)/Hint/Apply/PlanNote`；`Apply` 返回 `RuleApplyResult(Rule, Copies, Summary, Error)`。主界面摘要/提示、`RuleParamsForm` 的数字框/校验/摘要、`PrintTask` 构造、完成提示页数全部从定义取，**不要再把模式分支写回 MainForm**。以后加规则：在 `All` 里加一个定义（字段+校验+摘要+可选 PlanNote），在 `AppSettings.EnsureSchemes` 加一条内置方案迁移；真正新的分页算法还需扩展 `PrintRule`/`PrintPlanBuilder`/`PrintEngine`（引擎仍只认 PrintPlan；当前定义只产出 `PrintRule`）。
- **参数弹窗 `RuleParamsForm`（2026-12-15 紧凑化）**：按 `Fields` 动态生成数字框；标题 `参数 — {方案名}`，自定义方案追加 `（规则名）`；**不单独占一行写“规则类型”**（旧版标题+规则类型+说明三行，现标题带规则类型、说明一行）。内边距 `(12,8,12,8)`、`MinimumSize 400`、输入框宽 72、按钮 Padding 10/12,1；实测 416×212（旧版 496×264；错误态随行数变化）。`Apply` 有错时就地红字提示并禁用「确定」（如封皮份数 < 内容份数）；底部「恢复默认」只改表单，确定才保存；按钮顺序「恢复默认」左、「确定」在左、「取消」在右；`AcceptButton`/`CancelButton`。`RuleParamsForm.Values` 为规范化后的值。紧凑化后重新验证：封皮页数/每页/内容 3/4/1、P<N 错误 + 确定禁用、恢复默认、取消；截图 `docs/screenshot-params.png`、`docs/screenshot-params-error.png`。
- **方案持久化与记忆**：`AppSettings.Schemes`（内置三条 `BuiltIn=true` + 自定义 `custom-xxxxxxxx`）+ `SelectedSchemeId`；`EnsureSchemes` 首次/缺方案时由旧字段（`PrintMode`/`Copies`/`CoverCopies`/`ContentCopies`/`PageCoverPages`/`PageCoverCopies`/`PageContentCopies`）迁移内置方案；清理未知规则/非法值并 clamp；内置排前、自定义保持顺序；`SelectedSchemeId` 无效时按旧 `PrintMode` 回落，再回落第一条。切换方案立即 `SelectedSchemeId + SyncLegacy + Save`（杀进程不丢）；参数「确定」立即保存；`SaveSettings` 同步选中方案；启动日志 `打印方案：{名称}（{摘要}）。`。旧配置没有 `Schemes` 时自动迁移，不要另起一套模式字段。
- **自定义方案**：「另存为…」弹 `SchemeNameForm`（非空/≤24 字/不许重名，校验就地提示）；复制当前规则+规范化参数，`BuiltIn=false`，选中并落盘；重启后仍选中。当前**未做**删除/重命名/排序自定义方案（下一步可加）；不要把内置方案删掉或改名。
- 旧规则/新规则语义、WPS `Collate` 坑、连续提交、完成页数说明等**行为不变**；`PrintOptions.Copies` 对 cover/page 传 1（`PrintPlanBuilder` 忽略它），daily 传 `applied.Copies`；`PrintPlanBuilder`/`PrintEngine` 仍不感知“方案”概念。
- **旧模式**规则保持不变：第 1 页封皮、`P >= N >= 1`、单面；`P > N` 先加印第 1 页 `P-N` 份、再整份 `N` 份；`P == N` 等价整份；1 页文档失败；不做开始前整批预检；不支持同批混用模式/不同参数。
- **新模式**规则：前 K 页封皮，**每页各打 P 份并按页分组**（`1×P、2×P、…、K×P`），然后第 K+1～L 页内容整份打 N 份；不要求 `P >= N`，但必须 `1 <= K < L`；`K > L` / `K == L` 该行失败；单面。5 页文档 `K=3,P=4,N=1` → `1111 2222 3333 45`（14 页）。
- **WPS 实测坑 1**：`PrintOut` 第 9 个参数 `Pages` 不生效；指定页码范围用 `Range=3`（wdPrintFromTo）+ `From`/`To`，整份用 `Range=0`。
- **WPS 实测坑 2**：`PrintOut` 第 12 个参数 `Collate`（默认 true）决定多份顺序。`Range=1..K, Copies=P` 默认输出按套 `123 123...`；传 `Collate=false` 才输出按页分组 `1111 2222 3333`。新模式的封皮分段必须 `Collate=false`，内容分段 `Collate=true`；旧模式全为 true。不要丢掉第 12 个参数。
- 领域模型在 `src/PrintPlan.cs`：`PrintRule(Mode,CoverPages,CoverCopies,ContentCopies)` / `PrintPlanBuilder` / `PrintPlan` / `PrintSegment(Pages,Copies,Collate)`；引擎只认 `PrintPlan`，不知道“四皮三内/4皮1内”；不引入通用规则引擎。新模式固定两段（封皮范围 + 内容范围），部分失败提示为“封皮已送出，内容未送出”。
- 所有分段**连续提交、最后只等一次队列**；段间不等、不检查取消；部分送出标 `Failed`、写明已送出段数、**不自动重打整行**；停止在文件边界生效。
- 完成日志/tooltip 实际页数：旧 `封皮 P + 内容 N×(L-1)`；新 `封皮 P×K + 内容 N×(L-K)`；「页数」列仍是文档逻辑页数。
- 设计文档：旧模式 `docs/design/cover-content-print.md`；新模式 `docs/design/page-grouped-cover.md`（含 Phase 0 结论与真机待验项）。
- 当前状态：新模式已在本机用 WPS→PDF、离线 Xerox 队列、priPrinter UI 验证；**真机 `Collate=false` 物理顺序尚未验证**（Xerox 离线）。

## 共享打印机与队列约定（用户已确认，不要擅自“改进”）

- 每个文件通过 WPS `PrintOut` 生成一个 Windows 打印作业；`WaitDrain` 等的是**本机整台打印机队列清空**，不是追踪我们自己的 job；`完成` = `PrintOut` 返回 + 本机队列空（或超时警告），**不等于物理出纸完成**。
- 本机两台网络打印机是标准 TCP/IP 直连、非共享：本机队列只看得到本机提交的作业；其他电脑直接发给同一台打印机的作业**不可见、不可等待、不可控制**。不要宣称能独占打印机或保证整批连续输出。
- **不做**（用户明确确认）：开始前检查本机队列并提示/确认；job 级追踪/检测作业被删；批量连续提交模式；独占/暂停打印机；把整份图案合并成单 job；改“完成”/“清空打印队列”文案或加确认；顶部加一排“四皮三内/六皮三内”快捷按钮（参数组合走方案下拉 + 另存为）。
- “停止”只停后续提交，不取消已排队作业；“清空打印队列”只清本机队列，管理员权限下可能清掉本机他人的作业。这些行为与文案保持不变。
- 封面/内容分打的两段**连续提交、最后只等一次队列**（不段间等待）；外部作业仍可能插入，README 已说明严格连续需专用打印机/错峰。
- 共享打印机的限制必须保留在 README「共享打印机与打印队列」一节；不要删掉以显得“功能更强”。

## 仓库约定

- **直接提交到 `main`**，不过 PR、不开分支保护。分支用 `feat/xxx` / `fix/xxx` 可选。
- **默认只在本地 commit，不自动 push**。只有用户明确说“推送”“发版”“推到 GitHub”时，才执行 `git push`；不得自作主张推送到远端。
- **发版必须得到用户明确确认**。未确认时只做本地 commit、汇报结果；不 `git tag`、不 push、不创建 Release。
- **commit 格式**：`type: 中文摘要`，type ∈ `feat` `fix` `docs` `chore` `refactor` `test` `release`。一条 commit 一件事。
- **版本**：SemVer `vX.Y.Z`，tag 只在 main 上打；`<Version>` 与 tag 一致（CI 也会用 tag 注入）。
- **发版三件套**：tag + `docs/release-notes/vX.Y.Z.md` + CHANGELOG 条目，缺一不可。
- **资产**：从 1.4.0 起每次发布只提供 `DocxPrint-vX.Y.Z-win-x64.exe`（框架依赖单文件）与 `SHA256SUMS.txt`。**用户已明确：以后不再打包/发布自带运行时的 `selfcontained` 版本**（1.3.1 是最后一个带运行时版本；1.3.0 的 146MB 未压缩、1.3.1 的 66MB 压缩版都留在历史 Release，不再新增）。`UpdateService` 里按部署方式选资产的兼容代码可以保留，但**不要**在 release workflow 或人工发布时再加回 selfcontained 构建/上传。
- **CHANGELOG**：Keep a Changelog 结构，分类「新增 / 变更 / 修复 / 移除 / 安全」，写用户可见的变化。
- **不引入第三方 NuGet 包**（测试项目除外）；不提交密钥。
- README 面向使用者，技术细节放 `docs/DEVELOPMENT.md`。

## 改 UI 时注意

布局/按钮/文案的改动**要实际打开对应窗口截图确认**，不要只看代码——曾出现过设置对话框说明文字撑宽窗口、底部按钮被裁切而静态审计没发现的情况。三个对话框（设置、关于、发现新版本）都要看。

主界面的几条约定（改之前先看，别改回去）：

- 第一排（打印机/刷新/份数/操作按钮）和底排控件都放在 `TableLayoutPanel` 里，靠 `Anchor`（只锚左右、不锚上下）由布局自动垂直居中；不要用 `Margin.Top` 硬凑，换字体/DPI 后中线会歪。
- **主界面布局（2026-12-15 紧凑重做 → 方案化 → 去掉列表工具条）**：打印机行（打印机下拉 + 设备状态 + 刷新；右侧加粗「开始打印」+「停止」）→ 固定高度「打印设置」组（`打印方案` 下拉 + `参数…` + `另存为…` + 蓝色摘要；下一行固定提示）→ **直接是文件列表**（不再有「文件列表 / 添加文件… / 清空列表」那一行工具条）→ 日志 → 底部（进度/当前文件 + 更新状态 + 关于 + 设置 + 更多）。添加文件靠整窗拖放 / `Ctrl+O` / 双击空列表 / 右键「添加文件…」；清空列表在右键菜单（`_list` 与 `_lblEmpty` 共用同一个 `ContextMenuStrip`，空列表也能右键）；`_btnAdd`/`_btnClear` 已删除。不要再把工具条加回来或把模式/份数塞回打印机行；切换方案只换摘要/提示，顶部高度和列表位置不变。`打印方案` 下拉宽度固定 230，摘要 `AutoEllipsis` 吃剩余宽度，880 下四个控件 + 摘要完整显示已实测（去掉工具条后重新截图确认）。
- **整窗拖放**：`EnableWholeWindowDrop(this)` 递归给 Form 及所有子控件挂 `OnDragEnter/DragLeave/DragDrop`；原生 `DragAcceptFiles` + `WM_DROPFILES` 作为内嵌子窗口的兜底。行拖拽排序只在 `sender == _list` 时允许/处理；文件拖放任意控件都调用 `AddPaths`（`_map` 去重）。已用外部拖放源实测拖到日志区、参数数字框、设置按钮均成功；空列表提示改为“拖到窗口任意位置”。不要只给列表/空状态挂拖放。
- **方案切换/参数弹窗/印刷测试**：UIA 选方案 → 打开 `参数…` → 键盘改数字 → `确定`，摘要与 `settings.json` 同步；封面 P<N 时红字提示 + 确定禁用，`恢复默认` 后恢复；`另存为…` 建自定义方案、杀进程重启仍选中；priPrinter 5 页文档封皮按页分打 `3/4/1` 完成 14 页，日志 `开始打印 1 个文件 → priPrinter（封皮按页分打：封皮 3 页 × 4 份 + 内容 1 份）`、完成提示 `封皮 4×3 + 内容 1×2 = 14 页`；打印中底部 `1 / 1 · 正在打印：文件名`。截图：`docs/screenshot.png`、`screenshot-page-grouped.png`、`screenshot-params.png`、`screenshot-saveas.png`、`screenshot-scheme-custom.png`（1.4.2 标题，原型）。
- 列表表头常驻：空列表提示 `_lblEmpty` 只铺在表头下方，位置由 `PositionEmptyHint()` 按 `GetListHeaderHeight()` 实测高度计算；不要改回 `Dock = Fill`，否则表头会被盖住。
- 运行日志区与文件列表同一套观感：1px 单线边框 + 白底 + 同高标题行（高度在 `Load` 时同步原生表头），左留白与列表文字对齐；不要改回 `GroupBox`。


## 已知未做的事（接手可从这里挑）

- 打印方案：**自定义方案的删除/重命名/排序尚未做**（当前只能另存、选中、改参数；内置方案不可删除）；`RuleParamsForm`/`SchemeNameForm` 没有单测，靠 UIA + 人工验证；`PrintRuleCatalog` 目前只产出 `PrintRule`，全新分页算法仍需扩展 `PrintRule`/`PrintPlanBuilder`（主界面/表单不用改）；`RuleField` 只支持整数数字框，将来若要文本/枚举/开关字段需扩展字段类型与表单生成。
- 封面/内容分打：真实打印机单面物理顺序与并发作业插入表现尚未实测（当前 Xerox 离线；priPrinter/PDF 已验证分段与页数）；`Copies` 逐份真机行为待验
- 带运行时版：1.3.1 是最后一个，1.4.0 起不再发布（用户已明确）；仅在本机（Win10/11）验证过 `--selftest`，Win7 真机运行与真实微信目录 E2E 未验证。1.3.1 带运行时版升级到 1.4.0 会选到框架依赖版，需要 .NET 8 运行时；已在 release notes/README 提示
- 封皮按页分打（新模式）：WPS→PDF、离线 Xerox 队列、priPrinter UI 已验证；**真机 `Collate=false` 的物理输出顺序未验证**（Xerox 离线）。若真机忽略 Collate，会退化为按套输出，需要改逐页作业方案
- 更新交互（1.4.1）：**完整链路已实测**——用 1.4.0（含新更新机制代码的本地构建）升级到 v1.4.1：后台检查→`正在下载 v1.4.1… N%`（两次实测约 6s / 56s）→`已就绪`→点底部入口打开弹窗（当前 1.4.0 → 1.4.1，已下载并校验）→点「立即更新并重启」→替换 exe 并重启→`FileVersion 1.4.1.0`、新窗口显示`已是最新版本 1.4.1`；第二次复测时 Release 正式说明已写入，弹窗显示排版后的完整更新说明。另已验证自动/手动检查最新版本、弹窗正常/打印中/下载失败重试态、Markdown 排版与 72 个测试（当时；现共 99 个）。跳过/稍后的鼠标点击未单独自动化（逻辑走查）；1.4.0 及更早升级到 1.4.1/1.4.2 仍走旧更新器，无法用旧版验证新弹窗。
- **1.4.2 发布时用 v1.4.1 正式发布包再次实测新更新流程**：后台下载（约 6s）→ 校验 → `已就绪` → 点入口打开确认弹窗（当前 1.4.1 → 1.4.2，约 324 KB，已下载并校验，排版显示 1.4.2 说明）→ 立即更新并重启 → `FileVersion 1.4.2.0`、`已是最新版本 1.4.2`、`设备：就绪`。这验证了“真实上一版正式包 → 新版本”的新弹窗链路。
- 1.3.0 带运行时版自动更新会选到框架依赖版（旧版选择逻辑），1.3.0 只读文件也无法自动更新；已在 README/release notes 引导手动升级
- 只重打失败项 / 单行重打（注意：封面模式“部分送出”的行不能整行重打，会重复已送出的封面）
- 按修改时间等其他列排序（目前只支持点「文件名」列排序）
- 页数预统计、总行独立份数
- 代码签名（当前未签名，SmartScreen 会拦）
- 少数低优先级问题：`Visible=false` 可能隐藏用户自己的 WPS 窗口；未处理异常弹框后继续运行；多屏恢复未 clamp 到工作区


