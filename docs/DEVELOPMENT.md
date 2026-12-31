# 开发说明

面向需要修改代码的开发者。使用者请参阅 [README](../README.md)。

## 说明模式演示与界面现代化（未发版，2026-12-31 第三轮）

### 1. 入口与窗口结构

- 右栏下方恢复独立「说明」按钮（`MainForm._btnHelp`，顺序为 说明 / 关于 / 设置）；删除上一轮临时放在打印设置提示行的 `_lnkPreview` 链接。空列表和成套打印模式都能打开，只有打印/批次期间禁用（`RefreshCoverFileUi`/`SetRunningUi`/`StartPrintingAsync` finally 同步）。右键菜单改为「说明…(&H)」，Opening 时 `StartsWith("说明")` 联动为所有模式可用。
- `ShowPrintPreview()`（原规则预览）替换为 `OpenInstructions()`：先快照当前模式、文件列表和 `PrintPreviewInput`，再打开 `InstructionForm`；`PrintPreviewForm.cs` 删除，不再保留第二套预览窗口。`InstructionForm` 构造签名 `(int currentModeIndex, IReadOnlyList<string>? paths = null, PrintPreviewInput? previewInput = null)`，空列表/成套模式时「本次核对」不发读取任务。
- 新窗口 `src/InstructionForm.cs`：`UiFormFit.Configure(900×640, 最小 740×540)`；标题+副标题、三页 TabControl（模式演示 / 本次核对 / 常见问题）、只读页脚和关闭按钮。100%/150% 通过 `UiFormsProbe`/`HelpUiProbe` 与截图核对；最小尺寸下左右区域各自可滚动，不裁切按钮。

### 2. 模式演示（默认页签）

- 新增 `src/ModeDemo.cs` 纯计算模型 `ModeDemoBuilder.Build(ModeDemoRequest)`（不读文件/网络/注册表/设置，不启动 WPS/Excel/PDF，不打印）：`ModeDemoKind`（Daily/Cover/PageGrouped/Set）、`ModeDemoTone`、`ModeDemoRequest`、`ModeDemoBlock`、`ModeDemoGroup`、`ModeDemoResult(Rule, Explanation, Summary, Groups, Warning)`。
- 规则复用真实纯逻辑：日常用 `PrintPlanBuilder.ParsePageRanges`（Word/PDF 的页 vs Excel 的“工作表”单位）；封面默认规则用 `CoverPairPlanBuilder.Build`/`PhysicalPages`，模板用 `CoverSequenceParser.Parse`（固定示例 `皮皮皮内皮皮内皮内` = 6皮3内 3-2-1）、`DescribeSteps`；封皮按页用 `PrintPlanBuilder.Build(PrintRule.PageGrouped(...))` 的分段；成套用 `SetPrintPlanBuilder.Build`/`EnumerateOccurrences`。因此演示的示例数字与真实规则一致，不维护第二套算法。
- 演示页：顶部四个模式按钮（当前模式默认选中）；左侧「示例参数」和规则/解释；右侧粗体摘要 + 两列送印块（`DemoBlockControl` 自绘圆角色块，按 Tone 区分 Word/Pdf/Sheet/Cover/Content）。参数：日常（份数 1–4、是否填示例范围 2-3）、封面/内容（同一文档/两个文件、示例页数 2–8、封皮 P/内容 N 1–4、默认规则/6皮3内模板）、封皮按页（总页数 2–8、K 1–L−1、每页 P 1–4、内容 N 1–3）、成套（套数 1–3）。改参数即时重建结果；模式切换最大同步耗时见探针输出（应远小于 100ms）。
- 示例（5 页、P=4/N=3）：默认规则 7 块 ≈ 16 页（先补 1 张封皮，再重复 3 遍封皮→内容）；模板 6 步 ≈ 18 页；封皮按页 L=5/K=3/P=4/N=1 为 4 块 ≈ 14 页；成套 3 项×2 套 = 6 个打印作业。`Copies/ContentCopies/K` 越界或 N>P 时 Builder 负责 clamp 并给 Warning；UI 也约束数值范围。解释文字折叠在「详细说明」里，避免左栏一开始就成文字墙。
- UI 细节：`_paramStack` 复用同一批 Label 与四个参数面板，切模式只清/加重建引用；结果块 `DemoBlockControl` 用当前 `Font` + `UiTheme.Scale(this,…)` 绘制，`DpiChanged` 后 `BeginInvoke(UpdateWrapWidths + RefreshDemo)` 重新构建，避免 150% 下参数字体/块尺寸不匹配。成套与空列表的「本次核对」只显示说明占位，不冒充真实清单。

### 3. 本次核对与常见问题

- 本次核对：切换到页签时才 `Task.Run(() => PrintPreviewBuilder.Build(paths, input))`，期间显示“正在读取文件页数…”；结果放入只读 RichTextBox，可一键复制。失败只显示在占位区，不弹窗打断刚打开说明的人。空列表/成套模式分别用自定义占位文案（成套提示去「成套清单…」核对）。`PrintPreviewBuilder.Build` 首行改为“DocxPrint 本次打印核对（估算）· 时间”；原有页数/配对/模板/节流计算与测试保持不变。
- 常见问题：7 条 FAQ（方式区别、页数估算、点停止仍出纸、未自动清空、Excel 工作表范围、找不到 WPS/PDF、显示可打印却未出纸），用 RichTextBox 粗体问题 + 次要色答案呈现，可滚动不截断。

### 4. 轻量视觉系统与反馈

- 新增 `src/UiTheme.cs`：Canvas `#F4F6F9`、Surface 白、Border/Divider、TextPrimary/TextSecondary、Accent `#2563EB`（hover/pressed 更深）、Succes/Warning/Danger 语义色及浅底；`StyleButton(Primary/Secondary/Danger)` 统一 Flat 按钮的 hover/pressed/disabled；`StyleLink` 统一 hover 下划线；`RoundRect`；`PolishDialogButtons` 让已构建的对话框 AcceptButton 为主按钮（SettingsForm/ExternalToolsForm/UpdateForm 已接入；说明窗口和主窗自建按钮直接调用 StyleButton）。
- 主窗口：画布浅灰、面板白色、打印设置白卡片；右栏 开始打印/成套清单 用 Primary（启用时 Accent 实心），停止 Danger 轮廓，次按钮白底细边；`_btnRefresh`/`_btnSwapCover` 等同样式。日志/列表边线仍保留但换色。`NewButton` 本身仍返回默认按钮，由调用方决定是否 Style（别重复套样式）。
- 空列表从两行灰字 Label 改为可选 Panel `_lblEmpty`：Accent 浅色“Word · Excel · PDF”胶囊、标题“把文件或文件夹拖到这里”、说明、主按钮「选择文件…」+ 次按钮「按文件夹成套…」；双击空白、右键菜单、拖放高亮、`PositionEmptyHint`（只盖表头下方）保持。`_emptyStateSurfaces` 负责拖入高亮时一起变色，`_emptyMenuTargets` 负责 ContextMenuStrip 赋值。
- 反馈：`ShowToast(message, success)` 在窗口底部居中显示 2.8 秒圆角提示（成功绿/信息深灰），不抢焦点、不替代错误详情/日志；接入 AddPaths（已添加/未找到支持文件）、ClearList、AutoClearAfterFullSuccess、AutoClearAfterSetPrintSuccess。`Dispose` 停止计时器。
- 设置/外部工具/更新页与说明窗口使用同一按钮层级；未改任何打印、拖放、快捷键语义。主窗最小 880×520、150% 最小 1320×780 继续由探针断言。

### 5. 测试与探针（2026-12-31 第三轮）

- 新增 `ModeDemoTests`（18 个测试方法/40 个用例）覆盖四模式、日常全部/部分页、封面 P/N、同一/两个文件、模板、封皮按页边界与越界 Warning、成套套数、文本洁净性；`tests\DocxPrint.Tests` 总数为 **488**（上一轮 448 + 40），含原有 `PrintPreviewTests` 全部通过（只改首行文案，无断言依赖）。
- `out/HelpUiProbe`：实例化 `InstructionForm`，实际切换四模式、拨模板、展开详细说明、切到三个页签、模拟 150% 与最小尺寸；检查封面 16 页/模板 18 页、空列表和成套占位、只读核对文本、150% 最小页签不越界；**全部断言通过**，模式切换同步耗时最大约 **86ms**（首次切页构建控件，之后更低）。`out/UiTweakProbe` 扩展检查：右栏 `_btnHelp`、真实点击打开-定时关闭说明窗口、Toast 边界、空状态面板、设置/更新交互；全部 PASS。`out/UiFormsProbe` 增加 Help 并用新样式截图（Help 100% 900×640、150% 1358×979）。`BatchSmoke` 退出码 0（17 组等既有场景通过）。
- 最终验证：在仓库默认路径运行 `tools\check.ps1` 通过（Release 0 警告、**488 项测试全部通过**、格式通过）。本轮未修改 `PrintEngine`/`Spooler`/队列逻辑，**未重跑真实三格式打印回归**（上一轮 3/3 的真实打印证据仍是当前打印链路的最后一次真机验证）；本地包由本轮提交构建，校验值见 `out/single`、`out/selfcontained` 的 `SHA256SUMS.txt`/`build-info.json`；未 push、未发版。`UiFormsProbe`/`HelpUiProbe`/`UiTweakProbe` 的运行说明见 `docs/TECH-DEBT.md` TD-08。
- 文档与截图：README 的说明章节改为三页签，新增 `docs/screenshot-help-demo.png`/`screenshot-help-check.png`；重生成 `docs/screenshot.png`（空状态+新主题）、三张设置页、外部工具截图；已删除不再引用的 `docs/screenshot-print-preview.png`。

## 内部一致性修复与界面微调（未发版，2026-12-31 第二轮）

### 1. 队列等待取消语义

- 新增 `QueueDrain`（`src/QueueDrain.cs`）：返回 `Drained` / `TimedOut` / `Cancelled` 三态，代替原来“取消也返回 true”的布尔值。`PrintEngine.WaitDrain` 仅作为薄包装；双文件/模板路径、部分失败路径在判断是否追加“队列未清空”时只认 `TimedOut`。
- 日常 Word、PDF、Excel 的全部份数已送出后，在最终等队列时点停止：以前 `WaitDrain` 立即返回 true，任务被记为无告警 `Done`，主窗口随后自动清空列表；现在取消返回 `Cancelled`，任务为 `Done` 带警告“已送出，但已按「停止」取消等待，未确认本机队列清空（请核对打印队列）”，不满足自动清空条件（`_runHadWarnings` 置位）。部分份数已送出的取消仍按失败并写已送份数。
- `tests/DocxPrint.Tests/QueueDrainTests.cs` 覆盖：取消不查队列、看到作业后清空可早于宽限、空队列宽限为 0、无剩余时间超时、等待中被取消返回 `Cancelled`、最终警告文案区分取消/超时。

### 2. PJL 无 IPP 时的耗材误阻断

- `PrinterNetStatus.ComputeReadiness` 在没有 IPP 时不再把 PJL 面板的“缺粉”列为阻断项；`BuildAlerts` 在没有 IPP 且 PJL 标签为“缺粉”时补一条非阻断提醒“耗材不足（仍可试打）”，已有 SNMP 耗材提醒时不重复；`ShortText`/耗材显示等级不变。
- 边界：PJL 仍阻断离线、卡纸、门盖、纸路异常、错误和缺纸（PJL 分不清单盒空还是主纸盒全空，保守保持阻断）；`ONLINE` 未确认时仍是“未知”；有 IPP 时规则不变；SNMP 卡纸/后台错误仍优先阻断。新增用例见 `PrinterNetStatusTests`（PJL 耗材可打印带提醒、未确认在线仍未知、面板故障仍阻断、离线/缺纸仍阻断、IPP 与 SNMP 组合）与 `PrinterStatusTests`。

### 3. 更新与状态并发边界

- `MainForm.CheckForUpdatesAsync` / `DownloadUpdateAsync` 去掉 `ConfigureAwait(false)`：所有 `_cfg`/`_pendingUpdate`/`_pendingZip` 修改和 `PersistConfig` 都回 UI 线程；更新检查/下载的等待仍在后台 I/O 完成，不会阻塞界面。
- `AppSettings.Save` 改用“进程/调用唯一的同目录临时文件 + `File.Move(overwrite:true)` 原子替换 + 对短暂 IOException/UnauthorizedAccess 重试 3 次（40/80/120ms）”。不用 `File.Replace`（并发测试发现会残留 `~RF*.TMP`），不再共用固定 `.tmp`。失败写入 `AppSettings.LastSaveError`，`MainForm.PersistConfig` 首次/变化时在日志记 `[警告] 设置保存失败…`，同一错误不刷屏。`AppSettingsTests.WriteTextAtomic_ConcurrentWriters_LeaveCompleteJsonAndNoTempFiles` 用 32 个并发写入校验最终 JSON 完整且无临时残留（连续 8 次压力运行通过）。
- `_statusTimer` 与 `RefreshSelectedStatusAsync` 的早退条件改为 `_running || _batchRunning`：成套批次项间、等待决定时都不探测；各批次终态清 `_batchRunning` 后刷新一次（含双文件多对批量之前在 finally 漏刷新的一处）。`UpdateForm` 新增可选 `printingNow` 回调与 400ms 计时器：打印中打开的弹窗在批次结束后自动启用安装按钮并恢复提示，无需关掉重开；不改变安装前复核和用户确认。

### 4. 界面微调（保持最小 880×520 与 150% 可用）

- 主窗口右栏：`清空列表` 与 `清空打印队列` 固定为 `Sc(36)` 高、等高相邻（清空队列位于清空列表正下方）；移除「规则预览…」「日志目录」「打印机详情」三个右栏按钮。右栏最终为：开始打印/停止 → 添加文件/清空列表/清空打印队列 → 弹性空白 → 关于/设置。
- `规则预览…` 改为提示行右侧的 `LinkLabel`「说明」（`_lnkPreview`，第 4 列，始终靠右）：非成套模式显示，列表非空且未打印时可用；成套模式隐藏。右键菜单项改为「说明（规则与页数）(&H)…」，`ContextMenuStrip.Opening` 改为按 `"说明"` 前缀联动；空列表/失败提示标题同步为「说明」。
- 设置：`SettingsForm` 构造新增可选回调 `openLogDirectory`、`openPrinterDetails`、`printerDetailsAvailable`（老的无参探测/测试兼容）。「打印与队列」第一个 Tab 的「工具」行并排「外部工具…」「打印机详情…」；「日志 · 更新 · 配置」Tab 增加「日志目录 → 打开日志目录…」；左下角链接改为「打开配置目录」。`MainForm.OpenSettings` 传入回调与当前快照可用性；`ShowDeviceDetails(Form? owner)` 以设置窗为 owner 打开详情，不再从主窗右栏直接开。
- 顺带复核子窗口时发现「外部工具」窗口的 Word 提示因上一轮自动探测文案变长，在 100% 缩放下被裁掉底部；已把 Word/表格的提示压缩为 2–3 行并重新截图核对 100%/150%，不再截断。
- 验证：`out/UiTweakProbe`（临时工程）在隔离构建的当前代码上全部 PASS：右栏按钮等高相邻、说明不在右栏且列表有文件时启用、主窗 100% 最小 880×520 与 150% 最小 1320×780 无重叠/溢出；设置 3 个 Tab 在 100%/150% 均可显示按钮并触发回调；更新弹窗打印结束自动启用与提示刷新。截图在 `out/ui-tweak/`；本轮同步更新 README/AGENTS/截图（设置页使用新截图）。

### 5. 发布脚本收紧与测试

- `mirror-gitee.ps1`：`Invoke-Gitee` 失败只报 curl 退出码，不再拼接含 token 的 URL；统一 `Protect-Secret` 与 trap 脱敏，输出经过脱敏；`release.ps1` 通过环境变量 `GITEE_TOKEN` 传给镜像脚本并在 finally 恢复，不再把 token 放子进程 argv（直接调用 `-Token` 仍兼容）。本机 curl 参数中仍可能短暂出现 token，属已知残留。
- `release.ps1`：完整模式预检 `curl -I` 加 `-f`；`digest` 严格匹配 `sha256:<64 hex>`，完整模式为空/无效即失败；light 模式（含显式 `-Version`）只能递增第四位版本；完整模式升级验证结果写回前校验 `result.sha256` 与资产 digest 一致，文案改为“与 GitHub Release 资产 digest 一致”。`verify-upgrade.ps1`：上一版下载写 `.part`、加 `-f`、失败清理，`ExpectedSha256` 为空时明确提示跳过且不作一致性声明；上一版 exe 仍只校验存在/大小，未核哈希。
- 最终验证结果：旧实例关闭后，在仓库默认路径执行 `tools\check.ps1` 通过（Release 0 警告、448 项测试全部通过、格式通过）；真实三格式 `--selftest`（1 个 docx + 1 个 xlsx + 1 个 PDF → priPrinter 1 份）成功 3/3、用时 35.9s；`out/UiTweakProbe` 全部 PASS；`UiFormsProbe` 生成 100%/150% 子窗体截图并核对、`BatchSmoke` 退出码 0（17 组/51 项/102 次等既有场景通过）；`WorkbenchFlowSmoke` 本轮未重跑。脚本 AST 解析与只读脱敏/版本守卫自测通过。本地普通单文件 753,852 字节、自包含单文件 146,782,699 字节，校验值和构建信息见 `out/single`、`out/selfcontained` 的 `SHA256SUMS.txt`/`build-info.json`；未 push、未发版。

## 技术债、卡顿与跨环境适配治理（未发版，2026-12-31 补充）

### 1. 卡顿定位与已落地优化

- **工作台反复打盘**：`SetBatchPlanner.ValidateGroup` 原来每次调用都对每个勾选项做 `File.Exists`；一次勾选会经 `RefreshGroupList`（全组）+ `UpdateAttention`（当前组）+ `RefreshSummary`（全组）触发约 3 倍检查（17 组×51 项时约 150 次/点击）。新增可选 `fileExists` 探针参数（`ValidateGroup`/`ValidateDraft`/`BuildPlan`），`SetBatchForm.CachedFileExists` 在 `RebuildDraft`/`ImportPaths`/`ReapplyFolderGroupsCore` 时清缓存；界面刷新用缓存，最终确认仍调用默认 `BuildPlan`（实时 `File.Exists`），运行期文件被删会正常报错。
- **界面重绘**：`BufferedDataGridView`（双缓冲）用于工作台和方案规则表；工作台文件表改为固定行高（`RowTemplate.Height`/现有行在 `OnHandleCreated`、`OnDpiChanged` 同步按字体高度计算，不再 `AutoSizeRowsMode.AllCells` 逐行量高）；`OnItemCellValueChanged` 中若 `NormalizeItemOrder` 后行序未变，`RefreshItemRowOrder` 原地更新顺序/样式，顺序变化才 `PopulateItems`；`RefreshItemRowOrder` 会比对全部行 `Tag`，不同则回退全量重填。套组列表悬停仅在路径变化时 `SetToolTip`；`_btnStart` 改为固定尺寸，避免每次更新“开始打印（N 次送印）”触发底部/整窗 AutoSize 重排。
- **UI 线程 I/O**：新增 `LogFileWriter`（`BlockingCollection` 容量 2048、单一后台线程、每批最多 256 行、5ms 聚批、按日期文件追加、失败/队列满静默丢弃、进程退出尽力 flush），`MainForm.Log` 仍同步更新 RichTextBox，磁盘写入不再占 UI 线程。`MainForm.LoadPrinters` 改为 `LoadPrintersAsync`：`Spooler.ListPrinters` 在 `Task.Run`，结果回 UI 后再启动详情刷新；刷新期间重复点击直接忽略。`ShowPrintPreview` 改为 `async void`：`PrintPreviewBuilder.Build` 在后台读取 PDF/DOCX/XLSX，期间保持窗口可响应并禁用重复打开；若加载期间开始打印则放弃显示预览。启动/拖入目录的同步扫描仍在 UI 线程（见未尽项）。
- **目录展开防环**：工作台 `AddFolderGroupsInternal` 增加 `depth`（最多 8 层）、同一根路径集合去重、跳过 `FileAttributes.ReparsePoint` 子目录（不跟随符号链接/目录联接），避免拖入父目录时环路/过深递归；根目录本身仍允许是联接/挂载点。
- **实测（`out/CompatProbe`，本机 96 DPI、17 组真实目录、离屏窗体）**：首次创建带数据工作台含 JIT/控件构建约 1.38s（其中空窗体首次构造约 803ms，热身后同目录构造约 292ms）；后续切组/勾选循环从优化前约 230ms/轮降到约 140–160ms/轮；单次 `RefreshGroupList` 约 1ms、`RefreshSummary` <1ms、`PopulateItems` 约 15–20ms（3 行表），剩余耗时主要在 DataGridView 的布局/重绘和消息泵，非磁盘校验。该数字是本地离屏探针，不等于不同机器/网络盘上的绝对值。
- **未尽的性能项**：工作台/主窗拖入文件夹时的目录枚举与 `SetBatchPlanner.Scan` 仍同步在 UI 线程，首次打开 17 组合计约 0.4–0.5s，网络盘/超多文件可能更久；下一步应把扫描改为可取消的 `Task.Run` 后再回 UI 填充。DataGridView 全量重建仍是勾选顺序变化/切组时的大头；WinForms 富文本日志逐行 `AppendText` 在大量日志时仍会占 UI。主列表/工作台的打印预览已后台化，但 PDF 页数读取本身仍全文读入（大 PDF/云占位文件可能慢）。

### 2. WPS/Excel 自动化所有权与看门狗（子代理 com-pdf-debt 修改 + 主代理集成）

- `PrintEngine` 的 `CreateApp` 现在只创建实例，不再先隐藏/关告警。`EnsureWordApp` 先按新 PID + `Documents.Count` 判定 `ownsInstance`，只对自有实例 `ConfigureOwnedWordApp`；复用时先 `TryGetActivePrinter`（失败则明确中止，避免污染无法恢复的打印机状态）并捕获原打印机，结束时恢复。最终 `finally` 仅 `ownsInstance` 时 `Quit`，不再用 `preExistingDocs == 0`（修复复用用户 0 文档实例被误退）。重启由 `AdoptRestartedWordApp` 统一处理：仅新 PID 视为自有，重设 watchdog canKill，不复用重启后的外部实例。看门狗只在 `ownsInstance` 时强杀；启动 `CreateApp/ActivePrinter/Quit` 等 COM 调用仍未纳入看门狗（现有结构限制，已注释）。
- Excel 分支同样先判 `pids`/`Workbooks.Count` 再决定 owned，仅对自有实例设置可见性/DisplayAlerts/ScreenUpdating/AutomationSecurity；复用实例不改这些属性，捕获并恢复原 `ActivePrinter`；`wd.Arm(pids, owns && pids.Count > 0)`。
- **PDF 分批**：`PdfXChangeCli.TryBuildArgumentBatches` 用 30000 字符安全上限计算批次（前缀+每份 `"path"`），单份超长返回明确中文错误；`RunNonWordTask` 在无间隔时逐批调用（任一批失败停后续批）、统计实际份数/批数；有间隔时仍每份单独调用。新增 `PdfCopyBatchTests` 4 个用例、`UiPerformanceTests` 1 个缓存探针用例、`ExternalToolsDetectionTests` 9 个默认关联映射用例（理论 6 + 负例 3）。
- **实际打印回归**：`DocxPrint.exe --selftest out\print-regression priPrinter 1 ""`（一个 Word + 一个 xlsx + 一个 PDF 样本）成功 3/3，用时 41.5s；新启动的 WPS 进程在收尾后退出，用户已有的 13:45 WPS 进程未受影响（测试只清理了自己启动的 priPrinter）。复用已有 WPS 实例时的 `ActivePrinter` 恢复/异常分支未做真实交互回归。

### 3. Windows 默认设置驱动的外部工具探测

- **Word**：`ExternalTools.ResolveWordProgId(空)` 先读 `.docx` 的 `UserChoice`（HKCU 的 64/32 视图），再读 `HKCR/.docx` 与 `HKCU\Software\Classes\.docx` 默认 ProgID，沿 `shell\open\command` 取 exe，`MapDefaultHandler` 映射到 `KWPS.Application` 或 `Word.Application`，只有映射出的 COM 已注册才采用；判断不出时仍按 WPS→Word 回退。这样默认打开程序是 Word 的机器会自动用 Word，不再强制先试 WPS。
- **表格**：为保持已验证路径，仍优先 WPS `KET.Application`（本机已注册时）；只有 WPS 表格未注册时，才按 `.xlsx` 默认关联匹配 `Excel.Application`（后端仍未回归），仍保留进程名推导。
- **PDF**：`PdfXChangeCli.FindEditorPath` 在手动路径之后依次扫描：`.pdf` `UserChoice` → `.pdf` 类关联 → App Paths（HKLM/HKCU×64/32 视图）→ 卸载信息（`DisplayName`/`Publisher`/子键含 PDF-XChange/Tracker/PDFXEdit，读 `DisplayIcon`/`InstallLocation`/`UninstallString`）→ 环境变量下的常见安装目录（含 `bin` 子目录、D 盘常见位置）。只返回 `IsPdfXChangeEditor` 校验通过的 exe；不会把 Edge/Acrobat 等默认 PDF 程序误当 PDF-XChange，但会先读 Windows 默认 PDF 关联并在其就是 PDFXEdit 时直接采用。
- **注册表视图**：`ExternalTools` 的 ProgID 进程推导、默认关联读取、`WpsSpreadsheetPrint.FindDeviceAlias` 的设备别名查找均扫描 64/32 视图。
- **实测（CompatProbe）**：本机 `.docx` UserChoice=`WPS.Docx.6`、`.xlsx`=`ET.Xlsx.6`、`.pdf`=`Applications\PDFXEdit.exe`；全部留空自动探测得到 `KWPS.Application/wps`、`KET.Application/et`、`D:\Program Files\PDFEditor\PDFXEdit.exe`。外部工具设置页文案与提示同步更新（150% 截图核对无裁切）。
- **验证边界**：映射纯函数已单测，真实“默认 Word / 32 位 PDF-XChange / 非系统盘/自定义目录安装”环境未在别的机器上实测；不同 WPS 版本的 ProgID（如带版本后缀）未纳入已知映射，映射不到时仍会走 WPS→Word 兜底。

### 4. 跨环境适配、MainForm 与仍未还清的债

- 新增 `docs/COMPATIBILITY.md`（用户/运维视角的环境矩阵与人工检查清单）；README 运行环境改为明确 Win10/Win11 x64、.NET 8 已结束支持、微软 Excel 后端未支持/未实测，并链接兼容性文档。`src/app.manifest` 增加 `longPathAware`（程序自身声明支持长路径；WPS/PDF 等外部工具是否支持仍取决于它们与 Windows 策略）。
- 本地打包 `tools/build-single.ps1` 增加 `-SelfContained`：实测可生成单文件自包含包（`out/selfcontained/DocxPrint.exe` 146,782,699 bytes；由于内嵌完整 WindowsDesktop 运行时体积显著增大），`build-info.json` 正确记录 `selfContained=true`/`needsDesktopRuntime=无需（运行时已内嵌）`；使用 `-OutputDir` 定向输出时不会覆盖默认 `out/DocxPrint-current-single-win-x64.exe` 的说明文案已修正。正式 Release 流水线仍产出框架依赖包。
- **MainForm 是否拆**：约 4100 行，UI 构建、打印编排、状态探测、更新、日志、设置全在一个类；维护上值得拆，但**本轮不进行大拆**（当前卡顿根因不是类大小，主窗也没有行为级自动化覆盖）。建议后续按“更新流程 → 打印机枚举/状态 → 成套批次编排 → UI 构建辅助”的边界分阶段抽取，每阶段保留 `MainForm` 作为外观/协调者并用 `WorkbenchFlowSmoke` + 单元测试兜底；不要先按行数硬切 partial class。
- **仍受外部条件限制或未完成**：.NET 8/固定 SDK 9.0.321 已 EOL，升 .NET 10 LTS 需要安装对应 SDK、改 `global.json`/CI/锁文件并实测（本机只有 9.0.321）；exe 无 Authenticode 签名、更新清单无离线签名（需证书/密钥管理）；WPS 看门狗未覆盖启动/收尾 COM；中间 RCW 未逐层释放；Win11 真机高缩放/真实 Explorer 拖放/多屏混合 DPI、ARM64、UNC/OneDrive 占位文件、高对比度/深色主题未实机验证；自动更新和设置导入的企业权限场景未实测。
- **回归证据**：`tools\check.ps1`：Release 0 警告、**425 项测试全部通过**、格式检查通过；`BatchSmoke`、`WorkbenchFlowSmoke` 均退出码 0（工作台 17 组/51 项/102 次；OLE 拖放回调返回 0–1ms、消息泵后打开 3 组 9 项）；`UiFormsProbe` 所有子窗体 150% 缩放与 150% 截图核对通过；Self-contained 打包与真实 3 格式打印见上。

## Win11 / 高 DPI、拖放与子窗口 UI 审计（未发版，2026-12-31 补充）

> 本机验证环境是 **Windows 10 企业版 LTSC 19044（100% 缩放，2560×1440）**，不是 Win11；Win11 真机及真实 Explorer 鼠标拖放未人工复现，以下结论来自代码路径、WinForms 探针和 100%→150% 模拟。

- **子窗口首次打开过小（根因）**：除 `MainForm` 外，11 个子 Form 原来只设 `AutoScaleMode=Font` 且未设 `AutoScaleDimensions`。`Program` 在 PerMonitorV2 下把默认字体设为 `SystemFonts.MessageBoxFont`（高缩放时字号变大）；WinForms 对没有设计器基线、运行时构造的窗体把“创建时的字体/DPI”当成基准，首显在 150% 时窗体客户区仍是 1040×640 等**物理像素**，不会乘 1.5，只有之后收到 `WM_DPICHANGED` 才会缩放。原 `BatchSmoke` 正是“100% 先显示、再模拟切 150%”，所以漏掉了首次即高缩放的路径。独立探针 `out/UiScaleProbe` 复现：默认字体 13.5pt、未设基线的 Form `ClientSize` 仍为 1040×640，`AutoScaleDimensions` 被记为 11×24；显式 96×96 基线 + `AutoScaleMode.Dpi` 才按 DPI 比例缩放。
- **修法**：新增 `src/UiFormFit.cs`，`UiFormFit.Configure(form, clientSize, minimumSize?)` 在构造控件前统一设置 `AutoScaleDimensions=96×96` + `AutoScaleMode=Dpi` 并记录默认客户区/最小尺寸；`Load` 与 `DpiChanged`（延后到本次 `WM_DPICHANGED` 消息处理完之后的 `BeginInvoke`，避免在自动缩放中途改写最小尺寸）按 `DeviceDpi` 重算最小尺寸；`Shown` 将窗口夹回所属/主屏工作区，工作区小于最小尺寸时把最小尺寸降到工作区大小。`SetBatchForm`、`SetBatchProgressForm`、`SetSchemeForm`、`AboutForm`、`SettingsForm`、`UpdateForm`、`ExternalToolsForm`、`CoverSequenceManagerForm`、`DeviceDetailsForm`、`PrintPreviewForm`、`PrintChainDiagnosticsForm` 全部接入。`MainForm` 保留原有自管逻辑。正文不再写死 9pt（`DeviceDetailsForm`/`PrintChainDiagnosticsForm`/`PrintPreviewForm` 继承默认字体；主窗日志用 `Consolas` + `DefaultFont.SizeInPoints`）。
- **验证**：`out/UiFormsProbe`（100% 显示后 `SendMessage(WM_DPICHANGED)` 到 144）；8 个独立子窗体客户区都从 96-DPI 基准放大到约 1.5 倍（About 580×400→878×619；CoverSequence 640×470→968×725；ExternalTools 640×500→968×769；Settings 560×700→848×1069；Update 540×450→818×695；SetScheme 1040×580→1568×889；PrintPreview 760×600→1148×919；DeviceDetails 700×560→1058×859）；截图存于临时目录 `%TEMP%\docxprint-ui-forms-probe`（未入库）。`BatchSmoke`：工作台 150% 客户区 1568×979、最小窗 1350×840、网格 831×468，看板 150% 客户区 1238×859；100% 与 150% 最小窗截图（`out/batch-smoke/workbench-150-min.png`、`board-150-running.png`）核对无控件裁切/重叠。**首次创建即高 DPI 的路径无法在本机 96-DPI 显示器上实测**，依据是上述框架机制与同一 `UiFormFit` 策略，需在 Win11 125%/150% 上目视确认。
- **鼠标被“勾住”（根因）**：`MainForm.OnDragDrop`（OLE）和 `WndProc(WM_DROPFILES)` 原来同步 `AddPaths`；成套模式遇到文件夹时 `OpenSetBatchWorkbench` 在拖放回调里 `new SetBatchForm` + `ShowDialog`（构造函数还同步扫描目录）。Explorer 的 OLE 拖放循环要等回调返回，鼠标捕获/拖拽状态可能一直保留到工作台关闭；Win11 的拖放实现下更容易表现为鼠标被占用/点击不进弹窗。`SetBatchForm` 自己的 `WM_DROPFILES` 之前已经 `BeginInvoke`，主窗漏了同一处理。
- **修法**：主窗新增 `QueueDropPaths`，OLE `OnDragDrop` 与 `WM_DROPFILES` 只读取路径，`BeginInvoke` 到拖放回调返回后再 `AddPaths`；打印中/批次中在延迟执行时统一提示并拒绝。`SetBatchForm.WndProc` 的延迟回调增加 `IsDisposed` 保护。方案菜单（`SetBatchForm.ShowSchemeMenu`）和主窗右键/顺序模板菜单的菜单项统一 `PostMenuAction`/`PostToUi` 延后到菜单关闭后执行，方案菜单改为复用 `_schemeMenu` 并在窗体 Dispose 释放。`out/WorkbenchFlowSmoke` 场景 4 用真实 `OnDragDrop` 签名投递 3 个文件夹：`OLE-DROP returnedMs=0 openImmediately=0`，消息泵处理后才打开工作台并显示 `source=Custom groups=3 items=9`，证明回调不再同步阻塞。
- **同轮修复的 UI 状态问题**：进度看板 `MinimizeBox=false`（原来 `ShowInTaskbar=false + MinimizeBox=true`，最小化后很难找回）；看板等待决定/全部完成时设置 `ActiveControl`，主窗在停顿等待决定时恢复并 `Activate/BringToFront`；成套每项开始不再执行 `_btnStop.Focus()` 抢走看板焦点。`SetBatchForm` 删除一项后选中相邻项（不再跳回首行）；「编辑当前方案规则…」在打开编辑器前先确认是否放弃清单修改（不再编辑完后再问导致白改）；看板行对象 `ToString()` 提供可读摘要。主窗 17 处原本无 Owner 的 `MessageBox.Show` 全部补 `this`；主窗 `UpdateForm` 的打印中状态改用 `_running || _batchRunning`，批次运行/等待决定期间禁用安装、自动更新检查和 F5 刷新；主窗 `OnFormClosing` 增加 `_closeInProgress` 防重入。`PrintChainDiagnosticsForm` 在等待检测返回后检查 `IsDisposed/IsCancellationRequested`，避免关闭后写控件。封面/输出顺序模板底部提示改为独立整行并按宽度换行；打印机详情底部按钮与提示分成两行，最小宽度不再裁掉按钮。`AboutForm` 的 `ToolTip` 纳入 `Dispose`。
- **回归**：`tools\check.ps1` 通过：Release **0 警告**、**411 项测试全部通过**（其中新增 `UiFormFitTests` 5 个 DPI 换算用例：96/120/144/192 与非法 DPI 回退 96）、格式检查通过；`BatchSmoke` 与 `WorkbenchFlowSmoke` 最终重跑退出码均为 0（成套流程实际经 priPrinter 打印 1 份 PDF 成功，OLE-DROP 延迟场景通过）；随后清理了测试用 priPrinter 进程。
- **未在本轮修复的审计发现（非 UI 或需单独立项）**：
  - `PrintEngine` 的 WPS/Excel COM 看门狗在启动 `CreateApp/Documents.Count/TrySetPrinter` 与收尾 `Quit/Close` 阶段未覆盖；复用用户已有 WPS 实例时可能改 `Visible/DisplayAlerts/ActivePrinter` 并据文档数为 0 退出用户实例；按“同名进程 + 新增 PID”批量强杀可能误杀用户在自动化期间新开的实例（`PrintEngine.cs`、`ExternalTools.cs`）。
  - 自动更新只校验同源 `SHA256SUMS.txt`，exe/清单未做 Authenticode/离线签名，发布源被攻破时无法建立信任根。
  - `.NET 8` 运行时与固定 SDK `9.0.321` 均已结束官方支持（截至 2026-12-31）；`RollForward=LatestMajor` 让实际运行时不一定是 8.x，README/`build-info.json` 的“仅需 .NET 8 Desktop Runtime”表述偏窄。升级到 .NET 10 LTS 是独立迁移，不混入本轮 UI 修复。
  - `PrintEngine` 大量 `dynamic` COM + 只释放根 RCW，属性链中间 RCW 未释放，可能遗留 WPS/Excel 进程；PDF 命令行按份数重复完整路径，份数很大时可能超过 Windows 命令行 32767 字符上限；WPS 表格依赖 `NeXX:` 别名注册表格式。
  - `SetBatchForm` 只对顶层句柄调用 `DragAcceptFiles`，真实 Explorer 把文件夹拖到 `DataGridView`/`NumericUpDown` 等独立 HWND 子控件上是否都能收到 `WM_DROPFILES` 未人工验证；工作台目录扫描仍在 UI 线程同步执行，网络盘/超大目录可能表现为无响应。

## 本地单文件打包自动化（未发版，2026-12-31 补充）

- 新增 `tools/build-single.ps1`（参数 `-SkipCheck`、`-Version`、`-OutputDir`）：默认先调用 `tools/check.ps1`（统一还原/Release 构建 -warnaserror/Release 测试/格式），通过后按 release workflow 相同参数 `dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false -p:PublishSingleFile=true [-p:Version=…] -o <staging>` 发布；写到 `out/.single-staging-<guid>`，成功后复制到输出目录（默认 `out/single`）——`DocxPrint.exe`、版本化副本 `DocxPrint-v<Version>-<shortsha>[-dirty]-win-x64.exe`、`SHA256SUMS.txt`、`build-info.json`，并更新 `out/DocxPrint-current-single-win-x64.exe`。输出目录中旧的本脚本产物会先清理；自定义 `-OutputDir` 时不会改默认区的 latest 副本。SDK 探测顺序与 `check.ps1` 一致；脚本检查 staging 是否只有单个 exe 并把结果写入 `singleFileOnly`。
- 用法已写入 `CONTRIBUTING.md`（工具链/脚本清单/目录约定）、`AGENTS.md`（入口命令）和 `README.md`（开发者本地打包提示）。定位：**本地开发/测试包**，不改 csproj 版本/CHANGELOG、不推送、不发布；默认是框架依赖单文件（只需一个 exe，目标机仍需 .NET 8 Desktop Runtime；正式资产由 release CI 产出）。若运行中的旧 exe 锁住默认构建输出，检查会失败并提示关闭程序或 `-SkipCheck`。
- 验证：实际运行 `pwsh -NoProfile -File tools\build-single.ps1` 通过统一检查（0 警告、406 项测试通过、格式通过）并完成单文件发布：提交 `3c9f900` 后用 `-SkipCheck` 重新生成干净产物：`out/single/DocxPrint.exe` 731,324 bytes、文件版本 1.5.4.0、`dirty=false`、SHA256 `3F9A33CE6AAA5DA15190007E166B2648A4DC0A8C9AC8BBAACCFC239748823BFA`，版本化副本 `DocxPrint-v1.5.4-3c9f900-win-x64.exe`；发布 staging 仅含 1 个 exe（`singleFileOnly=true`），`SHA256SUMS.txt`/`build-info.json` 与 `out/DocxPrint-current-single-win-x64.exe` 一致（首次 dirty 构建为 731,324 bytes / `9DD90A3F9D96494FA9B1ACA3055F51939F74582EDF2B18DBBEC9B916810A9322`，说明哈希随提交信息变化属正常）；`-SkipCheck` 路径单独跑通（首次试跑发现 PowerShell 变量名大小写不敏感导致 `$Version` 被 SDK 查询结果覆盖，已改用 `$buildVersion`/`$sdkOutput` 修复并复测）。单文件宿主 `--selftest`（无参数说明用法）返回 2，可正常启动；未做代码签名。

## 华锦签证默认规则与方案入口恢复（未发版，2026-12-31 补充）

- **默认规则改名/PDF 全部**：`SetBatchPlanner.DefaultSchemeName = "华锦签证"`，`CreateAutoScheme()` 名称改为该值；Word 仍排除 `*j114*`、Excel 仍默认范围 `1`；PDF 项位 `MultiMatch` 由 `Confirm` 改为 `All`（文件夹内全部 PDF 自动勾选、全部页，按文件名自然序），`CreateStarterScheme()` 的 PDF 也改为 `All`。内置默认不写入本机方案库；`SetBatchForm` 方案按钮/菜单/提示显示默认名，导出默认规则文件名用“华锦签证”。`SaveSchemeEntry` 保留内置名：另存默认建议“华锦签证 副本”，自定义保存/编辑拒绝“华锦签证”同名；导入同名自动加“ 导入”并去重。
- **组级方案**：`SetBatchGroupDraft.Scheme` 记录生成该组的方案（`SetBatchPlanner.Scan`/`CreateManualDraft` 赋值），`ValidateGroup` 用 `group.Scheme ?? draft.Scheme`；`AddFolderGroupsInternal`/`ReapplyFolderGroupsCore` 用当前方案 SingleFolder 扫描新建/替换组，保留原组名、Copies、目录；手动组 `Scheme=null` 回退草稿方案。
- **方案入口常显与切换语义**：`ApplySourceUi` 中 `_btnScheme.Visible = true`（三种来源都显示，Folder 时右侧另有文件夹与浏览按钮；CurrentList/Custom 时只显示方案按钮）。`SelectScheme`：Folder 且 `_folderRoot` 非空 → `ConfirmDiscardDraft("切换方案")` 后 `RebuildDraft`（选已保存方案时同步顶部套数为方案默认值）；其余情况只切 `_activeScheme/_activeSchemeName` 并更新按钮与提示，不改现有清单、不改现有组 Copies，后续新增文件夹/文件才用新方案与默认范围。`ShowSchemeMenu` 新增「按当前方案重新生成文件夹套组…」（有 Directory 非空组时启用）→ `ReapplySchemeToFolderGroups` 确认 → `ReapplyFolderGroupsCore` 仅替换文件夹来源组（保留名称/套数，覆盖这些组内手动增删/勾选/范围），手动组/文件保留；提示变更组数与跳过（目录不存在无法读取）数。
- **主窗模式切换修复**：冒烟发现从其他模式切到「成套打印」且主列表为空时，`_btnStart`（「成套清单…」）可能仍禁用（`OnModeRadioChanged→ApplyModeUi→RefreshCoverFileUi` 未刷新 Enable）。`RefreshCoverFileUi` 在非打印/非批次时同步 `_btnStart.Enabled = setActive || _list.Items.Count > 0`，`BatchSmoke` 验证 `modeSet=True startText=成套清单… startEnabled=True`。
- **验证**：`tools\check.ps1` 通过：Release 0 警告、**406 项测试全部通过**（新增 `DefaultRule_IsNamedHuajin_AndIncludesAllPdfsInNaturalOrder`：默认名/PDF All/两 PDF 按自然序全部勾选/J114 Word 仍排除）、格式检查通过。`out/BatchSmoke`（因用户正在运行程序占用 src\bin，使用 `-p:BaseOutputPath=out\smokebuild\` 隔离编译）：真实目录默认规则仍 17 组/51 项/102 次；`CUSTOM3 schemeVisible=True schemeText=方案：华锦签证 ▾`；在自由清单切到“华锦测试规则”后清单仍 3 组/7 项未变，提示说明只影响之后新增；调用 `ReapplyFolderGroupsCore` 后文件夹组变为 2 项（Word 被新规则排除），手动“新套组”仍 1 项，合计 5 项/10 次，组方案为 `[华锦测试规则|华锦测试规则|<default>]`，截图 `out/batch-smoke/workbench-100-reapplied.png`；100%/150% 最小窗与方案按钮仍在版内。实际 Explorer 鼠标拖放与方案高级编辑按钮仍以代码路径/单测+截图为主。
- 说明：v1.5.4 已发布包不包含本轮及上一轮（增删/拖放、华锦签证默认规则、方案入口恢复）改动；当前 HEAD 本地提交/工作区改动待用户确认后再发下一版。

## 成套清单增删、拖放与自由清单（未发版，2026-12-31 补充）

在 v1.5.4 之后补齐“把成套清单当成真正可编辑清单”的能力，详见 [设计文档的增删/拖放小节](design/set-batch-print.md#增删拖放与自由清单2026-12-31-补充)。

- **自由来源/拖放**：`SetBatchSource.Custom`（无来源）用于从主窗口或工作台直接拖入文件夹、或从空清单新建空组的场景；两来源单选都不勾选并显示“直接添加的套组”。`MainForm.AddPaths(paths, fromDrop:true)` 在模式3且拖入项含目录时不展开成主列表文件，而是 `OpenSetBatchWorkbench(preferFolder:false, initialFolders:dirs, initialFiles:files)`；主列表已有文件不会混入。工作台 `OnHandleCreated` 调 `DragAcceptFiles`，`WndProc(WM_DROPFILES)` 读取全部拖入路径并 `BeginInvoke(ImportPaths(paths, userInitiated:true))`。注意：当时据此写成“拖到任何子控件上都能接收”属于未经验证的推断；实际只注册了顶层句柄，Child HWND 上的真实 Explorer 投射仍待验证（见顶部 Win11 UI 审计节）。`AddFilesDialog()` / `AddFolderDialog()` 也走 `ImportPaths`。主窗的 OLE/WM_DROPFILES 拖放路径现已改为回调返回后 `QueueDropPaths` 延迟处理，禁止在拖放回调内同步弹模态窗。
- **建组规则**：`AddFolderGroupsInternal` 对每个文件夹：顶层有支持文档（忽略 `~$*`）→ 用当前方案 `with { Grouping = SingleFolder }` 走 `SetBatchPlanner.Scan` 生成 1 组（自动规则仍排除默认 `*j114*`）、`AppendUnusedAsExcludedItems`、`DefaultRangeForKind` 取 Excel 默认范围、组副本取顶部套数；顶层无支持文档 → 按自然序递归展开一级子目录（父文件夹拖入自动展开 17 组）；按 `Directory` 忽略大小写去重。散文件 `AddFilesToGroupInternal` 加入当前选中组；无选中组则新建“拖入文件”组（重名自动加序号）；同组同路径去重、只收支持类型、按最大 `SortOrder+1` 追加并 `NormalizeItemOrder`，默认 Included=true。`AddEmptyGroup` 新建唯一名空组（新套组/新套组 2…），空组由现有校验报“没有要打印的文件”并禁用开始，添加文件后自动恢复有效。
- **增删/排序/提示**：左侧新增「添加文件夹…」「新建空组」「上移」「下移」「删除本组」（ListBox 支持 Delete，删组有 Yes/No 确认），右侧新增「添加文件…」「移除所选」（网格支持 Delete，编辑单元格文本时不拦截 Delete）；`MoveGroup` 交换组顺序，`RemoveGroupAt`/`DeleteSelectedItem` 只修改草稿不碰磁盘。删/加后经 `RefreshGroupList → ShowSelectedGroup/ShowEmptyState → RefreshSummary → UpdateGroupButtons` 全量刷新；组内 `UpdateItemButtons` 同步新按钮可用性。`OnAllCopiesChanged` 在 `CurrentList` 多组时也能显示“本组套数”（`multiGroup = Folder||Custom||组数>1`）。`ShowEmptyState/RefreshSummary` 对 Custom/空清单/清空后的空状态分别给出“拖入文件夹/文件或添加文件夹/新建空组”的引导。
- **防丢修改**：`_draftDirty` 在增删组/项、移动、勾选、改范围、改套数、批量范围、忽略待选项时置真，`RebuildDraft` 清零；`ConfirmDiscardDraft` 用于来源切换（取消则恢复原单选项）、重新选择文件夹、切换方案、编辑/删除/导入方案（仅 Folder 来源会重新生成时）；`OnFormClosing` 在非“开始打印”退出（`_allowClose=false`）且有修改时询问放弃。`OnItemCellValueChanged` 等原有编辑交互仍生效。
- **验证**：`tools\check.ps1` 通过：Release 0 警告、405 项测试通过、格式检查通过。`out/BatchSmoke`（改用隔离输出路径编译，避免占用用户正在运行的程序文件）追加场景：`initialFolders=[032,016,071]` → Custom 3 组、每组 3 项=9 项、2 套预计 18 次；删 032 Excel → 8 项/16 次且仍有效，重新添加 → 9 项/18 次；016 上移 → 顺序 `[016,032,071]`；删 071 组 → 2 组 6 项/12 次；新建空组 → 起始禁用且报 1 处错误，添加 1 个 Word → 3 组 7 项/14 次并有效；拖父文件夹 → 展开 17 组 51 项。截图 `out/batch-smoke/workbench-100-three-folders.png`、`workbench-100-custom-edited.png`、`workbench-100-custom-min.png`、`workbench-100-parent-drop.png`；100%/150% 最小窗布局把新增按钮换行后仍完整可见。`out/WorkbenchFlowSmoke` 追加：真实主窗体（模式3）`AddPaths([3个文件夹], fromDrop:true)` → 模态工作台 `source=Custom groups=3 listRows=3 items=9`，取消后主列表仍为 0；此前“模态取消→再次打开→开始打印→priPrinter 单 PDF 完成”继续通过。实际 Explorer 鼠标拖放未人工操作，走同一 `ImportPaths`/`AddPaths` 代码路径。
- 说明：v1.5.4 已发布的二进制不包含本节新增；此变更处于本地未发版状态，版本号暂仍 1.5.4，待用户确认后再发下一版。

## 成套打印工作台整合（未发版，2026-12-31）

按可用性反馈把上一版“规则配置器式”的批量成套重做为单套/批量共用的成套清单工作台。完整设计见 [docs/design/set-batch-print.md](design/set-batch-print.md)。

- **问题与目标**：上一版要先建方案、编辑 8 列规则、双表（打印项/未采用）分离、名称截断、无同类批量修改、点开始后预检窗关闭且失败只能弹窗问是/否继续。本轮把流程改为“选来源→一张清单核对→开始→进度看板”；规则降为可选方案；默认规则新增 Word 排除 `*j114*`。
- **默认规则/自动草稿**：`SetBatchPlanner.CreateAutoScheme()`（Word→PDF→Excel，Excel 默认 `1`=工作表 1，Word 排除 `*j114*` 不区分大小写、排除优先；三项均非必需）；`CreateStarterScheme()` 的 Word 也带同样默认排除。选文件夹后直接用自动方案 `Scan` 出草稿，不需要先保存/选择方案；若文件夹缺某类型不会报错。`Scan` 的排除/未命中文件仍在 `group.Unused`（带原因）；工作台 `AppendUnusedAsExcludedItems` 把它们追加到本组同一个 `SetBatchItemDraft` 清单末（`Included=false`、`Manual=true`、范围取该项位默认），所以一组只有一张表，被排除的 J114 Word 灰显在下方、可打勾覆盖。
- **顺序稳定性修复**：新增 `SetBatchItemDraft.SortOrder`（规则按项位/候选顺序赋值，手工清单按列表序号赋值）；`NormalizeItemOrder` 改按 `SortOrder` 稳定排序并把打勾项置前；`BuildPlan` 对 Included 按 `SortOrder` 生成计划；`上移/下移` 交换两个已勾选项的 `SortOrder`。修复冒烟测试中发现的“071 勾选 DQ Word 后 Word 被排到 PDF/Excel 后面”的问题；勾选/取消不再改变打印顺序。
- **待选择语义**：`ValidateGroup` 改为只要某槽位有 `PendingDecision` 且一个未勾就阻塞报错（提示“全部不打印”）；勾选任一候选时 `ResolveSlotPending` 清除该位待确认；「全部不打印待选择项」调用 `ResolveAllPendingAsExcluded`。`CreateManualDraft` 把当前列表包成单组「当前清单」草稿；`ApplyRangeToKind` 支持把当前项范围一键应用到整批同类型所有项。新增单测覆盖自动方案、J114 默认排除、手工草稿、待选择阻断/忽略、同类批量范围、顺序归一。
- **主窗体入口**：模式3 右栏主按钮 `_btnStart.Text` 变「成套清单…」（空列表也启用），点击/提示行「按文件夹成套…」/右键「成套清单…」统一走 `OpenSetBatchWorkbench(preferFolder)`；`StartPrintingAsync` 在模式3且非内部调用时只打开工作台。移除 `_btnSetRanges`、`OpenSetRangesDialog`、`BuildCurrentSetPlan`、`StartSetPrintAsync`，删除 `src/SetRangesForm.cs`；模式3 隐藏 `_btnPreview` 并隐藏右键规则预览，其他模式不变。`BuildSetHint` 改为简短工作台提示。
- **工作台 `SetBatchForm` 重写**：来源「当前列表」/「按文件夹生成」；顶部只有来源、文件夹（仅文件夹来源）、`方案：自动识别 ▾`、套数；文件表五列（打印/顺序/文件/类型/范围），文件列自动换行显示全名，范围用 `CellFormatting→DescribeScope` 显示“全部页/工作表 1”，编辑经 `NormalizeFriendlyRange` 接受原始值或“全部页/全部工作表/工作表 N/页 N”；未勾选行灰显置底。左侧自绘 ListBox 两行卡片（组名 + 项/套/状态），不截断关键名。有待选时显示提示条和「全部不打印待选择项」；`将本项范围应用到全部{Word/PDF/Excel}`；顶部套数写全部组，右侧「本组套数」写当前组。方案改为菜单（自动识别、方案列表、保存当前为方案…、编辑当前方案规则…、删除、导入、导出）；`SetSchemeForm` 只作为高级规则编辑/保存种子。修复初版“文件夹来源顶部把同一 NumericUpDown 挂到两个父容器导致顶部缺本组套数/手动来源残留文件夹标签”的控件重复挂载问题（移除顶部重复控件、单独隐藏来源控件）。
- **执行/看板**：新增 `src/SetBatchProgressForm.cs`。`OpenSetBatchWorkbench` 确认后创建看板非模态显示并调用 `StartSetBatchAsync(plan, board)`；`RunSetBatchRoundAsync` 用 `SetBatchRunState` 按组推进，调用 `RunSetPlanCoreAsync`（每项前 `board.UpdateItem`），成功推进/失败即停；`AutoClearAfterSetPrintSuccess` 仍由核心成功路径调用。失败/停止且有未开始组时保持 `_batchRunning=true`+`_batchAwaitingDecision=true` 锁定并禁用停止，`SetBatchProgressForm.ShowDecision` 显示「只继续未开始的组」「结束并保留当前组」；`WireBatchBoard` 以事件接回 `ContinueSetBatchAsync`（`CreateContinuationPlan` 只取 Pending，已成功/失败/当前组不重打）与 `FinalizeSetBatchStopped`（保留当前组、解锁、恢复主套数并写最终进度/日志）。无弹窗 Yes/No 续打；`StartPrintingAsync` 对 `setContext` 的失败/异常 MessageBox 已抑制，由看板呈现。看板运行中禁止关闭、等待决定时关闭需确认并走结束出口；`OnFormClosing` 在等待决定时把看板还原/激活并提示只能在那两个按钮间选择。按钮事件处理器捕获异常记录日志并收口。
- **验证**：`pwsh tools\check.ps1`：Release 0 警告、**405 项测试全部通过**、格式检查通过。真实目录（2026-12-31 已增至 17 个子文件夹）只读预检：自动方案 17 组、每组 3 项 = 51 项、2 套预计 102 次送印、0 待选；071 的 `J114` Word 在未采用/工作台灰显未勾选，3 个勾选项顺序为 DQ-024 Word → 071.PDF → 预算 Excel（工作表 1）。`out/BatchSmoke`（忽略目录）：17 组/51 项/102 次；071 列表 4 行（3 勾 1 未勾）、无待选提示；修改 Excel 范围 2 并点“应用到全部 Excel” → 17 个 Excel 全为 2，再恢复 1；顶部套数改 3 → 17 组全为 3、预计 153 次；手工来源当前清单 3 项/2 套 = 6 次；方案导出导入、空来源/名称显示等检查通过；100%/150% 与最小窗截图（`out/batch-smoke/workbench-100-071.png`、`workbench-100-min.png`、`workbench-150-min.png`、`workbench-100-manual.png`、`scheme-100.png`、`board-100-running.png`、`board-100-decision.png`、`main-100-min.png`）。主窗体模式3：主按钮“成套清单…”、空列表启用、右键预览/按钮预览在模式3隐藏，100% 最小窗与 150% 最小窗布局正常。
- **实际流程验证（仅 priPrinter 虚拟打印机，未向 HP/真实文件夹整批送印）**：`out/BatchFlowSmoke` ①两组 PDF（各 1 项 1 套）全部成功：逐组自动清空、主进度“成套完成：2/2 组”、看板“全部完成：2/2 组”。②三组（A 有效 PDF、B 缺失 PDF、C 有效 PDF）：A 成功→B 很快失败→看板出现“只继续未开始的组/结束并保留当前组”（主导进锁住、停止禁用、当前失败组保留在主列表）→程序点击继续→只打印 C→最终“已结束：成功 2 组、失败/停止 1 组”，日志统计 A/B/C 当前组各只出现 1 次，“[成套] 全部完成”1 次（场景一）、“[成套] 结束”1 次（场景二），证明未重打 A/B。③`out/WorkbenchFlowSmoke` 实际走主窗口→模态工作台→取消（无异常、主窗仍可用）→再打开→点「开始打印（1 次送印）」→看板→priPrinter 打印单 PDF 完成/清空，全程无异常。此前冒烟进程曾在桌面弹出 `.NET` 未处理异常框（`DragDrop 注册失败`/句柄释放）：定位为测试进程用自管 DoEvents 丢失 WinForms 同步上下文（另叠加初版控件重复挂载）；测试进程改为固定同步上下文+异常日志后消失，真实主窗体模态链路无异常。`SetSchemeForm` 的加行/删行与方案编辑按钮仍以单测+截图/代码走查为主。

## 高 DPI（150%）缩放修复（未发版，2026-12-29）

- **根因**：`Program` 使用 `PerMonitorV2` 且默认字体取 `SystemFonts.MessageBoxFont`（150% 时为 13.5pt），但 `MainForm` 没有声明 WinForms 自动缩放（默认 `AutoScaleMode=Inherit`、`AutoScaleDimensions=0`）。`BuildUi()` 构造阶段 `Sc()` 读到的 `DeviceDpi` 尚未按最终显示器 DPI 生效，控件仍按 96 DPI 的像素尺寸创建；窗口显示后字体已放大到 1.5 倍而按钮/标签宽度高度没有，导致按钮文字被裁、顶部状态被截、右栏互相重叠。只修文本截断不够，必须统一缩放模型。
- **改法**：`MainForm` 在 `BuildUi` 前设 `AutoScaleDimensions = new SizeF(96F, 96F)`、`AutoScaleMode = AutoScaleMode.Dpi`，由 WinForms 随 DPI 自动缩放控件尺寸/边距/字体；保留 `Sc()` 仅作 96 DPI 基准与运行期动态布局用，不再手动二次缩放。验证时 `AutoScaleDimensions/CurrentAutoScaleDimensions` 在 150% 下变为144、控件按 1.5× 放大（进度条112→168、开始/停止120×48→180×72、更新状态220→330、状态首列68→102、字体9→13.5pt），100% 下保持基准值。
- **最小窗口/右栏**：WinForms 对 `MinimumSize` 的自动缩放会略小于 1.5 倍（1309×752 而非1320×780），最小窗下右栏高度不足会造成“规则预览…/关于”重叠。新增 `NormalizeDpiMinimumSize()`，在 `OnLoad` 与 `OnDpiChanged` 中按实际 `DeviceDpi` 重设 `Sc(880)×Sc(520)`（100%为880×520，150%为1320×780）。右栏次按钮高25、底边距2（主按钮仍48、顶/底2；分隔线上下1；下半组底边距1），100%最小窗整列实际占用约315px（rail高326），150%最小窗约499px（rail高510），全部按钮顺序显示不重叠。
- **窗口与日志高度持久化**：`SaveSettings` 把 `Width/Height/LogHeight` 按 `*96/DeviceDpi` 存为逻辑像素；`RestoreWindow` 从构造函数移到 `OnLoad`，在自动缩放后按 `Sc(logical)` 恢复并夹取到当前屏幕 `WorkingArea`（有交集的多屏可负坐标，否则主屏居中）；X/Y 仍为物理屏幕坐标。`ApplySavedLogHeight` 用 `Sc(_cfg.LogHeight)`；`OnDpiChanged` 按新旧 DPI 比例调整 `_logHeight` 并重套用，避免 150% 下日志区反而缩小。这样在150%保存→100%启动、100%保存→150%启动都不会把物理尺寸反复乘1.5，也不会把窗口丢到屏幕外。
- **验证**：`out/DpiProbe`（离屏，`_settingsImportedPendingRestart=true` 防止动用户设置）在本机实际150%和模拟 DPI 切换下验证：字体13.5pt、主要控件1.5×；`OnLoad` 后 `MinimumSize=1320×780`；96→144 的 `WM_DPICHANGED` 后 bar168/start180×72/update330/状态列102，日志内区124→187px；96 DPI基准最小窗和模拟150%最小窗右栏全部控件均按顺序不重叠（100% rail 326px/占用315；150% rail510px/占用499）。另验证 `SaveSettings` 于150%最小窗后 `_cfg.Width=880 Height=520 LogHeight=156`（逻辑值）；测试后恢复真实 settings 文件。`out/SetSmoke` 在模拟144 DPI带真实三文件与进度（`5/6·正在打印`）验证：客户区1528×907 时进度文字自然宽734、标签988；最小窗客户区1304×741 时标签764，均完整显示长文件名/无重叠，提示宽1480文字1050 fit=True；锁定/解锁状态正常。截图 `out/set-smoke/progress-1015.png`、`progress-880.png`、`out/dpi-probe/after-144-min.png`（忽略目录）。实际设置页/规则预览/范围对话框在150%的截图也正常（`out/dpi-probe/settings-144.png`、`preview-144.png`、`ranges-144.png`）。没有自动操作真实鼠标/键盘或改变系统缩放设置。

## 底栏进度与成套提示 UI 修正（未发版，2026-12-29）

- **问题**：成套打印进行到第 `5 / 6` 项时，底栏仅显示 `正在打印：42718-2030-…`：`OnJobUpdate` 用 `ShortName(文件名, 12)` 硬截；同时 `_lblProgress.AutoSize=true`，文字很长时可由布局撑出，而不是在进度条与右侧更新状态之间约束省略。
- **改法**：`bottomLeft` 改为 `Dock=Fill/AutoSize=false/Height=24`，列改为“进度条 AutoSize + 标签 Percent100”；进度条从 200px 缩到 112px 把宽度让给文件名；`_lblProgress` `Dock=Fill/AutoSize=false/AutoEllipsis=true/TextAlign=MiddleLeft`，右侧 `_lblUpdateStatus` 仍固定 220px。新增 `SetProgressText(text, tooltip?)` 统一更新标签和 `_progressTip`，替换全部 `_lblProgress.Text` 直接赋值；打印中不再 `ShortName`，直接传完整 `Path.GetFileName(path)`，由标签宽度决定是否尾部省略，tooltip 给 `_runSetNote`（第几套/第几项/范围）+ 完整路径；空闲/总数/中断等文案也同步 tooltip。`Dispose` 释放 `_progressTip`。
- **成套提示**：`BuildSetHint` 不再拼完整文件名，改为 `2 套 × 3 项；每套 Word（全部页） → PDF（全部页） → Excel（工作表 1）；逐项等队列清空，全部成功才自动清空。`；完整文件名顺序仍见列表、日志和 tooltip。
- **验证（离屏 WinForms + DrawToBitmap，用户正在运行的实例未被操作）**：`out/SetSmoke` 将 `_settingsImportedPendingRestart=true` 防止写用户设置，用反射触发真实 `OnJobUpdate(Printing)`（长 PDF 文件名，`_runTotal=6/_runDone=4`）后测量。96 DPI 基准下默认/最小窗标签宽 `653/504px`、文字自然宽 `484px` → 完整显示，无重叠；150% 下见上一节（标签764px、文字734px+底部工具提示完整）。成套摘要提示宽 `944px`（96 DPI）/1480px（150%）、文字 `706px`/1050px 完整显示；顶部 4 模式、“每项范围…”按钮和右栏全部按钮均不溢出。截图 `out/set-smoke/progress-1015.png`、`progress-880.png`、`main-1015.png`、`main-880.png`（忽略目录）。未做真实鼠标悬停截图；tooltip 文本由控件属性核对。
- **其它 UI 复核**：其余界面分区（顶部设备状态两行、4 模式行、列表/日志分隔、右栏按钮、底部更新状态）在默认和最小窗截图均完整；真实高 DPI 的缩放已由顶部「高 DPI（150%）缩放修复」覆盖。

## 碳粉 0% 可打印判定微调（未发版，2026-12-27）

- **现场只读探测**：HP LaserJet Pro MFP M127-M128 PCLmS（M128fn）后台就绪，IPP state=3、accepting=True、reasons=`toner-low-warning`，PJL 就绪 CODE=10001，SNMP 仅耗材 `CC388A` Type=3（toner）Level=0/Max=100 → 0%，SNMP trays/alerts 为空。旧 `BuildAlerts` 因 SNMP supply 0% 合成 `Critical=true` 的“缺粉 / 碳粉已用尽”，`ComputeReadiness` 据此输出 `● 不可打印 [2]`、ShortText=缺粉；现场确认实际仍可打印。
- **规则微调**：耗材剩余寿命/余量属于提醒，不再单凭 0% 或耗材告警判整机不可打印。`BuildAlerts` 对 SNMP `Group=11`（耗材）或映射为缺粉/耗材尽/耗材低的 severity=3 告警改为非阻断（`Critical=false`）；SNMP supplies 中 `Percent==0` 不再合成 critical，而为每个未在已有告警中出现的 0% 耗材补非阻断提醒（碳粉：`碳粉已用尽（仍可试打）`，其他：`X为 0%（仍可试打）`）。`DescribeIppReason` 把 `marker-supply-empty` / `toner-empty` 改为非阻断提醒 `耗材用尽（仍可试打）`。耗材文本/等级仍保留（`SuppliesLevel` 0–5% 仍为 3 红色提示），告警位为橙色（Level 2）；`ShortText` 不再被“缺粉”覆盖而显示就绪。
- **仍保持阻断**：后台离线/错误、硬件严重告警（卡纸/门开/出纸区满等非耗材组）、IPP state=5、Validate-Job 确认拒绝新作业、无 IPP 时 PJL 非就绪、所有主纸盒余量均 0；仅有耗材 0% 而 IPP/PJL 状态可取且无上述阻断时判 `● 可打印`。若某设备真因缺粉停机，会由状态/拒绝作业等证据体现，不靠余量猜测。`ComputeReadiness` 注释与 README/AGENTS 已同步；旧“打印机状态增强”小节为当时记录，规则以本节为准。
- **测试**：新增 `Compose_TonerZeroWithIppLowWarning_StaysPrintableWithWarning`（复现现场 IPP+SNMP，得到 `● 可打印`、`设备：就绪`、`碳粉 0%`、告警 `耗材不足；碳粉已用尽（仍可试打）`、ReadinessTip 写明可打印/耗材警告）、零余量 Theory（碳粉/感光鼓均为提醒）、SNMP 严重耗材告警只作提醒、IPP `toner-empty`/`marker-supply-empty` 只作提醒、碳粉 0%+卡纸仍 `● 不可打印`。既有卡纸/门开/全盒空/IPP 停止/拒绝新作业等用例保持通过。测试数量以实际输出为准。
- **验证**：因为本机用户正从 `src\bin\Release` 运行旧构建（PID 锁定 exe），本轮构建/测试使用 `-p:BaseOutputPath=...\out\status-testbuild\` 隔离输出，未结束用户进程；统一检查默认输出需用户关闭该实例后重跑。更新后的只读实测：同一 HP 打印机 `Readiness=● 可打印 [1]`、`ShortText=就绪`、`Supplies=碳粉 0% [3]`、`Alerts=耗材不足；碳粉已用尽（仍可试打） [2]`，ReadinessTip `当前可打印。注意：耗材不足；碳粉已用尽（仍可试打）…`；未发送打印作业。后续发布仍按版本/发布流程确认。

## 成套打印（未发版，2026-12-27）

- **范围**：新增第 4 种模式 `PrintMode.SetPrint`（`PrintMode` 枚举/ `_cfg.PrintMode=3`，不新增 `AppSettings` 字段、不升 `SchemaVersion`）。列表顺序即一套内顺序，支持 Word/PDF/Excel 混合；共用 `_numCopies`（模式 3 显示为「套数/套」），每套每项打 1 遍所选范围。每项范围仅保存在 `MainForm._setRanges`（按路径忽略大小写），移除/清空/自动清空时同步移除，不持久化；`_txtPages`/`_numInterval` 在模式 3 隐藏。
- **纯逻辑**：`SetPrintPlanner.cs` 的 `SetPrintPlanBuilder` 用 `PrintPlanBuilder.ParsePageRanges` 按文件类型校验每项范围（Word/PDF 单位页，Excel 单位工作表），要求 1–999 套、非空、不重复、支持的文件；产出 `SetPrintPlan`（Items/Copies/TotalOccurrences）和按套→项展开的 `SetPrintOccurrence`。`DescribeScope` 统一列表/日志/提示的「全部页 / 页 x / 全部工作表 / 工作表 x」。`PrintPreviewInput` 末尾增加可选 `SetItemPages`；`PrintPreviewBuilder` 的 `ModeIndex=3` 走 `BuildSet`，列出每项范围并估算 Word/PDF 页数（表格估工作表数，不估算物理页）。
- **界面**：`MainForm` 顶部模式单选加入第 4 项「成套打印」；`ApplyModeUi` 切换套数标签/隐藏日期间隔和公共页范围、显示「每项范围…」按钮；`UpdateModeHint` 的 `BuildSetHint` 实时列整套份数/项顺序/各项范围；列表文件名后附 `［范围］`。`SetRangesForm`（760×430）用只读 DataGridView 列出顺序/文件名/范围按/可编辑范围，逐行提示；确定时逐项 `ValidateItem`，失败选中该行并提示。`ShowPrintPreview` 传 `SetItemPages`；右键加入「设置成套范围…」（仅模式 3 显示）。`_numCopies.ValueChanged` 刷新提示。
- **编排**：`StartPrintingAsync(..., SetPrintItemContext? setContext=null)` 在模式 3 且非内部调用时转 `StartSetPrintAsync`。外层确认打印机离线/交互提示一次、`_batchRunning=true` 锁 UI、初始化 `_runTotal=套数×项数`；按 `SetPrintPlan.EnumerateOccurrences` 顺序逐项 `await StartPrintingAsync(new[]{item}, setContext)`。内部 `mode=0`、`rule=null`、`copies=1`、`pagesText=该项范围`，复用现有 Word/PDF/Excel 单任务引擎（每项独立运行、结束时等队列清空），所以不会改动 COM 线程模型、看门狗或各格式打印细节；每项内部 Excel 仍按工作表序号整表 `PrintOut`，选择 `1` 时仅打第 1 个工作表。每项完成后 `WaitForUiIdleAsync` 保证 `Progress<JobUpdate>` 回调已处理，再继续下一项/套。
- **状态/日志/清理**：内层清 `_counted` 并沿用外层 `_runTotal/_runDone/_runSucceeded`，`OnJobUpdate` 用 `_runSetLabel`（`[第s/S套·第i/N项]`）写日志、`_runSetNote` 作为完成说明，逐次日志 `完成（第 s/S 套 · 第 i/N 项 · 范围）`。`_runDone` 是终态数（Done/Failed/Skipped 都加），`_runSucceeded` 只统计无告警的 Done；停止/恢复日志必须用成功数区分“全部送出”与“最后一项被跳过/失败”。外层模式下任一项非完整成功（`!_lastRunAllOk`）、有告警或 `_setStopRequested` 即停止后续项/后续套，不自动补打成套剩余；保留列表并日志说明。全部项和全套成功无告警且 `_runDone==_runTotal`、`_runSucceeded==_runTotal`、列表未变才在 finally 解锁后直接同步调用 `AutoClearAfterSetPrintSuccess` 清空并清 `_setRanges`（每项已由 `WaitForUiIdleAsync` 等回调处理完，不再用 BeginInvoke 延迟，避免解锁后被抢点开始导致整表重打）。`_btnStop` 在模式 3 的批量中置 `_setStopRequested=true` 并取消当前内层令牌；成套期间即使处于项间空档（`_running=false`）也启用停止按钮，外层 `SetRunningUi(false)` 仍受 `_batchRunning` 锁定，不中途解锁输入。`OnFormClosing` 的批量提示改为通用文案。
- **测试**：`tests/DocxPrint.Tests/SetPrintTests.cs` 覆盖混合三项×2 套展开顺序、每项范围单位、空白默认值、非法语法/套数/重复/不支持/空列表/数量不匹配、模式 3 JSON 往返与 `SplitCover=false`；`PrintPreviewTests` 新增混合格式成套 2 套估算（6+4 页，Excel 工作表 1 ×2）与超出工作表数提示。
- **离屏界面冒烟**：`out/SetSmoke`（忽略目录）加载真实三个示例文件，核验模式 3 选中后参数行、范围按钮、列表 `［全部页］`/`［工作表 1］`、提示切换为 2 套×3 项、`SetRangesForm` 输入 `1` 后 `Ranges=;;1` 与说明；1015×520 与最小 880×520 顶部不溢出（`buttonRight=218`），锁定/解锁按钮状态正确。截图在 `out/set-smoke/`（未入库）。
- **真引擎端到端（priPrinter）**：`out/SetFlowSmoke`（忽略目录）备份并恢复 `settings.json`，使用真实 `42718-E-STCC-QZSQ-YB-015.docx`（属性 3 页）、图纸 PDF（2 页）、`签证预算E-YB-015.xlsx`（2 工作表，范围设 `1`），套数 2。结果：最终代码多次成功约 32.1–33.5s（含改为同步自动清空后的最近一次 33.4s），日志按 `第1套 Word 全部页 → PDF 全部页 → Excel 工作表1 → 第2套同序` 完成 6 项，每项引擎 `[完成] 成功1`，最终 `成套打印全部完成，已自动清空列表（3 个文件，2 套，共 6 项）`，`AFTER files=0`。这是虚拟打印机验证；未验证真实纸张顺序。
- **停止验证**：同一端到端在约 3.1s 触发停止分支（`_setStopRequested=true` + 当前 `_cts.Cancel()`，未做真实鼠标点击停止），第 1 项成功送出/记录后任务约 3.7s 结束，`AFTER files=3`，无自动清空；最终日志改为 `已请求停止成套打印：成功 1/6 项，其余项未送、部分送出或告警（终态 1/6），后续项/套未送，列表保留…`。另验证最后一项未送出即取消：只放 Excel 一项、套数 2，约 0.2s 触发停止，第 1 项在送印前被引擎记为 Skipped，外层日志 `成功 0/2 项…（终态 1/2）` 而非“全部送出”，任务约 4.4s 结束，`AFTER files=1`，不自动清空。未验证项内部多页/多工作表的中段取消、失败时 MessageBox 后的交互（后续待人工/冒烟补充）。
- **残余**：外层成套编排目前在 MainForm，成功/停止只用离屏+priPrinter 实测，尚未有独立可注入执行器的自动化编排测试；后续若要补打剩余、间隔或自动装订，应先抽出编排层并补假引擎测试。

## 开发流程加固与更新校验 fail-closed（2026-12-26，未发版）

- **更新校验失败关闭**：`UpdateService.VerifyAsync` 改为始终返回 `UpdateVerification(Ok, Status, Message)`（`Verified` / `Mismatch` / `Unavailable`），不再用可空 `bool`；缺少清单地址、非 HTTPS、请求失败/取消、清单损坏或找不到对应条目、下载包读取失败都返回 `Ok=false`。`MainForm.DownloadUpdateAsync` 与 `UpdateForm.InstallAsync` 均改为 `!verification.Ok` 即拒绝并显示原因；`UpdateService.ChecksumUrlForSource(info, usedGitee)` 统一选择与来源一致的清单地址。`MainForm` 记录 `_pendingZipFromGitee` 并传入 `UpdateForm`，预下载分支在安装前用**同一来源**的清单重新校验，不再只信任后台校验结果，也不跨源混用。新增测试覆盖匹配（大小写与 `*` 文件名）、哈希不匹配、清单为空/缺条目/垃圾行、取清单抛异常/取消、哈希阶段取消、下载文件缺失、清单地址缺失或非 HTTPS、按来源选择清单；不访问真实网络。已知边界：Gitee 包下载成功但校验清单不可用或不匹配时拒绝安装，不会自动改用 GitHub 重下，用户可重试或手动下载。
- **工具链固定**：新增 `global.json` 固定 SDK `9.0.321`（`latestFeature`）；主项目和测试项目的 `LangVersion` 均固定 `13.0`；`DebugType` 仅 Release 为 `none`，Debug 保留 portable PDB；测试项目启用 `RestorePackagesWithLockFile` 并提交 `tests\DocxPrint.Tests\packages.lock.json`。新增 `.gitattributes`：文本统一 LF 存储/检出，`.cmd`/`.bat` 保留 CRLF，图片/Office/PDF 标为二进制；`.editorconfig` 同步 LF。现有代码大量使用单行 `if/for`，`csharp_prefer_braces` 保持为 `suggestion`，避免格式门禁迫使一次性重排全部源码。`prototype/` 与本地设计稿 `ui-redesign-mockups.html` 加入 `.gitignore`，保留在本地但不进入发布。
- **统一检查与发布门禁**：`tools\check.ps1` 自动找到可用的 SDK，依次执行测试项目 `restore --locked-mode` → Release `build -warnaserror --no-restore` → Release `test --no-restore` → 两个项目 `dotnet format --verify-no-changes --no-restore`。`tools\release.ps1` 改调它。`.github/workflows/build.yml` 在 push main、PR、手动触发时运行同一脚本；`release.yml` 先按 tag/手动输入检出正确提交、校验 tag 与 `csproj` 的 `Version` 一致并跑检查，然后才发布。所有第三方 Actions 固定到完整 commit SHA。`.githooks/pre-push` 在向 main 推送前自动运行统一检查（标签推送跳过），本机已设 `core.hooksPath=.githooks`。
- **文档与发布说明**：README 修正“两个文件只支持一对”的过期说明，统一为单对或成对多对批量，并去掉过期的固定包体积；`release.ps1` 的 release notes 模板不再写死约 330 KB。CONTRIBUTING 记录上述检查、工具链、hook 与“历史 DEVELOPMENT 固定测试数保留、当前说明不写死”的口径；AGENTS 压缩为硬约束与入口索引。历史 release notes 不改。
- **验证**：使用用户目录 .NET SDK 9.0.321，经 `tools\check.ps1` 完成锁定还原、Release 构建 0 警告、测试全部通过（含新增更新校验用例，数量以脚本实际输出为准）、两个项目格式检查通过；验证了主项目与测试项目 Release 均不产出 PDB、Debug 均产出 portable PDB。本次仅本地提交，**未改版本号、未发版、未推送**。实际出纸、WPS/PDF 交互与真实升级仍属手工/发布流程边界，未因本次开发流程加固而自动化。

## 审计修复（v1.5.2，2026-12-25）

- 基线：独立子智能体 `auditor` 对 v1.5.1（`a59b7f8`）只读审计，主代理复核。本轮只做 bugfix，不新增功能、不改配置格式（`SchemaVersion` 仍为 2），版本走 `v1.5.2` 完整发布流程。
- **导入设置覆盖（高）**：`SettingsForm.ImportSettingsFile` 安装成功后置 `SettingsImported=true`；`MainForm.OpenSettings` 发现该标记后置 `_settingsImportedPendingRestart` 并直接返回（不改 `_cfg`）；MainForm 内 9 处 `_cfg.Save()` 全部改走 `PersistConfig()`，`SaveSettings()` 在待重启标记下提前 return。这样导入后用户关闭主窗、切模式/封皮来源/模板/跳过版本等任何旧配置保存都不会覆盖磁盘上刚导入的文件；`OnFormClosing` 的 `_allowClose` 路径同受保护。
- **规则预览忽略互换（中）**：`PrintPreviewInput` 末尾新增可选 `bool DualSwapped=false`；`MainForm.ShowPrintPreview` 传 `_dualSwap`；`BuildCover` 在恰好 2 个文件时用 `CoverFilePairer.Pair(infos[0], infos[1], input.DualSwapped)`（多对仍用 `PairMany(..., input.DualSwapped)`，UI 多对时该值为 false）。单测 `DualSwapped` 互换后角色与“6×4+3×1=27 页”估算翻转。
- **导入校验过宽（中）**：`SettingsTransfer` 用反射收集公开实例属性，`Parse` 要求根对象至少含一个已知字段（不再接受 `{"Foo":1}` / package.json 之类）；反序列化用 `PropertyNameCaseInsensitive=true`，字段名大小写不同也能读取。仍拒绝非对象/空对象/更高版本。测试含无已知字段拒绝与大小写兼容。
- **自定义 ProgID 看门狗（中）**：`ExternalTools.DefaultProcessName` 对未知 ProgID 读取 `HKCR\<ProgID>\CLSID` → `HKCR\CLSID\{clsid}\LocalServer32`，从可执行路径推导进程名（排除 rundll32）；`ExternalToolStatus` 末尾加可选 `WatchdogReady`（默认 true），`ProbeWord/ProbeSpreadsheet` 在已注册但进程名为空时 `WatchdogReady=false` 并在 Detail 说明卡死时无法自动重启/停止；`ExternalToolsForm` 用 DarkOrange 显示该状态，确定时弹二次确认（仍允许保存但明确提示）。自动 WPS/KET/Office 预设不受影响。
- **停止不生效的调试组合（低）**：`RunCore` 的双文件步骤循环与同文档步骤循环开头都加 `if (ct.IsCancellationRequested) { interrupted/seqInterrupted = "stop"; break; }`，即使“每步等队列清空”关闭且步间隔 0，也会在下一步前停。
- **补打剩余（默认规则 + 日志）**：双文件默认规则（`CoverPairPlanBuilder`）同样有步骤计划，继续支持补打；`StartPrintingAsync` 增加 `isRemainder`（overridePairPlan/overrideSameDocPlan 非空），pair 日志在 `coverSequenceTemplate==null && isRemainder` 时输出 `补打剩余步骤：{DescribeSteps(plan.Steps)}`，不再用 `ExtraCoverCopies/ContentCopies` 反推空/错顺序。README/AGENTS 更新为“双文件默认规则与模板、同文档模板支持补打”；同文档未选模板不自动补打。
- **规则预览资格与日常页范围（低）**：`PrintPreviewBuilder.Build` 在 mode≠0 时先检查 `PrintFileKinds.IsWord`，有非 Word 文件直接输出“无法按当前模式打印 / 只支持 .docx / .doc / 未生成估算”，不调用 BuildCover/BuildPageGrouped。`BuildDaily` 有 `DailyPages` 时对每个可读页数的 PDF/DOCX 用 `PrintPlanBuilder.ParsePageRanges(pagesText, pages, out error)` 计算所选页数×份数，显示“按页范围…的估算”；非法范围输出“页范围无效”，不显示全页总数。无页数文件（表格/旧格式）仍提示以实际打印为准。
- **Excel 别名（低）**：`WpsSpreadsheetPrint.FormatActivePrinter(name, alias, progId)` 用 ProgID 含 `excel`（忽略大小写）判定 `on`，其余用“在”；`TryGetActivePrinter` 调用它。单测覆盖 `Excel.Application.16` / 含 Excel 的自定义 ProgID、KET、null。
- **诊断纯读 & PDF 路径身份（低）**：`AppSettings.ReadSnapshot()` 仅反序列化/规范化内存对象，缺失/损坏返回默认，不迁移、不备份、不写盘；`AppDiagnostics.WpsText()` 改用它。`PdfXChangeCli.IsPdfXChangeEditor(path)` 要求存在且文件名 `PDFXEdit.exe` 或 `FileVersionInfo` 的 OriginalFilename/ProductName/FileDescription 明确为 PDFXEdit / PDF-XChange Editor；`FindEditorPath(override)` 用它，不再把任意 exe 当 PDF 工具；自动检测分支保持。单测用临时目录下 `PDFXEdit.exe` 通过、`Other.exe` 拒绝。
- **批量期间 UI 锁定（低）**：`SetRunningUi` 以 `locked = running || _batchRunning` 控制所有输入/按钮（`_btnStop` 仍仅 `running` 时可用）；`StartBatchCoverPairAsync` 在 `_batchRunning=true` 后先 `SetRunningUi(false)` 锁定，finally `_batchRunning=false; SetRunningUi(false)` 解锁；`RefreshCoverFileUi` 的链接/互换、`OnFormClosing`（批量时提示并取消关闭）、`OnModeRadioChanged/OnCoverSourceChanged/SwapCoverRoles/ManageCoverSequences/AddFilesDialog/AddPaths/RemoveSelected/ClearList/OpenSettings/ShowPrintPreview` 及列表右键菜单全部同时检查 `_running || _batchRunning`。每对之间的 `SetRunningUi(false)` 不再恢复控件；全部成功仍自动清空。
- 测试：从 302 增至 **313**（新增/更新：PDF override 身份、未知 ProgID 的 WatchdogReady、导入未知 JSON/大小写、预览互换/模式资格/页范围、Excel 别名的多组合等）。Debug 构建 0 警告，313 通过。
- 验证证据：① UiSmoke（离屏 STA）实测导入保护：设置页面改变/保存后，把 `_settingsImportedPendingRestart` 置 true 再调用 `SaveSettings` + `PersistConfig`，`settings.json` 字节完全未变（`IMPORT GUARD settingsUnchanged=True bytes=1203`）；批量锁定态 `SetRunningUi(false)` 时开始/添加/预览/停止按钮均禁用，释放 `_batchRunning` 后重新启用（`BATCH LOCK startEnabled=False addEnabled=False previewEnabled=False stopEnabled=False` → `BATCH UNLOCK startEnabled=True addEnabled=True previewEnabled=True`）。② DualProbe（priPrinter，`DOCXPRINT_NOWAIT=1` 即每步等队列关闭且步间隔 0，`cancel=2500`）：引擎在 3.5s 报告 `已送封皮 5/6 份、内容 2/3 份`，余量 `皮×1 → 内×1`，说明循环顶部取消检查生效（旧代码该组合会继续送完）；不需要等待队列。③ FlowSmoke 真实 4 文件批量在锁定修改后仍成功：第 1 对 11.9s、第 2 对 11.8s，总 28.6s，自动清空 4 个文件。测试后用户设置恢复为 HP 等原值。

## 最终验证快照（2026-12-25）

- 范围/提交：相对 `origin/main`（`c6d95bf`）本地共 12 个提交，从 `796f59e`（封皮+内容双文件）到 `6118093`（规则/页数预览）。仅本地提交，**未 push、未改版本号 1.5.0、未发版**；未跟踪的 `prototype/` 与 `docs/design/ui-redesign-mockups.html` 保持不提交。
- 最终构建/单测：Release 构建 0 警告；**302 项测试全部通过**（Debug 同为 302）；`git diff --check` 无空白错误；README 的 14 个图片引用全部存在。
- 最终端到端回归（最新代码，FlowSmoke + priPrinter，AUTO_YES 仅自动点批量确认框）：4 文件批量 2 对——第 1 对 11.6s（成功 2）、第 2 对 11.5s（成功 2），总 28.1s，日志 `批量 2 对全部打印完成，已自动清空列表（4 个文件）`，`AFTER files=0`。
- 之前阶段证据：外部工具显式覆盖（KWPS/wps、KET/et、PDFXEdit 路径）→ Word 双文件 11.8s、xlsx 1 工作表 2.8s、pdf 3 页 5.1s 均成功；设置 v0→v1→v2 迁移及 `.bak` 已实测；补打剩余由 DualProbe 取消实测（已送 5/6 封皮、1/3 内容 → 剩余 `内×1 → 皮×1 → 内×1`）；诊断窗口对 192.168.2.36 探测 Spooler 运行、队列空、Ping/9100/631/80 均通；UiSmoke 验证三页设置、外部工具、模板、打印机配置档、批量提示/角色/规则预览窗口。
- 已知限制（详见对应小节）：Microsoft Word / Excel 后端未在本机实测（Excel `on NeXX:` 需真机确认）；真实 HP 出纸仍不可靠故未做真机打印回归；DOCX 预览页数是文件属性可能滞后（实测内容文档属性 1 页，WPS 实际 4 页）；「补打剩余」模态确认框自动点击后成功出纸未走端到端（计数/剩余算法与编译已验证）；配置导入需要重启；旧 `.doc`/`.xls` 的页数/工作表预览未知。
- 测试后用户设置已恢复：`SchemaVersion=2`、HP LaserJet Pro MFP M127-M128 PCLmS、`PrintMode=1`、`CoverSource=1`、`CoverSequenceTemplateId=builtin-6c3n-321`、外部工具覆盖留空、`PrinterProfiles` 为空、窗口 1015×655 @(1009,652)。

## 目录结构

```
src/
├─ Program.cs      入口：DPI 设置、全局异常处理、--selftest 与更新器模式（不限制多开）
├─ MainForm.cs     界面（纯代码构建，无 designer 文件）
├─ PrintPlan.cs    打印规则/分段计划：日常整份、封面/内容分打、封皮按页分打（纯逻辑，可单测）
├─ PrintEngine.cs  打印引擎：STA 线程、WPS 文字/表格 COM、PDF-XChange CLI、分段送印、看门狗
├─ PrintFileKinds.cs 按扩展名识别 Word / 表格 / PDF（docx/doc、xlsx/xls、pdf）
├─ PdfSupport.cs   PDF 页数轻量解析（含 ObjStm 解压）、默认 PDF 工具定位与命令行参数
├─ WpsSpreadsheet.cs WPS 表格直接打印：NeXX 打印机别名解析、按工作表序号展开打印作业
├─ Spooler.cs      winspool 互操作：枚举打印机、读取队列、清空队列；后台状态位映射
├─ PrinterStatus.cs 打印机状态探测：PJL INFO STATUS/PAGECOUNT、面板文字映射、端口解析、串行编排 IPP/SNMP/PJL
├─ PrinterNetStatus.cs IPP / SNMP Printer MIB 只读探测、状态合成（可打印/不可打印、耗材、纸盒、告警）
├─ UpdateService.cs  版本检查与更新包下载
├─ UpdateInstaller.cs  就地更新（解压、覆盖、重启）
├─ ExternalTools.cs / ExternalToolsForm.cs  Word/表格 ProgID/进程名与 PDFXEdit 路径的解析、探测与覆盖对话框
├─ PrintChainDiagnostics.cs / PrintChainDiagnosticsForm.cs  只读打印链路诊断（Spooler/队列/端口/网络/建议）
├─ PrintPreview.cs  本次核对：只读规则/页数估算报告（原规则预览数据层）
├─ ModeDemo.cs      说明→模式演示：四模式示例送印块/摘要的纯计算（复用纯计划规则）
├─ InstructionForm.cs 说明窗口：模式演示 / 本次核对 / 常见问题
├─ UiTheme.cs       轻量原生视觉：主色/语义色、主/次/危险按钮状态、圆角、对话框按钮层级
├─ SettingsTransfer.cs  设置深拷贝/导出/校验导入/原子安装
├─ SettingsForm.cs   三页 Tab 设置对话框：打印与队列 / 日志·更新·配置 / 高级调度（含按打印机配置档），恢复默认、导入导出
├─ DeviceDetailsForm.cs  打印机详情窗（含打印链路诊断入口）
├─ UpdateForm.cs     更新确认/下载/安装弹窗（唯一安装入口）
├─ ReleaseNotesFormatter.cs  更新说明 Markdown → RichTextBox 轻量排版
├─ AboutForm.cs      关于对话框：版本、运行环境、目录、诊断复制、链接、检查更新入口
├─ AppDiagnostics.cs 运行环境/诊断文本（系统、.NET、WPS 注册表、目录；不建 COM）
├─ AppInfo.cs      名称、版本与仓库地址
└─ AppSettings.cs  配置读写（%LOCALAPPDATA%\DocxPrint\settings.json；SchemaVersion=2、打印机配置档、迁移备份）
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

1. WPS 的 COM 对象（文字 `KWPS.Application`、表格 `KET.Application`）只能在 STA 线程上使用。`Task.Run` 使用 MTA 线程池，
   在其中创建 COM 实例会抛出异常，因此引擎显式创建 STA 线程。
2. UI 线程不执行阻塞操作：不调用 COM、不查询打印机状态、不读写大文件。
   打印机状态探测放在 `Task.Run` 中，完成后经 `PostToUi()` 回到 UI 线程。
3. 取消操作表示“不再提交新任务”，已经送出的作业不撤销。日常设置了间隔时，取消会在等待间隔/下次提交前生效，尚未送出的份数不再提交并在行上说明已送出多少份；未设间隔和封面模式仍在文件边界生效，以免在同一份中间停下。

## 多实例（2026-12-21）

- 用户明确要求移除整个禁止多开逻辑：`Program.Main` 不再创建 `Local\DocxPrint.SingleInstance` Mutex，也不再弹“已经在运行”提示；直接进入正常启动。`--selftest` / `--apply-update` 分支仍在界面启动前执行，`UpdateInstaller` 的旧进程等待逻辑不变。
- 多个主程序实例各自有文件列表、打印任务和取消令牌；共享同一份 `%LOCALAPPDATA%\DocxPrint` 配置/日志目录及本机打印队列，后保存的设置会覆盖先保存的值。不要重新引入单实例互斥或重复启动提示。
- 验证：同一 Release exe 连续启动两个实例（各自带不同启动文件），两个进程都保持运行且分别有主窗口；旧版第二个实例会弹“已经在运行”并退出。关闭实例后恢复测试前配置。`Program` 中已无 Mutex/SingleInstance 引用。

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
**本程序启动的** `wps.exe`（Word）或 `et.exe`（表格）进程，使 COM 调用抛出异常，随后重建/重试该文档。

仅在实例由本程序创建时执行（启动时依据 `Documents.Count == 0` 判断）。
若连接的是用户正在使用的 WPS 实例，看门狗不会终止进程，只记录日志。
表格每个文件单独只读打开、直接打印后关闭，只杀本轮新增的 `et.exe` PID，不退出用户已有的表格实例。

## 清空队列的权限

`PRINTER_CONTROL_PURGE` 属于打印机级操作，需要管理员权限（实测普通权限一律返回 5）。
实现策略为：先尝试 PURGE，失败后逐条调用 `SetJob(JOB_CONTROL_CANCEL)`，
可取消当前用户提交的作业，其余作业失败并如实报告。

## 封面/内容分打（皮内打印）

队列级打印模式：日常整份 / 封面内容分打 / 封皮按页分打（默认日常）。历史设计记录见 `docs/design/cover-content-print.md`（UI 描述为当时设计，规则仍有效；当前 UI 见上节），要点：

- UI：顶部「打印设置」组里「打印方式」单选三选一（日常 / 封面内容分打 / 封皮按页分打），参数和提示固定在同一行/下一行；共享同一队列；`AppSettings` 保存 `CoverCopies` / `ContentCopies` 及 `PrintMode`。
- **模式记忆**：`AppSettings.PrintMode`（默认 0 日常）在启动时恢复（`Math.Clamp(0,2)`）；切换模式时立即保存（异常退出不丢），`SaveSettings` 也保存；启动日志记录当前模式；旧配置无字段时回落日常。`AppSettingsTests` 覆盖默认值/JSON 往返/旧配置回落。
- 规则：`PrintPlanBuilder`（`src/PrintPlan.cs`，纯逻辑）把 `PrintRule.Cover(P,N)` 编译成 `PrintSegment[]`：
  `P > N` → `[第1页 × (P-N), 全部 × N]`；`P == N` → `[全部 × N]`；`P < N`、1 页文档 `P > N` 报错。
- 引擎：每个任务先打开文档取页数 → 解析计划 → 两段连续 `PrintOut` → 最后等一次队列；停止只在文件边界生效；部分送出标失败、不自动重打整行；`--selftest` 的页码范围也走同一 `PageRange`。
- **WPS 坑**：`PrintOut` 第 9 参 `Pages` 不生效；必须 `Range=3` + `From`/`To` 才能只打某几页（`MapPageRange`）。
- 封面模式日志/tooltip：`封皮 P + 内容 N×(L-1) = 实际页数`；列表页数列仍是逻辑页数。
- 测试：`tests/DocxPrint.Tests/PrintPlanTests.cs`；Phase 0 实测记录见设计文档 6.4；真实打印机单面物理顺序仍需真机验证（Xerox 离线时不得拿 priPrinter/PDF 冒充）。

## 封面/内容分打：封皮 + 内容两个文件（2026-12-24）

**需求契约**：用户要沿用原模式的实物顺序（6 皮 3 内 = 封,封,封,封,内,封,内,封,内），输入是恰好一个封皮文件 + 一个内容文件。文件名带「封皮」「报验」「报审」的认作封皮（并兼容「封面」/`cover`）；P、N 仍要求 ≥1 且 `P >= N`，两个文件各自整份打印（封皮文件可多页、内容文件可多页，不按页拆分），需单面。

**纯逻辑（`PrintPlan.cs`）**

- `CoverInputSource { SameDocument=0, TwoFiles=1 }` 保存于 `AppSettings.CoverSource`（默认 0，旧配置缺省回退同一文档；切换即存）。`CoverFilePairer.Pair(a,b,swapped)`：先按封皮关键词、再按内容关键词反推，仍不确定按列表顺序（第 1 个封皮）；`Basis` 标记识别/顺序/手动互换。`IsCoverFileName` 关键词 `封皮/报验/封面/cover`（忽略大小写），`IsContentFileName` `内容/正文/内文/content/body`；同名两文件拒绝。
- `CoverPairPlanBuilder.Build(P,N)` 校验并生成 `CoverPairStep[]`（`Role` + `Copies`）：先补 `P-N` 份封皮，再 `N` 次 `[封皮×1, 内容×1]`，相邻同角色合并。6 皮 3 内 → `封皮×4, 内容×1, 封皮×1, 内容×1, 封皮×1, 内容×1` = 实物 `封,封,封,封,内,封,内,封,内`；4 皮 3 内 → `封皮×2, 内容×1, 封皮×1, 内容×1, 封皮×1, 内容×1`；3 皮 3 内交替。`PhysicalPages = P×封皮页数 + N×内容页数`。

**UI（`MainForm`）**

- 参数行：`来源 [同一文档 / 两个文件]` ComboBox、`封皮 [P] 份`、`内容 [N] 份`、`互换` 按钮（仅双文件模式可见；`_dualSwap` 仅当前批有效，列表变动/清空/来源切换复位）。为保 880×520：来源宽 `Sc(80)`，互换 `AutoSizeMode=GrowAndShrink`（约 54px），整行仍放得下。
- 双文件时列表行前加角色前缀 `封皮｜` / `内容｜`；其他模式恢复纯文件名。提示行实时显示 `已配对：封皮文件（封皮）×P、内容文件（内容）×N；输出：先补 (P−N) 张封皮，再（封皮 → 内容）×N；请使用单面打印。`；列表不是恰好 2 个 Word、无法配对或 `P<N` 时提示红字，开始打印前弹框拒绝。
- 默认沿用同一文档；选择来源、切换模式或互换后调用 `RefreshCoverFileUi()` 统一刷新徽标、按钮与提示。`StartPrintingAsync` 对双文件校验并创建 `CoverPairJob`（两行索引、`CoverPairPlan`）；对“打印选中项”也可用选中的恰好两个 Word（`_dualSwap` 只在列表恰好 2 个时生效）。
- 日志：开始 `开始打印 1 组（2 个文件）→ 打印机（封面/内容双文件：…（封皮）×6、…（内容）×3；先补 3 张封皮，再（封皮 → 内容）×3）`；完成 `DualCoverPlanNote` 分别写 `封皮 6 份 × 1 页 = 6 页`、`内容 3 份 × 4 页 = 12 页`。成功两行 Done（summary ok=2）→ 自动清空；失败/取消/队列超时告警不清空。

**引擎（`PrintEngine.cs`）**

- `RunAsync(..., CoverPairJob? coverPair = null)` / `RunCore` 专用分支：`EnsureWordApp` 一次，打开两个 `WordDocSlot`（各自 `ComputeStatistics(2)` 页数；≤0 则失败），报告两行 `Printing`；按 `Plan.Steps` 顺序对对应文档 `PrintOut(..., Copies=step.Copies, Collate=true)`。**步间节流（2026-12-24 真机卡死修复）**：每个中间步骤 `PrintOut` 后默认 `WaitDrain` 等本机队列清空，再用 `SleepMilliseconds(opt.CoverPairStepIntervalMs)` 等步间隔（默认 1000ms，可设 0）才送下一步；进度显示 `间隔等待 1s…`；最后一步后再做最终 `WaitDrain`。`CoverPairWaitDrainEachStep=false` 仅供调试（跳过中间 WaitDrain，仍等待步间隔）。`SleepMilliseconds` 每 ≤50ms 检查取消并 `watchdog.Beat()`。每步重试/看门狗与现有 Word 路径一致（WPS 重启后两文档重开）；重试失败时 `CloseSlots` + WaitDrain，标记两行 Failed 并写已送封皮/内容份数。
- **停止语义修正**：`WaitDrain` 遇取消仍返回 true（通用 helper 未改），但双文件分支在中间步等待/间隔/最终等待后都检查 `ct.IsCancellationRequested`：在等队列或步间隔时停止 → 两行 Failed，消息写明 `已送达封皮 x/P、内容 y/N，后续未送；已送出作业仍会打印；请检查队列后手动补打`；最终队列等待时停止 → 两行 Failed `全部步骤已送出但未确认队列清空`。只有队列确认清空且未取消才 Done/ok=2/自动清空。此前真机测试在 09:17:06 / 09:18:51 点停止却记成功并自动清空，就是误用了 `WaitDrain` 的取消返回值。
- 两文件同时打开可保持连续 `PrintOut` 的队列顺序；`Collate=true` 让多份封皮各自完整（多页封皮按套，不按页分组）。`PrintSummary` 按两行计（成功 2 / 失败 2 / 跳过 2），与 `_runTotal=2`、`_runDone`、自动清空条件一致。

**验证**

- `tests/DocxPrint.Tests/CoverPairTests.cs`：6/3、4/3、3/3、6/1 顺序与合并步骤；`P<N`/0/负数拒绝；`PhysicalPages`；`封皮/报验/报审/封面/内容/正文` 关键词、反推、列表顺序、手动互换、同名拒绝、大小写；`AppSettings.CoverSource` 默认 0；`CoverPairStepIntervalMs` 默认 1000 / `CoverPairWaitDrainEachStep` 默认 true 及自定义往返。`dotnet build -c Release -warnaserror` 0 警告，`dotnet test -c Release` 全部通过（数量以实际输出为准）。
- **真实 WPS + priPrinter（未节流时）**（`out/DualProbe`，不入库）：封皮 `【封皮】测试.docx` 1 页、内容 `内容测试.docx` 4 页；交换参数顺序仍识别正确；`DualProbe priPrinter 内容测试.docx 【封皮】测试.docx 6 3` 输出 `plan: 封皮×4 | 内容×1 | 封皮×1 | 内容×1 | 封皮×1 | 内容×1`，`DONE ok=2 failed=0 skipped=0 elapsed=5.93s`，两行页数 1/4；`priPrinter Files` 新作业生成顺序（毫秒时间戳）为 `封皮→内容→封皮→内容→封皮→内容`，与计划步骤一致。2 皮 1 内另测 `plan: 封皮×2 | 内容×1` 成功。
- **步间隔 1000ms + 每步等队列（节流后实测）**：`DualProbe ... 6 3` 进度在每一步后显示 `间隔等待 1s…`，时间点约 1.77s→2.78s、3.40s→4.41s、4.84s→5.85s、6.43s→7.43s、7.89s→8.90s，`DONE ok=2 failed=0 skipped=0 elapsed=11.85s`；2 皮 1 内 `elapsed=5.92s`（含一次 1s 间隔与最终 2.5s 队列宽限）。WPS 实际卡死测试未重跑；真机旧固件卡顿原因按“每步等队列+1s”处理。
- **停止修正实测**：`DualProbe ... 6 3 swap cancel=4000` → 约 4.08s 时两行 Failed，消息 `已请求停止：双文件分套已送封皮 4/6 份、内容 1/3 份，后续未送…`，`ok=0 failed=2 skipped=0`；`cancel=9500`（最后一步已送出、在最终队列等待时停止）→ 约 9.56s 两行 Failed「全部步骤已送出，但未确认本机队列清空…」，`ok=0 failed=2`；不再把中途/最终等待取消记成功或自动清空。真实 GUI 设置页经 CUA 打开验证：新增两项显示默认 `1000` / 勾选，点「确定」后 `settings.json` 持久化 `CoverPairStepIntervalMs=1000`、`CoverPairWaitDrainEachStep=true`，运行日志记录 `双文件每步间隔 1000ms（每步等队列 开）`；`docs/screenshot-settings.png` 已更新（576×719）。`OpenSettings` ↔ `MainForm` 已接入两项读取与保存（`PrintOptions` 传入引擎）。
- **失败分支**：`DualProbe` 用不存在的内容路径 → 两行 Failed（`文档打开失败。`），summary `ok=0 failed=2 skipped=0`，无异常。
- **真实 GUI**：880×520 与 1000×700 截图检查行徽标、来源下拉、互换、提示行；CUA 点「互换」验证角色/提示/日志互换，再点恢复；真实界面在 priPrinter 上跑 6/3 全流程，日志 `[2] 【封皮】测试.docx：完成（封皮 6 份 × 1 页 = 6 页）`、`[1] 内容测试.docx：完成（内容 3 份 × 4 页 = 12 页）`、`[完成] 成功 2，失败 0，跳过 0，用时 5.9s`、`全部打印完成，已自动清空列表（2 个文件）…`；列表清空后提示变为待配对且互换按钮禁用。截图 `docs/screenshot-cover-files.png`（真实 HP 状态；测试文档不实际出纸）。测试后已恢复用户设置（原 6 皮 3 内 / 同一文档默认）。
- **未验证**：真实物理出纸顺序（priPrinter 仅验证作业提交顺序与页数；旧模式已说明虚拟打印不等于真机物理顺序）；节流后未再上真机打印，仅以 priPrinter 验证节拍和取消语义；WPS 真机卡死是否完全消失需实机复测。

## 封面/内容输出顺序模板（2026-12-24）

**动机**：用户又给出新规则 `6皮3内 = 皮皮皮内皮皮内皮内`（前 N 个内之间按 3-2-1 分配封皮），不能再为每种顺序写死一个 `PrintPlanBuilder` 分支。做法是把「皮/内」序列作为数据模板编译成现有 `CoverPairStep[]`；引擎本来就能执行任意步骤列表，因此打印/步间隔/取消/日志/自动清空引擎零改动，只加解析器、设置持久化、UI 与模板管理器。

**解析与校验（`PrintPlan.cs`）**

- `CoverSequenceTemplate { Id, Name, Pattern }`；`AppSettings.CoverSequenceTemplates` 默认预置一条 `{ Id="builtin-6c3n-321", Name="6皮3内（3-2-1）", Pattern="皮皮皮内皮皮内皮内" }`，`CoverSequenceTemplateId=""` 默认仍走旧规则；`CoverSequenceParser.Parse(pattern,out error)` 返回 `CoverPairPlan`（`ExtraCoverCopies=0`，任意 `Steps`）。
- 角色：`皮/封/C/c` 各算 1 份封皮，`内/N/n` 各算 1 份内容（逐字符解析；不要把「封皮」当原子别名，否则与 `皮皮` 序列歧义）。语法：`皮3`、`皮×3`、`皮*3`、`(皮内)×3`/`(皮内)3` 分组；支持嵌套（≤16 层）；全角括号/数字/`＊`/`ｘＸ` 归一化；空格、`，,、；;` 忽略。次数 1–999；份数各 1–999；展开总单位 ≤1998。空模板、非法字符、括号未闭合/多余、空分组、`×` 后无数字、次数 0 或超 999、总量超限均返回中文错误；Parser 不做 P/N 约束，自定义模板允许 P<N。相邻同角色合并为一步 `CoverPairStep`。
- 新规则验证：`皮皮皮内皮皮内皮内` 与 `皮3 内 皮2 内 皮 内`、`皮×3、内、皮×2、内、皮、内`、全角数字均编译为 `[皮×3,内×1,皮×2,内×1,皮×1,内×1]`；`DescribeSteps` = `皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1`。旧规则模板 `皮皮皮皮内皮内皮内` 编译 Steps 与 `CoverPairPlanBuilder.Build(6,3)` 完全一致，保证默认行为不退化。`CoverPairPlanBuilder` 保留为默认规则专用。

**主界面（`MainForm`）**

- 提示行改成 2 列 TableLayout：左 `_lblModeHint`（填充、AutoEllipsis），右 `LinkLabel _lnkCoverSequence`（`顺序：默认规则 ▾` 或 `顺序：模板名 ▾`，仅 `封面/内容分打` 可见（同一文档或两个文件；其他模式隐藏，不占列宽、不增加顶部高度））。点击弹 `ContextMenuStrip`：默认规则（先补后交替）、每条有效模板（无效模板禁用并提示）、`管理顺序模板…`。选择即写 `CoverSequenceTemplateId` 并 `Save()`，写日志 `双文件输出顺序：…`；在设置页或模板管理器修改模板后 `NormalizeCoverSequenceState()` 回退失效选中。
- 选中有效自定义模板时：隐藏 `封皮 [P] 份` / `内容 [N] 份` 六个计数控件（保留 `来源` 与 `互换`），份数改由模板统计；提示行显示 `已配对：皮×3 → 内×1 → …；请使用单面打印。`（短文本保证 880 宽度完整显示；完整模板/份数/统计在 LinkLabel tooltip），链接文本 `顺序：模板名 ▾`。无模板时恢复旧 P/N 控件与旧提示/旧校验（P≥N）。`StartPrintingAsync` 对自定义模板重新 Parse 并直接建 `CoverPairJob`，不再用数值 P/N；日志写 `顺序模板「名称」：…` 步骤。`DualCoverPlanNote` 使用 plan 的 CoverCopies/ContentCopies/页数，所以日志、页数、自动清空均自动正确。
- 布局验证：880×520 与 1000×700 的自定义 3-2-1 截图；链接与模板步骤在 880 下完整显示；同文档模式 880 宽度下链接隐藏、P/N 控件与提示全宽显示。截图 `docs/screenshot-cover-files.png`（3-2-1 选中）更新。

**设置与模板管理**

- `SettingsForm`（ClientSize 560×800）在「打印与队列」组新增 `顺序模板` 行，按钮 `编辑顺序模板…`；SettingsForm 只持有模板克隆，打开 `CoverSequenceManagerForm` 后更新工作副本，点「确定」由 MainForm 写回 `CoverSequenceTemplates`/`CoverSequenceTemplateId` 并保存；取消设置不写回；「恢复默认」把模板还原为默认预置列表。设置保存日志追加模板条数与当前模板。
- `CoverSequenceManagerForm`（640×470）：左侧列表 + 新建/删除，右侧名称、顺序、预览；名称 1–32 字且唯一（去首尾空白、忽略大小写）；顺序 TextBox MaxLength 1000；拖动编辑实时更新 `CoverSequenceParser` 预览：绿色为合法步骤/份数，红色为解析错误或名称问题；点「确定」逐条校验后关闭并返回克隆列表；取消丢弃。新建默认 `皮内皮内`（2皮2内），名称 `新顺序`/`新顺序 2` 递增。离屏 WinForms 冒烟验证了默认预览、改为 `皮3 内 皮2 内 皮 内` 后预览仍正确、非法 `皮A内` 红字报错定位第 2 字符、新建后的名称/预览、设置页按钮与布局；截图 `docs/screenshot-settings.png`、`docs/screenshot-sequence-templates.png`。
- 主界面 `管理顺序模板…` 直接打开同一个管理器；确定后写回并保存配置与刷新链接/提示。

**验证记录**

- `tests/DocxPrint.Tests/CoverSequenceTests.cs`：新规则 3-2-1、简写/`×`/`*`/全角/分隔符等价、`(C2 N)×3` 与 `(皮2内)3`、别名/相邻合并、旧规则 Steps 与默认 Builder 一致、999 上限/超限、14 类非法输入、AppSettings 默认预置与 Id 空、JSON 往返；`dotnet build -c Release -warnaserror` 0 警告，`dotnet test -c Release` 253 通过（含旧 227+原有）。
- **真实 WPS + priPrinter**：`DualProbe ... 6 3 pattern=皮皮皮内皮皮内皮内` 输出 `plan: 封皮×3 | 内容×1 | 封皮×2 | 内容×1 | 封皮×1 | 内容×1`，两行页数 1/4，`DONE ok=2 failed=0 skipped=0 elapsed=11.80s`，每步间仍有 `间隔等待 1s…`；说明自定义模板实际通过双文件引擎交替打印，节流/汇总正常。测试后已关闭本轮 priPrinter。
- **离屏窗体冒烟（STA）**：`SettingsForm` 560×800 布局正常、顺序模板按钮可见；`CoverSequenceManagerForm` 初始/编辑/非法预览正确；`MainForm` 离屏 Show 后 `顺序：6皮3内（3-2-1） ▾` 可见、P/N 六控件不可见；切默认规则后 P/N 六控件可见、链接 `顺序：默认规则 ▾`；菜单项 `默认规则（先补后交替）/6皮3内（3-2-1）/管理顺序模板…`，点击预设后再次隐藏 P/N 并写回 `builtin-6c3n-321`；同文档模式链接隐藏且 P/N 可见。
+- **MainForm 端到端（离屏 + priPrinter）**：按真实界面路径加载两个测试文档，选 `priPrinter` + 来源两个文件 + 模板 `6皮3内（3-2-1）`，通过 `StartPrintingAsync` 实跑；日志 `开始打印 1 组 …顺序模板「6皮3内（3-2-1）」：皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1；每步等队列清空，步间隔 1000ms`、两行完成（封皮 6×1=6 页、内容 3×4=12 页）、`成功 2，失败 0，跳过 0，用时 11.6s`、`全部打印完成，已自动清空列表（2 个文件）`；结束后列表项为 0。冒烟需先安装 `WindowsFormsSynchronizationContext`（否则 `Progress<T>` 回线程池会触发 `ListView.EnsureVisible` 的测试宿主竞态；正常消息循环不会）。因桌面会话锁定（CUA SESSION_LOCKED），未做真实鼠标点击的桌面截图；改用离屏 WinForms + PrintWindow 截图验证。
- **未验证**：真实 HP 打印（当时打印机自身仍异常，且用户环境未解锁），模板只跑过 priPrinter；模板语法不涉及页级规则（如封皮页/内容页交错，仍不支持）。

### 同文档顺序模板与「报审」关键词（2026-12-24 晚）

- **顺序模板扩展到同一文档**：「封面/内容分打」现在无论来源 `同一文档` 还是 `两个文件` 都在提示行右侧显示 `顺序：… ▾`，共享 `CoverSequenceTemplates`/`CoverSequenceTemplateId`。同一文档语义：`皮` = 第 1 页（封皮）一份，`内` = 第 2 页到末页（内容）一份；`内` 是页范围而不是整份文档，`皮` 只打第 1 页（不再把整份文档重复）。默认规则（不选模板）完全不变（旧 `PrintRule.Cover`）。选中模板时两种来源都隐藏 P/N 六控件；无模板的同文档仍显示 P/N、P≥N 校验。语义/提示：`已选/顺序：皮×3 → …（皮=第 1 页，内=第 2 页起；文档至少 2 页）`。
- **引擎**：`PrintEngine.RunAsync(..., CoverPairJob? coverPair = null, CoverPairPlan? coverPageSequence = null)`；同文档模板走 Word 任务内的专用分支：打开一次、`pages<2` 直接 Failed 并说明（不送印）；按 Steps 用 `PageRange.Exact(1,1)`（皮）或 `PageRange.Exact(2,pages)`（内），`PrintOut(... Copies=step.Copies, Collate=true)`；每步默认 `WaitDrain` + `SleepMilliseconds(CoverPairStepIntervalMs)`，使用同一设置 `CoverPairStepIntervalMs`/`CoverPairWaitDrainEachStep`（设置界面改名「顺序模板每步间隔」「顺序模板每步先等队列清空」）；段间/最终等待的取消语义与双文件版一致（`seqDrained` + ct 检查，Failed 不自动清空）；`报审` 关键词由 `CoverFilePairer.CoverKeywords` 添加，含 `报审` 的文件名（无论顺序）认作封皮。
- **完成日志**：`CoverTemplatePlanNote` = `封皮 {P}×1 + 内容 {N}×{L−1} = {P+N×(L−1)} 页`；`OnJobUpdate` 顺序 `DualCoverPlanNote → CoverTemplatePlanNote → CoverPlanNote`。`_runCoverPageSequence` 仅本轮有效，`rule=null`、不触发日常/旧封面说明。
- **验证**：Debug/Release 构建 0 警告；`dotnet test -c Release` 253 通过（CoverPairTests 增加「报审」两种顺序/带括号样例；CoverSequenceTests 仍覆盖解析）。`FlowSmoke`（离屏 MainForm + priPrinter，实际操作 `StartPrintingAsync`）：4 页同文档 `同一文档测试-封面内容.docx`，选来源同一文档 + 模板 6皮3内（3-2-1）→ 日志 `开始打印 1 个文件 … 顺序模板「6皮3内（3-2-1）」：皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1；皮=第 1 页、内=第 2 页起；每步等队列清空，步间隔 1000ms`，`完成（封皮 6×1 + 内容 3×3 = 15 页）`，`成功 1，失败 0，跳过 0，用时 12.1s`，列表自动清空；1 页同文档用同一模板 → Failed「文档只有 1 页，无法按同文档顺序模板区分封皮（第 1 页）和内容（第 2 页起）；至少需要 2 页。」，弹「有 1 份失败」完成框，不自动清空（冒烟未操作该模态框，确认日志后清理）。两文件模板回归仍通过（`DualProbe` 和 MainForm 端到端）。真实 HP 仍未验证（打印机环境问题）。

## 外部工具配置化（P0，2026-12-25 凌晨）

**动机**：把 WPS / PDF-XChange 的 ProgID、进程名、可执行路径从打印引擎/对话框里的字面量搬到可保存的配置；仍保留开箱即用的自动检测。

- 新增 `src/ExternalTools.cs`：`ExternalToolSettings`（5 个覆盖字段）与只读 `ExternalTools.ProbeWord/ProbeSpreadsheet/ProbePdf`、`Resolve*`、`WordDisplayName/SpreadsheetDisplayName`。自动顺序：
  - Word：`KWPS.Application` → `Word.Application` → 都未注册时返回 `KWPS.Application`（启动时明确报缺组件）；进程名 `wps` / `WINWORD`。
  - 表格：`KET.Application` → `Excel.Application` → 两者都无则 `KET.Application`；进程名 `et` / `EXCEL`。自定义 ProgID 可另填进程名。
  - PDF：`PdfXChangeCli.FindEditorPath(opt.PdfEditorPath)`；非空覆盖时只接受存在的完整文件（不静默回退自动检测），空则走原有 `.pdf` UserChoice → App Paths → 常见安装目录。
- `AppSettings` 新增 `ExternalWordProgId` / `ExternalWordProcessName` / `ExternalSpreadsheetProgId` / `ExternalSpreadsheetProcessName` / `ExternalPdfEditorPath`（均默认空=自动；旧配置兼容）。`PrintOptions` 末尾追加 5 个可选参数，`MainForm.StartPrintingAsync` 原样传入 `_cfg`，`RunCore`/`RunSpreadsheetTask`/`RunPdfTask` 解析使用。
- 引擎参数化：`CreateApp(progId,out)`、`RestartApp(app,progId,processName)`、`SnapshotProcessPids(wordProcess)`（Word 路径不再写死 `"wps"`）；`RunSpreadsheetTask` 的 ProgID/进程名/错误文案通过 resolution；`WpsSpreadsheetPrint.TryGetActivePrinter(printer, progId, …)` 对 `Excel.Application` 生成「打印机名 on NeXX:」，其他仍「打印机名 在 NeXX:」（旧 2 参重载仍保留给旧测试）。`PdfXChangeCli.FindEditorPath(string? overridePath=null)`。`AppDiagnostics.WpsText` 改为按解析的 Word ProgID 报告（WPS 仍显示版本，Word 仅已注册/未注册）。
- UI：`ExternalToolsForm`（640×500）三块：Word（ProgID/进程名/检测状态）、表格（同）、PDF-XChange 路径（文本框+浏览…）；`检测当前`/`全部恢复自动`/确定/取消。检测只读注册表与文件，不启动 WPS/Word/PDF。手动覆盖不可用时红字提示，确定时仍不可用则 Yes/No 二次确认，允许保存但不能自动清空错值。`SettingsForm` 在「打印与队列」增加「外部工具…」行（ClientSize 560×860），只暂存 work copy，点确定才由 MainForm `ApplyTo(_cfg)` 保存并记录外部工具检测状态日志；取消不写回；恢复默认清空覆盖。
- 测试：`tests/DocxPrint.Tests/ExternalToolsTests.cs`（覆盖与 From/Apply 去空格/去引号、ProgID→进程名映射、显式进程名、PDF 覆盖存在的临时文件与不存在路径、ProbeWord 与实际注册表一致、JSON 往返）；`dotnet test` 共 266 项通过，Debug/Release 0 警告。离屏 STA 冒烟：SettingsForm 560×860 正常、外部工具按钮可见；ExternalToolsForm 自动检测 KWPS/KET、PDF 路径存在、填入不存在路径后状态 `不可用 · C:\不存在\PDFXEdit.exe` 红字；截图 `docs/screenshot-external-tools.png`、`docs/screenshot-settings.png`。默认 WPS/PDF-XChange 引擎路径与 253 项旧测试保持通过。
- **真机外链回归（FlowSmoke + priPrinter，显式覆盖值）**：Word 两文件 `6皮3内（3-2-1）`（`ExternalWordProgId=KWPS.Application`、进程 `wps`）→ 成功 2、失败 0、用时 11.8s、自动清空；表格 `sample.xlsx`（`ExternalSpreadsheetProgId=KET.Application`、进程 `et`，程序会自动解析成 WPS）→ 完成 1 个工作表、成功 1、用时 2.8s；PDF `sample.pdf`（`ExternalPdfEditorPath=D:\Program Files\PDFEditor\PDFXEdit.exe`）→ 完成 3 页、成功 1、用时 5.1s。说明配置值确实进入引擎并被三种后端实际使用。
- **未验证/限制**：Microsoft Word / Excel 后端在本机未实测（仅解析、映射、代码走同 COM 接口）；Excel 的 ActivePrinter `on NeXX:` 与 WPS 的别名差异按 VBA 习惯实现，需真机确认；PDF 仅支持 PDF-XChange Editor 兼容命令行，不是任意 PDF 软件通用后端；Office 安装/激活/弹窗问题仍需人工排查。

## 设置版本、迁移与导入导出（P1a，2026-12-25 凌晨）

- `AppSettings.SchemaVersion`（`CurrentSchemaVersion=1`，默认 0 表示旧/未保存版本）；`Load()` 对旧版先 `File.Copy` 到 `settings.json.v<旧版本>-yyyyMMdd-HHmmss.bak`，`NormalizeForUse()`（补 null 字符串/集合、去 null 模板），设置当前版本并 `Save()`；`LastLoadNotice`（`[JsonIgnore]` 静态）记录迁移/损坏提示，`MainForm` 构造时捕获 `_loadNotice`、`Shown` 写启动日志。JSON 解析异常/null 时备份 `settings.json.corrupt-时间.bak`，回退默认 `AppSettings{SchemaVersion=Current}`，不阻止启动；比当前新的版本照常加载但给出提示。`Save()` 强制写当前版本。
- 新增 `SettingsTransfer`：`Clone`（JSON 深拷贝 + 规范化）、`Serialize`、`Parse`（必须 JSON 对象且非空、拒绝 SchemaVersion > 当前、旧版本补当前）、`Export`、`ImportFile`、`InstallToFile`（若目标存在先复制 `.before-import-yyyyMMdd-HHmmss.bak`，再写 tmp + `File.Replace/Move` 原子替换）。这些方法不启动外部程序、不修改除指定目标以外的文件。 
- `SettingsForm`（560×930）在「日志与配置」新增「配置导入导出」行：`导出全部设置…`（以 `SettingsTransfer.Clone(_baseForExport)` 为基底，套用本页控件/模板/外部工具工作副本后导出为带缩进 JSON，含尚未保存的修改）；`导入设置文件…`（OpenFileDialog → `Parse` 校验 → Yes/No 二次确认 → `InstallToFile` 覆盖用户 `settings.json` → 提示重启 → 以 `Cancel` 关闭设置框，避免 `MainForm.OpenSettings` 用旧控件值覆盖导入结果）。导入重启生效是明确取舍（比在运行中重建 MainForm/打印队列状态安全）。
- 测试：`SettingsTransferTests.cs`（旧 JSON 无版本→当前版本、null 规范化、空/非对象/坏 JSON/更高版本拒绝、导出/导入往返全部关键字段、安装前备份+原子替换+无 tmp 残留、Clone 深拷贝独立性）；总测试 **275** 通过，Debug/Release 0 警告。实际设置文件从无版本迁移到 SchemaVersion=1，目录中产生 `settings.json.v0-20261225-001453.bak`。离屏 STA 冒烟：SettingsForm 560×930 布局完整、外部工具/导入导出按钮可见。真实导入/导出文件对话框由代码路径与 `SettingsTransfer` 单测覆盖，未做真实桌面点击（会话锁定/无人工操作）。
- 限制/未完成（继续在后续轮）：设置页目前仍为长页未改 TabControl；更多时间/重试参数与按打印机配置档尚未接入；导入需重启；损坏恢复仅兜底默认值不尝试部分修复。

## 设置分页与高级调度（P1b 部分，2026-12-25）

- `SettingsForm` 由 560×930 长页改为 **560×700 三页 TabControl**：`打印与队列`（原队列/卡死/步间隔/顺序模板/外部工具）、`日志 · 更新 · 配置`（日志保留、配置导入导出、目录说明、更新开关）、`高级调度`（新增 4 个参数）。每页用 `TableLayoutPanel` + GroupBox 垂直 AutoSize，TabPage AutoScroll；footer/status/intro 仍在 Tab 外固定。`Group` 控件按页添加，Tab 不再把所有内容一次堆高。截图 `settings-seq-tab1/2/3.png`、`docs/screenshot-settings.png` 为 tab1（576×739）；UiSmoke 断言 Settings client=560×700 且按钮可见。
- 新增 `AppSettings` + `PrintOptions` 参数：`QueueGraceMs=2500`、`QueuePollMs=250`、`StatusRefreshSec=10`、`UpdateCheckIntervalMin=30`。`WaitDrain(..., graceMs, pollMs)` 用 `Math.Clamp` 后作为空窗宽限/轮询睡眠；全部 11 处调用传 `opt.QueueGraceMs/QueuePollMs`（Word/模板/PDF/表格/分套路径）。MainForm 构造的 `_updateTimer`/`_statusTimer` 初值从配置读取；`OpenSettings` 复制四个新字段、`ApplyTimerIntervals()` 重设定时器 Interval（`Clamp` 5–1440 分 / 3–3600 秒），日志追加 `高级调度：…`。`SettingsForm` Reset/ApplyDialog/属性同步新字段。
- 测试：`SettingsTransferTests.AdvancedSchedulingDefaults_AndRoundTrip` 检查默认值、`PrintOptions` 默认值、JSON 往返；总测试 **276** 通过，Debug 构建 0 警告。三页截图均正常显示（无截断）；恢复默认会包含新字段默认值。说明：`PrintAttempts`/失败重试次数/300ms 等其余魔数尚未配置化（后续）；**按打印机配置档尚未实现**（下一轮）。

## 按打印机配置档（P1c，2026-12-25）

- 新增 `PrinterProfile`（`TimeoutSec`/`HangSeconds`/`CoverPairStepIntervalMs`/`CoverPairWaitDrainEachStep`/`QueueGraceMs`/`QueuePollMs`）与 `AppSettings.PrinterProfiles`（按打印机名；`NormalizeForUse` 重建 `OrdinalIgnoreCase` 字典并去除空键）。`SchemaVersion` 升到 **2**（旧 v1 自动备份 `.v1-时间.bak` 再迁移；v0→v2 同样兼容）。新增 `AppSettings.ResolveTuning(printerName)`：有配置档用档、否则用全局调度字段；`MainForm.ResolvePrinterTuning` 委托它。
- `SettingsForm(AppSettings cfg, string? activePrinterName = null)` 增加可选参数（MainForm 传 `Selected?.Name`；UiSmoke/旧调用仍可 1 参）。构造时若活跃打印机有配置档，则读取它的 6 个调度值并把「按打印机专属配置」复选框置勾；否则显示全局值。高级调度页新增 group「按打印机专属配置」，一个复选框（文案含当前打印机名；无选中打印机时禁用）。切换勾选：勾上时若已有档则载入该档，否则保留当前控件值作为新档草稿；取消时从 `_baseForExport` 的全局值恢复控件。`ApplyTuningTo(AppSettings)`（public）在勾上时写 `PrinterProfiles[activePrinter]` 且保持全局调度值不变，取消时移除该打印机配置档并把对话框值写回全局；同时复制全部 profiles。`ApplyDialogValuesTo` 导出快照也走 `ApplyTuningTo`；重置默认会清空 profiles 并取消勾选。`MainForm.OpenSettings` 不再逐项赋 tuning 字段，而是 `dlg.ApplyTuningTo(_cfg)`，再保存并记录「打印机专属配置：… 已启用/未启用」。
- 开始打印：`StartPrintingAsync` 用 `ResolvePrinterTuning(printer.Name)` 得到 `effectiveTimeoutSec` / `effectiveHangSec` / `effectiveStepIntervalMs` / `effectiveWaitDrain` / `effectiveQueueGraceMs` / `effectiveQueuePollMs`（均按原范围 `Math.Clamp`），供 `PrintOptions`、交互式打印机超时提示、顺序模板开始日志使用；其他打印机/没配置档的打印机仍用全局字段。profile 不改变状态刷新/更新间隔等全局值。
- 测试：`SettingsTransferTests.PrinterProfiles_OverrideGlobalTuningPerPrinter_AndRoundTrip`（大小写不敏感匹配、无档回退全局、JSON 往返）、`Clone_IsDeepForPrinterProfiles`。总测试 **278** 通过。UiSmoke 离屏实测：`SettingsForm(cfg,"HP Test")` 显示 checked=True/timeout=300；`ApplyTuningTo` 后全局 timeout 仍 180、profile timeout=300/step=1200/grace=1500/waitDrain=False；取消勾选后控件恢复全局 180，`ApplyTuningTo` 删除 HP Test 档、全局 hang=100。三页截图与 `docs/screenshot-settings-advanced.png` 更新。真机出纸/真实 HP profile 未测（沿用原打印机环境问题）。
- **仍未完成**：重试次数、失败后等待等剩余魔数配置化；P2（打印链路诊断、部分失败补打、批量配对、规则预览）及最终整体验收。

## 打印链路诊断（P2a，2026-12-25）

- 新增 `PrintChainDiagnostics.cs`（`DiagnoseAsync`、`Advice`、`ChainNetworkProbe`）与 `PrintChainDiagnosticsForm.cs`（760×600，可缩放，只读）：从 `DeviceDetailsForm` 底部新增「打印链路诊断…」进入（`DeviceDetailsForm` 构造新增可选 `PrinterEntry? printer`；MainForm 打开详情时传 `printer`，旧调用兼容）。
- 报告内容：时间、打印机名称/驱动/端口（虚拟或本机）、Windows 队列状态位与本地作业数；Print Spooler `spoolsv` 是否运行 + 启动类型（注册表 `Start`）；设备状态快照（可打印性、设备、耗材/纸盒/告警、型号、Web URL；无快照时提示先刷新）；当前 `Spooler.GetJobs` 列表（ID、文档、状态 hex、页数/已打）；仅对非虚拟端口：用 `PrinterStatusProbe.TryResolvePjlHost` 从端口注册表解析 host，只读并行探测 Ping 1.5s、TCP 9100（RAW 打印通道）、631（IPP）、80（HTTP），每项 1.5s 超时；不发送打印数据、不改队列/配置。建议规则（纯函数 `Advice`）：Spooler 停、暂停、Windows 离线但 9100 可达（提示取消“脱机使用”）、能 ping 但 9100 不通（强调 Web 活着不等于打印通道正常）、9100 通且队列有旧作业（取消旧作业/重启 Spooler/打印机断电 15–30 秒）、卡纸/缺纸/错误位、虚拟打印机提示；无明显异常则建议重启打印机/驱动/固件。
- 界面：顶部标题、只读多行文本框（可复制/滚动）、底部自右向左 关闭/复制报告/重新检测/状态标签；`Shown` 自动检测，CTS 在关闭/重复打开时取消；无异步跨线程 UI 更新（await 回 UI 上下文）。
- 测试/验证：`PrintChainDiagnosticsTests.cs` 7 项覆盖 Spooler 停、Windows 离线但 9100 可达、ping 通但 9100 不通、端口通且有旧作业、全部可达空队列、卡纸/缺纸/错误位、虚拟打印机提示。总测试 **285** 通过，Debug 0 警告。UiSmoke 对 `192.168.2.36` 真机只读实测：Spooler 运行中/自动，Ping 通，RAW 9100 通，IPP 631 通，HTTP 80 通；当前系统链路异常点已消失（之前 9100 卡顿期间现象不再），真实队列名读取为空队列、UI 报告 466 字符、状态“检测完成”。截图 `docs/screenshot-chain-diagnostics.png`。注意 UiSmoke 用 fake 打印机名导致队列读取失败是预期（真实 MainForm 用真实名），不为诊断去清队列或打印。未在真机卡顿复现期验证建议文本（纯逻辑测试覆盖）。

## 部分送出后的「补打剩余」（P2b，2026-12-25）

- `PrintSummary` 新增可选字段 `PartialCoverSent` / `PartialContentSent` / `PartialTaskIndex`。双文件模板分支在进入失败/中断处理前记录 `coverSent/contentSent`（包括失败步骤、队列排空超时、停止；队列超时但全部步骤已送也记录，后续算出空剩余不提示）；同文档模板分支只记录**第一个**部分中断任务的 Index 和 `seqCoverSent/seqContentSent`，后续任务不覆盖。普通默认规则/表格/PDF/非模板路径暂不提供自动补打。
- `CoverSequenceParser.RemoveSentPrefix(plan, coverSent, contentSent, out error)`（纯函数）：只接受从计划开头起完整步骤的份数前缀；减去已送步骤，返回 `CoverPairPlan(剩余封皮数, 剩余内容数, 0, 剩余步骤)`；全部送完返回空 Steps；份数落在步骤中间、开头不衔接、超量均返回 null+error。单测覆盖中途余下 `皮×2→内×1→皮×1→内×1`、全部送完空剩余、落在步骤中间/不衔接/超量。
- `MainForm.StartPrintingAsync` 新增可选 `overridePairPlan` / `overrideSameDocPlan`（从补打请求进入时绕过模板重新解析，沿用当前模板名/顺序展示）；`BuildRemainderRequest` 从 summary 计算剩余，并把原始 ListViewItem 引用作为子集（同文档多文件只取中断的那个）。失败完成后，有可行剩余时 MessageBox 显示“还差封皮 X 份、内容 Y 份：步骤…”并问是否只补打剩余（默认是）；点「是」在 `finally` 恢复 UI 之后递归 `await StartPrintingAsync(请求子集, 剩余计划)`；点「否」/无剩余/无法推算时保留原日志和失败提示。成功补打后仍走原自动清空条件（完整列表补打成功会清空；单文件子集不会清空未参与的项）。停止/离线/交互打印机确认等原有校验仍会在补打前再问一次。
- 验证：281→**291** 测试（新增 5 个剩余计划用例；`PrintSummary` 可选字段不破坏旧构造）。DualProbe 用真实双文件 + priPrinter + `cancel=4500` 取消：引擎在两行报 `已请求停止…已送封皮 5/6 份、内容 1/3 份`，`PARTIAL cover=5 content=1`，`RemoveSentPrefix` 得 `REMAINDER cover=1 content=2 steps=内×1 → 皮×1 → 内×1`（与 3-2-1 计划从第 3 步边界中断一致）。Release 构建 0 警告；未做人工点击“补打剩余”成功出纸的端到端验证（模态提示无头环境无法自动点，但引擎计数与纯函数已实测）。

## 批量多对文件配对（P2c，2026-12-25）

- `CoverFilePairer.PairMany(paths, swapped, out error)`（PrintPlan.cs，纯逻辑）：偶数≥2、去空、长度>0、不重复；角色=`封皮/报验/报审/封面/cover` 或 `内容/正文/内文/content/body`（只命中一边才算干净角色）。规则：① 都认不出角色 → 相邻两两调用 `Pair(swapped)`；② 封皮数=内容数=半数 → 先尝试按 `FileBaseKey`（去掉所有角色关键词、只留字母数字）分组，每组封皮数=内容数则组内按列表顺序配对（项目A-封皮 ↔ 项目A-内容，可跨多个同前缀对）；③ 前缀为空或组内不等 → 退回封皮列表顺序 ↔ 内容列表顺序；④ 数量不等/奇数/重复等返回 null+中文错误。`swapped=true` 反转每对角色并标 Basis。顺序：前缀配对按封皮在列表中出现顺序输出。
- UI `MainForm`：`CanPairDualCover` 支持 >2 偶数（调用 PairMany）；`RefreshCoverFileUi` 对多对用 roles 字典给每行加 `封皮｜`/`内容｜`；`_btnSwapCover` 仅 2 个文件时启用（多对仍显示但禁用），多对强制 `swapped=false` 且 `_dualSwap=false`；`BuildDualFileHint` 显示“批量已配 N 对（M 个文件）；每对顺序…”或“每对：封皮 X 份、内容 Y 份”；奇数/无法配对时红字提示改为支持多对或分批。
- `StartPrintingAsync` 末尾新增可选 `CoverFilePair? overrideFilePair`（批量配对结果/补打剩余都显式传，避免重名或顺序导致重新判断角色）；`RemainderPrintRequest` 保存 `FilePair`，递归补打也传回。`StartBatchCoverPairAsync`：先弹出确认框显示自动配对（前 5 对+总对数），确认后 `Log("批量配对：…")`，逐对 `await StartPrintingAsync(两个 item, overrideFilePair: pair)`；`_batchRunning` 在整个批次期间阻止用户再次启动（`_batchRunning && overrideFilePair is null` 时返回），`_lastRunAllOk` 记录本轮/补打最终是否全部成功；某对失败/无成功则停止后续对并写日志保留列表；全部成功且列表路径未变则清空列表并写“批量 N 对全部打印完成…”。补打剩余递归后 `_lastRunAllOk` 反映补打结果；每对的 AutoClearAfterFullSuccess 因列表数量大于2不会提前清空。批量打印使用当前模式/份数/顺序模板/打印机，逐对顺序执行（非并行）。
- 测试：`BatchCoverPairingTests` 5 项（跨顺序按前缀、无关键词相邻、前缀不匹配/等量角色顺序、不等/奇数/重复拒绝、swapped 反转）；总测试 **296** 通过，Debug/Release 0 警告。UiSmoke：4 文件（批次A-封皮/内容、批次B-封皮/内容）提示 `批量已配 2 对（4 个文件）；每对顺序：皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1…`，4 行角色前缀正确，swapVisible=True/Enabled=False；截图 `docs/screenshot-batch-pairing.png`。真实 FlowSmoke（priPrinter，4 文件，AUTO_YES 自动确认批量框）：第 1 对 11.6s 成功 2、第 2 对 11.6s 成功 2，日志有 `批量 2 对全部打印完成，已自动清空列表（4 个文件）`，AFTER files=0，总 28.2s。说明：FlowSmoke 用 Win32 PostMessage(IDYES) 自动点确认；真机 HP 未做批量出纸（沿用原机问题）。

## 规则 / 页数估算预览（P2d，2026-12-25）

- 新增 `PrintPreview.cs`：`PrintPreviewBuilder.ReadFileInfo(path)` 不启动外部程序——PDF 用 `PdfPageCounter.TryGetPageCount` 实际页数；DOCX 读 zip `docProps/app.xml` 的 `<Pages>`（可为 null，标“文件属性可能不是最新”）；DOC 标无法轻量读取；XLSX 读 `xl/workbook.xml` 的 `<sheet>` 数；XLS 标无法轻量预览。`Build(paths, PrintPreviewInput)` 输出：时间/模式/文件列表页数估算；日常模式份数、页范围、间隔、全部页粗估（只对全 PDF/DOCX 有页数时）；封面/内容双文件用 `PairMany` 列出所有配对、模板每步或默认规则、每对页数（封皮份×页数+内容份×页数）与合计估算；同文档模式 皮=第1页/内=第2页起，每文档估算并标 1 页会失败；封皮按页分打 K 页/份数及页数不足会失败；节流与实际生效的步间隔（profile 的 WaitDrain/StepInterval）来自 MainForm `ResolvePrinterTuning`。估算公式仅参考，DOCX 属性页数可能滞后（实测测试内容文档属性 1 页、WPS 实际 4 页，报告已醒目标注）。
- UI：主右栏清空列表下新增「规则预览…」按钮（`_btnPreview`，`UpdateCounters`/`SetRunningUi`/`StartPrintingAsync` finally 同步启用状态），列表右键菜单新增「规则与页数预览(&V)…」（按是否有文件启用）；`MainForm.ShowPrintPreview` 构造 `PrintPreviewInput`（mode 1 才传当前模板；daily 传份数/页范围/间隔；按当前选中打印机的 profile 取节流）并打开 `PrintPreviewForm`（760×600 可缩放只读文本框 + 复制预览/关闭；`PrintPreviewBuilder` 纯逻辑不调用 WPS/PDF/网络）。空列表/打印中按钮禁用；不会打印或改设置。
- 测试：`PrintPreviewTests` 6 项（临时 zip 生成 DOCX `docProps/app.xml`、XLSX `xl/workbook.xml`，手写最小 PDF 页对象）：读取页数/工作表数；双文件模板估算 6×1+3×4=18 页；同文档默认规则 6×1+3×3=15 页并标 1 页失败；按页分打 K=2/P=2/N=3、4 页=10 页并标不足；日常 PDF 2×3=6 页、XLSX 3 个工作表与部分未知提示；坏模板不抛异常。总测试 **302** 通过，Debug/Release 0 警告。UiSmoke 4 文件批量：`_btnPreview` visible/enabled；报告显示 `配对：2 对`、顺序模板 `皮×3→内×1→皮×2→内×1→皮×1→内×1`、每对 `1×6+1×3=9 页`、合计 18 页（因属性页数 1，实际打印 36 页，说明估算只参考）；截图 `docs/screenshot-print-preview.png`；主界面右栏截图见 `batch-pairing.png`（现在多出规则预览按钮）。

## 日常打印：间隔与页范围（2026-12-21）

### 参数与持久化

- 顶部「打印设置」的日常参数行：`份数 [份] 间隔 [秒] 页范围 [文本框]`（同一 `_dailyParams` FlowLayout）。间隔 `NumericUpDown` 0–600、默认 0；页范围 `TextBox` 留空全部，placeholder `如 1,3,5-7`，悬停说明“docx/PDF 按打印页，Excel 按工作表序号并整表打印”。只属于日常，切换封面模式时整行隐藏；打印中由 `SetRunningUi` 禁用。
- `AppSettings.DailyIntervalSec`（int，默认 0）与 `DailyPages`（string，默认空）：`SaveSettings` 保存，启动读取时 `Math.Clamp(0,600)` 与 `?? string.Empty`；旧配置缺字段仍默认 0/空。
- 日常提示行显示 `间隔 X 秒（每份/作业之间）；页范围：…（Word/PDF 按页，表格按工作表序号）`；开始前 `ParsePageRanges(..., totalPages:0)` 只校语法并弹框（若全是表格，错误措辞用 `unit:"工作表"`）；真实页数/工作表数在打开文档、读取 PDF 后校验，越界按该文件失败（不启动整批）。`StartPrintingAsync` 把 `Pages`/`IntervalSec` 只放入日常的 `PrintOptions`；日志/完成提示用 `_runDailyNote` 记录份数、范围、间隔；含表格时范围标签用 `页/表范围`，否则 `页范围`。

### 页范围解析

- `PrintPlanBuilder.ParsePageRanges(text,totalPages,out error, string unit = "页")`：空/空白 → `[All]`；支持 `3`、`2-5`、`1,3,5-7`；兼容全角逗号/顿号/分号、全角波浪线/破折号、空格/全角空格；逐段校验正整数、`to >= from`、`to <= totalPages`（totalPages=0 只校语法与下限）。结果按序号升序，重叠/相邻范围合并（`1-3,4-5`→`1-5`，`3,1-2,5~6`→`1-3,5-6`），重复序号去重。`unit` 默认“页”保持原提示；表格传 `"工作表"`，越界提示“工作表范围超出工作簿（共 N 个工作表）”。
- 解析失败的提示包含原输入与示例；`1,,3`、`1,`、`-3`、`1-2-3`、`5-2`、`0`、`abc` 等均拒绝。`DailyFeaturesTests` 覆盖解析、合并、非法与越界。
- Word 通过 `PrintSegment.PageRange` → WPS `PrintOut` 的 `Range=3 + From/To`；多段按每份内升序重复。未设间隔且只有一个连续范围时仍一个 `PrintSegment`、`Copies=N`；多段或设了间隔时 `Build` 展开成每份/每段 `Copies=1`（`PaceBetweenSegments` 为 `IntervalSec>0`）。`perCopyJobs` 重载保留给纯逻辑/测试；表格/PDF 在引擎里各自分组（表格按工作表序号，PDF 按 PDF 工具能力）。**Excel 的 `Pages` 解释为工作表序号**：`WpsSpreadsheetPrint.BuildWorksheetJobs(worksheetCount,copies,pages,out error)` 调用 `ParsePageRanges(..., unit:"工作表")`，每份内展开为 `[sheetIndex...]`（留空=1..N）；`3` 是第 3 个工作表、`2-5` 是第 2 到 5 个工作表，整表打印，不按物理页数。

### 间隔语义与停止

- `IntervalSec=0`：Word 保持原行为，一次 `PrintOut` 送完连续范围的 `Copies` 份或按多段顺序送；Excel 仍按每份×每所选工作表逐张 `Copies=1` 的 `Worksheet.PrintOut` 快速连续送印（不依赖 ET Copies）；PDF 一次调用多份。
- `IntervalSec>0`（Word）：`PrintPlanBuilder.Build(..., intervalSec, perCopyJobs:false)` 展开为 `份数 × 连续页范围` 个 `Copies=1` 段；每段 `PrintOut` 后 `WaitDrain`（整台本机队列清空 + 2.5s 宽限），再 `SleepInterval`（每 100ms 检查 ct，已送出作业不取消）等待 N 秒才送下一段。最后一份/最后一个文件的最后一段后不再等。`WaitDrain` 提前超时：非最后一段不再继续堆作业，标部分失败；最后一段超时保持原“完成但带警告”。
- Excel：`RunSpreadsheetTask` 的 `worksheetJobs` 是每份 × 每所选工作表（`2 个工作表、copies=2、pages="1,2"` → `[1,2,1,2]`）；每次 `Worksheet.PrintOut` 是一个作业。`IntervalSec>0` 时每个工作表作业后 `WaitDrain` + `SleepInterval`；`IntervalSec=0` 时连续送完再等一次队列。`JobUpdate.PageCount`/列表显示为工作表数，列表 `页数/表数` 列 Excel 显示 `N 表`。
- PDF：`RunNonWordTask` 按 PDF 工具能力分组。`IntervalSec>0` 时每份一次调用（`pages` 可多段），调后 `WaitDrain` + `SleepInterval`；因此 PDF 的间隔是每份之间。`IntervalSec=0` 时 `PDFXEdit` 一次调用用 `pages=1,3,5-7` 且同一文件路径重复 `Copies` 次，仍输出每份按页升序的结果，避免每份各启一次冷启动。整份/单范围时也没有 `copies` 参数。
- 取消：`CancellationToken` 在 `WaitDrain`/`RunPdfEditor` 进程等待/`SleepInterval` 中都会检查；当前已送出的份不撤销。设间隔时在间隔处中断，行标 `失败` 并写明已送出多少；未设间隔/封面模式仍不在段间查取消（已开始的这份要送完）。不自动重打整行。

## 全部完成自动清空与完成日志（2026-12-21）

- `StartPrintingAsync` 拿到 `summary` 后，只有 `summary.Ok == tasks.Count && summary.Failed == 0 && summary.Skipped == 0` 才 `BeginInvoke(new Action(() => AutoClearAfterFullSuccess(tasks.Select(t=>t.Path).ToArray())))`。延后执行是为了让 `Progress<T>` 排队的逐文件 `OnJobUpdate`/日志回调先跑完。
- `AutoClearAfterFullSuccess` 还要求：`!_running`、`_runHadWarnings == false`、`_runDone == _runTotal`、`_runTotal == printedPaths.Length`、`_list.Items.Count == printedPaths.Length`，并且当前列表所有 Tag 与 `printedPaths` 排序后逐项相等（期间增删或只打印选中项的一部分都不动）。清空时 `_list.Items.Clear()`、`_map.Clear()`、`UpdateCounters()`，并 `Log("全部打印完成，已自动清空列表（N 个文件）；各文件完成记录见上方日志。")`。
- `_runHadWarnings` 在 `OnJobUpdate` 的 `Done` 且 `u.Message` 非空时置 true（队列超时“完成但带警告”等）；所以有失败、取消、告警都不会自动清空。失败/取消会让 `summary.Failed` 或 `Skipped` 非 0，同样不清空。
- `OnJobUpdate` 的 `Done` 分支必须保证逐文件日志：有 `CoverPlanNote`/`_runDailyNote` 时 `完成（…）`；没有 planNote 但 `u.Message` 非空时 `完成；…`；两者都没有时也必须写 `完成（N 页）`，Excel 则为 `完成（N 个工作表）`。此前 `logText = u.Message` 为 null 时普通日常完成不会写日志，这里已修复；自动清空后仍能在运行日志/日志文件逐行查到每个已完成文件。
- 列表第二列表头 `页数/表数`；Word/PDF 显示页数数字，Excel 显示 `N 表`（`JobUpdate.PageCount` 对表格就是工作表数，不是物理打印页）。

## 表格与 PDF（2026-12-21）

### 文件类型与界面

- `PrintFileKinds` 只认 `.docx/.doc`（Word）、`.xlsx/.xls`（Spreadsheet）、`.pdf`（Pdf）；不支持 CSV 等。`AddPaths`/拖放/`OpenFileDialog`/`--selftest` 共用该判断；`~$` 临时文件继续跳过。
- 封面/内容分打、封皮按页分打只支持 Word：开始前检查所选行，混有表格/PDF 时弹框提示切回日常并中止；引擎防御性再判一次。日常范围对三种类型都可用，但 **Excel 的解释是工作表序号**（整表打印），Word/PDF 是打印页。
- 开始前提示：有 PDF 时若 `PdfXChangeCli.FindEditorPath()` 为空 → 提示缺少默认 PDF 工具；有表格时若 `KET.Application` 未注册 → 提示缺少 WPS 表格。表格/Excel 不再依赖 PDF-XChange Editor。`StartPrintingAsync` 先算 `hasSpreadsheet/allSpreadsheets`，纯表格批次的语法错误用工作表措辞，范围日志标签用 `页/表范围`（含表格时）。空列表/空提示/日志文案统一为 `docx / xlsx / xls / pdf`。

### 表格：WPS 表格直接 PrintOut（工作表序号）

> 2026-12-21 晚按用户要求改为直接打印，之前的 `ExportAsFixedFormat` 临时 PDF 中转已删除；不要恢复。

- `RunNonWordTask` 对 Spreadsheet 走 `RunSpreadsheetTask`。快照 `et.exe` PID → `Activator.CreateInstance(Type.GetTypeFromProgID("KET.Application"))` → `Visible=false`、`DisplayAlerts=false`、`ScreenUpdating=false`、`AutomationSecurity=3` → `Workbooks.Open(path,0,true)` 只读 → `Close(false)`；仅当 `preExisting==0 && 本轮新增 PID >0` 才 `Quit`。独立 `HangWatchdog(opt.HangSeconds)` Arm 本轮新增 ET PID；卡死时杀本轮 ET 并使该文件失败，不重启重试；取消/等待期间只杀自己的 ET，不退出用户已有实例；`WaitDrain`/`SleepInterval`/打印循环都 `Beat()` 它。
- **ActivePrinter 别名**：`WpsSpreadsheetPrint.TryGetActivePrinter` 读 `HKCU/HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Devices`，取与打印机同名的值（如 `winspool,Ne01:`），`ParsePortAlias` 只接受 `^Ne\d+:$`，生成 `"<打印机名> 在 NeXX:"`。ET 的 `ActivePrinter` 只接受这种格式（裸名或 `在 priPrinter:` 会 E_FAIL）；找不到别名则明确失败（“Windows 没有该打印机的 Ne 端口别名”）。生成任务前设 `et.ActivePrinter = activePrinter`，打印调用也显式传 `activePrinter`。本机：priPrinter=Ne01、Xerox=Ne00、HP 801=Ne04、Microsoft Print to PDF=Ne02、HP 测试队列=Ne03。
- **按工作表选**：打开后 `pages = (int)wb.Worksheets.Count`（`TaskOutcome.Pages`/`JobUpdate.PageCount` 对表格是工作表数，列表显示 `N 表`、无附加说明的日志写 `完成（N 个工作表）`）；`WpsSpreadsheetPrint.BuildWorksheetJobs(pages, opt.Copies, opt.Pages, out error)` 用 `ParsePageRanges(..., unit:"工作表")` 解释 `opt.Pages`，展开每份 × 每所选工作表：`3`=第 3 个工作表、`2-5`=第 2..5 个工作表、留空=1..N，多份按每份内升序重复（3 表、copies2、`1,3`→`[1,3,1,3]`）。**不再用物理打印页号做范围/计数**；`PageSetup.Pages.Count` 只在内部作为整表 `PrintOut` 的 To 参数。`Workbook.PrintOut` 的全局页号也不用于表格。
- **逐表 PrintOut**：每个作业 `ws = wb.Worksheets.Item(sheetIndex)` → `ws.PrintOut(1, Math.Max(1, (int)ws.PageSetup.Pages.Count), 1, false, activePrinter, false, true)` → 释放 ws。整表打印；显式 From/To + 显式打印机避免无参 PrintOut 的纸张默认/丢份。每表 `Copies=1`；**ET Copies 坑**：`wb.PrintOut(..., 2, Collate=true)` 在 priPrinter 实测只出 3 页（1 份）而非 6 页，所以始终 Copies=1、每份单独调用；快速连续调用已验证可排入多个独立作业并按序输出。未设间隔时全部快速送完再 `WaitDrain` 一次；设间隔时每表作业后 `WaitDrain` + `SleepInterval`（最后一个作业/最后一个文件后不再等），与 Word 的段间节奏一致。部分送出/取消/失败标 `Failed` 并说明已送出多少个工作表作业；不重打整行。
- 已实测：`KET.Application` 12.0 + 本机 sample.xlsx（1 个工作表、3 张物理页）整表 3 页、`copies=2` 两次 PrintOut 得 6 页；两表 multi.xlsx（表一 3 页、表二 3 页）`pages=2` 只打印表二共 3 页、`pages=1,2 × copies2` 四张整表共 12 页且顺序 表一→表二→表一→表二、`interval=1` 两表间约等 1 秒；Xerox 中文/空格名 `ActivePrinter` 成功把 1 页测试作业排入离线队列（之后只移除自己的作业）；直接打印路径末尾不产生 `%TEMP%\DocxPrint` 文件。

### PDF：默认 PDF-XChange Editor 命令行

- 默认 `.pdf` 程序由用户本机 UserChoice 指定为 `Applications\PDFXEdit.exe`（`D:\Program Files\PDFEditor\PDFXEdit.exe`，10.7.1.399）。`PdfXChangeCli.FindEditorPath()` 先检查 UserChoice 的 ProgId open command，确认 `PDFXEdit.exe` 后取 exe；再查 `App Paths\PDFXEdit.exe` 与常见目录。不是 PDF-XChange Editor 的默认工具或未安装时返回空，由界面/引擎失败提示。
- 实测可用命令（作为单个原始参数字符串）：
  `/print:default=no;showui=no;printer="<打印机名>";pages=<范围> "<文件>" ["<文件>" ...]`
  **必须带 `default=no;showui=no`**；否则 printer/pages 被静默忽略（进程退出 0、没有作业，且可能落到默认打印机，危险）。**打印机名/路径含空格或中文时，必须给 `ProcessStartInfo.Arguments` 原生字符串并加双引号**；用 `ArgumentList` 后 PDFXEdit 会把 `\"` 当字面量，同样退出 0 但不打印（已用临时 `ZZ PDF Test Queue` 与中文 Xerox 名实测）。`pages` 支持 `1,3,5-7` 逗号多段；同一文件路径重复 N 次可一次调用输出 N 份。
- `RunPdfEditor`：`CreateNoWindow=true`、`UseShellExecute=false`、无 `ArgumentList`；等待退出并 `Beat()`，超时 10–60 秒或取消时 kill 该进程树；退出码非 0 视为失败并重试一次。每个进程约 4.5 秒冷启动（本机），属于正常。
- 页数：`PdfPageCounter.TryGetPageCount` 读入字节，正则统计 `/Type /Page`（排除 `/Pages`），并扫描流字典含 `/Type /ObjStm` 与 `/FlateDecode` 的流，用 `ZLibStream` 解压后统计压缩对象里的页对象（裁掉 endstream 前换行）；读数为 0/异常/读文件失败 → 错误提示。`DailyFeaturesTests` 覆盖未压缩、压缩 ObjStm 和垃圾输入。
- 未采用路线：.NET 8 WinRT `Windows.Data.Pdf` 在本机激活报 `REGDB_E_CLASSNOTREG`（PowerShell 5.1 也报未注册），未加任何 NuGet/渲染库；Windows 默认 PDF 之外的工具不支持。

### 实测记录（2026-12-21，本机 Windows 10 / WPS 11.x + ET 12.0 / PDF-XChange Editor 10.7）

- 安全边界：测试前备份 `%LOCALAPPDATA%\DocxPrint\settings.json` 并临时把默认打印机切到 `priPrinter` 兜底，结束后恢复原设置与原默认打印机（HP）；真实 Xerox 离线且保留用户已有作业 #48（签证预算…），只移除自己提交的测试作业。
- PDF：sample.pdf（3 页）`copies=2, pages=1,3, interval=0` 经一次 PDFXEdit 调用输出 4 页，顺序为 `1,3,1,3`；`interval=2` 时两次调用各 2 页，中间约等 2 秒。带空格/中文的打印机名 `Xerox GPD PCL6 V5.1009.1.0 资料室` 用原生 Arguments 正确把 1 页第 2 页排入离线 Xerox 队列（之后只取消该测试作业）；`ArgumentList` 版本无作业。
- 表格直接打印（枚举/早期直打探针）：`KET.Application` 的 `Workbook.PrintOut(From,To,N)` 已验证跨表页号，但 `Copies=2` 在 priPrinter 只输出一份（3 页而非 6 页），因此弃用 Copies 参数。单表 sample.xlsx（1 个工作表、3 张物理页）：直接整表打印得到 3 页、`copies=2` 得 6 页；早期 `pages=2` 曾经指物理第 2 页（items 30–59），**该语义在用户要求“按工作表数”后已改为工作表序号**：改后 `pages=2` 实际只打印第 2 个工作表（整表 3 页）。
- 表格按工作表（最终语义）：两表 multi.xlsx（表一 3 页、表二 3 页），`pages=2` 只输出整个表二 3 页；`pages=1,2 × copies=2` 用 4 次 `Worksheet.PrintOut`（每次 Copies=1）输出 4 个独立作业共 12 页，顺序为表一→表二→表一→表二；`copies=1, pages=1,2, interval=1` 两个整表作业间约等 1 秒；`pages=9` 对 2 表报“工作表范围超出工作簿（共 2 个工作表）：9”，不生成打印作业。Excel 完成进度 `pages` 此时为 2（工作表数），纸面实际 6 页。
- Word：sample.docx（3 页）`copies=2, pages=1,3, interval=2` 展开 4 段，输出 4 个作业共 4 页，间隔约 2 秒；混合批次中只有遇到 Word 才启动 WPS 文字。
- 真实 GUI（自动清空/完成日志，2026-12-21 晚）：880×520、priPrinter、日常打印空范围/0 间隔，`sample.xlsx + sample.docx + sample.pdf` 三文件全成功后列表自动清空，逐文件日志（当时 xlsx 仍按页数显示为 `完成（3 页）`）全部保留，并出现“全部打印完成，已自动清空列表（3 个文件）；各文件完成记录见上方日志。”；失败用例（三个文件中的 xlsx、pdf 页范围 9）列表不清空，日志有失败原因。改用工作表语义后的 GUI 复测：`multi.xlsx + sample.docx` 全成功后自动清空，日志 `[1] multi.xlsx：完成（2 个工作表）`、`[2] sample.docx：完成（3 页）`；`multi.xlsx + sample.pdf`、范围 `9` 的失败用例保留列表，列表 `页数/表数` 列 multi.xlsx 显示 `2 表`；日志分别提示“工作表范围超出工作簿（共 2 个工作表）：9”和“页码范围超出文档页数（共 3 页）：9”。两次测试启动前备份设置/临时默认 priPrinter，结束后恢复用户设置/HP 默认。设置持久化此前已测：`DailyIntervalSec=1`、`DailyPages=1` 保存并被读回。
- 未验证/边界：真实 Xerox 物理出纸与单双面、隐藏工作表/图表工作表、复杂工作簿/图片图表逐页效果、加密 PDF、其他 WPS/PDF 版本；`Windows.Data.Pdf` 本机不可用。

## 封皮按页分打（多页封皮）

「打印设置」里的第三种打印方式，与旧封面模式并存；独立参数、独立持久化（`PageCoverPages=3`、`PageCoverCopies=4`、`PageContentCopies=1`）。历史设计记录见 `docs/design/page-grouped-cover.md`（UI 描述为当时设计，规则仍有效；当前 UI 见上节）。

- 规则：前 K 页封皮，每页各打 P 份并按页分组；第 K+1～L 页内容整份打 N 份；不要求 `P >= N`，要求 `1 <= K < L`；单面。
- 计划：`PrintSegment` 带 `Collate`，新模式固定两段：
  `Exact(1,K) × P, Collate=false` + `Exact(K+1,L) × N, Collate=true`；
  物理页数 `P*K + N*(L-K)`。
- **WPS 第 12 参 Collate**：`Range=1..3, Copies=4` 默认按套 `123 123 123 123`，传 `Collate=false` 才是 `1111 2222 3333`（Phase 0 用 Microsoft Print to PDF 验证）。引擎 `PrintOut` 必须传第 12 参；不要改回只传 11 参。
- 队列实测：封皮作业 TotalPages=K、内容作业 TotalPages=L-K，顺序正确；真机物理顺序待验证（Xerox 离线）。
- 部分失败：封皮已送出/内容未送出时提示“封皮已送出，内容未送出”。
- 测试：`PrintPlanTests` 覆盖新模式的订单/页数/边界/`Collate`/P<N 用例。

## 共享打印机与打印队列

当前实现把每个文件按类型交给 WPS `PrintOut`（Word）、WPS 表格 `Worksheet.PrintOut`（Excel，每份的每个所选工作表一个作业）或 PDF-XChange Editor 命令行（PDF）送进本机 spooler；`WaitDrain` 只轮询本机队列是否为空。日常设了间隔时每份/每个作业单独送印并等待，未设间隔时仍按文件（PDF 可一次调用多份；Excel 每表 Copies=1）送印：

- **“完成”的边界**：`PrintOut` 返回 + 本机队列空（或超时警告）；直连 TCP/IP 网络打印机时，本机队列清空通常只代表作业已交给打印机，不代表纸张已经打完。
- **本机 vs 他机**：本机其他程序/用户的作业会进入同一本地队列，`WaitDrain` 会等整个队列；其他电脑直接发给同一台网络打印机的作业本机看不到，可能在打印机内部插到我们的作业/两段之间。
- **不做的改进**（用户已确认，见 README/AGENTS）：开始前队列提示、job 级追踪、批量连续提交、独占/暂停打印机、单作业合并、修改“完成”/“清空打印队列”文案或加确认。
- **封面/内容分打**：两段连续提交、最后只等一次队列；仍不保证外部作业不插入；严格连续需专用打印机/错峰。
- `停止` 只停止后续提交，已进入队列的作业仍会打印；日常设了间隔时在间隔处中断尚未送出的份数/文件，已送出的作业仍打印；`清空打印队列` 只清本机队列，管理员权限下可能清掉本机其他人的作业。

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
- **状态**：底部入口显示 `检查更新` / `已是最新版本 X` / `发现新版本 vX，点此查看` / `正在下载 vX… N%` / `新版本 vX 已就绪，点此查看` / `vX 下载失败/校验失败，点此重试` / `已跳过 vX`。入口位于底部右侧，固定宽度 `Sc(220)`、右对齐、`AutoEllipsis` + ToolTip 全文；按钮已移到右侧操作栏，状态文字变化不再推动任何按钮（固定宽度仍保留，避免状态自身抖动）。右键跳过菜单保留。
- **安装确认**：`UpdateForm` 是唯一安装入口；自动下载只准备包，不自动安装。已自动下载时弹窗显示“已下载并校验”，直接准备/重启；未下载时在弹窗内下载并显示进度。`MainForm` 不再有直通 `ApplyDownloadedUpdate`。
- **弹窗内容**：抬头（新版本、当前→新版本、包大小）、`ReleaseNotesFormatter` 排版的说明、状态/进度、`立即更新并重启` / `稍后` / `跳过此版本` + `打开发布页`。打印中可打开查看，但安装按钮禁用。失败保留弹窗，可重试/手动下载；关闭取消下载并清理临时目录。
- **跳过**：只抑制自动提醒；手动检查忽略 `SkippedVersion`，看到后清除跳过记录。`UpdateService.CheckAsync(CancellationToken)` 不再接收 skipped 参数，由 `MainForm` 判断；自动检查遇到跳过版本只显示“已跳过 X”，点击仍可打开弹窗更新。
- **并发/清理**：`_updateChecking` / `_updateDownloading` / `_updateDialogOpen` 防重复检查、并发下载和弹窗期间自动检查；下载途中被跳过后，完成时不能把状态改回“已就绪”；跳过/稍后/失败以 `_pendingZip` 文件和临时目录为准同步。
- **Gitee 下载源（1.4.4 起备用；1.4.4.1 起默认）**：`UpdateService.DownloadUpdateAsync` 默认先试 Gitee（小包 40 秒、大包 2 分钟）；失败/超时/内容不完整且未取消时，回退 GitHub `info.AssetUrl`（沿用调用方总超时）。`UsedGitee=true` 时校验改用 `GiteeMirrorUrl(info.Tag, "SHA256SUMS.txt")`，回退 GitHub 时用 `info.SumsUrl`，不混用；自动下载回退 GitHub 时日志写“Gitee 镜像下载失败，已改用 GitHub 下载”。`CheckAsync` 仍只走 GitHub API。`GiteeMirrorUrl` 有单测；镜像发布用 `tools/mirror-gitee.ps1`（从 GitHub Release 取资产 → 按 `SHA256SUMS.txt` 核对 → 创建/更新 Gitee Release → 上传 → 回读并核对 SHA256）。Gitee 公开仓库 `kjhg345tr/docx-batch-print`；token 只从环境/本机文件读取，不入库。v1.4.3、v1.4.4、v1.4.4.1 均已镜像；1.4.4 客户端仍是先 GitHub 后 Gitee，1.4.4.1 起默认 Gitee。
- **验收记录**：真实升级链路已实测——1.4.0（含新更新机制构建）→1.4.1、v1.4.1 正式包→v1.4.2（后台下载/校验 → 已就绪 → 弹窗 → 立即更新并重启 → 版本号与“已是最新版本”）；弹窗正常/打印中/下载失败重试、手动/自动检查、Markdown 排版已验证；跳过/稍后的鼠标点击未单独自动化（逻辑走查）；1.4.0 及更早升级到 1.4.1+ 仍走旧更新器，无法用旧版验证新弹窗。Gitee 备用源的真实回退与 1.4.4 升级验证见下方「Gitee 备用下载验证」。
- `ReleaseNotesFormatterTests` 覆盖标题/列表/引用/代码块/粗体/行内代码/链接渲染；`AppDiagnosticsTests` 覆盖诊断文本与环境描述；`PrinterStatusTests` 覆盖 PJL 解析/面板映射/后台状态位/虚拟端口；`AppSettingsTests` 覆盖模式记忆。

### Gitee 备用下载验证（2026-12-15）

- 背景：GitHub API（检查更新）在本机正常，但 Release 资产 CDN 下载超时；Gitee 发布页下载约 1 秒。
- 镜像：公开仓库 `kjhg345tr/docx-batch-print`；v1.4.3、v1.4.4 的 exe 与 `SHA256SUMS.txt` 均与 GitHub 同名同哈希（v1.4.4：338,547 bytes，SHA256 `7D5385F56232F92021D73F032A64A60E91B1A0C38C9AD08C333628D7FB6866F1`）。`tools/mirror-gitee.ps1` 已实测 1.4.3 幂等更新与 1.4.4 首次创建/上传/回读校验（Gitee 单个 Release 查询接口返回 500，脚本改用列表接口）。
- 自动后台下载：用 1.4.4 代码临时构建并标记为 1.4.3（模拟旧版）→ 检查到 v1.4.4 → GitHub 下载约 40 秒超时 → 日志 `v1.4.4：GitHub 下载失败，已改用 Gitee 镜像下载` → 校验 → 底部“新版本 v1.4.4 已就绪，点此查看”；弹窗显示 1.4.3 → 1.4.4、约 330 KB、已下载并校验。
- 手动下载：关闭自动下载时状态为“发现新版本 v1.4.4”；点开弹窗后点击「立即更新并重启」才开始下载，约 45 秒（含 GitHub 超时回退）后校验并重启成功。
- 两条路径都验证了“安装要确认”：点击更新入口后、点「立即更新并重启」前 exe 仍为 `1.4.3.0`；安装后 `FileVersion 1.4.4.0`、大小 338,547、SHA256 与 GitHub v1.4.4 发布包一致，新窗口标题 `文印助手 1.4.4`。
- **1.4.4.1（Gitee 默认）验证**：用 1.4.4.1 代码临时构建并标记为 1.4.4 → 检查到 v1.4.4.1 → 默认走 Gitee：开始下载到“已就绪”约 2 秒（无 GitHub 回退日志）→ 弹窗 1.4.4 → 1.4.4.1（约 330 KB，已下载并校验）→ 点安装前 exe 仍为 1.4.4.0 → 安装后 `FileVersion 1.4.4.1`、338,551 bytes、SHA256 `4878E7AF359DD350D12218214A3FE965DA5432D89FD90906B352D6CF8C706F02`（与 GitHub CI 资产一致）；标题/关于/“已是最新版本”均显示 1.4.4.1。`tools/mirror-gitee.ps1` 对四位 tag `v1.4.4.1` 首次创建/上传/回读校验成功。
- **实际 v1.4.4 → v1.4.4.1**：从 Gitee 取 v1.4.4 正式包（SHA256 `7D5385…`）运行，约 41 秒后已就绪（本次 GitHub CDN 可直连但约 25 秒，未出现回退日志），确认后安装为 1.4.4.1（同哈希 `4878E7…`）。上一正式版可正常收到四位版本更新。
- **1.4.4.2（修复分栏崩溃 + Gitee 默认）**：v1.4.4.1 正式包（从 Gitee 取得，338,551 bytes，SHA256 `4878E7…`）→ 检查到 v1.4.4.2 → 默认 Gitee 下载（无 GitHub 回退日志；开始下载到已就绪约 5.8 秒）→ 弹窗 1.4.4.1 → 1.4.4.2（约 331 KB，已下载并校验）→ 点安装前 exe 仍为 1.4.4.1 → 安装后 `FileVersion 1.4.4.2`、339,063 bytes、SHA256 `30A940776E1951451D0DE711CD48DAFEF4C610E1A0095819002C5099D5AC1499`（与 GitHub CI 资产一致）；标题/关于/“已是最新版本”均显示 1.4.4.2。`tools/mirror-gitee.ps1` 对 `v1.4.4.2` 首次创建/上传/回读校验成功。**但对方 Win11 确认 1.4.4.2 仍会出现 SplitterDistance 报错**（见下节，改为移除 SplitContainer）。
- **1.4.4.3（自绘分栏 + Gitee 默认）**：v1.4.4.2 正式包（339,063 bytes，SHA256 `30A94077…`）→ 检查到 v1.4.4.3 → 默认 Gitee 下载（无 GitHub 回退日志；开始下载到已就绪约 5.1 秒）→ 弹窗 1.4.4.2 → 1.4.4.3（约 332 KB，已下载并校验）→ 点安装前 exe 仍为 1.4.4.2 → 安装后 `FileVersion 1.4.4.3`、340,087 bytes、SHA256 `90522A6633C044BF595F70A48FA41EF4C8FEF0436B1D934D287988DF499DB0B4`（与 GitHub CI 资产一致）；关于/“已是最新版本”显示 1.4.4.3。对已安装的 1.4.4.3 发布包做最小化/还原、最大化/还原、880×520/1000×700/1200×900/700×400/200×100、拖动日志分隔条 +30px（150→180）、正常关闭：无错误框，保存的 `LogHeight` 合法（180）。`tools/mirror-gitee.ps1` 对 `v1.4.4.3` 首次创建/上传/回读校验成功。
- 未验证：1.4.4.1 默认 Gitee 失败后回退 GitHub 的成功路径（本机 Gitee 一直可用）；真正 1.4.3 客户端（不含备用源）在 GitHub 下载不通时的自动升级——需手动从 Gitee 下载新版；Gitee 镜像同时不可用时的回退失败提示。

### 四位版本号（微小修复，2026-12-15）

- `.NET` 的 `-p:Version=1.4.4.1` 构建/发布 0 警告，`AssemblyVersion`/`FileVersion` 均为 1.4.4.1；CI 同样以 `-p:Version=<去掉 v 的 tag>` 传入，`v*` 触发规则不受影响。
- `AppInfo.FormatVersion`：`Revision > 0` 显示四位（1.4.4.1），否则显示三位（1.4.4）；不要改回 `ToString(3)`（会把 1.4.4.1 显示成 1.4.4）。实测 1.4.4.1 构建：窗口标题 `文印助手 1.4.4.1`、底部 `已是最新版本 1.4.4.1`、关于 `版本 1.4.4.1`、`FileVersion 1.4.4.1`。
- `UpdateService.ParseVersion` 支持四位 tag，并按 `Version` 四段比较；单测覆盖 `1.4.4.0 → 1.4.4.1`、`1.4.4.1 → 1.4.4.2 / 1.4.4.10`、`1.4.4.1 → 1.4.5`，以及旧包/当前包不降级。`GiteeMirrorUrl` 四位 tag 用例通过。
- 1.4.4.1 已作为首个四位版本真实发布：CI 产出 `DocxPrint-v1.4.4.1-win-x64.exe`（338,551 bytes；SHA256 `4878E7AF…706F02`），Gitee 四位 tag Release 与 1.4.4 → 1.4.4.1 自动升级均实测通过（见上「Gitee 备用下载验证」）。

### 窗口分栏崩溃修复（2026-12-16）

- 现象：错误框“程序遇到未处理的错误：SplitterDistance 必须在 Panel1MinSize 和 Width - Panel2MinSize 之间。”
- 第一次修复（1.4.4.2）：`SafeSplitContainer : SplitContainer` 包 `OnLayout`/`OnKeyUp` 并跳过 `extent < Panel2MinSize + SplitterWidth`，期望兜住 WinForms 内部 `ResizeSplitContainer → ApplySplitterDistance → SplitterDistance` 的 `InvalidOperationException`。**对方 Win11 确认 1.4.4.2 仍复现**；本机 Win10 100% 缩放、最小化/最大化/缩放/拖分隔条均未复现，日志也无对应 `[崩溃]` 堆栈。说明继续在 `SplitContainer` 上包 `OnLayout` 仍有未覆盖的 WinForms 内部布局/DPI 路径。
- 最终方案（**1.4.4.3 已发布**）：**移除 WinForms `SplitContainer`**，不再使用 `SplitterDistance`，从根上消除该异常源。
  - `_splitGrid`：`TableLayoutPanel` 3 行（列表 `Percent 100`、分隔条 `Absolute Sc(6)`、日志 `Absolute` 高度），`Dock=Fill`，保留原来的 3px 外边距与 `#E1E5EA` 分隔条颜色。
  - `_splitBar`：普通 `Panel` 分隔条，`Cursor=SizeNS`、`AccessibleName=日志分隔条`；`MouseDown` 记 `Cursor.Position.Y` 与起始 `_logHeight`，`MouseMove` 用屏幕坐标差值改高度（`Capture`），`MouseUp`/`MouseCaptureChanged` 结束拖动。
  - `_logHeight`：当前日志区高度（像素），只由 `SplitLayoutMath.TryClampLogHeight(available, wanted, LogMinHeight=Sc(86), ListMinHeight=Sc(60), out height)` 产生；`available = _splitGrid.Height - SplitterBarHeight(Sc(6))`。空间不足以同时放下最小列表+最小日志时返回 false、保持原布局；`wanted <= 0` 默认一半。`ApplySavedLogHeight`（Shown 后恢复 `_cfg.LogHeight`）、`NormalizeLogHeight`（`_splitGrid.SizeChanged`）、`ApplyLogHeight`（拖动）都走它。
  - `SaveSettings` 只写 `TryClampLogHeight(...)` 夹取后的 `_logHeight`（当前尺寸放不下时保留上一次合法值），不可能再写出负数。
  - 已删除 `src/SafeSplitContainer.cs`、`SafeSplitContainerTests.cs`；`SplitLayoutMathTests` 覆盖夹取边界（含 `available=145/146` 最小边界、150% 缩放数值）与负值/超范围遍历。`InternalsVisibleTo DocxPrint.Tests` 仅用于 `SplitLayoutMath`。
- 验证（本机 Win10 100%）：`dotnet build -warnaserror` 0 警告；`dotnet test` 123 项全部通过；实际启动 1000×700 截图，列表/日志/分隔条位置与原布局一致；UIA 定位「日志分隔条」向上拖 50px，关闭后 `LogHeight` 由 150 → 200 并持久化；再启动做最小化/还原、最大化/还原、880×520/1000×700/1200×900/700×400/200×100，再正常关闭后 `LogHeight` 仍为合法 200（不再是负数）、无错误框。1.4.4.3 发布包实测见上「Gitee 备用下载验证」。**未验证：对方 Win11 机器上的真实环境（需对方升级 1.4.4.3 后复测）。**

### 打印机状态显示（2026-12-15）

- 顶部设备行「刷新」左侧 `设备：xxx` 固定宽度 90、右对齐、AutoEllipsis + ToolTip；点击重探。打印机下拉吃掉剩余宽度；已验证 880 下 `设备：就绪` 完整显示且按钮不移动。
- **2026-12-15 紧凑布局重做 → 去掉列表工具条 → 右侧操作栏**：顶部设备行（仅打印机/状态/刷新）→ 固定高度「打印设置」（模式单选 + 参数同行、提示下一行，切换不改变高度）→ 主体两列：左侧文件列表/日志，右侧操作栏 → 底部（进度/当前文件 + 更新状态）。右栏列宽 `Sc(128)`、按钮宽 120：`开始打印`（加粗 120×48）/`停止`（120×48，同尺寸）→ `添加文件…`/`清空列表`（Win32 标准高约 27）→ 弹性空白 → 分隔线 → `关于`/`设置`/`日志目录`/`清空打印队列`（标准高约 27）；**「更多」菜单已取消**。`MinimumSize` 为 880×520；`开始打印` Margin top `Sc(2)` 使顶边与列表顶边对齐（实测 155=155）。参数数字框与标签/单位同一中线（行标签 Margin top 4、数字框 Margin top 3；UIA 实测中心一致）。`_btnAdd`/`_btnClear`/`_btnPurge` 打印中禁用；`_btnClear` 空列表禁用；添加文件仍支持整窗拖放 / `Ctrl+O` / 双击空列表 / 右键；清空列表保留右键。模式单选 `_rbModeDaily/_rbModeCover/_rbModePage`，`SelectedModeIndex`/`ModeName`，`ApplyModeUi` 只切参数面板和提示；已删 `_cboMode/_coverRow/_pageCoverRow/_copiesSpacer`。打印中 `_lblProgress` 显示 `i/N · 正在打印：短文件名`（`ShortName` 12 字）。
- **整窗文件拖放**：`EnableWholeWindowDrop(this)` 递归给 Form 及全部子控件挂 `OnDragEnter/DragLeave/DragDrop`；`DragAcceptFiles(Handle,true)` + `WM_DROPFILES` 兜底内嵌子窗口；行拖拽排序只允许 `sender == _list`，且 `DragEnter`/`DragDrop` 校验；`AddPaths` 去重。空状态提示改为“拖到窗口任意位置”。外部拖放源实测：日志区、参数数字框、设置按钮均可添加；拖到已有文件/下拉去重。
- 验证：1000×700、880×565、880×520（最小尺寸）布局截图；模式切换后列表顶部位置不变；杀进程重启模式/参数恢复；右栏按钮（添加文件…/清空列表/关于/设置）可点、日志目录/清空打印队列拆开显示、开始打印/停止 120×48 同尺寸；清空后开始/清空禁用、添加仍可用；参数数字框与标签中心一致；priPrinter 5 页文档封皮按页分打完成 14 页；空列表/列表右键菜单；`AppSettingsTests` 模式记忆。
- `PrinterEntry.SpoolerStatusText` 映射 `PRINTER_INFO_2.Status`；`PrinterStatusProbe.ProbeAsync` 刷新后台状态 + 仅对当前选中、在线、TCP/IP 打印机做 PJL 只读探测（9100，`@PJL INFO STATUS` + `PAGECOUNT`；连接 1.2s / 读 0.7s）；`TryResolvePjlHost` 从标准 TCP/IP 端口注册表取 HostName（如 `192.168.1.27_1` → `192.168.1.27`）；虚拟（priPrinter/PORTPROMPT）和离线不探测。
- 短状态优先级：离线/后台异常位 > PJL 面板映射 > 后台打印中/处理中 > 未知；虚拟→`虚拟`。Tooltip 含后台状态、设备/面板原文、在线、累计页数、探测方式/时间与“看不到其他电脑作业”的提示。
- 刷新：启动/选中/刷新/点击标签触发（显示“检测中…”）+ 10 秒定时器（`showProgress:false` 静默刷新，避免每 10 秒闪一下）；本机打印期间 `_running` 跳过探测并显示 `设备：打印中`，finally 里静默重新探测；`_statusSeq`/`_statusCts` 丢弃过期结果。旧结果/旧选择不能覆盖新状态。
- 顺带修复：打印 finally 曾把 `_updateTimer` Stop/Dispose，导致自动更新复查永久停止；已移除，更新定时器只在 Dispose 释放。
- 验证：HP 在线 → `设备：就绪`（tooltip 累计页数 53514、面板“就绪”）；离线 Xerox → `设备：离线`；priPrinter → `设备：虚拟`；880/1000 截图。`PrinterStatusTests` 覆盖映射与解析；`正在打印` 未在真实他人打印时验证（映射有单测）。

### 打印机状态增强：资料室 Xerox 实测（2026-12-16）

**实测对象**：`Xerox GPD PCL6 V5.1009.1.0 资料室`，端口 `192.168.2.200`（Windows 标准 TCP/IP 端口，LPR 515，WMI `PrinterStatus=3/Normal`、`DetectedErrorState=0`、`WorkOffline=False`）。设备实际是 **Xerox VersaLink B7035**（序列号 `5DA491989`，PJL ID 与 IPP model 一致）。

- **Windows 后台**：只给 Normal/就绪，不提供耗材、纸盒、卡纸等细项；旧版 `SpoolerStatusText` 对它就绪，但 PJL 读超时 0.7s 导致最终显示“未知”。
- **PJL（9100，只读）**：`@PJL INFO STATUS` 返回 `CODE=10023 / DISPLAY="" / ONLINE=TRUE`；`PAGECOUNT=521536`；`ID="Xerox VersaLink B7035"`；`MEMORY` 可查。响应需 **2.6–8s**（含连接，常分段到达），且 `@PJL INFO CONFIG/USTATUS` 无响应。`CODE=10023` 按 PJL 标准是 Busy/Processing，但 Xerox 在 IPP 明确空闲、队列 0 时也报它（同型号/同厂机型普遍），**不能单凭 CODE 判忙**；主状态以 IPP + SNMP 为准，PJL 只作在线/面板/页数/型号补充。
- **IPP（`POST http://192.168.2.200/ipp`，端口 80/631 都可，2.0 Get-Printer-Attributes）**：`printer-state=3`（空闲），`printer-state-reasons=media-empty-report`，`printer-alert=subunitEmpty`，`printer-alert-description="074-451 Tray 4 is out of paper. Add paper to Tray 4. Printing is degraded; All other Apps are unaffected."`，`printer-is-accepting-jobs=true`，`queued-job-count=0`，model `Xerox VersaLink B7035`。`printer-supply` / `printer-state-message` 不支持；耗材需走 SNMP。
- **SNMP v2c（UDP 161，community `public`，Printer MIB）**：
  - 耗材 `43.11.1.1`：`Toner Cartridge`（type 3 toner，unit 7 impressions）`17100/30000=57%`（SN805FD51D3B070000）；`Drum Cartridge`（type 9 opc）`62898/95300=66%`（SN802456873B070000）。
  - 纸盒 `43.8.2.1`（5 个，type 3 可拔纸盘 / 5 手送）：Tray 1 A4 `375/500=75%`；Tray 2 A3 `375/500=75%`；Tray 3 A4 `430/860=50%`；**Tray 4 A4 `0/860=0%`（status 17 = 不可用+严重告警）**；Bypass A3 `0/90=0%`。纸张 `Plain/Plain Reloaded`，纸盒状态、介质字段与 43.8.2.1 列定义对应。
  - 告警 `43.18.1.1`（当前 1 条）：index 178，severity `5=warningBinaryChangeEvent`，group `8=input`，groupIndex `4`，code `13=subunitEmpty`，time `7459000` ticks，description 同上（`074-451 Tray 4 is out of paper…Printing is degraded; All other Apps are unaffected.`）。另有 `hrDeviceStatus=3(running)`；`prtMarkerLifeCount=521536` 与 PJL 页数一致。
  - 实测并行陷阱：同时发 IPP+SNMP 会让 Xerox 网络栈都拖到超时（2.8s 两者 null）；串行先 IPP（~0.2s）再 SNMP（~0.35s）稳定。程序因此串行探测，PJL 只在剩余 ≤1s 时尽力而为（PJL 缺失时 SNMP 已能提供型号/序列号/页数）。

**实现**：

- `PrinterNetStatus.cs`：`IppResponseParser`（属性长度/文本标签/多值原因/alerts）、`IppStatusProbe`（仅 `http://host/ipp`，失败再 `/ipp/print`，总 1.8s）、`SnmpStatusProbe`（最小 BER GET/GETNEXT，snmp 总 3.6s，先 sysDescr 判可达，按列遍历耗材/纸盒/告警并用 suffix 取字段，walk 失败保留部分数据）、`PrinterStatusComposer` 纯函数合成。
- `PrinterStatus.cs`：`ProbeAsync` 串行 IPP → SNMP → PJL（IPP 为空走 PJL→SNMP；虚拟/离线不探测）；`PrinterStatusSnapshot` 新增 `ReadinessText/Tip/Level` 与 `Supplies/Trays/Alerts` 的文本、Tooltip、颜色等级。
- **可打印/不可打印**（历史记录；耗材规则已于 2026-12-27 微调，见顶部「碳粉 0% 可打印判定微调」）：`● 可打印`（绿，1）需后台就绪/打印中且 IPP state 3/4（或无 IPP 时 PJL 面板就绪/在线）且无阻断；单盒空/低、耗材低≤15%只作为 warning，不降级为主状态。`● 不可打印`（红，2）：离线、暂停、后台异常、SNMP severity=3、IPP state=5/不接受作业、无 IPP 的 PJL 面板非就绪、所有主纸盒都空、耗材 0%。`● 未知`（灰，0）：只有后台“就绪”而无 IPP/PJL 可确认；虚拟显示 `● 虚拟`。所有主纸盒空/耗材 0% 由 `BuildAlerts` 补合成严重告警，避免告警表只报单盒空时漏判。
- **UI**：状态位全部放在设备行右侧、刷新按钮左侧（两行小字，宽 `Sc(404)`、行高 `Sc(17)`×2）：行1 `● 可打印`/`● 不可打印`/`● 未知`（粗体）+ `设备：…` + `告警：…`；行2 `耗材：…` + `纸盒：…`；每个状态位可点击重探、AutoEllipsis+Tooltip。去掉了中间版本的独立状态行，`MinimumSize` 保持 **880×520**，880 下下拉框仍完整显示默认长打印机名；`设备：缺纸`不再被 SNMP 单盒 warning 覆盖（当前为 `● 可打印` + `设备：就绪` + `告警：纸盒4 缺纸` + 黄色纸盒/告警位）。
- 测试：`tests/DocxPrint.Tests/PrinterNetStatusTests.cs`（当前实测数据、无 PJL、空闲无告警、卡纸严重告警、IPP 处理中/停止/暂停、仅 IPP、仅 PJL HP、虚拟/离线/后台异常、低耗材/低纸量、所有主盒空、PJL 面板卡纸、仅 SNMP 未知、IPP 解析成功/错误状态/垃圾）；`dotnet build -warnaserror` 0 警告，`dotnet test` 全部通过（数量以实际输出为准）。

**验证**：临时控制台直连 `IppStatusProbe`/`SnmpStatusProbe` 实测串行 IPP ~0.24s、SNMP ~0.54s、完整 `ProbeAsync` ≈1.5s（偶发打印机网络栈刚被并行压过时 ~5s，仍能出结果）；实际启动新界面（Win10 100%）在 **880×520** 与 1000×700 下，显示 `● 可打印`、`设备：就绪`、`告警：纸盒4 缺纸`、`耗材：碳粉 57% · 感光鼓 66%`、`纸盒：1 75% · 2 75% · 3 50% · 4 空 · 旁路 空`，右栏底部按钮完整可见、默认打印机名完整；未打印任何作业（只读探测）。**未实机触发卡纸/门开/停止/缺粉等故障状态**：其映射与阻断结论由单测覆盖，灯/门等物理状态无法在不干扰打印机的情况下制造；`正在打印` 仍只表示设备忙，不区分来源。

### HP M128fn 状态误报修复与详情增强（2026-12-22）

**实测对象**：HP LaserJet Pro MFP M128fn（产品号 CZ184A，序列号 CNBKLCN81J，固件 2016-09-26，IP `192.168.2.36`，标准 TCP/IP RAW 9100，驱动 `HP LaserJet Pro MFP M127-M128 PCLmS 11.21.00.2679`）。固件较老，是本次误报的来源。

- **IPP**：支持 1.0/1.1/2.0；`/ipp` 与 `/ipp/print`（80/631 明文 HTTP）；`uri-security-supported=none`，无 IPPS；document-format 为 `image/urf`、`application/PCLm`、`application/octet-stream`、`image/jpeg`，不支持 PDF/PWG Raster；`sides-supported=one-sided`、`color-supported=false`、21 ppm、`page-ranges-supported=false`。
- **误报**：16:40–17:47 间多次查询 IPP：`printer-state=3` 空闲、`reasons=none`，但 `printer-is-accepting-jobs=false`、`queued-job-count=3`；同时 IPP Get-Jobs(not-completed) 为空、Validate-Job 返回 0x0000、EWS 状态 ready、Windows 队列为空。17:47 复查时打印机 IPP 已恢复 `accepting=true / queued=0`（误报暂时消失，无法稳定复现），因此判定按“用 Validate-Job 复核”实现，并用单测覆盖三种结果。
- **Validate-Job**：`IppStatusProbe.ValidateJobAsync` 仅在 IPP `accepting=false` 且 state 3/4 时调用；2.5s 超时，试 `/ipp` → `/ipp/print`；仅 `0x0000=Accepted`、`0x0506=Rejected`，其余 Inconclusive。请求不带文档数据，不创建真实作业、不出纸；实测 C# 调用返回 Accepted。
- **SNMP**：`sysDescr=HP ETHERNET MULTI-ENVIRONMENT`（不能当型号），`hrDeviceDescr=HP LaserJet Pro MFP M128fn`；`hrPrinterStatus=3`；耗材 1 条 CC388A 90%；纸盒/告警/序列号/页数表为空或 0。Compose 的型号改为优先 IPP model，其次 SNMP（已改用 `hrDeviceDescr`）。
- **PJL**：`@PJL INFO STATUS` 只回 `CODE=10001`（无 `ONLINE=`/`DISPLAY=`）；`@PJL INFO PAGECOUNT` 回 10001（与 HP 网页累计印量 41849 不一致，故有 EWS 数据时不再显示 PJL 页数）。按 HP PJL 资料 10001=READY(online)、10002=ready(offline)、10003=warm up；`TryProbePjlAsync` 提前结束条件加入 `CODE=`，`PjlStatusParser` 在缺 `ONLINE` 时按 code 推断。
- **EWS（只读，1.5s 总超时）**：`/DevMgmt/ProductConfigDyn.xml` 给序列号 CNBKLCN81J、产品号 CZ184A；`/DevMgmt/ProductUsageDyn.xml` 给累计印量 41849、卡纸事件 44、碳粉预计剩余 1250 页。仅对名称/驱动/型号含 HP 或 Hewlett-Packard 的队列请求；404/超时返回 null，不影响主状态；`HpEwsStatusProbe.Parse` 可用字符串单测。
- **HP 端口**：`TryResolvePjlHost` 增加 `Monitors\HP Standard TCP/IP Port\Ports\<端口>` 回退，并支持 `IP_<IP>` 端口名兜底；HP 端口队列之前只显示“未知”（`仅后台状态`）的根因是只读标准端口注册表。仍推荐标准 TCP/IP。
- **UI**：右栏底部新增「打印机详情」（初始禁用，探测成功后启用）；打开 `DeviceDetailsForm` 显示 `snapshot.Tooltip`，含复制诊断信息、打开打印机网页。顶部设备行不增加按钮，避免挤占下拉框（曾试过顶行加「详情」，880 下下拉框从 299 缩到 220、默认队列名被截断，已撤回）。880×520 与 1000×700 截图验证。
- **测试**：`PrinterNetStatusTests` 新增 Validate-Job 接受/拒绝/未确认、能力/多值属性解析、驱动/端口/EWS 详情；`PrinterStatusTests` 新增 CODE-only PJL 与 HP 端口；新增 `PrinterDetailsTests`（EWS 解析）。`dotnet build -warnaserror` 0 警告，`dotnet test` 全部通过（数量以实际输出为准）。实际探针：`ProbeAsync` 约 1.3s（IPP ~1.0s + SNMP/PJL/EWS 其余），显示 `● 可打印`、正确型号/固件/序列号/产品号、能力与 41849 页等。
- **未实机出纸验证**：本轮只做只读探测与 GUI 打开/关闭详情；打印机 IPP 误报在 17:47 前可复现，但修复验证时已恢复 `accepting=true`，故“accepting=false → Validate-Job → 可打印”的完整链路由单测与 Validate-Job 实测结合验证，未等到打印机再次误报。HP 网页数据为只读补充；M128fn 无纸盒余量数据。

### 设置（2026-12-15 重做）

- 分组与文案见 README「设置」；数值范围/步长不变（超时 10–3600/10s，卡死 10–3600/10s，日志 0–3650/5 天），滚轮一格一步不变。
- 关闭自动检查 → 自动下载 checkbox 置灰（`AutoInstallUpdate` 保留勾选值；主窗口日志用 `AutoCheckUpdate && AutoInstallUpdate` 记录实际生效值）。
- 「恢复默认」只重置字段并写状态行，不保存；确定才应用。默认值来自 `new AppSettings()`。
- 紧凑布局：去掉旧版空余高度；`ClientSize=560x560`，约 576x599；验证了恢复默认、自动下载联动、取消关闭、文案不裁切。截图 `docs/screenshot-settings.png`。
- 按钮顺序：左下「打开配置与日志目录」「恢复默认」，右下「确定」「取消」（确定在左、取消在右，经典 Win32 顺序；`FlowDirection.LeftToRight`，`AcceptButton`/`CancelButton` 保持）。

### 关于与诊断（2026-12-15）

- `AboutForm`：图标/名称/版本、说明与免责声明、运行环境（系统 / .NET / WPS / 程序目录 / 数据目录）、链接行、状态行、复制诊断/检查更新/关闭。`检查更新…` 通过 `CheckUpdateRequested` 关闭后调主窗口 `OpenUpdateDialog()`，不复用/复制更新逻辑。
- `AppDiagnostics`：只读 `KWPS.Application` 注册与 `HKCU/HKLM\Software\Kingsoft\Office\6.0\Common` 版本的 `WPS` 状态；不创建 WPS COM、不枚举打印机；诊断文本不含文档内容/文件名/打印机列表。
- 产品名统一 `AppInfo.DisplayName`（文印助手）。
- 验证：真实窗口截图、复制诊断（剪贴板内容）、检查更新关闭 About 后底部显示“已是最新版本”；`docs/screenshot-about.png`。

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

目前覆盖 `UpdateService` 的版本解析（含四位版本及与程序集版本比较）、历史资产选择（按部署方式匹配）、自包含体积判断与 Gitee 镜像 URL 生成，`AppInfo.FormatVersion` 的三位/四位显示，`SplitLayoutMath` 的日志区高度夹取，`UpdateInstaller` 的更新包准备/替换/还原/校验（含只读目标、只读新文件），`PrintPlanBuilder` 的日常/旧封面/新按页分打分段、页数公式、`Collate`、单页范围解析与校验，`PrinterStatus` 的 PJL 解析/状态位/端口解析，`PrinterNetStatus` 的 IPP 解析与状态合成（可打印/不可打印、耗材/纸盒/告警），`ReleaseNotesFormatter` 排版，`AppDiagnostics` 诊断文本，`AppSettings` 模式记忆；`DailyFeaturesTests` 覆盖文件类型识别、日常设置往返/旧配置默认、多段页范围（全角、排序、合并、非法/越界、空=全部）、多范围/多份/间隔/`perCopyJobs` 计划展开、PDF 页数解析（未压缩页对象、Flate 压缩 ObjStm、垃圾输入）、PDFXEdit 原生参数串与多段/多份重复路径、`WpsSpreadsheetPrint.ParsePortAlias`（NeXX 解析/过滤 TS 重定向）、`TryGetActivePrinter` 空名称、`BuildWorksheetJobs`（按工作表序号展开、多份顺序、去重合并、越界/非法/份数 0 拒绝与“工作表”措辞）。自动清空和逐文件完成日志目前由真实 GUI 用例验证（成功全清/失败保留），UI 方法为私有未单测。测试数量以实际输出为准，不在文档里写死。纯逻辑改动应补用例；测试项目是唯一允许引用第三方 NuGet 包的地方。

## 发布自动化

> 流程（含轻量/完整两套、参数、版本号与文档分工）唯一来源是 [CONTRIBUTING.md](../CONTRIBUTING.md)。默认只本地 commit；发版必须得到用户明确确认后再加 `-Yes`。

- `tools/release.ps1`：**light**（微小修复，第四位）自动完成 build/test → 版本/CHANGELOG 收口 → 从 CHANGELOG 生成 `docs/release-notes/vX.md` → commit/tag/push → 等 CI → 读资产哈希 → `mirror-gitee.ps1` 镜像 → `gh release edit --latest`。**full** 额外调用 `tools/verify-upgrade.ps1` 做上一正式版→新版本的实际升级（Gitee 默认下载、弹窗截图、确认后安装、SHA256/关于版本、最小化/最大化/缩放/拖动分隔条、`LogHeight` 合法），成功后自动把验证记录追加到本文末尾“自动发布验证记录”标记区、替换 `docs/screenshot-update.png` 并提交推送。
- 手动只需：代码 + `CHANGELOG.md [Unreleased]`（或轻量用 `-Note`）；确有变化才改 README/AGENTS/本文的手工验证。**不再手写 release notes，也不逐版手改验证记录/截图**。`-PrepareOnly` 只生成文件供检查，不提交；不带 `-Yes` 只预览。
- 完整模式的可自动化范围：升级链路 + 分栏通用压力；真实打印/WPS/打印机相关的特性验证仍需按上文手工做并写进本文（脚本不会替你做）。
- 应急手工兜底：按 `tools/release.ps1` 内相同顺序（build/test → 版本+CHANGELOG → 生成 notes → commit/tag/push → CI → mirror-gitee → gh release edit）；原则不变：先 CI 资产，再 Gitee 镜像，再验升级。

从 1.4.0 起每次发布只提供框架依赖单文件；不再附带带运行时版本（1.3.1 为最后一个）。接手说明见根目录 `AGENTS.md`。

## 自检模式

```powershell
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1
```

无界面执行完整链路，退出码 0 表示全部成功。修改打印相关代码后建议先运行自检。

`--selftest` 的文件夹现在识别 `.docx/.doc/.xlsx/.xls/.pdf`（此前仅 Word），仍把 `[份数] [页码范围]` 传给 `PrintOptions`（不传间隔，默认 0）；范围同样支持 `3`、`2-5`、`1,3,5-7`，其中 Excel 按工作表序号理解。GUI 外的引擎/混合批次/间隔验证可用临时 `out\EngineProbe`（不入库），最终以真实界面/队列观察为准。

## 设计取舍

- 不使用 `System.Printing`：.NET 5+ 已移除该类库，改为直接调用 winspool，也不引入 WMI
- 不引入第三方 NuGet 包：保持零依赖，构建快、供应链简单
- PDF 不引入渲染库：Windows 自带 WinRT PDF 在本机不可用（`REGDB_E_CLASSNOTREG`），改用电脑默认的 PDF-XChange Editor 命令行；表格用 WPS 表格直接 `Worksheet.PrintOut`（不导出临时 PDF）
- 不做静默自动安装：自动下载可选（默认开），但替换/重启必须由用户在更新弹窗点「立即更新并重启」；先下载到临时目录、由独立进程完成覆盖
- 不实现打印预览：WPS 自带预览，工具无需重复实现
- 串行为硬性约束：并发提交会打乱打印机作业顺序，属于正确性问题而非性能问题

## 自动发布验证记录

<!-- release-verification:start（由 tools/release.ps1 -Mode full 自动追加，勿手改） -->
- **v1.5.0 发布验证（自动，2026-12-21）**：实际 v1.4.4.3 → v1.5.0 升级通过；Gitee 默认下载到已就绪约 7.3 秒；弹窗 v1.4.4.3 → v1.5.0、约 413 KB、已下载并校验；点安装前 exe 仍为上一版；安装后 423539 bytes、SHA256 `7EC35018323FBF36FAA67CE49F0A96A06D7B5A6D40AF702873C86E856E04206E`（与 GitHub CI 资产一致）；最小化/还原、最大化/还原、缩放到 700×400/200×100、拖动日志分隔条后正常关闭无错误框，LogHeight=180。
- **v1.5.1 发布验证（自动，2026-12-25）**：实际 v1.5.0 → v1.5.1 升级通过；Gitee 默认下载到已就绪约 7.6 秒；弹窗 v1.5.0 → v1.5.1、约 563 KB、已下载并校验；点安装前 exe 仍为上一版；安装后 576627 bytes、SHA256 `28C44EC6033695CC159A4011F7226C59CE025E04BA3ED5826D462CAD719C8EFF`（与 GitHub CI 资产一致）；最小化/还原、最大化/还原、缩放到 700×400/200×100、拖动日志分隔条后正常关闭无错误框，LogHeight=180。
- **v1.5.2 发布验证（自动，2026-12-25）**：实际 v1.5.1 → v1.5.2 升级通过；Gitee 默认下载到已就绪约 7.6 秒；弹窗 v1.5.1 → v1.5.2、约 568 KB、已下载并校验；点安装前 exe 仍为上一版；安装后 582259 bytes、SHA256 `2CC8267841BF414F2177429C20EFBDFC5CA2B0FB5A02E18DDEF1677270A5BEB3`（与 GitHub CI 资产一致）；最小化/还原、最大化/还原、缩放到 700×400/200×100、拖动日志分隔条后正常关闭无错误框，LogHeight=180。
- **v1.5.3 发布验证（自动，2026-12-29）**：实际 v1.5.2 → v1.5.3 升级通过；Gitee 默认下载到已就绪约 9.5 秒；弹窗 v1.5.2 → v1.5.3、约 606 KB、已下载并校验；点安装前 exe 仍为上一版；安装后 621244 bytes、SHA256 `7748934FEBE0FBF3EFB5E68F4D2229EA9B36AE323A85153F0790EC4AC8F98CF8`（与 GitHub CI 资产一致）；最小化/还原、最大化/还原、缩放到 700×400/200×100、拖动日志分隔条后正常关闭无错误框，LogHeight=180。
- **v1.5.4 发布验证（自动，2026-12-31）**：实际 v1.5.3 → v1.5.4 升级通过；Gitee 默认下载到已就绪约 9.1 秒；弹窗 v1.5.3 → v1.5.4、约 699 KB、已下载并校验；点安装前 exe 仍为上一版；安装后 716476 bytes、SHA256 `B9B88D32BC298C60A2B81C5EF16AF7F032843B5CA9FC4890DDD43800CD1BC140`（与 GitHub CI 资产一致）；最小化/还原、最大化/还原、缩放到 700×400/200×100、拖动日志分隔条后正常关闭无错误框，LogHeight=180。
<!-- release-verification:end -->
