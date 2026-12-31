# 成套打印工作台设计

日期：2026-12-30 初版；2026-12-31 按可用性反馈重构为“清单优先”工作台。状态：已实现，未发版。

## 目标

把「成套打印」做成一个简单可核对的工作台，而不是规则配置器：

- 单套（主窗口当前列表）与按文件夹批量（多个子文件夹各成一套）共用同一界面、同一种清单、同一条执行/进度路径。
- **选文件夹后直接生成可打印清单**，不要求先建方案、不要求先懂通配符。
- 每组只显示**一张文件清单**：打勾=打印，按顺序从上到下；未勾选/被规则排除的文件灰显排在下方、不打印，打勾即可加入。
- 套数、范围等可一次修改并应用到全部组/全部同类项。
- 方案（规则）是可选的事后保存/复用/导出导入，不再是首次使用门槛；仍保留“不写死文件名/表名”的规则能力。
- 打印过程在“成套打印 · 进度”看板显示每组状态；失败/停止后在同一个看板提供「只继续未开始的组」或「结束并保留当前组」，不再用“是/否继续”弹窗。

## 主窗口入口

- 切换到「成套打印」后，右栏主按钮文本变为 **「成套清单…」**（空列表也启用），点击打开工作台。
- 提示行右侧仍保留快捷链接 **「按文件夹成套…」**，直接以“按文件夹生成”来源打开工作台。
- 右键列表/空列表提供「成套清单…」。
- 原先独立的「每项范围…」对话框（`SetRangesForm`）已删除；成套模式不再显示/不提供只读的「规则预览…」，核对和修改范围都在工作台完成。其他模式（日常/封皮）的「规则预览…」保持不变。
- 工作台打开时主窗口被模态锁定；工作台只生成冻结晶单并返回，实际打印由主窗口启动，因此打印开始时工作台关闭、立即显示独立的“成套打印 · 进度”看板（同一套视觉与信息结构）。

## 清单模型

| 层 | 类型 | 说明 |
|---|---|---|
| 规则方案 | `SetScheme` / `SetSlotRule` | 分组方式、默认套数、项位规则；只存规则，不含源路径/文件清单/打印机 |
| 草稿 | `SetBatchDraft` → `SetBatchGroupDraft` → `SetBatchItemDraft` | 可编辑；本组全部支持文件都在 `Items` 一张表里，`Included` 决定是否打印 |
| 确认计划 | `SetBatchPlan` → `SetBatchGroup` | 冻结清单；每组内部仍是现有 `SetPrintPlan`（`SetPrintItem` + Copies），按现有串行引擎执行 |

`SetBatchItemDraft` 关键字段：

- `SortOrder`：稳定打印顺序值（规则项位顺序/手动顺序）；打勾只改变是否打印，不改变顺序。
- `SlotIndex/SlotRole/Required`：来源项位（手动/补入项为 -1）。
- `Included`：是否打印；`PendingDecision`：是否属于“多个候选待选择”。
- `Range`：打印范围原始串（Word/PDF 页、Excel 工作表序号；空=全部）。
- 界面显示时：`NormalizeItemOrder` 按 `SortOrder` 排序并把 `Included=true` 的项放前面（C# `OrderBy` 稳定排序）；`BuildPlan` 里对 Included 项按 `SortOrder` 生成 `SetPrintPlan`，保证打印顺序不受勾选/显示重排影响。

## 自动生成（无需先建方案）

`SetBatchPlanner.CreateAutoScheme()` 是数据化的默认规则，内置名称 `SetBatchPlanner.DefaultSchemeName = "华锦签证"`（不是写死项目名/文件名；方案内容仍可另存、编辑、导出导入）：

1. 分组：每个一级子文件夹一组（`PerSubfolder`）；根目录散落文件只提示不参与。
2. 项位顺序：Word → PDF → Excel；Excel 默认范围 `1`（只打第 1 张工作表）；Word/PDF 留空=全部页。PDF 项位 `MultiMatch=All`：文件夹里有几张 PDF 就全部自动勾选、每张全部页（按文件名自然顺序），不因多个 PDF 而阻塞或丢弃。
3. Word 项位默认排除 `*j114*`（不区分大小写，只匹配文件名，排除优先）：同文件夹里的 J114 Word 默认不打印；其他被排除/未命中的支持文件同样不会丢。
4. Word/Excel（Confirm）：同类型只有一个文件 → 自动勾选；多个候选（且未被排除）→ 不擅自选择，全部不勾选并标为待确认，必需项没有候选则报错，可选项没有候选则跳过；默认规则三个项位均非必需，所以缺少某类型的文件夹不会因此被卡住。PDF 为 All，见上。
5. 默认方案可随时在“方案”菜单里另存为自定义方案、编辑高级规则、导出/导入；`CreateStarterScheme()`（供“保存/新建高级方案”种子）的 Word 项位也带默认 `*j114*` 排除、PDF 也为 All。“华锦签证”为内置保留名：保存自定义方案时拒绝同名（另存默认建议“华锦签证 副本”），导入同名自动加“ 导入”区分，内置默认不占方案库。
6. 每个 `SetBatchGroupDraft.Scheme` 记录生成该套组时的方案；`ValidateGroup` 使用 `group.Scheme ?? draft.Scheme`，所以自由清单里混合不同方案/手动组时各自按自己的规则校验。

### 未采用/被排除文件仍可勾选

`Scan` 把规则排除或未选中的支持文件放入 `group.Unused`（带原因）。工作台在生成文件夹草稿时调用 `AppendUnusedAsExcludedItems`：

- 追加到本组同一个 `Items` 清单，`SortOrder` 接在其后，`Included=false`，`SlotIndex=-1`、`Manual=true`；
- Excel 等默认范围按当前方案对应类型项位取值（自动规则下 Excel 为 `1`）；
- 界面灰显在下方，用户打勾即可改为打印；`group.Unused` 清空（避免两套视图）。

### 待选择候选项

- `Confirm` 且多个命中：`PendingDecision=true`、`Included=false`。
- `ValidateGroup`：某槽位仍有 `PendingDecision` 且一个也未勾选 → 阻塞错误“本组有 N 个「X」候选尚未选择…可点全部不打印”；若已勾选至少一个，其它候选项保留但不阻塞。
- 用户勾选任一候选时 `ResolveSlotPending(group, slotIndex)` 清除该位所有候选的待确认标记（已作出的选择）；「全部不打印待选择项」调用 `ResolveAllPendingAsExcluded` 清除整组待确认。必需槽位在清除后一个未选仍会提示必需项缺失。

## 单清单交互

- 左侧：套组卡片列表（自绘两行）——完整文件夹名 + `N 项 · X 套 · 就绪 / 需选择：X / N 个问题`；不截断名称关键部分。
- 右侧上方：当前组名、本组套数；有错误时显示浅红提示条（多条错误换行/悬停看全部）、有候选待选时显示「全部不打印待选择项」。
- 右侧文件表列：`打印`（复选框）、`顺序`、`文件`（可换行显示完整文件名，不截断关键信息）、`类型`、`范围`。
  - `范围` 显示成“全部页 / 工作表 1 / 页 1,3,5-7”等可读文字（`CellFormatting → DescribeScope`）；编辑时接受原始范围或可读写法（`NormalizeFriendlyRange` 识别“全部页/全部工作表/工作表 N/页 N”）。无效范围在汇总与提示条报错并禁用开始。
  - `将本项范围应用到全部同类`：按当前选中项的 `PrintFileKind`，把其 `Range` 写到整批所有同类型项（含未勾选/未采用项），即时刷新显示并提示应用数量。
  - `上移/下移`：仅在同组已勾选项之间调整 `SortOrder`。
- 顶部：
  - 来源单选：`当前列表（N）` / `按文件夹生成`；文件夹路径与选择文件夹仅文件夹来源显示；`方案：华锦签证 ▾` 菜单在**所有来源**都显示（含自由拖入/增删）。
  - `每组套数`（文件夹来源）或 `套数`（当前列表）——修改即写入全部组的 Copies；右侧 `本组套数` 只改当前组（当前列表来源隐藏）。
  - 文件夹来源且主窗口列表非空时显示提示“主窗口现有 N 个文件不参与本次打印”，悬停说明开始后主列表用于显示当前组。
  - 切换来源/文件夹/方案会重新生成草稿；本次勾选/顺序/范围/套数不写回方案。自由清单/当前列表里切换方案只影响之后新增文件夹/文件，不重建现有清单（见下节与方案菜单节）。
- 底部：`共 N 组 · M 项（勾选数） · 预计 X 次送印` + 校验结果；有任何错误时「开始打印（X 次送印）」禁用；否则确认生成 `SetBatchPlan`（手动来源为 1 组「当前清单」）。

## 增删、拖放与自由清单（2026-12-31 补充）

- **来源 Custom**：通过主窗口/工作台拖入文件夹、或从空来源点“新建空组”后进入无来源模式（两个来源单选都不勾选）；顶部提示“直接添加的套组：可继续拖入文件夹或文件”。仍可点任一来源重新生成（会先确认丢弃当前修改）。
- **拖入文件夹**：主窗口成套模式收到拖放目录（`AddPaths(fromDrop:true)`）时不向主列表散开，而是打开工作台并传入 `initialFolders`（以及同时拖入的散文件 `initialFiles`）。主窗拖放回调不能同步弹模态工作台：`OnDragDrop`/`WM_DROPFILES` 只取路径并 `QueueDropPaths`（`BeginInvoke`）到回调返回后再 `AddPaths`。工作台顶层用 `DragAcceptFiles + WM_DROPFILES` 接收拖入，统一走 `ImportPaths`；子控件（DataGridView/NumericUpDown 等独立 HWND）上的真实 Explorer 拖放覆盖尚未人工验证（见 DEVELOPMENT 的 Win11 UI 审计节）。
  - 文件夹顶层有支持的文档（docx/doc/xlsx/xls/pdf，忽略 `~$*`）→ 按当前方案（默认“华锦签证”：Word 排 J114、PDF 全部、Excel 表 1）用 `SingleFolder` 扫描成一个套组，套组名=文件夹名；被排除/未采用文件同样灰显在清单下方。
  - 文件夹顶层无支持的文档 → 按自然序展开其一级子文件夹，各自重复上述过程（拖入“刘浩宇”这样的父文件夹会自动展开 17 个套组）；无有效文档则不添加并提示。
  - 同一目录路径（忽略大小写）不会重复建组。
- **拖入文件 / 添加文件…**：散文件加入当前选中的套组；没有选中组时新建“拖入文件”套组；同组同路径去重，支持类型过滤。文件项默认 Included=true、范围取当前方案该类型默认值（Excel 默认 1）。空套组若尚未有文件，标“没有要打印的文件”并禁用开始，直到加文件或删除套组。
- **添加文件夹… / 新建空组**：左下「添加文件夹…」选择一个文件夹（父文件夹会展开其子文件夹）；「新建空组」创建唯一命名的空套组（新套组、新套组 2…），再用右侧「添加文件…」或拖文件加入。
- **增删与排序**：
  - 套组：左下「上移/下移」交换顺序；「删除本组」或选中组后按 Delete，确认后从本次清单移除（不删磁盘文件）。空组也可删。
  - 文件项：右侧「移除所选」或选中行按 Delete，从本组清单移除（不删磁盘文件；规则生成的文件也可移除，重新拖入/添加即可恢复）；勾选/取消仍由“打印”复选框控制，二者语义独立。
  - 所有改动即时刷新组卡片状态、当前组提示条、汇总（组数/项数/预计送印次数）和开始按钮状态。
- **误操作保护**：`_draftDirty` 在结构/勾选/范围/套数/批量范围/忽略候选等修改后置真，重新生成草稿后清零。切换来源、更换文件夹、切换方案、修改/删除/导入方案前若有修改会确认“重新生成清单会丢失当前修改”；关闭工作台（取消/X）且有修改时也会询问是否放弃；从“开始打印”离开（`_allowClose=true`）不询问。移除套组用 Yes/No 确认。
- **与执行的关系**：自由清单、拖入的套组、手动增删后的草稿与普通多组完全一样冻结成 `SetBatchPlan`，后续看板/串行/失败续打逻辑不变。

## 方案菜单与存储

`方案：<名称> ▾` 菜单：

- 华锦签证（默认规则：Word→PDF→Excel 表1；PDF 全部）；
- 方案库中的已保存方案列表（勾选当前）；
- 保存当前为方案…（打开 `SetSchemeForm`，预填当前规则与套数）；
- 编辑当前方案规则…（仅已保存方案）；
- 按当前方案重新生成文件夹套组…（仅当清单里有 Directory 非空的文件夹套组时可用）；
- 删除当前方案…；
- 导入方案文件… / 导出当前方案文件…。

方案切换语义：Folder 来源且已扫描出清单时，切换方案先确认丢弃当前修改再按新方案重扫；CurrentList/Custom 自由清单里切换方案**不改现有清单**，只影响之后新增文件夹/文件和默认范围。`ReapplySchemeToFolderGroups` 确认后 `ReapplyFolderGroupsCore` 仅重扫 Directory 非空的套组（保留组名/Copies，替换为当前方案 SingleFolder 扫描结果），手动新建的套组与文件保持不变（属于这些套组的手动修改会被覆盖）。

方案文件/库格式与校验沿用上一版：

- 导出 `.set-scheme.json`：`kind=docxprint.set-scheme`、`schemaVersion=1`、`scheme`（UTF-8、缩进、中文不转义；不含源路径/文件清单/打印机）。
- 本机库 `%LOCALAPPDATA%\DocxPrint\set-schemes.json`：`kind=docxprint.set-schemes`、`schemaVersion=1`、`schemes[]`。
- 校验：名称≤80、1–20 个项位、项位名≤40、通配符≤200、默认套数 1–999、范围复用 `SetPrintPlanBuilder.ValidateItem`；导入单文件上限 1 MB；更高版本/错误 kind/畸形 JSON 明确报错且不修改方案库。同文件冲突三选：替换已有/另存副本（`名字 (n)`）/取消。写临时文件后 `File.Move(overwrite:true)`；损坏库读取给警告不改文件，下次保存先备份 `.corrupt-时间.bak`。
- 不写入 `AppSettings`/SchemaVersion；方案是可选规则，不影响默认规则流程。

## 执行与进度看板

`MainForm`：

- `OpenSetBatchWorkbench(preferFolder)`：
  - 以主列表路径/范围/套数为“当前列表”来源输入；`initialFolder` 默认取首项所在文件夹的父目录（方便直接切文件夹来源）。
  - `SetBatchForm.ShowDialog` 确认后取 `Plan`，创建 `SetBatchProgressForm(plan)`、`WireBatchBoard(board)`、`board.Show(this)`，再 `StartSetBatchAsync(plan, board)`。
  - 不再先清空主列表；进入每个组时由 `LoadSetGroupIntoList` 用该组清单替换主列表（原有文件在开始前已明确提示不参与）。
- `StartSetBatchAsync(plan, board)`：校验模式/打印机（离线/需交互确认一次），设置 `_batchRunning=true`、保存原始套数/原始计划/计数器并锁定 UI，`board.PrepareRun()`，`await RunSetBatchRoundAsync(plan, board)`。
- `RunSetBatchRoundAsync(roundPlan, board)`：
  - `SetBatchRunState` 按组推进；`FindOriginalGroupIndex` 用对象引用在原计划中定位看板行（续打计划复用原组对象）。
  - 每组：`board.BeginGroup(originalIndex)` → `LoadSetGroupIntoList` → 用该组套数显示在主套数框 → `RunSetPlanCoreAsync(group.Plan, originalIndex+1, original.Groups.Count, group.Name)`。
  - `RunSetPlanCoreAsync` 在每个项开始前调用 `board.UpdateItem(...)` 显示第几组/第几套/第几项/文件/范围；组完成调用 `board.CompleteGroup(originalIndex, ok)`。
  - 某组失败/告警/停止即 `break`，不再启动后续组；`board.MarkRemainingNotStarted()` 将剩余等待行标为“未开始”。
  - 若全部成功：`board.ShowAllSucceeded(total)` → `FinalizeSetBatchSuccess`（解锁、恢复主套数、主进度“成套完成：N/N 组”等）。
  - 若失败/停止且还有未开始组：`_setBatchPendingPlan = state.CreateContinuationPlan()`，保持 `_batchRunning=true` 且 `_batchAwaitingDecision=true` 锁定 UI；`board.ShowDecision(成功数, 失败数, 未开始数)` 显示「只继续未开始的组」「结束并保留当前组」；主进度显示停在当前组/成功/失败/未开始摘要；此时停止按钮禁用。否则（无未开始组）`board.ShowDecision(...,0)` 并 `FinalizeSetBatchStopped` 立即收口。
- 看板事件（`WireBatchBoard`）：
  - StopRequested → 主窗口 `_btnStop.PerformClick()`。
  - ContinueRequested → `ContinueSetBatchAsync(_setBatchPendingPlan, board)`：要求仍锁定且处于等待决定；清除等待标志与待续计划，`board.BeginContinuation(count)`，`SetRunningUi(false)` 使停止按钮恢复可用，`await RunSetBatchRoundAsync(continuation, board)`。续打只含从未开始的 Pending 组，已成功/失败/当前组不进入 `CreateContinuationPlan()`。
  - FinishRequested → `FinalizeSetBatchStopped`（看板点击结束或带未开始组时关闭确认后）。
  - 处理器带异常捕获并记录“[错误] 继续未开始的组失败…”，若仍处于批次锁定则收口，避免未观察任务异常。
- `FinalizeSetBatchStopped`：解锁、恢复主套数/主列表空时计数、主进度“成套中断：成功 x/y 组，失败/停止 z 组，未开始 n 组”、日志“[成套] 结束…”。失败/当前组列表保留（给人工补打/核对）。
- `StartPrintingAsync` 对 `setContext != null` 的成套项不再弹“有 N 份失败”/异常 MessageBox，统一由看板呈现；非成套模式不变。
- `SetBatchProgressForm`：独立非模态窗（Owner 主窗），显示总体标题/进度条/当前项两行/各组自绘行/底部按钮；运行中关闭时提示先停止，等待决定时关闭需确认结束并触发 `FinishRequested`。按钮状态：运行中仅「停止」；等待决定显示「只继续未开始的组」（有 Pending）+「结束并保留当前组」；结束/成功显示「关闭」。

## 约束与不做

- 不改打印引擎、串行队列语义、停止语义、成套装订方式；不合并跨文件作业，不自动补打剩余。
- 不保存跨重启的批次进度；方案中没有路径与文件清单；单套与批量共用 1 份清单交互。
- `SetRangesForm` 与成套模式旧只读预览入口退役；其他打印模式的现有设置/规则预览/封面逻辑不动。
- 子窗体统一通过 `UiFormFit.Configure` 使用 96-DPI 基准的 `AutoScaleMode.Dpi` + `Dock/Anchor/TableLayout`（不是 `AutoScaleMode.Font`）；工作台默认 1040×640（最小 900×560），进度看板 820×560（最小 720×480），100%/150% 与最小窗均纳入截图验证，真实 Win11 首次即高缩放仍需人工目视。被打开模态窗的菜单项延后到菜单关闭后执行。
- 默认 Word 排除 `*j114*` 只是可编辑默认值；其他项目可在“保存/编辑高级规则”中改，或导入自己的方案。
