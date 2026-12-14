# 开发说明

面向需要修改代码的开发者。使用者请参阅 [README](../README.md)。

## 目录结构

```
src/
├─ Program.cs      入口：单实例互斥、DPI 设置、全局异常处理、--selftest 与更新器模式
├─ MainForm.cs     界面（纯代码构建，无 designer 文件）
├─ PrintEngine.cs  打印引擎：STA 线程、WPS COM 调用、卡死看门狗
├─ Spooler.cs      winspool 互操作：枚举打印机、读取队列、清空队列
├─ UpdateService.cs  版本检查与更新包下载
├─ UpdateInstaller.cs  就地更新（解压、覆盖、重启）
├─ SettingsForm.cs   设置对话框
├─ UpdateForm.cs     更新提示对话框
├─ AboutForm.cs      关于对话框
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

## 构建

```powershell
dotnet build   src/DocxPrint.csproj -c Release -warnaserror
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false `
  -p:PublishSingleFile=true -o publish
```

产出一个约 250 KB 的单文件可执行程序，需目标机器安装 .NET 8 桌面运行时。

推送 `v*` 标签会触发 `.github/workflows/release.yml`：
构建单文件版本、生成 `SHA256SUMS.txt` 并创建 Release；
主版本号变更（`x.0.0`）时额外附带自包含压缩包。

## 测试

```powershell
dotnet test tests/DocxPrint.Tests/DocxPrint.Tests.csproj -c Release
```

目前覆盖 `UpdateService.ParseVersion` 的版本解析。纯逻辑改动应补用例；测试项目是唯一允许引用第三方 NuGet 包的地方。

## 发布流程

1. 改 `src/DocxPrint.csproj` 的 `<Version>`
2. 在 `CHANGELOG.md` 顶部「未发布」下写条目
3. 新建 `docs/release-notes/vX.Y.Z.md`
4. 提交（`release: 文印助手 X.Y.Z`）→ `git tag vX.Y.Z` → `git push origin main --tags`
5. CI 自动出 `DocxPrint-vX.Y.Z-win-x64.exe` 与 `SHA256SUMS.txt`
6. 用 `gh release edit vX.Y.Z --notes-file docs/release-notes/vX.Y.Z.md --latest` 写入正式说明

自包含包只在 `x.0.0` 由 workflow 自动附带。接手说明见根目录 `AGENTS.md`。

## 自检模式

```powershell
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1
```

无界面执行完整链路，退出码 0 表示全部成功。修改打印相关代码后建议先运行自检。

## 设计取舍

- 不使用 `System.Printing`：.NET 5+ 已移除该类库，改为直接调用 winspool，也不引入 WMI
- 不引入第三方 NuGet 包：保持零依赖，构建快、供应链简单
- 不做自更新下载器式的后台替换：仅在用户点击后执行，且先下载到临时目录、由独立进程完成覆盖
- 不实现打印预览：WPS 自带预览，工具无需重复实现
- 串行为硬性约束：并发提交会打乱打印机作业顺序，属于正确性问题而非性能问题

