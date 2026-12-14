# 开发说明

面向要改代码的人。用户请回 [README](../README.md)。

## 结构

```
src/
├─ Program.cs      入口：单实例互斥、DPI、全局异常兜底、--selftest 自检模式
├─ MainForm.cs     全部 UI（纯代码构建，无 designer 文件）
├─ PrintEngine.cs  打印引擎：STA 线程 + WPS COM + 卡死看门狗
├─ Spooler.cs      winspool P/Invoke：枚举打印机、读队列、清空队列
├─ UpdateService.cs GitHub Releases 版本检查
├─ AppInfo.cs      版本号与仓库地址（改名只改这里）
├─ AppSettings.cs  配置读写（%LOCALAPPDATA%\DocxPrint\settings.json）
└─ AboutForm.cs    关于对话框
```

## 线程模型（改代码前必须看懂）

```
UI 线程 ──创建──▶ STA 线程（PrintEngine.RunCore）
   │                    │
   │◀── IProgress ──────┘  进度回调，Progress<T> 自动切回 UI 线程
   │
   └─ BeginInvoke ──▶ 后台探测打印机状态后的界面刷新
```

三条铁律：

1. **WPS 的 COM 对象只能在 STA 线程上碰。** `Task.Run` 用的是 MTA 线程池，直接在里面
   `Activator.CreateInstance` 会炸。引擎刻意用 `new Thread(...).SetApartmentState(STA)`。
2. **UI 线程不做任何阻塞操作**：不碰 COM、不查打印机状态、不读大文件。打印机状态探测
   放在 `Task.Run` 里，回来后 `PostToUi()` 切线程。
3. **取消只表示"不再送新的"**：`CancellationToken` 在每份之间检查，当前这份仍会交给后台，
   避免打印机里留下半份作业。

## 完成判定

`PrintOut` 只是把作业交给 spooler，**不代表打完**。实测 WPS 500ms 就返回，
`BackgroundPrintingStatus` 立刻归 0。

真正的判定是轮询 `EnumJobs`：

```
送出 → 队列里看到作业 → 队列排空 → 这份完成
```

刚送出时队列可能还没反映，所以给了 2.5 秒宽限；`TimeoutSec`（默认 180s）兜底离线打印机。

## 卡死看门狗

WPS 遇到密码保护文档、损坏文件、字体缺失、宏警告时会弹**模态对话框**，
此时 `Documents.Open` / `PrintOut` 永不返回，没有"安全中断"的办法。

`HangWatchdog` 的做法：超过 `HangSeconds`（默认 120s）没有心跳，就杀掉**我们自己启动的**
`wps.exe` 进程——COM 调用会立刻抛异常，引擎随即重建实例并重试这一份。

只有实例是我们创建的时候才杀（启动时 `Documents.Count == 0` 判定）。
如果连的是用户正在用的 WPS 实例，看门狗不会动手，只记录日志。

## 清空队列的权限问题

`PRINTER_CONTROL_PURGE` 是打印机级操作，**必须管理员权限**（实测普通权限一律返回 5）。
所以策略是：先试 PURGE，失败就逐条 `SetJob(JOB_CONTROL_CANCEL)`——自己的作业能清掉，
别人的会失败并如实报出来。

## 构建与发布

```powershell
dotnet build   src/DocxPrint.csproj -c Release -warnaserror
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false -o publish
```

推送 `v*` 标签会触发 `.github/workflows/release.yml`：产出框架依赖包 + 自包含包 +
`SHA256SUMS.txt`，并创建 Release。

## 自检模式

```powershell
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1
```

无界面跑完整个链路，退出码 0 表示全部成功。改完打印相关代码，**先跑这个**再开界面点。

## 设计取舍

- **不用 System.Printing**：.NET 5+ 已移除，直接 P/Invoke winspool，也别引入 WMI
- **不引入 NuGet 包**：零依赖是刻意的
- **不做自更新**：替换运行中的 exe 要处理权限、杀软、文件占用，收益不抵成本，只提示下载
- **不做打印预览**：WPS 自己能预览，工具不该重复实现
- **串行是硬约束**：并发送印会让打印机的作业顺序错乱，这不是性能问题而是正确性问题

## 已知坑

- PowerShell 5.1 读无 BOM 的 UTF-8 脚本会按 GBK 解码，导致中文乱码；脚本要么带 BOM，要么用 `pwsh`
- 本机若装了 GitHub 加速器（把 github.com 指到 127.0.0.1），`git push` 会失败，但 API 能用
