# docx 批量打印

[![release](https://img.shields.io/github/v/release/n9isw274rt/docx-batch-print?color=blue)](https://github.com/n9isw274rt/docx-batch-print/releases/latest)
[![downloads](https://img.shields.io/github/downloads/n9isw274rt/docx-batch-print/total)](https://github.com/n9isw274rt/docx-batch-print/releases)
[![license](https://img.shields.io/github/license/n9isw274rt/docx-batch-print)](LICENSE)
[![.NET](https://img.shields.io/badge/.NET-8.0-512bd4)](https://dotnet.microsoft.com/)

把一堆 `.docx` 一次拖进来，按顺序、按你选的打印机打出去。**不需要装 Word**，但需要 WPS。

![界面截图](docs/screenshot.png)

## 它解决什么问题

- 手头有几十份合同的 docx，要一份份打开、按 Ctrl+P、点确定——重复劳动
- 打印任务一多，打印机的作业顺序就乱了，纸出来的顺序对不上
- 打到一半不知道卡在哪一份，只能干等

这个工具把这些收成一步：拖进来 → 选打印机 → 开始。它**一次只送一份**，
等打印队列真的空了才送下一份，所以顺序不会乱；每份的状态和耗时都写在列表里。

## 下载与安装

1. 到 **[Releases](https://github.com/n9isw274rt/docx-batch-print/releases/latest)** 下载 `DocxPrint-vX.Y.Z-win-x64.zip`
2. 解压到任意目录（不要在压缩包里直接双击）
3. 双击 `DocxPrint.exe`

就这三步。文件名带 `selfcontained` 的那个包体积大十倍，但**不需要装运行时**，
适合装软件要审批的电脑。

### 第一次运行的两个拦路虎

**① 弹"需要安装 .NET"**
程序基于 .NET 8。点弹窗里的链接装 [.NET 8 Desktop Runtime (x64)](https://dotnet.microsoft.com/download/dotnet/8.0) 即可，装完重新运行。
不想装就用 `selfcontained` 那个包。

**② 弹"Windows 已保护你的电脑"**
因为没有数字签名。点 **更多信息 → 仍要运行**。
介意的话可以核对 Release 里的 `SHA256SUMS.txt`。

## 怎么用

| 做什么 | 怎么做 |
|---|---|
| 加文件 | 把 docx 或**文件夹**拖进窗口；或双击空白处选文件；或 `Ctrl+O` |
| 打给哪台打印机 | 顶部下拉选，带「（默认）」「（离线）」标记 |
| 打几份 | 顶部「份数」，滚轮一格 1 份 |
| 只打其中几份 | 选中行 → 右键「打印选中」，或直接双击那一行 |
| 删掉某个文件 | 选中 → `Delete` |
| 清空列表 | 右上「清空列表」，点了就清，会问都不问 |
| 清空打印机队列 | 右下「清空打印队列」——把打印机里排队的作业**全部**取消 |
| 看日志 | 左下进度条旁边，或右下「日志目录」，文件在 `%LOCALAPPDATA%\DocxPrint\logs` |

**「状态」列**：待打印 → 打印中… → 完成 / 失败 / 已取消。
失败标红、异常标橙，鼠标悬停看原因。

打印过程中只锁住参数，**不会卡界面**，可以随时点「停止」——当前这份会正常送完，
后面的不再送。

## 常见问题

**提示找不到 WPS？**
本工具通过 WPS 的接口送印，必须装 WPS Office。只有 Microsoft Word 的机器用不了。

**打印到一半不动了？**
多半是 WPS 弹了对话框（文档有密码、文件损坏、字体缺失、宏警告）。
超过 120 秒没进展，工具会**自动杀掉 WPS 并重启**，然后重试这一份——你的其他文档不受影响
（只有在工具自己启动的 WPS 实例上才会动手）。

**打印机离线了还能打吗？**
作业会堆在系统打印队列里，打印机恢复后自动打出来。工具会在等 3 分钟后继续下一份。

**「清空打印队列」提示拒绝访问？**
清空整队是打印机级操作，需要管理员权限。普通权限下能清掉自己提交的作业，
别人的会失败——这是 Windows 的规矩，不是 bug。

**支持 PDF / 图片吗？**
不支持，只处理 `.docx` / `.doc`。

**会把我的文件改坏吗？**
不会。所有文档都以**只读**方式打开，打完就关。

## 更新

程序启动 3 秒后会静默检查一次新版本（24 小时内最多一次）。
有新版本时底部会出现「发现新版本 vX.Y.Z，点此下载」，右键可以跳过这个版本。
除这一次查询外，程序不联网、不上报任何数据。

## 反馈

- 遇到问题请开 [Issue](https://github.com/n9isw274rt/docx-batch-print/issues)，**Bug 模板要求贴日志** —— 打印问题九成和 WPS 版本、驱动、权限有关，没日志查不动
- 想改代码看 [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md) 和 [CONTRIBUTING.md](CONTRIBUTING.md)

## 已知限制

- 只支持 `.docx` / `.doc`，不递归子文件夹
- 双面、纸盒、纸张需要在打印机驱动里设默认值，工具里改不了
- 依赖 WPS（仅测试过 WPS 11.x）
- 未签名，企业 AppLocker 策略可能直接禁止运行

## License

[MIT](LICENSE)
