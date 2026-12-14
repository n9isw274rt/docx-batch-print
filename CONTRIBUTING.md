# 贡献指南

本项目只解决一个问题：把 docx 批量、有序、可控地送进打印机。
提交功能前请先阅读 `docs/DEVELOPMENT.md` 中的设计取舍，部分需求是有意排除的。

## 提交 Issue

- **Bug**：使用 Bug 模板，写明程序版本、Windows 版本、WPS 版本、打印机型号，并附日志最后数十行。
  打印问题多数与 WPS 版本、驱动或权限相关，缺少信息难以定位。
- **功能建议**：先描述使用场景与当前的不便之处，再给出方案。

## 提交 PR

1. 从 `main` 切出分支，命名为 `feat/xxx` 或 `fix/xxx`
2. 确保 `dotnet build src/DocxPrint.csproj -c Release` 无警告（CI 使用 `-warnaserror`）
3. 代码风格遵循 `.editorconfig`，可运行 `dotnet format src/DocxPrint.csproj`
4. 涉及打印流程的改动，请附一份 `--selftest` 运行结果
5. 提交信息格式为 `type: 说明`，type 取值 `feat` / `fix` / `docs` / `chore` / `refactor`

## 代码约定

- 不引入第三方 NuGet 包。当前依赖为空是刻意保持的，便于构建与审计
- WPS 的 COM 调用统一在 `PrintEngine` 的 STA 线程内完成
- UI 线程不执行阻塞操作（COM 调用、网络请求、大文件读写）

## 本地构建

```powershell
dotnet build   src/DocxPrint.csproj -c Release
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false `
  -p:PublishSingleFile=true -o publish
```

需要 .NET 8 SDK，本机安装 WPS 后才能验证完整打印链路。
