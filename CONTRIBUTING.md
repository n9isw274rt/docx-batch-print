# 贡献指南

先说清楚一件事：这个项目只做**一件事**——把 docx 批量、有序、可控地送进打印机。
想加功能前先看 `docs/DEVELOPMENT.md` 里的「设计取舍」，很多看似合理的需求是被有意排除的。

## 提 Issue

- **Bug**：用 Bug 模板，把程序版本、Windows 版本、WPS 版本、打印机型号、日志最后几十行都贴上。
  打印问题 90% 与 WPS 版本/驱动/权限有关，缺信息基本没法查。
- **功能**：先说场景（你现在怎么干的、哪里难受），再说方案。直接给方案我们大概率会问回去。

## 提 PR

1. 从 `main` 切分支，命名 `feat/xxx`、`fix/xxx`
2. 改完确保 `dotnet build src/DocxPrint.csproj -c Release` **零警告**（CI 用 `-warnaserror`）
3. 代码风格跟随 `.editorconfig`，可以跑 `dotnet format src/DocxPrint.csproj`
4. 涉及打印流程的改动，请附一份 `--selftest` 的运行结果（拿虚拟打印机，比如 priPrinter）
5. 提交信息用中文或英文都行，格式 `type: 说明`（feat / fix / docs / chore / refactor）

## 不要做的事

- 不要引入第三方 NuGet 包（现在零依赖是刻意的，供应链干净、CI 快）
- 不要动 `WPS COM` 的 STA 线程模型（所有 COM 调用必须在 `PrintEngine` 的那条线程上）
- 不要在 UI 线程上做阻塞 I/O 或 COM 调用

## 本地构建

```powershell
dotnet build  src/DocxPrint.csproj -c Release
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false -o publish
```

需要 .NET 8 SDK，以及本机装有 WPS 才能跑通打印链路。
