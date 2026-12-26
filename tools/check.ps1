# 统一的本地/CI 检查：锁定还原 -> Release 构建 -> Release 测试 -> 格式检查。
# 用法：pwsh -NoProfile -File tools\check.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

function Invoke-Native([string]$Exe, [string[]]$Arguments) {
    & $Exe @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Exe 失败（exit $LASTEXITCODE）：$($Arguments -join ' ')" }
}

Push-Location $root
try {
    # PATH 可能指向只有运行时或旧 SDK 的 dotnet；在仓库目录下按 global.json 逐个探测。
    $dotnet = $null
    $sdkVersion = $null
    $candidates = @()
    $onPath = Get-Command dotnet -ErrorAction SilentlyContinue
    if ($onPath) { $candidates += $onPath.Source }
    $candidates += Join-Path $env:USERPROFILE '.dotnet\dotnet.exe'
    foreach ($candidate in ($candidates | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath $candidate)) { continue }
        $version = & $candidate --version 2>$null
        if ($LASTEXITCODE -eq 0 -and $version) { $dotnet = $candidate; $sdkVersion = "$version".Trim(); break }
    }
    if (-not $dotnet) { throw '找不到满足仓库 global.json 的 .NET SDK；请安装指定 SDK。' }

    Write-Host "==> 使用 .NET SDK：$sdkVersion（$dotnet）" -ForegroundColor Cyan
    Write-Host '==> 还原测试依赖（锁定模式）' -ForegroundColor Cyan
    Invoke-Native $dotnet @('restore', 'tests\DocxPrint.Tests\DocxPrint.Tests.csproj', '--locked-mode')

    Write-Host '==> 构建（Release，-warnaserror）' -ForegroundColor Cyan
    Invoke-Native $dotnet @('build', 'src\DocxPrint.csproj', '-c', 'Release', '-warnaserror', '--no-restore')

    Write-Host '==> 测试（Release）' -ForegroundColor Cyan
    Invoke-Native $dotnet @('test', 'tests\DocxPrint.Tests\DocxPrint.Tests.csproj', '-c', 'Release', '--no-restore', '--verbosity', 'minimal')

    Write-Host '==> 格式检查（含换行，--verify-no-changes）' -ForegroundColor Cyan
    Invoke-Native $dotnet @('format', 'src\DocxPrint.csproj', '--verify-no-changes', '--no-restore', '--verbosity', 'minimal')
    Invoke-Native $dotnet @('format', 'tests\DocxPrint.Tests\DocxPrint.Tests.csproj', '--verify-no-changes', '--no-restore', '--verbosity', 'minimal')

    Write-Host '检查全部通过。' -ForegroundColor Green
}
finally {
    Pop-Location
}
