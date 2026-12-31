# 本地单文件发布：统一检查（可跳过）→ win-x64 单文件发布（默认框架依赖，可 -SelfContained）→ 计算 SHA256/写构建信息。
# 用法：
#   pwsh -NoProfile -File tools\build-single.ps1
#   pwsh -NoProfile -File tools\build-single.ps1 -SkipCheck -Version 1.5.5
#   pwsh -NoProfile -File tools\build-single.ps1 -OutputDir out\my-single
#   pwsh -NoProfile -File tools\build-single.ps1 -SelfContained -OutputDir out\selfcontained
# 产物（默认 out\single）：DocxPrint.exe、版本化文件名副本、SHA256SUMS.txt、build-info.json；
# 另更新 out\DocxPrint-current-single-win-x64.exe 便于直接取用。
param(
    [switch]$SkipCheck,
    [switch]$SelfContained,
    [string]$Version = '',
    [string]$OutputDir = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$outRoot = Join-Path $root 'out'
$staging = $null

function Invoke-Native([string]$Exe, [string[]]$Arguments) {
    & $Exe @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Exe 失败（exit $LASTEXITCODE）：$($Arguments -join ' ')" }
}

function Write-Utf8([string]$Path, [string]$Text) {
    [System.IO.File]::WriteAllText($Path, $Text, (New-Object System.Text.UTF8Encoding($false)))
}

Push-Location $root
try {
    if (-not $SkipCheck) {
        Write-Host '==> 统一检查（tools\check.ps1：还原 / 构建 / 测试 / 格式）' -ForegroundColor Cyan
        & pwsh -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'check.ps1')
        if ($LASTEXITCODE -ne 0) {
            throw "统一检查失败（exit $LASTEXITCODE）。如果正在运行旧版 exe 锁住了构建产物，请先关闭程序；或使用 -SkipCheck 仅打包当前源码。"
        }
    }
    else {
        Write-Host '==> 跳过统一检查（-SkipCheck）' -ForegroundColor Yellow
    }

    # 与 tools\check.ps1 相同的 SDK 探测顺序：PATH 上的 dotnet 可能只有运行时或旧 SDK。
    $dotnet = $null
    $sdkVersion = $null
    $candidates = @()
    $onPath = Get-Command dotnet -ErrorAction SilentlyContinue
    if ($onPath) { $candidates += $onPath.Source }
    $candidates += Join-Path $env:USERPROFILE '.dotnet\dotnet.exe'
    foreach ($candidate in ($candidates | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath $candidate)) { continue }
        $sdkOutput = & $candidate --version 2>$null
        if ($LASTEXITCODE -eq 0 -and $sdkOutput) { $dotnet = $candidate; $sdkVersion = "$sdkOutput".Trim(); break }
    }
    if (-not $dotnet) { throw '找不到满足仓库 global.json 的 .NET SDK；请安装指定 SDK。' }

    $csproj = Join-Path $root 'src\DocxPrint.csproj'
    $buildVersion = if ($Version) { $Version.Trim() } else { '' }
    if (-not $buildVersion) {
        $m = Select-String -LiteralPath $csproj -Pattern '<Version>([^<]+)</Version>' -Encoding utf8 | Select-Object -First 1
        if ($m) { $buildVersion = $m.Matches[0].Groups[1].Value.Trim() } else { $buildVersion = '0.0.0' }
    }
    if (-not $buildVersion) { throw '版本号为空。' }

    $commit = 'nogit'
    $dirty = $false
    try {
        $commitRaw = & git -C $root rev-parse --short HEAD 2>$null
        if ($LASTEXITCODE -eq 0 -and $commitRaw) { $commit = "$commitRaw".Trim() }
        $status = & git -C $root status --porcelain 2>$null
        if ($LASTEXITCODE -eq 0) { $dirty = (($status | Out-String).Trim().Length -gt 0) }
    }
    catch { }

    if (-not $OutputDir) {
        $OutputDir = Join-Path $outRoot 'single'
    }
    elseif (-not [System.IO.Path]::IsPathRooted($OutputDir)) {
        $OutputDir = Join-Path $root $OutputDir
    }
    $OutputDir = [System.IO.Path]::GetFullPath($OutputDir)
    if ($OutputDir -eq $root -or $OutputDir -eq (Join-Path $root 'src') -or
        $OutputDir -eq (Join-Path $root 'tools') -or $OutputDir -eq (Join-Path $root 'tests')) {
        throw "输出目录不安全：$OutputDir"
    }

    if (-not (Test-Path -LiteralPath $outRoot)) { New-Item -ItemType Directory -Path $outRoot | Out-Null }
    $staging = Join-Path $outRoot ('.single-staging-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $staging | Out-Null

    $selfContainedValue = if ($SelfContained) { 'true' } else { 'false' }
    $modeLabel = if ($SelfContained) { '自包含（内嵌 .NET 运行时）' } else { '框架依赖' }
    Write-Host "==> 发布单文件（win-x64，$modeLabel，Version=$buildVersion，commit=$commit$(if($dirty){'，dirty'}else{''})）" -ForegroundColor Cyan
    $publishArgs = @(
        'publish', $csproj, '-c', 'Release', '-r', 'win-x64', '--self-contained', $selfContainedValue,
        '-p:PublishSingleFile=true', "-p:Version=$buildVersion", '--nologo', '-o', $staging
    )
    if ($SelfContained) { $publishArgs += @('-p:IncludeNativeLibrariesForSelfExtract=true') }
    Invoke-Native $dotnet $publishArgs

    $builtExe = Join-Path $staging 'DocxPrint.exe'
    if (-not (Test-Path -LiteralPath $builtExe)) { throw "发布失败：未生成 $builtExe" }
    $extras = @(Get-ChildItem -LiteralPath $staging -File | Where-Object { $_.Name -ne 'DocxPrint.exe' })
    if ($extras.Count -gt 0) {
        Write-Host ('[警告] 发布目录除 DocxPrint.exe 外还有文件（未复制）：' + (($extras | ForEach-Object Name) -join '、')) -ForegroundColor Yellow
    }

    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
    Get-ChildItem -LiteralPath $OutputDir -File -ErrorAction SilentlyContinue | Where-Object {
        $_.Name -eq 'DocxPrint.exe' -or $_.Name -like 'DocxPrint-v*-win-x64*.exe' -or
        $_.Name -in @('SHA256SUMS.txt', 'build-info.json')
    } | Remove-Item -Force
    $exePath = Join-Path $OutputDir 'DocxPrint.exe'
    Copy-Item -LiteralPath $builtExe -Destination $exePath -Force
    $safeVersion = ($buildVersion -replace '[^0-9A-Za-z._-]', '_')
    $artifactName = "DocxPrint-v$safeVersion-$commit$(if($dirty){'-dirty'}else{''})-win-x64$(if($SelfContained){'-selfcontained'}else{''}).exe"
    $artifactPath = Join-Path $OutputDir $artifactName
    Copy-Item -LiteralPath $builtExe -Destination $artifactPath -Force

    $hash = (Get-FileHash -LiteralPath $exePath -Algorithm SHA256).Hash
    $size = (Get-Item -LiteralPath $exePath).Length
    $fileVersion = (Get-Item -LiteralPath $exePath).VersionInfo.FileVersion
    $shaText = "$hash  $artifactName`r`n$hash  DocxPrint.exe`r`n"
    [System.IO.File]::WriteAllText((Join-Path $OutputDir 'SHA256SUMS.txt'), $shaText, [System.Text.Encoding]::ASCII)
    $info = [ordered]@{
        product = '文印助手'
        version = $buildVersion
        fileVersion = $fileVersion
        commit = $commit
        dirty = $dirty
        runtime = 'win-x64'
        framework = 'net8.0-windows'
        selfContained = [bool]$SelfContained
        needsDesktopRuntime = if ($SelfContained) { '无需（运行时已内嵌）' } else { '.NET 8 Desktop Runtime' }
        sdk = $sdkVersion
        publishedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
        exe = 'DocxPrint.exe'
        artifact = $artifactName
        size = $size
        sha256 = $hash
        singleFileOnly = ($extras.Count -eq 0)
        hashesFile = 'SHA256SUMS.txt'
    }
    Write-Utf8 (Join-Path $OutputDir 'build-info.json') ($info | ConvertTo-Json -Depth 5)

    $stableCopy = Join-Path $outRoot 'DocxPrint-current-single-win-x64.exe'
    $updatedStable = $OutputDir -eq (Join-Path $outRoot 'single')
    if ($updatedStable) {
        Copy-Item -LiteralPath $builtExe -Destination $stableCopy -Force
    }

    Write-Host ''
    Write-Host '单文件发布完成。' -ForegroundColor Green
    Write-Host "  单文件：$exePath（${size} bytes）"
    Write-Host "  版本化副本：$artifactPath"
    if ($updatedStable) { Write-Host "  最新副本：$stableCopy" }
    else { Write-Host "  定向输出：未覆盖默认 out\\single 与最新副本目录" }
    Write-Host "  版本：$buildVersion（文件版本 $fileVersion）；commit=$commit$(if($dirty){'（工作区有未提交修改）'}else{''})"
    Write-Host "  SHA256：$hash"
    Write-Host "  构建信息：$(Join-Path $OutputDir 'build-info.json')；校验清单：$(Join-Path $OutputDir 'SHA256SUMS.txt')"
    if ($SelfContained) { Write-Host '  依赖：仅此 exe；.NET 运行时已内嵌，目标机无需另装 .NET。' }
    else { Write-Host '  依赖：仅此 exe；目标机需安装 .NET 8 Desktop Runtime（无运行时可使用 -SelfContained 打包）。' }
    if ($extras.Count -gt 0) {
        Write-Host "  注意：发布目录包含额外文件，singleFileOnly=false，见 build-info.json。" -ForegroundColor Yellow
    }
}
finally {
    if ($staging -and (Test-Path -LiteralPath $staging)) {
        try {
            $resolvedStaging = [System.IO.Path]::GetFullPath($staging)
            if ($resolvedStaging.StartsWith([System.IO.Path]::GetFullPath($outRoot) + [System.IO.Path]::DirectorySeparatorChar, [System.StringComparison]::OrdinalIgnoreCase)) {
                Remove-Item -LiteralPath $resolvedStaging -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
        catch { }
    }
    Pop-Location
}
