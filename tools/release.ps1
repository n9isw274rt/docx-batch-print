# 一键发版（两套流程）：
#   轻量（微小修复，第四位版本）：
#     pwsh tools\release.ps1 -Mode light -Bump revision -Note "修复了……" -TokenFile <凭据文件> -Yes
#   完整（新功能/界面/行为变化，含实际升级验证与自动验证记录）：
#     pwsh tools\release.ps1 -Mode full -Bump minor -TokenFile <凭据文件> -Yes
# 不传 -Yes 只做预览（不改文件、不推送）；-PrepareOnly 只改版本/CHANGELOG/release-notes 供本地检查。
# 发版前唯一需要手写的是 CHANGELOG.md 的 [Unreleased] 内容；没有时可用 -Note 传一条“修复”说明。
# 脚本自动：构建/测试 → 版本号 → CHANGELOG 收口 → 生成 release notes → commit/tag/push
#           → 等 CI → 镜像 Gitee → 写 GitHub Release →（完整模式）实际升级验证 + 追加验证记录/截图。
param(
    [ValidateSet('light', 'full')][string]$Mode = 'light',
    [ValidateSet('revision', 'patch', 'minor', 'major', '')][string]$Bump = '',
    [string]$Version = '',
    [string]$Note = '',
    [ValidateSet('修复', '新增', '变更')][string]$Section = '修复',
    [string]$Title = '',
    [string]$Token = $env:GITEE_TOKEN,
    [string]$TokenFile = '',
    [switch]$Yes,
    [switch]$PrepareOnly,
    [switch]$NoVerify
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$repo = 'n9isw274rt/docx-batch-print'
$giteeReleases = 'https://gitee.com/kjhg345tr/docx-batch-print/releases'
$utf8 = New-Object System.Text.UTF8Encoding($false)
function Write-Step([string]$Text) { Write-Host "==> $Text" -ForegroundColor Cyan }
function Read-Text([string]$Path) { [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8) }
function Write-Text([string]$Path, [string]$Text) { [System.IO.File]::WriteAllText($Path, $Text, $utf8) }
function Invoke-Native([string]$Exe, [string[]]$Arguments) {
    & $Exe @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Exe 失败（exit $LASTEXITCODE）：$($Arguments -join ' ')" }
}
function Test-VersionNewer([Version]$New, [Version]$Old) {
    $a = if ($New.Revision -lt 0) { [Version]::new($New.Major, $New.Minor, $New.Build, 0) } else { $New }
    $b = if ($Old.Revision -lt 0) { [Version]::new($Old.Major, $Old.Minor, $Old.Build, 0) } else { $Old }
    return $a -gt $b
}
function Format-VersionStr([Version]$V) {
    if ($V.Revision -gt 0) { return $V.ToString(4) }
    return "$($V.Major).$($V.Minor).$($V.Build)"
}
if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) {
    $env:PATH = (Join-Path $env:USERPROFILE '.dotnet') + ';' + $env:PATH
}

Push-Location $root
try {
    if (Get-Process DocxPrint -ErrorAction SilentlyContinue) { throw '请先关闭正在运行的文印助手，再执行发版。' }
    $branch = (& git rev-parse --abbrev-ref HEAD).Trim()
    if ($branch -ne 'main') { throw "tag 只能从 main 打；当前分支：$branch" }
    $dirty = (& git status --porcelain)
    if ($dirty -and $Yes) { throw "工作区不干净，请先提交或清理：`n$($dirty -join "`n")" }

    $csprojPath = Join-Path $root 'src\DocxPrint.csproj'
    $changelogPath = Join-Path $root 'CHANGELOG.md'
    $csproj = Read-Text $csprojPath
    $m = [regex]::Match($csproj, '<Version>([^<]+)</Version>')
    if (-not $m.Success) { throw 'csproj 里找不到 <Version>' }
    $oldVer = [Version]::Parse($m.Groups[1].Value)
    $oldVerText = Format-VersionStr $oldVer

    if (-not $Bump -and -not $Version) { $Bump = if ($Mode -eq 'light') { 'revision' } else { 'patch' } }
    if ($Mode -eq 'light' -and -not $Version -and $Bump -ne 'revision') {
        throw '轻量模式只升第四位（-Bump revision）；新功能/界面变化请用 -Mode full。'
    }
    if ($Version) {
        if ($Version -notmatch '^\d+\.\d+\.\d+(\.\d+)?$') { throw "版本号格式应为 X.Y.Z 或 X.Y.Z.N：$Version" }
        $newVer = [Version]::Parse($Version)
    } else {
        $newVer = switch ($Bump) {
            'revision' {
                if ($oldVer.Revision -gt 0) { [Version]::new($oldVer.Major, $oldVer.Minor, $oldVer.Build, $oldVer.Revision + 1) }
                else { [Version]::new($oldVer.Major, $oldVer.Minor, $oldVer.Build, 1) }
            }
            'patch' { [Version]::new($oldVer.Major, $oldVer.Minor, $oldVer.Build + 1, 0) }
            'minor' { [Version]::new($oldVer.Major, $oldVer.Minor + 1, 0, 0) }
            'major' { [Version]::new($oldVer.Major + 1, 0, 0, 0) }
        }
    }
    if ($Mode -eq 'light') {
        $oldRevision = if ($oldVer.Revision -lt 0) { 0 } else { $oldVer.Revision }
        $newRevision = if ($newVer.Revision -lt 0) { 0 } else { $newVer.Revision }
        if ($newVer.Major -ne $oldVer.Major -or $newVer.Minor -ne $oldVer.Minor -or $newVer.Build -ne $oldVer.Build -or $newRevision -le $oldRevision) {
            throw "轻量模式只升第四位版本（当前 $oldVerText，不能改为 $newVer）；新功能/界面变化请用 -Mode full。"
        }
    }
    if (-not (Test-VersionNewer $newVer $oldVer)) { throw "新版本 $newVer 必须高于当前 $oldVerText" }
    $newVerText = Format-VersionStr $newVer
    $tag = "v$newVerText"
    $prevTag = (& git describe --tags --abbrev=0 HEAD 2>$null | Select-Object -First 1)
    if (-not $prevTag) { $prevTag = '上一版本' }

    # ---------- CHANGELOG：唯一需要手写的用户可见变化 ----------
    $changelog = (Read-Text $changelogPath) -replace "`r`n", "`n"
    $unrel = [regex]::Match($changelog, '(?ms)^## \[Unreleased\][^\n]*\n(.*?)(?=^## \[|\z)')
    $existing = if ($unrel.Success) { $unrel.Groups[1].Value.Trim() } else { '' }
    if ($existing -and $Note) { throw 'CHANGELOG 已有 [Unreleased] 内容，请不要同时传 -Note；把 -Note 合并进 CHANGELOG 或去掉 -Note。' }
    if (-not $existing -and -not $Note) { throw '没有可发布的变更：请在 CHANGELOG.md 的 [Unreleased] 写用户可见变化，或传 -Note "一句话说明"（轻量修复）。' }
    $date = Get-Date -Format 'yyyy-MM-dd'
    $sectionBody = if ($existing) { $existing } else {
        $noteText = $Note.Trim()
        if ($noteText -notmatch '^[-*]\s+') { $noteText = "- $noteText" }
        "### $Section`n`n$noteText"
    }
    $newChangelog = if ($unrel.Success) {
        $rx = New-Object System.Text.RegularExpressions.Regex('(?m)^## \[Unreleased\][^\n]*$')
        $rx.Replace($changelog, "## [$newVerText] - $date", 1)
    } else {
        $firstVersion = [regex]::Match($changelog, '(?m)^## \[')
        if ($firstVersion.Success) { $changelog.Insert($firstVersion.Index, "## [$newVerText] - $date`n`n$sectionBody`n`n") }
        else { $changelog.TrimEnd() + "`n`n## [$newVerText] - $date`n`n$sectionBody`n" }
    }

    # 标题摘要：优先 -Title；否则取第一条用户变化的纯文本
    if (-not $Title) {
        $line = ($sectionBody -split "`n" | Where-Object { $_.Trim() -match '^[-*]\s+' } | Select-Object -First 1)
        if (-not $line) { $line = ($sectionBody -split "`n" | Where-Object { $_.Trim() -and -not $_.TrimStart().StartsWith('#') } | Select-Object -First 1) }
        $Title = if ($line) { (($line -replace '^\s*[-*]\s+', '') -replace '\*\*|`', '').Trim() } else { "更新 $newVerText" }
        if ($Title.Length -gt 28) { $Title = $Title.Substring(0, 28) + '…' }
    }
    $releaseTitle = "$tag — $Title"

    $notesPath = Join-Path $root "docs\release-notes\$tag.md"
    $notes = @"
## 文印助手 $newVerText

$sectionBody

### 升级说明

- **上一正式版（$prevTag）**：应用内检查更新仍走 GitHub；下载更新包默认从 Gitee 镜像获取，失败回退 GitHub；安装仍需点「立即更新并重启」。
- **1.4.3 及更早版本**：更新器不包含 Gitee 备用源；如果 GitHub 下载不通，请到 [Gitee 镜像]($giteeReleases) 手动下载 ``DocxPrint-$tag-win-x64.exe``。
- **1.4.0 及更早版本**：升级到 $newVerText 仍由旧版更新器执行（自动下载后点“已就绪”直接安装）；升级后后续更新才走新流程。
- **1.3.1 带运行时版**：1.4.0 起不再提供带运行时包；请先安装 .NET 8 桌面运行时再升级，或留在 1.3.1。
- $newVerText 需要 [.NET 8 桌面运行时](https://dotnet.microsoft.com/download/dotnet/8.0)。

### 下载

- Gitee 镜像：[kjhg345tr/docx-batch-print]($giteeReleases)
- GitHub：[Releases](https://github.com/$repo/releases)

``DocxPrint-$tag-win-x64.exe``，单文件，大小以 Release 资产为准；仅提供框架依赖版（不再发布 ``selfcontained`` / 带运行时版本）。

程序未做数字签名，首次运行如提示“Windows 已保护您的电脑”，选择“更多信息 → 仍要运行”。

### 校验

``SHA256SUMS.txt`` 中为该文件的 SHA256；GitHub 与 Gitee 镜像提供同一发布包与校验清单。
"@ -replace "`r`n", "`n"

    Write-Host "模式：$Mode    版本：$oldVerText → $newVerText    tag：$tag    上一版：$prevTag"
    Write-Host "标题：$releaseTitle"
    Write-Host "Release notes：docs\release-notes\$tag.md（自动生成）"
    Write-Host '--- CHANGELOG 摘要 ---'
    Write-Host $sectionBody
    Write-Host '-----------------------'

    if (-not $Yes -and -not $PrepareOnly) {
        Write-Host '预览模式：未修改任何文件、未提交/推送。加 -Yes 才会真正发版；加 -PrepareOnly 只生成文件供检查。' -ForegroundColor Yellow
        return
    }

    if (-not $Token -and $TokenFile) { $Token = (Read-Text $TokenFile).Trim() }
    if ($Yes) {
        if (-not $Token) { throw '缺少 Gitee token：设置环境变量 GITEE_TOKEN，或传 -TokenFile（不要把 token 提交到仓库）。' }
        if (-not (Get-Command gh -ErrorAction SilentlyContinue)) { throw '找不到 gh CLI，无法等待 CI 与写 Release。' }
        $ghOk = & gh auth status 2>&1
        if ($LASTEXITCODE -ne 0) { throw "gh 未登录：`n$($ghOk -join "`n")" }
        if ($Mode -eq 'full' -and -not $NoVerify) {
            $prevExeUrl = "$giteeReleases/download/$prevTag/DocxPrint-$prevTag-win-x64.exe"
            & curl.exe -sS -f -I -L --max-time 20 -o NUL $prevExeUrl
            if ($LASTEXITCODE -ne 0) { throw "完整模式需要上一版（$prevTag）在 Gitee 镜像可下载以做实际升级验证；不可用则加 -NoVerify 或先用轻量模式。" }
        }
    }

    # ---------- 统一检查（在改任何文件之前） ----------
    if (-not $PrepareOnly) {
        Write-Step '统一检查（tools\check.ps1：锁定还原 / 构建 / 测试 / 格式）'
        Invoke-Native 'pwsh' @('-NoProfile', '-File', (Join-Path $PSScriptRoot 'check.ps1'))
    }

    # ---------- 写版本 / CHANGELOG / release notes ----------
    Write-Step "写版本 $newVerText"
    $newCsproj = [regex]::Replace($csproj, '<Version>[^<]+</Version>', "<Version>$newVerText</Version>")
    Write-Text $csprojPath $newCsproj
    Write-Text $changelogPath $newChangelog
    Write-Text $notesPath $notes

    if ($PrepareOnly) {
        Write-Host 'PrepareOnly：已生成 csproj/CHANGELOG/release-notes（未 commit/push）。请 git diff 检查后自行还原或继续。' -ForegroundColor Yellow
        return
    }

    # ---------- commit / tag / push ----------
    Write-Step '提交 release commit 并打 tag'
    Invoke-Native 'git' @('add', 'src/DocxPrint.csproj', 'CHANGELOG.md', "docs/release-notes/$tag.md")
    Invoke-Native 'git' @('commit', '-m', "release: 文印助手 $newVerText")
    Invoke-Native 'git' @('tag', $tag)
    Write-Step "推送 main 与 $tag"
    Invoke-Native 'git' @('push', 'origin', 'main')
    Invoke-Native 'git' @('push', 'origin', $tag)
    $commitSha = (& git rev-parse HEAD).Trim()

    # ---------- 等 CI ----------
    Write-Step "等待 GitHub Actions release（$commitSha 前 7 位）"
    $run = $null
    $deadline = (Get-Date).AddMinutes(6)
    while ((Get-Date) -lt $deadline) {
        $runs = (& gh run list --workflow release.yml --limit 20 --json databaseId,headSha,status,conclusion,event,createdAt) | ConvertFrom-Json
        $run = @($runs | Where-Object { $_.headSha -eq $commitSha -and $_.event -eq 'push' } | Sort-Object createdAt -Descending | Select-Object -First 1)
        if ($run.Count -gt 0) { $run = $run[0]; if ($run.status -eq 'completed') { break } }
        Start-Sleep -Seconds 6
    }
    if (-not $run) { throw '6 分钟内没找到 release workflow run；请到 Actions 查看。' }
    if ($run.status -ne 'completed') { throw "release workflow 未在 6 分钟内完成（run $($run.databaseId)）；请到 Actions 查看。" }
    if ($run.conclusion -ne 'success') { throw "release workflow 失败（$($run.conclusion)，run $($run.databaseId)）；资产未生成，未做镜像。" }
    $release = $null
    for ($i = 0; $i -lt 20 -and -not $release; $i++) {
        $release = (& gh release view $tag --repo $repo --json tagName,name,url,assets 2>$null) | ConvertFrom-Json
        if (-not $release) { Start-Sleep -Seconds 3 }
    }
    if (-not $release) { throw "CI 成功但读取 GitHub Release $tag 失败。" }
    $exeAsset = @($release.assets | Where-Object { $_.name -match '\.exe$' } | Select-Object -First 1)[0]
    if (-not $exeAsset) { throw "Release $tag 里没有 exe 资产。" }
    $sha256 = ''
    if ($exeAsset.digest) {
        $digestMatch = [regex]::Match([string]$exeAsset.digest, '^(?i:sha256):([0-9A-Fa-f]{64})$')
        if ($digestMatch.Success) { $sha256 = $digestMatch.Groups[1].Value.ToUpperInvariant() }
    }
    if ($Mode -eq 'full' -and -not $NoVerify -and -not $sha256) {
        throw "GitHub Release 资产 $($exeAsset.name) 的 digest 为空或格式无效（应为 sha256:<64位十六进制>），完整模式不会跳过预期哈希校验；请重新获取/检查 GitHub Release 资产（gh release view $tag --repo $repo --json assets）后重跑。"
    }
    $shaDisplay = if ($sha256) { $sha256 } else { '未知（GitHub 资产未提供 digest）' }
    Write-Host "资产：$($exeAsset.name)  $($exeAsset.size) bytes  SHA256=$shaDisplay" -ForegroundColor Green

    # ---------- Gitee 镜像 + GitHub Release 说明 ----------
    Write-Step '镜像到 Gitee（下载 + 校验 + 创建/更新 Release）'
    $previousGiteeToken = $env:GITEE_TOKEN
    try {
        # token 只经环境变量传给 mirror-gitee.ps1，不进入命令行参数，避免子进程 argv 泄漏。
        $env:GITEE_TOKEN = $Token
        & (Join-Path $PSScriptRoot 'mirror-gitee.ps1') -Tag $tag -Title $releaseTitle -NotesFile $notesPath
    } catch {
        $mirrorError = "$($_.Exception.Message)"
        if ($Token) { $mirrorError = $mirrorError.Replace($Token, '***') }
        throw "Gitee 镜像失败：$mirrorError；GitHub Release 已存在，修好后可单独重跑 tools\mirror-gitee.ps1。"
    } finally {
        if ([string]::IsNullOrEmpty($previousGiteeToken)) { Remove-Item Env:GITEE_TOKEN -ErrorAction SilentlyContinue }
        else { $env:GITEE_TOKEN = $previousGiteeToken }
    }
    Write-Step '写 GitHub Release 说明并设为 Latest'
    Invoke-Native 'gh' @('release', 'edit', $tag, '--repo', $repo, '--notes-file', $notesPath, '--title', $releaseTitle, '--latest')

    # ---------- 完整模式：实际升级验证 + 自动追加验证记录 ----------
    $verified = $false
    if ($Mode -eq 'full' -and -not $NoVerify) {
        Write-Step "完整模式：验证 $prevTag → $tag 实际升级（会临时关闭文印助手并备份/恢复配置）"
        $verifyDir = Join-Path $root "out\release-verify\$tag"
        & pwsh -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'verify-upgrade.ps1') -FromTag $prevTag -ToTag $tag -ExpectedSha256 $sha256 -OutDir $verifyDir
        if ($LASTEXITCODE -ne 0) { throw "已发布 $tag，但实际升级验证失败；验证记录/截图未更新。修复后可单独重跑 tools\verify-upgrade.ps1 并补记录。" }
        $result = Read-Text (Join-Path $verifyDir 'result.json') | ConvertFrom-Json
        if (-not $sha256 -or -not $result.sha256 -or $result.sha256 -ne $sha256) {
            throw "已发布 $tag，但升级验证结果里的 SHA256 与 GitHub Release 资产 digest 不一致；验证记录/截图未追加。"
        }
        $verified = $true
        Write-Step '追加自动验证记录到 docs/DEVELOPMENT.md，并更新 README 更新弹窗截图'
        $devPath = Join-Path $root 'docs\DEVELOPMENT.md'
        $dev = (Read-Text $devPath) -replace "`r`n", "`n"
        $startMark = '<!-- release-verification:start（由 tools/release.ps1 -Mode full 自动追加，勿手改） -->'
        $endMark = '<!-- release-verification:end -->'
        $line = "- **$tag 发布验证（自动，$date）**：实际 $prevTag → $tag 升级通过；Gitee 默认下载到已就绪约 $($result.readySeconds) 秒；弹窗 $prevTag → $tag、约 $($result.dialogKb) KB、已下载并校验；点安装前 exe 仍为上一版；安装后 $($result.size) bytes、SHA256 ``$($result.sha256)``（与 GitHub Release 资产 digest 一致）；最小化/还原、最大化/还原、缩放到 700×400/200×100、拖动日志分隔条后正常关闭无错误框，LogHeight=$($result.logHeight)。"
        if ($dev.Contains($startMark)) {
            $dev = $dev.Replace($endMark, "$line`n$endMark")
        } else {
            if (-not $dev.EndsWith("`n")) { $dev += "`n" }
            $dev += "`n## 自动发布验证记录`n`n$startMark`n$line`n$endMark`n"
        }
        Write-Text $devPath $dev
        $shot = Join-Path $verifyDir 'update-dialog.png'
        if (Test-Path $shot) { Copy-Item -LiteralPath $shot -Destination (Join-Path $root 'docs\screenshot-update.png') -Force }
        Invoke-Native 'git' @('add', 'docs/DEVELOPMENT.md', 'docs/screenshot-update.png')
        Invoke-Native 'git' @('commit', '-m', "docs: 记录 $tag 发布验证")
        Invoke-Native 'git' @('push', 'origin', 'main')
    }

    Write-Host ''
    Write-Host "发布完成：$tag（$Mode）" -ForegroundColor Green
    Write-Host "  GitHub：https://github.com/$repo/releases/tag/$tag"
    Write-Host "  Gitee ：$giteeReleases"
    Write-Host "  资产  ：$($exeAsset.name)  $($exeAsset.size) bytes  SHA256=$shaDisplay"
    if ($Mode -eq 'full' -and -not $NoVerify -and $verified) { Write-Host '  升级验证：通过（记录已自动写入 DEVELOPMENT，截图已更新）' }
    elseif ($Mode -eq 'full') { Write-Host '  升级验证：已跳过（-NoVerify）' -ForegroundColor Yellow }
    else { Write-Host '  升级验证：轻量模式未执行（需要时用 tools\verify-upgrade.ps1 单独跑）' -ForegroundColor Yellow }
    Write-Host '  后续：把资产/版本告诉用户即可；轻量模式不改 README/DEVELOPMENT。'
}
finally {
    Pop-Location
}
