# 实际升级验证：下载上一正式版 → 启动 → 等自动更新到 ToTag → 弹窗截图 → 确认安装 → 校验新 exe 哈希与界面 → 分栏压力测试。
# 会临时关闭正在运行的文印助手，并备份/恢复 %LOCALAPPDATA%\DocxPrint\settings.json；不碰用户文档和打印机队列。
# 用法：pwsh tools\verify-upgrade.ps1 -FromTag v1.4.4.2 -ToTag v1.4.4.3 -ExpectedSha256 <新 exe sha256>
# 结果写到 OutDir\result.json 和 OutDir\update-dialog.png；失败退出码非 0。
param(
    [Parameter(Mandatory = $true)][string]$FromTag,
    [Parameter(Mandatory = $true)][string]$ToTag,
    [string]$ExpectedSha256 = '',
    [string]$OutDir = '',
    [string]$GiteeOwner = 'kjhg345tr',
    [string]$GiteeRepo = 'docx-batch-print',
    [string]$GitHubOwner = 'n9isw274rt',
    [string]$GitHubRepo = 'docx-batch-print'
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (-not $OutDir) { $OutDir = Join-Path $root "out\release-verify\$ToTag" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$fromVer = $FromTag.TrimStart('v')
$toVer = $ToTag.TrimStart('v')
$utf8 = New-Object System.Text.UTF8Encoding($false)
function Read-Text([string]$Path) { [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8) }
function Write-Text([string]$Path, [string]$Text) { [System.IO.File]::WriteAllText($Path, $Text, $utf8) }
function Test-VersionMatch([string]$fv, [string]$ver) { return ($fv -eq $ver -or $fv -eq "$ver.0") }

Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing, System.Windows.Forms
Add-Type @"
using System; using System.Runtime.InteropServices;
public class UpgU {
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int hh, bool repaint);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
}
"@
$rootEl = [System.Windows.Automation.AutomationElement]::RootElement
function All($s) { $s.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition) }
function Texts($s) { foreach ($e in (All $s)) { if ($e.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' -and $e.Current.Name) { $e.Current.Name } } }
function ClickEl($e) { $r = $e.Current.BoundingRectangle; [void][UpgU]::SetCursorPos([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2)); Start-Sleep -Milliseconds 300; [UpgU]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 80; [UpgU]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero) }
function Shot($w, [string]$out) { $h = [IntPtr]$w.Current.NativeWindowHandle; $r = New-Object UpgU+RECT; [void][UpgU]::GetWindowRect($h, [ref]$r); $bmp = New-Object System.Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T); $g = [System.Drawing.Graphics]::FromImage($bmp); $hdc = $g.GetHdc(); [void][UpgU]::PrintWindow($h, $hdc, 2); $g.ReleaseHdc($hdc); $g.Dispose(); $bmp.Save($out, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose() }
function GetMain($p) {
    for ($i = 0; $i -lt 80 -and $p.MainWindowHandle -eq 0; $i++) { Start-Sleep -Milliseconds 250; $p.Refresh() }
    $cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty, [int]$p.Id)
    return $rootEl.FindFirst([System.Windows.Automation.TreeScope]::Children, $cond)
}
function AnyErr($p) { foreach ($e in $rootEl.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)) { if ($e.Current.ProcessId -eq $p.Id -and $e.Current.Name -eq '错误') { return $true } }; return $false }
function Get-LogTail() { $lf = Join-Path $env:LOCALAPPDATA ('DocxPrint\logs\' + (Get-Date -Format 'yyyyMMdd') + '.log'); if (Test-Path $lf) { return @(Get-Content $lf -Encoding UTF8 -Tail 12) } return @() }

$settings = Join-Path $env:LOCALAPPDATA 'DocxPrint\settings.json'
$backup = Read-Text $settings
$testRoot = Join-Path $env:LOCALAPPDATA 'Programs\DocxPrint-release-verify'
$dstExe = Join-Path $testRoot 'DocxPrint.exe'
$logFile = Join-Path $env:LOCALAPPDATA ('DocxPrint\logs\' + (Get-Date -Format 'yyyyMMdd') + '.log')
$failed = $false
$result = $null
$prevExe = Join-Path $OutDir "DocxPrint-$FromTag-win-x64.exe"
try {
    # 1) 取上一正式版 exe（优先 Gitee 镜像，失败回退 GitHub API 资产端点）
    if (-not (Test-Path -LiteralPath $prevExe) -or (Get-Item -LiteralPath $prevExe).Length -lt 100000) {
        $part = "$prevExe.part"
        if (Test-Path -LiteralPath $part) { Remove-Item -LiteralPath $part -Force }
        $downloaded = $false
        & curl.exe -sS -f -L --max-time 60 -o $part "https://gitee.com/$GiteeOwner/$GiteeRepo/releases/download/$FromTag/DocxPrint-$FromTag-win-x64.exe"
        if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $part) -and (Get-Item -LiteralPath $part).Length -ge 100000) {
            Move-Item -LiteralPath $part -Destination $prevExe -Force
            $downloaded = $true
        } else {
            if (Test-Path -LiteralPath $part) { Remove-Item -LiteralPath $part -Force }
        }
        if (-not $downloaded) {
            $rel = (& gh api "repos/$GitHubOwner/$GitHubRepo/releases/tags/$FromTag") | ConvertFrom-Json
            $asset = @($rel.assets | Where-Object { $_.name -match '\.exe$' } | Select-Object -First 1)[0]
            if (-not $asset) { throw "找不到 $FromTag 的 exe 资产" }
            $ghToken = (& gh auth token).Trim()
            & curl.exe -sS -f -L --max-time 300 -H "Authorization: Bearer $ghToken" -H 'Accept: application/octet-stream' -o $part "https://api.github.com/repos/$GitHubOwner/$GitHubRepo/releases/assets/$($asset.id)"
            if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $part) -or (Get-Item -LiteralPath $part).Length -lt 100000) {
                if (Test-Path -LiteralPath $part) { Remove-Item -LiteralPath $part -Force }
                throw "下载上一版 $FromTag 失败（Gitee/GitHub 均未取得有效文件）"
            }
            Move-Item -LiteralPath $part -Destination $prevExe -Force
        }
    }
    Write-Host "prev: $FromTag  $((Get-Item $prevExe).Length) bytes"

    # 2) 准备固定目录与测试设置（不落在临时目录，避免“临时目录禁用更新”）
    Get-Process DocxPrint -ErrorAction SilentlyContinue | Stop-Process -Force; Start-Sleep -Milliseconds 500
    Remove-Item $testRoot -Recurse -Force -ErrorAction SilentlyContinue
    New-Item -ItemType Directory -Path $testRoot -Force | Out-Null
    Copy-Item -LiteralPath $prevExe -Destination $dstExe -Force
    $j = $backup | ConvertFrom-Json
    $j.Width = 1000; $j.Height = 700; $j.X = 460; $j.Y = 170; $j.LogHeight = 150
    $j.AutoCheckUpdate = $true; $j.AutoInstallUpdate = $true; $j.SkippedVersion = ''
    Write-Text $settings ($j | ConvertTo-Json -Depth 6)

    # 3) 启动上一版并等自动下载/校验完成
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $p = Start-Process $dstExe -PassThru
    $w = GetMain $p
    [void][UpgU]::SetForegroundWindow([IntPtr]$w.Current.NativeWindowHandle); Start-Sleep -Milliseconds 500
    $last = ''; $readyAt = $null; $settled = $false
    while ($sw.Elapsed.TotalSeconds -lt 150) {
        Start-Sleep -Milliseconds 500
        try { $ts = @(Texts $w) } catch { $ts = @() }
        $st = ($ts | Where-Object { $_ -match [regex]::Escape($ToTag) + '|已就绪|下载失败|校验失败|发现新版本|检查更新失败|已是最新' }) -join ' | '
        if ($st -and $st -ne $last) { Write-Host ("t+{0:N1}s: {1}" -f $sw.Elapsed.TotalSeconds, $st); $last = $st; if ($st -match '已就绪') { $readyAt = [math]::Round($sw.Elapsed.TotalSeconds, 1) } }
        if ($st -match '已就绪|下载失败|校验失败|检查更新失败|已是最新') { $settled = $true; break }
        if (AnyErr $p) { throw '上一版在检查/下载更新时弹出错误框' }
    }
    if (-not $settled -or $last -notmatch '已就绪') { throw "没有等到「新版本 $ToTag 已就绪」（last=$last）" }

    # 4) 打开更新弹窗、截图、确认安装前 exe 仍是上一版（点击状态标签可能只激活窗口，重试几次）
    $dlg = $null
    for ($attempt = 0; $attempt -lt 3 -and -not $dlg; $attempt++) {
        [void][UpgU]::SetForegroundWindow([IntPtr]$w.Current.NativeWindowHandle); Start-Sleep -Milliseconds 400
        $status = (All $w) | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' -and $_.Current.Name -match '已就绪' } | Select-Object -First 1
        if (-not $status) { throw '找不到已就绪状态元素' }
        ClickEl $status; Start-Sleep -Seconds 2
        for ($k = 0; $k -lt 12 -and -not $dlg; $k++) { foreach ($e in (All $w)) { if ($e.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' -and $e.Current.Name -match '发现新版本') { $dlg = $e; break } }; if (-not $dlg) { Start-Sleep -Milliseconds 500 } }
    }
    if (-not $dlg) { throw '点击更新入口后没有出现更新弹窗' }
    [void][UpgU]::SetForegroundWindow([IntPtr]$dlg.Current.NativeWindowHandle); Start-Sleep -Milliseconds 500
    $shot = Join-Path $OutDir 'update-dialog.png'
    Shot $dlg $shot
    $dlgTexts = @(Texts $dlg)
    $dlgJoined = $dlgTexts -join ' | '
    Write-Host "dialog: $dlgJoined"
    if ($dlgJoined -notmatch [regex]::Escape($toVer)) { throw "弹窗文案里没有新版本 $toVer" }
    if ($dlgJoined -notmatch '已下载并校验') { throw '弹窗不是「已下载并校验」状态' }
    $kb = 0; if ($dlgJoined -match '更新包约\s*(\d+)\s*KB') { $kb = [int]$Matches[1] }
    $beforeVer = (Get-Item -LiteralPath $dstExe).VersionInfo.FileVersion
    if (-not (Test-VersionMatch $beforeVer $fromVer)) { throw "点击安装前 exe 应仍是 $fromVer，实际 $beforeVer" }
    $btn = (All $dlg) | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' -and $_.Current.Name -eq '立即更新并重启' } | Select-Object -First 1
    if (-not $btn -or -not $btn.Current.IsEnabled) { throw '找不到可用的「立即更新并重启」按钮' }
    ClickEl $btn; Write-Host 'clicked install'

    # 5) 等替换重启，校验版本/哈希
    $upgraded = $false
    for ($i = 0; $i -lt 90; $i++) {
        Start-Sleep -Seconds 1
        $fv = (Get-Item -LiteralPath $dstExe).VersionInfo.FileVersion
        if ((Test-VersionMatch $fv $toVer) -and @(Get-Process DocxPrint -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match [regex]::Escape($toVer) }).Count -gt 0) { $upgraded = $true; break }
    }
    if (-not $upgraded) { throw "90 秒内没有升级到 $toVer（当前 $((Get-Item $dstExe).VersionInfo.FileVersion)）" }
    $fe = Get-Item -LiteralPath $dstExe
    $sha = (Get-FileHash -LiteralPath $dstExe -Algorithm SHA256).Hash.ToUpperInvariant()
    if ($ExpectedSha256) {
        if ($sha -ne $ExpectedSha256.ToUpperInvariant()) { throw "新 exe SHA256 不一致：实际 $sha，期望 $ExpectedSha256" }
    } else {
        Write-Host '未提供 ExpectedSha256：跳过新 exe 与 GitHub CI 资产的一致性校验，结果中不作此声明。' -ForegroundColor Yellow
    }
    Write-Host "upgraded: $($fe.VersionInfo.FileVersion)  $($fe.Length) bytes  SHA256=$sha"

    # 6) 新版界面：关于/最新版本 + 分栏压力测试
    $p2 = Get-Process DocxPrint -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match [regex]::Escape($toVer) } | Select-Object -First 1
    $w2 = GetMain $p2
    [void][UpgU]::SetForegroundWindow([IntPtr]$w2.Current.NativeWindowHandle); Start-Sleep -Milliseconds 1200
    $aboutOk = $false
    try {
        $about = (All $w2) | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' -and $_.Current.Name -eq '关于' } | Select-Object -First 1
        if ($about) {
            ClickEl $about; Start-Sleep -Seconds 2
            foreach ($e in (All $w2)) { if ($e.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' -and $e.Current.Name -match ('版本\s*' + [regex]::Escape($toVer))) { $aboutOk = $true } }
            [System.Windows.Forms.SendKeys]::SendWait('{ESC}'); Start-Sleep -Milliseconds 800
        }
    } catch {
        Write-Host "about check skipped: $($_.Exception.Message)" -ForegroundColor Yellow
        try { [System.Windows.Forms.SendKeys]::SendWait('{ESC}') } catch { }
    }
    $w2 = GetMain $p2
    $h = [IntPtr]$p2.MainWindowHandle
    [void][UpgU]::ShowWindow($h, 6); Start-Sleep -Milliseconds 800
    [void][UpgU]::ShowWindow($h, 9); Start-Sleep -Milliseconds 800
    [void][UpgU]::ShowWindow($h, 3); Start-Sleep -Milliseconds 800
    [void][UpgU]::ShowWindow($h, 9); Start-Sleep -Milliseconds 800
    $stressOk = $true
    foreach ($sz in @(@(880, 520), @(1000, 700), @(1200, 900), @(700, 400), @(200, 100), @(880, 520))) {
        if ($p2.HasExited) { $stressOk = $false; break }
        [void][UpgU]::MoveWindow($h, 250, 200, $sz[0], $sz[1], $true); Start-Sleep -Milliseconds 500
        if (AnyErr $p2) { $stressOk = $false }
    }
    $bar = $null
    try { $w2 = GetMain $p2; foreach ($e in (All $w2)) { if ($e.Current.Name -eq '日志分隔条') { $bar = $e; break } } } catch { $bar = $null }
    if ($bar) {
        $r = $bar.Current.BoundingRectangle; $cx = [int]($r.X + $r.Width / 2); $cy = [int]($r.Y + $r.Height / 2)
        [void][UpgU]::SetCursorPos($cx, $cy); Start-Sleep -Milliseconds 250; [UpgU]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 120
        [void][UpgU]::SetCursorPos($cx, $cy - 30); Start-Sleep -Milliseconds 300; [UpgU]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 500
        if (AnyErr $p2) { $stressOk = $false }
    } else {
        Write-Host 'splitter bar not found (skipped drag)' -ForegroundColor Yellow
    }
    [void]$p2.CloseMainWindow(); if (-not $p2.WaitForExit(5000)) { $p2.Kill() }; Start-Sleep -Milliseconds 600
    $saved = (Read-Text $settings) | ConvertFrom-Json
    $logHeight = [int]$saved.LogHeight
    if ($logHeight -le 0 -or -not $stressOk) { throw "分栏压力测试失败：stressOk=$stressOk LogHeight=$logHeight" }

    $result = [ordered]@{
        fromTag = $FromTag; toTag = $ToTag; prevVersion = $fromVer; newVersion = $toVer
        sha256 = $sha; size = $fe.Length; readySeconds = $readyAt; dialogKb = $kb
        aboutOk = $aboutOk; stressOk = $stressOk; logHeight = $logHeight
        screenshot = $shot; verifiedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    }
    Write-Text (Join-Path $OutDir 'result.json') ($result | ConvertTo-Json -Depth 4)
    Write-Host "RESULT OK: $FromTag -> $ToTag  ready=${readyAt}s  size=$($fe.Length)  sha=$sha  about=$aboutOk stress=$stressOk logHeight=$logHeight"
}
catch {
    $failed = $true
    Write-Host "VERIFY FAILED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host '--- log tail ---'; Get-LogTail | ForEach-Object { Write-Host "  $_" }
    $err = [ordered]@{ fromTag = $FromTag; toTag = $ToTag; error = $_.Exception.Message; verifiedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') }
    try { Write-Text (Join-Path $OutDir 'result.json') ($err | ConvertTo-Json -Depth 4) } catch { }
}
finally {
    Get-Process DocxPrint -ErrorAction SilentlyContinue | Stop-Process -Force
    Set-Content -LiteralPath $settings -Value $backup -Encoding UTF8 -NoNewline
    Remove-Item $testRoot -Recurse -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 300
    Write-Host 'settings restored'
}
if ($failed) { exit 1 }
exit 0
