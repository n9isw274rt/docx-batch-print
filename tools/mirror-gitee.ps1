# 把 GitHub Release 的发布包与 SHA256SUMS.txt 原样镜像到 Gitee Releases（更新下载备用源）。
# 用法：pwsh tools\mirror-gitee.ps1 -Tag v1.4.4 [-TokenFile <本机凭据文件>]
# token 优先取 -Token / 环境变量 GITEE_TOKEN / -TokenFile；不要把 token 写进仓库。
param(
    [Parameter(Mandatory = $true)][string]$Tag,
    [string]$Token = $env:GITEE_TOKEN,
    [string]$TokenFile = '',
    [string]$Title = '',
    [string]$NotesFile = '',
    [string]$AssetDir = '',
    [string]$WorkDir = '',
    [string]$GitHubOwner = 'n9isw274rt',
    [string]$GitHubRepo = 'docx-batch-print',
    [string]$GiteeOwner = 'kjhg345tr',
    [string]$GiteeRepo = 'docx-batch-print'
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (-not $WorkDir) { $WorkDir = Join-Path $root "out\gitee-mirror\$Tag" }
New-Item -ItemType Directory -Force -Path $WorkDir | Out-Null
if (-not $Token -and $TokenFile) { $Token = (Get-Content -LiteralPath $TokenFile -Raw -Encoding UTF8).Trim() }
if (-not $Token) { throw '缺少 Gitee token：请设置 GITEE_TOKEN，或传 -TokenFile（不要把 token 提交到仓库）' }
# 统一脱敏：任何向外抛出的异常消息都不保留 token（也不保留带 access_token 的 URL）。
function Protect-Secret([string]$Text) {
    if ($null -eq $Text) { return '' }
    $clean = $Text
    foreach ($secret in @($script:Token, $script:ghToken)) {
        if ($secret) { $clean = $clean.Replace([string]$secret, '***') }
    }
    return $clean
}
trap {
    $safeMessage = Protect-Secret $_.Exception.Message
    throw $safeMessage
}
if (-not $NotesFile) {
    $candidate = Join-Path $root "docs\release-notes\$Tag.md"
    if (Test-Path -LiteralPath $candidate) { $NotesFile = $candidate }
}
$giteeApi = "https://gitee.com/api/v5/repos/$GiteeOwner/$GiteeRepo"
$utf8 = New-Object System.Text.UTF8Encoding($false)
function Read-JsonFile([string]$path) { Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json }
function Invoke-Gitee([string]$method, [string]$url, [string[]]$formArgs, [string]$outFile) {
    $curlArgs = @('-sS', '--max-time', '90', '-X', $method, $url) + $formArgs + @('-o', $outFile, '-w', '%{http_code}')
    # curl 的 stderr 可能回显 URL/参数（含 token），必须捕获后丢弃，只保留退出码与 HTTP 状态码。
    $raw = @(& curl.exe @curlArgs 2>&1)
    $curlExit = $LASTEXITCODE
    if ($curlExit -ne 0) { throw "Gitee API 请求失败（curl 退出码 $curlExit）。" }
    $httpText = if ($raw.Count -gt 0) { ([string]$raw[-1]).Trim() } else { '' }
    if ($httpText -notmatch '^\d{3}$') { throw 'Gitee API 请求未返回有效 HTTP 状态码。' }
    return [int]$httpText
}

# 1) 读取 GitHub Release，拿到资产清单（大小用于校验）
$relRaw = & gh api "repos/$GitHubOwner/$GitHubRepo/releases/tags/$Tag" 2>$null
if ($LASTEXITCODE -ne 0) { throw "无法读取 GitHub Release $Tag（需要 gh 已登录）" }
$rel = $relRaw | ConvertFrom-Json
$assets = @($rel.assets | Where-Object { $_.name -match '\.(exe|zip)$' -or $_.name -eq 'SHA256SUMS.txt' })
if ($assets.Count -lt 2 -or -not ($assets | Where-Object { $_.name -eq 'SHA256SUMS.txt' })) {
    throw "GitHub Release $Tag 缺少 exe/zip 或 SHA256SUMS.txt"
}
if (-not $Title) { $Title = if ($rel.name) { $rel.name } else { $Tag } }

# 2) 准备本地资产：优先 -AssetDir / 已有文件，否则走 GitHub API 资产端点（比 CDN 稳）
$ghToken = $null
foreach ($a in $assets) {
    $dest = Join-Path $WorkDir $a.name
    if (Test-Path -LiteralPath $dest) {
        $len = (Get-Item -LiteralPath $dest).Length
        if ($len -eq [int64]$a.size) { continue }
    }
    if ($AssetDir) {
        $local = Join-Path $AssetDir $a.name
        if (Test-Path -LiteralPath $local) {
            Copy-Item -LiteralPath $local -Destination $dest -Force
            if ((Get-Item -LiteralPath $dest).Length -eq [int64]$a.size) { continue }
        }
    }
    if (-not $ghToken) { $ghToken = (& gh auth token).Trim(); if (-not $ghToken) { throw 'gh auth token 不可用' } }
    & curl.exe -sS -L --max-time 300 -H "Authorization: Bearer $ghToken" -H 'Accept: application/octet-stream' `
        -o $dest "https://api.github.com/repos/$GitHubOwner/$GitHubRepo/releases/assets/$($a.id)" 2>$null
    if ($LASTEXITCODE -ne 0) { throw "下载 GitHub 资产失败：$($a.name)" }
    if ((Get-Item -LiteralPath $dest).Length -ne [int64]$a.size) { throw "GitHub 资产大小不符：$($a.name)" }
}
# 用 SHA256SUMS.txt 校验本地文件
$sumsPath = Join-Path $WorkDir 'SHA256SUMS.txt'
$expected = @{}
foreach ($line in (Get-Content -LiteralPath $sumsPath -Encoding UTF8)) {
    if ($line.Trim() -match '^([0-9A-Fa-f]{64})\s+\*?(.+)$') { $expected[$Matches[2].Trim()] = $Matches[1].ToUpperInvariant() }
}
foreach ($a in $assets) {
    if ($a.name -eq 'SHA256SUMS.txt') { continue }
    if (-not $expected.ContainsKey($a.name)) { throw "SHA256SUMS.txt 缺少 $($a.name)" }
    $hash = (Get-FileHash -LiteralPath (Join-Path $WorkDir $a.name) -Algorithm SHA256).Hash
    if ($hash -ne $expected[$a.name]) { throw "本地资产 SHA256 不符：$($a.name)" }
}

# 3) 找到或创建 Gitee Release；名称/正文用 UTF-8 文件传给 curl，避免中文参数乱码
$nameFile = Join-Path $WorkDir '.release-name.txt'
$bodyFile = Join-Path $WorkDir '.release-body.md'
[System.IO.File]::WriteAllText($nameFile, $Title, $utf8)
$body = if ($NotesFile -and (Test-Path -LiteralPath $NotesFile)) { Get-Content -LiteralPath $NotesFile -Raw -Encoding UTF8 } else { [string]$rel.body }
[System.IO.File]::WriteAllText($bodyFile, ($body + "`n"), $utf8)

$listFile = Join-Path $WorkDir '.releases.json'
$code = Invoke-Gitee 'GET' "$giteeApi/releases?access_token=$Token&per_page=100" @() $listFile
if ($code -ne 200) { throw "读取 Gitee Releases 失败：HTTP $code" }
$existing = @(Read-JsonFile $listFile) | Where-Object { $_.tag_name -eq $Tag } | Select-Object -First 1
$respFile = Join-Path $WorkDir '.release-response.json'
if ($existing) {
    $rid = $existing.id
    $code = Invoke-Gitee 'PATCH' "$giteeApi/releases/$rid" @(
        '--data-urlencode', "access_token=$Token",
        '--data-urlencode', "tag_name=$Tag",
        '--data-urlencode', "name@$nameFile",
        '--data-urlencode', "body@$bodyFile",
        '--data-urlencode', 'prerelease=false'
    ) $respFile
    if ($code -ne 200) { throw "更新 Gitee Release 失败：HTTP $code" }
} else {
    $code = Invoke-Gitee 'POST' "$giteeApi/releases" @(
        '--data-urlencode', "access_token=$Token",
        '--data-urlencode', "tag_name=$Tag",
        '--data-urlencode', "name@$nameFile",
        '--data-urlencode', "body@$bodyFile",
        '--data-urlencode', 'prerelease=false',
        '--data-urlencode', 'target_commitish=master'
    ) $respFile
    if ($code -ne 201 -and $code -ne 200) { throw "创建 Gitee Release 失败：HTTP $code" }
}
$relGitee = Read-JsonFile $respFile
$rid = $relGitee.id
if (-not $rid) { throw 'Gitee Release 响应里没有 id' }

# 4) 上传缺失的资产（同名已存在则跳过；不重复上传）
foreach ($a in $assets) {
    $current = @((Read-JsonFile $respFile).assets) | Where-Object { $_.name -eq $a.name }
    if ($current) { continue }
    $path = Join-Path $WorkDir $a.name
    $upFile = Join-Path $WorkDir ('.attach-' + $a.name + '.json')
    $code = Invoke-Gitee 'POST' "$giteeApi/releases/$rid/attach_files" @(
        '-F', "access_token=$Token", '-F', "file=@$path"
    ) $upFile
    if ($code -ne 201 -and $code -ne 200) { throw "上传 Gitee 资产失败：$($a.name) HTTP $code" }
    Write-Host (Protect-Secret "uploaded: $($a.name)")
}

# 5) 回读 Gitee Release（列表接口；按 id 取单条在 Gitee 上不可用），逐个资产下载并核对 SHA256
$code = Invoke-Gitee 'GET' "$giteeApi/releases?access_token=$Token&per_page=100" @() $respFile
if ($code -ne 200) { throw "回读 Gitee Release 失败：HTTP $code" }
$final = @(Read-JsonFile $respFile) | Where-Object { $_.tag_name -eq $Tag } | Select-Object -First 1
if (-not $final) { throw "回读 Gitee Release 失败：找不到 $Tag" }
$gAssets = @($final.assets)
foreach ($a in $assets) {
    $ga = $gAssets | Where-Object { $_.name -eq $a.name } | Select-Object -First 1
    if (-not $ga) { throw "Gitee Release 缺少资产：$($a.name)" }
    $tmp = Join-Path $WorkDir ('.verify-' + $a.name)
    & curl.exe -sS -L --max-time 120 -o $tmp $ga.browser_download_url
    if ($LASTEXITCODE -ne 0) { throw "下载 Gitee 资产失败：$($a.name)" }
    $h = (Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash
    $local = (Get-FileHash -LiteralPath (Join-Path $WorkDir $a.name) -Algorithm SHA256).Hash
    if ($h -ne $local) { throw "Gitee 资产哈希不一致：$($a.name)" }
    Remove-Item -LiteralPath $tmp -Force
}
Write-Host (Protect-Secret "Gitee mirror ready: $($final.name) ($Tag)")
Write-Host (Protect-Secret "  $((($final.assets) | Where-Object { $_.name -match '\.(exe|zip)$|SHA256SUMS' } | ForEach-Object { $_.browser_download_url }) -join "`n  ")")
