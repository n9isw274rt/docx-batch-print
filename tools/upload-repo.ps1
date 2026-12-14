param(
    [string]$Repo = "n9isw274rt/docx-batch-print",
    [string]$Root = "D:\Project\DocxPrint",
    [string]$Tag = "v1.0.0",
    [string]$Message = "feat: docx 批量打印 1.0.0"
)

$ErrorActionPreference = 'Stop'
Set-Location $Root

function Invoke-GhJson([string]$endpoint, [string]$json, [string]$method = 'POST') {
    $tmp = Join-Path $env:TEMP ("gh-" + [guid]::NewGuid().ToString('N') + ".json")
    [IO.File]::WriteAllText($tmp, $json, [Text.UTF8Encoding]::new($false))
    try { return (gh api $endpoint -X $method --input $tmp | Out-String).Trim() }
    finally { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
}

# 0) 空仓库不能直接建 blob，先用 Contents API 塞一个文件换来首个 commit
$boot = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("# DocxPrint`n"))
$bootBody = @{ message = 'chore: init'; content = $boot } | ConvertTo-Json -Compress
$bootResp = Invoke-GhJson "repos/$Repo/contents/.bootstrap" $bootBody 'PUT'
$parent = ($bootResp | ConvertFrom-Json).commit.sha
Write-Host "bootstrap commit = $parent"

$excluded = @('(^|\\)bin\\', '(^|\\)obj\\', '(^|\\)publish\\', '(^|\\)out\\', '(^|\\)\.git\\', '(^|\\)\.bootstrap$')
$files = Get-ChildItem -Recurse -File | Where-Object {
    $rel = $_.FullName.Substring($Root.Length + 1)
    -not ($excluded | Where-Object { $rel -match $_ })
}
Write-Host "上传 $($files.Count) 个文件 ..."

$entries = @()
foreach ($f in $files) {
    $rel = $f.FullName.Substring($Root.Length + 1) -replace '\\', '/'
    $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($f.FullName))
    $body = @{ content = $b64; encoding = 'base64' } | ConvertTo-Json -Compress
    $resp = Invoke-GhJson "repos/$Repo/git/blobs" $body
    $sha = ($resp | ConvertFrom-Json).sha
    $entries += [pscustomobject]@{ path = $rel; mode = '100644'; type = 'blob'; sha = $sha }
    Write-Host ("  {0,-42} {1}" -f $rel, $sha.Substring(0, 8))
}

$treeBody = @{ tree = $entries } | ConvertTo-Json -Depth 6 -Compress
$treeSha = ((Invoke-GhJson "repos/$Repo/git/trees" $treeBody) | ConvertFrom-Json).sha
Write-Host "tree = $treeSha"

$commitBody = @{ message = $Message; tree = $treeSha; parents = @($parent) } | ConvertTo-Json -Compress
$commitSha = ((Invoke-GhJson "repos/$Repo/git/commits" $commitBody) | ConvertFrom-Json).sha
Write-Host "commit = $commitSha"

$refBody = @{ sha = $commitSha; force = $true } | ConvertTo-Json -Compress
Invoke-GhJson "repos/$Repo/git/refs/heads/main" $refBody 'PATCH' | Out-Null
gh api "repos/$Repo" -X PATCH -f "default_branch=main" --jq '.default_branch' | Out-Null
Write-Host "main -> $commitSha"

$tagBody = @{ ref = "refs/tags/$Tag"; sha = $commitSha } | ConvertTo-Json -Compress
Invoke-GhJson "repos/$Repo/git/refs" $tagBody 'POST' | Out-Null
Write-Host "tag $Tag -> $commitSha"
