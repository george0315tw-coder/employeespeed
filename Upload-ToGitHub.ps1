param(
  [string]$Owner = "george0315tw-coder",
  [string]$Repo = "employeespeed",
  [string]$Branch = "main",
  [string]$SourceDir = ".\outputs\github-upload\production-alert-dashboard",
  [string]$Message = "Initial production alert dashboard",
  [string]$Token = ""
)

$ErrorActionPreference = "Stop"

function ConvertFrom-SecureStringPlainText($secure) {
  $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
  try {
    return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr)
  } finally {
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
  }
}

function Invoke-GitHubApi($method, $path, $body = $null) {
  $headers = @{
    Authorization = "Bearer $script:GitHubToken"
    Accept = "application/vnd.github+json"
    "X-GitHub-Api-Version" = "2022-11-28"
    "User-Agent" = "production-alert-dashboard-uploader"
  }
  $uri = "https://api.github.com$path"
  if ($null -ne $body) {
    $json = $body | ConvertTo-Json -Depth 20
    return Invoke-RestMethod -Method $method -Uri $uri -Headers $headers -ContentType "application/json; charset=utf-8" -Body $json
  }
  return Invoke-RestMethod -Method $method -Uri $uri -Headers $headers
}

if (-not (Test-Path -LiteralPath $SourceDir -PathType Container)) {
  throw "找不到上傳來源資料夾：$SourceDir"
}

if ([string]::IsNullOrWhiteSpace($Token)) {
  $secure = Read-Host "請貼上 GitHub Personal Access Token（需要 repo 權限，畫面不會顯示）" -AsSecureString
  $Token = ConvertFrom-SecureStringPlainText $secure
}

if ([string]::IsNullOrWhiteSpace($Token)) {
  throw "沒有提供 GitHub token，無法上傳。"
}

$script:GitHubToken = $Token
$resolvedSource = (Resolve-Path -LiteralPath $SourceDir).Path

Write-Host "檢查 repository：$Owner/$Repo"
Invoke-GitHubApi "GET" "/repos/$Owner/$Repo" | Out-Null

$baseCommitSha = $null
$baseTreeSha = $null
try {
  $ref = Invoke-GitHubApi "GET" "/repos/$Owner/$Repo/git/ref/heads/$Branch"
  $baseCommitSha = $ref.object.sha
  $baseCommit = Invoke-GitHubApi "GET" "/repos/$Owner/$Repo/git/commits/$baseCommitSha"
  $baseTreeSha = $baseCommit.tree.sha
  Write-Host "找到既有分支 $Branch，會建立新的 commit。"
} catch {
  Write-Host "分支 $Branch 尚未有 commit，會建立初始 commit。"
}

if (-not $baseCommitSha) {
  Write-Host "初始化空白 repository..."
  $initContent = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("Initialized for production alert dashboard upload.`n"))
  Invoke-GitHubApi "PUT" "/repos/$Owner/$Repo/contents/.codex-init" @{
    message = "Initialize repository"
    content = $initContent
    branch = $Branch
  } | Out-Null

  $ref = Invoke-GitHubApi "GET" "/repos/$Owner/$Repo/git/ref/heads/$Branch"
  $baseCommitSha = $ref.object.sha
  $baseCommit = Invoke-GitHubApi "GET" "/repos/$Owner/$Repo/git/commits/$baseCommitSha"
  $baseTreeSha = $baseCommit.tree.sha
}

$files = @(
  Get-ChildItem -LiteralPath $resolvedSource -File -Recurse |
    Where-Object { $_.FullName -notmatch "\\.git\\" }
)

if ($files.Count -eq 0) {
  throw "上傳來源沒有檔案。"
}

$treeItems = New-Object System.Collections.Generic.List[object]
$i = 0
foreach ($file in $files) {
  $i++
  $relative = $file.FullName.Substring($resolvedSource.Length).TrimStart("\", "/") -replace "\\", "/"
  Write-Host ("[{0}/{1}] 上傳 blob：{2}" -f $i, $files.Count, $relative)
  $bytes = [IO.File]::ReadAllBytes($file.FullName)
  $base64 = [Convert]::ToBase64String($bytes)
  $blob = Invoke-GitHubApi "POST" "/repos/$Owner/$Repo/git/blobs" @{
    content = $base64
    encoding = "base64"
  }
  $treeItems.Add([pscustomobject]@{
    path = $relative
    mode = "100644"
    type = "blob"
    sha = $blob.sha
  }) | Out-Null
}

if ($baseTreeSha) {
  $treeItems.Add([pscustomobject]@{
    path = ".codex-init"
    mode = "100644"
    type = "blob"
    sha = $null
  }) | Out-Null
}

$treeBody = @{ tree = $treeItems.ToArray() }
if ($baseTreeSha) {
  $treeBody.base_tree = $baseTreeSha
}

Write-Host "建立 tree..."
$tree = Invoke-GitHubApi "POST" "/repos/$Owner/$Repo/git/trees" $treeBody

$commitBody = @{
  message = $Message
  tree = $tree.sha
}
if ($baseCommitSha) {
  $commitBody.parents = @($baseCommitSha)
}

Write-Host "建立 commit..."
$commit = Invoke-GitHubApi "POST" "/repos/$Owner/$Repo/git/commits" $commitBody

if ($baseCommitSha) {
  Write-Host "更新分支 $Branch..."
  Invoke-GitHubApi "PATCH" "/repos/$Owner/$Repo/git/refs/heads/$Branch" @{
    sha = $commit.sha
    force = $false
  } | Out-Null
} else {
  Write-Host "建立分支 $Branch..."
  Invoke-GitHubApi "POST" "/repos/$Owner/$Repo/git/refs" @{
    ref = "refs/heads/$Branch"
    sha = $commit.sha
  } | Out-Null
}

Write-Host ""
Write-Host "上傳完成：https://github.com/$Owner/$Repo"
Write-Host "Commit：$($commit.sha)"

