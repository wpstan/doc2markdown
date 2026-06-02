<#
.SYNOPSIS
    Publish the doc2markdown project to a new GitHub repository in one shot.

.DESCRIPTION
    Uses the GitHub REST API to:
      1. Resolve the authenticated user (the token owner).
      2. Create the repository (or reuse it if it already exists).
      3. Upload all project files as blobs.
      4. Create a tree, a single commit, and the main branch ref pointing to it.
    No git CLI required.

.PARAMETER RepoName
    Name for the GitHub repository. Defaults to "doc2markdown".

.PARAMETER Visibility
    "public" (default) or "private".

.PARAMETER Description
    Short description shown on the repo page.

.PARAMETER CommitMessage
    Message for the initial commit.

.EXAMPLE
    $env:GITHUB_TOKEN = "ghp_xxxxxxxxxxxxxxxxxxxx"
    .\publish_to_github.ps1

.EXAMPLE
    .\publish_to_github.ps1 -RepoName "doc2md" -Visibility private

.NOTES
    Requires PowerShell 5.1+ and a GitHub Personal Access Token with the
    "repo" scope. Get one at https://github.com/settings/tokens.
#>

[CmdletBinding()]
param(
    [string] $RepoName = "doc2markdown",
    [ValidateSet("public", "private")]
    [string] $Visibility = "public",
    [string] $Description = "Convert .doc and .docx files to Markdown",
    [string] $CommitMessage = "Initial commit: doc2markdown tool",
    [string] $Branch = "main"
)

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# ---------------------------------------------------------------------------
# 1. Token check
# ---------------------------------------------------------------------------
if (-not $env:GITHUB_TOKEN) {
    Write-Host ""
    Write-Host "ERROR: `$env:GITHUB_TOKEN is not set." -ForegroundColor Red
    Write-Host ""
    Write-Host "Generate a token (need 'repo' scope) at:"
    Write-Host "  https://github.com/settings/tokens"
    Write-Host ""
    Write-Host "Then set it in this shell and re-run:"
    Write-Host '  $env:GITHUB_TOKEN = "ghp_xxxxxxxxxxxxxxxxxxxx"'
    Write-Host "  .\publish_to_github.ps1"
    Write-Host ""
    exit 1
}

$token = $env:GITHUB_TOKEN
$headers = @{
    "Authorization"        = "Bearer $token"
    "Accept"               = "application/vnd.github+json"
    "X-GitHub-Api-Version" = "2022-11-28"
    "User-Agent"           = "doc2markdown-publisher"
}

function Invoke-GhApi {
    param(
        [string] $Method,
        [string] $Uri,
        [hashtable] $Body
    )
    $params = @{
        Uri     = $Uri
        Method  = $Method
        Headers = $headers
    }
    if ($Body) {
        $params["Body"] = ($Body | ConvertTo-Json -Depth 12)
        $params["ContentType"] = "application/json"
    }
    return Invoke-RestMethod @params
}

# ---------------------------------------------------------------------------
# 2. Resolve the authenticated user (repo owner)
# ---------------------------------------------------------------------------
Write-Host -NoNewline "Resolving GitHub user... "
try {
    $user = Invoke-GhApi -Method Get -Uri "https://api.github.com/user"
    $owner = $user.login
    Write-Host "$owner" -ForegroundColor Green
}
catch {
    Write-Host "FAILED" -ForegroundColor Red
    Write-Host "Could not authenticate. Is your token valid? Does it have 'repo' scope?"
    if ($_.Exception.Response) {
        $reader = New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())
        Write-Host $reader.ReadToEnd()
    }
    exit 1
}

# ---------------------------------------------------------------------------
# 3. Create the repo (or detect that it already exists)
# ---------------------------------------------------------------------------
$repoApi = "https://api.github.com/repos/$owner/$RepoName"
$repoExists = $false
try {
    $null = Invoke-GhApi -Method Get -Uri $repoApi
    $repoExists = $true
    Write-Host "Repo $owner/$RepoName already exists. Will publish into it." -ForegroundColor Yellow
}
catch [System.Net.WebException] {
    if ($_.Exception.Response.StatusCode -ne 404) { throw }
}

if (-not $repoExists) {
    Write-Host -NoNewline "Creating repo $owner/$RepoName ($Visibility)... "
    $createBody = @{
        name        = $RepoName
        description = $Description
        private     = ($Visibility -eq "private")
        auto_init   = $false
    }
    try {
        $null = Invoke-GhApi -Method Post -Uri "https://api.github.com/user/repos" -Body $createBody
        Write-Host "OK" -ForegroundColor Green
    }
    catch {
        Write-Host "FAILED" -ForegroundColor Red
        if ($_.Exception.Response) {
            $reader = New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())
            Write-Host $reader.ReadToEnd()
        }
        exit 1
    }
}

# ---------------------------------------------------------------------------
# 4. Collect the files we want to publish
# ---------------------------------------------------------------------------
$projectRoot = $PSScriptRoot
if (-not $projectRoot) { $projectRoot = (Get-Location).Path }

# (relative path on disk) -> (path in the repo, with forward slashes)
$filesToPublish = @(
    @{ src = "README.md";                  dst = "README.md" }
    @{ src = "LICENSE";                    dst = "LICENSE" }
    @{ src = "doc2md.py";                  dst = "doc2md.py" }
    @{ src = "requirements.txt";           dst = "requirements.txt" }
    @{ src = ".gitignore";                 dst = ".gitignore" }
    @{ src = "verify.py";                  dst = "verify.py" }
    @{ src = "tests\test_doc2md.py";       dst = "tests/test_doc2md.py" }
    @{ src = "examples\README.md";         dst = "examples/README.md" }
    @{ src = "examples\sample.docx";       dst = "examples/sample.docx" }
    @{ src = "examples\make_samples.py";   dst = "examples/make_samples.py" }
)

# ---------------------------------------------------------------------------
# 5. Upload each file as a blob
# ---------------------------------------------------------------------------
Write-Host -NoNewline "Uploading files... "
$treeEntries = @()
foreach ($f in $filesToPublish) {
    $local = Join-Path $projectRoot $f.src
    if (-not (Test-Path -LiteralPath $local)) {
        Write-Host ""
        Write-Host "WARNING: skipping $($f.src) (not found)" -ForegroundColor Yellow
        continue
    }
    $bytes = [System.IO.File]::ReadAllBytes($local)
    $b64   = [Convert]::ToBase64String($bytes)
    $blob  = Invoke-GhApi -Method Post -Uri "$repoApi/git/blobs" -Body @{
        content  = $b64
        encoding = "base64"
    }
    $treeEntries += @{
        path = $f.dst
        mode = "100644"
        type = "blob"
        sha  = $blob.sha
    }
}
Write-Host "OK ($($treeEntries.Count) files)" -ForegroundColor Green

# ---------------------------------------------------------------------------
# 6. Create tree -> commit -> main branch ref
# ---------------------------------------------------------------------------
Write-Host -NoNewline "Creating commit... "
$tree = Invoke-GhApi -Method Post -Uri "$repoApi/git/trees" -Body @{
    tree = $treeEntries
}
$commit = Invoke-GhApi -Method Post -Uri "$repoApi/git/commits" -Body @{
    message = $CommitMessage
    tree    = $tree.sha
}
Write-Host "OK ($($commit.sha.Substring(0,7)))" -ForegroundColor Green

Write-Host -NoNewline "Updating $Branch branch... "
$refBody = @{
    ref = "refs/heads/$Branch"
    sha = $commit.sha
}
try {
    # Try to create the ref. Fails with 422 if it already exists.
    $null = Invoke-GhApi -Method Post -Uri "$repoApi/git/refs" -Body $refBody
    Write-Host "OK (created)" -ForegroundColor Green
}
catch {
    # Branch exists -> update it. WARNING: this is a force-update and rewrites
    # the branch history. Acceptable for an initial publish into an empty repo;
    # for ongoing updates, use a PR or a fast-forward merge instead.
    $null = Invoke-GhApi -Method Patch -Uri "$repoApi/git/refs/heads/$Branch" -Body $refBody
    Write-Host "OK (updated, force-pushed)" -ForegroundColor Yellow
}

# ---------------------------------------------------------------------------
# 7. Done
# ---------------------------------------------------------------------------
Write-Host ""
Write-Host "Published successfully!" -ForegroundColor Green
Write-Host "  https://github.com/$owner/$RepoName" -ForegroundColor Cyan
Write-Host ""
