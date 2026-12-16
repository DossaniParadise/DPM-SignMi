#Requires -Version 7
<#
  Runs inside GitHub Actions (see .github/workflows/push-signature.yml).
  push:   writes sig/<sha256(mailbox)>.json with the signature + logo.
  remove: deletes that file, so the person goes back to their own signature.
  It never signs in to Exchange or changes any mailbox setting.
#>
$ErrorActionPreference = 'Stop'
function Summary([string]$Text) { $Text | Add-Content -Path $env:GITHUB_STEP_SUMMARY -Encoding utf8 }
function Fail([string]$Message) { Write-Host "::error::$Message"; Summary "### ❌ $Message"; exit 1 }

$requestId = "$env:REQUEST_ID".Trim()
$mailbox   = "$env:MAILBOX".Trim().ToLowerInvariant()
$action    = "$env:ACTION".Trim().ToLowerInvariant()
if (-not $action) { $action = 'push' }

if ($requestId -notmatch '^[a-z0-9-]{6,48}$') { Fail "Bad request id." }
if ($action -notin 'push', 'remove') { Fail "Unknown action: $action" }
if ($mailbox -notmatch '^[^\s@<>"''`;|&$]+@[a-z0-9.-]+\.[a-z]{2,}$') { Fail "That doesn't look like an email address: $mailbox" }

$allowed = "$env:ALLOWED_DOMAINS".Split(',', [StringSplitOptions]::RemoveEmptyEntries) | ForEach-Object { $_.Trim().ToLowerInvariant() }
if (-not $allowed) { Fail "Repo variable ALLOWED_DOMAINS is not set (for example: dossaniparadise.com)." }
if ($allowed -notcontains $mailbox.Split('@')[1]) { Fail "$($mailbox.Split('@')[1]) is not in ALLOWED_DOMAINS." }

$hash = -join ([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($mailbox)) | ForEach-Object { $_.ToString('x2') })
$root = Join-Path $PSScriptRoot '..'
$sigFile = Join-Path $root 'sig' "$hash.json"

if ($action -eq 'remove') {
    if (Test-Path $sigFile) { Remove-Item $sigFile -Force; Summary "### ✅ Removed the SignMi signature for $mailbox" }
    else { Summary "### ℹ️ $mailbox had no SignMi signature" }
    exit 0
}

try {
    $sig = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String("$env:PAYLOAD")) | ConvertFrom-Json
} catch { Fail "The signature data from the page could not be read." }

$html = [string]$sig.html
if ([string]::IsNullOrWhiteSpace($html)) { Fail "The signature is empty." }
if ($html.Length -gt 25000) { Fail "The signature is too long for Outlook." }
if ($html -match '(?i)<\s*(script|iframe|object|embed|form)\b' -or $html -match '(?i)\son\w+\s*=') { Fail "The signature contains code that isn't allowed in a signature." }

$logo = [Convert]::ToBase64String([IO.File]::ReadAllBytes((Join-Path $root 'assets' 'logo.png')))

$record = [ordered]@{
    version = $requestId
    updated = (Get-Date).ToUniversalTime().ToString('o')
    name    = [string]$sig.name
    html    = $html
    text    = [string]$sig.text
    logo    = $logo
}
New-Item -ItemType Directory -Force -Path (Split-Path $sigFile) | Out-Null
$record | ConvertTo-Json -Depth 4 | Set-Content -Path $sigFile -Encoding utf8NoBOM
Summary "### ✅ Published the SignMi signature for $mailbox"
Summary "Live in Outlook about a minute after this run finishes (for people who have the SignMi add-in)."
