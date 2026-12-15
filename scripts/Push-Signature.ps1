#Requires -Version 7
<#
  Runs inside GitHub Actions (see .github/workflows/push-signature.yml).
  1. Checks the request coming from the SignMi page.
  2. Writes sig/<sha256(mailbox)>.json for the SignMi desktop agent.
  3. Sets the Outlook on the web / new Outlook signature with
     Set-MailboxMessageConfiguration, as the default for new mail and for
     replies/forwards, then records the result in the same JSON file.

  Outputs (GITHUB_OUTPUT): published=true|false, owa_status=applied|roaming|failed
#>
$ErrorActionPreference = 'Stop'

function Out-Gh([string]$Name, [string]$Value) { "$Name=$Value" | Add-Content -Path $env:GITHUB_OUTPUT -Encoding utf8 }
function Summary([string]$Text) { $Text | Add-Content -Path $env:GITHUB_STEP_SUMMARY -Encoding utf8 }
function Fail([string]$Message) {
    Write-Host "::error::$Message"
    Summary "### ❌ $Message"
    Out-Gh 'published' 'false'
    exit 1
}

# ── 1. Check the request ────────────────────────────────────────────────
$requestId = "$env:REQUEST_ID".Trim()
$mailbox   = "$env:MAILBOX".Trim().ToLowerInvariant()

if ($requestId -notmatch '^[a-z0-9-]{6,48}$') { Fail "Bad request id." }
if ($mailbox -notmatch '^[^\s@<>"''`;|&$]+@[a-z0-9.-]+\.[a-z]{2,}$') { Fail "That doesn't look like an email address: $mailbox" }

$allowed = "$env:ALLOWED_DOMAINS".Split(',', [StringSplitOptions]::RemoveEmptyEntries) | ForEach-Object { $_.Trim().ToLowerInvariant() }
if (-not $allowed) { Fail "Repo variable ALLOWED_DOMAINS is not set (for example: dossaniparadise.com)." }
$domain = $mailbox.Split('@')[1]
if ($allowed -notcontains $domain) { Fail "$domain is not in ALLOWED_DOMAINS ($($allowed -join ', '))." }

try {
    $json = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String("$env:PAYLOAD"))
    $sig  = $json | ConvertFrom-Json
} catch { Fail "The signature data from the page could not be read." }

$html = [string]$sig.html
$text = [string]$sig.text
if ([string]::IsNullOrWhiteSpace($html)) { Fail "The signature is empty." }
if ($html -match '(?i)<\s*(script|iframe|object|embed|form)\b' -or $html -match '(?i)\son\w+\s*=') { Fail "The signature contains code that isn't allowed in a signature." }

# Outlook on the web gets the logo embedded; the desktop agent uses its own copy.
$logoPath = Join-Path $PSScriptRoot '..' 'assets' 'logo.png'
$logoData = 'data:image/png;base64,' + [Convert]::ToBase64String([IO.File]::ReadAllBytes($logoPath))
$owaHtml  = $html.Replace('{{LOGO}}', $logoData)

# ── 2. Publish for the desktop agent ────────────────────────────────────
$hash = -join ([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($mailbox)) | ForEach-Object { $_.ToString('x2') })
$sigDir  = Join-Path $PSScriptRoot '..' 'sig'
$sigFile = Join-Path $sigDir "$hash.json"
New-Item -ItemType Directory -Force -Path $sigDir | Out-Null

$record = [ordered]@{
    version = $requestId
    updated = (Get-Date).ToUniversalTime().ToString('o')
    name    = [string]$sig.name
    html    = $html
    text    = $text
    owa     = [ordered]@{ status = 'pending'; detail = '' }
}
function Save-Record { $record | ConvertTo-Json -Depth 5 | Set-Content -Path $sigFile -Encoding utf8NoBOM }
Save-Record
Out-Gh 'published' 'true'

# ── 3. Exchange Online ──────────────────────────────────────────────────
$owaStatus = 'failed'
$detail = ''
$pfxPath = Join-Path $env:RUNNER_TEMP 'signmi.pfx'
try {
    foreach ($v in 'EXO_APP_ID', 'EXO_ORGANIZATION', 'EXO_CERT_PFX_BASE64', 'EXO_CERT_PASSWORD') {
        if ([string]::IsNullOrWhiteSpace([Environment]::GetEnvironmentVariable($v))) { throw "Repo setting $v is missing." }
    }

    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement | Where-Object Version -ge '3.5.0')) {
        Set-PSRepository PSGallery -InstallationPolicy Trusted
        Install-Module ExchangeOnlineManagement -MinimumVersion 3.5.0 -Scope CurrentUser -Force -AllowClobber
    }
    Import-Module ExchangeOnlineManagement

    [IO.File]::WriteAllBytes($pfxPath, [Convert]::FromBase64String($env:EXO_CERT_PFX_BASE64))
    $pw = ConvertTo-SecureString $env:EXO_CERT_PASSWORD -AsPlainText -Force
    Connect-ExchangeOnline -AppId $env:EXO_APP_ID -Organization $env:EXO_ORGANIZATION `
        -CertificateFilePath $pfxPath -CertificatePassword $pw -ShowBanner:$false

    $mbx = Get-EXOMailbox -Identity $mailbox -ErrorAction SilentlyContinue
    if (-not $mbx) { throw "No mailbox found for $mailbox." }

    # When Microsoft's roaming signatures are on, Outlook on the web and new
    # Outlook ignore signatures set this way. We still save it, and say so.
    $postponed = [bool](Get-OrganizationConfig).PostponeRoamingSignaturesUntilLater

    Set-MailboxMessageConfiguration -Identity $mbx.PrimarySmtpAddress `
        -SignatureHtml $owaHtml `
        -SignatureText $text `
        -AutoAddSignature $true `
        -AutoAddSignatureOnReply $true `
        -Confirm:$false

    $check = Get-MailboxMessageConfiguration -Identity $mbx.PrimarySmtpAddress
    if (-not $check.AutoAddSignature -or -not $check.AutoAddSignatureOnReply -or [string]::IsNullOrWhiteSpace($check.SignatureHtml)) {
        throw "Exchange accepted the command, but the signature didn't stick."
    }

    if ($postponed) {
        $owaStatus = 'applied'
        $detail = "Default for new messages and replies/forwards in Outlook on the web and new Outlook."
    } else {
        $owaStatus = 'roaming'
        $detail = "Saved to the mailbox, but roaming signatures are on in this tenant (PostponeRoamingSignaturesUntilLater = False), so Outlook on the web and new Outlook won't show it."
        Write-Host "::warning::$detail"
    }
} catch {
    $owaStatus = 'failed'
    $detail = $_.Exception.Message
    Write-Host "::error::$detail"
} finally {
    if (Test-Path $pfxPath) { Remove-Item $pfxPath -Force }
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}
}

$record.owa = [ordered]@{ status = $owaStatus; detail = $detail }
Save-Record
Out-Gh 'owa_status' $owaStatus

$icon = @{ applied = '✅'; roaming = '⚠️'; failed = '❌' }[$owaStatus]
Summary "### $icon $mailbox"
Summary "- **Outlook on the web / new Outlook:** $owaStatus — $detail"
Summary "- **Classic Outlook:** published for the SignMi agent as ``sig/$hash.json``"
