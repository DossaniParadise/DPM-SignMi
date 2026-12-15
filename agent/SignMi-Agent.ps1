<#
  SignMi desktop agent - classic Outlook for Windows.
  Runs as the signed-in user (no admin rights needed). For each mailbox in the
  user's Outlook profile, it looks for a signature pushed from the SignMi page,
  installs it, and makes it the default for new mail and for replies/forwards.

  Install with Install-SignMiAgent.ps1 (scheduled at sign-in + every 2 hours).
  Log: %LOCALAPPDATA%\SignMi\agent.log
#>
param(
    [string]$BaseUrl = 'https://dossaniparadise.github.io/DPM-SignMi',
    [string]$SignatureName = 'DPM Signature',
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$home2   = Join-Path $env:LOCALAPPDATA 'SignMi'
$logFile = Join-Path $home2 'agent.log'
New-Item -ItemType Directory -Force -Path $home2 | Out-Null
function Log([string]$m) {
    $line = '{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $m
    Add-Content -Path $logFile -Value $line -Encoding UTF8
    Write-Host $line
}
# keep the log small
if ((Test-Path $logFile) -and (Get-Item $logFile).Length -gt 512KB) { Remove-Item $logFile -Force }

$BaseUrl  = $BaseUrl.TrimEnd('/')
$stateKey = 'HKCU:\Software\DPM\SignMi'
$office   = 'HKCU:\Software\Microsoft\Office\16.0'
New-Item -Path $stateKey -Force | Out-Null

function Get-Sha256([string]$s) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { -join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($s)) | ForEach-Object { $_.ToString('x2') }) }
    finally { $sha.Dispose() }
}
function Read-RegString($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [byte[]]) { return ([Text.Encoding]::Unicode.GetString($v)).TrimEnd([char]0).Trim() }
    return ([string]$v).Trim()
}

# ── 1. Which mailboxes does this user have in Outlook? ─────────────────
$accounts = @()   # @{ Address; Key }
$profRoot = Join-Path $office 'Outlook\Profiles'
if (Test-Path $profRoot) {
    Get-ChildItem $profRoot -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.PSParentPath -match '9375CFF0413111d3B88A00104B2A6676$' } |
        ForEach-Object {
            $p = Get-ItemProperty -Path $_.PSPath -ErrorAction SilentlyContinue
            $addr = Read-RegString $p.'Account Name'
            if ($addr -match '^[^@\s]+@[^@\s]+\.[a-z]{2,}$') { $accounts += @{ Address = $addr.ToLowerInvariant(); Key = $_.PSPath } }
        }
}
$override = Read-RegString (Get-ItemProperty $stateKey -Name Mailbox -ErrorAction SilentlyContinue).Mailbox
$upn = ''
try { $upn = (& whoami.exe /upn 2>$null | Out-String).Trim() } catch {}
foreach ($extra in @($override, $upn)) {
    if ($extra -match '@' -and -not ($accounts | Where-Object { $_.Address -eq $extra.ToLowerInvariant() })) {
        $accounts += @{ Address = $extra.ToLowerInvariant(); Key = $null }
    }
}
if (-not $accounts) { Log 'No Outlook mailboxes found for this user yet. Nothing to do.'; exit 0 }

# ── 2. Install any pushed signatures ───────────────────────────────────
$sigDir = Join-Path $env:APPDATA 'Microsoft\Signatures'
New-Item -ItemType Directory -Force -Path $sigDir | Out-Null

$installed = @()
$seen = @{}
foreach ($acct in $accounts) {
    if ($seen[$acct.Address]) { continue }
    $seen[$acct.Address] = $true
    $hash = Get-Sha256 $acct.Address
    try {
        $rec = Invoke-RestMethod -Uri "$BaseUrl/sig/$hash.json?t=$([DateTime]::UtcNow.Ticks)" -UseBasicParsing -TimeoutSec 20
    } catch {
        $code = $null; try { $code = [int]$_.Exception.Response.StatusCode } catch {}
        if ($code -eq 404) { Log "No pushed signature for $($acct.Address)."; continue }
        Log "Could not reach SignMi for $($acct.Address): $($_.Exception.Message)"; continue
    }
    if (-not $rec.html) { continue }

    # One mailbox -> "DPM Signature"; several -> "DPM Signature (bkx1234)"
    $name = $SignatureName
    if (($accounts | Select-Object -ExpandProperty Address -Unique).Count -gt 1) {
        $local = ($acct.Address.Split('@')[0] -replace '[^\w.-]', '')
        $name = "$SignatureName ($local)"
    }
    $htmFile  = Join-Path $sigDir "$name.htm"
    $verName  = "Version_$hash"
    $lastVer  = (Get-ItemProperty $stateKey -Name $verName -ErrorAction SilentlyContinue).$verName

    if ($Force -or $lastVer -ne $rec.version -or -not (Test-Path $htmFile)) {
        $filesDir = Join-Path $sigDir "$($name)_files"
        New-Item -ItemType Directory -Force -Path $filesDir | Out-Null
        Invoke-WebRequest -Uri "$BaseUrl/assets/logo.png" -OutFile (Join-Path $filesDir 'logo.png') -UseBasicParsing -TimeoutSec 20

        $logoRef = ([uri]::EscapeDataString("$($name)_files")) + '/logo.png'
        $body = ([string]$rec.html).Replace('{{LOGO}}', $logoRef)
        $doc  = "<html><head><meta http-equiv=`"Content-Type`" content=`"text/html; charset=utf-8`"></head><body>$body</body></html>"
        [IO.File]::WriteAllText($htmFile, $doc, (New-Object Text.UTF8Encoding $true))
        [IO.File]::WriteAllText((Join-Path $sigDir "$name.txt"), [string]$rec.text, [Text.Encoding]::Unicode)
        $rtf = Join-Path $sigDir "$name.rtf"
        if (Test-Path $rtf) { Remove-Item $rtf -Force }   # Outlook rebuilds it from the .htm

        Set-ItemProperty -Path $stateKey -Name $verName -Value ([string]$rec.version)
        Log "Installed '$name' for $($acct.Address) (push $($rec.version))."
    }
    $installed += @{ Account = $acct; Name = $name }
}
if (-not $installed) { exit 0 }

# ── 3. Make them the defaults ──────────────────────────────────────────
# Keep classic Outlook using these local signatures instead of cloud ones.
$setup = Join-Path $office 'Outlook\Setup'
New-Item -Path $setup -Force | Out-Null
Set-ItemProperty -Path $setup -Name 'DisableRoamingSignaturesTemporaryToggle' -Value 1 -Type DWord

$profileHit = $false
foreach ($i in $installed) {
    if ($i.Account.Key) {
        $bytes = [Text.Encoding]::Unicode.GetBytes($i.Name + [char]0)
        Set-ItemProperty -Path $i.Account.Key -Name 'New Signature' -Value $bytes -Type Binary
        Set-ItemProperty -Path $i.Account.Key -Name 'Reply-Forward Signature' -Value $bytes -Type Binary
        $profileHit = $true
        Log "Default (new + reply/forward) set to '$($i.Name)' for $($i.Account.Address)."
    }
}
# Outlook profile not built yet (first sign-in): set it for all accounts instead.
if (-not $profileHit -and $installed.Count -eq 1) {
    $ms = Join-Path $office 'Common\MailSettings'
    New-Item -Path $ms -Force | Out-Null
    Set-ItemProperty -Path $ms -Name 'NewSignature' -Value $installed[0].Name
    Set-ItemProperty -Path $ms -Name 'ReplySignature' -Value $installed[0].Name
    Log "No Outlook profile yet - set '$($installed[0].Name)' as the default for all accounts."
}
