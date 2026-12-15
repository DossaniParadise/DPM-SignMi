<#
  Installs the SignMi desktop agent for the signed-in user (no admin needed).
  - Copies SignMi-Agent.ps1 to %LOCALAPPDATA%\SignMi
  - Runs it once now
  - Schedules it at every sign-in and every 2 hours

  Intune: Devices > Scripts and remediations > Platform scripts > Add (Windows 10+)
          Upload this file with SignMi-Agent.ps1 pasted in, or host both and
          let this script download the agent (default below).
          "Run this script using the logged on credentials" = Yes
          "Run script in 64 bit PowerShell Host" = Yes
#>
param(
    [string]$BaseUrl = 'https://dossaniparadise.github.io/DPM-SignMi'
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$dir   = Join-Path $env:LOCALAPPDATA 'SignMi'
$agent = Join-Path $dir 'SignMi-Agent.ps1'
New-Item -ItemType Directory -Force -Path $dir | Out-Null

# Use the agent next to this file if present, otherwise download it from the site.
$local = if ($PSScriptRoot) { Join-Path $PSScriptRoot 'SignMi-Agent.ps1' } else { $null }
if ($local -and (Test-Path $local)) { Copy-Item $local $agent -Force }
else { Invoke-WebRequest -Uri "$($BaseUrl.TrimEnd('/'))/agent/SignMi-Agent.ps1" -OutFile $agent -UseBasicParsing }

$psArgs = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$agent`" -BaseUrl `"$BaseUrl`""
# conhost --headless hides the console window completely on Windows 10 21H2+ / 11
$conhost = Join-Path $env:WINDIR 'System32\conhost.exe'
$build = [Environment]::OSVersion.Version.Build
if ((Test-Path $conhost) -and $build -ge 19044) {
    $action = New-ScheduledTaskAction -Execute $conhost -Argument "--headless powershell.exe $psArgs"
} else {
    $action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $psArgs
}

$user = "$env:USERDOMAIN\$env:USERNAME"
$atLogon = New-ScheduledTaskTrigger -AtLogOn -User $user
$every2h = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(5) -RepetitionInterval (New-TimeSpan -Hours 2)
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 5)
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited

$taskName = "SignMi Signature Agent - $env:USERNAME"
try {
    Register-ScheduledTask -TaskName $taskName -Action $action -Trigger @($atLogon, $every2h) `
        -Settings $settings -Principal $principal -Description 'Keeps your DPM Outlook signature up to date.' -Force | Out-Null
} catch {
    # Some PCs don't let standard users add a sign-in trigger; the 2-hour one still covers it.
    Write-Host "Sign-in trigger not allowed here ($($_.Exception.Message)); scheduling every 2 hours only."
    Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $every2h `
        -Settings $settings -Principal $principal -Description 'Keeps your DPM Outlook signature up to date.' -Force | Out-Null
}

& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $agent -BaseUrl $BaseUrl
Write-Host "SignMi agent installed. Task: $taskName"
