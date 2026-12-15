# SignMi: push signatures to Outlook

Everything here runs on free services: GitHub Pages hosts the page, GitHub Actions does the push, and Microsoft's own Exchange Online PowerShell writes the signature.

```
SignMi page (GitHub Pages)
  │  IT admin picks a person, tweaks fields, clicks "Push to Outlook"
  ▼
GitHub Actions: push-signature.yml          (signs in to Exchange with a certificate)
  ├─► Exchange Online: Set-MailboxMessageConfiguration
  │     → Outlook on the web + new Outlook, default for new + reply/forward
  └─► sig/<hash>.json (published on the site)
        ▼
SignMi agent on each Windows PC (every sign-in + every 2 h)
  → classic Outlook: writes the signature files, sets it as default for new + reply/forward
```

| Where they write email | How it gets the signature |
|---|---|
| Outlook on the web | Pushed directly by the workflow* |
| New Outlook for Windows | Pushed directly by the workflow* |
| Classic Outlook (desktop) | SignMi agent on their PC |
| Outlook on phones and Macs | Not covered. They can still use the Copy button |

\* Only if your tenant has **roaming signatures postponed**. See step 0.

---

## 0. Check this first (2 minutes)

Since 2023, Microsoft stores signatures as "roaming signatures". While those are on, Outlook on the web and new Outlook **ignore** a signature set by IT through PowerShell. There is no Microsoft Graph API for signatures either. Check your tenant:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser   # once
Connect-ExchangeOnline
Get-OrganizationConfig | Format-List PostponeRoamingSignaturesUntilLater
```

- **True**: the direct push works. Carry on.
- **False**: try `Set-OrganizationConfig -PostponeRoamingSignaturesUntilLater $true`. It can take up to a day to take effect. Some admins reported in March 2026 that Microsoft had switched roaming signatures back on and no longer allowed this setting to be changed. If that happens to you, the push still saves the signature in the mailbox and the page tells you it won't show. Classic Outlook (through the agent) and the Copy button keep working.

The workflow checks this setting on every push and reports it, so you'll always know which case you're in.

---

## 1. Add the files to DossaniParadise/DPM-SignMi

The repo is already public and GitHub Pages already serves it at https://dossaniparadise.github.io/DPM-SignMi/, so everything stays where it is. The account and repo names are already filled in.

Upload these into the top level of the repo. Your favicon and manifest files stay as they are.

```
index.html                  (replaces the current one)
.nojekyll
SIGNMI-SETUP.md
.github/workflows/push-signature.yml
scripts/Push-Signature.ps1
assets/logo.png
agent/SignMi-Agent.ps1
agent/Install-SignMiAgent.ps1
sig/.gitkeep
```

GitHub's web uploader can skip folders whose names start with a dot. If `.github/workflows/push-signature.yml` doesn't show up after uploading, use **Add file → Create new file**, type that path as the name, and paste in the contents.

The signatures you push, and the run logs, can be seen by anyone who finds the repo. They contain the same details printed at the bottom of every email, and the FindMi API the page already uses is public too.

## 2. Let GitHub sign in to Exchange (app-only, certificate)

**Make a certificate** on your PC (Windows PowerShell):

```powershell
$cert = New-SelfSignedCertificate -Subject "CN=SignMi GitHub" -CertStoreLocation Cert:\CurrentUser\My `
  -KeyExportPolicy Exportable -KeySpec Signature -KeyLength 2048 -HashAlgorithm SHA256 -NotAfter (Get-Date).AddYears(2)
Export-Certificate -Cert $cert -FilePath .\signmi.cer
$pw = Read-Host -AsSecureString "Choose a PFX password"
Export-PfxCertificate -Cert $cert -FilePath .\signmi.pfx -Password $pw
[Convert]::ToBase64String([IO.File]::ReadAllBytes(".\signmi.pfx")) | Set-Clipboard   # for the secret below
```

**Register the app** in the Entra admin center:

1. **App registrations → New registration**, named `SignMi Exchange push`, single tenant.
2. **Certificates & secrets → Certificates → Upload** `signmi.cer`.
3. **API permissions → Add → APIs my organization uses →** *Office 365 Exchange Online* **→ Application permissions →** `Exchange.ManageAsApp` → **Grant admin consent**.
4. **Roles & admins → Exchange Administrator → Add assignments →** pick `SignMi Exchange push`. (Exchange Recipient Administrator may be enough for least privilege. Test with it first if you prefer.)
5. Copy the **Application (client) ID**.

Then delete `signmi.pfx` and remove the cert from your store once the secret is saved. GitHub keeps the only copy.

## 3. Repo settings (Settings → Secrets and variables → Actions)

| Type | Name | Value |
|---|---|---|
| Secret | `EXO_CERT_PFX_BASE64` | the base64 text you copied |
| Secret | `EXO_CERT_PASSWORD` | the PFX password |
| Variable | `EXO_APP_ID` | Application (client) ID |
| Variable | `EXO_ORGANIZATION` | `yourtenant.onmicrosoft.com` |
| Variable | `ALLOWED_DOMAINS` | `dossaniparadise.com` (comma-separate if more) |

The workflow asks for write access itself so it can publish for the desktop agent. If your GitHub organization blocks that, allow it under **Settings → Actions → General → Workflow permissions**.

## 4. Your admin token (unlocks the push on the page)

GitHub **Settings → Developer settings → Fine-grained tokens → Generate**:
- Repository access: **only** `DossaniParadise/DPM-SignMi`
- Permissions: **Actions: Read and write**, **Contents: Read-only**
- Expiration: up to you (e.g. 90 days)

On the page, click **IT admin** in the footer and paste it. It's stored only in that browser. Employees who use the page without it see exactly what they see today. **Leave IT admin mode** removes the token from the browser.

## 5. Try it on yourself

Pick yourself, change something small, and click **Push to Outlook**. The first run takes about 1–2 minutes (GitHub starts a fresh machine and installs the Exchange module). The page shows what happened for each kind of Outlook and links the run log.

## 6. Classic Outlook: deploy the agent

The agent runs as the user, needs no admin rights, and only changes that user's Outlook:
- finds each mailbox in their Outlook profile,
- downloads that mailbox's pushed signature, if there is one, plus the logo,
- writes `%APPDATA%\Microsoft\Signatures\DPM Signature.htm/.txt`,
- sets it as **New Signature** and **Reply-Forward Signature** for that mailbox,
- sets `DisableRoamingSignaturesTemporaryToggle = 1` so classic Outlook uses it instead of the cloud copy.

**Intune:** Devices → Scripts and remediations → Platform scripts → Add → upload `agent/Install-SignMiAgent.ps1`, set **Run this script using the logged on credentials = Yes** and **64-bit = Yes**, and assign it to your users. It downloads the agent from your site, runs it once, and schedules it at sign-in and every 2 hours.

**No Intune:** run `Install-SignMiAgent.ps1` once per user (or from a GPO logon script).

Users with no pushed signature are left alone. The log is at `%LOCALAPPDATA%\SignMi\agent.log`. If someone's Windows sign-in doesn't match their mailbox (shared store PCs, for example), point the agent at the mailbox:

```powershell
New-Item HKCU:\Software\DPM\SignMi -Force | Out-Null
Set-ItemProperty HKCU:\Software\DPM\SignMi -Name Mailbox -Value "bkparis2390@dossaniparadise.com"
```

Outlook picks up the new files right away. The "default" choice is read when Outlook starts, so a first push may need one Outlook restart.

---

## Notes

- **Store managers share the store mailbox.** Pushing "Sam Lee — General Manager" to `bkparis2390@…` sets it for everyone sending from that mailbox. The page warns when you're about to do this.
- **What's checked on every push:** the address must be in `ALLOWED_DOMAINS` and must exist in Exchange, and the HTML can't contain scripts, frames or event handlers. Only people with write access to the repo (and your token) can start a push.
- **Cost:** public repos get free Actions minutes and free Pages. A private repo still gets 2,000 free minutes a month, which is roughly 1,000+ pushes.
- **Certificate expiry:** the certificate above lasts 2 years. Put a reminder in your calendar to make a new one and update the secret.
