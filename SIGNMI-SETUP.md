# SignMi: how IT-managed signatures work

```
SignMi page (IT admin mode)
  │  pick a person, tweak, click "Push to Outlook" (or "Remove")
  ▼
GitHub Actions: push-signature.yml  →  sig/<hash>.json on this site   (≈1 minute)
  ▼
SignMi Outlook add-in, on every new email / reply / forward
  → if this mailbox has a SignMi signature: puts it in (and skips their own)
  → if not: does nothing, their own Outlook signature is used
```

Works in **new and classic Outlook on Windows, Outlook on the web, and new Outlook for Mac**. Nothing signs in to Exchange, and no tenant or mailbox setting is changed.

## Install the add-in (once)

1. Microsoft 365 admin center → **Settings → Integrated apps → Upload custom apps**.
2. App type: **Office Add-in**. Choose **Provide link to manifest file** and paste
   `https://dossaniparadise.github.io/DPM-SignMi/addin/manifest.xml`
3. **Assign users:** start with a few test people only. Add more later from the same page.
4. Accept the permissions and **Deploy**.

The first time, it can take a few hours (Microsoft says up to 24) to appear in someone's Outlook. After that, signature changes go live in about a minute. Restarting Outlook can make it show up sooner.

## Day to day

- **Change someone's signature:** SignMi page → IT admin → pick them → tweak → **Push to Outlook**. Their next new email, reply or forward uses it.
- **Already have an email open?** In that email: **SignMi → Insert my signature**. (In new Outlook it's under **Apps** in the email's toolbar.)
- **Put someone back on their own signature:** pick them → **Remove**.
- **Shared store mailboxes:** when someone sends *from* the store mailbox, they get the store mailbox's SignMi signature.
- Someone only gets a SignMi signature if (1) the add-in is assigned to them and (2) you've pushed one for their mailbox.

## Settings this relies on

- Repo variable `ALLOWED_DOMAINS` = `dossaniparadise.com`.
- Your fine-grained GitHub token (Actions read & write, Contents read-only, DPM-SignMi only), pasted into IT admin on the page. Expires 3/15/2027 (calendar reminder set).

## No longer used (safe to remove)

The first version pushed signatures through Exchange. It doesn't work while Microsoft's cloud ("roaming") signatures are on, and turning those off hid everyone's own signatures. That approach has been removed. These leftovers aren't used:
- Entra app **SignMi Exchange push** (has the Exchange Administrator role): delete it.
- Repo secrets `EXO_CERT_PFX_BASE64`, `EXO_CERT_PASSWORD` and variables `EXO_APP_ID`, `EXO_ORGANIZATION`.
- The 12/14/2028 "Renew SignMi certificate" calendar reminder.

**Never set `PostponeRoamingSignaturesUntilLater` to True.** It hides every user's own signature in new Outlook and on the web.
