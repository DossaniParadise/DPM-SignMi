/*
  SignMi Outlook add-in.
  Runs when someone starts a new email, reply or forward (and when they change
  the From address). If IT has pushed a SignMi signature for the sending
  mailbox, it puts that signature in. If not, it does nothing, so the
  person's own Outlook signature is left alone.

  Works in new Outlook and classic Outlook on Windows, Outlook on the web,
  and new Outlook for Mac. Written in plain ES5 with no imports, because
  classic Outlook on Windows runs this file in a limited JavaScript engine.
*/
var SIGNMI_BASE = "https://dossaniparadise.github.io/DPM-SignMi";
var SIGNMI_LOGO_NAME = "signmi-logo.png";

/* ── SHA-256 (the signature files are named by a hash of the address) ── */
function signmiSha256(ascii) {
  function rr(v, n) { return (v >>> n) | (v << (32 - n)); }
  var utf8 = unescape(encodeURIComponent(ascii));
  var K = [
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2
  ];
  var H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
  var bytes = [], i, j;
  for (i = 0; i < utf8.length; i++) bytes.push(utf8.charCodeAt(i) & 0xff);
  var bitLen = bytes.length * 8;
  bytes.push(0x80);
  while (bytes.length % 64 !== 56) bytes.push(0);
  for (i = 7; i >= 0; i--) bytes.push(i >= 4 ? 0 : (bitLen >>> (i * 8)) & 0xff);
  var w = new Array(64);
  for (i = 0; i < bytes.length; i += 64) {
    for (j = 0; j < 16; j++) {
      w[j] = (bytes[i + j * 4] << 24) | (bytes[i + j * 4 + 1] << 16) | (bytes[i + j * 4 + 2] << 8) | bytes[i + j * 4 + 3];
    }
    for (j = 16; j < 64; j++) {
      var s0 = rr(w[j - 15], 7) ^ rr(w[j - 15], 18) ^ (w[j - 15] >>> 3);
      var s1 = rr(w[j - 2], 17) ^ rr(w[j - 2], 19) ^ (w[j - 2] >>> 10);
      w[j] = (w[j - 16] + s0 + w[j - 7] + s1) | 0;
    }
    var a = H[0], b = H[1], c = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
    for (j = 0; j < 64; j++) {
      var S1 = rr(e, 6) ^ rr(e, 11) ^ rr(e, 25);
      var ch = (e & f) ^ (~e & g);
      var t1 = (h + S1 + ch + K[j] + w[j]) | 0;
      var S0 = rr(a, 2) ^ rr(a, 13) ^ rr(a, 22);
      var mj = (a & b) ^ (a & c) ^ (b & c);
      var t2 = (S0 + mj) | 0;
      h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
    }
    H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
    H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
  }
  var out = "";
  for (i = 0; i < 8; i++) out += ("00000000" + (H[i] >>> 0).toString(16)).slice(-8);
  return out;
}

/* ── Who is this email being sent from? ─────────────────────────────── */
function signmiSender(cb) {
  var item = Office.context.mailbox.item;
  var fallback = (Office.context.mailbox.userProfile && Office.context.mailbox.userProfile.emailAddress) || "";
  if (item && item.from && item.from.getAsync) {
    item.from.getAsync(function (r) {
      var addr = (r.status === "succeeded" && r.value && r.value.emailAddress) ? r.value.emailAddress : fallback;
      cb(String(addr || "").trim().toLowerCase());
    });
  } else {
    cb(String(fallback).trim().toLowerCase());
  }
}

/* ── Download that mailbox's SignMi signature, if there is one ──────── */
function signmiLookup(addr, cb) {
  if (!addr || addr.indexOf("@") < 1) { cb(null, "no sender address"); return; }
  var url = SIGNMI_BASE + "/sig/" + signmiSha256(addr) + ".json?t=" + new Date().getTime();
  var done = false;
  function finish(rec, why) { if (!done) { done = true; cb(rec, why); } }
  try {
    var x = new XMLHttpRequest();
    x.open("GET", url, true);
    x.timeout = 8000;
    x.onload = function () {
      if (x.status === 200) {
        try { finish(JSON.parse(x.responseText), "ok"); } catch (e) { finish(null, "bad file"); }
      } else {
        finish(null, x.status === 404 ? "none" : "http " + x.status);
      }
    };
    x.onerror = function () { finish(null, "network"); };
    x.ontimeout = function () { finish(null, "timeout"); };
    x.send();
  } catch (e) {
    if (typeof fetch === "function") {
      fetch(url, { cache: "no-store" }).then(function (r) {
        if (r.status === 200) return r.json().then(function (j) { finish(j, "ok"); });
        finish(null, r.status === 404 ? "none" : "http " + r.status);
      }, function () { finish(null, "network"); });
    } else {
      finish(null, "no network api");
    }
  }
}

/* ── Put it in the email ────────────────────────────────────────────── */
function signmiApply(rec, cb) {
  var item = Office.context.mailbox.item;
  var hasLogo = !!rec.logo;
  var html = String(rec.html || "").split("{{LOGO}}").join(hasLogo ? "cid:" + SIGNMI_LOGO_NAME : SIGNMI_BASE + "/assets/logo.png");

  function setSig() {
    var go = function () {
      item.body.setSignatureAsync(html, { coercionType: Office.CoercionType ? Office.CoercionType.Html : "html" }, function (r) {
        cb(r.status === "succeeded", r.error ? r.error.message : "");
      });
    };
    // Stop Outlook adding the person's own signature on top of this one.
    if (item.disableClientSignatureAsync) item.disableClientSignatureAsync(function () { go(); });
    else go();
  }

  if (!hasLogo || !item.addFileAttachmentFromBase64Async) { setSig(); return; }
  var attach = function () {
    item.addFileAttachmentFromBase64Async(rec.logo, SIGNMI_LOGO_NAME, { isInline: true }, function () { setSig(); });
  };
  // Don't add the logo twice (e.g. when the From address changes).
  if (item.getAttachmentsAsync) {
    item.getAttachmentsAsync(function (r) {
      var list = (r && r.value) || [], k;
      for (k = 0; k < list.length; k++) { if (list[k].name === SIGNMI_LOGO_NAME) { setSig(); return; } }
      attach();
    });
  } else {
    attach();
  }
}

/* ── One run: find sender, look up, apply ───────────────────────────── */
function signmiRun(cb) {
  signmiSender(function (addr) {
    signmiLookup(addr, function (rec, why) {
      if (!rec || !rec.html) { cb({ applied: false, address: addr, reason: why }); return; }
      signmiApply(rec, function (ok, err) {
        cb({ applied: ok, address: addr, reason: ok ? "ok" : ("insert failed: " + err), version: rec.version });
      });
    });
  });
}

/* Event handler for OnNewMessageCompose and OnMessageFromChanged */
function signmiOnCompose(event) {
  try {
    signmiRun(function () { event.completed(); });
  } catch (e) {
    event.completed();
  }
}

if (typeof Office !== "undefined" && Office.actions && Office.actions.associate) {
  Office.actions.associate("signmiOnCompose", signmiOnCompose);
}
