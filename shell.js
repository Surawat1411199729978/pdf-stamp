// Login shell (GitHub Pages): MSAL.js sign-in (company tenant only)
// -> Microsoft Graph reads the key file shared only with named people (OneDrive/SharePoint)
// -> decrypt app.enc (stamp + signature) -> run the stamper in a same-origin iframe.
(function () {
  "use strict";
  var cfg = window.STAMP_GH_CONFIG || {};
  var $ = function (id) { return document.getElementById(id); };
  var msalApp = null, account = null;

  function show(view) {
    ["loadingView", "loginView", "appView"].forEach(function (v) { $(v).hidden = v !== view; });
  }
  function setMsg(text, kind) {
    var el = $("loginMsg");
    el.textContent = text || "";
    el.className = "msg" + (kind ? " " + kind : "");
  }
  function setBusy(b) { $("btnMicrosoft").disabled = b; }
  function placeholder(v) { return !v || String(v).indexOf("REPLACE_") === 0; }

  function redirectUri() {
    if (cfg.redirectUri) return cfg.redirectUri;
    return location.origin + location.pathname.replace(/index\.html$/, "");
  }

  function interactionRequired(e) {
    return e && (e instanceof msal.InteractionRequiredAuthError ||
      /interaction_required|consent_required|login_required/.test(e.errorCode || ""));
  }

  async function getToken() {
    var req = { scopes: cfg.scopes, account: account };
    try {
      return (await msalApp.acquireTokenSilent(req)).accessToken;
    } catch (e) {
      if (interactionRequired(e)) {
        await msalApp.acquireTokenRedirect(req);
        return new Promise(function () {}); // page navigates away
      }
      throw e;
    }
  }

  function b64ToBytes(b64) {
    var s = atob(String(b64).trim().replace(/-/g, "+").replace(/_/g, "/"));
    var out = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) out[i] = s.charCodeAt(i);
    return out;
  }

  function isAppleMobile() {
    var ua = navigator.userAgent || "";
    if (/iPad|iPhone|iPod/.test(ua)) return true;
    if (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1) return true;
    return false;
  }

  // Trigger the stamped-PDF download from the parent page (not the srcdoc
  // iframe). iOS Safari often ignores <a download> inside an iframe and
  // opens a PDF preview / share sheet instead of saving the file.
  // Never uses navigator.share.
  function downloadBytes(bytes, filename) {
    var u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    var isiOS = isAppleMobile();
    var type = isiOS ? "application/octet-stream" : "application/pdf";
    var blob = new Blob([u8], { type: type });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.setAttribute("download", filename || "download.pdf");
    a.rel = "noopener";
    a.style.display = "none";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, isiOS ? 60000 : 15000);
  }
  function shareId(url) {
    var b = btoa(unescape(encodeURIComponent(url))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
    return "u!" + b;
  }

  // Returns the key text, or {denied:true} when Graph says the user has no access to the file.
  async function readKeyItem(itemUrl, token, prefer) {
    var headers = { Authorization: "Bearer " + token };
    if (prefer) headers.Prefer = prefer;
    var res = await fetch(itemUrl + "?select=id,name,@microsoft.graph.downloadUrl", { headers: headers });
    if (res.status === 401 || res.status === 403 || res.status === 404) return { denied: true, status: res.status };
    if (!res.ok) throw new Error("Microsoft Graph ตอบกลับ " + res.status);
    var meta = await res.json();
    var dl = meta["@microsoft.graph.downloadUrl"];
    var keyRes = dl ? await fetch(dl) : await fetch(itemUrl + "/content", { headers: { Authorization: "Bearer " + token } });
    if (!keyRes.ok) throw new Error("อ่านไฟล์กุญแจไม่สำเร็จ (" + keyRes.status + ")");
    return { key: (await keyRes.text()).trim() };
  }

  async function fetchKey(token) {
    var kf = cfg.keyFile || {};
    var hasShare = !!kf.shareUrl;
    var hasIds = !placeholder(kf.driveId) && !placeholder(kf.itemId);
    if (!hasShare && !hasIds && !kf.ownerPath) return { notConfigured: true };
    var r = { denied: true };
    if (hasShare) {
      // "Specific people" sharing link — Graph redeems it for the signed-in user if needed.
      r = await readKeyItem(cfg.graphBase + "/shares/" + shareId(kf.shareUrl) + "/driveItem", token, "redeemSharingLinkIfNecessary");
    } else if (hasIds) {
      r = await readKeyItem(cfg.graphBase + "/drives/" + encodeURIComponent(kf.driveId) + "/items/" + encodeURIComponent(kf.itemId), token);
    }
    if (r.denied && kf.ownerPath) {
      // Fallback for the file owner: the same file in his own OneDrive (others get 404 -> denied).
      var path = String(kf.ownerPath).split("/").map(encodeURIComponent).join("/");
      var o = await readKeyItem(cfg.graphBase + "/me/drive/root:/" + path + ":", token);
      if (!o.denied) { o.viaOwnerPath = true; return o; }
    }
    return r;
  }

  async function loadProtectedApp() {
    var token = await getToken();
    var k = await fetchKey(token);
    if (k.denied || k.notConfigured) return k;
    var both = await Promise.all([fetch("app.enc", { cache: "no-cache" }), fetch("vendor/pdf.worker.min.js")]);
    if (!both[0].ok || !both[1].ok) throw new Error("โหลดไฟล์แอปไม่สำเร็จ");
    var enc = await both[0].json();
    window.__PDFJS_WORKER_SRC = await both[1].text();
    var key = await crypto.subtle.importKey("raw", b64ToBytes(k.key), "AES-GCM", false, ["decrypt"]);
    var plain;
    try {
      plain = await crypto.subtle.decrypt({ name: "AES-GCM", iv: b64ToBytes(enc.iv) }, key, b64ToBytes(enc.ct));
    } catch (e) {
      if (k.viaOwnerPath) return { denied: true }; // a same-named file in someone else's OneDrive
      throw new Error("กุญแจไม่ตรงกับเวอร์ชันของแอป (ผู้ดูแลระบบ)");
    }
    var html = new TextDecoder().decode(plain);
    // Release (ส่งแบบและ BOM ผลิต) settings — recipients list, encrypted with the same key.
    var releaseConfig = null;
    try {
      var rc = await fetch("release-config.enc", { cache: "no-cache" });
      if (rc.ok) {
        var renc = await rc.json();
        var rplain = await crypto.subtle.decrypt({ name: "AES-GCM", iv: b64ToBytes(renc.iv) }, key, b64ToBytes(renc.ct));
        releaseConfig = JSON.parse(new TextDecoder().decode(rplain));
      }
    } catch (e) { console.warn("release config not loaded", e); }
    return { html: html, releaseConfig: releaseConfig };
  }

  // Token for extra Graph scopes (release feature). Never redirects unless interactive === true.
  async function getTokenFor(scopes, interactive) {
    var req = { scopes: scopes, account: account };
    try {
      return (await msalApp.acquireTokenSilent(req)).accessToken;
    } catch (e) {
      if (interactionRequired(e)) {
        if (interactive) { await msalApp.acquireTokenRedirect(req); return new Promise(function () {}); }
        var err = new Error("consent_required");
        err.consentRequired = true;
        throw err;
      }
      throw e;
    }
  }

  function initials(name) {
    var p = String(name || "?").trim().split(/\s+/);
    return ((p[0] || "?")[0] + ((p[1] || "")[0] || "")).toUpperCase();
  }

  async function signOut() {
    $("appFrame").srcdoc = "";
    window.__PDFJS_WORKER_SRC = undefined;
    if (msalApp && account) {
      await msalApp.logoutRedirect({ account: account, postLogoutRedirectUri: redirectUri() });
    } else {
      location.reload();
    }
  }

  async function afterSignIn() {
    show("loadingView");
    $("loadingView").textContent = "กำลังตรวจสอบสิทธิ์และโหลดแอป…";
    try {
      var res = await loadProtectedApp();
      if (res.notConfigured) {
        show("loginView");
        setBusy(true);
        setMsg("เข้าสู่ระบบสำเร็จ (" + account.username + ") แต่ระบบยังไม่ได้ตั้งค่าไฟล์กุญแจของตราและลายเซ็น ผู้ดูแลระบบกำลังตั้งค่า กรุณาลองใหม่ภายหลัง", "info");
        $("btnSwitch").hidden = false;
        return;
      }
      if (res.denied) {
        show("loginView");
        setBusy(false);
        setMsg("บัญชี " + account.username + " ยังไม่ได้รับสิทธิ์ใช้งานระบบนี้ กรุณาติดต่อผู้ดูแลระบบ", "err");
        $("btnSwitch").hidden = false;
        return;
      }
      $("userName").textContent = account.name || account.username;
      $("userEmail").textContent = account.username || "";
      $("userVia").textContent = "Microsoft";
      $("userAvatar").textContent = initials(account.name || account.username);
      $("appFrame").srcdoc = res.html;
      show("appView");
      window.__stampShell = {
        account: account, config: cfg, releaseConfig: res.releaseConfig,
        frame: $("appFrame"), getTokenFor: getTokenFor,
        downloadBytes: downloadBytes
      };
      document.dispatchEvent(new CustomEvent("stampshell:ready"));
    } catch (e) {
      console.error(e);
      show("loginView");
      setBusy(false);
      setMsg("โหลดแอปไม่สำเร็จ: " + (e.message || e), "err");
      $("btnSwitch").hidden = false;
    }
  }

  async function main() {
    if (placeholder(cfg.clientId) || placeholder(cfg.tenantId)) {
      show("loginView");
      setBusy(true);
      setMsg("ยังไม่ได้ตั้งค่า clientId / tenantId ในไฟล์ config.js (ผู้ดูแลระบบ)", "err");
      return;
    }
    msalApp = new msal.PublicClientApplication({
      auth: {
        clientId: cfg.clientId,
        authority: "https://login.microsoftonline.com/" + cfg.tenantId,
        redirectUri: redirectUri(),
        postLogoutRedirectUri: redirectUri(),
        navigateToLoginRequestUrl: false
      },
      cache: { cacheLocation: "sessionStorage" }
    });
    await msalApp.initialize();
    var result = null;
    try {
      result = await msalApp.handleRedirectPromise();
    } catch (e) {
      console.error(e);
      show("loginView");
      setMsg("เข้าสู่ระบบไม่สำเร็จ: " + (e.errorMessage || e.message || e), "err");
      return;
    }
    account = (result && result.account) || msalApp.getAllAccounts()[0] || null;
    if (account) {
      msalApp.setActiveAccount(account);
      return afterSignIn();
    }
    show("loginView");
  }

  $("btnMicrosoft").addEventListener("click", function () {
    setBusy(true);
    setMsg("กำลังไปหน้าเข้าสู่ระบบ Microsoft…", "info");
    msalApp.loginRedirect({ scopes: cfg.scopes, prompt: "select_account" }).catch(function (e) {
      setBusy(false);
      setMsg("เข้าสู่ระบบไม่สำเร็จ: " + (e.errorMessage || e.message || e), "err");
    });
  });
  $("btnSignOut").addEventListener("click", signOut);
  $("btnSwitch").addEventListener("click", signOut);

  main();
})();
