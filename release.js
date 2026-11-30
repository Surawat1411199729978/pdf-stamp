// "ส่งแบบและ BOM ผลิต" — release stamped drawings + BOM to Production / Planning / Purchasing.
// Runs in the signed-in user's name via Microsoft Graph (delegated):
//   upload -> OneDrive/SharePoint folder, invite specific people (no anonymous/org links),
//   Outlook mail (attach if small), Teams 1:1 chat per recipient, JSON + CSV log.
(function () {
  "use strict";
  var $ = function (id) { return document.getElementById(id); };
  var shell = null, rc = null;
  var stamped = [];        // [{name, bytes}] from the stamper's download log
  var seenLog = 0;
  var lastBatch = [];
  var extraPdfs = [], bomFiles = [];
  var busy = false;
  var GRAPH_USERS = "https://graph.microsoft.com/v1.0/users";
  var UPLOAD_SIMPLE_MAX = 4 * 1024 * 1024;
  var CHUNK = 10 * 327680;

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function fmtSize(n) { return n >= 1048576 ? (n / 1048576).toFixed(1) + " MB" : Math.max(1, Math.round(n / 1024)) + " KB"; }
  function placeholderEmail(e) { return !e || /^REPLACE_/i.test(e); }
  function validEmail(e) { return /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(e); }
  function safeName(s) { return String(s).trim().replace(/[\\/:*?"<>|#%]+/g, "_").replace(/\s+/g, " ").slice(0, 120); }
  function encPath(p) { return p.split("/").filter(Boolean).map(encodeURIComponent).join("/"); }
  function guessDocNo(names) {
    for (var i = 0; i < names.length; i++) {
      var m = String(names[i]).match(/([A-Z]{2,6}\d{3,6}-\d{2,5})/i);
      if (m) return m[1].toUpperCase();
    }
    return "";
  }
  function bytesToB64(u8) {
    var s = "", CH = 0x8000;
    for (var i = 0; i < u8.length; i += CH) s += String.fromCharCode.apply(null, u8.subarray(i, i + CH));
    return btoa(s);
  }
  function mimeOf(name) {
    var ext = String(name).split(".").pop().toLowerCase();
    return { pdf: "application/pdf", csv: "text/csv", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xls: "application/vnd.ms-excel" }[ext] || "application/octet-stream";
  }

  // ---------- stamper bridge ----------
  function stamperApi() {
    try { return shell.frame.contentWindow.UBIStampApp || null; } catch (e) { return null; }
  }
  var settleTimer = null;
  function pollDownloads() {
    var api = stamperApi();
    if (!api || typeof api.getDownloadLog !== "function") return;
    var log = api.getDownloadLog();
    if (log.length < seenLog) seenLog = 0; // app reloaded
    if (log.length > seenLog) {
      var fresh = log.slice(seenLog);
      seenLog = log.length;
      fresh.forEach(function (d) {
        stamped = stamped.filter(function (x) { return x.name !== d.filename; });
        stamped.push({ name: d.filename, bytes: d.bytes, checked: false });
        lastBatch.push(d.filename);
      });
      clearTimeout(settleTimer);
      settleTimer = setTimeout(function () {   // confirm downloads arrive 400 ms apart
        var batch = lastBatch; lastBatch = [];
        stamped.forEach(function (x) { x.checked = batch.indexOf(x.name) >= 0; });
        if (!$("releaseBack").classList.contains("show")) openPanel(true);
        else renderFiles();
      }, 1200);
    }
  }

  // ---------- panel ----------
  function allFiles() {
    return stamped.filter(function (f) { return f.checked; }).map(function (f) { return { name: f.name, bytes: f.bytes, kind: "แบบ" }; })
      .concat(extraPdfs.map(function (f) { return { name: f.name, bytes: f.bytes, kind: "แบบ" }; }))
      .concat(bomFiles.map(function (f) { return { name: f.name, bytes: f.bytes, kind: "BOM" }; }));
  }

  function renderFiles() {
    var box = $("relFiles");
    box.innerHTML = "";
    if (!stamped.length && !extraPdfs.length) {
      box.innerHTML = '<p class="rel-hint">ยังไม่มีไฟล์ที่ประทับตรา — ประทับตราแล้วกด "ยืนยัน" ในหน้า Preview ไฟล์จะมาอยู่ที่นี่ หรือเพิ่มไฟล์ PDF เอง</p>';
    }
    stamped.forEach(function (f, i) {
      var row = document.createElement("label");
      row.className = "rel-file";
      row.innerHTML = '<input type="checkbox"' + (f.checked ? " checked" : "") + '> <span class="rel-fname">' + esc(f.name) + '</span> <span class="rel-size">' + fmtSize(f.bytes.length) + "</span>";
      row.querySelector("input").addEventListener("change", function (ev) { stamped[i].checked = ev.target.checked; updateSummary(); });
      box.appendChild(row);
    });
    extraPdfs.forEach(function (f, i) { box.appendChild(fileChip(f, function () { extraPdfs.splice(i, 1); renderFiles(); })); });
    var bb = $("relBomList");
    bb.innerHTML = "";
    bomFiles.forEach(function (f, i) { bb.appendChild(fileChip(f, function () { bomFiles.splice(i, 1); renderFiles(); })); });
    updateSummary();
  }
  function fileChip(f, onRemove) {
    var row = document.createElement("div");
    row.className = "rel-file";
    row.innerHTML = '<span class="rel-fname">' + esc(f.name) + '</span> <span class="rel-size">' + fmtSize(f.bytes.length) + '</span> <button type="button" class="rel-x" title="เอาออก">×</button>';
    row.querySelector("button").addEventListener("click", onRemove);
    return row;
  }

  function renderRecipients() {
    var box = $("relRecipients");
    box.innerHTML = "";
    (rc.departments || []).forEach(function (d, di) {
      var sec = document.createElement("div");
      sec.className = "rel-dept";
      var ready = d.members.filter(function (m) { return !placeholderEmail(m.email); });
      var head = document.createElement("label");
      head.className = "rel-dept-head";
      head.innerHTML = '<input type="checkbox" data-dept="' + di + '"' + (ready.length ? "" : " disabled") + "> " + esc(d.name) +
        ' <span class="rel-count">' + ready.length + " คน</span>";
      sec.appendChild(head);
      d.members.forEach(function (m, mi) {
        var ph = placeholderEmail(m.email);
        var row = document.createElement("label");
        row.className = "rel-member" + (ph ? " ph" : "");
        row.innerHTML = '<input type="checkbox" data-d="' + di + '" data-m="' + mi + '"' + (ph ? " disabled" : "") + "> " +
          esc(m.name || m.email) + ' <span class="rel-mail">' + (ph ? "(ยังไม่ได้ตั้งค่าอีเมล)" : esc(m.email)) + "</span>";
        sec.appendChild(row);
      });
      box.appendChild(sec);
    });
    box.querySelectorAll("input[data-dept]").forEach(function (cb) {
      cb.addEventListener("change", function () {
        box.querySelectorAll('input[data-d="' + cb.dataset.dept + '"]:not([disabled])').forEach(function (x) { x.checked = cb.checked; });
        updateSummary();
      });
    });
    box.querySelectorAll("input[data-m]").forEach(function (cb) { cb.addEventListener("change", updateSummary); });
  }

  function selectedRecipients() {
    var out = [], seen = {};
    function add(email, name, dept) {
      var k = email.toLowerCase();
      if (seen[k]) return;
      seen[k] = 1;
      out.push({ email: email, name: name || email, dept: dept });
    }
    $("relRecipients").querySelectorAll("input[data-m]:checked").forEach(function (cb) {
      var d = rc.departments[+cb.dataset.d], m = d.members[+cb.dataset.m];
      add(m.email, m.name, d.name);
    });
    $("relExtra").value.split(/[,;\s]+/).filter(Boolean).forEach(function (e) { add(e, e, "เพิ่มเติม"); });
    return out;
  }

  function targetLabel() {
    var t = rc.target || {};
    var doc = safeName($("relDocNo").value || "<เลขที่งาน>");
    return (t.type === "drive" ? "คลังเอกสาร SharePoint" : "OneDrive ของคุณ") + " / " + (t.basePath || "UNB-Release") + " / " + doc + " /";
  }

  function updateSummary() {
    var files = allFiles(), rec = selectedRecipients();
    var total = files.reduce(function (s, f) { return s + f.bytes.length; }, 0);
    var attach = total > 0 && total <= (rc.attachLimitBytes || 2900000);
    $("relTarget").textContent = targetLabel();
    $("relSummary").textContent = "ไฟล์ " + files.length + " ไฟล์ (" + fmtSize(total) + ") · ผู้รับ " + rec.length + " คน · " +
      (attach ? "แนบไฟล์ในอีเมลด้วย" : "ส่งเป็นลิงก์ (ไฟล์ใหญ่เกิน " + fmtSize(rc.attachLimitBytes || 2900000) + ")");
    resetConfirm();
  }

  function resetConfirm() {
    $("relSend").dataset.confirm = "";
    $("relSend").textContent = "ส่งแบบ";
  }

  function openPanel(fromStamp) {
    if (!rc) return;
    var names = stamped.filter(function (f) { return f.checked; }).map(function (f) { return f.name; });
    if (!$("relDocNo").value) $("relDocNo").value = guessDocNo(names.length ? names : stamped.map(function (f) { return f.name; }));
    $("relIntro").textContent = fromStamp ? "ประทับตราเสร็จแล้ว — ส่งแบบและ BOM ให้ฝ่ายที่เกี่ยวข้องได้เลย" : "เลือกไฟล์และผู้รับ แล้วกดส่ง";
    $("relResult").innerHTML = "";
    $("relMsg").textContent = "";
    $("relMsg").className = "rel-msg";
    renderFiles();
    $("releaseBack").classList.add("show");
  }
  function closePanel() { if (!busy) $("releaseBack").classList.remove("show"); }

  function setMsg(html, kind) { var el = $("relMsg"); el.innerHTML = html; el.className = "rel-msg" + (kind ? " " + kind : ""); }

  // ---------- Graph ----------
  function Graph(token) {
    var base = shell.config.graphBase;
    async function call(method, path, body, extraHeaders, raw) {
      var h = Object.assign({ Authorization: "Bearer " + token }, extraHeaders || {});
      var init = { method: method, headers: h };
      if (body !== undefined) {
        if (raw) init.body = body;
        else { h["Content-Type"] = "application/json"; init.body = JSON.stringify(body); }
      }
      var res = await fetch(path.indexOf("http") === 0 ? path : base + path, init);
      var text = await res.text();
      var json = null;
      try { json = text ? JSON.parse(text) : null; } catch (e) { json = null; }
      return { ok: res.ok, status: res.status, json: json, text: text };
    }
    return { call: call };
  }
  function graphError(r) {
    var e = r.json && r.json.error;
    return (e && (e.code + ": " + e.message)) || ("HTTP " + r.status);
  }
  function isPermissionError(r) {
    var code = (r.json && r.json.error && r.json.error.code) || "";
    return r.status === 403 && /accessDenied|Authorization_RequestDenied|ErrorAccessDenied|Forbidden|InvalidAuthenticationToken/i.test(code);
  }

  async function uploadFile(g, driveBase, folderPath, f) {
    var itemPath = driveBase + "/root:/" + encPath(folderPath + "/" + f.name) + ":";
    if (f.bytes.length <= UPLOAD_SIMPLE_MAX) {
      var r = await g.call("PUT", itemPath + "/content?@microsoft.graph.conflictBehavior=replace", f.bytes,
        { "Content-Type": "application/octet-stream" }, true);
      if (!r.ok) throw Object.assign(new Error("อัปโหลด " + f.name + " ไม่สำเร็จ (" + graphError(r) + ")"), { graph: r });
      return r.json;
    }
    var s = await g.call("POST", itemPath + "/createUploadSession", { item: { "@microsoft.graph.conflictBehavior": "replace" } });
    if (!s.ok) throw Object.assign(new Error("อัปโหลด " + f.name + " ไม่สำเร็จ (" + graphError(s) + ")"), { graph: s });
    var url = s.json.uploadUrl, total = f.bytes.length, last = null;
    for (var start = 0; start < total; start += CHUNK) {
      var end = Math.min(start + CHUNK, total);
      var res = await fetch(url, { method: "PUT", headers: { "Content-Range": "bytes " + start + "-" + (end - 1) + "/" + total }, body: f.bytes.subarray(start, end) });
      if (!res.ok && res.status !== 202) throw new Error("อัปโหลด " + f.name + " ไม่สำเร็จ (HTTP " + res.status + ")");
      last = res;
    }
    return await last.json();
  }

  function mailHtml(info, files, folderUrl, attach) {
    var rows = [["เลขที่งาน/เอกสาร", info.docNo], ["ลูกค้า", info.customer || "-"], ["Revision", info.revision || "-"],
      ["ผู้ส่ง", info.senderName + " (" + info.senderEmail + ")"], ["วันที่ส่ง", info.sentAtTh]];
    var t = '<table style="border-collapse:collapse;font-family:Tahoma,sans-serif;font-size:14px">' + rows.map(function (r) {
      return '<tr><td style="padding:4px 12px 4px 0;color:#555">' + esc(r[0]) + '</td><td style="padding:4px 0"><b>' + esc(r[1]) + "</b></td></tr>";
    }).join("") + "</table>";
    var list = "<ul>" + files.map(function (f) {
      return "<li>[" + esc(f.kind) + '] <a href="' + esc(f.webUrl) + '">' + esc(f.name) + "</a> (" + fmtSize(f.size) + ")</li>";
    }).join("") + "</ul>";
    return '<div style="font-family:Tahoma,sans-serif;font-size:14px">' +
      "<p>เรียน ทุกท่านที่เกี่ยวข้อง</p><p>ส่งแบบผลิตและ BOM สำหรับงาน <b>" + esc(info.docNo) + "</b> รายละเอียดดังนี้</p>" + t +
      "<p><b>ไฟล์</b>" + (attach ? " (แนบมากับอีเมลนี้ด้วย)" : "") + "</p>" + list +
      '<p>โฟลเดอร์งาน: <a href="' + esc(folderUrl) + '">' + esc(folderUrl) + "</a></p>" +
      (info.note ? "<p><b>หมายเหตุ:</b><br>" + esc(info.note).replace(/\n/g, "<br>") + "</p>" : "") +
      '<p style="color:#777;font-size:12px">ส่งจากระบบ UNB PDF Stamp — ลิงก์เปิดได้เฉพาะผู้รับที่มีชื่อในอีเมลนี้</p></div>';
  }
  function teamsHtml(info, files, folderUrl) {
    return "<p><b>📄 ส่งแบบผลิต " + esc(info.docNo) + "</b>" + (info.customer ? " — " + esc(info.customer) : "") +
      (info.revision ? " (Rev. " + esc(info.revision) + ")" : "") + "</p>" +
      "<p>ไฟล์ " + files.length + " ไฟล์: " + files.map(function (f) { return '<a href="' + esc(f.webUrl) + '">' + esc(f.name) + "</a>"; }).join(", ") + "</p>" +
      '<p>โฟลเดอร์: <a href="' + esc(folderUrl) + '">เปิดโฟลเดอร์งาน</a></p>' +
      (info.note ? "<p>หมายเหตุ: " + esc(info.note) + "</p>" : "") + "<p>(รายละเอียดอยู่ในอีเมล)</p>";
  }
  function csvCell(v) { v = String(v == null ? "" : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }

  async function doRelease() {
    var info = {
      docNo: $("relDocNo").value.trim(), customer: $("relCustomer").value.trim(), revision: $("relRev").value.trim(),
      note: $("relNote").value.trim(), senderName: shell.account.name || shell.account.username, senderEmail: shell.account.username
    };
    var files = allFiles(), rec = selectedRecipients();
    var doMail = $("relMail").checked, doTeams = $("relTeams").checked;
    if (!info.docNo) return setMsg("กรุณากรอกเลขที่งาน/เอกสาร", "err");
    if (!files.length) return setMsg("กรุณาเลือกไฟล์อย่างน้อย 1 ไฟล์", "err");
    if (!rec.length) return setMsg("กรุณาเลือกผู้รับอย่างน้อย 1 คน", "err");
    var bad = rec.filter(function (r) { return !validEmail(r.email); });
    if (bad.length) return setMsg("อีเมลไม่ถูกต้อง: " + esc(bad.map(function (r) { return r.email; }).join(", ")), "err");
    if (!doMail && !doTeams) return setMsg("กรุณาเลือกช่องทางแจ้งอย่างน้อย 1 ช่องทาง (อีเมล / Teams)", "err");

    // two-step confirm
    if ($("relSend").dataset.confirm !== "1") {
      $("relSend").dataset.confirm = "1";
      $("relSend").textContent = "ยืนยันส่ง (" + rec.length + " คน)";
      return setMsg("ตรวจสอบอีกครั้ง: จะอัปโหลด " + files.length + " ไฟล์ไปที่ <b>" + esc(targetLabel()) + "</b> แชร์ให้ผู้รับ " + rec.length +
        " คน และแจ้ง" + [doMail ? "อีเมล" : "", doTeams ? "Teams" : ""].filter(Boolean).join(" + ") + " — กด <b>ยืนยันส่ง</b> เพื่อดำเนินการ", "info");
    }

    var token;
    try {
      token = await shell.getTokenFor(shell.config.releaseScopes, false);
    } catch (e) {
      if (e.consentRequired) return showConsent();
      return setMsg("ขอสิทธิ์ไม่สำเร็จ: " + esc(e.message || e), "err");
    }

    busy = true;
    $("relSend").disabled = true; $("relCancel").disabled = true;
    var g = Graph(token);
    var t = rc.target || {};
    var driveBase = t.type === "drive" ? "/drives/" + encodeURIComponent(t.driveId) : "/me/drive";
    var basePath = t.basePath || "UNB-Release";
    var folderPath = basePath + "/" + safeName(info.docNo);
    var now = new Date();
    info.sentAt = now.toISOString();
    info.sentAtTh = now.toLocaleString("th-TH", { timeZone: "Asia/Bangkok" });
    var results = rec.map(function (r) { return { email: r.email, name: r.name, dept: r.dept, share: "", mail: "", teams: "", error: "" }; });
    var step = function (txt) { setMsg("⏳ " + esc(txt), "info"); };
    var uploaded = [], folder = null;

    try {
      // 1) upload
      for (var i = 0; i < files.length; i++) {
        step("อัปโหลดไฟล์ " + (i + 1) + "/" + files.length + ": " + files[i].name);
        var item = await uploadFile(g, driveBase, folderPath, files[i]);
        uploaded.push({ name: files[i].name, kind: files[i].kind, size: files[i].bytes.length, webUrl: item.webUrl, id: item.id, bytes: files[i].bytes });
      }
      var fr = await g.call("GET", driveBase + "/root:/" + encPath(folderPath));
      if (!fr.ok) throw Object.assign(new Error("หาโฟลเดอร์งานไม่พบ (" + graphError(fr) + ")"), { graph: fr });
      folder = fr.json;
      var itemsBase = t.type === "drive" ? driveBase : (folder.parentReference && folder.parentReference.driveId ? "/drives/" + folder.parentReference.driveId : "/me/drive");

      // 2) share with specific people only (invite; requireSignIn, no anonymous / org links)
      for (var j = 0; j < results.length; j++) {
        step("แชร์โฟลเดอร์ให้ " + results[j].email);
        var inv = await g.call("POST", itemsBase + "/items/" + folder.id + "/invite", {
          recipients: [{ email: results[j].email }], requireSignIn: true, sendInvitation: false, roles: ["read"]
        });
        results[j].share = inv.ok ? "ok" : "fail";
        if (!inv.ok) results[j].error += "แชร์: " + graphError(inv) + " ";
        if (!inv.ok && isPermissionError(inv)) throw Object.assign(new Error("permission"), { graph: inv });
      }

      // 3) one email to all recipients
      if (doMail) {
        step("ส่งอีเมล");
        var total = uploaded.reduce(function (s, f) { return s + f.size; }, 0);
        var attach = total <= (rc.attachLimitBytes || 2900000);
        var msg = {
          subject: (rc.mailSubjectPrefix || "[ส่งแบบผลิต]") + " " + info.docNo + (info.customer ? " – " + info.customer : "") + (info.revision ? " Rev." + info.revision : ""),
          body: { contentType: "HTML", content: mailHtml(info, uploaded, folder.webUrl, attach) },
          toRecipients: results.map(function (r) { return { emailAddress: { address: r.email, name: r.name } }; })
        };
        if (attach) msg.attachments = uploaded.map(function (f) {
          return { "@odata.type": "#microsoft.graph.fileAttachment", name: f.name, contentType: mimeOf(f.name), contentBytes: bytesToB64(f.bytes) };
        });
        var mr = await g.call("POST", "/me/sendMail", { message: msg, saveToSentItems: true });
        results.forEach(function (r) { r.mail = mr.ok ? "ok" : "fail"; if (!mr.ok) r.error += "อีเมล: " + graphError(mr) + " "; });
        info.attached = attach;
      } else results.forEach(function (r) { r.mail = "skip"; });

      // 4) Teams 1:1 chat per recipient
      var me = shell.account.localAccountId || (shell.account.idTokenClaims && shell.account.idTokenClaims.oid);
      for (var k = 0; k < results.length; k++) {
        var r = results[k];
        if (!doTeams) { r.teams = "skip"; continue; }
        if (r.email.toLowerCase() === String(shell.account.username).toLowerCase()) { r.teams = "self"; continue; }
        step("ส่ง Teams ถึง " + r.email);
        var cr = await g.call("POST", "/chats", {
          chatType: "oneOnOne",
          members: [
            { "@odata.type": "#microsoft.graph.aadUserConversationMember", roles: ["owner"], "user@odata.bind": GRAPH_USERS + "('" + me + "')" },
            { "@odata.type": "#microsoft.graph.aadUserConversationMember", roles: ["owner"], "user@odata.bind": GRAPH_USERS + "('" + r.email + "')" }
          ]
        });
        if (!cr.ok) { r.teams = "fail"; r.error += "Teams: " + graphError(cr) + " "; continue; }
        var pm = await g.call("POST", "/chats/" + encodeURIComponent(cr.json.id) + "/messages", { body: { contentType: "html", content: teamsHtml(info, uploaded, folder.webUrl) } });
        r.teams = pm.ok ? "ok" : "fail";
        if (!pm.ok) r.error += "Teams: " + graphError(pm) + " ";
      }

      // 5) logs (per release JSON + running CSV)
      step("บันทึกประวัติการส่ง");
      var logObj = {
        docNo: info.docNo, customer: info.customer, revision: info.revision, note: info.note,
        sender: { name: info.senderName, email: info.senderEmail }, sentAt: info.sentAt, folderUrl: folder.webUrl,
        attachedToMail: !!info.attached, files: uploaded.map(function (f) { return { name: f.name, kind: f.kind, size: f.size, webUrl: f.webUrl }; }),
        recipients: results
      };
      var stamp = info.sentAt.replace(/[:.]/g, "-");
      await g.call("PUT", driveBase + "/root:/" + encPath(folderPath + "/release-log-" + stamp + ".json") + ":/content",
        JSON.stringify(logObj, null, 2), { "Content-Type": "application/json" }, true);
      var csvPath = driveBase + "/root:/" + encPath(basePath + "/release-log.csv") + ":/content";
      var old = await g.call("GET", csvPath);
      var header = "sentAt,docNo,customer,revision,sender,recipient,department,share,mail,teams,files,folderUrl,error\n";
      var csv = old.ok ? old.text.replace(/^\uFEFF/, "") : header;
      if (csv && !/\n$/.test(csv)) csv += "\n";
      results.forEach(function (x) {
        csv += [info.sentAt, info.docNo, info.customer, info.revision, info.senderEmail, x.email, x.dept, x.share, x.mail, x.teams,
          uploaded.map(function (f) { return f.name; }).join(" | "), folder.webUrl, x.error.trim()].map(csvCell).join(",") + "\n";
      });
      await g.call("PUT", csvPath, "\uFEFF" + csv, { "Content-Type": "text/csv" }, true);

      showResults(info, results, folder.webUrl, uploaded);
    } catch (e) {
      console.error(e);
      if (e.graph && isPermissionError(e.graph)) showConsent();
      else setMsg("❌ ส่งไม่สำเร็จ: " + esc(e.message || e) + (uploaded.length ? " (อัปโหลดแล้ว " + uploaded.length + " ไฟล์)" : ""), "err");
      if (results.some(function (r) { return r.share || r.mail || r.teams; })) showResults(info, results, folder && folder.webUrl, uploaded, true);
    } finally {
      busy = false;
      $("relSend").disabled = false; $("relCancel").disabled = false;
      resetConfirm();
    }
  }

  var LABEL = { ok: "✅ สำเร็จ", fail: "❌ ไม่สำเร็จ", skip: "— ไม่ได้เลือก", self: "— ตัวเอง", "": "—" };
  function showResults(info, results, folderUrl, uploaded, partial) {
    var okAll = results.every(function (r) { return r.share === "ok" && r.mail !== "fail" && r.teams !== "fail"; });
    if (!partial) setMsg((okAll ? "✅ ส่งแบบ " : "⚠️ ส่งแบบ ") + esc(info.docNo) + (okAll ? " เรียบร้อย" : " เสร็จ แต่มีบางรายการไม่สำเร็จ (ดูตาราง)") +
      (folderUrl ? ' — <a href="' + esc(folderUrl) + '" target="_blank" rel="noopener">เปิดโฟลเดอร์งาน</a>' : ""), okAll ? "ok" : "warn");
    var html = '<table class="rel-table"><thead><tr><th>ผู้รับ</th><th>ฝ่าย</th><th>สิทธิ์เปิดไฟล์</th><th>อีเมล</th><th>Teams</th></tr></thead><tbody>' +
      results.map(function (r) {
        return "<tr><td>" + esc(r.name) + '<div class="rel-mail">' + esc(r.email) + "</div></td><td>" + esc(r.dept) + "</td><td>" + LABEL[r.share] +
          "</td><td>" + LABEL[r.mail] + "</td><td>" + LABEL[r.teams] + "</td></tr>" +
          (r.error ? '<tr class="rel-err"><td colspan="5">' + esc(r.error) + "</td></tr>" : "");
      }).join("") + "</tbody></table>";
    $("relResult").innerHTML = html;
  }

  function showConsent() {
    setMsg("🔒 ยังไม่ได้รับอนุญาตสิทธิ์สำหรับการส่งแบบ (อัปโหลดไฟล์ OneDrive, ส่งอีเมล, ส่ง Teams) " +
      "— ผู้ดูแลระบบ Microsoft 365 ต้องกดยืนยันสิทธิ์ (admin consent) ให้แอป UNB PDF Stamp ก่อน แล้วลองส่งอีกครั้ง " +
      '<br><button type="button" class="rel-link" id="relConsent">ขอสิทธิ์ตอนนี้ (จะออกจากหน้านี้ ต้องประทับตราใหม่)</button>', "err");
    $("relConsent").addEventListener("click", function () { shell.getTokenFor(shell.config.releaseScopes, true); });
  }

  function init() {
    shell = window.__stampShell;
    rc = shell.releaseConfig;
    if (!rc || !shell.config.releaseScopes) { $("btnRelease").hidden = true; return; }
    $("btnRelease").hidden = false;
    $("relMail").checked = rc.sendMailDefault !== false;
    $("relTeams").checked = rc.sendTeamsDefault !== false;
    renderRecipients();
    setInterval(pollDownloads, 700);
  }

  $("btnRelease").addEventListener("click", function () { openPanel(false); });
  $("relCancel").addEventListener("click", closePanel);
  $("relClose").addEventListener("click", closePanel);
  $("relSend").addEventListener("click", doRelease);
  ["relDocNo", "relExtra"].forEach(function (id) { $(id).addEventListener("input", updateSummary); });
  ["relMail", "relTeams"].forEach(function (id) { $(id).addEventListener("change", resetConfirm); });
  function readFiles(input, into) {
    var arr = Array.prototype.slice.call(input.files || []);
    Promise.all(arr.map(function (f) { return f.arrayBuffer().then(function (b) { return { name: f.name, bytes: new Uint8Array(b) }; }); }))
      .then(function (list) { list.forEach(function (x) { into.push(x); }); input.value = ""; renderFiles(); });
  }
  $("relPdfInput").addEventListener("change", function (ev) { readFiles(ev.target, extraPdfs); });
  $("relBomInput").addEventListener("change", function (ev) { readFiles(ev.target, bomFiles); });
  document.addEventListener("stampshell:ready", init);
  if (window.__stampShell) init();
  window.__release = { openPanel: openPanel, state: function () { return { stamped: stamped.length, bom: bomFiles.length }; } };
})();
