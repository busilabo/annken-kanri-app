(function () {
  "use strict";

  var MSAL_CONFIG = {
    auth: {
      clientId: "462922c9-e6eb-4004-9570-63dbceb2b1c5",
      authority: "https://login.microsoftonline.com/d829c7a3-e07a-4b34-954f-d7c3c17aaa62",
      redirectUri: window.location.origin + window.location.pathname
    },
    cache: { cacheLocation: "localStorage" }
  };
  var SCOPES = ["Sites.ReadWrite.All"];
  var SITE_HOST = "busilabo.sharepoint.com";
  var SITE_PATH = "/sites/msteams_f7ddf8";
  var LIST_NAMES = { inquiry: "問い合わせ管理", wontask: "成約管理タスク", ops: "運用状況", task: "タスク", customer: "顧客台帳", skill: "スキル表", contact: "連絡先" };
  var POLL_MS = 5000;
  var QUEUE_DRIVE_ID = "b!wbAWUnf6KkGVCCMpzpid5mjD2eweyyFPkqQ-wGokg-I25eWJtTuGQ7bhpfZRHTvP";
  var QUEUE_FOLDER = "案件管理キュー/queue";
  var QUEUE_PROCESSED_FOLDER = "案件管理キュー/processed";
  var QUEUE_DRAIN_MS = 15000;

  var FIELD_MAP = {
    inquiry: {
      Status: { role: "status", kind: "chip" },
      CustomerId: { role: "customerId", kind: "input" },
      Source: { role: "source", kind: "chip" },
      ReceivedAt: { role: "receivedAt", kind: "date" },
      Company: { role: "company", kind: "input" },
      ContactName: { role: "contactName", kind: "input" },
      ContactEmail: { role: "contact", kind: "input" },
      Owner: { role: "owner", kind: "input" },
      Handover: { role: "handover", kind: "editable" },
      HandoverBy: { role: "handoverBy", kind: "editable" },
      Due: { role: "due", kind: "date" },
      Address: { role: "address", kind: "input" },
      CompanyPhone: { role: "companyPhone", kind: "input" },
      Website: { role: "website", kind: "input" },
      Industry: { role: "industry", kind: "input" },
      CompanyNote: { role: "companyNote", kind: "editable" },
      CompanyResearch: { role: "companyResearch", kind: "editable" },
      Content: { role: "content", kind: "editable" },
      MeetingAt: { role: "meetingAt", kind: "datetime" },
      Plan: { role: "plan", kind: "checkboxGroup" },
      // 成長の画面の「やったこと→成果の流れ」用（2026-11-17 データベースの見直し 第1段）
      Origin: { role: "origin", kind: "input" },
      SourcePost: { role: "sourcePost", kind: "input" },
      ExpectedAmount: { role: "expectedAmount", kind: "number" },
      LostReason: { role: "lostReason", kind: "input" },
      LostNote: { role: "lostNote", kind: "editable" },
      Memo: { role: "memo", kind: "editable" }
    },
    wontask: {
      Status: { role: "status", kind: "chip" },
      CustomerId: { role: "customerId", kind: "input" },
      Company: { role: "company", kind: "input" },
      Owner: { role: "owner", kind: "input" },
      ContractDate: { role: "contractDate", kind: "date" },
      // 入れると「売上」の表に1行できる（syncSale。2026-11-17 第2段）
      ContractAmount: { role: "contractAmount", kind: "number" },
      Plan: { role: "plan", kind: "input" },
      SetupSteps: { role: "setupSteps", kind: "checkboxGroup" },
      ProductionSteps: { role: "productionSteps", kind: "checkboxGroup" },
      HearingAt: { role: "hearingAt", kind: "date" },
      CustomInstructionTeams: { role: "customInstructionTeams", kind: "checkboxGroup" },
      ProjectSetupTeams: { role: "projectSetupTeams", kind: "checkboxGroup" },
      Day0At: { role: "day0At", kind: "date" },
      Day15At: { role: "day15At", kind: "date" },
      Day30At: { role: "day30At", kind: "date" },
      CustomerFolder: { role: "customerFolder", kind: "input" },
      VerifyRequestedAt: { role: "verifyRequestedAt", kind: "datetime" },
      VerifyResult: { role: "verifyResult", kind: "editable" },
      VerifyResultAt: { role: "verifyResultAt", kind: "datetime" },
      Handover: { role: "handover", kind: "editable" },
      HandoverBy: { role: "handoverBy", kind: "editable" },
      Memo: { role: "memo", kind: "editable" }
    },
    ops: {
      Status: { role: "status", kind: "chip" },
      CustomerId: { role: "customerId", kind: "input" },
      // 顧客名は以前 Title にしか保存しておらず、読み戻す処理がなかったため再読込で消えていた
      Customer: { role: "customer", kind: "input" },
      Plan: { role: "plan", kind: "input" },
      StartAt: { role: "startAt", kind: "date" },
      NextTouch: { role: "nextTouch", kind: "date" },
      Owner: { role: "owner", kind: "input" },
      Handover: { role: "handover", kind: "editable" },
      HandoverBy: { role: "handoverBy", kind: "editable" },
      Memo: { role: "memo", kind: "editable" }
    },
    task: {
      Status: { role: "status", kind: "chip" },
      CustomerId: { role: "customerId", kind: "input" },
      Priority: { role: "priority", kind: "chip" },
      Owner: { role: "owner", kind: "input" },
      Due: { role: "due", kind: "date" },
      Related: { role: "related", kind: "input" },
      Business: { role: "business", kind: "input" },
      Category: { role: "category", kind: "input" },
      RequiredSkill: { role: "skill", kind: "input" },
      // Teams から来た仕事の出どころ（依頼した人・元の投稿）。進み具合を元の投稿のスレッドへ返すのに使う
      Requester: { role: "requester", kind: "input" },
      TeamsMessageId: { role: "teamsMessageId", kind: "input" },
      DealId: { role: "dealId", kind: "input" },
      PartnerId: { role: "partnerId", kind: "input" },
      TeamsLink: { role: "teamsLink", kind: "input" },
      Handover: { role: "handover", kind: "editable" },
      HandoverBy: { role: "handoverBy", kind: "editable" },
      Content: { role: "content", kind: "editable" }
    },
    contact: {
      Business: { role: "business", kind: "input" },
      Side: { role: "side", kind: "input" },
      Company: { role: "company", kind: "input" },
      Name: { role: "name", kind: "input" },
      Role: { role: "role", kind: "input" },
      Email: { role: "email", kind: "input" },
      Phone: { role: "phone", kind: "input" },
      Teams: { role: "teams", kind: "input" },
      HowTo: { role: "howto", kind: "editable" }
    },
    skill: {
      Staff: { role: "staff", kind: "input" },
      // 各スキルの段階を {"スキル名": 段階} の JSON 1列にまとめる（項目を増やしても列を足さずに済むように）
      Levels: { role: "levels", kind: "skillLevels" },
      Want: { role: "want", kind: "editable" }
    },
    customer: {
      Name: { role: "name", kind: "input" },
      Business: { role: "business", kind: "input" },
      Stage: { role: "stage", kind: "input" },
      Owner: { role: "owner", kind: "input" },
      ContactName: { role: "contactName", kind: "input" },
      Email: { role: "email", kind: "input" },
      Phone: { role: "phone", kind: "input" },
      Folder: { role: "folder", kind: "input" },
      Origin: { role: "origin", kind: "input" },
      HearingAt: { role: "hearingAt", kind: "date" },
      ContractAt: { role: "contractAt", kind: "date" },
      Day30At: { role: "day30At", kind: "date" },
      ReferralAt: { role: "referralAt", kind: "date" },
      ReferredBy: { role: "referredBy", kind: "input" },
      Recorder: { role: "recorder", kind: "input" },
      Memo: { role: "memo", kind: "editable" }
    }
  };

  var TONE = {
    inquiry: {
      status: { "未対応": "neutral", "対応中": "warn", "商談中": "accent", "成約": "ok", "失注": "crit" },
      source: { "問い合わせ": "neutral", "資料DL": "accent" }
    },
    wontask: { status: { "進行中": "warn", "完了": "ok" } },
    ops: { status: { "順調": "ok", "要フォロー": "warn", "停滞": "crit" } },
    task: {
      status: { "未着手": "neutral", "進行中": "warn", "完了": "ok" },
      priority: { "低": "neutral", "中": "warn", "高": "crit" }
    }
  };
  function toneFor(kind, role, label) {
    return (TONE[kind] && TONE[kind][role] && TONE[kind][role][label]) || "neutral";
  }

  var msalApp = new msal.PublicClientApplication(MSAL_CONFIG);
  var account = null;
  var siteId = null;
  var listIds = {};
  var listColumns = {};
  var applying = false;
  var saveTimers = {};

  function log(msg) { console.log("[sync] " + msg); }

  // 文字を読む。仕事のカードは細かい項目を「詳しい項目」にしまっていて、閉じているあいだは innerText が空になる。
  // そのまま保存すると中身・申し送り・履歴のメモが消えるので、見えていないときは改行を残して textContent から読む
  function textOf(el) {
    if (!el) return "";
    // 閉じた <details> の中は、画面上の枠はあっても innerText が空になる（Chrome）。開いていて見えているときだけ innerText を使う
    if (!(el.closest && el.closest("details:not([open])")) && el.getClientRects().length) return el.innerText;
    var c = el.cloneNode(true);
    c.querySelectorAll("br").forEach(function (b) { b.replaceWith("\n"); });
    c.querySelectorAll("div, p").forEach(function (d) { d.before("\n"); });
    return c.textContent.replace(/^\n+/, "");
  }

  function getRoleEl(card, role) { return card.querySelector('[data-role="' + role + '"]'); }

  function readField(card, spec) {
    if (spec.kind === "chip") { var el = getRoleEl(card, spec.role); return el ? el.textContent.trim() : ""; }
    if (spec.kind === "input") { var el2 = getRoleEl(card, spec.role); return el2 ? el2.value : ""; }
    if (spec.kind === "number") {
      var elN = getRoleEl(card, spec.role);
      if (!elN) return undefined;
      var nv = String(elN.value || "").replace(/[,，円¥\s]/g, "");
      return nv === "" || isNaN(Number(nv)) ? null : Number(nv);
    }
    if (spec.kind === "date") {
      var elD = getRoleEl(card, spec.role);
      if (!elD) return undefined;
      if (!elD.value) return null;
      return elD.value + "T00:00:00.000Z";
    }
    if (spec.kind === "editable") { var el3 = getRoleEl(card, spec.role); return el3 ? textOf(el3).trim() : ""; }
    if (spec.kind === "datetime") {
      var el4 = getRoleEl(card, spec.role);
      if (!el4) return undefined;
      if (!el4.value) return null;
      var d = new Date(el4.value);
      return isNaN(d.getTime()) ? null : d.toISOString();
    }
    if (spec.kind === "skillLevels") {
      var levels = {};
      card.querySelectorAll("[data-skill-level]").forEach(function (sel) { if (sel.value && sel.value !== "0") levels[sel.getAttribute("data-skill-level")] = parseInt(sel.value, 10); });
      return JSON.stringify(levels);
    }
    if (spec.kind === "checkboxGroup") {
      var vals = [];
      card.querySelectorAll('[data-role="' + spec.role + '"]:checked').forEach(function (cb) { vals.push(cb.value); });
      return vals.join(", ");
    }
    return "";
  }

  function writeField(card, kind, spec, value) {
    if (spec.kind === "chip") {
      if (!value) return;
      var el = getRoleEl(card, spec.role);
      if (el) { el.textContent = value; el.setAttribute("data-tone", toneFor(kind, spec.role, value)); }
      return;
    }
    if (spec.kind === "input") {
      var el2 = getRoleEl(card, spec.role);
      if (!el2) return;
      if (el2.tagName === "SELECT") {
        // 担当は select。選択肢にない名前（過去データ・担当を外れた人）は足してから入れる。
        // そうしないと value が一致せず、担当が黙って空になる。
        var sv = value || "";
        if (sv && window.__app && window.__app.ensureStaffOption) window.__app.ensureStaffOption(el2, sv);
        el2.value = sv;
        if (el2.selectedIndex < 0) el2.selectedIndex = 0;   // 未設定は先頭（未定）に戻す
        return;
      }
      el2.value = value || "";
      return;
    }
    if (spec.kind === "number") {
      var elN = getRoleEl(card, spec.role);
      if (elN) elN.value = value === null || value === undefined || value === "" ? "" : String(value);
      return;
    }
    if (spec.kind === "date") {
      var elD = getRoleEl(card, spec.role);
      if (!elD) return;
      if (!value) { elD.value = ""; return; }
      elD.value = String(value).slice(0, 10);
      return;
    }
    if (spec.kind === "editable") {
      var el3 = getRoleEl(card, spec.role);
      if (el3) el3.textContent = value || "";
      return;
    }
    if (spec.kind === "datetime") {
      var el4 = getRoleEl(card, spec.role);
      if (!el4) return;
      if (!value) { el4.value = ""; return; }
      var d = new Date(value);
      if (isNaN(d.getTime())) return;
      var pad = function (n) { return (n < 10 ? "0" : "") + n; };
      el4.value = d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()) + "T" + pad(d.getHours()) + ":" + pad(d.getMinutes());
      var meetingPanel = card.querySelector('[data-meeting-panel]');
      if (meetingPanel) meetingPanel.hidden = false;
      var toggleMeetingBtn = card.querySelector('[data-role="toggleMeeting"]');
      if (toggleMeetingBtn) toggleMeetingBtn.textContent = '商談日時を閉じる';
      return;
    }
    if (spec.kind === "skillLevels") {
      var parsed = {};
      try { parsed = JSON.parse(value || "{}") || {}; } catch (e) { parsed = {}; }
      card.querySelectorAll("[data-skill-level]").forEach(function (sel) { sel.value = String(parsed[sel.getAttribute("data-skill-level")] || 0); });
      return;
    }
    if (spec.kind === "checkboxGroup") {
      var set = {};
      (value || "").split(",").map(function (s) { return s.trim(); }).filter(Boolean).forEach(function (v) { set[v] = true; });
      var anyChecked = false;
      card.querySelectorAll('[data-role="' + spec.role + '"]').forEach(function (cb) { cb.checked = !!set[cb.value]; if (cb.checked) anyChecked = true; });
      if (anyChecked) {
        var planPanel = card.querySelector('[data-plan-panel]');
        if (planPanel) planPanel.hidden = false;
        var togglePlanBtn = card.querySelector('[data-role="togglePlan"]');
        if (togglePlanBtn) togglePlanBtn.textContent = '契約プランを閉じる';
      }
      return;
    }
  }

  function serializeHistory(card) {
    var entries = [];
    card.querySelectorAll('[data-history] .history-entry').forEach(function (entry) {
      var statusEl = entry.querySelector(".history-status");
      entries.push({
        time: (entry.querySelector(".history-time") || {}).textContent || "",
        action: (entry.querySelector(".history-action") || {}).textContent || "",
        status: statusEl ? statusEl.textContent : "",
        tone: statusEl ? statusEl.getAttribute("data-tone") : "",
        due: (entry.querySelector(".history-due") || {}).textContent || "",
        memo: textOf(entry.querySelector(".history-memo")),
        // だれが変えたか（2026-11-24 見直し案の1段）。読んだときの by を落とさずに書き戻す
        by: entry.getAttribute("data-by") || ""
      });
    });
    return JSON.stringify(entries);
  }

  function renderHistory(card, json) {
    var list = card.querySelector("[data-history]");
    if (!list) return;
    list.innerHTML = "";
    var entries = [];
    try { entries = JSON.parse(json || "[]"); } catch (e) { entries = []; }
    entries.forEach(function (item) {
      var entry = document.createElement("div");
      entry.className = "history-entry";
      if (item.by) entry.setAttribute("data-by", item.by);
      entry.innerHTML =
        '<div class="history-meta">' +
        '<span class="history-time tabular"></span>' +
        '<span class="history-action"></span>' +
        '<span class="history-arrow">→</span>' +
        '<span class="history-status chip"></span>' +
        (item.due ? '<span class="history-due tabular"></span>' : "") +
        '<button type="button" class="icon-btn history-delete" data-role="deleteHistory" aria-label="この履歴を削除">×</button>' +
        "</div>" +
        '<div class="history-memo editable" contenteditable="true" data-placeholder="メモを追加"></div>';
      entry.querySelector(".history-time").textContent = item.time || "";
      entry.querySelector(".history-action").textContent = item.action || "";
      entry.querySelector(".history-status").textContent = item.status || "";
      entry.querySelector(".history-status").setAttribute("data-tone", item.tone || "neutral");
      if (item.due) entry.querySelector(".history-due").textContent = item.due;
      entry.querySelector(".history-memo").textContent = item.memo || "";
      list.appendChild(entry);
    });
  }

  function collectFields(card, kind) {
    var map = FIELD_MAP[kind];
    var fields = {};
    for (var col in map) {
      var v = readField(card, map[col]);
      if (v === undefined) continue;
      fields[col] = v;
    }
    fields.History = serializeHistory(card);
    // 4タブとも「削除済み」へ移すだけの運用にしたので、削除フラグは全種類で保存する
    fields.Deleted = card.hasAttribute("data-deleted");
    if (kind === "inquiry") {
      var companyEl = getRoleEl(card, "company");
      fields.Title = (companyEl && companyEl.value) || "無題";
      fields.SrcId = card.getAttribute("data-src-id") || "";
    } else if (kind === "wontask") {
      var wonCompanyEl = getRoleEl(card, "company");
      fields.Title = (wonCompanyEl && wonCompanyEl.value) || "無題";
    } else if (kind === "ops") {
      var customerEl = getRoleEl(card, "customer");
      fields.Title = (customerEl && customerEl.value) || "無題";
    } else if (kind === "task") {
      var contentEl = getRoleEl(card, "content");
      var text = contentEl ? textOf(contentEl).trim() : "";
      fields.Title = text.slice(0, 60) || "タスク";
    } else if (kind === "customer") {
      fields.Title = fields.Name || "無題";
    } else if (kind === "skill") {
      fields.Title = fields.Staff || "スキル表";
    } else if (kind === "contact") {
      fields.Title = ((fields.Company || "") + " " + (fields.Name || "")).trim() || "連絡先";
    }
    // SharePoint に列がまだ無い項目を送ると Graph が 400 を返し、そのカードの保存がまるごと失敗する。
    // 画面だけ先に新しくなっても既存の項目は保存できるように、リストに実在する列だけを送る。
    var cols = listColumns[kind];
    if (cols) {
      for (var name in fields) {
        if (!cols[name]) { delete fields[name]; warnMissingColumn(kind, name); }
      }
    }
    return fields;
  }

  var warnedColumns = {};
  function warnMissingColumn(kind, name) {
    var key = kind + "." + name;
    if (warnedColumns[key]) return;
    warnedColumns[key] = true;
    log("column missing, not saved: " + LIST_NAMES[kind] + " / " + name + "（scripts/setup-lists.ps1 を実行してください）");
  }

  async function graph(path, opts) {
    opts = opts || {};
    var token = await getToken();
    var res = await fetch("https://graph.microsoft.com/v1.0" + path, {
      method: opts.method || "GET",
      headers: Object.assign({ "Authorization": "Bearer " + token, "Content-Type": "application/json" }, opts.headers || {}),
      body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined
    });
    if (!res.ok) {
      var text = "";
      try { text = await res.text(); } catch (e) { /* ignore */ }
      console.error("[sync] request body was:", opts.body);
      throw new Error((opts.method || "GET") + " " + path + " -> " + res.status + " " + text);
    }
    if (res.status === 204) return null;
    return res.json();
  }

  // ブラウザだけで動くアプリのサインインは約24時間で切れる。裏で更新できないときに確認の窓を自動で開くと
  // ブラウザに止められる（user_cancelled）ので、サインイン画面を出して、ボタンで開き直してもらう
  var signInShown = false;
  function showSignInAgain() {
    if (signInShown) return;
    signInShown = true;
    document.getElementById("authGate").hidden = false;
    document.getElementById("authStatus").textContent = "サインインの有効期限が切れました。「サインイン」を押して、もう一度サインインしてください。";
  }

  async function getToken() {
    try {
      var result = await msalApp.acquireTokenSilent({ scopes: SCOPES, account: account });
      return result.accessToken;
    } catch (e) {
      showSignInAgain();
      throw e;
    }
  }

  async function resolveSiteAndLists() {
    var site = await graph("/sites/" + SITE_HOST + ":" + SITE_PATH);
    siteId = site.id;
    for (var kind in LIST_NAMES) {
      var res = await graph("/sites/" + siteId + "/lists?$filter=" + encodeURIComponent("displayName eq '" + LIST_NAMES[kind] + "'"));
      if (res.value && res.value[0]) {
        listIds[kind] = res.value[0].id;
        try {
          var colRes = await graph("/sites/" + siteId + "/lists/" + listIds[kind] + "/columns?$select=name");
          var set = {};
          (colRes.value || []).forEach(function (c) { set[c.name] = true; });
          listColumns[kind] = set;
        } catch (e) { log("columns lookup failed (" + LIST_NAMES[kind] + "): " + e.message); }
      } else {
        log("list not found, skipping: " + LIST_NAMES[kind]);
        if (window.__app && window.__app.markListMissing) window.__app.markListMissing(kind);
      }
    }
    await resolveActivityList();
  }

  async function saveCard(card) {
    // 読み直しの最中なら、終わるのを待ってから保存する（2026-10-19：以前はここで黙って捨てていたため、
    // 「終わった」などを押しても保存されず、次の読み直しで元に戻ることがあった）
    for (var wait = 0; applying && wait < 60; wait++) await new Promise(function (r) { setTimeout(r, 250); });
    var kind = card.getAttribute("data-kind");
    var itemId = card.getAttribute("data-item-id");
    if (!itemId) return;
    var fields = collectFields(card, kind);
    // 前にこの画面で保存した中身から何も変わっていなければ保存しない。何も変わらない保存が続き、
    // データベースAI社員が「上書きが続いている」と知らせていた（2026-11-06：タスク 69 が1時間で200回）
    var snap = JSON.stringify(fields);
    if (card._savedSnap === snap) return;
    var notice = kind === "task" ? teamsNotice(card, fields) : null;
    try {
      await graph("/sites/" + siteId + "/lists/" + listIds[kind] + "/items/" + itemId + "/fields", { method: "PATCH", body: fields });
      card._savedSnap = snap;
      savedAt[kind + ":" + itemId] = Date.now();
      if (notice) postTeamsReply(card, notice);
      logActivity(card, kind, fields);
      if (kind === "wontask") syncSale(card, itemId, fields).catch(function (e) { log("sale sync failed: " + e.message); });
    } catch (e) { log("save failed: " + e.message); }
  }

  // ---- 売上（2026-11-17 データベースの見直し 第2段）----
  // 成約管理タスクで契約金額を入れると、「売上」の表に1行つくる（あれば直す）。売上の日は契約日（代表の決定）。
  // 元の問い合わせ（同じ顧客ID で「成約」の問い合わせ）が分かれば InquiryId に入れ、「どこから来たお客様の売上か」を出せるようにする
  var SALE_LIST = "売上";
  var saleListId = null;
  async function findListId(name) {
    var res = await graph("/sites/" + siteId + "/lists?$filter=" + encodeURIComponent("displayName eq '" + name + "'"));
    return res.value && res.value[0] ? res.value[0].id : null;
  }
  async function syncSale(card, itemId, f) {
    if (!("ContractAmount" in f)) return;   // 列がまだない
    if (!saleListId) { saleListId = await findListId(SALE_LIST); if (!saleListId) return; }
    var found = await graph("/sites/" + siteId + "/lists/" + saleListId + "/items?$expand=fields($select=WonTaskId,Amount,SaleStatus)&$filter=" + encodeURIComponent("fields/WonTaskId eq '" + itemId + "'"));
    var row = found.value && found.value[0];
    var amount = typeof f.ContractAmount === "number" ? f.ContractAmount : null;
    if (amount === null && !row) return;
    var cid = f.CustomerId || "", inq = "";
    if (cid) document.querySelectorAll('.card[data-kind="inquiry"]').forEach(function (c) {
      var el = c.querySelector('[data-role="customerId"]'), st = c.querySelector('[data-role="status"]');
      if (!inq && el && el.value === cid && st && st.textContent.trim() === "成約") inq = c.getAttribute("data-item-id") || "";
    });
    var fields = {
      Title: ((f.Company || "") + " " + (f.Plan || "")).trim() || "契約",
      CustomerId: cid, InquiryId: inq, WonTaskId: String(itemId), Business: "業務改善・DX支援", Product: f.Plan || "",
      Amount: amount, ContractDate: f.ContractDate || null,
      SaleStatus: amount === null ? "見込み" : (f.ContractDate ? "確定" : "見込み")
    };
    if (row) await graph("/sites/" + siteId + "/lists/" + saleListId + "/items/" + row.id + "/fields", { method: "PATCH", body: fields });
    else await graph("/sites/" + siteId + "/lists/" + saleListId + "/items", { method: "POST", body: { fields: fields } });
  }

  // 保存待ちのカード。保存が終わるまでは、5秒ごとの読み直しで SharePoint の古い値に戻さない
  var pendingSave = {};
  // 保存が終わった時刻。保存より前に読み始めた読み直しの古い値で、保存した中身を上書きしないために使う（2026-10-22）
  var savedAt = {};
  function scheduleSave(card) {
    if (!card.getAttribute("data-item-id")) return;
    var key = card.getAttribute("data-kind") + ":" + card.getAttribute("data-item-id");
    pendingSave[key] = true;
    clearTimeout(saveTimers[key]);
    saveTimers[key] = setTimeout(function () {
      saveCard(card).then(function () { delete pendingSave[key]; }, function () { delete pendingSave[key]; });
    }, 700);
  }

  async function createCard(card) {
    var kind = card.getAttribute("data-kind");
    var fields = collectFields(card, kind);
    try {
      var res = await graph("/sites/" + siteId + "/lists/" + listIds[kind] + "/items", { method: "POST", body: { fields: fields } });
      card.setAttribute("data-item-id", res.id);
    } catch (e) { log("create failed: " + e.message); }
  }

  async function deleteCardRemote(itemId, kind) {
    try {
      await graph("/sites/" + siteId + "/lists/" + listIds[kind] + "/items/" + itemId, { method: "DELETE" });
    } catch (e) { log("delete failed: " + e.message); }
  }

  // 自動反映ルーティンはSharePointリストへの書き込み権限を持たないため、代わりに
  // 「案件管理キュー/queue」フォルダにJSONファイルを置くだけにしている。
  // このアプリを開いた人がここでキューを取り込み、正式にリストへ登録する。
  async function drainQueue() {
    var listing;
    try {
      listing = await graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + encodeURIComponent(QUEUE_FOLDER) + ":/children");
    } catch (e) { log("queue listing failed: " + e.message); return; }
    var files = (listing.value || []).filter(function (f) { return f.name && f.name.indexOf(".json") !== -1; });
    for (var i = 0; i < files.length; i++) {
      await drainOne(files[i]);
    }
    try { await ensureDailyTasks(); } catch (e) { log("daily task failed: " + e.message); }
    try { if (window.__manuals) await migrateManualReviews(); } catch (e) { log("manual review merge failed: " + e.message); }
    try { await restoreDroppedInquiries(); } catch (e) { log("restore dropped inquiries failed: " + e.message); }
    // 毎週・毎月の仕事は台帳係（Azure ledger.js ensureRecurring）が15分ごとに作る（2026-11-19 アプリから移した）
    // Instagram・Facebook・LINE のメッセージは、Azure の台帳係（ledger.js）が5分ごとに仕事にする（2026-11-18）。アプリは受け取らない
  }

  // 成約管理タスクの「確認する」ボタン。ルーティンはSharePointリストを読めないため、
  // 確認したい内容（チェック済み項目）をキューフォルダへJSONで置く。結果はdrainVerifyResultが拾う。
  async function requestVerify(card) {
    var itemId = card.getAttribute("data-item-id");
    if (!itemId) { log("verify request: card has no item id yet (unsaved card)"); return; }
    var company = (getRoleEl(card, "company") || {}).value || "";
    var customerFolder = (getRoleEl(card, "customerFolder") || {}).value || "";
    var checkedProductionSteps = [];
    card.querySelectorAll('[data-role="productionSteps"]:checked').forEach(function (cb) { checkedProductionSteps.push(cb.value); });
    var checkedTeams = [];
    card.querySelectorAll('[data-role="customInstructionTeams"]:checked').forEach(function (cb) { checkedTeams.push(cb.value); });
    var payload = {
      type: "verifyRequest",
      itemId: itemId,
      company: company,
      customerFolder: customerFolder,
      checkedProductionSteps: checkedProductionSteps,
      checkedTeams: checkedTeams
    };
    var filename = "verify-request-" + itemId + "-" + Date.now() + ".json";
    try {
      await graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + encodeURIComponent(QUEUE_FOLDER) + "/" + encodeURIComponent(filename) + ":/content", {
        method: "PUT",
        body: payload
      });
    } catch (e) { log("verify request upload failed: " + e.message); }
  }

  // 成約管理タスクの「確認する」ボタンの結果。ルーティンはSharePointリストに書けないため、
  // ここ（ブラウザ）でitemIdから該当カードを探し、リストへ反映する。
  async function drainVerifyResult(file, data) {
    var itemId = data.itemId || "";
    var card = itemId && document.querySelector('.card[data-kind="wontask"][data-item-id="' + itemId + '"]');
    if (card && itemId) {
      var resultAtIso = new Date().toISOString();
      var fields = { VerifyResult: data.result || "", VerifyResultAt: resultAtIso };
      try {
        await graph("/sites/" + siteId + "/lists/" + listIds.wontask + "/items/" + itemId + "/fields", { method: "PATCH", body: fields });
        applying = true;
        writeField(card, "wontask", FIELD_MAP.wontask.VerifyResult, data.result || "");
        writeField(card, "wontask", FIELD_MAP.wontask.VerifyResultAt, resultAtIso);
        applying = false;
        window.__app.applyAll();
      } catch (e) { log("verify result write failed (" + file.name + "): " + e.message); }
    } else {
      log("verify result: card not found for itemId " + itemId);
    }
    await moveToProcessed(file, "verify result");
  }

  async function drainOne(file) {
    // メール（mail-）と送った返信（sent-）は、Azure の台帳係（ledger.js）が5分ごとに仕事にする（2026-11-18）。アプリは読まない
    if (/^(mail-|sent-)/.test(file.name || "")) return;
    var data;
    try {
      data = await graph("/drives/" + QUEUE_DRIVE_ID + "/items/" + file.id + "/content");
    } catch (e) { log("queue read failed (" + file.name + "): " + e.message); return; }
    if (data.type === "verifyResult") { await drainVerifyResult(file, data); return; }
    // verifyRequestはルーティン向けの依頼ファイル。ブラウザ側では何もせず無視する
    // （ルーティンが処理後にprocessedへ移動するまで、ここで新規問い合わせと誤認しないようにする）。
    if (data.type === "verifyRequest") return;
    // Teams の依頼・FAX・お問い合わせ（Forms）は、Azure の台帳係（ledger.js）が5分ごとに仕事にする（2026-11-18）。アプリは読まない
    if (data.type === "teamsTask" || data.type === "faxNotice" || !data.type) return;
    if (data.type === "mailTask" || data.type === "mailSent") return;
    // ルーティンの報告は、Azure の台帳係（ledger.js）が5分ごとに読んで、やり取りログと仕事にする（2026-11-18）。アプリは読まない
    if (data.type === "routineReport") return;
    if (data.type === "faxNotice") { await drainFaxNotice(file, data); return; }
    // 知らない種類のファイルは問い合わせとして登録しない（置いた側の書き間違いで、問い合わせが増えないように）
    if (data.type) { log("unknown queue type, skipped: " + data.type + " (" + file.name + ")"); return; }
    var srcId = data.srcId || "";
    var already = srcId && document.querySelector('.card[data-src-id="' + srcId + '"]');
    // 問い合わせは、まず仕事管理にだけ入れる。案件管理に入れるかは人が決める（仕事の「📁 案件管理に入れる」ボタン）。
    // 売り込み・営業は仕事の画面で迷惑メール振分け分に入る（2026-11-12 代表の指定。以前は Azure の仕分けで、
    // 家電の卸の新規取引の相談まで「対象外」として落としていた）
    if (!already) {
      var made = await createTaskOnce("inquiry:" + srcId, inquiryTaskFields(data), "問い合わせが届いた", "");
      if (made === null && !taskCards().some(function (c) { return taskKeyOf(c) === "inquiry:" + srcId; }) && !(await remoteTaskExists("inquiry:" + srcId))) return;   // 入れられなかったら次の取り込みでもう一度
    }
    await moveToProcessed(file, "queue");
  }

  // 「📁 案件管理に入れる」（仕事のかんたん表示のボタン）。仕事に残した問い合わせの控えから、案件管理の問い合わせを作る
  var INQ_HOLD = "【問い合わせの控え】";
  function inquiryHoldOf(card) {
    var line = roleValS(card, "content").split("\n").filter(function (l) { return l.indexOf(INQ_HOLD) === 0; })[0];
    if (!line) return null;
    try { return JSON.parse(line.slice(INQ_HOLD.length)); } catch (e) { return null; }
  }
  async function promoteInquiry(card) {
    var data = inquiryHoldOf(card);
    if (!data) throw new Error("問い合わせの控えが見つかりません");
    if (data.srcId && document.querySelector('.card[data-kind="inquiry"][data-src-id="' + data.srcId + '"]')) throw new Error("もう案件管理に入っています");
    await createInquiryItem(data);
    addNote(card, "案件管理に入れた", (data.company || data.contactName || "") + "を案件管理の問い合わせに入れました");
  }
  // 以前「対象外」として仕事にも入れなかった問い合わせ（やり取りログ Channel「問い合わせ（対象外）」）を、30日分さかのぼって仕事にする。
  // 目印 inquiry:<SrcId> で二重にしない。売り込みは画面で迷惑メール振分け分に入る（2026-11-12 株式会社JOK の卸の相談が落ちていた）
  var droppedRestored = false;
  async function restoreDroppedInquiries() {
    if (droppedRestored || !activityListId || !listIds.task) return;
    droppedRestored = true;
    var res = await graph("/sites/" + siteId + "/lists/" + activityListId + "/items?$expand=fields&$top=200&$filter=" + encodeURIComponent("fields/Channel eq '問い合わせ（対象外）'"), {
      headers: { "Prefer": "HonorNonIndexedQueriesWarningMayFailRandomly" }
    });
    var since = Date.now() - 30 * 86400000;
    var items = (res.value || []).filter(function (it) { var t = new Date((it.fields || {}).OccurredAt || it.createdDateTime).getTime(); return t >= since; });
    for (var i = 0; i < items.length; i++) {
      var f = items[i].fields || {};
      var srcId = String(f.SourceId || "").replace(/^inquiry-other:/, "");
      if (!srcId) continue;
      var content = String(f.Summary || "").replace(/^対象外とした理由：[^\n]*\n+/, "");
      var who = f.Customer || String(f.Title || "").replace(/^問い合わせ（案件管理の対象外）：/, "");
      var at = String(f.OccurredAt || "").slice(0, 10);
      await createTaskOnce("inquiry:" + srcId, inquiryTaskFields({ srcId: srcId, company: who === "名前なし" ? "" : who, content: content, receivedAt: at }),
        "問い合わせが届いた", "以前は「対象外」として仕事にしていなかった分（" + at + " 受付）");
    }
  }

  function normalizeOrigin(v) {
    var t = String(v || "").trim();
    if (!t) return "";
    if (/instagram|インスタ/i.test(t)) return "Instagram";
    if (/facebook|フェイスブック/i.test(t)) return "Facebook";
    if (/コラム/.test(t)) return "コラム";
    if (/紹介/.test(t)) return "紹介";
    if (/セミナー|研修|講座/.test(t)) return "セミナー";
    if (/ホームページ|検索|google|サイト/i.test(t)) return "ホームページ";
    return "その他";
  }
  async function createInquiryItem(data) {
    var srcId = data.srcId || "";
    {
      var fields = {
        Title: data.company || "無題",
        SrcId: srcId,
        Status: "未対応",
        Source: data.source === "資料DL" ? "資料DL" : "問い合わせ",
        Company: data.company || "",
        ContactName: data.contactName || "",
        ContactEmail: data.contact || "",
        Address: data.address || "",
        CompanyPhone: data.companyPhone || "",
        Website: data.website || "",
        Content: data.content || "",
        Industry: data.industry || "",
        CompanyResearch: data.companyResearch || "",
        Memo: data.memo || "",
        History: "[]",
        Deleted: false
      };
      // どこから来たか：受け取り口が分かっていれば入れる（分からなければ空のまま。あとで人か Claude が選ぶ）
      // フォームの「ビジラボを何で知りましたか」の答え（2026-11-17）を、カードの選択肢にそろえる
      var org = normalizeOrigin(data.origin);
      if (org && listColumns.inquiry && listColumns.inquiry.Origin) fields.Origin = org;
      if (data.receivedAt) fields.ReceivedAt = String(data.receivedAt).slice(0, 10) + "T00:00:00.000Z";
      var created = await graph("/sites/" + siteId + "/lists/" + listIds.inquiry + "/items", { method: "POST", body: { fields: fields } });
      applying = true;
      var card = buildCardFromItem("inquiry", { id: created.id, fields: fields });
      var list = document.querySelector('[data-list="inquiry"]');
      if (card && list) list.appendChild(card);
      applying = false;
      window.__app.applyAll();
      return card;
    }
  }

  // ---- Teams からの依頼（「ビジラボ」チームの「一般」チャネル）----
  // Power Automate が「#仕事」の付いた投稿を teamsTask としてキューに置く。ここで仕事一覧に「次の走者募集」として登録する。
  // バトンの受け取り・渡し・完了は、outbox にファイルを置き、Power Automate が元の投稿のスレッドに返信する。
  var OUTBOX_FOLDER = "案件管理キュー/outbox";
  var TEAMS_KEYWORD = /[#＃]仕事/g;

  // Teams の本文は HTML で届くので、改行を残して文字だけにする
  function teamsText(html) {
    var div = document.createElement("div");
    div.innerHTML = String(html || "").replace(/<br\s*\/?>/gi, "\n").replace(/<\/(p|div|li)>/gi, "\n");
    return (div.textContent || "").replace(/ /g, " ").replace(/\n{3,}/g, "\n\n").trim();
  }

  // 「fridayOf・parseDue」は rules.js（アプリと Azure の台帳係が同じ決まりを使う。2026-11-18）
  var fridayOf = window.BusilaboRules.fridayOf;
  var parseDue = window.BusilaboRules.parseDue;

  // SharePoint にまだ無い列を外す（collectFields と同じ理由）
  function keepExistingColumns(kind, fields) {
    var cols = listColumns[kind];
    if (!cols) return fields;
    for (var name in fields) if (!cols[name]) { delete fields[name]; warnMissingColumn(kind, name); }
    return fields;
  }

  // 1つの投稿に空行で区切って複数の仕事を書いたら、まとまりごとに別の仕事にする（2026-10-19 代表の指定）。
  // 目印は1つ目が投稿の ID、2つ目からは「ID#2」「ID#3」…（Teams への返事は # の前の ID のスレッドに返す）
  async function drainTeamsTask(file, data) {
    var threadId = data.threadId || data.messageId || "";
    var whole = teamsText(data.text).replace(TEAMS_KEYWORD, "").trim() || "（内容なし）";
    var blocks = whole.split(/\n\s*\n/).map(function (b) { return b.trim(); }).filter(Boolean);
    if (!blocks.length) blocks = [whole];
    for (var bi = 0; bi < blocks.length; bi++) {
      var key = bi === 0 ? threadId : threadId + "#" + (bi + 1);
      if (!(await createTeamsTask(file, data, key, blocks[bi]))) return;   // 入れられなかったら、次の取り込みでもう一度
    }
    await moveToProcessed(file, "teams task");
  }
  async function createTeamsTask(file, data, threadId, content) {
    var exists = threadId && Array.prototype.some.call(document.querySelectorAll('.card[data-kind="task"] [data-role="teamsMessageId"]'), function (el) { return el.value === threadId; });
    if (!exists && listIds.task) {
      var from = (data.from || "").replace(/\s+/g, "");
      var now = new Date();
      var stamp = (now.getMonth() + 1) + "/" + String(now.getDate()).padStart(2, "0") + " " + String(now.getHours()).padStart(2, "0") + ":" + String(now.getMinutes()).padStart(2, "0");
      var fields = keepExistingColumns("task", {
        Title: content.split("\n")[0].slice(0, 60),
        Status: "未着手",
        Priority: "中",
        Owner: "未定",
        Category: "未分類",
        Business: "社内・共通",   // Teams の依頼は事業が分からないので、まず社内・共通（受け取った人が直す）
        Content: content,
        Requester: from,
        TeamsMessageId: threadId,
        TeamsLink: data.link || "",
        History: JSON.stringify([{ time: stamp, action: "Teamsで依頼", status: "未着手", tone: "neutral", due: "", memo: (from ? from + "さんから" : "") }]),
        Deleted: false
      });
      var due = parseDue(content, data.postedAt);
      if (due) fields.Due = due;
      var created;
      try {
        created = await graph("/sites/" + siteId + "/lists/" + listIds.task + "/items", { method: "POST", body: { fields: fields } });
      } catch (e) { log("teams task create failed (" + file.name + "): " + e.message); return false; }
      applying = true;
      var card = buildCardFromItem("task", { id: created.id, fields: fields });
      var list = document.querySelector('[data-list="task"]');
      if (card && list) list.appendChild(card);
      applying = false;
      window.__app.applyAll();
    }
    return true;
  }

  // ---- 自動で入る仕事の共通部分 ----
  // メール・定時報告・FAX・問い合わせ・毎日の確認から入る仕事は、元の目印を TeamsMessageId 列に入れて、二重に入らないようにする。
  // 目印の頭：mail:（メール）／routine:（定時報告）／fax:（FAX）／inquiry:（問い合わせ）／daily:（毎日の確認）

  // 仕事の手順。スタッフが仕事を受け取ったら、上から順に進めれば終わるように書く（docs/事業ごとの業務とツール.md の聞き取り 2026-10-14）
  // 「STEPS」は rules.js（アプリと Azure の台帳係が同じ決まりを使う。2026-11-18）
  var STEPS = window.BusilaboRules.STEPS;

  // 問い合わせの行き先は、以前は Azure の仕分け（classify）で案件管理・仕事だけ・対象外に分けていたが、
  // 2026-11-12 からは全部まず仕事管理に入れ、案件管理に入れるかは人が決める（drainOne・promoteInquiry）。
  // 売り込み・協業の誘いは、仕事の画面の迷惑メール振分け（index.html の SPAM_STRONG）で分ける
  // 仕分けの口そのものは、仕事の流れを決める classifyFlow がまだ使う（2026-11-12 これを消して、仕事が全部出なくなった）
  var CLASSIFY_ENDPOINT = "https://busilabo-work-chat.azurewebsites.net/api/classify";

  // 「inquiryTaskFields」は rules.js（アプリと Azure の台帳係が同じ決まりを使う。2026-11-18）
  var inquiryTaskFields = window.BusilaboRules.inquiryTaskFields;

  // ---- 返信の下書き ----
  // Azure の口（tools/work-chat-function の draft）が、事業ごとの AI チームのスキルを読んで書く。届かなければ下書きなしで仕事にする
  var DRAFT_ENDPOINT = "https://busilabo-work-chat.azurewebsites.net/api/draft";
  async function requestDraft(req) {
    try {
      var token = await getToken();
      var ctl = window.AbortController ? new AbortController() : null;
      var timer = ctl ? setTimeout(function () { ctl.abort(); }, 60000) : null;
      var res = await fetch(DRAFT_ENDPOINT, {
        method: "POST",
        headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" },
        body: JSON.stringify(req),
        signal: ctl ? ctl.signal : undefined
      });
      if (timer) clearTimeout(timer);
      if (!res.ok) { log("draft: " + res.status); return null; }
      var d = await res.json();
      return d && d.draft ? d : null;
    } catch (e) { log("draft failed: " + e.message); return null; }
  }
  // 「draftText」は rules.js（アプリと Azure の台帳係が同じ決まりを使う。2026-11-18）
  var draftText = window.BusilaboRules.draftText;

  // ---- 実行ボタン（2026-11-08）----
  // 手順の行の頭に「⚡[種類]」があると、画面はチェックではなく「実行する」ボタンを出す（index.html の ACTIONS）。
  // ここはその裏側：Shopify の注文を見る・キャンセルする（Azure の shopify）、メールの下書き（Azure の draft）、メールを送る。
  // 送るのは今ある Power Automate の仕組みに任せる（スタッフのサインインに送信の権限はいらない）：
  //   メーカー様あて … SharePoint「LILOCLE自動化/メール送信キュー」に .bin（中身は JSON {to, subject, body(HTML)}）→ lilocle@lilocle.jp から送る
  //   お客様あて ……… SharePoint「案件管理キュー/lilocle-reply/outbox」に JSON（status: queued）→ contact@lilocle.jp から送る
  // どちらも送ったメールは送信済みアイテムに入るので、「⑥送った返信」の取り込み（drainMailSent）にも今までどおり乗る
  var SHOPIFY_ENDPOINT = "https://busilabo-work-chat.azurewebsites.net/api/shopify";
  var LILO_DRIVE = "b!wbAWUnf6KkGVCCMpzpid5mjD2eweyyFPkqQ-wGokg-I25eWJtTuGQ7bhpfZRHTvP";
  var MAKER_MAIL_QUEUE = "01JXBRTLQYRMZ4LGEA5JA3SEEQ6CUVQUNO";   // メール送信キュー（lilocle@ から）
  var CUSTOMER_OUTBOX = "01JXBRTLQUWM5MT7HPARFZ22LUOU4TUIKV";    // lilocle-reply/outbox（contact@ から）
  async function callApi(url, req, timeoutMs) {
    var token = await getToken();
    var ctl = window.AbortController ? new AbortController() : null;
    var timer = ctl ? setTimeout(function () { ctl.abort(); }, timeoutMs || 60000) : null;
    try {
      var res = await fetch(url, { method: "POST", headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" }, body: JSON.stringify(req), signal: ctl ? ctl.signal : undefined });
      var out = await res.json().catch(function () { return {}; });
      if (!res.ok) throw new Error(out.error || ("つながりませんでした（" + res.status + "）"));
      return out;
    } catch (e) {
      if (e.name === "AbortError") throw new Error("時間がかかりすぎたので止めました。もう一度押してください");
      throw e;
    } finally { if (timer) clearTimeout(timer); }
  }
  var orderCache = {};   // 注文番号 → { at, order, error }
  async function shopifyOrder(number, fresh) {
    var hit = orderCache[number];
    if (!fresh && hit && Date.now() - hit.at < 60000) return hit;
    try {
      var out = await callApi(SHOPIFY_ENDPOINT, { action: "order", number: number }, 30000);
      orderCache[number] = { at: Date.now(), order: out.order || null, error: out.order ? "" : "Shopify にこの番号の注文が見つかりません" };
    } catch (e) { orderCache[number] = { at: Date.now(), order: null, error: e.message }; }
    return orderCache[number];
  }
  // 退会のご希望：差出人のアドレスと同じお客様を Shopify で消す（注文があればメルマガだけ止める）。2026-11-25
  async function shopifyTaikai(email) { return callApi(SHOPIFY_ENDPOINT, { action: "taikai", email: email }, 60000); }
  async function shopifyCancel(req) {
    var out = await callApi(SHOPIFY_ENDPOINT, Object.assign({ action: "cancel" }, req), 60000);
    delete orderCache[req.number];
    // キャンセルできたら、メーカー様との共有エクセルから行と注文書シートを消す（2026-11-09 代表の指定）。消せなくてもキャンセルは済んでいる
    try { out.excel = await removeFromMakerExcel(out.order); } catch (e) { out.excel = { error: e.message }; }
    return out;
  }
  // 共有エクセルは「{メーカーID} ○{メーカー名}専用LILOCLE(リロクル)発注・発送報告.xlsx」。メーカーID は SKU の頭（D0033-18 → D0033、自社発送の L〜 は L0000）。
  // 送信キューに {fileId, orders:{delete:[注文番号]}} を置くと、クラウドフロー「LILOCLE 注文書送付（送信キュー）」が行と注文書シートを消す
  var MAKER_EXCEL_FOLDER = "General/リロクル資料(管理者)/LILOCLE";
  var EXCEL_QUEUE = "01JXBRTLSVJKF5J6K5GZAYSLWOAHPV7U4G";   // 送信キュー
  function makerIdsOf(order) {
    var ids = [];
    (order.items || []).forEach(function (it) {
      var m = /^([DL])(\d{4})/i.exec(String(it.sku || "").trim());
      var id = m ? (m[1].toUpperCase() === "L" ? "L0000" : "D" + m[2]) : "";
      if (id && ids.indexOf(id) === -1) ids.push(id);
    });
    return ids;
  }
  async function makerExcelFiles() {
    var list = await graph("/drives/" + LILO_DRIVE + "/root:/" + encodeURI(MAKER_EXCEL_FOLDER) + ":/children?$select=id,name&$top=200");
    return (list.value || []).filter(function (f) { return /\.xlsx$/i.test(f.name); });
  }
  function excelOf(files, id) { return files.filter(function (f) { return f.name.indexOf(id + " ") === 0; })[0]; }

  // ---- LILOCLE の様子（今日の画面の上の段。2026-11-12 代表の指定「正しく運用されているかをパッと見て分かるように」）----
  // 開くたびに最新：Shopify のまだ終わっていない注文（Azure shopify の open）と、作り手さんの共有エクセル（追跡番号記入）をつき合わせ、
  // 「注文の報告」「作り手さんの確認」「発送」「支払いの確定」を信号（ok・warn・bad）と一言にする。
  // 共有エクセル：A 受注状況（未確認→処理中→発送完了）・B 発送日・C 運送業者・D 追跡番号・F 注文番号・L 商品番号・U 発送通知済（4行目から）
  var LILO_REFRESH_MS = 10 * 60 * 1000;
  var liloBusy = false;
  function daysSince(iso) { var t = new Date(iso).getTime(); return isNaN(t) ? 0 : (Date.now() - t) / 86400000; }
  function excelDate(v) {
    if (typeof v === "number" && v > 30000) return new Date(Date.UTC(1899, 11, 30) + v * 86400000);
    var m = /(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/.exec(String(v || ""));
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    m = /^(\d{1,2})\/(\d{1,2})$/.exec(String(v || "").trim());
    if (m) { var d = new Date(new Date().getFullYear(), +m[1] - 1, +m[2]); if (d > new Date()) d.setFullYear(d.getFullYear() - 1); return d; }
    return null;
  }
  // ---- Amazon の様子（LILOCLE の様子の下。2026-11-12 代表の指定）----
  // 毎朝7時の「毎朝Amazonチェック」（定時実行。手順5b）が SharePoint「案件管理キュー/status」に amazon-status-yyyyMMdd.json を置く。
  // いちばん新しいものを読んで画面へ渡す（売れた台数・在庫・健全性・返品）。お問い合わせの件数は画面が仕事から数える
  var STATUS_FOLDER = "01JXBRTLXQZF2225NG5RBLOHUYMUJJDJBU";
  async function loadAmazonStatus() {
    if (!window.__app || !window.__app.setAmzStatus) return;
    try {
      var list = await graph("/drives/" + LILO_DRIVE + "/items/" + STATUS_FOLDER + "/children?$select=id,name&$top=200");
      var f = (list.value || []).filter(function (x) { return /^amazon-status-\d{8}\.json$/.test(x.name); }).sort(function (a, b) { return a.name < b.name ? 1 : -1; })[0];
      if (!f) { window.__app.setAmzStatus({ loaded: false, error: "まだ数字が届いていません（毎朝7時の Amazon チェックが置きます）" }); return; }
      var data = await graph("/drives/" + LILO_DRIVE + "/items/" + f.id + "/content");
      window.__app.setAmzStatus({ loaded: true, data: data });
    } catch (e) {
      log("amazon status failed: " + e.message);
      window.__app.setAmzStatus({ loaded: false, error: "読めませんでした（" + e.message.slice(0, 60) + "）" });
    }
  }

  // ---- マーケティングの様子（ビジラボの様子・LILOCLE の様子の「マーケティング」の段。2026-11-15 代表の指定）----
  // 毎朝の定時実行「毎朝マーケティングの様子」が「案件管理キュー/status」に marketing-status-yyyyMMdd.json を置く（SNS・コラムの公開・ホームページ、LILOCLE のメルマガ・読みもの・メーカー紹介）。
  // コラムの下書きは「公式サイト資料/コラム」（毎日0時の「毎日SEOコラム下書き作成」が YYYY-MM-DD-….docx を置く）をここで直接見る。
  // 判断は index.html の mktChecks。🔴 はだれでも取れる仕事として1回だけ入れ（目印 mkt:…）、様子が戻ったら自動で完了にする
  var MKT_COLUMN_FOLDER = "01JXBRTLWPHERNSBDA6RAY5ORQVRE25CTP";
  var mktBusy = false;
  async function columnDrafts() {
    var names = [], url = "/drives/" + LILO_DRIVE + "/items/" + MKT_COLUMN_FOLDER + "/children?$select=name&$top=999";
    for (var page = 0; url && page < 5; page++) {
      var res = await graph(url);
      (res.value || []).forEach(function (x) { names.push(x.name); });
      url = res["@odata.nextLink"] ? res["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "") : "";
    }
    var dates = names.filter(function (n) { return /^\d{4}-\d{2}-\d{2}.*\.docx$/i.test(n); }).map(function (n) { return n.slice(0, 10); }).sort();
    var weekAgo = ymd(new Date(Date.now() - 6 * 86400000));
    return { lastDate: dates[dates.length - 1] || "", count7d: dates.filter(function (d) { return d >= weekAgo; }).length };
  }
  async function loadMarketingStatus() {
    if (mktBusy || !window.__app || !window.__app.setMktStatus) return;
    mktBusy = true;
    var st = { loaded: false };
    try {
      // 2026-12-06 代表の指定「全てデータベースから」：台帳係のマーケティング係が、データベースだけを読んで毎朝 9:40 に
      // 「データベース/マーケティング/まとめ」に置く。そこが空のときだけ、前の置き場所（案件管理キュー/status。Claude の毎朝の集計）を見る
      var pickNewest = function (list) { return (list.value || []).filter(function (x) { return /^marketing-status-\d{8}\.json$/.test(x.name); }).sort(function (a, b) { return a.name < b.name ? 1 : -1; })[0]; };
      var f = null;
      try { f = pickNewest(await graph("/drives/" + LILO_DRIVE + "/root:/" + ["データベース", "マーケティング", "まとめ"].map(encodeURIComponent).join("/") + ":/children?$select=id,name&$top=999")); } catch (e0) { log("marketing summary folder: " + e0.message); }
      if (!f) f = pickNewest(await graph("/drives/" + LILO_DRIVE + "/items/" + STATUS_FOLDER + "/children?$select=id,name&$top=200"));
      if (f) { st.data = await graph("/drives/" + LILO_DRIVE + "/items/" + f.id + "/content"); st.loaded = true; }
      else st.error = "まだ数字が届いていません（毎朝 9:40 に、データベースからまとめます）";
    } catch (e) { log("marketing status failed: " + e.message); st.error = "読めませんでした（" + e.message.slice(0, 60) + "）"; }
    try { st.drafts = await columnDrafts(); } catch (e) { log("column drafts failed: " + e.message); st.draftsError = e.message.slice(0, 60); }
    window.__app.setMktStatus(st);
    try { await ensureMarketingTasks(st); } catch (e) { log("marketing tasks failed: " + e.message); }
    try { await recordMetrics(st); } catch (e) { log("metrics record failed: " + e.message); }
    try { await recordPosts(st); } catch (e) { log("posts record failed: " + e.message); }
    try { await loadGrowth(); } catch (e) { log("growth load failed: " + e.message); }
    mktBusy = false;
  }
  // ---- 数字の記録（2026-11-17 データベースの見直し 第1段）----
  // 毎朝の集計の weekly.channels[].series（発信ごとの4週分）を、SharePoint の「数字の記録」に1週1行で貯める。
  // 鍵（RecordKey）は「週の初め|事業|発信|数字の名前」。同じ鍵があれば値が変わったときだけ直す。取れなかった週（null）は行を作らない
  var METRIC_LIST = "数字の記録";
  // 事業の書き方は、どの表も「家電の卸販売／Amazon販売／LILOCLE運営／業務改善・DX支援／社内・共通」にそろえる（2026-11-30 代表の指定）。
  // 毎朝の集計の biz（busilabo／lilocle）は表に入れるときに直し、読むときは画面のために biz に戻す。RecordKey・MetricCode の英字はそのまま
  var BIZ_NAME = { busilabo: "業務改善・DX支援", lilocle: "LILOCLE運営" };
  var BIZ_CODE = { "業務改善・DX支援": "busilabo", "LILOCLE運営": "lilocle" };
  function bizName(b) { return BIZ_NAME[b] || b || ""; }
  function bizCode(b) { return BIZ_CODE[b] || b || ""; }
  var METRIC_OF = { ig: "reach", fb: "views", mail: "site_visits", yomimono: "views", feature: "views", column: "views", site: "sessions", sales: "sales" };
  // ig・fb は 2026-12-01 から Muse のファイル（それまでの行は Windsor.ai）
  var METRIC_SOURCE = { ig: "Muse（Instagram）", fb: "Muse（Facebook）", column: "GA4（ビジラボ分析）", site: "GA4（ビジラボ分析）", mail: "Shopify", yomimono: "Shopify", feature: "Shopify", sales: "Shopify" };
  var metricListId = null;
  async function recordMetrics(st) {
    var d = st && st.loaded && st.data;
    var chs = d && d.weekly && Array.isArray(d.weekly.channels) ? d.weekly.channels : [];
    if (!chs.length || !siteId) return;
    var stamp = String(d.generatedAt || "");
    var doneKey = "metricsRecorded:" + stamp;
    try { if (localStorage.getItem(doneKey)) return; } catch (e) { /* 保存できない環境でも動く */ }
    if (!metricListId) {
      var res = await graph("/sites/" + siteId + "/lists?$filter=" + encodeURIComponent("displayName eq '" + METRIC_LIST + "'"));
      metricListId = res.value && res.value[0] ? res.value[0].id : null;
      if (!metricListId) { log("list not found, skipping: " + METRIC_LIST); return; }
    }
    var rows = [];
    chs.forEach(function (c) {
      var code = METRIC_OF[c.id];
      if (!code || !Array.isArray(c.series)) return;
      c.series.forEach(function (p) {
        if (!p || !/^\d{4}-\d{2}-\d{2}$/.test(p.from || "") || typeof p.value !== "number" || !isFinite(p.value)) return;
        var mc = c.biz + "_" + c.id + "_" + code;
        rows.push({ RecordKey: p.from + "|" + c.biz + "|" + c.id + "|" + mc, Title: (c.label || c.id) + " " + p.from, WeekStart: p.from, Business: bizName(c.biz), Channel: c.id, MetricCode: mc, Value: p.value, Source: METRIC_SOURCE[c.id] || "", MeasuredAt: stamp && !isNaN(new Date(stamp).getTime()) ? new Date(stamp).toISOString() : new Date().toISOString() });
      });
    });
    if (!rows.length) return;
    // 今ある行を読む（週ごと・発信ごとに数行なので、年に数百行。全部読んでも軽い）
    var have = {}, url = "/sites/" + siteId + "/lists/" + metricListId + "/items?$expand=fields($select=RecordKey,Value)&$top=500";
    for (var page = 0; url && page < 20; page++) {
      var r = await graph(url);
      (r.value || []).forEach(function (it) { if (it.fields && it.fields.RecordKey) have[it.fields.RecordKey] = { id: it.id, value: it.fields.Value }; });
      url = r["@odata.nextLink"] ? r["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "") : "";
    }
    var added = 0, fixed = 0;
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i], h = have[row.RecordKey];
      if (!h) { await graph("/sites/" + siteId + "/lists/" + metricListId + "/items", { method: "POST", body: { fields: row } }); added++; have[row.RecordKey] = { value: row.Value }; }
      else if (h.id && Number(h.value) !== row.Value) { await graph("/sites/" + siteId + "/lists/" + metricListId + "/items/" + h.id + "/fields", { method: "PATCH", body: { Value: row.Value, MeasuredAt: row.MeasuredAt } }); fixed++; }
    }
    log("metrics recorded: +" + added + " / fixed " + fixed + " / rows " + rows.length);
    try { localStorage.setItem(doneKey, "1"); } catch (e) { /* 保存できない環境でも動く */ }
  }
  // ---- 発信（2026-11-17 データベースの見直し 第2段）----
  // 毎朝の集計の posts（直近60日の投稿・記事・メルマガ 1件ずつと反響）を、「発信」の表に1件1行で貯める。
  // 鍵（RecordKey）は「事業|発信|元のID」。反響の数字が変わったら直す（投稿のあとも数日は伸びるため）。取れない数字は空のまま
  var POST_LIST = "発信";
  var postListId = null;
  var POST_NUM = { reach: "Reach", views: "Views", likes: "Likes", saves: "Saves", shares: "Shares", comments: "Comments", clicks: "Clicks" };
  async function recordPosts(st) {
    var d = st && st.loaded && st.data;
    var posts = d && Array.isArray(d.posts) ? d.posts : [];
    if (!posts.length || !siteId) return;
    var doneKey = "postsRecorded:" + String(d.generatedAt || "");
    try { if (localStorage.getItem(doneKey)) return; } catch (e) { /* 保存できない環境でも動く */ }
    if (!postListId) { postListId = await findListId(POST_LIST); if (!postListId) { log("list not found, skipping: " + POST_LIST); return; } }
    var measured = d.generatedAt && !isNaN(new Date(d.generatedAt).getTime()) ? new Date(d.generatedAt).toISOString() : new Date().toISOString();
    var rows = posts.filter(function (p) { return p && p.biz && p.channel && /^\d{4}-\d{2}-\d{2}/.test(p.date || "") && (p.id || p.link); }).map(function (p) {
      var row = { RecordKey: p.biz + "|" + p.channel + "|" + String(p.id || p.link).slice(0, 200), Title: String(p.title || "（題なし）").slice(0, 120), PostDate: String(p.date).slice(0, 10),
        Business: bizName(p.biz), Channel: p.channel, PostType: p.type || "", Theme: p.theme || "", Link: /^https:\/\//.test(p.link || "") ? p.link : "", MeasuredAt: measured };
      var m = p.metrics || {};
      Object.keys(POST_NUM).forEach(function (k) { if (typeof m[k] === "number" && isFinite(m[k])) row[POST_NUM[k]] = m[k]; });
      return row;
    });
    var have = {}, url = "/sites/" + siteId + "/lists/" + postListId + "/items?$expand=fields($select=RecordKey,Reach,Views,Likes,Saves,Shares,Comments,Clicks,Theme,PostType)&$top=500";
    for (var page = 0; url && page < 20; page++) {
      var r = await graph(url);
      (r.value || []).forEach(function (it) { if (it.fields && it.fields.RecordKey) have[it.fields.RecordKey] = { id: it.id, f: it.fields }; });
      url = r["@odata.nextLink"] ? r["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "") : "";
    }
    var added = 0, fixed = 0;
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i], h = have[row.RecordKey];
      if (!h) { await graph("/sites/" + siteId + "/lists/" + postListId + "/items", { method: "POST", body: { fields: row } }); added++; have[row.RecordKey] = { f: row }; continue; }
      if (!h.id) continue;
      var patch = {}, changed = false;
      Object.keys(POST_NUM).forEach(function (k) { var c = POST_NUM[k]; if (c in row && Number(h.f[c]) !== row[c]) { patch[c] = row[c]; changed = true; } });
      ["Theme", "PostType"].forEach(function (c) { if (row[c] && !h.f[c]) { patch[c] = row[c]; changed = true; } });   // 人が直したテーマは上書きしない
      if (changed) { patch.MeasuredAt = row.MeasuredAt; await graph("/sites/" + siteId + "/lists/" + postListId + "/items/" + h.id + "/fields", { method: "PATCH", body: patch }); fixed++; }
    }
    log("posts recorded: +" + added + " / fixed " + fixed + " / rows " + rows.length);
    try { localStorage.setItem(doneKey, "1"); } catch (e) { /* 保存できない環境でも動く */ }
  }
  // ---- 成長の画面（2026-11-17 代表の指定。見本 A〜D をそのまま）----
  // 目標と数字（A）・発信（D の比較）・試していること（D）を読み、index.html の setGrowth に渡す。書き込みは window.__growth から
  var GOAL_LIST = "目標と数字", TEST_LIST = "試していること", SOURCE_LIST = "データの置き場所";
  var goalListId = null, testListId = null, sourceListId = null, toolListId = null;
  var TOOL_LIST = "マーケティングの道具";
  async function readAll(listId, select, maxPages) {
    var out = [], url = "/sites/" + siteId + "/lists/" + listId + "/items?$expand=fields($select=" + select + ")&$top=500";
    for (var page = 0; url && page < (maxPages || 10); page++) {
      var r = await graph(url);
      (r.value || []).forEach(function (it) { if (it.fields && !it.fields.Deleted) out.push(Object.assign({ id: it.id }, it.fields)); });
      url = r["@odata.nextLink"] ? r["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "") : "";
    }
    return out;
  }
  async function loadGrowth() {
    if (!siteId || !window.__app || !window.__app.setGrowth) return;
    if (!goalListId) goalListId = await findListId(GOAL_LIST);
    if (!postListId) postListId = await findListId(POST_LIST);
    if (!testListId) testListId = await findListId(TEST_LIST);
    var g = { loaded: true, goals: [], posts: [], tests: [] };
    if (goalListId) g.goals = await readAll(goalListId, "Title,MetricCode,Business,HowToCount,Period,TargetMonth,Target,Deleted");
    if (postListId) {
      var since = ymd(new Date(Date.now() - 56 * 86400000));
      g.posts = (await readAll(postListId, "Title,PostDate,Business,Channel,PostType,Theme,Link,Reach,Views,Likes,Saves,Shares,Comments,Clicks,Experiment,Deleted", 20)).filter(function (p) { return (p.PostDate || "") >= since; });
    }
    if (testListId) g.tests = await readAll(testListId, "Title,Business,Channel,StartDate,EndDate,Change,Measure,Result,Status,Deleted");
    // 画面（index.html）は biz（busilabo／lilocle）で見分けるので、表の事業の名前を biz に戻して渡す
    g.posts.forEach(function (p) { p.Business = bizCode(p.Business); });
    g.tests.forEach(function (t) { t.Business = bizCode(t.Business); });
    // 3月末までのミッション（2026-11-17 寺尾さんとの打ち合わせ）：マーケティングの道具10個
    try {
      if (!toolListId) toolListId = await findListId(TOOL_LIST);
      if (toolListId) g.tools = await readAll(toolListId, "Title,Purpose,Status,Owner,DoneAt,SortNo,Note,Deleted");
    } catch (e) { log("tools load failed: " + e.message); }
    // 数字のもとの新しさ（第3段）：「データの置き場所」の表と、発信・数字の記録・データの控えの最後の日時
    g.fresh = {};
    try {
      if (!sourceListId) sourceListId = await findListId(SOURCE_LIST);
      if (sourceListId) g.sources = await readAll(sourceListId, "Title,Content,Location,Method,IntervalDays,Owner,CheckKey,Note,LastCollectedAt,LastResult,Deleted");
      var maxOf = function (rows) { return rows.map(function (r) { return r.MeasuredAt || ""; }).sort().pop() || ""; };
      if (postListId) g.fresh.posts = maxOf(await readAll(postListId, "MeasuredAt,Deleted", 20));
      if (!metricListId) metricListId = await findListId(METRIC_LIST);
      if (metricListId) g.fresh.metrics = maxOf(await readAll(metricListId, "MeasuredAt", 20));
      var root = await graph("/drives/" + QUEUE_DRIVE_ID + "/root/children?$select=id,name");
      var bk = (root.value || []).filter(function (x) { return x.name === "データベースの控え"; })[0];
      if (bk) { var days = await graph("/drives/" + QUEUE_DRIVE_ID + "/items/" + bk.id + "/children?$select=name&$top=999"); g.fresh.backup = (days.value || []).map(function (x) { return x.name; }).filter(function (n) { return /^\d{4}-\d{2}-\d{2}$/.test(n); }).sort().pop() || ""; }
    } catch (e) { log("freshness load failed: " + e.message); }
    window.__app.setGrowth(g);
  }
  window.__growth = {
    refresh: function () { return loadGrowth(); },
    // 月の目標を入れる・直す。同じ数字・同じ月の行があれば直し、なければ数え方の行を写して作る
    saveGoal: async function (code, month, target) {
      if (!goalListId) goalListId = await findListId(GOAL_LIST);
      if (!goalListId) throw new Error("「目標と数字」の表が見つかりません");
      var rows = await readAll(goalListId, "Title,MetricCode,Business,HowToCount,Period,TargetMonth,Target,Deleted");
      var hit = rows.filter(function (r) { return r.MetricCode === code && r.TargetMonth === month; })[0];
      var def = rows.filter(function (r) { return r.MetricCode === code && !r.TargetMonth; })[0] || {};
      var val = target === null || target === "" ? null : Number(target);
      if (hit) await graph("/sites/" + siteId + "/lists/" + goalListId + "/items/" + hit.id + "/fields", { method: "PATCH", body: { Target: val } });
      else await graph("/sites/" + siteId + "/lists/" + goalListId + "/items", { method: "POST", body: { fields: { Title: def.Title || code, MetricCode: code, Business: def.Business || "", HowToCount: def.HowToCount || "", Period: "月", TargetMonth: month, Target: val, Deleted: false } } });
      await loadGrowth();
    },
    // 試すことを足す（結果を見る日はふつう4週後）
    addTest: async function (t) {
      if (!testListId) testListId = await findListId(TEST_LIST);
      if (!testListId) throw new Error("「試していること」の表が見つかりません");
      await graph("/sites/" + siteId + "/lists/" + testListId + "/items", { method: "POST", body: { fields: { Title: t.title, Business: bizName(t.biz), Channel: t.channel, StartDate: t.start, EndDate: t.end, Change: t.change || t.title, Measure: t.measure || "", Status: "試している", Deleted: false } } });
      await loadGrowth();
    },
    setTest: async function (id, status, result) {
      if (!testListId) return;
      var body = { Status: status };
      if (result) body.Result = result;
      await graph("/sites/" + siteId + "/lists/" + testListId + "/items/" + id + "/fields", { method: "PATCH", body: body });
      await loadGrowth();
    },
    // 振り返りの「次の一手」を仕事に入れる（同じものは一度だけ。目印 growth:…）
    addNext: function (key, fields) { return createTaskOnce(key, fields, "成長の画面の「次の一手」", ""); },
    hasTask: function (key) { return taskCards().some(function (c) { return taskKeyOf(c) === key; }); }
  };
  async function ensureMarketingTasks(st) {
    if (!listIds.task || !window.__app.mktChecks) return;
    var r = window.__app.mktChecks(st);
    // 数字が届いていない・古いときは、入れることも片付けることもしない（下書きはアプリが今見た数なので別）
    var trusted = st.loaded && !r.stale;
    var wanted = {};
    for (var i = 0; i < r.issues.length; i++) {
      var t = r.issues[i].task;
      if (!t) continue;
      wanted[t.key] = true;
      await createTaskOnce(t.key, Object.assign({ Owner: "未定" }, t.fields), "マーケティングの様子で🔴", t.memo || "");
    }
    taskCards().forEach(function (c) {
      var k = taskKeyOf(c);
      if (!/^mkt:/.test(k) || !isOpenTask(c) || wanted[k]) return;
      // 今回その数字が取れなかったもの（r.hold）は、戻ったとは言えないので片付けない（2026-11-15）
      if ((r.hold || []).some(function (h) { return k.indexOf(h) === 0; })) return;
      // 見なくなった目安（2026-12-07 代表の指定：LILOCLE のメーカー紹介を削除）の仕事は、その理由で片付ける
      if (/^mkt:lilo-feature:/.test(k)) {
        window.__app.setTaskStatus(c, "完了");
        addNote(c, "自動で完了", "メーカー紹介はマーケティングの様子で見なくなったので、完了にしました（2026-12-07 代表の指定）");
        return;
      }
      // 毎週の仕事で作るようになった発信（2026-12-14 代表の指定）の仕事は、その理由で片付ける
      var cov = /^mkt:(sns:[^:]+|[^:]+):/.exec(k);
      if (cov && window.__app.mktWeeklyCovered && window.__app.mktWeeklyCovered[cov[1]]) {
        window.__app.setTaskStatus(c, "完了");
        addNote(c, "自動で完了", "この発信は「毎週の仕事」で毎週作るので、見張りの仕事は完了にしました（2026-12-14 代表の指定）");
        return;
      }
      var isDraft = /^mkt:column-draft:/.test(k);
      if (isDraft ? !st.drafts : !trusted) return;
      window.__app.setTaskStatus(c, "完了");
      addNote(c, "自動で完了", isDraft ? "コラムの下書きがまたできたので、完了にしました" : "マーケティングの様子が戻った（投稿・公開があった）ので、完了にしました");
    });
  }

  async function loadLiloStatus() {
    if (liloBusy || !window.__app || !window.__app.setLiloStatus) return;
    liloBusy = true;
    window.__app.setLiloStatus({ loading: true });
    try {
      // 売上・注文数（マーケティングの成果）は同時に読む。読めなくても注文の様子は出す
      var salesP = callApi(SHOPIFY_ENDPOINT, { action: "sales" }, 60000).catch(function (e) { return { error: e.message }; });
      var out = await callApi(SHOPIFY_ENDPOINT, { action: "open" }, 60000);
      var orders = out.orders || [];
      // 作り手さん（D〜）のエクセルを読む。自社発送（L〜）は作り手さんの確認がないので外す
      var files = await makerExcelFiles();
      var need = {};
      orders.forEach(function (o) { makerIdsOf(o).forEach(function (id) { if (id !== "L0000") need[id] = true; }); });
      var rowsByMaker = {}, excelErr = [];
      await Promise.all(Object.keys(need).map(async function (id) {
        var f = excelOf(files, id);
        if (!f) { excelErr.push(id); return; }
        try {
          var r = await graph("/drives/" + LILO_DRIVE + "/items/" + f.id + "/workbook/worksheets('" + encodeURIComponent("追跡番号記入") + "')/range(address='A4:U800')?$select=values");
          rowsByMaker[id] = (r.values || []).filter(function (v) { return String(v[5] || "").trim(); });
        } catch (e) { excelErr.push(id); }
      }));
      var issues = [], counts = { waitReport: 0, unshipped: 0 };
      var add = function (cat, tone, o, text) { issues.push({ cat: cat, tone: tone, order: o.name, maker: (o.makers || []).join("・"), text: text }); };
      var orderStages = [];
      orders.forEach(function (o) {
        var age = daysSince(o.createdAt);
        var unconfirmed = false;
        var dItems = (o.items || []).filter(function (it) { return /^D\d{4}/i.test(String(it.sku || "")); });
        if (!o.shipped) counts.unshipped++;
        // 1. 注文の報告：作り手さんの明細が OPEN のまま（報告は注文から12時間後、10・14・18・22時）
        var openFo = (o.fulfillmentOrders || []).filter(function (f) { return f.status === "OPEN" && f.skus.some(function (s) { return /^D\d{4}/i.test(s); }); });
        if (openFo.length && !o.shipped) {
          // 報告は注文から12時間後（毎時）。18時間を過ぎても報告されていなければ、保留か止まっている（2026-11-18 代表の指摘：ORDER4638 の保留に気づけなかった）
          var hrs = Math.floor(age * 24);
          if (hrs >= 24) add("report", "bad", o, "作り手さんへの注文の報告が、まだされていません（注文から" + hrs + "時間）。保留になっていないか、注文・発送報告のメールを見てください");
          else if (hrs >= 18) add("report", "warn", o, "作り手さんへの注文の報告が、まだされていません（注文から" + hrs + "時間）");
          else counts.waitReport++;
        }
        // 2・3. 作り手さんのエクセル
        makerIdsOf(o).filter(function (id) { return id !== "L0000"; }).forEach(function (id) {
          // 分けて発送した注文は「ORDER4629-2」のように後ろに番号が付く。1つの注文が何行かに分かれていることもあるので、全部の行を見る
          var rows = (rowsByMaker[id] || []).filter(function (v) { return String(v[5]).trim().replace(/-\d+$/, "") === o.name; });
          if (!rowsByMaker[id]) return;
          if (!rows.length) {
            if (!openFo.length && !o.shipped && age >= 1) add("confirm", "bad", o, "報告したことになっていますが、作り手さん（" + id + "）のエクセルに注文がありません");
            return;
          }
          var sts = rows.map(function (v) { return String(v[0] || "").trim(); });
          var st = sts.indexOf("未確認") !== -1 ? "未確認" : sts.indexOf("処理中") !== -1 ? "処理中" : sts[0];
          if (st === "未確認") unconfirmed = true;
          var sent = rows.filter(function (v) { return String(v[3] || "").trim(); });
          var shipDate = sent.length ? excelDate(sent[0][1]) : null, tracking = sent.length ? String(sent[0][3]).trim() : "";
          var notified = sent.length && sent.every(function (v) { return String(v[20] || "").trim(); }) ? "済" : "";
          if (st === "未確認" && !o.shipped) {
            if (age >= 5) add("confirm", "bad", o, "作り手さんが" + Math.floor(age) + "日たっても確認していません（未確認のまま）");
            else if (age >= 2) add("confirm", "warn", o, "作り手さんがまだ確認していません（" + Math.floor(age) + "日）");
          }
          if (tracking && !o.shipped && shipDate && daysSince(shipDate) >= 1) add("ship", "bad", o, "作り手さんは発送済み（追跡番号あり）なのに、Shopify に発送が登録されていません");
          else if (!tracking && !o.shipped && st !== "未確認") {
            if (age >= 14) add("ship", "bad", o, "注文から" + Math.floor(age) + "日たっても発送されていません");
            else if (age >= 10) add("ship", "warn", o, "注文から" + Math.floor(age) + "日、まだ発送されていません");
          }
          if (o.shipped && !notified && tracking && shipDate && daysSince(shipDate) >= 1) add("ship", "warn", o, "発送の登録は済みですが、エクセルの「発送通知済」が空です（お礼メールが抜けているかも）");
        });
        // 4. 支払いの確定：カードは7日、PayPal は29日、そのほかは約30日で確定できなくなる（Shopify Flow がカードは4日目に確定する）
        // 案件の段階（2026-11-18 データベース設計 第4段）：報告 → 作り手さんの確認 → 発送 → 支払いの確定 → 完了
        var stage = openFo.length && !o.shipped ? "作り手さんへ報告" : unconfirmed && !o.shipped ? "作り手さんの確認" : !o.shipped ? "発送" : o.financial === "AUTHORIZED" ? "支払いの確定" : "完了";
        orderStages.push({ order: o.name, stage: stage, createdAt: o.createdAt, makerIds: makerIdsOf(o) });
        if (o.financial === "AUTHORIZED") {
          var card = (o.gateways || []).some(function (g) { return /shopify_payments/i.test(g); });
          var limit = card ? 7 : (o.gateways || []).some(function (g) { return /paypal/i.test(g); }) ? 29 : 30;
          var left = limit - age;
          if (left <= 1) add("pay", "bad", o, "支払いを確定できる期限まで、あと1日もありません。管理画面で「支払いを確定する」を押してください");
          else if (left <= 2.5) add("pay", "warn", o, "支払いを確定できる期限が近づいています（あと" + Math.floor(left) + "日）");
        }
      });
      excelErr.forEach(function (id) { issues.push({ cat: "confirm", tone: "warn", order: "", maker: id, text: "作り手さん（" + id + "）のエクセルが読めませんでした" }); });
      var worst = function (cat) { var t = issues.filter(function (i) { return i.cat === cat; }).map(function (i) { return i.tone; }); return t.indexOf("bad") !== -1 ? "bad" : t.indexOf("warn") !== -1 ? "warn" : "ok"; };
      var n = function (cat) { return issues.filter(function (i) { return i.cat === cat; }).length; };
      var checks = [
        { key: "report", label: "注文の報告", tone: worst("report"), text: n("report") ? "報告されていない注文が " + n("report") + " 件" : (counts.waitReport ? "全部報告済み（これから報告：" + counts.waitReport + " 件）" : "全部報告済み") },
        { key: "confirm", label: "作り手さんの確認", tone: worst("confirm"), text: n("confirm") ? "確認されていない注文が " + n("confirm") + " 件" : "全部確認済み" },
        { key: "ship", label: "発送", tone: worst("ship"), text: (n("ship") ? "気をつけたい注文が " + n("ship") + " 件・" : "遅れなし・") + "発送待ち " + counts.unshipped + " 件" },
        { key: "pay", label: "支払いの確定", tone: worst("pay"), text: n("pay") ? "期限が近い注文が " + n("pay") + " 件" : "期限が近い注文はありません" }
      ];
      window.__app.setLiloStatus({ loaded: true, at: new Date(), checks: checks, issues: issues, total: orders.length, sales: await salesP });
      // 注文の案件をそろえるのと、報告が24時間以上止まった注文を代表あての仕事にするのは、Azure の台帳係（ledger.js）が15分ごとに行う
      // （2026-11-18。データベースへ書くのは1か所だけ。アプリを開いていなくても動く）。アプリは読むだけ
    } catch (e) {
      log("lilo status failed: " + e.message);
      window.__app.setLiloStatus({ loaded: false, error: e.message, sales: typeof salesP !== "undefined" ? await salesP : null });
    } finally { liloBusy = false; }
  }
  async function removeFromMakerExcel(order) {
    if (!order || !order.name) return { done: [], missing: [] };
    var ids = makerIdsOf(order);
    if (!ids.length) return { done: [], missing: ["SKU が分からない"] };
    var files = await makerExcelFiles();
    var done = [], missing = [];
    for (var i = 0; i < ids.length; i++) {
      var file = excelOf(files, ids[i]);
      if (!file) { missing.push(ids[i]); continue; }
      await putFile(EXCEL_QUEUE, ymd(new Date()) + "_キャンセル削除_" + ids[i] + "_" + order.name + "_" + fileStamp() + ".json",
        JSON.stringify({ fileId: file.id, orders: { delete: [order.name] } }), "application/json");
      done.push(ids[i]);
    }
    return { done: done, missing: missing };
  }

  // ---- 最終チェック（2026-11-09 代表の指定）----
  // 仕事が終わったら、アプリでやったことを本物で確かめ（Shopify の注文・共有エクセル・メールの送信の待ち行列）、
  // その事実と仕事の中身・履歴を Claude（Azure の verify）に読ませて、やり残しや食い違いがないかを見る。
  // 事実の ⚠️ はそれだけで「直すことあり」。⏳（フローがまだ処理していない）は、しばらくしてもう一度確かめる
  var VERIFY_ENDPOINT = "https://busilabo-work-chat.azurewebsites.net/api/verify";
  var MAKER_MAIL_DONE = "01JXBRTLV47WYQALKNTJBLQCCA6N6NSRAO";   // メール送信キュー/処理済（失敗したものは「失敗_」が付く）
  var CUSTOMER_SENT = "01JXBRTLQGMG5DQTASMRHJTNWIHFWWICSW";     // lilocle-reply/sent
  var CHECK_WAIT_MIN = 20;   // フローが処理するまで待つ時間（これを過ぎて残っていたら止まっている）
  async function folderFiles(folderId) {
    var out = await graph("/drives/" + LILO_DRIVE + "/items/" + folderId + "/children?$select=name,createdDateTime&$top=999");
    return out.value || [];
  }
  function minutesSince(iso) { var t = new Date(iso).getTime(); return isNaN(t) ? 0 : (Date.now() - t) / 60000; }
  // p = { taskNo, orderNo, cancelRecorded, cancelAt(ms) }
  async function checkFacts(p) {
    var facts = [], hard = [], wait = false;
    function ok(t) { facts.push("✅ " + t); }
    function ng(t) { facts.push("⚠️ " + t); hard.push(t); }
    function later(t) { facts.push("⏳ " + t); wait = true; }
    if (p.orderNo) {
      var hit = await shopifyOrder(p.orderNo, true);
      var o = hit && hit.order;
      if (!o) facts.push("（Shopify の注文 " + p.orderNo + " は読めませんでした：" + ((hit && hit.error) || "") + "）");
      else {
        if (p.cancelRecorded) {
          if (o.cancelledAt) ok("Shopify：" + o.name + " はキャンセルされています");
          else ng("Shopify：" + o.name + " はキャンセルされていません（アプリでは「キャンセルした」になっています）");
        } else ok("Shopify：" + o.name + " は" + (o.cancelledAt ? "キャンセル済み" : (o.shipped ? "発送済み" : "まだ発送前")) + "（支払い：" + o.financial + "）");
        // キャンセル済みなら、メーカー様との共有エクセルからも消えているはず
        if (o.cancelledAt) {
          var ids = makerIdsOf(o), files = ids.length ? await makerExcelFiles() : [];
          for (var i = 0; i < ids.length; i++) {
            var f = excelOf(files, ids[i]);
            if (!f) { ng("共有エクセル：" + ids[i] + " のエクセルが見つかりません（手で消したか確かめてください）"); continue; }
            var r = await graph("/drives/" + LILO_DRIVE + "/items/" + f.id + "/workbook/worksheets('" + encodeURIComponent("追跡番号記入") + "')/range(address='F1:F1500')?$select=values");
            var left = (r.values || []).some(function (row) { return String(row[0]).trim() === o.name; });
            var since = p.cancelAt ? (Date.now() - p.cancelAt) / 60000 : CHECK_WAIT_MIN + 1;
            if (!left) ok("共有エクセル（" + ids[i] + "）：" + o.name + " の行は消えています");
            else if (since < CHECK_WAIT_MIN) later("共有エクセル（" + ids[i] + "）：" + o.name + " の行を消すのを待っています");
            else ng("共有エクセル（" + ids[i] + "）：" + o.name + " の行がまだ残っています");
          }
        }
      }
    }
    if (p.taskNo) {
      // この仕事から送ったメール（メーカー様あて …_仕事管理_L-番号.bin／お客様あて reply-…-app-L番号.json）
      var mk = "_仕事管理_L-" + p.taskNo + ".bin", cu = "-app-L" + p.taskNo + ".json";
      var lists = await Promise.all([folderFiles(MAKER_MAIL_QUEUE), folderFiles(MAKER_MAIL_DONE), folderFiles(CUSTOMER_OUTBOX), folderFiles(CUSTOMER_SENT)]);
      var mine = function (a, s) { return a.filter(function (f) { return f.name.slice(-s.length) === s; }); };
      var waiting = mine(lists[0], mk).concat(mine(lists[2], cu));
      var failed = mine(lists[1], mk).filter(function (f) { return /^失敗_/.test(f.name); });
      var sent = mine(lists[1], mk).length - failed.length + mine(lists[3], cu).length;
      if (sent) ok("この仕事から送ったメール " + sent + " 通は、送信済みです");
      failed.forEach(function (f) { ng("メーカー様あてのメールが送れていません（" + f.name + "）"); });
      waiting.forEach(function (f) {
        if (minutesSince(f.createdDateTime) < CHECK_WAIT_MIN) later("メールの送信を待っています（" + f.name + "）");
        else ng("メールが送信の待ち行列に残ったままです（" + Math.round(minutesSince(f.createdDateTime)) + " 分。" + f.name + "）");
      });
    }
    return { facts: facts, hard: hard, wait: wait };
  }
  // req = { taskNo, orderNo, cancelRecorded, cancelAt, title, business, category, flow, content, history: [..] }
  // → { verdict: "ok"|"ng"|"wait", lines: [..], fix }
  async function finalCheck(req) {
    var f;
    try { f = await checkFacts(req); } catch (e) { f = { facts: ["（本物を確かめられませんでした：" + e.message + "）"], hard: [], wait: false }; }
    var ai = null;
    try { ai = await callApi(VERIFY_ENDPOINT, Object.assign({}, req, { facts: f.facts }), 60000); } catch (e) { log("verify failed: " + e.message); }
    var problems = f.hard.slice();
    if (ai) (ai.problems || []).forEach(function (t) { if (problems.indexOf(t) === -1) problems.push(t); });
    var verdict = problems.length || (ai && ai.ok === false) ? "ng" : (f.wait ? "wait" : "ok");
    var lines = f.facts.slice();
    if (ai) {
      (ai.problems || []).forEach(function (t) { lines.push("⚠️ " + t); });
      (ai.notes || []).forEach(function (t) { lines.push("💬 " + t); });
    } else lines.push("（Claude の確認はできませんでした。本物の確認だけです）");
    return { verdict: verdict, lines: lines, fix: (ai && ai.fix) || (f.hard[0] || "") };
  }
  // 🔍 済んでる？（2026-12-10 代表の指定）：終わっていない仕事が、本当はもう済んでいないかを確かめる。
  // 最終チェックの事実に、注文の商品ごとの発送・同じ注文あてに送ったメール（お礼・注文書など、ほかの道から送ったものも）を足して、verify の mode "already" で決める
  // → { done, unsure, reasons: [..], left, lines: [..] }
  function jstShort(iso) {
    var d = new Date(iso); if (isNaN(d)) return "";
    var j = new Date(d.getTime() + 9 * 3600000);
    return (j.getUTCMonth() + 1) + "/" + j.getUTCDate() + " " + j.getUTCHours() + ":" + String(j.getUTCMinutes()).padStart(2, "0");
  }
  async function doneCheck(req) {
    var facts = [];
    try { facts = (await checkFacts(req)).facts; } catch (e) { facts.push("（本物を確かめられませんでした：" + e.message + "）"); }
    if (req.orderNo) {
      try {
        var hit = await shopifyOrder(req.orderNo, true), o = hit && hit.order;
        if (o) {
          (o.items || []).forEach(function (i) {
            var st = o.cancelledAt ? "キャンセル済み" : (i.unshipped === 0 ? "発送済み" : (i.unshipped > 0 ? "まだ発送前" : "発送の状態は商品ごとには不明"));
            facts.push("Shopify の商品：" + i.title + (i.maker ? "（" + i.maker + "）" : "") + " … " + st);
          });
          if (o.tracking && o.tracking.length) facts.push("Shopify の追跡番号：" + o.tracking.map(function (t) { return (t.company || "") + " " + (t.number || ""); }).join("、"));
        }
      } catch (e) { facts.push("（Shopify の商品ごとの発送は読めませんでした：" + e.message + "）"); }
      try {
        var key = "ORDER" + req.orderNo;
        var lists = await Promise.all([folderFiles(MAKER_MAIL_DONE), folderFiles(MAKER_MAIL_QUEUE), folderFiles(CUSTOMER_SENT)]);
        var has = function (f) { return f.name.indexOf(key) !== -1 || f.name.indexOf(req.orderNo) !== -1; };
        lists[0].filter(has).forEach(function (f) { facts.push((/^失敗_/.test(f.name) ? "⚠️ 送れなかったメール：" : "送信済みのメール（lilocle@ から）：") + f.name + "（" + jstShort(f.createdDateTime) + "）"); });
        lists[1].filter(has).forEach(function (f) { facts.push("送信を待っているメール：" + f.name + "（" + jstShort(f.createdDateTime) + "）"); });
        lists[2].filter(has).forEach(function (f) { facts.push("お客様に送ったメール：" + f.name + "（" + jstShort(f.createdDateTime) + "）"); });
      } catch (e) { facts.push("（送ったメールは読めませんでした：" + e.message + "）"); }
    }
    (req.related || []).forEach(function (t) { facts.push(t); });
    // 送ったメールの本文（2026-12-11 代表の指定：返事の中身まで見て決める）
    var sm;
    try { sm = await sentMailsFor(req); } catch (e) { sm = { mails: [], notes: ["（送ったメールは読めませんでした：" + e.message + "）"], needAllow: false }; }
    sm.notes.forEach(function (t) { facts.push(t); });
    sm.mails.forEach(function (m) { facts.push("送ったメール：" + m.when + " " + m.box + " → " + m.to + "「" + m.subject + "」（本文は Claude が読みました）"); });
    var ai = await callApi(VERIFY_ENDPOINT, Object.assign({}, req, { mode: "already", facts: facts.slice(0, 30), mails: sm.mails }), 60000);
    if (!ai) throw new Error("Claude に確かめてもらえませんでした");
    var reasons = ai.reasons || [];
    var lines = reasons.map(function (t) { return "💬 " + t; });
    if (ai.left) lines.push("👉 " + ai.left);
    lines.push("―― 確かめた事実 ――");
    return { done: !!ai.done && !ai.unsure, unsure: !!ai.unsure, reasons: reasons, left: ai.left || "", lines: lines.concat(facts), needMailAllow: sm.needAllow };
  }

  // 送ったメールを読む許可（自分の Mail.Read と、共有のメールボックス lilocle@ などの Mail.Read.Shared）。
  // 許可の窓は、ボタンを押した直後に開かないとブラウザに止められるので、まだ許可がないときは「許可を出す」ボタンを出す
  var MAIL_READ_SCOPES = ["Mail.Read", "Mail.Read.Shared"];
  async function getMailReadToken(interactive) {
    if (interactive) return (await msalApp.acquireTokenPopup({ scopes: MAIL_READ_SCOPES, account: account })).accessToken;
    try { return (await msalApp.acquireTokenSilent({ scopes: MAIL_READ_SCOPES, account: account })).accessToken; } catch (e) { return null; }
  }
  // 仕事の中身の「返信先：相手（届いたメールボックス に届いたメール…）」から、そのメールボックスの送信済みを見る。
  // 相手あてのもの・注文番号が件名か本文にあるものを、新しい順に4通まで（本文は引用の前まで）
  async function sentMailsFor(req) {
    var out = { mails: [], notes: [], needAllow: false };
    var m = /返信先：\s*([^\s（(]+@[^\s（(]+)\s*[（(]\s*([^\s）)]+@[^\s）)]+)/.exec(req.content || "");
    var to = m ? m[1].toLowerCase() : "";
    var box = m ? m[2].toLowerCase() : (req.business === "LILOCLE運営" && req.orderNo ? "lilocle@lilocle.jp" : "");
    if (!box || (!to && !req.orderNo)) return out;
    var token = await getMailReadToken(false);
    if (!token) { out.needAllow = true; out.notes.push("（送ったメールの本文は、まだ読む許可がありません）"); return out; }
    var me = ((account && account.username) || "").toLowerCase();
    var since = new Date(Date.now() - 30 * 86400000).toISOString();
    var path = (box === me ? "/me" : "/users/" + encodeURIComponent(box)) + "/mailFolders('SentItems')/messages?$filter=" +
      encodeURIComponent("sentDateTime ge " + since) + "&$orderby=sentDateTime%20desc&$top=100&$select=subject,toRecipients,ccRecipients,sentDateTime,body";
    var res = await fetch("https://graph.microsoft.com/v1.0" + path, { headers: { "Authorization": "Bearer " + token, "Prefer": 'outlook.body-content-type="text"' } });
    if (!res.ok) { out.notes.push("（" + box + " の送ったメールは読めませんでした：" + (res.status === 403 || res.status === 404 ? "このメールボックスを見る権限がありません" : res.status) + "）"); return out; }
    var list = (await res.json()).value || [];
    var key = req.orderNo ? "ORDER" + req.orderNo : "";
    list.filter(function (x) {
      var rcpt = (x.toRecipients || []).concat(x.ccRecipients || []).map(function (r) { return ((r.emailAddress || {}).address || "").toLowerCase(); });
      var text = (x.subject || "") + "\n" + ((x.body || {}).content || "");
      return (to && rcpt.indexOf(to) !== -1) || (key && text.indexOf(key) !== -1);
    }).slice(0, 4).forEach(function (x) {
      var body = String((x.body || {}).content || "");
      // 引用（前のメール）から先は読まない
      var cut = body.search(/\n\s*(-{3,}\s*Original|From:|差出人:|\d{4}年\d{1,2}月\d{1,2}日.{0,40}[:：]\s*\n|>)/);
      if (cut > 0) body = body.slice(0, cut);
      out.mails.push({ when: jstShort(x.sentDateTime), box: box, to: (x.toRecipients || []).map(function (r) { return (r.emailAddress || {}).address; }).join(", "),
        subject: String(x.subject || "").slice(0, 120), body: body.replace(/\r/g, "").replace(/\n{3,}/g, "\n\n").trim().slice(0, 1500) });
    });
    if (!out.mails.length) out.notes.push(box + " から" + (to ? " " + to + " あて" : "") + (key ? "（" + key + "）" : "") + "に送ったメールは、30日の間に見つかりません");
    return out;
  }
  // 下書き：req = { kind, sender, instruction, text } か { kind, sender, revise: { draft, request }, text }
  async function composeDraft(req) {
    var out = await callApi(DRAFT_ENDPOINT, req, 90000);
    if (!out || !out.draft) throw new Error("下書きを作れませんでした");
    return out;
  }
  function htmlBody(text) {
    return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/https?:\/\/[^\s<]+/g, function (u) { return '<a href="' + u + '">' + u + "</a>"; })
      .split(/\n{2,}/).map(function (p) { return "<p>" + p.replace(/\n/g, "<br>") + "</p>"; }).join("");
  }
  function fileStamp() {
    var d = new Date();
    return ymd(d).replace(/-/g, "") + "-" + String(d.getHours()).padStart(2, "0") + String(d.getMinutes()).padStart(2, "0") + String(d.getSeconds()).padStart(2, "0");
  }
  async function putFile(folderId, name, text, type) {
    var token = await getToken();
    var res = await fetch("https://graph.microsoft.com/v1.0/drives/" + LILO_DRIVE + "/items/" + folderId + ":/" + encodeURIComponent(name) + ":/content?@microsoft.graph.conflictBehavior=fail", {
      method: "PUT", headers: { "Authorization": "Bearer " + token, "Content-Type": type }, body: text
    });
    if (!res.ok) throw new Error("送信の待ち行列に置けませんでした（" + res.status + "）");
    return res.json().catch(function () { return {}; });
  }
  // 自分のメールボックスから送る（staff@ でサインインしていれば staff@、代表なら busilabo@）。
  // Mail.Send は 2026-11-08 に組織として同意済み（代表の指定）。送ったメールは送信済みアイテムに入り、⑥送った返信に乗る
  var MAIL_SCOPES = ["Mail.Send"];
  async function getMailToken() {
    try {
      var r = await msalApp.acquireTokenSilent({ scopes: MAIL_SCOPES, account: account });
      return r.accessToken;
    } catch (e) {
      var r2 = await msalApp.acquireTokenPopup({ scopes: MAIL_SCOPES, account: account });
      return r2.accessToken;
    }
  }
  // SharePoint のファイル（共有リンク）を読んで、メールの添付にする（修理完了報告書の PDF など。2026-11-08）
  async function attachmentFrom(url) {
    var enc = "u!" + btoa(unescape(encodeURIComponent(url))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
    var item = await graph("/shares/" + enc + "/driveItem?$select=name,size");
    if (item.size > 3 * 1024 * 1024) throw new Error("添付のファイルが大きすぎます（3MB まで）");
    var token = await getToken();
    var res = await fetch("https://graph.microsoft.com/v1.0/shares/" + enc + "/driveItem/content", { headers: { "Authorization": "Bearer " + token } });
    if (!res.ok) throw new Error("添付のファイルを読めませんでした（" + res.status + "）");
    var buf = new Uint8Array(await res.arrayBuffer()), bin = "";
    for (var i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
    return { "@odata.type": "#microsoft.graph.fileAttachment", name: item.name, contentBytes: btoa(bin) };
  }
  // パソコンから選んだファイル（領収書の PDF など）。3MB まで（Graph の sendMail は1通4MBまでのため）
  var MAX_FILE = 3 * 1024 * 1024;
  function checkFiles(files) {
    files.forEach(function (f) { if (f.size > MAX_FILE) throw new Error("「" + f.name + "」が大きすぎます（1つ3MBまで）"); });
  }
  async function fileToAttachment(f) {
    var buf = new Uint8Array(await f.arrayBuffer()), bin = "";
    for (var i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
    return { "@odata.type": "#microsoft.graph.fileAttachment", name: f.name, contentBytes: btoa(bin) };
  }
  // contact@ から送るときは、先に SharePoint の lilocle-reply/attachments に置き、outbox の JSON に場所を書く。
  // Power Automate がそこから読んで添付する（2026-11-08 Cowork がフローを直し、テスト済み）
  var CUSTOMER_ATTACH = "01JXBRTLWXJFXJRDXRD5G3RGJBIOT4HDMN";
  var CUSTOMER_ATTACH_PATH = "/Shared Documents/案件管理キュー/lilocle-reply/attachments/";
  async function uploadAttachment(stamp, f) {
    var name = stamp + "_" + String(f.name).replace(/[\\\/:*?"<>|#%]/g, "_");
    var token = await getToken();
    var res = await fetch("https://graph.microsoft.com/v1.0/drives/" + LILO_DRIVE + "/items/" + CUSTOMER_ATTACH + ":/" + encodeURIComponent(name) + ":/content?@microsoft.graph.conflictBehavior=rename", {
      method: "PUT", headers: { "Authorization": "Bearer " + token, "Content-Type": f.type || "application/octet-stream" }, body: f
    });
    if (!res.ok) throw new Error("添付のファイルを置けませんでした（" + res.status + "）");
    var item = await res.json().catch(function () { return {}; });
    return { name: f.name, path: CUSTOMER_ATTACH_PATH + (item.name || name) };
  }
  async function sendFromMe(to, subject, body, attachUrl, files) {
    var token = await getMailToken();
    var message = { subject: subject, body: { contentType: "Text", content: body }, toRecipients: [{ emailAddress: { address: to } }] };
    var atts = [];
    if (attachUrl) atts.push(await attachmentFrom(attachUrl));
    for (var i = 0; i < (files || []).length; i++) atts.push(await fileToAttachment(files[i]));
    if (atts.length) message.attachments = atts;
    var res = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
      method: "POST", headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" },
      body: JSON.stringify({ message: message, saveToSentItems: true })
    });
    if (!res.ok) throw new Error("送れませんでした（" + res.status + " " + (await res.text().catch(function () { return ""; })).slice(0, 120) + "）");
    return {};
  }
  // mail = { route: "maker"|"customer"|"self", to, subject, body, taskNo, staff }
  async function sendMail(mail) {
    var to = String(mail.to || "").trim();
    if (!/^[\w.+-]+@[\w-]+(\.[\w-]+)+$/.test(to)) throw new Error("宛先のメールアドレスが正しくありません");
    if (!String(mail.subject || "").trim() || !String(mail.body || "").trim()) throw new Error("件名と本文を入れてください");
    var files = Array.prototype.slice.call(mail.files || []);
    checkFiles(files);
    if (mail.route === "self") return sendFromMe(to, mail.subject, mail.body, mail.attachUrl, files);
    if (mail.attachUrl) throw new Error("この送り元からは添付を送れません（添付は本人のメールボックスからだけ）");
    var stamp = fileStamp();
    if (mail.route === "maker") {
      if (files.length) throw new Error("lilocle@（メーカー様あて）からは添付を送れません");
      // .json やテキストで置くとフローが読めない（base64ToString が Null。2026-11-06）。中身はそのままの JSON で、拡張子を .bin にする
      return putFile(MAKER_MAIL_QUEUE, stamp + "_仕事管理_L-" + (mail.taskNo || "") + ".bin",
        JSON.stringify({ to: to, subject: mail.subject, body: htmlBody(mail.body) }), "application/octet-stream");
    }
    var job = {
      type: "lilocleReply", id: stamp + "-L" + (mail.taskNo || ""), status: "queued", isTest: false,
      kind: "app", source: "仕事管理アプリ", category: mail.category || "お客様対応",
      to: to, bcc: "busilabo@busilabo.com", subject: mail.subject, body: mail.body,
      approvedAt: new Date().toISOString(), approvedBy: (mail.staff || "スタッフ") + "（仕事管理アプリで確認して送信）"
    };
    // 2026-11-20：contact@ の送信フロー（Power Automate）が添付を base64 の文字のまま付け、お客様が PDF を開けなかった。
    // 同じ日に Cowork がフローを直し（ContentBytes に body(...) をそのまま）、busilabo@ あての試しで 190,817 バイト（元 190,553）で届くのを確かめた
    if (files.length) {
      job.attachments = [];
      for (var i = 0; i < files.length; i++) job.attachments.push(await uploadAttachment(stamp, files[i]));
    }
    return putFile(CUSTOMER_OUTBOX, "reply-" + stamp + "-app-L" + (mail.taskNo || "") + ".json", JSON.stringify(job), "application/json");
  }
  // 領収書の PDF を作る（Azure の台帳係。全社共有の 領収書_雛形.xlsx → PDF。2026-11-20）
  var LEDGER_ENDPOINT = "https://busilabo-work-chat.azurewebsites.net/api/ledger";
  function makeReceipt(req) { return callApi(LEDGER_ENDPOINT, Object.assign({ what: "receipt" }, req), 180000); }
  // メーカー様の請求書（2026-11-24）：照らし合わせ・保存と印刷は Azure。PDF を選んだときは 案件管理キュー/invoices に置いてから渡す
  function invoiceCheck(req) { return callApi(LEDGER_ENDPOINT, Object.assign({ what: "invoice-check" }, req), 280000); }
  function invoiceKeep(req) { return callApi(LEDGER_ENDPOINT, Object.assign({ what: "invoice-keep" }, req), 120000); }
  async function invoiceUpload(taskNo, file) {
    if (!/\.pdf$/i.test(file.name || "") && file.type !== "application/pdf") throw new Error("PDF を選んでください");
    var token = await getToken();
    var res = await fetch("https://graph.microsoft.com/v1.0/drives/" + LILO_DRIVE + "/root:/" + encodeURIComponent("案件管理キュー") + "/invoices/" + encodeURIComponent("upload-" + taskNo + ".pdf") + ":/content", {
      method: "PUT", headers: { "Authorization": "Bearer " + token, "Content-Type": "application/pdf" }, body: file
    });
    if (!res.ok) throw new Error("PDF を置けませんでした（" + res.status + "）");
    return (await res.json()).id;
  }
  // SharePoint のファイルを、送るときの添付（File）にする
  async function driveFile(id, name) {
    var token = await getToken();
    var res = await fetch("https://graph.microsoft.com/v1.0/drives/" + LILO_DRIVE + "/items/" + id + "/content", { headers: { "Authorization": "Bearer " + token } });
    if (!res.ok) throw new Error("ファイルを読めませんでした（" + res.status + "）");
    var blob = await res.blob();
    return new File([blob], name, { type: "application/pdf" });
  }
  window.__act = { receipt: makeReceipt, invoiceCheck: invoiceCheck, invoiceKeep: invoiceKeep, invoiceUpload: invoiceUpload, driveFile: driveFile, order: shopifyOrder, orderCached: function (n) { return orderCache[n] || null; }, cancel: shopifyCancel, taikai: shopifyTaikai, finalCheck: finalCheck, draft: composeDraft, send: sendMail, cancelSteps: function () { return STEPS.liloCancel.slice(); }, isCancelRequest: function (t) { return isCancelRequest(t, ""); },
    me: function () { return (account && account.username) || ""; },
    // 仕事の流れ（index.html の FLOWS）が、前の作りの手順を見分けるのに使う
    steps: function () { return STEPS; },
    // 仕事の種類を AI が候補から1つ選ぶ（classify の mode: "flow"）
    classifyFlow: function (content, options) { return callApi(CLASSIFY_ENDPOINT, { mode: "flow", content: content, options: options }, 40000); } };
  window.__act.columnPage = columnPage;
  window.__act.doneCheck = doneCheck;
  window.__act.mailReadAllow = function () { return getMailReadToken(true); };

  // コラムの確認（2026-12-10 代表の指定：押したらコラムが見られるように）
  // アップロード用\_差分_YYYYMMDD\public_html\column\ のページを読み、写真（images\）を埋め込んだ1枚の HTML にして返す
  var UPLOAD_PATH = ["General", "ビジラボ共有(全社)", "公式サイト資料", "アップロード用"];
  async function driveBytes(id) {
    var token = await getToken();
    var res = await fetch("https://graph.microsoft.com/v1.0/drives/" + QUEUE_DRIVE_ID + "/items/" + id + "/content", { headers: { "Authorization": "Bearer " + token } });
    if (!res.ok) throw new Error("ファイルを読めませんでした（" + res.status + "）");
    return res.blob();
  }
  function blobToDataUrl(blob) {
    return new Promise(function (ok, ng) { var r = new FileReader(); r.onload = function () { ok(r.result); }; r.onerror = ng; r.readAsDataURL(blob); });
  }
  async function columnPage(folder) {
    var base = UPLOAD_PATH.concat([folder, "public_html", "column"]).map(encodeURIComponent).join("/");
    var list;
    try { list = await graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + base + ":/children?$select=id,name,lastModifiedDateTime,folder&$top=200"); }
    catch (e) { throw new Error("フォルダ「" + folder + "\\public_html\\column」が見つかりません"); }
    var items = list.value || [];
    var pages = items.filter(function (x) { return !x.folder && /\.html?$/i.test(x.name) && x.name.toLowerCase() !== "index.html"; })
      .sort(function (a, b) { return (b.lastModifiedDateTime || "").localeCompare(a.lastModifiedDateTime || ""); });
    if (!pages.length) throw new Error("フォルダ「" + folder + "」にコラムのページ（HTML）がありません");
    var buf = await (await driveBytes(pages[0].id)).arrayBuffer();
    var html = new TextDecoder("utf-8").decode(buf);
    var imgDir = items.filter(function (x) { return x.folder && x.name === "images"; })[0];
    if (imgDir) {
      var il = await graph("/drives/" + QUEUE_DRIVE_ID + "/items/" + imgDir.id + "/children?$select=id,name&$top=200");
      var ids = {};
      (il.value || []).forEach(function (x) { ids[x.name] = x.id; });
      var re = /(["'(])(?:\.\/)?images\/([^"')\s?#]+)/g, m, want = {};
      while ((m = re.exec(html))) { var n = decodeURIComponent(m[2]); if (ids[n]) want[n] = ids[n]; }
      var urls = {};
      await Promise.all(Object.keys(want).map(async function (n) { urls[n] = await blobToDataUrl(await driveBytes(want[n])); }));
      html = html.replace(re, function (all, q, raw) { var n = decodeURIComponent(raw); return urls[n] ? q + urls[n] : all; });
    }
    // 写真以外（サイト共通のCSSなど）は公開中のサイトから読む
    var baseTag = '<base href="https://www.busilabo.com/column/">';
    html = /<head[^>]*>/i.test(html) ? html.replace(/<head[^>]*>/i, function (h) { return h + baseTag; }) : baseTag + html;
    return { name: pages[0].name, html: html, others: pages.length - 1 };
  }

  function stepsText(steps) {
    if (!steps || !steps.length) return "";
    return "\n\n【手順】\n" + steps.map(function (s, i) { return (i + 1) + ". " + s; }).join("\n");
  }

  function stampNow() {
    var now = new Date();
    return (now.getMonth() + 1) + "/" + String(now.getDate()).padStart(2, "0") + " " + String(now.getHours()).padStart(2, "0") + ":" + String(now.getMinutes()).padStart(2, "0");
  }

  async function moveToProcessed(file, label) {
    var dest = { path: "/drives/" + QUEUE_DRIVE_ID + "/root:/" + QUEUE_PROCESSED_FOLDER };
    try {
      await graph("/drives/" + QUEUE_DRIVE_ID + "/items/" + file.id, { method: "PATCH", body: { parentReference: dest } });
      return true;
    } catch (e) {
      // 処理済みに同じ名前のファイルがあると移せず、取り込み口に残って何度も取り込まれる（2026-10-19：確認結果が1分ごとに書き込まれ続けた）。
      // そのときは名前の後ろに日時を付けて移す
      if (/-> 409 |nameAlreadyExists/i.test(e.message || "")) {
        try {
          var stamped = String(file.name).replace(/(\.json)?$/, "-" + Date.now() + "$1");
          await graph("/drives/" + QUEUE_DRIVE_ID + "/items/" + file.id, { method: "PATCH", body: { parentReference: dest, name: stamped } });
          return true;
        } catch (e2) { log(label + " move failed (" + file.name + "): " + e2.message); return false; }
      }
      log(label + " move failed (" + file.name + "): " + e.message);
      return false;
    }
  }

  function taskCards() { return Array.prototype.slice.call(document.querySelectorAll('.card[data-kind="task"]')); }
  function taskKeyOf(card) { var el = getRoleEl(card, "teamsMessageId"); return el ? el.value : ""; }
  function isOpenTask(card) {
    if (card.hasAttribute("data-deleted")) return false;
    var st = getRoleEl(card, "status");
    return !st || st.textContent.trim() !== "完了";
  }

  // 同じ目印の仕事がすでにあるか。画面に無くても、別のパソコンが入れたばかりのことがあるので SharePoint にも聞く
  async function remoteTaskExists(key) {
    try {
      var filter = "fields/TeamsMessageId eq '" + key.replace(/'/g, "''") + "'";
      var res = await graph("/sites/" + siteId + "/lists/" + listIds.task + "/items?$expand=fields($select=TeamsMessageId)&$top=1&$filter=" + encodeURIComponent(filter), {
        headers: { "Prefer": "HonorNonIndexedQueriesWarningMayFailRandomly" }
      });
      return !!(res && res.value && res.value.length);
    } catch (e) { log("task lookup failed: " + e.message); return false; }
  }


  // ---- 取引先と案件（2026-11-18 データベース設計 第1・2段）----
  // 新しく入る仕事・やり取りに、取引先番号（C-0001）と案件番号（ORDER4638 など）を自動で付ける。
  // 見分け方：注文番号（ORDER〇〇〇〇）→ 案件／作り手さんの番号（D0027）・メールのドメイン → 取引先。分からなければ空のまま（後で人が結ぶ）
  var PARTNER_LIST = "取引先", DEAL_LIST = "案件";
  var dbRef = { loaded: false, at: 0, partnerListId: null, dealListId: null, partners: [], deals: [], karteListId: null, promiseListId: null, kartes: [], promises: [] };
  async function loadDbRef(force) {
    if (!siteId) return dbRef;
    if (dbRef.loaded && !force && Date.now() - dbRef.at < 10 * 60 * 1000) return dbRef;
    try {
      if (!dbRef.partnerListId) dbRef.partnerListId = await findListId(PARTNER_LIST);
      if (!dbRef.dealListId) dbRef.dealListId = await findListId(DEAL_LIST);
      if (dbRef.partnerListId) dbRef.partners = await readAll(dbRef.partnerListId, "Title,PartnerId,Roles,Businesses,Domains,ExternalIds,PartnerStatus,Deleted");
      if (dbRef.dealListId) dbRef.deals = await readAll(dbRef.dealListId, "Title,DealId,Business,DealType,PartnerIds,Stage,NextAction,NextDue,Owner,BlockedReason,Memo,Link,StartedAt,Deleted");
      // データベースAI社員のまとめ（案件カルテ・約束）。案件の画面に「いまの状況」「お待たせ」を出す（2026-11-20 データベース案 第3段）
      try {
        if (!dbRef.karteListId) dbRef.karteListId = await findListId("カルテ");
        if (!dbRef.promiseListId) dbRef.promiseListId = await findListId("約束");
        if (dbRef.karteListId) dbRef.kartes = (await readAll(dbRef.karteListId, "KarteKey,Kind,DealId,PartnerId,Signal,NowText,Waiting,LastContact,NextStep,Concerns,UpdatedAt,Deleted")).filter(function (k) { return !k.Deleted; });
        if (dbRef.promiseListId) dbRef.promises = (await readAll(dbRef.promiseListId, "DealId,PartnerId,FromParty,ToParty,What,DueText,Due,PromiseStatus,TaskId,Deleted")).filter(function (p) { return !p.Deleted && p.PromiseStatus === "まだ"; });
      } catch (e) { log("karte load failed: " + e.message); }
      dbRef.loaded = true; dbRef.at = Date.now();
    } catch (e) { log("db ref load failed: " + e.message); }
    return dbRef;
  }
  function partnerByDomain(addr) {
    var dm = String(addr || "").toLowerCase().split("@")[1] || "";
    if (!dm) return null;
    return dbRef.partners.filter(function (p) {
      var al = String(addr || "").toLowerCase();   // Gmail などはアドレスそのもので見分ける（2026-11-18）
      return String(p.Domains || "").toLowerCase().split(/[、,\s]+/).filter(Boolean).some(function (d) { return d.indexOf("@") !== -1 ? al === d : dm === d || dm.slice(-(d.length + 1)) === "." + d; });
    })[0] || null;
  }
  function partnerByExternal(id) {
    return dbRef.partners.filter(function (p) { return String(p.ExternalIds || "").split(/[、,\s]+/).indexOf(id) !== -1; })[0] || null;
  }
  // 文から番号を見つける。text：仕事の名前と中身・やり取りの件名と要約など
  function guessLinks(text) {
    text = String(text || "");
    var out = { DealId: "", PartnerId: "" };
    var om = /ORDER\s*0*(\d{3,})/i.exec(text);
    if (om) {
      out.DealId = "ORDER" + om[1];
      var d = dbRef.deals.filter(function (x) { return x.DealId === out.DealId; })[0];
      if (d && d.PartnerIds) out.PartnerId = String(d.PartnerIds).split(/[、,\s]+/)[0];
    }
    if (!out.PartnerId) {
      var mm = /\b(D\d{4})\b/.exec(text);
      var p = mm ? partnerByExternal(mm[1]) : null;
      if (!p) {
        var addrs = text.match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g) || [];
        for (var i = 0; i < addrs.length && !p; i++) if (!/@(busilabo\.com|lilocle\.jp)$/i.test(addrs[i])) p = partnerByDomain(addrs[i]);
      }
      if (p) out.PartnerId = p.PartnerId;
    }
    return out;
  }
  async function linkFields(fields, text) {
    if (fields.DealId && fields.PartnerId) return fields;
    await loadDbRef();
    var g = guessLinks(text);
    if (!fields.DealId && g.DealId) fields.DealId = g.DealId;
    if (!fields.PartnerId && g.PartnerId) fields.PartnerId = g.PartnerId;
    return fields;
  }
  // 注文番号の案件がまだ無ければ作る（LILOCLE の注文の仕事が初めて入ったとき）。次にやることは、その仕事の名前
  async function ensureDeal(dealId, fields) {
    if (!dealId || !/^ORDER\d+$/.test(dealId)) return;
    await loadDbRef();
    if (!dbRef.dealListId || dbRef.deals.some(function (x) { return x.DealId === dealId; })) return;
    var row = { Title: dealId, DealId: dealId, Business: "LILOCLE運営", DealType: "注文", PartnerIds: fields.PartnerId || "", Stage: "対応中",
      NextAction: String(fields.Title || "").slice(0, 120), Owner: fields.Owner && fields.Owner !== "未定" ? fields.Owner : "", StartedAt: new Date().toISOString(), Deleted: false };
    try {
      var made = await graph("/sites/" + siteId + "/lists/" + dbRef.dealListId + "/items", { method: "POST", body: { fields: row } });
      dbRef.deals.push(Object.assign({ id: made.id }, row));
    } catch (e) { log("deal create failed (" + dealId + "): " + e.message); }
  }
  function pushDeals() { if (window.__app && window.__app.setDeals) window.__app.setDeals({ loaded: dbRef.loaded, partners: dbRef.partners, deals: dbRef.deals, kartes: dbRef.kartes, promises: dbRef.promises }); }
  async function refreshDeals() { await loadDbRef(true); pushDeals(); }
  // 案件の行を書き換える（段階・次にやること・期限など）。画面の「保存」から
  async function updateDeal(itemId, fields) {
    await loadDbRef();
    if (!dbRef.dealListId) throw new Error("案件の表が見つかりません");
    await graph("/sites/" + siteId + "/lists/" + dbRef.dealListId + "/items/" + itemId + "/fields", { method: "PATCH", body: fields });
    var d = dbRef.deals.filter(function (x) { return String(x.id) === String(itemId); })[0];
    if (d) Object.assign(d, fields);
    pushDeals();
  }
  // LILOCLE：Shopify のまだ終わっていない注文を、案件の段階にそろえる。無い注文は作る。変わったときだけ書く。
  // 一覧から消えた注文（発送・支払いまで済んだ）は完了にする
  var ORDER_NEXT = { "作り手さんへ報告": ["作り手さんへ注文を報告する", 1], "作り手さんの確認": ["作り手さんの確認を待つ（エクセル）", 2], "発送": ["発送を待つ（追跡番号）", 10], "支払いの確定": ["支払いを確定する", 5], "完了": ["", 0] };
  async function syncOrderDeals(list, issues) {
    await loadDbRef();
    if (!dbRef.dealListId) return;
    var changed = false, seen = {};
    for (var i = 0; i < list.length; i++) {
      var o = list[i]; seen[o.order] = true;
      var nx = ORDER_NEXT[o.stage] || ["", 0];
      var due = nx[1] ? new Date(new Date(o.createdAt).getTime() + nx[1] * 86400000).toISOString() : null;
      var bad = (issues || []).filter(function (x) { return x.order === o.order && x.tone === "bad"; })[0];
      var pids = o.makerIds.map(function (id) { var p = id === "L0000" ? null : partnerByExternal(id); return p ? p.PartnerId : ""; }).filter(Boolean).join("、");
      var d = dbRef.deals.filter(function (x) { return x.DealId === o.order; })[0];
      var want = { Stage: o.stage, NextAction: nx[0], BlockedReason: bad ? bad.text.slice(0, 200) : "" };
      if (due) want.NextDue = due;
      if (!d) {
        var row = Object.assign({ Title: o.order, DealId: o.order, Business: "LILOCLE運営", DealType: "注文", PartnerIds: pids, StartedAt: o.createdAt, Deleted: false }, want);
        try { var made = await graph("/sites/" + siteId + "/lists/" + dbRef.dealListId + "/items", { method: "POST", body: { fields: row } }); dbRef.deals.push(Object.assign({ id: made.id }, row)); changed = true; }
        catch (e) { log("deal create failed (" + o.order + "): " + e.message); }
        continue;
      }
      // 人が完了・取り消しにした案件は、Shopify の注文がまだ開いていても開き直さない（2026-12-11 案件の札の「✅ 完了」）
      if (d.Stage === "完了" || d.Stage === "取り消し") continue;
      var diff = {};
      if (d.Stage !== want.Stage) diff.Stage = want.Stage;
      if ((d.NextAction || "") !== want.NextAction && !d.Owner) diff.NextAction = want.NextAction;   // 人が書いた次にやること（担当あり）は残す
      if ((d.BlockedReason || "") !== want.BlockedReason && !(d.BlockedReason && !bad && /問い合わせ|保留/.test(d.BlockedReason))) diff.BlockedReason = want.BlockedReason;
      if (want.NextDue && String(d.NextDue || "").slice(0, 10) !== want.NextDue.slice(0, 10) && !d.Owner) diff.NextDue = want.NextDue;
      if (!d.PartnerIds && pids) diff.PartnerIds = pids;
      if (Object.keys(diff).length) {
        try { await graph("/sites/" + siteId + "/lists/" + dbRef.dealListId + "/items/" + d.id + "/fields", { method: "PATCH", body: diff }); Object.assign(d, diff); changed = true; }
        catch (e) { log("deal update failed (" + o.order + "): " + e.message); }
      }
    }
    // 一覧から消えた注文 → 完了（取り消し・完了のものはそのまま）
    var gone = dbRef.deals.filter(function (x) { return x.DealType === "注文" && /^ORDER\d+$/.test(x.DealId || "") && !seen[x.DealId] && x.Stage !== "完了" && x.Stage !== "取り消し"; });
    for (var j = 0; j < gone.length; j++) {
      var g = gone[j], fin = { Stage: "完了", ClosedAt: new Date().toISOString(), NextAction: "", BlockedReason: "" };
      try { await graph("/sites/" + siteId + "/lists/" + dbRef.dealListId + "/items/" + g.id + "/fields", { method: "PATCH", body: fin }); Object.assign(g, fin); changed = true; }
      catch (e) { log("deal close failed (" + g.DealId + "): " + e.message); }
    }
    if (changed) pushDeals();
  }
  // 台帳係が動いているか：いまの台帳（15分ごとに書く）の新しさと、取り込み口に残っているいちばん古いもの（送った返信 sent- は24時間待つので除く）
  async function checkLedgerHealth() {
    var sum = await graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + encodeURIComponent("データベース") + "/" + encodeURIComponent("いまの台帳.json") + "?$select=lastModifiedDateTime");
    var q = await graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + QUEUE_FOLDER.split("/").map(encodeURIComponent).join("/") + ":/children?$select=name,createdDateTime&$top=300");
    var waiting = (q.value || []).filter(function (x) { return /\.json$/i.test(x.name) && !/^sent-|^verify-request/.test(x.name); });
    var oldest = waiting.reduce(function (m, x) { return Math.max(m, Date.now() - new Date(x.createdDateTime).getTime()); }, 0);
    var st = { checkedAt: Date.now(), summaryMin: Math.round((Date.now() - new Date(sum.lastModifiedDateTime).getTime()) / 60000), oldestMin: Math.round(oldest / 60000), waiting: waiting.length };
    if (window.__app && window.__app.setLedgerHealth) window.__app.setLedgerHealth(st);
    // マネージャーの見回り（1時間ごと。データベース/マネージャーの見回り.json）も一緒に読む
    try {
      var mg = await graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + encodeURIComponent("データベース") + "/" + encodeURIComponent("マネージャーの見回り.json") + ":/content");
      if (typeof mg === "string") mg = JSON.parse(mg);
      if (window.__app && window.__app.setManagerReport) window.__app.setManagerReport(mg);
    } catch (e) { /* まだ一度も見回っていない */ }
    return st;
  }
  window.__db = { load: loadDbRef, health: checkLedgerHealth, ref: function () { return dbRef; }, guess: guessLinks, refresh: refreshDeals, updateDeal: updateDeal };

  async function createTaskItem(fields, historyAction, historyMemo) {
    if (!listIds.task) return null;
    // 取引先番号・案件番号を自動で付ける（列がまだ無ければ keepExistingColumns が外す）
    try { await linkFields(fields, [fields.Title, fields.Content, fields.Requester, fields.TeamsMessageId].join("\n")); } catch (e) { log("link failed: " + e.message); }
    if (fields.DealId) { try { await ensureDeal(fields.DealId, fields); } catch (e) { log("ensure deal failed: " + e.message); } }
    fields = keepExistingColumns("task", Object.assign({
      Status: "未着手",
      Priority: "中",
      Owner: "未定",
      Category: "未分類",
      History: JSON.stringify([{ time: stampNow(), action: historyAction, status: "未着手", tone: "neutral", due: "", memo: historyMemo || "", by: (window.__app && window.__app.whoAmI && window.__app.whoAmI()) || "画面" }]),
      Deleted: false
    }, fields));
    var created;
    try {
      created = await graph("/sites/" + siteId + "/lists/" + listIds.task + "/items", { method: "POST", body: { fields: fields } });
    } catch (e) { log("task create failed: " + e.message); return null; }
    applying = true;
    var card = buildCardFromItem("task", { id: created.id, fields: fields });
    var list = document.querySelector('[data-list="task"]');
    if (card && list) list.appendChild(card);
    applying = false;
    window.__app.applyAll();
    return card;
  }

  // 目印の仕事が一度も入っていなければ入れる（完了・削除済みも「入っていた」とみなす）
  async function createTaskOnce(key, fields, historyAction, historyMemo) {
    if (!key || !listIds.task) return null;
    if (taskCards().some(function (c) { return taskKeyOf(c) === key; })) return null;
    if (await remoteTaskExists(key)) return null;
    fields.TeamsMessageId = key;
    return createTaskItem(fields, historyAction, historyMemo);
  }

  function addNote(card, action, memo) {
    if (!window.__app || !window.__app.addHistoryEntry) return;
    window.__app.addHistoryEntry(card, "task", action, (getRoleEl(card, "status") || {}).textContent || "", null, memo);
    scheduleSave(card);
    window.__app.applyAll();
  }

  // ---- メールからの依頼 ----
  // Power Automate のメール記録フローが、仕事にするメールを mailTask としてキューに置く（docs/案件管理アプリ/Power Automate メール記録フロー.md）。
  // 新しい件なら仕事一覧に「次の走者募集」として登録し、同じ件の返信（RE:）なら元の仕事の履歴に足す（仕事が増え続けないように）。
  // どんな仕事にするか（手順・期限・代表あてか）は mailProfile で決める。どれにも当たらないメールは記録だけで、仕事にしない。
  // 「honorific・mailThreadKey・nextWorkday・WATAHAN・WATAHAN_NAGOYA・DEFECT_WORD・ORDER_SUBJECT・ORDER_QTY・PAYMENT_WORD・OWN_SENDER・TEST_WORD・NOT_WORK_SUBJECT・NOT_WORK_SENDER・NOT_WORK_DROP・LILO_MAKER_AT_CONTACT」は rules.js（アプリと Azure の台帳係が同じ決まりを使う。2026-11-18）
  var honorific = window.BusilaboRules.honorific;
  var mailThreadKey = window.BusilaboRules.mailThreadKey;
  var nextWorkday = window.BusilaboRules.nextWorkday;
  var WATAHAN = window.BusilaboRules.WATAHAN;
  var WATAHAN_NAGOYA = window.BusilaboRules.WATAHAN_NAGOYA;
  var DEFECT_WORD = window.BusilaboRules.DEFECT_WORD;
  var ORDER_SUBJECT = window.BusilaboRules.ORDER_SUBJECT;
  var ORDER_QTY = window.BusilaboRules.ORDER_QTY;
  var PAYMENT_WORD = window.BusilaboRules.PAYMENT_WORD;
  var OWN_SENDER = window.BusilaboRules.OWN_SENDER;
  var TEST_WORD = window.BusilaboRules.TEST_WORD;
  var NOT_WORK_SUBJECT = window.BusilaboRules.NOT_WORK_SUBJECT;
  var NOT_WORK_SENDER = window.BusilaboRules.NOT_WORK_SENDER;
  var NOT_WORK_DROP = window.BusilaboRules.NOT_WORK_DROP;
  var LILO_MAKER_AT_CONTACT = window.BusilaboRules.LILO_MAKER_AT_CONTACT;
  var MERGED_DROP = "同じ件の仕事にまとめた";
  var QUIET_DAYS = 3;
  // 定時報告で最後に指摘された（要対応・再び指摘）のが何日前か。分からなければ 0（片付けない）
  function lastReportedDaysAgo(card) {
    var entries = card.querySelectorAll("[data-history] .history-entry");
    for (var i = 0; i < entries.length; i++) {
      var a = ((entries[i].querySelector(".history-action") || {}).textContent || "").trim();
      if (a !== "定時報告で要対応" && a !== "定時報告で再び指摘") continue;
      var d = historyTime((entries[i].querySelector(".history-time") || {}).textContent);
      return d ? (Date.now() - d.getTime()) / 86400000 : 0;
    }
    return 0;
  }

  // 「TAIKAI_WORD・isTaikai・CANCEL_WORD・CANCEL_NOT・isCancelRequest・mailProfile・TASK_TAG」は rules.js（アプリと Azure の台帳係が同じ決まりを使う。2026-11-18）
  var TAIKAI_WORD = window.BusilaboRules.TAIKAI_WORD;
  var isTaikai = window.BusilaboRules.isTaikai;
  var CANCEL_WORD = window.BusilaboRules.CANCEL_WORD;
  var CANCEL_NOT = window.BusilaboRules.CANCEL_NOT;
  var isCancelRequest = window.BusilaboRules.isCancelRequest;
  var mailProfile = window.BusilaboRules.mailProfile;
  var TASK_TAG = window.BusilaboRules.TASK_TAG;

  // 「SHOPIFY_FORM_SUBJECT・SHOPIFY_FORM_INTRO・SHOPIFY_FORM_LABEL・SHOPIFY_FORM_ALIAS・SHOPIFY_FORM_END・shopifyFormMail・LILO_PURPOSES・liloOrderNo・liloSubjectShort」は rules.js（アプリと Azure の台帳係が同じ決まりを使う。2026-11-18）
  var SHOPIFY_FORM_SUBJECT = window.BusilaboRules.SHOPIFY_FORM_SUBJECT;
  var SHOPIFY_FORM_INTRO = window.BusilaboRules.SHOPIFY_FORM_INTRO;
  var SHOPIFY_FORM_LABEL = window.BusilaboRules.SHOPIFY_FORM_LABEL;
  var SHOPIFY_FORM_ALIAS = window.BusilaboRules.SHOPIFY_FORM_ALIAS;
  var SHOPIFY_FORM_END = window.BusilaboRules.SHOPIFY_FORM_END;
  var shopifyFormMail = window.BusilaboRules.shopifyFormMail;
  var LILO_PURPOSES = window.BusilaboRules.LILO_PURPOSES;
  var liloOrderNo = window.BusilaboRules.liloOrderNo;
  var liloSubjectShort = window.BusilaboRules.liloSubjectShort;
  async function liloCustomerTitle(name, subject, text) {
    var purpose = "";
    try {
      var r = await callApi(CLASSIFY_ENDPOINT, { mode: "flow", content: "件名：" + subject + "\n" + String(text || "").slice(0, 3000), options: LILO_PURPOSES }, 40000);
      var hit = LILO_PURPOSES.filter(function (p) { return p.id === (r && r.id); })[0];
      if (hit && hit.id !== "other") purpose = hit.label;
    } catch (e) { log("lilo purpose failed: " + e.message); }
    if (!purpose) purpose = isCancelRequest(String(text || ""), subject) ? "キャンセルしたい" : liloSubjectShort(subject);
    var order = liloOrderNo(subject + " " + text);
    var who = String(name || "").replace(/(様|さん|殿)$/, "").trim();
    return "LILOCLEお客様：" + (who ? who.slice(0, 16) + "様｜" : "") + purpose + (order ? "（" + order + "）" : "");
  }
  // 今ある LILOCLE のお客様の仕事のうち、件名のままの名前のものを一度だけ付け直す（画面を開いた人のパソコンで1件ずつ。終わったものは覚えておく）
  var liloRetitleBusy = false;
  async function retitleLiloTasks() {
    if (liloRetitleBusy) return;
    liloRetitleBusy = true;
    try {
      var cards = taskCards().filter(function (c) {
        if (!isOpenTask(c)) return false;
        var t = (textOf(getRoleEl(c, "content")) || "").split("\n")[0];
        return /^LILOCLEお客様：/.test(t) && t.indexOf("｜") === -1 && !/^LILOCLEお客様：ホームページのお問い合わせ/.test(t);
      }).slice(0, 10);
      for (var i = 0; i < cards.length; i++) {
        var c = cards[i], id = c.getAttribute("data-item-id"), mk = "liloRetitled:" + id;
        try { if (localStorage.getItem(mk)) continue; } catch (e) { /* 保存できない環境でも動く */ }
        var el = getRoleEl(c, "content"); if (!el) continue;
        var body = textOf(el), lines = body.split("\n"), first = lines[0];
        var subject = first.replace(/^LILOCLEお客様：/, "");
        var requester = getRoleEl(c, "requester"), name = requester ? requester.value : "";
        var title = await liloCustomerTitle(name, subject, lines.slice(1).join("\n"));
        if (title && title !== first) {
          writeField(c, "task", FIELD_MAP.task.Content, [title, "件名：" + subject].concat(lines.slice(1)).join("\n"));
          scheduleSave(c);
        }
        try { localStorage.setItem(mk, "1"); } catch (e) { /* 保存できない環境でも動く */ }
      }
    } finally { liloRetitleBusy = false; }
  }

  async function drainMailTask(file, data) {
    data = shopifyFormMail(data);
    // 退会希望はお客様のメールアドレスごとに1つの仕事。完了のメールは件名が変わるので、宛先のアドレスで見つけて完了にする（drainMailSent）
    if (!data.threadKey && isTaikai(data)) data = Object.assign({}, data, { threadKey: "mail:taikai:" + String(data.fromAddress || "").trim().toLowerCase() });
    // 「東中 様」→「東中様」。英字の名前（LA PORTE BLEUE）の空白は残す
    var from = (data.fromName || data.fromAddress || "").trim().replace(/([^\x00-\x7F])\s+(?=[^\x00-\x7F])/g, "$1");
    // 以前は 400 文字で切っていて、お客様のメッセージが見切れていた（2026-11-12 Amazon の初期不良の相談）
    var preview = teamsText(data.preview || "").slice(0, 2000);
    var firstLine = from + "：" + preview.split("\n")[0].slice(0, 120);

    // 件名に【L-12】があれば、12番の仕事への返事
    var tag = TASK_TAG.exec(String(data.subject || ""));
    var tagged = tag && document.querySelector('[data-list="task"] > .card[data-item-id="' + tag[1] + '"]');
    if (tagged) {
      addNote(tagged, "メーカー様から返事が届いた", firstLine);
      await moveToProcessed(file, "mail task");
      return;
    }

    var key = mailThreadKey(data);
    var existing = taskCards().filter(function (c) { return taskKeyOf(c) === key && isOpenTask(c); })[0];
    if (existing) {
      // 同じ件の続き：履歴に足して保存する（新しい仕事は作らない）。
      // Power Automate と Claude の両方から同じメールが届くことがあるので、同じ1行がもう履歴にあれば足さない
      var already = Array.prototype.some.call(existing.querySelectorAll(".history-entry"), function (h) { return (h.textContent || "").indexOf(firstLine) !== -1; });
      if (!already) addNote(existing, "追加のメールが届いた", firstLine);
    } else {
      var profile = mailProfile(data);
      if (profile) {
        // お客様への返信は、下書きを付けて仕事にする（ルーティンが書いてきたものがあればそれを使い、なければ Azure で書く）。
        // 営業・迷惑メールらしいもの（画面の「迷惑メール振分け分」に入る）は下書きを作らない
        var spam = !data.customer && window.__app.spamReason && window.__app.spamReason(data.fromAddress, data.subject + " " + preview + " " + from);
        var draft = data.draft ? { draft: String(data.draft), needsRep: !!data.needsRep, note: String(data.draftNote || "") }
          : (profile.draftKind && !spam ? await requestDraft({ kind: profile.draftKind, channel: profile.channel, subject: data.subject || "", sender: from, text: preview }) : null);
        // 返信先（相手のアドレスと届いたメールボックス）を残す。アプリの「返信する」が使う（2026-11-08）。Amazon はセラーセントラルから返すので残さない
        var replyAddr = String(data.fromAddress || "").trim().toLowerCase();
        var replyLine = profile.business !== "Amazon販売" && /^[\w.+-]+@[\w-]+(\.[\w-]+)+$/.test(replyAddr) && !OWN_SENDER.test(replyAddr) && !/@shopify\.com$/.test(replyAddr)
          ? "\n返信先：" + replyAddr + "（" + String(profile.replyFrom || data.mailbox || "").trim().toLowerCase() + " に届いたメール。件名「" + String(data.subject || "").slice(0, 80) + "」）" : "";
        // LILOCLE のお客様の仕事は、件名ではなく「だれの・何の用件か・どの注文か」を名前にする（2026-11-17）
        if (/^LILOCLEお客様：/.test(profile.title) && !/^ホームページのお問い合わせ/.test(String(data.subject || ""))) {
          profile = Object.assign({}, profile, { title: await liloCustomerTitle(from, String(data.subject || ""), preview), subjectLine: "件名：" + String(data.subject || "").slice(0, 80) });
        }
        // 請求書の PDF（Power Automate が保存した添付 attachments:[{name,id}]）と、Misoca のリンク（bodyHtml・links）を残す。請求書の流れの「照らし合わせる」が使う（2026-11-24）
        var invLines = "";
        (Array.isArray(data.attachments) ? data.attachments : []).forEach(function (a) {
          if (a && a.id && /\.pdf$/i.test(a.name || "")) invLines += "\n【請求書PDF】" + String(a.name).replace(/[｜\n]/g, " ").slice(0, 120) + "｜" + a.id;
        });
        var mis = /https:\/\/app\.misoca\.jp\/receive_documents\/[0-9a-f-]{36}/.exec(String(data.bodyHtml || "") + " " + [].concat(data.links || []).join(" ") + " " + preview);
        if (mis) invLines += "\n請求書のリンク：" + mis[0];
        var content = profile.title + "\n" + (profile.subjectLine ? profile.subjectLine + "\n" : "") + preview + replyLine + invLines + draftText(draft) + stepsText(profile.steps);
        // 下書きを待つ間に、別の人の画面が同じメールを仕事にしていたら作らない
        if (draft && await remoteTaskExists(key)) { await moveToProcessed(file, "mail task"); return; }
        var fields = {
          Title: profile.title.slice(0, 60),
          Priority: profile.priority || "中",
          Owner: profile.owner || "未定",
          Business: profile.business,
          Category: profile.category,
          Content: content,
          Related: data.customer || "",
          Requester: from,
          TeamsMessageId: key,
          TeamsLink: data.link || ""
        };
        // メールの中の日付は、配送の希望日やお客様の指定日のことが多く、仕事の期限ではない。期限は決まっているもの（Amazon）だけ入れる
        if (profile.due) fields.Due = profile.due;
        // 届いた時刻を残す（送った返信がこのメールより前のものかを見分けるため。2026-11-24）
        var recvAt = data.receivedAt ? new Date(data.receivedAt) : null;
        var recvText = recvAt && !isNaN(recvAt.getTime()) ? "・受信 " + (recvAt.getMonth() + 1) + "/" + recvAt.getDate() + " " + ("0" + recvAt.getHours()).slice(-2) + ":" + ("0" + recvAt.getMinutes()).slice(-2) : "";
        var created = await createTaskItem(fields, "メールで依頼", honorific(from) + "から（" + (data.mailbox || "") + "）" + recvText);
        if (!created) return;   // 入れられなかったら、次の取り込みでもう一度試す
      }
    }
    await moveToProcessed(file, "mail task");
  }

  // ---- 送った返信 ----
  // Power Automate の「送った返信の記録」フローが、送信済みアイテムに入ったメールを mailSent としてキューに置く。
  // 同じ件（相手のドメイン＋件名）の仕事があり、返信すれば終わる種類なら「完了」にする（今週のゴールに入る）。
  // 返信のあとにも手順が続く種類（発注・納期／不良対応／メーカー対応）と、セラーセントラルから返す Amazon は、履歴に残すだけ（2026-11-06）
  // mailSent: { mailbox, to: "a@x.jp;b@y.jp", subject, sentAt, link }
  var SENT_DONE_CATEGORIES = ["お客様対応", "代表の確認", "問い合わせ・営業"];
  var SENT_WAIT_MS = 24 * 60 * 60 * 1000;
  // 待っている返信の中身（15秒ごとに読み直さないよう、この画面で一度読んだものを覚えておく）
  var sentWaiting = {};

  // 履歴の「M/DD HH:MM」を日付にする（年は書いていないので、今より先なら去年とみなす）
  function historyTime(text) {
    var m = /(\d{1,2})\/(\d{1,2})\s+(\d{1,2}):(\d{2})/.exec(text || "");
    if (!m) return null;
    var now = new Date();
    var d = new Date(now.getFullYear(), +m[1] - 1, +m[2], +m[3], +m[4]);
    if (d > now) d.setFullYear(d.getFullYear() - 1);
    return d;
  }

  // いちばん新しい「追加のメールが届いた」の時刻（返信のあとに相手がまた書いてきたかを見る）
  function lastFollowUpAt(card) {
    var entries = card.querySelectorAll("[data-history] .history-entry");
    for (var i = 0; i < entries.length; i++) {
      if ((entries[i].querySelector(".history-action") || {}).textContent === "追加のメールが届いた") {
        return historyTime((entries[i].querySelector(".history-time") || {}).textContent);
      }
    }
    return null;
  }

  // 仕事のもとになったメールの届いた時刻（「メールで依頼」の履歴の「・受信 11/21 07:38」）
  function mailReceivedAt(card) {
    var entries = card.querySelectorAll("[data-history] .history-entry");
    for (var i = 0; i < entries.length; i++) {
      if ((entries[i].querySelector(".history-action") || {}).textContent !== "メールで依頼") continue;
      var m = /受信 (\d{1,2}\/\d{1,2} \d{1,2}:\d{2})/.exec((entries[i].querySelector(".history-memo") || {}).textContent || "");
      if (m) return historyTime(m[1]);
    }
    return null;
  }

  function repliesToSent(card, sentAt, subject) {
    var body = textOf(getRoleEl(card, "content")) || "";
    var j = new Date(sentAt.getTime() + 9 * 3600000);
    var day = (j.getUTCMonth() + 1) + "月" + j.getUTCDate() + "日", hm = ("0" + j.getUTCHours()).slice(-2) + ":" + ("0" + j.getUTCMinutes()).slice(-2);
    if (body.indexOf(day) !== -1 && body.indexOf(hm) !== -1) return true;
    var plain = String(subject || "").trim();
    if (/^(re|fw|fwd)\s*[:：]/i.test(plain)) return false;
    var m = /(^|\n)件名：\s*(.+)/.exec(body);
    var theirs = m ? m[2].trim() : (body.split("\n")[0] || "");
    return /^(re|fw|fwd)\s*[:：]/i.test(theirs) && theirs.replace(/^((re|fw|fwd)\s*[:：]\s*)+/i, "").trim() === plain;
  }

  async function drainMailSent(file, data) {
    var to = String(data.to || "").split(/[;,]/).map(function (s) {
      var m = /[\w.+-]+@[\w-]+(\.[\w-]+)+/.exec(s);
      return m ? m[0].toLowerCase() : "";
    }).filter(function (a) { return a && !OWN_SENDER.test(a); });
    var subject = String(data.subject || "");
    var sentAt = data.sentAt ? new Date(data.sentAt) : new Date();
    if (isNaN(sentAt.getTime())) sentAt = new Date();
    var keys = [];
    to.forEach(function (a) {
      keys.push(mailThreadKey({ fromAddress: a, subject: subject }));
      keys.push("mail:shopify-form:" + a);   // ホームページのお問い合わせは、お客様のメールごとの仕事
      keys.push("mail:taikai:" + a);         // 退会希望も、お客様のメールごとの仕事
    });
    var cards = taskCards().filter(function (c) { return isOpenTask(c) && keys.indexOf(taskKeyOf(c)) !== -1; });
    // 結び付く仕事がまだ無いときは、24時間は取り込み口に残して待つ。相手のメールが仕事になるのが返信より遅れることがある
    // （2026-11-11：綿半様の見積依頼。12:11 に返信、仕事ができたのは 13:09 で、返信が先に処理済みになっていた）
    if (!cards.length && Date.now() - sentAt.getTime() < SENT_WAIT_MS) { sentWaiting[file.id] = data; return; }
    delete sentWaiting[file.id];
    cards.forEach(function (c) {
      // 仕事ができる前の返信（同じ件名の前のやり取り）は数えない。取り込みが遅れることがあるので1日の余裕を見る。
      // 一度だけのフローが送信済みアイテムを50件さかのぼって置くため（2026-11-06）
      // 2026-11-24：七久里農園様の「内税の請求書」の仕事が、前の日にこちらから送った訂正のお願い（届いたメールより前）で自動で完了になっていた。
      // 届いた時刻が分かれば、それより前の返信は数えない。分からない古い仕事は、仕事ができた時刻の3時間前までの返信だけ数える
      var recv = mailReceivedAt(c), created = createdOn(c);
      if (recv) { if (sentAt.getTime() < recv.getTime() - 5 * 60000) return; }
      else if (created && sentAt.getTime() < created.getTime() - 3 * 3600000) return;
      // 相手のメールが、こちらの送ったメールへの返事なら（引用に送った日時がある・件名が「Re: 送った件名」）、送ったのはこの仕事より前。数えない
      // （2026-11-18 ORDER4638：前の日に送った「領収書について」に、お客様が宛名を返してきた仕事が、その前の返信で自動で完了になっていた）
      if (repliesToSent(c, sentAt, subject)) return;
      // 返信を送ったあとに相手がまた書いてきていたら、その分はまだ終わっていない
      var follow = lastFollowUpAt(c);
      if (follow && follow > sentAt) return;
      var memo = (data.mailbox || "") + " から " + to.join("・") + " へ：" + subject.slice(0, 80);
      var category = (getRoleEl(c, "category") || {}).value || "";
      var business = (getRoleEl(c, "business") || {}).value || "";
      if (SENT_DONE_CATEGORIES.indexOf(category) !== -1 && business !== "Amazon販売" && window.__app && window.__app.setTaskStatus) {
        window.__app.setTaskStatus(c, "完了");
        addNote(c, "返信を送ったので自動で完了にした", memo);
      } else {
        var already = Array.prototype.some.call(c.querySelectorAll(".history-entry"), function (h) { return (h.textContent || "").indexOf(memo) !== -1; });
        if (!already) addNote(c, "返信を送った", memo);
      }
    });
    await moveToProcessed(file, "mail sent");
  }


  // ---- 定時報告（ルーティンの報告）----
  // 毎朝の Amazon チェック・LILOCLE の照合などのルーティンが、メールと同じ報告を routineReport としてキューに置く。
  // 報告は「やり取りログ」（経路：定時報告）にため、トップの「今日の報告」に出す。要対応の項目は1件ずつ仕事にする。
  // routineReport: { routine, title, business, generatedAt, summary, body, link, actions: [{ id, title, detail, business, owner, priority, due }] }
  var REPORT_CHANNEL = "定時報告";
  var REPORT_REFRESH_MS = 5 * 60 * 1000;
  var IGNORED_REPORTS = ["lilocle-check"];
  var NO_TASK_REPORTS = ["amazon-morning", "ai-news"];
  // 仕事にしない要対応。「キューに残ったまま」はアプリを開けば片付くので、仕事にしない（2026-10-16 代表の指定）
  var NO_TASK_ACTIONS = ["watch-queue"];
  // Claude Code が作業の途中で置いた「代表あての作業」（目印 rep-○○。例：「毎日SEOコラム下書き作成」の手順2を差し替える）は、
  // その場で代表と一緒に進めるので仕事にしない（2026-11-26 代表の指定）。Gmail のつなぎ直し（今日の報告ルーティンが置く）だけは仕事にする
  var CC_WORK_ID = /^rep-(?!gmail-reauth$)/;
  var CC_WORK_DROP = "Claude Code の途中の作業として片付ける";
  // LILOCLE の返信案づくりが「営業」と見た問い合わせ（例：返信案を確認する（○○様・営業・ご提案（Web制作））／要判断：営業のご連絡です）。
  // 返事をしないので仕事にしない（2026-11-06 代表の指定）
  function salesReplyAction(id, text) {
    return /^(routine:)?lilocle-reply-/.test(id || "") && /・営業|要判断：[^\n]*営業/.test(text || "");
  }
  // LILOCLE の返信案づくりの「返信案を確認する（渕上様・お届け日に関して）」は、同じお問い合わせのフォームの通知から
  // お客様の仕事（目印 mail:shopify-form:<メール>）ができているので、別の仕事にせず、そちらの履歴に付ける（2026-11-06 代表の指定。
  // 2つあると、返信を送ってもお客様の仕事だけが完了になり、こちらが残っていた）。姓で探し、見つからなければ今までどおり仕事にする
  function formTaskForReply(text) {
    var m = /（([^・（）]+?)様・/.exec(text || "");
    if (!m) return null;
    var sei = m[1].trim();
    var hits = taskCards().filter(function (c) {
      return /^mail:shopify-form:/.test(taskKeyOf(c)) && !c.hasAttribute("data-deleted") &&
        ((getRoleEl(c, "requester") || {}).value || "").replace(/\s/g, "").indexOf(sei) === 0;
    });
    // 開いているものを先に。同じ姓が2人以上いれば決めない
    var open = hits.filter(isOpenTask);
    if (open.length === 1) return open[0];
    return !open.length && hits.length === 1 ? hits[0] : null;
  }

  var ROUTINE_KEY_BUSINESS = [[/^routine:amazon-/, "Amazon販売"], [/^routine:lilocle-/, "LILOCLE運営"], [/^routine:inquiry-/, "業務改善・DX支援"], [/^routine:watch-/, "社内・共通"]];
  function businessOfRoutineKey(key) {
    for (var i = 0; i < ROUTINE_KEY_BUSINESS.length; i++) if (ROUTINE_KEY_BUSINESS[i][0].test(key || "")) return ROUTINE_KEY_BUSINESS[i][1];
    return "";
  }

  // すでに違う事業で入ってしまった定時報告の仕事を、目印から正しい事業に直して保存する
  function fixRoutineBusiness() {
    taskCards().forEach(function (card) {
      var want = businessOfRoutineKey(taskKeyOf(card));
      var sel = getRoleEl(card, "business");
      if (!want || !sel || sel.value === want || !card.getAttribute("data-item-id")) return;
      writeField(card, "task", FIELD_MAP.task.Business, want);
      scheduleSave(card);
    });
  }

  function reportSummaryText(data) {
    var actions = data.actions || [];
    // 【すること】はスタッフ向けの一言（今日の報告 取り込みルーティンが staffNote に入れる）
    return (data.staffNote ? "【すること】\n" + String(data.staffNote).trim() + "\n" : "") +
      "【要点】\n" + String(data.summary || "").trim() +
      "\n【要対応】\n" + (actions.length ? actions.map(function (a) { return "・" + (a.title || "") + (a.detail ? "（" + String(a.detail).split("\n")[0].slice(0, 120) + "）" : ""); }).join("\n") : "なし") +
      "\n【全文】\n" + String(data.body || "").trim();
  }

  async function drainRoutineReport(file, data) {
    // 先に処理済みへ移す（2台のパソコンが同時に開いていても、報告と仕事が二重にならないように。移せなかった方は何もしない）
    if (!(await moveToProcessed(file, "routine report"))) return;
    // 毎朝の LILOCLE 照合は取り込まない（代表の指定 2026-10-15。受注運用の報告で足りる）
    if (IGNORED_REPORTS.indexOf(data.routine) !== -1) return;
    var title = data.title || data.routine || "定時報告";
    var at = data.generatedAt ? new Date(data.generatedAt) : new Date();
    if (isNaN(at.getTime())) at = new Date();
    await postActivity({
      Title: "定時報告：" + title,
      OccurredAt: at.toISOString(),
      Channel: REPORT_CHANNEL,
      Business: data.business || "社内・共通",
      Direction: "社内",
      Customer: "",
      CustomerId: "",
      Staff: "",
      Subject: title.slice(0, 200),
      Summary: reportSummaryText(data),
      SourceLink: /^https:\/\//.test(data.link || "") ? data.link : "",
      SourceId: "routine:" + (data.routine || "unknown") + ":" + at.toISOString()
    });
    // 毎朝の Amazon チェックは報告だけ（価格の判断は代表が報告を見て行う。代表の指定 2026-10-15）
    var actions = NO_TASK_REPORTS.indexOf(data.routine) !== -1 ? [] : (data.actions || []).filter(function (a) {
      return NO_TASK_ACTIONS.indexOf(a && a.id) === -1 && !CC_WORK_ID.test(a && a.id || "") && !salesReplyAction(a && a.id, (a && a.title || "") + "\n" + (a && a.detail || ""));
    }).slice(0, 20);
    // 仕組みの見張り：今回の報告に出てこない「止まっています」の仕事は、直った（または誤報だった）ので片付ける
    if (data.routine === "watch" && window.__app && window.__app.setTaskStatus) {
      var stillIds = actions.map(function (a) { return "routine:" + (a && a.id); });
      taskCards().forEach(function (c) {
        var k = taskKeyOf(c);
        if (/^routine:watch-/.test(k) && isOpenTask(c) && stillIds.indexOf(k) === -1) {
          window.__app.setTaskStatus(c, "完了");
          addNote(c, "自動で片付けた", "仕組みの見張りで、もう止まっていないことを確かめました");
        }
      });
    }
    // データベースAI社員：前の晩までの「上書きが続いている疑い」は、今晩の点検に出てこなければ収まったので片付ける。
    // 続いていれば今晩の分（db-alert-<今日>）が新しく入る（2026-11-06：10/19・10/27 の警告が閉じられずに残っていた）
    if (data.routine === "db-guard" && window.__app && window.__app.setTaskStatus) {
      var alertIds = actions.map(function (a) { return "routine:" + (a && a.id); });
      taskCards().forEach(function (c) {
        var k = taskKeyOf(c);
        if (/^routine:db-alert-/.test(k) && isOpenTask(c) && alertIds.indexOf(k) === -1) {
          window.__app.setTaskStatus(c, "完了");
          addNote(c, "自動で片付けた", "データベースAI社員の次の晩の点検で、上書きが続いていないことを確かめました");
        }
      });
    }
    for (var i = 0; i < actions.length; i++) {
      var a = actions[i] || {};
      if (!a.title) continue;
      // id はルーティンをまたいで同じ件なら同じ（LILOCLE の照合と受注運用は注文番号）。同じ件は1つの仕事にまとめる
      var key = "routine:" + (a.id || (data.routine || "unknown") + ":" + a.title);
      var formTask = /^lilocle-reply-/.test(a.id || "") ? formTaskForReply(a.title) : null;
      if (formTask) {
        if (isOpenTask(formTask)) addNote(formTask, "返信案ができた", String(a.title) + (a.detail ? "：" + String(a.detail).split("\n")[0].slice(0, 120) : ""));
        continue;
      }
      var open = taskCards().filter(function (c) { return taskKeyOf(c) === key && isOpenTask(c); })[0];
      if (open) {
        // まだ片付いていない件がまた報告された。同じ日に何度も書かない
        var first = open.querySelector("[data-history] .history-entry");
        var today = stampNow().split(" ")[0];
        var sameToday = first && (first.querySelector(".history-time") || {}).textContent.indexOf(today) === 0 &&
          (first.querySelector(".history-action") || {}).textContent === "定時報告で再び指摘";
        if (!sameToday) addNote(open, "定時報告で再び指摘", title + (a.detail ? "：" + String(a.detail).split("\n")[0].slice(0, 120) : ""));
        continue;
      }
      var fields = {
        Title: String(a.title).slice(0, 60),
        Priority: /^(高|中|低)$/.test(a.priority || "") ? a.priority : "中",
        Owner: a.owner === "坂中" ? "坂中" : "未定",
        // 事業は目印（amazon-／lilocle-…）で決める。ルーティンが項目ごとに付けた事業は使わない（推測で違う事業が付いたことがある 2026-10-15）
        Business: businessOfRoutineKey(key) || data.business || "社内・共通",
        Category: "定時報告の対応",
        Content: String(a.title) + (a.detail ? "\n" + a.detail : "") + (a.steps && a.steps.length ? stepsText(a.steps) : ""),
        Requester: title,
        TeamsMessageId: key,
        TeamsLink: /^https:\/\//.test(data.link || "") ? data.link : ""
      };
      if (/^\d{4}-\d{2}-\d{2}/.test(a.due || "")) fields.Due = String(a.due).slice(0, 10) + "T00:00:00.000Z";
      await createTaskItem(fields, "定時報告で要対応", title);
    }
    loadReports();
  }

  function parseReportSummary(text) {
    var out = { staffNote: "", summary: "", actions: [], body: "" };
    var sn = /^【すること】\n?([\s\S]*?)\n(【要点】[\s\S]*)$/.exec(text || "");
    if (sn) { out.staffNote = sn[1].trim(); text = sn[2]; }
    var m = /【要点】\n?([\s\S]*?)\n【要対応】\n?([\s\S]*?)\n【全文】\n?([\s\S]*)$/.exec(text || "");
    if (!m) { out.summary = String(text || "").split("\n").slice(0, 3).join("\n"); out.body = text || ""; return out; }
    out.summary = m[1].trim();
    out.actions = m[2].trim() === "なし" ? [] : m[2].split("\n").map(function (s) { return s.replace(/^・/, "").trim(); }).filter(Boolean);
    out.body = m[3].trim();
    return out;
  }

  // 定時報告を読み、ルーティンごとの最新を画面へ渡す
  async function loadReports() {
    if (!activityListId || !window.__app || !window.__app.setReports) return;
    try {
      // 2026-12-20：前は先頭の200件だけ（古い順）を読んでいて、定時報告が600件を超えると最新が読めず、11/5 の AI ニュース（5本）が出たままだった。
      // ここ14日分だけに絞り、次のページも全部読む
      var since = new Date(Date.now() - 14 * 86400000).toISOString();
      var filter = "fields/Channel eq '" + REPORT_CHANNEL + "' and fields/OccurredAt ge '" + since + "'";
      var items = [], url = "/sites/" + siteId + "/lists/" + activityListId + "/items?$expand=fields&$top=200&$filter=" + encodeURIComponent(filter);
      for (var page = 0; url && page < 20; page++) {
        var res = await graph(url, { headers: { "Prefer": "HonorNonIndexedQueriesWarningMayFailRandomly" } });
        items = items.concat(res.value || []);
        url = res["@odata.nextLink"] ? res["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "") : null;
      }
      var latest = {};
      items.forEach(function (item) {
        var f = item.fields || {};
        var routine = String(f.SourceId || "").split(":")[1] || f.Subject || "";
        var at = f.OccurredAt || item.createdDateTime || "";
        if (latest[routine] && latest[routine].at >= at) return;
        var parsed = parseReportSummary(f.Summary || "");
        latest[routine] = { routine: routine, title: f.Subject || "", business: f.Business || "", at: at, link: f.SourceLink || "", staffNote: parsed.staffNote, summary: parsed.summary, actions: parsed.actions, body: parsed.body };
      });
      window.__app.setReports({ loaded: true, reports: Object.keys(latest).map(function (k) { return latest[k]; }) });
    } catch (e) {
      log("reports load failed: " + e.message);
      window.__app.setReports({ loaded: false, reports: [] });
    }
  }

  // ---- 日立からの納期の FAX ----
  // 坂中商店の複合機が FAX を PDF にして busilabo@ へ転送し、Power Automate が PDF を「案件管理キュー/fax」に保存する。
  // FAX 読み取りルーティンが PDF を読み、日立の納期の連絡だったものだけを faxNotice としてキューに置く（坂中商店宛ての FAX は置かない）。
  // faxNotice: { id, receivedAt, summary, items: [{ model, qty, date }], link }
  async function drainFaxNotice(file, data) {
    // 修理完了報告書（2026-10-22 代表の指定）：スタッフが綿半様へ報告する仕事にする（不良対応・次の走者募集）
    if (data.kind === "repair") {
      var rKey = "fax:" + (data.id || file.name);
      var rSummary = String(data.summary || "").trim() || "日立 修理完了報告書";
      var rExists = taskCards().some(function (c) { return taskKeyOf(c) === rKey; }) || (await remoteTaskExists(rKey));
      var rOk = rExists || await createTaskItem({
        TeamsMessageId: rKey,
        Title: ("修理完了の報告：" + rSummary).slice(0, 60),
        Priority: "中",
        Business: "家電の卸販売",
        Category: "不良対応",
        Related: "綿半ドットコム",
        Requester: "日立（FAX）",
        TeamsLink: /^https:\/\//.test(data.link || "") ? data.link : "",
        Content: "修理完了の報告：" + rSummary + (/^https:\/\//.test(data.link || "") ? "\nFAX：" + data.link : "") + stepsText(STEPS.wholesaleRepairDone)
      }, "修理完了報告書の FAX が届いた", "");
      if (!rOk) return;   // 入れられなかったら、次の取り込みでもう一度試す
      await moveToProcessed(file, "fax repair");
      return;
    }
    var summary = String(data.summary || "").trim() || "納期のご連絡";
    var memo = summary + (data.items && data.items.length ? "\n" + data.items.map(function (it) { return (it.model || "") + " " + (it.qty || "") + "台 納期 " + (it.date || ""); }).join("\n") : "") +
      (/^https:\/\//.test(data.link || "") ? "\nFAX：" + data.link : "");
    // いちばん新しい「発注・納期」の仕事（配送案）に付ける
    var orders = taskCards().filter(function (c) {
      return isOpenTask(c) && (getRoleEl(c, "category") || {}).value === "発注・納期" && (getRoleEl(c, "business") || {}).value === "家電の卸販売";
    }).sort(function (a, b) { return (+b.getAttribute("data-item-id") || 0) - (+a.getAttribute("data-item-id") || 0); });
    if (orders.length) {
      addNote(orders[0], "納期の FAX が届いた", memo);
    } else {
      var faxKey = "fax:" + (data.id || file.name);
      var already = taskCards().some(function (c) { return taskKeyOf(c) === faxKey; }) || (await remoteTaskExists(faxKey));
      var created = already || await createTaskItem({
        TeamsMessageId: faxKey,
        Title: ("納期 FAX の照合：" + summary).slice(0, 60),
        Priority: "高",
        Owner: "坂中",   // 発注・納期はしばらく代表の仕事（2026-10-22）
        Business: "家電の卸販売",
        Category: "発注・納期",
        Related: "綿半ドットコム",
        Requester: "日立（FAX）",
        TeamsLink: /^https:\/\//.test(data.link || "") ? data.link : "",
        Content: "納期 FAX の照合：" + summary + "\n" + memo + stepsText(STEPS.wholesaleFax)
      }, "納期の FAX が届いた", "");
      if (!created) return;   // 入れられなかったら、次の取り込みでもう一度試す
    }
    // FAX が届いた事実は、Azure の台帳係がやり取りログに記録する（2026-11-18。目印 fax:〜 で2つにならない）
    await moveToProcessed(file, "fax notice");
  }

  // ---- Instagram・Facebook・LINE のメッセージ ----
  // Azure の受け口（BUSILABO-AI-Team/tools/work-chat-function の meta・line）が、届いた瞬間に保管している。
  // ここで受け取り、同じお客様の続きは同じ仕事の履歴に足し、新しいお客様なら仕事を作る。仕事にしたものは受け口で片付ける
  var INBOX_ENDPOINT = "https://busilabo-work-chat.azurewebsites.net/api/inbox";
  var SNS = {
    instagram: { label: "Instagram", link: "https://business.facebook.com/latest/inbox/all" },
    facebook: { label: "Facebook", link: "https://business.facebook.com/latest/inbox/all" },
    line: { label: "LINE", link: "https://chat.line.biz/" }
  };
  var inboxRunning = false;
  async function drainInbox() {
    if (inboxRunning || !listIds.task) return;
    inboxRunning = true;
    try {
      var token = await getToken();
      var res = await fetch(INBOX_ENDPOINT, { headers: { "Authorization": "Bearer " + token } });
      if (!res.ok) { log("inbox: " + res.status); return; }
      var items = ((await res.json()) || {}).items || [];
      var done = [];
      for (var i = 0; i < items.length; i++) {
        var it = items[i], src = SNS[it.source] || { label: it.source, link: "" };
        var key = "sns:" + it.source + ":" + it.senderId;
        var who = it.senderName || ("お客様（ID末尾 " + String(it.senderId || "").slice(-4) + "）");
        var line = String(it.text || "").split("\n")[0].slice(0, 120);
        var open = taskCards().filter(function (c) { return taskKeyOf(c) === key && isOpenTask(c); })[0];
        if (open) {
          addNote(open, "追加のメッセージ", who + "：" + line);
        } else {
          var lilo = (it.business || "") === "LILOCLE運営";
          var title = src.label + "の問い合わせ：" + who + (it.accountName ? "（" + it.accountName + "）" : "");
          var steps = it.source === "line" ? (lilo ? STEPS.lineLilo : STEPS.lineDx) : (lilo ? STEPS.snsLilo : STEPS.snsDx);
          var draft = await requestDraft({
            kind: lilo ? "lilocle" : (it.source === "instagram" ? "busilabo-instagram" : it.source === "facebook" ? "busilabo-facebook" : "busilabo"),
            channel: src.label, sender: it.senderName || "", text: String(it.text || "")
          });
          if (draft && await remoteTaskExists(key)) { done.push(it.id); continue; }   // 待つ間に別の画面が仕事にした
          var created = await createTaskItem({
            Title: title.slice(0, 60),
            Priority: "高",
            Business: it.business || "業務改善・DX支援",
            Category: lilo ? "お客様対応" : "問い合わせ・営業",
            Related: who,
            Requester: src.label + "のメッセージ",
            TeamsMessageId: key,
            TeamsLink: src.link,
            Content: title + "\n" + String(it.text || "").slice(0, 600) + draftText(draft) + stepsText(steps)
          }, src.label + "でメッセージ", who + "：" + line);
          if (!created) continue;   // 入れられなかったら、次の受け取りでもう一度
        }
        postActivity({
          Title: src.label + "：" + who,
          OccurredAt: it.sentAt && !isNaN(new Date(it.sentAt).getTime()) ? new Date(it.sentAt).toISOString() : new Date().toISOString(),
          Channel: src.label,
          Business: it.business || "業務改善・DX支援",
          Direction: "受信",
          Customer: who,
          CustomerId: "",
          Staff: "",
          Subject: line.slice(0, 200),
          Summary: String(it.text || ""),
          SourceLink: src.link,
          SourceId: "sns:" + it.id
        });
        done.push(it.id);
      }
      if (done.length) {
        await fetch(INBOX_ENDPOINT, { method: "POST", headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" }, body: JSON.stringify({ done: done }) });
      }
    } finally { inboxRunning = false; }
  }

  // ---- 毎週・毎月の仕事 ----
  // ひな形（目印 recur:weekly:1〜7 ＝毎週月〜日曜／recur:monthly:1〜31 ＝毎月その日、31は末日）から、その回の仕事を作る。
  // 毎週：その週の分を週のはじめから。毎月：その日の7日前から（過ぎていても、作っていなければ作る＝急ぎに入る）。
  // 目印 recurinst:{ひな形のid}:{日付} で、同じ回を二度作らない
  var RECUR_LEAD_DAYS = 7;
  function recurDates(kind, day, today) {
    var out = [];
    if (kind === "weekly") {
      var dow = today.getDay() === 0 ? 7 : today.getDay();
      var d = new Date(today); d.setDate(d.getDate() + (day - dow));   // 今週のその曜日（過ぎていても今週の分）
      out.push(d);
    } else {
      [0, 1].forEach(function (add) {
        var y = today.getFullYear(), m = today.getMonth() + add;
        var last = new Date(y, m + 1, 0).getDate();
        var d = new Date(y, m, Math.min(day, last));
        var diff = (d - today) / 86400000;
        if (diff <= RECUR_LEAD_DAYS && (add === 1 ? diff >= 0 : true)) out.push(d);
      });
    }
    return out;
  }

  // 仕事を作った日（いちばん古い履歴の日付。年は書いていないので、今日より先なら去年とみなす）
  function createdOn(card) {
    var entries = card.querySelectorAll("[data-history] .history-entry .history-time");
    var t = entries.length ? entries[entries.length - 1].textContent : "";
    var m = /(\d{1,2})\/(\d{1,2})/.exec(t);
    if (!m) return null;
    var now = new Date();
    var d = new Date(now.getFullYear(), +m[1] - 1, +m[2]);
    if (d > now) d.setFullYear(d.getFullYear() - 1);
    return d;
  }

  var recurRunning = false;
  async function ensureRecurring() {
    if (recurRunning || !listIds.task) return;
    recurRunning = true;
    try {
      var today = new Date(); today.setHours(0, 0, 0, 0);
      var tpls = taskCards().filter(function (c) { return !c.hasAttribute("data-deleted") && /^recur:(weekly|monthly):\d+$/.test(taskKeyOf(c)); });
      for (var i = 0; i < tpls.length; i++) {
        var c = tpls[i], id = c.getAttribute("data-item-id");
        if (!id) continue;
        var m = /^recur:(weekly|monthly):(\d+)$/.exec(taskKeyOf(c));
        var label = m[1] === "weekly" ? "毎週の仕事" : "毎月の仕事";
        var dates = recurDates(m[1], +m[2], today);
        var since = createdOn(c) || today;
        for (var j = 0; j < dates.length; j++) {
          var d = dates[j], ds = ymd(d);
          // ひな形を作る前の回は作らない（金曜に「毎週月曜」を作ったとき、過ぎた月曜の分を作らない）
          if (d < today && since && d < since) continue;
          var content = textOf(getRoleEl(c, "content")).split("\n").map(function (l) { return l.replace(/^(✓|［不要］)\s*/, ""); }).join("\n");
          var owner = (getRoleEl(c, "owner") || {}).value || "未定";
          await createTaskOnce("recurinst:" + id + ":" + ds, {
            Title: (content.split("\n")[0] || label).slice(0, 60),
            Content: content,
            Business: (getRoleEl(c, "business") || {}).value || "社内・共通",
            Priority: (getRoleEl(c, "priority") || {}).textContent || "中",
            Owner: owner,
            Category: "定期の仕事",
            Requester: label,
            Due: ds + "T00:00:00.000Z"
          }, label + "の回", (d.getMonth() + 1) + "/" + d.getDate() + " の分");
        }
      }
    } finally { recurRunning = false; }
  }

  // ---- 毎日の確認（2026-10-16 廃止）----
  // 以前は出勤日ごとに「セラーセントラルで未返信のメッセージがないか確認」を入れていたが、
  // 購入者のメッセージは Claude（今日の報告ルーティン）が通知メールから見つけて仕事にするので、人が毎日見に行く必要はない。
  // 残っている分は片付ける
  var dailyClosed = false;
  async function ensureDailyTasks() {
    if (dailyClosed || !listIds.task || !window.__app || !window.__app.setTaskStatus) return;
    dailyClosed = true;
    taskCards().forEach(function (c) {
      if (!isOpenTask(c)) return;
      var k = taskKeyOf(c);
      if (/^daily:amazon-sc:/.test(k)) {
        window.__app.setTaskStatus(c, "完了");
        addNote(c, "毎日の確認をやめた", "購入者のメッセージは Claude が見つけて仕事にするので、この確認はいらなくなりました");
      } else if ((/^mail:/.test(k) && (NOT_WORK_SENDER.test("@" + k.split(":")[1]) ||
          (k.split(":")[1] === "shopify.com" && !SHOPIFY_FORM_SUBJECT.test(k.split(":").slice(2).join(":"))))) ||
          salesReplyAction(k, textOf(getRoleEl(c, "content")))) {
        // 仕事にしない相手に決める前に入っていた分（今週のゴールには数えない）
        window.__app.setTaskStatus(c, "完了");
        addNote(c, NOT_WORK_DROP, "返事も対応もいらないお知らせなので、仕事にしないことにしました");
      } else if (/^routine:/.test(k) && CC_WORK_ID.test(k.slice(8))) {
        // Claude Code の途中の作業（今週のゴールには数えない）
        window.__app.setTaskStatus(c, "完了");
        addNote(c, CC_WORK_DROP, "Claude Code で作業している途中のできごとなので、仕事にしないことにしました");
      } else if (/^routine:lilocle-(ORDER|tenken-)/.test(k) &&((getRoleEl(c, "status") || {}).textContent || "未着手").trim() === "未着手" && lastReportedDaysAgo(c) >= QUIET_DAYS) {
        // LILOCLE 受注運用の指摘：毎日の点検で、まだのものは毎回「再び指摘」される。3日続けて出てこなければ片付いた（2026-11-06 代表の指定）
        window.__app.setTaskStatus(c, "完了");
        addNote(c, "自動で片付けた", "定時報告の指摘が " + QUIET_DAYS + " 日続けて出ていないので、片付いたと判断しました（違っていたら状態を戻してください）");
      } else if (/^routine:lilocle-reply-/.test(k) && formTaskForReply(textOf(getRoleEl(c, "content")).split("\n")[0])) {
        // フォームの通知からできたお客様の仕事と同じ件（今週のゴールには数えない）
        window.__app.setTaskStatus(c, "完了");
        addNote(c, MERGED_DROP, "同じお問い合わせの「LILOCLEお客様：ホームページのお問い合わせ」の仕事で対応します");
      } else if (/^mail:/.test(k) && LILO_MAKER_AT_CONTACT.test("@" + k.split(":")[1]) && (getRoleEl(c, "category") || {}).value === "お客様対応") {
        // メーカー対応に決める前に、お客様対応で入っていた分を直す
        var body = textOf(getRoleEl(c, "content"));
        applying = true;
        writeField(c, "task", FIELD_MAP.task.Category, "メーカー対応");
        writeField(c, "task", FIELD_MAP.task.Content, body.replace(/^LILOCLEお客様：/, "LILOCLEメーカー様：").split("\n【手順】")[0] + stepsText(STEPS.liloSupplier));
        applying = false;
        addNote(c, "メーカー対応に直した", "作り手からのメールなので、お客様対応からメーカー対応にしました");
      } else if (k === "routine:watch-queue") {
        window.__app.setTaskStatus(c, "完了");
        addNote(c, "仕事にしないことにした", "キューに残った報告は、アプリを開けば自動で取り込まれます");
      }
    });
  }

  // 保存のたびに、Teams から来た仕事の「バトンを持っている人」「状態」の変化を見て、元の投稿のスレッドに返す文を作る
  function teamsNotice(card, fields) {
    var threadEl = getRoleEl(card, "teamsMessageId");
    var threadId = threadEl ? threadEl.value : "";
    var last = card._last || {};
    var now = { owner: fields.Owner || "", status: fields.Status || "" };
    card._last = now;
    if (!threadId || last.owner === undefined) return null;
    // メール・定時報告・FAX・問い合わせ・毎日の確認から来た仕事は Teams に返信しない（返す投稿がない）
    if (/^(mail|routine|fax|inquiry|daily|recur|recurinst|sns|mkt):/.test(threadId)) return null;
    var title = (fields.Title || "").slice(0, 40);
    var handover = (fields.Handover || "").split("\n")[0].slice(0, 80);
    if (now.status === "完了" && last.status !== "完了") {
      return "🏁 「" + title + "」が完了しました（" + (now.owner && now.owner !== "未定" ? now.owner + "さん" : "チーム") + "）";
    }
    if (now.owner !== last.owner) {
      if (now.owner === "未定") return "🔁 " + last.owner + "さんが申し送りを書いて、次の走者募集に戻しました。" + (handover ? "\n申し送り：" + handover : "");
      if (!last.owner || last.owner === "未定") return "🏃 " + now.owner + "さんがバトンを受け取りました。";
      return "🔁 " + last.owner + "さんから" + now.owner + "さんへ、バトンが渡りました。" + (handover ? "\n申し送り：" + handover : "");
    }
    return null;
  }

  async function postTeamsReply(card, text) {
    var threadEl = getRoleEl(card, "teamsMessageId");
    var linkEl = getRoleEl(card, "teamsLink");
    var payload = { type: "teamsReply", threadId: threadEl ? threadEl.value.split("#")[0] : "", link: linkEl ? linkEl.value : "", text: text };   // 「ID#2」は同じ投稿のスレッドへ
    var filename = "reply-" + (card.getAttribute("data-item-id") || "x") + "-" + Date.now() + ".json";
    try {
      await graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + encodeURIComponent(OUTBOX_FOLDER) + "/" + encodeURIComponent(filename) + ":/content", { method: "PUT", body: payload });
    } catch (e) { log("teams reply upload failed: " + e.message); }
  }

  // ---- やり取りログ（日々の記録をデータベースにためる）----
  // アプリの中で起きたこと（履歴に記録したアクション・バトンの受け渡し・申し送り）を、1件1行で「やり取りログ」に足す。
  // スタッフは普段どおりアプリを使うだけで、日々の記録がたまっていく。顧客IDも付けるので、顧客ごとに時系列で追える。
  // 他の人の画面での変更は、その人の画面が記録する（読み込んだ値を「記録済み」として覚え、二重に記録しない）。
  var ACTIVITY_LIST = "やり取りログ";
  var ACTIVITY_KIND_LABEL = { inquiry: "問い合わせ", wontask: "システム構築", ops: "運用", task: "仕事" };
  var HANDOVER_QUIET_MS = 90000;   // 申し送りは書いている途中で記録しないよう、手が止まってから記録する
  var activityListId = null;
  var handoverTimers = {};

  async function resolveActivityList() {
    try {
      var res = await graph("/sites/" + siteId + "/lists?$filter=" + encodeURIComponent("displayName eq '" + ACTIVITY_LIST + "'"));
      activityListId = res.value && res.value[0] ? res.value[0].id : null;
      if (activityListId) {
        var colRes = await graph("/sites/" + siteId + "/lists/" + activityListId + "/columns?$select=name");
        var set = {};
        (colRes.value || []).forEach(function (c) { set[c.name] = true; });
        listColumns.__activity = set;
      }
    } catch (e) { log("activity list lookup failed: " + e.message); }
    // 画面には出さず、マネージャー（チャット）だけが読み書きする表（2026-10-22：スタッフが作業するサイトの URL）
    for (var i = 0; i < CHAT_ONLY_LISTS.length; i++) {
      try {
        var r2 = await graph("/sites/" + siteId + "/lists?$filter=" + encodeURIComponent("displayName eq '" + CHAT_ONLY_LISTS[i] + "'"));
        if (r2.value && r2.value[0]) chatOnlyListIds[CHAT_ONLY_LISTS[i]] = r2.value[0].id;
      } catch (e) { log("list lookup failed (" + CHAT_ONLY_LISTS[i] + "): " + e.message); }
    }
  }
  // マネージャー（チャット）が読める表。仕事管理の画面に出ない表も、データベースとして読めるようにする（2026-11-18 代表の指定）
  var CHAT_ONLY_LISTS = ["作業サイト", "取引先", "案件", "注文", "日ごとの数字", "売上", "目標と数字", "数字の記録", "発信", "試していること", "マーケティングの道具", "ノウハウ", "データの置き場所", "カルテ", "約束", "学び"];
  var chatOnlyListIds = {};

  function snapshotActivity(card, f) {
    var hist = [];
    try { hist = JSON.parse(f.History || "[]"); } catch (e) { hist = []; }
    card._logSnap = { hist: hist.length, handover: f.Handover || "" };
  }

  function activityBase(card, kind, fields) {
    var customer = kind === "ops" ? (fields.Customer || "") : kind === "task" ? (fields.Related || "") : (fields.Company || "");
    return {
      Title: (ACTIVITY_KIND_LABEL[kind] || kind) + "：" + (fields.Title || "").slice(0, 80),
      OccurredAt: new Date().toISOString(),
      Channel: "仕事管理アプリ",
      // 問い合わせ・構築・運用はできるAIチーム＋の仕事。仕事一覧はカードの「事業」（未設定は社内・共通）
      Business: kind === "task" ? (fields.Business || "社内・共通") : "業務改善・DX支援",
      Direction: "社内",
      Customer: customer,
      CustomerId: fields.CustomerId || "",
      Staff: fields.Owner && fields.Owner !== "未定" ? fields.Owner : "",
      Subject: (fields.Title || "").slice(0, 200),
      SourceLink: "",
      SourceId: "app:" + kind + ":" + (card.getAttribute("data-item-id") || "") + ":" + Date.now() + ":" + Math.floor(Math.random() * 1000)
    };
  }

  async function postActivity(item) {
    if (!activityListId) return;
    try { await linkFields(item, [item.Title, item.Subject, item.Summary, item.Customer].join("\n")); } catch (e) { log("link failed: " + e.message); }
    var cols = listColumns.__activity;
    if (cols) for (var k in item) if (!cols[k]) delete item[k];
    try {
      await graph("/sites/" + siteId + "/lists/" + activityListId + "/items", { method: "POST", body: { fields: item } });
    } catch (e) { log("activity log failed: " + e.message); }
  }

  // 保存のたびに呼ぶ。読み込んだとき（または前回記録したとき）からの増えた分だけを記録する
  function logActivity(card, kind, fields) {
    if (!activityListId || !ACTIVITY_KIND_LABEL[kind]) return;
    var snap = card._logSnap;
    if (!snap) { snapshotActivity(card, fields); return; }
    var hist = [];
    try { hist = JSON.parse(fields.History || "[]"); } catch (e) { hist = []; }
    if (hist.length > snap.hist) {
      // 履歴は新しいものが先頭に入る
      hist.slice(0, hist.length - snap.hist).reverse().forEach(function (h) {
        var item = activityBase(card, kind, fields);
        item.Summary = (h.action || "") + (h.status ? " → " + h.status : "") + (h.due ? "（" + h.due + "）" : "") + (h.memo ? "\n" + h.memo : "");
        postActivity(item);
      });
      // バトンを渡したときの申し送りは履歴に含まれるので、申し送りとしては重ねて記録しない
      snap.handover = fields.Handover || "";
    }
    snap.hist = hist.length;

    var key = card.getAttribute("data-item-id");
    if ((fields.Handover || "") !== snap.handover && key) {
      clearTimeout(handoverTimers[key]);
      handoverTimers[key] = setTimeout(function () {
        var now = textOf(getRoleEl(card, "handover"));
        now = now.trim();
        if (!now || now === snap.handover) return;
        snap.handover = now;
        var item = activityBase(card, kind, collectFields(card, kind));
        item.Summary = "申し送り：" + now;
        postActivity(item);
      }, HANDOVER_QUIET_MS);
    }
  }

  // Customer列を足す前の運用状況カードは、顧客名がTitleにしか入っていない。
  // そのまま読むと顧客名が空欄になるので、Titleから戻す。次の保存でCustomerにも入る。
  function applyItemFields(card, kind, f) {
    var map = FIELD_MAP[kind];
    for (var col in map) writeField(card, kind, map[col], f[col]);
    // Teams への返信は「保存した値からの変化」で決めるので、読み込んだ値を覚えておく（他の人の変更で二重に返信しないように）
    if (kind === "task") card._last = { owner: f.Owner || "", status: f.Status || "" };
    // ここまでの履歴・申し送りは記録済みとみなす（他の人の画面で起きたことを、こちらで二重に記録しない）
    if (ACTIVITY_KIND_LABEL[kind]) snapshotActivity(card, f);
    if (kind === "ops" && !f.Customer && f.Title && f.Title !== "無題") {
      writeField(card, kind, FIELD_MAP.ops.Customer, f.Title);
    }
  }

  function buildCardFromItem(kind, item) {
    var card = window.__app.buildCard(kind);
    if (!card) return null;
    card.setAttribute("data-item-id", item.id);
    var f = item.fields || {};
    // SharePoint に入った日時（カードの「📥 いつ追加」に使う。履歴は消せるので、こちらを先に見る）
    var created = item.createdDateTime || f.Created || "";
    if (created) card.setAttribute("data-created", created);
    if (kind === "inquiry" && f.SrcId) card.setAttribute("data-src-id", f.SrcId);
    applyItemFields(card, kind, f);
    renderHistory(card, f.History);
    if (f.Deleted) {
      card.setAttribute("data-deleted", "true");
      var del = card.querySelector('[data-role="delete"]');
      if (del) { del.setAttribute("data-role", "restoreCard"); del.textContent = "元に戻す"; }
    }
    return card;
  }

  function cardHasFocus(card) { return card.contains(document.activeElement); }

  // ---- リストの読み方（2026-12-28 代表の指定）----
  // 前は、開いたときも5秒ごとの読み直しも「$top=500」の1回だけで全部を読んでいた。仕事が500件を超え、501件目から先（新しい仕事）が
  // 画面に出なくなった（12/28：台帳係が作った #553・#554 などが出なかった）。いまは
  //  ・続き（nextLink）まで読む（graphItems）
  //  ・開いたとき、仕事は「終わっていないもの」と「最近（KEEP_DONE_DAYS 日）に動いたもの（削除も含む）」だけを読む
  //  ・5秒ごとは「前に読んだあとで変わった行」だけを読む（fields/Modified。時計のずれと保存の遅れのため2分重ねる）
  //  ・SharePoint から行ごと消された分は、SWEEP_MS ごとに番号だけを読んで画面から外す
  var KEEP_DONE_DAYS = 60, POLL_OVERLAP_MS = 120000, SWEEP_MS = 300000;
  var lastPollAt = {}, lastSweepAt = 0;
  var FILTER_HEADERS = { headers: { "Prefer": "HonorNonIndexedQueriesWarningMayFailRandomly" } };
  async function graphItems(listId, query, select) {
    var out = [], url = "/sites/" + siteId + "/lists/" + listId + "/items?" + (select || "expand=fields") + "&$top=500" + (query || "");
    while (url) {
      var res = await graph(url, query ? FILTER_HEADERS : undefined);
      out = out.concat((res && res.value) || []);
      url = res && res["@odata.nextLink"] ? res["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "") : "";
    }
    return out;
  }
  function filterQuery(f) { return "&$filter=" + encodeURIComponent(f); }
  async function loadKindItems(kind) {
    if (kind !== "task") return graphItems(listIds[kind]);
    var since = new Date(Date.now() - KEEP_DONE_DAYS * 86400000).toISOString();
    var open = await graphItems(listIds.task, filterQuery("fields/Status ne '完了'"));
    var recent = await graphItems(listIds.task, filterQuery("fields/Modified ge '" + since + "'"));
    var seen = {}, out = [];
    open.forEach(function (it) { if (it.fields && it.fields.Deleted) return; seen[it.id] = true; out.push(it); });
    recent.forEach(function (it) { if (seen[it.id]) return; seen[it.id] = true; out.push(it); });
    return out.sort(function (a, b) { return (+a.id) - (+b.id); });
  }

  async function loadAll() {
    lastSweepAt = Date.now();
    applying = true;
    for (var kind in LIST_NAMES) {
      if (!listIds[kind]) continue;
      lastPollAt[kind] = new Date(Date.now() - POLL_OVERLAP_MS).toISOString();
      var res = { value: await loadKindItems(kind) };
      var mainList = document.querySelector('[data-list="' + kind + '"]');
      var trashList = document.querySelector('[data-list="' + kind + 'Deleted"]');
      if (mainList) mainList.innerHTML = "";
      if (trashList) trashList.innerHTML = "";
      res.value.forEach(function (item) {
        var card = buildCardFromItem(kind, item);
        if (!card) return;
        if (item.fields && item.fields.Deleted) {
          if (trashList) trashList.appendChild(card);
        } else if (mainList) {
          mainList.appendChild(card);
        }
      });
    }
    applying = false;
    window.__app.applyAll();
  }

  async function pollRefresh() {
    if (applying) return;
    try {
      applying = true;
      for (var kind in LIST_NAMES) {
        if (!listIds[kind]) continue;
        var fetchedAt = Date.now();
        var since = lastPollAt[kind] || new Date(fetchedAt - SWEEP_MS).toISOString();
        var res = { value: await graphItems(listIds[kind], filterQuery("fields/Modified ge '" + since + "'")) };
        lastPollAt[kind] = new Date(fetchedAt - POLL_OVERLAP_MS).toISOString();
        res.value.forEach(function (item) {
          // 行の番号は表ごとに 1 から振られるので、表の種類（kind）も合わせて探す（2026-10-19 番号が重なって別の表の中身が入る不具合を直した）
          var existing = document.querySelector('.card[data-kind="' + kind + '"][data-item-id="' + item.id + '"]');
          if (existing) {
            // 読み始めたあとに保存したカードは、読んだ値が古いので当てはめない（2026-10-22「終わった」を2回押さないと終わらない不具合）
            if (!cardHasFocus(existing) && !pendingSave[kind + ":" + item.id] && !((savedAt[kind + ":" + item.id] || 0) >= fetchedAt)) {
              applyItemFields(existing, kind, item.fields);
              renderHistory(existing, item.fields.History);
              var deleted = !!item.fields.Deleted;
              var wasDeleted = existing.hasAttribute("data-deleted");
              if (deleted && !wasDeleted) window.__app.moveToTrash(existing);
              if (!deleted && wasDeleted) window.__app.restoreFromTrash(existing);
            }
          } else {
            var card = buildCardFromItem(kind, item);
            if (card) {
              var deleted2 = !!item.fields.Deleted;
              var list = deleted2 ? document.querySelector('[data-list="' + kind + 'Deleted"]') : document.querySelector('[data-list="' + kind + '"]');
              if (list) list.appendChild(card);
            }
          }
        });
      }
      // 行ごと消された分（アプリの削除は「削除」の印なので、ふつうは起きない）を、ときどき番号だけ読んで外す
      if (Date.now() - lastSweepAt > SWEEP_MS) {
        lastSweepAt = Date.now();
        for (var k2 in LIST_NAMES) {
          if (!listIds[k2]) continue;
          var ids = {};
          (await graphItems(listIds[k2], "", "$select=id")).forEach(function (it) { ids[it.id] = true; });
          document.querySelectorAll('.card[data-kind="' + k2 + '"]').forEach(function (c) {
            var id = c.getAttribute("data-item-id");
            if (id && !ids[id] && !cardHasFocus(c)) c.remove();
          });
        }
      }
      applying = false;
      window.__app.applyAll();
    } catch (e) {
      applying = false;
      log("poll failed: " + e.message);
    }
  }

  function isTrackedList(el) { return !!(el && el.matches && el.matches("[data-list]")); }

  var mo = new MutationObserver(function (mutations) {
    if (applying) return;
    var added = [], removed = [];
    mutations.forEach(function (m) {
      if (!isTrackedList(m.target)) return;
      m.addedNodes.forEach(function (n) { if (n.nodeType === 1 && n.classList && n.classList.contains("card")) added.push(n); });
      m.removedNodes.forEach(function (n) { if (n.nodeType === 1 && n.classList && n.classList.contains("card")) removed.push(n); });
    });
    added.forEach(function (card) {
      if (removed.indexOf(card) !== -1) return;
      if (!card.getAttribute("data-item-id")) createCard(card);
    });
    removed.forEach(function (card) {
      if (added.indexOf(card) !== -1) return;
      var itemId = card.getAttribute("data-item-id");
      var kind = card.getAttribute("data-kind");
      if (itemId) deleteCardRemote(itemId, kind);
    });
  });

  function watchLists() {
    document.querySelectorAll("[data-list]").forEach(function (list) { mo.observe(list, { childList: true }); });
  }

  // 人の操作か。読み直しの最中でも、人の操作（と、ボタンの処理が人の代わりに出す保存の合図）は捨てない。
  // 2026-10-22：5秒ごとの読み直しの最中に押した「終わった」が捨てられ、古い状態に戻っていた（2回押さないと終わらない）
  function byUser(e) { return e.isTrusted || e.byUser; }
  function watchInteractions() {
    document.body.addEventListener("click", function (e) {
      if (applying && !byUser(e)) return;
      var card = e.target.closest(".card");
      if (card) scheduleSave(card);
    });
    document.body.addEventListener("input", function (e) {
      if (applying && !byUser(e)) return;
      var card = e.target.closest(".card");
      if (card) scheduleSave(card);
    });
    document.body.addEventListener("change", function (e) {
      if (applying && !byUser(e)) return;
      var card = e.target.closest(".card");
      if (card) scheduleSave(card);
    });
    document.body.addEventListener("keydown", function (e) {
      if ((applying && !byUser(e)) || e.key !== "Enter") return;
      var card = e.target.closest(".card");
      if (card) setTimeout(function () { scheduleSave(card); }, 0);
    });
  }

  // ---- 出勤予定（Outlook）----
  // スタッフは各自のメールアドレスの予定表に出勤を入れ、busilabo@ の Outlook に重ねて表示している。
  // ここでは、サインイン中の人から見える予定表（自分の予定表＋共有されている予定表）をすべて読み、
  // 件名に「出勤」「勤務」を含む予定だけを拾う。予定表の追加・削除をしてもアプリ側の設定は要らない。
  // 予定表を読む権限は SharePoint とは別に同意が要るので、トークンも別に取る。
  var CAL_SCOPES = ["Calendars.Read", "Calendars.Read.Shared"];
  var SHIFT_REFRESH_MS = 10 * 60 * 1000;
  var SHIFT_WORD = /出勤|勤務/;
  // 代表の不在（出張・旅行・休み）。代表の予定表の終日予定の件名で判断する
  var AWAY_WORD = /出張|ツアー|旅行|休/;

  var CAL_SILENT_TIMEOUT_MS = 15000;

  async function getCalToken(interactive) {
    // ボタンを押したときは、すぐに許可の窓を開く。先に裏で試すと時間がかかり、
    // ブラウザが「押した直後ではない」と判断して窓を止めてしまう
    if (interactive) {
      var r2 = await msalApp.acquireTokenPopup({ scopes: CAL_SCOPES, account: account });
      return r2.accessToken;
    }
    try {
      // 裏での取得は返事が来ないまま止まることがあるので、時間を区切る
      var r = await Promise.race([
        msalApp.acquireTokenSilent({ scopes: CAL_SCOPES, account: account }),
        new Promise(function (_, reject) { setTimeout(function () { reject(new Error("timeout")); }, CAL_SILENT_TIMEOUT_MS); })
      ]);
      return r.accessToken;
    } catch (e) {
      var err = new Error("consent");
      err.consent = true;
      throw err;
    }
  }

  async function calGetAll(path, token) {
    var url = "https://graph.microsoft.com/v1.0" + path;
    var out = [];
    while (url) {
      var res = await fetch(url, { headers: { "Authorization": "Bearer " + token, "Prefer": 'outlook.timezone="Tokyo Standard Time"' } });
      if (!res.ok) throw new Error(res.status + " " + (await res.text()).slice(0, 200));
      var json = await res.json();
      out = out.concat(json.value || []);
      url = json["@odata.nextLink"] || "";
    }
    return out;
  }

  function ymd(d) { return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }

  // 件名「植野　出勤」→ 名前「植野」。「上田　出勤可能(坂中商店)」→ 勤務先「坂中商店」（ビジラボ以外なので other）
  function parseShiftEvent(ev) {
    var subject = (ev.subject || "").trim();
    if (ev.isCancelled || !SHIFT_WORD.test(subject)) return [];
    var name = subject.split(/[\s　]+/)[0].replace(/(さん|様)$/, "");
    if (!name || SHIFT_WORD.test(name)) return [];
    var pm = /[(（]([^)）]*)[)）]/.exec(subject);
    var place = pm ? pm[1].trim() : "";
    var other = !!place && !/ビジラボ/.test(place);
    var start = String(ev.start && ev.start.dateTime || "");
    var end = String(ev.end && ev.end.dateTime || "");
    var out = [];
    if (ev.isAllDay) {
      // 終日予定は終了日を含まない
      var d = new Date(start.slice(0, 10) + "T00:00:00");
      var last = new Date(end.slice(0, 10) + "T00:00:00");
      for (var guard = 0; d < last && guard < 31; d.setDate(d.getDate() + 1), guard++) {
        out.push({ name: name, date: ymd(d), start: "", end: "", allDay: true, place: place, other: other });
      }
    } else {
      // 「09:00」は「9:00」と出す
      var hm = function (t) { return t.slice(11, 16).replace(/^0/, ""); };
      out.push({ name: name, date: start.slice(0, 10), start: hm(start), end: hm(end), allDay: false, place: place, other: other });
    }
    return out;
  }

  // 出勤予定は2か所から読む。どちらか一方でも読めれば表示する。
  // ① スタッフの出勤：各自の個人用 Outlook（outlook.jp）の予定表に入っており、会社のアカウントからは直接読めない。
  //    Power Automate（Outlook.com コネクタ）が15分ごとに読み、案件管理キュー/shifts に1人1ファイルで置くので、それを読む。
  // ② 代表の不在（出張・ツアーなど）：busilabo@ の予定表を読む（予定表の読み取り許可が要る）。
  var SHIFT_FOLDER = "案件管理キュー/shifts";
  var SHIFT_STALE_MIN = 60;

  function shiftRange() {
    // 今週の月曜から3週間（出勤予定タブは2週間分、代表の予定は今日から2週間分を使う）
    var from = new Date();
    from.setHours(0, 0, 0, 0);
    var dow = from.getDay();
    from.setDate(from.getDate() - (dow === 0 ? 6 : dow - 1));
    var to = new Date(from);
    to.setDate(to.getDate() + 21);
    return { from: from, to: to };
  }

  async function loadShiftFiles(events, report) {
    var listing;
    try {
      listing = await graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + encodeURIComponent(SHIFT_FOLDER) + ":/children");
    } catch (e) {
      report.push({ label: "スタッフの予定表（Power Automate）", ok: false, reason: /404/.test(e.message) ? "まだ取り込まれていません（Power Automate の設定待ち）" : e.message.slice(0, 80) });
      return false;
    }
    var files = (listing.value || []).filter(function (f) { return /\.json$/i.test(f.name || ""); });
    if (!files.length) {
      report.push({ label: "スタッフの予定表（Power Automate）", ok: false, reason: "まだ取り込まれていません（Power Automate の設定待ち）" });
      return true;
    }
    for (var i = 0; i < files.length; i++) {
      var f = files[i];
      var data;
      try {
        data = await graph("/drives/" + QUEUE_DRIVE_ID + "/items/" + f.id + "/content");
      } catch (e) {
        report.push({ label: f.name, ok: false, reason: e.message.slice(0, 80) });
        continue;
      }
      var list = (data && data.events) || [];
      var matched = 0;
      list.forEach(function (ev) {
        var parsed = parseShiftEvent({
          // Power Automate の書き方によって true/false が文字（"false"）で届くことがある。!! だと "false" も真になるので文字でも判定する
          subject: ev.subject, isAllDay: ev.isAllDay === true || /^true$/i.test(String(ev.isAllDay)), isCancelled: ev.isCancelled === true || /^true$/i.test(String(ev.isCancelled)),
          start: { dateTime: String(ev.start || "") }, end: { dateTime: String(ev.end || "") }
        });
        matched += parsed.length;
        Array.prototype.push.apply(events, parsed);
      });
      // 取り込みが止まっていたら（Power Automate の接続切れなど）、古いままだと分かるようにする
      var updated = data && data.updatedAt ? new Date(data.updatedAt) : null;
      var ageMin = updated && !isNaN(updated.getTime()) ? (Date.now() - updated.getTime()) / 60000 : null;
      var label = (data && data.account) || f.name.replace(/\.json$/i, "");
      if (ageMin !== null && ageMin > SHIFT_STALE_MIN) {
        report.push({ label: label, ok: false, reason: "最後の取り込みが " + Math.round(ageMin / 60) + " 時間前です。Power Automate の接続が切れていないか確認してください（予定 " + list.length + "件／うち出勤 " + matched + "件）" });
      } else {
        report.push({ label: label, ok: true, total: list.length, matched: matched });
      }
    }
    return true;
  }

  // 代表の予定をトップに出す（スタッフが代表の予定を確かめられるように）。私用の予定は件名を出さず「予定あり」にする。
  // 私用の判断は Outlook の「非公開」と、件名の言葉（Excel のスケジュールに反映するルーティンと同じ基準）
  // 2026-12-14 代表の指定：個人的そうな予定・会食も「予定あり」に（会食・忘年会・PTA・ツアー・車の用事・賞与面談などが件名のまま出ていた）
  var PRIVATE_WORD = /ジム|バンド|練習|誕生|ライブ|ヴァイオリン|バイオリン|家族|趣味|私用|プライベート|通院|病院|歯医者|会食|食事|飲み会|飲サポ|忘年会|新年会|懇親会|歓迎会|送別会|打ち上げ|二次会|宴会|ランチ|ディナー|PTA|保護者|授業参観|参観|学校行事|運動会|ツアー|旅行|帰省|タイヤ|車検|ホンダカーズ|美容院|散髪|床屋|賞与|評価面談|人事面談|健康診断|人間ドック/i;
  var PRIVATE_CATEGORY = /個人|私用|プライベート|personal|private/i;
  var REP_DAYS = 14;   // 代表の予定は2週間分（2026-10-19 代表の指定）

  function isPrivateEvent(ev) {
    if (/^(private|personal|confidential)$/i.test(ev.sensitivity || "")) return true;
    if ((ev.categories || []).some(function (c) { return PRIVATE_CATEGORY.test(c); })) return true;
    return PRIVATE_WORD.test(ev.subject || "");
  }

  function collectRepSchedule(list, repEvents) {
    var from = new Date();
    from.setHours(0, 0, 0, 0);
    var to = new Date(from);
    to.setDate(to.getDate() + REP_DAYS);
    list.forEach(function (ev) {
      if (ev.isCancelled || SHIFT_WORD.test(ev.subject || "")) return;
      var priv = isPrivateEvent(ev);
      var title = priv ? "予定あり" : (ev.subject || "（件名なし）");
      var place = priv ? "" : ((ev.location && ev.location.displayName) || "");
      var start = String(ev.start && ev.start.dateTime || "");
      var end = String(ev.end && ev.end.dateTime || "");
      if (ev.isAllDay) {
        var d = new Date(start.slice(0, 10) + "T00:00:00");
        var last = new Date(end.slice(0, 10) + "T00:00:00");
        for (var guard = 0; d < last && guard < 62; d.setDate(d.getDate() + 1), guard++) {
          if (d >= from && d < to) repEvents.push({ date: ymd(d), start: "", end: "", allDay: true, title: title, place: place, private: priv });
        }
        return;
      }
      var sd = new Date(start.slice(0, 10) + "T00:00:00");
      if (sd < from || sd >= to) return;
      var hm = function (t) { return t.slice(11, 16).replace(/^0/, ""); };
      repEvents.push({ date: start.slice(0, 10), start: hm(start), end: end.slice(0, 10) === start.slice(0, 10) ? hm(end) : "", allDay: false, title: title, place: place, private: priv });
    });
    repEvents.sort(function (a, b) {
      if (a.date !== b.date) return a.date < b.date ? -1 : 1;
      if (a.allDay !== b.allDay) return a.allDay ? -1 : 1;
      var ma = a.start.split(":"), mb = b.start.split(":");
      return ((+ma[0]) * 60 + (+ma[1] || 0)) - ((+mb[0]) * 60 + (+mb[1] || 0));
    });
  }

  async function loadRepAway(events, repAway, report, interactive, repEvents) {
    var token;
    try {
      token = await getCalToken(interactive);
    } catch (e) {
      report.push({ label: "代表の予定表（出張などの不在）", ok: false, reason: "予定表を読む許可がありません" });
      return false;
    }
    var r = shiftRange();
    var range = "startDateTime=" + encodeURIComponent(r.from.toISOString()) + "&endDateTime=" + encodeURIComponent(r.to.toISOString()) +
      "&$select=subject,start,end,isAllDay,isCancelled,sensitivity,categories,location&$top=200";
    var list;
    try {
      list = await calGetAll("/me/calendar/calendarView?" + range, token);
    } catch (e) {
      report.push({ label: "代表の予定表（出張などの不在）", ok: false, reason: e.message.slice(0, 80) });
      return false;
    }
    var matched = 0;
    list.forEach(function (ev) {
      // 招待で届いた出勤の予定があれば、それも拾う
      var parsed = parseShiftEvent(ev);
      matched += parsed.length;
      Array.prototype.push.apply(events, parsed);
      if (ev.isAllDay && !ev.isCancelled && AWAY_WORD.test(ev.subject || "") && !SHIFT_WORD.test(ev.subject || "")) {
        var d = new Date(String(ev.start.dateTime).slice(0, 10) + "T00:00:00");
        var last = new Date(String(ev.end.dateTime).slice(0, 10) + "T00:00:00");
        for (var guard = 0; d < last && guard < 62; d.setDate(d.getDate() + 1), guard++) repAway[ymd(d)] = true;
      }
    });
    if (repEvents) collectRepSchedule(list, repEvents);
    report.push({ label: "代表の予定表（出張などの不在）", ok: true, total: list.length, matched: matched });
    return true;
  }

  async function loadShifts(interactive) {
    var app = window.__app;
    if (!app || !app.setOutlookShifts) return;
    var events = [];
    var repAway = {};
    var report = [];
    var repEvents = [];
    var filesOk = false, calOk = false;
    try { filesOk = await loadShiftFiles(events, report); } catch (e) { log("shift files failed: " + e.message); }
    try { calOk = await loadRepAway(events, repAway, report, interactive, repEvents); } catch (e) { log("rep calendar failed: " + (e.errorCode || e.message)); }
    if (app.setRepSchedule) app.setRepSchedule({ loaded: calOk, events: repEvents, at: new Date() });
    if (!filesOk && !calOk) {
      app.setOutlookShifts({ loaded: false, events: [], repAway: {}, at: null, needsConsent: true, error: "出勤予定を読み込めませんでした", report: report });
      return;
    }
    // 同じ予定が2か所に見えることがあるので、名前・日・時刻で重複を除く
    var seen = {};
    events = events.filter(function (e) {
      var k = e.name + "|" + e.date + "|" + e.start + "|" + e.end + "|" + e.place;
      if (seen[k]) return false;
      seen[k] = true;
      return true;
    });
    app.setOutlookShifts({ loaded: true, error: "", needsConsent: false, events: events, repAway: repAway, at: new Date(), report: report });
  }

  document.body.addEventListener("click", function (e) {
    if (e.target.closest('[data-role="connectCalendar"]')) loadShifts(true);
  });

  // 画面側が「この列は SharePoint にあるか」を確かめられるように
  window.__syncHasColumn = function (kind, name) { return !!(listColumns[kind] && listColumns[kind][name]); };
  if (window.__app) window.__app.requestVerify = requestVerify;

  async function afterSignIn() {
    document.getElementById("authGate").hidden = true;
    document.getElementById("authStatus").textContent = "";
    // 「自分の担当だけ」を出すために、サインイン中の本人を画面側へ渡す
    if (window.__app && window.__app.setCurrentUser) {
      window.__app.setCurrentUser((account && (account.name || account.username)) || "");
    }
    // 出勤予定（Outlook）は SharePoint の読み込みを待たずに始める。許可がまだなら「出勤予定」タブに許可ボタンが出る
    loadShifts(false);
    setInterval(function () { loadShifts(false); }, SHIFT_REFRESH_MS);
    await resolveSiteAndLists();
    watchLists();
    watchInteractions();
    await loadAll();
    fixRoutineBusiness();
    window.__app.applyAll();
    setInterval(pollRefresh, POLL_MS);
    loadReports();
    setInterval(loadReports, REPORT_REFRESH_MS);
    try { await ensureManualList(); await loadManuals(); } catch (e) { log("manuals failed: " + e.message); }
    watchNewVersion();
    setInterval(loadManuals, 10 * 60 * 1000);
    loadLiloStatus();
    setInterval(loadLiloStatus, LILO_REFRESH_MS);
    window.__lilo = { refresh: loadLiloStatus };
    loadAmazonStatus();
    setInterval(loadAmazonStatus, LILO_REFRESH_MS);
    window.__mkt = { refresh: loadMarketingStatus };
    loadMarketingStatus();
    setInterval(loadMarketingStatus, LILO_REFRESH_MS);
    // 取引先と案件（2026-11-18 第4段）
    refreshDeals().catch(function (e) { log("deals failed: " + e.message); });
    setInterval(function () { refreshDeals().catch(function (e) { log("deals failed: " + e.message); }); }, 10 * 60 * 1000);
    // 台帳係（Azure）の見張り（2026-11-19 代表の指定）。台帳係が止まると、メールや報告が仕事にならないまま待つので、今日の画面に赤で出す
    checkLedgerHealth().catch(function (e) { log("ledger health failed: " + e.message); });
    setInterval(function () { checkLedgerHealth().catch(function (e) { log("ledger health failed: " + e.message); }); }, 10 * 60 * 1000);
    // LILOCLE のお客様の仕事の名前を、件名から「だれの・何の用件か」に付け直す（2026-11-17。今ある仕事は一度だけ）
    setTimeout(function () { retitleLiloTasks().catch(function (e) { log("retitle failed: " + e.message); }); }, 20000);
    setInterval(function () { retitleLiloTasks().catch(function (e) { log("retitle failed: " + e.message); }); }, 10 * 60 * 1000);
    await drainQueue();
    setInterval(drainQueue, QUEUE_DRAIN_MS);
    // 最終チェック：終わった仕事でまだ確かめていないもの・待ちのものを、5分ごとに確かめる（index.html の finalCheckSweep）
    setTimeout(function () { if (window.__app && window.__app.finalCheckSweep) window.__app.finalCheckSweep(); }, 60 * 1000);
    setInterval(function () { if (window.__app && window.__app.finalCheckSweep) window.__app.finalCheckSweep(); }, 5 * 60 * 1000);
  }

  // ---- 新しい版に自動で切り替える（2026-10-19）----
  // アプリを直して公開しても、開いたままの画面は古い版で動き続ける（古い版の不具合が続く・新しい表示が出ない）。
  // 5分ごとに公開中のファイルを確かめ、変わっていたら、入力中・保存待ちでないときに読み込み直す
  var VERSION_FILES = ["index.html", "sync.js", "chat.js"];
  var versionBase = null;
  async function versionStamp() {
    var parts = [];
    for (var i = 0; i < VERSION_FILES.length; i++) {
      var res = await fetch(VERSION_FILES[i] + "?v=" + Date.now(), { cache: "no-store" });
      if (!res.ok) return null;
      var t = await res.text();
      parts.push(t.length + ":" + t.slice(-200));
    }
    return parts.join("|");
  }
  function watchNewVersion() {
    if (location.protocol === "file:") return;   // 手元の試験画面では動かさない
    versionStamp().then(function (s) { versionBase = s; }, function () {});
    setInterval(async function () {
      try {
        var now = await versionStamp();
        if (!now || !versionBase || now === versionBase) return;
        var busy = Object.keys(pendingSave).length || (document.activeElement && /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName)) ||
          (document.activeElement && document.activeElement.isContentEditable);
        if (busy) return;   // 入力中・保存待ちなら次の確認まで待つ
        log("new version found, reloading");
        location.reload();
      } catch (e) { /* ネットが切れているときなどは次の確認で */ }
    }, 5 * 60 * 1000);
  }

  // ---- マニュアル（2026-10-18）----
  // SharePoint のリスト「マニュアル」。仕事の種類（事業×種類）ごとに1件。State：下書き（AI が作った）／正式（代表が確認した）。
  // 仕事が終わったとき、その種類のマニュアルが無ければ「マネージャー」（Azure の manual）が下書きを作り、代表あての確認の仕事を入れる。
  // あれば、終わった仕事をもとに書き直し（直すほどでなければそのまま）、直したところを代表に知らせる。更新の記録は Suggestion 列に残す
  var MANUAL_LIST = "マニュアル";
  var MANUAL_ENDPOINT = "https://busilabo-work-chat.azurewebsites.net/api/manual";
  var manualListId = null;
  var MANUAL_SKIP = ["代表の確認", "毎日の確認", "未分類", ""];
  async function ensureManualList() {
    var res = await graph("/sites/" + siteId + "/lists?$filter=" + encodeURIComponent("displayName eq '" + MANUAL_LIST + "'"));
    if (res.value && res.value[0]) { manualListId = res.value[0].id; return; }
    try {
      var made = await graph("/sites/" + siteId + "/lists", { method: "POST", body: {
        displayName: MANUAL_LIST,
        description: "仕事の種類ごとのマニュアル（マネージャーが下書き、代表が確認して正式にする）",
        list: { template: "genericList" },
        columns: [
          { name: "Business", text: {} },
          { name: "Category", text: {} },
          { name: "Body", text: { allowMultipleLines: true, linesForEditing: 20 } },
          { name: "State", choice: { choices: ["下書き", "正式"], displayAs: "dropDownMenu" } },
          { name: "Suggestion", text: { allowMultipleLines: true, linesForEditing: 6 } },
          { name: "SourceTask", text: {} },
          { name: "Updater", text: {} },
          { name: "Deleted", boolean: {} }
        ]
      } });
      manualListId = made.id;
      log("manual list created");
    } catch (e) { log("manual list create failed: " + e.message); }
  }
  async function loadManuals() {
    if (!manualListId) return;
    try {
      var res = { value: await graphItems(manualListId) };
      window.__manuals = (res.value || []).filter(function (it) { return it.fields && !it.fields.Deleted; }).map(function (it) {
        var f = it.fields;
        return { id: it.id, title: f.Title || "", business: f.Business || "", category: f.Category || "", body: f.Body || "", state: f.State || "下書き", suggestion: f.Suggestion || "", sourceTask: f.SourceTask || "", webUrl: it.webUrl || "" };
      });
      if (window.__app && window.__app.applyAll) window.__app.applyAll();
    } catch (e) { log("manuals load failed: " + e.message); }
  }
  function manualFor(business, category) {
    return (window.__manuals || []).filter(function (m) { return m.business === business && m.category === category; })
      .sort(function (a, b) { return (a.state === "正式" ? 0 : 1) - (b.state === "正式" ? 0 : 1); })[0] || null;
  }
  async function saveManual(id, fields) {
    if (!manualListId) throw new Error("マニュアルのリストがありません");
    if (id) await graph("/sites/" + siteId + "/lists/" + manualListId + "/items/" + id + "/fields", { method: "PATCH", body: fields });
    else id = (await graph("/sites/" + siteId + "/lists/" + manualListId + "/items", { method: "POST", body: { fields: fields } })).id;
    await loadManuals();
    return id;
  }
  // 仕事が終わったとき（この画面で「完了」にしたときだけ。読み直しでは動かない）
  var manualBusy = {};
  async function manualOnComplete(card) {
    var business = roleValS(card, "business") || "社内・共通", category = roleValS(card, "category");
    var key = taskKeyOf(card);
    if (MANUAL_SKIP.indexOf(category) !== -1 || /^(recur:|manual:|manual-update:|manual-review:)/.test(key) || !manualListId) return;
    var mk = business + "|" + category;
    if (manualBusy[mk]) return;
    manualBusy[mk] = true;
    try {
      var existing = manualFor(business, category);
      var hist = Array.prototype.slice.call(card.querySelectorAll("[data-history] .history-entry")).slice(0, 15).map(function (h) { return textOf(h).replace(/\s+/g, " ").replace(/×/g, "").trim(); });
      var token = await getToken();
      var res = await fetch(MANUAL_ENDPOINT, { method: "POST", headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" }, body: JSON.stringify({
        mode: existing ? "improve" : "draft", business: business, category: category,
        task: { content: roleValS(card, "content"), handover: roleValS(card, "handover"), history: hist },
        existing: existing ? existing.body : ""
      }) });
      if (!res.ok) { log("manual: " + res.status); return; }
      var out = await res.json();
      var src = "仕事 " + card.getAttribute("data-item-id") + "：" + roleValS(card, "content").split("\n")[0].slice(0, 60);
      if (!existing && out.body) {
        var id = await saveManual(null, { Title: business + "／" + category, Business: business, Category: category, Body: out.body, State: "下書き", SourceTask: src, Updater: "マネージャー" });
        await addManualReview(id, business + "／" + category, "新しく作った", out.oneLine || "「" + roleValS(card, "content").split("\n")[0].slice(0, 30) + "」の仕事から、やり方を書き起こしました");
      } else if (existing && out.changed && out.body) {
        // 終わった仕事から、マニュアルを書き直す（2026-10-18 代表の指定「随時更新」）。
        // 正式のマニュアルも書き直し、代表に「何を直したか」を知らせる（前の版は SharePoint の版の履歴から戻せる）
        var stamp = new Date().toLocaleDateString("ja-JP");
        var changes = String(out.changes || "").trim();
        await saveManual(existing.id, {
          Body: out.body, Updater: "マネージャー（" + src + "）",
          Suggestion: ((existing.suggestion ? existing.suggestion + "\n" : "") + "・" + stamp + " 更新（" + src + "）\n" + changes).slice(-4000)
        });
        // 「ひとこと」（小学生でも分かる一文。Azure manual が書く 2026-11-12）があればそれ、なければ変更点の1つ目を短く
        await addManualReview(existing.id, business + "／" + category, existing.state === "正式" ? "直した" : "下書きを直した", out.oneLine || plainChanges(changes));
      }
    } catch (e) { log("manual on complete failed: " + e.message); }
    finally { manualBusy[mk] = false; }
  }
  function roleValS(card, role) { var el = getRoleEl(card, role); return el ? (el.value !== undefined && el.tagName !== "DIV" ? el.value : textOf(el)) : ""; }

  // ---- マニュアルの確認（2026-11-06 代表の指定「中身が分かりづらい」「いくつも仕事になると困る」）----
  // マニュアルを作った・直したことは、代表あての仕事「📘 マニュアルの確認」1つに一覧で入れる（目印 manual-review:…）。
  // 1件1行「・{マニュアルの番号}｜{事業／種類}｜{M/D} {作った・直した}｜{何を直したかの一言}」。
  // 仕事のかんたん表示で1件ずつ「✅ これでよい」（下書きは正式にする）／「🗑 いらない」を押し、全部決まると自動で完了する
  var REVIEW_HEAD = "【確認するマニュアル】";
  var REVIEW_LINE = /^・(\d+)｜([^｜]*)｜([^｜]*)｜(.*)$/;
  function plainChanges(changes) {
    var lines = String(changes || "").split("\n").map(function (s) { return s.replace(/^\s*[-・*●]\s*/, "").trim(); }).filter(Boolean);
    if (!lines.length) return "やり方を少し書き足しました";
    var first = lines[0].replace(/^(手順\d+に、?|「[^」]+」に、?)/, "").replace(/を追加した$|を追加しました$/, "を足しました");
    return (first.length > 70 ? first.slice(0, 70) + "…" : first) + (lines.length > 1 ? "（ほか" + (lines.length - 1) + "つ）" : "");
  }
  function openManualReview() {
    return taskCards().filter(function (c) { return /^manual-review:/.test(taskKeyOf(c)) && isOpenTask(c); })[0] || null;
  }
  function reviewText(lines) {
    return "📘 マニュアルの確認\n" +
      "AI が、終わった仕事をもとに「仕事のやり方（マニュアル）」を作ったり直したりしました。次にその仕事をする人が読みます。\n" +
      "1件ずつ読んで、よければ「✅ これでよい」、要らなければ「🗑 いらない」を押してください。全部決めると、この仕事は自動で終わります。\n" +
      REVIEW_HEAD + "\n" + lines.join("\n");
  }
  function reviewLinesOf(card) {
    return roleValS(card, "content").split("\n").filter(function (l) { return REVIEW_LINE.test(l.trim()); }).map(function (l) { return l.trim(); });
  }
  function setReviewLines(card, lines) {
    applying = true;
    writeField(card, "task", FIELD_MAP.task.Content, reviewText(lines));
    applying = false;
    scheduleSave(card);
  }
  async function addManualReview(manualId, label, kind, summary, key) {
    var d = new Date(), line = "・" + manualId + "｜" + label + "｜" + (d.getMonth() + 1) + "/" + d.getDate() + " " + kind + "｜" + String(summary || "").replace(/[｜\n]/g, " ");
    var open = openManualReview();
    if (open) {
      var lines = reviewLinesOf(open).filter(function (l) { return REVIEW_LINE.exec(l)[1] !== String(manualId); });
      lines.push(line);
      setReviewLines(open, lines);
      addNote(open, "確認するマニュアルが増えた", label + "（" + kind + "）");
      return open;
    }
    return await createTaskOnce(key || "manual-review:" + Date.now(), {
      Title: "マニュアルの確認", Priority: "低", Owner: "坂中", Business: "社内・共通", Category: "代表の確認", Requester: "マネージャー",
      Content: reviewText([line])
    }, "マニュアルの確認", label + "（" + kind + "）");
  }
  // かんたん表示のボタンから。ok＝これでよい（下書きなら正式にする）／drop＝いらない（マニュアルを削除済みにする）
  async function reviewManual(card, manualId, ok) {
    var m = (window.__manuals || []).filter(function (x) { return x.id === String(manualId); })[0];
    if (ok && m && m.state !== "正式") await saveManual(m.id, { State: "正式", Updater: "坂中（確認済み）" });
    if (!ok && m) await saveManual(m.id, { Deleted: true });
    var lines = reviewLinesOf(card).filter(function (l) { return REVIEW_LINE.exec(l)[1] !== String(manualId); });
    setReviewLines(card, lines);
    addNote(card, ok ? "マニュアルを確認した" : "マニュアルをいらないとした", m ? m.title : "マニュアル " + manualId);
    if (!lines.length && window.__app && window.__app.setTaskStatus) {
      window.__app.setTaskStatus(card, "完了");
      addNote(card, "完了にする", "確認するマニュアルがなくなりました");
    }
  }
  // 前の作り（マニュアルごとの確認の仕事 manual:<id>／manual-update:<id>）が開いていれば、1つの「マニュアルの確認」にまとめ直す
  var reviewMigrated = false;
  async function migrateManualReviews() {
    if (reviewMigrated || !listIds.task) return;
    reviewMigrated = true;
    var olds = taskCards().filter(function (c) { return /^(manual|manual-update):\d+$/.test(taskKeyOf(c)) && isOpenTask(c); });
    for (var i = 0; i < olds.length; i++) {
      var c = olds[i], mm = /^(manual|manual-update):(\d+)$/.exec(taskKeyOf(c));
      var m = (window.__manuals || []).filter(function (x) { return x.id === mm[2]; })[0];
      var content = roleValS(c, "content");
      var label = m ? m.business + "／" + m.category : content.split("\n")[0].replace(/^[^：]*：/, "");
      var summary = mm[1] === "manual" ? "仕事のやり方を新しく書き起こしました（まだ下書き）" : plainChanges((content.split("直したところ：")[1] || "").split("\n\n")[0]);
      // 別のパソコンが同時にまとめていて、まとめ先がまだ画面に無いときは、次に開いたときに回す
      if (!(await addManualReview(mm[2], label, mm[1] === "manual" ? "新しく作った" : "直した", summary, "manual-review:matome"))) { reviewMigrated = false; return; }
      window.__app.setTaskStatus(c, "完了");
      addNote(c, MERGED_DROP, "「マニュアルの確認」の仕事にまとめました");
    }
  }

  // 「AIに聞く」（マネージャー、chat.js）が使う操作。追加・保存は既存の仕組み（重複防止・やり取りログ）をそのまま通す
  window.__chatOps = {
    getToken: getToken,
    createTask: createTaskItem,
    addNote: addNote,
    scheduleSave: scheduleSave,
    writeField: writeField,
    fieldMap: FIELD_MAP,
    textOf: textOf,
    graph: function (p, o) { return graph(p, o); },
    siteId: function () { return siteId; },
    lists: function () {
      var out = {};
      for (var k in LIST_NAMES) if (listIds[k]) out[LIST_NAMES[k]] = listIds[k];
      if (manualListId) out[MANUAL_LIST] = manualListId;
      if (activityListId) out["やり取りログ"] = activityListId;
      for (var n in chatOnlyListIds) out[n] = chatOnlyListIds[n];
      return out;
    },
    saveManual: saveManual,
    reloadManuals: loadManuals,
    // データベースのいまの要約（Azure の台帳係が15分ごとに書く「データベース/いまの台帳.json」）
    summary: function () { return graph("/drives/" + QUEUE_DRIVE_ID + "/root:/" + encodeURIComponent("データベース") + "/" + encodeURIComponent("いまの台帳.json") + ":/content"); }
  };
  // onComplete は「✅ 終わった」とチャットの「完了にする」から呼ぶ
  window.__manualOps = { save: saveManual, manualFor: manualFor, onComplete: manualOnComplete, review: reviewManual, reviewLine: REVIEW_LINE };
  window.__inquiryOps = { hold: inquiryHoldOf, promote: promoteInquiry, HOLD: INQ_HOLD };

  async function boot() {
    await msalApp.initialize();
    var started = false;
    var start = function () { started = true; afterSignIn(); };
    document.getElementById("signInBtn").onclick = function () {
      document.getElementById("authStatus").textContent = "サインイン中…";
      // 予定表を読む権限もここでまとめて受け取る（管理者の同意済みなので、確認の窓は出ない）
      msalApp.loginPopup({ scopes: SCOPES, extraScopesToConsent: CAL_SCOPES, loginHint: account && account.username }).then(function (result) {
        account = result.account;
        signInShown = false;
        // すでに一度読み込みを始めていた（途中でサインインが切れた）ときは、読み込み直して最初からやり直す
        if (started) { window.location.reload(); return; }
        start();
      }).catch(function (e) {
        document.getElementById("authStatus").textContent = "サインインに失敗しました: " + e.message;
      });
    };
    // 自動の作り直し（下）から戻ってきたとき
    var REDIRECT_FLAG = "busilabo.authRedirectTried";
    var back = null;
    try {
      back = await msalApp.handleRedirectPromise();
    } catch (e) { log("redirect result failed: " + (e.errorCode || e.message)); }
    if (back && back.account) account = back.account;
    var accounts = msalApp.getAllAccounts();
    if (!account && accounts.length) account = accounts[0];
    if (!account) return;   // 初めて開いたPC：サインイン画面のボタンから
    try {
      await msalApp.acquireTokenSilent({ scopes: SCOPES, account: account });
      try { sessionStorage.removeItem(REDIRECT_FLAG); } catch (e) { /* ignore */ }
      start();
    } catch (e) {
      // サインインの合鍵（約24時間で切れる）を、Microsoft のページへ一瞬移動して作り直す。
      // ブラウザが「サインインしたまま」を覚えていれば、パスワードもボタン操作も要らずに戻ってくる。
      // 裏の小さな窓での作り直しはブラウザの追跡防止で止められやすいので、この方法にしている。
      // 1回試してだめなら（覚えていない・パスワードが要る）、サインイン画面を出す（行ったり来たりを繰り返さない）
      var tried = false;
      try { tried = sessionStorage.getItem(REDIRECT_FLAG) === "1"; } catch (e2) { /* ignore */ }
      if (!tried) {
        try { sessionStorage.setItem(REDIRECT_FLAG, "1"); } catch (e2) { /* ignore */ }
        document.getElementById("authStatus").textContent = "サインインを更新しています…";
        msalApp.acquireTokenRedirect({ scopes: SCOPES, account: account, loginHint: account.username });
        return;
      }
      try { sessionStorage.removeItem(REDIRECT_FLAG); } catch (e2) { /* ignore */ }
      showSignInAgain();
    }
  }

  boot();
})();
