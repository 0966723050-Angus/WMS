(function () {
  "use strict";

  var state = {
    data: null,
    orderIndex: null, // orderNo -> { project, order }
  };

  // per-order search / status-filter state, keyed by orderNo (used by the standalone order page)
  var materialFilterState = {};
  // per-project search / status-filter state, keyed by project code (used by the project page)
  var projectFilterState = {};

  // Excel 輸出設定:文字一律寫進共用字串表(sharedStrings)並壓縮,和 Excel 自己存的格式一樣。
  // SheetJS 預設把文字寫成 t="str"(公式結果字串)且沒有共用字串表,BarTender 讀取會出現
  // 「無法將類型 'rxo190c.TWL' 的物件轉換為類型 'rxo190c.TBd'」,要先用 Excel 開啟存檔才讀得到。
  var XLSX_OPTS = { bookSST: true, compression: true };

  function esc(v) {
    if (v === null || v === undefined) return "";
    return String(v)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function fmtNum(v) {
    if (v === null || v === undefined || v === "") return "";
    var n = Number(v);
    if (isNaN(n)) return esc(v);
    return n.toLocaleString("zh-Hant");
  }

  // 單位成本:四捨五入到整數顯示;沒有資料顯示「-」
  function fmtCost(v) {
    if (v === null || v === undefined || v === "") return "-";
    var n = Number(v);
    if (isNaN(n)) return esc(v);
    return n.toLocaleString("zh-Hant", { maximumFractionDigits: 0 });
  }

  function joinLines(arr) {
    if (!arr || !arr.length) return "";
    return arr.join("\n");
  }

  // 製令狀態各用不同底色(使用者指定);物料的已到料 / 未到料維持綠 / 紅
  var ORDER_STATUS_CLASS = { "未生產": "status-idle", "已領料": "status-issued", "完全領料": "status-fullissue",
                             "生產中": "status-wip", "已完工": "status-complete", "指定完工": "status-forced" };
  function statusPillClass(status) {
    if (status === "已到料") return "status-arrived";
    if (status === "未到料") return "status-pending";
    return ORDER_STATUS_CLASS[String(status || "").trim()] || "status-neutral";
  }

  // 某製令下物料的到料狀況:已到料項數 / 未到料項數
  function arrivalCounts(orderNo) {
    var arrived = 0, pending = 0;
    (state.data.materials[orderNo] || []).forEach(function (r) {
      if (r.arrivalStatus === "已到料") arrived++; else pending++;
    });
    return { arrived: arrived, pending: pending };
  }

  function buildOrderIndex(data) {
    var idx = {};
    data.projects.forEach(function (p) {
      p.orders.forEach(function (o) {
        idx[o.orderNo] = { project: p, order: o };
      });
    });
    return idx;
  }

  function el(html) {
    var t = document.createElement("template");
    t.innerHTML = html.trim();
    return t.content.firstElementChild;
  }

  function getFilterState(orderNo) {
    if (!materialFilterState[orderNo]) {
      materialFilterState[orderNo] = { query: "", status: "", issueStatus: "", poStatus: "", matType: "", overdue: "" };
    }
    return materialFilterState[orderNo];
  }

  function getProjectFilterState(code) {
    if (!projectFilterState[code]) {
      projectFilterState[code] = { query: "", status: "", issueStatus: "", poStatus: "", matType: "", overdue: "", prod: "" };
    }
    return projectFilterState[code];
  }

  function sectionIds(orderNo) {
    return {
      count: "count-" + orderNo,
      container: "container-" + orderNo,
    };
  }

  // 逾期 = 未到料,且有預交日(yyyy-mm-dd)早於今天
  function isOverdue(r) {
    var d = new Date(), today = new Date(d - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
    return r.arrivalStatus === "未到料" && (r.etas || []).some(function (e) { return e < today; });
  }

  function filterRows(rows, f) {
    var q = f.query.trim().toLowerCase();
    var status = f.status;
    var issueStatus = f.issueStatus;
    var poStatus = f.poStatus || "";
    var matType = f.matType || "";
    return rows.filter(function (r) {
      if (status && r.arrivalStatus !== status) return false;
      if (f.overdue && !isOverdue(r)) return false;
      if (matType && String(r.materialType || "").trim() !== matType) return false;
      if (issueStatus === "未領" && !(r.remainQty > 0)) return false;
      if (issueStatus === "已領" && !(r.remainQty <= 0)) return false;
      if (poStatus) {
        // 已下單 = 採購單號欄位有值;未下單 = 庫存量 < 需求量,且採購單號欄位是空白
        var hasPo = (r.poNos || []).some(function (x) { return String(x).trim() !== ""; });
        if (poStatus === "已下單" && !hasPo) return false;
        if (poStatus === "未下單" && !(!hasPo && Number(r.stockQty || 0) < Number(r.needQty || 0))) return false;
      }
      if (!q) return true;
      var haystack = [
        r.materialCode, r.materialName, r.spec, r.materialType,
        joinLines(r.poNos), joinLines(r.vendors), joinLines(r.etas), r.arrivalStatus
      ].join(" ").toLowerCase();
      return haystack.indexOf(q) !== -1;
    });
  }

  // ---------- Login (Google) / session / encrypted data ----------

  var SESSION_KEY = "wms_session";
  var session = null; // { email, name, isAdmin, key, session, exp }

  function cfg() { return window.WMS_CONFIG || {}; }

  function editEndpoint() { return cfg().editEndpoint || ""; }

  // 權限項目(帳號設定的勾選項目;伺服器端也會逐項檢查)
  var PERM_DEFS = [
    { key: "admin", label: "名單管理" },
    { key: "edit", label: "儲位編輯" },
    { key: "receive", label: "收料" },
    { key: "ret", label: "退料" },
    { key: "erp_receipt", label: "ERP:進貨單簽核" },
    { key: "erp_return", label: "ERP:退貨單簽核" },
    { key: "erp_sign", label: "ERP:待簽核表單簽核" },
    { key: "erp_wms", label: "ERP:WMS更新" },
    { key: "erp_mo", label: "ERP:製造命令查詢" },
    { key: "erp_po", label: "ERP:採購單查詢" },
    { key: "erp_sales", label: "ERP:銷貨單查詢" },
    { key: "erp_co", label: "ERP:客戶訂單查詢" },
    { key: "erp_inv", label: "ERP:庫存異動查詢" },
    { key: "cost", label: "庫存單位成本" },
    { key: "label", label: "標籤" },
    { key: "scan", label: "掃描(手機;收料需另開收料)" },
    { key: "sign_progs", label: "待簽核:編輯表單清單" },
    { key: "sign_del", label: "待簽核:刪除項目" },
    { key: "logi_del", label: "物流:刪除項目" },
    { key: "dev_edit", label: "裝置構成表:匯入/修改" },
    { key: "stk_lead", label: "盤點:WMS主管" },
    { key: "stk_owner", label: "盤點:負責人" }
  ];
  var PERM_DEFAULT_NEW = { admin: false, edit: true, receive: true, ret: false, erp_receipt: false, erp_return: false, erp_sign: false, erp_wms: false, erp_mo: false, erp_po: false, erp_sales: false, erp_co: false, erp_inv: false, cost: false, label: true, scan: true, sign_progs: false, sign_del: false, logi_del: false, dev_edit: false, stk_lead: false, stk_owner: false };

  function can(perm) { return !!(session && session.perms && session.perms[perm]); }

  // 「待簽核表單」頁所有登入同仁都能進(權限 erp_sign 只管該頁的「確認」鍵),所以 ERP 頁一律可進
  function canSeeErp() { return !!session; }

  // 舊版登入資料沒有 perms:管理者視為全部權限,其他人視為只有儲位編輯
  function withPerms(s) {
    if (s && !s.perms) {
      s.perms = {};
      PERM_DEFS.forEach(function (d) { s.perms[d.key] = s.isAdmin ? true : !!PERM_DEFAULT_NEW[d.key]; });
    }
    return s;
  }

  function loadSession() {
    try {
      var s = JSON.parse(lsGet(SESSION_KEY) || "null");
      return s && s.exp > Date.now() + 60000 && s.key && s.session ? withPerms(s) : null;
    } catch (e) { return null; }
  }

  function setSession(s) {
    session = s;
    if (!s && window.WmsDev) window.WmsDev.clearCache();
    lsSet(SESSION_KEY, s ? JSON.stringify(s) : null);
  }

  function b64ToBytes(b64) {
    var bin = atob(b64), out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  // data.enc = nonce(12) + AES-256-GCM 密文+tag;解密後是 zlib 壓縮的 JSON
  function decryptData(buf, keyB64) {
    var bytes = new Uint8Array(buf);
    return crypto.subtle.importKey("raw", b64ToBytes(keyB64), { name: "AES-GCM" }, false, ["decrypt"])
      .then(function (key) {
        return crypto.subtle.decrypt({ name: "AES-GCM", iv: bytes.slice(0, 12) }, key, bytes.slice(12));
      })
      .then(function (plain) {
        return JSON.parse(pako.inflate(new Uint8Array(plain), { to: "string" }));
      });
  }

  // 金鑰更換後(有人被停用、刪除或拿掉成本權限,伺服器會自動換金鑰),網站上的檔案要等下一次發布才換成新金鑰;
  // 這段期間先用新金鑰,解不開再用上一把(伺服器只給仍在名單內的人)
  function decryptAny(buf, keys) {
    keys = keys.filter(Boolean);
    var i = 0;
    function next(err) {
      if (i >= keys.length) return Promise.reject(err || Object.assign(new Error("no key"), { name: "OperationError" }));
      return decryptData(buf, keys[i++]).catch(next);
    }
    return next();
  }

  // 把伺服器回傳的金鑰存進 session;回傳資料金鑰 / 成本金鑰是否有變
  function takeKeys(res) {
    var dataChanged = false, costChanged = (res.costKey || "") !== (session.costKey || "");
    if (res.key && res.key !== session.key) { session.key = res.key; dataChanged = true; }
    if (res.key) session.keyPrev = res.keyPrev || "";
    session.costKey = res.costKey || "";   // 單位成本金鑰:權限被拿掉時伺服器回空字串
    session.costKeyPrev = res.costKeyPrev || "";
    return { data: dataChanged, cost: costChanged };
  }

  // 呼叫 Apps Script;服務偶爾回傳 HTML 而不是 JSON,自動重試一次
  function api(action, payload) {
    var body = JSON.stringify(Object.assign({ action: action, session: session && session.session }, payload || {}));
    function once() {
      var opts = { method: "POST", body: body };
      // 查詢輪詢:連線掛住(手機切 App、換網路)要放棄,否則永遠停在「查詢中」
      if (/^erpq_/.test(action) && window.AbortSignal && AbortSignal.timeout) opts.signal = AbortSignal.timeout(30000);
      return fetch(editEndpoint(), opts)
        .then(function (res) { return res.json(); });
    }
    return once()
      .catch(function (err) {
        // 網路問題不重試;逾時也不重試(伺服器可能已收到,重送會變成重複送出)
        if (err instanceof TypeError || err.name === "TimeoutError" || err.name === "AbortError") throw err;
        return once();
      })
      .catch(function (err) {
        if (err instanceof TypeError) throw new Error("無法連線到服務,請檢查網路");
        throw new Error("服務暫時無回應,請再試一次");
      })
      .then(function (res) {
        if (res.needLogin) {
          sessionExpired();
          throw new Error(res.error || "登入已失效,請重新登入");
        }
        return res;
      });
  }

  function sessionExpired() {
    setSession(null);
    state.data = null;
    showLogin("登入已失效,請重新登入");
  }

  function logout() {
    setSession(null);
    state.data = null;
    try { window.google && google.accounts.id.disableAutoSelect(); } catch (e) { /* 略過 */ }
    showLogin("");
  }

  function updateUserUi() {
    var info = document.getElementById("user-info");
    var adminBtn = document.getElementById("admin-btn");
    document.body.classList.toggle("logged-out", !session);
    var erpBtn = document.getElementById("erp-btn");
    if (adminBtn) adminBtn.hidden = !can("admin");
    if (erpBtn) erpBtn.hidden = !canSeeErp();
    var labelBtn = document.getElementById("label-btn");
    if (labelBtn) labelBtn.hidden = !can("label");
    var scanBtn = document.getElementById("scan-btn");
    if (scanBtn) scanBtn.hidden = !(session && can("scan") && isMobileDevice());   // 掃集貨只需 scan;掃收料標籤另需 receive
    if (!info) return;
    if (!session) { info.innerHTML = ""; return; }
    info.innerHTML = '已登入:' + esc(session.name || session.email) + ' (' + esc(session.email) + ') · <a href="#" id="logout-link">登出</a>';
    document.getElementById("logout-link").addEventListener("click", function (e) {
      e.preventDefault();
      logout();
    });
  }

  function loadGis(onReady, onFail) {
    if (window.google && google.accounts && google.accounts.id) return onReady();
    var s = document.createElement("script");
    s.src = "https://accounts.google.com/gsi/client";
    s.async = true;
    s.onload = onReady;
    s.onerror = onFail;
    document.head.appendChild(s);
  }

  function showLogin(message) {
    updateUserUi();
    var app = document.getElementById("app");
    app.innerHTML =
      '<div class="login-card">' +
        '<img class="login-logo" src="icons/atk-logo.png" alt="ATK" />' +
        '<h1><b class="cap">W</b>arehouse <b class="cap">M</b>anagement <b class="cap">S</b>ystem</h1>' +
        '<p class="login-sub">僅限授權的 ATK 同仁使用<br>請以公司 Google 帳號登入</p>' +
        '<div id="g-btn" class="g-btn"></div>' +
        '<p class="login-msg" id="login-msg">' + esc(message || "") + '</p>' +
      '</div>';
    var msg = document.getElementById("login-msg");

    if (!cfg().googleClientId || !editEndpoint()) {
      msg.textContent = "登入功能尚未設定,請聯絡管理者";
      return;
    }

    loadGis(function () {
      google.accounts.id.initialize({
        client_id: cfg().googleClientId,
        auto_select: true,
        cancel_on_tap_outside: false,
        callback: function (resp) { onGoogleCredential(resp, msg); }
      });
      google.accounts.id.renderButton(document.getElementById("g-btn"), {
        theme: "outline", size: "large", shape: "pill", text: "signin_with", locale: "zh-TW"
      });
      google.accounts.id.prompt();
    }, function () {
      msg.textContent = "無法載入 Google 登入元件,請檢查網路後重新整理";
    });
  }

  function onGoogleCredential(resp, msgEl) {
    msgEl.textContent = "驗證中…";
    api("auth", { idToken: resp.credential })
      .then(function (res) {
        if (!res.ok) throw new Error(res.error || "登入失敗");
        setSession(withPerms({ email: res.email, name: res.name, isAdmin: !!res.isAdmin, perms: res.perms, key: res.key, keyPrev: res.keyPrev || "", costKey: res.costKey || "", costKeyPrev: res.costKeyPrev || "", session: res.session, exp: res.exp }));
        startApp();
      })
      .catch(function (err) { msgEl.textContent = err.message; });
  }

  function startApp() {
    try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) { /* 不支援就略過 */ }   // 要求瀏覽器不要自動清掉登入資料
    updateUserUi();
    render();
    // 先用上次存在手機的資料出畫面(不等網路),再比對網站有沒有新版;沒有快取或解不開才照常下載
    loadData(true).then(
      function () { render(); checkDataUpdate(); },
      function () { return loadData().then(render); }
    ).catch(handleLoadError);
    refreshMe();
    startFailureWatch();
  }

  // 管理者可能在登入後才調整權限:開啟時向伺服器取得最新權限,有變動就更新畫面
  function refreshMe() {
    if (!session) return;
    api("me").then(function (res) {
      if (!res || !res.ok || !res.perms || !session) return;
      var changed = JSON.stringify(res.perms) !== JSON.stringify(session.perms);
      var keys = takeKeys(res);
      var costKeyChanged = keys.cost;
      session.perms = res.perms;
      session.isAdmin = !!res.isAdmin;
      if (res.name) session.name = res.name;
      if (res.session && res.exp) { session.session = res.session; session.exp = res.exp; }   // 伺服器順延登入有效期
      setSession(session);
      updateUserUi();
      if (keys.data && state.data) {
        loadData().then(render).catch(handleLoadError);   // 資料金鑰已更換:用新金鑰重新載入
      } else if (costKeyChanged && state.data) {
        loadCosts().then(render);
      } else if (changed && state.data) {
        render();
      }
    }).catch(function () { /* 讀不到就沿用目前權限;伺服器端仍會逐項檢查 */ });
  }

  function handleLoadError(err) {
    if (err && err.name === "OperationError") { // 解密失敗:資料金鑰已更換
      setSession(null);
      showLogin("資料金鑰已更新,請重新登入");
      return;
    }
    document.getElementById("app").innerHTML = '<div class="empty-state">資料載入失敗: ' + esc(err && err.message) + '</div>';
  }

  // ---------- Admin: 登入名單管理 ----------

  // 權限勾選方塊(新增帳號 / 編輯帳號共用)
  function permBoxesHtml(prefix, perms) {
    return '<div class="perm-grid">' + PERM_DEFS.map(function (d) {
      return '<label class="check perm-item"><input type="checkbox" data-perm="' + d.key + '" id="' + prefix + d.key + '"' +
        (perms && perms[d.key] ? ' checked' : '') + ' /> ' + esc(d.label) + '</label>';
    }).join("") + '</div>';
  }

  function readPerms(root) {
    var out = {};
    PERM_DEFS.forEach(function (d) {
      var box = root.querySelector('input[data-perm="' + d.key + '"]');
      out[d.key] = !!(box && box.checked);
    });
    return out;
  }

  function permSummaryHtml(perms) {
    var on = PERM_DEFS.filter(function (d) { return perms && perms[d.key]; });
    if (!on.length) return '<span class="perm-none">沒有任何功能權限(只能查詢)</span>';
    return on.map(function (d) { return '<span class="perm-chip">' + esc(d.label) + '</span>'; }).join("");
  }

  function renderAdmin(app) {
    if (!can("admin")) {
      location.hash = "#/";
      return;
    }
    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / 登入名單管理</div>' +
      '<h1 class="page-title">登入名單管理<span class="sub">只有名單內的 Google 帳號可以登入網站;管理者:' + esc(session.email) + '</span></h1>' +
      '<div class="admin-card">' +
        '<h3>新增帳號</h3>' +
        '<textarea id="adm-new" rows="4" placeholder="每行一個帳號,姓名可省略\n例如:\nsomeone@atk.com.tw 王小明\nother@atk.com.tw"></textarea>' +
        '<div class="perm-title">這些帳號的權限(可之後再個別修改)</div>' +
        permBoxesHtml("new-", PERM_DEFAULT_NEW) +
        '<div class="admin-actions"><button type="button" class="btn" id="adm-add">新增</button></div>' +
        '<p class="modal-msg" id="adm-msg"></p>' +
      '</div>' +
      '<p class="result-count" id="adm-count"></p>' +
      '<div id="adm-list" class="admin-list"><div class="skeleton">載入中…</div></div>' +
      '<p class="admin-note">停用或刪除帳號、或拿掉「庫存單位成本」權限後,該帳號立即不能再使用編輯與管理功能;系統也會自動更換資料金鑰並在約 1 分鐘內重新發布,之後的資料他就解不開了(他以前看過的資料無法收回)。若是直接在 Apps Script 的指令碼屬性改名單,請在電腦執行 <code>python scripts\\setup_auth.py --rotate</code> 手動更換金鑰。</p>';

    var msg = document.getElementById("adm-msg");

    document.getElementById("adm-add").addEventListener("click", function () {
      var users = document.getElementById("adm-new").value.split(/\r?\n/).map(function (line) {
        var m = line.trim().match(/^(\S+)\s*(.*)$/);
        return m ? { email: m[1], name: m[2] } : null;
      }).filter(Boolean);
      if (!users.length) { msg.textContent = "請輸入要新增的帳號"; return; }
      msg.textContent = "新增中…";
      api("admin_add", { users: users, perms: readPerms(app.querySelector(".admin-card")) }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "新增失敗");
        document.getElementById("adm-new").value = "";
        msg.textContent = "已新增 " + res.added + " 個" + (res.skipped.length ? ";略過:" + res.skipped.join("、") : "");
        renderAdminList(res.users);
      }).catch(function (err) { msg.textContent = err.message; });
    });

    document.getElementById("adm-list").addEventListener("click", function (e) {
      var btn = e.target.closest ? e.target.closest("button[data-act]") : null;
      if (!btn) return;
      var email = btn.getAttribute("data-email");
      var act = btn.getAttribute("data-act");
      var user = adminUsers.filter(function (u) { return u.email === email; })[0];
      if (!user) return;
      if (act === "edit") return openUserDialog(user);
      if (act === "toggle") return adminCall("admin_update", { email: email, enabled: !user.enabled }).catch(function () {});
      if (act === "delete" && window.confirm("確定要刪除 " + email + " ?\n刪除後此帳號將無法再登入。")) {
        adminCall("admin_delete", { email: email }).catch(function () {});
      }
    });

    api("admin_list").then(function (res) {
      if (!res.ok) throw new Error(res.error || "讀取名單失敗");
      renderAdminList(res.users);
    }).catch(function (err) {
      document.getElementById("adm-list").innerHTML = '<div class="empty-state">' + esc(err.message) + '</div>';
    });
  }

  var adminUsers = [];

  function adminCall(action, payload) {
    return api(action, payload).then(function (res) {
      if (!res.ok) throw new Error(res.error || "操作失敗");
      renderAdminList(res.users);
      return res;
    }).catch(function (err) { showToast(err.message); throw err; });
  }

  function renderAdminList(users) {
    adminUsers = users || [];
    var countEl = document.getElementById("adm-count");
    var list = document.getElementById("adm-list");
    if (!list) return;
    if (countEl) countEl.textContent = "共 " + adminUsers.length + " 個授權帳號(不含管理者)";
    if (!adminUsers.length) {
      list.innerHTML = '<div class="empty-state">名單是空的,目前只有管理者可以登入</div>';
      return;
    }
    list.innerHTML = adminUsers.map(function (u) {
      return (
        '<div class="material-card admin-user' + (u.enabled ? '' : ' disabled') + '">' +
          '<div class="material-card-top">' +
            '<div><div class="material-code">' + esc(u.email) + '</div>' +
            '<div class="material-spec">' + esc(u.name || "(未填姓名)") + '</div></div>' +
            '<span class="status-pill ' + (u.enabled ? 'status-arrived' : 'status-neutral') + '">' + (u.enabled ? '啟用' : '停用') + '</span>' +
          '</div>' +
          '<div class="perm-summary">' + permSummaryHtml(u.perms) + '</div>' +
          '<div class="admin-actions">' +
            '<button type="button" class="btn btn-secondary btn-sm" data-act="edit" data-email="' + esc(u.email) + '">編輯</button>' +
            '<button type="button" class="btn btn-secondary btn-sm" data-act="toggle" data-email="' + esc(u.email) + '">' + (u.enabled ? '停用' : '啟用') + '</button>' +
            '<button type="button" class="btn btn-secondary btn-sm btn-danger" data-act="delete" data-email="' + esc(u.email) + '">刪除</button>' +
          '</div>' +
        '</div>'
      );
    }).join("");
  }

  function openUserDialog(user) {
    var modal = el(
      '<div class="modal-backdrop">' +
        '<div class="modal" role="dialog" aria-modal="true">' +
          '<h2>編輯帳號</h2>' +
          '<label>Google 帳號(Email)<input type="text" id="usr-email" maxlength="48" value="' + esc(user.email) + '" /></label>' +
          '<label>姓名/備註<input type="text" id="usr-name" maxlength="80" value="' + esc(user.name) + '" /></label>' +
          '<label class="check"><input type="checkbox" id="usr-enabled"' + (user.enabled ? ' checked' : '') + ' /> 啟用(取消勾選即停用)</label>' +
          '<div class="perm-title">權限</div>' +
          permBoxesHtml("usr-", user.perms) +
          '<p class="modal-msg" id="usr-msg"></p>' +
          '<div class="modal-actions">' +
            '<button type="button" class="btn btn-secondary" id="usr-cancel">取消</button>' +
            '<button type="button" class="btn" id="usr-save">儲存</button>' +
          '</div>' +
        '</div>' +
      '</div>'
    );
    document.body.appendChild(modal);
    function close() { if (modal.parentNode) modal.parentNode.removeChild(modal); }
    modal.querySelector("#usr-cancel").addEventListener("click", close);
    modal.querySelector("#usr-save").addEventListener("click", function () {
      var newEmail = modal.querySelector("#usr-email").value.trim();
      var btn = modal.querySelector("#usr-save");
      btn.disabled = true;
      adminCall("admin_update", {
        email: user.email,
        newEmail: newEmail,
        name: modal.querySelector("#usr-name").value.trim(),
        enabled: modal.querySelector("#usr-enabled").checked,
        perms: readPerms(modal)
      }).then(close).catch(function (err) {
        modal.querySelector("#usr-msg").textContent = err.message;
        btn.disabled = false;
      });
    });
  }

  // ---------- Routing ----------

  function parseHash() {
    var h = location.hash.replace(/^#\/?/, "");
    var parts = h.split("/").filter(Boolean).map(decodeURIComponent);
    if (parts.length === 0) return { view: "home" };
    if (parts[0] === "project" && parts[1]) return { view: "project", code: parts[1] };
    if (parts[0] === "order" && parts[1]) return { view: "order", orderNo: parts[1] };
    if (parts[0] === "storage") return { view: "storage" };
    if (parts[0] === "admin") return { view: "admin" };
    if (parts[0] === "erp") return { view: "erp", sub: parts[1] || "" };
    if (parts[0] === "label") return { view: "label", sub: parts[1] || "" };
    if (parts[0] === "logi") return { view: "logi" };
    if (parts[0] === "pick") return { view: "pick", sub: parts[1] || "" };
    if (parts[0] === "dev") return { view: "dev", sub: parts[1] || "" };
    if (parts[0] === "stk") return { view: "stk", sub: parts[1] || "" };
    return { view: "home" };
  }

  function render() {
    signPage = null;      // 離開(或重新畫)待簽核表單頁就不再接收貼上的截圖
    if (!session) return; // 尚未登入時只顯示登入畫面
    watchRecvPending();
    var route = parseHash();
    var app = document.getElementById("app");
    if (!state.data) {
      app.innerHTML = '<div class="skeleton">載入資料中…</div>';
      return;
    }
    recvRows = [];      // 每次重畫重新編號收料鈕
    recvOrderOf = null; // 資料可能重新載入,製令對照表重建
    // 含物料表格的頁面(專案/製令)在寬螢幕上用較寬的版面,避免出現左右捲軸
    app.classList.toggle("app-wide", route.view === "project" || route.view === "order" || (route.view === "label" && !!route.sub) || (route.view === "pick" && !!route.sub) || (route.view === "erp" && !!route.sub) || (route.view === "dev" && !!route.sub) || (route.view === "stk" && !!route.sub));
    // 功能列:目前所在頁面的按鍵反白
    var navOf = { storage: "storage-btn", erp: "erp-btn", admin: "admin-btn", label: "label-btn", logi: "logi-btn", pick: "pick-btn", dev: "dev-btn", stk: "stk-btn" };
    var activeNav = navOf[route.view] || "home-btn";
    ["home-btn", "storage-btn", "erp-btn", "admin-btn", "label-btn", "logi-btn", "pick-btn", "dev-btn", "stk-btn"].forEach(function (id) {
      var b = document.getElementById(id);
      if (b) b.classList.toggle("active", id === activeNav);
    });
    if (route.view === "project") {
      renderProject(app, route.code);
    } else if (route.view === "order") {
      renderOrder(app, route.orderNo);
    } else if (route.view === "storage") {
      renderStorage(app);
    } else if (route.view === "admin") {
      renderAdmin(app);
    } else if (route.view === "erp") {
      renderErp(app, route.sub);
    } else if (route.view === "label") {
      renderLabel(app, route.sub);
    } else if (route.view === "logi") {
      renderLogi(app);
    } else if (route.view === "pick") {
      renderPick(app, route.sub);
    } else if (route.view === "stk") {
      window.WmsStk.render(app, route.sub, { api: api, esc: esc, toast: showToast, canEdit: can("stk_lead") || can("stk_owner"), stock: state.data.storageItems || [] });
    } else if (route.view === "dev") {
      window.WmsDev.render(app, route.sub, devDeps());
    } else {
      renderHome(app);
    }
    window.scrollTo(0, 0);
    updateHeaderHeightVar();
  }

  function updateHeaderHeightVar() {
    var header = document.querySelector(".sticky-head");
    if (header) {
      document.documentElement.style.setProperty("--header-height", header.offsetHeight + "px");
    }
    // 搜尋列固定在標題下方,表格欄位標題要再固定在搜尋列下方
    var toolbar = document.querySelector(".toolbar");
    document.documentElement.style.setProperty("--toolbar-height", (toolbar ? toolbar.offsetHeight : 0) + "px");
    // 製令物料明細的標題也固定:搜尋列與表格欄位標題要再往下讓出標題的高度
    var stTitle = document.querySelector(".page-title-sticky");
    document.documentElement.style.setProperty("--title-height", (stTitle ? stTitle.offsetHeight : 0) + "px");

    // 表格放得下(不需要左右捲動)時,取消表格外框的捲動容器,欄位標題才能跟著頁面上下捲動固定
    var wraps = document.querySelectorAll(".table-wrap");
    for (var i = 0; i < wraps.length; i++) {
      wraps[i].classList.remove("fits");
      if (wraps[i].scrollWidth <= wraps[i].clientWidth + 1) wraps[i].classList.add("fits");
    }
  }

  // 篩選後表格內容會重新產生,內容變動時重新計算
  var stickyTimer = null;
  function scheduleStickyUpdate() {
    if (stickyTimer) return;
    stickyTimer = requestAnimationFrame(function () { stickyTimer = null; updateHeaderHeightVar(); });
  }

  // ---------- Home ----------

  var homeQuery = "";            // 首頁「物料搜尋」的關鍵字(離開再回來仍保留)
  var HOME_MAX_ROWS = 300;       // 關鍵字太短時結果可能上千筆,最多顯示 300 筆

  // 首頁搜尋結果:跨所有製令找出符合的物料,依製令分組,格式與「物料明細」相同(含收料鍵)
  function renderHomeResults() {
    var app = document.getElementById("app");
    var list = document.getElementById("project-list");
    var box = document.getElementById("home-results");
    var countEl = document.getElementById("home-result-count");
    if (!app || !list || !box) return;

    var q = homeQuery.trim();
    app.classList.toggle("app-wide", !!q); // 物料表格需要較寬的版面
    if (!q) {
      list.hidden = false;
      box.innerHTML = "";
      countEl.textContent = "";
      return;
    }
    list.hidden = true;

    var f = { query: q, status: "", issueStatus: "" };
    var total = 0, shown = 0, orders = 0, html = "";
    state.data.projects.forEach(function (p) {
      p.orders.forEach(function (o) {
        var rows = filterRows(state.data.materials[o.orderNo] || [], f);
        if (!rows.length) return;
        total += rows.length;
        orders++;
        if (shown >= HOME_MAX_ROWS) return;
        var take = rows.slice(0, HOME_MAX_ROWS - shown);
        shown += take.length;
        html +=
          '<section class="order-section">' +
            '<div class="order-section-head">' +
              '<div>' +
                '<a class="order-link" href="#/order/' + encodeURIComponent(o.orderNo) + '">' + esc(o.orderNo) + '</a>' +
                '<div class="hit-sub">' + esc(p.code) + ' · ' + esc(p.name) + '</div>' +
                '<div class="hit-sub hit-product">' + esc(o.productCode) + (o.productName ? ' · ' + esc(o.productName) : '') + '</div>' +
              '</div>' +
              '<span class="status-pill ' + statusPillClass(o.status) + '">' + esc(o.status || "-") + '</span>' +
            '</div>' +
            buildMaterialListHtml(take) +
          '</section>';
      });
    });

    if (!total) {
      countEl.textContent = "";
      box.innerHTML = '<div class="empty-state">查無符合的物料</div>';
      return;
    }
    countEl.textContent = "共 " + total + " 筆物料,分布在 " + orders + " 筆製令" +
      (total > shown ? ",僅顯示前 " + shown + " 筆,請輸入更完整的關鍵字縮小範圍" : "");
    box.innerHTML = html;
  }

  // 專案清單(首頁與集貨頁共用):點專案展開製令
  // pickQty(集貨頁才給)= { 製令: { 項目: 已集貨量 } };製令連到集貨明細,顯示集貨進度
  function fillProjectList(list, projects, pickQty) {
    var pick = !!pickQty;
    projects.forEach(function (p) {
      var card = el(
        '<div class="project-card">' +
          '<div class="project-card-head" role="button" tabindex="0" aria-expanded="false">' +
            '<div class="project-card-main">' +
              (pick ? '<span class="project-code-link">' + esc(p.code) + '</span>'
                    : '<a class="project-code-link" href="#/project/' + encodeURIComponent(p.code) + '">' + esc(p.code) + '</a>') +
              '<span class="project-name" title="' + esc(p.name) + '">' + esc(p.name) + '</span>' +
            '</div>' +
            '<div class="project-meta">' +
              '<span class="badge-count">' + p.orders.length + ' 筆製令</span>' +
              '<svg class="chevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 6l6 6-6 6"/></svg>' +
            '</div>' +
          '</div>' +
          '<div class="order-list"></div>' +
        '</div>'
      );

      var head = card.querySelector(".project-card-head");
      var codeLink = card.querySelector(".project-code-link");
      var orderList = card.querySelector(".order-list");

      // prevent the collapse toggle from firing when the code link itself is clicked
      if (!pick) codeLink.addEventListener("click", function (e) { e.stopPropagation(); });

      function toggleCard() {
        var isOpen = card.classList.contains("open");
        if (!isOpen && !orderList.dataset.filled) {
          orderList.innerHTML = p.orders.map(function (o) {
            var c = pick ? pickProgress(o.orderNo, pickQty[o.orderNo]) : arrivalCounts(o.orderNo);
            var label = pick ? c.state : o.status || "-";
            var cls = pick ? c.cls : statusPillClass(o.status);
            return (
              '<div class="order-row">' +
                '<div class="order-main">' +
                  '<a class="order-link" href="#/' + (pick ? "pick" : "order") + '/' + encodeURIComponent(o.orderNo) + '">' + esc(o.orderNo) + '</a>' +
                  '<span class="order-product" title="' + esc(o.productCode) + (o.productName ? " · " + esc(o.productName) : "") + '">' + esc(o.productCode) + (o.productName ? " · " + esc(o.productName) : "") + '</span>' +
                  // 備註:WMS.xlsx「在線製令一覽表」H 欄,放在產品品號下一行、黃底(空白就不顯示)
                  (o.note ? '<div class="order-note-line"><span class="order-note" title="備註:' + esc(o.note) + '">' + esc(o.note) + '</span></div>' : '') +
                  '<span class="order-counts"><span class="cnt-ok">' + (pick ? "已集貨:" + c.done : "已到料:" + c.arrived) + '項</span>' +
                    '<span class="cnt-pending">' + (pick ? "待集貨:" : "未到料:") + c.pending + '項</span>' +
                    (pick ? '<span class="cnt-overdue' + (c.overdue ? ' on' : '') + '">逾期:' + c.overdue + '項</span>' : '') + '</span>' +
                  (pick ? '' : orderQtyHtml(o)) +
                '</div>' +
                '<div class="order-right"><span class="status-pill ' + cls + '">' + esc(label) + '</span></div>' +
              '</div>'
            );
          }).join("");
          orderList.dataset.filled = "1";
        }
        card.classList.toggle("open");
        head.setAttribute("aria-expanded", card.classList.contains("open") ? "true" : "false");
        if (pick) pickCode = isOpen ? "" : p.code;
      }
      head.addEventListener("click", toggleCard);
      // 鍵盤:焦點在標題列本身(不是裡面的專案代號連結)時,Enter / 空白鍵展開收合
      head.addEventListener("keydown", function (e) {
        if (e.target !== head) return;
        if (e.key === "Enter" || e.key === " ") { e.preventDefault(); toggleCard(); }
      });

      list.appendChild(card);
      if (pick && p.code === pickCode) toggleCard();
    });
  }

  function devDeps() { return { api: api, esc: esc, toast: showToast, canEdit: can("dev_edit"), projects: (state.data && state.data.projects) || [] }; }

  function renderHome(app) {
    var projects = state.data.projects;
    var totalOrders = projects.reduce(function (s, p) { return s + p.orders.length; }, 0);

    var html = '';
    html += '<h1 class="page-title">在線專案一覽表<span class="sub">共 ' + projects.length + ' 個專案 / ' + totalOrders + ' 筆製令</span></h1>';
    html += '<div class="toolbar">' +
      '<div class="search-wrap">' +
        '<input type="search" id="home-search" placeholder="搜尋所有製令的物料 (品號 / 規格 / 採購單號 / 廠商)" autocomplete="off" value="' + esc(homeQuery) + '" />' +
        '<button type="button" class="search-clear" id="home-clear" aria-label="清除搜尋"' + (homeQuery ? '' : ' hidden') + '>' +
          '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg>' +
        '</button>' +
      '</div>' +
    '</div>';
    html += '<p class="result-count" id="home-result-count"></p>';
    html += '<div id="home-results"></div>';
    html += '<div class="project-list" id="project-list"></div>';
    app.innerHTML = html;

    var homeInput = document.getElementById("home-search");
    var homeClear = document.getElementById("home-clear");
    homeInput.addEventListener("input", function (e) {
      homeQuery = e.target.value;
      homeClear.hidden = !homeQuery;
      renderHomeResults();
    });
    homeClear.addEventListener("click", function () {
      homeQuery = "";
      homeInput.value = "";
      homeClear.hidden = true;
      renderHomeResults();
      homeInput.focus();
    });

    fillProjectList(document.getElementById("project-list"), projects);

    renderHomeResults(); // 回到首頁時若還有搜尋關鍵字,直接顯示結果
  }

  // ---------- ERP 頁面(進貨單 / 製令領料單;功能建置中) ----------

  var ERP_ICONS = {
    // 進貨:箱子 + 向下箭頭
    receipt: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 8l-9-5-9 5v8l9 5 9-5z"/><path d="M3 8l9 5 9-5M12 13v8"/></svg>',
    // 領料:清單
    issue: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="3" width="14" height="18" rx="2"/><path d="M9 3v2h6V3M9 10h6M9 14h6M9 18h3"/></svg>',
    // 退貨:回復箭頭
    ret: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 14L4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 010 11H11"/></svg>',
    // 待簽核表單:打勾的清單
    sign: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="3" width="14" height="18" rx="2"/><path d="M9 3v2h6V3M9 13l2 2 4-4"/></svg>',
    // 更新:循環箭頭
    wms: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M20 12a8 8 0 01-14.3 4.9M4 12a8 8 0 0114.3-4.9"/><path d="M18.5 3v4.2h-4.2M5.5 21v-4.2h4.2"/></svg>',
    // 製造命令:工廠
    mo: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 21V10l6 4V10l6 4V6l6 3v12z"/><path d="M7 18h2M12 18h2M17 18h2"/></svg>',
    // 銷貨單:卡車
    sales: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 4h13v12H1zM14 8h4l3 3v5h-7"/><circle cx="5.5" cy="18.5" r="2"/><circle cx="17.5" cy="18.5" r="2"/></svg>',
    // 客戶訂單:文件
    co: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 3H6a2 2 0 00-2 2v14a2 2 0 002 2h12a2 2 0 002-2V9z"/><path d="M14 3v6h6M8 13h8M8 17h5"/></svg>',
    // 庫存異動:上下箭頭
    inv: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M7 4v16M3 8l4-4 4 4M17 20V4M13 16l4 4 4-4"/></svg>',
    // 廠商:大樓
    vendor: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 21V5a2 2 0 012-2h8a2 2 0 012 2v16"/><path d="M16 9h2a2 2 0 012 2v10M2 21h20M8 7h4M8 11h4M8 15h4"/></svg>',
    // 採購單:購物車
    po: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="20" r="1.5"/><circle cx="18" cy="20" r="1.5"/><path d="M2 3h3l2.6 12.4a1 1 0 001 .8h9.7a1 1 0 001-.8L21 7H6"/></svg>'
  };

  var ERP_PAGES = {};   // 目前沒有「建置中」的空白頁

  // 「進貨單簽核」「退貨單簽核」:列出清單、確認後送出請求,由電腦上的 Claude 啟動對應的 skill 在鼎新 ERP 建立並確認單據。
  // 狀態(排隊中 / 執行中 / 完成 / 失敗)由電腦端回報,顯示在按鈕下方。兩者共用同一套畫面,依 kind 切換文字與 API。
  var PUR_KINDS = {
    receipt: {
      title: "進貨單簽核", sheet: "收料", what: "收料", doneWord: "已收料", doc: "進貨單", perm: "erp_receipt",
      listApi: "receipt_list", delApi: "receipt_delete", statusApi: "puri09_status", reqApi: "puri09_request",
      btnId: "puri09-btn", noteId: "puri09-note", failKey: "wms_fail_ack",
      intro: "已收料清單明細(WMS.xlsx「收料」工作表)。按「確認」後,會依這份清單在鼎新 ERP 進貨單建立作業(PURI09)逐張建立並確認,執行期間該電腦的畫面會被自動操作。"
    },
    ret: {
      title: "退貨單簽核", sheet: "退料", what: "退料", doneWord: "已退料", doc: "退貨單", perm: "erp_return",
      listApi: "return_list", delApi: "return_delete", statusApi: "ret_status", reqApi: "ret_request",
      btnId: "ret-btn", noteId: "ret-note", failKey: "wms_fail_ack_ret",
      intro: "已退料清單明細(WMS.xlsx「退料」工作表)。按「確認」後,會依這份清單在鼎新 ERP 逐張建立並確認退貨單,執行期間該電腦的畫面會被自動操作。"
    }
  };

  function puriStatusText(res) {
    var st = res.status, when = st && st.ts ? new Date(st.ts).toLocaleString("zh-TW", { hour12: false }) : "";
    if (res.queued) return { text: "已送出,等待電腦上的 Claude 排程啟動", busy: true };
    if (!st) return { text: "", busy: false };
    if (st.state === "running") return { text: "執行中(" + when + " 起)", busy: true };
    if (st.state === "done") return { text: "上次完成(" + when + ")" + (st.msg ? ":" + st.msg : ""), busy: false };
    return { text: "上次失敗(" + when + "):" + (st.msg || ""), busy: false };
  }

  function setupPuri09(kindKey) {
    var K = PUR_KINDS[kindKey || "receipt"];
    var btn = document.getElementById(K.btnId);
    var note = document.getElementById(K.noteId);
    if (!btn || !note) return;
    var timer = null;

    function refresh() {
      api(K.statusApi).then(function (res) {
        if (!document.body.contains(btn)) return; // 已離開此頁
        if (!res.ok) { note.textContent = res.error || ""; return; }
        var s = puriStatusText(res);
        note.textContent = s.text;
        btn.disabled = s.busy;
        btn.classList.toggle("is-busy", s.busy);
        clearTimeout(timer);
        if (s.busy) timer = setTimeout(refresh, 20000); // 進行中才持續更新狀態
      }).catch(function () { /* 讀不到狀態不影響使用 */ });
    }

    // 按下「進貨單簽核」/「退貨單簽核」:先列出已收料/已退料清單明細,按「確認」才送出請求
    btn.addEventListener("click", function () {
      openPuriListDialog(kindKey || "receipt", function () { refresh(); });
    });

    refresh();
  }

  function openPuriListDialog(kindKey, onSent) {
    kindKey = kindKey || "receipt";
    var K = PUR_KINDS[kindKey], isRet = kindKey === "ret";
    var modal = el(
      '<div class="modal-backdrop">' +
        '<div class="modal modal-wide" role="dialog" aria-modal="true" aria-labelledby="rcv-title">' +
          '<h2 id="rcv-title">' + esc(K.title) + '</h2>' +
          '<p class="rcv-intro">' + esc(K.intro) + '</p>' +
          '<div class="rcv-box" id="rcv-box"><div class="skeleton">載入清單中…</div></div>' +
          '<p class="modal-msg" id="rcv-msg"></p>' +
          '<div class="modal-actions">' +
            '<button type="button" class="btn btn-secondary" id="rcv-cancel">取消</button>' +
            '<button type="button" class="btn" id="rcv-ok" disabled>確認</button>' +
          '</div>' +
        '</div>' +
      '</div>'
    );
    document.body.appendChild(modal);

    var box = modal.querySelector("#rcv-box"), msg = modal.querySelector("#rcv-msg"), okBtn = modal.querySelector("#rcv-ok");
    function close() {
      document.removeEventListener("keydown", onKey);
      if (modal.parentNode) modal.parentNode.removeChild(modal);
    }
    function onKey(e) { if (e.key === "Escape") close(); }
    document.addEventListener("keydown", onKey);
    modal.querySelector("#rcv-cancel").addEventListener("click", close);

    var curRows = [], curPend = [];

    function docText(r) { return isRet && r.dn ? ' · 進貨單 ' + esc((r.dt || "") + "-" + r.dn) : ""; }

    // kind: "sheet"(已寫入 Excel)/ "pending"(排隊中)/ "deleting"(已送出刪除,等電腦同步)
    function itemHtml(r, kind, idx) {
      var del = kind === "deleting";
      var failed = kind !== "pending" && isFailMark(r.f);
      return '<div class="rcv-item' + (kind === "pending" ? ' pending' : '') + (del ? ' deleting' : '') + (failed ? ' failed' : '') + '">' +
        '<div class="rcv-top"><span class="rcv-code">' + esc(r.c) + '</span>' +
          '<span class="rcv-qty">數量 ' + esc(fmtNum(r.q)) + '</span></div>' +
        (r.n ? '<div class="rcv-name">' + esc(r.n) + '</div>' : '') +
        '<div class="rcv-sub">' + esc(r.v) + ' · ' + esc(r.p) + docText(r) +
          (kind === "pending" ? ' <span class="pending-chip">待寫入 Excel</span>' : '') +
          (del ? ' <span class="pending-chip">刪除中,約 5 分鐘內同步到 Excel</span>' : '') + '</div>' +
        (failed ? '<div class="rcv-fail">' + esc(r.f) + '</div>' : '') +
        (del ? '' : '<button type="button" class="rcv-del" data-kind="' + kind + '" data-i="' + idx + '" aria-label="刪除這一筆">刪除</button>') +
      '</div>';
    }

    function load() {
      return api(K.listApi).then(function (res) {
        if (!res.ok) throw new Error(res.error || "讀取清單失敗");
        var snap = res.snapshot;
        curRows = (snap && snap.rows) || [];
        curPend = res.pending || [];
        var html = "";
        if (!snap) {
          html = '<div class="empty-state">尚無清單資料,電腦約每 5 分鐘同步一次,請稍後再試</div>';
        } else {
          var when = new Date(snap.ts).toLocaleString("zh-TW", { hour12: false });
          html += '<div class="rcv-count">共 ' + (snap.total || curRows.length) + ' 筆' + K.doneWord + '(清單更新:' + esc(when) + ')' +
            (snap.total > curRows.length ? ',僅列出前 ' + curRows.length + ' 筆,本次只處理列出的' : '') + '</div>';
          html += curRows.length ? curRows.map(function (r, i) { return itemHtml(r, r.del ? "deleting" : "sheet", i); }).join("")
            : '<div class="empty-state">「' + esc(K.sheet) + '」工作表目前沒有資料</div>';
        }
        if (curPend.length) {
          html += '<div class="rcv-count rcv-warn">另有 ' + curPend.length + ' 筆剛送出、尚未寫入 Excel(約 5 分鐘內寫入),不會包含在這次' + esc(K.doc) + ':</div>' +
            curPend.map(function (r, i) { return itemHtml(r, "pending", i); }).join("");
        }
        box.innerHTML = html;
        var deleting = curRows.filter(function (r) { return r.del; }).length;
        var usable = curRows.length - deleting;
        okBtn.disabled = usable < 1 || deleting > 0;   // 有刪除還沒同步到 Excel 時,先不能確認(否則會把已刪除的列也建成單據)
        if (deleting) msg.textContent = "有 " + deleting + " 筆刪除正在同步到 Excel,同步完成後才能按「確認」(約 5 分鐘內,可重新開啟清單查看)";
        else if (msg.textContent.indexOf("正在同步") !== -1) msg.textContent = "";
      }).catch(function (err) {
        if (!session) { close(); return; }
        box.innerHTML = '<div class="empty-state">' + esc(err.message) + '</div>';
      });
    }
    load();

    // 刪除清單中的一筆:已寫入 Excel 的由電腦端同步刪除 WMS.xlsx 對應列;排隊中的直接移除
    box.addEventListener("click", function (e) {
      var b = e.target.closest ? e.target.closest(".rcv-del") : null;
      if (!b || b.disabled) return;
      var kind = b.getAttribute("data-kind"), r = (kind === "pending" ? curPend : curRows)[parseInt(b.getAttribute("data-i"), 10)];
      if (!r) return;
      var what = r.c + (r.n ? " " + r.n : "") + "\n數量 " + fmtNum(r.q) + " · " + r.v + " · " + r.p +
        (isRet && r.dn ? "\n進貨單 " + (r.dt || "") + "-" + r.dn : "");
      if (!window.confirm("確定要刪除這一筆" + K.what + "嗎?\n\n" + what + "\n\n" + (kind === "pending"
        ? "這筆還沒寫入 Excel,刪除後就不會寫入。"
        : "將從 WMS.xlsx「" + K.sheet + "」工作表移除(電腦約 5 分鐘內同步,同時更新雲端硬碟),此動作無法復原。"))) return;
      b.disabled = true;
      msg.textContent = "刪除中…";
      var payload = kind === "pending"
        ? { kind: "pending", id: r.id }
        : { kind: "sheet", vendor: r.v, po: r.p, code: r.c, qty: r.q };
      if (isRet && kind !== "pending") { payload.docType = r.dt; payload.docNo = r.dn; }
      api(K.delApi, payload).then(function (res) {
        if (!res.ok) throw new Error(res.error || "刪除失敗");
        msg.textContent = "";
        showToast(kind === "pending" ? "已刪除" : "已送出刪除,稍後同步到 Excel");
        return load();
      }).catch(function (err) {
        if (!session) { close(); return; }
        msg.textContent = err.message;
        b.disabled = false;
        load();
      });
    });

    okBtn.addEventListener("click", function () {
      okBtn.disabled = true;
      msg.textContent = "送出中…";
      // 只簽核畫面上看到的這幾列;之後才寫進工作表的列留到下次
      var seen = curRows.filter(function (r) { return !r.del; }).map(function (r) {
        return { v: r.v, p: r.p, c: r.c, q: r.q, dt: r.dt, dn: r.dn };
      });
      api(K.reqApi, { rows: seen }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "送出失敗");
        close();
        showToast("已送出" + K.title + "請求");
        if (onSent) onSent();
      }).catch(function (err) {
        if (!session) { close(); return; }
        msg.textContent = err.message;
        okBtn.disabled = false;
      });
    });
  }

  // ---- 簽核失敗通知 ----
  // puri09 / 退貨單流程在 ERP 作業失敗時,會在 WMS.xlsx「收料」「退料」的「狀態」欄寫「⚠ 失敗:原因」;電腦端把它回報上來後,
  // 這裡每分鐘檢查一次,出現(新的)失敗項目就跳出回報視窗通知使用者。按「知道了」後同一批不再重複彈出。
  var failTimer = null;

  function isFailMark(s) { return !!s && /⚠|失敗/.test(String(s)); }

  function failSignature(rows) {
    return rows.map(function (r) { return [r.p, r.c, r.f, r.dn || ""].join("|"); }).sort().join(";");
  }

  function openFailureDialog(kindKey, rows, sig) {
    var K = PUR_KINDS[kindKey], isRet = kindKey === "ret";
    var modal = el(
      '<div class="modal-backdrop">' +
        '<div class="modal modal-wide" role="alertdialog" aria-modal="true" aria-labelledby="fail-title">' +
          '<h2 id="fail-title" class="fail-title">⚠ ' + esc(K.title) + '有 ' + rows.length + ' 筆失敗</h2>' +
          '<p class="rcv-intro">以下項目在 ERP 作業時失敗,資料仍留在 WMS.xlsx「' + esc(K.sheet) + '」工作表,並標記了失敗原因,請確認處理:</p>' +
          '<div class="rcv-box">' + rows.map(function (r) {
            return '<div class="rcv-item failed">' +
              '<div class="rcv-top"><span class="rcv-code">' + esc(r.c) + '</span><span class="rcv-qty">數量 ' + esc(fmtNum(r.q)) + '</span></div>' +
              (r.n ? '<div class="rcv-name">' + esc(r.n) + '</div>' : '') +
              '<div class="rcv-sub">' + esc(r.v) + ' · ' + esc(r.p) + (isRet && r.dn ? ' · 進貨單 ' + esc((r.dt || "") + "-" + r.dn) : "") + '</div>' +
              '<div class="rcv-fail">' + esc(r.f) + '</div>' +
            '</div>';
          }).join("") + '</div>' +
          '<div class="modal-actions">' +
            '<button type="button" class="btn btn-secondary" id="fail-view">查看簽核清單</button>' +
            '<button type="button" class="btn" id="fail-ok">知道了</button>' +
          '</div>' +
        '</div>' +
      '</div>'
    );
    document.body.appendChild(modal);
    function close() { if (modal.parentNode) modal.parentNode.removeChild(modal); }
    modal.querySelector("#fail-ok").addEventListener("click", function () { lsSet(K.failKey, sig); close(); });
    modal.querySelector("#fail-view").addEventListener("click", function () {
      lsSet(K.failKey, sig);
      close();
      openPuriListDialog(kindKey, null);
    });
  }

  function busyForNotice() { return !!document.querySelector(".modal-backdrop") || !!scanner; }

  function checkFailures() {
    if (!session || document.hidden || busyForNotice()) return; // 正在操作其他視窗或掃描時先不打擾,下一輪再檢查
    var kinds = Object.keys(PUR_KINDS).filter(function (k) { return can(PUR_KINDS[k].perm); });
    (function next(i) {
      if (i >= kinds.length) return;
      var kindKey = kinds[i], K = PUR_KINDS[kindKey];
      api(K.listApi).then(function (res) {
        if (!res || !res.ok) return next(i + 1);
        var rows = ((res.snapshot && res.snapshot.rows) || []).filter(function (r) { return isFailMark(r.f); });
        if (!rows.length) { lsSet(K.failKey, null); return next(i + 1); } // 失敗項目都處理掉了,下次再失敗才會重新通知
        var sig = failSignature(rows);
        if (lsGet(K.failKey) === sig) return next(i + 1);
        if (busyForNotice()) return;
        openFailureDialog(kindKey, rows, sig);
      }).catch(function () { /* 讀不到就下一輪再試 */ });
    })(0);
  }

  function startFailureWatch() {
    if (failTimer) return;
    setTimeout(checkFailures, 3000);
    failTimer = setInterval(checkFailures, 60000);
    document.addEventListener("visibilitychange", function () {
      if (document.visibilityState === "visible") checkFailures();
    });
  }

  // 「WMS更新」:僅管理者。送出請求後由電腦端約每 5 分鐘檢查一次並啟動排程「WMS 自動更新」,
  // 狀態(排隊中 / 執行中 / 完成 / 失敗)由電腦端回報,這裡顯示在按鈕下方。
  function wmsStatusText(res) {
    var st = res.status, when = st && st.ts ? new Date(st.ts).toLocaleString("zh-TW", { hour12: false }) : "";
    if (res.queued) return { text: "已送出,等待電腦啟動(約 5 分鐘內)", busy: true };
    if (!st) return { text: "", busy: false };
    if (st.state === "running") return { text: "執行中(" + when + " 起),完成約需 1~2 分鐘", busy: true };
    if (st.state === "done") return { text: "上次完成:" + when, busy: false };
    return { text: "上次失敗(" + when + "):" + (st.msg || ""), busy: false };
  }

  function setupWmsUpdate() {
    var btn = document.getElementById("wms-update-btn");
    var note = document.getElementById("wms-update-note");
    if (!btn || !note) return;
    var timer = null, wasBusy = false;

    function refresh() {
      api("wms_status").then(function (res) {
        if (!document.body.contains(btn)) return; // 已離開此頁
        if (!res.ok) { note.textContent = res.error || ""; return; }
        var s = wmsStatusText(res);
        note.textContent = s.text;
        // 剛跑完:加快檢查網站上的新資料,發布後自動重新整理
        if (wasBusy && !s.busy && res.status && res.status.state === "done") boostDataCheck();
        wasBusy = s.busy;
        btn.disabled = s.busy;
        btn.classList.toggle("is-busy", s.busy);
        clearTimeout(timer);
        if (s.busy) timer = setTimeout(refresh, 20000); // 進行中才持續更新狀態
      }).catch(function () { /* 讀不到狀態不影響使用 */ });
    }

    btn.addEventListener("click", function () {
      if (!window.confirm("確定要執行 WMS 更新嗎?\n\n電腦會直接查詢 ERP 資料庫(製令、物料、採購、庫存)並更新 WMS 資料,約需 1~2 分鐘。")) return;
      btn.disabled = true;
      note.textContent = "送出中…";
      api("wms_update").then(function (res) {
        if (!res.ok) throw new Error(res.error || "送出失敗");
        showToast("已送出 WMS 更新請求");
        refresh();
      }).catch(function (err) {
        note.textContent = err.message;
        if (session) btn.disabled = false;
      });
    });

    refresh();
  }

  // ---------- ERP「設定」:各執行鍵的自動執行時間區間 / 間隔(僅管理者) ----------
  // 設定存在 Apps Script;電腦端每 5 分鐘檢查一次,到了時段就啟動對應的流程。

  var SCHED_JOBS = [
    { key: "wms", title: "WMS更新", desc: "直接查詢 ERP 資料庫並更新 WMS 資料(每次約 1~2 分鐘)" }
  ];
  var SCHED_INTERVALS = [30, 60, 90, 120, 180, 240, 360, 480, 720, 1440];

  function intervalLabel(min) {
    if (min < 60) return min + " 分鐘";
    return (min % 60 ? (min / 60).toFixed(1) : min / 60) + " 小時";
  }

  function hmToMin(hm) {
    var p = String(hm || "").split(":");
    return parseInt(p[0], 10) * 60 + parseInt(p[1], 10);
  }

  function pad2(n) { return (n < 10 ? "0" : "") + n; }

  function skipsDay(cfg, date) {
    return (date.getDay() === 6 && cfg.skipSat) || (date.getDay() === 0 && cfg.skipSun);
  }

  // 下一次執行時間(與電腦端判斷方式相同:每天 start 起每 interval 分鐘,到 end 為止;略過勾選不執行的週六/週日)
  function nextScheduledRun(cfg, now) {
    var start = hmToMin(cfg.start), end = hmToMin(cfg.end), step = cfg.interval;
    for (var d = 0; d < 8; d++) {
      var day = new Date(now.getFullYear(), now.getMonth(), now.getDate() + d);
      if (skipsDay(cfg, day)) continue;
      for (var m = start; m <= end; m += step) {
        var t = new Date(day.getTime() + m * 60000);
        if (t > now && t.getTime() >= (cfg.updatedAt || 0)) return t;
      }
    }
    return null;
  }

  var WEEKDAY_NAMES = ["週日", "週一", "週二", "週三", "週四", "週五", "週六"];

  function scheduleSummary(cfg) {
    if (!cfg) return "自動執行:未設定";
    var skip = [cfg.skipSat ? "週六" : "", cfg.skipSun ? "週日" : ""].filter(Boolean);
    var s = "自動執行:每天" + (skip.length ? "(" + skip.join("、") + "除外)" : "") + " " +
      cfg.start + "–" + cfg.end + ",每 " + intervalLabel(cfg.interval);
    if (!cfg.enabled) return s + "(已暫停)";
    var now = new Date(), next = nextScheduledRun(cfg, now);
    if (!next) return s;
    var days = Math.round((new Date(next.getFullYear(), next.getMonth(), next.getDate()) -
      new Date(now.getFullYear(), now.getMonth(), now.getDate())) / 86400000);
    var dayLabel = days === 0 ? "" : days === 1 ? "明天 " : WEEKDAY_NAMES[next.getDay()] + " ";
    return s + ";下次 " + dayLabel + pad2(next.getHours()) + ":" + pad2(next.getMinutes());
  }

  function renderErpSettings(app) {
    if (!session || !session.isAdmin) { location.hash = "#/erp"; return; }
    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/erp">ERP</a> / 設定</div>' +
      '<h1 class="page-title">自動執行設定<span class="sub">設定 ERP 頁各執行鍵每天自動執行的時間區間與間隔</span></h1>' +
      '<div id="sched-list"><div class="skeleton">載入中…</div></div>' +
      '<p class="admin-note">電腦約每 5 分鐘檢查一次,實際啟動時間可能比設定晚幾分鐘;電腦需開機並保持登入。' +
      '儲存後,已經過去的時段不會補跑,從下一個時段開始生效。</p>' +
      '<h2 class="sign-h notify-h">通知</h2>' +
      '<div id="notify-list"><div class="skeleton">載入中…</div></div>' +
      '<p class="admin-note">由公司電腦每分鐘檢查一次,到了設定的時間就查 ERP 並發釘釘(電腦需開機);' +
      '當時電腦沒開機的話,開機後同一週內會補發一次。儲存設定之前已經過去的時段不會補發。</p>';
    renderNotifySettings();

    var list = document.getElementById("sched-list");

    function draw(schedules) {
      list.innerHTML = "";
      SCHED_JOBS.forEach(function (job) {
        var cfg = schedules[job.key];
        var cur = cfg || { enabled: true, start: "08:00", end: "18:00", interval: 240 };
        var card = el(
          '<div class="admin-card sched-card">' +
            '<h3>' + esc(job.title) + '</h3>' +
            '<p class="sched-desc">' + esc(job.desc) + '</p>' +
            '<p class="sched-current">' + esc(scheduleSummary(cfg)) + '</p>' +
            '<div class="sched-form">' +
              '<label class="sched-check"><input type="checkbox" class="s-enabled"' + (cur.enabled ? " checked" : "") + ' /> 啟用自動執行</label>' +
              '<label>開始時間<input type="time" class="s-start" value="' + esc(cur.start) + '" /></label>' +
              '<label>結束時間<input type="time" class="s-end" value="' + esc(cur.end) + '" /></label>' +
              '<label>間隔<select class="s-interval">' + SCHED_INTERVALS.map(function (m) {
                return '<option value="' + m + '"' + (m === cur.interval ? " selected" : "") + '>每 ' + intervalLabel(m) + '</option>';
              }).join("") + '</select></label>' +
              '<div class="sched-days">' +
                '<label class="sched-check"><input type="checkbox" class="s-skip-sun"' + (cur.skipSun ? " checked" : "") + ' /> 週日不執行</label>' +
                '<label class="sched-check"><input type="checkbox" class="s-skip-sat"' + (cur.skipSat ? " checked" : "") + ' /> 週六不執行</label>' +
              '</div>' +
            '</div>' +
            '<div class="admin-actions">' +
              '<button type="button" class="btn s-save">儲存</button>' +
              (cfg ? '<button type="button" class="btn btn-secondary btn-danger s-cancel">取消自動執行</button>' : '') +
            '</div>' +
            '<p class="modal-msg s-msg"></p>' +
          '</div>'
        );
        list.appendChild(card);

        var msg = card.querySelector(".s-msg");
        function send(action, payload, okText) {
          card.querySelectorAll("button").forEach(function (b) { b.disabled = true; });
          msg.textContent = "儲存中…";
          api(action, Object.assign({ job: job.key }, payload || {}))
            .then(function (res) {
              if (!res.ok) throw new Error(res.error || "儲存失敗");
              showToast(okText);
              draw(res.schedules || {});
            })
            .catch(function (err) {
              msg.textContent = err.message;
              card.querySelectorAll("button").forEach(function (b) { b.disabled = false; });
            });
        }

        card.querySelector(".s-save").addEventListener("click", function () {
          var start = card.querySelector(".s-start").value, end = card.querySelector(".s-end").value;
          if (!start || !end) { msg.textContent = "請輸入開始與結束時間"; return; }
          if (start >= end) { msg.textContent = "結束時間必須晚於開始時間"; return; }
          send("sched_set", {
            enabled: card.querySelector(".s-enabled").checked,
            start: start, end: end,
            interval: parseInt(card.querySelector(".s-interval").value, 10),
            skipSun: card.querySelector(".s-skip-sun").checked,
            skipSat: card.querySelector(".s-skip-sat").checked
          }, "已儲存「" + job.title + "」的自動執行設定");
        });

        var cancelBtn = card.querySelector(".s-cancel");
        if (cancelBtn) cancelBtn.addEventListener("click", function () {
          if (!window.confirm("確定要取消「" + job.title + "」的自動執行嗎?\n(手動按鈕仍可使用)")) return;
          send("sched_delete", null, "已取消「" + job.title + "」的自動執行");
        });
      });
    }

    api("sched_get")
      .then(function (res) {
        if (!res.ok) throw new Error(res.error || "讀取失敗");
        draw(res.schedules || {});
      })
      .catch(function (err) {
        list.innerHTML = '<div class="empty-state">讀取設定失敗:' + esc(err.message) + '</div>';
      });
  }

  // ---------- ERP 設定頁「通知」(2026-11-27):管理者設定通知人員與時間,公司電腦到時間查 ERP 並發釘釘(scripts/notify_jobs.py) ----------
  var WEEKDAYS = ["週日", "週一", "週二", "週三", "週四", "週五", "週六"];
  var NOTIFY_DEFS = [
    { key: "mfin", title: "生產入庫",
      cond: "製令出現「完全領料」時(在線製令的所有物料未領用量都是 0)",
      sample: function (name) { return (name || "(通知人員)") + " 以下製令請開立生產入庫\n專案代號：…\n製令單別-單號：…"; } }
  ];
  function renderNotifySettings() {
    var list = document.getElementById("notify-list");
    if (!list) return;
    function fmtTime(ts) { return ts ? new Date(ts).toLocaleString("zh-TW", { hour12: false }) : ""; }
    function draw(res) {
      var cfgAll = res.notify || {}, statusAll = res.status || {}, users = res.users || [];
      list.innerHTML = "";
      NOTIFY_DEFS.forEach(function (def) {
        var cfg = cfgAll[def.key], cur = cfg || { enabled: false, email: "", weekday: 1, time: "14:00" };
        var st = statusAll[def.key];
        var who = users.filter(function (u) { return u.email === cur.email; })[0];
        var summary = cfg && cfg.enabled && who
          ? "目前:每" + WEEKDAYS[cur.weekday] + " " + cur.time + " 檢查,通知 " + who.name
          : "目前:未啟用";
        var card = el(
          '<div class="admin-card sched-card notify-card">' +
            '<h3>' + esc(def.title) + '</h3>' +
            '<p class="sched-current">' + esc(summary) + '</p>' +
            '<div class="sched-form">' +
              '<label class="sched-check"><input type="checkbox" class="n-enabled"' + (cur.enabled ? " checked" : "") + ' /> 啟用這個通知</label>' +
              '<label>通知人員<select class="n-user"><option value="">(請選擇)</option>' + users.map(function (u) {
                return '<option value="' + esc(u.email) + '"' + (u.email === cur.email ? " selected" : "") + '>' + esc(u.name) + '</option>';
              }).join("") + '</select></label>' +
              '<label>檢查日<select class="n-weekday">' + WEEKDAYS.map(function (w, i) {
                return '<option value="' + i + '"' + (i === Number(cur.weekday) ? " selected" : "") + '>每' + w + '</option>';
              }).join("") + '</select></label>' +
              '<label>時間<input type="time" class="n-time" value="' + esc(cur.time || "14:00") + '" /></label>' +
            '</div>' +
            '<dl class="notify-info">' +
              '<dt>通知條件</dt><dd>' + esc(def.cond) + '</dd>' +
              '<dt>通知方式</dt><dd>釘釘(WMS 群組機器人)</dd>' +
              '<dt>通知內容</dt><dd><pre class="notify-sample">' + esc(def.sample(who && who.name)) + '</pre></dd>' +
              (st ? '<dt>最近一次</dt><dd class="' + (st.ok ? "" : "notify-bad") + '">' + esc(fmtTime(st.ts)) + ' · ' + esc(st.msg || "") + '</dd>' : '') +
            '</dl>' +
            '<div class="admin-actions"><button type="button" class="btn n-save">儲存</button></div>' +
            '<p class="modal-msg n-msg"></p>' +
          '</div>'
        );
        list.appendChild(card);
        var msg = card.querySelector(".n-msg");
        card.querySelector(".n-user").addEventListener("change", function () {
          var u = users.filter(function (x) { return x.email === this.value; }, this)[0];
          card.querySelector(".notify-sample").textContent = def.sample(u && u.name);
        });
        card.querySelector(".n-save").addEventListener("click", function () {
          var enabled = card.querySelector(".n-enabled").checked, email = card.querySelector(".n-user").value;
          var time = card.querySelector(".n-time").value, weekday = parseInt(card.querySelector(".n-weekday").value, 10);
          if (enabled && !email) { msg.textContent = "請選擇通知人員"; return; }
          if (!time) { msg.textContent = "請輸入時間"; return; }
          var btn = this; btn.disabled = true; msg.textContent = "儲存中…";
          api("notify_set", { job: def.key, enabled: enabled, email: email, weekday: weekday, time: time }).then(function (r) {
            if (!r.ok) throw new Error(r.error || "儲存失敗");
            showToast("已儲存「" + def.title + "」通知設定");
            draw(r);
          }).catch(function (err) { msg.textContent = err.message; btn.disabled = false; });
        });
      });
    }
    api("notify_get").then(function (res) {
      if (!res.ok) throw new Error(res.error || "讀取失敗");
      draw(res);
    }).catch(function (err) {
      list.innerHTML = '<div class="empty-state">讀取通知設定失敗:' + esc(err.message) + '</div>';
    });
  }

  // ---------- 待簽核表單 ----------
  // 來源:(1) 同事把截圖貼到這一頁上傳,電腦端辨識後自動錄入;(2) 在這一頁手動輸入 / 修改。
  // 每一列:核取方塊、表單名稱(下拉選單,連動程式代碼)、程式代碼、單別、單號;勾選後按「確認」送出簽核請求(作業方式同進貨單簽核)。
  var signPage = null;   // 目前開著的待簽核表單頁(貼上截圖用);離開這一頁就清掉
  // 「上傳截圖辨識」區塊:2026-12-01 使用者要求網頁先不顯示(程式保留,改成 true 就恢復;電腦端辨識程式也沒動)
  var SIGN_OCR_UI = false;
  var SIGN_DROP_HINT ="Ctrl+V 貼上,或選擇圖片檔,再按「上傳辨識」。辨識出的表單約 1~2 分鐘內會出現在下面的清單。";
  var signInstance = 0;  // 待簽核表單頁的實例編號(每次進入 +1,舊實例的背景更新靠它判斷自己已過期)
  var SIGN_IMG_MAX = 1600000;   // 圖片大小上限(Apps Script 端也會檢查)

  // 表單名稱 <-> 程式代碼對照表(來自 ERP 資料夾的「表單與程式碼對照表.xlsx」,隨網站資料發布)
  // 表單名稱 / 程式代碼對照:網頁上編輯過的清單(存在伺服器,所有人共用)優先,沒編輯過就用對照表 Excel 的預設清單
  var signProgs = null;
  function signFormList() { return signProgs || (state.data && state.data.signForms) || []; }
  function canEditProgs() { return can("sign_progs"); }
  // 待簽核清單的刪除:有權限 sign_del,或是這一張的上傳者本人
  function canDelSign(f) {
    return can("sign_del") || !!(session && f && String(f.by || "").trim().toLowerCase() === String(session.email || "").trim().toLowerCase());
  }   // 權限「待簽核:編輯表單清單」
  function signCodeOfName(name) {
    var f = signFormList().filter(function (x) { return x.name === name; })[0];
    return f ? f.code : "";
  }
  function signNameOfCode(code) {
    var f = signFormList().filter(function (x) { return x.code === code; })[0];
    return f ? f.name : "";
  }
  function signNameOptions(selected) {
    var names = [], seen = {};
    signFormList().forEach(function (x) { if (!seen[x.name]) { seen[x.name] = true; names.push(x.name); } });
    if (selected && !seen[selected]) names.push(selected);   // 辨識出來但不在對照表的名稱也要能顯示
    return '<option value="">(請選擇)</option>' + names.map(function (n) {
      return '<option value="' + esc(n) + '"' + (n === selected ? ' selected' : '') + '>' + esc(n) + '</option>';
    }).join("");
  }

  function renderErpSign(app) {
    var canConfirm = can("erp_sign");   // 只有「確認」鍵需要權限
    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/erp">ERP</a> / 待簽核表單</div>' +
      '<h1 class="page-title">待簽核表單</h1>' +

      '<section class="sign-card sign-ocr-card"' + (SIGN_OCR_UI ? '' : ' hidden') + '>' +
        '<div class="sign-h sign-title-row"><h2 class="sign-h-t">上傳截圖辨識</h2>' +
          '<details class="sign-help"><summary>使用說明</summary>' +
            '<div class="sign-help-body">用截圖工具截下 ERP 表單整個畫面,如一張圖內有多筆要簽核的表單請用紅框各別框起來,只有一筆(單身),不用框。</div>' +
          '</details>' +
        '</div>' +
        '<div class="sign-drop" id="sign-drop" tabindex="0">' +
          '<div id="sign-drop-text">' + SIGN_DROP_HINT + '</div>' +
          '<div class="sign-preview-wrap" id="sign-preview-wrap" hidden>' +
            '<img id="sign-preview" alt="貼上的截圖預覽" />' +
            '<button type="button" class="sign-preview-clear" id="sign-preview-clear" title="移除這張圖片(可重新貼上別張)" aria-label="移除這張圖片">' +
              '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg>' +
            '</button>' +
          '</div>' +
        '</div>' +
        '<div class="sign-up-actions">' +
          '<label class="btn btn-sm btn-secondary sign-file">選擇圖片<input type="file" id="sign-file" accept="image/*" hidden /></label>' +
          '<button type="button" class="btn btn-sm" id="sign-upload" disabled>上傳辨識</button>' +
        '</div>' +
        '<div class="sign-imgs" id="sign-imgs"></div>' +
      '</section>' +

      '<section class="sign-card">' +
        '<h2 class="sign-h sign-h-row"><span>手動新增</span>' +
          (canEditProgs() ? '<button type="button" class="btn btn-sm btn-secondary" id="prog-edit" title="新增、修改、刪除下拉選單裡的表單名稱與程式代碼">編輯表單清單</button>' : '') +
        '</h2>' +
        '<div class="sign-row sign-add">' +
          '<span class="sign-chk"></span>' +
          '<select id="add-name" class="sign-name" aria-label="表單名稱">' + signNameOptions("") + '</select>' +
          // 程式代碼不能手動輸入,只跟著「表單名稱」帶入(linkNameAndCode)
          '<input id="add-prog" class="sign-prog sign-prog-auto" placeholder="程式代碼(依表單帶入)" maxlength="10" readonly tabindex="-1" aria-label="程式代碼(依表單名稱自動帶入)" title="程式代碼依表單名稱自動帶入,不能手動輸入" />' +
          '<input id="add-dt" class="sign-dt" placeholder="單別" inputmode="numeric" maxlength="6" autocomplete="off" />' +
          '<input id="add-dn" class="sign-dn" placeholder="單號" inputmode="numeric" maxlength="16" autocomplete="off" />' +
          '<input id="add-vendor" class="sign-vendor" placeholder="廠商" maxlength="30" autocomplete="off" />' +
          '<div class="sign-add-btns">' +
            '<button type="button" class="btn btn-sm btn-secondary" id="add-clear" title="清空這一區所有欄位">清除</button>' +
            '<button type="button" class="btn btn-sm" id="add-ok">新增</button>' +
          '</div>' +
        '</div>' +
      '</section>' +

      '<section class="sign-card">' +
        '<h2 class="sign-h">待簽核清單 <span class="watch-dot" id="watch-dot" role="img" aria-label="簽核監控狀態讀取中" title="簽核監控狀態讀取中"></span><span class="sign-count" id="sign-count"></span></h2>' +
        '<div class="sign-row sign-headrow"><label class="sign-chk"><input type="checkbox" id="sign-all" aria-label="全選" /><span class="sign-all-l">全選</span></label>' +
          '<span>表單名稱</span><span>程式代碼</span><span>單別</span><span>單號</span><span>廠商</span><span>上傳者</span><span>圖片</span><span></span></div>' +
        '<div id="sign-list"><div class="skeleton">載入中…</div></div>' +
        '<div class="sign-foot">' +
          '<button type="button" class="btn btn-secondary btn-sm" id="sign-clear">全部清除</button>' +
          '<button type="button" class="btn btn-secondary btn-sm sign-view-btn" id="sign-view" disabled title="查詢勾選的表單在 ERP 的內容(單頭與單身)">查看</button>' +
          '<button type="button" class="btn btn-secondary btn-sm sign-done-btn" id="sign-done" disabled title="勾選的表單已經簽核完成:從清單刪除,並發「簽核通過」通知到釘釘;採購單會同時傳真給廠商">已完成</button>' +
          '<button type="button" class="btn" id="sign-ok" disabled>簽核</button>' +
        '</div>' +
        '<p class="sign-note" id="sign-note"></p>' +
        '<p class="modal-msg" id="sign-msg"></p>' +
      '</section>';

    function $(id) { return document.getElementById(id); }
    var forms = [], imgs = [], picked = {}, pendingBlob = null, previewUrl = "", busy = false, lastSig = "", checking = false, doneBusy = false;
    var tickTimer = null;
    // 每次進入這一頁都換一個編號:舊的頁面實例(之前離開又回來留下的更新迴圈)看到編號不同就立刻停止。
    // 以前只檢查畫面上有沒有 #sign-list,結果舊實例會用自己「沒勾選」的狀態把新頁面的清單重畫,
    // 確認鍵就在「確認」和「確認(1 張)」之間跳來跳去。
    var myInst = ++signInstance;
    var alive = function () { return myInst === signInstance && document.body.contains($("sign-list")); };
    function msg(t) { $("sign-msg").textContent = t || ""; }

    // ---- 清單 ----
    function metaHtml(f) {
      var m = [];
      if (f.docName) m.push(esc(f.docName));
      if (f.src) m.push(esc(f.src));
      if (f.ts) m.push(esc(new Date(f.ts).toLocaleString("zh-TW", { hour12: false })));
      var html = m.join(" · ");
      if (f.f) html += ' <span class="sign-bad">' + esc(f.f) + '(可勾選後再按「簽核」重新簽核)</span>';
      else if (f.conf === "low") html += ' <span class="sign-bad">⚠ 辨識把握度不高,請對照 ERP 核對</span>';
      return html;
    }

    function rowHtml(f, i) {
      var ro = f.canEdit === false, ti = ro ? ' title="只有新增者本人與主管理者可以修改"' : '', off = ro ? ' disabled' + ti : '';
      return '<div class="sign-row' + (f.f ? ' failed' : f.conf === "low" ? ' low' : '') + '" data-i="' + i + '">' +
        '<label class="sign-chk"><input type="checkbox" class="sign-pick" aria-label="勾選"' + (picked[f.id] ? ' checked' : '') + ' /></label>' +
        '<select class="sign-name" aria-label="表單名稱"' + off + '>' + signNameOptions(f.name) + '</select>' +
        '<input class="sign-prog sign-prog-auto" value="' + esc(f.prog) + '" maxlength="10" readonly tabindex="-1" aria-label="程式代碼(依表單名稱自動帶入)" title="程式代碼依表單名稱自動帶入,不能手動輸入" />' +
        '<input' + off + ' class="sign-dt" value="' + esc(f.docType) + '" inputmode="numeric" maxlength="6" autocomplete="off" aria-label="單別" />' +
        '<input' + off + ' class="sign-dn" value="' + esc(f.docNo) + '" inputmode="numeric" maxlength="16" autocomplete="off" aria-label="單號" />' +
        '<input' + off + ' class="sign-vendor" value="' + esc(f.vendor) + '" maxlength="30" autocomplete="off" placeholder="廠商" aria-label="廠商" />' +
        '<span class="sign-by" title="' + esc(f.by || "") + '"><i class="sign-by-l">上傳者:</i>' + esc(f.byName || String(f.by || "").split("@")[0] || "—") + '</span>' +
        '<span class="sign-img">' + (f.imgUrl && /^https:\/\//.test(f.imgUrl) ? '<a href="' + esc(f.imgUrl) + '" target="_blank" rel="noopener noreferrer" title="開啟這張表單的來源截圖"><i class="sign-img-l">圖片:</i>查看</a>' : '') + '</span>' +
        (canDelSign(f) ? '<button type="button" class="rcv-del sign-del" aria-label="刪除這一張">刪除</button>' : '<span></span>') +
        '<div class="sign-meta">' + metaHtml(f) + '</div>' +
      '</div>';
    }

    function updateButtons() {
      var n = forms.filter(function (f) { return picked[f.id]; }).length;
      $("sign-ok").disabled = busy || checking || n < 1 || !canConfirm;
      $("sign-ok").title = canConfirm ? "" : "需要「ERP:待簽核表單簽核」權限,請聯絡管理者";
      $("sign-ok").textContent = n ? "簽核(" + n + " 張)" : "簽核";
      $("sign-done").disabled = checking || doneBusy || n < 1 || !canConfirm;
      $("sign-done").title = canConfirm ? "勾選的表單已經簽核完成:從清單刪除,並發「簽核通過」通知到釘釘" : "需要「ERP:待簽核表單簽核」權限,請聯絡管理者";
      $("sign-done").textContent = doneBusy ? "處理中…" : (n ? "已完成(" + n + ")" : "已完成");
      $("sign-view").disabled = n < 1 || viewBusy;
      $("sign-view").textContent = viewBusy ? "查詢中…" : (n ? "查看(" + n + ")" : "查看");
      $("sign-clear").disabled = !forms.length;
      $("sign-clear").hidden = !can("sign_del");   // 全部清除只限有「刪除項目」權限的人
      $("sign-all").checked = forms.length > 0 && n === forms.length;
      $("sign-count").textContent = forms.length ? "共 " + forms.length + " 張" : "";
    }

    function formsSig(list) {
      return JSON.stringify(list.map(function (f) { return [f.id, f.name, f.prog, f.docType, f.docNo, f.vendor, f.conf, f.f]; }));
    }
    function editingInList() {
      var a = document.activeElement;
      return !!(a && $("sign-list").contains(a) && /^(INPUT|SELECT)$/.test(a.tagName) && a.type !== "checkbox");
    }

    // 簽核監控燈號:監控每 10 秒向伺服器報到一次,45 秒內有報到 = 綠燈(運作中),否則紅燈(按「簽核」不會自動執行)
    function setWatchDot(res) {
      var d = $("watch-dot");
      if (!d || res.watch === undefined) return;
      var on = res.watch > 0 && (res.now || Date.now()) - res.watch < 45000;
      var t = on ? "簽核監控運作中" : "簽核監控未啟動(按「簽核」後不會自動執行)";
      d.className = "watch-dot " + (on ? "is-on" : "is-off");
      d.title = t;
      d.setAttribute("aria-label", t);
    }

    // silent=true:背景自動更新。內容沒變就不重畫;使用者正在編輯欄位時先不重畫(下一輪再更新),避免打字被打斷
    function loadForms(silent) {
      return api("signforms_list").then(function (res) {
        if (!alive()) return;   // 這個頁面實例已過期(使用者離開又回來了),不要動新頁面的畫面
        if (!res.ok) throw new Error(res.error || "讀取失敗");
        setWatchDot(res);
        // 同一張截圖辨識出的幾筆建立時間相同,伺服器回傳的先後不固定 -> 每 10 秒更新時順序會跳動。
        // 這裡固定排序:新的在前,同時間的依單別、單號,最後用 id
        var list = (res.forms || []).slice().sort(function (a, b) {
          return (b.ts || 0) - (a.ts || 0) ||
            String(a.docType).localeCompare(String(b.docType)) ||
            String(a.docNo).localeCompare(String(b.docNo)) ||
            String(a.id).localeCompare(String(b.id));
        });
        var sig = formsSig(list);
        if (silent === true && (sig === lastSig || editingInList())) return;
        lastSig = sig;
        forms = list;
        var ids = {};
        forms.forEach(function (f) { ids[f.id] = true; });
        Object.keys(picked).forEach(function (k) { if (!ids[k]) delete picked[k]; });
        $("sign-list").innerHTML = forms.length ? forms.map(rowHtml).join("") : '<div class="empty-state">目前沒有待簽核表單</div>';
        updateButtons();
      }).catch(function (err) {
        if (silent === true) return;   // 背景更新失敗就等下一輪,不要把清單換成錯誤訊息
        if (session && alive()) $("sign-list").innerHTML = '<div class="empty-state">' + esc(err.message) + '</div>';
      });
    }

    function readRow(row) {
      return {
        name: row.querySelector(".sign-name").value,
        prog: row.querySelector(".sign-prog").value.trim().toUpperCase(),
        docType: row.querySelector(".sign-dt").value.trim(),
        docNo: row.querySelector(".sign-dn").value.trim(),
        vendor: row.querySelector(".sign-vendor").value.trim()
      };
    }
    function checkFields(v) {
      if (!v.prog) return "請選擇表單名稱";
      if (!/^\d{3,6}$/.test(v.docType)) return "單別必須是 3~6 位數字";
      if (!/^\d{6,16}$/.test(v.docNo)) return "單號必須是 6~16 位數字(一般是 11 碼)";
      return "";
    }

    // 欄位修改後自動儲存(離開欄位 / 選了下拉選單時);表單名稱與程式代碼互相連動
    $("sign-list").addEventListener("change", function (e) {
      var t = e.target, row = t.closest ? t.closest(".sign-row") : null;
      if (!row || row.classList.contains("sign-headrow")) return;
      var f = forms[parseInt(row.getAttribute("data-i"), 10)];
      if (!f) return;
      if (t.classList.contains("sign-pick")) {
        if (t.checked) picked[f.id] = true; else delete picked[f.id];
        updateButtons();
        return;
      }
      linkNameAndCode(row, t);
      var v = readRow(row), bad = checkFields(v);
      row.classList.toggle("invalid", !!bad);
      if (bad) { msg(bad); return; }
      msg("");
      // 改了程式代碼 / 單別 / 單號(換成另一張單)就要重新確認那張單的確認碼,不是「未確認」的不存、還原成原本內容
      var docChanged = v.prog !== f.prog || v.docType !== f.docType || v.docNo !== f.docNo;
      var gate = docChanged
        ? (msg("檢查表單確認碼中…(約 10 秒~1 分鐘)"), checkSignable([v.prog + "|" + v.docType + "|" + v.docNo]).then(function (blocked) {
            var why = blocked[v.docType + "-" + v.docNo];
            if (why) {
              window.alert("這張表單不能改成這個單據:\n\n" + (v.name || v.prog) + " " + v.docType + "-" + v.docNo + "\n    " + why +
                "\n\n只有 ERP 確認碼是「未確認」的單據才能送簽。已還原成原本的內容。");
              var e = new Error("已還原");
              e.reverted = true;
              throw e;
            }
            msg("");
          }))
        : Promise.resolve();
      gate.then(function () {
        return api("signforms_save", { id: f.id, name: v.name, prog: v.prog, docType: v.docType, docNo: v.docNo, vendor: v.vendor });
      }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "儲存失敗");
        forms[forms.indexOf(f)] = res.form;
        row.classList.remove("failed", "low", "invalid");
        row.querySelector(".sign-meta").innerHTML = metaHtml(res.form);
      }).catch(function (err) {
        if (err && err.reverted) { msg(""); loadForms(); return; }
        if (!session) return;
        msg(err.message);
        loadForms();   // 存不進去(例如重複)就還原成伺服器上的內容
      });
    });

    function linkNameAndCode(row, changed) {
      var sel = row.querySelector(".sign-name, #add-name"), prog = row.querySelector(".sign-prog, #add-prog");
      if (changed === sel) {
        var code = signCodeOfName(sel.value);
        if (code) prog.value = code;
        else if (prog.readOnly) prog.value = "";   // 手動新增的代碼只能跟表單連動:沒選表單就清空
      } else if (changed === prog) {
        prog.value = prog.value.trim().toUpperCase();
        var nm = signNameOfCode(prog.value);
        if (nm && sel.value !== nm) {
          // 一個代碼可能對應多個表單名稱(例如 INVI05):目前選的名稱本來就屬於這個代碼就不動
          if (signCodeOfName(sel.value) !== prog.value) sel.value = nm;
        } else if (!nm) {
          sel.value = "";
        }
      }
    }

    $("sign-list").addEventListener("click", function (e) {
      var b = e.target.closest ? e.target.closest(".sign-del") : null;
      if (!b) return;
      var row = b.closest(".sign-row"), f = forms[parseInt(row.getAttribute("data-i"), 10)];
      if (!f) return;
      if (!window.confirm("確定要刪除這張待簽核表單嗎?\n\n" + (f.name || f.prog) + " " + f.docType + "-" + f.docNo)) return;
      b.disabled = true;
      api("signforms_delete", { id: f.id }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "刪除失敗");
        delete picked[f.id];
        msg("");
        return loadForms();
      }).catch(function (err) { if (session) { msg(err.message); loadForms(); } });
    });

    $("sign-all").addEventListener("change", function () {
      picked = {};
      if ($("sign-all").checked) forms.forEach(function (f) { picked[f.id] = true; });
      Array.prototype.forEach.call(document.querySelectorAll("#sign-list .sign-pick"), function (c) { c.checked = $("sign-all").checked; });
      updateButtons();
    });

    $("sign-clear").addEventListener("click", function () {
      if (!forms.length || !window.confirm("確定要清除全部 " + forms.length + " 張待簽核表單嗎?\n\n此動作無法復原。")) return;
      api("signforms_delete", { all: true }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "清除失敗");
        picked = {};
        showToast("已清除");
        return loadForms();
      }).catch(function (err) { if (session) msg(err.message); });
    });

    // ---- 編輯表單清單(下拉選單的表單名稱 + 程式代碼) ----
    function refreshNameOptions() {
      var cur = $("add-name").value;
      if (!signFormList().some(function (x) { return x.name === cur; })) cur = "";   // 手動新增的下拉選單不保留已被刪掉的名稱
      $("add-name").innerHTML = signNameOptions(cur);
      Array.prototype.forEach.call(document.querySelectorAll("#sign-list .sign-name"), function (s) {
        var v = s.value;
        s.innerHTML = signNameOptions(v);
      });
    }

    function loadProgs() {
      api("signprogs_get").then(function (res) {
        if (!res.ok || !alive()) return;
        signProgs = Array.isArray(res.progs) ? res.progs : null;
        refreshNameOptions();
      }).catch(function () { /* 讀不到就用預設清單 */ });
    }

    function openProgDialog() {
      var base = signFormList().map(function (x) { return { name: x.name, code: x.code }; });
      var modal = el(
        '<div class="modal-backdrop">' +
          '<div class="modal modal-wide" role="dialog" aria-modal="true" aria-labelledby="prog-title">' +
            '<h2 id="prog-title">編輯表單清單</h2>' +
            '<p class="rcv-intro">這份清單是「手動新增」與清單裡「表單名稱」下拉選單的選項,所有同仁共用;截圖辨識也會用它校正程式代碼。同一個程式代碼可以對應多個表單名稱。</p>' +
            '<div class="prog-head"><span>表單名稱</span><span>程式代碼</span><span></span></div>' +
            '<div class="prog-box" id="prog-box"></div>' +
            '<button type="button" class="btn btn-sm btn-secondary" id="prog-add">＋ 新增一列</button>' +
            '<p class="modal-msg" id="prog-msg"></p>' +
            '<div class="modal-actions">' +
              '<button type="button" class="btn btn-secondary" id="prog-reset">還原預設</button>' +
              '<button type="button" class="btn btn-secondary" id="prog-cancel">取消</button>' +
              '<button type="button" class="btn" id="prog-save">儲存</button>' +
            '</div>' +
          '</div>' +
        '</div>'
      );
      document.body.appendChild(modal);
      var box = modal.querySelector("#prog-box"), pmsg = modal.querySelector("#prog-msg");
      function rowEl(x) {
        var r = el('<div class="prog-row"><input class="prog-name" maxlength="30" placeholder="表單名稱" autocomplete="off" />' +
          '<input class="prog-code" maxlength="10" placeholder="程式代碼" autocomplete="off" autocapitalize="characters" spellcheck="false" />' +
          '<button type="button" class="rcv-del" aria-label="刪除這一列">刪除</button></div>');
        r.querySelector(".prog-name").value = x.name || "";
        r.querySelector(".prog-code").value = x.code || "";
        r.querySelector(".prog-code").addEventListener("input", function (e) { e.target.value = e.target.value.toUpperCase(); });
        r.querySelector(".rcv-del").addEventListener("click", function () { r.parentNode.removeChild(r); });
        return r;
      }
      base.forEach(function (x) { box.appendChild(rowEl(x)); });
      modal.querySelector("#prog-add").addEventListener("click", function () {
        var r = rowEl({}); box.appendChild(r); r.querySelector(".prog-name").focus(); box.scrollTop = box.scrollHeight;
      });
      function close() { if (modal.parentNode) modal.parentNode.removeChild(modal); }
      modal.querySelector("#prog-cancel").addEventListener("click", close);
      modal.addEventListener("click", function (e) { if (e.target === modal) close(); });
      function busyBtns(b) { ["prog-save", "prog-reset", "prog-cancel", "prog-add"].forEach(function (id) { modal.querySelector("#" + id).disabled = b; }); }
      modal.querySelector("#prog-save").addEventListener("click", function () {
        var progs = Array.prototype.map.call(box.querySelectorAll(".prog-row"), function (r) {
          return { name: r.querySelector(".prog-name").value.trim(), code: r.querySelector(".prog-code").value.trim().toUpperCase() };
        });
        busyBtns(true); pmsg.textContent = "儲存中…";
        api("signprogs_save", { progs: progs }).then(function (res) {
          if (!res.ok) throw new Error(res.error || "儲存失敗");
          signProgs = res.progs;
          refreshNameOptions();
          close();
          showToast("已儲存表單清單");
        }).catch(function (err) { busyBtns(false); pmsg.textContent = err.message; });
      });
      modal.querySelector("#prog-reset").addEventListener("click", function () {
        if (!window.confirm("要還原成預設清單嗎?\n(預設清單來自「表單與程式碼對照表.xlsx」,你在網頁上做的修改會被清掉)")) return;
        busyBtns(true); pmsg.textContent = "還原中…";
        api("signprogs_reset").then(function (res) {
          if (!res.ok) throw new Error(res.error || "還原失敗");
          signProgs = null;
          refreshNameOptions();
          close();
          showToast("已還原預設清單");
        }).catch(function (err) { busyBtns(false); pmsg.textContent = err.message; });
      });
    }
    if ($("prog-edit")) $("prog-edit").addEventListener("click", openProgDialog);
    loadProgs();

    // ---- 手動新增 ----
    $("add-name").addEventListener("change", function () { linkNameAndCode($("add-name").closest(".sign-row"), $("add-name")); });
    $("add-prog").addEventListener("change", function () { linkNameAndCode($("add-prog").closest(".sign-row"), $("add-prog")); });
    // 一鍵清除這一區所有欄位(表單名稱、程式代碼、單別、單號、廠商)
    $("add-clear").addEventListener("click", function () {
      $("add-name").value = "";
      ["add-prog", "add-dt", "add-dn", "add-vendor"].forEach(function (id) { $(id).value = ""; });
      $("add-name").closest(".sign-row").classList.remove("invalid");
      msg("");
      $("add-name").focus();
    });
    $("add-ok").addEventListener("click", function () {
      var v = { name: $("add-name").value, prog: $("add-prog").value.trim().toUpperCase(), docType: $("add-dt").value.trim(), docNo: $("add-dn").value.trim(), vendor: $("add-vendor").value.trim() };
      var bad = checkFields(v);
      if (bad) { msg(bad); return; }
      $("add-ok").disabled = true;
      // 加入清單前先到 ERP 確認這張單的確認碼:不是「未確認(N)」的擋下並提醒;查不到狀態一律不加入
      msg("檢查表單確認碼中…(約 10 秒~1 分鐘)");
      checkSignable([v.prog + "|" + v.docType + "|" + v.docNo]).then(function (blocked) {
        var why = blocked[v.docType + "-" + v.docNo];
        if (why) {
          msg("");
          window.alert("這張表單不能加入待簽核清單:\n\n" + (v.name || v.prog) + " " + v.docType + "-" + v.docNo + "\n    " + why +
            "\n\n只有 ERP 確認碼是「未確認」的單據才能送簽,請先確認單據在 ERP 的狀態。");
          return;
        }
        msg("");
        return api("signforms_save", v).then(function (res) {
          if (!res.ok) throw new Error(res.error || "新增失敗");
          $("add-dn").value = "";   // 表單名稱 / 單別留著,方便連續輸入同一種表單
          $("add-vendor").value = "";
          showToast("已新增");
          return loadForms();
        });
      }).catch(function (err) { if (session) msg("沒有加入:" + err.message); }).then(function () { $("add-ok").disabled = false; });
    });

    // ---- 截圖上傳 ----
    function setImage(blob) {
      if (!blob) return;
      if (!/^image\//.test(blob.type || "")) { msg("這不是圖片檔"); return; }
      if (blob.size > SIGN_IMG_MAX) { msg("圖片太大(" + Math.round(blob.size / 1024) + " KB,上限約 1.6 MB),請只截取 ERP 視窗,不要截整個螢幕"); return; }
      msg("");
      pendingBlob = blob;
      if (previewUrl) URL.revokeObjectURL(previewUrl);
      previewUrl = URL.createObjectURL(blob);
      $("sign-preview").src = previewUrl;
      $("sign-preview-wrap").hidden = false;
      $("sign-drop-text").textContent = "已選擇圖片(" + Math.round(blob.size / 1024) + " KB),按「上傳辨識」送出;要換圖請按圖片右上角的 X 移除,或直接再貼上一次";
      $("sign-upload").disabled = false;
    }
    // 移除貼上的圖片(還沒上傳的),回到可以重新貼上的狀態
    function clearImage() {
      pendingBlob = null;
      if (previewUrl) { URL.revokeObjectURL(previewUrl); previewUrl = null; }
      $("sign-preview").removeAttribute("src");
      $("sign-preview-wrap").hidden = true;
      $("sign-drop-text").textContent = SIGN_DROP_HINT;
      $("sign-upload").disabled = true;
    }
    $("sign-preview-clear").addEventListener("click", function (e) {
      e.stopPropagation();
      clearImage();
      msg("");
      $("sign-drop").focus();   // 游標回到貼上區,直接按 Ctrl+V 就能貼新的
    });
    if (SIGN_OCR_UI) signPage = { setImage: setImage };   // 區塊隱藏時不攔截 Ctrl+V 貼圖

    $("sign-file").addEventListener("change", function () { setImage($("sign-file").files[0]); $("sign-file").value = ""; });
    $("sign-drop").addEventListener("dragover", function (e) { e.preventDefault(); });
    $("sign-drop").addEventListener("drop", function (e) {
      e.preventDefault();
      var fl = e.dataTransfer && e.dataTransfer.files;
      if (fl && fl.length) setImage(fl[0]);
    });
    $("sign-upload").addEventListener("click", function () {
      if (!pendingBlob) return;
      var blob = pendingBlob;
      $("sign-upload").disabled = true;
      msg("上傳中…");
      var reader = new FileReader();
      reader.onload = function () {
        api("signimg_upload", { name: blob.name || "貼上的截圖", data: reader.result }).then(function (res) {
          if (!res.ok) throw new Error(res.error || "上傳失敗");
          msg("");
          showToast("已上傳,約 1~2 分鐘內辨識完成");
          clearImage();
          return loadImgs();
        }).catch(function (err) {
          if (!session) return;
          msg(err.message);
          $("sign-upload").disabled = false;
        });
      };
      reader.onerror = function () { msg("讀取圖片失敗"); $("sign-upload").disabled = false; };
      reader.readAsDataURL(blob);
    });

    function whoShort(by) { return String(by || "").split("@")[0]; }
    function imgText(r) {
      if (r.state === "queued") return "等待電腦取圖…";
      if (r.state === "processing") return "辨識中…";
      if (r.state === "done") return "✓ " + (r.msg || "完成");
      return "⚠ " + (r.msg || "失敗");
    }
    function loadImgs() {
      if (!SIGN_OCR_UI) return Promise.resolve();   // 截圖辨識區塊隱藏時不讀上傳紀錄
      return api("signimg_list").then(function (res) {
        if (!res.ok || !alive()) return;
        var prevBusy = {};
        imgs.forEach(function (r) { if (r.state === "queued" || r.state === "processing") prevBusy[r.id] = true; });
        imgs = res.images || [];
        var todayStr = new Date().toDateString();   // 只顯示當天的紀錄,超過 5 筆用捲動看
        var todayImgs = imgs.filter(function (r) { return new Date(r.ts).toDateString() === todayStr; });
        $("sign-imgs").innerHTML = todayImgs.length ? todayImgs.map(function (r) {
          var cls = r.state === "error" ? " bad" : r.state === "done" ? " ok" : "";
          return '<div class="sign-img-row' + cls + '"><span class="t">' + esc(new Date(r.ts).toLocaleTimeString("zh-TW", { hour12: false })) +
            ' · ' + esc(r.byName || whoShort(r.by)) + '</span><span>' + esc(imgText(r)) + '</span></div>';
        }).join("") : '<div class="sign-img-empty">今天還沒有上傳紀錄</div>';
        var finished = imgs.some(function (r) { return prevBusy[r.id] && (r.state === "done" || r.state === "error"); });
        if (finished) loadForms(true);   // 剛辨識完:清單馬上更新
      }).catch(function () { /* 讀不到不影響使用,下一輪背景更新再試 */ });
    }

    // ---- 確認:送出簽核請求(同進貨單簽核) ----
    function loadStatus() {
      return api("sign_status").then(function (res) {
        if (!res.ok || !alive()) return;
        var s = puriStatusText(res);
        if (res.queued) s.text = "已送出,約 1 分鐘內寫入待簽核清單";
        $("sign-note").textContent = s.text;
        var wasBusy = busy;
        busy = s.busy;
        updateButtons();
        if (!s.busy && wasBusy) loadForms(true);   // 簽核剛結束:成功的已從清單移除,失敗的有標示
      }).catch(function () { /* 讀不到狀態不影響使用 */ });
    }

    // ---- 查看:把勾選的表單送到公司電腦查 ERP,顯示每張的單頭與單身(同 ERP 查詢頁)----
    var viewBusy = false;
    $("sign-view").addEventListener("click", function () {
      var sel = forms.filter(function (f) { return picked[f.id]; });
      if (!sel.length || viewBusy) return;
      if (sel.length > 20) { msg("一次最多查看 20 張"); return; }
      viewBusy = true; updateButtons(); msg("");
      var docs = sel.map(function (f) { return f.prog + "|" + f.docType + "|" + f.docNo; });
      api("erpq_request", { kind: "sgv", cond: { docs: docs } }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "送出失敗");
        return new Promise(function (resolve, reject) {
          var tries = 0;
          (function poll() {
            api("erpq_get", { id: res.request.id }).then(function (g) {
              var r = g && g.request;
              if (r && r.state === "done") resolve(r.result || {});
              else if (r && r.state === "error") reject(new Error(r.msg || "查詢失敗"));
              else if (++tries > 100) reject(new Error("公司電腦沒有回應,請稍後再試"));
              else setTimeout(poll, 3000);
            }).catch(function () { if (++tries > 100) reject(new Error("連線失敗")); else setTimeout(poll, 5000); });
          })();
        });
      }).then(function (result) {
        showSignView(result.docs || []);
      }).catch(function (err) {
        msg("查看失敗:" + err.message);
      }).then(function () { viewBusy = false; updateButtons(); });
    });

    function showSignView(docs) {
      var body = docs.length ? docs.map(function (d) {
        var head = '<h3 class="sgv-title">' + esc(d.title || d.prog) + ' <span>' + esc(d.doc) + '</span></h3>';
        if (d.error) return '<section class="sgv-doc">' + head + '<div class="sgv-err">' + esc(d.error) + '</div></section>';
        var kv = (d.cols || []).map(function (c, j) {
          return '<div><span>' + esc(c) + '</span><b>' + esc((d.row || [])[j]) + '</b></div>';
        }).join("");
        var lines = d.lines || [];
        var tbl = lines.length
          ? '<div class="sgv-lines"><table class="lbl-table erpq-dtable"><thead><tr class="lbl-titles">' +
              (d.dcols || []).map(function (c) { return '<th>' + esc(c) + '</th>'; }).join("") + '</tr></thead><tbody>' +
              lines.map(function (ln) {
                return '<tr>' + (d.dcols || []).map(function (c, j) { return '<td data-k="' + esc(c) + '">' + esc(ln[j]) + '</td>'; }).join("") + '</tr>';
              }).join("") + '</tbody></table></div>'
          : '<div class="erpq-dnone">沒有單身資料</div>';
        return '<section class="sgv-doc">' + head + '<div class="sgv-kv">' + kv + '</div>' +
          '<div class="sgv-sub">單身 ' + lines.length + ' 項</div>' + tbl + '</section>';
      }).join("") : '<div class="lbl-empty">沒有資料</div>';
      var modal = el('<div class="modal-backdrop"><div class="modal modal-wide sgv-modal" role="dialog" aria-modal="true" aria-labelledby="sgv-h">' +
        '<h2 id="sgv-h">查看表單內容(' + docs.length + ')</h2><div class="sgv-body">' + body + '</div>' +
        '<div class="modal-actions"><button type="button" class="btn" id="sgv-close">關閉</button></div></div></div>');
      document.body.appendChild(modal);
      function close() { document.removeEventListener("keydown", onKey); if (modal.parentNode) modal.parentNode.removeChild(modal); }
      function onKey(e) { if (e.key === "Escape") close(); }
      document.addEventListener("keydown", onKey);
      modal.querySelector("#sgv-close").addEventListener("click", close);
      modal.addEventListener("click", function (e) { if (e.target === modal) close(); });
    }

    $("sign-ok").addEventListener("click", function () {
      var sel = forms.filter(function (f) { return picked[f.id]; });
      if (!sel.length) return;
      var lines = sel.slice(0, 12).map(function (f) { return (f.name || f.prog) + " " + f.docType + "-" + f.docNo + (f.vendor ? " · " + f.vendor : ""); }).join("\n");
      if (!window.confirm("確定要把勾選的 " + sel.length + " 張表單送去簽核嗎?\n\n" + lines + (sel.length > 12 ? "\n…" : "") +
        "\n\n按確定後會寫入 WMS.xlsx「待簽核清單」,並從這個清單移除。")) return;
      // 送簽前先到 ERP 確認每張單的確認碼:只有「未確認(N)」的才能送簽,已確認 / 作廢 / 查無的擋下並提醒送簽者
      checking = true; updateButtons();
      msg("送簽前檢查表單的確認碼中…(約 10 秒~1 分鐘)");
      checkSignable(sel.map(function (f) { return f.prog + "|" + f.docType + "|" + f.docNo; })).then(function (blocked) {
        var bad = sel.filter(function (f) { return blocked[f.docType + "-" + f.docNo]; });
        var good = sel.filter(function (f) { return !blocked[f.docType + "-" + f.docNo]; });
        if (bad.length) {
          bad.forEach(function (f) { delete picked[f.id]; });
          Array.prototype.forEach.call(document.querySelectorAll("#sign-list .sign-row:not(.sign-headrow)"), function (row) {
            var ff = forms[parseInt(row.getAttribute("data-i"), 10)], c = row.querySelector(".sign-pick");
            if (ff && c) c.checked = !!picked[ff.id];
          });
          window.alert("有 " + bad.length + " 張表單不能送簽,已取消勾選:\n\n" +
            bad.slice(0, 12).map(function (f) { return (f.name || f.prog) + " " + f.docType + "-" + f.docNo + "\n    " + blocked[f.docType + "-" + f.docNo]; }).join("\n") +
            (bad.length > 12 ? "\n…" : "") +
            "\n\n只有 ERP 確認碼是「未確認」的單據才能送簽,請先確認單據在 ERP 的狀態。" +
            (good.length ? "\n\n其餘 " + good.length + " 張照常送簽。" : ""));
        }
        if (!good.length) { msg("沒有可以送簽的表單"); return; }
        msg("送出中…");
        // 一併送出剛檢查過的單號;檢查期間被別人改掉的,伺服器會拒絕
        var checked = {};
        good.forEach(function (f) { checked[f.id] = f.prog + "|" + f.docType + "|" + f.docNo; });
        return api("sign_request", { ids: good.map(function (f) { return f.id; }), checked: checked }).then(function (res) {
          if (!res.ok) throw new Error(res.error || "送出失敗");
          msg("");
          showToast("已送出,稍後寫入待簽核清單");
          return loadStatus();
        });
      }).catch(function (err) {
        if (session) msg("無法確認表單狀態,沒有送簽:" + err.message);   // 查不到狀態一律不送(寧可擋下,避免送出不該送的單)
      }).then(function () { checking = false; if (alive()) updateButtons(); });
    });


    // ---- 已完成:勾選的表單已經簽核完成(例如自己在 ERP 簽完):從清單刪除,並發「簽核通過」通知到釘釘;採購單由電腦端 dingtalk_notify 傳真 ----
    $("sign-done").addEventListener("click", function () {
      var sel = forms.filter(function (f) { return picked[f.id]; });
      if (!sel.length || doneBusy || checking) return;
      if (sel.length > 30) { msg("一次最多標示 30 張已完成"); return; }
      var hasPo = sel.some(function (f) { return String(f.prog || "").toUpperCase() === "PURI07"; });   // 採購單「已完成」也會傳真給廠商
      var lines = sel.slice(0, 12).map(function (f) { return (f.name || f.prog) + " " + f.docType + "-" + f.docNo + (f.vendor ? " · " + f.vendor : ""); }).join("\n");
      if (!window.confirm("確定這 " + sel.length + " 張表單已經簽核完成嗎?\n\n" + lines + (sel.length > 12 ? "\n…" : "") +
        "\n\n按確定後會從待簽核清單刪除,並發送「簽核通過」通知到釘釘" + (hasPo ? ";採購單會同時傳真給廠商(ERP 須已確認)。" : "。"))) return;
      doneBusy = true; updateButtons(); msg("處理中…");
      api("signforms_done", { ids: sel.map(function (f) { return f.id; }) }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "處理失敗");
        sel.forEach(function (f) { delete picked[f.id]; });
        msg(res.missing ? "有 " + res.missing + " 張已經不在清單中(可能被別人處理了)" : "");
        showToast("已完成 " + res.done + " 張,稍後發送釘釘通知" + (hasPo ? "並傳真採購單" : ""));
        return loadForms();
      }).catch(function (err) {
        if (session) msg(err.message);
      }).then(function () { doneBusy = false; if (alive()) updateButtons(); });
    });

    // 背景自動更新:每 10 秒更新一次(辨識完成的表單、簽核結果會自動出現,不用按重新整理)。
    // 任何一次連線失敗都不會讓它停掉;離開這一頁就停止。回到分頁時馬上更新一次。
    function tick() {
      clearTimeout(tickTimer);
      if (!alive()) return;
      if (!document.hidden) { loadImgs(); loadForms(true); loadStatus(); }
      tickTimer = setTimeout(tick, 10000);
    }
    function onVisible() {
      if (!alive()) { document.removeEventListener("visibilitychange", onVisible); return; }   // 舊實例:自己拆掉
      if (document.visibilityState === "visible") tick();
    }
    document.addEventListener("visibilitychange", onVisible);

    if (!canConfirm) msg("您沒有「簽核」的權限(其他功能都可以使用),需要送出簽核或標示已完成請管理者開通「ERP:待簽核表單簽核」。");
    loadForms();
    loadImgs();
    loadStatus();
    tickTimer = setTimeout(tick, 10000);
  }

  // ---------- ERP 查詢:製造命令(製令查詢 / 變更查詢)、採購單(採單查詢 / 變更查詢) ----------
  // 按「確認」把條件送到中繼 → 公司電腦取走後直接用 SQL 查鼎新 ERP 資料庫(scripts/erpq_sql.py)→ 清單回傳,這一頁每 4 秒更新一次狀態。
  var ERPQ_CONFIRM = { N: "未確認", Y: "已確認" };

  // 送出一筆查詢給公司電腦,等結果回來(最多約 3 分鐘);成功回傳結果物件,失敗 / 逾時丟出 Error
  function erpqRunOnce(kind, cond) {
    return api("erpq_request", { kind: kind, cond: cond }).then(function (res) {
      if (!res.ok) throw new Error(res.error || "送出失敗");
      return new Promise(function (resolve, reject) {
        var tries = 0;
        (function poll() {
          api("erpq_get", { id: res.request.id }).then(function (g) {
            var r = g && g.request;
            if (r && r.state === "done") resolve(r.result || {});
            else if (r && r.state === "error") reject(new Error(r.msg || "查詢失敗"));
            else if (++tries > 60) reject(new Error("公司電腦沒有回應,請稍後再試"));
            else setTimeout(poll, 3000);
          }).catch(function () { if (++tries > 60) reject(new Error("連線失敗")); else setTimeout(poll, 5000); });
        })();
      });
    });
  }
  // 送簽前檢查:docs = ["程式|單別|單號", ...];回傳 { 單據: 原因 }(只有被擋下的才有,原因是要給送簽者看的文字)
  // 伺服器一次最多查 20 張,分批查;結果裡沒出現的單據一律擋下(沒查到不等於可以送)
  function checkSignable(docs) {
    var blocked = {}, seen = {};
    function batch(i) {
      return erpqRunOnce("sgc", { docs: docs.slice(i, i + 20) }).then(function (result) {
        (result.docs || []).forEach(function (d) {
          seen[d.prog + "|" + d.doc] = true;
          if (d.error) blocked[d.doc] = d.error;
        });
        return i + 20 < docs.length ? batch(i + 20) : blocked;
      });
    }
    return batch(0).then(function () {
      docs.forEach(function (s) {
        var p = s.split("|"), doc = p[1] + "-" + p[2];
        if (!seen[p[0].toUpperCase() + "|" + doc] && !blocked[doc]) blocked[doc] = "查不到確認碼,請檢查程式代碼、單別、單號";
      });
      return blocked;
    });
  }
  var ERPQ_KINDS = {
    moq:   { group: "製造命令", title: "製令查詢", perm: "erp_mo", confirm: ["N", "Y"],
             fields: [["proj", "專案代號"], ["prod", "產品品號"], ["type", "製令單別"], ["no", "製令單號"]] },
    mochg: { group: "製造命令", title: "變更查詢", perm: "erp_mo", confirm: ["N"],
             fields: [["type", "製令單別"], ["no", "製令單號"]] },
    // proj / prod 鍵借用為廠商代號 / 簡稱(erpq_sql.py 對應 TC004 / PURMA.MA002);簡稱常只記得一部分,預設 %like%
    poq:   { group: "採購單", title: "採單查詢", perm: "erp_po", confirm: ["N", "Y"], defOp: { prod: "%like%" },
             fields: [["type", "採購單別"], ["no", "採購單號"], ["proj", "廠商代號"], ["prod", "簡稱"]] },
    pochg: { group: "採購單", title: "變更查詢", perm: "erp_po", confirm: ["N"],
             fields: [["type", "採購單別"], ["no", "採購單號"]] },
    prq:   { group: "採購單", title: "請購查詢", perm: "erp_po", confirm: ["N", "Y"],
             fields: [["type", "請購單別"], ["no", "請購單號"]] },
    // 進貨 / 退貨查詢:proj / prod 鍵借用為「供應廠商(代號或簡稱)」「日期(yyyyMMdd,可打 2026-11-20)」(erpq_sql.py 對應 TG005 / TG003、TI004 / TI003)
    rcq:   { group: "採購單", title: "進貨查詢", perm: "erp_po", confirm: ["N", "Y"],
             fields: [["type", "進貨單別"], ["no", "進貨單號"], ["proj", "供應廠商"], ["prod", "進貨日期"]] },
    rtq:   { group: "採購單", title: "退貨查詢", perm: "erp_po", confirm: ["N", "Y"],
             fields: [["type", "退貨單別"], ["no", "退貨單號"], ["proj", "供應廠商"], ["prod", "退貨日期"]] },
    miq:   { group: "製造命令", title: "製令領料", perm: "erp_mo", confirm: ["N", "Y"],
             fields: [["type", "領料單別"], ["no", "領料單號"]] },
    mrq:   { group: "製造命令", title: "退料查詢", perm: "erp_mo", confirm: ["N", "Y"],
             fields: [["type", "退料單別"], ["no", "退料單號"]] },
    mfq:   { group: "製造命令", title: "生產入庫", perm: "erp_mo", confirm: ["N", "Y"],
             fields: [["type", "入庫單別"], ["no", "入庫單號"]] },
    slq:   { group: "銷貨單", title: "銷貨查詢", perm: "erp_sales", confirm: ["N", "Y"],
             fields: [["type", "銷貨單別"], ["no", "銷貨單號"]] },
    srq:   { group: "銷貨單", title: "銷退查詢", perm: "erp_sales", confirm: ["N", "Y"],
             fields: [["type", "銷退單別"], ["no", "銷退單號"]] },
    coq:   { group: "客戶訂單", title: "訂單查詢", perm: "erp_co", confirm: ["N", "Y"],   // proj / prod 鍵借用為客戶單號 / 客戶名稱(erpq_sql.py 對應 TC012 / TC053)
             fields: [["type", "訂單單別"], ["no", "訂單單號"], ["proj", "客戶單號"], ["prod", "客戶名稱"]] },
    cochg: { group: "客戶訂單", title: "變更查詢", perm: "erp_co", confirm: ["N"],
             fields: [["type", "訂單單別"], ["no", "訂單單號"]] },
    ivi:   { group: "庫存異動", title: "庫存領料", perm: "erp_inv", confirm: ["N", "Y"], fields: [["no", "單號"]] },
    ivz:   { group: "庫存異動", title: "零元入庫", perm: "erp_inv", confirm: ["N", "Y"], fields: [["no", "單號"]] },
    ivs:   { group: "庫存異動", title: "報廢查詢", perm: "erp_inv", confirm: ["N", "Y"], fields: [["no", "單號"]] },
    // 庫存狀態查詢(ERP INVQ01):條件欄位同 ERP「設定查詢條件」;不是單據,沒有確認碼也不能送簽;庫存數量是數字,只能比大小
    ivq:   { group: "庫存異動", title: "庫存狀態", perm: "erp_inv", confirm: [], noSign: true, hist: true, num: { qty: 1 },
             defOp: { code: "like%", name: "%like%", spec: "%like%" },
             fields: [["code", "品號"], ["name", "品名"], ["spec", "規格"], ["qty", "庫存數量"], ["wh", "主要庫別"]] }
  };
  // 送簽:查詢種類 → 待簽核清單的程式代碼(表單名稱優先用表單清單裡的名稱)
  var ERPQ_SIGN = { moq: { prog: "MOCI02", name: "製令" }, mochg: { prog: "MOCI12", name: "製令變更" },
                    poq: { prog: "PURI07", name: "採購單" }, pochg: { prog: "PURI08", name: "採購變更單" },
                    prq: { prog: "PURI05", name: "請購單" }, rcq: { prog: "PURI09", name: "進貨單" }, rtq: { prog: "PURI11", name: "退貨單" },
                    miq: { prog: "MOCI03", name: "製令領料單" }, mrq: { prog: "MOCI04", name: "製令退料單" }, mfq: { prog: "MOCI05", name: "生產入庫單" },
                    slq: { prog: "COPI08", name: "銷貨單" }, srq: { prog: "COPI09", name: "銷退單" },
                    coq: { prog: "COPI06", name: "客戶訂單" }, cochg: { prog: "COPI07", name: "訂單變更單" },
                    ivi: { prog: "INVI05", name: "庫存領料單" }, ivz: { prog: "INVI05", name: "零元入庫單" }, ivs: { prog: "INVI05", name: "報廢單" } };
  var erpqCond = {};      // 各頁輸入過的條件(換頁回來還在)
  var erpqInstance = 0;   // 每次進入查詢頁 +1,舊頁面的背景更新看到編號不同就停止

  // 每個條件的比較方式(同 ERP「設定查詢條件」):預設 =
  var ERPQ_OPS = ["=", ">=", "<=", "<>", "%like%", "%like", "like%"];
  var ERPQ_NUM_OPS = ["=", ">=", "<=", "<>"];   // 數字欄位(例:庫存數量)只能比大小
  function erpqOpSelect(k, cur, ops) {
    return '<select class="erpq-op" data-k="op_' + k + '" aria-label="比較方式">' +
      (ops || ERPQ_OPS).map(function (o) { return '<option value="' + esc(o) + '"' + ((cur || "=") === o ? " selected" : "") + '>' + esc(o) + '</option>'; }).join("") +
      '</select>';
  }
  // 各欄位的預設比較方式:一般是 =;庫存狀態的品號 / 品名 / 規格預設用 like%、%like%(只打一部分也找得到)
  function erpqDefOp(kind, k) { var K = ERPQ_KINDS[kind]; return (K && K.defOp && K.defOp[k]) || "="; }
  function erpqCondText(kind, cond) {
    var K = ERPQ_KINDS[kind], parts = [];
    var op = function (k) { var o = cond && cond["op_" + k]; return o ? " " + o + " " : "="; };
    K.fields.forEach(function (f) { if (cond && cond[f[0]]) parts.push(f[1] + op(f[0]) + cond[f[0]]); });
    if (cond && cond.confirm) parts.push("確認碼" + op("confirm") + (ERPQ_CONFIRM[cond.confirm] || cond.confirm));
    return parts.join("、");
  }

  // 查詢結果的勾選與「送簽」:勾選的單據加入待簽核清單(同一張已在清單會略過)
  function setupErpqSend(box, kind, cols, rows) {
    var S = ERPQ_SIGN[kind];
    var sameCode = signFormList().filter(function (p) { return p.code === S.prog; });
    var exact = sameCode.filter(function (p) { return p.name === S.name; })[0];
    var name = exact ? exact.name : (sameCode.length === 1 ? sameCode[0].name : S.name);
    var colOf = function (re) { for (var i = 0; i < cols.length; i++) if (re.test(cols[i])) return i; return -1; };
    var iType = colOf(/單別$/), iNo = colOf(/單號$/), iVendor = colOf(/^廠商$/);
    var sendBtn = box.querySelector("#erpq-send"), msgEl = box.querySelector("#erpq-send-msg");
    var picks = function () { return Array.prototype.slice.call(box.querySelectorAll(".erpq-pick")); };
    var update = function () {
      var all = picks(), on = all.filter(function (c) { return c.checked; }).length;
      sendBtn.disabled = !on;
      sendBtn.textContent = on ? "送簽(" + on + ")" : "送簽";
      Array.prototype.forEach.call(box.querySelectorAll(".erpq-all"), function (a) {
        a.checked = all.length > 0 && on === all.length;
        a.indeterminate = on > 0 && on < all.length;
        a.disabled = !all.length;
      });
      all.forEach(function (c) { var tr = c.closest("tr"); if (tr) tr.classList.toggle("picked", c.checked); });
    };
    box.addEventListener("change", function (e) {
      if (e.target.classList.contains("erpq-all")) {
        var on = e.target.checked;
        picks().forEach(function (c) { c.checked = on; });
      }
      if (e.target.classList.contains("erpq-all") || e.target.classList.contains("erpq-pick")) update();
    });
    sendBtn.addEventListener("click", function () {
      var chosen = picks().filter(function (c) { return c.checked; });
      if (!chosen.length) return;
      if (iType < 0 || iNo < 0) { msgEl.textContent = "查詢結果沒有單別/單號欄位,無法送簽"; msgEl.className = "erpq-msg bad"; return; }
      // 送簽前先看這一列的確認碼:只有「N:未確認」才能送簽,其餘(已確認 / 作廢 / 確認失敗)擋下並提醒;
      // 這裡用的是查詢當時的狀態,真正送去簽核前(待簽核表單的「確認」)還會再向 ERP 確認一次
      var iConf = colOf(/^確認碼$/);
      if (iConf >= 0) {
        var bad = chosen.filter(function (c) { return String(rows[+c.getAttribute("data-i")][iConf] || "").trim().charAt(0).toUpperCase() !== "N"; });
        if (bad.length) {
          var badText = bad.slice(0, 12).map(function (c) {
            var r = rows[+c.getAttribute("data-i")];
            return String(r[iType] || "").trim() + "-" + String(r[iNo] || "").trim() + "(" + (String(r[iConf] || "").trim() || "確認碼空白") + ")";
          }).join("\n");
          bad.forEach(function (c) { c.checked = false; });
          update();
          chosen = chosen.filter(function (c) { return bad.indexOf(c) < 0; });
          window.alert("有 " + bad.length + " 張單據不能送簽,已取消勾選:\n\n" + badText + (bad.length > 12 ? "\n…" : "") +
            "\n\n只有確認碼是「未確認」的單據才能送簽(已確認的不需要再簽,作廢的不能簽)。" + (chosen.length ? "\n\n其餘 " + chosen.length + " 張照常送簽。" : ""));
          if (!chosen.length) return;
        }
      }
      var items = chosen.map(function (c) {
        var row = rows[+c.getAttribute("data-i")];
        return { name: name, prog: S.prog, docType: String(row[iType] || "").trim(), docNo: String(row[iNo] || "").trim(),
                 vendor: iVendor >= 0 ? String(row[iVendor] || "").trim() : "" };
      });
      sendBtn.disabled = true;
      sendBtn.textContent = "送簽中…";
      api("signforms_add", { items: items }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "送簽失敗");
        var skipped = res.skipped || [], skippedDocs = {};
        skipped.forEach(function (x) { skippedDocs[x.doc] = x.reason; });
        chosen.forEach(function (c, k) {
          var key = items[k].docType + "-" + items[k].docNo, cell = c.closest("td");
          if (skippedDocs[key] === undefined || skippedDocs[key] === "已在待簽核清單中") {
            cell.innerHTML = '<span class="erpq-sent" title="已送簽(已在待簽核清單)">✓</span>';
            var trS = cell.closest("tr");
            if (trS) { trS.classList.remove("picked"); trS.classList.add("sent"); }
          } else {
            c.checked = false;
          }
        });
        update();
        msgEl.className = "erpq-msg" + (skipped.length ? " warn" : " ok");
        msgEl.innerHTML = "已加入待簽核清單 " + res.added + " 張" +
          (skipped.length ? ";略過 " + skipped.length + " 張:" + esc(skipped.map(function (x) { return x.doc + "(" + x.reason + ")"; }).join("、")) : "") +
          ' · <a href="#/erp/sign">前往待簽核表單</a>';
        if (res.added) showToast("已加入待簽核清單 " + res.added + " 張");
      }).catch(function (err) {
        msgEl.className = "erpq-msg bad";
        msgEl.textContent = err.message;
        update();
      });
    });
    update();
  }

  // 庫存狀態:某品號的歷史異動明細(同 ERP INVQ01「查歷史異動」)。彈出視窗,可加庫別、日期區間再查;
  // 成本欄位(單位成本、異動金額、金額合計)只有帳號有「cost」權限時公司電腦才會附上(Apps Script 依權限決定)
  function openIvHistory(code, name, spec) {
    var modal = el(
      '<div class="modal-backdrop"><div class="modal modal-wide sgv-modal ivh-modal" role="dialog" aria-modal="true" aria-labelledby="ivh-h">' +
        '<h2 id="ivh-h">歷史異動</h2>' +
        '<p class="rcv-intro"><b>' + esc(code) + '</b> ' + esc(name) + (spec ? ' · ' + esc(spec) : '') + '</p>' +
        '<form class="ivh-form" id="ivh-form" autocomplete="off">' +
          '<label>庫別<input type="text" id="ivh-wh" maxlength="10" spellcheck="false" /></label>' +
          '<label>日期(起)<input type="text" id="ivh-from" inputmode="numeric" maxlength="10" placeholder="例 20260101" /></label>' +
          '<label>日期(迄)<input type="text" id="ivh-to" inputmode="numeric" maxlength="10" placeholder="例 20261231" /></label>' +
          '<button type="submit" class="btn btn-sm" id="ivh-ok">查詢</button>' +
        '</form>' +
        '<div class="erpq-status" id="ivh-status"></div>' +
        '<div class="sgv-body" id="ivh-result"></div>' +
        '<div class="modal-actions"><button type="button" class="btn" id="ivh-close">關閉</button></div>' +
      '</div></div>'
    );
    document.body.appendChild(modal);
    var st = modal.querySelector("#ivh-status"), box = modal.querySelector("#ivh-result"), ok = modal.querySelector("#ivh-ok");
    var gone = false, runId = 0;
    function close() { gone = true; document.removeEventListener("keydown", onKey); if (modal.parentNode) modal.parentNode.removeChild(modal); }
    function onKey(e) { if (e.key === "Escape") close(); }
    document.addEventListener("keydown", onKey);
    modal.querySelector("#ivh-close").addEventListener("click", close);
    modal.addEventListener("click", function (e) { if (e.target === modal) close(); });

    function show(r) {
      var res = r.result || { cols: [], rows: [] }, cols = res.cols || [], rows = res.rows || [];
      st.className = "erpq-status ok";
      st.innerHTML = '<b>共 ' + rows.length + ' 筆異動</b>' + (r.msg ? '<div class="erpq-hint">' + esc(r.msg) + '</div>' : '');
      var iIO = cols.indexOf("入出別");
      box.innerHTML = rows.length
        ? '<div class="sgv-lines"><table class="lbl-table erpq-dtable"><thead><tr class="lbl-titles">' +
            cols.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join("") + '</tr></thead><tbody>' +
            rows.map(function (row) {
              return '<tr' + (iIO >= 0 && row[iIO] === "出庫" ? ' class="ivh-out"' : '') + '>' +
                cols.map(function (c, j) { return '<td data-k="' + esc(c) + '">' + esc(row[j]) + '</td>'; }).join("") + '</tr>';
            }).join("") + '</tbody></table></div>'
        : '<div class="lbl-empty">這個條件下沒有異動紀錄</div>';
    }

    function run() {
      var cond = { code: code, op_code: "=" };
      var wh = modal.querySelector("#ivh-wh").value.trim();
      var f = modal.querySelector("#ivh-from").value.replace(/[-\/.\s]/g, ""), t = modal.querySelector("#ivh-to").value.replace(/[-\/.\s]/g, "");
      if ((f && !/^\d{8}$/.test(f)) || (t && !/^\d{8}$/.test(t))) { st.className = "erpq-status bad"; st.innerHTML = '<b>日期要輸入 8 位數字,例 20260101</b>'; return; }
      if (wh) { cond.wh = wh; cond.op_wh = "="; }
      if (f) cond.dfrom = f;
      if (t) cond.dto = t;
      var my = ++runId;
      ok.disabled = true; ok.textContent = "查詢中…";
      st.className = "erpq-status busy"; st.innerHTML = '<b>已送出,等待公司電腦查詢 ERP 資料庫…(約 10 秒~1 分鐘)</b>';
      box.innerHTML = "";
      function fail(msgText) {
        if (gone || my !== runId) return;
        ok.disabled = false; ok.textContent = "查詢";
        st.className = "erpq-status bad"; st.innerHTML = '<b>' + esc(msgText) + '</b>';
      }
      api("erpq_request", { kind: "ivh", cond: cond }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "送出失敗");
        var tries = 0;
        (function poll() {
          if (gone || my !== runId) return;
          api("erpq_get", { id: res.request.id }).then(function (g) {
            var r = g && g.request;
            if (gone || my !== runId) return;
            if (r && r.state === "done") { ok.disabled = false; ok.textContent = "查詢"; show(r); }
            else if (r && r.state === "error") fail("查詢失敗:" + (r.msg || ""));
            else if (++tries > 100) fail("公司電腦沒有回應,請稍後再試");
            else setTimeout(poll, 3000);
          }).catch(function () { if (++tries > 100) fail("連線失敗"); else setTimeout(poll, 5000); });
        })();
      }).catch(function (err) { fail("查詢失敗:" + err.message); });
    }
    modal.querySelector("#ivh-form").addEventListener("submit", function (e) { e.preventDefault(); run(); });
    run();   // 一打開就先查全部歷史
  }

  function renderErpQuery(app, kind) {
    var K = ERPQ_KINDS[kind];
    if (!can(K.perm)) { location.hash = "#/erp"; return; }
    var myInst = ++erpqInstance, timer = null, busy = false;
    var C = erpqCond[kind] || (erpqCond[kind] = {});
    var alive = function () { return myInst === erpqInstance && document.body.contains(document.getElementById("erpq-form")); };

    // 專案代號 / 產品品號的輸入建議(來自在線製令資料,也可以自己打)
    var lists = "";
    if (kind === "moq") {
      var seenP = {}, prods = [];
      (state.data.projects || []).forEach(function (p) {
        (p.orders || []).forEach(function (o) { if (o.productCode && !seenP[o.productCode]) { seenP[o.productCode] = 1; prods.push(o); } });
      });
      lists = '<datalist id="erpq-dl-proj">' + (state.data.projects || []).map(function (p) { return '<option value="' + esc(p.code) + '">' + esc(p.name) + '</option>'; }).join("") + '</datalist>' +
        '<datalist id="erpq-dl-prod">' + prods.map(function (o) { return '<option value="' + esc(o.productCode) + '">' + esc(o.productName) + '</option>'; }).join("") + '</datalist>';
    }

    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/erp">ERP</a> / ' + esc(K.group) + ' / ' + esc(K.title) + '</div>' +
      '<h1 class="page-title">' + esc(K.title) + '<span class="sub">' + esc(K.group) + '</span></h1>' +
      '<section class="sign-card erpq-card">' +
        '<form id="erpq-form" class="erpq-form" autocomplete="off">' +
          K.fields.map(function (f) {
            var extra = (kind === "moq" && f[0] === "proj") ? ' list="erpq-dl-proj"' : (kind === "moq" && f[0] === "prod") ? ' list="erpq-dl-prod"' :
              f[0] === "type" ? ' inputmode="numeric" maxlength="6"' : f[0] === "no" ? ' inputmode="numeric" maxlength="14"' :
              ((kind === "rcq" || kind === "rtq") && f[0] === "prod") ? ' inputmode="numeric" maxlength="10" placeholder="例 20261120"' :
              ((kind === "rcq" || kind === "rtq") && f[0] === "proj") ? ' placeholder="代號或簡稱"' :
              (K.num && K.num[f[0]]) ? ' inputmode="decimal"' : "";
            return '<div class="erpq-f"><span>' + esc(f[1]) + '</span><div class="erpq-in">' +
              erpqOpSelect(f[0], C["op_" + f[0]] || erpqDefOp(kind, f[0]), (K.num && K.num[f[0]]) ? ERPQ_NUM_OPS : null) +
              '<input type="text" data-k="' + f[0] + '" value="' + esc(C[f[0]] || "") + '"' + extra + ' spellcheck="false" aria-label="' + esc(f[1]) + '" /></div></div>';
          }).join("") +
          (K.confirm.length
            ? '<div class="erpq-f"><span>確認碼</span><div class="erpq-in">' + erpqOpSelect("confirm", C.op_confirm) +
              '<select data-k="confirm" aria-label="確認碼"><option value=""></option>' +
              K.confirm.map(function (v) { return '<option value="' + v + '"' + (C.confirm === v ? " selected" : "") + '>' + ERPQ_CONFIRM[v] + '</option>'; }).join("") +
              '</select></div></div>'
            : '') +
          '<div class="erpq-btns">' +
            '<button type="button" class="btn btn-sm btn-secondary" id="erpq-clear">清除</button>' +
            '<button type="submit" class="btn btn-sm" id="erpq-ok">確認</button>' +
          '</div>' +
        '</form>' +
        '<p class="erpq-msg" id="erpq-msg"></p>' +
      '</section>' +
      '<section class="sign-card erpq-card">' +
        '<h2 class="sign-h">查詢結果</h2>' +
        '<div class="erpq-status" id="erpq-status">讀取中…</div>' +
        '<div id="erpq-result"></div>' +
      '</section>' + lists;

    var form = document.getElementById("erpq-form");
    function msg(t, bad) { var el = document.getElementById("erpq-msg"); if (el) { el.textContent = t || ""; el.classList.toggle("bad", !!bad); } }
    function setBusy(b) { busy = b; var ok = document.getElementById("erpq-ok"); if (ok) { ok.disabled = b; ok.textContent = b ? "查詢中…" : "確認"; } }

    form.addEventListener("input", function (e) { var k = e.target.getAttribute("data-k"); if (k) C[k] = e.target.value.trim(); });
    form.addEventListener("change", function (e) { var k = e.target.getAttribute("data-k"); if (k) C[k] = e.target.value.trim(); });
    document.getElementById("erpq-clear").addEventListener("click", function () {
      Object.keys(C).forEach(function (k) { delete C[k]; });
      var els = form.querySelectorAll("[data-k]");
      for (var i = 0; i < els.length; i++) {   // 比較方式恢復成預設(一般是 =)
        var ek = els[i].getAttribute("data-k") || "";
        els[i].value = els[i].classList.contains("erpq-op") ? erpqDefOp(kind, ek.replace(/^op_/, "")) : "";
      }
      msg("");
      clearTimeout(timer);   // 查詢結果一起清掉
      showRequest(null);
      var first = form.querySelector("input[data-k]");
      if (first) first.focus();
    });

    function showRequest(r) {
      var st = document.getElementById("erpq-status"), box = document.getElementById("erpq-result");
      if (!st || !box) return;
      if (!r) {
        st.className = "erpq-status";
        st.textContent = "尚未查詢。輸入條件後按「確認」,公司電腦會直接查詢 ERP 資料庫並把清單傳回這裡(約 10 秒~1 分鐘)。比較方式預設「=」(完全相同);只輸入部分號碼時請改成 like%(開頭相同)或 %like%(包含)。";
        box.innerHTML = "";
        setBusy(false);
        return;
      }
      var when = new Date(r.ts).toLocaleString("zh-TW", { hour12: false });
      var head = '<div class="erpq-cond">條件:' + esc(erpqCondText(kind, r.cond) || "(無)") + ' · ' + esc(when) + '</div>';
      st.className = "erpq-status" + (r.state === "error" ? " bad" : r.state === "done" ? " ok" : " busy");
      if (r.state === "queued") {
        st.innerHTML = head + '<b>已送出,等待公司電腦開始查詢…</b>' +
          (Date.now() - r.ts > 3 * 60000 ? '<div class="erpq-hint">超過 3 分鐘還沒開始,可能是公司電腦沒有開機或網路中斷。</div>' : '');
        box.innerHTML = "";
      } else if (r.state === "running") {
        st.innerHTML = head + '<b>正在查詢 ERP 資料庫…</b>';
        box.innerHTML = "";
      } else if (r.state === "error") {
        st.innerHTML = head + '<b>查詢失敗:' + esc(r.msg || "") + '</b>';
        box.innerHTML = "";
      } else {
        var res = r.result || { cols: [], rows: [] };
        var cols = res.cols || [], rows = res.rows || [];
        st.innerHTML = head + '<b>查詢完成:共 ' + rows.length + ' 筆</b>' + (r.msg ? '<div class="erpq-hint">' + esc(r.msg) + '</div>' : '');
        // 單身明細:dcols / details 與 rows 一一對應(details[i] 為 null = 沒附單身);點單頭列展開或收合
        var dcols = res.dcols || [], details = res.details || [], hasD = dcols.length > 0;
        var detailHtml = function (i) {
          var d = details[i];
          if (!d) return '<div class="erpq-dnone">' + (K.noSign ? "沒有附各庫庫存" : "這張單沒有附單身") + '(結果太多,請加條件縮小範圍)</div>';
          if (!d.length) return '<div class="erpq-dnone">' + (K.noSign ? "各庫庫存都是 0" : "沒有單身資料") + '</div>';
          return '<table class="lbl-table erpq-dtable"><thead><tr class="lbl-titles">' +
            dcols.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join("") + '</tr></thead><tbody>' +
            d.map(function (line) {
              return '<tr>' + dcols.map(function (c, j) { return '<td data-k="' + esc(c) + '">' + esc(line[j]) + '</td>'; }).join("") + '</tr>';
            }).join("") + '</tbody></table>';
        };
        var canSend = !K.noSign;   // 庫存狀態這類不是單據的查詢:沒有勾選與送簽
        var stockBtn = hasD && !canSend;   // 庫存狀態:左邊「各庫庫存」是一顆鍵,按了才顯示各庫庫存量
        var openAll = rows.length === 1 && !stockBtn;   // 只有一張單就直接展開(庫存狀態不自動展開)
        var emptyText = canSend ? "ERP 查無符合條件的單據" : "ERP 查無符合條件的資料";
        box.innerHTML = rows.length
          ? '<div class="erpq-tools">' +
              (canSend ? '<label class="erpq-all-m"><input type="checkbox" class="erpq-all" /> 全選</label>' : '<span></span>') +
              '<span class="erpq-tools-r">' +
                (hasD && rows.length > 1 ? '<button type="button" class="btn btn-sm btn-secondary" id="erpq-expand">全部展開</button>' : '') +
                (canSend ? '<button type="button" class="btn btn-sm" id="erpq-send" disabled title="把勾選的單據加入「待簽核表單」清單">送簽</button>' : '') +
              '</span>' +
            '</div>' +
            (canSend ? '<p class="erpq-msg" id="erpq-send-msg"></p>' : '') +
            '<div class="erpq-wrap"><table class="lbl-table erpq-table' + (kind === "ivq" ? ' erpq-ivq' : '') + '"><thead><tr class="lbl-titles">' +
              (canSend ? '<th class="c-chk"><input type="checkbox" class="erpq-all" aria-label="全選" title="全選" /></th>' : '') +
              (hasD ? '<th>' + (canSend ? '單身' : '各庫庫存') + '</th>' : '') + (K.hist ? '<th>歷史異動</th>' : '') +
              cols.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join("") + '</tr></thead><tbody>' +
              rows.map(function (row, i) {
                var n = details[i] ? details[i].length : null;
                var tg = stockBtn
                  ? '<td class="erpq-act" data-k="各庫庫存"><button type="button" class="btn btn-sm btn-secondary erpq-stock" data-i="' + i + '" aria-expanded="false">各庫庫存</button></td>'
                  : hasD ? '<td class="erpq-tg" data-k="單身"><span class="erpq-arrow">' + (openAll ? "▾" : "▸") + '</span> <span class="erpq-tgl">單身 </span>' + (n === null ? "-" : n + " 項") + '</td>' : '';
                return '<tr class="' + (hasD ? "erpq-hrow" : "erpq-row") + (openAll ? " open" : "") + '" data-i="' + i + '"' +
                  (hasD ? ' tabindex="0" aria-expanded="' + (openAll ? "true" : "false") + '"' : '') + '>' +
                  (canSend ? '<td class="c-chk erpq-chk"><input type="checkbox" class="erpq-pick" data-i="' + i + '" aria-label="選取" /></td>' : '') + tg +
                  (K.hist ? '<td class="erpq-act" data-k="歷史異動"><button type="button" class="btn btn-sm btn-secondary erpq-hist" data-i="' + i + '">歷史異動</button></td>' : '') +
                  cols.map(function (c, j) { return '<td data-k="' + esc(c) + '">' + esc(row[j]) + '</td>'; }).join("") + '</tr>' +
                  (hasD ? '<tr class="erpq-drow" data-i="' + i + '"' + (openAll ? "" : " hidden") + '><td colspan="' + (cols.length + (canSend ? 2 : 1) + (K.hist ? 1 : 0)) + '">' +
                    (openAll ? detailHtml(i) : "") + '</td></tr>' : '');
              }).join("") + '</tbody></table></div>'
          : '<div class="lbl-empty">' + emptyText + '</div>';
        if (rows.length && canSend) setupErpqSend(box, kind, cols, rows);
        if (rows.length && K.hist) {   // 庫存狀態:每列的「歷史異動」鍵 → 彈出該品號的歷史異動明細
          box.querySelector("tbody").addEventListener("click", function (e) {
            var b = e.target.closest(".erpq-hist");
            if (!b) return;
            var row = rows[+b.getAttribute("data-i")] || [];
            openIvHistory(row[0] || "", row[1] || "", row[2] || "");
          });
        }
        if (hasD && rows.length) {
          var toggle = function (tr, open) {
            var i = tr.getAttribute("data-i"), drow = box.querySelector('tr.erpq-drow[data-i="' + i + '"]');
            if (!drow) return;
            if (open === undefined) open = drow.hidden;
            if (open && !drow.firstChild.innerHTML) drow.firstChild.innerHTML = detailHtml(+i);   // 第一次展開才產生,結果很多時比較快
            drow.hidden = !open;
            tr.classList.toggle("open", open);
            tr.setAttribute("aria-expanded", open ? "true" : "false");
            var ar = tr.querySelector(".erpq-arrow");
            if (ar) ar.textContent = open ? "▾" : "▸";
            var sbtn = tr.querySelector(".erpq-stock");
            if (sbtn) { sbtn.setAttribute("aria-expanded", open ? "true" : "false"); sbtn.classList.toggle("on", open); }
          };
          box.querySelector("tbody").addEventListener("click", function (e) {
            var sb = e.target.closest(".erpq-stock");   // 庫存狀態:「各庫庫存」鍵展開 / 收合該列的各庫庫存量
            if (sb) { toggle(sb.closest("tr.erpq-hrow")); return; }
            if (stockBtn) return;   // 庫存狀態:只有按鍵會展開,點列的其他地方不動作
            if (e.target.closest(".erpq-chk") || e.target.closest(".erpq-act")) return;   // 點核取方塊、按鍵不展開
            var tr = e.target.closest("tr.erpq-hrow");
            if (tr) toggle(tr);
          });
          // 鍵盤:焦點在單頭列時,Enter / 空白鍵展開收合單身
          box.querySelector("tbody").addEventListener("keydown", function (e) {
            if (!e.target.classList || !e.target.classList.contains("erpq-hrow")) return;
            if (e.key === "Enter" || e.key === " ") { e.preventDefault(); toggle(e.target); }
          });
          var ex = document.getElementById("erpq-expand");
          if (ex) ex.addEventListener("click", function () {
            var open = ex.textContent === "全部展開";
            var hs = box.querySelectorAll("tr.erpq-hrow");
            for (var k = 0; k < hs.length; k++) toggle(hs[k], open);
            ex.textContent = open ? "全部收合" : "全部展開";
          });
        }
      }
      setBusy(r.state === "queued" || r.state === "running");
    }

    function poll(id) {
      clearTimeout(timer);
      if (!alive()) return;
      api("erpq_get", id ? { id: id } : { kind: kind }).then(function (res) {
        if (!alive()) return;
        if (!res.ok) {   // 後端暫時出錯:顯示原因並繼續問,不能就此停住
          msg(res.error || "讀取查詢結果失敗,稍後再試", true);
          timer = setTimeout(function () { poll(id); }, 8000);
          return;
        }
        msg("");
        var r = res.request;
        // 剛進入頁面:之前查完的結果不再顯示(離開頁面就清除);只有還在查詢中的才接著顯示
        if (!id && r && r.state !== "queued" && r.state !== "running") r = null;
        showRequest(r);
        if (r && (r.state === "queued" || r.state === "running")) timer = setTimeout(function () { poll(r.id); }, 4000);
      }).catch(function () {
        if (alive()) timer = setTimeout(function () { poll(id); }, 8000);   // 連線失敗就晚一點再試
      });
    }

    form.addEventListener("submit", function (e) {
      e.preventDefault();
      if (busy) return;
      var cond = {};
      K.fields.forEach(function (f) { if (C[f[0]]) { cond[f[0]] = C[f[0]]; cond["op_" + f[0]] = C["op_" + f[0]] || erpqDefOp(kind, f[0]); } });
      var badNum = K.num && Object.keys(K.num).filter(function (k) { return cond[k] && isNaN(Number(String(cond[k]).replace(/,/g, ""))); })[0];
      if (badNum) { msg("庫存數量要輸入數字", true); return; }
      if (C.confirm) { cond.confirm = C.confirm; cond.op_confirm = C.op_confirm || "="; }
      if (!Object.keys(cond).length) { msg("請至少輸入一個查詢條件", true); return; }
      msg("");
      setBusy(true);
      api("erpq_request", { kind: kind, cond: cond }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "送出失敗");
        showRequest(res.request);
        poll(res.request.id);
      }).catch(function (err) {
        setBusy(false);
        msg(err.message, true);
      });
    });

    poll(null);
  }

  // ---------- 廠商清單:資料來自 WMS.xlsx「Supplier」工作表(隨網站資料一起發布) ----------
  var vendorQuery = "";
  // 繁體 → 簡體 對照(用 Windows 內建的轉換產生,只列出兩者不同的字):搜尋時兩邊都轉成簡體再比對,繁體關鍵字也找得到簡體資料
  var T2S_T = "丟並亂亙亞伋伕佇佈佔佪併來侖侶侷俁係俠倀倆倉個們倖倣倫偉側偵偺偽傑傖傘備傢傭傯傳傴債傷傾僂僅僇僉僑僕僥僨僱價儀儂億儅儈儉儐儔儕儘償優儲儷儸儺儻儼兇兌兒兗內兩冊冑冪凈凍凜凱別刪剄則剋剎剛剝剮剴創剷劃劇劉劊劌劍劑劻勁動勗務勛勝勞勢勣勦勱勵勸勻匭匯匱區協卹卻厙厭厲厴參叢吋吳吶呂呎咼員唄唸問啞啟啣喚喪喫喬單喲嗆嗇嗎嗚嗩嗶嘆嘍嘔嘖嘗嘜嘩嘮嘯嘰嘵嘸噁噓噠噥噦噯噲噴噸噹嚀嚇嚌嚕嚙嚥嚦嚨嚮嚳嚴嚶囀囁囂囅囈囉囌囑囪圇國圍園圓圖團坰埡執堅堊堝堯報場堿塊塋塏塒塗塢塤塵塹墊墑墜墮墳墻墾壇壎壓壘壙壚壞壟壢壩壯壺壽夠夢夾奐奧奩奪奮妝妳姍姦姪娛婁婦婭媧媯媼媽嫗嫵嫻嬈嬋嬌嬙嬝嬡嬤嬪嬰嬸孃孌孫學孿宮寢實寧審寫寬寵寶將專尋對導尷屆屜屝屢層屨屬岡岧峴島峽崍崗崙崠崢崳嵐嵒嶁嶄嶇嶗嶠嶧嶸嶺嶼嶽巋巑巒巔巖巰巹帥師帳帶幀幃幗幘幟幣幫幬幹幾庂庫廁廂廄廈廚廝廟廠廡廢廣廩廬廱廳弒弔弳張強彆彈彊彌彎彙彥彫彿徑從徠復徬徹恆恥悅悵悶悽惡惱惲惻愛愜愨愴愷愾慄慇態慍慘慚慟慣慪慫慮慳慶慼憂憊憐憑憒憚憤憫憮憲憶懇應懌懍懞懟懣懨懲懶懷懸懺懼懾戀戇戉戔戧戩戰戲戶扐扠扢扺抃抆抎抴拋挶挾捍捨捫捲掃掄掙掛採揀揚換揮揹搆損搖搗搟搶摑摜摟摯摳摶摻撈撐撓撚撟撢撣撥撫撲撳撻撾撿擁擄擇擊擋擔據擠擣擬擯擰擱擲擴擷擺擻擼擾攄攆攏攔攖攙攛攜攝攢攣攤攪攬攷敗敘敵數斂斃斕斬斷旂時晉晝晞暈暉暘暢暫暱暸曄曆曇曉曖曠曬書會朧朮杇東枙枴柵桿梔條梟棄棖棗棟棧棲椏楊楓楨業極榦榪榮榿槃構槍槓槧槨槳樁樂樅樑樓標樞樣樸樹樺橈橋機橢橫檁檉檔檜檢檣檯檳檸檻櫃櫓櫚櫛櫝櫞櫟櫥櫧櫨櫪櫬櫳櫸櫺櫻欄權欏欒欖欞欽歎歐歟歡歲歷歸歿殘殞殤殫殮殯殲殺殼毀毆毌毬毿氈氌氣氫氬氳氾汍汎汙決沒沖況洩洶浬浹涇涼淒淚淥淨淪淵淶淺渙減渦測渾湊湞湧湯溈準溝溫溼滄滅滌滎滬滯滲滷滸滾滿漁漚漢漣漬漲漸漿潁潑潔潛潟潤潯潰潷潿澀澆澇澗澠澤澩澮澱濁濃濕濘濛濟濤濫濰濱濺濼濾瀅瀆瀉瀋瀏瀕瀘瀝瀟瀠瀧瀨瀰瀲瀾灃灄灑灕灘灝灣灤災為烏烴無煉煒煙煢煥煩煬熒熗熱熾燁燄燈燉燐燒燙燜營燦燬燭燴燼燾爍爐爛爭爺爾牆牘牪牴牽犖犛犢犧狀狹狽猙猶猻獄獅獎獨獪獫獮獰獲獵獷獸獺獻獼玀玆玨珮現琺琿瑋瑣瑤瑩瑪瑯璉璣璦環璽瓊瓏瓔瓖瓚甌甕產甦畝畢畫畬異當疇疊疿痙痠痲痳痺瘋瘍瘓瘞瘡瘧瘺療癆癇癉癘癟癡癢癤癥癩癬癭癮癰癱癲發皚皰皸皺皻盜盞盡監盤盧盪眥眾睏睜睞睪瞇瞞瞭瞼矇矓矚矯砲硃硤硨硯碩碭確碼磚磣磧磯磽礎礙礦礪礫礬礱祅祇祐祕祿禍禎禦禪禮禰禱禿秈稅稈稜稟種稱穀穌積穎穡穢穩穫窩窪窮窯窶窺竄竅竇竊競笻筆筍筧箄箇箋箏節範築篋篠篤篩篳簀簍簑簞簡簣簫簷簽簾籃籌籐籜籟籠籤籥籩籪籬籮籲粵糝糞糢糧糰糲糴糶糾紀紂約紅紆紇紈紉紋納紐紓純紕紗紙級紛紜紡細紱紲紳紹紺紼紿絀終絃組絆絎結絕絛絞絡絢給絨統絲絳絹綁綃綆綈綏經綜綞綠綢綣綬維綰綱網綴綵綸綹綺綻綽綾綿緄緇緊緋緒緗緘緙線緝緞締緡緣緦編緩緬緯緱緲練緶緹緻縈縉縊縋縐縑縚縛縝縞縟縣縫縭縮縯縱縲縳縴縵縶縷縹總績繃繅繆繈繒織繕繚繞繡繢繩繪繫繭繯繰繳繹繼繽繾纈纊續纍纏纓纔纖纘纜缽罈罌罰罵罷羅羆羈羋羥羨義習翹耑耬聖聞聯聰聲聳聵聶職聹聽聾肅脅脈脛脣脧脩脫脹腎腡腦腫腳腸膃膚膠膩膽膾膿臉臍臏臘臚臟臠臥臨臺與興舉舊艙艣艤艦艫艱艷艸芐芻苧茍茲荊莊莖莢莧華菴萇萊萬萵葉葒著葦葯葷蒔蒞蒼蓀蓋蓮蓯蓽蔆蔔蔞蔣蔥蔦蔭蕁蕆蕎蕓蕕蕘蕢蕩蕪蕭蕷薈薊薌薑薔薟薦薧薩薺藍藎藝藥藪藶藷藹藺蘄蘆蘇蘊蘋蘗蘚蘞蘢蘭蘺蘿處虛虜號虧蛺蛻蜆蝕蝦蝸螄螞螢螻蟄蟈蟣蟬蟯蟲蟶蟻蠅蠆蠐蠑蠔蠟蠣蠱蠶蠻衊術衛衝衹袞裊裏補裝裡製複褲褳褸褻襖襝襠襤襪襬襯襲覈見規覓視覘覡覦親覬覯覲覷覺覽覿觀觔觴觶觸訂訃計訊訌討訐訓訕訖託記訛訝訟訢訣訥訪設許訴訶診註証詁詆詎詐詒詔評詘詛詞詠詡詢詣試詩詫詬詭詮詰話該詳詵詼詿誄誅誆誇誌認誑誒誕誘誚語誠誡誣誤誥誦誨說誰課誶誹誼調諂諄談諉請諍諏諑諒論諗諛諜諞諢諤諦諧諫諭諮諱諳諶諷諸諺諼諾謀謁謂謄謅謊謎謐謔謖謗謙謚講謝謠謨謫謬謳謹謾證譎譏譖識譙譚譜譟譫譯議譴護譽讀變讎讒讓讕讖讚讜讞豈豎豐豔豬貍貓貝貞負財貢貧貨販貪貫責貯貰貲貳貴貶買貸貺費貼貽貿賀賁賂賃賄賅資賈賊賑賒賓賕賚賜賞賠賡賢賣賤賦賧質賬賭賴賺賻購賽賾贄贅贈贊贍贏贐贓贖贗贛趕趙趨趲跡跼踐踡踫踴蹌蹕蹠蹣蹤蹺躉躊躋躍躑躒躓躕躚躡躥躦躪軀車軋軌軍軒軔軛軟軫軸軹軺軻軼軾較輅輇載輊輒輓輔輕輛輜輝輞輟輥輦輩輪輯輳輸輻輾輿轂轄轅轆轉轍轎轔轟轡轢轤辦辭辮辯農迆迴迺逕這連週進遊運過達違遙遜遞遠適遲遷選遺遼邁還邇邊邏邐郃郟郵鄆鄉鄒鄔鄖鄧鄭鄰鄲鄴鄶鄺酈醃醜醞醫醬釀釁釃釅釋釐釓釔釕釗釘釙針釣釤釦釧釩釬釵釷釹鈀鈁鈄鈉鈍鈐鈑鈔鈕鈞鈣鈥鈦鈧鈮鈰鈳鈴鈷鈸鈹鈺鈽鈾鈿鉀鉅鉆鉈鉉鉋鉍鉑鉗鉚鉛鉞鉤鉦鉬鉭鉸鉺鉻鉿銀銃銅銑銓銖銘銚銜銠銣銥銦銨銩銪銫銬銲銳銷銹銻銼鋁鋃鋅鋇鋌鋏鋒鋝鋟鋤鋦鋨鋪鋮鋯鋰鋱鋸鋼錁錄錆錈錐錒錕錘錙錚錛錟錠錢錦錨錫錮錯錳錶錸鍆鍇鍊鍋鍍鍔鍘鍛鍤鍥鍬鍰鍵鍶鍺鍾鎂鎊鎔鎖鎗鎘鎢鎣鎦鎧鎩鎪鎬鎮鎰鎳鎵鏃鏇鏈鏌鏍鏑鏗鏘鏜鏝鏞鏟鏡鏢鏤鏨鏵鏷鏹鏽鐃鐉鐋鐐鐒鐓鐔鐘鐙鐠鐨鐫鐮鐲鐳鐵鐸鐺鐽鐿鑄鑊鑌鑑鑒鑠鑣鑤鑭鑰鑲鑷鑼鑽鑾鑿長門閂閃閆閉開閌閎閏閑閒間閔閘閡閣閤閥閨閩閫閬閭閱閶閹閻閼閽閾閿闃闆闈闊闋闌闐闔闕闖關闞闡闢闥阨阯陘陜陝陣陰陳陸陽隄隉隊階隕際隨險隱隴隸隻雋雖雙雛雜雞離難雲電霑霤霧霽靂靄靈靚靜靦靨鞏鞦韁韃韆韉韋韌韓韙韜韞韻響頁頂頃項順頇須頊頌頎頏預頑頒頓頗領頜頡頤頦頭頰頷頸頹頻顆題額顎顏顓願顙顛類顢顥顧顫顯顰顱顳顴風颮颯颱颳颶颺颼飄飆飛飢飩飪飫飭飯飲飴飼飽飾餃餅餉養餌餑餒餓餘餚餛餞餡館餳餵餼餽餾餿饃饅饈饉饋饌饑饒饗饜饞馬馭馮馱馳馴駁駐駑駒駔駕駘駙駛駝駟駢駭駱駿騁騅騍騎騏騖騙騫騭騮騰騶騷騸騾驀驁驂驃驄驅驊驍驏驕驗驚驛驟驢驤驥驪骯髏髒體髕髖髮鬆鬍鬚鬢鬥鬧鬨鬩鬮鬱魎魘魚魯魴魷鮐鮑鮒鮚鮞鮪鮫鮭鮮鯀鯁鯇鯉鯊鯔鯖鯛鯡鯢鯤鯧鯨鯪鯫鯰鯽鰈鰉鰍鰒鰓鰣鰥鰨鰩鰭鰱鰲鰳鰷鰹鰻鰾鱈鱉鱒鱔鱖鱗鱘鱟鱧鱭鱷鱸鱺鳥鳧鳩鳳鳴鳶鴆鴇鴉鴕鴛鴝鴟鴣鴦鴨鴯鴰鴻鴿鵂鵑鵒鵓鵜鵝鵠鵡鵪鵬鵯鵲鶇鶉鶘鶚鶩鶯鶱鶴鶻鶼鶿鷂鷓鷗鷙鷚鷥鷦鷯鷲鷳鷴鷸鷹鷺鸕鸚鸛鸝鸞鹵鹹鹺鹼鹽麗麥麩麵麼黃黌點黨黲黴黷黽黿鼇鼉鼕鼴齊齋齏齒齔齙齜齟齠齡齣齦齧齪齬齲齷龍龐龔龕龜龦龧龨龩龪龫龬龭龮龯龰龱龲龳龴龵龶龷龸龹龺龻龼龽龾龿鿀鿁鿂鿃鿄鿅鿆鿇鿈鿉鿊鿋鿌鿍鿎鿏鿐鿑鿒鿓鿔鿕鿖鿗鿘鿙鿚鿛鿜鿝鿞鿟鿠鿡鿢鿣鿤鿥鿦鿧鿨鿩鿪鿫鿬鿭鿮鿯鿰鿱鿲鿳鿴鿵鿶鿷鿸鿹鿺鿻鿼鿽鿾鿿";
  var T2S_S = "丢并乱亘亚汲夫伫布占徊并来仑侣局俣系侠伥俩仓个们幸仿伦伟侧侦咱伪杰伧伞备家佣偬传伛债伤倾偻仅戮佥侨仆侥偾雇价仪侬亿当侩俭傧俦侪尽偿优储俪罗傩傥俨凶兑儿兖内两册胄幂净冻凛凯别删刭则克刹刚剥剐剀创铲划剧刘刽刿剑剂匡劲动勖务勋胜劳势积剿劢励劝匀匦汇匮区协恤却厍厌厉厣参丛寸吴呐吕尺呙员呗念问哑启衔唤丧吃乔单哟呛啬吗呜唢哔叹喽呕啧尝唛哗唠啸叽哓呒恶嘘哒哝哕嗳哙喷吨当咛吓哜噜啮咽呖咙向喾严嘤啭嗫嚣冁呓罗苏嘱囱囵国围园圆图团垧垭执坚垩埚尧报场碱块茔垲埘涂坞埙尘堑垫墒坠堕坟墙垦坛埙压垒圹垆坏垄坜坝壮壶寿够梦夹奂奥奁夺奋妆你姗奸侄娱娄妇娅娲妫媪妈妪妩娴娆婵娇嫱袅嫒嬷嫔婴婶娘娈孙学孪宫寝实宁审写宽宠宝将专寻对导尴届屉扉屡层屦属冈迢岘岛峡崃岗仑岽峥嵛岚岩嵝崭岖崂峤峄嵘岭屿岳岿漓峦巅岩巯卺帅师帐带帧帏帼帻帜币帮帱干几仄库厕厢厩厦厨厮庙厂庑废广廪庐痈厅弑吊弪张强别弹强弥弯汇彦雕佛径从徕复旁彻恒耻悦怅闷凄恶恼恽恻爱惬悫怆恺忾栗殷态愠惨惭恸惯怄怂虑悭庆戚忧惫怜凭愦惮愤悯怃宪忆恳应怿檩蒙怼懑恹惩懒怀悬忏惧慑恋戆钺戋戗戬战戏户仂叉扦抵拚擦殒曳抛局挟扞舍扪卷扫抡挣挂采拣扬换挥背构损摇捣擀抢掴掼搂挚抠抟掺捞撑挠捻挢掸掸拨抚扑揿挞挝捡拥掳择击挡担据挤捣拟摈拧搁掷扩撷摆擞撸扰摅撵拢拦撄搀撺携摄攒挛摊搅揽考败叙敌数敛毙斓斩断旗时晋昼曦晕晖阳畅暂昵了晔历昙晓暧旷晒书会胧术圬东栀拐栅杆栀条枭弃枨枣栋栈栖桠杨枫桢业极干杩荣桤盘构枪杠椠椁桨桩乐枞梁楼标枢样朴树桦桡桥机椭横檩柽档桧检樯台槟柠槛柜橹榈栉椟橼栎橱槠栌枥榇栊榉棂樱栏权椤栾榄棂钦叹欧欤欢岁历归殁残殒殇殚殓殡歼杀壳毁殴毋球毵毡氇气氢氩氲泛丸泛污决没冲况泄汹里浃泾凉凄泪渌净沦渊涞浅涣减涡测浑凑浈涌汤沩准沟温湿沧灭涤荥沪滞渗卤浒滚满渔沤汉涟渍涨渐浆颍泼洁潜泻润浔溃滗涠涩浇涝涧渑泽泶浍淀浊浓湿泞蒙济涛滥潍滨溅泺滤滢渎泻渖浏濒泸沥潇潆泷濑弥潋澜沣滠洒漓滩灏湾滦灾为乌烃无炼炜烟茕焕烦炀荧炝热炽烨焰灯炖磷烧烫焖营灿毁烛烩烬焘烁炉烂争爷尔墙牍瘪抵牵荦犁犊牺状狭狈狰犹狲狱狮奖独狯猃猕狞获猎犷兽獭献猕猡兹珏佩现珐珲玮琐瑶莹玛琅琏玑瑷环玺琼珑璎镶瓒瓯瓮产苏亩毕画畲异当畴叠痱痉酸麻麻痹疯疡痪瘗疮疟瘘疗痨痫瘅疠瘪痴痒疖症癞癣瘿瘾痈瘫癫发皑疱皲皱隳盗盏尽监盘卢荡眦众困睁睐睾眯瞒了睑蒙胧瞩矫炮朱硖砗砚硕砀确码砖碜碛矶硗础碍矿砺砾矾砻祆只佑秘禄祸祯御禅礼祢祷秃籼税秆棱禀种称谷稣积颖穑秽稳获窝洼穷窑窭窥窜窍窦窃竞筇笔笋笕箅个笺筝节范筑箧筱笃筛筚箦篓蓑箪简篑箫檐签帘篮筹藤箨籁笼签龠笾簖篱箩吁粤糁粪馍粮团粝籴粜纠纪纣约红纡纥纨纫纹纳纽纾纯纰纱纸级纷纭纺细绂绁绅绍绀绋绐绌终弦组绊绗结绝绦绞络绚给绒统丝绦绢绑绡绠绨绥经综缍绿绸绻绶维绾纲网缀彩纶绺绮绽绰绫绵绲缁紧绯绪缃缄缂线缉缎缔缗缘缌编缓缅纬缑缈练缏缇致萦缙缢缒绉缣绦缚缜缟缛县缝缡缩演纵缧缚纤缦絷缕缥总绩绷缫缪襁缯织缮缭绕绣缋绳绘系茧缳缲缴绎继缤缱缬纩续累缠缨才纤缵缆钵坛罂罚骂罢罗罴羁芈羟羡义习翘端耧圣闻联聪声耸聩聂职聍听聋肃胁脉胫唇睃修脱胀肾脶脑肿脚肠腽肤胶腻胆脍脓脸脐膑腊胪脏脔卧临台与兴举旧舱橹舣舰舻艰艳艹苄刍苎苟兹荆庄茎荚苋华庵苌莱万莴叶荭着苇药荤莳莅苍荪盖莲苁荜菱卜蒌蒋葱茑荫荨蒇荞芸莸荛蒉荡芜萧蓣荟蓟芗姜蔷莶荐槁萨荠蓝荩艺药薮苈薯蔼蔺蕲芦苏蕴苹蘖藓蔹茏兰蓠萝处虚虏号亏蛱蜕蚬蚀虾蜗蛳蚂萤蝼蛰蝈虮蝉蛲虫蛏蚁蝇虿蛴蝾蚝蜡蛎蛊蚕蛮蔑术卫冲只衮袅里补装里制复裤裢褛亵袄裣裆褴袜摆衬袭核见规觅视觇觋觎亲觊觏觐觑觉览觌观筋觞觯触订讣计讯讧讨讦训讪讫托记讹讶讼欣诀讷访设许诉诃诊注证诂诋讵诈诒诏评诎诅词咏诩询诣试诗诧诟诡诠诘话该详诜诙诖诔诛诓夸志认诳诶诞诱诮语诚诫诬误诰诵诲说谁课谇诽谊调谄谆谈诿请诤诹诼谅论谂谀谍谝诨谔谛谐谏谕谘讳谙谌讽诸谚谖诺谋谒谓誊诌谎谜谧谑谡谤谦谥讲谢谣谟谪谬讴谨谩证谲讥谮识谯谭谱噪谵译议谴护誉读变雠谗让谰谶赞谠谳岂竖丰艳猪狸猫贝贞负财贡贫货贩贪贯责贮贳赀贰贵贬买贷贶费贴贻贸贺贲赂赁贿赅资贾贼赈赊宾赇赉赐赏赔赓贤卖贱赋赕质账赌赖赚赙购赛赜贽赘赠赞赡赢赆赃赎赝赣赶赵趋趱迹局践蜷碰踊跄跸跖蹒踪跷趸踌跻跃踯跞踬蹰跹蹑蹿躜躏躯车轧轨军轩轫轭软轸轴轵轺轲轶轼较辂辁载轾辄挽辅轻辆辎辉辋辍辊辇辈轮辑辏输辐辗舆毂辖辕辘转辙轿辚轰辔轹轳办辞辫辩农迤回乃迳这连周进游运过达违遥逊递远适迟迁选遗辽迈还迩边逻逦合郏邮郓乡邹邬郧邓郑邻郸邺郐邝郦腌丑酝医酱酿衅酾酽释厘钆钇钌钊钉钋针钓钐扣钏钒钎钗钍钕钯钫钭钠钝钤钣钞钮钧钙钬钛钪铌铈钶铃钴钹铍钰钸铀钿钾钜钻铊铉刨铋铂钳铆铅钺钩钲钼钽铰铒铬铪银铳铜铣铨铢铭铫衔铑铷铱铟铵铥铕铯铐焊锐销锈锑锉铝锒锌钡铤铗锋锊锓锄锔锇铺铖锆锂铽锯钢锞录锖锩锥锕锟锤锱铮锛锬锭钱锦锚锡锢错锰表铼钔锴链锅镀锷铡锻锸锲锹锾键锶锗锺镁镑熔锁枪镉钨蓥镏铠铩锼镐镇镒镍镓镞镟链镆镙镝铿锵镗镘镛铲镜镖镂錾铧镤镪锈铙铣铴镣铹镦镡钟镫镨镄镌镰镯镭铁铎铛钽镱铸镬镔监鉴铄镳刨镧钥镶镊锣钻銮凿长门闩闪闫闭开闶闳闰闲闲间闵闸阂阁合阀闺闽阃阆闾阅阊阉阎阏阍阈阌阒板闱阔阕阑阗阖阙闯关阚阐辟闼厄址陉陕陕阵阴陈陆阳堤陧队阶陨际随险隐陇隶只隽虽双雏杂鸡离难云电沾溜雾霁雳霭灵靓静腼靥巩秋缰鞑千鞯韦韧韩韪韬韫韵响页顶顷项顺顸须顼颂颀颃预顽颁顿颇领颌颉颐颏头颊颔颈颓频颗题额颚颜颛愿颡颠类颟颢顾颤显颦颅颞颧风飑飒台刮飓扬飕飘飙飞饥饨饪饫饬饭饮饴饲饱饰饺饼饷养饵饽馁饿余肴馄饯馅馆饧喂饩馈馏馊馍馒馐馑馈馔饥饶飨餍馋马驭冯驮驰驯驳驻驽驹驵驾骀驸驶驼驷骈骇骆骏骋骓骒骑骐骛骗骞骘骝腾驺骚骟骡蓦骜骖骠骢驱骅骁骣骄验惊驿骤驴骧骥骊肮髅脏体髌髋发松胡须鬓斗闹哄阋阄郁魉魇鱼鲁鲂鱿鲐鲍鲋鲒鲕鲔鲛鲑鲜鲧鲠鲩鲤鲨鲻鲭鲷鲱鲵鲲鲳鲸鲮鲰鲶鲫鲽鳇鳅鳆鳃鲥鳏鳎鳐鳍鲢鳌鳓鲦鲣鳗鳔鳕鳖鳟鳝鳜鳞鲟鲎鳢鲚鳄鲈鲡鸟凫鸠凤鸣鸢鸩鸨鸦鸵鸳鸲鸱鸪鸯鸭鸸鸹鸿鸽鸺鹃鹆鹁鹈鹅鹄鹉鹌鹏鹎鹊鸫鹑鹕鹗鹜莺骞鹤鹘鹣鹚鹞鹧鸥鸷鹨鸶鹪鹩鹫鹇鹇鹬鹰鹭鸬鹦鹳鹂鸾卤咸鹾硷盐丽麦麸面麽黄黉点党黪霉黩黾鼋鳌鼍冬鼹齐斋齑齿龀龅龇龃龆龄出龈啮龊龉龋龌龙庞龚龛龟??????????????????????????????????????????????????????????????????????????????????????????";
  var t2sMap = null;
  function toSimplified(str) {
    if (!t2sMap) {
      t2sMap = {};
      for (var i = 0; i < T2S_T.length; i++) t2sMap[T2S_T.charAt(i)] = T2S_S.charAt(i);
    }
    var out = "";
    for (var j = 0; j < str.length; j++) { var ch = str.charAt(j); out += t2sMap[ch] || ch; }
    return out;
  }
  function renderErpVendor(app) {
    var all = (state.data && state.data.suppliers) || [];
    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/erp">ERP</a> / 廠商清單</div>' +
      '<h1 class="page-title">廠商清單<span class="sub">共 ' + all.length + ' 家</span></h1>' +
      '<section class="sign-card erpq-card">' +
        '<form id="vnd-form" class="vnd-form" autocomplete="off">' +
          '<input type="search" id="vnd-q" placeholder="廠商代號 / 簡稱 / 統一編號(可只輸入部分)" value="' + esc(vendorQuery) + '" spellcheck="false" enterkeyhint="search" />' +
          '<button type="button" class="btn btn-sm btn-secondary" id="vnd-clear">清除</button>' +
          '<button type="submit" class="btn btn-sm" id="vnd-ok">確認</button>' +
        '</form>' +
      '</section>' +
      '<section class="sign-card vnd-card">' +
        '<p class="result-count" id="vnd-count"></p>' +
        '<div id="vnd-list"></div>' +
      '</section>';

    function norm(v) { return toSimplified(String(v || "").toLowerCase().replace(/[\s\-]/g, "")); }
    function show() {
      var terms = vendorQuery.trim().toLowerCase().split(/\s+/).filter(Boolean).map(norm);
      var rows = all.filter(function (v) {
        if (!terms.length) return true;
        var hay = norm(v.code) + "\n" + norm(v.short) + "\n" + norm(v.taxId);
        return terms.every(function (t) { return hay.indexOf(t) !== -1; });
      });
      document.getElementById("vnd-count").textContent = (terms.length ? "符合 " + rows.length + " / " + all.length : "共 " + all.length) + " 家廠商";
      var cols = [["code", "廠商代號"], ["short", "簡稱"], ["taxId", "統一編號"], ["tel", "電話"], ["fax", "傳真"],
                  ["contact", "聯絡人"], ["email", "E-mail"], ["name", "公司全名"], ["addr", "登記地址"]];
      var cell = function (v, k) {
        if (k === "tel") {
          return [v.tel1, v.tel2].filter(Boolean).map(function (t) {
            return '<a href="tel:' + esc(t.replace(/[^\d+#]/g, "")) + '">' + esc(t) + '</a>';
          }).join("<br>");
        }
        if (k === "email" && v.email) {   // 一格可能有多個信箱(用 / ; , 分隔)
          return v.email.split(/[\/;,\s]+/).filter(function (m) { return m.indexOf("@") > 0; }).map(function (m) {
            return '<a href="mailto:' + esc(m) + '">' + esc(m) + '</a>';
          }).join("<br>") || esc(v.email);
        }
        return esc(v[k]);
      };
      document.getElementById("vnd-list").innerHTML = !all.length
        ? '<div class="lbl-empty">還沒有廠商資料(WMS.xlsx 的 Supplier 工作表下次同步後就會出現)</div>'
        : rows.length
          ? '<div class="erpq-wrap"><table class="lbl-table erpq-table vnd-table"><thead><tr class="lbl-titles">' +
              cols.map(function (c) { return '<th class="v-' + c[0] + '">' + esc(c[1]) + '</th>'; }).join("") + '</tr></thead><tbody>' +
              rows.map(function (v) {
                return '<tr>' + cols.map(function (c) {
                  return '<td class="v-' + c[0] + '" data-k="' + esc(c[1]) + '">' + cell(v, c[0]) + '</td>';
                }).join("") + '</tr>';
              }).join("") + '</tbody></table></div>'
          : '<div class="lbl-empty">查無符合的廠商</div>';
    }

    var q = document.getElementById("vnd-q");
    function runSearch() {
      vendorQuery = q.value;
      show();
    }
    document.getElementById("vnd-form").addEventListener("submit", function (e) {
      e.preventDefault();
      runSearch();
      q.blur();   // 手機收起鍵盤
    });
    // 搜尋欄按 Enter = 按「確認」(中文輸入法選字時的 Enter 不算)
    q.addEventListener("keydown", function (e) {
      if (e.key !== "Enter" || e.isComposing || e.keyCode === 229) return;
      e.preventDefault();
      runSearch();
    });
    document.getElementById("vnd-clear").addEventListener("click", function () {
      vendorQuery = "";
      q.value = "";
      show();
      q.focus();
    });
    show();
  }

  function renderErp(app, sub) {
    if (!canSeeErp()) { location.hash = "#/"; return; } // 沒有任何 ERP 權限
    if (sub === "settings") { renderErpSettings(app); return; }
    if (sub === "sign") { renderErpSign(app); return; }
    if (ERPQ_KINDS[sub]) { renderErpQuery(app, sub); return; }
    if (sub === "vendor") { renderErpVendor(app); return; }
    var page = ERP_PAGES[sub];
    if (sub && !page) { location.hash = "#/erp"; return; }
    if (page && !can(page.perm)) { location.hash = "#/erp"; return; } // 沒有這個按鍵的權限

    if (!page) {
      var isAdmin = can("admin");
      app.innerHTML =
        '<div class="breadcrumb"><a href="#/">首頁</a> / ERP</div>' +
        '<h1 class="page-title page-title-row"><span>ERP</span>' +
          (isAdmin ? '<a class="btn btn-sm btn-secondary" href="#/erp/settings">⚙ 設定</a>' : '') +
        '</h1>' +
        '<div class="erp-grid">' +
          (can("erp_receipt")
            ? '<button type="button" class="erp-tile erp-tile-wms" id="puri09-btn">' +
              '<span class="erp-tile-icon">' + ERP_ICONS.receipt + '</span><span class="erp-tile-title">進貨單簽核</span>' +
              '<span class="erp-tile-note" id="puri09-note"></span></button>'
            : '') +
          (can("erp_return")
            ? '<button type="button" class="erp-tile erp-tile-wms" id="ret-btn">' +
              '<span class="erp-tile-icon">' + ERP_ICONS.ret + '</span><span class="erp-tile-title">退貨單簽核</span>' +
              '<span class="erp-tile-note" id="ret-note"></span></button>'
            : '') +
          '<a class="erp-tile" href="#/erp/sign">' +
            '<span class="erp-tile-icon">' + ERP_ICONS.sign + '</span><span class="erp-tile-title">待簽核表單</span>' +
            '<span class="erp-tile-note" id="sign-note"></span></a>' +
          (can("erp_mo")
            ? '<div class="erp-tile erp-tile-group"><span class="erp-tile-icon">' + ERP_ICONS.mo + '</span><span class="erp-tile-title">製造命令</span>' +
              '<div class="erp-tile-actions"><a class="btn btn-sm" href="#/erp/moq">製令查詢</a><a class="btn btn-sm" href="#/erp/mochg">變更查詢</a>' +
                '<a class="btn btn-sm" href="#/erp/mrq">退料查詢</a><a class="btn btn-sm" href="#/erp/miq">製令領料</a><a class="btn btn-sm" href="#/erp/mfq">生產入庫</a></div></div>'
            : '') +
          (can("erp_po")
            ? '<div class="erp-tile erp-tile-group"><span class="erp-tile-icon">' + ERP_ICONS.po + '</span><span class="erp-tile-title">採購單</span>' +
              '<div class="erp-tile-actions"><a class="btn btn-sm" href="#/erp/poq">採單查詢</a><a class="btn btn-sm" href="#/erp/pochg">變更查詢</a>' +
                '<a class="btn btn-sm" href="#/erp/prq">請購查詢</a><a class="btn btn-sm" href="#/erp/rcq">進貨查詢</a>' +
                '<a class="btn btn-sm" href="#/erp/rtq">退貨查詢</a></div></div>'
            : '') +
          (can("erp_sales")
            ? '<div class="erp-tile erp-tile-group"><span class="erp-tile-icon">' + ERP_ICONS.sales + '</span><span class="erp-tile-title">銷貨單</span>' +
              '<div class="erp-tile-actions"><a class="btn btn-sm" href="#/erp/slq">銷貨查詢</a><a class="btn btn-sm" href="#/erp/srq">銷退查詢</a></div></div>'
            : '') +
          (can("erp_co")
            ? '<div class="erp-tile erp-tile-group"><span class="erp-tile-icon">' + ERP_ICONS.co + '</span><span class="erp-tile-title">客戶訂單</span>' +
              '<div class="erp-tile-actions"><a class="btn btn-sm" href="#/erp/coq">訂單查詢</a><a class="btn btn-sm" href="#/erp/cochg">變更查詢</a></div></div>'
            : '') +
          (can("erp_inv")
            ? '<div class="erp-tile erp-tile-group"><span class="erp-tile-icon">' + ERP_ICONS.inv + '</span><span class="erp-tile-title">庫存異動</span>' +
              '<div class="erp-tile-actions"><a class="btn btn-sm" href="#/erp/ivi">庫存領料</a><a class="btn btn-sm" href="#/erp/ivz">零元入庫</a><a class="btn btn-sm" href="#/erp/ivs">報廢查詢</a><a class="btn btn-sm" href="#/erp/ivq">庫存狀態</a></div></div>'
            : '') +
          '<a class="erp-tile" href="#/erp/vendor">' +
            '<span class="erp-tile-icon">' + ERP_ICONS.vendor + '</span><span class="erp-tile-title">廠商清單</span>' +
            '<span class="erp-tile-note">' + ((state.data && state.data.suppliers) ? "共 " + state.data.suppliers.length + " 家" : "") + '</span></a>' +
          (can("erp_wms")
            ? '<button type="button" class="erp-tile erp-tile-wms" id="wms-update-btn">' +
              '<span class="erp-tile-icon">' + ERP_ICONS.wms + '</span><span class="erp-tile-title">WMS更新</span>' +
              '<span class="erp-tile-note" id="wms-update-note"></span>' +
              '<span class="erp-tile-note" id="wms-sched-note"></span></button>'
            : '') +
        '</div>';
      if (can("erp_receipt")) setupPuri09("receipt");
      if (can("erp_return")) setupPuri09("ret");
      api("signforms_list").then(function (res) {
        var n = document.getElementById("sign-note");
        if (n && res.ok && res.forms && res.forms.length) n.textContent = res.forms.length + " 張待簽核";
      }).catch(function () { /* 讀不到不影響使用 */ });
      if (can("erp_wms")) setupWmsUpdate();
      if (isAdmin && can("erp_wms")) {
        api("sched_get").then(function (res) {
          var n = document.getElementById("wms-sched-note");
          if (n && res.ok) n.textContent = scheduleSummary((res.schedules || {}).wms);
        }).catch(function () { /* 讀不到排程不影響使用 */ });
      }
      return;
    }

    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/erp">ERP</a> / ' + esc(page.title) + '</div>' +
      '<h1 class="page-title">' + esc(page.title) + '</h1>' +
      '<div class="empty-state">此功能建置中</div>';
  }

  // ---------- Storage / inventory lookup (with edit) ----------

  var storageQuery = "";
  var storageSelected = {}; // 勾選要合計的庫存項目(storageKey -> true);改關鍵字就清空
  var PENDING_KEY = "wms_pending_edits";
  var PENDING_TTL_MS = 24 * 60 * 60 * 1000;
  var serverPending = {}; // row -> 尚未寫入 Excel 的修改(來自 Apps Script 中繼)

  function lsGet(key) {
    try { return localStorage.getItem(key); } catch (e) { return null; }
  }

  function lsSet(key, value) {
    try {
      if (value === null) localStorage.removeItem(key); else localStorage.setItem(key, value);
    } catch (e) { /* 無痕模式等情況略過 */ }
  }

  function loadLocalPending() {
    try { return JSON.parse(lsGet(PENDING_KEY) || "{}"); } catch (e) { return {}; }
  }

  function storageSig(v) { return JSON.stringify([v.category, v.location, v.bin]); }

  // 已寫入 Excel 並發布(data.json 內容與修改相同)、網站出現別人的新值、或超過 24 小時的暫存修改就移除
  function pruneLocalPending() {
    var pending = loadLocalPending();
    var byRow = {};
    (state.data.storageItems || []).forEach(function (it) { byRow[it.row] = it; });
    var changed = false;
    Object.keys(pending).forEach(function (row) {
      var p = pending[row], it = byRow[row];
      var synced = it && it.code === p.code && it.category === p.category && it.location === p.location && it.bin === p.bin;
      var replaced = it && p.old && p.old.indexOf(storageSig(it)) === -1;   // 不是送出前的值,也不是自己改的值
      if (synced || replaced || Date.now() - p.ts > PENDING_TTL_MS) { delete pending[row]; changed = true; }
    });
    if (changed) lsSet(PENDING_KEY, JSON.stringify(pending));
  }

  function pendingFor(item) {
    var l = loadLocalPending()[item.row], s = serverPending[item.row];
    var p = l && (!s || l.ts >= s.ts) ? l : s;
    return p && p.code === item.code ? p : null;
  }

  function effectiveItem(item) {
    var p = pendingFor(item);
    if (!p) return item;
    return Object.assign({}, item, { category: p.category, location: p.location, bin: p.bin, pending: true });
  }

  function fetchServerPending() {
    if (!session) return Promise.resolve();
    return api("pending")
      .then(function (res) {
        var m = {};
        (res.pending || []).forEach(function (e) {
          if (!m[e.row] || m[e.row].ts < e.ts) m[e.row] = e;
        });
        serverPending = m;
      })
      .catch(function () { /* 讀不到待處理清單不影響查詢 */ });
  }

  function showToast(text) {
    // 放進常駐的 aria-live 區塊,螢幕報讀器才會念出訊息;點一下可提早關閉
    var region = document.getElementById("toast-region");
    if (!region) {
      region = el('<div id="toast-region" role="status" aria-live="polite"></div>');
      document.body.appendChild(region);
    }
    var t = el('<div class="toast" title="點一下關閉">' + esc(text) + '</div>');
    function close() { if (t.parentNode) t.parentNode.removeChild(t); }
    t.addEventListener("click", close);
    region.appendChild(t);
    setTimeout(close, 4000);
  }

  function renderStorage(app) {
    var html = '';
    html += '<div class="breadcrumb"><a href="#/">首頁</a> / 庫存查詢</div>';
    html += '<h1 class="page-title">庫存查詢<span class="sub">材料品號/品名/規格/類別皆可用關鍵字查詢,空格分隔可同時篩選' +
      (can("edit") ? ';點擊該列可編輯類別/儲放地點/儲位' : '') + '</span></h1>';
    html += '<div class="toolbar storage-toolbar">' +
      '<div class="search-wrap">' +
        '<input type="search" id="storage-search" placeholder="輸入品號、品名、規格或類別,空格分隔多個關鍵字" autocomplete="off" value="' + esc(storageQuery) + '" />' +
        '<button type="button" class="search-clear" id="storage-clear" aria-label="清除搜尋"' + (storageQuery ? '' : ' hidden') + '>' +
          '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg>' +
        '</button>' +
      '</div>' +
      '<button class="btn btn-export" id="storage-export" type="button" title="把目前查詢到的全部結果下載成 Excel" disabled>' +
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 3v12m0 0l-4-4m4 4l4-4M4 17v2a2 2 0 002 2h12a2 2 0 002-2v-2"/></svg>' +
        '<span class="lbl-long">下載為 Excel</span><span class="lbl-short">Excel</span>' +
      '</button>' +
    '</div>';
    html += '<p class="result-count" id="storage-result-count"></p>';
    html += '<div class="storage-pickbar" id="storage-pickbar" hidden>' +
      '<label class="storage-pickall"><input type="checkbox" id="storage-all" />全選</label>' +
      '<span id="storage-picked"></span>' +
      '<button class="btn" id="storage-sum" type="button">合計</button>' +
    '</div>';
    html += '<div id="storage-container"></div>';
    app.innerHTML = html;

    var searchInput = document.getElementById("storage-search");
    var clearBtn = document.getElementById("storage-clear");
    searchInput.addEventListener("input", function (e) {
      storageQuery = e.target.value;
      storageSelected = {};
      clearBtn.hidden = !storageQuery;
      renderStorageResults();
    });
    clearBtn.addEventListener("click", function () {
      storageQuery = "";
      storageSelected = {};
      searchInput.value = "";
      clearBtn.hidden = true;
      renderStorageResults();
      searchInput.focus();
    });
    document.getElementById("storage-export").addEventListener("click", exportStorageToExcel);
    document.getElementById("storage-all").addEventListener("change", function (e) {
      var on = e.target.checked;
      Array.prototype.forEach.call(document.querySelectorAll("#storage-container .storage-pick"), function (box) {
        box.checked = on;
        setStoragePick(box.getAttribute("data-key"), on);
      });
      updateStoragePickbar();
    });
    document.getElementById("storage-sum").addEventListener("click", openStorageSumDialog);
    document.getElementById("storage-container").addEventListener("change", function (e) {
      if (!e.target.classList.contains("storage-pick")) return;
      setStoragePick(e.target.getAttribute("data-key"), e.target.checked);
      updateStoragePickbar();
    });
    document.getElementById("storage-container").addEventListener("click", function (e) {
      if (e.target.closest && e.target.closest(".storage-pick-wrap")) return; // 勾選不開編輯視窗
      var card = e.target.closest ? e.target.closest(".material-card[data-row]") : null;
      if (!card) return;
      var row = parseInt(card.getAttribute("data-row"), 10);
      var item = (state.data.storageItems || []).filter(function (it) { return it.row === row; })[0];
      if (item) openEditDialog(item);
    });

    pruneLocalPending();
    renderStorageResults();
    fetchServerPending().then(function () {
      if (document.getElementById("storage-container")) renderStorageResults();
    });
  }

  // 依關鍵字篩出的全部結果(已排序);空格分隔多個關鍵字,須全部符合(各自可落在不同欄位);沒有關鍵字時回傳 null
  function storageMatches() {
    var words = storageQuery.toLowerCase().split(/\s+/).filter(Boolean);
    if (!words.length) return null;
    var results = (state.data.storageItems || []).map(effectiveItem).filter(function (r) {
      var fields = [r.code, r.name, r.spec, r.category].map(function (v) { return v.toLowerCase(); });
      return words.every(function (w) {
        return fields.some(function (v) { return v.indexOf(w) !== -1; });
      });
    });
    results.sort(function (a, b) {
      return a.code < b.code ? -1 : a.code > b.code ? 1 : (a.row || 0) - (b.row || 0);
    });
    return results;
  }

  function storageKey(r) { return r.row ? "r" + r.row : "c" + r.code; }

  function setStoragePick(key, on) {
    if (on) storageSelected[key] = true; else delete storageSelected[key];
  }

  function pickedStorageItems() {
    return (storageMatches() || []).filter(function (r) { return storageSelected[storageKey(r)]; });
  }

  // 勾選列:只有看得到成本的帳號才顯示
  function updateStoragePickbar() {
    var bar = document.getElementById("storage-pickbar");
    if (!bar) return;
    var boxes = document.querySelectorAll("#storage-container .storage-pick");
    bar.hidden = !boxes.length;
    var shown = 0;
    Array.prototype.forEach.call(boxes, function (box) { if (box.checked) shown++; });
    var all = document.getElementById("storage-all");
    all.checked = !!boxes.length && shown === boxes.length;
    all.indeterminate = shown > 0 && shown < boxes.length;
    document.getElementById("storage-picked").textContent = "已勾選 " + shown + " / " + boxes.length + " 項";
    document.getElementById("storage-sum").disabled = !shown;
  }

  // 合計:勾選項目的單位成本加總(不乘庫存數量),加總後才四捨五入
  function openStorageSumDialog() {
    var items = pickedStorageItems();
    if (!items.length || !showCost()) return;
    var total = 0, missing = 0;
    var lines = items.map(function (r) {
      var c = costOf(r.code);
      var has = !(c === null || c === undefined || c === "" || isNaN(Number(c)));
      if (has) total += Number(c); else missing++;
      return '<li><div><div class="material-code">' + esc(r.code) + '</div>' +
        '<div class="material-name">' + esc(r.name) + '</div>' +
        (r.spec ? '<div class="material-spec">' + esc(r.spec) + '</div>' : '') + '</div>' +
        '<b>' + fmtCost(c) + '</b></li>';
    }).join("");
    var modal = el(
      '<div class="modal-backdrop">' +
        '<div class="modal" role="dialog" aria-modal="true" aria-labelledby="sum-title">' +
          '<h2 id="sum-title">勾選項目合計</h2>' +
          '<div class="storage-sum-total"><span>共 ' + items.length + ' 項</span><span>總成本 <b>' + fmtCost(total) + '</b></span></div>' +
          (missing ? '<p class="material-spec">' + missing + ' 項沒有單位成本,未計入總成本</p>' : '') +
          '<ul class="storage-sum-list">' + lines + '</ul>' +
          '<div class="modal-actions"><button type="button" class="btn" id="sum-close">關閉</button></div>' +
        '</div>' +
      '</div>'
    );
    function close() { document.removeEventListener("keydown", onKey); modal.remove(); }
    function onKey(e) { if (e.key === "Escape") close(); }
    modal.addEventListener("click", function (e) { if (e.target === modal || e.target.id === "sum-close") close(); });
    document.addEventListener("keydown", onKey);
    window.addEventListener("hashchange", close, { once: true });
    document.body.appendChild(modal);
  }

  // 把目前查詢到的全部結果下載成 Excel
  function exportStorageToExcel() {
    var results = storageMatches();
    if (!results || !results.length) return;
    var withCost = showCost();
    var sheetRows = results.map(function (r) {
      var o = { "材料品號": r.code, "品名": r.name, "規格": r.spec, "庫存數量": r.stockQty };
      if (withCost) {
        var c = costOf(r.code);
        o["單位成本"] = c === null || c === undefined || c === "" || isNaN(Number(c)) ? "" : Number(c);
      }
      o["類別"] = r.category;
      o["儲放地點"] = r.location;
      o["儲位"] = r.bin;
      return o;
    });
    var ws = XLSX.utils.json_to_sheet(sheetRows);
    ws["!cols"] = [{ wch: 14 }, { wch: 22 }, { wch: 36 }, { wch: 10 }].concat(withCost ? [{ wch: 10 }] : []).concat([{ wch: 12 }, { wch: 14 }, { wch: 12 }]);
    if (withCost) {
      for (var i = 1; i <= sheetRows.length; i++) {
        var cell = ws[XLSX.utils.encode_cell({ r: i, c: 4 })];
        if (cell && cell.t === "n") cell.z = "#,##0";
      }
    }
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "庫存查詢");
    var d = new Date();
    var kw = storageQuery.trim().replace(/[\\/:*?"<>|\s]+/g, "_").slice(0, 30);
    XLSX.writeFile(wb, "庫存查詢_" + kw + "_" + d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate()) + ".xlsx", XLSX_OPTS);
    showToast("已下載 " + results.length + " 筆庫存資料");
  }

  function renderStorageResults() {
    var rows = state.data.storageItems || [];

    var countEl = document.getElementById("storage-result-count");
    var container = document.getElementById("storage-container");
    var exportBtn = document.getElementById("storage-export");
    if (!container) return;

    var results = storageMatches();
    if (exportBtn) exportBtn.disabled = !(results && results.length);
    if (!results) {
      if (countEl) countEl.textContent = "";
      container.innerHTML = '<div class="empty-state">請輸入關鍵字開始查詢</div>';
      updateStoragePickbar();
      return;
    }

    if (countEl) countEl.textContent = "顯示 " + results.length + " / " + rows.length + " 筆物料";

    if (!results.length) {
      container.innerHTML = '<div class="empty-state">查無符合的物料</div>';
      updateStoragePickbar();
      return;
    }

    var canEdit = can("edit");
    container.innerHTML = '<div class="storage-list">' + results.map(function (r) {
      var editable = canEdit && r.row;
      return (
        '<div class="material-card' + (editable ? ' editable' : '') + '"' + (editable ? ' data-row="' + r.row + '"' : '') + '>' +
          '<div class="material-card-top">' +
            (showCost() ? '<label class="storage-pick-wrap"><input type="checkbox" class="storage-pick" data-key="' + esc(storageKey(r)) + '" aria-label="勾選 ' + esc(r.code) + '"' +
              (storageSelected[storageKey(r)] ? ' checked' : '') + ' /></label>' : '') +
            '<div class="storage-card-main">' +
              '<div class="material-code">' + esc(r.code) + '</div>' +
              '<div class="material-name">' + esc(r.name) + '</div>' +
              (r.spec ? '<div class="material-spec">' + esc(r.spec) + '</div>' : '') +
            '</div>' +
            '<div class="chip-col">' +
              (r.pending ? '<span class="pending-chip">待寫入 Excel</span>' : '') +
              (editable ? '<span class="edit-chip">編輯</span>' : '') +
            '</div>' +
          '</div>' +
          '<div class="material-grid">' +
            '<div><span class="k">庫存數量:</span> <span class="v">' + fmtNum(r.stockQty) + '</span></div>' +
            (showCost() ? '<div><span class="k">單位成本:</span> <span class="v">' + fmtCost(costOf(r.code)) + '</span></div>' : '') +
            '<div class="full"><span class="k">類別:</span> <span class="v">' + esc(r.category) + '</span></div>' +
            '<div class="full"><span class="k">儲放地點:</span> <span class="v">' + esc(r.location) + '</span></div>' +
            '<div class="full"><span class="k">儲位:</span> <span class="v">' + esc(r.bin) + '</span></div>' +
          '</div>' +
        '</div>'
      );
    }).join("") + '</div>';
    updateStoragePickbar();
  }

  function distinctValues(field) {
    var seen = {}, out = [];
    (state.data.storageItems || []).forEach(function (it) {
      var v = it[field];
      if (v && !seen[v]) { seen[v] = true; out.push(v); }
    });
    return out.sort();
  }

  // ---- 下拉選單項目(類別 / 儲放地點):存在雲端,所有登入者共用,可新增/刪除 ----
  var optionsCache = null; // { category: [...], location: [...] };欄位沒有時用現有資料的值當初始選項

  function loadOptions() {
    return api("options_get")
      .then(function (res) { if (res && res.ok) optionsCache = res.options || {}; })
      .catch(function () { /* 讀不到就用現有資料的值 */ });
  }

  function optionList(field) {
    return optionsCache && Array.isArray(optionsCache[field]) ? optionsCache[field] : distinctValues(field);
  }

  function changeOption(field, op, value) {
    return api("options_change", { field: field, op: op, value: value, seed: distinctValues(field) })
      .then(function (res) {
        if (!res.ok) throw new Error(res.error || "更新選單失敗");
        optionsCache = res.options || {};
      });
  }

  // 可輸入也可下拉選擇的欄位;選單內每個項目可刪除,輸入的新文字可加入選單
  function setupCombo(modal, field, msgEl) {
    var combo = modal.querySelector('.combo[data-field="' + field + '"]');
    var input = combo.querySelector("input");
    var toggle = combo.querySelector(".combo-toggle");
    var listEl = combo.querySelector(".combo-list");
    var busy = false;

    function isOpen() { return !listEl.hidden; }
    function close() { listEl.hidden = true; combo.classList.remove("open"); }

    function renderList(filtering) {
      var typed = input.value.trim();
      var q = typed.toLowerCase();
      var all = optionList(field);
      var shown = filtering && q ? all.filter(function (v) { return v.toLowerCase().indexOf(q) !== -1; }) : all;
      var html = shown.map(function (v) {
        return '<div class="combo-item" data-v="' + esc(v) + '">' +
          '<span class="combo-text">' + esc(v) + '</span>' +
          '<button type="button" class="combo-del" data-del="' + esc(v) + '" aria-label="從選單刪除 ' + esc(v) + '">✕</button>' +
        '</div>';
      }).join("");
      if (typed && all.indexOf(typed) === -1) {
        html += '<div class="combo-add" data-add="' + esc(typed) + '">＋ 新增「' + esc(typed) + '」到選單</div>';
      }
      if (!html) html = '<div class="combo-empty">選單目前是空的,輸入文字後可新增</div>';
      listEl.innerHTML = html;
      listEl.hidden = false;
      combo.classList.add("open");
    }

    toggle.addEventListener("click", function () {
      if (isOpen()) close(); else renderList(false);
    });
    input.addEventListener("input", function () {
      if (isOpen()) renderList(true);
    });

    listEl.addEventListener("click", function (e) {
      if (busy) return;
      var t = e.target;
      var del = t.closest ? t.closest("[data-del]") : null;
      var add = t.closest ? t.closest("[data-add]") : null;
      var item = t.closest ? t.closest(".combo-item") : null;

      if (del) {
        var v = del.getAttribute("data-del");
        if (!window.confirm("確定要從選單刪除「" + v + "」嗎?\n(已設定此值的物料不受影響)")) return;
        busy = true;
        changeOption(field, "remove", v)
          .then(function () { msgEl.textContent = ""; renderList(false); })
          .catch(function (err) { msgEl.textContent = err.message; })
          .then(function () { busy = false; });
      } else if (add) {
        busy = true;
        changeOption(field, "add", add.getAttribute("data-add"))
          .then(function () { msgEl.textContent = ""; renderList(false); })
          .catch(function (err) { msgEl.textContent = err.message; })
          .then(function () { busy = false; });
      } else if (item) {
        input.value = item.getAttribute("data-v");
        close();
      }
    });

    // 點選單以外的地方就收起來
    modal.addEventListener("click", function (e) {
      if (isOpen() && !(e.target.closest && e.target.closest('.combo[data-field="' + field + '"]'))) close();
    });

    return { refresh: function () { if (isOpen()) renderList(false); } };
  }

  function comboHtml(field, label, value) {
    return (
      '<div class="field">' +
        '<span class="field-label">' + label + '</span>' +
        '<div class="combo" data-field="' + field + '">' +
          '<input type="text" id="edit-' + field + '" maxlength="100" autocomplete="off" value="' + esc(value) + '" />' +
          '<button type="button" class="combo-toggle" aria-label="展開' + label + '選單">' +
            '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M6 9l6 6 6-6"/></svg>' +
          '</button>' +
          '<div class="combo-list" hidden></div>' +
        '</div>' +
      '</div>'
    );
  }

  function openEditDialog(rawItem) {
    var item = effectiveItem(rawItem);
    var modal = el(
      '<div class="modal-backdrop">' +
        '<div class="modal" role="dialog" aria-modal="true" aria-labelledby="edit-title">' +
          '<h2 id="edit-title">編輯儲位資料</h2>' +
          '<div class="modal-info">' +
            '<div class="material-code">' + esc(item.code) + '</div>' +
            '<div class="material-name">' + esc(item.name) + '</div>' +
            (item.spec ? '<div class="material-spec">' + esc(item.spec) + '</div>' : '') +
            '<div class="material-spec">庫存數量: ' + fmtNum(item.stockQty) + (showCost() ? '　單位成本: ' + fmtCost(costOf(item.code)) : '') + '</div>' +
          '</div>' +
          comboHtml("category", "類別", item.category) +
          comboHtml("location", "儲放地點", item.location) +
          '<label>儲位<input type="text" id="edit-bin" maxlength="100" value="' + esc(item.bin) + '" /></label>' +
          '<p class="modal-msg" id="edit-msg"></p>' +
          '<div class="modal-actions">' +
            '<button type="button" class="btn btn-secondary" id="edit-cancel">取消</button>' +
            '<button type="button" class="btn" id="edit-save">儲存</button>' +
          '</div>' +
        '</div>' +
      '</div>'
    );
    document.body.appendChild(modal);

    var msg = modal.querySelector("#edit-msg");
    var saveBtn = modal.querySelector("#edit-save");

    var combos = [setupCombo(modal, "category", msg), setupCombo(modal, "location", msg)];
    loadOptions().then(function () { combos.forEach(function (c) { c.refresh(); }); });

    function close() {
      document.removeEventListener("keydown", onKey);
      if (modal.parentNode) modal.parentNode.removeChild(modal);
    }
    function onKey(e) { if (e.key === "Escape") close(); }
    document.addEventListener("keydown", onKey);
    modal.querySelector("#edit-cancel").addEventListener("click", close);

    saveBtn.addEventListener("click", function () {
      var vals = {
        category: modal.querySelector("#edit-category").value.trim(),
        location: modal.querySelector("#edit-location").value.trim(),
        bin: modal.querySelector("#edit-bin").value.trim()
      };
      if (vals.category === item.category && vals.location === item.location && vals.bin === item.bin) {
        msg.textContent = "內容沒有變更";
        return;
      }
      msg.textContent = "儲存中…";
      saveBtn.disabled = true;

      api("save", {
        row: item.row, code: item.code, name: item.name, spec: item.spec,
        stock: item.stockQty, category: vals.category, location: vals.location, bin: vals.bin
      })
        .then(function (res) {
          if (!res.ok) throw new Error(res.error || "儲存失敗");
          var pending = loadLocalPending();
          var prev = pending[item.row], old = prev && prev.code === item.code ? (prev.old || []).concat(storageSig(prev)) : [];
          old.push(storageSig(rawItem), storageSig(item));   // 網站在寫入完成前可能出現的值
          pending[item.row] = { row: item.row, code: item.code, category: vals.category, location: vals.location, bin: vals.bin, old: old, ts: Date.now() };
          lsSet(PENDING_KEY, JSON.stringify(pending));
          close();
          renderStorageResults();
          showToast("已送出,稍後會寫入 Excel 並更新網站");
        })
        .catch(function (err) {
          if (!session) { close(); return; } // 登入已失效,已切換到登入畫面
          msg.textContent = err.message;
          saveBtn.disabled = false;
        });
    });
  }

  // ---------- 收料:確認視窗 + 送出(本機排程寫入 WMS.xlsx 的「收料」工作表) ----------

  var recvRows = [];       // 目前畫面上有收料鈕的物料列(按鈕用索引找回資料)
  var recvOrderOf = null;  // 物料列 -> 製令編號

  function recvIndex(r) {
    var i = recvRows.indexOf(r);
    if (i === -1) { recvRows.push(r); i = recvRows.length - 1; }
    return i;
  }

  // 未領用量為 0(已全數領料):收料、退料鍵都反白(停用)(使用者指定 2026-11-27)
  function fullyIssued(r) {
    if (r.remainQty === undefined || r.remainQty === null || r.remainQty === "") return false;   // 舊資料沒有這欄:不擋
    return (Number(r.remainQty) || 0) <= 0;
  }

  function receiveBtnHtml(r) {
    if (!can("receive")) return "";
    if (fullyIssued(r)) {
      return '<button type="button" class="recv-btn" disabled title="未領用量為 0(已全數領料),不需收料">收料</button>';
    }
    // 沒有採購單號、且庫存已經夠用(庫存數量 ≥ 需求數量):不需要收料,收料鍵反白(停用)
    var hasPo = (r.poNos || []).some(function (p) { return String(p || "").trim() !== ""; });
    var noNeed = !hasPo && (Number(r.stockQty) || 0) >= (Number(r.needQty) || 0);
    if (noNeed) {
      return '<button type="button" class="recv-btn" disabled title="無採購單且庫存已足夠,不需收料">收料</button>';
    }
    return '<button type="button" class="recv-btn" data-recv="' + recvIndex(r) + '">收料</button>';
  }

  // ---------- 收料鍵變黃:已收料、ERP 進貨單簽核還沒按 ----------
  // 伺服器回報目前「收料」清單裡有哪些(採購單, 品號)(receipt_pending);物料列對得上的收料鍵變黃色底,
  // 直到有人按下「進貨單簽核」的確認鍵(請求送出後 busy = true,黃色就拿掉;簽核完成沒清掉的(失敗的)會再變黃)。
  var recvPending = { items: [], busy: false, at: 0, loading: false, watching: false };

  function recvPendingMatch(r) {
    var code = String(r.materialCode || "").trim();
    var pos = (r.poNos || []).map(function (p) { return String(p || "").trim(); }).filter(Boolean);
    return recvPending.items.some(function (it) {
      if (String(it.c || "").trim() !== code) return false;
      var p = String(it.p || "").trim();
      return !p || !pos.length || pos.indexOf(p) !== -1;   // 採購單號可以在收料視窗改過;對不上的就不標
    });
  }

  function applyRecvPending() {
    Array.prototype.forEach.call(document.querySelectorAll(".recv-btn[data-recv]"), function (b) {
      var r = recvRows[parseInt(b.getAttribute("data-recv"), 10)];
      var on = !!r && !recvPending.busy && recvPendingMatch(r);
      b.classList.toggle("recv-pending", on);
      if (on) b.title = "已收料,等待 ERP 進貨單簽核(按下「進貨單簽核」的確認鍵後恢復)"; else b.removeAttribute("title");
    });
  }

  function loadRecvPending(force) {
    if (!can("receive") || recvPending.loading) return;
    if (!force && Date.now() - recvPending.at < 12000) { applyRecvPending(); return; }
    recvPending.loading = true;
    api("receipt_pending").then(function (res) {
      recvPending.loading = false;
      if (!res || !res.ok) return;
      recvPending.items = res.items || [];
      recvPending.busy = !!res.busy;
      recvPending.at = Date.now();
      applyRecvPending();
    }).catch(function () { recvPending.loading = false; });
  }

  // 畫面上只要出現收料鍵(任何頁面重畫都算)就套用;每 20 秒再向伺服器更新一次
  function watchRecvPending() {
    if (recvPending.watching) return;
    recvPending.watching = true;
    var timer = null, app = document.getElementById("app");
    if (!app || !window.MutationObserver) return;
    new MutationObserver(function () {
      clearTimeout(timer);
      timer = setTimeout(function () { if (document.querySelector(".recv-btn[data-recv]")) loadRecvPending(false); }, 60);
    }).observe(app, { childList: true, subtree: true });
    setInterval(function () {
      if (!document.hidden && session && document.querySelector(".recv-btn[data-recv]")) loadRecvPending(true);
    }, 20000);
  }

  function orderOfRow(r) {
    if (!recvOrderOf) {
      recvOrderOf = new Map();
      var m = state.data.materials || {};
      Object.keys(m).forEach(function (o) { m[o].forEach(function (row) { recvOrderOf.set(row, o); }); });
    }
    return recvOrderOf.get(r) || "";
  }

  function defaultReceiveQty(r) {
    var d = (Number(r.needQty) || 0) - (Number(r.receivedQty) || 0); // 預設:還沒收的數量
    if (!(d > 0)) d = Number(r.needQty) || 0;
    return d > 0 ? d : 1;
  }

  // ---------- 退料:查「進退貨履歷」找出已進貨的單據 ----------
  // 履歷來自 WMS.xlsx「進退貨履歷」工作表(進貨單簽核成功時由電腦端寫入),隨網站資料一起發布(state.data.history)。
  // 一列物料能退料的條件:履歷裡有這個物料的「進貨」紀錄,且(進貨合計 − 退貨合計)> 0。

  function historyIndex() {
    var d = state.data;
    if (!d) return {};
    if (d.__hidx) return d.__hidx;
    var idx = {};
    (d.history || []).forEach(function (h) { (idx[h.code] = idx[h.code] || []).push(h); });
    d.__hidx = idx;
    return idx;
  }

  // 回傳 { cands: [進貨紀錄(新的在前)], net: 可退數量 } 或 null(沒有進貨紀錄 / 已全數退料)
  // 比對方式:物料列有採購單號、而且履歷有同一採購單序號的紀錄,就只看那些採購單;
  // 否則(例如採購單已收完、WMS 更新後物料列不再帶採購單號)改看這個品號所有的進貨 / 退貨紀錄。
  function returnInfo(r) {
    var rows = historyIndex()[String(r.materialCode || "").trim()];
    if (!rows || !rows.length) return null;
    var pos = {}, hasPo = false;
    (r.poNos || []).forEach(function (p) { p = String(p || "").trim(); if (p) { pos[p] = true; hasPo = true; } });
    var byPo = hasPo ? rows.filter(function (h) { return pos[h.po]; }) : [];
    var use = byPo.length ? byPo : rows;
    var cands = [], net = 0;
    use.forEach(function (h) {
      if (h.kind === "進貨") { cands.push(h); net += Number(h.qty) || 0; } else { net -= Number(h.qty) || 0; }
    });
    if (!cands.length || !(net > 0)) return null;
    net = Math.round(net * 1000) / 1000;
    return { cands: cands.slice().reverse(), net: net, pos: byPo.length ? Object.keys(pos) : [] };
  }

  function returnBtnHtml(r) {
    if (!can("ret")) return "";
    if (fullyIssued(r)) {
      return '<button type="button" class="ret-btn" disabled title="未領用量為 0(已全數領料),不能退料">退料</button>';
    }
    // 尚未收料(履歷沒有進貨紀錄)或已全數退料:退料鍵反白(停用)
    if (!returnInfo(r)) {
      return '<button type="button" class="ret-btn" disabled title="尚未收料(進退貨履歷沒有進貨紀錄)或已全數退料,不能退料">退料</button>';
    }
    return '<button type="button" class="ret-btn" data-ret="' + recvIndex(r) + '">退料</button>';
  }

  function openReturnDialog(r) {
    var info = returnInfo(r);
    if (!info) { showToast("進退貨履歷找不到這項物料的進貨紀錄(或已全數退料),無法退料"); return; }
    var vendors = r.vendors || [], vendorOf = {};
    (r.poNos || []).forEach(function (p, i) { vendorOf[String(p || "").trim()] = vendors[i] || vendors[0] || ""; });
    var pairs = info.cands.map(function (h) {
      var q = Number(h.qty) || 0;
      return { po: h.po, vendor: h.vendor || vendorOf[h.po] || "", docType: h.docType, docNo: h.docNo, qty: q, defQty: Math.min(q, info.net) };
    });
    openReceiveDialog(r, { mode: "return", pairs: pairs, qty: pairs[0].defQty, net: info.net, netPos: info.pos });
  }

  // opts(可省略): { mode: "return"(退料,多進貨單別/單號欄位), pairs: [{po, vendor, order, docType, docNo, qty, defQty}], qty, warn, onSent, onClose }
  function openReceiveDialog(r, opts) {
    opts = opts || {};
    var isRet = opts.mode === "return";
    var pos = r.poNos || [], vendors = r.vendors || [];
    var pairs = opts.pairs || pos.map(function (po, i) { return { po: po, vendor: vendors[i] || vendors[0] || "" }; });
    if (!pairs.length) pairs = [{ po: "", vendor: vendors[0] || "" }];

    // 此物料有多張採購單(退料:多張進貨單)時,先用下拉選單挑一組(會帶入下面的欄位);欄位一律可以直接修改
    var pickHtml = "";
    if (pairs.length > 1) {
      pickHtml =
        '<div class="field"><span class="field-label">' + (isRet ? '此物料有多張進貨單,請選擇' : '此物料有多張採購單,請選擇') + '</span>' +
        '<select id="recv-pair">' + pairs.map(function (p, i) {
          return '<option value="' + i + '">' + (isRet
            ? esc((p.docType || "") + "-" + (p.docNo || "")) + ' · ' + esc(p.po) + ' · 數量 ' + esc(fmtNum(p.qty))
            : esc(p.po) + ' — ' + esc(p.vendor)) + '</option>';
        }).join("") + '</select></div>';
    }
    var docHtml = isRet
      ? '<div class="field"><span class="field-label">進貨單別(可修改)</span>' +
          '<input type="text" id="recv-doctype" maxlength="20" autocomplete="off" autocapitalize="off" spellcheck="false" /></div>' +
        '<div class="field"><span class="field-label">進貨單號(可修改)</span>' +
          '<input type="text" id="recv-docno" maxlength="40" autocomplete="off" autocapitalize="off" spellcheck="false" /></div>'
      : '';

    var modal = el(
      '<div class="modal-backdrop">' +
        '<div class="modal" role="dialog" aria-modal="true" aria-labelledby="recv-title">' +
          '<h2 id="recv-title">' + (isRet ? '確認退料' : '確認收料') + '</h2>' +
          '<div class="modal-info recv-info">' +
            '<div class="recv-info-row"><span class="k">品號</span><span class="v" id="recv-code"></span></div>' +
            '<div class="recv-info-row"><span class="k">品名</span><span class="v" id="recv-name"></span></div>' +
          '</div>' +
          pickHtml +
          '<div class="field"><span class="field-label">廠商(可修改)</span>' +
            '<input type="text" id="recv-vendor" maxlength="100" autocomplete="off" /></div>' +
          '<div class="field"><span class="field-label">採購單號(可修改)</span>' +
            '<input type="text" id="recv-po" maxlength="100" autocomplete="off" autocapitalize="off" spellcheck="false" /></div>' +
          docHtml +
          '<div class="field"><span class="field-label">數量(可修改)</span>' +
            '<input type="number" id="recv-qty" inputmode="decimal" min="0" step="any" /></div>' +
          '<p class="modal-msg" id="recv-msg"></p>' +
          '<div class="modal-actions">' +
            '<button type="button" class="btn btn-secondary" id="recv-cancel">取消</button>' +
            '<button type="button" class="btn" id="recv-ok">確認</button>' +
          '</div>' +
        '</div>' +
      '</div>'
    );
    document.body.appendChild(modal);

    // 用 textContent / value 填入,避免任何特殊字元被當成 HTML
    var vEl = modal.querySelector("#recv-vendor"), pEl = modal.querySelector("#recv-po");
    var dtEl = modal.querySelector("#recv-doctype"), dnEl = modal.querySelector("#recv-docno");
    var qtyEl = modal.querySelector("#recv-qty");
    var pairSel = modal.querySelector("#recv-pair");
    function curPair() { return pairs[pairSel ? parseInt(pairSel.value, 10) : 0] || pairs[0]; }
    function fillPair(changed) {
      var p = curPair();
      vEl.value = p.vendor || "";
      pEl.value = p.po || "";
      if (isRet) {
        dtEl.value = p.docType || "";
        dnEl.value = p.docNo || "";
        if (changed && p.defQty > 0) qtyEl.value = p.defQty;   // 換一張進貨單,數量預設改成那張的可退數量
      }
    }
    fillPair(false);
    if (pairSel) pairSel.addEventListener("change", function () { fillPair(true); });
    modal.querySelector("#recv-code").textContent = r.materialCode;
    modal.querySelector("#recv-name").textContent = r.materialName;
    qtyEl.value = opts.qty > 0 ? opts.qty : defaultReceiveQty(r);

    var msg = modal.querySelector("#recv-msg"), okBtn = modal.querySelector("#recv-ok");
    // 同一個視窗的重送(自動重試或再按一次確認)帶同一個編號,伺服器不會重複建立
    var reqId = Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
    if (opts.warn) msg.textContent = opts.warn;
    function close() {
      document.removeEventListener("keydown", onKey);
      if (modal.parentNode) modal.parentNode.removeChild(modal);
      if (opts.onClose) { var f = opts.onClose; opts.onClose = null; f(); }
    }
    function onKey(e) { if (e.key === "Escape") close(); }
    document.addEventListener("keydown", onKey);
    modal.querySelector("#recv-cancel").addEventListener("click", close);

    okBtn.addEventListener("click", function () {
      var qty = Number(qtyEl.value);
      if (!(qty > 0)) { msg.textContent = "數量必須大於 0"; return; }
      var pair = curPair();
      var payload = {
        order: pair.order || orderOfRow(r), vendor: vEl.value.trim(), po: pEl.value.trim(),
        code: r.materialCode, name: r.materialName, qty: qty, reqId: reqId
      };
      if (isRet) {
        payload.docType = dtEl.value.trim();
        payload.docNo = dnEl.value.trim();
        if (!payload.docType || !payload.docNo) { msg.textContent = "請填入進貨單別與進貨單號"; return; }
        if (qty > opts.net) { msg.textContent = "超過可退數量(最多 " + fmtNum(opts.net) + ")"; return; }
        payload.net = opts.net; payload.netPos = opts.netPos;   // 伺服器再扣掉待處理的退料
      }
      msg.textContent = "送出中…";
      okBtn.disabled = true;
      api(isRet ? "return" : "receive", payload)
        .then(function (res) {
          if (!res.ok) throw new Error(res.error || "送出失敗");
          if (opts.onSent) opts.onSent();
          if (!isRet) loadRecvPending(true);   // 剛收料:收料鍵馬上變黃
          close();
          showToast(isRet ? "已送出退料,稍後會寫入 Excel「退料」工作表" : "已送出收料,稍後會寫入 Excel「收料」工作表");
        })
        .catch(function (err) {
          if (!session) { close(); return; } // 登入已失效,已切換到登入畫面
          msg.textContent = err.message;
          okBtn.disabled = false;
        });
    });
  }

  // ---------- 掃描 QR code:集貨/收料(手機限定;iOS / Android 共用) ----------
  // QR 內容: 系列號碼#廠商#採購單別-單號#材料品號#品名#規格#數量
  // 掃到後依「採購單別-單號 + 材料品號」在資料庫找出物料,開啟收料確認視窗;按下確認(或取消)後回到掃描。

  var SCAN_SN_KEY = "wms_scan_sn";
  var scanner = null; // 掃描中的狀態;沒在掃描時為 null

  function isMobileDevice() {
    var ua = navigator.userAgent || "";
    if (/Android|iPhone|iPad|iPod/i.test(ua)) return true;
    return navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1; // iPadOS 會偽裝成 Mac
  }

  function parseScanText(text) {
    var p = String(text || "").trim().split("#");
    if (p.length < 7) return null;
    var qty = Number(p[p.length - 1]);
    return {
      sn: p[0].trim(), vendor: p[1].trim(), po: p[2].trim(), code: p[3].trim(),
      name: p[4].trim(), spec: p.slice(5, -1).join("#").trim(), qty: qty
    };
  }

  // 在資料庫找出符合的物料。回傳 { row, pairs } 或 { error }
  function findScanMatch(q) {
    var mats = state.data && state.data.materials;
    if (!mats) return { error: "資料尚未載入完成,請稍候再掃" };
    var code = q.code.toLowerCase(), po = q.po;
    var codeHit = false, seen = {}, pairs = [], first = null;
    Object.keys(mats).forEach(function (order) {
      mats[order].forEach(function (row) {
        if (String(row.materialCode || "").trim().toLowerCase() !== code) return;
        codeHit = true;
        (row.poNos || []).forEach(function (p, i) {
          p = String(p || "").trim();
          if (!p || !(p === po || p.indexOf(po + "-") === 0)) return;
          if (seen[p]) return; // 同一張採購單序號只留一筆
          seen[p] = true;
          if (!first) first = row;
          pairs.push({ po: p, vendor: (row.vendors || [])[i] || (row.vendors || [])[0] || q.vendor, order: order });
        });
      });
    });
    if (first) return { row: first, pairs: pairs };
    if (codeHit) return { error: "找到品號 " + q.code + ",但沒有採購單 " + q.po };
    return { error: "資料庫找不到品號 " + q.code + "(採購單 " + q.po + ");新資料可能還沒更新,請按重新整理" };
  }

  function scanSnSeen(sn) {
    try { var m = JSON.parse(lsGet(SCAN_SN_KEY) || "{}"); return m[sn] || 0; } catch (e) { return 0; }
  }

  function scanSnMark(sn) {
    var m = {};
    try { m = JSON.parse(lsGet(SCAN_SN_KEY) || "{}"); } catch (e) { m = {}; }
    m[sn] = Date.now();
    var keys = Object.keys(m).sort(function (a, b) { return m[b] - m[a]; });
    keys.slice(300).forEach(function (k) { delete m[k]; });
    lsSet(SCAN_SN_KEY, JSON.stringify(m));
  }

  function fmtScanTime(ts) {
    var d = new Date(ts), p = function (n) { return n < 10 ? "0" + n : "" + n; };
    return (d.getMonth() + 1) + "/" + d.getDate() + " " + p(d.getHours()) + ":" + p(d.getMinutes());
  }

  function loadJsQr() {
    if (window.jsQR) return Promise.resolve();
    return new Promise(function (resolve, reject) {
      var s = document.createElement("script");
      s.src = "vendor/jsQR.min.js";
      s.onload = function () { window.jsQR ? resolve() : reject(new Error("QR 解碼程式載入失敗")); };
      s.onerror = function () { reject(new Error("QR 解碼程式載入失敗")); };
      document.head.appendChild(s);
    });
  }

  // 回傳 function(video) -> Promise<string|null>:Android 等有內建辨識的用內建,其餘(iOS)用 jsQR
  function makeQrReader() {
    function viaJsQr() {
      return loadJsQr().then(function () {
        var canvas = document.createElement("canvas");
        var ctx = canvas.getContext("2d", { willReadFrequently: true });
        var zoom = false;
        return function (video) {
          var vw = video.videoWidth, vh = video.videoHeight;
          if (!vw || !vh) return Promise.resolve(null);
          zoom = !zoom;   // 整張與中央放大輪流辨識:小張的 QR 整張縮圖後讀不到
          var sw = zoom ? Math.min(vw, vh) * 0.6 : vw, sh = zoom ? sw : vh;
          var scale = Math.min(1, 720 / Math.max(sw, sh));
          canvas.width = Math.round(sw * scale);
          canvas.height = Math.round(sh * scale);
          ctx.drawImage(video, (vw - sw) / 2, (vh - sh) / 2, sw, sh, 0, 0, canvas.width, canvas.height);
          var img = ctx.getImageData(0, 0, canvas.width, canvas.height);
          var res = window.jsQR(img.data, img.width, img.height, { inversionAttempts: "dontInvert" });
          return Promise.resolve(res ? res.data : null);
        };
      });
    }
    if (!("BarcodeDetector" in window)) return viaJsQr();
    return Promise.resolve()
      .then(function () { return BarcodeDetector.getSupportedFormats ? BarcodeDetector.getSupportedFormats() : ["qr_code"]; })
      .then(function (formats) {
        if (formats.indexOf("qr_code") === -1) return viaJsQr();
        var det = new BarcodeDetector({ formats: ["qr_code"] });
        return function (video) {
          return det.detect(video).then(function (codes) { return codes.length ? codes[0].rawValue : null; });
        };
      })
      .catch(viaJsQr);
  }

  function setScanStatus(text, kind) {
    if (!scanner) return;
    scanner.statusEl.textContent = text;
    scanner.statusEl.className = "scan-status" + (kind ? " " + kind : "");
  }

  function closeScanner() {
    var s = scanner;
    if (!s) return;
    scanner = null;
    s.stopped = true;
    if (s.timer) clearTimeout(s.timer);
    if (s.raf) cancelAnimationFrame(s.raf);
    try { s.stream && s.stream.getTracks().forEach(function (t) { t.stop(); }); } catch (e) { /* 略過 */ }
    try { s.wake && s.wake.release(); } catch (e) { /* 略過 */ }
    if (s.root.parentNode) s.root.parentNode.removeChild(s.root);
    document.body.classList.remove("scan-open");
  }

  function handleScanned(raw) {
    var s = scanner;
    if (!s) return;
    var now = Date.now();
    // 同一張標籤還在鏡頭前時不重複處理;離開鏡頭 1.5 秒後再掃到才算新的一次
    if (raw === s.lastRaw && now - s.lastSeen < 1500) { s.lastSeen = now; return; }
    s.lastRaw = raw; s.lastSeen = now;
    if (navigator.vibrate) { try { navigator.vibrate(60); } catch (e) { /* 略過 */ } }

    var q = parseScanText(raw);
    if (!q) {
      var orderNo = pickOrderIn(raw);   // 集貨的製令 QR code:直接開集貨明細
      if (orderNo) {
        closeScanner();
        location.hash = "#/pick/" + encodeURIComponent(orderNo);
        return;
      }
      setScanStatus("找不到對應的製令,也不是收料 QR code。掃到的內容:" + String(raw).slice(0, 80), "err");
      return;
    }
    if (!can("receive")) { setScanStatus("你的帳號沒有收料權限", "err"); return; }
    var m = findScanMatch(q);
    if (m.error) { setScanStatus(m.error, "err"); return; }

    var warn = "";
    var seenAt = q.sn ? scanSnSeen(q.sn) : 0;
    if (seenAt) warn = "⚠ 序號 " + q.sn + " 已在 " + fmtScanTime(seenAt) + " 送出過收料,請確認是否重複";
    s.busy = true;
    setScanStatus("確認收料中…");
    openReceiveDialog(m.row, {
      pairs: m.pairs,
      qty: q.qty,
      warn: warn,
      onSent: function () { if (q.sn) scanSnMark(q.sn); },
      onClose: function () {
        if (!scanner) return;
        scanner.busy = false;
        scanner.lastSeen = Date.now(); // 標籤多半還在鏡頭前,從現在起算
        setScanStatus("請對準下一個 QR code");
      }
    });
  }

  function playScanVideo(s) {
    if (!s || s.stopped || !s.video || !s.video.srcObject || !s.video.paused) return;
    var p = s.video.play();
    if (p && p.catch) p.catch(function () { /* 被瀏覽器擋下時,下一輪迴圈或點一下畫面會再試 */ });
  }

  // 預覽畫面改畫在 canvas 上(把 video 的每一格影像畫上去,滿版裁切)。
  // iPhone 上 <video> 本身可能顯示全黑,但影格讀得到(能掃出資料),所以不直接顯示 video。
  function paintScan(s) {
    if (!s || s.stopped) return;
    var now = Date.now();
    if (now - s.lastPaint >= 30) {
      s.lastPaint = now;
      var c = s.view, v = s.video;
      var dpr = Math.min(window.devicePixelRatio || 1, 2);
      var cw = Math.round(c.clientWidth * dpr), ch = Math.round(c.clientHeight * dpr);
      if (cw && ch && (c.width !== cw || c.height !== ch)) { c.width = cw; c.height = ch; }
      if (v.videoWidth && v.videoHeight && v.readyState >= 2 && c.width && c.height) {
        var k = Math.max(c.width / v.videoWidth, c.height / v.videoHeight);
        var dw = v.videoWidth * k, dh = v.videoHeight * k;
        try { s.vctx.drawImage(v, (c.width - dw) / 2, (c.height - dh) / 2, dw, dh); } catch (e) { /* 這一格略過 */ }
      }
    }
    s.raf = requestAnimationFrame(function () { paintScan(s); });
  }

  function scanLoop() {
    var s = scanner;
    if (!s || s.stopped) return;
    if (!session) { closeScanner(); return; }
    // 小字顯示相機狀態,方便回報問題(解析度/播放中)
    s.infoEl.textContent = "相機 " + (s.video.videoWidth || 0) + "×" + (s.video.videoHeight || 0) + (s.video.paused ? " · 暫停" : " · 播放中");
    playScanVideo(s); // 影片被系統暫停(例如 iOS)時自動恢復播放,畫面才看得到實物
    var next = function () { if (scanner === s && !s.stopped) s.timer = setTimeout(scanLoop, 140); };
    if (s.busy || !s.read || s.video.readyState < 2) { next(); return; }
    s.read(s.video).then(function (raw) { if (raw && scanner === s && !s.busy) handleScanned(raw); })
      .catch(function () { /* 單張影像辨識失敗,略過 */ })
      .then(next);
  }

  function openScanner() {
    if (scanner || !session) return;
    if (!can("scan")) { window.alert("您沒有「掃描」的權限,請洽管理者開通。"); return; }
    var root = el(
      '<div class="scan-overlay" role="dialog" aria-label="掃描 QR code">' +
        '<video class="scan-video" playsinline muted autoplay></video>' +
        '<canvas class="scan-view"></canvas>' +
        '<div class="scan-frame"><i></i></div>' +
        '<div class="scan-top"><span class="scan-title">掃描 QR code</span>' +
          '<button type="button" class="scan-exit">退出</button></div>' +
        '<div class="scan-info"></div>' +
        '<div class="scan-status">啟動相機中…</div>' +
      '</div>'
    );
    document.body.appendChild(root);
    document.body.classList.add("scan-open");
    var view = root.querySelector(".scan-view");
    scanner = {
      root: root, video: root.querySelector("video"), statusEl: root.querySelector(".scan-status"),
      view: view, vctx: view.getContext("2d"), infoEl: root.querySelector(".scan-info"), raf: 0, lastPaint: 0,
      stream: null, read: null, busy: false, stopped: false, lastRaw: "", lastSeen: 0, timer: null, wake: null
    };
    var s = scanner;
    // iOS Safari:用 HTML 字串建立的 video,muted 屬性不會生效,影片不會播放(畫面全黑但仍抓得到影格),要用程式明確設定
    s.video.muted = true;
    s.video.defaultMuted = true;
    s.video.playsInline = true;
    s.video.setAttribute("playsinline", "");
    s.video.setAttribute("webkit-playsinline", "");
    root.querySelector(".scan-exit").addEventListener("click", closeScanner);
    root.addEventListener("click", function () { playScanVideo(s); }); // 保底:點一下畫面也會重新嘗試播放

    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      setScanStatus("這個瀏覽器無法使用相機(需要 https 網址)", "err");
      return;
    }
    Promise.all([
      navigator.mediaDevices.getUserMedia({
        video: { facingMode: { ideal: "environment" }, width: { ideal: 1280 }, height: { ideal: 720 } },
        audio: false
      }),
      makeQrReader()
    ]).then(function (res) {
      if (scanner !== s) { res[0].getTracks().forEach(function (t) { t.stop(); }); return; } // 載入期間已退出
      s.stream = res[0];
      s.read = res[1];
      s.video.srcObject = s.stream;
      s.video.addEventListener("loadedmetadata", function () { playScanVideo(s); });
      playScanVideo(s);
      paintScan(s);
      setScanStatus("對準物品上的 QR code");
      try { if (navigator.wakeLock) navigator.wakeLock.request("screen").then(function (w) { s.wake = w; }, function () {}); } catch (e) { /* 略過 */ }
      scanLoop();
    }).catch(function (err) {
      if (scanner !== s) return;
      var name = err && err.name;
      var text = (name === "NotAllowedError" || name === "SecurityError")
        ? "相機權限被拒絕,請到手機設定允許本網站使用相機後再試"
        : (name === "NotFoundError" || name === "OverconstrainedError") ? "找不到可用的相機"
        : (err && err.message) || "相機啟動失敗";
      setScanStatus(text, "err");
    });
  }

  // 從背景回到前景時,相機可能已被系統停止:停止中的畫面直接退出,避免卡在黑畫面
  document.addEventListener("visibilitychange", function () {
    if (document.visibilityState !== "visible" || !scanner || !scanner.stream) return;
    var live = scanner.stream.getTracks().some(function (t) { return t.readyState === "live"; });
    if (!live) { closeScanner(); showToast("相機已中斷,請重新按「掃描」"); }
  });

  // ---------- Shared markup helpers ----------

  function orderInfoPanelHtml(order, orderNo) {
    var dashIdx = orderNo.indexOf("-");
    var orderPrefix = dashIdx > -1 ? orderNo.slice(0, dashIdx) : orderNo;
    var orderSuffix = dashIdx > -1 ? orderNo.slice(dashIdx + 1) : "";
    return (
      '<div class="info-panel">' +
        '<div class="row"><span class="k">母製令號</span><span class="v">' + esc(orderNo) + '</span></div>' +
        '<div class="row"><span class="k">製令單別</span><span class="v">' + esc(orderPrefix) + '</span></div>' +
        (orderSuffix ? '<div class="row"><span class="k">製令單號</span><span class="v">' + esc(orderSuffix) + '</span></div>' : '') +
        '<div class="row"><span class="k">產品品號</span><span class="v v-strong">' + esc(order.productCode) + '</span></div>' +
        '<div class="row"><span class="k">產品品名</span><span class="v v-strong">' + esc(order.productName) + '</span></div>' +
        '<div class="row"><span class="k">規格</span><span class="v">' + esc(order.spec) + '</span></div>' +
        '<div class="row"><span class="k">製令狀態</span><span class="v">' + esc(order.status) + '</span></div>' +
        (order.note ? '<div class="row"><span class="k">備註</span><span class="v">' + esc(order.note) + '</span></div>' : '') +
        (hasOrderQty(order)
          ? '<div class="row"><span class="k">預計產量</span><span class="v">' + qtyText(order.planQty) + '</span></div>' +
            '<div class="row"><span class="k">已領料量</span><span class="v">' + qtyText(order.issuedSets) + '</span></div>' +
            '<div class="row"><span class="k">已生產量</span><span class="v">' + qtyText(order.doneQty) + '</span></div>'
          : '') +
      '</div>'
    );
  }

  // 製令數量(ERP MOCR19:預計產量 / 已領料量(已領套數)/ 已生產量);舊資料沒有這三欄就不顯示
  function hasOrderQty(o) {
    return o && (o.planQty != null || o.issuedSets != null || o.doneQty != null);
  }
  function qtyText(v) { return v == null ? "-" : fmtNum(v); }
  function orderQtyHtml(o) {
    if (!hasOrderQty(o)) return "";
    return '<span class="order-qty">' +
      '<span>預計產量 <b>' + qtyText(o.planQty) + '</b></span>' +
      '<span>已領料量 <b>' + qtyText(o.issuedSets) + '</b></span>' +
      '<span>已生產量 <b>' + qtyText(o.doneQty) + '</b></span>' +
    '</span>';
  }

  // 物料明細「清除」鍵:清空搜尋欄、篩選恢復成全部,再重畫清單
  function bindMaterialClear(ids, f, rerender) {
    document.getElementById(ids.clear).addEventListener("click", function () {
      f.query = ""; f.status = ""; f.issueStatus = ""; f.poStatus = ""; f.matType = ""; f.overdue = ""; f.prod = "";
      [ids.search, ids.status, ids.issueStatus, ids.poStatus, ids.matType, ids.overdue, ids.prod].forEach(function (id) {
        var el = document.getElementById(id);
        if (el) el.value = "";
      });
      rerender();
    });
  }

  // 材料型態篩選的選項:取自這一頁物料的「材料型態」欄(依出現次數多到少)
  function matTypeOptions(rows) {
    var cnt = {};
    (rows || []).forEach(function (r) { var t = String(r.materialType || "").trim(); if (t) cnt[t] = (cnt[t] || 0) + 1; });
    return Object.keys(cnt).sort(function (a, b) { return cnt[b] - cnt[a] || a.localeCompare(b); });
  }

  // 產品品號篩選(專案頁):該專案製令中 AY 開頭的產品品號,選項帶產品品名
  function prodSelectHtml(id, selected, orders) {
    var names = {};
    orders.forEach(function (o) {
      var c = String(o.productCode || "").trim();
      if (/^AY/i.test(c) && !names[c]) names[c] = String(o.productName || "").trim();
    });
    return '<select id="' + id + '" class="sel-prod" aria-label="產品品號">' +
      '<option value="">產品品號:全部</option>' +
      Object.keys(names).sort().map(function (c) {
        return '<option value="' + esc(c) + '"' + (selected === c ? " selected" : "") + '>' + esc(c + (names[c] ? "  " + names[c] : "")) + '</option>';
      }).join("") +
    '</select>';
  }

  function toolbarHtml(ids, f, exportLabel, rows, orders) {
    var types = matTypeOptions(rows);
    if (f.matType && types.indexOf(f.matType) === -1) types.push(f.matType);
    return (
      '<div class="toolbar toolbar-material">' +
        '<input type="search" id="' + ids.search + '" placeholder="搜尋 (品號 / 品名 / 規格 / 廠商 / 採購單號)" value="' + esc(f.query) + '" />' +
        '<select id="' + ids.status + '">' +
          '<option value="">到料:全部</option>' +
          '<option value="已到料"' + (f.status === "已到料" ? " selected" : "") + '>已到料</option>' +
          '<option value="未到料"' + (f.status === "未到料" ? " selected" : "") + '>未到料</option>' +
        '</select>' +
        '<select id="' + ids.issueStatus + '">' +
          '<option value=""' + (f.issueStatus === "" ? " selected" : "") + '>領料:全部</option>' +
          '<option value="未領"' + (f.issueStatus === "未領" ? " selected" : "") + '>未領</option>' +
          '<option value="已領"' + (f.issueStatus === "已領" ? " selected" : "") + '>已領</option>' +
        '</select>' +
        '<select id="' + ids.poStatus + '">' +
          '<option value=""' + (!f.poStatus ? " selected" : "") + '>採購單:全部</option>' +
          '<option value="已下單"' + (f.poStatus === "已下單" ? " selected" : "") + '>已下單</option>' +
          '<option value="未下單"' + (f.poStatus === "未下單" ? " selected" : "") + '>未下單</option>' +
        '</select>' +
        '<select id="' + ids.matType + '" aria-label="材料型態">' +
          '<option value=""' + (!f.matType ? " selected" : "") + '>材料型態:全部</option>' +
          types.map(function (t) { return '<option value="' + esc(t) + '"' + (f.matType === t ? " selected" : "") + '>' + esc(t) + '</option>'; }).join("") +
        '</select>' +
        (orders ? prodSelectHtml(ids.prod, f.prod, orders) : '') +
        '<select id="' + ids.overdue + '" class="sel-overdue" aria-label="逾期">' +
          '<option value="">逾期:</option>' +
          '<option value="逾期"' + (f.overdue ? " selected" : "") + '>逾期</option>' +
        '</select>' +
        '<button class="btn btn-secondary btn-mat-clear" id="' + ids.clear + '" type="button" title="清除搜尋欄並把篩選恢復成全部">清除</button>' +
        '<button class="btn btn-export" id="' + ids.exportBtn + '" type="button">' +
          '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 3v12m0 0l-4-4m4 4l4-4M4 17v2a2 2 0 002 2h12a2 2 0 002-2v-2"/></svg>' +
          '<span class="lbl-long">' + esc(exportLabel) + '</span><span class="lbl-short">Excel</span>' +
        '</button>' +
      '</div>'
    );
  }

  // ---------- Project detail (shared toolbar + all orders' full material tables inline) ----------

  function renderProject(app, code) {
    var project = state.data.projects.find(function (p) { return p.code === code; });
    if (!project) {
      app.innerHTML = '<div class="breadcrumb"><a href="#/">首頁</a></div><div class="empty-state">找不到專案 ' + esc(code) + '</div>';
      return;
    }

    var f = getProjectFilterState(code);

    var html = '';
    html += '<div class="breadcrumb"><a href="#/">首頁</a> / ' + esc(project.code) + '</div>';
    html += '<h1 class="page-title">' + esc(project.code) + '<span class="sub">' + esc(project.name) + ' · 共 ' + project.orders.length + ' 筆製令</span></h1>';
    var pIds = { search: "project-search", status: "project-status", issueStatus: "project-issue-status", poStatus: "project-po-status", matType: "project-mat-type", overdue: "project-overdue", exportBtn: "project-export", clear: "project-clear", prod: "project-prod" };
    var projRows = [];
    project.orders.forEach(function (o) { projRows = projRows.concat(state.data.materials[o.orderNo] || []); });
    html += toolbarHtml(pIds, f, "下載為 Excel (全部製令)", projRows, project.orders);
    html += '<p class="result-count" id="project-result-count"></p>';

    project.orders.forEach(function (o) {
      html +=
        '<section class="order-section" id="order-' + esc(o.orderNo) + '">' +
          '<div class="order-section-head">' +
            '<a class="order-link" href="#/order/' + encodeURIComponent(o.orderNo) + '">' + esc(o.orderNo) + '</a>' +
            '<span class="status-pill ' + statusPillClass(o.status) + '">' + esc(o.status || "-") + '</span>' +
          '</div>' +
          orderInfoPanelHtml(o, o.orderNo) +
          '<p class="result-count" id="' + sectionIds(o.orderNo).count + '"></p>' +
          '<div id="' + sectionIds(o.orderNo).container + '"></div>' +
        '</section>';
    });

    app.innerHTML = html;

    document.getElementById("project-search").addEventListener("input", function (e) {
      getProjectFilterState(code).query = e.target.value;
      renderProjectMaterials(project);
    });
    document.getElementById("project-status").addEventListener("change", function (e) {
      getProjectFilterState(code).status = e.target.value;
      renderProjectMaterials(project);
    });
    document.getElementById("project-issue-status").addEventListener("change", function (e) {
      getProjectFilterState(code).issueStatus = e.target.value;
      renderProjectMaterials(project);
    });
    document.getElementById("project-po-status").addEventListener("change", function (e) {
      getProjectFilterState(code).poStatus = e.target.value;
      renderProjectMaterials(project);
    });
    document.getElementById("project-mat-type").addEventListener("change", function (e) {
      getProjectFilterState(code).matType = e.target.value;
      renderProjectMaterials(project);
    });
    document.getElementById("project-overdue").addEventListener("change", function (e) {
      getProjectFilterState(code).overdue = e.target.value;
      renderProjectMaterials(project);
    });
    document.getElementById("project-prod").addEventListener("change", function (e) {
      getProjectFilterState(code).prod = e.target.value;
      renderProjectMaterials(project);
    });
    bindMaterialClear(pIds, getProjectFilterState(code), function () { renderProjectMaterials(project); });
    document.getElementById("project-export").addEventListener("click", function () {
      exportProjectToExcel(project);
    });

    renderProjectMaterials(project);
  }

  function renderProjectMaterials(project) {
    var f = getProjectFilterState(project.code);
    var filtering = !!(f.query.trim() || f.status || f.issueStatus || f.poStatus || f.matType || f.overdue);
    // 資料更新後原本選的品號可能已不在專案內,視為全部
    var prod = project.orders.some(function (o) { return String(o.productCode || "").trim() === f.prod; }) ? f.prod : "";
    var totalAll = 0, totalMatched = 0, sectionsWithResults = 0;

    project.orders.forEach(function (o) {
      var allRows = state.data.materials[o.orderNo] || [];
      var rows = filterRows(allRows, f);
      totalAll += allRows.length;
      var otherProd = !!prod && String(o.productCode || "").trim() !== prod;
      if (!otherProd) totalMatched += rows.length;

      var sectionEl = document.getElementById("order-" + o.orderNo);
      if (otherProd || (filtering && rows.length === 0)) {
        if (sectionEl) sectionEl.style.display = "none";
        return;
      }
      if (sectionEl) sectionEl.style.display = "";
      sectionsWithResults++;
      renderRowsIntoIds(sectionIds(o.orderNo), rows, allRows.length);
    });

    var countEl = document.getElementById("project-result-count");
    if (countEl) {
      countEl.textContent = "顯示 " + totalMatched + " / " + totalAll + " 筆物料" +
        (filtering || prod ? "(符合條件的製令: " + sectionsWithResults + " / " + project.orders.length + ")" : "");
    }
  }

  // ---------- Order detail (single material list, deep-link target) ----------

  function renderOrder(app, orderNo) {
    var found = state.orderIndex[orderNo];
    if (!found) {
      app.innerHTML = '<div class="breadcrumb"><a href="#/">首頁</a></div><div class="empty-state">找不到製令 ' + esc(orderNo) + '</div>';
      return;
    }

    var project = found.project;
    var order = found.order;
    var f = getFilterState(orderNo);

    var html = '';
    html += '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/project/' + encodeURIComponent(project.code) + '">' + esc(project.code) + '</a> / ' + esc(orderNo) + '</div>';
    // 標題:製令 單號 + 產品品號 + 產品品名;捲動時固定在頁首下方(.page-title-sticky)
    html += '<h1 class="page-title page-title-sticky order-title">' +
      '<span class="ot-line"><span class="ot-no">製令 ' + esc(orderNo) + '</span>' +
        (order.productCode ? '<span class="ot-code">' + esc(order.productCode) + '</span>' : '') +
        (order.productName ? '<span class="ot-name">' + esc(order.productName) + '</span>' : '') +
      '</span><span class="sub">物料明細</span></h1>';
    html += orderInfoPanelHtml(order, orderNo);
    var oIds = { search: "search-input", status: "status-select", issueStatus: "issue-status-select", poStatus: "po-status-select", matType: "mat-type-select", overdue: "overdue-select", exportBtn: "export-btn", clear: "mat-clear" };
    html += toolbarHtml(oIds, f, "下載為 Excel", state.data.materials[orderNo] || []);
    html += '<p class="result-count" id="' + sectionIds(orderNo).count + '"></p>';
    html += '<div id="' + sectionIds(orderNo).container + '"></div>';

    app.innerHTML = html;

    document.getElementById("search-input").addEventListener("input", function (e) {
      getFilterState(orderNo).query = e.target.value;
      renderOrderMaterials(orderNo, project, order);
    });
    document.getElementById("status-select").addEventListener("change", function (e) {
      getFilterState(orderNo).status = e.target.value;
      renderOrderMaterials(orderNo, project, order);
    });
    document.getElementById("issue-status-select").addEventListener("change", function (e) {
      getFilterState(orderNo).issueStatus = e.target.value;
      renderOrderMaterials(orderNo, project, order);
    });
    document.getElementById("po-status-select").addEventListener("change", function (e) {
      getFilterState(orderNo).poStatus = e.target.value;
      renderOrderMaterials(orderNo, project, order);
    });
    document.getElementById("overdue-select").addEventListener("change", function (e) {
      getFilterState(orderNo).overdue = e.target.value;
      renderOrderMaterials(orderNo, project, order);
    });
    document.getElementById("mat-type-select").addEventListener("change", function (e) {
      getFilterState(orderNo).matType = e.target.value;
      renderOrderMaterials(orderNo, project, order);
    });
    bindMaterialClear(oIds, getFilterState(orderNo), function () { renderOrderMaterials(orderNo, project, order); });
    document.getElementById("export-btn").addEventListener("click", function () {
      exportOrderToExcel(orderNo, project, order);
    });

    renderOrderMaterials(orderNo, project, order);
  }

  function renderOrderMaterials(orderNo) {
    var allRows = state.data.materials[orderNo] || [];
    var rows = filterRows(allRows, getFilterState(orderNo));
    renderRowsIntoIds(sectionIds(orderNo), rows, allRows.length);
  }

  // ---------- Material table rendering (shared) ----------

  function renderRowsIntoIds(ids, rows, total) {
    var countEl = document.getElementById(ids.count);
    if (countEl) countEl.textContent = "顯示 " + rows.length + " / " + total + " 筆物料";

    var container = document.getElementById(ids.container);
    if (!container) return;
    container.innerHTML = buildMaterialListHtml(rows);
  }

  function buildMaterialListHtml(rows) {
    if (!rows.length) {
      return '<div class="empty-state">沒有符合條件的物料資料</div>';
    }

    // Mobile card view
    var cardsHtml = '<div class="material-list">' + rows.map(function (r) {
      return (
        '<div class="material-card">' +
          '<div class="material-card-top">' +
            '<div>' +
              '<div class="material-code">#' + esc(r.seq) + ' ' + esc(r.materialCode) + '</div>' +
              '<div class="material-name">' + esc(r.materialName) + '</div>' +
              (r.spec ? '<div class="material-spec">' + esc(r.spec) + '</div>' : '') +
            '</div>' +
            '<span class="status-pill ' + statusPillClass(r.arrivalStatus) + '">' + esc(r.arrivalStatus || "-") + '</span>' +
          '</div>' +
          '<div class="material-grid">' +
            '<div><span class="k">材料型態:</span> <span class="v">' + esc(r.materialType) + '</span></div>' +
            (r.poNos.length ? '<div class="full"><span class="k">採購單號:</span> <span class="v">' + esc(joinLines(r.poNos)) + '</span></div>' : '') +
            (r.vendors.length ? '<div class="full"><span class="k">廠商:</span> <span class="v">' + esc(joinLines(r.vendors)) + '</span></div>' : '') +
            '<div><span class="k">需領用量:</span> <span class="v">' + fmtNum(r.needQty) + '</span></div>' +
            (r.etas.length ? '<div class="full"><span class="k">預交日:</span> <span class="v">' + esc(joinLines(r.etas)) + '</span></div>' : '') +
            '<div><span class="k">已入料量:</span> <span class="v">' + fmtNum(r.receivedQty) + '</span></div>' +
            '<div><span class="k">已領用量:</span> <span class="v">' + fmtNum(r.issuedQty) + '</span></div>' +
            '<div><span class="k">未領用量:</span> <span class="v material-remain">' + fmtNum(r.remainQty) + '</span></div>' +
            '<div><span class="k">庫存數量:</span> <span class="v">' + fmtNum(r.stockQty) + '</span></div>' +
          '</div>' +
          ((can("receive") || can("ret")) ? '<div class="material-card-actions">' + receiveBtnHtml(r) + returnBtnHtml(r) + '</div>' : '') +
        '</div>'
      );
    }).join("") + '</div>';

    // Desktop table view
    var tableHtml = '<div class="table-wrap"><table class="data-table"><thead><tr>' +
      '<th>項次</th><th>材料品號</th><th>品名</th><th>規格</th><th>材料型態</th>' +
      '<th>採購單號</th><th>廠商</th>' +
      '<th class="num">需領用量</th><th>預交日</th><th>到料狀態</th>' +
      '<th class="num">已入料量</th><th class="num">已領用量</th><th class="num">未領用量</th><th class="num">庫存數量</th>' +
      ((can("receive") || can("ret")) ? '<th>' + (can("receive") && can("ret") ? '收料 / 退料' : can("receive") ? '收料' : '退料') + '</th>' : '') +
      '</tr></thead><tbody>' +
      rows.map(function (r) {
        return '<tr>' +
          '<td>' + esc(r.seq) + '</td>' +
          '<td>' + esc(r.materialCode) + '</td>' +
          '<td class="material-name-cell">' + esc(r.materialName) + '</td>' +
          '<td>' + esc(r.spec).replace(/_/g, "_<wbr>") + '</td>' +   // 規格欄較窄:在底線後可換行,不會把單字從中間切開
          '<td>' + esc(r.materialType) + '</td>' +
          '<td>' + esc(joinLines(r.poNos)) + '</td>' +
          '<td>' + esc(joinLines(r.vendors)) + '</td>' +
          '<td class="num">' + fmtNum(r.needQty) + '</td>' +
          '<td>' + esc(joinLines(r.etas)) + '</td>' +
          '<td><span class="status-pill ' + statusPillClass(r.arrivalStatus) + '">' + esc(r.arrivalStatus || "-") + '</span></td>' +
          '<td class="num">' + fmtNum(r.receivedQty) + '</td>' +
          '<td class="num">' + fmtNum(r.issuedQty) + '</td>' +
          '<td class="num material-remain">' + fmtNum(r.remainQty) + '</td>' +
          '<td class="num">' + fmtNum(r.stockQty) + '</td>' +
          ((can("receive") || can("ret")) ? '<td><div class="cell-actions">' + receiveBtnHtml(r) + returnBtnHtml(r) + '</div></td>' : '') +
          '</tr>';
      }).join("") +
      '</tbody></table></div>';

    return cardsHtml + tableHtml;
  }

  // ---------- Excel export ----------

  function toSheetRow(r, project, orderNo, order) {
    return {
      "專案代號": project.code,
      "專案名稱": project.name,
      "製令編號": orderNo,
      "產品品號": order.productCode,
      "產品品名": order.productName,
      "項次": r.seq,
      "材料品號": r.materialCode,
      "品名": r.materialName,
      "規格": r.spec,
      "材料型態": r.materialType,
      "採購單號": joinLines(r.poNos),
      "廠商": joinLines(r.vendors),
      "需領用量": r.needQty,
      "預交日": joinLines(r.etas),
      "到料狀態": r.arrivalStatus,
      "已入料量": r.receivedQty,
      "已領用量": r.issuedQty,
      "未領用量": r.remainQty,
      "庫存數量": r.stockQty,
    };
  }

  function exportRowsToExcel(sheetRows, filename) {
    var ws = XLSX.utils.json_to_sheet(sheetRows);
    ws["!cols"] = [
      { wch: 12 }, { wch: 20 }, { wch: 18 }, { wch: 12 }, { wch: 16 },
      { wch: 6 }, { wch: 12 }, { wch: 16 }, { wch: 18 }, { wch: 10 },
      { wch: 16 }, { wch: 10 }, { wch: 12 }, { wch: 10 }, { wch: 10 },
      { wch: 10 }, { wch: 10 }, { wch: 10 },
    ];
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "物料明細");
    XLSX.writeFile(wb, filename, XLSX_OPTS);
  }

  function exportOrderToExcel(orderNo, project, order) {
    var rows = filterRows(state.data.materials[orderNo] || [], getFilterState(orderNo));
    var sheetRows = rows.map(function (r) { return toSheetRow(r, project, orderNo, order); });
    var safeOrderNo = orderNo.replace(/[\\/:*?"<>|]/g, "-");
    exportRowsToExcel(sheetRows, "物料明細_" + safeOrderNo + ".xlsx");
  }

  function exportProjectToExcel(project) {
    var f = getProjectFilterState(project.code);
    var sheetRows = [];
    project.orders.forEach(function (o) {
      var rows = filterRows(state.data.materials[o.orderNo] || [], f);
      rows.forEach(function (r) { sheetRows.push(toSheetRow(r, project, o.orderNo, o)); });
    });
    var safeCode = project.code.replace(/[\\/:*?"<>|]/g, "-");
    exportRowsToExcel(sheetRows, "物料明細_" + safeCode + ".xlsx");
  }

  // ---------- 標籤:系統選取 / 手動設置,下載 Excel(下載位置由每位使用者自己設定) ----------

  var LABEL_COLS = [
    { k: "projCode", t: "專案代號", w: 14 }, { k: "projName", t: "專案名稱", w: 24 }, { k: "orderNo", t: "製令單號", w: 14 },
    { k: "assy", t: "Ass'y", w: 14 }, { k: "code", t: "料號", w: 14 }, { k: "name", t: "品名", w: 22 },
    { k: "spec", t: "規格", w: 36 }, { k: "qty", t: "數量", w: 8 }, { k: "note", t: "備註", w: 16 }, { k: "date", t: "列印日期", w: 12 }
  ];
  var LABEL_FILTERS = ["projCode", "projName", "orderNo", "prodCode", "assy"];   // 表格上方的下拉篩選欄位
  var LABEL_FILTER_NAMES = { projCode: "專案代號", projName: "專案名稱", orderNo: "製令單號", prodCode: "產品品號", assy: "Ass'y" };
  var LABEL_MAX_SHOW = 500;      // 一次最多列出的筆數(太多會拖慢手機)
  var labelSel = null;           // 半自動選取頁:篩選、勾選、改過的數量/備註(換頁回來還在)
  var labelManual = null;        // 手動設置頁的各列
  var LABEL_DIR_OK = typeof window.showDirectoryPicker === "function";   // 電腦版 Chrome / Edge 才能指定資料夾
  var LABEL_ICONS = {
    select: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="5" height="5" rx="1"/><path d="M4.5 6.5l1 1 1.5-2"/><path d="M11 6.5h10"/><rect x="3" y="14" width="5" height="5" rx="1"/><path d="M4.5 16.5l1 1 1.5-2"/><path d="M11 16.5h10"/></svg>',
    collect: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/><path d="M14 14h3v3h-3zM21 14v.01M21 21v-4M14 21h3"/></svg>',
    manual: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 013 3L7 19l-4 1 1-4z"/></svg>',
    pending: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 9V3h12v6"/><rect x="3" y="9" width="18" height="8" rx="2"/><path d="M7 14h10v7H7z"/><path d="M17.5 12h.01"/></svg>'
  };

  function todayYmd() {
    var d = new Date();
    return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
  }

  // 製令單號只顯示「-」後面那段(例:5101-20261030001 → 20261030001)
  function shortOrderNo(no) {
    no = no || "";
    var i = no.indexOf("-");
    return i > -1 ? no.slice(i + 1) : no;
  }

  // 所有在線製令的物料,一列就是一個標籤候選
  function labelSourceRows() {
    var out = [];
    (state.data.projects || []).forEach(function (p) {
      (p.orders || []).forEach(function (o) {
        (state.data.materials[o.orderNo] || []).forEach(function (r) {
          out.push({
            key: o.orderNo + "|" + r.seq + "|" + r.materialCode,
            projCode: p.code, projName: p.name, orderNo: shortOrderNo(o.orderNo), prodCode: o.productCode || "", assy: o.productName,
            code: r.materialCode, name: r.materialName, spec: r.spec, defQty: r.needQty
          });
        });
      });
    });
    return out;
  }

  // ---- 下載位置:選好的資料夾存在這台電腦瀏覽器的 IndexedDB,依登入帳號分開 ----
  function labelDb() {
    return new Promise(function (resolve, reject) {
      var req = indexedDB.open("wms-label", 1);
      req.onupgradeneeded = function () { req.result.createObjectStore("kv"); };
      req.onsuccess = function () { resolve(req.result); };
      req.onerror = function () { reject(req.error); };
    });
  }

  function labelDirKey() { return "dir:" + ((session && session.email) || ""); }

  function getLabelDir() {
    if (!LABEL_DIR_OK || !window.indexedDB) return Promise.resolve(null);
    return labelDb().then(function (db) {
      return new Promise(function (resolve) {
        var req = db.transaction("kv").objectStore("kv").get(labelDirKey());
        req.onsuccess = function () { resolve(req.result || null); };
        req.onerror = function () { resolve(null); };
      });
    }).catch(function () { return null; });
  }

  function setLabelDir(handle) {
    return labelDb().then(function (db) {
      return new Promise(function (resolve, reject) {
        var tx = db.transaction("kv", "readwrite");
        if (handle) tx.objectStore("kv").put(handle, labelDirKey());
        else tx.objectStore("kv").delete(labelDirKey());
        tx.oncomplete = function () { resolve(); };
        tx.onerror = function () { reject(tx.error); };
      });
    });
  }

  // 工作表「單頭資料」:A 欄流水號(8 碼數字 = 月日 4 碼 + 當天流水號 4 碼,例 11190001),B~K 欄為標籤欄位。
  // 流水號由伺服器發號:全公司共用、當天接續往下編,隔天從 0001 起(Apps Script label_serial mode=md4)。
  var LABEL_FILE_SYSTEM = "export.xlsx";        // 半自動 / 自動選取:固定檔名,資料夾裡已有就直接覆蓋
  var LABEL_FILE_MANUAL = "export-自填.xlsx";   // 手動設置
  var labelMd = "";   // 這次發號的月日(4 碼),由伺服器決定(台北時間)
  function labelSerial8(n) { return labelMd + ("000" + n).slice(-4); }   // 例 1119 + 0001 = 11190001
  function labelWorkbook(rows, start) {
    var aoa = [["流水號"].concat(LABEL_COLS.map(function (c) { return c.t; }))].concat(rows.map(function (r, i) {
      var sn = labelSerial8(start + i);   // 文字格式,Excel 會保留前面的 0
      return [sn].concat(LABEL_COLS.map(function (c) { return r[c.k] === null || r[c.k] === undefined ? "" : r[c.k]; }));
    }));
    var ws = XLSX.utils.aoa_to_sheet(aoa);   // 字串欄位(製令單號等)保持文字,不會變成數字
    // 空白欄位寫成一個空格:實測有些電腦的 BarTender 讀到空白(空字串或沒有儲存格)就失敗,補上內容才能列印;空格印出來看不到
    Object.keys(ws).forEach(function (a) { if (a[0] !== "!" && ws[a].v === "") { ws[a].v = " "; ws[a].w = " "; } });
    ws["!cols"] = [{ wch: 12 }].concat(LABEL_COLS.map(function (c) { return { wch: c.w }; }));
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "單頭資料");
    return wb;
  }

  // 下載前先列出要下載的標籤,顯示檔名與存放位置(依每個人自己的設定),按「確認」才領流水號並下載
  // onDone(實際下載的列):預覽裡可以刪掉不要的列,呼叫端要用這份清單(而不是原本傳進來的)記錄已下載 / 清除勾選
  function confirmLabelDownload(rows, name, onDone) {
    if (!rows.length) return;
    var cur = rows.slice();   // 預覽裡刪除只影響這次下載
    var cols = [["projCode", "專案代號"], ["orderNo", "製令單號"], ["assy", "Ass'y"], ["code", "料號"], ["name", "品名"], ["spec", "規格"], ["qty", "數量"], ["note", "備註"]];
    var modal = el(
      '<div class="modal-backdrop">' +
        '<div class="modal modal-wide lbl-confirm" role="dialog" aria-modal="true" aria-labelledby="lblc-title">' +
          '<h2 id="lblc-title">確認下載標籤</h2>' +
          '<p class="rcv-intro">共 <b id="lblc-n">' + cur.length + '</b> 筆 · 檔名 <b>' + esc(name) + '</b> · 存到 <b id="lblc-dir">讀取中…</b></p>' +
          '<div class="lbl-confirm-list"><table class="lbl-table lbl-confirm-table"><thead><tr class="lbl-titles"><th>#</th>' +
            cols.map(function (c) { return '<th class="c-' + c[0] + '">' + esc(c[1]) + '</th>'; }).join("") + '<th class="c-del">刪除</th></tr></thead>' +
            '<tbody id="lblc-body"></tbody></table></div>' +
          '<p class="modal-msg">按「確認」後會取得流水號(月日 4 碼 + 當天流水號 4 碼,全公司接續編號)並下載 Excel。</p>' +
          '<div class="modal-actions">' +
            '<button type="button" class="btn btn-secondary" id="lblc-cancel">取消</button>' +
            '<button type="button" class="btn" id="lblc-ok">確認下載</button>' +
          '</div>' +
        '</div>' +
      '</div>'
    );
    document.body.appendChild(modal);
    function renderPreview() {
      modal.querySelector("#lblc-body").innerHTML = cur.length ? cur.map(function (r, i) {
        return '<tr><td class="c-chk" data-k="#">' + (i + 1) + '</td>' + cols.map(function (c) {
          return '<td class="c-' + c[0] + '" data-k="' + esc(c[1]) + '">' + esc(r[c[0]]) + '</td>';
        }).join("") +
        '<td class="c-del" data-k="刪除"><button type="button" class="lp-del lblc-del" data-i="' + i + '" title="這次不下載這一列" aria-label="刪除">' +
          '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg></button></td></tr>';
      }).join("") : '<tr><td colspan="' + (cols.length + 2) + '" class="lbl-empty">已全部刪除,沒有要下載的標籤</td></tr>';
      modal.querySelector("#lblc-n").textContent = cur.length;
      modal.querySelector("#lblc-ok").disabled = !cur.length;
    }
    renderPreview();
    modal.querySelector("#lblc-body").addEventListener("click", function (e) {
      var b = e.target.closest(".lblc-del");
      if (!b) return;
      cur.splice(Number(b.getAttribute("data-i")), 1);
      renderPreview();
    });
    function close() {
      document.removeEventListener("keydown", onKey);
      if (modal.parentNode) modal.parentNode.removeChild(modal);
    }
    function onKey(e) { if (e.key === "Escape") close(); }
    document.addEventListener("keydown", onKey);
    modal.querySelector("#lblc-cancel").addEventListener("click", close);
    modal.addEventListener("click", function (e) { if (e.target === modal) close(); });
    var dirHandle = null, dirLoaded = false;
    getLabelDir().then(function (dir) {
      dirHandle = dir; dirLoaded = true;
      var d = modal.querySelector("#lblc-dir");
      if (d) d.textContent = dir ? "「" + dir.name + "」資料夾(你的設定)" : "瀏覽器預設的「下載」資料夾(尚未設定下載位置)";
    });
    modal.querySelector("#lblc-ok").addEventListener("click", function () {
      if (!cur.length) return;
      close();
      // 資料夾寫入權限一定要在按鍵的「當下」同步詢問(瀏覽器重開後權限會變成「詢問」,
      // 若先做完其他非同步動作才問,瀏覽器會拒絕,檔案就只能改存到「下載」資料夾)
      var pre = null;
      if (dirLoaded) {
        pre = { dir: dirHandle, perm: null };
        if (dirHandle) {
          try { pre.perm = dirHandle.requestPermission({ mode: "readwrite" }); }
          catch (e) { pre.perm = Promise.reject(e); }
        }
      }
      var final = cur.slice();
      saveLabelExcel(final, name, typeof onDone === "function" ? function () { onDone(final); } : null, pre);
    });
  }

  // 只有「自動選取」頁的下載會把「料號|製令單號」記成已下載(全公司共用,伺服器保留 180 天);半自動選取、手動設置不記
  function labelDlKey(code, orderNo) { return String(code || "").trim() + "|" + shortOrderNo(String(orderNo || "").trim()); }
  function markLabelDownloaded(rows) {
    var seen = {}, keys = [];
    rows.forEach(function (r) {
      if (!r.code || !r.orderNo) return;
      var k = labelDlKey(r.code, r.orderNo);
      if (!seen[k]) { seen[k] = 1; keys.push(k); }
    });
    if (!keys.length) return;
    api("label_dl_mark", { keys: keys }).then(function (res) {
      if (!res.ok) throw new Error(res.error || "");
    }).catch(function (err) {
      window.alert("標籤已下載,但「已下載」紀錄沒有存成功(" + ((err && err.message) || err) + "),自動選取可能會再列出這些物料。");
    });
  }

  var labelSaving = false;
  // 先確認資料夾權限(要在按鍵當下詢問),再向伺服器領流水號,最後寫檔:
  // 有設定資料夾就直接寫進去(同名檔案直接覆蓋);沒設定、不支援或沒給權限,就用瀏覽器一般下載
  // 等待超過 ms 毫秒就當作失敗(瀏覽器權限詢問或網路沒有回應時,不讓下載卡住)
  function withTimeout(p, ms, msg) {
    return new Promise(function (resolve, reject) {
      var t = setTimeout(function () { reject(new Error(msg)); }, ms);
      Promise.resolve(p).then(function (v) { clearTimeout(t); resolve(v); }, function (e) { clearTimeout(t); reject(e); });
    });
  }
  var labelSavingAt = 0;
  function saveLabelExcel(rows, name, onDone, pre, buildWb) {
    // 上一次下載還在處理:提示而不是默默忽略;超過 60 秒視為卡住,允許重新下載
    if (labelSaving && Date.now() - labelSavingAt < 60000) { showToast("上一次的標籤下載還在處理中,請稍候"); return Promise.resolve(); }
    labelSaving = true; labelSavingAt = Date.now();
    var dir = null, note = "", dirName = "";
    var getDir = pre ? Promise.resolve(pre.dir) : getLabelDir();
    return getDir.then(function (d) {
      if (!d) return;
      dirName = d.name;
      var opts = { mode: "readwrite" };
      var perm = pre && pre.perm ? pre.perm
        : Promise.resolve(d.queryPermission ? d.queryPermission(opts) : "granted")
            .then(function (p) { return p === "granted" ? p : d.requestPermission(opts); });
      return withTimeout(perm, 30000, "等待資料夾寫入權限逾時").then(function (p) {
          if (p === "granted") dir = d; else note = "沒有允許網站寫入「" + d.name + "」資料夾(瀏覽器詢問時請按「允許」,可選「每次造訪都允許」)";
        })
        .catch(function (e) { note = "「" + d.name + "」資料夾無法使用(" + ((e && e.message) || e) + "),請到標籤頁重新設定下載位置"; });
    }).then(function () {
      if (buildWb) return null;
      return withTimeout(api("label_serial", { count: rows.length, mode: "md4" }), 30000, "伺服器 30 秒沒有回應").catch(function (err) {
        throw new Error("無法取得流水號(" + err.message + ")");
      });
    }).then(function (res) {
      var wb, range = "";
      if (buildWb) {
        wb = buildWb(rows);
      } else {
        if (!res.ok) throw new Error(res.error || "無法取得流水號");
        if (!res.start || !res.md) throw new Error("伺服器尚未更新流水號功能,請聯絡管理者");
        labelMd = res.md;
        wb = labelWorkbook(rows, res.start);
        range = "(流水號 " + labelSerial8(res.start) + (rows.length > 1 ? " ~ " + labelSerial8(res.end) : "") + ")";
      }
      function browserDownload() { XLSX.writeFile(wb, name, XLSX_OPTS); return "瀏覽器的「下載」資料夾"; }
      var saved;
      if (!dir) {
        saved = Promise.resolve(browserDownload());
      } else {
        var data = XLSX.write(wb, Object.assign({ bookType: "xlsx", type: "array" }, XLSX_OPTS));
        saved = withTimeout(dir.getFileHandle(name, { create: true })
          .then(function (fh) { return fh.createWritable(); })
          .then(function (w) { return w.write(new Blob([data])).then(function () { return w.close(); }); })
          .then(function () { return "「" + dir.name + "」資料夾"; }), 30000, "寫入資料夾逾時")
          .catch(function (e) {
            var en = (e && e.name) || "";
            note = (en === "NoModificationAllowedError" || en === "InvalidModificationError" || en === "InvalidStateError")
              ? "「" + dir.name + "」裡的 " + name + " 正被其他程式開啟(BarTender 或 Excel),無法覆蓋;請關閉該檔案後再下載一次"
              : "寫入「" + dir.name + "」失敗(" + ((e && e.message) || en || e) + ")";
            return browserDownload();
          });
      }
      return saved.then(function (where) {
        if (note) {   // 沒存到指定資料夾:用對話框明確告知原因(提示訊息一閃而過容易沒看到)
          window.alert("標籤已下載 " + rows.length + " 筆" + range + ",但沒有存到你設定的「" + dirName + "」資料夾,改存到" + where + "。\n\n原因:" + note);
        } else {
          showToast("已下載 " + rows.length + " 筆標籤" + range + ":" + name + ",存到" + where);
        }
        if (typeof onDone === "function") onDone();   // 例如半自動選取:下載完成後自動清除勾選
      });
    }).catch(function (err) {
      window.alert("下載失敗:" + ((err && err.message) || err));
    }).then(function () { labelSaving = false; });
  }

  // ---- 自動選取(待列印清單):指定日期(今天 / 區間)已確認的進貨單物料 ∩ 在線製令的物料,已下載過的自動剔除 ----
  // 進貨資料由公司電腦即時查 ERP(erpq 種類 lbr);「已下載」紀錄存在 Apps Script(label_dl_check / label_dl_mark),全公司共用
  var labelPend = null;
  function ymdCompact(s) { return String(s || "").replace(/[^0-9]/g, ""); }
  function ymdDash(s) { s = ymdCompact(s); return s.length === 8 ? s.slice(0, 4) + "-" + s.slice(4, 6) + "-" + s.slice(6) : s; }

  // 進貨單身 → 標籤列:同專案代號的在線製令有這個料號才列出(進貨沒有專案代號時,任何在線製令有就列出)
  // 標籤是依「製令的物料」列印(使用者指定 2026-11-26):進貨的料號在幾張在線製令裡有需求,就列幾列(每張製令一列),
  // 數量預設 = 該製令這個料號的需求數量(需領用量;同一張製令同料號有多行就加總),不是進貨的驗收數量。
  // 同一料號 + 同一張製令只列一次(同一天有好幾張進貨單也不會重複出標籤),進貨單號合併顯示。
  function pendBuild(res) {
    var cols = res.cols || [], idx = {};
    cols.forEach(function (c, i) { idx[c] = i; });
    var get = function (row, c) { return idx[c] === undefined ? "" : (row[idx[c]] || ""); };
    var byCode = {};
    labelSourceRows().forEach(function (r) { (byCode[r.code] = byCode[r.code] || []).push(r); });
    var out = [], seen = {}, skipped = 0, rcv = {}, stock = {};
    (res.rows || []).forEach(function (row) {
      var code = get(row, "品號"), proj = get(row, "專案代號"), cands = byCode[code] || [];
      var ms = proj ? cands.filter(function (r) { return r.projCode === proj; }) : cands;
      if (!ms.length) { skipped++; return; }
      var doc = get(row, "進貨單");
      var rc = rcv[code] || (rcv[code] = { qty: 0, keys: {} });   // 這個料號這段期間的進貨驗收數量(每筆進貨單身算一次)
      if (!rc.keys[get(row, "key")]) { rc.keys[get(row, "key")] = 1; rc.qty += Number(get(row, "驗收數量")) || 0; }
      var st = get(row, "庫存");
      if (st !== "" && stock[code] === undefined) stock[code] = Number(st);
      ms.forEach(function (m) {
        var k = labelDlKey(code, m.orderNo), ex = seen[k];
        if (ex) {
          if (!ex._src[m.key]) { ex._src[m.key] = 1; ex.defQty += Number(m.defQty) || 0; }   // 同製令同料號的另一行物料
          if (doc && ex._docs.indexOf(doc) < 0) { ex._docs.push(doc); ex.rcvDoc = ex._docs.join("、"); }
          return;
        }
        var src = {}; src[m.key] = 1;
        seen[k] = {
          key: k, rcvDate: ymdDash(get(row, "進貨日期")), rcvDoc: doc, vendor: get(row, "廠商"),
          projCode: m.projCode, projName: m.projName, orderNo: m.orderNo, prodCode: m.prodCode, assy: m.assy,
          code: code, name: get(row, "品名") || m.name, spec: get(row, "規格") || m.spec, defQty: Number(m.defQty) || 0,
          _src: src, _docs: doc ? [doc] : []
        };
        out.push(seen[k]);
      });
    });
    out.forEach(function (r) { r.defQty = Math.round(r.defQty * 10000) / 10000; delete r._src; delete r._docs; });   // 加總後去掉浮點誤差
    // 多張製令的需求合計超過進貨數量時,看庫存夠不夠(使用者指定 2026-11-26:例如進貨 100、需求 120,庫存原本有 20 就夠)。
    // 可用量 = max(目前庫存, 進貨數量):ERP 的庫存已含確認過的進貨;若進貨後已被領走、庫存比進貨少,至少還有這次進貨的量。
    // 夠就照各製令需求;不夠才依製令單號先後分配可用量,標示「需求 / 分配」讓人核對。
    var short = 0, byPart = {};
    out.forEach(function (r) { (byPart[r.code] = byPart[r.code] || []).push(r); });
    Object.keys(byPart).forEach(function (code) {
      var list = byPart[code], need = 0;
      list.forEach(function (r) { r.stock = stock[code]; r.rcvQty = rcv[code] ? rcv[code].qty : 0; need += r.defQty; });
      if (stock[code] === undefined || isNaN(stock[code])) return;   // 舊版查詢沒有庫存欄:不分配
      var avail = Math.max(stock[code], rcv[code] ? rcv[code].qty : 0);
      if (need <= avail + 1e-9) return;
      var left = avail;
      list.slice().sort(function (x, y) { return String(x.orderNo).localeCompare(String(y.orderNo)); }).forEach(function (r) {
        var give = Math.max(0, Math.min(r.defQty, left));
        if (give < r.defQty - 1e-9) { r.needQty = r.defQty; r.short = true; short++; }   // 只有分不到足額的製令才標示
        r.defQty = Math.round(give * 10000) / 10000;
        left -= give;
      });
    });
    return { rows: out, skipped: skipped, short: short };
  }

  function renderLabelPending(app) {
    if (!labelPend) labelPend = { from: "", to: "", rows: [], qty: {}, note: {}, info: "", busy: false, asked: false };
    var P = labelPend, today = todayYmd();
    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/label">標籤</a> / 自動選取</div>' +
      '<h1 class="page-title page-title-row"><span>自動選取</span>' +
        '<button type="button" class="btn btn-sm" id="lp-dl" disabled>下載 Excel</button></h1>' +
      '<div class="toolbar lp-toolbar">' +
        '<button type="button" class="btn btn-sm" id="lp-today">今天</button>' +
        '<div class="lp-range-wrap"><input type="text" id="lp-range" class="lp-range" readonly placeholder="點這裡選擇日期區間" ' +
          'value="' + esc(P.from ? (P.from === P.to ? P.from : P.from + " ~ " + P.to) : "") + '" aria-label="日期區間" />' +
          '<div class="lp-cal" id="lp-cal" hidden></div></div>' +
        '<button type="button" class="btn btn-sm btn-secondary" id="lp-ok">確認</button>' +
        '<button type="button" class="btn btn-sm btn-secondary" id="lp-clear" title="清除日期區間與查詢結果(改過的數量、備註一起清掉)">清除</button>' +
      '</div>' +
      '<p class="lp-note">列出期間內已確認的進貨單物料,只列在線製令裡有的料號;在這一頁下載過的(同料號 + 製令單號)會自動剔除。同一料號有幾張製令需要就列幾列,數量預設為該製令的需求數量(需領用量);需求合計超過進貨+庫存時依製令先後分配,紅字為原需求。數量可修改,也可刪除不印的列。</p>' +
      '<div class="lbl-countrow"><p class="result-count" id="lp-count"></p></div>' +
      '<div class="lbl-wrap"><table class="lbl-table lp-table"><thead><tr class="lbl-titles">' +
        '<th class="c-rcvDate">進貨日期</th><th class="c-rcvDoc">進貨單</th><th class="c-vendor">廠商</th>' +
        '<th class="c-projCode">專案代號</th><th class="c-projName">專案名稱</th><th class="c-orderNo">製令單號</th>' +
        '<th class="c-prodCode">產品品號</th><th class="c-assy">Ass\'y</th><th class="c-code">料號</th><th class="c-name">品名</th>' +
        '<th class="c-spec">規格</th><th class="c-stock">庫存</th><th class="c-qty">數量</th><th class="c-note">備註</th><th class="c-del">刪除</th>' +
      '</tr></thead><tbody id="lp-body"></tbody></table></div>';

    function alive() { return document.getElementById("lp-body"); }
    function renderBody() {
      var b = document.getElementById("lp-body");
      if (!b) return;
      b.innerHTML = P.rows.length ? P.rows.map(function (r, i) {
        var qty = P.qty[r.key] !== undefined ? P.qty[r.key] : r.defQty;
        return '<tr data-i="' + i + '">' +
          '<td class="c-rcvDate" data-k="進貨日期">' + esc(r.rcvDate) + '</td>' +
          '<td class="c-rcvDoc" data-k="進貨單">' + esc(r.rcvDoc) + '</td>' +
          '<td class="c-vendor" data-k="廠商">' + esc(r.vendor) + '</td>' +
          '<td class="c-projCode" data-k="專案代號">' + esc(r.projCode) + '</td>' +
          '<td class="c-projName" data-k="專案名稱">' + esc(r.projName) + '</td>' +
          '<td class="c-orderNo" data-k="製令單號">' + esc(r.orderNo) + '</td>' +
          '<td class="c-prodCode" data-k="產品品號">' + esc(r.prodCode) + '</td>' +
          '<td class="c-assy" data-k="Ass&#39;y">' + esc(r.assy) + '</td>' +
          '<td class="c-code" data-k="料號">' + esc(r.code) + '</td>' +
          '<td class="c-name" data-k="品名">' + esc(r.name) + '</td>' +
          '<td class="c-spec" data-k="規格">' + esc(r.spec).replace(/_/g, "_<wbr>") + '</td>' +
          '<td class="c-stock" data-k="庫存">' + esc(r.stock === undefined ? "" : r.stock) + '</td>' +
          '<td class="c-qty" data-k="數量"><input type="number" class="lp-qty' + (r.short ? ' lp-qty-short' : '') + '" inputmode="decimal" min="0" step="any" value="' + esc(qty) + '" aria-label="數量"' +
            (r.short ? ' title="這張製令需求 ' + esc(r.needQty) + ',進貨 ' + esc(r.rcvQty) + '、庫存 ' + esc(r.stock) + ' 不夠所有製令,依製令先後分配到 ' + esc(r.defQty) + '"' : '') + ' />' +
            (r.short ? '<span class="lp-short">需求 ' + esc(r.needQty) + '</span>' : '') + '</td>' +
          '<td class="c-pnote" data-k="備註"><input type="text" class="lp-note-in" maxlength="60" value="' + esc(P.note[r.key] || "") + '" aria-label="備註" /></td>' +
          '<td class="c-del" data-k="刪除"><button type="button" class="lp-del" title="從清單刪除這一列(不會記成已下載)" aria-label="刪除">' +
            '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg></button></td>' +
        '</tr>';
      }).join("") : '<tr><td colspan="15" class="lbl-empty">' + (P.busy ? "查詢中…" : P.asked ? "這段期間沒有要列印的進貨物料" : "請按「今天」,或選擇日期區間後按「確認」") + '</td></tr>';
      var c = document.getElementById("lp-count");
      if (c) c.textContent = (P.busy ? "查詢中(公司電腦查 ERP,約 10~30 秒)…" : (P.asked ? "共 " + P.rows.length + " 筆" : "")) + (P.info ? " · " + P.info : "");
      var dl = document.getElementById("lp-dl");
      if (dl) { dl.textContent = "下載 Excel" + (P.rows.length ? "(" + P.rows.length + ")" : ""); dl.disabled = !P.rows.length || P.busy; }
      ["lp-today", "lp-ok", "lp-clear"].forEach(function (id) { var x = document.getElementById(id); if (x) x.disabled = P.busy; });
    }
    renderBody();

    // 查詢:送到中繼 → 公司電腦用 SQL 查 → 每 3 秒問一次結果 → 比對在線製令、剔除已下載
    function run(from, to) {
      if (P.busy) return;
      P.from = from; P.to = to; P.busy = true; P.asked = true; P.rows = []; P.info = "";
      var rg = document.getElementById("lp-range");
      if (rg) rg.value = from === to ? from : from + " ~ " + to;
      renderBody();
      api("erpq_request", { kind: "lbr", cond: { prod: ymdCompact(from), op_prod: ">=", proj: ymdCompact(to), op_proj: "<=" } }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "送出失敗");
        return new Promise(function (resolve, reject) {
          var tries = 0;
          (function poll() {
            if (!alive()) { reject(new Error("")); return; }
            api("erpq_get", { id: res.request.id }).then(function (g) {
              var r = g && g.request;
              if (r && r.state === "done") resolve(r.result || { cols: [], rows: [] });
              else if (r && r.state === "error") reject(new Error(r.msg || "查詢失敗"));
              else if (++tries > 100) reject(new Error("公司電腦沒有回應,請稍後再試"));
              else setTimeout(poll, 3000);
            }).catch(function () { if (++tries > 100) reject(new Error("連線失敗")); else setTimeout(poll, 5000); });
          })();
        });
      }).then(function (result) {
        var built = pendBuild(result);
        var keys = built.rows.map(function (r) { return labelDlKey(r.code, r.orderNo); });
        return (keys.length ? api("label_dl_check", { keys: keys }) : Promise.resolve({ ok: true, done: [] })).then(function (ck) {
          if (!ck.ok) throw new Error(ck.error || "無法讀取下載紀錄");
          var done = {};
          (ck.done || []).forEach(function (k) { done[k] = 1; });
          P.rows = built.rows.filter(function (r) { return !done[labelDlKey(r.code, r.orderNo)]; });
          var nDone = built.rows.length - P.rows.length;
          P.info = [nDone ? "已下載過 " + nDone + " 筆已剔除" : "", built.skipped ? "不在在線製令的進貨物料 " + built.skipped + " 筆未列出" : "",
                    built.short ? built.short + " 筆需求超過進貨+庫存,已依庫存分配(紅字為原需求)" : ""].filter(Boolean).join(" · ");
        });
      }).catch(function (err) {
        if (err && err.message) window.alert("查詢失敗:" + err.message);
      }).then(function () { P.busy = false; renderBody(); });
    }

    document.getElementById("lp-today").addEventListener("click", function () { closeCal(); run(today, today); });
    document.getElementById("lp-ok").addEventListener("click", function () {
      closeCal();
      if (!calFrom) { window.alert("請先點日期區間欄位選擇日期"); return; }
      run(calFrom, calTo || calFrom);
    });
    // 清除:日期區間、查詢結果、改過的數量 / 備註全部清掉,回到剛進來的樣子(不影響已下載紀錄)
    document.getElementById("lp-clear").addEventListener("click", function () {
      if (P.busy) return;
      closeCal();
      P.from = ""; P.to = ""; P.rows = []; P.qty = {}; P.note = {}; P.info = ""; P.asked = false;
      calFrom = ""; calTo = "";
      rng.value = "";
      renderBody();
    });

    // ---- 日期區間日曆:第一下選起日、第二下選迄日 ----
    var calFrom = P.from, calTo = P.to, calMonth = null;
    var cal = document.getElementById("lp-cal"), rng = document.getElementById("lp-range");
    function closeCal() { cal.hidden = true; }
    function drawCal() {
      var d = calMonth, y = d.getFullYear(), m = d.getMonth();
      var first = new Date(y, m, 1).getDay(), days = new Date(y, m + 1, 0).getDate();
      var h = '<div class="lp-cal-head"><button type="button" data-nav="-1" aria-label="上個月">‹</button><b>' + y + ' 年 ' + (m + 1) + ' 月</b>' +
        '<button type="button" data-nav="1" aria-label="下個月">›</button></div><div class="lp-cal-grid">' +
        ["日", "一", "二", "三", "四", "五", "六"].map(function (w) { return '<span class="w">' + w + '</span>'; }).join("");
      for (var i = 0; i < first; i++) h += '<span></span>';
      for (var dd = 1; dd <= days; dd++) {
        var s = y + "-" + pad2(m + 1) + "-" + pad2(dd), cls = [];
        if (s === today) cls.push("t");
        if (calFrom && s === calFrom || calTo && s === calTo) cls.push("sel");
        else if (calFrom && calTo && s > calFrom && s < calTo) cls.push("in");
        h += '<button type="button" data-d="' + s + '" class="' + cls.join(" ") + '">' + dd + '</button>';
      }
      h += '</div><div class="lp-cal-foot"><span>' + (calFrom ? calFrom + (calTo && calTo !== calFrom ? " ~ " + calTo : " ~ (請點迄日)") : "請點起日") + '</span>' +
        '<button type="button" class="btn btn-sm btn-secondary" data-act="clear">清除</button><button type="button" class="btn btn-sm" data-act="done">完成</button></div>';
      cal.innerHTML = h;
    }
    rng.addEventListener("click", function () {
      if (!cal.hidden) { closeCal(); return; }
      var base = calFrom || today;
      calMonth = new Date(Number(base.slice(0, 4)), Number(base.slice(5, 7)) - 1, 1);
      cal.hidden = false;
      drawCal();
    });
    cal.addEventListener("click", function (e) {
      var b = e.target.closest("button");
      if (!b) return;
      e.stopPropagation();
      if (b.dataset.nav) { calMonth = new Date(calMonth.getFullYear(), calMonth.getMonth() + Number(b.dataset.nav), 1); drawCal(); return; }
      if (b.dataset.d) {
        var s = b.dataset.d;
        if (!calFrom || calTo) { calFrom = s; calTo = ""; }
        else if (s < calFrom) { calTo = calFrom; calFrom = s; }
        else calTo = s;
        rng.value = calFrom + (calTo && calTo !== calFrom ? " ~ " + calTo : "");
        drawCal();
        return;
      }
      if (b.dataset.act === "clear") { calFrom = ""; calTo = ""; rng.value = ""; drawCal(); return; }
      if (b.dataset.act === "done") { if (calFrom && !calTo) calTo = calFrom; closeCal(); }
    });
    document.addEventListener("click", function onDoc(e) {
      if (!document.getElementById("lp-cal")) { document.removeEventListener("click", onDoc); return; }
      if (!cal.hidden && !e.target.closest(".lp-range-wrap")) closeCal();
    });

    // ---- 清單:改數量 / 備註、刪除 ----
    var body = document.getElementById("lp-body");
    body.addEventListener("input", function (e) {
      var tr = e.target.closest("tr[data-i]");
      if (!tr) return;
      var r = P.rows[Number(tr.dataset.i)];
      if (e.target.classList.contains("lp-qty")) P.qty[r.key] = e.target.value;
      if (e.target.classList.contains("lp-note-in")) P.note[r.key] = e.target.value;
    });
    body.addEventListener("click", function (e) {
      var b = e.target.closest(".lp-del");
      if (!b) return;
      var i = Number(b.closest("tr").dataset.i);
      P.rows.splice(i, 1);
      renderBody();
    });

    // ---- 下載:檔名、存放位置、流水號同「半自動選取」;下載完成後記成已下載並從清單移除 ----
    document.getElementById("lp-dl").addEventListener("click", function () {
      var rows = P.rows.map(function (r) {
        var q = P.qty[r.key] !== undefined ? P.qty[r.key] : r.defQty;
        return { key: r.key, projCode: r.projCode, projName: r.projName, orderNo: r.orderNo, assy: r.assy, code: r.code, name: r.name,
                 spec: r.spec, qty: q === "" ? "" : Number(q), note: P.note[r.key] || "", date: todayYmd() };
      }).filter(function (r) { return r.qty !== 0; });
      if (!rows.length) { window.alert("沒有要下載的項目(數量為 0 的列不會下載)"); return; }
      confirmLabelDownload(rows, LABEL_FILE_SYSTEM, function (done) {
        markLabelDownloaded(done);   // 只記實際下載的(預覽裡刪掉的不算):料號 + 製令單號 記成已下載,之後查詢不再列出
        var gone = {};
        done.forEach(function (r) { gone[labelDlKey(r.code, r.orderNo)] = 1; });   // 同料號 + 製令的列一起移除
        P.rows = P.rows.filter(function (r) { return !gone[labelDlKey(r.code, r.orderNo)]; });
        if (alive()) renderBody();
      });
    });
  }

  // ---------- 物流事項 ----------
  // 資料存在後端(雲端硬碟 JSON):追蹤一覽表 = 狀態「運送中」;結案只把狀態改成「已送達」,紀錄不刪除,可在「查詢所有運送紀錄」找到
  function renderLogi(app) {
    var all = [], gen = (renderLogi.gen = (renderLogi.gen || 0) + 1);
    function alive() { return renderLogi.gen === gen && !!document.getElementById("logi-open"); }
    var COLS = ["日期", "專案代號", "物流公司", "物流單號", "收件人", "運送物品", "狀態"];
    function itemsHtml(r) {
      return '<div class="logi-items"><b>料號</b><b>物品</b><b>數量</b>' + (r.items || []).map(function (it) {
        return '<span>' + esc(it.code) + '</span><span>' + esc(it.name) + '</span><span>' + esc(it.qty) + '</span>';
      }).join("") + '</div>';
    }
    function rowHtml(r, withClose) {
      var vals = [r.date, r.proj, r.carrier, r.trackNo, r.recipient, null, r.status];
      var cells = vals.map(function (v, i) {
        return '<div class="logi-c" data-label="' + COLS[i] + '">' + (v === null ? itemsHtml(r) : esc(v)) + '</div>';
      }).join("");
      var last = withClose
        ? '<button type="button" class="btn btn-sm btn-secondary logi-edit" data-id="' + esc(r.id) + '">編輯</button>' +
          '<button type="button" class="btn btn-sm logi-close" data-id="' + esc(r.id) + '">結案</button>' +
          (can("logi_del") ? '<button type="button" class="btn btn-sm btn-secondary logi-del" data-id="' + esc(r.id) + '">刪除</button>' : '')
        : (r.closedTs ? '<span class="logi-done">' + esc(new Date(r.closedTs).toLocaleDateString("zh-TW")) + (r.status === "已刪除" ? ' 刪除' : ' 結案') + '</span>' : '');
      return '<div class="logi-row' + (r.status === "已送達" ? ' is-done' : '') + '">' + cells + '<div class="logi-c logi-act">' + last + '</div></div>';
    }
    function headHtml() {
      return '<div class="logi-row logi-head">' + COLS.map(function (c) { return '<div class="logi-c">' + c + '</div>'; }).join("") + '<div class="logi-c logi-act"></div></div>';
    }
    function itemRow() {
      return '<div class="logi-item">' +
        '<input type="text" class="logi-in li-name" placeholder="品名" maxlength="80" />' +
        '<input type="text" class="logi-in li-code" placeholder="料號" maxlength="40" />' +
        '<input type="text" class="logi-in li-qty" placeholder="數量" maxlength="12" inputmode="decimal" />' +
        '<button type="button" class="btn btn-sm btn-secondary li-del" title="移除此列" aria-label="移除此列">✕</button></div>';
    }

    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / 物流</div>' +
      '<h1 class="page-title">物流</h1>' +
      '<section class="sign-card logi-card"><h2 class="sign-h">物流事項建立</h2>' +
        '<div class="logi-form">' +
          '<label>日期<input type="date" class="logi-in" id="lg-date" /></label>' +
          '<label>專案代號<input type="text" class="logi-in" id="lg-proj" maxlength="40" /></label>' +
          '<label>物流公司<span class="logi-carrier"><input type="text" class="logi-in" id="lg-carrier" maxlength="40" autocomplete="off" />' +
            '<button type="button" class="btn btn-sm btn-secondary" id="lg-carrier-dd" title="選擇物流公司" aria-label="展開物流公司選單">▼</button>' +
            '<button type="button" class="btn btn-sm btn-secondary" id="lg-carrier-edit" title="編輯下拉選單">編輯</button>' +
            '<div class="logi-menu" id="lg-menu" hidden></div></span></label>' +
          '<label>物流單號<input type="text" class="logi-in" id="lg-no" maxlength="60" /></label>' +
          '<label>收件人<input type="text" class="logi-in" id="lg-to" maxlength="40" /></label>' +
        '</div>' +
        '<div class="logi-sub">運送物品</div>' +
        '<div id="lg-items">' + itemRow() + '</div>' +
        '<div class="logi-btns"><button type="button" class="btn btn-sm btn-secondary" id="lg-more">+ 運送物品</button>' +
          '<button type="button" class="btn btn-sm" id="lg-ok">確認</button>' +
          '<button type="button" class="btn btn-sm btn-secondary" id="lg-cancel" hidden>取消編輯</button></div>' +
      '</section>' +
      '<section class="sign-card logi-card"><h2 class="sign-h">物流事項追蹤一覽表 <span class="sign-count" id="logi-count"></span></h2>' +
        '<div class="logi-list" id="logi-open"><div class="empty-state">讀取中…</div></div></section>' +
      '<section class="sign-card logi-card"><h2 class="sign-h">查詢所有運送紀錄</h2>' +
        '<div class="logi-form">' +
          '<label>關鍵字<input type="text" class="logi-in" id="lq-q" placeholder="專案、單號、收件人、品名、料號…" /></label>' +
          '<label>狀態<select class="logi-in" id="lq-st"><option value=""></option><option value="*">全部</option><option>運送中</option><option>已送達</option><option>已刪除</option></select></label>' +
          '<label>日期(起)<input type="date" class="logi-in" id="lq-from" /></label>' +
          '<label>日期(迄)<input type="date" class="logi-in" id="lq-to" /></label>' +
        '</div>' +
        '<div class="logi-btns"><button type="button" class="btn btn-sm btn-secondary" id="lq-xls">匯出 Excel</button></div>' +
        '<div class="logi-list" id="logi-found"></div></section>';

    var $ = function (id) { return document.getElementById(id); };
    $("lg-date").value = todayYmd();
    // 物流公司下拉選單:可直接輸入;「編輯」可增減選項(存在這台裝置的瀏覽器)
    var CARRIER_KEY = "wms_logi_carriers", CARRIER_DEF = ["順豐", "大榮", "再興"];
    function carriers() {
      try { var v = JSON.parse(localStorage.getItem(CARRIER_KEY)); if (Array.isArray(v) && v.length) return v; } catch (e) { /* 用預設 */ }
      return CARRIER_DEF.slice();
    }
    function paintCarriers() {
      $("lg-menu").innerHTML = carriers().map(function (c) { return '<button type="button" class="logi-opt" data-v="' + esc(c) + '">' + esc(c) + '</button>'; }).join("");
    }
    paintCarriers();
    $("lg-carrier-dd").addEventListener("click", function (e) { e.preventDefault(); $("lg-menu").hidden = !$("lg-menu").hidden; });
    $("lg-menu").addEventListener("click", function (e) {
      var o = e.target.closest(".logi-opt");
      if (!o) return;
      $("lg-carrier").value = o.getAttribute("data-v");
      $("lg-menu").hidden = true;
    });
    document.addEventListener("click", function hide(e) {
      if (!alive()) { document.removeEventListener("click", hide); return; }
      if (!e.target.closest(".logi-carrier")) $("lg-menu").hidden = true;
    });
    $("lg-carrier-edit").addEventListener("click", function () {
      var v = window.prompt("編輯物流公司選項(用逗號分隔)。清空按確定可恢復預設。", carriers().join(","));
      if (v === null) return;
      var list = v.split(/[,,、]/).map(function (x) { return x.trim(); }).filter(function (x, i, a) { return x && a.indexOf(x) === i; });
      try { if (list.length) localStorage.setItem(CARRIER_KEY, JSON.stringify(list)); else localStorage.removeItem(CARRIER_KEY); } catch (e) { /* 無法儲存就只有這次有效 */ }
      paintCarriers();
    });

    function paint() {
      var open = all.filter(function (r) { return r.status === "運送中"; });
      $("logi-count").textContent = open.length ? "(" + open.length + ")" : "";
      $("logi-open").innerHTML = open.length ? headHtml() + open.map(function (r) { return rowHtml(r, true); }).join("") : '<div class="empty-state">目前沒有運送中的物流事項</div>';
      search();
    }
    var lastHit = [];
    function search() {
      lastHit = [];
      var q = $("lq-q").value.trim().toLowerCase(), st = $("lq-st").value, f = $("lq-from").value, t = $("lq-to").value;
      if (!q && !st && !f && !t) { $("logi-found").innerHTML = '<div class="empty-state">請輸入或選擇查詢條件(狀態選「全部」可列出所有紀錄)</div>'; return; }   // 預設不顯示任何紀錄
      if (st === "*") st = "";
      var hit = all.filter(function (r) {
        if (st && r.status !== st) return false;
        if (f && r.date < f) return false;
        if (t && r.date > t) return false;
        if (!q) return true;
        var hay = [r.date, r.proj, r.carrier, r.trackNo, r.recipient, r.byName].concat((r.items || []).map(function (i) { return i.name + " " + i.code; })).join(" ").toLowerCase();
        return q.split(/\s+/).every(function (w) { return hay.indexOf(w) !== -1; });
      });
      lastHit = hit;
      $("logi-found").innerHTML = hit.length ? '<div class="logi-n">共 ' + hit.length + ' 筆</div>' + headHtml() + hit.slice(0, 300).map(function (r) { return rowHtml(r, false); }).join("") +
        (hit.length > 300 ? '<div class="logi-n">只顯示最近 300 筆,請縮小條件</div>' : '') : '<div class="empty-state">沒有符合的紀錄</div>';
    }
    function load() {
      return api("logi_list").then(function (res) {
        if (!alive()) return;
        if (!res.ok) throw new Error(res.error || "讀取失敗");
        all = res.list || [];
        paint();
      }).catch(function (err) { if (alive()) $("logi-open").innerHTML = '<div class="empty-state">' + esc(err.message) + '</div>'; });
    }

    // 編輯:把該筆載入上方表單,按「儲存修改」送出;editId 為空 = 新增模式
    var editId = "";
    function resetForm() {
      editId = "";
      ["lg-proj", "lg-carrier", "lg-no", "lg-to"].forEach(function (id) { $(id).value = ""; });
      $("lg-date").value = todayYmd();
      $("lg-items").innerHTML = itemRow();
      $("lg-ok").textContent = "確認";
      $("lg-cancel").hidden = true;
    }
    $("lg-cancel").addEventListener("click", resetForm);
    $("lg-more").addEventListener("click", function () { $("lg-items").insertAdjacentHTML("beforeend", itemRow()); });
    $("lg-items").addEventListener("click", function (e) {
      var b = e.target.closest(".li-del");
      if (!b) return;
      var rows = $("lg-items").querySelectorAll(".logi-item");
      if (rows.length > 1) b.parentNode.remove(); else rows[0].querySelectorAll("input").forEach(function (i) { i.value = ""; });
    });
    $("lg-ok").addEventListener("click", function () {
      var items = [].map.call($("lg-items").querySelectorAll(".logi-item"), function (r) {
        return { name: r.querySelector(".li-name").value.trim(), code: r.querySelector(".li-code").value.trim(), qty: r.querySelector(".li-qty").value.trim() };
      }).filter(function (i) { return i.name || i.code || i.qty; });
      var v = { date: $("lg-date").value, proj: $("lg-proj").value.trim(), carrier: $("lg-carrier").value.trim(), trackNo: $("lg-no").value.trim(), recipient: $("lg-to").value.trim(), items: items };
      if (!v.date) { window.alert("請選擇日期"); return; }
      if (!v.carrier) { window.alert("請填物流公司"); return; }
      if (!items.length) { window.alert("請至少填一項運送物品"); return; }
      var btn = $("lg-ok");
      btn.disabled = true;
      if (editId) v.id = editId;
      api(editId ? "logi_edit" : "logi_add", v).then(function (res) {
        if (!res.ok) throw new Error(res.error || "儲存失敗");
        showToast(editId ? "已儲存修改" : "已新增到追蹤一覽表");
        resetForm();
        return load();
      }).catch(function (err) { window.alert(err.message); }).then(function () { btn.disabled = false; });
    });
    $("logi-open").addEventListener("click", function (e) {
      var ed = e.target.closest(".logi-edit");
      if (ed) {
        var r = all.filter(function (x) { return x.id === ed.getAttribute("data-id"); })[0];
        if (!r) return;
        editId = r.id;
        $("lg-date").value = r.date; $("lg-proj").value = r.proj || ""; $("lg-carrier").value = r.carrier || "";
        $("lg-no").value = r.trackNo || ""; $("lg-to").value = r.recipient || "";
        $("lg-items").innerHTML = "";
        (r.items && r.items.length ? r.items : [{}]).forEach(function (it) {
          $("lg-items").insertAdjacentHTML("beforeend", itemRow());
          var row = $("lg-items").lastElementChild;
          row.querySelector(".li-name").value = it.name || ""; row.querySelector(".li-code").value = it.code || ""; row.querySelector(".li-qty").value = it.qty || "";
        });
        $("lg-ok").textContent = "儲存修改"; $("lg-cancel").hidden = false;
        $("lg-date").scrollIntoView({ behavior: "smooth", block: "center" });
        return;
      }
      var d = e.target.closest(".logi-del");
      if (d) {
        if (!window.confirm("確定刪除這筆物流事項?(會從追蹤一覽表移除,紀錄仍保留在查詢中,狀態為「已刪除」)")) return;
        d.disabled = true;
        api("logi_delete", { id: d.getAttribute("data-id") }).then(function (res) {
          if (!res.ok) throw new Error(res.error || "刪除失敗");
          showToast("已刪除");
          return load();
        }).catch(function (err) { window.alert(err.message); d.disabled = false; });
        return;
      }
      var b = e.target.closest(".logi-close");
      if (!b) return;
      if (!window.confirm("確定結案?狀態會改為「已送達」並從追蹤一覽表移除(紀錄仍可在下方查詢)。")) return;
      b.disabled = true;
      api("logi_close", { id: b.getAttribute("data-id") }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "結案失敗");
        showToast("已結案:已送達");
        return load();
      }).catch(function (err) { window.alert(err.message); b.disabled = false; });
    });
    // 匯出目前查詢結果(全部符合的筆數,不受畫面 300 筆限制);每個運送物品一列,物流事項欄位重複
    $("lq-xls").addEventListener("click", function () {
      if (!lastHit.length) { window.alert("沒有可匯出的查詢結果,請先設定查詢條件"); return; }
      var rows = [];
      lastHit.forEach(function (r) {
        (r.items && r.items.length ? r.items : [{}]).forEach(function (it) {
          rows.push({ "日期": r.date, "專案代號": r.proj || "", "物流公司": r.carrier || "", "物流單號": r.trackNo || "", "收件人": r.recipient || "",
            "品名": it.name || "", "料號": it.code || "", "數量": it.qty || "", "狀態": r.status,
            "建立人": r.byName || "", "結案/刪除日": r.closedTs ? new Date(r.closedTs).toLocaleDateString("zh-TW") : "" });
        });
      });
      var ws = XLSX.utils.json_to_sheet(rows);
      ws["!cols"] = [12, 14, 12, 18, 12, 24, 16, 8, 8, 12, 14].map(function (w) { return { wch: w }; });
      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "運送紀錄");
      var d = new Date();
      XLSX.writeFile(wb, "運送紀錄_" + d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate()) + ".xlsx", XLSX_OPTS);
      showToast("已匯出 " + lastHit.length + " 筆運送紀錄");
    });
    ["lq-q", "lq-st", "lq-from", "lq-to"].forEach(function (id) { $(id).addEventListener("input", search); });
    load();
  }

  // ---------- 集貨:依專案列出製令的 QR code(內容 = 製令單別-單號),標籤頁可下載 Excel ----------
  // QR 編碼器(byte 模式、容錯 M、版本 1~3,最多 42 bytes,固定遮罩 0);回傳 modules[y][x]。自我檢查:scripts\test_qr.js
  function qrMatrix(text) {
    var bytes = Array.prototype.slice.call(new TextEncoder().encode(text));
    var ver = bytes.length <= 14 ? 1 : bytes.length <= 26 ? 2 : 3;
    var nData = [16, 28, 44][ver - 1], nEcc = [10, 16, 26][ver - 1], size = 17 + ver * 4;
    if (bytes.length > 42) throw new Error("QR 內容太長:" + text);

    var bits = [];
    function push(v, n) { while (n--) bits.push((v >>> n) & 1); }
    push(4, 4); push(bytes.length, 8);
    bytes.forEach(function (b) { push(b, 8); });
    push(0, 4);
    while (bits.length % 8) bits.push(0);
    var data = [];
    for (var i = 0; i < bits.length; i += 8) data.push(parseInt(bits.slice(i, i + 8).join(""), 2));
    for (var pad = 236; data.length < nData; pad ^= 236 ^ 17) data.push(pad);

    function mul(x, y) {   // GF(256) 乘法
      var z = 0;
      for (var k = 7; k >= 0; k--) { z = (z << 1) ^ ((z >>> 7) * 0x11D); z ^= ((y >>> k) & 1) * x; }
      return z;
    }
    var div = [], ecc = [], root = 1, j;
    for (j = 0; j < nEcc; j++) { div.push(j === nEcc - 1 ? 1 : 0); ecc.push(0); }
    for (i = 0; i < nEcc; i++) {
      for (j = 0; j < nEcc; j++) div[j] = mul(div[j], root) ^ (j + 1 < nEcc ? div[j + 1] : 0);
      root = mul(root, 2);
    }
    data.forEach(function (b) {
      var f = b ^ ecc.shift();
      ecc.push(0);
      ecc = ecc.map(function (v, k) { return v ^ mul(div[k], f); });
    });

    var m = [], fixed = [];
    for (i = 0; i < size; i++) { m.push(new Array(size).fill(0)); fixed.push(new Array(size).fill(false)); }
    function set(x, y, dark) { if (x >= 0 && y >= 0 && x < size && y < size) { m[y][x] = dark ? 1 : 0; fixed[y][x] = true; } }
    for (i = 0; i < size; i++) { set(6, i, i % 2 === 0); set(i, 6, i % 2 === 0); }   // 時序線
    function square(cx, cy, r, light) {
      for (var dy = -r; dy <= r; dy++) for (var dx = -r; dx <= r; dx++) {
        var d = Math.max(Math.abs(dx), Math.abs(dy));
        set(cx + dx, cy + dy, light.indexOf(d) === -1);
      }
    }
    square(3, 3, 4, [2, 4]); square(size - 4, 3, 4, [2, 4]); square(3, size - 4, 4, [2, 4]);   // 定位圖形
    if (ver > 1) square(size - 7, size - 7, 2, [1]);                                          // 校正圖形
    var fmt = 0x5412;   // 格式資訊:容錯 M + 遮罩 0
    function bit(k) { return (fmt >>> k) & 1; }
    for (i = 0; i <= 5; i++) set(8, i, bit(i));
    set(8, 7, bit(6)); set(8, 8, bit(7)); set(7, 8, bit(8));
    for (i = 9; i < 15; i++) set(14 - i, 8, bit(i));
    for (i = 0; i < 8; i++) set(size - 1 - i, 8, bit(i));
    for (i = 8; i < 15; i++) set(8, size - 15 + i, bit(i));
    set(8, size - 8, 1);

    var all = data.concat(ecc), n = 0;
    for (var right = size - 1; right >= 1; right -= 2) {
      if (right === 6) right = 5;
      for (var v = 0; v < size; v++) for (j = 0; j < 2; j++) {
        var x = right - j, y = ((right + 1) & 2) === 0 ? size - 1 - v : v;
        if (fixed[y][x]) continue;
        var dark = n < all.length * 8 ? (all[n >>> 3] >>> (7 - (n & 7))) & 1 : 0;
        n++;
        m[y][x] = dark ^ ((x + y) % 2 === 0 ? 1 : 0);
      }
    }
    return m;
  }

  function qrSvg(text) {
    var m = qrMatrix(text), d = "";
    m.forEach(function (row, y) { row.forEach(function (v, x) { if (v) d += "M" + (x + 4) + " " + (y + 4) + "h1v1h-1z"; }); });
    var w = m.length + 8;   // 四周各留 4 格白邊
    return '<svg class="pick-qr" viewBox="0 0 ' + w + ' ' + w + '" shape-rendering="crispEdges" role="img" aria-label="QR code ' + esc(text) + '">' +
      '<rect width="' + w + '" height="' + w + '" fill="#fff"/><path d="' + d + '" fill="#000"/></svg>';
  }

  var pickCode = "";   // 集貨頁與集貨標籤頁目前選的專案(換頁回來還在)
  function pickProject() { return (state.data.projects || []).find(function (p) { return p.code === pickCode; }); }
  function pickSelectHtml() {
    return '<div class="toolbar"><select id="pick-proj" aria-label="專案"><option value="">請選擇專案</option>' +
      (state.data.projects || []).map(function (p) {
        return '<option value="' + esc(p.code) + '"' + (p.code === pickCode ? " selected" : "") + '>' + esc(p.code + "  " + p.name) + '</option>';
      }).join("") + '</select></div>';
  }
  function bindPickSelect(redraw) {
    document.getElementById("pick-proj").addEventListener("change", function (e) { pickCode = e.target.value; redraw(); });
  }

  function renderPick(app, orderNo) {
    if (orderNo) { renderPickDetail(app, orderNo); return; }
    var projects = state.data.projects || [];
    var totalOrders = projects.reduce(function (s, p) { return s + p.orders.length; }, 0);
    app.innerHTML = '<div class="breadcrumb"><a href="#/">首頁</a> / 集貨</div>' +
      '<h1 class="page-title">集貨<span class="sub">共 ' + projects.length + ' 個專案 / ' + totalOrders + ' 筆製令</span></h1>' +
      '<p class="result-count" id="pick-msg">讀取已集貨量中…</p>' +
      '<div class="project-list" id="project-list"></div>';
    var list = document.getElementById("project-list"), msg = document.getElementById("pick-msg");
    api("pick_all").then(function (res) {
      if (!res.ok || !res.orders) throw new Error(res.error || "後端尚未更新");
      if (!document.body.contains(list)) return; // 已離開此頁
      msg.remove();
      fillProjectList(list, projects, res.orders);
    }).catch(function (err) {
      msg.textContent = "讀不到已集貨量(" + ((err && err.message) || err) + "),請重新整理再試";
    });
  }

  // 依製令單號找在線製令,回傳 { project, order } 或 null
  function findPickOrder(orderNo) {
    var hit = null;
    (state.data.projects || []).some(function (p) {
      return p.orders.some(function (o) { if (o.orderNo === orderNo) hit = { project: p, order: o }; return !!hit; });
    });
    return hit;
  }

  // 掃描內容裡含有的製令單號(QR 可能連同品號、品名一起印),找不到回傳 ""
  function pickOrderIn(raw) {
    var text = String(raw).toUpperCase(), found = "";
    (state.data.projects || []).some(function (p) {
      return p.orders.some(function (o) {
        if (o.orderNo && text.indexOf(o.orderNo.toUpperCase()) > -1) found = o.orderNo;
        return !!found;
      });
    });
    return found;
  }

  // 狀態:廠商供料 = NA;已集貨量有填且等於需領用量 = 完成;其餘 = 待料
  function pickStatus(r, qty) {
    if (String(r.materialType || "").indexOf("廠商供料") > -1) return "NA";
    return qty !== undefined && qty !== null && qty !== "" && Number(qty) === Number(r.needQty) ? "完成" : "待料";
  }

  function pickKey(r) { return r.seq + "|" + r.materialCode; }

  // 製令的集貨進度:已集貨 / 待集貨 = 明細中「完成」/「待料」的項目數(廠商供料 NA 不算)
  // 逾期 = 待集貨且未到料的項目中,有預交日(yyyy-mm-dd)早於今天的
  function pickProgress(orderNo, qty) {
    var done = 0, pending = 0, overdue = 0, started = false;
    (state.data.materials[orderNo] || []).forEach(function (r) {
      var v = (qty || {})[pickKey(r)], st = pickStatus(r, v);
      if (st === "完成") done++; else if (st === "待料") pending++;
      if (st !== "NA" && Number(v) > 0) started = true;
      if (st === "待料" && isOverdue(r)) overdue++;
    });
    if (done && !pending) return { done: done, pending: pending, overdue: overdue, state: "集貨完畢", cls: "status-arrived" };
    if (done || started) return { done: done, pending: pending, overdue: overdue, state: "集貨中", cls: "status-pending" };
    return { done: done, pending: pending, overdue: overdue, state: "待集貨", cls: "status-neutral" };
  }

  function renderPickDetail(app, orderNo) {
    var hit = findPickOrder(orderNo);
    if (!hit) {
      app.innerHTML = '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/pick">集貨</a></div><div class="empty-state">找不到製令 ' + esc(orderNo) + '</div>';
      return;
    }
    pickCode = hit.project.code;
    var rows = state.data.materials[orderNo] || [], qty = {}, notes = {};
    var cols = ["項次", "材料品號", "品名", "規格", "材料型態", "廠商", "需領用量", "已集貨量", "狀態", "備註"];
    app.innerHTML = '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/pick">集貨</a> / ' + esc(orderNo) + '</div>' +
      '<h1 class="page-title">集貨明細<span class="sub">' + esc(orderNo + "  " + hit.order.productCode + "  " + hit.order.productName) + '</span></h1>' +
      '<p class="result-count" id="pickd-msg">讀取已集貨量中…</p>' +
      '<table class="lbl-table pick-detail"><thead><tr class="lbl-filters">' + cols.map(function (c) {
        if (c === "材料品號") return '<th><input type="search" id="pickd-code" placeholder="品號" aria-label="篩選品號" /></th>';
        if (c === "狀態") return '<th><select id="pickd-status" aria-label="篩選狀態"><option value=""></option><option>完成</option><option>待料</option><option>NA</option></select></th>';
        return '<th class="lbl-f-empty"></th>';
      }).join("") + '</tr><tr class="lbl-titles">' + cols.map(function (c) { return '<th>' + c + '</th>'; }).join("") + '</tr></thead><tbody id="pickd-body">' +
      (rows.length ? rows.map(function (r, i) {
        return '<tr data-i="' + i + '"><td data-k="項次">' + esc(r.seq) + '</td><td data-k="材料品號">' + esc(r.materialCode) + '</td>' +
          '<td class="c-name" data-k="品名">' + esc(r.materialName) + '</td><td class="c-spec" data-k="規格">' + esc(r.spec) + '</td>' +
          '<td data-k="材料型態">' + esc(r.materialType) + '</td><td data-k="廠商">' + esc(joinLines(r.vendors)) + '</td>' +
          '<td data-k="需領用量">' + fmtNum(r.needQty) + '</td>' +
          '<td data-k="已集貨量"><input type="number" class="pickd-qty" min="0" step="any" inputmode="decimal" disabled aria-label="已集貨量 ' + esc(r.materialCode) + '" />' +
          '<button type="button" class="btn pickd-ok" disabled aria-label="確認已集貨量 ' + esc(r.materialCode) + '">確認</button></td>' +
          '<td data-k="狀態" class="pickd-st"></td>' +
          '<td class="c-pnote" data-k="備註"><input type="text" class="pickd-note" maxlength="200" disabled aria-label="備註 ' + esc(r.materialCode) + '" /></td></tr>';
      }).join("") : '<tr><td colspan="10" class="lbl-empty">這張製令沒有物料明細</td></tr>') +
      '</tbody></table>';

    var body = document.getElementById("pickd-body"), msg = document.getElementById("pickd-msg");
    var code = document.getElementById("pickd-code"), status = document.getElementById("pickd-status");
    var trs = body.querySelectorAll("tr[data-i]");
    function paint(tr) {
      var r = rows[tr.getAttribute("data-i")], st = pickStatus(r, qty[pickKey(r)]), td = tr.querySelector(".pickd-st");
      td.textContent = st;
      td.setAttribute("data-st", st);
      var v = qty[pickKey(r)];   // 已集貨量 = 需領用量:確認鍵反白
      tr.querySelector(".pickd-ok").classList.toggle("on", v !== undefined && v !== "" && Number(v) === Number(r.needQty));
    }
    function filter() {
      var q = code.value.trim().toLowerCase();
      trs.forEach(function (tr) {
        var r = rows[tr.getAttribute("data-i")];
        tr.hidden = (q && String(r.materialCode).toLowerCase().indexOf(q) === -1) || (!!status.value && pickStatus(r, qty[pickKey(r)]) !== status.value);
      });
    }
    trs.forEach(paint);
    code.addEventListener("input", filter);
    status.addEventListener("change", filter);

    function setInput(input, r) { var v = qty[pickKey(r)]; input.value = v === undefined ? "" : v; }
    body.addEventListener("change", function (e) {
      var input = e.target, tr = input.closest("tr"), r = rows[tr.getAttribute("data-i")], key = pickKey(r);
      if (input.classList.contains("pickd-note")) { saveNote(input, r, key); return; }
      var v = input.value === "" ? "" : Number(input.value);
      if (input.validity.badInput || v < 0) { window.alert("已集貨量請輸入 0 以上的數字"); setInput(input, r); return; }
      var old = qty[key];
      if (v === "") delete qty[key]; else qty[key] = v;
      paint(tr);
      api("pick_set", { orderNo: orderNo, item: key, qty: v }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "");
        showToast("已儲存");
      }).catch(function (err) {
        if (old === undefined) delete qty[key]; else qty[key] = old;
        setInput(input, r);
        paint(tr);
        window.alert("已集貨量沒有儲存成功(" + ((err && err.message) || err) + "),已改回原值: " + r.materialCode);
      });
    });

    // 手機「確認」鍵:帶入需領用量,走同一個 change 儲存流程
    body.addEventListener("click", function (e) {
      var btn = e.target.closest(".pickd-ok");
      if (!btn) return;
      var input = btn.previousElementSibling;
      input.value = rows[btn.closest("tr").getAttribute("data-i")].needQty;
      input.dispatchEvent(new Event("change", { bubbles: true }));
    });

    function saveNote(input, r, key) {
      var v = input.value.trim(), old = notes[key] || "";
      notes[key] = v;
      api("pick_set", { orderNo: orderNo, item: key, note: v }).then(function (res) {
        if (!res.ok) throw new Error(res.error || "");
        showToast("已儲存");
      }).catch(function (err) {
        notes[key] = old;
        input.value = old;
        window.alert("備註沒有儲存成功(" + ((err && err.message) || err) + "),已改回原內容: " + r.materialCode + "\n剛才輸入的內容: " + v);
      });
    }

    api("pick_get", { orderNo: orderNo }).then(function (res) {
      if (!res.ok || !res.qty) throw new Error(res.error || "後端尚未更新");
      qty = res.qty;
      notes = res.notes || {};
      trs.forEach(function (tr) {
        var input = tr.querySelector(".pickd-qty");
        setInput(input, rows[tr.getAttribute("data-i")]);
        input.disabled = false;
        tr.querySelector(".pickd-ok").disabled = false;
        var note = tr.querySelector(".pickd-note");
        note.value = notes[pickKey(rows[tr.getAttribute("data-i")])] || "";
        note.disabled = !res.notes; // 後端沒回備註欄位就不開放,避免備註被當成清除數量
        paint(tr);
      });
      filter();
      msg.textContent = "共 " + rows.length + " 筆";
    }).catch(function (err) {
      msg.textContent = "讀不到已集貨量(" + ((err && err.message) || err) + "),請重新整理再試";
    });
  }

  // 集貨標籤 Excel:QR code 由 BarTender 用「製令單別-單號」欄產生;不領流水號
  var PICK_FILE = "export-集貨.xlsx";
  function pickWorkbook(orders, p) {
    var ws = XLSX.utils.aoa_to_sheet([["專案代號", "專案名稱", "製令單別-單號", "產品品號", "品名"]].concat(orders.map(function (o) {
      return [p.code, p.name, o.orderNo, o.productCode, o.productName].map(function (v) { return v ? String(v) : " "; });   // 空白補一格,理由同 labelWorkbook
    })));
    ws["!cols"] = [{ wch: 14 }, { wch: 24 }, { wch: 20 }, { wch: 18 }, { wch: 36 }];
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "單頭資料");
    return wb;
  }

  var pickOff = {};   // 集貨標籤:取消勾選的製令單號(預設全選)
  function renderLabelCollect(app) {
    var p = pickProject();
    app.innerHTML = '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/label">標籤</a> / 集貨標籤</div>' +
      '<h1 class="page-title">集貨標籤' + (p ? '<span class="sub">共 ' + p.orders.length + ' 筆製令</span>' : '') + '</h1>' +
      pickSelectHtml() +
      (p ? '<p><button type="button" class="btn btn-export" id="pick-dl"></button></p>' +
        '<label class="lbl-all-m"><input type="checkbox" class="pick-all" /> 全選</label>' +   // 手機版(表頭隱藏時)的全選
        '<table class="lbl-table pick-table"><thead><tr class="lbl-titles"><th class="c-chk"><input type="checkbox" class="pick-all" aria-label="全選" /></th>' +
        '<th>製令單別-單號</th><th>產品品號</th><th>品名</th></tr></thead><tbody id="pick-body">' +
        p.orders.map(function (o, i) {
          return '<tr><td class="c-chk"><input type="checkbox" class="pick-chk" data-i="' + i + '"' + (pickOff[o.orderNo] ? '' : ' checked') + ' aria-label="選取 ' + esc(o.orderNo) + '" /></td>' +
            '<td data-k="製令">' + esc(o.orderNo) + '</td><td data-k="產品品號">' + esc(o.productCode) + '</td><td data-k="品名">' + esc(o.productName) + '</td></tr>';
        }).join("") + '</tbody></table>'
        : '<div class="empty-state">選擇專案後勾選要下載的集貨標籤</div>');
    bindPickSelect(function () { pickOff = {}; renderLabelCollect(app); });
    if (!p) return;
    function picked() { return p.orders.filter(function (o) { return !pickOff[o.orderNo]; }); }
    function sync() {
      var n = picked().length, dl = document.getElementById("pick-dl");
      dl.textContent = "預覽下載(" + n + " 筆)";
      dl.disabled = !n;
      app.querySelectorAll(".pick-all").forEach(function (c) { c.checked = n === p.orders.length; });
      app.querySelectorAll(".pick-chk").forEach(function (c) { c.checked = !pickOff[p.orders[c.getAttribute("data-i")].orderNo]; });
    }
    sync();
    app.querySelectorAll(".pick-all").forEach(function (c) {
      c.addEventListener("change", function () {
        pickOff = {};
        if (!c.checked) p.orders.forEach(function (o) { pickOff[o.orderNo] = true; });
        sync();
      });
    });
    document.getElementById("pick-body").addEventListener("change", function (e) {
      var o = p.orders[e.target.getAttribute("data-i")];
      if (e.target.checked) delete pickOff[o.orderNo]; else pickOff[o.orderNo] = true;
      sync();
    });
    document.getElementById("pick-dl").addEventListener("click", function () { previewPick(p, picked()); });
  }

  // 下載前預覽每張標籤的內容,按「確認下載」才產生 Excel
  function previewPick(p, orders) {
    var modal = el(
      '<div class="modal-backdrop"><div class="modal modal-wide lbl-confirm" role="dialog" aria-modal="true" aria-labelledby="pickp-title">' +
        '<h2 id="pickp-title">集貨標籤預覽</h2>' +
        '<p class="rcv-intro">共 <b>' + orders.length + '</b> 筆 · 檔名 <b>' + esc(PICK_FILE) + '</b></p>' +
        '<div class="lbl-confirm-list pick-preview"><div class="pick-grid">' + orders.map(function (o) {
          return '<div class="pick-card"><div>' + esc(p.code) + '</div><div>' + esc(p.name) + '</div>' + qrSvg(o.orderNo) +
            '<div class="pick-no">' + esc(o.orderNo) + '</div><div>' + esc(o.productCode) + '</div><div>' + esc(o.productName) + '</div></div>';
        }).join("") + '</div></div>' +
        '<div class="modal-actions"><button type="button" class="btn btn-secondary" id="pickp-cancel">取消</button>' +
          '<button type="button" class="btn" id="pickp-ok">確認下載</button></div>' +
      '</div></div>'
    );
    document.body.appendChild(modal);
    function close() {
      document.removeEventListener("keydown", onKey);
      window.removeEventListener("hashchange", close);
      modal.remove();
    }
    function onKey(e) { if (e.key === "Escape") close(); }
    document.addEventListener("keydown", onKey);
    window.addEventListener("hashchange", close);
    modal.addEventListener("click", function (e) { if (e.target === modal) close(); });
    modal.querySelector("#pickp-cancel").addEventListener("click", close);
    modal.querySelector("#pickp-ok").addEventListener("click", function () {
      close();
      saveLabelExcel(orders, PICK_FILE, null, null, function (rows) { return pickWorkbook(rows, p); });
    });
  }

  function renderLabel(app, sub) {
    if (!can("label")) {   // 沒有「標籤」權限:整個標籤頁(自動 / 半自動選取、手動設置)都不能用
      app.innerHTML = '<div class="breadcrumb"><a href="#/">首頁</a> / 標籤</div><h1 class="page-title">標籤</h1>' +
        '<div class="empty-state">您沒有「標籤」的權限,請洽管理者開通。</div>';
      return;
    }
    if (sub === "select") { renderLabelSelect(app); return; }
    if (sub === "manual") { renderLabelManual(app); return; }
    if (sub === "pending") { renderLabelPending(app); return; }
    if (sub === "collect") { renderLabelCollect(app); return; }
    if (sub) { location.hash = "#/label"; return; }

    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / 標籤</div>' +
      '<h1 class="page-title">標籤</h1>' +
      '<div class="erp-grid">' +
        '<a class="erp-tile" href="#/label/pending"><span class="erp-tile-icon">' + LABEL_ICONS.pending + '</span>' +
          '<span class="erp-tile-title">自動選取</span><span class="erp-tile-note">今天 / 指定期間已核准進貨的物料,這裡下載過的自動剔除</span></a>' +
        '<a class="erp-tile" href="#/label/select"><span class="erp-tile-icon">' + LABEL_ICONS.select + '</span>' +
          '<span class="erp-tile-title">半自動選取</span><span class="erp-tile-note">從在線製令的物料勾選要印的標籤</span></a>' +
        '<a class="erp-tile" href="#/label/manual"><span class="erp-tile-icon">' + LABEL_ICONS.manual + '</span>' +
          '<span class="erp-tile-title">手動設置</span><span class="erp-tile-note">自行輸入標籤內容</span></a>' +
        '<a class="erp-tile" href="#/label/collect"><span class="erp-tile-icon">' + LABEL_ICONS.collect + '</span>' +
          '<span class="erp-tile-title">集貨標籤</span><span class="erp-tile-note">依專案下載各製令的集貨標籤</span></a>' +
      '</div>' +
      '<section class="sign-card lbl-dir-card">' +
        '<h2 class="sign-h">Excel 下載位置</h2>' +
        '<div class="lbl-dir-now" id="lbl-dir-now">讀取中…</div>' +
        (LABEL_DIR_OK
          ? '<div class="lbl-dir-btns"><button type="button" class="btn btn-sm" id="lbl-dir-pick">選擇資料夾</button>' +
            '<button type="button" class="btn btn-sm btn-secondary" id="lbl-dir-clear" hidden>改回預設</button></div>'
          : '') +
        '<p class="lbl-dir-note">' + (LABEL_DIR_OK
          ? '每個人各自設定,只記在這台電腦的這個瀏覽器,換電腦或換瀏覽器要重新設定。因瀏覽器安全限制,這裡只顯示資料夾名稱,第一次下載時瀏覽器可能會詢問是否允許寫入。'
          : '這個瀏覽器(例如手機)不支援指定資料夾,Excel 會存到瀏覽器預設的「下載」資料夾;要指定資料夾請用電腦版 Chrome 或 Edge。') +
        '</p>' +
      '</section>';

    function showDir() {
      getLabelDir().then(function (dir) {
        var el = document.getElementById("lbl-dir-now");
        if (!el) return;
        el.innerHTML = dir ? '目前:<b>' + esc(dir.name) + '</b>' : '目前:瀏覽器預設的「下載」資料夾';
        var c = document.getElementById("lbl-dir-clear");
        if (c) c.hidden = !dir;
      });
    }
    showDir();

    var pick = document.getElementById("lbl-dir-pick");
    if (pick) pick.addEventListener("click", function () {
      window.showDirectoryPicker({ id: "wms-label", mode: "readwrite" }).then(function (h) {
        return setLabelDir(h).then(function () { showToast("已設定下載位置:" + h.name); showDir(); });
      }).catch(function (err) {
        if (err && err.name === "AbortError") return;   // 使用者按了取消
        window.alert("無法使用這個資料夾:" + ((err && err.message) || err) + "\n\n(系統資料夾不能選,請改選或新建一個一般資料夾)");
      });
    });
    var clr = document.getElementById("lbl-dir-clear");
    if (clr) clr.addEventListener("click", function () {
      setLabelDir(null).then(function () { showToast("已改回瀏覽器預設的下載資料夾"); showDir(); });
    });
  }

  // ---- 半自動選取(原系統選取) ----
  function renderLabelSelect(app) {
    if (!labelSel) labelSel = { f: { projCode: "", projName: "", orderNo: "", prodCode: "", assy: "" }, q: "", checked: {}, qty: {}, note: {} };
    if (labelSel.f.prodCode === undefined) labelSel.f.prodCode = "";
    // 畫面欄位:比 Excel 多一欄「產品品號」(放在 Ass'y 左邊);Excel 欄位仍依 LABEL_COLS
    var SEL_COLS = [];
    LABEL_COLS.forEach(function (c) { if (c.k === "assy") SEL_COLS.push({ k: "prodCode", t: "產品品號" }); SEL_COLS.push(c); });
    var S = labelSel, all = labelSourceRows(), byKey = {}, cur = [], today = todayYmd();
    all.forEach(function (r) { byKey[r.key] = r; });
    Object.keys(S.checked).forEach(function (k) { if (!byKey[k]) delete S.checked[k]; });   // 資料更新後已不存在的列

    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/label">標籤</a> / 半自動選取</div>' +
      '<h1 class="page-title page-title-row"><span>半自動選取</span>' +
        '<button type="button" class="btn btn-sm" id="lbl-dl" disabled>下載 Excel</button></h1>' +
      '<div class="toolbar lbl-toolbar">' +
        '<div class="search-wrap">' +
          '<input type="search" id="lbl-q" placeholder="全文檢索:輸入關鍵字(專案、製令、Ass\'y、料號、品名、規格…)" value="' + esc(S.q) + '" />' +
          '<button type="button" class="search-clear" id="lbl-q-clear" aria-label="清除搜尋" title="清除搜尋欄"' + (S.q ? '' : ' hidden') + '>' +
            '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg>' +
          '</button>' +
        '</div>' +
        '<button type="button" class="btn btn-sm btn-secondary" id="lbl-reset">清除篩選</button>' +
      '</div>' +
      '<div class="lbl-filterbar" id="lbl-filters"></div>' +
      '<div class="lbl-countrow"><p class="result-count" id="lbl-count"></p>' +
        '<label class="lbl-all-m"><input type="checkbox" id="lbl-all-m" /> 全選</label></div>' +   // 手機版(表頭隱藏時)的全選
      '<div class="lbl-wrap"><table class="lbl-table lbl-sel"><thead>' +
        '<tr class="lbl-titles"><th class="c-chk"><input type="checkbox" id="lbl-all" aria-label="全選" title="全選目前列出的項目" /></th>' +
          SEL_COLS.map(function (c) { return '<th class="c-' + c.k + '">' + esc(c.t) + '</th>'; }).join("") + '</tr>' +
      '</thead><tbody id="lbl-body"></tbody></table></div>';

    function match(r, skip) {
      for (var i = 0; i < LABEL_FILTERS.length; i++) {
        var k = LABEL_FILTERS[i];
        if (k !== skip && S.f[k] && r[k] !== S.f[k]) return false;
      }
      return true;
    }
    function searchOk(r) {
      var terms = S.q.trim().toLowerCase().split(/\s+/).filter(Boolean);
      if (!terms.length) return true;
      var hay = [r.projCode, r.projName, r.orderNo, r.prodCode, r.assy, r.code, r.name, r.spec, S.note[r.key] || ""].join("\n").toLowerCase();
      return terms.every(function (t) { return hay.indexOf(t) > -1; });
    }

    // 下拉選單的選項:依其他篩選與全文檢索的結果列出該欄位有的值
    function renderFilters() {
      var html = "";
      LABEL_FILTERS.forEach(function (k) {
        var c = { k: k, t: LABEL_FILTER_NAMES[k] };
        var seen = {}, opts = [];
        all.forEach(function (r) {
          var v = r[c.k];
          if (v && !seen[v] && match(r, c.k) && searchOk(r)) { seen[v] = 1; opts.push(v); }
        });
        if (S.f[c.k] && !seen[S.f[c.k]]) opts.push(S.f[c.k]);
        opts.sort(function (a, b) { return String(a).localeCompare(String(b), "zh-Hant"); });
        html += '<label class="lbl-f"><span>' + esc(c.t) + '</span><select data-f="' + c.k + '" aria-label="' + esc(c.t) + ' 篩選">' +
          '<option value="">全部</option>' +
          opts.map(function (v) { return '<option value="' + esc(v) + '"' + (v === S.f[c.k] ? ' selected' : '') + '>' + esc(v) + '</option>'; }).join("") +
          '</select></label>';
      });
      document.getElementById("lbl-filters").innerHTML = html;
    }

    function renderBody() {
      cur = all.filter(function (r) { return match(r, null) && searchOk(r); });
      var shown = cur.slice(0, LABEL_MAX_SHOW);
      document.getElementById("lbl-body").innerHTML = shown.length ? shown.map(function (r, i) {
        var on = !!S.checked[r.key];
        var qty = S.qty[r.key] !== undefined ? S.qty[r.key] : r.defQty;
        return '<tr data-i="' + i + '"' + (on ? ' class="on"' : '') + '>' +
          '<td class="c-chk"><input type="checkbox" class="lbl-chk"' + (on ? ' checked' : '') + ' aria-label="選取" /></td>' +
          '<td class="c-projCode" data-k="專案代號">' + esc(r.projCode) + '</td>' +
          '<td class="c-projName" data-k="專案名稱">' + esc(r.projName) + '</td>' +
          '<td class="c-orderNo" data-k="製令單號">' + esc(r.orderNo) + '</td>' +
          '<td class="c-prodCode" data-k="產品品號">' + esc(r.prodCode) + '</td>' +
          '<td class="c-assy" data-k="Ass&#39;y">' + esc(r.assy) + '</td>' +
          '<td class="c-code" data-k="料號">' + esc(r.code) + '</td>' +
          '<td class="c-name" data-k="品名">' + esc(r.name) + '</td>' +
          '<td class="c-spec" data-k="規格">' + esc(r.spec).replace(/_/g, "_<wbr>") + '</td>' +   // 規格欄窄:底線後可換行
          '<td class="c-qty" data-k="數量"><input type="number" class="lbl-qty" inputmode="decimal" min="0" step="any" value="' + esc(qty) + '" aria-label="數量" /></td>' +
          '<td class="c-pnote" data-k="備註"><input type="text" class="lbl-note" maxlength="60" value="' + esc(S.note[r.key] || "") + '" aria-label="備註" /></td>' +
          '<td class="c-date" data-k="列印日期">' + today + '</td></tr>';
      }).join("") : '<tr><td colspan="12" class="lbl-empty">沒有符合條件的物料</td></tr>';
      updateCount();
    }

    function updateCount() {
      var n = Object.keys(S.checked).length, shown = cur.slice(0, LABEL_MAX_SHOW);
      var el = document.getElementById("lbl-count");
      if (el) el.textContent = "符合 " + cur.length + " 筆" +
        (cur.length > LABEL_MAX_SHOW ? "(只列出前 " + LABEL_MAX_SHOW + " 筆,請用下拉選單或關鍵字縮小範圍)" : "") +
        " · 已勾選 " + n + " 筆";
      var dl = document.getElementById("lbl-dl");
      if (dl) { dl.textContent = "下載 Excel" + (n ? "(" + n + ")" : ""); dl.disabled = !n; }
      var on = shown.filter(function (r) { return S.checked[r.key]; }).length;
      ["lbl-all", "lbl-all-m"].forEach(function (id) {
        var a = document.getElementById(id);
        if (!a) return;
        a.checked = shown.length > 0 && on === shown.length;
        a.indeterminate = on > 0 && on < shown.length;
      });
    }

    function refresh() { renderFilters(); renderBody(); }

    document.getElementById("lbl-filters").addEventListener("change", function (e) {
      var k = e.target.getAttribute("data-f");
      if (!k) return;
      var v = e.target.value;
      S.f[k] = v;
      if (k === "projCode" || k === "projName") {   // 專案代號 ↔ 專案名稱 連動
        var other = k === "projCode" ? "projName" : "projCode";
        var hit = v ? all.filter(function (r) { return r[k] === v; })[0] : null;
        S.f[other] = hit ? hit[other] : "";
      }
      // 換了上層條件後,下層的選擇對不上就清掉,避免整張表變空的
      if (!all.some(function (r) { return match(r, null); })) {
        if (k !== "orderNo") S.f.orderNo = "";
        if (k !== "prodCode") S.f.prodCode = "";
        if (k !== "assy") S.f.assy = "";
      }
      refresh();
    });

    var qTimer = null;
    var qClear = document.getElementById("lbl-q-clear");
    document.getElementById("lbl-q").addEventListener("input", function (e) {
      S.q = e.target.value;
      qClear.hidden = !S.q;
      clearTimeout(qTimer);
      qTimer = setTimeout(refresh, 200);
    });

    // 搜尋欄的 ✕:只清搜尋文字
    qClear.addEventListener("click", function () {
      clearTimeout(qTimer);
      S.q = "";
      var qi = document.getElementById("lbl-q");
      qi.value = "";
      qClear.hidden = true;
      refresh();
      qi.focus();
    });
    // 清除篩選:下拉篩選與搜尋全部恢復成「全部」,整頁重畫(已勾選的項目保留)
    document.getElementById("lbl-reset").addEventListener("click", function () {
      clearTimeout(qTimer);
      S.f = { projCode: "", projName: "", orderNo: "", prodCode: "", assy: "" };
      S.q = "";
      renderLabelSelect(app);
      showToast("已清除篩選與搜尋");
    });

    var body = document.getElementById("lbl-body");
    function rowOf(el) {
      var tr = el.closest ? el.closest("tr") : null;
      var r = tr ? cur[parseInt(tr.getAttribute("data-i"), 10)] : null;
      return r ? { tr: tr, r: r } : null;
    }
    body.addEventListener("change", function (e) {
      if (!e.target.classList.contains("lbl-chk")) return;
      var x = rowOf(e.target);
      if (!x) return;
      if (e.target.checked) S.checked[x.r.key] = true; else delete S.checked[x.r.key];
      x.tr.classList.toggle("on", e.target.checked);
      updateCount();
    });
    body.addEventListener("input", function (e) {
      var t = e.target, x = rowOf(t);
      if (!x) return;
      if (t.classList.contains("lbl-qty")) S.qty[x.r.key] = t.value;
      else if (t.classList.contains("lbl-note")) S.note[x.r.key] = t.value;
      else return;
      if (!S.checked[x.r.key]) {   // 改了數量或備註就自動勾選這一列
        S.checked[x.r.key] = true;
        x.tr.classList.add("on");
        var c = x.tr.querySelector(".lbl-chk");
        if (c) c.checked = true;
        updateCount();
      }
    });

    function selectAll(e) {
      var on = e.target.checked;
      cur.slice(0, LABEL_MAX_SHOW).forEach(function (r) { if (on) S.checked[r.key] = true; else delete S.checked[r.key]; });
      renderBody();
    }
    document.getElementById("lbl-all").addEventListener("change", selectAll);
    document.getElementById("lbl-all-m").addEventListener("change", selectAll);

    document.getElementById("lbl-dl").addEventListener("click", function () {
      var rows = all.filter(function (r) { return S.checked[r.key]; }).map(function (r) {
        var raw = S.qty[r.key] !== undefined ? S.qty[r.key] : r.defQty;
        var num = Number(raw);
        return {
          key: r.key, projCode: r.projCode, projName: r.projName, orderNo: r.orderNo, assy: r.assy,
          code: r.code, name: r.name, spec: r.spec,
          qty: raw === "" ? "" : (isNaN(num) ? raw : num), note: S.note[r.key] || "", date: today
        };
      });
      if (rows.length) confirmLabelDownload(rows, LABEL_FILE_SYSTEM, function (done) {
        // 下載完成:清除實際下載的項目的勾選(連同改過的數量 / 備註);預覽裡刪掉的保持勾選。畫面還在這一頁才重畫
        done.forEach(function (r) { delete S.checked[r.key]; delete S.qty[r.key]; delete S.note[r.key]; });
        if (document.getElementById("lbl-body")) renderBody();
      });
    });

    refresh();
  }

  // ---- 手動設置:自行輸入,選專案/製令/料號時自動帶出其他欄位 ----
  function blankLabelRow(from) {
    return {
      projCode: from ? from.projCode : "", projName: from ? from.projName : "",
      orderNo: from ? from.orderNo : "", assy: from ? from.assy : "",
      code: "", name: "", spec: "", qty: "", note: "", date: todayYmd()
    };
  }

  // 上方一列輸入欄位 → 按「新增」放進下方預存清單 → 全部輸入完按「下載 Excel」
  function renderLabelManual(app) {
    if (!labelManual || !labelManual.draft) labelManual = { draft: blankLabelRow(), rows: [] };
    var M = labelManual, projects = state.data.projects || [];
    var D = M.draft;
    D.date = todayYmd();   // 列印日期一律自動帶當天
    var projByCode = {};
    projects.forEach(function (p) { projByCode[p.code] = p; });
    var INPUT_KEYS = ["projCode", "projName", "orderNo", "assy", "code", "name", "spec", "qty", "note"];

    function findOrder(r) {
      if (!r.orderNo) return null;
      var pools = projByCode[r.projCode] ? [projByCode[r.projCode]] : projects;
      for (var i = 0; i < pools.length; i++) {
        var os = pools[i].orders || [];
        for (var j = 0; j < os.length; j++) {
          if (os[j].orderNo === r.orderNo || shortOrderNo(os[j].orderNo) === r.orderNo) return { project: pools[i], order: os[j] };
        }
      }
      return null;
    }
    function findMaterial(r) {
      if (!r.code) return null;
      var fo = findOrder(r);
      var lists = fo ? [state.data.materials[fo.order.orderNo] || []] : Object.keys(state.data.materials).map(function (k) { return state.data.materials[k]; });
      for (var i = 0; i < lists.length; i++) {
        for (var j = 0; j < lists[i].length; j++) {
          if (lists[i][j].materialCode === r.code) return { m: lists[i][j], inOrder: !!fo };
        }
      }
      return null;
    }
    function orderOptions(r) {
      var p = projByCode[r.projCode];
      return (p ? p.orders : []).map(function (o) {
        return '<option value="' + esc(shortOrderNo(o.orderNo)) + '">' + esc(o.productName) + '</option>';
      }).join("");
    }
    function codeOptions(r) {
      var fo = findOrder(r);
      return (fo ? (state.data.materials[fo.order.orderNo] || []) : []).map(function (m) {
        return '<option value="' + esc(m.materialCode) + '">' + esc(m.materialName) + '</option>';
      }).join("");
    }

    function inp(k, extra) { return '<input type="text" data-k="' + k + '" value="' + esc(D[k]) + '"' + (extra || "") + ' />'; }
    var titles = LABEL_COLS.map(function (c) { return '<th class="c-' + c.k + '">' + esc(c.t) + (c.k === "date" ? '(自動)' : '') + '</th>'; }).join("");

    app.innerHTML =
      '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/label">標籤</a> / 手動設置</div>' +
      '<h1 class="page-title page-title-row"><span>手動設置</span>' +
        '<button type="button" class="btn btn-sm" id="lbl-m-dl">下載 Excel</button></h1>' +
      '<p class="rcv-intro lbl-m-intro">在下面欄位輸入後按「新增」放進預存清單;全部輸入完再按「下載 Excel」。選專案代號(或專案名稱)會自動帶出另一個,選製令單號會帶出 Ass\'y,輸入料號會帶出品名、規格與數量;每一格也都可以直接手打。</p>' +

      '<section class="sign-card lbl-m-card">' +
        '<div class="lbl-wrap"><table class="lbl-table lbl-man"><thead><tr class="lbl-titles">' + titles + '</tr></thead><tbody><tr id="lbl-m-draft">' +
          '<td class="c-projCode" data-k="專案代號">' + inp("projCode", ' list="lbl-dl-pc" aria-label="專案代號"') + '</td>' +
          '<td class="c-projName" data-k="專案名稱">' + inp("projName", ' list="lbl-dl-pn" aria-label="專案名稱"') + '</td>' +
          '<td class="c-orderNo" data-k="製令單號">' + inp("orderNo", ' list="lbl-dl-o" aria-label="製令單號"') + '</td>' +
          '<td class="c-assy" data-k="Ass&#39;y">' + inp("assy", ' aria-label="Ass&#39;y"') + '</td>' +
          '<td class="c-code" data-k="料號">' + inp("code", ' list="lbl-dl-c" aria-label="料號"') + '</td>' +
          '<td class="c-name" data-k="品名">' + inp("name", ' aria-label="品名"') + '</td>' +
          '<td class="c-spec" data-k="規格">' + inp("spec", ' aria-label="規格"') + '</td>' +
          '<td class="c-qty" data-k="數量"><input type="number" data-k="qty" inputmode="decimal" min="0" step="any" value="' + esc(D.qty) + '" aria-label="數量" /></td>' +
          '<td class="c-note" data-k="備註">' + inp("note", ' maxlength="60" aria-label="備註"') + '</td>' +
          '<td class="c-date" data-k="列印日期(自動)">' + esc(D.date) + '</td>' +
        '</tr></tbody></table></div>' +
        '<div class="lbl-m-actions">' +
          '<button type="button" class="btn btn-sm" id="lbl-m-add">+ 新增</button>' +
          '<button type="button" class="btn btn-sm btn-secondary" id="lbl-m-reset">清空欄位</button>' +
        '</div>' +
      '</section>' +

      '<section class="sign-card lbl-m-card">' +
        '<h2 class="sign-h sign-h-row"><span id="lbl-m-title">預存清單</span>' +
          '<button type="button" class="btn btn-sm btn-secondary" id="lbl-m-clear">全部清除</button></h2>' +
        '<div class="lbl-wrap"><table class="lbl-table lbl-saved"><thead><tr class="lbl-titles"><th class="c-chk"></th>' +
          LABEL_COLS.map(function (c) { return '<th class="c-' + c.k + '">' + esc(c.t) + '</th>'; }).join("") +
        '</tr></thead><tbody id="lbl-m-body"></tbody></table></div>' +
      '</section>' +

      '<datalist id="lbl-dl-pc">' + projects.map(function (p) { return '<option value="' + esc(p.code) + '">' + esc(p.name) + '</option>'; }).join("") + '</datalist>' +
      '<datalist id="lbl-dl-pn">' + projects.map(function (p) { return '<option value="' + esc(p.name) + '">' + esc(p.code) + '</option>'; }).join("") + '</datalist>' +
      '<datalist id="lbl-dl-o">' + orderOptions(D) + '</datalist>' +
      '<datalist id="lbl-dl-c">' + codeOptions(D) + '</datalist>';

    var draftTr = document.getElementById("lbl-m-draft");
    var body = document.getElementById("lbl-m-body");

    function renderSaved() {
      document.getElementById("lbl-m-title").textContent = "預存清單(" + M.rows.length + " 筆)";
      document.getElementById("lbl-m-clear").hidden = !M.rows.length;
      var dl = document.getElementById("lbl-m-dl");
      dl.textContent = "下載 Excel" + (M.rows.length ? "(" + M.rows.length + ")" : "");
      dl.disabled = !M.rows.length;
      body.innerHTML = M.rows.length ? M.rows.map(function (r, i) {
        return '<tr data-i="' + i + '">' +
          '<td class="c-chk"><button type="button" class="lbl-del" title="刪除這一筆" aria-label="刪除這一筆">✕</button></td>' +
          LABEL_COLS.map(function (c) {
            var t = c.k === "assy" ? "Ass&#39;y" : esc(c.t);
            return '<td class="c-' + c.k + '" data-k="' + t + '">' + esc(r[c.k]) + '</td>';
          }).join("") + '</tr>';
      }).join("") : '<tr><td colspan="11" class="lbl-empty">還沒有預存的標籤,請在上方輸入後按「新增」</td></tr>';
    }

    // 自動帶出後只更新欄位內容與下拉建議(游標不會跑掉)
    function syncDraft() {
      var inputs = draftTr.querySelectorAll("input[data-k]");
      for (var i = 0; i < inputs.length; i++) {
        var k = inputs[i].getAttribute("data-k");
        var v = D[k] === undefined || D[k] === null ? "" : String(D[k]);
        if (inputs[i].value !== v) inputs[i].value = v;
      }
      document.getElementById("lbl-dl-o").innerHTML = orderOptions(D);
      document.getElementById("lbl-dl-c").innerHTML = codeOptions(D);
    }

    draftTr.addEventListener("input", function (e) {
      var k = e.target.getAttribute("data-k");
      if (k) D[k] = e.target.value;
    });
    draftTr.addEventListener("change", function (e) {
      var k = e.target.getAttribute("data-k");
      if (!k) return;
      D[k] = e.target.value.trim();
      if (k === "projCode") {
        var p = projByCode[D.projCode];
        if (p) D.projName = p.name;
      } else if (k === "projName") {
        var p2 = projects.filter(function (x) { return x.name === D.projName; })[0];
        if (p2) D.projCode = p2.code;
      } else if (k === "orderNo") {
        var fo = findOrder(D);
        if (fo) {
          D.orderNo = shortOrderNo(fo.order.orderNo);
          D.assy = fo.order.productName;
          D.projCode = fo.project.code;
          D.projName = fo.project.name;
        }
      } else if (k === "code") {
        var fm = findMaterial(D);
        if (fm) {
          D.name = fm.m.materialName;
          D.spec = fm.m.spec;
          if (D.qty === "" && fm.inOrder) D.qty = fm.m.needQty;
        }
      } else {
        return;
      }
      syncDraft();
    });
    // 在輸入列按 Enter = 新增
    draftTr.addEventListener("keydown", function (e) {
      if (e.key === "Enter") { e.preventDefault(); document.getElementById("lbl-m-add").click(); }
    });

    document.getElementById("lbl-m-add").addEventListener("click", function () {
      if (!INPUT_KEYS.some(function (k) { return String(D[k] === undefined || D[k] === null ? "" : D[k]).trim(); })) {
        window.alert("請先輸入標籤內容");
        return;
      }
      var row = {};
      LABEL_COLS.forEach(function (c) { row[c.k] = typeof D[c.k] === "string" ? D[c.k].trim() : D[c.k]; });
      var num = Number(row.qty);
      row.qty = row.qty === "" || row.qty === undefined ? "" : (isNaN(num) ? row.qty : num);
      row.date = todayYmd();
      M.rows.push(row);
      // 下一筆沿用專案、製令、Ass'y,其餘清空
      M.draft = D = blankLabelRow(D);
      syncDraft();
      renderSaved();
      var c = draftTr.querySelector("input[data-k='code']");
      if (c) c.focus();
      showToast("已新增到預存清單(共 " + M.rows.length + " 筆)");
    });
    document.getElementById("lbl-m-reset").addEventListener("click", function () {
      M.draft = D = blankLabelRow();
      syncDraft();
    });
    body.addEventListener("click", function (e) {
      var b = e.target.closest ? e.target.closest(".lbl-del") : null;
      if (!b) return;
      M.rows.splice(parseInt(b.closest("tr").getAttribute("data-i"), 10), 1);
      renderSaved();
    });
    document.getElementById("lbl-m-clear").addEventListener("click", function () {
      if (!window.confirm("確定要清除預存清單裡的 " + M.rows.length + " 筆嗎?")) return;
      M.rows = [];
      renderSaved();
    });
    document.getElementById("lbl-m-dl").addEventListener("click", function () {
      if (!M.rows.length) return;
      var today = todayYmd();
      confirmLabelDownload(M.rows.map(function (r) { var o = Object.assign({}, r); o.date = today; return o; }), LABEL_FILE_MANUAL);
    });

    renderSaved();
  }

  // ---------- Init ----------

  // service worker 把下載過的 data.enc / cost.enc 存成不帶參數的網址
  function fetchEnc(name, cached) {
    if (!cached) return fetch(name + "?_=" + Date.now(), { cache: "no-store" });
    if (!window.caches) return Promise.reject(new Error("no cache"));
    return caches.match(new URL(name, location.href).href).then(function (res) {
      if (!res) throw new Error("no cache");
      return res;
    });
  }

  function loadData(cached) {
    return fetchEnc("data.enc", cached)
      .then(function (res) {
        if (!res.ok) throw new Error("HTTP " + res.status);
        var tag = dataTagOf(res);
        if (cached && !tag) throw new Error("no tag");   // 沒有版本標記就無法比對新舊
        return res.arrayBuffer().then(function (buf) { return { buf: buf, tag: tag }; });
      })
      .then(function (r) {
        return decryptAny(r.buf, [session.key, session.keyPrev])
          .catch(function (err) {
            if (cached) throw err;
            // 兩把都解不開:金鑰可能剛換過,先向伺服器取最新金鑰再試一次;仍不行才要求重新登入
            if (!err || err.name !== "OperationError") throw err;
            // 連不到伺服器就沒辦法判斷是不是換了金鑰(可能只是下載到壞檔),不登出
            var unsure = new Error("資料讀不出來,請確認網路後重新整理");
            return api("me").then(function (res) {
              if (!res || !res.ok) throw unsure;
              if (!res.key) throw err;
              takeKeys(res);
              setSession(session);
              return decryptAny(r.buf, [session.key, session.keyPrev]);
            }, function () { throw unsure; });
          })
          .then(function (data) { return { data: data, tag: r.tag }; });
      })
      .then(function (r) {
        var data = r.data;
        dataTag = r.tag;
        scheduleDataCheck();
        state.data = data;
        state.orderIndex = buildOrderIndex(data);
        var t = document.getElementById("data-time");
        if (t) {
          var version = data.sourceUpdatedAt ? "(版本 " + data.sourceUpdatedAt + ")" : "";
          t.textContent = "資料來源: WMS.xlsx " + version + " · 頁面載入 " + new Date().toLocaleString("zh-Hant");
        }
        return loadCosts(cached);
      });
  }

  // 單位成本另存 cost.enc,用 costKey 加密;只有「庫存單位成本」權限的人登入時才拿得到 costKey。
  // 沒權限、沒金鑰或讀取失敗時 state.costs = null,畫面就不顯示單位成本。
  function loadCosts(cached) {
    if (!session || !session.costKey || !can("cost")) { state.costs = null; return Promise.resolve(); }
    return fetchEnc("cost.enc", cached)
      .catch(function () { return fetchEnc("cost.enc"); })   // 改版後快取裡還沒有成本檔
      .then(function (res) {
        if (!res.ok) throw new Error("HTTP " + res.status);
        return res.arrayBuffer();
      })
      .then(function (buf) { return decryptAny(buf, [session.costKey, session.costKeyPrev]); })
      .then(function (costs) { state.costs = costs || {}; })
      .catch(function () { state.costs = null; });
  }

  function showCost() { return !!(state.costs && can("cost")); }
  function costOf(code) { return state.costs ? state.costs[code] : null; }

  // ---------- 自動重新整理:WMS 更新把新的 data.enc 發布到網站後,自動載入 ----------
  // 平時每 60 秒用 HEAD 比對 data.enc 的 ETag(很輕量);WMS 更新剛完成時改為每 20 秒,持續 15 分鐘
  // (GitHub Pages 發布約需 1~2 分鐘)。使用者正在編輯(對話框開著/游標在輸入框)時延後,不打斷操作。
  var DATA_CHECK_MS = 60000, DATA_CHECK_FAST_MS = 20000, DATA_FAST_WINDOW_MS = 15 * 60000;
  var dataTag = null, dataCheckTimer = null, dataFastUntil = 0, dataChecking = false, dataPending = false;

  function dataTagOf(res) {
    // 壓縮傳輸時 GitHub Pages 回的是弱 ETag(W/"..."),去掉前綴才能和 HEAD 的結果比對
    var etag = (res.headers.get("ETag") || "").replace(/^W\//, "");
    return etag || res.headers.get("Last-Modified") || null;
  }

  function userIsEditing() {
    if (document.querySelector(".modal-backdrop")) return true;
    var a = document.activeElement;
    return !!(a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName));
  }

  function scheduleDataCheck() {
    clearTimeout(dataCheckTimer);
    if (!session) return;
    dataCheckTimer = setTimeout(checkDataUpdate, Date.now() < dataFastUntil ? DATA_CHECK_FAST_MS : DATA_CHECK_MS);
  }

  function boostDataCheck() {
    dataFastUntil = Date.now() + DATA_FAST_WINDOW_MS;
    checkDataUpdate();
  }

  function checkDataUpdate() {
    if (!session || !state.data || dataChecking) return;
    if (document.visibilityState === "hidden") { scheduleDataCheck(); return; } // 切回前景時會立刻檢查
    dataChecking = true;
    var changed = dataPending ? Promise.resolve(true) :
      fetch("data.enc?_=" + Date.now(), { method: "HEAD", cache: "no-store" }).then(function (res) {
        var t = res.ok ? dataTagOf(res) : null;
        return !!(t && dataTag && t !== dataTag);
      });
    changed.then(function (isNew) {
      if (!isNew) return;
      if (userIsEditing()) { dataPending = true; return; }
      dataPending = false;
      // 網站每次發布(含只改程式)ETag 都會變,所以載入後再比對內容:沒變就不動畫面
      var old = state.data, oldJson = JSON.stringify(old);
      return loadData().then(function () {
        if (JSON.stringify(state.data) === oldJson) return;
        // ERP 頁不重畫(會清掉查詢結果和勾選);新資料已載入,換頁後就看得到
        if (parseHash().view !== "erp") {
          var y = window.scrollY;
          render();
          window.scrollTo(0, y); // 自動更新不把畫面捲回頂端
        }
        if (state.data.sourceUpdatedAt !== old.sourceUpdatedAt) {
          dataFastUntil = 0;
          showToast("已自動載入最新 WMS 資料(版本 " + state.data.sourceUpdatedAt + ")");
        }
      });
    }).catch(function () { /* 網路暫時失敗,下次再試 */ }).then(function () {
      dataChecking = false;
      scheduleDataCheck();
    });
  }

  document.addEventListener("visibilitychange", function () {
    if (document.visibilityState === "visible") checkDataUpdate();
  });

  window.addEventListener("hashchange", render);
  window.addEventListener("resize", updateHeaderHeightVar);

  document.addEventListener("DOMContentLoaded", function () {
    lsSet("wms_edit_pin", null); // 舊版的儲存密碼不再使用,清掉

    var scanBtn = document.getElementById("scan-btn");
    if (scanBtn) scanBtn.addEventListener("click", openScanner);

    // 待簽核表單頁:按 Ctrl+V 貼上截圖(只攔截剪貼簿裡的圖片,貼文字照常)
    document.addEventListener("paste", function (e) {
      if (!signPage) return;
      var items = (e.clipboardData && e.clipboardData.items) || [];
      for (var i = 0; i < items.length; i++) {
        if (items[i].type && items[i].type.indexOf("image/") === 0) {
          signPage.setImage(items[i].getAsFile());
          e.preventDefault();
          return;
        }
      }
    });

    var appEl = document.getElementById("app");
    if (appEl) {
      appEl.addEventListener("click", function (e) {
        var rb = e.target.closest ? e.target.closest(".ret-btn") : null;
        if (rb && !rb.disabled) {
          var rr = recvRows[parseInt(rb.getAttribute("data-ret"), 10)];
          if (rr) openReturnDialog(rr);
          return;
        }
        var b = e.target.closest ? e.target.closest(".recv-btn") : null;
        if (!b) return;
        var r = recvRows[parseInt(b.getAttribute("data-recv"), 10)];
        if (r) openReceiveDialog(r);
      });
    }
    if (appEl && window.MutationObserver) {
      new MutationObserver(scheduleStickyUpdate).observe(appEl, { childList: true, subtree: true });
    }

    session = loadSession();
    if (session) startApp(); else showLogin("");

    if ("serviceWorker" in navigator) {
      // 新版 service worker 接手時,自動重新載入一次,馬上換成新版畫面
      var hadController = !!navigator.serviceWorker.controller;
      var reloaded = false;
      navigator.serviceWorker.addEventListener("controllerchange", function () {
        if (!hadController) { hadController = true; return; } // 第一次安裝不必重載
        if (reloaded) return;
        reloaded = true;
        location.reload();
      });
      navigator.serviceWorker
        .register("service-worker.js", { updateViaCache: "none" })
        .then(function (reg) {
          // 開啟時、以及從背景切回前景時,主動檢查是否有新版
          var check = function () { reg.update().catch(function () {}); };
          check();
          document.addEventListener("visibilitychange", function () {
            if (document.visibilityState === "visible") check();
          });
        })
        .catch(function () {});
    }
  });
})();
