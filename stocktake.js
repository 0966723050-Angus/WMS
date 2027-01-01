// 庫存盤點:#/stk(首頁)、#/stk/m|q(待盤清單)、#/stk/<id>(盤點單)。清單與權限在 Apps Script(STK_*)。
(function () {
  "use strict";
  var ui;
  var pending = {};   // 尚未存上去的修改 { id: { 料號: row } }
  var saving = null;  // 進行中的儲存 Promise
  var KINDS = { m: { key: "M", title: "月度盤點", sub: "EL- 物料 · 每月 1 日產生", pick: "選擇月份" }, q: { key: "Q", title: "季度盤點", sub: "ML- 物料 · 1 月、7 月各產生兩季", pick: "選擇季度" } };

  function call(action, payload) {
    return ui.api(action, payload).then(function (res) {
      if (!res.ok) throw new Error(res.error || "讀取失敗");
      return res;
    });
  }
  function dueText(d) { var p = d.split("-"); return p[0] + "/" + Number(p[1]) + "/" + Number(p[2]); }
  // 列表列沿用首頁專案一覽的樣式(.project-list)
  function row(tag, href, body, meta) {
    return '<div class="project-card"><' + tag + ' class="project-card-head"' + (href ? ' href="' + href + '"' : '') + '>' + body + meta + '</' + tag + '></div>';
  }
  function main(tag, href, title, sub) {
    return '<' + tag + ' class="project-card-main"' + (href ? ' href="' + href + '"' : '') + '><span class="project-code-link">' + title + '</span><span class="project-name">' + sub + '</span></' + tag + '>';
  }
  function crumb(tail) { return '<div class="breadcrumb"><a href="#/">首頁</a> / ' + tail + '</div>'; }

  // 庫存數量大於盤點數量 = 少了 = 盤虧(紅);盤點數量較多 = 盤盈(藍)
  function result(q, cnt) {
    if (cnt === null) return "";
    var diff = Math.round((cnt - q) * 10000);
    return diff === 0 ? "正確" : diff > 0 ? "盤盈" : "盤虧";
  }
  var CLS = { "正確": "stk-ok", "盤盈": "stk-over", "盤虧": "stk-short" };

  function flush() {
    if (saving) return saving.then(flush);
    var id = Object.keys(pending)[0];
    if (!id) return Promise.resolve();
    var batch = pending[id];
    delete pending[id];
    saving = call("stk_save", { id: id, rows: Object.keys(batch).map(function (c) { return batch[c]; }) })
      .then(function () { saving = null; }, function (e) {
        saving = null;
        pending[id] = Object.assign(batch, pending[id] || {});   // 留著,下次修改或按確認時重送
        throw e;
      });
    return saving.then(flush);
  }
  window.addEventListener("beforeunload", function (e) { if (saving || Object.keys(pending).length) { e.preventDefault(); e.returnValue = ""; } });

  // 只在使用者還停在同一頁時才畫上去
  function load(app, action, payload, paint) {
    var hash = location.hash;
    app.innerHTML = crumb("庫存盤點") + '<div class="skeleton">載入中…</div>';
    flush().catch(function (e) { ui.toast("尚未儲存:" + e.message); })
      .then(function () { return call(action, payload); })
      .then(function (res) { if (location.hash === hash) paint(res); })
      .catch(function (e) { if (location.hash === hash) app.innerHTML = crumb("庫存盤點") + '<div class="empty-state">' + ui.esc(e.message) + '</div>'; });
  }

  function renderHome(app) {
    app.innerHTML = '<div class="stk-head"><h1 class="page-title">庫存盤點</h1><button type="button" class="btn btn-sm stk-query">盤點記錄</button></div>' +
      '<div class="toolbar stk-history" hidden>' +
        '<select class="stk-pick stk-cat" aria-label="類別"><option value="">選擇類別…</option><option value="m">月盤點</option><option value="q">季盤點</option></select>' +
        '<select class="stk-pick stk-period" aria-label="週期項目" disabled></select></div>' +
      '<div class="project-list stk-list">' + Object.keys(KINDS).map(function (k) {
        return row("a", "#/stk/" + k, main("div", "", KINDS[k].title, KINDS[k].sub),
          '<div class="project-meta"><svg class="chevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 6l6 6-6 6"/></svg></div>');
      }).join("") + '</div>';
    var btn = app.querySelector(".stk-query"), box = app.querySelector(".stk-history");
    var cat = app.querySelector(".stk-cat"), period = app.querySelector(".stk-period"), tasks = [];
    function fill() {
      var kind = KINDS[cat.value];
      var list = kind ? tasks.filter(function (t) { return t.id.charAt(0) === kind.key; }) : [];
      var hint = !kind ? "週期項目" : list.length ? kind.pick + "…" : "還沒有紀錄";
      period.innerHTML = '<option value="">' + hint + '</option>' + list.map(function (t) {
        return '<option value="' + t.id + '">' + ui.esc(t.title) + (t.doneAt ? "(已完成)" : "(盤點中)") + '</option>';
      }).join("");
      period.disabled = !list.length;
    }
    fill();
    cat.addEventListener("change", fill);
    period.addEventListener("change", function () { if (period.value) location.hash = "#/stk/" + period.value; });
    btn.addEventListener("click", function () {
      if (!box.hidden) { box.hidden = true; return; }
      btn.disabled = true;
      call("stk_list").then(function (res) {
        tasks = res.tasks.slice().reverse();
        fill();
        box.hidden = false;
        cat.focus();
      }).catch(function (e) { ui.toast(e.message); }).then(function () { btn.disabled = false; });
    });
  }

  function renderList(app, kind) {
    load(app, "stk_list", {}, function (res) {
      var list = res.tasks.filter(function (t) { return t.id.charAt(0) === KINDS[kind].key && !t.doneAt; });
      app.innerHTML = crumb('<a href="#/stk">庫存盤點</a> / ' + KINDS[kind].title) + '<h1 class="page-title">' + KINDS[kind].title + '</h1>' +
        (list.length ? '<div class="project-list stk-list">' + list.map(function (t) {
          return row("a", "#/stk/" + t.id, main("div", "", ui.esc(t.title), "期限:" + dueText(t.due)),
            '<div class="project-meta"><span class="badge-count">已盤 ' + t.counted + ' / ' + t.n + '</span>' +
            '<svg class="chevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 6l6 6-6 6"/></svg></div>');
        }).join("") + '</div>' : '<div class="empty-state">目前沒有待盤點的項目</div>');
    });
  }

  function renderTask(app, id) {
    load(app, "stk_get", { id: id }, function (res) { paintTask(app, res.task, res.items); });
  }

  function paintTask(app, task, items) {
    var kind = task.id.charAt(0) === "M" ? "m" : "q";
    var editable = ui.canEdit && !task.doneAt;
    var stock = {};
    ui.stock.forEach(function (s) { if (!(s.code in stock)) stock[s.code] = s.stockQty; });
    // 已填盤點數量或已完成:用填寫當下記錄的庫存;還沒盤:顯示目前庫存
    items.forEach(function (it) { if (!task.doneAt && it.cnt === null && it.c in stock) it.q = Number(stock[it.c]) || 0; });

    function cell(label, cls, html) { return '<td class="' + cls + '" data-label="' + label + '">' + html + '</td>'; }
    app.innerHTML = crumb('<a href="#/stk">庫存盤點</a> / <a href="#/stk/' + kind + '">' + KINDS[kind].title + '</a>') +
      '<div class="page-title-sticky stk-head"><div><h1 class="page-title">' + ui.esc(task.title) + '</h1>' +
        '<div class="stk-sub">期限:' + dueText(task.due) +
        (task.doneAt ? ' · ' + ui.esc(task.doneByName) + ' 已於 ' + new Date(task.doneAt).toLocaleDateString("zh-TW") + ' 確認完成' : '') + '</div></div>' +
        (editable ? '<button type="button" class="btn btn-sm stk-confirm">盤點結束</button>' : '') + '</div>' +
      '<div class="toolbar"><div class="search-wrap"><input type="search" class="stk-f-code" placeholder="篩選品號" aria-label="篩選品號" autocomplete="off"></div>' +
        '<select class="stk-f-res" aria-label="篩選盤點結果"><option value="">盤點結果:全部</option><option>正確</option><option>盤盈</option><option>盤虧</option><option>未盤點</option></select>' +
        '<span class="stk-count"></span></div>' +
      '<div class="table-wrap stk-wrap"><table class="data-table stk-table"><thead><tr><th>料號</th><th>品名</th><th>規格</th><th>庫存數量</th><th>盤點數量</th><th>盤點結果</th><th>備註</th></tr></thead><tbody>' +
      items.map(function (it, i) {
        var r = result(it.q, it.cnt);
        return '<tr data-i="' + i + '">' + cell("料號", "stk-code", ui.esc(it.c)) + cell("品名", "", ui.esc(it.n)) + cell("規格", "stk-spec", ui.esc(it.s)) +
          cell("庫存數量", "stk-num", it.q) +
          cell("盤點數量", "stk-num", editable ? '<input type="number" class="stk-cnt" min="0" step="any" inputmode="decimal" aria-label="盤點數量 ' + ui.esc(it.c) + '" value="' + (it.cnt === null ? "" : it.cnt) + '"><button type="button" class="btn btn-sm stk-fill' + (r ? " on" : "") + '" aria-label="正確 ' + ui.esc(it.c) + '">正確</button>' : (it.cnt === null ? "" : it.cnt)) +
          cell("盤點結果", "stk-res " + (CLS[r] || ""), r) +
          cell("備註", "", editable ? '<input type="text" class="stk-note" maxlength="200" aria-label="備註 ' + ui.esc(it.c) + '" value="' + ui.esc(it.note) + '">' : ui.esc(it.note)) + '</tr>';
      }).join("") + '</tbody></table></div>';

    var rows = app.querySelectorAll(".stk-table tbody tr");
    var fCode = app.querySelector(".stk-f-code"), fRes = app.querySelector(".stk-f-res"), count = app.querySelector(".stk-count");
    function filter() {
      var code = fCode.value.trim().toUpperCase(), want = fRes.value, shown = 0;
      items.forEach(function (it, i) {
        var ok = it.c.toUpperCase().indexOf(code) >= 0 && (!want || (result(it.q, it.cnt) || "未盤點") === want);
        rows[i].hidden = !ok;
        if (ok) shown++;
      });
      var done = items.filter(function (it) { return it.cnt !== null; }).length;
      count.textContent = "顯示 " + shown + " 項 · 已盤 " + done + " / " + items.length;
    }
    fCode.addEventListener("input", filter);
    fRes.addEventListener("change", filter);
    filter();

    app.querySelector(".stk-table").addEventListener("change", function (e) {
      var tr = e.target.closest("tr"), it = items[tr.getAttribute("data-i")];
      if (e.target.classList.contains("stk-cnt")) {
        var v = e.target.value.trim();
        if (e.target.validity.badInput || (v !== "" && !(Number(v) >= 0))) { ui.toast("盤點數量要是 0 以上的數字"); e.target.value = it.cnt === null ? "" : it.cnt; return; }
        it.cnt = v === "" ? null : Number(v);
        var r = result(it.q, it.cnt), td = tr.querySelector(".stk-res");
        td.textContent = r;
        td.className = "stk-res " + (CLS[r] || "");
        tr.querySelector(".stk-fill").classList.toggle("on", !!r);   // 有盤點結果:正確鍵反白
        filterCountOnly();
      } else {
        it.note = e.target.value;
      }
      (pending[task.id] = pending[task.id] || {})[it.c] = { c: it.c, cnt: it.cnt, note: it.note, q: it.q };
      flush().catch(function (err) { ui.toast("儲存失敗:" + err.message); });
    });
    // 「正確」鍵:帶入庫存數量,走同一個 change 儲存流程
    app.querySelector(".stk-table").addEventListener("click", function (e) {
      var btn = e.target.closest(".stk-fill");
      if (!btn) return;
      var input = btn.previousElementSibling;
      input.value = items[btn.closest("tr").getAttribute("data-i")].q;
      input.dispatchEvent(new Event("change", { bubbles: true }));
    });
    // 編輯中不重新套用篩選(剛填的列不要當場消失),只更新已盤筆數
    function filterCountOnly() {
      var done = items.filter(function (it) { return it.cnt !== null; }).length;
      count.textContent = count.textContent.replace(/已盤 \d+/, "已盤 " + done);
    }

    var confirmBtn = app.querySelector(".stk-confirm");
    if (confirmBtn) confirmBtn.addEventListener("click", function () {
      var left = items.filter(function (it) { return it.cnt === null; }).length;
      if (left) { ui.toast("還有 " + left + " 項沒填盤點數量,不能確認"); fCode.value = ""; fRes.value = "未盤點"; filter(); return; }
      if (!window.confirm("確認完成「" + task.title + "」?\n確認後會從待盤清單移除,之後只能查詢、不能修改。")) return;
      confirmBtn.disabled = true;
      flush().then(function () { return call("stk_confirm", { id: task.id }); })
        .then(function () { ui.toast("已確認完成"); location.hash = "#/stk/" + kind; })
        .catch(function (e) { ui.toast(e.message); confirmBtn.disabled = false; });
    });
  }

  window.WmsStk = {
    result: result,
    render: function (app, sub, deps) {
      ui = deps;
      if (KINDS[sub]) renderList(app, sub);
      else if (/^[MQ]-/.test(sub)) renderTask(app, sub);
      else renderHome(app);
    }
  };
})();
