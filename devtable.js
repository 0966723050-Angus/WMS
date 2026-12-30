// 裝置構成表(#/dev):清單 / 匯入 / 編輯 / 匯出。
// 檔案放在雲端硬碟「裝置構成表」資料夾(與 ATK 專案履歷網站共用),檔名「專案代號 專案名稱.xlsx」,經 Apps Script 讀寫。
// Excel 版面:B4 專案代號、D4 專案名稱、G4 數量;第 6 列標題(A6=項次);第 7 列起 A~M 資料。
// 只改有修改的儲存格,版面/圖片/隱藏工作表原樣保留(zip 用 vendor/xlsx 內建的 CFB)。
(function () {
  "use strict";
  var NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  var NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  var XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  var COLS = "ABCDEFGHIJKLM".split("");
  var DATE_COL = "H";               // 期限
  var NUM_COLS = ["A", "F", "G"];   // 項次、數量、出圖順序
  var EPOCH = Date.UTC(1899, 11, 30);

  // ---------- Excel ----------
  function els(el, name) { return Array.prototype.filter.call(el.childNodes, function (n) { return n.nodeType === 1 && n.localName === name; }); }
  function tags(doc, name) { return Array.prototype.slice.call(doc.getElementsByTagNameNS(NS, name)); }
  function colNo(ref) { var n = 0, s = /^[A-Z]+/.exec(ref)[0]; for (var i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64; return n; }
  function isoDate(serial) { return new Date(EPOCH + Math.floor(serial) * 86400000).toISOString().slice(0, 10); }

  function openBook(bytes) {
    var cfb = XLSX.CFB.read(new Uint8Array(bytes), { type: "array" });
    var docs = {}, touched = {};
    function entry(path) { return XLSX.CFB.find(cfb, "/" + path); }
    function doc(path) {
      if (!docs[path]) {
        var f = entry(path);
        if (!f) throw new Error("Excel 檔案中找不到 " + path);
        var d = new DOMParser().parseFromString(new TextDecoder("utf-8").decode(new Uint8Array(f.content)), "application/xml");
        if (d.getElementsByTagName("parsererror")[0]) throw new Error("Excel 檔案解析失敗");
        docs[path] = d;
      }
      return docs[path];
    }
    var rels = {};
    Array.prototype.forEach.call(doc("xl/_rels/workbook.xml.rels").getElementsByTagName("Relationship"), function (r) {
      var t = r.getAttribute("Target");
      rels[r.getAttribute("Id")] = t.charAt(0) === "/" ? t.slice(1) : "xl/" + t;
    });
    var sheets = tags(doc("xl/workbook.xml"), "sheet").map(function (s) {
      return { name: s.getAttribute("name"), path: rels[s.getAttributeNS(NS_R, "id")] };
    });
    var sst = [];
    function text(el) { return tags(el, "t").filter(function (t) { return t.parentNode.localName !== "rPh"; }).map(function (t) { return t.textContent; }).join(""); }
    if (entry("xl/sharedStrings.xml")) sst = tags(doc("xl/sharedStrings.xml"), "si").map(text);
    return {
      sheets: sheets, doc: doc,
      value: function (c) {
        var t = c.getAttribute("t");
        if (t === "inlineStr") return text(c);
        var v = els(c, "v")[0];
        if (!v) return "";
        if (t === "s") return sst[+v.textContent] || "";
        if (t === "str" || t === "e" || t === "b") return v.textContent;
        return Number(v.textContent);
      },
      touch: function (path) { touched[path] = true; },
      bytes: function () {
        Object.keys(touched).forEach(function (path) {
          var xml = new XMLSerializer().serializeToString(docs[path]).replace(/^<\?xml[^>]*\?>\s*/, "");
          var u8 = new TextEncoder().encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + xml);
          var f = entry(path);
          f.content = u8;
          f.size = u8.length;
        });
        return new Uint8Array(XLSX.CFB.write(cfb, { fileType: "zip", type: "array", compression: true }));
      }
    };
  }

  function parse(bytes) {
    var book = openBook(bytes), out = [];
    book.sheets.forEach(function (s) {
      var grid = {};
      tags(book.doc(s.path), "row").forEach(function (row) {
        var v = {};
        els(row, "c").forEach(function (c) { v[c.getAttribute("r").replace(/\d+$/, "")] = book.value(c); });
        grid[+row.getAttribute("r")] = v;
      });
      function at(r, c) { var x = (grid[r] || {})[c]; return x === undefined ? "" : String(x).trim(); }
      if (at(6, "A") !== "項次") return;
      var rows = [], free = [];
      Object.keys(grid).map(Number).sort(function (a, b) { return a - b; }).forEach(function (r) {
        if (r < 7) return;
        var vals = {}, any = false;
        COLS.forEach(function (c) {
          var x = grid[r][c];
          x = x === undefined ? "" : x;
          if (c === DATE_COL && typeof x === "number") x = isoDate(x);
          else if (c === DATE_COL) x = String(x).replace(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/, function (m, y, mo, d) { return y + "-" + ("0" + mo).slice(-2) + "-" + ("0" + d).slice(-2); });
          vals[c] = String(x);
          if (vals[c] !== "") any = true;
        });
        if (any) rows.push({ r: r, v: vals }); else free.push(r);
      });
      out.push({ name: s.name, rows: rows, free: free, code: at(4, "B"), title: at(4, "D"), qty: at(4, "G"), headers: COLS.map(function (c) { return at(6, c); }) });
    });
    return out;
  }

  // 日期儲存格:沿用原樣式,只把數字格式換成 yyyy/m/d
  function dateStyle(book, base) {
    var doc = book.doc("xl/styles.xml"), root = doc.documentElement;
    var numFmts = els(root, "numFmts")[0];
    var code = "yyyy/m/d", id = null, max = 175;
    if (!numFmts) { numFmts = doc.createElementNS(NS, "numFmts"); root.insertBefore(numFmts, root.firstElementChild); }
    els(numFmts, "numFmt").forEach(function (f) {
      max = Math.max(max, +f.getAttribute("numFmtId"));
      if (f.getAttribute("formatCode") === code) id = f.getAttribute("numFmtId");
    });
    if (!id) {
      id = String(max + 1);
      var f = doc.createElementNS(NS, "numFmt");
      f.setAttribute("numFmtId", id);
      f.setAttribute("formatCode", code);
      numFmts.appendChild(f);
      numFmts.setAttribute("count", String(els(numFmts, "numFmt").length));
      book.touch("xl/styles.xml");
    }
    var cellXfs = els(root, "cellXfs")[0], xfs = els(cellXfs, "xf"), src = xfs[+base || 0];
    if (src.getAttribute("numFmtId") === id) return String(+base || 0);
    var xf = src.cloneNode(true);
    xf.setAttribute("numFmtId", id);
    xf.setAttribute("applyNumberFormat", "1");
    cellXfs.appendChild(xf);
    cellXfs.setAttribute("count", String(xfs.length + 1));
    book.touch("xl/styles.xml");
    return String(xfs.length);
  }

  // 原欄寬放不下日期會顯示 ####
  function widen(doc, ci, min) {
    var cols = tags(doc, "cols")[0];
    if (!cols) return;
    var hit = els(cols, "col").filter(function (c) { return +c.getAttribute("min") <= ci && +c.getAttribute("max") >= ci; })[0];
    if (hit && +hit.getAttribute("width") >= min) return;
    function part(a, b, width) {
      var c = hit ? hit.cloneNode(false) : doc.createElementNS(NS, "col");
      c.setAttribute("min", a);
      c.setAttribute("max", b);
      if (width) { c.setAttribute("width", width); c.setAttribute("customWidth", "1"); }
      return c;
    }
    if (!hit) {
      cols.insertBefore(part(ci, ci, min), els(cols, "col").filter(function (x) { return +x.getAttribute("min") > ci; })[0] || null);
      return;
    }
    var lo = +hit.getAttribute("min"), hi = +hit.getAttribute("max");
    if (lo < ci) cols.insertBefore(part(lo, ci - 1), hit);
    cols.insertBefore(part(ci, ci, min), hit);
    if (hi > ci) cols.insertBefore(part(ci + 1, hi), hit);
    cols.removeChild(hit);
  }

  // changes:{ 工作表名: { H7: "2026-12-31" } }
  function apply(bytes, changes) {
    var book = openBook(bytes);
    Object.keys(changes).forEach(function (name) {
      var sheet = book.sheets.filter(function (s) { return s.name === name; })[0];
      if (!sheet) throw new Error("雲端檔案已沒有工作表「" + name + "」");
      var doc = book.doc(sheet.path), rows = tags(doc, "row");
      Object.keys(changes[name]).forEach(function (ref) {
        var col = ref.replace(/\d+$/, ""), r = ref.slice(col.length);
        var row = rows.filter(function (x) { return x.getAttribute("r") === r; })[0];
        if (!row) throw new Error("工作表「" + name + "」找不到第 " + r + " 列");
        var c = els(row, "c").filter(function (x) { return x.getAttribute("r") === ref; })[0];
        if (!c) {
          c = doc.createElementNS(NS, "c");
          c.setAttribute("r", ref);
          row.insertBefore(c, els(row, "c").filter(function (x) { return colNo(x.getAttribute("r")) > colNo(ref); })[0] || null);
        }
        while (c.firstChild) c.removeChild(c.firstChild);
        c.removeAttribute("t");
        var value = String(changes[name][ref]);
        if (value === "") return;
        var num = null;
        var m = col === DATE_COL && /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
        if (m) {
          num = (Date.UTC(+m[1], +m[2] - 1, +m[3]) - EPOCH) / 86400000;
          c.setAttribute("s", dateStyle(book, c.getAttribute("s")));
          widen(doc, colNo(ref), 11.5);
        } else if (NUM_COLS.indexOf(col) >= 0 && /^-?\d+(\.\d+)?$/.test(value)) num = Number(value);
        var node = doc.createElementNS(NS, num === null ? "is" : "v");
        if (num === null) {
          c.setAttribute("t", "inlineStr");
          var t = doc.createElementNS(NS, "t");
          t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
          t.textContent = value;
          node.appendChild(t);
        } else node.textContent = String(num);
        c.appendChild(node);
      });
      book.touch(sheet.path);
    });
    return book.bytes();
  }

  // ---------- 畫面 ----------
  var ui = null;           // { api, esc, toast, canEdit }(由 app.js 傳入;canEdit = 可匯入/修改,伺服器也會檢查)
  var draft = null;        // { code, file, sheets, changes }:有未儲存修改時,離開再回來仍保留
  var query = "";

  function toBase64(u8) { var s = ""; for (var i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); }
  function fromBase64(s) { return Uint8Array.from(atob(s), function (ch) { return ch.charCodeAt(0); }); }
  function call(action, payload) {
    return ui.api(action, payload).then(function (res) {
      if (!res.ok) throw new Error(res.error || "操作失敗");
      return res;
    });
  }
  function fileInfo(f) {
    var m = /^([A-Z]{2}-\d{7})\s*(.*)\.xlsx$/i.exec(f.name);
    return m && { id: f.id, code: m[1].toUpperCase(), name: m[2], updated: f.updated };
  }
  // 上次讀到的清單和檔案存在本機:開頁先顯示,再背景核對(Apps Script 一次要 1~4 秒)
  var LIST_KEY = "wms-dev-list", FILE_KEY = "wms-dev-file:", MAX_CACHED = 1500000;
  function getStored(key) { try { return JSON.parse(localStorage.getItem(key)); } catch (e) { return null; } }
  function setStored(key, v) { try { localStorage.setItem(key, JSON.stringify(v)); } catch (e) { /* 存不下就下次再抓 */ } }
  function storeFile(id, updated, b64) {
    if (b64.length <= MAX_CACHED) setStored(FILE_KEY + id, { updated: updated, data: b64 });
    else localStorage.removeItem(FILE_KEY + id);
  }
  function clearCache() {   // 登出時清掉
    Object.keys(localStorage).forEach(function (k) { if (k.indexOf("wms-dev-") === 0) localStorage.removeItem(k); });
    draft = null;
  }
  function list() {
    return call("dev_list").then(function (res) {
      var seen = {};
      var files = res.files.map(fileInfo).filter(function (f) { // 伺服器已依修改時間新到舊:同代號取最新
        if (!f || seen[f.code]) return false;
        return (seen[f.code] = true);
      }).sort(function (a, b) { return b.code.slice(3).localeCompare(a.code.slice(3)) || a.code.localeCompare(b.code); });
      setStored(LIST_KEY, files);
      return files;
    });
  }
  function download(id) {
    return call("dev_get", { id: id }).then(function (res) {
      storeFile(id, res.updated, res.data);
      return { bytes: fromBase64(res.data), updated: res.updated };
    });
  }
  // 清單用:{ 專案代號: [各列的產品品號] }。檔案沒改過就用上次解析的結果,不重新下載
  var ASM_KEY = "wms-dev-asm";
  function asmCodes(files) {
    var cache = getStored(ASM_KEY) || {}, next = {}, out = {};
    return files.reduce(function (chain, f) {
      return chain.then(function () {
        var hit = cache[f.id];
        // 本機沒有檔案內容時也下載一次:之後點進構成表就不用等
        if (hit && hit.updated === f.updated && (hit.big || getStored(FILE_KEY + f.id))) { next[f.id] = hit; out[f.code] = hit.codes; return; }
        return download(f.id).then(function (d) {
          var codes = [];
          parse(d.bytes).forEach(function (s) {
            s.rows.forEach(function (row) { var c = row.v.D.trim().toUpperCase(); if (c) codes.push(c); });
          });
          next[f.id] = { updated: f.updated, codes: codes, big: !getStored(FILE_KEY + f.id) };
          out[f.code] = codes;
        }).catch(function () { /* 這一個讀不到就不顯示,其他照常 */ });
      });
    }, Promise.resolve()).then(function () {
      setStored(ASM_KEY, next);
      return out;
    });
  }
  // 表定 = 構成表有產品品號的列數;實際 = 其中該專案已開製令(製令的產品品號相同)的列數
  function countHtml(f, codes) {
    var made = {};
    ui.projects.forEach(function (p) {
      if (p.code.toUpperCase() !== f.code) return;
      p.orders.forEach(function (o) { made[String(o.productCode || "").trim().toUpperCase()] = true; });
    });
    var actual = codes.filter(function (c) { return made[c]; }).length;
    return '<div class="project-meta"><span class="dev-mo">製令: <span class="n-plan">表定' + codes.length + '</span> <span class="n-actual">實際' + actual + '</span></span></div>';
  }
  function dirty() { return !!draft && Object.keys(draft.changes).length > 0; }
  function here(hash) { return location.hash === hash; }

  function trackHeight(el, target, name) {
    new ResizeObserver(function () { if (el.offsetHeight) target.style.setProperty(name, el.offsetHeight + "px"); }).observe(el);
  }

  function renderList(app) {
    var hash = location.hash;
    var esc = ui.esc;
    app.innerHTML =
      '<div class="dev-top"><div class="page-title-row"><h1 class="page-title">裝置構成表<span class="sub" id="dev-count"></span></h1>' +
        (ui.canEdit ? '<button type="button" class="btn btn-sm" id="dev-import">匯入</button>' +
          '<input type="file" id="dev-file" accept=".xlsx" hidden />' : '') + '</div>' +
      '<div class="toolbar"><div class="search-wrap"><input type="search" id="dev-search" placeholder="專案代號 / 專案名稱" autocomplete="off" value="' + esc(query) + '" /></div></div></div>' +
      '<div class="project-list" id="dev-list"><div class="skeleton">載入清單中…</div></div>';
    var box = app.querySelector("#dev-list"), search = app.querySelector("#dev-search");
    var files = getStored(LIST_KEY), asm = {}, saved = getStored(ASM_KEY) || {};
    (files || []).forEach(function (f) { if (saved[f.id]) asm[f.code] = saved[f.id].codes; });
    function paint() {
      if (!files) return;
      var q = query.trim().toLowerCase();
      var hit = files.filter(function (f) { return (f.code + " " + f.name).toLowerCase().indexOf(q) >= 0; });
      app.querySelector("#dev-count").textContent = "共 " + files.length + " 個專案";
      box.innerHTML = hit.map(function (f) {
        return '<div class="project-card"><a class="project-card-head" href="#/dev/' + encodeURIComponent(f.code) + '"><div class="project-card-main">' +
          '<span class="project-code-link">' + esc(f.code) + '</span><span class="project-name">' + esc(f.name) + '</span></div>' +
          (asm[f.code] ? countHtml(f, asm[f.code]) : '') + '</a></div>';
      }).join("") || '<div class="empty-state">' + (files.length ? "沒有符合的專案" : "還沒有裝置構成表" + (ui.canEdit ? ",按右上「匯入」加入 Excel 檔" : "")) + '</div>';
    }
    function load() {
      return list().then(function (r) {
        files = r;
        if (here(hash)) paint();
        asmCodes(r).then(function (m) { asm = m; if (here(hash)) paint(); });
      }, function (e) {
        if (!here(hash)) return;
        if (files) ui.toast(e.message);
        else box.innerHTML = '<div class="empty-state">' + esc(e.message) + '</div>';
      });
    }
    search.addEventListener("input", function () { query = search.value; paint(); });
    trackHeight(app.querySelector(".dev-top"), app, "--dev-top");
    var input = app.querySelector("#dev-file"), btn = app.querySelector("#dev-import");
    if (btn) btn.addEventListener("click", function () { input.click(); });
    if (input) input.addEventListener("change", function () {
      var file = input.files[0];
      input.value = "";
      if (!file) return;
      btn.disabled = true;
      btn.textContent = "匯入中…";
      importFile(file).then(function (msg) { if (msg) { ui.toast(msg); return load(); } })
        .catch(function (e) { ui.toast(e.message); })
        .then(function () { btn.disabled = false; btn.textContent = "匯入"; });
    });
    paint();
    load();
  }

  function importFile(file) {
    if (file.size > 5 * 1024 * 1024) return Promise.reject(new Error("檔案超過 5 MB"));
    return file.arrayBuffer().then(function (buf) {
      var sheets = parse(buf);
      if (!sheets.length) throw new Error("這個檔案沒有裝置構成表(第 6 列需為「項次」標題)");
      var code = sheets[0].code.toUpperCase();
      if (!/^[A-Z]{2}-\d{7}$/.test(code)) throw new Error("B4 的專案代號格式不對:「" + code + "」");
      var name = (code + " " + sheets[0].title.replace(/[\\/:*?"<>|]/g, "_")).trim() + ".xlsx";
      return list().then(function (files) {
        var old = files.filter(function (f) { return f.code === code; })[0];
        var warns = [];
        var fromName = file.name.slice(0, 10).toUpperCase();
        if (fromName !== code) warns.push("檔名前 10 碼「" + fromName + "」與 B4「" + code + "」不同,以 B4 為準。");
        if (sheets.some(function (s) { return s.code.toUpperCase() !== code; })) warns.push("各工作表的 B4 專案代號不一致。");
        if (old) warns.push(code + " 已匯入過,新檔會取代網站上的內容(含網站上做過的修改)。");
        if (warns.length && !window.confirm(warns.join("\n") + "\n\n要匯入嗎?")) return "";
        return call("dev_put", { id: old ? old.id : "", base: old ? old.updated : 0, name: name, data: toBase64(new Uint8Array(buf)) })
          .then(function () {
            if (old) localStorage.removeItem(FILE_KEY + old.id);
            if (draft && draft.code === code) draft = null;
            return "已匯入 " + code + "(" + sheets.length + " 張構成表)";
          });
      });
    });
  }

  function renderDetail(app, code) {
    var hash = location.hash;
    var head = '<div class="breadcrumb"><a href="#/">首頁</a> / <a href="#/dev">裝置構成表</a> / ' + ui.esc(code) + '</div>';
    if (!ui.canEdit) draft = null; // 權限被拿掉:未儲存的修改不再保留
    if (dirty() && draft.code === code) { paintDetail(app, head); return; }
    var shown = null;   // 畫面上這份的檔案版本
    function find(files) { return (files || []).filter(function (f) { return f.code === code; })[0]; }
    function show(file, bytes, updated) {
      draft = { code: code, file: file, sheets: parse(bytes), changes: {} };
      shown = updated;
      paintDetail(app, head);
    }
    var cachedFile = find(getStored(LIST_KEY)), stored = cachedFile && getStored(FILE_KEY + cachedFile.id);
    if (stored) {
      try { show(cachedFile, fromBase64(stored.data), stored.updated); } catch (e) { shown = null; }
    }
    if (shown === null) app.innerHTML = head + '<div class="skeleton">下載資料中…</div>';
    list().then(function (files) {
      var file = find(files);
      if (!file) throw new Error("沒有 " + code + " 的裝置構成表");
      if (shown === file.updated) return;
      return download(file.id).then(function (d) {
        // 已經開始改字就不重畫;儲存時本來就是套用到最新檔
        if (here(hash) && !(dirty() && draft.code === code)) show(file, d.bytes, d.updated);
      });
    }).catch(function (e) {
      if (!here(hash)) return;
      if (shown !== null) ui.toast(e.message);
      else app.innerHTML = head + '<div class="empty-state">' + ui.esc(e.message) + '</div>';
    });
  }

  function paintDetail(app, head) {
    var d = draft, esc = ui.esc;
    app.innerHTML = '<div class="dev-top">' + head +
      '<div class="page-title-row"><h1 class="page-title">裝置構成表<span class="sub">' + esc(d.file.code + " " + d.file.name) + '</span></h1>' +
        '<div class="dev-actions"><button type="button" class="btn btn-sm btn-secondary" id="dev-export">匯出</button>' +
        (ui.canEdit ? '<button type="button" class="btn btn-sm" id="dev-save">儲存</button>' : '') + '</div></div></div>';
    trackHeight(app.querySelector(".dev-top"), app, "--dev-top");
    var save = app.querySelector("#dev-save"), exp = app.querySelector("#dev-export");
    function mark() { if (!save) return; save.disabled = !dirty(); save.textContent = "儲存"; }

    d.sheets.forEach(function (s) {
      var wrap = document.createElement("section");
      wrap.className = "dev-sheet";
      wrap.innerHTML =
        '<div class="dev-head">' + (d.sheets.length > 1 ? '<span class="badge-count">' + esc(s.name) + '</span>' : '') +
          '<span>專案代號 <b>' + esc(s.code) + '</b></span><span>專案名稱 <b>' + esc(s.title) + '</b></span><span>數量 <b>' + esc(s.qty) + '</b></span></div>' +
        '<table class="dev-table"><thead><tr>' + s.headers.map(function (t, i) { return '<th class="dc-' + COLS[i] + '">' + esc(t) + '</th>'; }).join("") +
        '</tr></thead><tbody></tbody></table>' +
        '<button type="button" class="btn btn-sm btn-secondary dev-more">＋ 新增列</button>';
      var body = wrap.querySelector("tbody"), more = wrap.querySelector(".dev-more");
      var saved = d.changes[s.name] || {};
      function addRow(r, vals) {
        var tr = document.createElement("tr");
        COLS.forEach(function (col, i) {
          var orig = vals[col] || "", ref = col + r;
          var td = document.createElement("td");
          td.className = "dc-" + col;
          td.setAttribute("data-label", s.headers[i]);
          var input = document.createElement("input");
          // 期限用日曆選單;原本填的不是日期(文字)時保留文字框,避免內容被清掉
          input.type = col === DATE_COL && (orig === "" || /^\d{4}-\d{2}-\d{2}$/.test(orig)) ? "date" : "text";
          input.setAttribute("aria-label", s.headers[i] + " 第 " + (r - 6) + " 列");
          input.value = ref in saved ? saved[ref] : orig;
          input.readOnly = !ui.canEdit;
          input.addEventListener("input", function () {
            var cells = d.changes[s.name] || (d.changes[s.name] = {});
            saved = cells;
            if (input.value === orig) delete cells[ref]; else cells[ref] = input.value;
            if (!Object.keys(cells).length) delete d.changes[s.name];
            mark();
          });
          td.appendChild(input);
          tr.appendChild(td);
        });
        body.appendChild(tr);
      }
      s.rows.forEach(function (row) { addRow(row.r, row.v); });
      // Excel 預先畫好格線的空白列;重畫時先補回已經填過字的那幾列
      var free = s.free.filter(function (r) {
        var used = Object.keys(saved).some(function (ref) { return ref.replace(/^[A-Z]+/, "") === String(r); });
        if (used) addRow(r, {});
        return !used;
      });
      more.hidden = !ui.canEdit || !free.length;
      more.addEventListener("click", function () { addRow(free.shift(), {}); more.hidden = !free.length; });
      app.appendChild(wrap);
      trackHeight(wrap.querySelector(".dev-head"), wrap, "--dev-head");
    });
    mark();

    // 下載最新檔、只套用這次改過的儲存格再存回;期間有人先存過,伺服器會退回
    if (save) save.addEventListener("click", function () {
      if (!dirty()) return;
      var sent = JSON.stringify(d.changes);
      save.disabled = true;
      save.textContent = "儲存中…";
      download(d.file.id).then(function (latest) {
        var out = apply(latest.bytes, JSON.parse(sent));
        return call("dev_put", { id: d.file.id, base: latest.updated, data: toBase64(out) }).then(function () {
          storeFile(d.file.id, 0, toBase64(out));   // 下次開頁先看到剛存的內容,再向伺服器核對
          ui.toast("已儲存");
          if (JSON.stringify(d.changes) !== sent) return; // 儲存中又改了字:保留畫面與修改
          d.sheets = parse(out);
          d.changes = {};
          if (draft === d && save.isConnected) paintDetail(app, head);
        });
      }).catch(function (e) { ui.toast(e.message); }).then(function () { if (save.isConnected) mark(); });
    });

    // 匯出:最新檔 + 畫面上尚未儲存的修改
    exp.addEventListener("click", function () {
      exp.disabled = true;
      download(d.file.id).then(function (latest) {
        var out = dirty() ? apply(latest.bytes, d.changes) : latest.bytes;
        var now = new Date();
        var ymd = now.getFullYear() + "-" + ("0" + (now.getMonth() + 1)).slice(-2) + "-" + ("0" + now.getDate()).slice(-2);
        var a = document.createElement("a");
        a.href = URL.createObjectURL(new Blob([out], { type: XLSX_MIME }));
        a.download = d.file.code + " " + d.file.name + "-" + ymd + ".xlsx";
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () { URL.revokeObjectURL(a.href); }, 10000);
      }).catch(function (e) { ui.toast(e.message); }).then(function () { exp.disabled = false; });
    });
  }

  window.addEventListener("beforeunload", function (e) { if (dirty()) { e.preventDefault(); e.returnValue = ""; } });

  window.WmsDev = {
    parse: parse,
    apply: apply,
    clearCache: clearCache,
    render: function (app, code, deps) {
      ui = deps;
      if (code) renderDetail(app, code); else renderList(app);
    }
  };
})();
