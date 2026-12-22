"""ERP 簽核(skill erp-approval)前後的收尾工具:記下這一批要簽核的表單,簽核完成後比對結果並回報到釘釘 / 網站。

流程:
  網頁按「確認」-> apply_edits 把表單寫進 WMS.xlsx「待簽核清單」-> 留下通知檔 sign_approval_pending.json
  -> 監看器(puri09_watch.py)印出 SIGN_APPROVAL_REQUEST,喚醒 Claude 去跑 skill erp-approval。

  python -I sign_result.py begin
      在跑 erp-approval 之前執行:把工作表目前所有列存成這一批的快照(sign_batch.json),清掉各列舊的「狀態」,
      並刪除通知檔。印出一行 JSON(count=這一批幾張)。
  python -I sign_result.py finish [--done "程式|單別|單號,..."] [--fail "程式|單別|單號=原因;..."]
      (帶 --done / --fail 時,會先把結果寫回工作表:--done 的列刪除、--fail 的列在「狀態」寫原因,備份、存檔、同步雲端硬碟都一併做完;
       erp-approval 用這個一次完成「回寫 + 回報」,不必另外寫 Python。)
      erp-approval 跑完之後執行:和快照比對 ——
        已不在工作表 = 簽核成功;還在、「狀態」有字 = 失敗(原因就是狀態內容);還在、狀態空白 = 未處理。
      把結果整理成一則訊息送到釘釘(edit_config.json 的 dingtalkWebhook),同時回報給網站的簽核狀態,最後刪掉快照。
      印出一行 JSON(成功 / 失敗 / 未處理張數與是否已送釘釘)。
  python -I sign_result.py status
      看目前有沒有待處理的簽核(通知檔)與進行中的批次。
"""
import json
import os
import sys
import time

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

try:   # 主控台預設是 cp950,輸出含特殊符號時會出錯;一律用 UTF-8
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

import dingtalk_notify as dn  # noqa: E402
import sign_sheet as ss  # noqa: E402

MASTER = os.environ.get("SIGN_MASTER", r"C:\ATK\Project\AI Agent\WMS\WMS.xlsx")
DRIVE = os.environ.get("SIGN_DRIVE", r"C:\Users\angus.ad\我的雲端硬碟\ATK\WMS.xlsx")
CONFIG = os.environ.get("SIGN_CONFIG", os.path.join(HERE, "edit_config.json"))
WORK = os.environ.get("SIGN_WORK", HERE)
PENDING = os.path.join(WORK, "sign_approval_pending.json")
BATCH = os.path.join(WORK, "sign_batch.json")

COL = {h: i for i, h in enumerate(ss.HEADERS, start=1)}   # 欄位名稱 -> 欄號


def out(obj, code=0):
    import agent_safe   # 輸出給 Claude skill 看:過濾使用者輸入的文字(Claude Security F4)
    agent_safe.emit(obj)
    return code


def load_cfg():
    with open(CONFIG, encoding="utf-8-sig") as f:
        return json.load(f)


def _cell(ws, r, name):
    v = ws.cell(r, COL[name]).value
    return "" if v is None else str(v).strip()


def read_rows(ws):
    rows = []
    for r in range(2, ws.max_row + 1):
        d = {h: _cell(ws, r, h) for h in ss.HEADERS}
        if d["程式代碼"] and d["單別"] and d["單號"]:
            d["_row"] = r
            rows.append(d)
    return rows


def key_of(d):
    return "%s|%s|%s" % (d["程式代碼"], d["單別"], d["單號"])


def locked():
    d, n = os.path.split(MASTER)
    return os.path.exists(os.path.join(d, "~$" + n))


def cmd_status(argv):
    pend = None
    if os.path.exists(PENDING):
        with open(PENDING, encoding="utf-8") as f:
            pend = json.load(f)
    batch = None
    if os.path.exists(BATCH):
        with open(BATCH, encoding="utf-8") as f:
            batch = {"startedAt": json.load(f).get("startedAt")}
    return out({"ok": True, "pending": pend, "batch": batch})


def cmd_begin(argv):
    if locked():
        return out({"ok": False, "error": "WMS.xlsx 正被 Excel 開啟,請先關閉"}, 3)
    rows = ss.read_rows_ro(MASTER)   # 唯讀載入 0.03 秒(整本載入 5 秒)
    if rows is None:
        return out({"ok": True, "count": 0, "message": "沒有「待簽核清單」工作表"})
    if not rows:
        if os.path.exists(PENDING):
            os.remove(PENDING)
        return out({"ok": True, "count": 0, "message": "無待簽核項目"})
    items = [dict(d) for d in rows]
    with open(BATCH, "w", encoding="utf-8") as f:
        json.dump({"startedAt": int(time.time() * 1000), "items": items}, f, ensure_ascii=False)
    # 清掉舊的「狀態」,這一輪簽核後狀態有字就代表這一輪失敗
    cleared = sum(1 for d in rows if d["狀態"])
    if cleared and ss.fast_patch(MASTER, clear_status=True) is None:
        wb = openpyxl.load_workbook(MASTER)
        ws = wb[ss.SHEET]
        for d in read_rows(ws):
            c = ws.cell(d["_row"], COL["狀態"])
            if c.value not in (None, ""):
                c.value = None
        tmp = MASTER + ".signtmp"
        wb.save(tmp)
        os.replace(tmp, MASTER)
    if os.path.exists(PENDING):
        os.remove(PENDING)
    return out({"ok": True, "count": len(items), "clearedStatus": cleared,
                "items": [{"name": i["表單名稱"], "prog": i["程式代碼"], "doc": "%s-%s" % (i["單別"], i["單號"]), "vendor": i["廠商"]} for i in items]})


def reason_of(status):
    s = status.strip()
    for p in ("⚠ 失敗:", "⚠ 失敗：", "⚠", "失敗:", "失敗："):
        if s.startswith(p):
            s = s[len(p):].strip()
    return s or "原因不明"


FAX_PROGS = {"PURI07"}   # 核准確認成功後要傳真給廠商的程式(採購單)


def fax_done(done, cfg):
    """採購單在 ERP 確認成功後,用 po_fax.py 傳真給廠商(edit_config.json 的 poFaxEnabled 要是 true)。
    回傳 {key_of(item): po_fax 的結果 dict}。每張獨立執行,一張失敗不影響其他張。"""
    res = {}
    if not cfg.get("poFaxEnabled"):
        return res
    import subprocess
    from concurrent.futures import ThreadPoolExecutor

    def one_fax(it):
        try:
            p = subprocess.run([sys.executable, "-I", os.path.join(HERE, "po_fax.py"), "send", it["單別"], it["單號"]],
                               capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180)
            last = [x for x in (p.stdout or "").splitlines() if x.strip().startswith("{")]
            return json.loads(last[-1]) if last else {"ok": False, "error": (p.stderr or "沒有輸出").strip()[-200:]}
        except Exception as ex:
            return {"ok": False, "error": str(ex)}

    todo = [it for it in done if str(it.get("程式代碼") or "").upper() in FAX_PROGS]
    with ThreadPoolExecutor(max_workers=3) as ex3:   # 每張約 3 秒(啟動+SQL+畫圖+送機),原本一張接一張
        results = list(ex3.map(one_fax, todo))
    for it, r in zip(todo, results):
        if r.get("skipped"):   # 設定為不傳真的廠商(po_fax.NO_FAX_VENDORS,例如台南零用金):釘釘不加傳真那一行
            continue
        res[key_of(it)] = r
    return res


def build_report(done, failed, pending_rows, total, faxes=None):
    """新格式(2026-11-19 使用者指定),每張一段、不放連結:
    採購單
    3303-20261111002
    立懋
    簽核通過!"""
    def one(d, tail):
        lines = [(d.get("表單名稱") or d.get("程式代碼") or "表單").strip(), "%s-%s" % (d["單別"], d["單號"])]
        if (d.get("廠商") or "").strip():
            lines.append(d["廠商"].strip())
        lines.append(tail)
        return "\n".join(lines)

    faxes = faxes or {}

    def ok_block(d):
        b = one(d, "簽核通過！")
        r = faxes.get(key_of(d))
        if r is not None:
            b += "\n" + ("已傳真:%s" % (r.get("fax") or r.get("sentTo")) if r.get("ok") else "傳真失敗:%s" % (r.get("error") or "原因不明"))
        return b

    blocks = [ok_block(d) for d in done]
    blocks += [one(d, "簽核失敗:" + d["_reason"]) for d in failed]
    blocks += [one(d, "未處理:簽核程序沒有處理到這一張") for d in pending_rows]
    return "\n\n".join(blocks)


def parse_keys(text, with_reason=False):
    """\"MOCI05|5801|20261113001,...\" 或 \"MOCI12|5201|20260622001=原因;...\" -> [(prog, dt, dn, reason)]"""
    out_list = []
    sep = ";" if with_reason else ","
    for part in [x for x in (text or "").split(sep) if x.strip()]:
        reason = ""
        if with_reason and "=" in part:
            part, reason = part.split("=", 1)
        bits = [b.strip() for b in part.split("|")]
        if len(bits) == 3 and all(bits):
            out_list.append((bits[0].upper(), bits[1], bits[2], reason.strip()))
    return out_list


def apply_results(done, fail):
    """把 erp-approval 的結果寫回 WMS.xlsx「待簽核清單」:成功列刪除、失敗列在「狀態」寫原因。回傳 (刪除列數, 標記列數)。"""
    if locked():
        raise RuntimeError("WMS.xlsx 正被 Excel 開啟,請先關閉")
    import datetime
    import shutil
    os.makedirs(os.path.join(WORK, "backup"), exist_ok=True)
    shutil.copy2(MASTER, os.path.join(WORK, "backup", "WMS_erpapproval_%s.xlsx" % datetime.datetime.now().strftime("%Y%m%d_%H%M%S")))
    done_keys = {"%s|%s|%s" % (a, b, c) for a, b, c, _ in done}
    fail_map = {"%s|%s|%s" % (a, b, c): r for a, b, c, r in fail}
    fast = ss.fast_patch(MASTER, done_keys, {k: "⚠ 失敗:" + (v or "原因不明") for k, v in fail_map.items()})
    if fast is not None:   # 只改那一張小表,省下整本載入+存檔約 11 秒
        try:
            shutil.copy2(MASTER, DRIVE)
        except Exception:
            pass
        return fast
    wb = openpyxl.load_workbook(MASTER)
    ws = wb[ss.SHEET]
    gone = marked = 0
    for r in range(ws.max_row, 1, -1):   # 由下往上,避免刪列後列號位移
        d = {h: _cell(ws, r, h) for h in ("程式代碼", "單別", "單號")}
        k = "%s|%s|%s" % (d["程式代碼"].upper(), d["單別"], d["單號"])
        if k in done_keys:
            ws.delete_rows(r)
            gone += 1
        elif k in fail_map:
            c = ws.cell(r, COL["狀態"])
            c.value = "⚠ 失敗:" + (fail_map[k] or "原因不明")
            marked += 1
    tmp = MASTER + ".signtmp"
    wb.save(tmp)
    os.replace(tmp, MASTER)
    try:
        shutil.copy2(MASTER, DRIVE)
    except Exception:
        pass
    return gone, marked


def cmd_finish(argv):
    applied = None
    if "--done" in argv or "--fail" in argv:
        done = parse_keys(argv[argv.index("--done") + 1] if "--done" in argv else "")
        fail = parse_keys(argv[argv.index("--fail") + 1] if "--fail" in argv else "", with_reason=True)
        try:
            applied = apply_results(done, fail)
        except Exception as ex:
            return out({"ok": False, "error": "回寫工作表失敗:%s" % ex}, 3)
    if not os.path.exists(BATCH):
        return out({"ok": False, "error": "找不到這一批的快照(sign_batch.json),請先執行 begin"}, 1)
    with open(BATCH, encoding="utf-8") as f:
        batch = json.load(f)
    items = batch.get("items") or []
    wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
    cur = {}
    if ss.SHEET in wb.sheetnames:
        ws = wb[ss.SHEET]
        # read_only 不能用 cell(r, c),逐列讀
        header = [str(c.value or "").strip() for c in next(ws.iter_rows(min_row=1, max_row=1))]
        for row in ws.iter_rows(min_row=2, values_only=True):
            d = {h: ("" if (i >= len(row) or row[i] is None) else str(row[i]).strip()) for i, h in enumerate(header)}
            if d.get("程式代碼") and d.get("單別") and d.get("單號"):
                cur[key_of(d)] = d
    wb.close()

    done, failed, pending_rows = [], [], []
    for it in items:
        k = key_of(it)
        if k not in cur:
            done.append(it)
        else:
            st = cur[k].get("狀態", "")
            it = dict(it)
            if st:
                it["_reason"] = reason_of(st)
                failed.append(it)
            else:
                pending_rows.append(it)
    total = len(items)

    def report_site():   # 回報給網站的簽核狀態(網站「待簽核表單」頁的提示文字);與傳真互不相干,同時進行
        try:
            import urllib.parse
            import urllib.request
            cfg = load_cfg()
            bad = len(failed) + len(pending_rows)
            msg = "共 %d 張:成功 %d、失敗 %d" % (total, len(done), bad)
            q = {"action": "sign_report", "key": cfg["syncKey"], "state": "done" if not bad else "error", "msg": msg}
            url = cfg["endpoint"] + ("&" if "?" in cfg["endpoint"] else "?") + urllib.parse.urlencode(q)
            with urllib.request.urlopen(url, timeout=30) as resp:
                return bool(json.loads(resp.read().decode("utf-8")).get("ok"))
        except Exception:
            return False

    # 失敗的單退回網站「待簽核表單」(標上失敗原因),使用者可直接勾選再按「簽核」重簽;失敗不影響其他收尾
    def push_failed():
        try:
            import urllib.request
            cfg = load_cfg()
            forms = [{"prog": d["程式代碼"], "name": d.get("表單名稱", ""), "docType": d["單別"], "docNo": d["單號"],
                      "vendor": d.get("廠商", ""), "byName": d.get("上傳者", ""), "img": d.get("圖片連結", ""),
                      "src": d.get("來源", ""), "fail": d["_reason"]} for d in failed]
            req = urllib.request.Request(cfg["endpoint"], data=json.dumps({"action": "signforms_push", "key": cfg["syncKey"], "forms": forms}).encode("utf-8"),
                                         headers={"Content-Type": "text/plain;charset=utf-8"}, method="POST")
            with urllib.request.urlopen(req, timeout=40) as resp:
                res = json.loads(resp.read().decode("utf-8"))
            return int(res.get("added", 0)) + int(res.get("updated", 0)) if res.get("ok") else 0
        except Exception:
            return 0

    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=2) as site_ex:
        site_f = site_ex.submit(report_site)
        push_f = site_ex.submit(push_failed) if failed else None
        try:
            faxes = fax_done(done, load_cfg())
        except Exception as ex:
            faxes = {key_of(d): {"ok": False, "error": str(ex)} for d in done if str(d.get("程式代碼") or "").upper() in FAX_PROGS}
        text = build_report(done, failed, pending_rows, total, faxes)

        sent = False
        sent_err = ""
        try:
            cfg = load_cfg()
            ok, why = dn.send_text(cfg, text)
            sent, sent_err = ok, why
        except Exception as ex:
            sent_err = str(ex)
        site_ok = site_f.result()
        returned = push_f.result() if push_f else 0

    if sent:   # 通知送出才刪快照;送不出去留著,可以重跑 finish
        os.remove(BATCH)
    return out({"ok": True, "applied": ({"deleted": applied[0], "marked": applied[1]} if applied else None),
                "total": total, "success": len(done), "failed": len(failed), "unprocessed": len(pending_rows),
                "dingtalk": sent, "dingtalkError": sent_err, "site": site_ok, "returnedToWeb": returned,
                "fax": [dict(r, key=k) for k, r in faxes.items()],
                "failures": [{"doc": "%s-%s" % (d["單別"], d["單號"]), "prog": d["程式代碼"], "reason": d["_reason"]} for d in failed]})


def main(argv):
    cmd = argv[1] if len(argv) > 1 else ""
    if cmd == "begin":
        return cmd_begin(argv)
    if cmd == "finish":
        return cmd_finish(argv)
    if cmd == "status":
        return cmd_status(argv)
    return out({"ok": False, "error": "用法: sign_result.py begin | finish | status"}, 2)


if __name__ == "__main__":
    try:
        sys.exit(main(sys.argv))
    except Exception as ex:
        print(json.dumps({"ok": False, "error": str(ex)}, ensure_ascii=False))
        sys.exit(1)
