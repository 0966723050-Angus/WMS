"""待簽核清單有新增項目時,用釘釘群機器人發通知。

流程:網站(Apps Script)有新增表單(截圖辨識或手動新增)就記進通知佇列 -> apply_edits 約每分鐘 pull 時帶回 signNotify
-> 這裡合併成一則訊息送出 -> 成功才呼叫 sign_notify_ack 清掉佇列(失敗下一輪會再試)。

機器人網址含 access_token,屬機密:只放在本機 scripts\\edit_config.json(已列入 .gitignore),不要放進程式碼或網站。
edit_config.json 可設定:
  dingtalkWebhook : 機器人 Webhook 網址(必填,沒設就不發通知)
  dingtalkSecret  : 機器人若選「加簽」才需要(SEC 開頭的字串)
  dingtalkKeyword : 機器人若設「自訂關鍵字」,填在這裡(訊息開頭會帶上)
"""
import base64
import hashlib
import hmac
import json
import os
import time
import urllib.error
import urllib.parse
import urllib.request

SITE_URL = "https://0966723050-angus.github.io/WMS/#/erp/sign"
MAX_LISTED = 10


def _signed_url(webhook, secret):
    if not secret:
        return webhook
    ts = str(int(time.time() * 1000))
    raw = ("%s\n%s" % (ts, secret)).encode("utf-8")
    sign = urllib.parse.quote_plus(base64.b64encode(hmac.new(secret.encode("utf-8"), raw, hashlib.sha256).digest()))
    return "%s&timestamp=%s&sign=%s" % (webhook, ts, sign)


def _post(cfg, text):
    webhook = (cfg.get("dingtalkWebhook") or "").strip()
    body = json.dumps({"msgtype": "text", "text": {"content": text}}, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(_signed_url(webhook, (cfg.get("dingtalkSecret") or "").strip()), data=body,
                                 headers={"Content-Type": "application/json;charset=utf-8"}, method="POST")
    with urllib.request.urlopen(req, timeout=20) as resp:
        return json.loads(resp.read().decode("utf-8"))


def send_text(cfg, text):
    """送一則文字訊息。成功回傳 (True, ''),失敗回傳 (False, 原因)。
    機器人若設了「自訂關鍵字」(dingtalkKeyword,可用逗號分隔多個):訊息含任一關鍵字就照原樣送;
    不含時先照原樣送(機器人可能另外設了訊息裡有的字,例如「簽」),被釘釘以關鍵字不符(310000)退回才在開頭補上關鍵字重送。"""
    webhook = (cfg.get("dingtalkWebhook") or "").strip()
    if not webhook:
        return False, "未設定 dingtalkWebhook"
    kws = [k.strip() for k in (cfg.get("dingtalkKeyword") or "").replace("，", ",").split(",") if k.strip()]
    try:
        res = _post(cfg, text)
        if res.get("errcode") == 310000 and kws and not any(k in text for k in kws):
            res = _post(cfg, kws[0] + "\n" + text)
    except Exception as ex:
        return False, "連線失敗: %s" % ex
    if res.get("errcode") == 0:
        return True, ""
    return False, "釘釘回應 %s: %s" % (res.get("errcode"), res.get("errmsg"))


def who_of(it):
    """送簽人顯示名稱:使用者名單的名稱;沒有就用 email @ 前面那段。"""
    n = (it.get("byName") or "").strip()
    if n:
        return n
    by = (it.get("by") or "").strip()
    return by.split("@")[0] if by else "(未知)"


def build_text(items, total=None):
    """新格式(2026-11-19 使用者指定),依送簽人、表單名稱分組,不放任何連結:
    Amber:
    送簽了1張採購單
    3303-20261111002
    立懋"""
    groups = []   # [(送簽人, [(表單名稱, [item...])])],照送簽時間先後
    for it in items:
        who = who_of(it)
        g = next((x for x in groups if x[0] == who), None)
        if not g:
            g = (who, [])
            groups.append(g)
        form = (it.get("name") or it.get("prog") or "表單").strip()
        f = next((x for x in g[1] if x[0] == form), None)
        if not f:
            f = (form, [])
            g[1].append(f)
        f[1].append(it)
    blocks = []
    for who, forms in groups:
        lines = [who + "："]
        for form, lst in forms:
            lines.append("送簽了%d張%s" % (len(lst), form))
            for it in lst:
                lines.append("%s-%s" % (it.get("docType", ""), it.get("docNo", "")))
                if (it.get("vendor") or "").strip():
                    lines.append(it["vendor"].strip())
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks)


def build_done_text(items, faxes=None):
    """網頁「已完成」鍵:使用者已經把這幾張簽核完成,通知格式同簽核結果(sign_result.build_report 的成功段),每張一段、不放連結:
    採購單
    3303-20261111002
    立懋
    簽核通過!
    已傳真:06-xxxxxxx   (只有採購單有傳真這一行;faxes 以佇列 id 為鍵)"""
    faxes = faxes or {}
    blocks = []
    for it in items:
        lines = [(it.get("name") or it.get("prog") or "表單").strip(), "%s-%s" % (it.get("docType", ""), it.get("docNo", ""))]
        if (it.get("vendor") or "").strip():
            lines.append(it["vendor"].strip())
        lines.append("簽核通過！")
        r = faxes.get(str(it.get("id") or ""))
        if r and not r.get("skipped"):
            lines.append("已傳真:%s" % (r.get("fax") or r.get("sentTo")) if r.get("ok") else "傳真失敗:%s" % (r.get("error") or "原因不明"))
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks)


# 「已完成」的採購單也要傳真給廠商(使用者 2026-12-03 要求,同 ERP 簽核流程 sign_result.fax_done)。
# 每張的傳真結果先記在本機檔(以佇列 id 為鍵),釘釘發送失敗下一輪重試時沿用結果,不會重複傳真;佇列清掉後才刪記錄。
FAX_PROGS = {"PURI07"}
DONE_FAX_STATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sign_done_fax.json")


def _load_fax_state():
    try:
        with open(DONE_FAX_STATE, encoding="utf-8") as f:
            v = json.load(f)
        return v if isinstance(v, dict) else {}
    except Exception:
        return {}


def _save_fax_state(state):
    tmp = DONE_FAX_STATE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False)
    os.replace(tmp, DONE_FAX_STATE)


def _run_po_fax(dt, dn):
    """執行 po_fax.py send(它自己會查 ERP:確認碼不是 Y 就不傳真、不傳真的廠商回 skipped)。回傳結果 dict。"""
    import subprocess
    import sys
    here = os.path.dirname(os.path.abspath(__file__))
    try:
        p = subprocess.run([sys.executable, "-I", os.path.join(here, "po_fax.py"), "send", dt, dn],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180)
        last = [x for x in (p.stdout or "").splitlines() if x.strip().startswith("{")]
        return json.loads(last[-1]) if last else {"ok": False, "error": (p.stderr or "沒有輸出").strip()[-200:]}
    except Exception as ex:
        return {"ok": False, "error": str(ex)}


def fax_done_items(items, cfg, log=print):
    """「已完成」佇列裡的採購單逐張傳真。回傳 {佇列 id: po_fax 結果}。edit_config.json 的 poFaxEnabled 不是 true 就不傳真。"""
    if not cfg.get("poFaxEnabled"):
        return {}
    state = _load_fax_state()
    res = {}
    for it in items:
        qid = str(it.get("id") or "")
        if not qid or str(it.get("prog") or "").upper() not in FAX_PROGS:
            continue
        if qid not in state:
            dt, dn = str(it.get("docType") or "").strip(), str(it.get("docNo") or "").strip()
            r = _run_po_fax(dt, dn) if dt and dn else {"ok": False, "error": "缺少單別或單號"}
            r["_at"] = int(time.time())
            state[qid] = r
            _save_fax_state(state)   # 每張傳完立刻記下,中途中斷也不會重傳
            log("「已完成」採購單 %s-%s 傳真:%s" % (dt, dn, "略過(不傳真廠商)" if r.get("skipped") else
                                                    ("成功 → %s" % r.get("sentTo")) if r.get("ok") else "失敗:%s" % r.get("error")))
        res[qid] = state[qid]
    return res


def _forget_fax_state(ids):
    state = _load_fax_state()
    week_ago = int(time.time()) - 7 * 86400
    left = {k: v for k, v in state.items() if k not in ids and (v.get("_at") or 0) > week_ago}
    if len(left) != len(state):
        _save_fax_state(left)


def process_done(endpoint, key, cfg, items, call, log=print):
    """items: pull 回來的 signDone(網頁按「已完成」的表單)。採購單先傳真給廠商,再發一則釘釘「簽核通過」通知(含傳真結果),
    成功才呼叫 sign_done_ack 清佇列(失敗下一輪再試,傳真結果沿用不重傳)。回傳通知張數。"""
    if not items:
        return 0
    if not (cfg.get("dingtalkWebhook") or "").strip():
        return 0   # 沒設定機器人就不通知(佇列留著)
    items = sorted(items, key=lambda x: x.get("ts", 0))
    try:
        faxes = fax_done_items(items, cfg, log)
    except Exception as ex:
        log("警告: 「已完成」採購單傳真處理失敗: %s" % ex)
        faxes = {str(it.get("id") or ""): {"ok": False, "error": str(ex)} for it in items
                 if str(it.get("prog") or "").upper() in FAX_PROGS}
    ok, why = send_text(cfg, build_done_text(items, faxes))
    if not ok:
        log("釘釘「已完成」通知失敗(下一輪再試): %s" % why)
        return 0
    ids = [str(x["id"]) for x in items if x.get("id")]
    try:
        call(endpoint, {"action": "sign_done_ack", "key": key, "ids": ",".join(ids)})
        acked = True
    except Exception as ex:
        acked = False   # 佇列沒清掉:下一輪會再通知一次,但傳真記錄留著,不會重複傳真
        log("警告: 「已完成」通知已送出,但回報清除佇列失敗(下一輪可能重複通知): %s" % ex)
    try:
        _forget_fax_state(set(ids) if acked else set())
    except Exception:
        pass
    log("釘釘「已完成」通知已送出:%d 張" % len(items))
    return len(items)


def process(endpoint, key, cfg, items, total, call, log=print):
    """items: pull 回來的 signNotify。call(endpoint, params) 是 apply_edits 的 GET 呼叫函式。回傳已通知張數。"""
    if not items:
        return 0
    if not (cfg.get("dingtalkWebhook") or "").strip():
        return 0   # 沒設定機器人就不通知(佇列留著,最多 100 筆)
    items = sorted(items, key=lambda x: x.get("ts", 0))
    ok, why = send_text(cfg, build_text(items, total))
    if not ok:
        log("釘釘通知失敗(下一輪再試): %s" % why)
        return 0
    try:
        call(endpoint, {"action": "sign_notify_ack", "key": key, "ids": ",".join(str(x["id"]) for x in items if x.get("id"))})
    except Exception as ex:
        log("警告: 釘釘通知已送出,但回報清除佇列失敗(下一輪可能重複通知): %s" % ex)
    log("釘釘通知已送出:待簽核清單新增 %d 張" % len(items))
    return len(items)
