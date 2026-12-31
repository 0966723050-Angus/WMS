"""庫存盤點清單產生:中繼回報缺哪些項目(stkNeed)時,讀 WMS.xlsx「庫存物料」送上去。
M-yyyy-mm = EL- 料號;Q-yyyy-1~4 = ML- 料號排序後分兩半(1、3 季前半,2、4 季後半)。
自我檢查: python scripts\\stocktake_jobs.py
"""
import json
import urllib.request

import openpyxl


def read_stock(path):
    """{料號: [料號, 品名, 規格, 庫存數量]},重複的料號列只取第一列。"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for row in wb["庫存物料"].iter_rows(min_row=2, values_only=True):
        code, name, spec, qty = (list(row) + [None] * 4)[:4]
        code = str(code or "").strip()
        if code and code not in out:
            out[code] = [code, str(name or "").strip(), str(spec or "").strip(), qty or 0]
    wb.close()
    return out


def items_for(task_id, stock):
    kind, parts = task_id[0], task_id.split("-")
    prefix = "EL-" if kind == "M" else "ML-"
    codes = sorted(c for c in stock if c.startswith(prefix))
    if kind == "Q":
        half = (len(codes) + 1) // 2
        codes = codes[:half] if int(parts[2]) % 2 else codes[half:]
    return [stock[c] for c in codes]


def run(endpoint, sync_key, master, need, log, preview=False):
    if not need:
        return
    stock = read_stock(master)
    for task_id in need:
        payload = {"action": "stk_gen", "key": sync_key, "id": task_id, "items": items_for(task_id, stock),
                   "preview": preview}
        req = urllib.request.Request(endpoint, data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
                                     headers={"Content-Type": "text/plain; charset=utf-8"}, method="POST")
        with urllib.request.urlopen(req, timeout=120) as resp:
            res = json.loads(resp.read().decode("utf-8"))
        log("盤點清單 %s: %s(%d 項)" % (task_id, "已產生" if res.get("ok") else res.get("error"), len(payload["items"])))


if __name__ == "__main__":
    s = {c: [c, "", "", 1] for c in ["ML-3", "ML-1", "ML-2", "EL-1", "TL-1"]}
    assert [r[0] for r in items_for("M-2027-01", s)] == ["EL-1"]
    assert [r[0] for r in items_for("Q-2027-1", s)] == ["ML-1", "ML-2"]
    assert [r[0] for r in items_for("Q-2027-4", s)] == ["ML-3"]
    print("ok")
