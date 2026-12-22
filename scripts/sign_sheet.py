"""WMS.xlsx「待簽核清單」工作表:同事在網站「待簽核表單」頁按下「確認」的表單,供 ERP 執行表單簽核時讀取。

欄位:日期(按下確認的時間)、表單名稱、程式代碼、單別、單號、廠商、來源、上傳者、圖片連結(截圖在雲端硬碟,保留 7 天;沒有圖片就空白)、狀態、ID
- 只有在網站按「確認」時才寫入(apply_edits 約每分鐘取一次請求):勾選的表單依序接在工作表最後,
  寫入成功後網站才把這幾張從待簽核清單移除。
- 同一張(程式代碼+單別+單號)已經在工作表裡就不重複寫入,但網站清單照樣移除。
- 簽核完成的列由執行端清除;簽核失敗的列留著,「狀態」寫失敗原因。
- 「ID」是網站表單的識別碼,請不要改動。
"""
import datetime
import os
import shutil
import time

import openpyxl
from openpyxl.styles import Alignment, Font

SHEET = "待簽核清單"
HEADERS = ["日期", "表單名稱", "程式代碼", "單別", "單號", "廠商", "來源", "上傳者", "圖片連結", "狀態", "ID"]
WIDTHS = {"A": 17.5, "B": 20, "C": 11, "D": 8, "E": 18, "F": 22, "G": 8, "H": 28, "I": 40, "J": 34, "K": 24}
IMG_COL = 9
TEXT_COLS = (4, 5)   # 單別 / 單號一律存成文字,避免前導 0 或長數字被轉成數值


def _fmt_ts(ts):
    try:
        return datetime.datetime.fromtimestamp(int(ts) / 1000).strftime("%Y/%m/%d %H:%M")
    except Exception:
        return ""


def _status(f):
    return str(f.get("f") or "")


def _row_values(f):
    return [
        _fmt_ts(f.get("ts")),
        str(f.get("name") or ""),
        str(f.get("prog") or ""),
        str(f.get("docType") or ""),
        str(f.get("docNo") or ""),
        str(f.get("vendor") or ""),
        str(f.get("src") or ""),
        str(f.get("by") or ""),
        str(f.get("img") or ""),
        _status(f),
        str(f.get("id") or ""),
    ]


def ensure_sheet(wb):
    """沒有「待簽核清單」就建立(標題列、欄寬、格式比照「收料」)。回傳 (ws, 是否新建)。"""
    if SHEET in wb.sheetnames:
        ws = wb[SHEET]
        # 標題列被改過/缺欄時補齊(只補在最後面,不動使用者已有的內容)
        have = [str(ws.cell(1, c).value or "").strip() for c in range(1, len(HEADERS) + 1)]
        if have[:8] == HEADERS[:8] and have[8] == "狀態" and have[9] == "ID":
            ws.insert_cols(IMG_COL)   # 舊版沒有「圖片連結」欄:在「狀態」前插入一欄,原有資料不動
            have = [str(ws.cell(1, c).value or "").strip() for c in range(1, len(HEADERS) + 1)]
        if have != HEADERS:
            for i, h in enumerate(HEADERS, start=1):
                ws.cell(1, i).value = h
        return ws, False
    ws = wb.create_sheet(SHEET)
    ref = wb["收料"]["A1"] if "收料" in wb.sheetnames else None
    for i, h in enumerate(HEADERS, start=1):
        c = ws.cell(1, i, h)
        if ref is not None:
            c.font = Font(name=ref.font.name, size=ref.font.sz, bold=True)
        else:
            c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
    for col, w in WIDTHS.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    return ws, True


def _set(ws, r, values):
    ref = ws.parent["收料"]["A2"] if "收料" in ws.parent.sheetnames else None
    for c, v in enumerate(values, start=1):
        cell = ws.cell(r, c)
        cell.value = v if v != "" else None
        if isinstance(v, str) and v != "":
            cell.data_type = "s"  # 以 = 開頭的文字(網站使用者輸入)也要當一般文字,不能被當成公式
        if c in TEXT_COLS:
            cell.number_format = "@"
        if ref is not None and cell.font.name != ref.font.name:
            cell.font = Font(name=ref.font.name, size=ref.font.sz)
        if c == IMG_COL and v:
            cell.hyperlink = v   # 點一下開啟截圖
            cell.font = Font(name=cell.font.name, size=cell.font.sz, color="0563C1", underline="single")


def _existing_keys(ws):
    keys = set()
    for r in range(2, ws.max_row + 1):
        k = (str(ws.cell(r, 3).value or "").strip(), str(ws.cell(r, 4).value or "").strip(), str(ws.cell(r, 5).value or "").strip())
        if k[2]:
            keys.add(k)
    return keys


def append_workbook(wb, items, ts):
    """把 items 接在工作表最後(已存在的略過)。回傳 (寫入, 略過) 筆數。"""
    ws, _ = ensure_sheet(wb)
    have = _existing_keys(ws)
    added = skipped = 0
    for f in items:
        key = (str(f.get("prog") or "").strip(), str(f.get("docType") or "").strip(), str(f.get("docNo") or "").strip())
        if key in have:
            skipped += 1
            continue
        r = ws.max_row + 1
        while r > 2 and all(ws.cell(r - 1, c).value is None for c in range(1, len(HEADERS) + 1)):
            r -= 1   # 避免被格式撐大的空白列
        row = dict(f)
        row["ts"] = ts
        _set(ws, r, _row_values(row))
        have.add(key)
        added += 1
    return added, skipped


def append(master, drive_copy, items, ts, log=print):
    """寫入 WMS.xlsx 並複製到雲端硬碟。成功回傳 (寫入, 略過);檔案被 Excel 開著/鎖住回傳 None(留待下次)。"""
    master_dir, master_name = os.path.split(master)
    if os.path.exists(os.path.join(master_dir, "~$" + master_name)):
        log("待簽核清單:主檔目前被 Excel 開啟,留待下次")
        return None
    try:
        fast = fast_append(master, items, ts)   # 只改小表(約 0.3 秒);不支援時退回整本載入(約 11 秒)
        if fast is not None:
            added, skipped = fast
        else:
            wb = openpyxl.load_workbook(master)
            added, skipped = append_workbook(wb, items, ts)
            tmp = master + ".signtmp"
            wb.save(tmp)
            for attempt in range(6):   # 防毒 / 雲端硬碟剛好在讀檔時會短暫拒絕取代,等一下再試
                try:
                    os.replace(tmp, master)   # 先存暫存檔再換掉,寫到一半中斷也不會弄壞主檔
                    break
                except PermissionError:
                    if attempt == 5:
                        raise
                    time.sleep(1.5)
    except PermissionError as ex:
        log("待簽核清單:主檔無法寫入(可能被開啟),留待下次: %s" % ex)
        return None
    try:
        shutil.copy2(master, drive_copy)
    except Exception as ex:
        log("警告: 待簽核清單已寫入主檔,但複製到雲端硬碟失敗(下次 WMS 更新時會一併複製): %s" % ex)
    log("待簽核清單:寫入 %d 張,已在清單中略過 %d 張" % (added, skipped))
    try:   # 同事確認過的廠商名稱加進辨識程式的廠商名單,下次 OCR 讀錯時可以校正
        import sign_capture
        sign_capture.learn_vendors([f.get("vendor") for f in items])
    except Exception as ex:
        log("更新廠商名單失敗: %s" % ex)
    return added, skipped


# ---- 快速路徑:只改「待簽核清單」那一張小表,不載入整本 WMS.xlsx(openpyxl 整本載入+存檔約 11 秒,唯讀載入 0.03 秒) ----
import re
import tempfile
import zipfile
import xml.etree.ElementTree as ET

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", _NS)
_COLS = "ABCDEFGHIJK"


def read_rows_ro(master):
    """唯讀讀出待簽核清單(含「狀態」);沒有這張工作表回傳 None。"""
    wb = openpyxl.load_workbook(master, read_only=True, data_only=True)
    try:
        if SHEET not in wb.sheetnames:
            return None
        rows = []
        for row in wb[SHEET].iter_rows(min_row=2, values_only=True):
            d = {h: ("" if (i >= len(row) or row[i] is None) else str(row[i]).strip()) for i, h in enumerate(HEADERS)}
            if d["程式代碼"] and d["單別"] and d["單號"]:
                rows.append(d)
        return rows
    finally:
        wb.close()


def _sheet_part(z):
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    m = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(SHEET), wbx)
    if not m:
        raise ValueError("no sheet")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    for rel in re.findall(r"<Relationship [^>]*/>", rels):
        if 'Id="%s"' % m.group(1) in rel:
            t = re.search(r'Target="([^"]+)"', rel).group(1)
            return t.lstrip("/") if t.startswith("/") else "xl/" + t
    raise ValueError("no rel")


def fast_patch(master, delete_keys=(), mark=None, clear_status=False):
    """只改待簽核清單的 XML:刪除符合 key(程式代碼大寫|單別|單號)的列、在「狀態」寫入 mark[key]、clear_status=True 時清空所有列的狀態。
    成功回傳 (刪除列數, 標記列數);遇到不支援的格式(共用字串、超連結…)或驗證不過就回傳 None,呼叫端改用 openpyxl 整本處理。
    shortcut: 只支援 inlineStr 儲存格;Excel 另存過(改用共用字串)時自動退回舊做法。"""
    mark = mark or {}
    try:
        with zipfile.ZipFile(master) as z:
            part = _sheet_part(z)
            raw = z.read(part)
            if re.search(rb"<(hyperlinks|mergeCells|conditionalFormatting|dataValidations)", raw) or b't="s"' in raw:
                return None
            root = ET.fromstring(raw)
            q = lambda t: "{%s}%s" % (_NS, t)
            sd = root.find(q("sheetData"))

            def txt(c):
                if c.get("t") == "inlineStr":
                    return "".join(x.text or "" for x in c.iter(q("t"))).strip()
                v = c.find(q("v"))
                return (v.text or "").strip() if v is not None else ""

            def colof(c):
                return re.match(r"[A-Z]+", c.get("r")).group(0)

            def key_of_row(row):
                vals = {colof(c): txt(c) for c in row}
                return "%s|%s|%s" % (vals.get("C", "").upper(), vals.get("D", ""), vals.get("E", ""))

            gone = marked = 0
            kept = []
            for row in list(sd):
                r = int(row.get("r"))
                if r == 1:
                    kept.append(row)
                    continue
                k = key_of_row(row)
                if k in delete_keys:
                    gone += 1
                    continue
                jc = next((c for c in row if colof(c) == "J"), None)
                text = mark.get(k)
                if text is not None or (clear_status and jc is not None and txt(jc)):
                    if jc is None:
                        jc = ET.Element(q("c"), {"r": "J%d" % r})
                        kc = [c for c in row if _COLS.index(colof(c)) < 9]
                        row.insert(len(kc), jc)
                    for ch in list(jc):
                        jc.remove(ch)
                    if text:
                        jc.set("t", "inlineStr")
                        t = ET.SubElement(ET.SubElement(jc, q("is")), q("t"))
                        t.text = text
                        marked += 1
                    else:
                        jc.attrib.pop("t", None)
                kept.append(row)
            for ch in list(sd):
                sd.remove(ch)
            for i, row in enumerate(kept, start=1):
                row.set("r", str(i))
                for c in row:
                    c.set("r", colof(c) + str(i))
                sd.append(row)
            dim = root.find(q("dimension"))
            if dim is not None:
                dim.set("ref", "A1:K%d" % max(1, len(kept)))
            new = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            tmp = master + ".fasttmp.xlsx"
            with zipfile.ZipFile(tmp, "w") as zo:
                for item in z.infolist():
                    zo.writestr(item, new if item.filename == part else z.read(item.filename), compress_type=item.compress_type)
        # 驗證:剩下的列 = 原本扣掉刪除的,且標記/清除的狀態與預期相符;不符就不換檔
        after = read_rows_ro(tmp) or []
        want = len(kept) - 1
        ok = len(after) == want and not any("%s|%s|%s" % (d["程式代碼"].upper(), d["單別"], d["單號"]) in delete_keys for d in after)
        if ok and clear_status:
            ok = not any(d["狀態"] for d in after)
        if ok:
            for d in after:
                k = "%s|%s|%s" % (d["程式代碼"].upper(), d["單別"], d["單號"])
                if mark.get(k) and d["狀態"] != mark[k]:
                    ok = False
        if not ok:
            os.remove(tmp)
            return None
        for attempt in range(6):   # 防毒 / 雲端硬碟短暫鎖檔
            try:
                os.replace(tmp, master)
                break
            except PermissionError:
                if attempt == 5:
                    raise
                time.sleep(1.5)
        return gone, marked
    except Exception:
        if os.environ.get("SIGN_DEBUG"):
            import traceback
            traceback.print_exc()
        try:
            os.remove(master + ".fasttmp.xlsx")
        except OSError:
            pass
        return None


def fast_append(master, items, ts):
    """快速新增:只改待簽核清單的 XML,接在最後一列後面(已存在的略過)。成功回傳 (寫入, 略過);不支援的情況回傳 None,改用 openpyxl。
    shortcut: 樣式比照 openpyxl 舊寫法(單別/單號用文字格式 xf 27,其餘無樣式);styles.xml 的 xf 27 不是文字格式、有截圖連結(超連結)時退回舊做法。"""
    try:
        if any(str(f.get("img") or "") for f in items):
            return None
        with zipfile.ZipFile(master) as z:
            st = z.read("xl/styles.xml").decode("utf-8")
            xfs = re.findall(r"<xf [^>]*?(?:/>|>.*?</xf>)", re.search(r"<cellXfs.*?</cellXfs>", st, re.S).group(0), re.S)
            if len(xfs) <= 27 or 'numFmtId="49"' not in xfs[27] or 'fontId="0"' not in xfs[27] or "<alignment" in xfs[27]:
                return None
            part = _sheet_part(z)
            raw = z.read(part)
            if re.search(rb"<(hyperlinks|mergeCells|conditionalFormatting|dataValidations)", raw) or b't="s"' in raw:
                return None
            root = ET.fromstring(raw)
            q = lambda t: "{%s}%s" % (_NS, t)
            sd = root.find(q("sheetData"))

            def txt(c):
                if c.get("t") == "inlineStr":
                    return "".join(x.text or "" for x in c.iter(q("t"))).strip()
                v = c.find(q("v"))
                return (v.text or "").strip() if v is not None else ""

            have = set()
            last = 1
            for row in sd:
                r = int(row.get("r"))
                vals = {re.match(r"[A-Z]+", c.get("r")).group(0): txt(c) for c in row}
                if r == 1:
                    continue
                if not any(vals.values()):
                    return None   # 有空白列(被格式撐出來的),交給舊做法處理
                last = r
                if vals.get("E"):
                    have.add((vals.get("C", ""), vals.get("D", ""), vals.get("E", "")))
            added = skipped = 0
            for f in items:
                key = (str(f.get("prog") or "").strip(), str(f.get("docType") or "").strip(), str(f.get("docNo") or "").strip())
                if key in have:
                    skipped += 1
                    continue
                last += 1
                row = ET.SubElement(sd, q("row"), {"r": str(last)})
                for i, v in enumerate(_row_values(dict(f, ts=ts))):
                    if v == "":
                        continue
                    c = ET.SubElement(row, q("c"), {"r": "%s%d" % (_COLS[i], last), "t": "inlineStr"})
                    if i + 1 in TEXT_COLS:
                        c.set("s", "27")
                    t = ET.SubElement(ET.SubElement(c, q("is")), q("t"))
                    t.text = v
                    if v != v.strip():
                        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                have.add(key)
                added += 1
            if not added:
                return 0, skipped
            dim = root.find(q("dimension"))
            if dim is not None:
                dim.set("ref", "A1:K%d" % last)
            new = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            tmp = master + ".fasttmp.xlsx"
            with zipfile.ZipFile(tmp, "w") as zo:
                for item in z.infolist():
                    zo.writestr(item, new if item.filename == part else z.read(item.filename), compress_type=item.compress_type)
        after = read_rows_ro(tmp) or []
        want = {(str(f.get("prog") or "").strip(), str(f.get("docType") or "").strip(), str(f.get("docNo") or "").strip()) for f in items}
        got = {(d["程式代碼"], d["單別"], d["單號"]) for d in after}
        if not want <= got or len(after) != len(have):
            os.remove(tmp)
            return None
        for attempt in range(6):
            try:
                os.replace(tmp, master)
                break
            except PermissionError:
                if attempt == 5:
                    raise
                time.sleep(1.5)
        return added, skipped
    except PermissionError:
        raise
    except Exception:
        if os.environ.get("SIGN_DEBUG"):
            import traceback
            traceback.print_exc()
        try:
            os.remove(master + ".fasttmp.xlsx")
        except OSError:
            pass
        return None
