# -*- coding: utf-8 -*-
# 各工具共用的小工具：連 Outlook、讀內文最新一段、記錄「已處理」、檢查按鈕請求
import json
import os
import re
from contextlib import contextmanager

from flask import jsonify, request

# 引用舊信的分界線（之後的內容不看）
QUOTE_CUT = re.compile(r"(\n-+ ?original message|\n寄件者:|\n寄件者：|\nfrom:|\n發件人:|\n從:)", re.I)

# Outlook 資料夾編號
INBOX, SENT, CALENDAR = 6, 5, 9


def newest_part(body, limit=3000):
    """只取最新一段內文，不看下面引用的舊信"""
    return QUOTE_CUT.split(body or "")[0][:limit]


@contextmanager
def outlook():
    """在網頁伺服器裡安全地連 Outlook（一定要先 CoInitialize）
    用 comtypes（純 Python，沒有 .dll／.exe），不用 pywin32：公司防毒會擋壓縮檔裡的程式檔"""
    import comtypes
    import comtypes.client
    comtypes.CoInitialize()
    try:
        # dynamic=True：不產生型別包裝檔，不用寫硬碟
        yield comtypes.client.CreateObject("Outlook.Application", dynamic=True).GetNamespace("MAPI")
    finally:
        comtypes.CoUninitialize()


def smtp(ae):
    try:
        if ae.Type == "EX":
            u = ae.GetExchangeUser()
            if u:
                return u.PrimarySmtpAddress.lower()
        return (ae.Address or "").lower()
    except Exception:
        return ""


def naive(t):
    return t.replace(tzinfo=None)


def open_item(entry_id):
    with outlook() as ns:
        ns.GetItemFromID(entry_id).Display(False)


# ---------- 自己記的「已處理」清單（存在 app.py 旁邊的 deskmate_data.json） ----------
DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "deskmate_data.json")


def _load():
    try:
        with open(DATA_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, ValueError):
        return {}


def _save(d):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)


def data_get(key, default=None):
    return _load().get(key, default)


def data_set(key, value):
    d = _load()
    d[key] = value
    _save(d)


def done_ids(kind):
    return set(_load().get(kind, []))


def mark_done(kind, entry_id):
    d = _load()
    ids = d.setdefault(kind, [])
    if entry_id not in ids:
        ids.append(entry_id)
    d[kind] = ids[-2000:]   # 只留最近 2000 筆，檔案不會越來越大
    _save(d)


# ---------- 按鈕請求 ----------
def read_action():
    """只接受網頁自己送來的 JSON，別的網站沒辦法偷按。回傳 (動作, 信件編號) 或錯誤回應"""
    if not request.is_json:
        return None, None, (jsonify(ok=False, error="格式不對"), 400)
    d = request.get_json(silent=True) or {}
    eid = str(d.get("id", ""))
    if not re.fullmatch(r"[0-9A-Fa-f]+", eid):
        return None, None, (jsonify(ok=False, error="信件編號不對"), 400)
    return str(d.get("kind", "")), eid, None


def run_action(fn, *args):
    try:
        fn(*args)
    except Exception as e:
        return jsonify(ok=False, error=repr(e)), 500
    return jsonify(ok=True)


# 每頁共用的按鈕程式
ACT_JS = """
<script>
async function act(url, kind, id, rowId){
  const res = await fetch(url, {method:'POST',
      headers:{'Content-Type':'application/json'}, body: JSON.stringify({kind:kind, id:id})});
  let j = {}; try { j = await res.json(); } catch(e) { j = {ok:false, error:res.status}; }
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  if(rowId){ document.getElementById(rowId).remove(); }
}
// 「轉成待辦」：按鈕上帶 data-id（信件編號）和 data-title（待辦標題）
async function toTodo(btn){
  const due = prompt('到期日（例如 12/20，可以留空）', '');
  if(due === null) return;
  const res = await fetch('/todo/add', {method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({title: btn.dataset.title, due: due, entry_id: btn.dataset.id})});
  let j = {}; try { j = await res.json(); } catch(e) { j = {ok:false, error:res.status}; }
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  btn.textContent = '已加待辦'; btn.disabled = true;
}
</script>
"""


def int_arg(name, default, lo, hi):
    try:
        return max(lo, min(hi, int(request.args.get(name, default))))
    except ValueError:
        return default
