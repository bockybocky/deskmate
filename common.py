# -*- coding: utf-8 -*-
# 各工具共用的小工具：連 Outlook、讀內文最新一段、記錄「已處理」、檢查按鈕請求
import json
import os
import re
from contextlib import contextmanager

from flask import jsonify, request

# 引用舊信的分界線（之後的內容不看）。逐行規則比較容易涵蓋 Outlook/Gmail 的不同語系。
QUOTE_HEADER = re.compile(r"^\s*(寄件者|from|發件人|從)\s*[:：]", re.I)
ORIGINAL_LINE = re.compile(r"^\s*[-─—]*\s*(原始郵件|original message)\s*[-─—]*\s*$", re.I)
WROTE_LINE = re.compile(r"^\s*(?:on\s+.+\s+wrote:|於\s*.+\s*寫道[：:]|.+\s+在\s+.+\s+寫道[：:])\s*$", re.I)
MOBILE_SIGNATURE = re.compile(r"^\s*(?:sent from (?:my )?iphone|從我的\s*iphone\s*傳送|sent from outlook for)\b", re.I)
SIGN_OFFS = {"best regards", "regards", "thanks", "thank you", "敬祝", "順頌", "此致", "祝 順心", "br,"}

# Outlook 資料夾編號
INBOX, SENT, CALENDAR = 6, 5, 9


def newest_part(body, limit=3000, strip_signature=True):
    """只取最新正文；去掉引用舊信，以及可辨識的結尾簽名檔。"""
    original = (body or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = original.split("\n")
    cut = len(lines)
    quoted_run = 0
    for i, line in enumerate(lines):
        if ORIGINAL_LINE.match(line) or QUOTE_HEADER.match(line) or WROTE_LINE.match(line) or MOBILE_SIGNATURE.match(line):
            cut = i
            break
        if re.fullmatch(r"\s*[_=]{20,}\s*", line) and i + 1 < len(lines) and QUOTE_HEADER.match(lines[i + 1]):
            cut = i
            break
        if re.match(r"^\s*>", line):
            quoted_run += 1
            if quoted_run == 2:
                cut = i - 1
                break
        else:
            quoted_run = 0
        # Gmail 有時把 "On ..." 與 "wrote:" 拆成兩行。
        if re.match(r"^\s*on\s+.+", line, re.I) and i + 1 < len(lines) and re.search(r"\bwrote:\s*$", lines[i + 1], re.I):
            cut = i
            break

    kept = lines[:cut]
    if strip_signature:
        for i, line in enumerate(kept):
            trimmed = line.strip()
            if trimmed in ("--", "-- "):
                kept = kept[:i]
                break
            # 「Best regards,」「謝謝！」這類結尾常帶標點，比對前先去掉
            if len(trimmed) <= 20 and trimmed.lower().rstrip(",，.。!！:：") in SIGN_OFFS | {"br"}:
                tail = kept[i + 1:]
                if len(tail) <= 8 and all(len(x.strip()) <= 60 for x in tail):
                    kept = kept[:i]
                    break
    result = "\n".join(kept).strip()
    if not result:
        # 整封都是引用或簽名時仍給呼叫端一點內容，避免顯示空白。
        result = original.strip().split("\n", 1)[0].strip()
    return result[:limit]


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


def norm_name(name):
    """顯示名稱比對用：去掉括號裡的部門、前後空白，英文轉小寫"""
    return re.sub(r"[（(][^）)]*[）)]", "", name or "").strip().lower()


def sender_smtp(it):
    """寄件者 SMTP 位址；拿不到回空字串"""
    try:
        s = getattr(it, "Sender", None)
        if s is not None:
            addr = smtp(s)
            if addr:
                return addr
    except Exception:
        pass
    try:
        addr = str(getattr(it, "SenderEmailAddress", "") or "").lower()
        return addr if "@" in addr else ""
    except Exception:
        return ""


def naive(t):
    return t.replace(tzinfo=None)


def open_item(entry_id):
    with outlook() as ns:
        ns.GetItemFromID(entry_id).Display(False)


# ---------- 自己記的「已處理」清單（存在 app.py 旁邊的 deskmate_data.json） ----------
DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "deskmate_data.json")
CACHE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "deskmate_cache.sqlite")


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
  const due = btn.dataset.due || prompt('到期日（例如 12/20，可以留空）', '');
  if(due === null) return;
  const res = await fetch('/todo/add', {method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({title: btn.dataset.title, due: due, time: btn.dataset.time || '', entry_id: btn.dataset.id, source: btn.dataset.source || '信件'})});
  let j = {}; try { j = await res.json(); } catch(e) { j = {ok:false, error:res.status}; }
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  btn.textContent = '已加待辦'; btn.disabled = true;
}
// 選取範圍所在那封信的 EntryID：往上找帶 data-id 或 id="row-..." 的元素；找不到回空字串
function selectionEntryId(node){
  let el = node && node.nodeType === 1 ? node : (node ? node.parentElement : null);
  while(el && el !== document.body){
    if(el.dataset && el.dataset.id && el.tagName !== 'BUTTON'){ return el.dataset.id; }
    if(el.id && el.id.indexOf('row-') === 0){
      const b = el.querySelector('[data-id]');
      return b ? b.dataset.id : el.id.slice(4);
    }
    el = el.parentElement;
  }
  return '';
}
// 直接用目前選取的文字建待辦；期限由後端 find_deadline(標題, 信的時間) 算
async function selectionToTodo(){
  const s = window.getSelection(), text = (s && s.toString() || '').trim();
  if(!text || !s.rangeCount){ return false; }
  const eid = selectionEntryId(s.getRangeAt(0).commonAncestorContainer);
  const res = await fetch('/todo/add', {method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({title: text.slice(0, 300), entry_id: eid, source: '信件'})});
  let j = {}; try { j = await res.json(); } catch(e) { j = {ok:false, error:res.status}; }
  if(!j.ok){ alert('沒成功：' + j.error); return false; }
  alert('已加入待辦' + (j.due ? '（期限 ' + j.due + '）' : ''));
  return true;
}
function installSelectionTodo(root){
  const host = root || document; let pop = null;
  function show(){
    const s = window.getSelection(), text = (s && s.toString() || '').trim();
    if(pop){ pop.remove(); pop = null; }
    if(!text || !s.rangeCount){ return; }
    pop = document.createElement('button'); pop.type = 'button'; pop.textContent = '轉成待辦'; pop.style.cssText = 'position:fixed;z-index:20';
    const r = s.getRangeAt(0).getBoundingClientRect(); pop.style.left = Math.max(4, r.left) + 'px'; pop.style.top = Math.max(4, r.bottom + 4) + 'px';
    pop.addEventListener('mousedown', e => { e.preventDefault(); });
    pop.addEventListener('click', () => { const p = pop; pop = null; selectionToTodo(); if(p){ p.remove(); } });
    document.body.append(pop);
  }
  host.addEventListener('mouseup', e => { if(pop && e.target === pop){ return; } show(); });
  host.addEventListener('keydown', e => {
    if(e.altKey && (e.key || '').toLowerCase() === 't'){
      const s = window.getSelection();
      if(!s || !(s.toString() || '').trim()){ return; }
      e.preventDefault(); if(pop){ pop.remove(); pop = null; } selectionToTodo();
    }
  });
}
installSelectionTodo(document);
// 待辦提醒：每 60 秒問一次 /todo/due；標題用 textContent 放進去，不拼 HTML
async function deskmateRemind(id, kind, bar){
  await fetch('/todo/remind', {method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({id: id, kind: kind})});
  bar.remove();
}
async function deskmateCheckDue(){
  try{
    if(document.getElementById('deskmate-reminder')) return;
    const j = await (await fetch('/todo/due')).json();
    if(!j.items || !j.items.length) return;
    const x = j.items[0], bar = document.createElement('div'), msg = document.createElement('span');
    bar.id = 'deskmate-reminder'; bar.setAttribute('role', 'alert');
    bar.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:9;background:#fff3cd;color:#222;padding:12px;text-align:center';
    msg.textContent = '提醒：' + x.title + (x.due ? '（' + x.due + (x.time ? ' ' + x.time : '') + '）' : '') + ' ';
    bar.append(msg);
    [['知道了', 'ack'], ['延後 10 分鐘', 'snooze']].forEach(([label, kind]) => {
      const b = document.createElement('button'); b.type = 'button'; b.textContent = label;
      b.style.marginLeft = '8px'; b.addEventListener('click', () => deskmateRemind(x.id, kind, bar));
      bar.append(b);
    });
    document.body.prepend(bar);
    if(window.Notification && Notification.permission === 'granted') new Notification('Deskmate 提醒', {body: x.title});
  }catch(e){}
}
deskmateCheckDue(); setInterval(deskmateCheckDue, 60000);
</script>
"""


def int_arg(name, default, lo, hi):
    try:
        return max(lo, min(hi, int(request.args.get(name, default))))
    except ValueError:
        return default
