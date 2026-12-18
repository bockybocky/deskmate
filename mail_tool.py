# -*- coding: utf-8 -*-
# 待處理信件：列出 Outlook 收件匣中「收件者只有我一位（副本幾個人都不管）」、主旨沒有［］、且「還沒標完成」的信，
# 依「內文」判斷要不要處理（不看寄件者是誰）。回覆或轉寄過都不算處理完，要標「完成」才算。
import re
from datetime import datetime, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string, request

import cache
from common import (ACT_JS, INBOX, naive, open_item, outlook,
                    read_action, run_action, smtp, data_get, data_set)
from deadline import find_deadline

bp = Blueprint("mail", __name__)

# ---------- 預設值（網頁上可以改） ----------
DEFAULT = dict(days=30, threshold=3, show_low=False, only_unread=False)

# ---------- 判斷規則（可以自己加字） ----------
NOISE = ["系統自動", "自動發送", "自動產生", "請勿回覆", "請勿直接回覆",
         "此信件為系統", "此為系統", "do not reply", "do-not-reply",
         "automatically generated", "unsubscribe", "取消訂閱", "排程報表"]
ACTION = ["請", "麻煩", "協助", "幫忙", "確認", "回覆", "審核", "簽核",
          "核准", "提供", "處理", "please", "could you", "can you",
          "kindly", "need your", "approve", "review", "confirm"]
DEADLINE = re.compile(
    r"(\d{1,2}\s*[/月]\s*\d{1,2}\s*日?\s*(前|以前|之前)?|截止|期限|到期|"
    r"盡快|儘快|今天|明天|本週|這週|下週一|asap|deadline|due\b|by (mon|tue|wed|thu|fri|eod))",
    re.I)

BRACKETS = "［］[]"   # 主旨有這些括號就不列

FILTER_DEFAULT = dict(days=30, threshold=3, show_low=False, only_unread=False,
                      only_me=True, subject_excludes=list(BRACKETS),
                      sender_excludes=[], noise=list(NOISE), action=list(ACTION))


def filters():
    """讀取每台電腦自己的篩選設定；舊版或不完整資料安全地補上預設值。"""
    saved = data_get("mail_filters", {})
    cfg = {k: (list(v) if isinstance(v, list) else v) for k, v in FILTER_DEFAULT.items()}
    if isinstance(saved, dict):
        for k in cfg:
            if k in saved and isinstance(saved[k], type(cfg[k])):
                cfg[k] = saved[k]
    return cfg

DONE_VERBS = {102, 103, 104}   # 已回覆、全部回覆、已轉寄
# Outlook 內部屬性名稱（拆開寫，避免被信件軟體改成連結）
PR_LAST_VERB = "http:" + "//schemas" + ".microsoft" + ".com/mapi/proptag/0x10810003"


def score(subject, text, cfg=None):
    """依主旨和最新一段內文打分數，回傳 (分數, 理由清單)"""
    low = (subject or "").lower() + "\n" + text.lower()
    s, why = 0, []
    cfg = cfg or FILTER_DEFAULT
    noise = [k for k in cfg["noise"] if k.lower() in low]
    if noise:
        s -= 5 * len(noise)
        why.append("系統字眼:" + ",".join(noise))
        for k in noise:   # 先拿掉，免得「請勿回覆」被算成請託
            low = low.replace(k.lower(), "")
    acts = [k for k in cfg["action"] if k.lower() in low]
    if acts:
        s += min(len(acts), 3) * 2
        why.append("請託:" + ",".join(acts[:3]))
    m = DEADLINE.search(low)
    if m:
        s += 2
        why.append("期限:" + m.group(0).strip())
    q = low.count("?") + low.count("？")
    if q:
        s += min(q, 2)
        why.append(f"問句x{q}")
    return s, why




# ---------- Outlook ----------
def list_mail(days, only_unread, cfg=None):
    cfg = cfg or filters()
    rows = []
    with outlook() as ns:
        me = smtp(ns.CurrentUser.AddressEntry)
        cutoff = datetime.now() - timedelta(days=days)
        items = ns.GetDefaultFolder(INBOX).Items
        items.Sort("[ReceivedTime]", True)
        for it in items:
            try:
                if it.Class != 43:   # 只看郵件
                    continue
                t = naive(it.ReceivedTime)
                if t < cutoff:
                    break
                # 主旨有［］或 [] 的不列（通常是系統或群組加的標籤）
                if any(c.lower() in (it.Subject or "").lower() for c in cfg["subject_excludes"]):
                    continue
                # 收件者（不算副本）只有我一個；副本有幾個人都不管
                rs = it.Recipients
                to = [rs.Item(i) for i in range(1, rs.Count + 1) if rs.Item(i).Type == 1]   # 1 = 收件者
                mine = [r for r in to if smtp(r.AddressEntry) == me]
                if not mine or (cfg["only_me"] and len(to) != 1):
                    continue
                sender_low = (it.SenderName or "").lower()
                if any(k.lower() in sender_low for k in cfg["sender_excludes"]):
                    continue
                if it.FlagStatus == 1 or (only_unread and not it.UnRead):   # 1 = 已標完成
                    continue
                try:
                    verb = it.PropertyAccessor.GetProperty(PR_LAST_VERB)
                except Exception:
                    verb = 0
                body = cache.newest(it)
                s, why = score(it.Subject, body, cfg)
                due = find_deadline((it.Subject or '') + "\n" + body, t)
                rows.append(dict(score=s, time=t, sender=it.SenderName or "",
                                 subject=it.Subject or "(無主旨)", unread=bool(it.UnRead),
                                   replied=verb in DONE_VERBS, why=why, id=it.EntryID, due=due, body=body))
            except Exception:
                continue   # 單封讀不到就跳過，不要整頁壞掉
    today = datetime.now().date()
    def rank(x):
        if not x["due"]: return (4, -x["score"], x["time"])
        d = x["due"]["date"]
        return (0 if d < today else 1 if d == today else 2 if d == today + timedelta(days=1) else 3, d, x["time"])
    rows.sort(key=rank)
    return rows


def complete_mail(entry_id):
    with outlook() as ns:
        it = ns.GetItemFromID(entry_id)
        it.FlagStatus = 1   # 標成「完成」
        it.Save()


# ---------- 網頁 ----------
PAGE = """
<style>
.filter-settings summary{cursor:pointer;font-weight:bold;color:#2b3a55}.filter-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:12px;margin-top:12px}.filter-grid textarea{width:100%;height:105px;box-sizing:border-box}.filter-grid label{display:block;margin:4px 0}.save-msg{margin-left:8px;color:#287a35}
</style>
<div class="card filter-settings"><details>
<summary>篩選條件設定</summary>
<div class="filter-grid">
 <div><label>預設往回看 <input id="fdays" type="number" min="1" max="365" value="{{ saved.days }}"> 天</label><label>預設分數門檻 <input id="fthreshold" type="number" min="-20" max="50" value="{{ saved.threshold }}"></label><label><input id="fshow" type="checkbox" {{ 'checked' if saved.show_low }}> 預設列低分</label><label><input id="funread" type="checkbox" {{ 'checked' if saved.only_unread }}> 預設只看未讀</label><label><input id="fonly" type="checkbox" {{ 'checked' if saved.only_me }}> 只列收件者只有我一個的信</label></div>
 <label>主旨含這些字就不列<textarea id="fsubject">{{ saved.subject_excludes|join('\n') }}</textarea></label>
 <label>寄件者含這些字就不列<textarea id="fsender">{{ saved.sender_excludes|join('\n') }}</textarea></label>
 <label>系統通知字眼（扣分）<textarea id="fnoise">{{ saved.noise|join('\n') }}</textarea></label>
 <label>請託字眼（加分）<textarea id="faction">{{ saved.action|join('\n') }}</textarea></label>
</div><button type="button" onclick="saveFilters(false)">儲存</button> <button type="button" onclick="saveFilters(true)">恢復預設</button><span id="saveMsg" class="save-msg"></span>
</details></div>
<div class="card">
<form method="get">
 <label>往回看 <input type="number" name="days" min="1" max="365" value="{{ cfg.days }}"> 天</label>
 <label>分數 ≥ <input type="number" name="threshold" value="{{ cfg.threshold }}"> 才算要處理</label>
 <label><input type="checkbox" name="show_low" value="1" {{ 'checked' if cfg.show_low }}> 低分的也列出</label>
 <label><input type="checkbox" name="only_unread" value="1" {{ 'checked' if cfg.only_unread }}> 只看未讀</label>
 <button type="submit">重新整理</button>
</form>
</div>
{% if error %}
<div class="card err">讀不到 Outlook：{{ error }}<br>請確認 Outlook 有開著，而且 lib 資料夾和 app.py 放在一起。</div>
{% else %}
<div class="card">
<h3>要處理 {{ hits }} 封　<span class="why">（共檢查 {{ rows|length }} 封只寄給你、還沒標完成的信）</span></h3>
<table>
<tr><th></th><th>分數</th><th>時間</th><th>寄件者</th><th>主旨／判斷理由</th><th>期限</th><th></th></tr>
{% for r in shown %}
<tr id="row-{{ r.id[:16] }}" class="{{ 'low' if r.score < cfg.threshold }} {{ 'err' if r.due and r.due.date < today }}">
 <td title="{{ '未讀' if r.unread else ('已回覆但還沒標完成' if r.replied else '') }}">{{ '●' if r.unread else ('↩' if r.replied else '') }}</td>
 <td class="score">{{ r.score }}</td>
 <td style="white-space:nowrap">{{ r.time.strftime('%m/%d %H:%M') }}</td>
 <td>{{ r.sender }}</td>
 <td>{{ r.subject }}<div class="why">{{ r.why|join(' / ') }}</div></td>
 <td><details><summary>看內文</summary><pre class="mail-body">{{ r.body }}</pre></details></td>
 <td class="{{ 'err' if r.due and r.due.date < today }}">{% if r.due %}{{ r.due.date.strftime('%Y/%m/%d') }}{% if r.due.time %} {{ r.due.time.strftime('%H:%M') }}{% endif %}{% if r.due.date < today %}（已逾期）{% endif %}{% else %}—{% endif %}</td>
 <td style="white-space:nowrap">
  <button onclick="act(u,'open','{{ r.id }}')">開啟</button>
  <button onclick="act(u,'done','{{ r.id }}','row-{{ r.id[:16] }}')">標完成</button>
  <button data-id="{{ r.id }}" data-title="{{ r.subject }}" {% if r.due %}data-due="{{ r.due.date.isoformat() }}"{% if r.due.time %} data-time="{{ r.due.time.strftime('%H:%M') }}"{% endif %}{% endif %} onclick="toTodo(this)">轉成待辦</button>
 </td>
</tr>
{% else %}
<tr><td colspan="6">目前沒有要處理的信 🎉</td></tr>
{% endfor %}
</table>
<p class="why">● 未讀　↩ 已回覆但還沒標完成（回覆或轉寄不算處理完，要在 Outlook 標「完成」或按這裡的「標完成」）</p>
</div>
{% endif %}
<script>const u = '{{ url_for("mail.action") }}';</script>
<script>
const lines=id=>document.getElementById(id).value.split(/\\r?\\n/);
async function saveFilters(reset){
 const body=reset?{reset:true}:{days:Number(fdays.value),threshold:Number(fthreshold.value),show_low:fshow.checked,only_unread:funread.checked,only_me:fonly.checked,subject_excludes:lines('fsubject'),sender_excludes:lines('fsender'),noise:lines('fnoise'),action:lines('faction')};
 const r=await fetch('{{ url_for("mail.filter_settings") }}',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)}); const j=await r.json();
 if(!r.ok){saveMsg.textContent='沒存成：'+j.error;return} saveMsg.textContent='已儲存'; location.href='{{ url_for("mail.index") }}';
}
</script>
"""


def read_cfg():
    a = request.args
    cfg = filters()
    if a:   # 有送出表單才用表單的值
        try:
            cfg["days"] = max(1, min(365, int(a.get("days", cfg["days"]))))
            cfg["threshold"] = int(a.get("threshold", cfg["threshold"]))
        except ValueError:
            pass
        cfg["show_low"] = a.get("show_low") == "1"
        cfg["only_unread"] = a.get("only_unread") == "1"
    return cfg


@bp.route("/")
def index():
    cfg = read_cfg()
    saved = filters()
    rows, error = [], None
    try:
        rows = list_mail(cfg["days"], cfg["only_unread"], cfg)
    except Exception as e:
        error = repr(e)
    hits = sum(1 for r in rows if r["score"] >= cfg["threshold"])
    shown = rows if cfg["show_low"] else [r for r in rows if r["score"] >= cfg["threshold"]]
    body = render_template_string(PAGE, cfg=cfg, saved=saved, rows=rows, shown=shown, hits=hits, error=error, today=datetime.now().date()) + ACT_JS
    return current_app.config["PAGE"]("待處理信件", body, "/mail")


@bp.post("/clear-cache")
def clear_cache():
    ok = cache.clear()
    body = ('<div class="card">本機快取已清除。回到各頁時會重新讀取信件內文。</div>' if ok else
            '<div class="card err">快取目前無法清除；各頁仍可直接讀取 Outlook。</div>')
    return current_app.config["PAGE"]("清除本機快取", body, "/")


@bp.route("/action", methods=["POST"])
def action():
    kind, eid, err = read_action()
    if err:
        return err
    if kind == "open":
        return run_action(open_item, eid)
    if kind == "done":
        return run_action(complete_mail, eid)
    return jsonify(ok=False, error="不認得的動作"), 400


def _clean_list(value, name):
    if not isinstance(value, list):
        raise ValueError(f"{name} 必須是清單")
    if len(value) > 200:
        raise ValueError(f"{name} 最多 200 項")
    out = []
    for item in value:
        if not isinstance(item, str):
            raise ValueError(f"{name} 每項必須是文字")
        item = item.strip()
        if len(item) > 50:
            raise ValueError(f"{name} 每項最多 50 字")
        if item:
            out.append(item)
    return out


@bp.route("/filters", methods=["POST"])
def filter_settings():
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    d = request.get_json(silent=True)
    if not isinstance(d, dict):
        return jsonify(ok=False, error="格式不對"), 400
    if d.get("reset") is True:
        data_set("mail_filters", FILTER_DEFAULT)
        return jsonify(ok=True, filters=FILTER_DEFAULT)
    try:
        days, threshold = int(d.get("days")), int(d.get("threshold"))
        if not 1 <= days <= 365 or not -20 <= threshold <= 50:
            raise ValueError("天數或門檻超出範圍")
        if not all(isinstance(d.get(k), bool) for k in ("show_low", "only_unread", "only_me")):
            raise ValueError("開關格式不對")
        cfg = dict(days=days, threshold=threshold, show_low=d["show_low"],
                   only_unread=d["only_unread"], only_me=d["only_me"])
        for key in ("subject_excludes", "sender_excludes", "noise", "action"):
            cfg[key] = _clean_list(d.get(key), key)
    except (TypeError, ValueError) as e:
        return jsonify(ok=False, error=str(e)), 400
    data_set("mail_filters", cfg)
    return jsonify(ok=True, filters=cfg)


def summary():
    """首頁總覽用：回傳 (數量, 說明)"""
    cfg = filters()
    rows = list_mail(cfg["days"], cfg["only_unread"], cfg)
    n = sum(1 for r in rows if r["score"] >= cfg["threshold"])
    unread = sum(1 for r in rows if r["score"] >= cfg["threshold"] and r["unread"])
    return n, f"其中 {unread} 封未讀" if n else "沒有要處理的信"


bp.summary = summary
