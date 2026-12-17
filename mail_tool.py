# -*- coding: utf-8 -*-
# 待處理信件：列出 Outlook 收件匣中「收件者只有我一位（副本幾個人都不管）」、主旨沒有［］、且「還沒標完成」的信，
# 依「內文」判斷要不要處理（不看寄件者是誰）。回覆或轉寄過都不算處理完，要標「完成」才算。
import re
from datetime import datetime, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string, request

from common import (ACT_JS, INBOX, naive, newest_part, open_item, outlook,
                    read_action, run_action, smtp)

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

DONE_VERBS = {102, 103, 104}   # 已回覆、全部回覆、已轉寄
# Outlook 內部屬性名稱（拆開寫，避免被信件軟體改成連結）
PR_LAST_VERB = "http:" + "//schemas" + ".microsoft" + ".com/mapi/proptag/0x10810003"


def score(subject, body):
    """依主旨和最新一段內文打分數，回傳 (分數, 理由清單)"""
    text = newest_part(body)   # 只看最新一段，不看引用的舊信
    low = (subject or "").lower() + "\n" + text.lower()
    s, why = 0, []
    noise = [k for k in NOISE if k in low]
    if noise:
        s -= 5 * len(noise)
        why.append("系統字眼:" + ",".join(noise))
        for k in noise:   # 先拿掉，免得「請勿回覆」被算成請託
            low = low.replace(k, "")
    acts = [k for k in ACTION if k in low]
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
def list_mail(days, only_unread):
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
                if any(c in (it.Subject or "") for c in BRACKETS):
                    continue
                # 收件者（不算副本）只有我一個；副本有幾個人都不管
                rs = it.Recipients
                to = [rs.Item(i) for i in range(1, rs.Count + 1) if rs.Item(i).Type == 1]   # 1 = 收件者
                if len(to) != 1 or smtp(to[0].AddressEntry) != me:
                    continue
                if it.FlagStatus == 1 or (only_unread and not it.UnRead):   # 1 = 已標完成
                    continue
                try:
                    verb = it.PropertyAccessor.GetProperty(PR_LAST_VERB)
                except Exception:
                    verb = 0
                s, why = score(it.Subject, it.Body)
                rows.append(dict(score=s, time=t, sender=it.SenderName or "",
                                 subject=it.Subject or "(無主旨)", unread=bool(it.UnRead),
                                 replied=verb in DONE_VERBS, why=why, id=it.EntryID))
            except Exception:
                continue   # 單封讀不到就跳過，不要整頁壞掉
    rows.sort(key=lambda x: (-x["score"], x["time"]))
    return rows


def complete_mail(entry_id):
    with outlook() as ns:
        it = ns.GetItemFromID(entry_id)
        it.FlagStatus = 1   # 標成「完成」
        it.Save()


# ---------- 網頁 ----------
PAGE = """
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
<tr><th></th><th>分數</th><th>時間</th><th>寄件者</th><th>主旨／判斷理由</th><th></th></tr>
{% for r in shown %}
<tr id="r{{ loop.index }}" class="{{ 'low' if r.score < cfg.threshold }}">
 <td title="{{ '未讀' if r.unread else ('已回覆但還沒標完成' if r.replied else '') }}">{{ '●' if r.unread else ('↩' if r.replied else '') }}</td>
 <td class="score">{{ r.score }}</td>
 <td style="white-space:nowrap">{{ r.time.strftime('%m/%d %H:%M') }}</td>
 <td>{{ r.sender }}</td>
 <td>{{ r.subject }}<div class="why">{{ r.why|join(' / ') }}</div></td>
 <td style="white-space:nowrap">
  <button onclick="act(u,'open','{{ r.id }}')">開啟</button>
  <button onclick="act(u,'done','{{ r.id }}','r{{ loop.index }}')">標完成</button>
  <button data-id="{{ r.id }}" data-title="{{ r.subject }}" onclick="toTodo(this)">轉成待辦</button>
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
"""


def read_cfg():
    a = request.args
    cfg = dict(DEFAULT)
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
    rows, error = [], None
    try:
        rows = list_mail(cfg["days"], cfg["only_unread"])
    except Exception as e:
        error = repr(e)
    hits = sum(1 for r in rows if r["score"] >= cfg["threshold"])
    shown = rows if cfg["show_low"] else [r for r in rows if r["score"] >= cfg["threshold"]]
    body = render_template_string(PAGE, cfg=cfg, rows=rows, shown=shown, hits=hits, error=error) + ACT_JS
    return current_app.config["PAGE"]("待處理信件", body, "/mail")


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


def summary():
    """首頁總覽用：回傳 (數量, 說明)"""
    rows = list_mail(DEFAULT["days"], False)
    n = sum(1 for r in rows if r["score"] >= DEFAULT["threshold"])
    unread = sum(1 for r in rows if r["score"] >= DEFAULT["threshold"] and r["unread"])
    return n, f"其中 {unread} 封未讀" if n else "沒有要處理的信"


bp.summary = summary
