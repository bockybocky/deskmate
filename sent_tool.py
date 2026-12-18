# -*- coding: utf-8 -*-
# 看「寄件備份」的兩個工具：
#   我答應的事：我寄出的信裡寫了「我會、稍後給您、明天提供」這類承諾，還沒標完成的
#   等別人回覆：我寄出去的請託或問題，過了幾天還沒人回的
# 都是依內文判斷，只讀你電腦上的 Outlook。
# 「標完成／不用追了」記在 app.py 旁邊的 deskmate_data.json，不會改動你的信。
import re
from datetime import datetime, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string

import cache
from common import (ACT_JS, INBOX, SENT, done_ids, int_arg, mark_done, naive,
                    open_item, outlook, read_action, run_action)
from mail_tool import score
from deadline import find_deadline

# ---------- 承諾的說法（可以自己加） ----------
PROMISE = re.compile(
    r"(我會|我再|我這邊會|我們會|會再|再回覆|再回報|再提供|再給您|再跟您|再和您|再與您|"
    r"稍後|晚點|晚一點|待會|等等再|明天(提供|給|回|寄|補)|今天(提供|給|回|寄|補)|"
    r"下週(提供|給|回|寄|補)|盡快(提供|給|回覆|處理)|儘快(提供|給|回覆|處理)|"
    r"確認後|處理後|整理後|回頭|後續(提供|回覆|補上)|再補|補上|"
    r"i'll|i will|we'll|we will|will send|will get back|will follow up|"
    r"let me check|get back to you|follow up)", re.I)
# 這些是客套話，不算承諾
POLITE = re.compile(r"(會再跟您確認一下是否|謝謝|thank you|thanks)", re.I)
SENT_CUT = re.compile(r"[。！？!?\n]|\.\s")


def promise_lines(text):
    """找出最新一段內文裡含承諾的句子"""
    out = []
    for sent in SENT_CUT.split(text):
        sent = sent.strip()
        if 4 <= len(sent) <= 200 and PROMISE.search(sent) and not POLITE.fullmatch(sent):
            out.append(sent)
    return out[:3]


def to_names(it):
    try:
        return it.To or ""
    except Exception:
        return ""


def scan_sent(ns, days):
    """寄件備份最近 days 天的信，新的在前"""
    cutoff = datetime.now() - timedelta(days=days)
    items = ns.GetDefaultFolder(SENT).Items
    items.Sort("[SentOn]", True)
    for it in items:
        try:
            if it.Class != 43:
                continue
            t = naive(it.SentOn)
            if t < cutoff:
                break
            yield it, t
        except Exception:
            continue


def inbox_latest(ns, days):
    """收件匣裡每個對話最後一次收到信的時間"""
    latest = {}
    cutoff = datetime.now() - timedelta(days=days)
    items = ns.GetDefaultFolder(INBOX).Items
    items.Sort("[ReceivedTime]", True)
    for it in items:
        try:
            if it.Class != 43:
                continue
            t = naive(it.ReceivedTime)
            if t < cutoff:
                break
            cid = it.ConversationID
            if cid and cid not in latest:
                latest[cid] = t
        except Exception:
            continue
    return latest


# ====================== 我答應的事 ======================
promises_bp = Blueprint("promises", __name__)
P_DEFAULT = dict(days=14)


def list_promises(days):
    done = done_ids("promises")
    rows, later_sent = [], {}
    with outlook() as ns:
        for it, t in scan_sent(ns, days):   # 新的在前
            cid = getattr(it, "ConversationID", "") or it.EntryID
            body = cache.newest(it)
            lines = promise_lines(body)
            due = find_deadline("\n".join(lines) if lines else body, t)
            if lines and it.EntryID not in done:
                rows.append(dict(time=t, to=to_names(it), subject=it.Subject or "(無主旨)",
                                 lines=lines, id=it.EntryID,
                                   followed=cid in later_sent, due=due, body=body))   # 之後同一串又寄過信
            later_sent.setdefault(cid, t)
    rows.sort(key=lambda x: x["time"])   # 舊的在前，越早答應的越該先做
    return rows


P_PAGE = """
<div class="card"><form method="get">
 <label>往回看 <input type="number" name="days" min="1" max="90" value="{{ days }}"> 天的寄件備份</label>
 <button type="submit">重新整理</button>
</form></div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>{% else %}
<div class="card">
<h3>你答應過、還沒標完成的有 {{ rows|length }} 件</h3>
<table>
<tr><th>寄出時間</th><th>寄給</th><th>主旨／你寫的承諾</th><th>期限</th><th></th></tr>
{% for r in rows %}
<tr id="row-{{ r.id[:16] }}" class="{{ 'err' if r.due and r.due.date < today }}">
 <td style="white-space:nowrap">{{ r.time.strftime('%m/%d %H:%M') }}</td>
 <td>{{ r.to }}</td>
 <td>{{ r.subject }}{% if r.followed %} <span class="why">↪ 之後同一串有再寄信</span>{% endif %}
   {% for l in r.lines %}<div class="why">「{{ l }}」</div>{% endfor %}</td>
 <td><details><summary>看內文</summary><pre>{{ r.body }}</pre></details></td>
 <td>{% if r.due %}{{ r.due.date.strftime('%Y/%m/%d') }}{% if r.due.time %} {{ r.due.time.strftime('%H:%M') }}{% endif %}{% else %}—{% endif %}</td>
 <td style="white-space:nowrap">
  <button onclick="act(u,'open','{{ r.id }}')">開啟</button>
  <button onclick="act(u,'done','{{ r.id }}','row-{{ r.id[:16] }}')">做完了</button>
  <button data-id="{{ r.id }}" data-source="信件" data-due="{{ r.due.date.isoformat() if r.due else '' }}" data-time="{{ r.due.time.strftime('%H:%M') if r.due and r.due.time else '' }}" data-title="{{ r.lines[0] }}（{{ r.to }}）" onclick="toTodo(this)">轉成待辦</button>
 </td>
</tr>
{% else %}<tr><td colspan="4">沒有找到還沒做完的承諾 🎉</td></tr>{% endfor %}
</table>
<p class="why">↪ 表示之後你在同一串又寄過信，可能已經給了，看一下再按「做完了」。按了只記在這台電腦，不會改動信件。</p>
</div>{% endif %}
<script>const u = '{{ url_for("promises.action") }}';</script>
"""


@promises_bp.route("/")
def promises_index():
    days = int_arg("days", P_DEFAULT["days"], 1, 90)
    rows, error = [], None
    try:
        rows = list_promises(days)
    except Exception as e:
        error = repr(e)
    body = render_template_string(P_PAGE, rows=rows, days=days, error=error, today=datetime.now().date()) + ACT_JS
    return current_app.config["PAGE"]("我答應的事", body, "/promises")


def promises_action():
    kind, eid, err = read_action()
    if err:
        return err
    if kind == "open":
        return run_action(open_item, eid)
    if kind == "done":
        return run_action(mark_done, "promises", eid)
    return jsonify(ok=False, error="不認得的動作"), 400


promises_bp.add_url_rule("/action", "action", promises_action, methods=["POST"])


def promises_summary():
    rows = list_promises(P_DEFAULT["days"])
    old = sum(1 for r in rows if r["time"] < datetime.now() - timedelta(days=2))
    return len(rows), f"其中 {old} 件超過 2 天" if rows else "沒有掛著的承諾"


promises_bp.summary = promises_summary


# ====================== 等別人回覆 ======================
waiting_bp = Blueprint("waiting", __name__)
W_DEFAULT = dict(days=21, wait=2, threshold=3)


def list_waiting(days, wait, threshold):
    done = done_ids("waiting")
    now = datetime.now()
    rows, seen = [], set()
    with outlook() as ns:
        replies = inbox_latest(ns, days + 7)
        for it, t in scan_sent(ns, days):   # 新的在前，每個對話只看我最後寄的那封
            cid = getattr(it, "ConversationID", "") or it.EntryID
            if cid in seen:
                continue
            seen.add(cid)
            if it.EntryID in done or now - t < timedelta(days=wait):
                continue
            if replies.get(cid) and replies[cid] > t:   # 之後有收到同一串的信
                continue
            body = cache.newest(it)
            s, why = score(it.Subject, body)
            due = find_deadline((it.Subject or '') + "\n" + body, t)
            if s < threshold:
                continue
            rows.append(dict(time=t, days=(now - t).days, to=to_names(it),
                             subject=it.Subject or "(無主旨)", why=why, id=it.EntryID, due=due, body=body))
    rows.sort(key=lambda x: x["time"])   # 等最久的在前
    return rows


W_PAGE = """
<div class="card"><form method="get">
 <label>往回看 <input type="number" name="days" min="1" max="90" value="{{ cfg.days }}"> 天</label>
 <label>超過 <input type="number" name="wait" min="0" max="30" value="{{ cfg.wait }}"> 天沒回才列</label>
 <label>請託分數 ≥ <input type="number" name="threshold" value="{{ cfg.threshold }}"></label>
 <button type="submit">重新整理</button>
</form></div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>{% else %}
<div class="card">
<h3>在等別人回的有 {{ rows|length }} 封</h3>
<table>
<tr><th>寄出時間</th><th>等了</th><th>寄給</th><th>主旨／判斷理由</th><th>期限</th><th></th></tr>
{% for r in rows %}
<tr id="row-{{ r.id[:16] }}" class="{{ 'err' if r.due and r.due.date < today }}">
 <td style="white-space:nowrap">{{ r.time.strftime('%m/%d %H:%M') }}</td>
 <td class="score">{{ r.days }} 天</td>
 <td>{{ r.to }}</td>
 <td>{{ r.subject }}<div class="why">{{ r.why|join(' / ') }}</div></td>
 <td><details><summary>看內文</summary><pre>{{ r.body }}</pre></details></td>
 <td>{% if r.due %}{{ r.due.date.strftime('%Y/%m/%d') }}{% if r.due.time %} {{ r.due.time.strftime('%H:%M') }}{% endif %}{% if r.due.date < today %}（已過期限 {{ (today-r.due.date).days }} 天）{% endif %}{% else %}—{% endif %}</td>
 <td style="white-space:nowrap">
  <button onclick="act(u,'open','{{ r.id }}')">開啟</button>
  <button onclick="act(u,'done','{{ r.id }}','row-{{ r.id[:16] }}')">不用追了</button>
  <button data-id="{{ r.id }}" data-source="信件" data-due="{{ r.due.date.isoformat() if r.due else '' }}" data-time="{{ r.due.time.strftime('%H:%M') if r.due and r.due.time else '' }}" data-title="{{ r.subject }}" onclick="toTodo(this)">轉成待辦</button>
 </td>
</tr>
{% else %}<tr><td colspan="5">沒有在等的回覆 🎉</td></tr>{% endfor %}
</table>
<p class="why">只看收件匣有沒有同一串的新信。如果回信被規則移到別的資料夾，這裡會以為還沒回。</p>
</div>{% endif %}
<script>const u = '{{ url_for("waiting.action") }}';</script>
"""


@waiting_bp.route("/")
def waiting_index():
    cfg = dict(days=int_arg("days", W_DEFAULT["days"], 1, 90),
               wait=int_arg("wait", W_DEFAULT["wait"], 0, 30),
               threshold=int_arg("threshold", W_DEFAULT["threshold"], -50, 50))
    rows, error = [], None
    try:
        rows = list_waiting(**cfg)
    except Exception as e:
        error = repr(e)
    body = render_template_string(W_PAGE, rows=rows, cfg=cfg, error=error, today=datetime.now().date()) + ACT_JS
    return current_app.config["PAGE"]("等別人回覆", body, "/waiting")


def waiting_action():
    kind, eid, err = read_action()
    if err:
        return err
    if kind == "open":
        return run_action(open_item, eid)
    if kind == "done":
        return run_action(mark_done, "waiting", eid)
    return jsonify(ok=False, error="不認得的動作"), 400


waiting_bp.add_url_rule("/action", "action", waiting_action, methods=["POST"])


def waiting_summary():
    rows = list_waiting(**W_DEFAULT)
    old = sum(1 for r in rows if r["days"] >= 5)
    return len(rows), f"其中 {old} 封等超過 5 天" if rows else "沒有在等的回覆"


waiting_bp.summary = waiting_summary
