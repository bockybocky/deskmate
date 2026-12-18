# -*- coding: utf-8 -*-
# 還沒回的會議邀請：收件匣裡的會議邀請，會議還沒開始、你也還沒接受／拒絕／暫定的。
# 只列出來，按「開啟」在 Outlook 打開邀請自己回覆，這裡不會替你回任何邀請。
from datetime import datetime, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string

from common import (ACT_JS, INBOX, int_arg, naive, open_item, outlook,
                    read_action, run_action)

bp = Blueprint("invites", __name__)
DEFAULT = dict(days=60)   # 看最近幾天收到的邀請
NOT_ANSWERED = {0, 5}     # 0 = 沒有回覆，5 = 尚未回應


def list_invites(days):
    now = datetime.now()
    cutoff = now - timedelta(days=days)
    rows, seen = [], set()
    with outlook() as ns:
        items = ns.GetDefaultFolder(INBOX).Items
        items.Sort("[ReceivedTime]", True)
        for it in items:
            try:
                if naive(it.ReceivedTime) < cutoff:
                    break
                if not str(it.MessageClass).startswith("IPM.Schedule.Meeting.Request"):
                    continue
                ap = it.GetAssociatedAppointment(False)
                if ap is None:
                    continue
                start = naive(ap.Start)
                if start < now or ap.ResponseStatus not in NOT_ANSWERED:
                    continue
                key = (ap.Subject, start)   # 同一場會議更新多次只列一次
                if key in seen:
                    continue
                seen.add(key)
                rows.append(dict(start=start, end=naive(ap.End), subject=ap.Subject or "(無主旨)",
                                 organizer=getattr(ap, "Organizer", "") or it.SenderName or "",
                                 where=ap.Location or "", received=naive(it.ReceivedTime),
                                 id=it.EntryID))
            except Exception:
                continue
    rows.sort(key=lambda x: x["start"])   # 越快開的越前面
    return rows


PAGE = """
<div class="card"><form method="get">
 <label>看最近 <input type="number" name="days" min="1" max="180" value="{{ days }}"> 天收到的邀請</label>
 <button type="submit">重新整理</button>
</form></div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>{% else %}
<div class="card">
<h3>還沒回的會議邀請有 {{ rows|length }} 個</h3>
<table>
<tr><th>會議時間</th><th>主旨</th><th>召集人</th><th>地點</th><th></th></tr>
{% for r in rows %}
<tr>
 <td style="white-space:nowrap">{{ r.start.strftime('%m/%d') }}（{{ wd[r.start.weekday()] }}）{{ r.start.strftime('%H:%M') }}–{{ r.end.strftime('%H:%M') }}</td>
 <td>{{ r.subject }}<div class="why">{{ r.received.strftime('%m/%d') }} 收到</div></td>
 <td>{{ r.organizer }}</td>
 <td>{{ r.where }}</td>
 <td><button onclick="act(u,'open','{{ r.id }}')">開啟</button><button data-id="{{ r.id }}" data-source="會議" data-due="{{ r.start.date().isoformat() }}" data-time="{{ r.start.strftime('%H:%M') }}" data-title="{{ r.subject }}：" onclick="toTodo(this)">轉成待辦</button></td>
</tr>
{% else %}<tr><td colspan="5">沒有還沒回的邀請 🎉</td></tr>{% endfor %}
</table>
<p class="why">按「開啟」在 Outlook 打開邀請，再自己按接受、暫定或拒絕。這裡不會替你回覆。</p>
</div>{% endif %}
<script>const u = '{{ url_for("invites.action") }}';</script>
"""


@bp.route("/")
def index():
    days = int_arg("days", DEFAULT["days"], 1, 180)
    rows, error = [], None
    try:
        rows = list_invites(days)
    except Exception as e:
        error = repr(e)
    body = render_template_string(PAGE, rows=rows, days=days, error=error,
                                  wd="一二三四五六日") + ACT_JS
    return current_app.config["PAGE"]("會議邀請", body, "/invites")


@bp.route("/action", methods=["POST"])
def action():
    kind, eid, err = read_action()
    if err:
        return err
    if kind == "open":
        return run_action(open_item, eid)
    return jsonify(ok=False, error="不認得的動作"), 400


def summary():
    rows = list_invites(DEFAULT["days"])
    soon = sum(1 for r in rows if r["start"] < datetime.now() + timedelta(days=2))
    return len(rows), f"其中 {soon} 個在兩天內" if rows else "邀請都回過了"


bp.summary = summary
