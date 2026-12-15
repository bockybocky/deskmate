# -*- coding: utf-8 -*-
# 本週工作摘要：這週收到和寄出的信，依對話串整理，列出主旨、往來幾封、跟誰。
# 下面有一段純文字可以直接複製去寫週報。不用 AI，只是整理，資料不會送出這台電腦。
import re
from datetime import datetime, timedelta

from flask import Blueprint, current_app, render_template_string, request

from common import INBOX, SENT, int_arg, naive, newest_part, outlook
from mail_tool import NOISE

bp = Blueprint("weekly", __name__)
PREFIX = re.compile(r"^\s*((re|fw|fwd|回覆|轉寄|答覆|轉送)\s*[:：]\s*)+", re.I)


def week_range(offset):
    """offset=0 這週（週一到現在），1 上週"""
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    monday = today - timedelta(days=today.weekday()) - timedelta(weeks=offset)
    end = monday + timedelta(days=7) if offset else datetime.now()
    return monday, end


def is_noise(it):
    low = ((it.Subject or "") + "\n" + newest_part(it.Body, 1500)).lower()
    return any(k in low for k in NOISE)


def collect(offset, skip_noise=True):
    start, end = week_range(offset)
    threads = {}
    with outlook() as ns:
        for folder, field, sent in ((INBOX, "ReceivedTime", False), (SENT, "SentOn", True)):
            items = ns.GetDefaultFolder(folder).Items
            items.Sort(f"[{field}]", True)
            for it in items:
                try:
                    if it.Class != 43:
                        continue
                    t = naive(getattr(it, field))
                    if t >= end:
                        continue
                    if t < start:
                        break
                    if skip_noise and not sent and is_noise(it):
                        continue
                    subj = PREFIX.sub("", it.Subject or "").strip() or "(無主旨)"
                    key = getattr(it, "ConversationID", "") or subj.lower()
                    th = threads.setdefault(key, dict(subject=subj, got=0, sent=0, people=[],
                                                      first=t, last=t))
                    th["first"], th["last"] = min(th["first"], t), max(th["last"], t)
                    if sent:
                        th["sent"] += 1
                        who = [w.strip() for w in (it.To or "").split(";")]
                    else:
                        th["got"] += 1
                        who = [it.SenderName or ""]
                    for w in who:
                        if w and w not in th["people"]:
                            th["people"].append(w)
                except Exception:
                    continue
    rows = sorted(threads.values(), key=lambda x: (-(x["got"] + x["sent"]), -x["last"].timestamp()))
    return start, end, rows


def as_text(start, end, rows):
    lines = [f"工作摘要 {start:%m/%d}–{(end - timedelta(seconds=1)):%m/%d}"]
    for r in rows:
        who = "、".join(r["people"][:4]) + ("等" if len(r["people"]) > 4 else "")
        lines.append(f"- {r['subject']}（往來 {r['got'] + r['sent']} 封：收 {r['got']}／寄 {r['sent']}；對象：{who}）")
    return "\n".join(lines)


PAGE = """
<div class="card"><form method="get">
 <label><select name="week">
   <option value="0" {{ 'selected' if week==0 }}>這週</option>
   <option value="1" {{ 'selected' if week==1 }}>上週</option>
   <option value="2" {{ 'selected' if week==2 }}>兩週前</option></select></label>
 <label>至少往來 <input type="number" name="min" min="1" max="20" value="{{ min }}"> 封才列</label>
 <label><input type="checkbox" name="all" value="1" {{ 'checked' if not skip }}> 系統通知也列</label>
 <button type="submit">重新整理</button>
</form></div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>{% else %}
<div class="card">
<h3>{{ start.strftime('%m/%d') }} 起　{{ rows|length }} 個工作串　<span class="why">收 {{ got }} 封、寄 {{ sent }} 封</span></h3>
<table>
<tr><th>主旨</th><th>收</th><th>寄</th><th>對象</th><th>最後往來</th></tr>
{% for r in rows %}
<tr><td>{{ r.subject }}</td><td>{{ r.got }}</td><td>{{ r.sent }}</td>
 <td>{{ r.people[:4]|join('、') }}{% if r.people|length > 4 %}等{% endif %}</td>
 <td style="white-space:nowrap">{{ r.last.strftime('%m/%d %H:%M') }}</td></tr>
{% else %}<tr><td colspan="5">這段時間沒有信</td></tr>{% endfor %}
</table></div>
<div class="card"><h3>週報素材 <button onclick="navigator.clipboard.writeText(document.getElementById('txt').value); this.textContent='已複製'">複製</button></h3>
<textarea id="txt" style="width:100%;height:240px">{{ text }}</textarea></div>
{% endif %}
"""


@bp.route("/")
def index():
    week = int_arg("week", 0, 0, 2)
    mn = int_arg("min", 1, 1, 20)
    skip = request.args.get("all") != "1"
    rows, error, start, end = [], None, *week_range(week)
    try:
        start, end, rows = collect(week, skip)
    except Exception as e:
        error = repr(e)
    got, sent = sum(r["got"] for r in rows), sum(r["sent"] for r in rows)
    rows = [r for r in rows if r["got"] + r["sent"] >= mn]
    body = render_template_string(PAGE, rows=rows, week=week, min=mn, skip=skip, error=error,
                                  start=start, got=got, sent=sent, text=as_text(start, end, rows))
    return current_app.config["PAGE"]("本週工作摘要", body, "/weekly")


def summary():
    _, _, rows = collect(0)
    return len(rows), f"這週寄出 {sum(r['sent'] for r in rows)} 封"


bp.summary = summary
