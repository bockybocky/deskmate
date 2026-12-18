# -*- coding: utf-8 -*-
"""議題討論串：整理最近收件匣與寄件備份的往來。"""
import hashlib
from datetime import datetime, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string, request, url_for

import cache
from common import ACT_JS, INBOX, SENT, int_arg, naive, open_item, outlook, read_action, run_action
from weekly_tool import PREFIX, is_noise
from deadline import find_deadline

bp = Blueprint("threads", __name__)
COLORS = ("#3366cc", "#dc3912", "#ff9900", "#109618", "#990099", "#0099c6", "#dd4477", "#66aa00")


def collect(days=14, skip_noise=True):
    cutoff = datetime.now() - timedelta(days=days)
    groups = {}
    with outlook() as ns:
        for folder, field, sent in ((INBOX, "ReceivedTime", False), (SENT, "SentOn", True)):
            items = ns.GetDefaultFolder(folder).Items
            items.Sort(f"[{field}]", True)
            for it in items:
                try:
                    if it.Class != 43:
                        continue
                    t = naive(getattr(it, field))
                    if t < cutoff:
                        break
                    if skip_noise and is_noise(it):
                        continue
                    subject = PREFIX.sub("", it.Subject or "").strip() or "(無主旨)"
                    cid = getattr(it, "ConversationID", "") or ""
                    key = cid or subject.lower()
                    g = groups.setdefault(key, dict(key=key, subject=subject, messages=[]))
                    body = cache.newest(it)
                    g["messages"].append(dict(time=t, direction="寄出" if sent else "收到",
                        sender=("我" if sent else (it.SenderName or "")), recipient=(it.To or "") if sent else "",
                        subject=it.Subject or "(無主旨)", id=it.EntryID,
                        snippet=" ".join(body[:120].split()), body=body, due=find_deadline((it.Subject or '') + "\n" + body, t)))
                except Exception:
                    continue
    rows = []
    for key, g in groups.items():
        msgs = sorted(g["messages"], key=lambda x: x["time"])
        people = []
        for m in msgs:
            names = ([m["sender"]] if m["direction"] == "收到" else [x.strip() for x in m["recipient"].split(";")])
            for name in names:
                if name and name != "我" and name not in people:
                    people.append(name)
        got = sum(m["direction"] == "收到" for m in msgs)
        sent = len(msgs) - got
        rows.append(dict(key=key, subject=g["subject"], messages=msgs, people=people, got=got, sent=sent,
                         first=msgs[0]["time"], last=msgs[-1]["time"], ball="等我回" if msgs[-1]["direction"] == "收到" else "等對方",
                         color=COLORS[int(hashlib.sha256(key.encode("utf-8")).hexdigest(), 16) % len(COLORS)]))
    return sorted(rows, key=lambda x: x["last"], reverse=True)


def day_label(t):
    d, today = t.date(), datetime.now().date()
    if d == today:
        return "今天"
    if d == today - timedelta(days=1):
        return "昨天"
    return t.strftime("%m/%d") + f"（{'一二三四五六日'[t.weekday()]}）"


PAGE = r"""
<style>
.thread-controls{display:flex;gap:12px;align-items:center;flex-wrap:wrap}.switch a{display:inline-block;padding:6px 14px;border:1px solid #2b3a55;text-decoration:none;color:#2b3a55}.switch a.on{background:#2b3a55;color:white}.thread{padding:0}.thread summary{list-style:none;display:grid;grid-template-columns:120px 2fr 1.3fr 90px 90px;gap:10px;padding:14px 18px;cursor:pointer;align-items:center}.thread summary::-webkit-details-marker{display:none}.pill{border-radius:12px;padding:3px 9px;color:white;font-size:12px}.mine{background:#b44747}.theirs{background:#39734b}.messages{border-top:1px solid #eee;padding:8px 18px}.message{display:grid;grid-template-columns:55px 110px 150px 1fr 150px auto;gap:8px;padding:8px;border-bottom:1px solid #eee}.dir svg{width:16px;height:16px;vertical-align:middle}.timeline{position:relative}.timeline:before{content:"";position:absolute;left:50%;top:0;bottom:0;width:2px;background:#ccd2dc}.day{clear:both;text-align:center;position:relative;margin:18px 0 10px}.day span{background:#f5f6f8;padding:4px 12px}.event{width:45%;box-sizing:border-box;position:relative;margin:8px 0;padding:12px}.event.received{float:left;clear:both}.event.sent{float:right;clear:both}.dot{position:absolute;width:12px;height:12px;border-radius:50%;top:18px}.received .dot{right:-12.25%}.sent .dot{left:-12.25%}.empty{text-align:center;color:#666;padding:35px}@media(max-width:800px){.thread summary{grid-template-columns:1fr}.message{grid-template-columns:1fr}.timeline:before{left:12px}.event,.event.received,.event.sent{float:none;width:auto;margin-left:28px}.received .dot,.sent .dot{left:-23px;right:auto}}
</style>
<div class="card thread-controls"><div class="switch"><a data-view="list" href="?configured=1&days={{ days }}&view=list{{ '&skip_noise=1' if skip }}{{ '&both=1' if both }}" class="{{ 'on' if view=='list' }}">列表</a><a data-view="timeline" href="?configured=1&days={{ days }}&view=timeline{{ '&skip_noise=1' if skip }}{{ '&both=1' if both }}" class="{{ 'on' if view=='timeline' }}">時間軸</a></div>
<form method="get"><input type="hidden" name="configured" value="1"><input type="hidden" name="view" value="{{ view }}"><label>最近 <input type="number" name="days" min="1" max="90" value="{{ days }}"> 天</label><label><input type="checkbox" name="skip_noise" value="1" {{ 'checked' if skip }}> 不列系統通知</label><label><input type="checkbox" name="both" value="1" {{ 'checked' if both }}> 只列有來回的（收和寄都有）</label><button>重新整理</button></form></div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}<br>請確認 Outlook 有開著，而且 lib 資料夾和 app.py 放在一起。</div>{% elif view=='list' %}
{% for r in rows %}<details class="card thread"><summary><span>{{ r.last.strftime('%m/%d %H:%M') }}</span><strong>{{ r.subject }}</strong><span>{{ r.people|join('、') }}</span><span>收 {{ r.got }}／寄 {{ r.sent }}</span><span class="pill {{ 'mine' if r.ball=='等我回' else 'theirs' }}">{{ r.ball }}</span></summary><div class="messages">{% for m in r.shown %}<div class="message {{ 'err' if m.due and m.due.date < today }}" id="row-{{ m.id[:16] }}" data-id="{{ m.id }}"><span class="dir">{% if m.direction=='收到' %}<svg viewBox="0 0 24 24"><path d="M4 12h14m-6-6 6 6-6 6" fill="none" stroke="currentColor" stroke-width="2"/></svg>{% else %}<svg viewBox="0 0 24 24"><path d="M20 12H6m6-6-6 6 6 6" fill="none" stroke="currentColor" stroke-width="2"/></svg>{% endif %}{{ m.direction }}</span><span>{{ m.time.strftime('%m/%d %H:%M') }}</span><span>{{ m.sender }}</span><span>{{ m.snippet }}<details><summary>看內文</summary><pre class="mail-body">{{ m.body }}</pre></details></span><span class="due">期限：{% if m.due %}{{ m.due.date.strftime('%Y/%m/%d') }}{% if m.due.time %} {{ m.due.time.strftime('%H:%M') }}{% endif %}{% if m.due.date < today %}（已逾期）{% endif %}{% else %}—{% endif %}</span><button onclick="act(openUrl,'open','{{ m.id }}')">開啟</button></div>{% endfor %}</div></details>{% else %}<div class="card empty">目前沒有符合條件的討論串</div>{% endfor %}
{% else %}<div class="card"><label>只看主旨含 <input id="subjectFilter" type="search" oninput="filterTimeline()"></label></div><div class="timeline">{% for d, events in timeline %}<div class="day"><span>{{ d }}</span></div>{% for e in events %}<div class="card event {{ 'received' if e.direction=='收到' else 'sent' }}" data-subject="{{ e.thread_subject|lower }}"><i class="dot" style="background:{{ e.color }}"></i><strong>{{ e.time.strftime('%H:%M') }}　{{ e.sender }}</strong><div>{{ e.subject }}</div><div class="why">{{ e.snippet }}</div><button onclick="act(openUrl,'open','{{ e.id }}')">開啟</button></div>{% endfor %}{% else %}<div class="card empty">目前沒有符合條件的信</div>{% endfor %}</div>{% endif %}
<script>const openUrl='{{ url_for("threads.action") }}'; document.querySelectorAll('[data-view]').forEach(a=>a.onclick=()=>localStorage.setItem('threadsView',a.dataset.view)); if(!new URLSearchParams(location.search).has('view')){const v=localStorage.getItem('threadsView');if(v==='list'||v==='timeline'){const q=new URLSearchParams(location.search);q.set('view',v);location.replace(location.pathname+'?'+q)}} function filterTimeline(){const q=subjectFilter.value.toLowerCase();document.querySelectorAll('.event').forEach(e=>e.style.display=e.dataset.subject.includes(q)?'block':'none')}</script>
"""


@bp.route("/")
def index():
    days = int_arg("days", 14, 1, 90)
    view = request.args.get("view", "list")
    if view not in ("list", "timeline"):
        view = "list"
    skip = request.args.get("skip_noise") == "1" if request.args.get("configured") == "1" else True
    both = request.args.get("both") == "1"
    rows, error = [], None
    try:
        rows = collect(days, skip)
        if both:
            rows = [r for r in rows if r["got"] and r["sent"]]
    except Exception as e:
        error = repr(e)
    today = datetime.now().date()

    def rank(m):
        # 原規格 §二：逾期 → 今天 → 明天 → 其他有期限（近的先）→ 沒期限（照原本時間順序）
        if not m.get("due"):
            return (4, datetime.max.date(), m["time"])
        d = m["due"]["date"]
        return (0 if d < today else 1 if d == today else 2 if d == today + timedelta(days=1) else 3, d, m["time"])

    for r in rows:
        r["shown"] = sorted(r["messages"], key=rank)
    by_day = {}
    for r in rows:
        for m in r["messages"]:
            e = dict(m, color=r["color"], thread_subject=r["subject"])
            by_day.setdefault(m["time"].date(), []).append(e)
    timeline = [(day_label(events[0]["time"]), sorted(events, key=lambda x: x["time"], reverse=True))
                for _, events in sorted(by_day.items(), reverse=True)]
    body = render_template_string(PAGE, days=days, view=view, skip=skip, both=both, rows=rows, timeline=timeline, error=error, today=today) + ACT_JS
    return current_app.config["PAGE"]("議題討論串", body, "/threads")


@bp.route("/action", methods=["POST"])
def action():
    kind, eid, err = read_action()
    if err:
        return err
    if kind == "open":
        return run_action(open_item, eid)
    return jsonify(ok=False, error="不認得的動作"), 400


def summary():
    rows = collect(14, True)
    mine = sum(r["ball"] == "等我回" for r in rows)
    theirs = len(rows) - mine
    return mine, f"等我回 {mine} 串、等對方 {theirs} 串"


summary.alert = lambda: False
bp.summary = summary
