# -*- coding: utf-8 -*-
"""議題討論串：整理最近收件匣與寄件備份的往來。
v1.4：已講完的串自動收起來（可重新打開）、點人名只看和這個人有關的信。"""
import hashlib
import re
from datetime import datetime, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string, request, url_for

import cache
from common import (ACT_JS, INBOX, SENT, data_get, data_set, int_arg, naive, norm_name, open_item,
                    outlook, read_action, run_action, sender_smtp, smtp)
from weekly_tool import PREFIX, is_noise
from deadline import find_deadline

bp = Blueprint("threads", __name__)
COLORS = ("#3366cc", "#dc3912", "#ff9900", "#109618", "#990099", "#0099c6", "#dd4477", "#66aa00")

# ---------- 結束語（日後要加直接加在這裡） ----------
ENDINGS = ["謝謝", "感謝", "多謝", "收到", "了解", "瞭解", "好的", "OK", "ok", "沒問題", "辛苦了",
           "Thanks", "Thank you", "Noted", "Got it", "👍"]
ENDING_MAX = 15   # 去掉空白和標點後最多幾個字
_ENDING_RE = re.compile("(?:" + "|".join(re.escape(re.sub(r"\s+", "", w)) for w in
                                          sorted(ENDINGS, key=len, reverse=True)) + ")+", re.I)


def is_ending(text):
    """整段只由結束語組成（可重複或組合），去空白標點後 ≤ 15 字"""
    # 只留文字、數字和 👍（空白、標點、其他符號都去掉）
    t = "".join(ch for ch in (text or "") if ch == "👍" or ch.isalnum())
    return bool(t) and len(t) <= ENDING_MAX and bool(_ENDING_RE.fullmatch(t))


def _parties(it, sent):
    """這封信的「對方」：(顯示名稱, SMTP)。收到的是寄件者；寄出的是收件者與副本"""
    out = []
    if not sent:
        out.append((it.SenderName or "", sender_smtp(it)))
        return out
    try:
        rs = it.Recipients
        for i in range(1, rs.Count + 1):
            r = rs.Item(i)
            out.append((str(getattr(r, "Name", "") or ""), smtp(r.AddressEntry)))
    except Exception:
        pass
    for field in ("To", "CC"):
        try:
            for name in str(getattr(it, field, "") or "").split(";"):
                if name.strip():
                    out.append((name.strip(), ""))
        except Exception:
            pass
    return out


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
                        subject=it.Subject or "(無主旨)", id=it.EntryID, parties=_parties(it, sent),
                        snippet=" ".join(body[:120].split()), body=body, due=find_deadline((it.Subject or '') + "\n" + body, t)))
                except Exception:
                    continue
    reopened = dict(data_get("thread_reopened", {}) or {})
    changed = False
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
        last = msgs[-1]["time"]
        ended = is_ending(msgs[-1]["body"])
        if key in reopened:
            # 重新打開之後又有新信 → 標記清掉，重新判斷
            if last.isoformat() > str(reopened[key]):
                del reopened[key]
                changed = True
            else:
                ended = False
        ball = "已結束" if ended else ("等我回" if msgs[-1]["direction"] == "收到" else "等對方")
        rows.append(dict(key=key, subject=g["subject"], messages=msgs, people=people, got=got, sent=sent,
                         first=msgs[0]["time"], last=last, ball=ball, ended=ended,
                         color=COLORS[int(hashlib.sha256(key.encode("utf-8")).hexdigest(), 16) % len(COLORS)]))
    if changed:
        data_set("thread_reopened", reopened)
    # 已結束的排最底下，其餘照最後一封時間新的在前
    rows.sort(key=lambda x: x["last"], reverse=True)
    return sorted(rows, key=lambda x: x["ended"])


def person_matcher(rows, person):
    """回傳 match(parties)：先比 SMTP，拿不到才比去掉部門的顯示名稱"""
    p = norm_name(person)
    addrs = {p} if "@" in p else set()
    for r in rows:
        for m in r["messages"]:
            for name, addr in m["parties"]:
                if addr and norm_name(name) == p:
                    addrs.add(addr.lower())

    def match(parties):
        for name, addr in parties:
            if addr and addr.lower() in addrs:
                return True
            if norm_name(name) == p:
                return True
        return False
    return match


def day_label(t):
    d, today = t.date(), datetime.now().date()
    if d == today:
        return "今天"
    if d == today - timedelta(days=1):
        return "昨天"
    return t.strftime("%m/%d") + f"（{'一二三四五六日'[t.weekday()]}）"


PAGE = r"""
<style>
.thread-controls{display:flex;gap:12px;align-items:center;flex-wrap:wrap}.switch a{display:inline-block;padding:6px 14px;border:1px solid #2b3a55;text-decoration:none;color:#2b3a55}.switch a.on{background:#2b3a55;color:white}.thread{padding:0}.thread summary{list-style:none;display:grid;grid-template-columns:120px 2fr 1.3fr 90px 90px;gap:10px;padding:14px 18px;cursor:pointer;align-items:center}.thread summary::-webkit-details-marker{display:none}.pill{border-radius:12px;padding:3px 9px;color:white;font-size:12px}.mine{background:#b44747}.theirs{background:#39734b}.ended{background:#8a8f98}.thread.is-ended{opacity:.75}.messages{border-top:1px solid #eee;padding:8px 18px}.message{display:grid;grid-template-columns:55px 110px 150px 1fr 150px auto;gap:8px;padding:8px;border-bottom:1px solid #eee}.dir svg{width:16px;height:16px;vertical-align:middle}.timeline{position:relative}.timeline:before{content:"";position:absolute;left:50%;top:0;bottom:0;width:2px;background:#ccd2dc}.day{clear:both;text-align:center;position:relative;margin:18px 0 10px}.day span{background:#f5f6f8;padding:4px 12px}.event{width:45%;box-sizing:border-box;position:relative;margin:8px 0;padding:12px}.event.received{float:left;clear:both}.event.sent{float:right;clear:both}.dot{position:absolute;width:12px;height:12px;border-radius:50%;top:18px;box-sizing:border-box}.dot.hollow{background:#fff;border:2px solid #9aa0a8}.received .dot{right:-12.25%}.sent .dot{left:-12.25%}.empty{text-align:center;color:#666;padding:35px}a.person{color:#2b3a55}.ended-box>summary{cursor:pointer;color:#555;padding:6px 0}.person-bar a{margin-left:6px;text-decoration:none;font-weight:bold;color:#b00020}@media(max-width:800px){.thread summary{grid-template-columns:1fr}.message{grid-template-columns:1fr}.timeline:before{left:12px}.event,.event.received,.event.sent{float:none;width:auto;margin-left:28px}.received .dot,.sent .dot{left:-23px;right:auto}}
</style>
{% macro plink(name) %}{% if name and name != '我' %}<a class="person" href="{{ url_for('threads.index', person=name, view=view, days=days) }}">{{ name }}</a>{% else %}{{ name }}{% endif %}{% endmacro %}
{% macro thread(r) %}<details class="card thread{{ ' is-ended' if r.ended }}" data-key="{{ r.key }}"><summary><span>{{ r.last.strftime('%m/%d %H:%M') }}</span><strong>{{ r.subject }}</strong><span>{% for p in r.people %}{{ plink(p) }}{{ '、' if not loop.last }}{% endfor %}</span><span>收 {{ r.got }}／寄 {{ r.sent }}</span><span><span class="pill {{ 'mine' if r.ball=='等我回' else ('ended' if r.ended else 'theirs') }}">{{ r.ball }}</span>{% if r.ended %} <button type="button" class="reopen" data-key="{{ r.key }}" onclick="reopenThread(this)">重新打開</button>{% endif %}</span></summary><div class="messages">{% for m in r.shown %}<div class="message {{ 'err' if m.due and m.due.date < today }}" id="row-{{ m.id[:16] }}" data-id="{{ m.id }}"><span class="dir">{% if m.direction=='收到' %}<svg viewBox="0 0 24 24"><path d="M4 12h14m-6-6 6 6-6 6" fill="none" stroke="currentColor" stroke-width="2"/></svg>{% else %}<svg viewBox="0 0 24 24"><path d="M20 12H6m6-6-6 6 6 6" fill="none" stroke="currentColor" stroke-width="2"/></svg>{% endif %}{{ m.direction }}</span><span>{{ m.time.strftime('%m/%d %H:%M') }}</span><span>{{ plink(m.sender) }}</span><span>{{ m.snippet }}<details><summary>看內文</summary><pre class="mail-body">{{ m.body }}</pre></details></span><span class="due">期限：{% if m.due %}{{ m.due.date.strftime('%Y/%m/%d') }}{% if m.due.time %} {{ m.due.time.strftime('%H:%M') }}{% endif %}{% if m.due.date < today %}（已逾期）{% endif %}{% else %}—{% endif %}</span><button onclick="act(openUrl,'open','{{ m.id }}')">開啟</button></div>{% endfor %}</div></details>{% endmacro %}
<div class="card thread-controls"><div class="switch"><a data-view="list" href="?configured=1&days={{ days }}&view=list{{ '&skip_noise=1' if skip }}{{ '&both=1' if both }}{{ person_q }}" class="{{ 'on' if view=='list' }}">列表</a><a data-view="timeline" href="?configured=1&days={{ days }}&view=timeline{{ '&skip_noise=1' if skip }}{{ '&both=1' if both }}{{ person_q }}" class="{{ 'on' if view=='timeline' }}">時間軸</a></div>
<form method="get"><input type="hidden" name="configured" value="1"><input type="hidden" name="view" value="{{ view }}">{% if person %}<input type="hidden" name="person" value="{{ person }}">{% endif %}<label>最近 <input type="number" name="days" min="1" max="90" value="{{ days }}"> 天</label><label><input type="checkbox" name="skip_noise" value="1" {{ 'checked' if skip }}> 不列系統通知</label><label><input type="checkbox" name="both" value="1" {{ 'checked' if both }}> 只列有來回的（收和寄都有）</label><button>重新整理</button></form></div>
{% if person %}<div class="card person-bar" id="person-bar">只看：<strong>{{ person }}</strong><a href="{{ url_for('threads.index', view=view, days=days) }}" title="取消只看這個人" aria-label="取消只看這個人">×</a></div>
<div class="card" id="person-promises"><strong>我答應他的事</strong>{% if promises_error %}<div class="why">讀不到我答應的事：{{ promises_error }}</div>{% elif promises %}<table><tr><th>寄出</th><th>主旨</th><th>答應的內容</th><th>期限</th></tr>{% for p in promises %}<tr id="promise-{{ p.id[:16] }}" class="{{ 'err' if p.due and p.due.date < today }}"><td>{{ p.time.strftime('%m/%d') }}</td><td>{{ p.subject }}</td><td>{{ p.lines|join('；') }}</td><td>{% if p.due %}{{ p.due.date.strftime('%Y/%m/%d') }}{% if p.due.time %} {{ p.due.time.strftime('%H:%M') }}{% endif %}{% if p.due.date < today %}（已逾期）{% endif %}{% else %}—{% endif %}</td></tr>{% endfor %}</table>{% else %}<div class="why">最近 14 天沒有答應他、還沒做完的事。</div>{% endif %}</div>{% endif %}
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}<br>請確認 Outlook 有開著，而且 lib 資料夾和 app.py 放在一起。</div>{% elif view=='list' %}
{% for r in open_rows %}{{ thread(r) }}{% else %}<div class="card empty">目前沒有符合條件的討論串</div>{% endfor %}
{% if ended_rows %}<details class="ended-box" id="ended-box"><summary>已講完的 {{ ended_rows|length }} 串</summary>{% for r in ended_rows %}{{ thread(r) }}{% endfor %}</details>{% endif %}
{% else %}<div class="card"><label>只看主旨含 <input id="subjectFilter" type="search" oninput="filterTimeline()"></label></div><div class="timeline">{% for d, events in timeline %}<div class="day"><span>{{ d }}</span></div>{% for e in events %}<div class="card event {{ 'received' if e.direction=='收到' else 'sent' }}{{ ' ended-event' if e.ended }}" data-subject="{{ e.thread_subject|lower }}">{% if e.ended %}<i class="dot hollow" title="已講完"></i>{% else %}<i class="dot" style="background:{{ e.color }}"></i>{% endif %}<strong>{{ e.time.strftime('%H:%M') }}　{{ plink(e.sender) }}</strong><div>{{ e.subject }}{% if e.ended %} <span class="why">（已講完）</span>{% endif %}</div><div class="why">{{ e.snippet }}</div><button onclick="act(openUrl,'open','{{ e.id }}')">開啟</button></div>{% endfor %}{% else %}<div class="card empty">目前沒有符合條件的信</div>{% endfor %}</div>{% endif %}
<script>
const openUrl = '{{ url_for("threads.action") }}';
const reopenUrl = '{{ url_for("threads.reopen") }}';
document.querySelectorAll('[data-view]').forEach(a => { a.onclick = () => { localStorage.setItem('threadsView', a.dataset.view); }; });
if(!new URLSearchParams(location.search).has('view')){
  const v = localStorage.getItem('threadsView');
  if(v === 'list' || v === 'timeline'){ const q = new URLSearchParams(location.search); q.set('view', v); location.replace(location.pathname + '?' + q); }
}
function filterTimeline(){
  const q = document.getElementById('subjectFilter').value.toLowerCase();
  document.querySelectorAll('.event').forEach(e => { e.style.display = e.dataset.subject.includes(q) ? 'block' : 'none'; });
}
async function reopenThread(btn){
  const res = await fetch(reopenUrl, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({key: btn.dataset.key})});
  let j = {}; try { j = await res.json(); } catch(e) { j = {ok:false, error:res.status}; }
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  location.reload();
}
</script>
"""


@bp.route("/")
def index():
    days = int_arg("days", 14, 1, 90)
    view = request.args.get("view", "list")
    if view not in ("list", "timeline"):
        view = "list"
    skip = request.args.get("skip_noise") == "1" if request.args.get("configured") == "1" else True
    both = request.args.get("both") == "1"
    person = (request.args.get("person") or "").strip()[:100]
    rows, error = [], None
    promises, promises_error = [], None
    match = None
    try:
        rows = collect(days, skip)
        if both:
            rows = [r for r in rows if r["got"] and r["sent"]]
        if person:
            match = person_matcher(rows, person)
            rows = [r for r in rows if any(match(m["parties"]) for m in r["messages"])]
    except Exception as e:
        error = repr(e)
    if person and not error:
        try:
            import sent_tool
            promises = [p for p in sent_tool.list_promises(14)
                        if match([(x.strip(), "") for x in (p.get("to") or "").split(";")])]
        except Exception as e:
            promises_error = repr(e)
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
            e = dict(m, color=r["color"], thread_subject=r["subject"], ended=r["ended"])
            by_day.setdefault(m["time"].date(), []).append(e)
    timeline = [(day_label(events[0]["time"]), sorted(events, key=lambda x: x["time"], reverse=True))
                for _, events in sorted(by_day.items(), reverse=True)]
    from urllib.parse import quote
    body = render_template_string(PAGE, days=days, view=view, skip=skip, both=both, rows=rows,
                                  open_rows=[r for r in rows if not r["ended"]],
                                  ended_rows=[r for r in rows if r["ended"]],
                                  person=person, person_q=("&person=" + quote(person)) if person else "",
                                  promises=promises, promises_error=promises_error,
                                  timeline=timeline, error=error, today=today) + ACT_JS
    return current_app.config["PAGE"]("議題討論串", body, "/threads")


@bp.route("/action", methods=["POST"])
def action():
    kind, eid, err = read_action()
    if err:
        return err
    if kind == "open":
        return run_action(open_item, eid)
    return jsonify(ok=False, error="不認得的動作"), 400


@bp.route("/reopen", methods=["POST"])
def reopen():
    """把「已結束」的串重新打開：記下當時最後一封的時間，之後有新信就自動清掉"""
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    key = str((request.get_json(silent=True) or {}).get("key", ""))
    if not key or len(key) > 300:
        return jsonify(ok=False, error="討論串編號不對"), 400
    try:
        rows = collect(90, False)
    except Exception as e:
        return jsonify(ok=False, error=repr(e)), 500
    row = next((r for r in rows if r["key"] == key), None)
    if row is None:
        return jsonify(ok=False, error="找不到這個討論串"), 404
    reopened = dict(data_get("thread_reopened", {}) or {})
    reopened[key] = row["last"].isoformat()
    data_set("thread_reopened", dict(list(reopened.items())[-500:]))
    return jsonify(ok=True)


def summary():
    rows = collect(14, True)
    mine = sum(r["ball"] == "等我回" for r in rows)
    theirs = sum(r["ball"] == "等對方" for r in rows)
    return mine, f"等我回 {mine} 串、等對方 {theirs} 串"


summary.alert = lambda: False
bp.summary = summary
