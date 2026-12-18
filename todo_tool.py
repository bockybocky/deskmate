# -*- coding: utf-8 -*-
# 我的待辦：簡單的待辦清單，存在 app.py 旁邊的 deskmate_data.json。
# 待處理信件、我答應的事每一列都有「轉成待辦」，會記住是哪封信，之後可以直接開信。
import re
import uuid
from datetime import date, datetime, time, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string, request

from common import ACT_JS, data_get, data_set, open_item

bp = Blueprint("todo", __name__)


def todos():
    out=[]
    for t in data_get("todos", []):
        t=dict(t)
        t.setdefault("source", "信件" if t.get("entry_id") else "自建")
        t.setdefault("status", "完成" if t.get("done") else "待做")
        out.append(t)
    return out

def remind_at(due, tm):
    if not due: return ""
    d=datetime.fromisoformat(due)
    if tm:
        h,m=map(int,tm.split(":")[:2]); return (d.replace(hour=h,minute=m)-timedelta(minutes=30)).isoformat(timespec="minutes")
    return d.replace(hour=18,minute=0).isoformat(timespec="minutes")


def parse_due(text):
    """接受 12/20、12-20、2026/12/20、2026-12-20，留空就是沒有期限"""
    text = (text or "").strip()
    if not text:
        return ""
    m = re.fullmatch(r"(?:(\d{4})[/-])?(\d{1,2})[/-](\d{1,2})", text)
    if not m:
        raise ValueError("看不懂這個日期，請寫成 12/20")
    today = date.today()
    y = int(m.group(1)) if m.group(1) else today.year
    d = date(y, int(m.group(2)), int(m.group(3)))
    if not m.group(1) and (today - d).days > 180:   # 12 月寫 1/5，當成明年
        d = d.replace(year=y + 1)
    return d.isoformat()


def status(t):
    if t.get("done") or not t.get("due"):
        return ""
    due = date.fromisoformat(t["due"])
    if due < date.today():
        return "overdue"
    if due == date.today():
        return "today"
    return ""


PAGE = """
<div class="card">
 <input type="text" id="title" placeholder="要做什麼" size="50">
 <input type="date" id="due"><input type="time" id="time">
 <button onclick="add()">加入</button>
</div>
<div class="card">
<h3>還沒做的 {{ open|length }} 件{% if overdue %}　<span class="err">逾期 {{ overdue }} 件</span>{% endif %}</h3>
<table>
<tr><th>期限</th><th>待辦</th><th></th></tr>
{% for t in open %}
<tr id="t{{ t.id }}">
 <td style="white-space:nowrap" class="{{ 'err' if t.st=='overdue' }}">{{ t.due[5:].replace('-', '/') if t.due else '—' }}{% if t.st=='overdue' %} 逾期{% elif t.st=='today' %} 今天{% endif %}</td>
 <td>{{ t.title }}<div class="why">{{ t.created[5:10].replace('-', '/') }} 加入</div></td>
 <td style="white-space:nowrap">
  {% if t.entry_id %}<button onclick="act(m,'open','{{ t.entry_id }}')">開信</button>{% endif %}
  <button onclick="act(u,'done','{{ t.id }}','t{{ t.id }}')">完成</button>
  <button onclick="if(confirm('確定刪掉？')) act(u,'delete','{{ t.id }}','t{{ t.id }}')">刪除</button>
 </td>
</tr>
{% else %}<tr><td colspan="3">沒有待辦 🎉</td></tr>{% endfor %}
</table></div>
{% if done %}<div class="card"><h3>最近完成</h3>
{% for t in done %}<div class="why">✓ {{ t.title }}</div>{% endfor %}</div>{% endif %}
<script>
const u = '{{ url_for("todo.action") }}', m = '{{ url_for("todo.open_mail") }}';
async function add(){
  const title = document.getElementById('title').value.trim();
  if(!title) return;
  const res = await fetch('{{ url_for("todo.add") }}', {method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({title: title, due: document.getElementById('due').value, time: document.getElementById('time').value})});
  const j = await res.json();
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  location.reload();
}
</script>
"""


@bp.route("/")
def index():
    rank = {"overdue": 0, "today": 1, "": 2}
    items = [dict(t, st=status(t)) for t in todos()]
    open_ = sorted([t for t in items if not t.get("done")],
                   key=lambda t: (rank[t["st"]], t.get("due") or "9999", t["created"]))
    done = sorted([t for t in items if t.get("done")], key=lambda t: t.get("done_at", ""),
                  reverse=True)[:10]
    overdue = sum(1 for t in open_ if t["st"] == "overdue")
    body = render_template_string(PAGE, open=open_, done=done, overdue=overdue) + ACT_JS
    return current_app.config["PAGE"]("我的待辦", body, "/todo")


@bp.route("/add", methods=["POST"])
def add():
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    d = request.get_json(silent=True) or {}
    title = str(d.get("title", "")).strip()[:300]
    if not title:
        return jsonify(ok=False, error="沒有寫要做什麼"), 400
    eid = str(d.get("entry_id") or "")
    if eid and not re.fullmatch(r"[0-9A-Fa-f]+", eid):
        return jsonify(ok=False, error="信件編號不對"), 400
    try:
        due = parse_due(d.get("due"))
    except ValueError as e:
        return jsonify(ok=False, error=str(e)), 400
    items = todos()
    tm=str(d.get("time") or "")
    if tm and not re.fullmatch(r"\d{2}:\d{2}",tm): return jsonify(ok=False,error="時間格式不對"),400
    source=str(d.get("source") or ("信件" if eid else "自建"))
    if source not in ("信件","會議","自建"): return jsonify(ok=False,error="來源不對"),400
    created=datetime.now().isoformat(timespec="minutes")
    items.append(dict(id=uuid.uuid4().hex, title=title, due=due, time=tm, entry_id=eid, done=False,status="待做",source=source,
                      remind_at=remind_at(due,tm), reminded=False, created=created))
    data_set("todos", items)
    return jsonify(ok=True)


@bp.route("/action", methods=["POST"])
def action():
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    d = request.get_json(silent=True) or {}
    tid, kind = str(d.get("id", "")), d.get("kind")
    items = todos()
    if not any(t["id"] == tid for t in items):
        return jsonify(ok=False, error="找不到這件待辦"), 404
    if kind == "done":
        for t in items:
            if t["id"] == tid:
                t["done"], t["status"], t["done_at"] = True, "完成", datetime.now().isoformat(timespec="minutes")
    elif kind == "status":
        val=str(d.get("status"));
        if val not in ("待做","進行中","完成"): return jsonify(ok=False,error="狀態不對"),400
        for t in items:
            if t["id"]==tid: t["status"],t["done"] = val,val=="完成"
    elif kind == "delete":
        items = [t for t in items if t["id"] != tid]
    else:
        return jsonify(ok=False, error="不認得的動作"), 400
    data_set("todos", items)
    return jsonify(ok=True)

@bp.route("/due", methods=["GET","POST"])
def due():
    now=datetime.now(); return jsonify(items=[t for t in todos() if not t.get("done") and t.get("remind_at") and not t.get("reminded") and datetime.fromisoformat(t["remind_at"])<=now])

@bp.post("/remind")
def remind():
    d=request.get_json(silent=True) or {}; items=todos(); tid=str(d.get("id"));
    for t in items:
        if t["id"]==tid:
            if d.get("kind")=="ack": t["reminded"]=True
            elif d.get("kind")=="snooze": t["remind_at"]=(datetime.now()+timedelta(minutes=10)).isoformat(timespec="minutes")
            else: return jsonify(ok=False,error="動作不對"),400
            data_set("todos",items); return jsonify(ok=True)
    return jsonify(ok=False,error="找不到這件待辦"),404


@bp.route("/open", methods=["POST"])
def open_mail():
    from common import read_action, run_action
    kind, eid, err = read_action()
    if err:
        return err
    return run_action(open_item, eid)


def summary():
    items = [t for t in todos() if not t.get("done")]
    overdue = sum(1 for t in items if status(t) == "overdue")
    today = sum(1 for t in items if status(t) == "today")
    note = f"逾期 {overdue}、今天到期 {today}、全部 {len(items)} 件"
    return overdue + today, note


summary.alert = lambda: any(status(t) == "overdue" for t in todos() if not t.get("done"))
bp.summary = summary
