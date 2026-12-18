# -*- coding: utf-8 -*-
"""議題地圖（規則版，不用任何 AI）：把散在多串信與多人的往來收成「議題」，
提供議題清單、名詞庫、議題卡（時間軸／大事件／下一關／複製成報告）與專案時間軸。"""
import re
from datetime import date, datetime, timedelta
from urllib.parse import quote

from flask import Blueprint, current_app, jsonify, render_template_string, request

import cache
from common import (ACT_JS, INBOX, SENT, data_get, data_set, naive, open_item,
                    outlook, read_action, run_action, sender_smtp, smtp)
from deadline import find_deadline
from weekly_tool import PREFIX, is_noise

bp = Blueprint("issues", __name__)

# ---------- 常數（日後要加直接加在這裡） ----------
BIG_EVENTS = [
    "提案", "首次", "第一版", "第二版", "投票", "通過", "核准", "否決",
    "發布", "出版", "延期", "取消", "截止",
    "deadline", "ballot", "approved", "published",
]

CASE_PATTERNS = [
    re.compile(r"\b[A-Z]{2,8}\d{2,}[A-Z0-9-]*\b"),
    re.compile(r"\b[A-Z]{1,6}-\d{2,}[A-Z0-9-]*\b"),
    re.compile(r"\b(?!\d{4}-\d{2}-\d{2}\b)\d{2,}(?:\.\d+|-\d+)[A-Z0-9.-]*\b"),
]

LEVELS = {1: "第一級", 2: "第二級", 3: "第三級"}
STATUSES = ("進行中", "等別人", "已結案", "擱置")

_GREETING_PREFIX = re.compile(
    r"^(?:hi|hello|hey|dear(?:\s+all|\s+team|\s+[^,，:：\n]{1,30})?|各位(?:同事|夥伴|長官|好)?|大家好|您好|你好|哈囉|早安|午安|晚安)"
    r"(?:\s+[^,，:：\n]{1,20})?\s*[,，:：!！]?\s*",
    re.I,
)
_GREETING_ONLY = re.compile(
    r"^(?:hi|hello|hey|dear(?:\s+[^,，:：\n]{1,30})?|各位[^,，:：\n]{0,20}|大家好|您好|你好|哈囉|早安|午安|晚安)[,，:：!！.\s]*$",
    re.I,
)


# ---------- 存檔讀寫（一律走 deskmate_data.json） ----------
def get_rules():
    raw = data_get("issue_rules", [])
    if not isinstance(raw, list):
        return []
    out = []
    for r in raw:
        if isinstance(r, dict):
            m = str(r.get("match", "")).strip()
            iss = str(r.get("issue", "")).strip()
            if m and iss:
                out.append({"match": m, "issue": iss})
    return out


def get_meta():
    raw = data_get("issue_meta", {})
    return dict(raw) if isinstance(raw, dict) else {}


def get_terms():
    raw = data_get("issue_terms", {})
    if not isinstance(raw, dict):
        return {}
    return {str(k).strip(): str(v or "").strip() for k, v in raw.items() if str(k).strip()}


def get_order():
    raw = data_get("issue_order", [])
    return [str(x) for x in raw if str(x)] if isinstance(raw, list) else []


def _norm_meta(entry):
    entry = entry if isinstance(entry, dict) else {}
    lvl = entry.get("level", 3)
    if lvl not in (1, 2, 3):
        lvl = 3
    st = entry.get("status", "進行中")
    if st not in STATUSES:
        st = "進行中"
    return {"level": lvl, "status": st, "tracked": bool(entry.get("tracked", False))}


# ---------- 規則式解析函式 ----------
def extract_case_no(subject):
    clean = PREFIX.sub("", subject or "").strip()
    for pat in CASE_PATTERNS:
        m = pat.search(clean)
        if m:
            return m.group(0)
    return ""


def classify_issue(subject, body, rules=None):
    """依序套用：1. 自訂規則 -> 2. 主旨案號 -> 3. 去前綴主旨。回傳 (key, name)。"""
    rules = get_rules() if rules is None else rules
    hay = ((subject or "") + "\n" + (body or "")).lower()
    for r in rules:
        if r["match"].lower() in hay:
            name = r["issue"]
            return name, name
    case_no = extract_case_no(subject)
    if case_no:
        return case_no, case_no
    clean = PREFIX.sub("", subject or "").strip() or "(無主旨)"
    return clean, clean


def first_meaningful_sentence(body, max_len=80):
    """去引用內文第一句有意義的句子（略過稱謂問候行），最多 80 字。"""
    text = (body or "").replace("\r\n", "\n").replace("\r", "\n")
    chosen = ""
    for raw in text.split("\n"):
        line = raw.strip()
        if not line:
            continue
        if _GREETING_ONLY.match(line):
            continue
        stripped = _GREETING_PREFIX.sub("", line).strip()
        if not stripped:
            continue
        chosen = stripped
        break
    if not chosen:
        chosen = " ".join(text.split())
    if not chosen:
        return "（無內文）"
    # 取第一句（遇到句號、驚嘆號、問號切開；英文句號後面需空白或結尾才切，避免切斷 2288.78）
    m = re.search(r"[。！？]|(?:\.(?=\s|$))", chosen)
    if m and m.start() >= 2:
        chosen = chosen[: m.end()].strip()
    chosen = " ".join(chosen.split())
    if len(chosen) > max_len:
        return chosen[: max_len - 1] + "…"
    return chosen


def detect_big_events(body):
    low = (body or "").lower()
    hits = []
    for kw in BIG_EVENTS:
        if kw.lower() in low:
            hits.append(kw)
    return hits


def _extract_groups(it, sent):
    """寄件者網域或通訊群組／顯示名稱。"""
    groups = []
    if not sent:
        addr = sender_smtp(it)
        if "@" in addr:
            groups.append(addr.split("@", 1)[1])
        else:
            name = (getattr(it, "SenderName", "") or "").strip()
            if name:
                groups.append(name)
        return groups
    try:
        rs = it.Recipients
        for i in range(1, rs.Count + 1):
            r = rs.Item(i)
            addr = smtp(r.AddressEntry)
            if "@" in addr:
                groups.append(addr.split("@", 1)[1])
            else:
                name = str(getattr(r, "Name", "") or "").strip()
                if name:
                    groups.append(name)
    except Exception:
        pass
    if not groups:
        for name in str(getattr(it, "To", "") or "").split(";"):
            name = name.strip()
            if name:
                groups.append(name)
    return groups


def _deadline_label(text, raw_token):
    """從期限前後抽一小段動作說明，例如「提案截止」。"""
    if not text:
        return "期限"
    idx = text.find(raw_token) if raw_token else -1
    if idx >= 0:
        after = text[idx + len(raw_token): idx + len(raw_token) + 20].strip()
        after = re.sub(r"^[前之以前,\s，:：]+", "", after)
        after = re.split(r"[。\n，,；;]", after)[0].strip()
        if after:
            return after[:16]
    return "期限"


def collect(days=90, since=None, skip_noise=True, today=None):
    """從 Outlook 收件匣與寄件備份依議題歸組。"""
    today = today or datetime.now().date()
    if since is None:
        since_date = today - timedelta(days=days)
    elif isinstance(since, str):
        since_date = date.fromisoformat(since)
    elif isinstance(since, datetime):
        since_date = since.date()
    else:
        since_date = since
    cutoff = datetime.combine(since_date, datetime.min.time())

    rules = get_rules()
    meta_all = get_meta()
    groups_map = {}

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
                    subj = getattr(it, "Subject", "") or "(無主旨)"
                    body = cache.newest(it)
                    key, name = classify_issue(subj, body, rules)
                    g = groups_map.setdefault(
                        key,
                        dict(key=key, name=name, messages=[], groups=[]),
                    )
                    for grp in _extract_groups(it, sent):
                        if grp and grp not in g["groups"]:
                            g["groups"].append(grp)
                    due = find_deadline(subj + "\n" + body, t)
                    events = detect_big_events(body)
                    what = first_meaningful_sentence(body)
                    sender = "我" if sent else (getattr(it, "SenderName", "") or "(不明)")
                    due_label = _deadline_label(subj + "\n" + body, due["text"]) if due else ""
                    g["messages"].append(
                        dict(
                            id=str(getattr(it, "EntryID", "") or ""),
                            time=t,
                            date_str=t.strftime("%Y-%m-%d"),
                            direction="寄出" if sent else "收到",
                            sender=sender,
                            subject=subj,
                            body=body,
                            what=what,
                            events=events,
                            is_big=bool(events),
                            due=due,
                            due_label=due_label,
                        )
                    )
                except Exception:
                    continue

    rows = []
    for key, g in groups_map.items():
        msgs = sorted(g["messages"], key=lambda m: m["time"])
        m_info = _norm_meta(meta_all.get(key))
        future_dues = [m for m in msgs if m["due"] and m["due"]["date"] >= today]
        next_gate = None
        if future_dues:
            best = min(future_dues, key=lambda m: m["due"]["date"])
            next_gate = dict(
                date=best["due"]["date"],
                date_str=best["due"]["date"].isoformat(),
                label=best["due_label"],
                sender=best["sender"],
                text=f"{best['due']['date'].isoformat()} {best['due_label']}（出自 {best['sender']} 的信）",
            )
        big_msgs = [m for m in msgs if m["is_big"]]
        latest_event = "、".join(big_msgs[-1]["events"]) if big_msgs else ""
        hay = "\n".join((m["subject"] + "\n" + m["body"]) for m in msgs).lower()
        rows.append(
            dict(
                key=key,
                name=g["name"],
                level=m_info["level"],
                level_label=LEVELS[m_info["level"]],
                status=m_info["status"],
                tracked=m_info["tracked"],
                groups=g["groups"],
                messages=msgs,
                count=len(msgs),
                last=msgs[-1]["time"],
                last_str=msgs[-1]["time"].strftime("%Y-%m-%d"),
                big_events=big_msgs,
                latest_event=latest_event,
                next_gate=next_gate,
                hay=hay,
            )
        )
    rows.sort(key=lambda r: r["last"], reverse=True)
    return rows


def build_report(issue):
    """產生「複製成報告」純文字：議題名／一句現況／大事件條列／下一關。"""
    last_msg = issue["messages"][-1]
    lines = [
        f"議題：{issue['name']}",
        f"現況（{last_msg['date_str']}）：{last_msg['what']}",
        "大事件：",
    ]
    if issue["big_events"]:
        for m in issue["big_events"]:
            lines.append(f"- {m['date_str']} {m['what']}")
    else:
        lines.append("- 目前無大事件")
    gate_txt = issue["next_gate"]["text"] if issue["next_gate"] else "目前無待辦期限"
    lines.append(f"下一關：{gate_txt}")
    return "\n".join(lines)


def quarter_slots(today=None, count=6):
    """回傳從本季開始往後 count 季的 [(label, start_date, end_date)]。"""
    today = today or datetime.now().date()
    q_idx = (today.month - 1) // 3
    y = today.year
    slots = []
    for i in range(count):
        qi = (q_idx + i) % 4
        yi = y + (q_idx + i) // 4
        m_start = qi * 3 + 1
        start_d = date(yi, m_start, 1)
        if qi == 3:
            end_d = date(yi, 12, 31)
        else:
            end_d = date(yi, m_start + 3, 1) - timedelta(days=1)
        slots.append((f"{yi} Q{qi + 1}", start_d, end_d))
    return slots


def _timeline_x(d, start_d, end_d, width=600):
    total = max(1, (end_d - start_d).days)
    pos = (d - start_d).days / total
    pos = max(0.02, min(0.98, pos))
    return round(pos * width, 1)


def build_timeline_rows(issues, today=None):
    today = today or datetime.now().date()
    slots = quarter_slots(today, 6)
    start_d, end_d = slots[0][1], slots[-1][2]
    order = get_order()
    tracked = [r for r in issues if r["tracked"]]
    rank = {k: i for i, k in enumerate(order)}
    tracked.sort(key=lambda r: (rank.get(r["key"], 10**6), -r["last"].timestamp()))

    out = []
    for r in tracked:
        dots = []
        for m in r["big_events"]:
            md = m["time"].date()
            if start_d <= md <= end_d:
                dots.append(dict(x=_timeline_x(md, start_d, end_d), label=f"{m['date_str']} {','.join(m['events'])}"))
        futures = []
        seen_f = set()
        for m in r["messages"]:
            if m["due"] and m["due"]["date"] >= today:
                fd = m["due"]["date"]
                if fd not in seen_f and start_d <= fd <= end_d:
                    seen_f.add(fd)
                    futures.append(dict(x=_timeline_x(fd, start_d, end_d), label=f"{fd.isoformat()} {m['due_label']}"))
        out.append(dict(issue=r, dots=dots, futures=futures))
    today_x = _timeline_x(today, start_d, end_d)
    return slots, today_x, out


# ---------- 共用樣式與分頁導覽 ----------
STYLE = r"""
<style>
.issue-tabs{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}
.issue-tabs a{padding:6px 14px;border:1px solid #2b3a55;border-radius:4px;text-decoration:none;color:#2b3a55}
.issue-tabs a.on{background:#2b3a55;color:#fff}
.issue-split{display:grid;grid-template-columns:1.15fr 1fr;gap:14px;align-items:start}
.issue-filters{display:flex;gap:10px;flex-wrap:wrap;align-items:center}
.issue-row.selected{background:#eef3fb}
.badge-lvl{display:inline-block;padding:2px 7px;border-radius:10px;font-size:12px;background:#e8ecf4;color:#2b3a55}
.badge-lvl.l1{background:#fdecea;color:#b00020;font-weight:bold}
.badge-lvl.l2{background:#fff4e5;color:#8a5300}
.badge-event{display:inline-block;padding:1px 6px;border-radius:4px;font-size:11px;background:#2b3a55;color:#fff;margin-right:4px}
.big-event td{font-weight:bold}
.next-gate{background:#eef6ee;border-left:4px solid #2e7d32;padding:10px 12px;margin:10px 0;border-radius:4px}
.tl-wrap{overflow-x:auto}
.tl-svg{width:100%;min-width:480px;height:36px;display:block}
.term-item{display:flex;justify-content:space-between;align-items:center;gap:10px;padding:8px 0;border-bottom:1px solid #eee;flex-wrap:wrap}
.rule-row{display:flex;justify-content:space-between;align-items:center;padding:5px 0;border-bottom:1px solid #eee;gap:8px}
@media(max-width:800px){
  .issue-split{grid-template-columns:1fr}
  .issue-split>*{min-width:0}
  .issue-filters{flex-direction:column;align-items:flex-start}
  table{display:block;overflow-x:auto}
}
</style>
"""

TABS = """
<div class="issue-tabs">
 <a href="/issues/" class="{{ 'on' if tab=='list' }}">議題清單</a>
 <a href="/issues/terms" class="{{ 'on' if tab=='terms' }}">名詞庫</a>
 <a href="/issues/timeline" class="{{ 'on' if tab=='timeline' }}">專案時間軸</a>
</div>
"""

CARD_MACRO = """
{% macro render_card(c, report_txt) %}
<div class="card" id="issue-card" data-key="{{ c.key }}">
 <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap">
  <h3 style="margin:0">{{ c.name }}</h3>
  <button type="button" onclick="copyReport()">複製成報告</button>
 </div>
 <div class="next-gate"><strong>下一關：</strong>{{ c.next_gate.text if c.next_gate else '目前無待辦期限' }}</div>
 <div class="issue-filters" style="margin:10px 0">
  <label>等級
   <select id="metaLevel" onchange="saveMeta()">
    <option value="1" {{ 'selected' if c.level==1 }}>第一級</option>
    <option value="2" {{ 'selected' if c.level==2 }}>第二級</option>
    <option value="3" {{ 'selected' if c.level==3 }}>第三級</option>
   </select>
  </label>
  <label>狀態
   <select id="metaStatus" onchange="saveMeta()">
    {% for s in statuses %}<option value="{{ s }}" {{ 'selected' if c.status==s }}>{{ s }}</option>{% endfor %}
   </select>
  </label>
  <label><input type="checkbox" id="metaTracked" {{ 'checked' if c.tracked }} onchange="saveMeta()"> 追蹤（放到專案時間軸）</label>
  <span id="metaMsg" class="why"></span>
 </div>
 <textarea id="reportText" readonly style="position:absolute;left:-9999px;width:1px;height:1px">{{ report_txt }}</textarea>
 <table>
  <tr><th>日期</th><th>出處</th><th>發生什麼事</th></tr>
  {% for m in c.messages %}
  <tr class="{{ 'big-event' if m.is_big }}">
   <td style="white-space:nowrap">{{ m.date_str }}</td>
   <td style="white-space:nowrap">{{ m.sender }} <button type="button" onclick="act(openUrl,'open','{{ m.id }}')">開信</button></td>
   <td>{% if m.is_big %}<span class="badge-event">大事件</span>{% endif %}{{ m.what }}</td>
  </tr>
  {% endfor %}
 </table>
</div>
{% endmacro %}
"""

CARD_JS = r"""
<script>
const openUrl = '{{ url_for("issues.action") }}';
const metaUrl = '{{ url_for("issues.save_meta") }}';
async function saveMeta(){
  const card = document.getElementById('issue-card');
  if(!card){ return; }
  const payload = {
    key: card.dataset.key,
    level: Number(document.getElementById('metaLevel').value),
    status: document.getElementById('metaStatus').value,
    tracked: document.getElementById('metaTracked').checked
  };
  const res = await fetch(metaUrl, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify(payload)});
  const j = await res.json();
  const msg = document.getElementById('metaMsg');
  if(!j.ok){ msg.textContent = '沒存成：' + j.error; return; }
  msg.textContent = '已儲存';
}
async function copyReport(){
  const box = document.getElementById('reportText');
  if(!box){ return; }
  const txt = box.value;
  try{
    if(navigator.clipboard && navigator.clipboard.writeText){
      await navigator.clipboard.writeText(txt);
      alert('已複製成報告');
      return;
    }
  }catch(e){}
  box.select();
  document.execCommand('copy');
  alert('已複製成報告');
}
</script>
"""

LIST_PAGE = STYLE + TABS + CARD_MACRO + r"""
<div class="card">
 <form method="get" class="issue-filters">
  <label>起始日 <input type="date" name="since" value="{{ since }}"></label>
  <label>等級 <select name="level"><option value="">全部</option>{% for k,v in levels.items() %}<option value="{{ k }}" {{ 'selected' if f_level==k }}>{{ v }}</option>{% endfor %}</select></label>
  <label>群組 <select name="group"><option value="">全部</option>{% for g in all_groups %}<option value="{{ g }}" {{ 'selected' if f_group==g }}>{{ g }}</option>{% endfor %}</select></label>
  <label>名詞 <select name="term"><option value="">全部</option>{% for t in all_terms %}<option value="{{ t }}" {{ 'selected' if f_term==t }}>{{ t }}</option>{% endfor %}</select></label>
  <label>狀態 <select name="status"><option value="">全部</option>{% for s in statuses %}<option value="{{ s }}" {{ 'selected' if f_status==s }}>{{ s }}</option>{% endfor %}</select></label>
  <button type="submit">篩選</button>
  <span class="why">共 {{ shown|length }} 件／全部 {{ total }} 件</span>
 </form>
</div>
<div class="card">
 <details>
  <summary style="cursor:pointer;font-weight:bold">自訂歸組規則（{{ rules|length }} 條）</summary>
  <div style="margin-top:8px">
   <input id="ruleMatch" type="text" placeholder="主旨或內文含（如 SOCAMM2）">
   <input id="ruleIssue" type="text" placeholder="歸到議題名（如 記憶體模組）">
   <button type="button" onclick="addRule()">新增規則</button>
  </div>
  <div id="ruleList" style="margin-top:8px">
   {% for r in rules %}
   <div class="rule-row"><span>「{{ r.match }}」 → <strong>{{ r.issue }}</strong></span><button type="button" data-match="{{ r.match }}" onclick="delRule(this)">刪除</button></div>
   {% else %}<div class="why">尚未設定自訂規則</div>{% endfor %}
  </div>
 </details>
</div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>{% else %}
<div class="issue-split">
 <div class="card">
  <table>
   <tr><th>議題名</th><th>等級</th><th>人／群組</th><th>狀態</th><th>最後更新</th><th>信件</th></tr>
   {% for r in shown %}
   <tr class="issue-row {{ 'selected' if selected and selected.key==r.key }}">
    <td><a href="{{ url_for('issues.index', since=since, level=f_level or '', group=f_group, term=f_term, status=f_status, key=r.key) }}">{{ r.name }}</a></td>
    <td><span class="badge-lvl l{{ r.level }}">{{ r.level_label }}</span></td>
    <td class="why">{{ r.groups[:3]|join('、') }}{% if r.groups|length > 3 %}等{% endif %}</td>
    <td>{{ r.status }}</td>
    <td style="white-space:nowrap">{{ r.last_str }}</td>
    <td>{{ r.count }}</td>
   </tr>
   {% else %}
   <tr><td colspan="6" class="why">沒有符合條件的議題</td></tr>
   {% endfor %}
  </table>
 </div>
 <div>
  {% if selected %}
   {{ render_card(selected, selected_report) }}
   <div class="why"><a href="{{ url_for('issues.card', key=selected.key, since=since) }}">單獨開啟此議題卡</a></div>
  {% else %}
   <div class="card why">點左側任一個議題，這裡會打開議題卡（時間軸、大事件、下一關、複製成報告）。</div>
  {% endif %}
 </div>
</div>
{% endif %}
""" + CARD_JS + r"""
<script>
const ruleUrl = '{{ url_for("issues.save_rule") }}';
async function addRule(){
  const match = document.getElementById('ruleMatch').value.trim();
  const issue = document.getElementById('ruleIssue').value.trim();
  if(!match || !issue){ alert('請輸入關鍵字與議題名'); return; }
  const res = await fetch(ruleUrl, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({op:'add', match:match, issue:issue})});
  const j = await res.json();
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  location.reload();
}
async function delRule(btn){
  const res = await fetch(ruleUrl, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({op:'del', match:btn.dataset.match})});
  const j = await res.json();
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  location.reload();
}
</script>
"""

CARD_PAGE = STYLE + TABS + CARD_MACRO + r"""
<div style="margin-bottom:10px"><a href="{{ url_for('issues.index') }}">← 回到議題清單</a></div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>
{% elif selected %}{{ render_card(selected, selected_report) }}
{% else %}<div class="card why">找不到這個議題。</div>{% endif %}
""" + CARD_JS

TERMS_PAGE = STYLE + TABS + r"""
<div class="card">
 <h3>新增名詞</h3>
 <input id="termName" type="text" placeholder="名詞（如 DDR6、SOCAMM2）">
 <input id="termDesc" type="text" placeholder="一句中文說明（可留空）" style="width:260px">
 <button type="button" onclick="addTerm()">新增</button>
</div>
<div class="card">
 <h3>名詞列表</h3>
 {% for t in term_rows %}
 <div class="term-item">
  <div>
   <a href="{{ url_for('issues.index', term=t.name) }}"><strong>{{ t.name }}</strong></a>
   <span class="why">（相關議題 {{ t.count }} 件）</span>
   {% if t.desc %}<span>{{ t.desc }}</span>{% else %}<span class="why">尚無中文說明</span> <button type="button" data-term="{{ t.name }}" onclick="editTerm(this)">寫說明</button>{% endif %}
  </div>
  <div>
   {% if t.desc %}<button type="button" data-term="{{ t.name }}" data-desc="{{ t.desc }}" onclick="editTerm(this)">改說明</button>{% endif %}
   <button type="button" data-term="{{ t.name }}" onclick="delTerm(this)">刪除</button>
  </div>
 </div>
 {% else %}<div class="why">尚未建立任何名詞</div>{% endfor %}
</div>
<script>
const termsUrl = '{{ url_for("issues.save_terms") }}';
async function addTerm(){
  const name = document.getElementById('termName').value.trim();
  const desc = document.getElementById('termDesc').value.trim();
  if(!name){ alert('請輸入名詞'); return; }
  const res = await fetch(termsUrl, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({op:'set', name:name, desc:desc})});
  const j = await res.json();
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  location.reload();
}
async function editTerm(btn){
  const cur = btn.dataset.desc || '';
  const desc = prompt('請輸入「' + btn.dataset.term + '」的中文說明：', cur);
  if(desc === null){ return; }
  const res = await fetch(termsUrl, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({op:'set', name:btn.dataset.term, desc:desc})});
  const j = await res.json();
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  location.reload();
}
async function delTerm(btn){
  const res = await fetch(termsUrl, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({op:'del', name:btn.dataset.term})});
  const j = await res.json();
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  location.reload();
}
</script>
"""

TIMELINE_PAGE = STYLE + TABS + r"""
<div class="card">
 <h3>專案時間軸（只顯示有勾「追蹤」的議題）</h3>
 <p class="why">橫軸為本季往後 6 季；紅線為今天；實心點為已發生大事件；斜紋淡色為未來預計期限。</p>
 {% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>
 {% elif rows %}
 <div class="tl-wrap">
  <table>
   <tr>
    <th>排序</th><th>議題</th><th>已發生</th>
    <th>
     <div style="display:grid;grid-template-columns:repeat(6,1fr);min-width:480px;text-align:center;font-size:12px">
      {% for label, s, e in slots %}<span>{{ label }}</span>{% endfor %}
     </div>
    </th>
   </tr>
   {% for row in rows %}
   <tr>
    <td style="white-space:nowrap">
     <button type="button" data-key="{{ row.issue.key }}" onclick="moveOrder(this,'up')">上移</button>
     <button type="button" data-key="{{ row.issue.key }}" onclick="moveOrder(this,'down')">下移</button>
    </td>
    <td><a href="{{ url_for('issues.card', key=row.issue.key) }}">{{ row.issue.name }}</a></td>
    <td style="white-space:nowrap">{% if row.issue.latest_event %}✓ {{ row.issue.latest_event }}{% else %}<span class="why">—</span>{% endif %}</td>
    <td>
     <svg class="tl-svg" viewBox="0 0 600 36" preserveAspectRatio="none">
      <defs>
       <pattern id="hatch-{{ loop.index }}" width="6" height="6" patternTransform="rotate(45 0 0)" patternUnits="userSpaceOnUse">
        <rect width="6" height="6" fill="#d9e2f3"></rect>
        <line x1="0" y1="0" x2="0" y2="6" stroke="#7b93c4" stroke-width="2"></line>
       </pattern>
      </defs>
      <line x1="0" y1="18" x2="600" y2="18" stroke="#d0d5dd" stroke-width="2"></line>
      {% for i in range(1, 6) %}<line x1="{{ i * 100 }}" y1="4" x2="{{ i * 100 }}" y2="32" stroke="#eee" stroke-width="1"></line>{% endfor %}
      <line x1="{{ today_x }}" y1="2" x2="{{ today_x }}" y2="34" stroke="#e53935" stroke-width="2"></line>
      {% for d in row.dots %}<circle cx="{{ d.x }}" cy="18" r="6" fill="#2b3a55"><title>{{ d.label }}</title></circle>{% endfor %}
      {% for f in row.futures %}<circle cx="{{ f.x }}" cy="18" r="6" fill="url(#hatch-{{ loop.index }})" stroke="#7b93c4" stroke-width="1.5"><title>{{ f.label }}</title></circle>{% endfor %}
     </svg>
    </td>
   </tr>
   {% endfor %}
  </table>
 </div>
 {% else %}
 <div class="why">目前沒有追蹤中的議題。請到議題清單打開議題卡，勾選「追蹤」。</div>
 {% endif %}
</div>
<script>
const orderUrl = '{{ url_for("issues.save_order") }}';
async function moveOrder(btn, dir){
  const res = await fetch(orderUrl, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({key:btn.dataset.key, dir:dir})});
  const j = await res.json();
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  location.reload();
}
</script>
"""


# ---------- 路由 ----------
@bp.route("/")
def index():
    today = datetime.now().date()
    default_since = (today - timedelta(days=90)).isoformat()
    since = (request.args.get("since") or default_since).strip()
    try:
        date.fromisoformat(since)
    except ValueError:
        since = default_since
    try:
        f_level = int(request.args.get("level")) if request.args.get("level") else None
    except ValueError:
        f_level = None
    f_group = (request.args.get("group") or "").strip()
    f_term = (request.args.get("term") or "").strip()
    f_status = (request.args.get("status") or "").strip()
    sel_key = (request.args.get("key") or "").strip()

    rows, error = [], None
    try:
        rows = collect(since=since)
    except Exception as e:
        error = repr(e)

    all_groups = sorted({g for r in rows for g in r["groups"]})
    all_terms = sorted(get_terms().keys())
    shown = rows
    if f_level in (1, 2, 3):
        shown = [r for r in shown if r["level"] == f_level]
    if f_group:
        shown = [r for r in shown if f_group in r["groups"]]
    if f_term:
        tl = f_term.lower()
        shown = [r for r in shown if tl in r["hay"]]
    if f_status in STATUSES:
        shown = [r for r in shown if r["status"] == f_status]

    selected = next((r for r in rows if r["key"] == sel_key), None) if sel_key else (shown[0] if shown else None)
    selected_report = build_report(selected) if selected else ""
    body = render_template_string(
        LIST_PAGE,
        tab="list",
        since=since,
        levels=LEVELS,
        statuses=STATUSES,
        f_level=f_level,
        f_group=f_group,
        f_term=f_term,
        f_status=f_status,
        all_groups=all_groups,
        all_terms=all_terms,
        rules=get_rules(),
        shown=shown,
        total=len(rows),
        selected=selected,
        selected_report=selected_report,
        error=error,
    ) + ACT_JS
    return current_app.config["PAGE"]("議題地圖", body, "/issues")


@bp.route("/card")
def card():
    key = (request.args.get("key") or "").strip()
    since = (request.args.get("since") or "").strip() or None
    rows, error = [], None
    try:
        rows = collect(days=90, since=since)
    except Exception as e:
        error = repr(e)
    selected = next((r for r in rows if r["key"] == key), None) if key else (rows[0] if rows else None)
    selected_report = build_report(selected) if selected else ""
    body = render_template_string(
        CARD_PAGE,
        tab="list",
        statuses=STATUSES,
        selected=selected,
        selected_report=selected_report,
        error=error,
    ) + ACT_JS
    return current_app.config["PAGE"]("議題卡", body, "/issues")


@bp.route("/terms", methods=["GET", "POST"])
def terms():
    if request.method == "POST":
        return save_terms()
    terms_map = get_terms()
    try:
        issues = collect(days=90)
    except Exception:
        issues = []
    term_rows = []
    for name, desc in sorted(terms_map.items()):
        nl = name.lower()
        cnt = sum(1 for r in issues if nl in r["hay"])
        term_rows.append(dict(name=name, desc=desc, count=cnt))
    body = render_template_string(TERMS_PAGE, tab="terms", term_rows=term_rows) + ACT_JS
    return current_app.config["PAGE"]("名詞庫 · 議題地圖", body, "/issues")


@bp.route("/timeline")
def timeline():
    rows, slots, today_x, error = [], [], 0, None
    try:
        issues = collect(days=90)
        slots, today_x, rows = build_timeline_rows(issues)
    except Exception as e:
        error = repr(e)
    body = render_template_string(
        TIMELINE_PAGE, tab="timeline", rows=rows, slots=slots, today_x=today_x, error=error
    ) + ACT_JS
    return current_app.config["PAGE"]("專案時間軸 · 議題地圖", body, "/issues")


@bp.route("/action", methods=["POST"])
def action():
    kind, eid, err = read_action()
    if err:
        return err
    if kind == "open":
        return run_action(open_item, eid)
    return jsonify(ok=False, error="不認得的動作"), 400


@bp.route("/meta", methods=["POST"])
def save_meta():
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    d = request.get_json(silent=True) or {}
    key = str(d.get("key", "")).strip()
    if not key:
        return jsonify(ok=False, error="缺少議題鍵"), 400
    meta = get_meta()
    cur = _norm_meta(meta.get(key))
    if "level" in d:
        try:
            lvl = int(d["level"])
        except (TypeError, ValueError):
            return jsonify(ok=False, error="等級不對"), 400
        if lvl not in (1, 2, 3):
            return jsonify(ok=False, error="等級不對"), 400
        cur["level"] = lvl
    if "status" in d:
        st = str(d["status"]).strip()
        if st not in STATUSES:
            return jsonify(ok=False, error="狀態不對"), 400
        cur["status"] = st
    if "tracked" in d:
        cur["tracked"] = bool(d["tracked"])
    meta[key] = cur
    data_set("issue_meta", meta)
    if cur["tracked"]:
        order = get_order()
        if key not in order:
            order.append(key)
            data_set("issue_order", order)
    return jsonify(ok=True, meta=cur)


@bp.route("/rules", methods=["POST"])
def save_rule():
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    d = request.get_json(silent=True) or {}
    op = str(d.get("op", "add"))
    match = str(d.get("match", "")).strip()
    rules = get_rules()
    if op == "del":
        rules = [r for r in rules if r["match"] != match]
        data_set("issue_rules", rules)
        return jsonify(ok=True, rules=rules)
    issue = str(d.get("issue", "")).strip()
    if not match or not issue:
        return jsonify(ok=False, error="關鍵字與議題名不能空"), 400
    rules = [r for r in rules if r["match"] != match]
    rules.append({"match": match, "issue": issue})
    data_set("issue_rules", rules)
    return jsonify(ok=True, rules=rules)


@bp.route("/terms/save", methods=["POST"])
def save_terms():
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    d = request.get_json(silent=True) or {}
    op = str(d.get("op", "set"))
    name = str(d.get("name", "")).strip()
    if not name:
        return jsonify(ok=False, error="名詞不能空"), 400
    terms_map = get_terms()
    if op == "del":
        terms_map.pop(name, None)
    else:
        terms_map[name] = str(d.get("desc", "")).strip()
    data_set("issue_terms", terms_map)
    return jsonify(ok=True, terms=terms_map)


@bp.route("/order", methods=["POST"])
def save_order():
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    d = request.get_json(silent=True) or {}
    key = str(d.get("key", "")).strip()
    direction = str(d.get("dir", "")).strip()
    if not key or direction not in ("up", "down"):
        return jsonify(ok=False, error="參數不對"), 400
    meta = get_meta()
    order = get_order()
    # 補齊所有追蹤中但還沒在 order 裡的議題
    for k, v in meta.items():
        if _norm_meta(v)["tracked"] and k not in order:
            order.append(k)
    if key not in order:
        order.append(key)
    idx = order.index(key)
    if direction == "up" and idx > 0:
        order[idx - 1], order[idx] = order[idx], order[idx - 1]
    elif direction == "down" and idx < len(order) - 1:
        order[idx + 1], order[idx] = order[idx], order[idx + 1]
    data_set("issue_order", order)
    return jsonify(ok=True, order=order)


def summary():
    issues = collect(days=90)
    today = datetime.now().date()
    limit = today + timedelta(days=7)
    tracked_count = sum(1 for r in issues if r["tracked"])
    due_soon = sum(1 for r in issues if r["next_gate"] and today <= r["next_gate"]["date"] <= limit)
    return tracked_count, f"{due_soon} 個議題有下一關在 7 天內"


def _summary_alert():
    issues = collect(days=90)
    today = datetime.now().date()
    limit = today + timedelta(days=7)
    return any(r["next_gate"] and today <= r["next_gate"]["date"] <= limit for r in issues)


summary.alert = _summary_alert
bp.summary = summary
