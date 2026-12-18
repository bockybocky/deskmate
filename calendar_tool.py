# -*- coding: utf-8 -*-
# 今天的行程：列出 Outlook 行事曆今天和明天的會議，每場附上最近相關的信件
# 相關信件的判斷：主旨用字重疊，或寄件者是這場會議的與會者。只讀你電腦上的 Outlook。
import re
from datetime import datetime, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string

from common import (ACT_JS, CALENDAR, INBOX, SENT, int_arg, naive, open_item,
                    outlook, read_action, run_action)

bp = Blueprint("calendar", __name__)
DEFAULT = dict(days=2, mail_days=14)   # 看今天起幾天、找幾天內的相關信

PREFIX = re.compile(r"^\s*((re|fw|fwd|回覆|轉寄|答覆|轉送|已接受|已拒絕|暫定|accepted|declined|"
                    r"tentative|canceled|cancelled|已取消)\s*[:：]\s*)+", re.I)
STOP = {"meeting", "會議", "討論", "the", "and", "for", "with", "weekly", "週會", "例會"}
WEEKDAY = "一二三四五六日"


def core(subject):
    return PREFIX.sub("", subject or "").strip().lower()


def tokens(subject):
    """英文字（3 個字母以上）＋ 中文兩字一組，用來比對主旨"""
    s = core(subject)
    out = {w for w in re.findall(r"[a-z0-9]{3,}", s) if w not in STOP}
    for run in re.findall(r"[一-鿿]+", s):
        out |= {run[i:i + 2] for i in range(len(run) - 1)} - STOP
    return out


def windows_short_date():
    """讀 Windows 的「簡短日期」格式（台灣通常是 yyyy/M/d），Outlook 篩選日期要用這個格式"""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\International") as k:
            return winreg.QueryValueEx(k, "sShortDate")[0]
    except Exception:
        return ""


def fmt_date(d, pattern):
    """把日期照 Windows 的格式寫出來，例如 yyyy/M/d -> 2026/12/15"""
    if not pattern or "MMM" in pattern or "ddd" in pattern or "g" in pattern:
        return None   # 有月份名稱、星期、年號的格式不處理，改用下面的備用格式
    rep = {"yyyy": f"{d.year:04d}", "yy": f"{d.year % 100:02d}", "MM": f"{d.month:02d}",
           "M": str(d.month), "dd": f"{d.day:02d}", "d": str(d.day)}
    return re.sub(r"yyyy|yy|MM|M|dd|d", lambda m: rep[m.group(0)], pattern.replace("'", ""))


def appointments(ns, start, end):
    """回傳 start~end 之間的行程（含週期性會議）。start、end 要是半夜 0 點"""
    items = ns.GetDefaultFolder(CALENDAR).Items
    items.IncludeRecurrences = True
    items.Sort("[Start]")
    found = None
    # 只用日期、不帶時間（避開 上午/下午 的問題）。先用這台電腦自己的格式，再試兩種常見格式
    patterns = [windows_short_date(), "yyyy/M/d", "M/d/yyyy"]
    for pat in patterns:
        a, b = fmt_date(start, pat), fmt_date(end, pat)
        if not a:
            continue
        try:
            found = items.Restrict(f"[Start] < '{b}' AND [End] > '{a}'")
            break
        except Exception:
            continue
    if found is None:
        found = items
    out = []
    for n, ap in enumerate(found):
        if n > 3000:   # 保險，不要無限跑
            break
        try:
            s, e = naive(ap.Start), naive(ap.End)
            if s >= end:
                break
            if e <= start or getattr(ap, "MeetingStatus", 0) in (5, 7):   # 5、7 = 已取消
                continue
            out.append(ap)
        except Exception:
            continue
    return out


def recent_mail(ns, days):
    cutoff = datetime.now() - timedelta(days=days)
    out = []
    for folder, field in ((INBOX, "ReceivedTime"), (SENT, "SentOn")):
        items = ns.GetDefaultFolder(folder).Items
        items.Sort(f"[{field}]", True)
        for it in items:
            try:
                if it.Class != 43:
                    continue
                t = naive(getattr(it, field))
                if t < cutoff:
                    break
                out.append(dict(time=t, subject=it.Subject or "(無主旨)",
                                sender=it.SenderName or "", tok=tokens(it.Subject),
                                core=core(it.Subject), id=it.EntryID))
            except Exception:
                continue
    return out


def people(ap):
    names = set()
    try:
        for i in range(1, ap.Recipients.Count + 1):
            names.add((ap.Recipients.Item(i).Name or "").lower())
    except Exception:
        pass
    try:
        names.add((ap.Organizer or "").lower())
    except Exception:
        pass
    names.discard("")
    return names


def related(ap, mails, limit=3):
    mt, mc, who = tokens(ap.Subject), core(ap.Subject), people(ap)
    scored = []
    for m in mails:
        s = 0
        if mc and len(mc) >= 2 and (mc in m["core"] or m["core"] in mc) and m["core"]:
            s += 3
        s += min(len(mt & m["tok"]), 3)
        if m["sender"].lower() in who:
            s += 1
        if s >= 2:
            scored.append((s, m))
    scored.sort(key=lambda x: (-x[0], -x[1]["time"].timestamp()))
    return [m for _, m in scored[:limit]]


def list_days(days, mail_days):
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    out = []
    with outlook() as ns:
        mails = recent_mail(ns, mail_days)
        for d in range(days):
            start = today + timedelta(days=d)
            rows = []
            for ap in appointments(ns, start, start + timedelta(days=1)):
                rows.append(dict(start=naive(ap.Start), end=naive(ap.End),
                                 allday=bool(getattr(ap, "AllDayEvent", False)),
                                 subject=ap.Subject or "(無主旨)", where=ap.Location or "",
                                 organizer=getattr(ap, "Organizer", "") or "",
                                 id=ap.EntryID, mails=related(ap, mails)))
            label = "今天" if d == 0 else ("明天" if d == 1 else "")
            out.append(dict(date=start, label=label, rows=rows))
    return out


PAGE = """
<div class="card"><form method="get">
 <label>看 <input type="number" name="days" min="1" max="7" value="{{ cfg.days }}"> 天</label>
 <label>找 <input type="number" name="mail_days" min="1" max="60" value="{{ cfg.mail_days }}"> 天內的相關信</label>
 <button type="submit">重新整理</button>
</form></div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>{% else %}
{% for d in days %}
<div class="card">
<h3>{{ d.label }} {{ d.date.strftime('%m/%d') }}（{{ wd[d.date.weekday()] }}）　<span class="why">{{ d.rows|length }} 場</span></h3>
<table>
{% for r in d.rows %}
<tr>
 <td style="white-space:nowrap;width:110px">{% if r.allday %}全天{% else %}{{ r.start.strftime('%H:%M') }}–{{ r.end.strftime('%H:%M') }}{% endif %}</td>
 <td><b>{{ r.subject }}</b> <span class="why">{{ r.where }}{% if r.organizer %}　召集人：{{ r.organizer }}{% endif %}</span>
   {% for m in r.mails %}
   <div class="why">✉ {{ m.time.strftime('%m/%d') }} {{ m.sender }}：{{ m.subject }}
     <button onclick="act(u,'open','{{ m.id }}')">開信</button></div>
   {% endfor %}
 </td>
 <td style="white-space:nowrap"><button onclick="act(u,'open','{{ r.id }}')">開會議</button><button data-id="{{ r.id }}" data-source="會議" data-due="{{ r.start.date().isoformat() }}" data-time="{{ r.start.strftime('%H:%M') }}" data-title="{{ r.subject }}：" onclick="toTodo(this)">轉成待辦</button></td>
</tr>
{% else %}<tr><td>沒有行程</td></tr>{% endfor %}
</table></div>
{% endfor %}{% endif %}
<script>const u = '{{ url_for("calendar.action") }}';</script>
"""


@bp.route("/")
def index():
    cfg = dict(days=int_arg("days", DEFAULT["days"], 1, 7),
               mail_days=int_arg("mail_days", DEFAULT["mail_days"], 1, 60))
    days, error = [], None
    try:
        days = list_days(**cfg)
    except Exception as e:
        error = repr(e)
    body = render_template_string(PAGE, days=days, cfg=cfg, error=error, wd=WEEKDAY) + ACT_JS
    return current_app.config["PAGE"]("今天的行程", body, "/calendar")


@bp.route("/action", methods=["POST"])
def action():
    kind, eid, err = read_action()
    if err:
        return err
    if kind == "open":
        return run_action(open_item, eid)
    return jsonify(ok=False, error="不認得的動作"), 400


def summary():
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    now = datetime.now()
    with outlook() as ns:
        aps = appointments(ns, today, today + timedelta(days=1))
        nxt = [a for a in aps if naive(a.Start) >= now and not getattr(a, "AllDayEvent", False)]
        note = (f"下一場 {naive(nxt[0].Start):%H:%M} {nxt[0].Subject}" if nxt
                else "今天沒有接下來的會議")
        return len(aps), note


bp.summary = summary
