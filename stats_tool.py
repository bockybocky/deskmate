# -*- coding: utf-8 -*-
"""溝通統計：誰最常寄給你、你多久回信、哪個時段最忙、誰最常在等你。
全部在本機用規則算，不連網、不用外部圖表套件（圖用 CSS 畫）。"""
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from statistics import mean, median

from flask import Blueprint, current_app, render_template_string, request

import cache
from common import INBOX, SENT, naive, norm_name, outlook, sender_smtp
from weekly_tool import PREFIX, is_noise   # is_noise 用的是 mail_tool 的系統字眼

bp = Blueprint("stats", __name__)
PERIODS = (7, 30, 90)
WEEKDAYS = "一二三四五六日"
REPLY_LIMIT = timedelta(days=7)   # 超過 7 天才回的不算


# ---------- 讀信 ----------
def gather(days):
    """最近 days 天收發的信，排除系統通知。內文經 cache；時間等欄位現讀"""
    cutoff = datetime.now() - timedelta(days=days)
    recs = []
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
                    if is_noise(it):   # 內部經 cache.newest 讀內文
                        continue
                    subject = PREFIX.sub("", it.Subject or "").strip().lower()
                    cid = getattr(it, "ConversationID", "") or subject
                    recs.append(dict(time=t, sent=sent, cid=cid,
                                     name="我" if sent else (it.SenderName or "(不明)"),
                                     addr="" if sent else sender_smtp(it)))
                except Exception:
                    continue
    return recs


def person_key(r):
    return r.get("addr") or norm_name(r.get("name"))


# ---------- 計算（純函式，測試直接餵假資料） ----------
def top_senders(recs, n=10):
    """收到的信依寄件人算封數；同一人先認 SMTP，沒有才認顯示名稱"""
    count, shown = Counter(), {}
    for r in recs:
        if not r["sent"]:
            k = person_key(r)
            count[k] += 1
            shown.setdefault(k, r["name"])
    return [(shown[k], c) for k, c in sorted(count.items(), key=lambda x: (-x[1], shown[x[0]]))[:n]]


def reply_gaps(recs):
    """同一討論串照時間排：別人寄來（這段等我回的第一封）→ 我下一封寄出，算間隔。
    只算 7 天內回的。回傳 [(寄件人, 收到時間, 間隔小時)]"""
    by_cid = defaultdict(list)
    for r in recs:
        by_cid[r["cid"]].append(r)
    out = []
    for msgs in by_cid.values():
        pending = None
        for r in sorted(msgs, key=lambda x: x["time"]):
            if not r["sent"]:
                if pending is None:
                    pending = r
            elif pending is not None:
                gap = r["time"] - pending["time"]
                if gap <= REPLY_LIMIT:
                    out.append((pending["name"], pending["time"], r["time"], gap.total_seconds() / 3600))
                pending = None
    return out


def reply_stats(gaps):
    if not gaps:
        return None
    hours = [g[3] for g in gaps]
    within1 = sum(1 for g in gaps if g[3] < 1)
    sameday = sum(1 for g in gaps if g[3] >= 1 and g[2].date() == g[1].date())
    later = len(gaps) - within1 - sameday
    per = defaultdict(list)
    for g in gaps:
        per[g[0]].append(g[3])
    people = [dict(name=k, n=len(v), avg=round(mean(v), 1), med=round(median(v), 1)) for k, v in per.items()]
    total = len(gaps)
    return dict(n=total, median=round(median(hours), 1), mean=round(mean(hours), 1),
                buckets=[("1 小時內", within1, round(within1 * 100 / total)),
                         ("當天", sameday, round(sameday * 100 / total)),
                         ("隔天以上", later, round(later * 100 / total))],
                fastest=sorted(people, key=lambda x: (x["avg"], x["name"]))[:10],
                slowest=sorted(people, key=lambda x: (-x["avg"], x["name"]))[:10])


def heatmap(recs):
    """星期（一＝0）× 小時的收到封數"""
    grid = [[0] * 24 for _ in range(7)]
    for r in recs:
        if not r["sent"]:
            grid[r["time"].weekday()][r["time"].hour] += 1
    return grid


def busiest(grid):
    """回傳 (星期, 小時, 封數)；同數取最早的格子；全 0 回 None"""
    best = None
    for d in range(7):
        for h in range(24):
            if grid[d][h] and (best is None or grid[d][h] > best[2]):
                best = (d, h, grid[d][h])
    return best


def hour_words(h):
    if h < 6:
        return f"凌晨 {h} 點到 {h + 1} 點"
    if h < 12:
        return f"上午 {h} 點到 {h + 1} 點"
    if h == 12:
        return "中午 12 點到 1 點"
    if h < 18:
        return f"下午 {h - 12} 點到 {h - 11} 點"
    return f"晚上 {h - 12} 點到 {h - 11} 點"


def busiest_sentence(grid):
    b = busiest(grid)
    if not b:
        return ""
    return f"你最忙的是週{WEEKDAYS[b[0]]}{hour_words(b[1])}"


def waiting_on_me(rows, now=None, n=10):
    """球權「等我回」的串，依對方（最後一封的寄件人）分組；等多久＝從他最後一封算起"""
    now = now or datetime.now()
    groups = {}
    for r in rows:
        if r.get("ball") != "等我回":
            continue
        last = r["messages"][-1]
        name = last["sender"] or "(不明)"
        k = norm_name(name)
        g = groups.setdefault(k, dict(name=name, threads=0, since=last["time"], subjects=[]))
        g["threads"] += 1
        g["since"] = min(g["since"], last["time"])
        g["subjects"].append(r["subject"])
    out = []
    for g in groups.values():
        hrs = (now - g["since"]).total_seconds() / 3600
        g["wait"] = f"{hrs / 24:.1f} 天" if hrs >= 24 else f"{hrs:.1f} 小時"
        g["hours"] = hrs
        out.append(g)
    return sorted(out, key=lambda x: -x["hours"])[:n]


def cell_color(c, top):
    """單一色系由淺（#eef2f8）到深（#2b3a55）"""
    if not c or not top:
        return "#f7f8fa"
    k = 0.15 + 0.85 * c / top
    lo, hi = (0xee, 0xf2, 0xf8), (0x2b, 0x3a, 0x55)
    return "#%02x%02x%02x" % tuple(round(a + (b - a) * k) for a, b in zip(lo, hi))


PAGE = """
<style>
.periods a{display:inline-block;padding:5px 12px;border:1px solid #2b3a55;color:#2b3a55;text-decoration:none;margin-right:4px}
.periods a.on{background:#2b3a55;color:#fff}
.bar-row td{border:0;padding:3px 6px}
.bar{background:#2b3a55;height:16px;border-radius:3px;min-width:2px}
.heat{border-collapse:separate;border-spacing:2px;width:auto;font-size:10px}
.heat th,.heat td{border:0;padding:0;text-align:center;background:none}
.heat td.c{width:22px;height:20px;border-radius:3px}
.heat td.dark{color:#fff}
.heat td.light{color:#445}
.stat-big{font-size:28px;font-weight:bold;margin-right:18px}
.split{display:grid;grid-template-columns:1fr 1fr;gap:14px}
@media(max-width:800px){.split{grid-template-columns:1fr}.heat{display:block;overflow-x:auto}}
</style>
<h2>溝通統計</h2>
<div class="card periods">期間：{% for p in periods %}<a href="?days={{ p }}" class="{{ 'on' if p==days }}">最近 {{ p }} 天</a>{% endfor %}<span class="why">　已排除系統通知信</span></div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}<br>請確認 Outlook 有開著，而且 lib 資料夾和 app.py 放在一起。</div>{% else %}

<div class="card" id="top-senders"><h3>誰最常寄給你</h3>
{% if senders %}<table aria-label="最常寄信給你的前 10 名與封數">{% for name, c in senders %}<tr class="bar-row"><td style="width:160px">{{ name }}</td><td><div class="bar" style="width:{{ (c * 100 / senders[0][1])|round(1) }}%" role="img" aria-label="{{ name }} {{ c }} 封"></div></td><td style="width:60px">{{ c }} 封</td></tr>{% endfor %}</table>
{% else %}<div class="why">這段期間沒有收到信。</div>{% endif %}</div>

<div class="card" id="reply-speed"><h3>你平均多久回信</h3>
{% if reply %}<div><span class="stat-big">中位數 {{ reply.median }} 小時</span><span class="stat-big">平均 {{ reply.mean }} 小時</span><span class="why">共 {{ reply.n }} 次回信（只算 7 天內回的）</span></div>
<table aria-label="回信速度分段"><tr><th>多久回</th><th>次數</th><th>比例</th></tr>{% for label, n, pct in reply.buckets %}<tr><td>{{ label }}</td><td>{{ n }}</td><td><div class="bar" style="width:{{ pct * 2 }}px;display:inline-block;vertical-align:middle"></div> {{ pct }}%</td></tr>{% endfor %}</table>
<div class="split"><div><h4>回得最快的人</h4><table><tr><th>對方</th><th>次數</th><th>平均（小時）</th></tr>{% for p in reply.fastest %}<tr><td>{{ p.name }}</td><td>{{ p.n }}</td><td>{{ p.avg }}</td></tr>{% endfor %}</table></div>
<div><h4>回得最慢的人</h4><table><tr><th>對方</th><th>次數</th><th>平均（小時）</th></tr>{% for p in reply.slowest %}<tr><td>{{ p.name }}</td><td>{{ p.n }}</td><td>{{ p.avg }}</td></tr>{% endfor %}</table></div></div>
{% else %}<div class="why">這段期間還沒有「別人寄來、你 7 天內回」的紀錄。</div>{% endif %}</div>

<div class="card" id="busy-hours"><h3>哪個時段最忙</h3>
{% if busy_text %}<table class="heat" aria-label="星期與小時的收信封數，數字是封數">
<tr><th></th>{% for h in range(24) %}<th scope="col">{{ h }}</th>{% endfor %}</tr>
{% for d in range(7) %}<tr><th scope="row">週{{ weekdays[d] }}</th>{% for h in range(24) %}{% set c = grid[d][h] %}<td class="c {{ 'dark' if top and c * 2 > top else 'light' }}" style="background:{{ color(c, top) }}" title="週{{ weekdays[d] }} {{ h }} 點：{{ c }} 封" aria-label="週{{ weekdays[d] }} {{ h }} 點：{{ c }} 封">{{ c if c }}</td>{% endfor %}</tr>{% endfor %}
</table>
<p id="busy-sentence">{{ busy_text }}（{{ busy_count }} 封）</p>
{% else %}<div class="why">這段期間沒有收到信，還看不出哪個時段忙。</div>{% endif %}</div>

<div class="card" id="waiting-me"><h3>誰最常在等你</h3>
{% if waiting_error %}<div class="why">讀不到討論串：{{ waiting_error }}</div>
{% elif waiting %}<table><tr><th>對方</th><th>在等你回的串</th><th>等多久（從他最後一封算起）</th><th>主旨</th></tr>{% for w in waiting %}<tr><td><a href="/threads/?person={{ w.name|urlencode }}">{{ w.name }}</a></td><td>{{ w.threads }}</td><td>{{ w.wait }}</td><td>{{ w.subjects|join('、') }}</td></tr>{% endfor %}</table>
{% else %}<div class="why">目前沒有人在等你回信。</div>{% endif %}</div>
{% endif %}
"""


@bp.route("/")
def index():
    try:
        days = int(request.args.get("days", 30))
    except ValueError:
        days = 30
    if days not in PERIODS:
        days = 30
    ctx = dict(days=days, periods=PERIODS, weekdays=WEEKDAYS, color=cell_color, error=None,
               senders=[], reply=None, grid=[[0] * 24 for _ in range(7)], top=0, busy_text="", busy_count=0,
               waiting=[], waiting_error=None)
    try:
        recs = gather(days)
        ctx["senders"] = top_senders(recs)
        ctx["reply"] = reply_stats(reply_gaps(recs))
        grid = heatmap(recs)
        b = busiest(grid)
        ctx.update(grid=grid, top=max(max(r) for r in grid), busy_text=busiest_sentence(grid),
                   busy_count=b[2] if b else 0)
    except Exception as e:
        ctx["error"] = repr(e)
    if not ctx["error"]:
        try:
            import threads_tool
            ctx["waiting"] = waiting_on_me(threads_tool.collect(min(days, 90), True))
        except Exception as e:
            ctx["waiting_error"] = repr(e)
    body = render_template_string(PAGE, **ctx)
    return current_app.config["PAGE"]("溝通統計", body, "/stats")


def summary():
    s = reply_stats(reply_gaps(gather(30)))
    if not s:
        return None, "最近 30 天還沒有回信紀錄"
    return None, f"你平均 {s['mean']} 小時回信"


summary.alert = lambda: False
bp.summary = summary
