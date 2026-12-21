# -*- coding: utf-8 -*-
# Deskmate：我的工作網頁（只在本機開，資料不會送出這台電腦）
# 安裝：不用裝。flask、comtypes 已經解開放在旁邊的 lib 資料夾（全是純 Python，沒有 .dll／.exe）
# 啟動：雙擊 app.py，或在命令提示字元執行 python app.py
#
# 之後要加新功能：
#   1. 新增一個 xxx_tool.py，裡面做一個 Blueprint 叫 bp（可以照 calendar_tool.py 抄）
#      想在首頁總覽顯示數字，再給它一個 bp.summary 函式，回傳 (數量, 一句說明)
#   2. 在下面 TOOLS 清單加一行 ("網址", "顯示名稱", "說明", "模組名稱", "Blueprint 名稱")
import importlib
import os
import site
import sys
import threading
from datetime import datetime
import webbrowser

# 先用旁邊 lib 資料夾裡的套件（公司電腦不能上網，沒辦法 pip install）
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
site.addsitedir(os.path.join(HERE, "lib"))
# lib 裡全是純 Python，Python 升版也不用重做

from flask import Flask, render_template_string

APP_NAME = "Deskmate"   # 網頁名稱，想換名字改這裡就好
VERSION = "1.6.1"        # 顯示在左上角，帶進公司時一眼看得出是哪一版
HOST = "127.0.0.1"   # 只讓這台電腦自己連，別人連不進來
PORT = 8765

# (網址, 名稱, 說明, 模組, Blueprint 名稱)
TOOLS = [
    ("/mail", "待處理信件", "只寄給我、還沒標完成的信，依內文判斷要不要處理", "mail_tool", "bp"),
    ("/todo", "我的待辦", "自己的待辦清單，信件可以一鍵轉成待辦", "todo_tool", "bp"),
    ("/promises", "我答應的事", "我寄出的信裡答應要做、還沒做完的事", "sent_tool", "promises_bp"),
    ("/waiting", "等別人回覆", "我寄出去的請託或問題，過幾天還沒人回的", "sent_tool", "waiting_bp"),
    ("/threads", "議題討論串", "把最近收發的信依議題整理，查看球在誰手上", "threads_tool", "bp"),
    ("/issues", "議題地圖", "把散在多串信與多人的同一件事收成議題，看大事件與下一關", "issues_tool", "bp"),
    ("/invites", "會議邀請", "還沒接受或拒絕、會議還沒開始的邀請", "invite_tool", "bp"),
    ("/calendar", "今天的行程", "今天和明天的會議，附上相關的信", "calendar_tool", "bp"),
    ("/attach", "附件中心", "最近收到的附件，可以搜尋、打開、存檔", "attach_tool", "bp"),
    ("/weekly", "本週工作摘要", "這週的信依工作串整理，可以複製去寫週報", "weekly_tool", "bp"),
    ("/stats", "溝通統計", "最近誰最常寄信給你、你多久回信、哪個時段最忙", "stats_tool", "bp"),
    ("/notes", "便利貼", "六種顏色的便利貼，內容寫日期會自動排序，可標星號分輕重", "notes_tool", "bp"),
]

BASE = """<!doctype html>
<html lang="zh-Hant"><head><meta charset="utf-8">
<title>{{ title }} · {{ app_name }}</title>
<style>
 body{font-family:"Microsoft JhengHei",system-ui,sans-serif;margin:0;background:#f5f6f8;color:#222}
 nav{background:#2b3a55;padding:10px 20px;display:flex;gap:18px;row-gap:8px;align-items:center;flex-wrap:wrap}
 nav a{color:#dfe6f3;text-decoration:none;font-size:15px}
 nav a.on,nav a:hover{color:#fff;font-weight:bold}
 nav .brand{color:#fff;font-weight:bold;margin-right:12px}
 main{padding:20px;max-width:1200px;margin:auto}
 .card{background:#fff;border-radius:8px;padding:16px 20px;margin-bottom:14px;box-shadow:0 1px 3px #0001}
 table{border-collapse:collapse;width:100%;font-size:14px}
 th,td{padding:7px 8px;border-bottom:1px solid #eee;text-align:left;vertical-align:top}
 th{background:#fafafa;white-space:nowrap}
 .why{color:#666;font-size:12px}
 .help{background:#eef3fb;border-left:4px solid #2b3a55;border-radius:6px;padding:8px 14px;margin-bottom:14px;font-size:14px;color:#2b3a55}
 .help summary{cursor:pointer;font-size:13px;margin-top:4px;color:#3d5a8a}
 .help ul{margin:6px 0 2px;padding-left:20px;color:#333;line-height:1.7}
 .score{font-weight:bold;text-align:right}
 .low{opacity:.5}
 button{cursor:pointer;border:1px solid #bbb;background:#fff;border-radius:4px;padding:3px 8px;font-size:13px}
 button:hover{background:#eef}
 .err{color:#b00020}
 label{margin-right:14px}
 input[type=number]{width:56px}
 .grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:14px}
 .tile{display:block;background:#fff;border-radius:8px;padding:16px 20px;box-shadow:0 1px 3px #0001;
       text-decoration:none;color:#222;border-top:4px solid #4caf50}
 .tile.alert{border-top-color:#e53935}
 .tile:hover{box-shadow:0 2px 8px #0002}
 .tname{font-weight:bold}
 .num{font-size:40px;font-weight:bold;margin:6px 0}
 @media(max-width:390px){main{padding:10px}table{display:block;overflow-x:auto}.card{padding:12px 10px}input[type=text],input[type=search],input[type=date],input[type=time]{max-width:100%;box-sizing:border-box}}
</style></head><body>
<nav><span class="brand">{{ app_name }} <small>v{{ version }}</small></span>
 <a href="/" class="{{ 'on' if active=='/' }}">總覽</a>
 {% for url,name,desc in tools %}<a href="{{ url }}" class="{{ 'on' if active==url }}">{{ name }}</a>{% endfor %}
</nav>
<main>{% if help %}<div class="help"><span>{{ help.desc }}</span>{% if help.steps %}<details><summary>怎麼用</summary><ul>{% for x in help.steps %}<li>{{ x }}</li>{% endfor %}</ul></details>{% endif %}</div>{% endif %}{{ body|safe }}</main>
</body></html>"""

HOME = """<h2>{{ today }}　每日總覽</h2>
{% if due_items %}<div class="card" id="due-overview"><strong>今天／明天到期</strong>{% for x in due_items %}<div class="{{ 'err' if x.overdue else '' }}"><a href="{{ x.url }}#{{ x.anchor }}">{{ x.label }}　{{ x.subject }}</a></div>{% endfor %}</div>{% endif %}
<div class="grid">
{% for c in cards %}
 <a class="tile {{ 'alert' if c.alert }}" href="{{ c.url }}">
  <div class="tname">{{ c.name }}</div>
  <div class="num">{{ c.count if c.count is not none else '—' }}</div>
  <div class="why">{{ c.note }}</div>
 </a>
{% endfor %}
</div>
<p class="why">數字是用各頁的預設設定算的。點進去可以看細節、調設定。</p>
<form method="post" action="/mail/clear-cache" style="margin-top:18px"><button class="why" style="border:0;background:none;text-decoration:underline">清除本機快取</button></form>"""
CALM = {"/calendar", "/attach", "/weekly", "/stats"}   # 這些頁的數字只是資訊，不標紅

app = Flask(__name__)
LOADED = []   # (網址, 名稱, 說明)


def load_help():
    """把 使用說明.txt 每段【功能名】底下的「- 」條列讀進來，網頁每頁上方的「怎麼用」就用這份，說明只改一個地方"""
    out, cur = {}, None
    try:
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "使用說明.txt"), encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line.startswith("【") and line.endswith("】"):
                    cur = out.setdefault(line[1:-1], [])
                elif cur is not None and line.startswith("- "):
                    cur.append(line[2:])
    except OSError:
        pass   # 沒有說明檔就只顯示一句話說明
    return out


HELP = load_help()


def page(title, body, active):
    """各工具用這個包上共用的導覽列；工具頁上方加一句說明和可點開的「怎麼用」"""
    tool = next((t for t in TOOLS if t[0] == active), None)
    help_ = dict(desc=tool[2], steps=HELP.get(tool[1], [])) if tool else None
    return render_template_string(BASE, title=title, body=body, app_name=APP_NAME,
                                  version=VERSION, active=active, tools=LOADED, help=help_)


app.config["PAGE"] = page   # 工具裡用 current_app.config["PAGE"](...) 呼叫

SUMMARY = {}  # 網址 -> 總覽用的函式
for url, name, desc, modname, bpname in TOOLS:
    bp = getattr(importlib.import_module(modname), bpname)
    app.register_blueprint(bp, url_prefix=url)
    LOADED.append((url, name, desc))
    if hasattr(bp, "summary"):
        SUMMARY[url] = bp.summary


@app.route("/")
def home():
    cards = []
    for url, name, desc in LOADED:
        c = dict(url=url, name=name, count=None, note=desc, alert=False)
        if url in SUMMARY:
            try:
                c["count"], c["note"] = SUMMARY[url]()
                fn = SUMMARY[url]
                # 工具可以自己決定什麼時候標紅（例如待辦只有逾期才紅）
                c["alert"] = fn.alert() if hasattr(fn, "alert") else (c["count"] > 0 and url not in CALM)
            except Exception as e:
                c["note"] = f"讀不到 Outlook（{type(e).__name__}），請確認 Outlook 有開著"
        cards.append(c)
    wd = "一二三四五六日"[datetime.now().weekday()]
    today = datetime.now().strftime("%m/%d") + f"（{wd}）"
    due_items = []
    try:
        from datetime import timedelta
        from deadline import find_deadline
        import mail_tool, sent_tool, todo_tool
        today_d = datetime.now().date()
        for r in mail_tool.list_mail(30, False):
            if r.get('due') and r['due']['date'] <= today_d + timedelta(days=1):
                due_items.append(dict(label=r['due']['date'].strftime('%m/%d'), subject=r['subject'], url='/mail/', anchor='row-'+r['id'][:16], overdue=r['due']['date'] < today_d))
        for r in sent_tool.list_promises(14):
            if r.get('due') and r['due']['date'] <= today_d + timedelta(days=1):
                due_items.append(dict(label=r['due']['date'].strftime('%m/%d'), subject=r['subject'], url='/promises/', anchor='row-'+r['id'][:16], overdue=r['due']['date'] < today_d))
        for r in sent_tool.list_waiting(21, 2, 3):
            if r.get('due') and r['due']['date'] <= today_d + timedelta(days=1):
                due_items.append(dict(label=r['due']['date'].strftime('%m/%d'), subject=r['subject'], url='/waiting/', anchor='row-'+r['id'][:16], overdue=r['due']['date'] < today_d))
        for t in todo_tool.todos():
            if not t.get('done') and t.get('due') and datetime.fromisoformat(t['due']).date() <= today_d + timedelta(days=1):
                due_items.append(dict(label=t['due'][5:].replace('-', '/'), subject=t['title'], url='/todo/', anchor='t'+t['id'], overdue=datetime.fromisoformat(t['due']).date() < today_d))
        due_items.sort(key=lambda x: (not x['overdue'], x['label']))
    except Exception:
        due_items = []
    return page("每日總覽", render_template_string(HOME, cards=cards, today=today, due_items=due_items), "/")


if __name__ == "__main__":
    threading.Timer(1.0, lambda: webbrowser.open(f"http://{HOST}:{PORT}/")).start()
    try:
        # threaded=False：一次處理一個請求，Outlook 連線比較穩
        app.run(host=HOST, port=PORT, debug=False, threaded=False)
    except Exception:
        # 雙擊開的黑色視窗出錯會一閃就關，先停住讓人拍照
        import traceback
        traceback.print_exc()
        input("出錯了，請把這個視窗拍照。按 Enter 關閉。")
