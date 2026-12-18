# -*- coding: utf-8 -*-
"""不連 Outlook 的 v1.3 端對端驗收。"""
import os
import sys
import tempfile
from contextlib import contextmanager
from datetime import datetime, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "lib"))


class O:
    def __init__(self, **values):
        self.__dict__.update(values)


class Message(O):
    def __init__(self, body, **values):
        super().__init__(**values)
        self._body = body
        self.body_reads = 0

    @property
    def Body(self):
        self.body_reads += 1
        return self._body


class Items:
    def __init__(self, values=()):
        self.values = list(values)
        self.IncludeRecurrences = False

    def __iter__(self):
        return iter(self.values)

    def Sort(self, field, descending=True):
        name = field.strip("[]")
        self.values.sort(key=lambda x: getattr(x, name, datetime.min), reverse=bool(descending))

    def Restrict(self, _query):
        return self


class Recipients(Items):
    @property
    def Count(self):
        return len(self.values)

    def Item(self, index):
        return self.values[index - 1]


def recipient(address="me@example.test", typ=1):
    return O(Type=typ, AddressEntry=O(Type="SMTP", Address=address))


def message(eid, subject, body, sender, cid, received=None, sent=None, to="me@example.test"):
    now = received or sent
    return Message(body, Class=43, ReceivedTime=received or now, SentOn=sent or now, Subject=subject,
                   SenderName=sender, To=to, EntryID=eid, ConversationID=cid,
                   LastModificationTime=now, Recipients=Recipients([recipient()]), FlagStatus=0, UnRead=True,
                   PropertyAccessor=O(GetProperty=lambda _name: 0), Attachments=Items())


now = datetime.now()
inbox = [
    message("A1", "RE: 專案甲", "請再確認最後版本", "王小明", "thread-a", received=now),
    message("B1", "專案乙", "請確認需求", "李小華", "thread-b", received=now - timedelta(hours=4)),
    message("C1", "系統通知", "此信件為系統自動產生，請勿回覆", "系統", "noise", received=now - timedelta(hours=1)),
    message("D1", "待辦測試", "請確認這個項目\n-----原始郵件-----\n請確認引用裡的字", "某人", "mail-only", received=now - timedelta(minutes=20)),
    # 第二批補件：明天到期與已逾期的信
    message("DD01", "報價回覆", f"請於 {(now + timedelta(days=1)).month}/{(now + timedelta(days=1)).day} 前回覆", "陳大文", "due-tomorrow", received=now - timedelta(minutes=30)),
    message("DD02", "合約簽回", f"請於 {(now - timedelta(days=2)).month}/{(now - timedelta(days=2)).day} 前回覆", "林美玉", "due-overdue", received=now - timedelta(days=3)),
]
sent = [
    message("A2", "RE: 專案甲", "已提供第一版", "我", "thread-a", sent=now - timedelta(days=2), to="王小明"),
    message("A3", "專案甲", "先提供草稿", "我", "thread-a", sent=now - timedelta(days=3), to="王小明"),
    message("B2", "RE: 專案乙", "收到，稍後處理", "我", "thread-b", sent=now - timedelta(hours=2), to="李小華"),
]


class Namespace:
    CurrentUser = O(AddressEntry=O(Type="SMTP", Address="me@example.test"))

    def __init__(self):
        self.folders = {6: O(Items=Items(inbox)), 5: O(Items=Items(sent)), 9: O(Items=Items())}

    def GetDefaultFolder(self, number):
        return self.folders[number]

    def GetItemFromID(self, eid):
        return next(x for x in inbox + sent if x.EntryID == eid)


ns = Namespace()


@contextmanager
def fake_outlook():
    yield ns


import common

tmp = tempfile.TemporaryDirectory()
common.DATA_FILE = os.path.join(tmp.name, "deskmate_data.json")
common.CACHE_FILE = os.path.join(tmp.name, "deskmate_cache.sqlite")
common.outlook = fake_outlook

import app
import attach_tool
import calendar_tool
import invite_tool
import mail_tool
import sent_tool
import threads_tool
import weekly_tool

for module in (attach_tool, calendar_tool, invite_tool, mail_tool, sent_tool, threads_tool, weekly_tool):
    module.outlook = fake_outlook

client = app.app.test_client()
failures = []


def check(condition, label):
    print(("通過" if condition else "失敗") + "：" + label)
    if not condition:
        failures.append(label)


for view in ("list", "timeline"):
    response = client.get(f"/threads/?view={view}")
    text = response.get_data(as_text=True)
    check(response.status_code == 200, f"議題討論串 {view} 回應 200")
    check("專案甲" in text and "專案乙" in text, f"{view} 顯示兩個往來串")
    check("此信件為系統自動產生" not in text, f"{view} 預設排除系統通知信")

groups = {row["subject"]: row for row in threads_tool.collect()}
check(groups["專案甲"]["ball"] == "等我回", "收→寄→收為等我回")
check(groups["專案乙"]["ball"] == "等對方", "收→寄為等對方")
check("此信件為系統自動產生" in client.get("/threads/?configured=1&view=list").get_data(as_text=True),
      "取消不列系統通知後會顯示通知信")

response = client.get("/mail/")
check(response.status_code == 200 and "某人" in response.get_data(as_text=True), "待處理信件初始顯示某人")
# 網頁裡的換行正則要原樣送出；寫成真的換行，瀏覽器腳本整段失效、儲存按鈕沒反應
check(r"split(/\r?\n/)" in response.get_data(as_text=True), "篩選設定腳本的換行正則沒被拆斷")
# 提醒腳本不准在 Python 字串裡用 \' 拼 HTML（會被吃成 '，整段腳本失效）
check("deskmateCheckDue" in response.get_data(as_text=True) and "onclick=\"fetch('/todo/remind'" not in response.get_data(as_text=True),
      "提醒腳本是安全版本")

cfg = dict(mail_tool.FILTER_DEFAULT)
cfg.update(threshold=0, sender_excludes=["某人"])
response = client.post("/mail/filters", json=cfg)
check(response.status_code == 200, "儲存自訂篩選條件")
check("待辦測試" not in client.get("/mail/").get_data(as_text=True), "自訂寄件者排除立即生效")
response = client.post("/mail/filters", json={"reset": True})
check(response.status_code == 200 and "某人" in client.get("/mail/").get_data(as_text=True), "恢復預設後寄件者回來")

bad = dict(mail_tool.FILTER_DEFAULT)
bad["days"] = 999
check(client.post("/mail/filters", json=bad).status_code == 400, "天數 999 回應 400")
bad = dict(mail_tool.FILTER_DEFAULT)
bad["noise"] = "不是陣列"
check(client.post("/mail/filters", json=bad).status_code == 400, "清單不是陣列回應 400")
check(client.post("/mail/filters", data="not json", content_type="text/plain").status_code == 400, "非 JSON 回應 400")

response = client.get("/")
check(response.status_code == 200 and "議題討論串" in response.get_data(as_text=True), "首頁顯示議題討論串")

for path in ("/mail/", "/todo/", "/promises/", "/waiting/", "/invites/", "/calendar/", "/attach/", "/weekly/", "/notes/"):
    check(client.get(path).status_code == 200, f"其他頁面 {path} 回應 200")

# 快取驗收：第一輪填入快取，第二輪完全不碰 Body。
import cache
cache.clear()
for item in inbox + sent:
    item.body_reads = 0
for path in ("/", "/mail/", "/threads/"):
    check(client.get(path).status_code == 200, f"快取第一輪 {path} 回應 200")
first_reads = sum(item.body_reads for item in inbox + sent)
for path in ("/", "/mail/", "/threads/"):
    check(client.get(path).status_code == 200, f"快取第二輪 {path} 回應 200")
check(sum(item.body_reads for item in inbox + sent) == first_reads, "第二輪三頁的 Body 讀取次數增加 0")

target = inbox[-1]
before = sum(item.body_reads for item in inbox + sent)
target.LastModificationTime = now + timedelta(seconds=1)
check(client.get("/mail/").status_code == 200, "修改時間後待處理信件回應 200")
check(sum(item.body_reads for item in inbox + sent) == before + 1, "只有修改時間改變的信多讀 1 次 Body")

mail_text = client.get("/mail/?show_low=1").get_data(as_text=True)
check("引用裡的字" not in mail_text, "待處理判斷理由不含原始郵件引用文字")

check(client.post("/mail/clear-cache").status_code == 200, "清除本機快取 POST 回應 200")
before = sum(item.body_reads for item in inbox + sent)
client.get("/mail/")
check(sum(item.body_reads for item in inbox + sent) > before, "清除快取後 Body 會被重讀")

# ---------- 第二批補件 ----------
import re
import shutil
import subprocess

PAGES = ("/", "/mail/", "/promises/", "/waiting/", "/threads/", "/todo/", "/todo/?view=board", "/calendar/", "/invites/")
SCRIPT_RE = re.compile(r"<script[^>]*>(.*?)</script>", re.S | re.I)
NODE = shutil.which("node")


def node_ok(js):
    path = os.path.join(tmp.name, "check.js")
    with open(path, "w", encoding="utf-8") as f:
        f.write(js)
    p = subprocess.run([NODE, "--check", path], capture_output=True, text=True, encoding="utf-8", errors="replace")
    return p.returncode == 0, p.stderr.strip()[:300]


if NODE is None:
    print("略過：本機沒有 node")
else:
    bad_js = "document.querySelectorAll('.todo-col').forEach(c=>{c.ondrop=e=>move(1)})function filterTodos(){}"
    check(not node_ok(bad_js)[0], "腳本語法檢查會抓到少分號的反例")
    check(node_ok("function filterTodos(){}")[0], "腳本語法檢查放行正確寫法")
for path in PAGES:
    text = client.get(path).get_data(as_text=True)
    check("\\'" not in text, f"{path} 回應裡找不到反斜線單引號")
    if NODE is None:
        continue
    scripts = SCRIPT_RE.findall(text)
    errs = [e for e in (node_ok(s) for s in scripts) if not e[0]]
    check(not errs, f"{path} 共 {len(scripts)} 段腳本通過 node --check" + (f"：{errs[0][1]}" if errs else ""))

tomorrow = (now + timedelta(days=1)).date()
mail_text = client.get("/mail/?show_low=1").get_data(as_text=True)
row = re.search(r'<tr id="row-DD01".*?</tr>', mail_text, re.S)
check(row is not None and tomorrow.strftime("%Y/%m/%d") in row.group(0), "明天到期的信期限欄有日期")
home = client.get("/").get_data(as_text=True)
check("今天／明天到期" in home and 'href="/mail/#row-DD01"' in home, "首頁到期條連到 /mail/#row-DD01")
row = re.search(r'<tr id="row-DD02".*?</tr>', mail_text, re.S)
check(row is not None and "已逾期" in row.group(0), "期限已過的信標「已逾期」")

import todo_tool
r = client.post("/todo/add", json={"source": "信件", "entry_id": "DD01", "title": "請在 12/30 前交報告"})
saved = [t for t in todo_tool.todos() if t["title"] == "請在 12/30 前交報告"]
check(r.status_code == 200 and saved and saved[-1]["due"].endswith("-12-30") and saved[-1]["entry_id"] == "DD01",
      "選段轉待辦不帶 due 時後端算出 12/30 且 entry_id 正確")
todo_page = client.get("/todo/").get_data(as_text=True)
check("act(m,'open','DD01')" in todo_page, "待辦頁有開回原信的按鈕")
common_js = client.get("/mail/").get_data(as_text=True)
check("selectionEntryId" in common_js and "selectionToTodo" in common_js, "選段腳本帶信件編號並由 Alt+T 直接建待辦")

threads_text = client.get("/threads/?view=list").get_data(as_text=True)
check('id="row-DD01"' in threads_text and 'data-id="DD01"' in threads_text, "討論串展開的信有 row- 錨點")
m = re.search(r'id="row-DD01".*?</button>', threads_text, re.S)
check(m is not None and "期限：" + tomorrow.strftime("%Y/%m/%d") in m.group(0), "討論串展開的信有期限欄")
m = re.search(r'<div class="message err" id="row-DD02".*?</button>', threads_text, re.S)
check(m is not None and "已逾期" in m.group(0), "討論串逾期的信標紅並寫已逾期")

common.CACHE_FILE = tmp.name  # 已存在的資料夾不能當 sqlite 檔案。
for path in ("/", "/mail/", "/threads/"):
    check(client.get(path).status_code == 200, f"快取路徑不可寫時 {path} 仍回應 200")

tmp.cleanup()
print(f"總計 {len(failures)} 項失敗" if failures else "全部通過")
raise SystemExit(1 if failures else 0)
