# -*- coding: utf-8 -*-
"""Deskmate v1.5 議題地圖端對端與單元測試（不連 Outlook）。"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from contextlib import contextmanager
from datetime import date, datetime, timedelta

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

    @property
    def Body(self):
        return self._body


class Items:
    def __init__(self, values=()):
        self.values = list(values)

    def __iter__(self):
        return iter(self.values)

    def Sort(self, field, descending=True):
        name = field.strip("[]")
        self.values.sort(key=lambda x: getattr(x, name, datetime.min), reverse=bool(descending))


class Recipients(Items):
    @property
    def Count(self):
        return len(self.values)

    def Item(self, index):
        return self.values[index - 1]


def msg(eid, subject, body, sender, cid, received=None, sent=None, sender_addr=""):
    now = received or sent
    return Message(
        body,
        Class=43,
        ReceivedTime=received or now,
        SentOn=sent or now,
        Subject=subject,
        SenderName=sender,
        SenderEmailAddress=sender_addr,
        To="me@example.test",
        EntryID=eid,
        ConversationID=cid,
        LastModificationTime=now,
        Recipients=Recipients([O(Type=1, AddressEntry=O(Type="SMTP", Address="me@example.test"))]),
        FlagStatus=0,
        UnRead=True,
        PropertyAccessor=O(GetProperty=lambda _n: 0),
        Attachments=Items(),
    )


# 固定基準時間在 2026-12 內
BASE = datetime(2026, 12, 18, 10, 0)
inbox = [
    msg("M1", "RE: JESD337 第二版投票", "您好，\nDDR6 第二版投票將於本週進行，請於 2027/01/15 前提案。", "王小明", "cid-1",
        received=BASE - timedelta(days=2), sender_addr="wang@jedec.org"),
    msg("M2", "FW: JESD337 提案", "Hi All,\n這是 DDR6 首次討論紀錄，請參閱。", "李小華", "cid-2",
        received=BASE - timedelta(days=5), sender_addr="li@jedec.org"),
    msg("M3", "RE: JESD337 進度", "您好\n" + ("這是一段超過八十字的普通進度說明文字" * 6), "陳大文", "cid-3",
        received=BASE - timedelta(days=1), sender_addr="chen@jedec.org"),
    msg("M4", "RE: 午餐", "中午去吃牛肉麵嗎？", "張三", "cid-4",
        received=BASE - timedelta(days=1), sender_addr="chang@company.local"),
    msg("M5", "MO-371B 規格確認", "您好，\n附件為 SOCAMM2 最新測試報告，請於 2026/12/01 前確認。", "林美玉", "cid-5",
        received=BASE - timedelta(days=10), sender_addr="lin@vendor.com"),
]
sent = [
    msg("S1", "RE: JESD337 補充", "已收到，謝謝。", "我", "cid-1", sent=BASE - timedelta(days=1)),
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
import issues_tool

issues_tool.outlook = fake_outlook
client = app.app.test_client()
failures = []


def check(cond, label):
    print(("通過" if cond else "失敗") + "：" + label)
    if not cond:
        failures.append(label)


# 1. 案號歸組 vs 去前綴主旨
issues_map = {r["key"]: r for r in issues_tool.collect(days=90, today=BASE.date())}
check("JESD337" in issues_map and issues_map["JESD337"]["count"] == 4,
      "不同 ConversationID 的 JESD337 信件歸成同一議題（共 4 封）")
check("午餐" in issues_map and issues_map["午餐"]["count"] == 1,
      "無案號「RE: 午餐」去掉 RE: 後自成議題「午餐」")

# 2. 自訂規則優先於案號規則
r_rule = client.post("/issues/rules", json={"op": "add", "match": "SOCAMM2", "issue": "記憶體模組"})
check(r_rule.status_code == 200, "新增自訂歸組規則回應 200")
issues_map = {r["key"]: r for r in issues_tool.collect(days=90, today=BASE.date())}
check("記憶體模組" in issues_map and "MO-371B" not in issues_map,
      "自訂規則（內文含 SOCAMM2 → 記憶體模組）優先於案號規則 MO-371B")

# 3. 大事件標記（投票、首次標記；不含的不標）
jesd = issues_map["JESD337"]
m_by_id = {m["id"]: m for m in jesd["messages"]}
check(m_by_id["M1"]["is_big"] and "投票" in m_by_id["M1"]["events"], "含「投票」的信標為大事件")
check(m_by_id["M2"]["is_big"] and "首次" in m_by_id["M2"]["events"], "含「首次」的信標為大事件")
lunch_m = issues_map["午餐"]["messages"][0]
check(not m_by_id["M3"]["is_big"] and not lunch_m["is_big"], "不含大事件字眼的信不標大事件")

# 4. 下一關（未來日期算、過去日期不算）
check(jesd["next_gate"] is not None and jesd["next_gate"]["date_str"] == "2027-01-15",
      "議題卡下一關抓到未來日期 2027-01-15")
mem = issues_map["記憶體模組"]
check(mem["next_gate"] is None, "過去的日期 2026-12-01 不算下一關")

# 5. 「發生什麼事」略過「您好」問候行、最多 80 字
check(not m_by_id["M1"]["what"].startswith("您好") and "DDR6" in m_by_id["M1"]["what"],
      "發生什麼事略過「您好」問候行")
check(len(m_by_id["M3"]["what"]) <= 80, "發生什麼事最多 80 字")

# 6. 名詞庫（DDR6 無說明 → 顯示「尚無中文說明」與相關議題數；點名詞後清單只剩相關議題）
r_term = client.post("/issues/terms/save", json={"op": "set", "name": "DDR6", "desc": ""})
check(r_term.status_code == 200, "新增名詞 DDR6 回應 200")
terms_html = client.get("/issues/terms").get_data(as_text=True)
check("DDR6" in terms_html and "尚無中文說明" in terms_html and "相關議題 1 件" in terms_html,
      "名詞庫顯示 DDR6、尚無中文說明與相關議題 1 件")
filtered_html = client.get("/issues/?term=DDR6").get_data(as_text=True)
check("JESD337" in filtered_html and "午餐" not in filtered_html and "共 1 件" in filtered_html,
      "點名詞 DDR6 後議題清單只剩相關議題")

# 7. 等級／狀態／追蹤、上下移排序寫入 deskmate_data.json，重讀後還在
check(client.post("/issues/meta", json={"key": "JESD337", "level": 1, "status": "等別人", "tracked": True}).status_code == 200,
      "更新 JESD337 等級/狀態/追蹤回應 200")
check(client.post("/issues/meta", json={"key": "記憶體模組", "level": 2, "status": "進行中", "tracked": True}).status_code == 200,
      "更新記憶體模組為追蹤中回應 200")
check(client.post("/issues/order", json={"key": "記憶體模組", "dir": "up"}).status_code == 200,
      "專案時間軸上移排序回應 200")

with open(common.DATA_FILE, encoding="utf-8") as f:
    saved_json = json.load(f)
check(saved_json["issue_meta"]["JESD337"] == {"level": 1, "status": "等別人", "tracked": True},
      "deskmate_data.json 的 issue_meta 正確寫入")
check(saved_json["issue_order"][0] == "記憶體模組" and saved_json["issue_order"][1] == "JESD337",
      "deskmate_data.json 的 issue_order 排序正確寫入")
check("DDR6" in saved_json["issue_terms"] and saved_json["issue_rules"][0]["issue"] == "記憶體模組",
      "deskmate_data.json 的 issue_terms 與 issue_rules 正確寫入")

# 重讀後仍在
issues_reloaded = {r["key"]: r for r in issues_tool.collect(days=90, today=BASE.date())}
check(issues_reloaded["JESD337"]["level"] == 1 and issues_reloaded["JESD337"]["status"] == "等別人"
      and issues_reloaded["JESD337"]["tracked"] is True, "重讀後等級/狀態/追蹤仍在")

# 8. 複製成報告純文字含議題名、大事件、下一關三段
report_txt = issues_tool.build_report(issues_reloaded["JESD337"])
check("議題：JESD337" in report_txt and "大事件：" in report_txt and "下一關：2027-01-15" in report_txt,
      "build_report 純文字含議題名、大事件、下一關三段")
card_html = client.get("/issues/card?key=JESD337").get_data(as_text=True)
check("下一關：" in card_html and "2027-01-15" in card_html and "複製成報告" in card_html and "議題：JESD337" in card_html,
      "議題卡頁顯示下一關、複製按鈕與完整報告文字")

# 9. bp.summary 與 summary.alert
cnt, note = issues_tool.summary()
check(cnt == 2 and "個議題有下一關在 7 天內" in note, f"bp.summary 回傳追蹤中議題數=2 與說明（實得 {cnt}, {note}）")
check(issues_tool.summary.alert() is False, "無 7 天內下一關時 summary.alert() 為 False")
m6 = msg("M6", "URGENT-99 緊急投票", f"請於 {(datetime.now().date() + timedelta(days=2)).isoformat()} 前完成投票。",
         "急件人", "cid-6", received=datetime.now())
inbox.append(m6)
ns.folders[6].Items.values.append(m6)
cnt2, note2 = issues_tool.summary()
check(issues_tool.summary.alert() is True and "1 個議題有下一關在 7 天內" in note2,
      "有 7 天內下一關時 summary.alert() 為 True 且計數正確")

# 10. 所有新頁 200、首頁含議題地圖與 v1.5、手機單欄 CSS、node --check
home_html = client.get("/").get_data(as_text=True)
check("議題地圖" in home_html and "v" + app.VERSION in home_html, "首頁有「議題地圖」格與目前版本號")

NODE = shutil.which("node")
SCRIPT_RE = re.compile(r"<script[^>]*>(.*?)</script>", re.S | re.I)
for path in ("/issues/", "/issues/terms", "/issues/timeline", "/issues/card?key=JESD337"):
    resp = client.get(path)
    html = resp.get_data(as_text=True)
    check(resp.status_code == 200, f"{path} 回應 200")
    check("@media(max-width:800px)" in html, f"{path} 含手機版 800px 單欄 CSS")
    if NODE:
        errs = []
        for idx, js in enumerate(SCRIPT_RE.findall(html)):
            p_js = os.path.join(tmp.name, f"chk_{idx}.js")
            with open(p_js, "w", encoding="utf-8") as f:
                f.write(js)
            res = subprocess.run([NODE, "--check", p_js], capture_output=True, text=True, encoding="utf-8", errors="replace")
            if res.returncode != 0:
                errs.append(res.stderr.strip()[:200])
        check(not errs, f"{path} 腳本通過 node --check" + (f"：{errs[0]}" if errs else ""))

tl_html = client.get("/issues/timeline").get_data(as_text=True)
check("<svg" in tl_html and "✓ " in tl_html and "投票" in tl_html and "記憶體模組" in tl_html,
      "專案時間軸含內嵌 SVG、已發生字眼與追蹤中議題")

tmp.cleanup()
print(f"總計 {len(failures)} 項失敗" if failures else "全部通過")
raise SystemExit(1 if failures else 0)
