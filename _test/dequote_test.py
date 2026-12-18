# -*- coding: utf-8 -*-
"""去引用、去簽名檔的規則範例。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from common import newest_part

CASES = [
    ("Outlook 中文", "請確認新版\n寄件者：甲\n舊內容", "請確認新版"),
    ("Outlook 英文", "Please confirm\nFrom: A\nOld", "Please confirm"),
    ("原始郵件短線", "新內容\n-----原始郵件-----\n舊內容", "新內容"),
    ("Original Message", "New\n-----Original Message-----\nOld", "New"),
    ("原始郵件長線", "新內容\n———— 原始郵件 ————\n舊內容", "新內容"),
    ("Gmail 單行", "Okay\nOn Tue, A wrote:\nOld", "Okay"),
    ("Gmail 跨行", "Okay\nOn Tue, A\nwrote:\nOld", "Okay"),
    ("中文寫道", "收到\n於 12 月 1 日甲 寫道：\n舊內容", "收到"),
    ("中文在寫道", "好\n甲 在 12 月 1 日 寫道:\n舊內容", "好"),
    ("大於號引用", "我的回答\n> 第一行\n> 第二行\n> 第三行", "我的回答"),
    ("Outlook 分隔線", "新內容\n====================\nFrom: A\nOld", "新內容"),
    ("iPhone 簽名", "晚點回覆\nSent from my iPhone", "晚點回覆"),
    ("中文版 iPhone", "已處理\n從我的 iPhone 傳送", "已處理"),
    ("雙短線簽名", "正文\n-- \n王小明\n分機 123\n台北市某路 1 號", "正文"),
    ("問候與地址", "請查收\nBest regards\nAmy\nExt. 168\n1 Main Street", "請查收"),
    ("問候帶逗號", "請查收附件\nBest regards,\nAmy\nExt. 168", "請查收附件"),
    ("Thanks 帶逗號", "明天前給我\nThanks,\nBob", "明天前給我"),
    ("只有 Thanks 一行", "Thanks!", "Thanks!"),
    ("短句謝謝", "謝謝", "謝謝"),
    ("短句收到", "收到", "收到"),
    ("短句 OK", "OK", "OK"),
    ("整封引用仍非空", "-----原始郵件-----\nFrom: A\nOld", "-----原始郵件-----"),
]

failed = []
for name, source, expected in CASES:
    actual = newest_part(source)
    print(f"{'通過' if actual == expected else '失敗'}：{name}｜{source!r} → {actual!r}（期待 {expected!r}）")
    if actual != expected:
        failed.append(name)
print(f"總計 {len(failed)} 項失敗" if failed else f"全部通過（{len(CASES)} 項）")
raise SystemExit(1 if failed else 0)
