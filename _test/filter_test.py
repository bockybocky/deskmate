# 用假的信件物件驗「收件者只有我、副本不管、主旨沒有［］」的篩選
import sys
from datetime import datetime
sys.path.insert(0, sys.argv[1]); sys.path.insert(0, sys.argv[1] + r"\lib")
import mail_tool as M


class O:
    def __init__(self, **k): self.__dict__.update(k)


class Coll:
    def __init__(self, xs): self.xs = xs; self.Count = len(xs)
    def Item(self, i): return self.xs[i - 1]
    def __iter__(self): return iter(self.xs)
    def Sort(self, *a): pass


def person(addr, typ): return O(Type=typ, AddressEntry=O(Type="SMTP", Address=addr))


def mail(subj, rcpts): return O(Class=43, ReceivedTime=datetime.now(), Recipients=Coll(rcpts),
                                FlagStatus=0, UnRead=True, Subject=subj, Body="請確認", SenderName="甲",
                                EntryID=subj.encode().hex(), PropertyAccessor=O(GetProperty=lambda p: 0))


ME, A, B = "me@x", "a@x", "b@x"
cases = [
    ("只給我", [person(ME, 1)], True),
    ("給我＋副本兩人", [person(ME, 1), person(A, 2), person(B, 2)], True),
    ("給我和別人", [person(ME, 1), person(A, 1)], False),
    ("我只是副本", [person(A, 1), person(ME, 2)], False),
    ("［公告］給我", [person(ME, 1)], False),
    ("[系統]給我", [person(ME, 1)], False),
]
items = Coll([mail(s, r) for s, r, _ in cases])
ns = O(CurrentUser=O(AddressEntry=O(Type="SMTP", Address=ME)),
       GetDefaultFolder=lambda n: O(Items=items))
from contextlib import contextmanager
M.outlook = contextmanager(lambda: (yield ns))
got = {r["subject"] for r in M.list_mail(30, False)}
bad = 0
for s, _, want in cases:
    ok = (s in got) == want
    bad += not ok
    print("通過" if ok else "失敗", s, "應列出" if want else "不應列出")
print("全部通過" if not bad else f"{bad} 項失敗")
sys.exit(bad)
