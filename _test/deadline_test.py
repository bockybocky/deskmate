# -*- coding: utf-8 -*-
import os,sys
from datetime import datetime
sys.path.insert(0,os.path.dirname(os.path.dirname(__file__)))
from deadline import find_deadline
B=datetime(2026,12,16,9)
CASES=[
('明天前回覆',1,0),('今天截止',0,0),('後天以前',2,0),('請週五前回覆',2,0),('下週一前',5,0),
('這週內完成',2,0),('12/20 前',4,0),('2026/12/20 due',4,0),('12月20日以前',4,0),
('tomorrow please',1,0),('today EOD',0,0),('by Friday',2,0),('by 12/20',4,0),('next Monday',5,0),
('下午3點前完成',0,15),('明天早上10點半前',1,10),('due 15:00 today',0,15),('by 3pm tomorrow',1,15),
('月底前結案',15,0),('本月底截止',15,0),('單純12/20開會紀錄',None,None),('日期12/20如附件',None,None),
('請確認',None,None),('EOD',0,0),('deadline Friday',2,0),('請禮拜四之前',1,0),('請星期日回覆',4,0),
('下禮拜一交付',5,0),('請本週五前',2,0),('by 2027/01/05',20,0),
# 不合理的日期不可讓整頁壞掉（v1.6.1：15/3 曾報 month must be in 1..12）
('請於 15/3 前回覆',None,None),('料號 26-15 請確認',None,None),('請於 2/30 前回覆',None,None),
]
bad=[]
for s,dd,hh in CASES:
 r=find_deadline(s,B); ok=(r is None if dd is None else (r['date']-B.date()).days==dd and (r['time'] is None or r['time'].hour==hh))
 print(('通過' if ok else '失敗')+f'：{s}｜{r}')
 if not ok: bad.append(s)
print(f'總計 {len(bad)} 項失敗' if bad else f'全部通過（{len(CASES)} 項）')
raise SystemExit(bool(bad))
