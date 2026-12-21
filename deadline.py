# -*- coding: utf-8 -*-
"""以郵件時間為基準的規則式期限解析。"""
import re
from datetime import date, datetime, timedelta

WEEK = {'一':0,'二':1,'三':2,'四':3,'五':4,'六':5,'日':6,'天':6,
        'mon':0,'tue':1,'wed':2,'thu':3,'fri':4,'sat':5,'sun':6}
_DATE = re.compile(r'(今天|明天|後天|today|tomorrow|eod|月底|本月底|這週內|本週內|'
                   r'(?:這|本|下)?(?:週|星期|禮拜)[一二三四五六日天]|'
                   r'(?:next\s+)?(?:mon|tue|wed|thu|fri|sat|sun)day?|'
                   r'\d{1,4}[/-]\d{1,2}(?:[/-]\d{1,2})?|\d{1,2}月\d{1,2}日)', re.I)
_TIME = re.compile(r'(上午|早上|下午|晚上)\s*(\d{1,2})(?::(\d{2}))?\s*(?:點|時)?\s*(半)?|\b(\d{1,2}:\d{2}|\d{1,2}\s*(?:am|pm))\b', re.I)
_NEAR = re.compile(r'(前|之前|以前|截止|到期|due|by|deadline|期限|eod|這週內|本週內)', re.I)

def _day(token, base):
    b = base.date() if isinstance(base, datetime) else base
    low = token.lower()
    if low in ('今天','today','eod'): return b
    if low in ('明天','tomorrow'): return b + timedelta(days=1)
    if low == '後天': return b + timedelta(days=2)
    if '月底' in token:
        n = (b.replace(day=28)+timedelta(days=4)).replace(day=1)-timedelta(days=1)
        return n
    if '週內' in token: return b + timedelta(days=(4-b.weekday()) % 7)
    if '週' in token or '星期' in token or '禮拜' in token or re.match(r'(?:next\s+)?\w+day?', low):
        m = re.search(r'[一二三四五六日天]|(mon|tue|wed|thu|fri|sat|sun)', token, re.I)
        if not m: return None
        key=m.group(0).lower(); wd = WEEK.get(key, WEEK.get(key[:3]))
        delta = (wd-b.weekday()) % 7
        if ('下' in token or low.startswith('next')) and delta == 0: delta = 7
        return b + timedelta(days=delta)
    m = re.search(r'(?:(\d{4})[/-])?(\d{1,2})[/-](\d{1,2})', token)
    if not m: m = re.search(r'(\d{1,2})月(\d{1,2})日', token)
    if not m: return None
    if len(m.groups()) == 3: y,mo,da = m.groups()
    else: y,mo,da = None,m.group(1),m.group(2)
    omitted = not y; y = int(y) if y else b.year; d = date(y,int(mo),int(da))
    if omitted and d < b-timedelta(days=180): d=d.replace(year=y+1)
    return d

def find_deadline(text, base):
    # 信裡的「15/3」「26-15」等數字會被當成 15 月、26 月；不合理的日期一律當作沒有期限，不讓整頁壞掉
    try:
        return _find_deadline(text, base)
    except ValueError:
        return None

def _find_deadline(text, base):
    text = text or ''; b = base if isinstance(base, datetime) else datetime.combine(base, datetime.min.time())
    candidates=[]
    for m in _DATE.finditer(text):
        start,end=m.span(); sentence=text[max(0,text.rfind('。',0,start)+1):text.find('。',end) if text.find('。',end)>=0 else len(text)]
        before=text[max(0,start-40):start]; after=text[end:min(len(text),end+40)]
        if not (_NEAR.search(m.group(0)+before+after) or re.search(r'(請|麻煩|請於|please|confirm|回覆|provide|給我|完成|交付|^\s*(?:next|tomorrow|today))', sentence, re.I)):
            continue
        try:
            d=_day(m.group(0),b)
        except ValueError:   # 這串數字不是合理日期（例如 15 月），只略過這一個，繼續找別的
            continue
        if not d: continue
        around=text[max(0,start-30):min(len(text),end+30)]
        tm=None; tmatches=list(_TIME.finditer(around))
        if tmatches:
            x=tmatches[-1]; raw=x.group(0); ap=(x.group(1) or '').lower()
            if x.group(2): hh=int(x.group(2)); mm=int(x.group(3) or (30 if x.group(4) else 0))
            else:
                z=re.search(r'(\d{1,2})(?::(\d{2}))?\s*(am|pm)', raw, re.I)
                if not z: z=re.search(r'(\d{1,2}):(\d{2})', raw)
                hh=int(z.group(1)); mm=int(z.group(2) or 0); ap=(z.group(3) or '').lower() if z.lastindex and z.lastindex>=3 else ''
            if ap in ('下午','晚上','pm') and hh<12: hh+=12
            if ap in ('上午','早上','am') and hh==12: hh=0
            try:
                tm=datetime.combine(d, datetime.min.time()).replace(hour=hh,minute=mm).time()
            except ValueError:   # 例如 35:00 不是合理時間，日期照留、時間不填
                tm=None
        candidates.append((d,tm,m.group(0)))
    if not candidates and (_NEAR.search(text) or re.search(r'(請|麻煩|please|confirm|回覆|完成)', text, re.I)):
        tmatches=list(_TIME.finditer(text))
        if tmatches:
            x=tmatches[-1]; raw=x.group(0); ap=(x.group(1) or '').lower()
            if x.group(2): hh=int(x.group(2)); mm=int(x.group(3) or (30 if x.group(4) else 0))
            else:
                z=re.search(r'(\d{1,2})(?::(\d{2}))?\s*(am|pm)', raw, re.I) or re.search(r'(\d{1,2}):(\d{2})', raw)
                hh=int(z.group(1)); mm=int(z.group(2) or 0); ap=(z.group(3) or '').lower() if z.lastindex and z.lastindex>=3 else ''
            if ap in ('下午','晚上','pm') and hh<12: hh+=12
            if ap in ('上午','早上','am') and hh==12: hh=0
            return {'date':b.date(),'time':datetime.min.time().replace(hour=hh,minute=mm),'text':raw}
    if not candidates: return None
    d,t,raw=min(candidates,key=lambda x:(x[0], x[1] or datetime.min.time()))
    return {'date':d,'time':t,'text':raw}
