# -*- coding: utf-8 -*-
import re, uuid
from datetime import date, datetime, timedelta
from flask import Blueprint, current_app, jsonify, render_template_string, request
from common import ACT_JS, data_get, data_set, open_item

bp=Blueprint('todo',__name__); STATES=('待做','進行中','完成'); SOURCES=('信件','會議','自建')
def todos():
    out=[]
    for raw in data_get('todos',[]):
        t=dict(raw); t.setdefault('source','信件' if t.get('entry_id') else '自建'); t.setdefault('status','完成' if t.get('done') else '待做'); t['done']=t.get('status')=='完成' or bool(t.get('done'))
        if t['done']: t['status']='完成'
        out.append(t)
    return out
def remind_at(due,tm):
    if not due:return ''
    d=datetime.fromisoformat(due)
    if tm:
        h,m=map(int,tm.split(':')[:2]); return (d.replace(hour=h,minute=m)-timedelta(minutes=30)).isoformat(timespec='minutes')
    return d.replace(hour=18,minute=0).isoformat(timespec='minutes')
def parse_due(text):
    text=(text or '').strip()
    if not text:return ''
    m=re.fullmatch(r'(?:(\d{4})[/-])?(\d{1,2})[/-](\d{1,2})',text)
    if not m:raise ValueError('看不懂這個日期，請寫成 12/20')
    today=date.today(); y=int(m.group(1)) if m.group(1) else today.year; d=date(y,int(m.group(2)),int(m.group(3)))
    if not m.group(1) and (today-d).days>180:d=d.replace(year=y+1)
    return d.isoformat()
def status(t):
    if t.get('done') or not t.get('due'):return ''
    d=date.fromisoformat(t['due']);return 'overdue' if d<date.today() else 'today' if d==date.today() else ''

PAGE=r'''<style>.todo-board{display:grid;grid-template-columns:repeat(3,1fr);gap:12px}.todo-col{background:#eef1f5;border-radius:8px;padding:10px;min-height:120px}.todo-card{background:#fff;border-radius:6px;padding:10px;margin:8px 0;box-shadow:0 1px 2px #0002}.todo-card[draggable=true]{cursor:grab}@media(max-width:390px){.todo-board{grid-template-columns:1fr}.todo-form{display:grid;gap:6px}.todo-form input{width:100%;box-sizing:border-box}}</style>
<div class="card todo-form"><input id="title" type="text" placeholder="要做什麼"><input id="due" type="date"><input id="time" type="time"><button onclick="add()">加入</button></div>
<div class="card"><button onclick="setView('list')">清單</button> <button onclick="setView('board')">看板</button> <button onclick="enableNotifications()">開啟桌面通知</button><span id="notifyMsg" class="why"></span><div style="margin-top:10px">來源 <select id="sourceFilter" onchange="filterTodos()"><option>全部</option>{% for s in sources %}<option>{{s}}</option>{% endfor %}</select>　期限 <select id="dueFilter" onchange="filterTodos()"><option>全部</option><option>逾期</option><option>今天</option><option>這週</option><option>沒期限</option></select> <button onclick="saveFilters()">存成預設</button></div></div>
{% macro card(t) %}<article class="todo-card" draggable="true" data-id="{{t.id}}" data-source="{{t.source}}" data-due="{{ '逾期' if t.st=='overdue' else '今天' if t.st=='today' else '沒期限' if not t.due else '這週' }}" ondragstart="dragStart(event)"><b>{{t.title}}</b><div class="why">{{t.source}}　{{t.due or '無期限'}}{% if t.time %} {{t.time}}{% endif %}</div>{% if t.entry_id %}<button onclick="act(m,'open','{{t.entry_id}}')">開信</button>{% endif %}<button onclick="move('{{t.id}}','進行中')">進行中</button><button onclick="move('{{t.id}}','完成')">完成</button></article>{% endmacro %}
{% if view=='list' %}{% for source,items in groups.items() %}<div class="card todo-group"><h3>{{source}}（{{items|length}}）</h3>{% for t in items %}{{card(t)}}{% else %}<p class="why">沒有待辦</p>{% endfor %}</div>{% endfor %}{% else %}<div class="todo-board">{% for st in states %}<section class="todo-col" data-status="{{st}}"><h3>{{st}}</h3>{% for t in board[st] %}{{card(t)}}{% endfor %}</section>{% endfor %}</div>{% endif %}
<script>const u='{{url_for("todo.action")}}',m='{{url_for("todo.open_mail")}}';function setView(v){localStorage.setItem('todoView',v);location.href='?view='+v}async function add(){const title=document.getElementById('title').value.trim();if(!title)return;const r=await fetch('{{url_for("todo.add")}}',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({title:title,due:due.value,time:time.value})});const j=await r.json();if(!j.ok){alert(j.error);return}location.reload()}async function move(id,s){const r=await fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id:id,kind:'status',status:s})});if(r.ok)location.reload();else alert('移動失敗')}function dragStart(e){e.dataTransfer.setData('text/plain',e.currentTarget.dataset.id)}document.querySelectorAll('.todo-col').forEach(c=>{c.ondragover=e=>e.preventDefault();c.ondrop=e=>move(e.dataTransfer.getData('text/plain'),c.dataset.status)});function filterTodos(){const s=sourceFilter.value,d=dueFilter.value;document.querySelectorAll('.todo-card').forEach(x=>x.style.display=(s==='全部'||x.dataset.source===s)&&(d==='全部'||x.dataset.due===d)?'':'none')}async function saveFilters(){await fetch('{{url_for("todo.filters")}}',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({source:sourceFilter.value,due:dueFilter.value})})}async function enableNotifications(){if(window.Notification){const p=await Notification.requestPermission();notifyMsg.textContent=p==='granted'?'已開啟':'未授權'}else notifyMsg.textContent='此瀏覽器不支援'}</script>'''

@bp.route('/')
def index():
    view=request.args.get('view') or 'list'; view=view if view in ('list','board') else 'list'; items=[dict(t,st=status(t)) for t in todos()]; rank={'overdue':0,'today':1,'':2}; items.sort(key=lambda t:(rank[t['st']],t.get('due') or '9999',t.get('created',''))); op=[t for t in items if not t.get('done')]
    groups={s:[t for t in op if t['source']==s] for s in SOURCES}; board={s:[t for t in items if t.get('status')==s][:20 if s=='完成' else None] for s in STATES}; body=render_template_string(PAGE,view=view,groups=groups,board=board,states=STATES,sources=SOURCES); return current_app.config['PAGE']('我的待辦',body+ACT_JS,'/todo')
@bp.post('/add')
def add():
    if not request.is_json:return jsonify(ok=False,error='格式不對'),400
    d=request.get_json(silent=True) or {}; title=str(d.get('title','')).strip()[:300]
    if not title:return jsonify(ok=False,error='沒有寫要做什麼'),400
    try:due=parse_due(d.get('due'))
    except ValueError as e:return jsonify(ok=False,error=str(e)),400
    eid=str(d.get('entry_id') or ''); tm=str(d.get('time') or '')
    if eid and not re.fullmatch(r'[0-9A-Fa-f]+',eid):return jsonify(ok=False,error='信件編號不對'),400
    if tm and not re.fullmatch(r'\d{2}:\d{2}',tm):return jsonify(ok=False,error='時間格式不對'),400
    source=str(d.get('source') or ('信件' if eid else '自建'))
    if source not in SOURCES:return jsonify(ok=False,error='來源不對'),400
    if source=='信件' and not due:
        # 選段轉待辦：沒帶期限時，用信的時間當基準對標題跑 find_deadline
        from deadline import find_deadline
        base=datetime.now()
        if eid:
            try:
                from common import naive, outlook
                with outlook() as ns:
                    it=ns.GetItemFromID(eid); base=naive(getattr(it,'ReceivedTime',None) or it.SentOn)
            except Exception:
                base=datetime.now()
        f=find_deadline(title,base)
        if f:
            due=f['date'].isoformat()
            if f.get('time') and not tm:tm=f['time'].strftime('%H:%M')
    x=dict(id=uuid.uuid4().hex,title=title,due=due,time=tm,entry_id=eid,done=False,status='待做',source=source,remind_at=remind_at(due,tm),reminded=False,created=datetime.now().isoformat(timespec='minutes')); data_set('todos',todos()+[x]); return jsonify(ok=True,due=due,time=tm)
@bp.post('/action')
def action():
    if not request.is_json:return jsonify(ok=False,error='格式不對'),400
    d=request.get_json(silent=True) or {}; items=todos(); target=next((t for t in items if t['id']==str(d.get('id'))),None)
    if not target:return jsonify(ok=False,error='找不到這件待辦'),404
    if d.get('kind')=='status':
        if d.get('status') not in STATES:return jsonify(ok=False,error='狀態不對'),400
        target['status']=d['status'];target['done']=d['status']=='完成'
    elif d.get('kind')=='done':target['status']='完成';target['done']=True
    elif d.get('kind')=='delete':items=[t for t in items if t['id']!=target['id']]
    else:return jsonify(ok=False,error='不認得的動作'),400
    data_set('todos',items);return jsonify(ok=True)
@bp.post('/filters')
def filters():
    d=request.get_json(silent=True) if request.is_json else None
    if not isinstance(d,dict) or d.get('source') not in ('全部',)+SOURCES or d.get('due') not in ('全部','逾期','今天','這週','沒期限'):return jsonify(ok=False,error='篩選條件不對'),400
    data_set('todo_filters',d);return jsonify(ok=True)
@bp.get('/due')
def due():
    now=datetime.now();return jsonify(items=[t for t in todos() if not t.get('done') and t.get('remind_at') and not t.get('reminded') and datetime.fromisoformat(t['remind_at'])<=now])
@bp.post('/remind')
def remind():
    d=request.get_json(silent=True) or {};items=todos()
    for t in items:
        if t['id']==str(d.get('id')):
            if d.get('kind')=='ack':t['reminded']=True
            elif d.get('kind')=='snooze':t['remind_at']=(datetime.now()+timedelta(minutes=10)).isoformat(timespec='minutes')
            else:return jsonify(ok=False,error='動作不對'),400
            data_set('todos',items);return jsonify(ok=True)
    return jsonify(ok=False,error='找不到這件待辦'),404
@bp.post('/open')
def open_mail():
    from common import read_action,run_action
    kind,eid,err=read_action()
    if err:return err
    return run_action(open_item,eid)
def summary():
    x=[t for t in todos() if not t.get('done')];o=sum(status(t)=='overdue' for t in x);d=sum(status(t)=='today' for t in x);return o+d,f'逾期 {o}、今天到期 {d}、全部 {len(x)} 件'
summary.alert=lambda:any(status(t)=='overdue' for t in todos() if not t.get('done'));bp.summary=summary
