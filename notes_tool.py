# -*- coding: utf-8 -*-
# 便利貼：左邊六色便利貼本，點一下撕一張貼到右邊的牆上；直接在紙上打字，停手就自動存。
# 拖左上角的握把可以換位置。資料存在 app.py 旁邊的 deskmate_data.json（key 是 notes）。
import re
import uuid
from datetime import datetime

from flask import Blueprint, current_app, jsonify, render_template_string, request

from common import data_get, data_set

bp = Blueprint("notes", __name__)

# (代號, 名稱, 紙色, 字色較淡的那一層)
COLORS = [
    ("yellow", "黃色", "#fff1a1", "#6b5a12"),
    ("pink", "粉紅", "#ffd3dc", "#7a2f42"),
    ("green", "綠色", "#cfeec9", "#2f5a2a"),
    ("blue", "藍色", "#cfe4fb", "#24486e"),
    ("orange", "橘色", "#ffdcb9", "#7a4314"),
    ("purple", "紫色", "#e6dafb", "#4b3478"),
]
COLOR_KEYS = {c[0] for c in COLORS}
MAX_TEXT = 2000
MAX_NOTES = 300


def notes():
    return data_get("notes", [])


PAGE = """
<style>
 .nb{display:grid;grid-template-columns:200px 1fr;gap:28px;align-items:start}
 .dock{position:sticky;top:16px}
 .dock h3{margin:0 0 4px;font-size:15px}
 .dock p{margin:0 0 16px;font-size:12px;color:#5b6474}
 .pad{display:block;width:100%;text-align:left;border:0;border-radius:4px;margin:0 0 14px;padding:12px 14px 16px;
      font:inherit;font-size:14px;font-weight:bold;color:var(--ink);background:var(--paper);cursor:pointer;
      box-shadow:0 2px 0 -1px var(--edge),0 4px 0 -2px var(--edge),0 6px 0 -3px var(--edge),0 8px 10px -6px #0003;
      transition:transform .18s cubic-bezier(.2,.8,.2,1),box-shadow .18s}
 .pad:hover{transform:translateY(-2px) rotate(-1deg)}
 .pad:active{transform:translateY(1px)}
 .pad small{display:block;font-weight:normal;font-size:12px;margin-top:2px;opacity:.85}
 .wallhead{display:flex;justify-content:space-between;align-items:baseline;gap:12px;flex-wrap:wrap;margin:0 0 18px}
 .wallhead h2{margin:0;font-size:22px}
 .filters{display:flex;gap:6px;flex-wrap:wrap}
 .chip{border:1px solid #cfd5df;background:#fff;border-radius:14px;padding:3px 11px;font-size:12px;color:#374151}
 .chip i{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:5px;background:var(--paper);
         box-shadow:inset 0 0 0 1px #0003;vertical-align:-1px}
 .chip[aria-pressed=true]{background:#2b3a55;border-color:#2b3a55;color:#fff}
 .hint{font-size:12px;color:#5b6474;margin:-10px 0 16px}
 .wall{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:22px}
 .note{position:relative;background:var(--paper);color:#1f2328;border-radius:2px;min-height:190px;
       display:flex;flex-direction:column;transform:rotate(var(--tilt));
       box-shadow:0 1px 2px #0000002e,0 10px 16px -10px #00000040;
       transition:transform .2s cubic-bezier(.2,.8,.2,1),box-shadow .2s}
 .note:focus-within{transform:rotate(0) translateY(-2px);box-shadow:0 2px 4px #0000002e,0 18px 24px -14px #0000004d;z-index:2}
 .note.dragging{opacity:.4}
 .note.over{outline:2px dashed #2b3a55;outline-offset:4px}
 .note.fresh{animation:slap .42s cubic-bezier(.16,1,.3,1)}
 @keyframes slap{from{transform:translateY(-14px) rotate(calc(var(--tilt) - 6deg)) scale(1.06);
   box-shadow:0 24px 30px -12px #0000004d}}
 .bar{display:flex;align-items:center;gap:2px;padding:6px 6px 0 6px;min-height:30px}
 .grip{cursor:grab;border:0;background:none;padding:4px;color:var(--ink);opacity:.55;border-radius:3px;line-height:0}
 .grip:active{cursor:grabbing}
 .bar .sp{flex:1}
 .tools{display:flex;gap:4px;align-items:center;opacity:0;transition:opacity .15s}
 .note:hover .tools,.note:focus-within .tools{opacity:1}
 .sw{width:16px;height:16px;border-radius:50%;border:0;padding:0;background:var(--paper);
     box-shadow:inset 0 0 0 1px #0000004d;cursor:pointer}
 .sw[aria-pressed=true]{box-shadow:inset 0 0 0 1px #0000004d,0 0 0 2px #1f2328}
 .del{border:0;background:none;padding:4px;color:var(--ink);border-radius:3px;line-height:0;cursor:pointer;margin-left:4px}
 .del:hover,.grip:hover{background:#0000000f;opacity:1}
 .note textarea{flex:1;border:0;background:transparent;resize:none;font:inherit;font-size:15px;line-height:1.6;
       color:#1f2328;padding:4px 16px 8px;min-height:120px;caret-color:var(--ink);outline:none}
 .note textarea::placeholder{color:var(--ink);opacity:.6}
 .foot{display:flex;justify-content:space-between;padding:0 16px 10px;font-size:11px;color:var(--ink);
       font-variant-numeric:tabular-nums}
 .stars{display:flex;gap:0;margin-left:2px}
 .star{border:0;background:none;padding:2px 1px;font-size:15px;line-height:1;cursor:pointer;color:var(--ink);opacity:.28}
 .star.on{opacity:1;color:#b7791f}
 .star:hover{opacity:.8}
 .due{font-weight:bold}
 .due.late{color:#b42318}
 .sorts{display:flex;gap:6px;align-items:center;font-size:12px;color:#5b6474;margin:-8px 0 16px;flex-wrap:wrap}
 .manual-off .grip{visibility:hidden}
 .empty{grid-column:1/-1;border:2px dashed #cfd5df;border-radius:8px;padding:48px 24px;text-align:center;color:#5b6474}
 .nb button:focus-visible,.nb textarea:focus-visible{outline:2px solid #2b3a55;outline-offset:2px}
 .nb ::selection{background:#2b3a5533}
 @media (max-width:760px){
  .nb{grid-template-columns:1fr}
  .dock{position:static;display:grid;grid-template-columns:repeat(3,1fr);gap:10px}
  .dock h3,.dock p{grid-column:1/-1}
  .pad{margin:0}
  .wall{grid-template-columns:repeat(2,1fr);gap:14px}
  .note{min-height:150px}
  .note textarea{font-size:14px;padding:4px 12px 6px;min-height:90px}
 }
 @media (prefers-reduced-motion:reduce){.note,.pad{transition:none}.note.fresh{animation:none}}
</style>
<div class="nb">
 <aside class="dock">
  <h3>撕一張新的</h3>
  <p>點一個顏色，就貼一張到牆上</p>
  {% for key,name,paper,ink in colors %}
  <button class="pad" style="--paper:{{ paper }};--ink:{{ ink }};--edge:{{ paper }}" onclick="addNote('{{ key }}')">
   {{ name }}<small>{{ counts[key] }} 張</small></button>
  {% endfor %}
 </aside>
 <section>
  <div class="wallhead">
   <h2>便利貼牆　<span id="total" style="font-size:15px;font-weight:normal;color:#5b6474"></span></h2>
   <div class="filters" role="group" aria-label="只看某個顏色">
    <button class="chip" data-f="" aria-pressed="true">全部</button>
    {% for key,name,paper,ink in colors %}
    <button class="chip" data-f="{{ key }}" style="--paper:{{ paper }}" aria-pressed="false"><i></i>{{ name }}</button>
    {% endfor %}
   </div>
  </div>
  <p class="hint">直接在紙上打字，停手就自動存。內容裡寫日期（例如 12/20、2026/12/20、12月20日）就會抓出來排序。
   點星星標重要程度（最多三顆）。</p>
  <div class="sorts" role="group" aria-label="排列方式">排列：
   <button class="chip" data-s="date" aria-pressed="true">依日期</button>
   <button class="chip" data-s="stars" aria-pressed="false">依星號</button>
   <button class="chip" data-s="manual" aria-pressed="false">自己排（可拖曳）</button>
  </div>
  <div class="wall" id="wall"></div>
 </section>
</div>
<template id="tpl">
 <article class="note">
  <div class="bar">
   <button class="grip" title="拖這裡換位置" aria-label="拖曳換位置">
    <svg width="14" height="14" viewBox="0 0 14 14" fill="currentColor" aria-hidden="true">
     <circle cx="4" cy="3" r="1.3"/><circle cx="10" cy="3" r="1.3"/><circle cx="4" cy="7" r="1.3"/>
     <circle cx="10" cy="7" r="1.3"/><circle cx="4" cy="11" r="1.3"/><circle cx="10" cy="11" r="1.3"/></svg>
   </button>
   <span class="stars" role="group" aria-label="重要程度"></span>
   <span class="sp"></span>
   <span class="tools"></span>
   <button class="del" title="撕掉" aria-label="撕掉這張">
    <svg width="14" height="14" viewBox="0 0 14 14" fill="none" stroke="currentColor" stroke-width="1.6"
         stroke-linecap="round" aria-hidden="true"><path d="M3.5 3.5l7 7M10.5 3.5l-7 7"/></svg>
   </button>
  </div>
  <textarea maxlength="{{ max_text }}" placeholder="寫點什麼…" aria-label="便利貼內容"></textarea>
  <div class="foot"><span class="due"></span><span class="when"></span><span class="state"></span></div>
 </article>
</template>
<script>
const COLORS = {{ colors_js|tojson }};
let NOTES = {{ notes|tojson }};
let filter = '';
const wall = document.getElementById('wall');
const tpl = document.getElementById('tpl');

async function post(path, body){
  const res = await fetch('{{ url_for("notes.index") }}' + path, {method:'POST',
      headers:{'Content-Type':'application/json'}, body: JSON.stringify(body)});
  let j = {}; try { j = await res.json(); } catch(e) { j = {ok:false, error:res.status}; }
  if(!j.ok) throw new Error(j.error || '沒成功');
  return j;
}
function tilt(id){ let h = 0; for(const c of id) h = (h*31 + c.charCodeAt(0)) | 0; return ((Math.abs(h) % 7) - 3) * 0.45; }
function when(n){ const t = (n.updated || n.created || ''); return t ? t.slice(5,10).replace('-','/') + ' ' + t.slice(11,16) : ''; }
function paint(el, n){
  const c = COLORS[n.color] || COLORS.yellow;
  el.style.setProperty('--paper', c.paper); el.style.setProperty('--ink', c.ink);
  el.querySelectorAll('.sw').forEach(b => b.setAttribute('aria-pressed', b.dataset.c === n.color));
}

// 從內容抓第一個日期：2026/12/20、2026-12-20、12月20日、12/20（沒寫年份就當今年）
const DATE_RES = [
  [new RegExp('(20[0-9]{2})[-/.]([0-9]{1,2})[-/.]([0-9]{1,2})'), m => [+m[1], +m[2], +m[3]]],
  [new RegExp('([0-9]{1,2})月([0-9]{1,2})[日號]?'), m => [0, +m[1], +m[2]]],
  [new RegExp('(^|[^0-9/.])([0-9]{1,2})[/.]([0-9]{1,2})($|[^0-9/.])'), m => [0, +m[2], +m[3]]],
];
function dueOf(n){
  const t = n.text || '';
  for(const [re, pick] of DATE_RES){
    const m = t.match(re); if(!m) continue;
    let [y, mo, d] = pick(m); if(!y) y = new Date().getFullYear();
    if(mo < 1 || mo > 12 || d < 1 || d > 31) continue;
    return y + '-' + String(mo).padStart(2, '0') + '-' + String(d).padStart(2, '0');
  }
  return '';
}
function today(){ const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0'); }
let sortBy = 'date';
try { sortBy = localStorage.getItem('deskmate_notes_sort') || 'date'; } catch(e) {}
function ordered(list){
  if(sortBy === 'manual') return list;
  const idx = new Map(NOTES.map((n, i) => [n.id, i]));
  const byStars = (a, b) => (b.stars || 0) - (a.stars || 0);
  const byDate = (a, b) => { const x = dueOf(a), y = dueOf(b);
    if(x === y) return 0; if(!x) return 1; if(!y) return -1; return x < y ? -1 : 1; };
  return [...list].sort((a, b) => (sortBy === 'date' ? (byDate(a, b) || byStars(a, b)) : (byStars(a, b) || byDate(a, b)))
                                   || idx.get(a.id) - idx.get(b.id));
}
function paintDue(el, n){
  const s = el.querySelector('.due'), d = dueOf(n);
  s.textContent = d ? '📅 ' + d.slice(5).replace('-', '/') : '';
  s.title = d ? '從內容抓到的日期：' + d : '';
  s.classList.toggle('late', !!d && d < today());
}
function paintStars(el, n){
  el.querySelectorAll('.star').forEach(b => { const on = +b.dataset.v <= (n.stars || 0);
    b.classList.toggle('on', on); b.setAttribute('aria-pressed', on); });
}
async function setStars(n, el, v){
  const old = n.stars || 0; n.stars = (old === v) ? 0 : v; paintStars(el, n);
  try{ await post('/update', {id:n.id, stars:n.stars}); if(sortBy !== 'manual') render(); }
  catch(e){ n.stars = old; paintStars(el, n); alert('星號沒存到：' + e.message); }
}
function setSort(s){
  sortBy = s; try { localStorage.setItem('deskmate_notes_sort', s); } catch(e) {}
  document.querySelectorAll('.sorts .chip').forEach(c => c.setAttribute('aria-pressed', c.dataset.s === s));
  render();
}

function render(freshId){
  wall.innerHTML = '';
  wall.classList.toggle('manual-off', sortBy !== 'manual');
  const shown = ordered(NOTES.filter(n => !filter || n.color === filter));
  document.getElementById('total').textContent = NOTES.length ? NOTES.length + ' 張' : '';
  if(!shown.length){
    const e = document.createElement('div'); e.className = 'empty';
    e.textContent = NOTES.length ? '這個顏色還沒有便利貼。' : '牆上還沒有便利貼。點左邊任一個顏色，撕一張下來。';
    wall.appendChild(e); return;
  }
  for(const n of shown){
    const el = tpl.content.firstElementChild.cloneNode(true);
    el.dataset.id = n.id; el.style.setProperty('--tilt', tilt(n.id) + 'deg');
    const tools = el.querySelector('.tools');
    for(const [k, c] of Object.entries(COLORS)){
      const b = document.createElement('button'); b.className = 'sw'; b.dataset.c = k;
      b.style.setProperty('--paper', c.paper); b.title = '換成' + c.name; b.setAttribute('aria-label', '換成' + c.name);
      b.onclick = () => recolor(n, el, k); tools.appendChild(b);
    }
    paint(el, n);
    const stars = el.querySelector('.stars');
    for(let v = 1; v <= 3; v++){
      const b = document.createElement('button'); b.className = 'star'; b.dataset.v = v; b.textContent = '★';
      b.title = v + ' 顆星（再按一次取消）'; b.setAttribute('aria-label', v + ' 顆星');
      b.onclick = () => setStars(n, el, v); stars.appendChild(b);
    }
    paintStars(el, n);
    const ta = el.querySelector('textarea'); ta.value = n.text || '';
    el.querySelector('.when').textContent = when(n);
    paintDue(el, n);
    ta.addEventListener('input', () => queueSave(n, el, ta));
    ta.addEventListener('blur', () => flush(n.id));
    ta.addEventListener('keydown', ev => {
      if(sortBy === 'manual' && ev.altKey && (ev.key === 'ArrowLeft' || ev.key === 'ArrowRight')){ ev.preventDefault(); nudge(n.id, ev.key === 'ArrowLeft' ? -1 : 1); }
    });
    el.querySelector('.del').onclick = () => removeNote(n);
    wireDrag(el);
    if(n.id === freshId){ el.classList.add('fresh'); setTimeout(() => ta.focus(), 60); }
    wall.appendChild(el);
  }
}

async function addNote(color){
  if(filter && filter !== color) setFilter(color);
  try{ const j = await post('/add', {color}); NOTES.unshift(j.note); render(j.note.id); bumpCount(color, 1); }
  catch(e){ alert('沒貼上去：' + e.message); }
}

const timers = {};
function queueSave(n, el, ta){
  n.text = ta.value; el.querySelector('.state').textContent = '…'; paintDue(el, n);
  clearTimeout(timers[n.id]?.t);
  timers[n.id] = {t: setTimeout(() => save(n, el), 700), n, el};
}
function flush(id){ const p = timers[id]; if(p){ clearTimeout(p.t); save(p.n, p.el); } }
async function save(n, el){
  delete timers[n.id];
  const st = el.querySelector('.state');
  try{ const j = await post('/update', {id:n.id, text:n.text}); n.updated = j.note.updated;
       el.querySelector('.when').textContent = when(n); st.textContent = '已存'; setTimeout(() => { if(st.textContent === '已存') st.textContent = ''; }, 1500); }
  catch(e){ st.textContent = '沒存到：' + e.message; }
}
async function recolor(n, el, k){
  const old = n.color; n.color = k; paint(el, n);
  try{ await post('/update', {id:n.id, color:k}); bumpCount(old, -1); bumpCount(k, 1);
       if(filter && filter !== k) render(); }
  catch(e){ n.color = old; paint(el, n); alert('沒換成：' + e.message); }
}
async function removeNote(n){
  if((n.text || '').trim() && !confirm('確定撕掉這張？\\n\\n' + n.text.slice(0, 60))) return;
  try{ await post('/delete', {id:n.id}); NOTES = NOTES.filter(x => x.id !== n.id); bumpCount(n.color, -1); render(); }
  catch(e){ alert('沒撕掉：' + e.message); }
}
function bumpCount(color, d){
  const pad = [...document.querySelectorAll('.pad')].find(p => p.getAttribute('onclick').includes("'" + color + "'"));
  if(pad){ const s = pad.querySelector('small'); s.textContent = (parseInt(s.textContent) + d) + ' 張'; }
}

async function saveOrder(){
  try{ await post('/order', {ids: NOTES.map(n => n.id)}); } catch(e){ alert('位置沒存到：' + e.message); }
}
function move(id, beforeId){
  const i = NOTES.findIndex(n => n.id === id); if(i < 0) return;
  const [n] = NOTES.splice(i, 1);
  const j = beforeId ? NOTES.findIndex(x => x.id === beforeId) : NOTES.length;
  NOTES.splice(j < 0 ? NOTES.length : j, 0, n);
}
function nudge(id, d){
  const shown = NOTES.filter(n => !filter || n.color === filter);
  const i = shown.findIndex(n => n.id === id), t = shown[i + d]; if(!t) return;
  flush(id);
  const a = NOTES.findIndex(n => n.id === id), b = NOTES.findIndex(n => n.id === t.id);
  [NOTES[a], NOTES[b]] = [NOTES[b], NOTES[a]];
  render(); saveOrder();
  wall.querySelector('[data-id="' + id + '"] textarea').focus();
}
let dragId = null;
function wireDrag(el){
  const grip = el.querySelector('.grip');
  grip.addEventListener('mousedown', () => { el.draggable = true; });
  el.addEventListener('dragstart', ev => { if(sortBy !== 'manual'){ ev.preventDefault(); return; } dragId = el.dataset.id; el.classList.add('dragging'); ev.dataTransfer.effectAllowed = 'move'; ev.dataTransfer.setData('text/plain', dragId); });
  el.addEventListener('dragend', () => { el.draggable = false; el.classList.remove('dragging'); wall.querySelectorAll('.over').forEach(x => x.classList.remove('over')); });
  el.addEventListener('dragover', ev => { if(dragId && dragId !== el.dataset.id){ ev.preventDefault(); el.classList.add('over'); } });
  el.addEventListener('dragleave', () => el.classList.remove('over'));
  el.addEventListener('drop', ev => { ev.preventDefault(); el.classList.remove('over');
    if(dragId && dragId !== el.dataset.id){ flush(dragId); move(dragId, el.dataset.id); dragId = null; render(); saveOrder(); } });
}

function setFilter(f){
  filter = f;
  document.querySelectorAll('.filters .chip').forEach(c => c.setAttribute('aria-pressed', c.dataset.f === f));
  render();
}
document.querySelectorAll('.filters .chip').forEach(c => c.onclick = () => setFilter(c.dataset.f));
document.querySelectorAll('.sorts .chip').forEach(c => { c.onclick = () => setSort(c.dataset.s);
  c.setAttribute('aria-pressed', c.dataset.s === sortBy); });
window.addEventListener('beforeunload', () => Object.keys(timers).forEach(flush));
render();
</script>
"""


def _now():
    return datetime.now().isoformat(timespec="seconds")


def _body():
    if not request.is_json:
        return None, (jsonify(ok=False, error="格式不對"), 400)
    return request.get_json(silent=True) or {}, None


def _find(items, nid):
    if not re.fullmatch(r"[0-9a-f]{32}", nid or ""):
        return None
    return next((n for n in items if n["id"] == nid), None)


@bp.route("/")
def index():
    items = notes()
    counts = {k: sum(1 for n in items if n.get("color") == k) for k in COLOR_KEYS}
    colors_js = {k: dict(name=name, paper=paper, ink=ink) for k, name, paper, ink in COLORS}
    body = render_template_string(PAGE, colors=COLORS, colors_js=colors_js, notes=items,
                                  counts=counts, max_text=MAX_TEXT)
    return current_app.config["PAGE"]("便利貼", body, "/notes")


@bp.route("/add", methods=["POST"])
def add():
    d, err = _body()
    if err:
        return err
    color = d.get("color")
    if color not in COLOR_KEYS:
        return jsonify(ok=False, error="沒有這個顏色"), 400
    items = notes()
    if len(items) >= MAX_NOTES:
        return jsonify(ok=False, error=f"牆上已經 {MAX_NOTES} 張了，先撕掉一些"), 400
    note = dict(id=uuid.uuid4().hex, text="", color=color, created=_now(), updated="")
    items.insert(0, note)   # 新的貼在最前面
    data_set("notes", items)
    return jsonify(ok=True, note=note)


@bp.route("/update", methods=["POST"])
def update():
    d, err = _body()
    if err:
        return err
    items = notes()
    n = _find(items, str(d.get("id", "")))
    if not n:
        return jsonify(ok=False, error="找不到這張便利貼"), 404
    if "text" in d:
        n["text"] = str(d["text"])[:MAX_TEXT]
    if "color" in d:
        if d["color"] not in COLOR_KEYS:
            return jsonify(ok=False, error="沒有這個顏色"), 400
        n["color"] = d["color"]
    if "stars" in d:
        if d["stars"] not in (0, 1, 2, 3):
            return jsonify(ok=False, error="星號只能 0 到 3 顆"), 400
        n["stars"] = d["stars"]
    n["updated"] = _now()
    data_set("notes", items)
    return jsonify(ok=True, note=n)


@bp.route("/delete", methods=["POST"])
def delete():
    d, err = _body()
    if err:
        return err
    items = notes()
    n = _find(items, str(d.get("id", "")))
    if not n:
        return jsonify(ok=False, error="找不到這張便利貼"), 404
    data_set("notes", [x for x in items if x is not n])
    return jsonify(ok=True)


@bp.route("/order", methods=["POST"])
def order():
    d, err = _body()
    if err:
        return err
    ids = d.get("ids")
    items = notes()
    if not isinstance(ids, list) or sorted(map(str, ids)) != sorted(n["id"] for n in items):
        return jsonify(ok=False, error="便利貼清單對不上，請重新整理網頁"), 409
    by_id = {n["id"]: n for n in items}
    data_set("notes", [by_id[str(i)] for i in ids])
    return jsonify(ok=True)


def summary():
    n = len(notes())
    return n, f"牆上有 {n} 張便利貼" if n else "還沒有便利貼，點進去撕一張"


summary.alert = lambda: False   # 便利貼只是備忘，不標紅
bp.summary = summary
