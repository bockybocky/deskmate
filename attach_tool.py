# -*- coding: utf-8 -*-
# 附件中心：最近收到的信裡的附件，可以用檔名、寄件者、主旨搜尋，直接打開或存到指定資料夾。
# 簽名檔小圖、內嵌圖片會略過。檔案只存在你這台電腦。
import os
import re
import tempfile
from datetime import datetime, timedelta

from flask import Blueprint, current_app, jsonify, render_template_string, request

from common import ACT_JS, INBOX, data_get, data_set, int_arg, naive, outlook

bp = Blueprint("attach", __name__)
DEFAULT = dict(days=14)
PR_HIDDEN = "http:" + "//schemas" + ".microsoft" + ".com/mapi/proptag/0x7FFE000B"
PR_CID = "http:" + "//schemas" + ".microsoft" + ".com/mapi/proptag/0x3712001F"
IMAGE = (".png", ".jpg", ".jpeg", ".gif", ".bmp")
# 這類檔案可能是程式，不直接打開，只能存檔
RISKY = (".exe", ".bat", ".cmd", ".com", ".js", ".jse", ".vbs", ".vbe", ".ps1", ".scr",
         ".msi", ".lnk", ".hta", ".jar", ".wsf", ".pif", ".reg", ".cpl", ".iso", ".img")


def save_dir():
    return data_get("attach_dir") or os.path.join(os.path.expanduser("~"), "Downloads")


def is_inline(att):
    """簽名檔小圖、信件內嵌圖片"""
    try:
        if att.PropertyAccessor.GetProperty(PR_HIDDEN):
            return True
    except Exception:
        pass
    name = (att.FileName or "").lower()
    if name.endswith(IMAGE):
        try:
            if att.PropertyAccessor.GetProperty(PR_CID):
                return True
        except Exception:
            pass
        if (att.Size or 0) < 30 * 1024:
            return True
    return False


def human(n):
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024


def list_attachments(days, q=""):
    cutoff = datetime.now() - timedelta(days=days)
    q = q.strip().lower()
    rows = []
    with outlook() as ns:
        items = ns.GetDefaultFolder(INBOX).Items
        items.Sort("[ReceivedTime]", True)
        for it in items:
            try:
                if it.Class != 43:
                    continue
                t = naive(it.ReceivedTime)
                if t < cutoff:
                    break
                atts = it.Attachments
                for i in range(1, atts.Count + 1):
                    a = atts.Item(i)
                    if a.Type != 1 or is_inline(a):   # 1 = 一般檔案
                        continue
                    r = dict(name=a.FileName or "(無檔名)", size=human(a.Size or 0), time=t,
                             sender=it.SenderName or "", subject=it.Subject or "(無主旨)",
                             id=it.EntryID, idx=i)
                    if q and q not in (r["name"] + r["sender"] + r["subject"]).lower():
                        continue
                    rows.append(r)
            except Exception:
                continue
    return rows


def safe_name(name):
    name = os.path.basename(name or "attachment")
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name).strip() or "attachment"


def unique_path(folder, name):
    base, ext = os.path.splitext(name)
    path, n = os.path.join(folder, name), 1
    while os.path.exists(path):
        path = os.path.join(folder, f"{base} ({n}){ext}")
        n += 1
    return path


def save_attachment(entry_id, idx, folder):
    with outlook() as ns:
        a = ns.GetItemFromID(entry_id).Attachments.Item(idx)
        path = unique_path(folder, safe_name(a.FileName))
        a.SaveAsFile(path)
        return path


PAGE = """
<div class="card"><form method="get">
 <label>最近 <input type="number" name="days" min="1" max="90" value="{{ days }}"> 天</label>
 <label>搜尋 <input type="text" name="q" value="{{ q }}" placeholder="檔名、寄件者或主旨"></label>
 <button type="submit">搜尋</button>
</form>
<p>存檔位置：<input type="text" id="dir" value="{{ folder }}" size="60">
 <button onclick="setDir()">改存檔位置</button></p>
</div>
{% if error %}<div class="card err">讀不到 Outlook：{{ error }}</div>{% else %}
<div class="card">
<h3>找到 {{ rows|length }} 個附件</h3>
<table>
<tr><th>檔名</th><th>大小</th><th>收到時間</th><th>寄件者／主旨</th><th></th></tr>
{% for r in rows %}
<tr>
 <td>{{ r.name }}</td><td style="white-space:nowrap">{{ r.size }}</td>
 <td style="white-space:nowrap">{{ r.time.strftime('%m/%d %H:%M') }}</td>
 <td>{{ r.sender }}<div class="why">{{ r.subject }}</div></td>
 <td style="white-space:nowrap">
  <button onclick="att('open','{{ r.id }}',{{ r.idx }},this)">打開</button>
  <button onclick="att('save','{{ r.id }}',{{ r.idx }},this)">存檔</button>
  <button onclick="act(u,'open','{{ r.id }}')">看信</button>
 </td>
</tr>
{% else %}<tr><td colspan="5">沒有找到附件</td></tr>{% endfor %}
</table>
<p class="why">簽名檔小圖和信件內嵌的圖片不列。程式類的檔案（.exe、.bat 之類）不能直接打開，只能存檔。</p>
</div>{% endif %}
<script>
const u = '{{ url_for("attach.action") }}';
async function post(body){
  const res = await fetch(u, {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify(body)});
  try { return await res.json(); } catch(e) { return {ok:false, error:res.status}; }
}
async function att(kind, id, idx, btn){
  const j = await post({kind:kind, id:id, idx:idx});
  if(!j.ok){ alert('沒成功：' + j.error); return; }
  if(kind === 'save'){ btn.textContent = '已存'; btn.title = j.path; }
}
async function setDir(){
  const j = await post({kind:'dir', path: document.getElementById('dir').value});
  alert(j.ok ? '存檔位置改好了' : '沒成功：' + j.error);
}
</script>
"""


@bp.route("/")
def index():
    days = int_arg("days", DEFAULT["days"], 1, 90)
    q = request.args.get("q", "")
    rows, error = [], None
    try:
        rows = list_attachments(days, q)
    except Exception as e:
        error = repr(e)
    body = render_template_string(PAGE, rows=rows, days=days, q=q, folder=save_dir(),
                                  error=error) + ACT_JS
    return current_app.config["PAGE"]("附件中心", body, "/attach")


@bp.route("/action", methods=["POST"])
def action():
    if not request.is_json:
        return jsonify(ok=False, error="格式不對"), 400
    d = request.get_json(silent=True) or {}
    kind = d.get("kind")
    try:
        if kind == "dir":
            path = str(d.get("path", "")).strip()
            if not os.path.isdir(path):
                return jsonify(ok=False, error="找不到這個資料夾"), 400
            data_set("attach_dir", path)
            return jsonify(ok=True)
        eid = str(d.get("id", ""))
        if not re.fullmatch(r"[0-9A-Fa-f]+", eid):
            return jsonify(ok=False, error="信件編號不對"), 400
        if kind == "open" and "idx" not in d:   # 「看信」
            from common import open_item
            open_item(eid)
            return jsonify(ok=True)
        idx = int(d.get("idx", 0))
        if idx < 1:
            return jsonify(ok=False, error="附件編號不對"), 400
        if kind == "save":
            return jsonify(ok=True, path=save_attachment(eid, idx, save_dir()))
        if kind == "open":
            folder = os.path.join(tempfile.gettempdir(), "Deskmate")
            os.makedirs(folder, exist_ok=True)
            with outlook() as ns:
                name = ns.GetItemFromID(eid).Attachments.Item(idx).FileName or ""
            if name.lower().endswith(RISKY):
                return jsonify(ok=False, error="這是程式類的檔案，請用「存檔」"), 400
            path = save_attachment(eid, idx, folder)
            os.startfile(path)   # 用 Windows 預設程式打開
            return jsonify(ok=True)
    except Exception as e:
        return jsonify(ok=False, error=repr(e)), 500
    return jsonify(ok=False, error="不認得的動作"), 400


def summary():
    rows = list_attachments(7)
    return len(rows), "最近 7 天收到的附件"


bp.summary = summary
