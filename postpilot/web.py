from __future__ import annotations

"""Local operations dashboard for PostPilot.

A thin Flask layer over postpilot.outlook_client. Bound to 127.0.0.1 only
(never 0.0.0.0): the mailbox, real addresses and Outlook access are all
local, and the server must stay invisible from the network — consistent
with PostPilot's no-cloud / no-LLM, privacy-first design.

Start with:  py -m postpilot --web
"""

import logging
from pathlib import Path

from postpilot import outlook_client as oc
from postpilot.router import default_config_path

log = logging.getLogger("postpilot.web")


def _load_default_folder() -> str:
    """Read scantome.folder from config as the pre-selected mailbox."""
    try:
        import yaml

        data = (
            yaml.safe_load(Path(default_config_path()).read_text(encoding="utf-8"))
            or {}
        )
        return (data.get("scantome") or {}).get("folder") or ""
    except Exception:
        return ""


PAGE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>PostPilot — Operations Desk</title>
<style>
  :root {
    --bg:#0f1115; --panel:#181b22; --line:#272b35; --txt:#e6e8ee;
    --muted:#9aa3b2; --accent:#4f8cff; --green:#35c07a; --red:#e2585b;
    --chip:#232838;
  }
  * { box-sizing:border-box; }
  body { margin:0; background:var(--bg); color:var(--txt);
         font:14px/1.45 system-ui,Segoe UI,Roboto,sans-serif; }
  header { padding:14px 20px; border-bottom:1px solid var(--line);
           display:flex; align-items:center; gap:16px; background:var(--panel); }
  header h1 { font-size:16px; margin:0; font-weight:600; }
  header .sub { color:var(--muted); font-size:12px; }
  .wrap { padding:18px 20px; }
  .bar { display:flex; gap:10px; align-items:center; margin-bottom:14px; flex-wrap:wrap; }
  select, input[type=number], button, input[type=text] {
    background:var(--chip); color:var(--txt); border:1px solid var(--line);
    border-radius:7px; padding:7px 10px; font-size:13px; }
  button { cursor:pointer; }
  button:hover { border-color:var(--accent); }
  button.primary { background:var(--accent); border-color:var(--accent); color:#fff; }
  table { width:100%; border-collapse:collapse; }
  th, td { text-align:left; padding:9px 10px; border-bottom:1px solid var(--line);
           vertical-align:top; }
  th { color:var(--muted); font-weight:600; font-size:12px; text-transform:uppercase;
       letter-spacing:.04em; }
  tr:hover td { background:#13161d; }
  .subj { font-weight:600; }
  .muted { color:var(--muted); font-size:12px; }
  .flag { font-size:18px; line-height:1; }
  .chip { display:inline-block; background:var(--chip); border:1px solid var(--line);
          border-radius:20px; padding:2px 9px; margin:1px 3px 1px 0; font-size:12px; }
  .chip b { cursor:pointer; color:var(--red); margin-left:4px; }
  .actions { display:flex; gap:5px; flex-wrap:wrap; }
  .actions button { padding:4px 8px; font-size:12px; }
  .dot { width:8px; height:8px; border-radius:50%; display:inline-block; margin-right:6px; }
  .toast { position:fixed; bottom:18px; right:18px; background:var(--panel);
           border:1px solid var(--line); border-left:3px solid var(--accent);
           padding:12px 16px; border-radius:8px; max-width:360px; opacity:0;
           transition:opacity .2s; }
  .toast.show { opacity:1; }
  a { color:var(--accent); }
</style>
</head>
<body>
<header>
  <h1>📬 PostPilot — Operations Desk</h1>
  <span class="sub">local · 127.0.0.1 · read/categorize/flag</span>
</header>
<div class="wrap">
  <div class="bar">
    <label>Mailbox:
      <select id="folder"></select>
    </label>
    <label>Max: <input type="number" id="max" value="50" min="1" max="500" style="width:70px"></label>
    <label><input type="checkbox" id="unread"> unread only</label>
    <button class="primary" onclick="loadMessages()">Refresh</button>
    <span style="flex:1"></span>
    <button onclick="openCatManager()">Manage categories</button>
  </div>
  <table>
    <thead><tr>
      <th style="width:34px"></th><th>Subject / Sender</th><th style="width:150px">Received</th>
      <th style="width:150px">Flag</th><th>Categories</th>
    </tr></thead>
    <tbody id="rows"><tr><td colspan="5" class="muted">Loading…</td></tr></tbody>
  </table>
</div>
<div class="toast" id="toast"></div>

<script>
let CATS = [];
const COLOR_HEX = {1:"#e2585b",2:"#e8913c",3:"#e5c04b",4:"#edd14f",5:"#35c07a",
  6:"#3cb4a6",7:"#8f6fd6",8:"#4f8cff",9:"#9b5fd6"};

function toast(msg){ const t=document.getElementById('toast');
  t.textContent=msg; t.classList.add('show'); setTimeout(()=>t.classList.remove('show'),2200); }

async function api(path, opts){ const r = await fetch(path, opts);
  if(!r.ok){ toast('Error: '+r.status); throw new Error(r.status);} return r.json(); }

async function loadFolders(){
  const data = await api('/api/folders');
  const sel = document.getElementById('folder');
  sel.innerHTML = '';
  data.folders.forEach(f=>{ const o=document.createElement('option');
    o.value=f; o.textContent=f; if(f===data.default) o.selected=true; sel.appendChild(o); });
  loadMessages();
}

async function loadCats(){ const d = await api('/api/categories'); CATS = d.categories; }

function flagButtons(id, flag){
  const mk=(s,lbl)=>`<button onclick="setFlag('${id}','${s}')">${lbl}</button>`;
  return `<div class="actions">${mk('marked','🔴')}${mk('complete','✅')}${mk('none','clear')}</div>`;
}
function flagIcon(f){ return f==='complete'?'✅':(f==='marked'?'🔴':'—'); }

function catChips(id, cats){
  let html = cats.map(c=>`<span class="chip">${c}<b onclick="rmCat('${id}','${encodeURIComponent(c)}')">×</b></span>`).join('');
  const opts = CATS.map(c=>`<option value="${c.name}">`).join('');
  html += `<span class="chip" style="background:none;border:none;padding:0">
    <input list="catlist" placeholder="+ add" style="width:90px;padding:3px 7px"
      onkeydown="if(event.key==='Enter'){addCat('${id}',this.value);this.value='';}"></span>`;
  return html;
}

async function loadMessages(){
  const folder=document.getElementById('folder').value;
  const max=document.getElementById('max').value;
  const unread=document.getElementById('unread').checked;
  const tb=document.getElementById('rows');
  tb.innerHTML='<tr><td colspan="5" class="muted">Loading…</td></tr>';
  const d = await api(`/api/messages?folder=${encodeURIComponent(folder)}&max=${max}&unread=${unread?1:0}`);
  if(!d.messages.length){ tb.innerHTML='<tr><td colspan="5" class="muted">No messages.</td></tr>'; return; }
  tb.innerHTML='';
  d.messages.forEach(m=>{
    const tr=document.createElement('tr');
    const dot = m.unread ? '<span class="dot" style="background:var(--accent)"></span>' : '';
    tr.innerHTML = `
      <td class="flag">${flagIcon(m.flag)}</td>
      <td><div class="subj">${dot}${esc(m.subject)||'(no subject)'}</div>
          <div class="muted">${esc(m.sender)}</div></td>
      <td class="muted">${esc(m.received).slice(0,19)}</td>
      <td>${flagButtons(m.entry_id, m.flag)}</td>
      <td>${catChips(m.entry_id, m.categories)}</td>`;
    tb.appendChild(tr);
  });
  const dl=document.createElement('datalist'); dl.id='catlist';
  dl.innerHTML=CATS.map(c=>`<option value="${c.name}">`).join('');
  tb.appendChild(dl);
}

function esc(s){ return (s||'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])); }

async function setFlag(id, state){
  await api('/api/flag',{method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify({entry_id:id,state:state})});
  toast('Flag → '+state); loadMessages();
}
async function addCat(id, name){ if(!name) return;
  await api('/api/categories/add',{method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify({entry_id:id,category:name})});
  toast('Added: '+name); loadMessages();
}
async function rmCat(id, name){ name=decodeURIComponent(name);
  await api('/api/categories/remove',{method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify({entry_id:id,category:name})});
  toast('Removed: '+name); loadMessages();
}

async function openCatManager(){
  await loadCats();
  const names = CATS.map(c=>'• '+c.name).join('\\n');
  const action = prompt('Master categories:\\n'+names+'\\n\\nType:  add NAME   |   del NAME   |   (cancel)','');
  if(!action) return;
  const [cmd,...rest]=action.trim().split(/\\s+/); const name=rest.join(' ');
  if(cmd==='add'&&name){ await api('/api/master/add',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name})}); toast('Category added'); }
  else if(cmd==='del'&&name){ await api('/api/master/remove',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name})}); toast('Category removed'); }
  await loadCats(); loadMessages();
}

(async function init(){ await loadCats(); await loadFolders(); })();
</script>
</body>
</html>
"""


def create_app():
    try:
        from flask import Flask, jsonify, request
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError(
            "Flask required for the web dashboard: pip install Flask"
        ) from exc

    app = Flask(__name__)
    default_folder = _load_default_folder()

    # Outlook COM must be initialised per worker thread. Flask handles each
    # request in its own thread, so without this every Dispatch() call would
    # fail and (because outlook_client swallows errors) return empty results.
    @app.before_request
    def _com_init():
        try:
            import pythoncom

            pythoncom.CoInitialize()
        except Exception as exc:  # pragma: no cover
            log.debug("CoInitialize skipped/failed: %s", exc)

    @app.teardown_request
    def _com_uninit(exc):
        try:
            import pythoncom

            pythoncom.CoUninitialize()
        except Exception:
            pass

    @app.route("/")
    def index():
        return PAGE

    @app.route("/api/folders")
    def folders():
        try:
            folders = oc.list_all_folders()
        except Exception as exc:
            log.warning("list_all_folders failed: %s", exc)
            return jsonify({"folders": [], "default": default_folder, "error": str(exc)})
        return jsonify({"folders": folders, "default": default_folder})

    @app.route("/api/messages")
    def messages():
        folder = request.args.get("folder", default_folder)
        try:
            max_count = int(request.args.get("max", 50))
        except ValueError:
            max_count = 50
        only_unread = request.args.get("unread", "0") in ("1", "true", "True")
        try:
            rows = oc.list_messages(
                folder, max_count=max_count, only_unread=only_unread
            )
        except Exception as exc:
            log.warning("list_messages failed: %s", exc)
            return jsonify({"messages": [], "error": str(exc)})
        return jsonify({"messages": rows})

    @app.route("/api/categories")
    def categories():
        try:
            cats = oc.list_master_categories()
        except Exception as exc:
            log.warning("list_master_categories failed: %s", exc)
            cats = []
        return jsonify({"categories": cats})

    @app.route("/api/flag", methods=["POST"])
    def flag():
        data = request.get_json(force=True, silent=True) or {}
        ok = oc.set_message_flag(data.get("entry_id", ""), data.get("state", "complete"))
        return jsonify({"ok": ok})

    @app.route("/api/categories/add", methods=["POST"])
    def cat_add():
        data = request.get_json(force=True, silent=True) or {}
        ok = oc.add_message_category(data.get("entry_id", ""), data.get("category", ""))
        return jsonify({"ok": ok})

    @app.route("/api/categories/remove", methods=["POST"])
    def cat_remove():
        data = request.get_json(force=True, silent=True) or {}
        ok = oc.remove_message_category(
            data.get("entry_id", ""), data.get("category", "")
        )
        return jsonify({"ok": ok})

    @app.route("/api/master/add", methods=["POST"])
    def master_add():
        data = request.get_json(force=True, silent=True) or {}
        ok = oc.add_master_category(data.get("name", ""), int(data.get("color", 0) or 0))
        return jsonify({"ok": ok})

    @app.route("/api/master/remove", methods=["POST"])
    def master_remove():
        data = request.get_json(force=True, silent=True) or {}
        ok = oc.remove_master_category(data.get("name", ""))
        return jsonify({"ok": ok})

    return app


def run_web(host: str = "127.0.0.1", port: int = 5000) -> None:
    """Start the local dashboard. Host is forced to localhost for privacy."""
    if host not in ("127.0.0.1", "localhost"):
        log.warning("forcing host to 127.0.0.1 (dashboard must stay local)")
        host = "127.0.0.1"
    app = create_app()
    url = f"http://{host}:{port}/"
    print(f"\nPostPilot Operations Desk running at {url}")
    print("Press Ctrl+C to stop.\n")
    try:
        import webbrowser

        webbrowser.open(url)
    except Exception:
        pass
    app.run(host=host, port=port, debug=False)
