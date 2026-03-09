#!/usr/bin/env python3
"""
IT Operations Device Inventory System
Pure Python - No external dependencies required
Run: python3 it_inventory.py
Then open: http://localhost:8080
"""

import json
import os
import csv
import io
import uuid
import threading
import webbrowser
import hashlib
import secrets
import time
from datetime import datetime
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse

# ─── Data Storage ────────────────────────────────────────────────────────────
DATA_FILE = "it_inventory_data.json"

def load_data():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r") as f:
            return json.load(f)
    return []

def save_data(records):
    with open(DATA_FILE, "w") as f:
        json.dump(records, f, indent=2)

# ─── Auth System ─────────────────────────────────────────────────────────────
USERS_FILE = "it_inventory_users.json"
SESSIONS = {}  # token -> {username, role, expires}
SESSION_HOURS = 8  # auto-logout after 8 hours

def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()

def load_users():
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE, "r") as f:
            return json.load(f)
    # Default users — change passwords after first login!
    defaults = [
        {"username": "admin",    "password": hash_password("admin123"),  "role": "admin",    "name": "Administrator"},
        {"username": "itstaff",  "password": hash_password("itstaff123"), "role": "staff",   "name": "IT Staff"},
    ]
    save_users(defaults)
    return defaults

def save_users(users):
    with open(USERS_FILE, "w") as f:
        json.dump(users, f, indent=2)

def authenticate(username, password):
    users = load_users()
    pw_hash = hash_password(password)
    for u in users:
        if u["username"].lower() == username.lower() and u["password"] == pw_hash:
            return u
    return None

def create_session(user):
    token = secrets.token_hex(32)
    SESSIONS[token] = {
        "username": user["username"],
        "name": user["name"],
        "role": user["role"],
        "expires": time.time() + SESSION_HOURS * 3600
    }
    return token

def get_session(cookie_header):
    if not cookie_header:
        return None
    for part in cookie_header.split(";"):
        part = part.strip()
        if part.startswith("session="):
            token = part[8:]
            sess = SESSIONS.get(token)
            if sess and sess["expires"] > time.time():
                return sess
            elif sess:
                del SESSIONS[token]
    return None

def delete_session(cookie_header):
    if not cookie_header:
        return
    for part in cookie_header.split(";"):
        part = part.strip()
        if part.startswith("session="):
            token = part[8:]
            SESSIONS.pop(token, None)

# ─── Login Page HTML ──────────────────────────────────────────────────────────
def build_login_html(error=""):
    err_block = f'<div class="login-error">⚠ {error}</div>' if error else ""
    return """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>IT Inventory — Login</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600;700&display=swap');
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'JetBrains Mono', 'Courier New', monospace;
    background: #0a0e17;
    min-height: 100vh;
    display: flex;
    align-items: center;
    justify-content: center;
    position: relative;
    overflow: hidden;
  }
  /* Animated grid background */
  body::before {
    content: '';
    position: fixed;
    inset: 0;
    background-image:
      linear-gradient(rgba(34,211,238,.04) 1px, transparent 1px),
      linear-gradient(90deg, rgba(34,211,238,.04) 1px, transparent 1px);
    background-size: 40px 40px;
    animation: grid-scroll 20s linear infinite;
  }
  @keyframes grid-scroll { to { background-position: 40px 40px; } }
  .glow {
    position: fixed;
    width: 600px; height: 600px;
    border-radius: 50%;
    background: radial-gradient(circle, rgba(34,211,238,.07) 0%, transparent 70%);
    top: -200px; left: -200px;
    pointer-events: none;
  }
  .glow2 {
    position: fixed;
    width: 400px; height: 400px;
    border-radius: 50%;
    background: radial-gradient(circle, rgba(99,102,241,.06) 0%, transparent 70%);
    bottom: -100px; right: -100px;
    pointer-events: none;
  }
  .card {
    background: rgba(15,20,32,.95);
    border: 1px solid #1e2a42;
    border-radius: 20px;
    padding: 48px 40px;
    width: 100%;
    max-width: 420px;
    position: relative;
    z-index: 10;
    box-shadow: 0 30px 80px rgba(0,0,0,.5), 0 0 0 1px rgba(34,211,238,.05);
  }
  .logo-wrap {
    display: flex;
    align-items: center;
    gap: 14px;
    margin-bottom: 32px;
  }
  .logo-icon {
    width: 48px; height: 48px;
    border-radius: 12px;
    background: rgba(34,211,238,.12);
    border: 1px solid rgba(34,211,238,.3);
    display: flex; align-items: center; justify-content: center;
    font-size: 22px;
  }
  .logo-text .top { font-size: 10px; color: #475569; letter-spacing: 3px; text-transform: uppercase; }
  .logo-text .bottom { font-size: 16px; font-weight: 700; color: #e2e8f0; letter-spacing: 1px; }
  h2 {
    font-size: 13px;
    color: #22d3ee;
    text-transform: uppercase;
    letter-spacing: 2px;
    margin-bottom: 6px;
  }
  .subtitle { font-size: 11px; color: #475569; margin-bottom: 28px; }
  .field { margin-bottom: 16px; }
  .field label { display: block; font-size: 10px; font-weight: 700; color: #475569; text-transform: uppercase; letter-spacing: 1.5px; margin-bottom: 6px; }
  .field input {
    width: 100%;
    background: #141928;
    border: 1px solid #1e2a42;
    border-radius: 10px;
    padding: 11px 14px;
    color: #e2e8f0;
    font-family: inherit;
    font-size: 13px;
    outline: none;
    transition: border-color .15s, box-shadow .15s;
  }
  .field input:focus { border-color: #22d3ee; box-shadow: 0 0 0 3px rgba(34,211,238,.1); }
  .login-error {
    background: rgba(239,68,68,.1);
    border: 1px solid rgba(239,68,68,.3);
    color: #f87171;
    border-radius: 8px;
    padding: 10px 14px;
    font-size: 11px;
    font-weight: 700;
    margin-bottom: 16px;
  }
  .btn-login {
    width: 100%;
    padding: 12px;
    background: #0891b2;
    border: 1px solid #22d3ee;
    border-radius: 10px;
    color: #fff;
    font-family: inherit;
    font-size: 13px;
    font-weight: 700;
    letter-spacing: 2px;
    cursor: pointer;
    transition: all .15s;
    margin-top: 4px;
  }
  .btn-login:hover { background: #22d3ee; color: #000; }
  .hint-box {
    margin-top: 24px;
    background: rgba(34,211,238,.04);
    border: 1px solid rgba(34,211,238,.1);
    border-radius: 10px;
    padding: 14px;
  }
  .hint-box .hint-title { font-size: 9px; color: #22d3ee; letter-spacing: 2px; text-transform: uppercase; margin-bottom: 8px; }
  .hint-box table { width: 100%; border-collapse: collapse; }
  .hint-box td { font-size: 11px; padding: 3px 0; color: #64748b; }
  .hint-box td:first-child { color: #94a3b8; font-weight: 700; width: 90px; }
  .footer { text-align: center; margin-top: 20px; font-size: 10px; color: #1e2a42; }
</style>
</head>
<body>
<div class="glow"></div>
<div class="glow2"></div>
<div class="card">
  <div class="logo-wrap">
    <div class="logo-icon">⚙</div>
    <div class="logo-text">
      <div class="top">IT Operations</div>
      <div class="bottom">DEVICE INVENTORY SYSTEM</div>
    </div>
  </div>
  <h2>Sign In</h2>
  <p class="subtitle">Enter your credentials to access the system.</p>
  """ + err_block + """
  <form method="POST" action="/login">
    <div class="field">
      <label>Username</label>
      <input type="text" name="username" placeholder="Enter username" autofocus autocomplete="username">
    </div>
    <div class="field">
      <label>Password</label>
      <input type="password" name="password" placeholder="Enter password" autocomplete="current-password">
    </div>
    <button type="submit" class="btn-login">LOGIN →</button>
  </form>
  <div class="hint-box">
    <div class="hint-title">Default Accounts</div>
    <table>
      <tr><td>admin</td><td>admin123 &nbsp;·&nbsp; Full access + user management</td></tr>
      <tr><td>itstaff</td><td>itstaff123 &nbsp;·&nbsp; View, add, edit records</td></tr>
    </table>
  </div>
</div>
<div class="footer">Change default passwords after first login.</div>
</body>
</html>"""

# ─── User Management Page ────────────────────────────────────────────────────
def build_users_html(session, message=""):
    users = load_users()
    rows = ""
    for u in users:
        rows += f"""<tr>
          <td>{u['username']}</td>
          <td>{u['name']}</td>
          <td><span class="role-badge role-{u['role']}">{u['role'].upper()}</span></td>
          <td>
            <button class="btn-sm btn-del" onclick="deleteUser('{u['username']}')">DELETE</button>
          </td>
        </tr>"""
    msg_block = f'<div class="msg-box {"msg-err" if "Error" in message else "msg-ok"}">{message}</div>' if message else ""
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>User Management</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600;700&display=swap');
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: 'JetBrains Mono','Courier New',monospace; background: #0a0e17; color: #e2e8f0; padding: 30px; font-size:13px; }}
  .header {{ display:flex; align-items:center; justify-content:space-between; margin-bottom:28px; }}
  .title {{ font-size:16px; font-weight:700; color:#22d3ee; letter-spacing:1px; }}
  .sub {{ font-size:10px; color:#475569; margin-top:3px; letter-spacing:1px; }}
  .back {{ padding:7px 16px; background:#1a2035; border:1px solid #2a3a5a; border-radius:8px; color:#94a3b8; cursor:pointer; font-family:inherit; font-size:11px; font-weight:700; text-decoration:none; }}
  .back:hover {{ color:#fff; }}
  .card {{ background:#0f1420; border:1px solid #1e2a42; border-radius:14px; padding:24px; margin-bottom:24px; }}
  .card-title {{ font-size:10px; font-weight:700; color:#22d3ee; text-transform:uppercase; letter-spacing:2px; margin-bottom:16px; }}
  .form-row {{ display:grid; grid-template-columns:1fr 1fr 1fr 1fr auto; gap:10px; align-items:end; }}
  label {{ font-size:10px; color:#475569; text-transform:uppercase; letter-spacing:1px; display:block; margin-bottom:5px; }}
  input, select {{ width:100%; background:#141928; border:1px solid #1e2a42; border-radius:8px; padding:9px 12px; color:#e2e8f0; font-family:inherit; font-size:12px; outline:none; }}
  input:focus, select:focus {{ border-color:#22d3ee; }}
  .btn {{ padding:9px 18px; border-radius:8px; border:none; cursor:pointer; font-family:inherit; font-size:12px; font-weight:700; }}
  .btn-primary {{ background:#0891b2; color:#fff; border:1px solid #22d3ee; }}
  .btn-primary:hover {{ background:#22d3ee; color:#000; }}
  table {{ width:100%; border-collapse:collapse; }}
  th {{ font-size:10px; color:#475569; text-transform:uppercase; letter-spacing:1.5px; padding:10px 12px; text-align:left; border-bottom:1px solid #1e2a42; }}
  td {{ padding:11px 12px; border-bottom:1px solid rgba(30,42,66,.5); }}
  .role-badge {{ padding:3px 10px; border-radius:5px; font-size:10px; font-weight:700; }}
  .role-admin {{ background:rgba(99,102,241,.15); color:#818cf8; border:1px solid rgba(99,102,241,.3); }}
  .role-staff {{ background:rgba(34,211,238,.1); color:#22d3ee; border:1px solid rgba(34,211,238,.2); }}
  .btn-sm {{ padding:4px 12px; border-radius:6px; border:none; cursor:pointer; font-family:inherit; font-size:10px; font-weight:700; background:transparent; color:#ef4444; border:1px solid rgba(239,68,68,.3); }}
  .btn-sm:hover {{ background:rgba(239,68,68,.1); }}
  .msg-box {{ padding:10px 14px; border-radius:8px; font-size:11px; font-weight:700; margin-bottom:16px; }}
  .msg-ok {{ background:rgba(16,185,129,.1); color:#10b981; border:1px solid rgba(16,185,129,.3); }}
  .msg-err {{ background:rgba(239,68,68,.1); color:#ef4444; border:1px solid rgba(239,68,68,.3); }}
</style>
</head>
<body>
<div class="header">
  <div><div class="title">👥 USER MANAGEMENT</div><div class="sub">LOGGED IN AS: {session['name'].upper()} ({session['role'].upper()})</div></div>
  <a href="/" class="back">← BACK TO INVENTORY</a>
</div>
{msg_block}
<div class="card">
  <div class="card-title">➕ Add New User</div>
  <form method="POST" action="/users/add">
    <div class="form-row">
      <div><label>Username</label><input name="username" placeholder="e.g. jdelacruz" required></div>
      <div><label>Full Name</label><input name="name" placeholder="e.g. Juan Dela Cruz" required></div>
      <div><label>Password</label><input type="password" name="password" placeholder="Min. 6 characters" required></div>
      <div><label>Role</label>
        <select name="role">
          <option value="staff">Staff — View/Add/Edit</option>
          <option value="admin">Admin — Full Access</option>
        </select>
      </div>
      <div><label>&nbsp;</label><button type="submit" class="btn btn-primary">ADD USER</button></div>
    </div>
  </form>
</div>
<div class="card">
  <div class="card-title">📋 Current Users</div>
  <table>
    <thead><tr><th>Username</th><th>Full Name</th><th>Role</th><th>Action</th></tr></thead>
    <tbody>{rows}</tbody>
  </table>
</div>
<script>
function deleteUser(username) {{
  if (!confirm('Delete user "' + username + '"? This cannot be undone.')) return;
  fetch('/users/delete', {{method:'POST', headers:{{'Content-Type':'application/json'}}, body: JSON.stringify({{username}})}})
    .then(r => r.json()).then(d => {{ if (d.ok) location.reload(); else alert('Error: ' + d.error); }});
}}
</script>
</body>
</html>"""

# ─── Constants ────────────────────────────────────────────────────────────────
SYSTEMS = [
    "EPORTAL", "FOA MODULE", "CRPF", "ELECTRONIC LIBRARY SYSTEM",
    "LOANS MODULE", "ROPA MODULE", "HR MODULE", "ACCOUNTING MODULE",
    "TREASURY MODULE", "COMPLIANCE MODULE", "LOANS AND DEPOSIT LIBRARY SYSTEM",
    "DEPOSIT MODULE", "SMS MODULE", "INSTAFIN"
]

BRANCHES = [
    "HEAD OFFICE", "BRANCH 1", "BRANCH 2", "BRANCH 3", "BRANCH 4",
    "BRANCH 5", "BRANCH 6", "BRANCH 7", "BRANCH 8"
]

UNIT_TYPES = [
    "LAPTOP", "DESKTOP", "TABLET", "PRINTER", "SCANNER",
    "SERVER", "SWITCH", "ROUTER", "UPS", "MONITOR", "OTHER"
]

TELCOS = ["GLOBE", "SMART", "DITO", "CONVERGE", "PLDT", "SUN", "TNT", "OTHER"]

OS_OPTIONS = [
    "WINDOWS 11", "WINDOWS 10", "WINDOWS 8.1", "WINDOWS 7",
    "MACOS VENTURA", "MACOS MONTEREY", "UBUNTU 22.04", "UBUNTU 20.04",
    "CENTOS 7", "RED HAT ENTERPRISE", "OTHER"
]

# ─── HTML Template ─────────────────────────────────────────────────────────────
def build_html(records, session=None):
    user_name = session["name"] if session else "GUEST"
    user_role = session["role"] if session else "staff"
    admin_link = '<a href="/users" style="padding:7px 14px;border-radius:8px;background:#1a2035;border:1px solid #2a3a5a;color:#94a3b8;font-size:11px;font-weight:700;text-decoration:none;font-family:inherit;">👥 USERS</a>' if user_role == "admin" else ""
    today = datetime.today().strftime("%Y-%m-%d")
    now_str = datetime.today().strftime("%b %d, %Y").upper()

    # Stats
    total = len(records)
    laptops = sum(1 for r in records if r.get("unitType") == "LAPTOP")
    branches = len(set(r.get("branch","") for r in records if r.get("branch")))
    with_access = sum(1 for r in records if any(r.get("systemAccess", {}).values()))

    # Duplicate detection
    serial_counts = {}
    for r in records:
        sn = r.get("serialNumber","")
        serial_counts[sn] = serial_counts.get(sn, 0) + 1

    # Build table rows
    rows_html = ""
    for r in records:
        rid = r.get("id","")
        sn = r.get("serialNumber","")
        is_dup = serial_counts.get(sn, 0) > 1
        dup_badge = '<span class="dup-badge">⚠ DUP</span>' if is_dup else ""
        access_count = sum(1 for v in r.get("systemAccess", {}).values() if v)
        access_badge = (
            f'<span class="badge badge-green">{access_count}/{len(SYSTEMS)}</span>'
            if access_count > 0 else '<span class="badge badge-gray">NONE</span>'
        )
        telco = r.get("telco1","—")
        if r.get("telco2"): telco += f' / {r.get("telco2")}'
        rows_html += f"""
        <tr data-branch="{r.get('branch','')}" data-type="{r.get('unitType','')}"
            data-search="{r.get('user','').lower()} {sn.lower()} {r.get('branch','').lower()}">
          <td>{r.get('date','')}</td>
          <td><strong>{r.get('user','')}</strong></td>
          <td>{r.get('branch','')}</td>
          <td><span class="badge badge-blue">{r.get('unitType','')}</span></td>
          <td>{sn}{dup_badge}</td>
          <td class="small">{r.get('os','') or '—'}</td>
          <td>{access_badge}</td>
          <td class="small">{telco}</td>
          <td>
            <div class="actions">
              <button class="btn-sm btn-view" onclick="viewRecord('{rid}')">VIEW</button>
              <button class="btn-sm btn-edit" onclick="editRecord('{rid}')">EDIT</button>
              <button class="btn-sm btn-del" onclick="confirmDelete('{rid}')">DEL</button>
            </div>
          </td>
        </tr>"""

    # Branch options
    branch_opts = "".join(f'<option value="{b}">{b}</option>' for b in BRANCHES)
    unit_opts = "".join(f'<option value="{u}">{u}</option>' for u in UNIT_TYPES)
    telco_opts = "".join(f'<option value="{t}">{t}</option>' for t in TELCOS)
    os_opts = "".join(f'<option value="{o}">{o}</option>' for o in OS_OPTIONS)
    system_checkboxes = "".join(
        f'<label class="sys-check" id="sys_wrap_{i}"><input type="checkbox" name="sys_{i}" value="{s}"> {s}</label>'
        for i, s in enumerate(SYSTEMS)
    )

    # Pre-build table block (avoids backslash-in-f-string for older Python 3.x)
    thead = (
        '<table><thead><tr>'
        '<th onclick="sortTable(\'date\')">DATE</th>'
        '<th onclick="sortTable(\'user\')">USER</th>'
        '<th onclick="sortTable(\'branch\')">BRANCH</th>'
        '<th>TYPE</th>'
        '<th onclick="sortTable(\'serial\')">SERIAL NO.</th>'
        '<th>OS</th><th>ACCESS</th><th>TELCO</th><th>ACTIONS</th>'
        '</tr></thead>'
    )
    empty_block = (
        '<div class="empty">'
        '<div class="empty-icon">📋</div>'
        '<div class="empty-title">NO RECORDS FOUND</div>'
        '<div>Add your first device record to get started.</div>'
        '</div>'
    )
    table_block = (
        thead + '<tbody id="tableBody">' + rows_html + '</tbody></table>'
        if total > 0 else empty_block
    )

    # Serialize records for JS
    records_json = json.dumps(records)

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>IT Operations — Device Inventory</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600;700&display=swap');
  :root {{
    --bg: #0a0e17; --bg2: #0f1420; --bg3: #141928; --bg4: #1a2035;
    --border: #1e2a42; --border2: #2a3a5a;
    --cyan: #22d3ee; --cyan2: #0891b2; --cyan-dim: #0e4a5c;
    --green: #10b981; --green-dim: #064e3b;
    --red: #ef4444; --red-dim: #450a0a;
    --amber: #f59e0b; --amber-dim: #451a03;
    --blue: #3b82f6; --blue-dim: #1e3a5f;
    --text: #e2e8f0; --text2: #94a3b8; --text3: #475569;
    --radius: 10px;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: 'JetBrains Mono', 'Courier New', monospace; background: var(--bg); color: var(--text); font-size: 13px; }}
  
  /* Header */
  .header {{ background: var(--bg2); border-bottom: 1px solid var(--border); padding: 12px 24px; display: flex; align-items: center; justify-content: space-between; position: sticky; top: 0; z-index: 100; }}
  .header-left {{ display: flex; align-items: center; gap: 12px; }}
  .logo {{ width: 36px; height: 36px; border-radius: 8px; background: rgba(34,211,238,.15); border: 1px solid rgba(34,211,238,.3); display: flex; align-items: center; justify-content: center; font-size: 18px; }}
  .sys-name {{ font-size: 9px; color: var(--text3); letter-spacing: 2px; text-transform: uppercase; }}
  .sys-title {{ font-size: 15px; font-weight: 700; color: var(--text); letter-spacing: 1px; }}
  .header-right {{ display: flex; align-items: center; gap: 10px; }}
  .date-badge {{ font-size: 10px; color: var(--text3); }}
  
  /* Buttons */
  .btn {{ padding: 8px 18px; border-radius: 8px; border: none; cursor: pointer; font-family: inherit; font-size: 12px; font-weight: 700; letter-spacing: 1px; transition: all .15s; }}
  .btn-primary {{ background: var(--cyan2); color: #fff; border: 1px solid var(--cyan); }}
  .btn-primary:hover {{ background: var(--cyan); color: #000; }}
  .btn-secondary {{ background: var(--bg4); color: var(--text2); border: 1px solid var(--border2); }}
  .btn-secondary:hover {{ background: var(--bg3); color: var(--text); }}
  .btn-sm {{ padding: 4px 10px; border-radius: 6px; border: none; cursor: pointer; font-family: inherit; font-size: 10px; font-weight: 700; letter-spacing: .5px; }}
  .btn-view {{ background: transparent; color: var(--cyan); border: 1px solid var(--cyan-dim); }}
  .btn-view:hover {{ background: var(--cyan-dim); }}
  .btn-edit {{ background: transparent; color: var(--amber); border: 1px solid var(--amber-dim); }}
  .btn-edit:hover {{ background: var(--amber-dim); }}
  .btn-del {{ background: transparent; color: var(--red); border: 1px solid var(--red-dim); }}
  .btn-del:hover {{ background: var(--red-dim); }}
  .btn-danger {{ background: var(--red-dim); color: var(--red); border: 1px solid var(--red); padding: 8px 20px; border-radius: 8px; cursor: pointer; font-family: inherit; font-size: 12px; font-weight: 700; }}
  .btn-danger:hover {{ background: #7f1d1d; }}

  /* Main */
  .main {{ max-width: 1400px; margin: 0 auto; padding: 24px; }}
  
  /* Stats */
  .stats {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 24px; }}
  .stat-card {{ background: var(--bg2); border: 1px solid var(--border); border-radius: var(--radius); padding: 16px; }}
  .stat-icon {{ font-size: 22px; margin-bottom: 6px; }}
  .stat-val {{ font-size: 28px; font-weight: 700; color: #fff; }}
  .stat-label {{ font-size: 9px; color: var(--text3); letter-spacing: 2px; text-transform: uppercase; margin-top: 2px; }}

  /* Filter bar */
  .filter-bar {{ display: flex; gap: 8px; margin-bottom: 16px; flex-wrap: wrap; align-items: center; }}
  .filter-bar input, .filter-bar select {{
    background: var(--bg2); border: 1px solid var(--border2); border-radius: 8px;
    padding: 7px 12px; color: var(--text); font-family: inherit; font-size: 12px;
    outline: none; transition: border-color .15s;
  }}
  .filter-bar input:focus, .filter-bar select:focus {{ border-color: var(--cyan); }}
  .filter-bar input {{ width: 220px; }}
  .record-count {{ margin-left: auto; font-size: 11px; color: var(--text3); }}

  /* Table */
  .table-wrap {{ overflow-x: auto; border-radius: var(--radius); border: 1px solid var(--border); }}
  table {{ width: 100%; border-collapse: collapse; }}
  thead tr {{ background: var(--bg2); }}
  th {{ padding: 12px 14px; text-align: left; font-size: 10px; color: var(--text3); text-transform: uppercase; letter-spacing: 1.5px; white-space: nowrap; border-bottom: 1px solid var(--border); cursor: pointer; user-select: none; }}
  th:hover {{ color: var(--cyan); }}
  td {{ padding: 11px 14px; border-bottom: 1px solid rgba(30,42,66,.6); vertical-align: middle; white-space: nowrap; }}
  tr:last-child td {{ border-bottom: none; }}
  tr:nth-child(even) {{ background: rgba(15,20,32,.5); }}
  tr:hover {{ background: rgba(34,211,238,.03); }}
  td.small {{ font-size: 11px; color: var(--text2); }}
  .actions {{ display: flex; gap: 6px; }}
  .dup-badge {{ margin-left: 6px; font-size: 10px; color: var(--red); font-weight: 700; }}

  /* Badges */
  .badge {{ padding: 3px 8px; border-radius: 5px; font-size: 10px; font-weight: 700; }}
  .badge-green {{ background: var(--green-dim); color: var(--green); border: 1px solid #064e3b; }}
  .badge-blue {{ background: var(--blue-dim); color: var(--blue); border: 1px solid #1d4ed8; }}
  .badge-gray {{ background: var(--bg4); color: var(--text3); border: 1px solid var(--border2); }}

  /* Empty state */
  .empty {{ text-align: center; padding: 80px 20px; color: var(--text3); }}
  .empty-icon {{ font-size: 48px; margin-bottom: 16px; }}
  .empty-title {{ font-size: 16px; font-weight: 700; margin-bottom: 6px; }}

  /* Modal */
  .overlay {{ display: none; position: fixed; inset: 0; background: rgba(0,0,0,.75); backdrop-filter: blur(4px); z-index: 200; align-items: center; justify-content: center; padding: 20px; }}
  .overlay.show {{ display: flex; }}
  .modal {{ background: var(--bg2); border: 1px solid var(--border2); border-radius: 16px; width: 100%; max-width: 800px; max-height: 90vh; overflow-y: auto; box-shadow: 0 25px 60px rgba(0,0,0,.6); }}
  .modal-header {{ display: flex; align-items: center; justify-content: space-between; padding: 18px 24px; border-bottom: 1px solid var(--border); position: sticky; top: 0; background: var(--bg2); z-index: 10; }}
  .modal-title {{ font-size: 14px; font-weight: 700; color: var(--cyan); letter-spacing: 1px; }}
  .modal-close {{ background: none; border: none; color: var(--text2); font-size: 22px; cursor: pointer; line-height: 1; padding: 0 4px; }}
  .modal-close:hover {{ color: #fff; }}
  .modal-body {{ padding: 24px; }}
  
  /* Form */
  .form-section {{ margin-bottom: 24px; }}
  .section-header {{ display: flex; align-items: center; gap: 8px; margin-bottom: 12px; }}
  .section-title {{ font-size: 10px; font-weight: 700; color: var(--cyan); text-transform: uppercase; letter-spacing: 2px; }}
  .section-line {{ flex: 1; height: 1px; background: var(--border); }}
  .form-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }}
  .form-grid.single {{ grid-template-columns: 1fr; }}
  .field {{ display: flex; flex-direction: column; gap: 4px; }}
  .field.full {{ grid-column: 1 / -1; }}
  .field label {{ font-size: 10px; font-weight: 700; color: var(--text3); text-transform: uppercase; letter-spacing: 1px; }}
  .field input, .field select {{
    background: var(--bg3); border: 1px solid var(--border2); border-radius: 8px;
    padding: 8px 12px; color: var(--text); font-family: inherit; font-size: 13px;
    outline: none; transition: border-color .15s; text-transform: uppercase;
  }}
  .field input::placeholder {{ text-transform: none; color: var(--text3); }}
  .field input:focus, .field select:focus {{ border-color: var(--cyan); box-shadow: 0 0 0 2px rgba(34,211,238,.1); }}
  .field input.error, .field select.error {{ border-color: var(--red); }}
  .field .err-msg {{ font-size: 10px; color: var(--red); }}
  .field .hint {{ font-size: 10px; color: var(--text3); }}
  .dup-warning {{ font-size: 11px; color: var(--red); margin-top: 4px; font-weight: 700; }}

  /* System checkboxes */
  .sys-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }}
  .sys-check {{ display: flex; align-items: center; gap: 8px; padding: 8px 10px; border-radius: 8px; border: 1px solid var(--border2); cursor: pointer; font-size: 11px; font-weight: 700; color: var(--text3); transition: all .15s; }}
  .sys-check:hover {{ border-color: var(--border2); background: var(--bg3); }}
  .sys-check input {{ accent-color: var(--cyan); width: 14px; height: 14px; }}
  .sys-check.checked {{ background: rgba(34,211,238,.08); border-color: var(--cyan-dim); color: var(--cyan); }}

  /* View record grid */
  .view-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-bottom: 20px; }}
  .view-item {{ background: var(--bg3); border-radius: 8px; padding: 12px; }}
  .view-label {{ font-size: 9px; color: var(--text3); letter-spacing: 1.5px; text-transform: uppercase; margin-bottom: 4px; }}
  .view-val {{ font-size: 13px; font-weight: 700; color: #fff; }}
  .access-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }}
  .access-item {{ display: flex; align-items: center; gap: 6px; padding: 6px 10px; border-radius: 6px; font-size: 10px; font-weight: 700; }}
  .access-yes {{ background: rgba(16,185,129,.12); color: var(--green); border: 1px solid rgba(16,185,129,.3); }}
  .access-no {{ background: var(--bg4); color: var(--text3); border: 1px solid var(--border); }}

  /* Toast */
  .toast {{ position: fixed; top: 20px; right: 20px; z-index: 999; padding: 12px 18px; border-radius: 8px; font-size: 12px; font-weight: 700; display: none; border: 1px solid; }}
  .toast.show {{ display: block; animation: slide-in .2s ease; }}
  .toast.success {{ background: var(--green-dim); color: var(--green); border-color: rgba(16,185,129,.4); }}
  .toast.error {{ background: var(--red-dim); color: var(--red); border-color: rgba(239,68,68,.4); }}
  @keyframes slide-in {{ from {{ transform: translateX(20px); opacity: 0; }} to {{ transform: translateX(0); opacity: 1; }} }}

  /* Delete confirm */
  .delete-confirm {{ text-align: center; padding: 20px; }}
  .delete-confirm .warn-icon {{ font-size: 48px; margin-bottom: 16px; }}
  .delete-confirm p {{ color: var(--text2); margin-bottom: 20px; }}
  .delete-confirm .btns {{ display: flex; gap: 10px; justify-content: center; }}

  /* Export bar */
  .toolbar {{ display: flex; justify-content: flex-end; margin-bottom: 12px; }}

  @media (max-width: 768px) {{
    .stats {{ grid-template-columns: 1fr 1fr; }}
    .form-grid {{ grid-template-columns: 1fr; }}
    .sys-grid {{ grid-template-columns: 1fr 1fr; }}
    .access-grid {{ grid-template-columns: 1fr 1fr; }}
    .view-grid {{ grid-template-columns: 1fr; }}
  }}
</style>
</head>
<body>

<!-- Header -->
<div class="header">
  <div class="header-left">
    <div class="logo">⚙</div>
    <div>
      <div class="sys-name">IT Operations</div>
      <div class="sys-title">DEVICE INVENTORY SYSTEM</div>
    </div>
  </div>
  <div class="header-right">
    <span class="date-badge">{now_str}</span>
    <span style="font-size:10px;color:#475569;border:1px solid #1e2a42;padding:5px 10px;border-radius:6px;">👤 {user_name.upper()}</span>
    {admin_link}
    <a href="/logout" style="padding:7px 14px;border-radius:8px;background:#1a2035;border:1px solid #2a3a5a;color:#94a3b8;font-size:11px;font-weight:700;text-decoration:none;">LOGOUT</a>
    <button class="btn btn-primary" onclick="showAddModal()">+ ADD RECORD</button>
  </div>
</div>

<!-- Toast -->
<div class="toast" id="toast"></div>

<div class="main">
  <!-- Stats -->
  <div class="stats">
    <div class="stat-card"><div class="stat-icon">💻</div><div class="stat-val">{total}</div><div class="stat-label">Total Devices</div></div>
    <div class="stat-card"><div class="stat-icon">🖥</div><div class="stat-val">{laptops}</div><div class="stat-label">Laptops</div></div>
    <div class="stat-card"><div class="stat-icon">🏢</div><div class="stat-val">{branches}</div><div class="stat-label">Branches</div></div>
    <div class="stat-card"><div class="stat-icon">🔐</div><div class="stat-val">{with_access}</div><div class="stat-label">With Access</div></div>
  </div>

  <!-- Toolbar -->
  <div class="toolbar">
    <button class="btn btn-secondary" onclick="exportCSV()">⬇ EXPORT EXCEL</button>
  </div>

  <!-- Filter bar -->
  <div class="filter-bar">
    <input type="text" id="searchInput" placeholder="Search user, serial, branch..." oninput="filterTable()">
    <select id="filterBranch" onchange="filterTable()">
      <option value="">ALL BRANCHES</option>
      {branch_opts}
    </select>
    <select id="filterType" onchange="filterTable()">
      <option value="">ALL UNIT TYPES</option>
      {unit_opts}
    </select>
    <span class="record-count" id="recordCount">{total} RECORD{'S' if total != 1 else ''}</span>
  </div>

  <!-- Table -->
  <div class="table-wrap">
    {table_block}
  </div>
</div>

<!-- ═══ ADD / EDIT MODAL ═══ -->
<div class="overlay" id="addModal">
  <div class="modal">
    <div class="modal-header">
      <span class="modal-title" id="modalTitle">➕ NEW DEVICE RECORD</span>
      <button class="modal-close" onclick="closeModal('addModal')">&times;</button>
    </div>
    <div class="modal-body">
      <form id="recordForm">
        <input type="hidden" id="editId">

        <!-- Default Info -->
        <div class="form-section">
          <div class="section-header">
            <span>📋</span><span class="section-title">Default Information</span><div class="section-line"></div>
          </div>
          <div class="form-grid">
            <div class="field">
              <label>Date *</label>
              <input type="date" id="fDate" value="{today}" required>
              <span class="err-msg" id="err-date"></span>
            </div>
            <div class="field">
              <label>User / Personnel *</label>
              <input type="text" id="fUser" placeholder="Full name" required oninput="this.value=this.value.toUpperCase()">
              <span class="err-msg" id="err-user"></span>
            </div>
            <div class="field">
              <label>Branch *</label>
              <select id="fBranch" required>
                <option value="">SELECT BRANCH</option>
                {branch_opts}
              </select>
              <span class="err-msg" id="err-branch"></span>
            </div>
            <div class="field">
              <label>Unit Type *</label>
              <select id="fUnitType" required>
                <option value="">SELECT TYPE</option>
                {unit_opts}
              </select>
              <span class="err-msg" id="err-unit"></span>
            </div>
            <div class="field full">
              <label>Serial Number *</label>
              <input type="text" id="fSerial" placeholder="ENTER SERIAL NUMBER" required
                oninput="this.value=this.value.toUpperCase(); checkDuplicate(this.value)">
              <span class="dup-warning" id="dupWarn" style="display:none">⚠ DUPLICATE SERIAL NUMBER DETECTED</span>
              <span class="err-msg" id="err-serial"></span>
            </div>
          </div>
        </div>

        <!-- Hardware -->
        <div class="form-section">
          <div class="section-header">
            <span>🔧</span><span class="section-title">Hardware Information</span><div class="section-line"></div>
          </div>
          <div class="form-grid">
            <div class="field">
              <label>Date of Acquisition</label>
              <input type="date" id="fAcqDate">
            </div>
          </div>
        </div>

        <!-- Software -->
        <div class="form-section">
          <div class="section-header">
            <span>💿</span><span class="section-title">Software / OS Information</span><div class="section-line"></div>
          </div>
          <div class="form-grid">
            <div class="field full">
              <label>Operating System</label>
              <select id="fOS">
                <option value="">SELECT OS</option>
                {os_opts}
              </select>
            </div>
          </div>
        </div>

        <!-- System Access -->
        <div class="form-section">
          <div class="section-header">
            <span>🔐</span><span class="section-title">System Access</span>
            <div class="section-line"></div>
            <span style="font-size:10px;color:var(--text3)" id="accessCounter">0/{len(SYSTEMS)} SELECTED</span>
          </div>
          <div class="sys-grid">
            {system_checkboxes}
          </div>
        </div>

        <!-- FR Connectivity -->
        <div class="form-section">
          <div class="section-header">
            <span>📡</span><span class="section-title">FR Connectivity</span><div class="section-line"></div>
          </div>
          <div class="form-grid">
            <div class="field">
              <label>Primary Telco</label>
              <select id="fTelco1">
                <option value="">SELECT TELCO</option>
                {telco_opts}
              </select>
            </div>
            <div class="field">
              <label>Secondary Telco (2nd)</label>
              <select id="fTelco2">
                <option value="">SELECT TELCO</option>
                {telco_opts}
              </select>
            </div>
            <div class="field full">
              <label>Branch Speed (Mbps)</label>
              <input type="text" id="fSpeed" placeholder="e.g. 100MBPS" oninput="this.value=this.value.toUpperCase()">
              <span class="hint">⚠ Branch speed applies uniformly to all personnel in the same branch.</span>
            </div>
          </div>
        </div>

        <div style="display:flex;gap:10px;padding-top:8px">
          <button type="button" class="btn btn-primary" style="flex:1" onclick="submitRecord()">SAVE RECORD</button>
          <button type="button" class="btn btn-secondary" onclick="closeModal('addModal')">CANCEL</button>
        </div>
      </form>
    </div>
  </div>
</div>

<!-- ═══ VIEW MODAL ═══ -->
<div class="overlay" id="viewModal">
  <div class="modal">
    <div class="modal-header">
      <span class="modal-title" id="viewTitle">RECORD DETAILS</span>
      <button class="modal-close" onclick="closeModal('viewModal')">&times;</button>
    </div>
    <div class="modal-body" id="viewBody"></div>
  </div>
</div>

<!-- ═══ DELETE CONFIRM MODAL ═══ -->
<div class="overlay" id="deleteModal">
  <div class="modal" style="max-width:400px">
    <div class="modal-header">
      <span class="modal-title">CONFIRM DELETE</span>
      <button class="modal-close" onclick="closeModal('deleteModal')">&times;</button>
    </div>
    <div class="modal-body">
      <div class="delete-confirm">
        <div class="warn-icon">⚠️</div>
        <p>Are you sure you want to delete this record? This action cannot be undone.</p>
        <div class="btns">
          <button class="btn-danger" id="confirmDeleteBtn">DELETE</button>
          <button class="btn btn-secondary" onclick="closeModal('deleteModal')">CANCEL</button>
        </div>
      </div>
    </div>
  </div>
</div>

<script>
const RECORDS = {records_json};
const SYSTEMS = {json.dumps(SYSTEMS)};
let currentDeleteId = null;

// ─── Duplicate check ───────────────────────────────────────────────────────
function checkDuplicate(val) {{
  const editId = document.getElementById('editId').value;
  const dup = RECORDS.some(r => r.serialNumber === val.toUpperCase() && r.id !== editId);
  document.getElementById('dupWarn').style.display = dup ? 'block' : 'none';
}}

// ─── Access counter ────────────────────────────────────────────────────────
function updateAccessCounter() {{
  const checked = document.querySelectorAll('.sys-check input:checked').length;
  document.getElementById('accessCounter').textContent = checked + '/' + SYSTEMS.length + ' SELECTED';
  document.querySelectorAll('.sys-check').forEach(label => {{
    const inp = label.querySelector('input');
    label.classList.toggle('checked', inp.checked);
  }});
}}
document.querySelectorAll('.sys-check input').forEach(cb => {{
  cb.addEventListener('change', updateAccessCounter);
}});

// ─── Modal helpers ─────────────────────────────────────────────────────────
function showModal(id) {{ document.getElementById(id).classList.add('show'); }}
function closeModal(id) {{ document.getElementById(id).classList.remove('show'); }}
document.querySelectorAll('.overlay').forEach(o => {{
  o.addEventListener('click', e => {{ if (e.target === o) o.classList.remove('show'); }});
}});

// ─── Toast ─────────────────────────────────────────────────────────────────
function toast(msg, type='success') {{
  const t = document.getElementById('toast');
  t.textContent = (type === 'success' ? '✓ ' : '⚠ ') + msg;
  t.className = 'toast show ' + type;
  setTimeout(() => t.classList.remove('show'), 3000);
}}

// ─── Add record modal ──────────────────────────────────────────────────────
function showAddModal() {{
  document.getElementById('modalTitle').textContent = '➕ NEW DEVICE RECORD';
  document.getElementById('recordForm').reset();
  document.getElementById('editId').value = '';
  document.getElementById('fDate').value = new Date().toISOString().split('T')[0];
  document.getElementById('dupWarn').style.display = 'none';
  document.querySelectorAll('.err-msg').forEach(e => e.textContent = '');
  updateAccessCounter();
  showModal('addModal');
}}

// ─── Edit record ───────────────────────────────────────────────────────────
function editRecord(id) {{
  const r = RECORDS.find(x => x.id === id);
  if (!r) return;
  document.getElementById('modalTitle').textContent = '✏ EDIT RECORD';
  document.getElementById('editId').value = id;
  document.getElementById('fDate').value = r.date || '';
  document.getElementById('fUser').value = r.user || '';
  document.getElementById('fBranch').value = r.branch || '';
  document.getElementById('fUnitType').value = r.unitType || '';
  document.getElementById('fSerial').value = r.serialNumber || '';
  document.getElementById('fAcqDate').value = r.acquisitionDate || '';
  document.getElementById('fOS').value = r.os || '';
  document.getElementById('fTelco1').value = r.telco1 || '';
  document.getElementById('fTelco2').value = r.telco2 || '';
  document.getElementById('fSpeed').value = r.branchSpeed || '';
  document.querySelectorAll('.sys-check input').forEach(cb => {{
    cb.checked = !!(r.systemAccess && r.systemAccess[cb.value]);
  }});
  document.getElementById('dupWarn').style.display = 'none';
  document.querySelectorAll('.err-msg').forEach(e => e.textContent = '');
  updateAccessCounter();
  showModal('addModal');
}}

// ─── Submit record ─────────────────────────────────────────────────────────
function submitRecord() {{
  let valid = true;
  const setErr = (id, msg) => {{ document.getElementById(id).textContent = msg; valid = false; }};
  document.querySelectorAll('.err-msg').forEach(e => e.textContent = '');

  const date = document.getElementById('fDate').value;
  const user = document.getElementById('fUser').value.trim().toUpperCase();
  const branch = document.getElementById('fBranch').value;
  const unitType = document.getElementById('fUnitType').value;
  const serial = document.getElementById('fSerial').value.trim().toUpperCase();

  if (!date) setErr('err-date', 'Required');
  if (!user) setErr('err-user', 'Required');
  if (!branch) setErr('err-branch', 'Required');
  if (!unitType) setErr('err-unit', 'Required');
  if (!serial) setErr('err-serial', 'Required');

  if (!valid) return;

  const systemAccess = {{}};
  document.querySelectorAll('.sys-check input').forEach(cb => {{
    systemAccess[cb.value] = cb.checked;
  }});

  const payload = {{
    id: document.getElementById('editId').value || null,
    date, user, branch, unitType, serialNumber: serial,
    acquisitionDate: document.getElementById('fAcqDate').value,
    os: document.getElementById('fOS').value,
    systemAccess,
    telco1: document.getElementById('fTelco1').value,
    telco2: document.getElementById('fTelco2').value,
    branchSpeed: document.getElementById('fSpeed').value.toUpperCase(),
  }};

  fetch('/api/save', {{ method:'POST', headers:{{'Content-Type':'application/json'}}, body: JSON.stringify(payload) }})
    .then(r => r.json()).then(d => {{
      if (d.ok) {{ toast(payload.id ? 'Record updated.' : 'Record saved.'); setTimeout(() => location.reload(), 800); }}
      else toast('Error: ' + d.error, 'error');
    }});
}}

// ─── View record ───────────────────────────────────────────────────────────
function viewRecord(id) {{
  const r = RECORDS.find(x => x.id === id);
  if (!r) return;
  document.getElementById('viewTitle').textContent = 'RECORD — ' + r.serialNumber;
  const fields = [
    ['DATE', r.date], ['USER', r.user], ['BRANCH', r.branch],
    ['UNIT TYPE', r.unitType], ['SERIAL NUMBER', r.serialNumber],
    ['ACQUISITION DATE', r.acquisitionDate || '—'],
    ['OPERATING SYSTEM', r.os || '—'],
    ['PRIMARY TELCO', r.telco1 || '—'],
    ['SECONDARY TELCO', r.telco2 || '—'],
    ['BRANCH SPEED', r.branchSpeed || '—'],
  ];
  const grid = fields.map(([k,v]) =>
    `<div class="view-item"><div class="view-label">${{k}}</div><div class="view-val">${{v}}</div></div>`
  ).join('');
  const accessItems = SYSTEMS.map(s => {{
    const has = r.systemAccess && r.systemAccess[s];
    return `<div class="access-item ${{has ? 'access-yes' : 'access-no'}}">${{has ? '✓' : '✗'}} ${{s}}</div>`;
  }}).join('');
  document.getElementById('viewBody').innerHTML = `
    <div class="view-grid">${{grid}}</div>
    <div style="margin-bottom:8px">
      <div class="view-label" style="margin-bottom:8px">SYSTEM ACCESS</div>
      <div class="access-grid">${{accessItems}}</div>
    </div>`;
  showModal('viewModal');
}}

// ─── Delete ────────────────────────────────────────────────────────────────
function confirmDelete(id) {{
  currentDeleteId = id;
  document.getElementById('confirmDeleteBtn').onclick = () => {{
    fetch('/api/delete', {{ method:'POST', headers:{{'Content-Type':'application/json'}}, body: JSON.stringify({{id}}) }})
      .then(r => r.json()).then(d => {{
        if (d.ok) {{ toast('Record deleted.', 'error'); setTimeout(() => location.reload(), 800); }}
        else toast('Error deleting.', 'error');
        closeModal('deleteModal');
      }});
  }};
  showModal('deleteModal');
}}

// ─── Filter ────────────────────────────────────────────────────────────────
function filterTable() {{
  const q = document.getElementById('searchInput').value.toLowerCase();
  const b = document.getElementById('filterBranch').value;
  const t = document.getElementById('filterType').value;
  const rows = document.querySelectorAll('#tableBody tr');
  let visible = 0;
  rows.forEach(row => {{
    const search = row.dataset.search || '';
    const branch = row.dataset.branch || '';
    const type = row.dataset.type || '';
    const show = (!q || search.includes(q)) && (!b || branch === b) && (!t || type === t);
    row.style.display = show ? '' : 'none';
    if (show) visible++;
  }});
  document.getElementById('recordCount').textContent = visible + ' RECORD' + (visible !== 1 ? 'S' : '');
}}

// ─── Sort ─────────────────────────────────────────────────────────────────
let sortState = {{col: null, dir: 'asc'}};
function sortTable(col) {{
  const tbody = document.getElementById('tableBody');
  if (!tbody) return;
  if (sortState.col === col) sortState.dir = sortState.dir === 'asc' ? 'desc' : 'asc';
  else {{ sortState.col = col; sortState.dir = 'asc'; }}
  const rows = Array.from(tbody.querySelectorAll('tr'));
  const colMap = {{date:0, user:1, branch:2, serial:4}};
  const ci = colMap[col] ?? 0;
  rows.sort((a, b) => {{
    const av = a.cells[ci]?.textContent.trim() || '';
    const bv = b.cells[ci]?.textContent.trim() || '';
    return sortState.dir === 'asc' ? av.localeCompare(bv) : bv.localeCompare(av);
  }});
  rows.forEach(r => tbody.appendChild(r));
}}

// ─── CSV Export ────────────────────────────────────────────────────────────
function exportCSV() {{
  fetch('/api/export').then(r => r.blob()).then(blob => {{
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'it_inventory_' + new Date().toISOString().split('T')[0] + '.csv';
    a.click();
  }});
}}
</script>
</body>
</html>"""

# ─── HTTP Handler ─────────────────────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass  # Suppress default logging

    def redirect(self, path):
        self.send_response(302)
        self.send_header("Location", path)
        self.end_headers()

    def send_html(self, html, status=200):
        encoded = html.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write(encoded)

    def send_json(self, data):
        out = json.dumps(data).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        self.wfile.write(out)

    def get_session(self):
        return get_session(self.headers.get("Cookie", ""))

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        session = self.get_session()

        # ── Login page (public) ──
        if path == "/login":
            self.send_html(build_login_html())
            return

        # ── Logout ──
        if path == "/logout":
            delete_session(self.headers.get("Cookie", ""))
            self.send_response(302)
            self.send_header("Set-Cookie", "session=; Max-Age=0; Path=/")
            self.send_header("Location", "/login")
            self.end_headers()
            return

        # ── Auth wall ──
        if not session:
            self.redirect("/login")
            return

        # ── Main inventory page ──
        if path == "/" or path == "/index.html":
            records = load_data()
            self.send_html(build_html(records, session))

        # ── User management (admin only) ──
        elif path == "/users":
            if session["role"] != "admin":
                self.send_html("<h2 style='color:red;font-family:monospace;padding:40px'>Access Denied</h2>", 403)
                return
            self.send_html(build_users_html(session))

        # ── Excel Export ──
        elif path == "/api/export":
            records = load_data()
            try:
                from openpyxl import Workbook
                from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
                from openpyxl.utils import get_column_letter

                def thin_border():
                    s = Side(style='thin', color='BFBFBF')
                    return Border(left=s, right=s, top=s, bottom=s)
                def header_border():
                    s = Side(style='medium', color='1F4E79')
                    return Border(left=s, right=s, top=s, bottom=s)

                DARK_BLUE  = PatternFill('solid', fgColor='1F4E79')
                MED_BLUE   = PatternFill('solid', fgColor='2E75B6')
                TEAL       = PatternFill('solid', fgColor='215868')
                ALT_ROW    = PatternFill('solid', fgColor='F2F8FF')
                WHITE_FILL = PatternFill('solid', fgColor='FFFFFF')
                YES_FILL   = PatternFill('solid', fgColor='C6EFCE')
                NO_FILL    = PatternFill('solid', fgColor='FFCCCC')
                YES_FONT   = Font(name='Arial', size=8, bold=True, color='276221')
                NO_FONT    = Font(name='Arial', size=8, bold=True, color='9C0006')
                DATA_FONT  = Font(name='Arial', size=8)
                DATA_FONT_B= Font(name='Arial', size=8, bold=True)
                COL_HDR_FONT = Font(name='Arial', bold=True, size=8, color='FFFFFF')
                GRP_HDR_FONT = Font(name='Arial', bold=True, size=9, color='FFFFFF')
                CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
                LEFT   = Alignment(horizontal='left',   vertical='center', wrap_text=True)

                COL_NO=1; COL_DATE=2; COL_USER=3; COL_BRANCH=4
                COL_TYPE=5; COL_SERIAL=6; COL_ACQDT=7; COL_OS=8
                COL_SYS_START=9; COL_SYS_END=COL_SYS_START+len(SYSTEMS)-1
                COL_TELCO1=COL_SYS_END+1; COL_TELCO2=COL_SYS_END+2
                COL_SPEED=COL_SYS_END+3; TOTAL_COLS=COL_SPEED

                wb = Workbook()
                ws = wb.active
                ws.title = "SUCH MASTERLIST"
                ws.sheet_view.showGridLines = False

                # Row 1 – Title
                ws.row_dimensions[1].height = 32
                ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=TOTAL_COLS)
                c = ws.cell(1,1,"SYSTEM USER COMPUTER HARDWARE (SUCH) — IT OPERATIONS INVENTORY")
                c.font = Font(name='Arial', bold=True, size=14, color='FFFFFF')
                c.fill = DARK_BLUE; c.alignment = CENTER

                # Row 2 – Subtitle
                ws.row_dimensions[2].height = 18
                ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=TOTAL_COLS)
                c = ws.cell(2,1, f"Generated: {datetime.today().strftime('%B %d, %Y').upper()}  |  Total Records: {len(records)}")
                c.font = Font(name='Arial', italic=True, size=9, color='BDD7EE')
                c.fill = DARK_BLUE; c.alignment = CENTER

                # Row 3 – Group headers
                ws.row_dimensions[3].height = 22
                groups = [
                    (COL_NO,COL_NO,""), (COL_DATE,COL_SERIAL,"DEFAULT INFORMATION"),
                    (COL_ACQDT,COL_ACQDT,"HARDWARE"), (COL_OS,COL_OS,"SOFTWARE"),
                    (COL_SYS_START,COL_SYS_END,"SYSTEM ACCESS"),
                    (COL_TELCO1,COL_SPEED,"FR CONNECTIVITY"),
                ]
                for start, end, label in groups:
                    if start != end:
                        ws.merge_cells(start_row=3, start_column=start, end_row=3, end_column=end)
                    c = ws.cell(3, start, label)
                    c.fill = TEAL; c.font = GRP_HDR_FONT; c.alignment = CENTER
                    for col in range(start, end+1):
                        ws.cell(3, col).border = header_border()

                # Row 4 – Column headers
                ws.row_dimensions[4].height = 45
                col_headers = (
                    ["NO.", "DATE", "NAME", "BRANCH", "UNIT TYPE", "SERIAL NUMBER",
                     "DATE OF\nACQUISITION", "OPERATING\nSYSTEM"]
                    + SYSTEMS
                    + ["PRIMARY\nTELCO", "SECONDARY\nTELCO", "BRANCH\nSPEED"]
                )
                for i, hdr in enumerate(col_headers, 1):
                    c = ws.cell(4, i, hdr)
                    c.font = COL_HDR_FONT; c.fill = MED_BLUE
                    c.alignment = CENTER; c.border = thin_border()

                # Column widths
                for col, w in [(COL_NO,5),(COL_DATE,12),(COL_USER,24),(COL_BRANCH,16),
                               (COL_TYPE,10),(COL_SERIAL,18),(COL_ACQDT,12),(COL_OS,14),
                               (COL_TELCO1,10),(COL_TELCO2,10),(COL_SPEED,10)]:
                    ws.column_dimensions[get_column_letter(col)].width = w
                for col in range(COL_SYS_START, COL_SYS_END+1):
                    ws.column_dimensions[get_column_letter(col)].width = 12

                ws.freeze_panes = ws.cell(5, COL_USER)

                # Data rows
                for row_idx, r in enumerate(records, 1):
                    excel_row = row_idx + 4
                    ws.row_dimensions[excel_row].height = 16
                    fill = ALT_ROW if row_idx % 2 == 0 else WHITE_FILL

                    def cell(col, val, bold=False, center=False, _row=excel_row, _fill=fill):
                        c = ws.cell(_row, col, val)
                        c.font = DATA_FONT_B if bold else DATA_FONT
                        c.fill = _fill
                        c.alignment = CENTER if center else LEFT
                        c.border = thin_border()
                        return c

                    cell(COL_NO, row_idx, center=True)
                    cell(COL_DATE, r.get("date",""), center=True)
                    cell(COL_USER, r.get("user",""), bold=True)
                    cell(COL_BRANCH, r.get("branch",""), center=True)
                    cell(COL_TYPE, r.get("unitType",""), center=True)
                    cell(COL_SERIAL, r.get("serialNumber",""), bold=True)
                    cell(COL_ACQDT, r.get("acquisitionDate",""), center=True)
                    cell(COL_OS, r.get("os",""))

                    sa = r.get("systemAccess", {})
                    for i, sys_name in enumerate(SYSTEMS):
                        col = COL_SYS_START + i
                        has = sa.get(sys_name, False)
                        c = ws.cell(excel_row, col, "YES" if has else "NO")
                        c.font = YES_FONT if has else NO_FONT
                        c.fill = YES_FILL if has else NO_FILL
                        c.alignment = CENTER; c.border = thin_border()

                    cell(COL_TELCO1, r.get("telco1",""), center=True)
                    cell(COL_TELCO2, r.get("telco2",""), center=True)
                    cell(COL_SPEED,  r.get("branchSpeed",""), center=True)

                # Summary row
                if records:
                    sum_row = len(records) + 5
                    ws.row_dimensions[sum_row].height = 18
                    ws.merge_cells(start_row=sum_row, start_column=COL_NO, end_row=sum_row, end_column=COL_OS)
                    c = ws.cell(sum_row, COL_NO, f"TOTAL RECORDS: {len(records)}")
                    c.font = Font(name='Arial', bold=True, size=9, color='FFFFFF')
                    c.fill = DARK_BLUE; c.alignment = CENTER; c.border = header_border()
                    for col in range(COL_NO+1, COL_OS+1):
                        ws.cell(sum_row, col).fill = DARK_BLUE; ws.cell(sum_row, col).border = header_border()
                    for i, sys_name in enumerate(SYSTEMS):
                        col = COL_SYS_START + i
                        yes_count = sum(1 for r in records if r.get("systemAccess",{}).get(sys_name))
                        c = ws.cell(sum_row, col, f"{yes_count}/{len(records)}")
                        c.font = Font(name='Arial', bold=True, size=8, color='FFFFFF')
                        c.fill = MED_BLUE; c.alignment = CENTER; c.border = header_border()
                    for col in range(COL_TELCO1, COL_SPEED+1):
                        ws.cell(sum_row, col).fill = DARK_BLUE; ws.cell(sum_row, col).border = header_border()

                # Sheet 2 – Branch Summary
                ws2 = wb.create_sheet("BRANCH SUMMARY")
                ws2.sheet_view.showGridLines = False
                ws2.row_dimensions[1].height = 28
                ws2.merge_cells("A1:F1")
                c = ws2.cell(1,1,"BRANCH SUMMARY REPORT")
                c.font = Font(name='Arial', bold=True, size=13, color='FFFFFF')
                c.fill = DARK_BLUE; c.alignment = CENTER
                ws2.row_dimensions[2].height = 18
                for col, hdr in enumerate(["BRANCH","TOTAL DEVICES","LAPTOPS","DESKTOPS","WITH SYSTEM ACCESS","TELCO / SPEED"],1):
                    c = ws2.cell(2,col,hdr)
                    c.font = COL_HDR_FONT; c.fill = MED_BLUE; c.alignment = CENTER; c.border = thin_border()
                for col, w in [(1,20),(2,16),(3,12),(4,12),(5,20),(6,24)]:
                    ws2.column_dimensions[get_column_letter(col)].width = w
                branches = {}
                for r in records:
                    b = r.get("branch","UNKNOWN")
                    if b not in branches: branches[b] = []
                    branches[b].append(r)
                for bi, (branch, recs) in enumerate(sorted(branches.items()), 1):
                    er = bi + 2; fill = ALT_ROW if bi % 2 == 0 else WHITE_FILL
                    laptops  = sum(1 for r in recs if r.get("unitType")=="LAPTOP")
                    desktops = sum(1 for r in recs if r.get("unitType")=="DESKTOP")
                    w_access = sum(1 for r in recs if any(r.get("systemAccess",{}).values()))
                    telcos   = set(r.get("telco1","") for r in recs if r.get("telco1"))
                    speed    = next((r.get("branchSpeed","") for r in recs if r.get("branchSpeed")),"")
                    telco_str = " / ".join(sorted(telcos)) + (f"  {speed}" if speed else "")
                    for col, val, center in [(1,branch,False),(2,len(recs),True),(3,laptops,True),
                                            (4,desktops,True),(5,f"{w_access}/{len(recs)}",True),(6,telco_str,False)]:
                        c = ws2.cell(er,col,val)
                        c.font = DATA_FONT; c.fill = fill
                        c.alignment = CENTER if center else LEFT; c.border = thin_border()

                # Save to bytes
                xls_io = io.BytesIO()
                wb.save(xls_io)
                xls_bytes = xls_io.getvalue()
                fname = f"SUCH_INVENTORY_{datetime.today().strftime('%Y%m%d')}.xlsx"
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f"attachment; filename={fname}")
                self.end_headers()
                self.wfile.write(xls_bytes)
            except ImportError:
                # Fallback to CSV if openpyxl not installed
                output = io.StringIO()
                writer = csv.writer(output)
                headers = ["NO.","DATE","USER","BRANCH","UNIT TYPE","SERIAL NUMBER",
                           "ACQUISITION DATE","OS","TELCO 1","TELCO 2","BRANCH SPEED"] + SYSTEMS
                writer.writerow(headers)
                for i, r in enumerate(records, 1):
                    row = [i, r.get("date",""), r.get("user",""), r.get("branch",""),
                           r.get("unitType",""), r.get("serialNumber",""),
                           r.get("acquisitionDate",""), r.get("os",""),
                           r.get("telco1",""), r.get("telco2",""), r.get("branchSpeed",""),
                    ] + [("YES" if r.get("systemAccess",{}).get(s) else "NO") for s in SYSTEMS]
                    writer.writerow(row)
                csv_bytes = output.getvalue().encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/csv")
                self.send_header("Content-Disposition", "attachment; filename=it_inventory.csv")
                self.end_headers()
                self.wfile.write(csv_bytes)
        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length)
        parsed = urlparse(self.path)
        path = parsed.path
        content_type = self.headers.get("Content-Type", "")

        # ── Login form submit ──
        if path == "/login":
            params = parse_qs(body.decode())
            username = params.get("username", [""])[0].strip()
            password = params.get("password", [""])[0]
            user = authenticate(username, password)
            if user:
                token = create_session(user)
                self.send_response(302)
                self.send_header("Set-Cookie", f"session={token}; Path=/; HttpOnly; Max-Age={SESSION_HOURS*3600}")
                self.send_header("Location", "/")
                self.end_headers()
            else:
                self.send_html(build_login_html("Invalid username or password. Please try again."))
            return

        # ── Auth wall for all other POSTs ──
        session = self.get_session()
        if not session:
            self.send_json({"ok": False, "error": "Not authenticated"})
            return

        # ── Add user (admin only, form POST) ──
        if path == "/users/add":
            if session["role"] != "admin":
                self.send_html("<h2 style='color:red;font-family:monospace;padding:40px'>Access Denied</h2>", 403)
                return
            params = parse_qs(body.decode())
            uname = params.get("username", [""])[0].strip().lower()
            name  = params.get("name",     [""])[0].strip()
            pw    = params.get("password", [""])[0]
            role  = params.get("role",     ["staff"])[0]
            users = load_users()
            if any(u["username"] == uname for u in users):
                self.send_html(build_users_html(session, f"Error: Username '{uname}' already exists."))
                return
            if len(pw) < 6:
                self.send_html(build_users_html(session, "Error: Password must be at least 6 characters."))
                return
            users.append({"username": uname, "name": name, "password": hash_password(pw), "role": role})
            save_users(users)
            self.send_html(build_users_html(session, f"✓ User '{uname}' added successfully."))
            return

        # ── Delete user (admin only, JSON) ──
        if path == "/users/delete":
            if session["role"] != "admin":
                self.send_json({"ok": False, "error": "Access denied"})
                return
            try:
                payload = json.loads(body)
                uname = payload.get("username","")
                if uname == session["username"]:
                    self.send_json({"ok": False, "error": "Cannot delete your own account."})
                    return
                users = load_users()
                users = [u for u in users if u["username"] != uname]
                save_users(users)
                self.send_json({"ok": True})
            except Exception as e:
                self.send_json({"ok": False, "error": str(e)})
            return

        # ── Inventory API (JSON) ──
        try:
            payload = json.loads(body)
            records = load_data()

            if path == "/api/save":
                rid = payload.get("id")
                if rid:
                    records = [payload if r["id"] == rid else r for r in records]
                else:
                    payload["id"] = str(uuid.uuid4())
                    records.append(payload)
                save_data(records)
                self.send_json({"ok": True})

            elif path == "/api/delete":
                if session["role"] != "admin":
                    self.send_json({"ok": False, "error": "Only admins can delete records."})
                    return
                rid = payload.get("id")
                records = [r for r in records if r["id"] != rid]
                save_data(records)
                self.send_json({"ok": True})
            else:
                self.send_json({"ok": False, "error": "Unknown endpoint"})
        except Exception as e:
            self.send_json({"ok": False, "error": str(e)})

# ─── Main ─────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    PORT = int(os.environ.get("PORT", 8080))
    server = HTTPServer(("0.0.0.0", PORT), Handler)
    print("=" * 55)
    print("  IT Operations Device Inventory System")
    print("=" * 55)
    print(f"  Running at: http://localhost:{PORT}")
    print(f"  Data file:  {os.path.abspath(DATA_FILE)}")
    print("  Press Ctrl+C to stop.")
    print("=" * 55)
    # Auto-open browser after short delay
    def open_browser():
        import time; time.sleep(1)
        webbrowser.open(f"http://localhost:{PORT}")
    threading.Thread(target=open_browser, daemon=True).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n  Server stopped.")
