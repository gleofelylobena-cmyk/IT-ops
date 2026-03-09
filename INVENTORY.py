#!/usr/bin/env python3
"""
IT Operations Device Inventory System (SUCH)
Pure Python — No external dependencies required (openpyxl optional for Excel export)
Run:  python3 it_inventory.py
Open: http://localhost:8080
Data stored in it_inventory_data.json — accessible from any device on the same network.
"""

import json, os, csv, io, uuid, threading, webbrowser, socket
from datetime import datetime
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

# ─── Data Storage ─────────────────────────────────────────────────────────────
DATA_FILE = "it_inventory_data.json"

def load_data():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r") as f:
            return json.load(f)
    return []

def save_data(records):
    with open(DATA_FILE, "w") as f:
        json.dump(records, f, indent=2)

# ─── Get local IP ─────────────────────────────────────────────────────────────
def get_local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except:
        return "127.0.0.1"

# ─── Constants ────────────────────────────────────────────────────────────────
SYSTEMS = [
    "EPORTAL","FOA MODULE","ELECTRONIC LIBRARY SYSTEM",
    "LOANS MODULE","ROPA MODULE","HR MODULE","ACCOUNTING MODULE",
    "TREASURY MODULE","COMPLIANCE MODULE","LOANS AND DEPOSIT LIBRARY SYSTEM",
    "DEPOSIT MODULE","SMS MODULE","INSTAFIN"
]
BRANCHES = [
    "HEAD OFFICE",
    "BACLARAN",
    "BACOLOD",
    "BALER",
    "BALIUAG",
    "BAMBANG",
    "BANTAY",
    "BINAN",
    "BULAN",
    "CABANATUAN",
    "CAINTA",
    "CALAPAN",
    "CALAPAN2",
    "CAUAYAN",
    "DAET",
    "DAVAO",
    "GENSAN",
    "GUIMBA",
    "ILOILO",
    "KAWIT",
    "KORONADAL",
    "LEGASPI",
    "LIPA",
    "LUCENA",
    "MADDELA",
    "MANDAUE",
    "MANSALAY",
    "MASBATE",
    "MUNTINLUPA",
    "NAGA",
    "ODIONGAN",
    "ORTIGAS",
    "PUERTO PRINCESA",
    "ROXAS",
    "SAN FERNANDO",
    "SAN JACINTO",
    "SJNE",
    "SJOM",
    "SOLANO",
    "SORSOGON",
    "TABACO",
    "TAGAYTAY",
    "TAGBILARAN",
    "TARLAC",
    "TUGUEGARAO",
    "URDANETA"
]
UNIT_TYPES = [
    "LAPTOP","DESKTOP","TABLET","PRINTER","SCANNER",
    "SERVER","SWITCH","ROUTER","UPS","MONITOR","OTHER"
]
TELCOS = ["GLOBE","SMART","DITO","CONVERGE","PLDT","SUN","TNT","OTHER", "NONE"]
OS_OPTIONS = [
    "WINDOWS 11","WINDOWS 11 PRO", "WINDOWS 11 HOME", "WINDOWS 10 HOME", "WINDOWS 10 PRO","WINDOWS 10","WINDOWS 8.1", "WINDOWS 8.1 PRO","WINDOWS 7",
    "MACOS VENTURA","MACOS MONTEREY","UBUNTU 22.04","UBUNTU 20.04",
    "CENTOS 7","RED HAT ENTERPRISE","OTHER"
]

# ─── Excel / CSV Export ───────────────────────────────────────────────────────
def do_excel_export(records_to_export, include_history, all_records, export_mode="current"):
    """
    export_mode: "current" - only current versions
                 "all" - include all history versions as separate records
    """
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        def thin():
            s = Side(style='thin', color='BFBFBF')
            return Border(left=s,right=s,top=s,bottom=s)
        def thick():
            s = Side(style='medium', color='1F4E79')
            return Border(left=s,right=s,top=s,bottom=s)

        DARK_BLUE  = PatternFill('solid', fgColor='1F4E79')
        MED_BLUE   = PatternFill('solid', fgColor='2E75B6')
        TEAL       = PatternFill('solid', fgColor='215868')
        ALT_ROW    = PatternFill('solid', fgColor='F2F8FF')
        WHITE_FILL = PatternFill('solid', fgColor='FFFFFF')
        YES_FILL   = PatternFill('solid', fgColor='C6EFCE')
        NO_FILL    = PatternFill('solid', fgColor='FFCCCC')
        HIST_FILL  = PatternFill('solid', fgColor='FFF9E6')
        YES_FONT   = Font(name='Arial', size=8, bold=True, color='276221')
        NO_FONT    = Font(name='Arial', size=8, bold=True, color='9C0006')
        DATA_FONT  = Font(name='Arial', size=8)
        DATA_FONTB = Font(name='Arial', size=8, bold=True)
        HDR_FONT   = Font(name='Arial', bold=True, size=8, color='FFFFFF')
        GRP_FONT   = Font(name='Arial', bold=True, size=9, color='FFFFFF')
        CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
        LEFT   = Alignment(horizontal='left',   vertical='center', wrap_text=True)

        CN=1;CD=2;CU=3;CB=4;CT=5;CS=6;CA=7;CO=8
        CSS=9; CSE=CSS+len(SYSTEMS)-1
        CT1=CSE+1; CT2=CSE+2; CSPD=CSE+3; TCOLS=CSPD

        wb = Workbook()

        # ── Sheet 1: CURRENT RECORDS ──────────────────────────────────────────
        ws = wb.active
        ws.title = "CURRENT RECORDS"
        ws.sheet_view.showGridLines = False

        ws.row_dimensions[1].height = 32
        ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=TCOLS)
        c = ws.cell(1,1,"SYSTEM USER COMPUTER HARDWARE (SUCH) — CURRENT INVENTORY")
        c.font=Font(name='Arial',bold=True,size=14,color='FFFFFF'); c.fill=DARK_BLUE; c.alignment=CENTER

        ws.row_dimensions[2].height = 18
        ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=TCOLS)
        c = ws.cell(2,1,f"Generated: {datetime.today().strftime('%B %d, %Y').upper()}  |  Records: {len(records_to_export)}")
        c.font=Font(name='Arial',italic=True,size=9,color='BDD7EE'); c.fill=DARK_BLUE; c.alignment=CENTER

        ws.row_dimensions[3].height = 22
        groups = [(CN,CN,""),(CD,CS,"DEFAULT INFORMATION"),(CA,CA,"HARDWARE"),
                  (CO,CO,"SOFTWARE"),(CSS,CSE,"SYSTEM ACCESS"),(CT1,CSPD,"FR CONNECTIVITY")]
        for s,e,lbl in groups:
            if s!=e: ws.merge_cells(start_row=3,start_column=s,end_row=3,end_column=e)
            c=ws.cell(3,s,lbl); c.fill=TEAL; c.font=GRP_FONT; c.alignment=CENTER
            for col in range(s,e+1): ws.cell(3,col).border=thick()

        ws.row_dimensions[4].height = 45
        col_hdrs = (["NO.","DATE","NAME","BRANCH","UNIT TYPE","SERIAL NUMBER",
                     "DATE OF\nACQUISITION","OPERATING\nSYSTEM"]
                    + SYSTEMS
                    + ["PRIMARY\nTELCO","SECONDARY\nTELCO","BRANCH\nSPEED"])
        for i,h in enumerate(col_hdrs,1):
            c=ws.cell(4,i,h); c.font=HDR_FONT; c.fill=MED_BLUE; c.alignment=CENTER; c.border=thin()

        for col,w in [(CN,5),(CD,12),(CU,24),(CB,16),(CT,10),(CS,18),
                      (CA,12),(CO,14),(CT1,10),(CT2,10),(CSPD,10)]:
            ws.column_dimensions[get_column_letter(col)].width=w
        for col in range(CSS,CSE+1):
            ws.column_dimensions[get_column_letter(col)].width=12
        ws.freeze_panes=ws.cell(5,CU)

        for ri,r in enumerate(records_to_export,1):
            er=ri+4; fill=ALT_ROW if ri%2==0 else WHITE_FILL
            ws.row_dimensions[er].height=16
            def cell(col,val,bold=False,center=False,_r=er,_f=fill):
                c=ws.cell(_r,col,val)
                c.font=DATA_FONTB if bold else DATA_FONT
                c.fill=_f; c.alignment=CENTER if center else LEFT; c.border=thin()
                return c
            cell(CN,ri,center=True); cell(CD,r.get("date",""),center=True)
            cell(CU,r.get("user",""),bold=True); cell(CB,r.get("branch",""),center=True)
            cell(CT,r.get("unitType",""),center=True); cell(CS,r.get("serialNumber",""),bold=True)
            cell(CA,r.get("acquisitionDate",""),center=True); cell(CO,r.get("os",""))
            sa=r.get("systemAccess",{})
            for i,sn in enumerate(SYSTEMS):
                col=CSS+i; has=sa.get(sn,False)
                c=ws.cell(er,col,"YES" if has else "NO")
                c.font=YES_FONT if has else NO_FONT
                c.fill=YES_FILL if has else NO_FILL
                c.alignment=CENTER; c.border=thin()
            cell(CT1,r.get("telco1",""),center=True); cell(CT2,r.get("telco2",""),center=True)
            cell(CSPD,r.get("branchSpeed",""),center=True)

        if records_to_export:
            sr=len(records_to_export)+5; ws.row_dimensions[sr].height=18
            ws.merge_cells(start_row=sr,start_column=CN,end_row=sr,end_column=CO)
            c=ws.cell(sr,CN,f"TOTAL RECORDS: {len(records_to_export)}")
            c.font=Font(name='Arial',bold=True,size=9,color='FFFFFF')
            c.fill=DARK_BLUE; c.alignment=CENTER; c.border=thick()
            for col in range(CN+1,CO+1):
                ws.cell(sr,col).fill=DARK_BLUE; ws.cell(sr,col).border=thick()
            for i,sn in enumerate(SYSTEMS):
                col=CSS+i; yc=sum(1 for r in records_to_export if r.get("systemAccess",{}).get(sn))
                c=ws.cell(sr,col,f"{yc}/{len(records_to_export)}")
                c.font=Font(name='Arial',bold=True,size=8,color='FFFFFF')
                c.fill=MED_BLUE; c.alignment=CENTER; c.border=thick()
            for col in range(CT1,CSPD+1):
                ws.cell(sr,col).fill=DARK_BLUE; ws.cell(sr,col).border=thick()

        # ── Sheet 2: BRANCH SUMMARY ───────────────────────────────────────────
        ws2=wb.create_sheet("BRANCH SUMMARY")
        ws2.sheet_view.showGridLines=False
        ws2.row_dimensions[1].height=28
        ws2.merge_cells("A1:F1")
        c=ws2.cell(1,1,"BRANCH SUMMARY REPORT")
        c.font=Font(name='Arial',bold=True,size=13,color='FFFFFF'); c.fill=DARK_BLUE; c.alignment=CENTER
        for col,hdr in enumerate(["BRANCH","TOTAL DEVICES","LAPTOPS","DESKTOPS","WITH SYSTEM ACCESS","TELCO / SPEED"],1):
            c=ws2.cell(2,col,hdr); c.font=HDR_FONT; c.fill=MED_BLUE; c.alignment=CENTER; c.border=thin()
        for col,w in [(1,20),(2,16),(3,12),(4,12),(5,20),(6,24)]:
            ws2.column_dimensions[get_column_letter(col)].width=w
        bmap={}
        for r in records_to_export:
            b=r.get("branch","UNKNOWN"); bmap.setdefault(b,[]).append(r)
        for bi,(br,recs) in enumerate(sorted(bmap.items()),1):
            er=bi+2; fill=ALT_ROW if bi%2==0 else WHITE_FILL
            laps=sum(1 for r in recs if r.get("unitType")=="LAPTOP")
            desks=sum(1 for r in recs if r.get("unitType")=="DESKTOP")
            wa=sum(1 for r in recs if any(r.get("systemAccess",{}).values()))
            telcos=set(r.get("telco1","") for r in recs if r.get("telco1"))
            spd=next((r.get("branchSpeed","") for r in recs if r.get("branchSpeed")),"")
            tstr=" / ".join(sorted(telcos))+(f"  {spd}" if spd else "")
            for col,val,center in [(1,br,False),(2,len(recs),True),(3,laps,True),
                                    (4,desks,True),(5,f"{wa}/{len(recs)}",True),(6,tstr,False)]:
                c=ws2.cell(er,col,val); c.font=DATA_FONT; c.fill=fill
                c.alignment=CENTER if center else LEFT; c.border=thin()

        # ── Sheet 3: EDIT HISTORY ──────────────────────────────────
        if include_history:
            ws3=wb.create_sheet("EDIT HISTORY")
            ws3.sheet_view.showGridLines=False
            ws3.row_dimensions[1].height=28
            ws3.merge_cells("A1:H1")
            c=ws3.cell(1,1,"RECORD EDIT HISTORY — ALL VERSIONS")
            c.font=Font(name='Arial',bold=True,size=13,color='FFFFFF'); c.fill=DARK_BLUE; c.alignment=CENTER
            hist_hdrs=["SERIAL NO.","NAME","BRANCH","UNIT TYPE","VERSION","EDITED AT","CHANGED FIELDS","NOTES"]
            for col,h in enumerate(hist_hdrs,1):
                c=ws3.cell(2,col,h); c.font=HDR_FONT; c.fill=MED_BLUE; c.alignment=CENTER; c.border=thin()
            for col,w in [(1,18),(2,22),(3,16),(4,12),(5,8),(6,20),(7,50),(8,30)]:
                ws3.column_dimensions[get_column_letter(col)].width=w
            hr=3
            for r in all_records:
                history=r.get("history",[])
                if not history: continue
                for vi,snap in enumerate(history,1):
                    fill=HIST_FILL if vi%2==0 else WHITE_FILL
                    changed=snap.get("changedFields","")
                    if isinstance(changed,list): changed=", ".join(changed)
                    for col,val,center in [
                        (1,r.get("serialNumber",""),False),
                        (2,snap.get("user",r.get("user","")),False),
                        (3,snap.get("branch",r.get("branch","")),False),
                        (4,snap.get("unitType",r.get("unitType","")),False),
                        (5,f"v{vi}",True),
                        (6,snap.get("editedAt",""),True),
                        (7,changed,False),
                        (8,"",False),
                    ]:
                        c=ws3.cell(hr,col,val); c.font=DATA_FONT; c.fill=fill
                        c.alignment=CENTER if center else LEFT; c.border=thin()
                    hr+=1

        # ── Sheet 4: ALL VERSIONS (if selected) ───────────────────────────────
        if export_mode == "all":
            ws4=wb.create_sheet("ALL VERSIONS (HISTORY)")
            ws4.sheet_view.showGridLines=False
            ws4.row_dimensions[1].height=28
            ws4.merge_cells("A1:I1")
            c=ws4.cell(1,1,"ALL RECORD VERSIONS — INCLUDING HISTORY")
            c.font=Font(name='Arial',bold=True,size=13,color='FFFFFF'); c.fill=DARK_BLUE; c.alignment=CENTER
            all_hdrs = ["VERSION TYPE","SERIAL NO.","NAME","BRANCH","UNIT TYPE","DATE","OS","TELCO","ACCESS COUNT"]
            for col,h in enumerate(all_hdrs,1):
                c=ws4.cell(2,col,h); c.font=HDR_FONT; c.fill=MED_BLUE; c.alignment=CENTER; c.border=thin()
            
            row_idx = 3
            for r in all_records:
                # Current version
                access_count = sum(1 for v in r.get("systemAccess",{}).values() if v)
                ws4.cell(row_idx,1,"CURRENT").fill = YES_FILL
                ws4.cell(row_idx,2,r.get("serialNumber",""))
                ws4.cell(row_idx,3,r.get("user",""))
                ws4.cell(row_idx,4,r.get("branch",""))
                ws4.cell(row_idx,5,r.get("unitType",""))
                ws4.cell(row_idx,6,r.get("date",""))
                ws4.cell(row_idx,7,r.get("os",""))
                ws4.cell(row_idx,8,r.get("telco1",""))
                ws4.cell(row_idx,9,access_count)
                row_idx += 1
                
                # History versions
                for vi,snap in enumerate(r.get("history",[]),1):
                    access_count = sum(1 for v in snap.get("systemAccess",{}).values() if v)
                    ws4.cell(row_idx,1,f"HISTORY v{vi}").fill = HIST_FILL
                    ws4.cell(row_idx,2,snap.get("serialNumber",""))
                    ws4.cell(row_idx,3,snap.get("user",""))
                    ws4.cell(row_idx,4,snap.get("branch",""))
                    ws4.cell(row_idx,5,snap.get("unitType",""))
                    ws4.cell(row_idx,6,snap.get("date",""))
                    ws4.cell(row_idx,7,snap.get("os",""))
                    ws4.cell(row_idx,8,snap.get("telco1",""))
                    ws4.cell(row_idx,9,access_count)
                    row_idx += 1

        buf=io.BytesIO(); wb.save(buf)
        fname=f"SUCH_INVENTORY_{datetime.today().strftime('%Y%m%d_%H%M%S')}.xlsx"
        return buf.getvalue(), fname, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    except ImportError:
        # CSV fallback
        out=io.StringIO(); w=csv.writer(out)
        hdrs=["VERSION","NO.","DATE","NAME","BRANCH","UNIT TYPE","SERIAL NUMBER",
              "ACQUISITION DATE","OS","TELCO 1","TELCO 2","BRANCH SPEED"]+SYSTEMS
        w.writerow(hdrs)
        if export_mode == "all":
            row_idx = 1
            for r in all_records:
                # Current
                row=[f"CURRENT",row_idx,r.get("date",""),r.get("user",""),r.get("branch",""),
                     r.get("unitType",""),r.get("serialNumber",""),
                     r.get("acquisitionDate",""),r.get("os",""),
                     r.get("telco1",""),r.get("telco2",""),r.get("branchSpeed",""),
                     ]+[("YES" if r.get("systemAccess",{}).get(s) else "NO") for s in SYSTEMS]
                w.writerow(row)
                row_idx += 1
                # History
                for vi,snap in enumerate(r.get("history",[]),1):
                    row=[f"HISTORY v{vi}",row_idx,snap.get("date",""),snap.get("user",""),snap.get("branch",""),
                         snap.get("unitType",""),snap.get("serialNumber",""),
                         snap.get("acquisitionDate",""),snap.get("os",""),
                         snap.get("telco1",""),snap.get("telco2",""),snap.get("branchSpeed",""),
                         ]+[("YES" if snap.get("systemAccess",{}).get(s) else "NO") for s in SYSTEMS]
                    w.writerow(row)
                    row_idx += 1
        else:
            for i,r in enumerate(records_to_export,1):
                row=[f"CURRENT",i,r.get("date",""),r.get("user",""),r.get("branch",""),
                     r.get("unitType",""),r.get("serialNumber",""),
                     r.get("acquisitionDate",""),r.get("os",""),
                     r.get("telco1",""),r.get("telco2",""),r.get("branchSpeed",""),
                     ]+[("YES" if r.get("systemAccess",{}).get(s) else "NO") for s in SYSTEMS]
                w.writerow(row)
        
        fname=f"SUCH_INVENTORY_{datetime.today().strftime('%Y%m%d_%H%M%S')}.csv"
        return out.getvalue().encode("utf-8"), fname, "text/csv"


# ─── HTML ──────────────────────────────────────────────────────────────────────
def build_html(records):
    today   = datetime.today().strftime("%Y-%m-%d")
    now_str = datetime.today().strftime("%b %d, %Y").upper()

    total       = len(records)
    laptops     = sum(1 for r in records if r.get("unitType")=="LAPTOP")
    branches    = len(set(r.get("branch","") for r in records if r.get("branch")))
    with_access = sum(1 for r in records if any(r.get("systemAccess",{}).values()))

    serial_counts={}
    for r in records:
        sn=r.get("serialNumber",""); serial_counts[sn]=serial_counts.get(sn,0)+1

    rows_html=""
    for r in records:
        rid=r.get("id",""); sn=r.get("serialNumber","")
        is_dup=serial_counts.get(sn,0)>1
        dup_badge='<span class="dup-badge">⚠ DUP</span>' if is_dup else ""
        ac=sum(1 for v in r.get("systemAccess",{}).values() if v)
        access_badge=(f'<span class="badge badge-green">{ac}/{len(SYSTEMS)}</span>'
                      if ac>0 else '<span class="badge badge-gray">NONE</span>')
        telco=r.get("telco1","—")
        if r.get("telco2"): telco+=f' / {r.get("telco2")}'
        hcount=len(r.get("history",[]))
        hist_badge=(f'<span class="badge badge-amber" title="View history" '
                    f'onclick="event.stopPropagation();viewHistory(\'{rid}\')">'
                    f'📝 {hcount}</span>' if hcount>0 else
                    '<span style="font-size:10px;color:#1e2a42">—</span>')
        rows_html+=f"""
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
          <td>{hist_badge}</td>
          <td>
            <div class="actions">
              <button class="btn-sm btn-view" onclick="viewRecord('{rid}')">VIEW</button>
              <button class="btn-sm btn-edit" onclick="editRecord('{rid}')">EDIT</button>
              <button class="btn-sm btn-del"  onclick="confirmDelete('{rid}')">DEL</button>
            </div>
          </td>
        </tr>"""

    branch_opts="".join(f'<option value="{b}">{b}</option>' for b in BRANCHES)
    unit_opts  ="".join(f'<option value="{u}">{u}</option>' for u in UNIT_TYPES)
    telco_opts ="".join(f'<option value="{t}">{t}</option>' for t in TELCOS)
    os_opts    ="".join(f'<option value="{o}">{o}</option>' for o in OS_OPTIONS)
    sys_checks ="".join(
        f'<label class="sys-check" id="syslbl_{i}"><input type="checkbox" value="{s}" '
        f'onchange="updateAccessCounter()"> {s}</label>'
        for i,s in enumerate(SYSTEMS)
    )
    thead=('<table><thead><tr>'
           '<th onclick="sortTable(\'date\')">DATE</th>'
           '<th onclick="sortTable(\'user\')">USER</th>'
           '<th onclick="sortTable(\'branch\')">BRANCH</th>'
           '<th>TYPE</th>'
           '<th onclick="sortTable(\'serialNumber\')">SERIAL NO.</th>'
           '<th>OS</th><th>ACCESS</th><th>TELCO</th>'
           '<th title="Edit history">HIST.</th>'
           '<th>ACTIONS</th>'
           '</tr></thead>')
    empty=('<div class="empty"><div class="empty-icon">📋</div>'
           '<div class="empty-title">NO RECORDS FOUND</div>'
           '<div>Add your first device record to get started.</div></div>')
    table_block=(thead+'<tbody id="tableBody">'+rows_html+'</tbody></table>'
                 if total>0 else empty)
    records_json=json.dumps(records)

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>IT Operations — SUCH Inventory</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600;700&display=swap');
:root{{
  --bg:#0a0e17;--bg2:#0f1420;--bg3:#141928;--bg4:#1a2035;
  --border:#1e2a42;--border2:#2a3a5a;
  --cyan:#22d3ee;--cyan2:#0891b2;--cyan-dim:#0e4a5c;
  --green:#10b981;--green-dim:#064e3b;
  --red:#ef4444;--red-dim:#450a0a;
  --amber:#f59e0b;--amber-dim:#451a03;
  --blue:#3b82f6;--blue-dim:#1e3a5f;
  --text:#e2e8f0;--text2:#94a3b8;--text3:#475569;
  --radius:10px;
}}
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'JetBrains Mono','Courier New',monospace;background:var(--bg);color:var(--text);font-size:13px}}
.header{{background:var(--bg2);border-bottom:1px solid var(--border);padding:12px 24px;display:flex;align-items:center;justify-content:space-between;position:sticky;top:0;z-index:100}}
.header-left{{display:flex;align-items:center;gap:12px}}
.logo{{width:36px;height:36px;border-radius:8px;background:rgba(34,211,238,.15);border:1px solid rgba(34,211,238,.3);display:flex;align-items:center;justify-content:center;font-size:18px}}
.sys-name{{font-size:9px;color:var(--text3);letter-spacing:2px;text-transform:uppercase}}
.sys-title{{font-size:15px;font-weight:700;color:var(--text);letter-spacing:1px}}
.header-right{{display:flex;align-items:center;gap:10px}}
.date-badge{{font-size:10px;color:var(--text3)}}
.btn{{padding:8px 18px;border-radius:8px;border:none;cursor:pointer;font-family:inherit;font-size:12px;font-weight:700;letter-spacing:1px;transition:all .15s}}
.btn-primary{{background:var(--cyan2);color:#fff;border:1px solid var(--cyan)}}
.btn-primary:hover{{background:var(--cyan);color:#000}}
.btn-secondary{{background:var(--bg4);color:var(--text2);border:1px solid var(--border2)}}
.btn-secondary:hover{{background:var(--bg3);color:var(--text)}}
.btn-sm{{padding:4px 10px;border-radius:6px;border:none;cursor:pointer;font-family:inherit;font-size:10px;font-weight:700;letter-spacing:.5px}}
.btn-view{{background:transparent;color:var(--cyan);border:1px solid var(--cyan-dim)}}
.btn-view:hover{{background:var(--cyan-dim)}}
.btn-edit{{background:transparent;color:var(--amber);border:1px solid var(--amber-dim)}}
.btn-edit:hover{{background:var(--amber-dim)}}
.btn-del{{background:transparent;color:var(--red);border:1px solid var(--red-dim)}}
.btn-del:hover{{background:var(--red-dim)}}
.btn-danger{{background:var(--red-dim);color:var(--red);border:1px solid var(--red);padding:8px 20px;border-radius:8px;cursor:pointer;font-family:inherit;font-size:12px;font-weight:700}}
.btn-danger:hover{{background:#7f1d1d}}
.btn-hist{{background:transparent;color:var(--amber);border:1px solid var(--amber-dim);padding:6px 14px;border-radius:8px;cursor:pointer;font-family:inherit;font-size:11px;font-weight:700;margin-top:4px}}
.btn-hist:hover{{background:var(--amber-dim)}}
.main{{max-width:1600px;margin:0 auto;padding:24px}}
.stats{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:24px}}
.stat-card{{background:var(--bg2);border:1px solid var(--border);border-radius:var(--radius);padding:16px}}
.stat-icon{{font-size:22px;margin-bottom:6px}}
.stat-val{{font-size:28px;font-weight:700;color:#fff}}
.stat-label{{font-size:9px;color:var(--text3);letter-spacing:2px;text-transform:uppercase;margin-top:2px}}
.toolbar{{display:flex;justify-content:flex-end;margin-bottom:10px}}
.filter-bar{{display:flex;gap:8px;margin-bottom:16px;flex-wrap:wrap;align-items:center}}
.filter-bar input,.filter-bar select{{background:var(--bg2);border:1px solid var(--border2);border-radius:8px;padding:7px 12px;color:var(--text);font-family:inherit;font-size:12px;outline:none;transition:border-color .15s}}
.filter-bar input:focus,.filter-bar select:focus{{border-color:var(--cyan)}}
.filter-bar input{{width:220px}}
.record-count{{margin-left:auto;font-size:11px;color:var(--text3)}}
.table-wrap{{overflow-x:auto;border-radius:var(--radius);border:1px solid var(--border)}}
table{{width:100%;border-collapse:collapse}}
thead tr{{background:var(--bg2)}}
th{{padding:12px 14px;text-align:left;font-size:10px;color:var(--text3);text-transform:uppercase;letter-spacing:1.5px;white-space:nowrap;border-bottom:1px solid var(--border);cursor:pointer;user-select:none}}
th:hover{{color:var(--cyan)}}
td{{padding:11px 14px;border-bottom:1px solid rgba(30,42,66,.6);vertical-align:middle;white-space:nowrap}}
tr:last-child td{{border-bottom:none}}
tr:nth-child(even){{background:rgba(15,20,32,.5)}}
tr:hover{{background:rgba(34,211,238,.03)}}
td.small{{font-size:11px;color:var(--text2)}}
.actions{{display:flex;gap:6px}}
.dup-badge{{margin-left:6px;font-size:10px;color:var(--red);font-weight:700}}
.badge{{padding:3px 8px;border-radius:5px;font-size:10px;font-weight:700;cursor:default}}
.badge-green{{background:var(--green-dim);color:var(--green);border:1px solid #064e3b}}
.badge-blue{{background:var(--blue-dim);color:var(--blue);border:1px solid #1d4ed8}}
.badge-gray{{background:var(--bg4);color:var(--text3);border:1px solid var(--border2)}}
.badge-amber{{background:var(--amber-dim);color:var(--amber);border:1px solid #92400e;cursor:pointer}}
.badge-amber:hover{{background:#78350f}}
.empty{{text-align:center;padding:80px 20px;color:var(--text3)}}
.empty-icon{{font-size:48px;margin-bottom:16px}}
.empty-title{{font-size:16px;font-weight:700;margin-bottom:6px}}
.overlay{{display:none;position:fixed;inset:0;background:rgba(0,0,0,.78);backdrop-filter:blur(4px);z-index:200;align-items:flex-start;justify-content:center;padding:20px;overflow-y:auto}}
.overlay.show{{display:flex}}
.modal{{background:var(--bg2);border:1px solid var(--border2);border-radius:16px;width:100%;max-width:820px;box-shadow:0 25px 60px rgba(0,0,0,.6);margin:auto}}
.modal-sm{{max-width:480px}}
.modal-lg{{max-width:980px}}
.modal-header{{display:flex;align-items:center;justify-content:space-between;padding:18px 24px;border-bottom:1px solid var(--border);position:sticky;top:0;background:var(--bg2);z-index:10;border-radius:16px 16px 0 0}}
.modal-title{{font-size:14px;font-weight:700;color:var(--cyan);letter-spacing:1px}}
.modal-close{{background:none;border:none;color:var(--text2);font-size:22px;cursor:pointer;line-height:1;padding:0 4px}}
.modal-close:hover{{color:#fff}}
.modal-body{{padding:24px}}
.form-section{{margin-bottom:24px}}
.section-header{{display:flex;align-items:center;gap:8px;margin-bottom:12px}}
.section-title{{font-size:10px;font-weight:700;color:var(--cyan);text-transform:uppercase;letter-spacing:2px}}
.section-line{{flex:1;height:1px;background:var(--border)}}
.form-grid{{display:grid;grid-template-columns:1fr 1fr;gap:12px}}
.field{{display:flex;flex-direction:column;gap:4px}}
.field.full{{grid-column:1/-1}}
.field label{{font-size:10px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1px}}
.field input,.field select{{background:var(--bg3);border:1px solid var(--border2);border-radius:8px;padding:8px 12px;color:var(--text);font-family:inherit;font-size:13px;outline:none;transition:border-color .15s;text-transform:uppercase}}
.field input::placeholder{{text-transform:none;color:var(--text3)}}
.field input:focus,.field select:focus{{border-color:var(--cyan);box-shadow:0 0 0 2px rgba(34,211,238,.1)}}
.field .err-msg{{font-size:10px;color:var(--red)}}
.field .hint{{font-size:10px;color:var(--text3)}}
.dup-warning{{font-size:11px;color:var(--red);margin-top:4px;font-weight:700}}
.sys-grid{{display:grid;grid-template-columns:repeat(3,1fr);gap:6px}}
.sys-check{{display:flex;align-items:center;gap:8px;padding:8px 10px;border-radius:8px;border:1px solid var(--border2);cursor:pointer;font-size:11px;font-weight:700;color:var(--text3);transition:all .15s}}
.sys-check input{{accent-color:var(--cyan);width:14px;height:14px;flex-shrink:0}}
.sys-check.checked{{background:rgba(34,211,238,.08);border-color:var(--cyan-dim);color:var(--cyan)}}
.view-grid{{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:20px}}
.view-item{{background:var(--bg3);border-radius:8px;padding:12px}}
.view-label{{font-size:9px;color:var(--text3);letter-spacing:1.5px;text-transform:uppercase;margin-bottom:4px}}
.view-val{{font-size:13px;font-weight:700;color:#fff}}
.access-grid{{display:grid;grid-template-columns:repeat(3,1fr);gap:6px}}
.access-item{{display:flex;align-items:center;gap:6px;padding:6px 10px;border-radius:6px;font-size:10px;font-weight:700}}
.access-yes{{background:rgba(16,185,129,.12);color:var(--green);border:1px solid rgba(16,185,129,.3)}}
.access-no{{background:var(--bg4);color:var(--text3);border:1px solid var(--border)}}
/* History */
.hist-timeline{{display:flex;flex-direction:column;gap:12px}}
.hist-entry{{background:var(--bg3);border:1px solid var(--border2);border-radius:10px;padding:14px 16px}}
.hist-entry.hist-current{{border-color:var(--cyan);background:rgba(34,211,238,.04)}}
.hist-meta{{display:flex;align-items:center;gap:10px;margin-bottom:10px;flex-wrap:wrap}}
.hist-ver{{font-size:10px;font-weight:700;color:var(--cyan);background:var(--cyan-dim);padding:3px 10px;border-radius:20px;letter-spacing:1px}}
.hist-ver.current{{background:rgba(34,211,238,.25);color:#fff}}
.hist-time{{font-size:11px;color:var(--text3)}}
.hist-changed{{font-size:10px;color:var(--amber);background:var(--amber-dim);padding:2px 8px;border-radius:4px;margin-left:auto}}
.hist-fields{{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;margin-top:8px}}
.hist-field{{background:var(--bg4);border-radius:6px;padding:7px 10px}}
.hist-field-label{{font-size:9px;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin-bottom:2px}}
.hist-field-val{{font-size:11px;font-weight:700;color:var(--text)}}
.hist-sys{{display:flex;flex-wrap:wrap;gap:4px;margin-top:8px}}
.hist-sys-item{{font-size:9px;font-weight:700;padding:2px 8px;border-radius:4px}}
.hist-yes{{background:rgba(16,185,129,.15);color:var(--green);border:1px solid rgba(16,185,129,.25)}}
.hist-no{{background:var(--bg4);color:var(--text3);border:1px solid var(--border)}}
/* Export modal */
.export-options{{display:flex;flex-direction:column;gap:8px;margin-bottom:16px}}
.export-opt{{display:flex;align-items:flex-start;gap:12px;padding:12px 14px;border:1px solid var(--border2);border-radius:10px;cursor:pointer;transition:all .15s}}
.export-opt:hover{{background:var(--bg3)}}
.export-opt.selected{{border-color:var(--cyan);background:rgba(34,211,238,.04)}}
.export-opt input[type=radio]{{accent-color:var(--cyan);margin-top:2px;width:14px;height:14px;flex-shrink:0}}
.export-opt-title{{font-size:12px;font-weight:700;color:var(--text);margin-bottom:2px}}
.export-opt-desc{{font-size:11px;color:var(--text3)}}
.export-mode-group{{margin-bottom:20px}}
.export-mode-opt{{display:flex;align-items:flex-start;gap:12px;padding:12px 14px;border:1px solid var(--border2);border-radius:10px;cursor:pointer;transition:all .15s;margin-bottom:8px}}
.export-mode-opt:hover{{background:var(--bg3)}}
.export-mode-opt.selected{{border-color:var(--amber);background:rgba(245,158,11,.04)}}
.export-mode-opt input[type=radio]{{accent-color:var(--amber);margin-top:2px;width:14px;height:14px;flex-shrink:0}}
.export-toggle{{display:flex;align-items:flex-start;gap:12px;padding:12px 14px;border:1px solid var(--border2);border-radius:10px;cursor:pointer;transition:all .15s}}
.export-toggle:hover{{background:var(--bg3)}}
.export-toggle input{{accent-color:var(--amber);width:14px;height:14px;flex-shrink:0;margin-top:2px}}
.section-label{{font-size:10px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1.5px;margin-bottom:8px}}
.toast{{position:fixed;top:20px;right:20px;z-index:999;padding:12px 18px;border-radius:8px;font-size:12px;font-weight:700;display:none;border:1px solid}}
.toast.show{{display:block;animation:slide-in .2s ease}}
.toast.success{{background:var(--green-dim);color:var(--green);border-color:rgba(16,185,129,.4)}}
.toast.error{{background:var(--red-dim);color:var(--red);border-color:rgba(239,68,68,.4)}}
@keyframes slide-in{{from{{transform:translateX(20px);opacity:0}}to{{transform:translateX(0);opacity:1}}}}
.delete-confirm{{text-align:center;padding:20px}}
.delete-confirm .warn-icon{{font-size:48px;margin-bottom:16px}}
.delete-confirm p{{color:var(--text2);margin-bottom:20px}}
.delete-confirm .btns{{display:flex;gap:10px;justify-content:center}}
@media(max-width:768px){{
  .stats{{grid-template-columns:1fr 1fr}}
  .form-grid{{grid-template-columns:1fr}}
  .sys-grid{{grid-template-columns:1fr 1fr}}
  .access-grid{{grid-template-columns:1fr 1fr}}
  .view-grid{{grid-template-columns:1fr}}
  .hist-fields{{grid-template-columns:1fr 1fr}}
}}
</style>
</head>
<body>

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
    <button class="btn btn-primary" onclick="showAddModal()">+ ADD RECORD</button>
  </div>
</div>

<div class="toast" id="toast"></div>

<div class="main">
  <div class="stats">
    <div class="stat-card"><div class="stat-icon">💻</div><div class="stat-val">{total}</div><div class="stat-label">Total Devices</div></div>
    <div class="stat-card"><div class="stat-icon">🖥</div><div class="stat-val">{laptops}</div><div class="stat-label">Laptops</div></div>
    <div class="stat-card"><div class="stat-icon">🏢</div><div class="stat-val">{branches}</div><div class="stat-label">Branches</div></div>
    <div class="stat-card"><div class="stat-icon">🔐</div><div class="stat-val">{with_access}</div><div class="stat-label">With Access</div></div>
  </div>

  <div class="toolbar">
    <button class="btn btn-secondary" onclick="openExportModal()">⬇ EXPORT EXCEL</button>
  </div>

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
    <span class="record-count" id="recordCount">{total} RECORD{'S' if total!=1 else ''}</span>
  </div>

  <div class="table-wrap">
    {table_block}
  </div>
</div>

<!-- ══ ADD/EDIT MODAL ══ -->
<div class="overlay" id="addModal">
  <div class="modal">
    <div class="modal-header">
      <span class="modal-title" id="modalTitle">➕ NEW DEVICE RECORD</span>
      <button class="modal-close" onclick="closeModal('addModal')">&times;</button>
    </div>
    <div class="modal-body">
      <input type="hidden" id="editId">
      <div class="form-section">
        <div class="section-header"><span>📋</span><span class="section-title">Default Information</span><div class="section-line"></div></div>
        <div class="form-grid">
          <div class="field"><label>Date *</label><input type="date" id="fDate" value="{today}"><span class="err-msg" id="err-date"></span></div>
          <div class="field"><label>User / Personnel *</label><input type="text" id="fUser" placeholder="Full name" oninput="this.value=this.value.toUpperCase()"><span class="err-msg" id="err-user"></span></div>
          <div class="field"><label>Branch *</label><select id="fBranch"><option value="">SELECT BRANCH</option>{branch_opts}</select><span class="err-msg" id="err-branch"></span></div>
          <div class="field"><label>Unit Type *</label><select id="fUnitType"><option value="">SELECT TYPE</option>{unit_opts}</select><span class="err-msg" id="err-unit"></span></div>
          <div class="field full"><label>Serial Number *</label>
            <input type="text" id="fSerial" placeholder="ENTER SERIAL NUMBER" oninput="this.value=this.value.toUpperCase();checkDuplicate(this.value)">
            <span class="dup-warning" id="dupWarn" style="display:none">⚠ DUPLICATE SERIAL NUMBER DETECTED</span>
            <span class="err-msg" id="err-serial"></span>
          </div>
        </div>
      </div>
      <div class="form-section">
        <div class="section-header"><span>🔧</span><span class="section-title">Hardware Information</span><div class="section-line"></div></div>
        <div class="form-grid"><div class="field"><label>Date of Acquisition</label><input type="date" id="fAcqDate"></div></div>
      </div>
      <div class="form-section">
        <div class="section-header"><span>💿</span><span class="section-title">Software / OS</span><div class="section-line"></div></div>
        <div class="form-grid"><div class="field full"><label>Operating System</label><select id="fOS"><option value="">SELECT OS</option>{os_opts}</select></div></div>
      </div>
      <div class="form-section">
        <div class="section-header"><span>🔐</span><span class="section-title">System Access</span><div class="section-line"></div><span style="font-size:10px;color:var(--text3)" id="accessCounter">0/{len(SYSTEMS)} SELECTED</span></div>
        <div class="sys-grid">{sys_checks}</div>
      </div>
      <div class="form-section">
        <div class="section-header"><span>📡</span><span class="section-title">FR Connectivity</span><div class="section-line"></div></div>
        <div class="form-grid">
          <div class="field"><label>Primary Telco</label><select id="fTelco1"><option value="">SELECT TELCO</option>{telco_opts}</select></div>
          <div class="field"><label>Secondary Telco</label><select id="fTelco2"><option value="">SELECT TELCO</option>{telco_opts}</select></div>
          <div class="field full"><label>Branch Speed (Mbps)</label>
            <input type="text" id="fSpeed" placeholder="e.g. 100MBPS" oninput="this.value=this.value.toUpperCase()">
            <span class="hint">⚠ Branch speed applies uniformly to all personnel in the same branch.</span>
          </div>
        </div>
      </div>
      <div style="display:flex;gap:10px;padding-top:8px">
        <button class="btn btn-primary" style="flex:1" onclick="submitRecord()">SAVE RECORD</button>
        <button class="btn btn-secondary" onclick="closeModal('addModal')">CANCEL</button>
      </div>
    </div>
  </div>
</div>

<!-- ══ VIEW MODAL ══ -->
<div class="overlay" id="viewModal">
  <div class="modal">
    <div class="modal-header">
      <span class="modal-title" id="viewTitle">RECORD DETAILS</span>
      <button class="modal-close" onclick="closeModal('viewModal')">&times;</button>
    </div>
    <div class="modal-body" id="viewBody"></div>
  </div>
</div>

<!-- ══ HISTORY MODAL ══ -->
<div class="overlay" id="histModal">
  <div class="modal modal-lg">
    <div class="modal-header">
      <span class="modal-title" id="histTitle">📝 EDIT HISTORY</span>
      <button class="modal-close" onclick="closeModal('histModal')">&times;</button>
    </div>
    <div class="modal-body" id="histBody"></div>
  </div>
</div>

<!-- ══ EXPORT MODAL ══ -->
<div class="overlay" id="exportModal">
  <div class="modal modal-sm">
    <div class="modal-header">
      <span class="modal-title">⬇ EXPORT OPTIONS</span>
      <button class="modal-close" onclick="closeModal('exportModal')">&times;</button>
    </div>
    <div class="modal-body">
      <div class="section-label" style="margin-bottom:8px">📄 RECORDS TO INCLUDE</div>
      <div class="export-options">
        <label class="export-opt selected" id="optAllLabel">
          <input type="radio" name="exportScope" value="all" checked onchange="selectExportOpt(this)">
          <div><div class="export-opt-title">ALL RECORDS — Latest Version</div><div class="export-opt-desc">Current state of every record in the system</div></div>
        </label>
        <label class="export-opt" id="optDateLabel">
          <input type="radio" name="exportScope" value="date" onchange="selectExportOpt(this)">
          <div><div class="export-opt-title">FILTER BY DATE RANGE</div><div class="export-opt-desc">Only records whose date falls in the range</div></div>
        </label>
      </div>
      <div id="dateRangeWrap" style="display:none;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:16px" class="form-grid">
        <div class="field"><label>From Date</label><input type="date" id="exportDateFrom"></div>
        <div class="field"><label>To Date</label><input type="date" id="exportDateTo"></div>
      </div>
      
      <div class="section-label" style="margin-bottom:8px">📊 EXPORT MODE</div>
      <div class="export-mode-group">
        <label class="export-mode-opt selected" id="modeCurrentLabel">
          <input type="radio" name="exportMode" value="current" checked onchange="selectExportMode(this)">
          <div><div class="export-opt-title">CURRENT VERSIONS ONLY</div><div class="export-opt-desc">Export only the latest version of each record</div></div>
        </label>
        <label class="export-mode-opt" id="modeAllLabel">
          <input type="radio" name="exportMode" value="all" onchange="selectExportMode(this)">
          <div><div class="export-opt-title">ALL VERSIONS (INCLUDE HISTORY)</div><div class="export-opt-desc">Export current records plus all historical versions as separate rows</div></div>
        </label>
      </div>
      
      <div class="section-label" style="margin-bottom:8px">📝 HISTORY SHEET</div>
      <label class="export-toggle" id="histToggle">
        <input type="checkbox" id="includeHistory" onchange="this.closest('label').style.borderColor=this.checked?'var(--amber)':'var(--border2)'">
        <div><div class="export-opt-title">Include Edit History Sheet</div><div class="export-opt-desc">Adds a separate sheet showing all past versions and what changed</div></div>
      </label>
      
      <div style="margin-top:20px">
        <button class="btn btn-primary" style="width:100%" onclick="doExport()">⬇ DOWNLOAD EXCEL</button>
      </div>
    </div>
  </div>
</div>

<!-- ══ DELETE MODAL ══ -->
<div class="overlay" id="deleteModal">
  <div class="modal modal-sm">
    <div class="modal-header">
      <span class="modal-title">CONFIRM DELETE</span>
      <button class="modal-close" onclick="closeModal('deleteModal')">&times;</button>
    </div>
    <div class="modal-body">
      <div class="delete-confirm">
        <div class="warn-icon">⚠️</div>
        <p>Are you sure you want to delete this record? This cannot be undone.</p>
        <div class="btns">
          <button class="btn-danger" id="confirmDeleteBtn">DELETE</button>
          <button class="btn btn-secondary" onclick="closeModal('deleteModal')">CANCEL</button>
        </div>
      </div>
    </div>
  </div>
</div>

<script>
// Global variables
const RECORDS = {records_json};
const SYSTEMS = {json.dumps(SYSTEMS)};
let currentDeleteId = null;

// Modal functions
function showModal(id)  {{ document.getElementById(id).classList.add('show'); }}
function closeModal(id) {{ document.getElementById(id).classList.remove('show'); }}

// Close modals when clicking overlay
document.querySelectorAll('.overlay').forEach(o =>
  o.addEventListener('click', e => {{ if(e.target===o) o.classList.remove('show'); }})
);

// Toast notification
function toast(msg, type='success') {{
  const t=document.getElementById('toast');
  t.textContent=(type==='success'?'✓ ':'⚠ ')+msg;
  t.className='toast show '+type;
  setTimeout(()=>t.classList.remove('show'),3000);
}}

// ─── Filter/Sort ──────────────────────────────────────────────────────────
function filterTable() {{
  const q=document.getElementById('searchInput').value.toLowerCase();
  const b=document.getElementById('filterBranch').value;
  const t=document.getElementById('filterType').value;
  const rows=document.querySelectorAll('#tableBody tr');
  let visible=0;
  rows.forEach(row=>{{
    const show=(!q||(row.dataset.search||'').includes(q))&&(!b||row.dataset.branch===b)&&(!t||row.dataset.type===t);
    row.style.display=show?'':'none';
    if(show) visible++;
  }});
  document.getElementById('recordCount').textContent=visible+' RECORD'+(visible!==1?'S':'');
}}

let sortState={{col:null,dir:'asc'}};
function sortTable(col) {{
  const tbody=document.getElementById('tableBody'); if(!tbody) return;
  if(sortState.col===col) sortState.dir=sortState.dir==='asc'?'desc':'asc';
  else {{sortState.col=col;sortState.dir='asc';}}
  const colMap={{date:0,user:1,branch:2,serialNumber:4}};
  const ci=colMap[col]??0;
  Array.from(tbody.querySelectorAll('tr'))
    .sort((a,b)=>{{
      const av=a.cells[ci]?.textContent.trim()||'';
      const bv=b.cells[ci]?.textContent.trim()||'';
      return sortState.dir==='asc'?av.localeCompare(bv):bv.localeCompare(av);
    }}).forEach(r=>tbody.appendChild(r));
}}

// ─── Duplicate check ──────────────────────────────────────────────────────
function checkDuplicate(val) {{
  const editId=document.getElementById('editId').value;
  const dup=RECORDS.some(r=>r.serialNumber===val.toUpperCase()&&r.id!==editId);
  document.getElementById('dupWarn').style.display=dup?'block':'none';
}}

// ─── Access counter ───────────────────────────────────────────────────────
function updateAccessCounter() {{
  const n=document.querySelectorAll('.sys-check input:checked').length;
  document.getElementById('accessCounter').textContent=n+'/'+SYSTEMS.length+' SELECTED';
  document.querySelectorAll('.sys-check').forEach(lbl=>
    lbl.classList.toggle('checked',lbl.querySelector('input').checked)
  );
}}

// ─── Add modal ────────────────────────────────────────────────────────────
function showAddModal() {{
  document.getElementById('modalTitle').textContent='➕ NEW DEVICE RECORD';
  document.getElementById('editId').value='';
  ['fUser','fSerial','fSpeed'].forEach(id=>document.getElementById(id).value='');
  ['fBranch','fUnitType','fOS','fTelco1','fTelco2'].forEach(id=>document.getElementById(id).value='');
  document.getElementById('fDate').value=new Date().toISOString().split('T')[0];
  document.getElementById('fAcqDate').value='';
  document.getElementById('dupWarn').style.display='none';
  document.querySelectorAll('.err-msg').forEach(e=>e.textContent='');
  document.querySelectorAll('.sys-check input').forEach(cb=>cb.checked=false);
  updateAccessCounter();
  showModal('addModal');
}}

// ─── Edit ─────────────────────────────────────────────────────────────────
function editRecord(id) {{
  const r=RECORDS.find(x=>x.id===id); if(!r) return;
  document.getElementById('modalTitle').textContent='✏ EDIT RECORD';
  document.getElementById('editId').value=id;
  document.getElementById('fDate').value=r.date||'';
  document.getElementById('fUser').value=r.user||'';
  document.getElementById('fBranch').value=r.branch||'';
  document.getElementById('fUnitType').value=r.unitType||'';
  document.getElementById('fSerial').value=r.serialNumber||'';
  document.getElementById('fAcqDate').value=r.acquisitionDate||'';
  document.getElementById('fOS').value=r.os||'';
  document.getElementById('fTelco1').value=r.telco1||'';
  document.getElementById('fTelco2').value=r.telco2||'';
  document.getElementById('fSpeed').value=r.branchSpeed||'';
  document.querySelectorAll('.sys-check input').forEach(cb=>{{
    cb.checked=!!(r.systemAccess&&r.systemAccess[cb.value]);
  }});
  document.getElementById('dupWarn').style.display='none';
  document.querySelectorAll('.err-msg').forEach(e=>e.textContent='');
  updateAccessCounter();
  showModal('addModal');
}}

// ─── Submit ───────────────────────────────────────────────────────────────
function submitRecord() {{
  let valid=true;
  const setErr=(id,msg)=>{{document.getElementById(id).textContent=msg;valid=false;}};
  document.querySelectorAll('.err-msg').forEach(e=>e.textContent='');
  const date=document.getElementById('fDate').value;
  const user=document.getElementById('fUser').value.trim().toUpperCase();
  const branch=document.getElementById('fBranch').value;
  const unitType=document.getElementById('fUnitType').value;
  const serial=document.getElementById('fSerial').value.trim().toUpperCase();
  if(!date) setErr('err-date','Required');
  if(!user) setErr('err-user','Required');
  if(!branch) setErr('err-branch','Required');
  if(!unitType) setErr('err-unit','Required');
  if(!serial) setErr('err-serial','Required');
  if(!valid) return;
  const systemAccess={{}};
  document.querySelectorAll('.sys-check input').forEach(cb=>{{systemAccess[cb.value]=cb.checked;}});
  const payload={{
    id:document.getElementById('editId').value||null,
    date,user,branch,unitType,serialNumber:serial,
    acquisitionDate:document.getElementById('fAcqDate').value,
    os:document.getElementById('fOS').value,systemAccess,
    telco1:document.getElementById('fTelco1').value,
    telco2:document.getElementById('fTelco2').value,
    branchSpeed:document.getElementById('fSpeed').value.toUpperCase(),
  }};
  fetch('/api/save',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify(payload)}})
    .then(r=>r.json()).then(d=>{{
      if(d.ok){{toast(payload.id?'Record updated.':'Record saved.');setTimeout(()=>location.reload(),800);}}
      else toast('Error: '+d.error,'error');
    }}).catch(e=>toast('Network error: '+e.message,'error'));
}}

// ─── View ─────────────────────────────────────────────────────────────────
function viewRecord(id) {{
  const r=RECORDS.find(x=>x.id===id); if(!r) return;
  document.getElementById('viewTitle').textContent='RECORD — '+r.serialNumber;
  const fields=[
    ['DATE',r.date],['USER',r.user],['BRANCH',r.branch],['UNIT TYPE',r.unitType],
    ['SERIAL NUMBER',r.serialNumber],['ACQUISITION DATE',r.acquisitionDate||'—'],
    ['OPERATING SYSTEM',r.os||'—'],['PRIMARY TELCO',r.telco1||'—'],
    ['SECONDARY TELCO',r.telco2||'—'],['BRANCH SPEED',r.branchSpeed||'—'],
  ];
  const grid=fields.map(([k,v])=>
    `<div class="view-item"><div class="view-label">${{k}}</div><div class="view-val">${{v}}</div></div>`
  ).join('');
  const accessItems=SYSTEMS.map(s=>{{
    const has=r.systemAccess&&r.systemAccess[s];
    return `<div class="access-item ${{has?'access-yes':'access-no'}}">${{has?'✓':'✗'}} ${{s}}</div>`;
  }}).join('');
  const hcount=(r.history||[]).length;
  const histBtn=hcount>0
    ?`<button class="btn-hist" onclick="closeModal('viewModal');viewHistory('${{r.id}}')">📝 VIEW EDIT HISTORY (${{hcount}} version${{hcount!==1?'s':''}})</button>`
    :`<div style="font-size:11px;color:var(--text3);margin-top:4px">No edit history — record has never been modified.</div>`;
  document.getElementById('viewBody').innerHTML=`
    <div class="view-grid">${{grid}}</div>
    <div style="margin-bottom:16px">
      <div class="view-label" style="margin-bottom:8px">SYSTEM ACCESS</div>
      <div class="access-grid">${{accessItems}}</div>
    </div>
    ${{histBtn}}`;
  showModal('viewModal');
}}

// ─── History ──────────────────────────────────────────────────────────────
function viewHistory(id) {{
  const r=RECORDS.find(x=>x.id===id); if(!r) return;
  document.getElementById('histTitle').textContent='📝 EDIT HISTORY — '+r.serialNumber;
  const history=r.history||[];
  if(history.length===0){{
    document.getElementById('histBody').innerHTML=
      '<div class="empty"><div class="empty-icon">📭</div><div class="empty-title">NO HISTORY YET</div><div>This record has not been edited.</div></div>';
    showModal('histModal'); return;
  }}
  const allVersions=[
    {{...r, _isCurrent:true, _label:'CURRENT VERSION', _time:r.lastEditedAt||r.createdAt||''}},
    ...[...history].reverse().map((h,i)=>{{
      return {{...h,_isCurrent:false,_label:`VERSION ${{history.length-i}}`,_time:h.editedAt||''}};
    }})
  ];
  const html=allVersions.map(v=>{{
    const fields=[
      ['DATE',v.date],['USER',v.user],['BRANCH',v.branch],
      ['UNIT TYPE',v.unitType],['SERIAL',v.serialNumber],
      ['OS',v.os||'—'],['TELCO 1',v.telco1||'—'],
      ['TELCO 2',v.telco2||'—'],['SPEED',v.branchSpeed||'—'],
    ];
    const fieldHtml=fields.map(([k,val])=>
      `<div class="hist-field"><div class="hist-field-label">${{k}}</div><div class="hist-field-val">${{val||'—'}}</div></div>`
    ).join('');
    const sysHtml=SYSTEMS.map(s=>{{
      const has=v.systemAccess&&v.systemAccess[s];
      return `<span class="hist-sys-item ${{has?'hist-yes':'hist-no'}}">${{s}}</span>`;
    }}).join('');
    const changed=v.changedFields;
    const changedStr=changed?(Array.isArray(changed)?changed.join(', '):changed):'';
    return `<div class="hist-entry ${{v._isCurrent?'hist-current':''}}">
      <div class="hist-meta">
        <span class="hist-ver ${{v._isCurrent?'current':''}}">${{v._label}}</span>
        <span class="hist-time">${{v._time}}</span>
        ${{changedStr?`<span class="hist-changed">Changed: ${{changedStr}}</span>`:''}}
      </div>
      <div class="hist-fields">${{fieldHtml}}</div>
      <div class="hist-sys">${{sysHtml}}</div>
    </div>`;
  }}).join('');
  document.getElementById('histBody').innerHTML=`<div class="hist-timeline">${{html}}</div>`;
  showModal('histModal');
}}

// ─── Delete ───────────────────────────────────────────────────────────────
function confirmDelete(id) {{
  currentDeleteId=id;
  document.getElementById('confirmDeleteBtn').onclick=()=>{{
    fetch('/api/delete',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{id}})}})
      .then(r=>r.json()).then(d=>{{
        if(d.ok){{toast('Record deleted.','error');setTimeout(()=>location.reload(),800);}}
        else toast('Error: '+d.error,'error');
        closeModal('deleteModal');
      }}).catch(e=>toast('Network error: '+e.message,'error'));
  }};
  showModal('deleteModal');
}}

// ─── Export ───────────────────────────────────────────────────────────────
function selectExportOpt(radio) {{
  document.querySelectorAll('.export-opt').forEach(el=>el.classList.remove('selected'));
  radio.closest('.export-opt').classList.add('selected');
  document.getElementById('dateRangeWrap').style.display=radio.value==='date'?'grid':'none';
}}

function selectExportMode(radio) {{
  document.querySelectorAll('.export-mode-opt').forEach(el=>el.classList.remove('selected'));
  radio.closest('.export-mode-opt').classList.add('selected');
}}

function openExportModal() {{
  document.getElementById('includeHistory').checked=false;
  document.getElementById('histToggle').style.borderColor='var(--border2)';
  document.querySelector('input[name=exportScope][value=all]').checked=true;
  document.querySelector('input[name=exportMode][value=current]').checked=true;
  document.querySelectorAll('.export-opt').forEach(el=>el.classList.remove('selected'));
  document.querySelectorAll('.export-mode-opt').forEach(el=>el.classList.remove('selected'));
  document.getElementById('optAllLabel').classList.add('selected');
  document.getElementById('modeCurrentLabel').classList.add('selected');
  document.getElementById('dateRangeWrap').style.display='none';
  showModal('exportModal');
}}

function doExport() {{
  const scope=document.querySelector('input[name=exportScope]:checked').value;
  const mode=document.querySelector('input[name=exportMode]:checked').value;
  const includeHistory=document.getElementById('includeHistory').checked?'1':'0';
  let url='/api/export?history='+includeHistory+'&mode='+mode;
  if(scope==='date'){{
    const from=document.getElementById('exportDateFrom').value;
    const to=document.getElementById('exportDateTo').value;
    if(!from||!to){{toast('Please select both From and To dates.','error');return;}}
    url+='&from='+from+'&to='+to;
  }}
  fetch(url)
    .then(resp=>{{
      if(!resp.ok) throw new Error('Export failed');
      const cd=resp.headers.get('Content-Disposition')||'';
      const match=cd.match(/filename=([^ ;]+)/);
      const fname=match?match[1]:'SUCH_INVENTORY.xlsx';
      return resp.blob().then(blob=>{{
        const a=document.createElement('a');
        a.href=URL.createObjectURL(blob);
        a.download=fname; a.click();
        URL.revokeObjectURL(a.href);
      }});
    }})
    .then(()=>{{closeModal('exportModal');toast('Export downloaded!');}} )
    .catch(()=>toast('Export failed.','error'));
}}

// Initialize filter on load
window.addEventListener('load', function() {{
  filterTable();
}});
</script>
</body>
</html>"""


# ─── HTTP Handler ─────────────────────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args): pass

    def send_html(self, html, status=200):
        encoded=html.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type","text/html; charset=utf-8")
        self.send_header("Cache-Control", "no-cache, no-store, must-revalidate")
        self.send_header("Pragma", "no-cache")
        self.send_header("Expires", "0")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(encoded)

    def send_json(self, data):
        out=json.dumps(data).encode()
        self.send_response(200)
        self.send_header("Content-Type","application/json")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(out)

    def do_GET(self):
        parsed=urlparse(self.path)
        path=parsed.path

        if path in ("/","/index.html"):
            self.send_html(build_html(load_data()))

        elif path=="/api/export":
            qs=parse_qs(parsed.query)
            include_history = qs.get("history",["0"])[0]=="1"
            export_mode = qs.get("mode",["current"])[0]
            date_from = qs.get("from",[None])[0]
            date_to   = qs.get("to",[None])[0]

            all_records=load_data()
            if date_from and date_to:
                records_to_export=[r for r in all_records
                                   if date_from<=r.get("date","")<=date_to]
            else:
                records_to_export=all_records

            data,fname,ctype=do_excel_export(records_to_export, include_history, all_records, export_mode)
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Disposition", f"attachment; filename={fname}")
            self.send_header("Access-Control-Allow-Origin", "*")
            self.end_headers()
            self.wfile.write(data)

        else:
            self.send_response(404); self.end_headers()

    def do_POST(self):
        length=int(self.headers.get("Content-Length",0))
        body=self.rfile.read(length)
        path=urlparse(self.path).path

        # Add CORS headers for preflight
        if path=="/api/save" or path=="/api/delete":
            self.send_response(200)
            self.send_header("Access-Control-Allow-Origin", "*")
            self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
            self.send_header("Access-Control-Allow-Headers", "Content-Type")
            self.end_headers()

        try:
            payload=json.loads(body)
            records=load_data()

            if path=="/api/save":
                rid=payload.get("id")
                now=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                if rid:
                    # Snapshot old record into history before overwriting
                    existing=next((r for r in records if r["id"]==rid), None)
                    if existing:
                        simple_keys=["date","user","branch","unitType","serialNumber",
                                     "acquisitionDate","os","telco1","telco2","branchSpeed"]
                        changed=[]
                        for k in simple_keys:
                            if existing.get(k,"")!=payload.get(k,""):
                                changed.append(k)
                        old_sa=existing.get("systemAccess",{})
                        new_sa=payload.get("systemAccess",{})
                        for s in SYSTEMS:
                            if bool(old_sa.get(s))!=bool(new_sa.get(s)):
                                changed.append(s)
                        if changed:  # Only create history if something changed
                            snap={k:existing.get(k) for k in simple_keys}
                            snap["systemAccess"]={k:v for k,v in old_sa.items()}
                            snap["editedAt"]=now
                            snap["changedFields"]=changed
                            history = existing.get("history",[])+[snap]
                            payload["history"] = history
                            payload["lastEditedAt"]=now
                            payload["createdAt"]=existing.get("createdAt",now)
                        else:
                            # No changes, keep existing history
                            payload["history"] = existing.get("history",[])
                            payload["lastEditedAt"] = existing.get("lastEditedAt", now)
                            payload["createdAt"] = existing.get("createdAt", now)
                    records=[payload if r["id"]==rid else r for r in records]
                else:
                    payload["id"]=str(uuid.uuid4())
                    payload["history"]=[]
                    payload["createdAt"]=now
                    records.append(payload)
                save_data(records)
                self.send_json({"ok":True})

            elif path=="/api/delete":
                rid=payload.get("id")
                records=[r for r in records if r["id"]!=rid]
                save_data(records)
                self.send_json({"ok":True})

            else:
                self.send_json({"ok":False,"error":"Unknown endpoint"})

        except Exception as e:
            self.send_json({"ok":False,"error":str(e)})

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

# ─── Main ─────────────────────────────────────────────────────────────────────
if __name__=="__main__":
    PORT=int(os.environ.get("PORT",8080))
    server=HTTPServer(("0.0.0.0",PORT),Handler)
    local_ip = get_local_ip()
    print("="*58)
    print("  IT Operations Device Inventory System (SUCH)")
    print("="*58)
    print(f"  Local URL :  http://localhost:{PORT}")
    print(f"  Network   :  http://{local_ip}:{PORT}")
    print(f"  Data file :  {os.path.abspath(DATA_FILE)}")
    print()
    print("  Access from any device on the same network using")
    print(f"  http://{local_ip}:{PORT} from your mobile/tablet")
    print()
    print("  Press Ctrl+C to stop.")
    print("="*58)
    def open_browser():
        import time; time.sleep(1)
        webbrowser.open(f"http://localhost:{PORT}")
    threading.Thread(target=open_browser, daemon=True).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n  Server stopped.")