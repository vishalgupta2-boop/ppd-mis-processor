from flask import Flask, request, send_file, jsonify, render_template_string
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from collections import defaultdict
import datetime, io, os

try:
    from pyxlsb import open_workbook as open_xlsb
    HAS_XLSB = True
except:
    HAS_XLSB = False

import openpyxl

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 300 * 1024 * 1024  # 300MB

# ── HTML template ─────────────────────────────────────────────────────────────
HTML = '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>PPD Purple Drone — MIS Processor</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@400;500;600&display=swap');
*{box-sizing:border-box;margin:0;padding:0;}
:root{--p:#7030A0;--pm:#9c4dcc;--bg:#0f0a17;--card:#1e1229;--border:rgba(160,100,220,0.2);--border2:rgba(160,100,220,0.4);--text:#f0e8ff;--muted:#9b89b0;}
body{font-family:'Sora',sans-serif;background:var(--bg);color:var(--text);min-height:100vh;display:flex;justify-content:center;padding:2rem 1rem 4rem;}
.wrap{width:100%;max-width:700px;}
.hdr{display:flex;align-items:center;gap:16px;margin-bottom:2rem;padding-bottom:1.5rem;border-bottom:0.5px solid var(--border);}
.logo{width:50px;height:50px;background:linear-gradient(135deg,var(--p),var(--pm));border-radius:14px;display:flex;align-items:center;justify-content:center;flex-shrink:0;}
.logo svg{width:27px;height:27px;fill:white;}
.hdr h1{font-size:19px;font-weight:600;letter-spacing:-0.3px;}
.hdr p{font-size:12px;color:var(--muted);margin-top:3px;}
.badge{margin-left:auto;font-size:11px;font-weight:600;padding:4px 12px;border-radius:20px;border:1px solid var(--border2);color:var(--pm);background:rgba(112,48,160,0.1);white-space:nowrap;}
.section{margin-bottom:1.25rem;}
.slabel{font-size:11px;font-weight:600;letter-spacing:1px;text-transform:uppercase;color:var(--muted);margin-bottom:10px;}
.dz{border:1.5px dashed var(--border2);border-radius:16px;padding:2.5rem 2rem;text-align:center;cursor:pointer;background:var(--card);transition:border-color 0.2s;margin-bottom:1rem;position:relative;}
.dz:hover{border-color:var(--pm);background:rgba(112,48,160,0.07);}
.dz input{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%;}
.dz-ico{width:52px;height:52px;background:rgba(112,48,160,0.15);border-radius:13px;display:flex;align-items:center;justify-content:center;margin:0 auto 12px;}
.dz-ico svg{width:26px;height:26px;fill:var(--pm);}
.dz h3{font-size:15px;font-weight:500;margin-bottom:4px;}
.dz p{font-size:13px;color:var(--muted);}
.dz p em{color:var(--pm);font-style:normal;font-weight:500;}
.chip{display:none;align-items:center;gap:12px;padding:11px 15px;background:rgba(112,48,160,0.12);border:1px solid rgba(160,100,220,0.3);border-radius:11px;margin-bottom:1rem;}
.chip.on{display:flex;}
.chip-i{width:34px;height:34px;background:var(--p);border-radius:8px;display:flex;align-items:center;justify-content:center;flex-shrink:0;}
.chip-i svg{width:17px;height:17px;fill:white;}
.chip-n{font-size:13px;font-weight:500;flex:1;word-break:break-all;color:#d4b8f5;}
.chip-s{font-size:12px;color:var(--muted);white-space:nowrap;}
.chip-x{background:none;border:none;color:var(--muted);cursor:pointer;padding:5px;border-radius:5px;display:flex;}
.chip-x svg{width:15px;height:15px;fill:currentColor;}
.filters{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:1.5rem;}
.fg label{display:block;font-size:11px;font-weight:500;color:var(--muted);margin-bottom:5px;}
.fg select{width:100%;padding:9px 28px 9px 12px;background:var(--card);color:var(--text);border:1px solid var(--border2);border-radius:9px;font-size:13px;font-family:'Sora',sans-serif;cursor:pointer;appearance:none;background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 24 24' fill='%239b89b0'%3E%3Cpath d='M7 10l5 5 5-5z'/%3E%3C/svg%3E");background-repeat:no-repeat;background-position:right 10px center;}
.fg select:focus{outline:none;border-color:var(--pm);}
.btn{width:100%;padding:13px;border:none;border-radius:12px;background:linear-gradient(135deg,var(--p),var(--pm));color:white;font-size:15px;font-weight:600;font-family:'Sora',sans-serif;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:9px;transition:opacity 0.15s;}
.btn:hover:not(:disabled){opacity:0.88;}
.btn:disabled{opacity:0.35;cursor:not-allowed;}
.btn svg{width:18px;height:18px;fill:white;}
.prog{display:none;background:var(--card);border:1px solid var(--border);border-radius:14px;padding:1.5rem;margin-top:1rem;}
.prog.on{display:block;}
.steps{display:flex;margin-bottom:1.25rem;}
.st{flex:1;display:flex;flex-direction:column;align-items:center;gap:6px;position:relative;}
.st:not(:last-child)::after{content:'';position:absolute;top:13px;left:50%;width:100%;height:2px;background:var(--border);z-index:0;transition:background 0.4s;}
.st.done:not(:last-child)::after{background:var(--p);}
.st-d{width:26px;height:26px;border-radius:50%;background:#231530;border:1.5px solid var(--border2);display:flex;align-items:center;justify-content:center;z-index:1;flex-shrink:0;}
.st-d svg{width:12px;height:12px;fill:var(--muted);}
.st.active .st-d{background:var(--p);border-color:var(--pm);animation:glow 1.4s infinite;}
.st.done .st-d{background:var(--p);border-color:var(--pm);}
.st.active .st-d svg,.st.done .st-d svg{fill:white;}
.st-l{font-size:10px;color:var(--muted);text-align:center;}
.st.active .st-l,.st.done .st-l{color:var(--pm);font-weight:500;}
@keyframes glow{0%,100%{box-shadow:0 0 0 0 rgba(156,77,204,0.5);}50%{box-shadow:0 0 0 6px rgba(156,77,204,0);}}
.pb{background:#231530;border-radius:99px;height:4px;overflow:hidden;}
.pf{height:100%;background:linear-gradient(90deg,var(--p),var(--pm));border-radius:99px;transition:width 0.4s;width:0;}
.pm-t{font-size:13px;color:var(--muted);text-align:center;margin-top:9px;}
.err{display:none;background:rgba(239,83,80,0.08);border:1px solid rgba(239,83,80,0.3);border-radius:11px;padding:12px 15px;font-size:13px;color:#ff8a80;margin-top:1rem;gap:9px;align-items:flex-start;}
.err.on{display:flex;}
.err svg{width:17px;height:17px;fill:#ff8a80;flex-shrink:0;margin-top:1px;}
.res{display:none;margin-top:1rem;background:var(--card);border:1px solid rgba(76,175,80,0.3);border-radius:14px;overflow:hidden;}
.res.on{display:block;}
.res-h{background:rgba(76,175,80,0.12);border-bottom:1px solid rgba(76,175,80,0.2);padding:13px 17px;display:flex;align-items:center;gap:11px;}
.res-h svg{width:21px;height:21px;fill:#4caf50;flex-shrink:0;}
.res-t{font-size:14px;font-weight:500;color:#a5d6a7;}
.res-s{font-size:12px;color:#81c784;margin-top:2px;}
.res-b{padding:15px 17px;}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-bottom:14px;}
.stat{background:#231530;border-radius:10px;padding:11px;text-align:center;border:1px solid var(--border);}
.stat-v{font-size:21px;font-weight:600;color:var(--pm);}
.stat-l{font-size:11px;color:var(--muted);margin-top:3px;}
.dl{width:100%;padding:11px;background:rgba(112,48,160,0.15);border:1px solid rgba(160,100,220,0.4);border-radius:9px;font-size:14px;font-weight:500;color:#d4b8f5;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:8px;transition:background 0.15s;text-decoration:none;}
.dl:hover{background:rgba(112,48,160,0.28);}
.dl svg{width:16px;height:16px;fill:currentColor;}
.foot{text-align:center;font-size:11px;color:var(--muted);margin-top:2rem;}
</style>
</head>
<body>
<div class="wrap">
  <div class="hdr">
    <div class="logo"><svg viewBox="0 0 24 24"><path d="M12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6zm-7-2a2 2 0 1 0 0-4 2 2 0 0 0 0 4zm14 0a2 2 0 1 0 0-4 2 2 0 0 0 0 4zM5 19a2 2 0 1 0 0-4 2 2 0 0 0 0 4zm14 0a2 2 0 1 0 0-4 2 2 0 0 0 0 4z"/></svg></div>
    <div><h1>PPD Purple Drone — MIS Processor</h1><p>Upload daily MIS file · Formatted pivot with filters generated instantly</p></div>
    <div class="badge">Daily MIS</div>
  </div>

  <div class="section">
    <div class="slabel">Step 1 — Upload MIS file</div>
    <div class="dz" id="dz">
      <input type="file" id="fi" accept=".xlsx,.xls,.xlsb,.csv"/>
      <div class="dz-ico"><svg viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8l-6-6zm4 18H6V4h7v5h5v11z"/></svg></div>
      <h3>Drop your MIS file here</h3>
      <p>or <em>click to browse</em> · .xlsx .xlsb .xls .csv supported</p>
    </div>
    <div class="chip" id="chip">
      <div class="chip-i"><svg viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8l-6-6zm4 18H6V4h7v5h5v11z"/></svg></div>
      <div class="chip-n" id="cn"></div>
      <div class="chip-s" id="cs"></div>
      <button class="chip-x" id="cx"><svg viewBox="0 0 24 24"><path d="M19 6.41L17.59 5 12 10.59 6.41 5 5 6.41 10.59 12 5 17.59 6.41 19 12 13.41 17.59 19 19 17.59 13.41 12z"/></svg></button>
    </div>
  </div>

  <div class="section">
    <div class="slabel">Step 2 — Filters</div>
    <div class="filters">
      <div class="fg"><label>Round</label><select id="fR"><option value="">(All)</option><option value="PPD Self">PPD Self</option><option value="PPD Partner">PPD Partner</option></select></div>
      <div class="fg"><label>SDD / NDD</label><select id="fS"><option value="">(All)</option><option value="SDD">SDD</option><option value="NDD">NDD</option></select></div>
      <div class="fg"><label>Mode of Transport</label><select id="fM"><option value="Air" selected>Air</option><option value="Surface">Surface</option><option value="">(All)</option></select></div>
      <div class="fg"><label>Channel</label><select id="fC"><option value="">(All)</option><option value="B2B">B2B</option><option value="B2C">B2C</option></select></div>
    </div>
  </div>

  <button class="btn" id="gb" disabled>
    <svg viewBox="0 0 24 24"><path d="M19 9h-4V3H9v6H5l7 7 7-7zM5 18v2h14v-2H5z"/></svg>
    Generate Performance Excel
  </button>

  <div class="prog" id="prog">
    <div class="steps">
      <div class="st" id="s1"><div class="st-d"><svg viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16h12V8l-6-6z"/></svg></div><div class="st-l">Uploading</div></div>
      <div class="st" id="s2"><div class="st-d"><svg viewBox="0 0 24 24"><path d="M3 18h18v-2H3v2zm0-5h18v-2H3v2zm0-7v2h18V6H3z"/></svg></div><div class="st-l">Processing</div></div>
      <div class="st" id="s3"><div class="st-d"><svg viewBox="0 0 24 24"><path d="M19 3H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2z"/></svg></div><div class="st-l">Pivoting</div></div>
      <div class="st" id="s4"><div class="st-d"><svg viewBox="0 0 24 24"><path d="M3 3h18v2H3zm0 4h18v2H3zm0 4h12v2H3z"/></svg></div><div class="st-l">Formatting</div></div>
      <div class="st" id="s5"><div class="st-d"><svg viewBox="0 0 24 24"><path d="M9 16.17L4.83 12l-1.42 1.41L9 19 21 7l-1.41-1.41z"/></svg></div><div class="st-l">Done</div></div>
    </div>
    <div class="pb"><div class="pf" id="pf"></div></div>
    <div class="pm-t" id="pm">Starting…</div>
  </div>

  <div class="err" id="eb"><svg viewBox="0 0 24 24"><path d="M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm1 15h-2v-2h2v2zm0-4h-2V7h2v6z"/></svg><span id="em"></span></div>

  <div class="res" id="res">
    <div class="res-h"><svg viewBox="0 0 24 24"><path d="M9 16.17L4.83 12l-1.42 1.41L9 19 21 7l-1.41-1.41z"/></svg>
      <div><div class="res-t">Performance file ready!</div><div class="res-s" id="rfn"></div></div>
    </div>
    <div class="res-b">
      <div class="stats">
        <div class="stat"><div class="stat-v" id="sDC">—</div><div class="stat-l">DCs</div></div>
        <div class="stat"><div class="stat-v" id="sAW">—</div><div class="stat-l">Total AWBs</div></div>
        <div class="stat"><div class="stat-v" id="sDT" style="font-size:13px;padding-top:5px">—</div><div class="stat-l">Date range</div></div>
      </div>
      <a class="dl" id="dlb" href="#"><svg viewBox="0 0 24 24"><path d="M19 9h-4V3H9v6H5l7 7 7-7zM5 18v2h14v-2H5z"/></svg>Download Excel</a>
    </div>
  </div>
  <div class="foot">All processing happens on the server · Your data is not stored</div>
</div>

<script>
const dz=document.getElementById('dz'),fi=document.getElementById('fi');
const chip=document.getElementById('chip'),cn=document.getElementById('cn'),cs=document.getElementById('cs'),cx=document.getElementById('cx');
const gb=document.getElementById('gb'),prog=document.getElementById('prog'),pf=document.getElementById('pf'),pm=document.getElementById('pm');
const eb=document.getElementById('eb'),em=document.getElementById('em'),res=document.getElementById('res');
let file=null;

const fmtSz=b=>b<1048576?Math.round(b/1024)+' KB':(b/1048576).toFixed(1)+' MB';
function setp(n,pct,msg){for(let i=1;i<=5;i++)document.getElementById('s'+i).className='st'+(i<n?' done':i===n?' active':'');pf.style.width=pct+'%';pm.textContent=msg;}
function shErr(m){eb.className='err on';em.textContent=m;gb.disabled=false;prog.className='prog';}
function pick(f){file=f;cn.textContent=f.name;cs.textContent=fmtSz(f.size);chip.className='chip on';gb.disabled=false;res.className='res';eb.className='err';prog.className='prog';}
dz.addEventListener('dragover',e=>{e.preventDefault();dz.style.borderColor='#9c4dcc';});
dz.addEventListener('dragleave',()=>dz.style.borderColor='');
dz.addEventListener('drop',e=>{e.preventDefault();dz.style.borderColor='';if(e.dataTransfer.files[0])pick(e.dataTransfer.files[0]);});
fi.addEventListener('change',()=>{if(fi.files[0])pick(fi.files[0]);});
cx.addEventListener('click',()=>{file=null;chip.className='chip';gb.disabled=true;fi.value='';});

gb.addEventListener('click',async()=>{
  if(!file)return;
  gb.disabled=true; res.className='res'; eb.className='err'; prog.className='prog on';
  setp(1,10,'Uploading file…');

  const fd=new FormData();
  fd.append('file',file);
  fd.append('round',document.getElementById('fR').value);
  fd.append('sdd',document.getElementById('fS').value);
  fd.append('mode',document.getElementById('fM').value);
  fd.append('channel',document.getElementById('fC').value);

  // Fake progress while uploading
  let t=setInterval(()=>{
    const cur=parseInt(pf.style.width)||10;
    if(cur<60){pf.style.width=(cur+2)+'%';}
  },300);

  setp(2,20,'Processing rows…');

  try{
    const resp=await fetch('/process',{method:'POST',body:fd});
    clearInterval(t);
    if(!resp.ok){
      const err=await resp.json();
      shErr(err.error||'Server error. Please try again.');
      return;
    }
    setp(4,85,'Formatting Excel…');
    const blob=await resp.blob();
    setp(5,100,'Done!');

    const stats=JSON.parse(resp.headers.get('X-Stats')||'{}');
    document.getElementById('sDC').textContent=stats.dcs||'—';
    document.getElementById('sAW').textContent=(stats.awbs||0).toLocaleString('en-IN');
    document.getElementById('sDT').textContent=stats.dates||'—';

    const today=new Date();
    const dd=String(today.getDate()).padStart(2,'0');
    const mm=['JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC'][today.getMonth()];
    const fname=`PPD_MIS_${dd}${mm}${today.getFullYear()}_Performance.xlsx`;
    document.getElementById('rfn').textContent=fname;

    const url=URL.createObjectURL(blob);
    const dlb=document.getElementById('dlb');
    dlb.href=url; dlb.download=fname;
    res.className='res on';
    gb.disabled=false;
  }catch(e){
    clearInterval(t);
    shErr('Connection error: '+e.message);
  }
});
</script>
</body>
</html>'''

# ── Processing logic ──────────────────────────────────────────────────────────
def fmt_date(v):
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime('%d-%b-%Y')
    s = str(v or '').strip()
    if not s or s.lower() in ('na','none','#n/a'): return None
    for fmt in ('%Y-%m-%d %H:%M:%S','%Y-%m-%d','%d-%b-%Y','%d/%m/%Y'):
        try: return datetime.datetime.strptime(s.split(' ')[0], fmt.split(' ')[0]).strftime('%d-%b-%Y')
        except: pass
    return None

def read_file(file_storage):
    name = file_storage.filename.lower()
    data = file_storage.read()
    buf = io.BytesIO(data)

    if name.endswith('.xlsb'):
        if not HAS_XLSB:
            raise ValueError('xlsb format requires pyxlsb. Please convert to .xlsx first.')
        rows = []
        from pyxlsb import open_workbook
        buf.seek(0)
        # Save to temp file for pyxlsb
        import tempfile
        with tempfile.NamedTemporaryFile(suffix='.xlsb', delete=False) as tmp:
            tmp.write(data); tmp_path = tmp.name
        with open_workbook(tmp_path) as wb:
            sheet_name = next((s for s in wb.sheets if 'raw' in s.lower()), wb.sheets[0])
            with wb.get_sheet(sheet_name) as ws:
                for row in ws.rows():
                    rows.append([c.v for c in row])
        os.unlink(tmp_path)
        return rows

    elif name.endswith('.csv'):
        import csv
        buf.seek(0)
        text = data.decode('utf-8-sig', errors='replace')
        return list(csv.reader(text.splitlines()))

    else:
        buf.seek(0)
        wb = openpyxl.load_workbook(buf, read_only=True, data_only=True)
        sheet_name = next((s for s in wb.sheetnames if 'raw' in s.lower()), None) or wb.sheetnames[0]
        ws = wb[sheet_name]
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(list(row))
        wb.close()
        return rows

def build_pivot(rows, f_round, f_sdd, f_mode, f_channel):
    # Find header row
    hi = 0
    for i, r in enumerate(rows[:5]):
        if r and any(str(v or '').lower() in ('dc','status','channel','round') for v in r):
            hi = i; break

    hdrs = [str(v or '').strip().lower() for v in rows[hi]]
    def col(pat):
        import re
        for i,h in enumerate(hdrs):
            if re.search(pat, h): return i
        return -1

    ci = {
        'ch':  col(r'^channel$'),
        'dc':  col(r'^dc$'),
        'ofd': col(r'ofd'),
        'sdd': col(r'sdd'),
        'st':  col(r'^status$'),
        'rnd': col(r'^round$'),
        's2d': col(r's2d|performance'),
    }
    defaults = {'ch':2,'dc':12,'ofd':13,'sdd':18,'st':22,'rnd':33,'s2d':35}
    for k,v in defaults.items():
        if ci[k] < 0: ci[k] = v

    pivot = {}; dc_order = []; dc_dates = defaultdict(list)
    all_dates = set(); total = 0
    B = ['0','1','2','3','Pending']

    for i, row in enumerate(rows):
        if i <= hi: continue
        if not row or not any(v is not None and v != '' for v in row): continue
        try:
            dc  = str(row[ci['dc']] or '').strip()
            if not dc or dc.lower() in ('none','na','#n/a'): continue
            ds  = fmt_date(row[ci['ofd']])
            if not ds: continue
            st  = str(row[ci['st']] or '').strip().lower()
            s2d = row[ci['s2d']]
            rnd = str(row[ci['rnd']] or '').strip()
            sdd = str(row[ci['sdd']] or '').strip()
            ch  = str(row[ci['ch']] or '').strip()

            if f_round   and rnd.lower() != f_round.lower():   continue
            if f_sdd     and sdd.lower() != f_sdd.lower():     continue
            if f_channel and ch.lower()  != f_channel.lower(): continue

            try: n = int(float(s2d)); bkt = str(n) if st == 'delivered' and n in [0,1,2,3] else 'Pending'
            except: bkt = 'Pending'

            if dc not in pivot: pivot[dc] = {}; dc_order.append(dc)
            if ds not in pivot[dc]: pivot[dc][ds] = {}; dc_dates[dc].append(ds)
            pivot[dc][ds][bkt] = pivot[dc][ds].get(bkt, 0) + 1
            all_dates.add(ds); total += 1
        except: continue

    return pivot, dc_order, dc_dates, all_dates, total

def build_excel(pivot, dc_order, dc_dates, all_dates, total, f_round, f_sdd, f_mode, f_channel):
    PURPLE='7030A0'; WHITE='FFFFFF'; CITY='D9D2E9'; FPINK='EAD1DC'; FVAL='FCE4EC'
    B = ['0','1','2','3','Pending']

    def fill(h): return PatternFill('solid', fgColor=h)
    def bdr(med=False):
        s = Side(style='medium' if med else 'thin')
        return Border(top=s, bottom=s, left=s, right=s)
    def hf(color=WHITE, bold=True): return Font(name='Arial', bold=bold, color=color, size=10)
    def df(bold=False, color='000000'): return Font(name='Arial', bold=bold, color=color, size=10)
    CTR = Alignment(horizontal='center', vertical='center')
    LFT = Alignment(horizontal='left', vertical='center')

    wb = Workbook(); ws = wb.active; ws.title = 'Pivot'
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['H'].width = 3
    ws.column_dimensions['I'].width = 28
    for c in ['B','C','D','E','F','G','J','K','L','M','N','O']:
        ws.column_dimensions[c].width = 10

    fkeys = ['Channel','Round','SDD NDD','Mode of Transport']
    fvals = {'Channel': f_channel or '(All)', 'Round': f_round or '(All)',
             'SDD NDD': f_sdd or '(All)', 'Mode of Transport': f_mode or '(All)'}
    for r, k in enumerate(fkeys, 1):
        for col, val, bg, bold in [(1,k,FPINK,True),(2,fvals[k],FVAL,False),(9,k,FPINK,True),(10,fvals[k],FVAL,False)]:
            c = ws.cell(r, col, val); c.font = df(bold=bold); c.fill = fill(bg); c.alignment = LFT; c.border = bdr()
        ws.row_dimensions[r].height = 16

    ws.row_dimensions[5].height = 8

    for col, val in [(1,'Count of AWB'),(2,'Column Labels'),(9,'Count of AWB'),(10,'Column Labels')]:
        c = ws.cell(6, col, val); c.font = hf(); c.fill = fill(PURPLE); c.alignment = LFT; c.border = bdr()
    ws.row_dimensions[6].height = 16

    for start in [1, 9]:
        for i, lbl in enumerate(['Row Labels','0','1','2','3','Pending','Grand Total']):
            c = ws.cell(7, start+i, lbl); c.font = hf(); c.fill = fill(PURPLE)
            c.alignment = LFT if i == 0 else CTR; c.border = bdr(True)
    ws.row_dimensions[7].height = 20

    gc = defaultdict(int); cur = 8
    sorted_dates = sorted(all_dates, key=lambda x: datetime.datetime.strptime(x, '%d-%b-%Y'))

    for dc in dc_order:
        dcc = defaultdict(int); drows = []
        for ds in dc_dates[dc]:
            d = pivot[dc].get(ds, {})
            drc = {b: d.get(b, 0) for b in B}; dt = sum(drc.values())
            drows.append((ds, drc, dt))
            for b in B: dcc[b] += drc[b]; gc[b] += drc[b]
        dct = sum(dcc.values())

        ws.row_dimensions[cur].height = 16
        for col in range(1,8):
            c = ws.cell(cur,col); c.font=df(True); c.fill=fill(CITY); c.border=bdr(); c.alignment=LFT if col==1 else CTR
            if col==1: c.value=dc
            elif col<=6: c.value=dcc[B[col-2]] or None
            else: c.value=dct or None
        for col in range(9,16):
            c = ws.cell(cur,col); c.font=df(True); c.fill=fill(CITY); c.border=bdr(); c.alignment=LFT if col==9 else CTR
            if col==9: c.value=dc
            elif col<=14:
                p=dcc[B[col-10]]/dct if dct else 0; c.value=p or None
                if p: c.number_format='0.00%'
            else: c.value=1 if dct else None; c.number_format='0.00%' if dct else ''
        cur += 1

        for ds, drc, dt in drows:
            ws.row_dimensions[cur].height = 15
            for col in range(1,8):
                c=ws.cell(cur,col); c.font=df(); c.fill=fill(WHITE); c.border=bdr(); c.alignment=LFT if col==1 else CTR
                if col==1: c.value=ds
                elif col<=6: c.value=drc[B[col-2]] or None
                else: c.value=dt or None
            for col in range(9,16):
                c=ws.cell(cur,col); c.font=df(); c.fill=fill(WHITE); c.border=bdr(); c.alignment=LFT if col==9 else CTR
                if col==9: c.value=ds
                elif col<=14:
                    p=drc[B[col-10]]/dt if dt else 0; c.value=p or None
                    if p: c.number_format='0.00%'
                else: c.value=1 if dt else None; c.number_format='0.00%' if dt else ''
            cur += 1

    gt = sum(gc.values()); ws.row_dimensions[cur].height = 20
    for col in range(1,8):
        c=ws.cell(cur,col); c.font=hf(); c.fill=fill(PURPLE); c.border=bdr(True); c.alignment=LFT if col==1 else CTR
        if col==1: c.value='Grand Total'
        elif col<=6: c.value=gc[B[col-2]] or None
        else: c.value=gt
    for col in range(9,16):
        c=ws.cell(cur,col); c.font=hf(); c.fill=fill(PURPLE); c.border=bdr(True); c.alignment=LFT if col==9 else CTR
        if col==9: c.value='Grand Total'
        elif col<=14:
            p=gc[B[col-10]]/gt if gt else 0; c.value=p or None
            if p: c.number_format='0.00%'
        else: c.value=1 if gt else None; c.number_format='0.00%' if gt else ''

    ws.auto_filter.ref = f'A7:G{cur}'
    ws.freeze_panes = 'A8'

    out = io.BytesIO(); wb.save(out); out.seek(0)
    return out, len(dc_order), gt, sorted_dates

# ── Routes ────────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template_string(HTML)

@app.route('/process', methods=['POST'])
def process():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    if not f.filename:
        return jsonify({'error': 'Empty filename'}), 400

    f_round   = request.form.get('round', '')
    f_sdd     = request.form.get('sdd', '')
    f_mode    = request.form.get('mode', '')
    f_channel = request.form.get('channel', '')

    try:
        rows = read_file(f)
        pivot, dc_order, dc_dates, all_dates, total = build_pivot(rows, f_round, f_sdd, f_mode, f_channel)
        if not dc_order:
            return jsonify({'error': 'No data found after applying filters. Try setting all filters to (All).'}), 400
        out, n_dcs, n_awbs, sorted_dates = build_excel(pivot, dc_order, dc_dates, all_dates, total, f_round, f_sdd, f_mode, f_channel)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

    import json
    date_range = ''
    if sorted_dates:
        d1 = sorted_dates[0].split('-'); d2 = sorted_dates[-1].split('-')
        date_range = f"{d1[0]}–{d2[0]} {d1[1]}" if len(sorted_dates) > 1 else sorted_dates[0]

    stats = json.dumps({'dcs': n_dcs, 'awbs': n_awbs, 'dates': date_range})
    response = send_file(out, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                         as_attachment=True, download_name='PPD_MIS_Performance.xlsx')
    response.headers['X-Stats'] = stats
    response.headers['Access-Control-Expose-Headers'] = 'X-Stats'
    return response

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
