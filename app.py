import sqlite3, csv, json, io, os, urllib.request, base64, zipfile, re
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse
from datetime import datetime
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
OUT_DIR = os.path.join(BASE_DIR, "generated_docs")
os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(OUT_DIR, exist_ok=True)
DB = os.path.join(DATA_DIR, "rajib_assistant.db")

def db():
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    con.execute("CREATE TABLE IF NOT EXISTS settings(k TEXT PRIMARY KEY, v TEXT)")
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('password','1234')")
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('gemini_key','')")
    con.execute("CREATE TABLE IF NOT EXISTS companies(id INTEGER PRIMARY KEY, name TEXT NOT NULL, address TEXT, trade_license TEXT, owner_name TEXT, owner_nid TEXT, created_at TEXT NOT NULL)")
    con.execute("CREATE TABLE IF NOT EXISTS employees(id INTEGER PRIMARY KEY, company_id INTEGER NOT NULL, name TEXT, designation TEXT, employee_id TEXT, department TEXT, joining_date TEXT, salary TEXT)")
    con.execute("CREATE TABLE IF NOT EXISTS cases(id INTEGER PRIMARY KEY, case_no TEXT, court TEXT, parties TEXT, next_date TEXT)")
    con.commit()
    return con

def get_setting(k):
    con = db()
    r = con.execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone()
    con.close()
    return r["v"] if r else ""

def clean(s): return str(s or "").strip()

def ask_ai(prompt, image_b64=None, mime_type="image/jpeg"):
    api_key = os.environ.get("GEMINI_API_KEY") or get_setting("gemini_key")
    if api_key:
        url = f"https://googleapis.com{api_key}"
        parts = [{"text": prompt}]
        if image_b64:
            parts.append({"inline_data": {"mime_type": mime_type, "data": image_b64}})
        payload = json.dumps({"contents": [{"parts": parts}]}).encode("utf-8")
        req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=90) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                return data["candidates"][0]["content"]["parts"][0]["text"]
        except Exception as e:
            return f"Gemini API ত্রুটি: {str(e)}"
    return "দয়া করে '৮. সেটিংস ও API' ট্যাবে গিয়ে আপনার ফ্রি Google Gemini API Key যুক্ত করুন।"

def make_docx(title, content, prefix="Doc"):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(1.2); sec.left_margin = Inches(1.2)
        sec.right_margin = Inches(1.0); sec.bottom_margin = Inches(1.0)
    if title:
        h = doc.add_paragraph(title)
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in h.runs: r.bold = True; r.font.name = "Nikosh"; r.font.size = Pt(14)
    for line in content.split("\n"):
        if line.strip() == "---PAGE_BREAK---":
            doc.add_page_break(); continue
        p = doc.add_paragraph(line)
        for run in p.runs: run.font.name = "Nikosh"; run.font.size = Pt(11.5)
    fname = f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    doc.save(os.path.join(OUT_DIR, fname))
    return fname
import email, email.policy

def parse_multipart(headers, body):
    msg = email.message_from_bytes(b"Content-Type: " + headers["Content-Type"].encode() + b"\r\n\r\n" + body, policy=email.policy.default)
    res = {}
    for part in msg.iter_parts():
        name = part.get_param("name", header="content-disposition")
        if name:
            res[name] = (part.get_filename(), part.get_payload(decode=True))
    return res

HTML = """<!DOCTYPE html>
<html lang="bn">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>এডভোকেট রাজীব মোল্ল্যা | AI Legal & Compliance System</title>
<style>
body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;background:#f1f5f9;margin:0;color:#0f172a}
.top{background:#14233b;color:#fff;padding:16px 24px;display:flex;justify-content:space-between;align-items:center}
.box{max-width:1180px;margin:18px auto;background:#fff;padding:22px;border-radius:10px;box-shadow:0 2px 12px rgba(0,0,0,.08)}
.tabs{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:18px;border-bottom:2px solid #e2e8f0;padding-bottom:10px}
.tab{padding:9px 14px;border:none;border-radius:6px;background:#e2e8f0;cursor:pointer;font-weight:bold;font-size:13.5px}
.tab.active{background:#14233b;color:#fff}
.sec{display:none}.sec.active{display:block}
input,select,textarea{padding:9px;border:1px solid #cbd5e1;border-radius:6px;width:100%;margin-bottom:10px;box-sizing:border-box;font-size:14px;font-family:inherit}
textarea{min-height:100px;resize:vertical}
button.save{background:#14233b;color:#fff;border:none;padding:10px 18px;border-radius:6px;cursor:pointer;font-weight:bold;font-size:14px;margin-right:6px;margin-bottom:6px}
button.green{background:#15803d}
button.purple{background:#6d28d9}
table{width:100%;border-collapse:collapse;margin-top:14px}
th,td{border:1px solid #cbd5e1;padding:9px;text-align:left;font-size:13.5px}
th{background:#f8fafc}
#lockScreen{position:fixed;inset:0;background:#14233b;color:#fff;display:flex;align-items:center;justify-content:center;z-index:9999}
.lockCard{background:#fff;color:#0f172a;padding:30px;border-radius:12px;width:340px;text-align:center}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.grid3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:12px}
@media(max-width:768px){.grid2,.grid3{grid-template-columns:1fr}}
.card{background:#f8fafc;border:1px solid #e2e8f0;padding:16px;border-radius:8px;margin-bottom:14px}
</style>
</head>
<body>
<div id="lockScreen"><div class="lockCard"><h2 style="margin-top:0;color:#14233b">এডভোকেট রাজীব মোল্ল্যা</h2><p style="font-size:13px;color:#475569">পাসওয়ার্ড দিন (ডিফল্ট: 1234)</p><input type="password" id="pinInput" placeholder="পাসওয়ার্ড" onkeypress="if(event.key==='Enter')unlock()"><button class="save" style="width:100%" onclick="unlock()">আনলক করুন</button></div></div>
<div class="top"><div><h2 style="margin:0;font-size:20px">এডভোকেট রাজীব মোল্ল্যা (ADVOCATE RAJIB MOLLA)</h2><small style="color:#cbd5e1">শ্রম আইন, আদালত ও কর্পোরেট কমপ্লায়েন্স অটোমেশন সিস্টেম</small></div><button class="save" style="background:#334155" onclick="location.reload()">লক</button></div>
<div class="box">
  <div class="tabs">
    <button class="tab active" onclick="show('ai_draft',this)">১. AI আইনি ড্রাফটিং ও ধারা</button>
    <button class="tab" onclick="show('safety_tab',this)">২. সেফটি কমিটি (৮ ডকুমেন্ট)</button>
    <button class="tab" onclick="show('dife_bulk',this)">৩. DIFE বাল্ক আরজি</button>
    <button class="tab" onclick="show('compliance_tab',this)">৪. রেজিস্টার, পলিসি ও LIMA</button>
    <button class="tab" onclick="show('c',this)">৫. কোম্পানি ও OCR</button>
    <button class="tab" onclick="show('e',this)">৬. শ্রমিক এক্সেল</button>
    <button class="tab" onclick="show('k',this)">৭. কোর্ট ডায়েরি</button>
    <button class="tab" onclick="show('sec_set',this)">৮. সেটিংস ও API</button>
  </div>
  <div id="ai_draft" class="sec active">
    <h3>স্বয়ংক্রিয় আইনি ড্রাফটিং ও শ্রম আইনের ধারা অনুসন্ধান</h3>
    <div class="grid2">
      <div><label><b>ডকুমেন্টের ধরন:</b></label><select id="docType"><option value="ঘটনার আইনি বিশ্লেষণ (ধারা, উপধারা ও বিধি)">ঘটনা অনুযায়ী শ্রম আইনের ধারা, উপধারা ও বিধি বের করুন</option><option value="উকিল নোটিশ (Legal Notice)">উকিল নোটিশ (Legal Notice)</option><option value="কলকারখানা অধিদপ্তরে অভিযোগপত্র">DIFE অভিযোগপত্র</option><option value="শ্রম আদালতের মামলার আরজি (Plaint)">শ্রম আদালতে মামলার আরজি (Plaint)</option><option value="কোম্পানির পক্ষে লিখিত জবাব (Written Statement)">লিখিত জবাব (Written Statement)</option><option value="জামিনের দরখাস্ত (Bail Petition)">জামিনের দরখাস্ত (Bail Petition)</option><option value="দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত">দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত</option><option value="সময়ের আবেদন / হাজিরার দরখাস্ত">সময়ের আবেদন / হাজিরার দরখাস্ত</option></select></div>
      <div><label><b>আদালত / কর্তৃপক্ষ:</b></label><input id="courtName" placeholder="যেমন: মাননীয় ২য় শ্রম আদালত, ঢাকা / নারায়ণগঞ্জ"></div>
    </div>
    <label><b>ঘটনার বিবরণ বা মামলার তথ্য:</b></label><textarea id="facts" placeholder="ঘটনার বিবরণ লিখুন..."></textarea>
    <label><b>ঐচ্ছিক: নিজস্ব নমুনা ফরম্যাট:</b></label><textarea id="customFormat" style="min-height:60px" placeholder="নিজস্ব নমুনা ফরম্যাট থাকলে পেস্ট করুন..."></textarea>
    <button class="save" id="genBtn" onclick="generateAI()">AI দিয়ে তৈরি করুন</button>
    <button class="save green" onclick="downloadWord('aiOutput', 'Legal_Draft')">Word (.docx) ডাউনলোড</button>
    <textarea id="aiOutput" style="min-height:250px;background:#f8fafc;margin-top:12px"></textarea>
    <div style="display:flex;gap:8px"><input id="refineInst" placeholder="সংশোধন নির্দেশনা লিখুন..."><button class="save" onclick="refineAI()">সংশোধন</button></div>
  </div>
  <div id="safety_tab" class="sec">
    <h3>এক ক্লিকে সেফটি কমিটি গঠন প্যাকেজ (৮টি ডকুমেন্ট)</h3>
    <div class="grid3"><div><label>কোম্পানি:</label><select id="sc_company"></select></div><div><label>কমিটি গঠনের তারিখ:</label><input type="date" id="sc_date"></div><div><label>প্রথম সভার তারিখ:</label><input type="date" id="sc_meeting_date"></div></div>
    <button class="save green" onclick="genSafetyPack()">৮টি ডকুমেন্টসহ Word (.docx) ডাউনলোড</button>
  </div>
  <div id="dife_bulk" class="sec">
    <h3>DIFE ইন্সপেক্টরদের এক্সেল ফাইল থেকে বাল্ক মামলার আরজি</h3>
    <div class="grid2"><div><label>আদালত:</label><input id="dife_court" value="মাননীয় ২য় শ্রম আদালত, ঢাকা"></div><div><label>বাদী (শ্রম পরিদর্শক):</label><input id="dife_inspector" placeholder="শ্রম পরিদর্শক (সাধারণ), DIFE"></div></div>
    <input type="file" id="dife_file" accept=".xlsx,.csv">
    <button class="save purple" onclick="genDifeBulk()">বাল্ক আরজি (ZIP) ডাউনলোড</button>
  </div>
  <div id="compliance_tab" class="sec">
    <h3>রেজিস্টার, কোম্পানি পলিসি ও LIMA</h3>
    <div class="card"><h4>ক) রেজিস্টার ও ফরম প্যাক</h4><div class="grid3"><div><select id="reg_company"></select></div><div><input id="reg_holiday" value="শুক্রবার"></div><div><input id="reg_time" value="সকাল ৮:০০ - বিকাল ৫:০০"></div></div><button class="save green" onclick="genRegisters()">ফরম ও রেজিস্টার ডাউনলোড (.docx)</button></div>
    <div class="card"><h4>খ) কোম্পানি পলিসি</h4><div class="grid2"><div><input id="pol_comp" placeholder="কোম্পানির নাম"></div><div><input id="pol_extra" placeholder="বিশেষ শর্ত"></div></div><button class="save" id="polBtn" onclick="genPolicy()">পলিসি তৈরি</button><button class="save green" onclick="downloadWord('polOutput', 'HR_Policy')">Word ডাউনলোড</button><textarea id="polOutput" style="min-height:130px;margin-top:8px"></textarea></div>
    <div class="card"><h4>গ) LIMA পোর্টাল ডাটা</h4><select id="lima_company" onchange="showLimaData()"></select><textarea id="limaBox" style="min-height:110px" readonly></textarea></div>
  </div>
  <div id="c" class="sec">
    <h3>কোম্পানি ও OCR</h3>
    <div class="card"><input type="file" id="ocr_file" accept="image/*"><button class="save purple" id="ocrBtn" onclick="scanDoc()">ছবি স্ক্যান করে তথ্য বসান</button></div>
    <div class="grid2"><div><input id="cn" placeholder="কোম্পানির নাম *"></div><div><input id="ct" placeholder="ট্রেড লাইসেন্স"></div><div><input id="co" placeholder="মালিকের নাম"></div><div><input id="cnid" placeholder="NID নম্বর"></div></div>
    <input id="ca" placeholder="ঠিকানা"><button class="save" onclick="addC()">সংরক্ষণ</button>
    <table><thead><tr><th>ID</th><th>কোম্পানি</th><th>মালিক ও NID</th><th>ঠিকানা</th><th>লাইসেন্স</th></tr></thead><tbody id="cl"></tbody></table>
  </div>
  <div id="e" class="sec"><h3>শ্রমিক এক্সেল</h3><select id="ec" onchange="loadE()"></select><input type="file" id="ef" accept=".xlsx,.csv"><button class="save" onclick="upE()">Excel ইমপোর্ট</button><table><thead><tr><th>নাম</th><th>পদবি</th><th>আইডি</th><th>বিভাগ</th><th>যোগদান</th><th>মজুরি</th></tr></thead><tbody id="el"></tbody></table></div>
  <div id="k" class="sec"><h3>কোর্ট ডায়েরি</h3><div class="grid2"><div><input id="kn" placeholder="মামলা নম্বর *"></div><div><input id="kc" placeholder="আদালত"></div><div><input id="kp" placeholder="পক্ষগণ"></div><div><input id="kd" type="date"></div></div><button class="save" onclick="addK()">সংরক্ষণ</button><table><thead><tr><th>মামলা নং</th><th>আদালত</th><th>পক্ষগণ</th><th>পরবর্তী তারিখ</th></tr></thead><tbody id="kl"></tbody></table></div>
  <div id="sec_set" class="sec"><h3>সেটিংস ও API</h3><div class="card"><input type="password" id="gemKey" placeholder="AIzaSy... Gemini API Key"><button class="save green" onclick="saveKey()">API Key সংরক্ষণ</button></div><div class="card"><input type="password" id="newPass" placeholder="নতুন পাসওয়ার্ড"><button class="save" onclick="changePass()">পাসওয়ার্ড পরিবর্তন</button></div></div>
</div>
<script>
let allCompanies=[];

async function unlock(){const p=pinInput.value;const r=await(await fetch('/api/unlock',{method:'POST',body:JSON.stringify({p})})).json();if(r.ok){lockScreen.style.display='none';load();}else alert('ভুল পাসওয়ার্ড!');}
async function saveKey(){if(!gemKey.value)return alert('API Key দিন');await fetch('/api/setkey',{method:'POST',body:JSON.stringify({k:gemKey.value})});alert('সংরক্ষিত হয়েছে!');}
async function changePass(){if(!newPass.value)return alert('পাসওয়ার্ড দিন');await fetch('/api/pass',{method:'POST',body:JSON.stringify({p:newPass.value})});newPass.value='';alert('পরিবর্তিত হয়েছে!');}
function show(id,b){document.querySelectorAll('.sec').forEach(x=>x.classList.remove('active'));document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));document.getElementById(id).classList.add('active');b.classList.add('active');}
async function generateAI(){if(!facts.value)return alert('বিবরণ লিখুন');genBtn.innerText='AI কাজ করছে...';genBtn.disabled=true;const r=await(await fetch('/api/ai',{method:'POST',body:JSON.stringify({type:docType.value,court:courtName.value,facts:facts.value,custom:customFormat.value})})).json();aiOutput.value=r.text;genBtn.innerText='AI দিয়ে তৈরি করুন';genBtn.disabled=false;}
async function refineAI(){if(!aiOutput.value||!refineInst.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:refineInst.value})})).json();aiOutput.value=r.text;refineInst.value='';}
async function downloadWord(id,prefix){const text=document.getElementById(id).value;if(!text)return;const r=await(await fetch('/api/docx',{method:'POST',body:JSON.stringify({prefix,text})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function scanDoc(){if(!ocr_file.files.length)return alert('ছবি দিন');ocrBtn.innerText='স্ক্যান হচ্ছে...';const fd=new FormData();fd.append('file',ocr_file.files[0]);const r=await(await fetch('/api/ocr',{method:'POST',body:fd})).json();if(r.name)cn.value=r.name;if(r.license)ct.value=r.license;if(r.owner)co.value=r.owner;if(r.nid)cnid.value=r.nid;if(r.address)ca.value=r.address;ocrBtn.innerText='ছবি স্ক্যান করে তথ্য বসান';}
async function genSafetyPack(){if(!sc_company.value)return alert('কোম্পানি নির্বাচন করুন');const r=await(await fetch('/api/safety_pack',{method:'POST',body:JSON.stringify({cid:sc_company.value,date:sc_date.value,mdate:sc_meeting_date.value})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function genDifeBulk(){if(!dife_file.files.length)return alert('ফাইল দিন');const fd=new FormData();fd.append('court',dife_court.value);fd.append('inspector',dife_inspector.value);fd.append('file',dife_file.files[0]);const r=await(await fetch('/api/dife_bulk',{method:'POST',body:fd})).json();if(r.file)window.location.href='/download?f='+encodeURIComponent(r.file);else alert(r.error);}
async function genRegisters(){if(!reg_company.value)return alert('কোম্পানি দিন');const r=await(await fetch('/api/registers',{method:'POST',body:JSON.stringify({cid:reg_company.value,holiday:reg_holiday.value,time:reg_time.value})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function genPolicy(){if(!pol_comp.value)return alert('নাম দিন');polBtn.innerText='তৈরি হচ্ছে...';const r=await(await fetch('/api/policy',{method:'POST',body:JSON.stringify({comp:pol_comp.value,extra:pol_extra.value})})).json();polOutput.value=r.text;polBtn.innerText='পলিসি তৈরি';}
function showLimaData(){const c=allCompanies.find(x=>x.id==lima_company.value);if(c)limaBox.value=`প্রতিষ্ঠান: ${c.name}\nঠিকানা: ${c.address}\nলাইসেন্স: ${c.trade_license}\nমালিক: ${c.owner_name||''}\nNID: ${c.owner_nid||''}`;}
async function load(){const r=await(await fetch('/api/all')).json();allCompanies=r.c;const sels=['ec','sc_company','reg_company','lima_company'].map(i=>document.getElementById(i));cl.innerHTML='';sels.forEach(s=>s.innerHTML='');r.c.forEach(x=>{cl.innerHTML+=`<tr><td>${x.id}</td><td>${x.name}</td><td>${x.owner_name||''} (${x.owner_nid||''})</td><td>${x.address}</td><td>${x.trade_license}</td></tr>`;sels.forEach(s=>s.innerHTML+=`<option value="${x.id}">${x.name}</option>`);});kl.innerHTML='';r.k.forEach(x=>kl.innerHTML+=`<tr><td>${x.case_no}</td><td>${x.court}</td><td>${x.parties}</td><td>${x.next_date}</td></tr>`);loadE();showLimaData();}
async function addC(){if(!cn.value)return alert('নাম দিন');await fetch('/api/c',{method:'POST',body:JSON.stringify({n:cn.value,a:ca.value,t:ct.value,o:co.value,nid:cnid.value})});cn.value=ca.value=ct.value=co.value=cnid.value='';load();}
async function addK(){if(!kn.value)return alert('মামলা নং দিন');await fetch('/api/k',{method:'POST',body:JSON.stringify({n:kn.value,c:kc.value,p:kp.value,d:kd.value})});kn.value=kc.value=kp.value=kd.value='';load();}
async function loadE(){el.innerHTML='';if(!ec.value)return;const r=await(await fetch('/api/e?cid='+ec.value)).json();r.forEach(x=>el.innerHTML+=`<tr><td>${x.name}</td><td>${x.designation}</td><td>${x.employee_id}</td><td>${x.department}</td><td>${x.joining_date}</td><td>${x.salary||''}</td></tr>`);}
async function upE(){if(!ec.value||!ef.files.length)return alert('ফাইল দিন');const fd=new FormData();fd.append('cid',ec.value);fd.append('file',ef.files[0]);const r=await(await fetch('/api/up',{method:'POST',body:fd})).json();alert(r.m);loadE();}
</script>
</body>
</html>"""

class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def j(self, o):
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.end_headers()
        self.wfile.write(json.dumps(o, ensure_ascii=False).encode("utf-8"))
    def do_GET(self):
        u = urlparse(self.path)
        if u.path == "/":
            self.send_response(200); self.send_header("Content-Type", "text/html; charset=utf-8"); self.end_headers(); self.wfile.write(HTML.encode("utf-8"))
        elif u.path == "/download":
            fn = os.path.basename(parse_qs(u.query).get("f", [""])[0])
            fp = os.path.join(OUT_DIR, fn)
            if os.path.exists(fp):
                self.send_response(200)
                self.send_header("Content-Type", "application/zip" if fn.endswith(".zip") else "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                self.send_header("Content-Disposition", f'attachment; filename="{fn}"')
                self.end_headers(); self.wfile.write(open(fp, "rb").read())
        elif u.path == "/api/all":
            con = db(); c = [dict(r) for r in con.execute("SELECT * FROM companies").fetchall()]; k = [dict(r) for r in con.execute("SELECT * FROM cases").fetchall()]; con.close(); self.j({"c": c, "k": k})
        elif u.path == "/api/e":
            cid = parse_qs(u.query).get("cid", [""])[0]; con = db(); r = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (cid,)).fetchall()]; con.close(); self.j(r)
    def do_POST(self):
        if self.path == "/api/unlock":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"ok": get_setting("password") == d.get("p")})
        elif self.path == "/api/pass":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("UPDATE settings SET v=? WHERE k='password'", (d.get("p"),)); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/setkey":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("UPDATE settings SET v=? WHERE k='gemini_key'", (clean(d.get("k")),)); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/ai":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            cn = f"\nনমুনা ফরম্যাট:\n{d['custom']}\n" if d.get("custom") else ""
            self.j({"text": ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬ ও বিধিমালা ২০১৫ অনুযায়ী বাংলায় তৈরি করো।\nধরন: {d['type']}\nআদালত: {d['court']}\nবিবরণ: {d['facts']}{cn}")})
        elif self.path == "/api/refine":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"text": ask_ai(f"নির্দেশনা অনুযায়ী সংশোধন করো:\n{d['inst']}\n\nড্রাফট:\n{d['current']}")})
        elif self.path == "/api/docx":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"file": make_docx("", d["text"], d.get("prefix", "Draft"))})
        elif self.path == "/api/ocr":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            ans = ask_ai("Extract trade license or NID info and return ONLY JSON with keys: name, license, owner, nid, address.", base64.b64encode(mp["file"][1]).decode())
            try: self.j(json.loads(ans.replace("```json", "").replace("```", "").strip()))
            except: self.j({"address": ans})
        elif self.path == "/api/safety_pack":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); c = dict(con.execute("SELECT * FROM companies WHERE id=?", (d["cid"],)).fetchone()); emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (d["cid"],)).fetchall()]; con.close()
            el = "\n".join([f"{i+1}. {e['name']} - আইডি: {e['employee_id']} - পদবি: {e['designation']}" for i, e in enumerate(emps)])
            txt = f"বরাবর,\nউপ-মহাপরিদর্শক, DIFE।\nবিষয়: {c['name']} ({c['address']}) এর সেফটি কমিটি গঠন।\nতারিখ: {d['date']}, প্রথম সভা: {d['mdate']}\n---PAGE_BREAK---\nশ্রমিক তালিকা:\n{el}"
            self.j({"file": make_docx("সেফটি কমিটি প্যাকেজ", txt, "Safety_Committee")})
        elif self.path == "/api/dife_bulk":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            court = mp["court"][1].decode(); inspector = mp["inspector"][1].decode(); fn_up, raw = mp["file"]
            try:

                if fn_up.lower().endswith(".csv"): rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
                else:
                    import openpyxl; wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True); rows = list(wb.active.iter_rows(values_only=True))
                zn = f"DIFE_Bulk_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"; zp = os.path.join(OUT_DIR, zn)
                with zipfile.ZipFile(zp, "w") as zf:
                    for i, r in enumerate(rows[1:], 1):
                        if not r or not r[0]: continue
                        df = make_docx("ফৌজদারী মামলার আরজি", f"মোকাম: {court}\nবাদী: {inspector}\nবিবাদী: {clean(r[0])}, ঠিকানা: {clean(r[1]) if len(r)>1 else ''}", f"Case_{i}")
                        zf.write(os.path.join(OUT_DIR, df), arcname=f"{i}_{clean(r[0])[:15]}.docx")
                self.j({"file": zn})
            except Exception as e: self.j({"error": str(e)})
        elif self.path == "/api/registers":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); c = dict(con.execute("SELECT * FROM companies WHERE id=?", (d["cid"],)).fetchone()); emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (d["cid"],)).fetchall()]; con.close()
            rt = "\n".join([f"{i+1}. {e['name']} | আইডি: {e['employee_id']} | পদবি: {e['designation']}" for i, e in enumerate(emps)])
            self.j({"file": make_docx("শ্রম আইন ফরম ও রেজিস্টার", f"প্রতিষ্ঠান: {c['name']}\nসাপ্তাহিক বন্ধ: {d['holiday']}\nসময়: {d['time']}\n\n{rt}", "Registers")})
        elif self.path == "/api/policy":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            self.j({"text": ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬ অনুযায়ী '{d['comp']}' এর পূর্ণাঙ্গ কোম্পানি পলিসি তৈরি করো। শর্ত: {d['extra']}")})
        elif self.path == "/api/c":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("INSERT INTO companies(name,address,trade_license,owner_name,owner_nid,created_at) VALUES(?,?,?,?,?,?)", (clean(d["n"]), clean(d["a"]), clean(d["t"]), clean(d["o"]), clean(d["nid"]), datetime.now().isoformat())); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/k":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("INSERT INTO cases(case_no,court,parties,next_date) VALUES(?,?,?,?)", (clean(d["n"]), clean(d["c"]), clean(d["p"]), clean(d["d"]))); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/up":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            cid = mp["cid"][1].decode(); fn_up, raw = mp["file"]
            try:
                if fn_up.lower().endswith(".csv"): rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
                else:
                    import openpyxl; wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True); rows = list(wb.active.iter_rows(values_only=True))
                hd = [clean(x).lower() for x in rows[0]]
                fn = lambda ks: next((i for i, h in enumerate(hd) if any(k in h for k in ks)), None)
                ix = {"n": fn(["name", "নাম"]), "d": fn(["designation", "পদবি"]), "i": fn(["id", "আইডি"]), "dp": fn(["department", "বিভাগ"]), "j": fn(["joining", "যোগদান"]), "s": fn(["salary", "বেতন", "মজুরি"])}
                if ix["n"] is None: return self.j({"m": "নামের কলাম পাওয়া যায়নি"})
                con = db(); cnt = 0
                for r in rows[1:]:
                    v = lambda k: clean(r[ix[k]]) if ix[k] is not None and ix[k] < len(r) else ""
                    if not v("n"): continue
                    con.execute("INSERT INTO employees(company_id,name,designation,employee_id,department,joining_date,salary) VALUES(?,?,?,?,?,?,?)", (cid, v("n"), v("d"), v("i"), v("dp"), v("j"), v("s"))); cnt += 1
                con.commit(); con.close(); self.j({"m": f"{cnt} জন ইমপোর্ট হয়েছে!"})
            except Exception as e: self.j({"m": str(e)})

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8509))
    print(f"Running on port {port}")
    HTTPServer(("0.0.0.0", port), H).serve_forever()
