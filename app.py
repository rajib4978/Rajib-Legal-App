import sqlite3, csv, json, io, os, webbrowser, threading, urllib.request, base64, zipfile
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse
from datetime import datetime
import cgi
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE_DIR = os.path.expanduser("~/Downloads/rajib_legal_compliance_mvp")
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
    con.execute("CREATE TABLE IF NOT EXISTS cases(id INTEGER PRIMARY KEY, case_no TEXT, court TEXT, parties TEXT, next_date TEXT, status TEXT)")
    con.commit()
    return con

def get_setting(k):
    con = db()
    r = con.execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone()
    con.close()
    return r["v"] if r else ""

def clean(s): return str(s or "").strip()

def ask_ai(prompt, image_b64=None, mime_type="image/jpeg"):
    api_key = get_setting("gemini_key")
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
            return f"Gemini API ত্রুটি: {str(e)}\n(সেটিংস ট্যাবে গিয়ে আপনার Gemini API Key যাচাই করুন)"
    else:
        url = "http://127.0.0"
        payload = json.dumps({"model": "qwen2.5:7b", "prompt": prompt, "stream": False}).encode("utf-8")
        req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=180) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                return data.get("response", "")
        except Exception as e:
            return "দয়া করে 'সেটিংস ও API' ট্যাবে গিয়ে আপনার ফ্রি Google Gemini API Key যুক্ত করুন (অথবা ম্যাকবুকে Ollama চালু রাখুন)।"

def make_docx(title, content, prefix="Doc"):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(1.2)
        sec.left_margin = Inches(1.2)
        sec.right_margin = Inches(1.0)
        sec.bottom_margin = Inches(1.0)
    if title:
        h = doc.add_paragraph(title)
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in h.runs:
            r.bold = True; r.font.name = "Nikosh"; r.font.size = Pt(14)
    for line in content.split("\n"):
        if line.strip() == "---PAGE_BREAK---":
            doc.add_page_break()
            continue
        p = doc.add_paragraph(line)
        for run in p.runs:
            run.font.name = "Nikosh"
            run.font.size = Pt(11.5)
    fname = f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    fpath = os.path.join(OUT_DIR, fname)
    doc.save(fpath)
    return fname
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
button.save:hover{background:#1e3a66}
button.green{background:#15803d}
button.purple{background:#6d28d9}
table{width:100%;border-collapse:collapse;margin-top:14px}
th,td{border:1px solid #cbd5e1;padding:9px;text-align:left;font-size:13.5px}
th{background:#f8fafc}
#lockScreen{position:fixed;inset:0;background:#14233b;color:#fff;display:flex;align-items:center;justify-content:center;z-index:9999}
.lockCard{background:#fff;color:#0f172a;padding:30px;border-radius:12px;width:340px;text-align:center;box-shadow:0 10px 25px rgba(0,0,0,.3)}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.grid3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:12px}
@media(max-width:768px){.grid2,.grid3{grid-template-columns:1fr}}
.card{background:#f8fafc;border:1px solid #e2e8f0;padding:16px;border-radius:8px;margin-bottom:14px}
</style>
</head>
<body>

<div id="lockScreen">
  <div class="lockCard">
    <h2 style="margin-top:0;color:#14233b">এডভোকেট রাজীব মোল্ল্যা</h2>
    <p style="font-size:13px;color:#475569">প্রবেশ করতে পাসওয়ার্ড দিন (ডিফল্ট: 1234)</p>
    <input type="password" id="pinInput" placeholder="পাসওয়ার্ড লিখুন" onkeypress="if(event.key==='Enter')unlock()">
    <button class="save" style="width:100%" onclick="unlock()">আনলক করুন</button>
  </div>
</div>

<div class="top">
  <div>
    <h2 style="margin:0;font-size:20px">এডভোকেট রাজীব মোল্ল্যা (ADVOCATE RAJIB MOLLA)</h2>
    <small style="color:#cbd5e1">শ্রম আইন, আদালত ও কর্পোরেট কমপ্লায়েন্স অটোমেশন সিস্টেম</small>
  </div>
  <button class="save" style="background:#334155" onclick="location.reload()">লক</button>
</div>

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

  <!-- ১. AI Legal Drafting -->
  <div id="ai_draft" class="sec active">
    <h3>স্বয়ংক্রিয় আইনি ড্রাফটিং ও শ্রম আইনের ধারা অনুসন্ধান</h3>
    <div class="grid2">
      <div>
        <label><b>ডকুমেন্টের ধরন:</b></label>
        <select id="docType">
          <option value="ঘটনার আইনি বিশ্লেষণ (ধারা, উপধারা ও বিধি)">ঘটনা অনুযায়ী শ্রম আইনের ধারা, উপধারা ও বিধি বের করুন</option>
          <option value="উকিল নোটিশ (Legal Notice)">উকিল নোটিশ (Legal Notice)</option>
          <option value="কলকারখানা অধিদপ্তরে অভিযোগপত্র">কলকারখানা ও প্রতিষ্ঠান পরিদর্শন অধিদপ্তরে (DIFE) অভিযোগ</option>
          <option value="শ্রম আদালতের মামলার আরজি (Plaint)">শ্রম আদালতে মামলার আরজি (Plaint)</option>
          <option value="কোম্পানির পক্ষে লিখিত জবাব (Written Statement)">কোম্পানির পক্ষে লিখিত জবাব (Written Statement)</option>
          <option value="জামিনের দরখাস্ত (Bail Petition)">শ্রম আদালতে জামিনের দরখাস্ত (Bail Petition)</option>
          <option value="দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত">দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত (Plead Guilty)</option>
          <option value="সময়ের আবেদন / হাজিরার দরখাস্ত">সময়ের আবেদন / হাজিরার দরখাস্ত (CPC/CrPC সমন্বয়ে)</option>
        </select>
      </div>
      <div>
        <label><b>আদালত / কর্তৃপক্ষ:</b></label>
        <input id="courtName" placeholder="যেমন: মাননীয় ২য় শ্রম আদালত, ঢাকা / নারায়ণগঞ্জ">
      </div>
    </div>
    <label><b>ঘটনার বিবরণ বা মামলার তথ্য (মোবাইলে ভয়েস টাইপিং ব্যবহার করতে পারেন):</b></label>
    <textarea id="facts" placeholder="শ্রমিক বা কোম্পানির ঘটনার বিস্তারিত বিবরণ, বেতন, চাকরির মেয়াদ, মামলা নম্বর বা পক্ষগণের নাম লিখুন..."></textarea>
    <label><b>ঐচ্ছিক: নিজস্ব নমুনা ফরম্যাট (ডিফল্ট ফরম্যাট বদলাতে চাইলে এখানে পেস্ট করুন):</b></label>
    <textarea id="customFormat" style="min-height:60px" placeholder="আপনার পছন্দের কোনো আরজি বা দরখাস্তের নমুনা থাকলে এখানে পেস্ট করুন..."></textarea>
    <button class="save" id="genBtn" onclick="generateAI()">AI দিয়ে তৈরি করুন</button>
    <button class="save green" onclick="downloadWord('aiOutput', 'Legal_Draft')">Microsoft Word (.docx) ডাউনলোড</button>
    <div style="margin-top:14px">
      <label><b>তৈরিকৃত ড্রাফট (এখানে সরাসরি এডিট করতে পারবেন):</b></label>
      <textarea id="aiOutput" style="min-height:260px;background:#f8fafc;line-height:1.6"></textarea>
    </div>
    <div style="display:flex;gap:8px">
      <input id="refineInst" placeholder="সংশোধন নির্দেশনা লিখুন (যেমন: আরও কিছু দাবি যুক্ত করো বা ভাষা পরিবর্তন করো)...">
      <button class="save" style="white-space:nowrap" onclick="refineAI()">সংশোধন করুন</button>
    </div>
  </div>

  <!-- ২. Safety Committee 8 Docs -->
  <div id="safety_tab" class="sec">
    <h3>এক ক্লিকে সেফটি কমিটি গঠন প্যাকেজ (৮টি ডকুমেন্ট একসাথে)</h3>
    <p style="font-size:13.5px;color:#475569">আপনার ডেমো ফরম্যাট (মেসার্স স্টিচ ভিলেজ লিঃ) অনুযায়ী কোম্পানির তথ্য ও ইমপোর্ট করা শ্রমিকদের তালিকা থেকে ৮টি সংযুক্তিসহ পূর্ণাঙ্গ Word ফাইল তৈরি হবে।</p>
    <div class="grid3">
      <div><label><b>কোম্পানি নির্বাচন করুন:</b></label><select id="sc_company"></select></div>
      <div><label><b>কমিটি গঠনের তারিখ:</b></label><input type="date" id="sc_date"></div>
      <div><label><b>প্রথম সভার তারিখ:</b></label><input type="date" id="sc_meeting_date"></div>
    </div>
    <button class="save green" onclick="genSafetyPack()">৮টি ডকুমেন্টসহ পূর্ণাঙ্গ Word (.docx) তৈরি ও ডাউনলোড করুন</button>
  </div>

  <!-- ৩. DIFE Bulk Plaint -->
  <div id="dife_bulk" class="sec">
    <h3>DIFE ইন্সপেক্টরদের এক্সেল ফাইল থেকে বাল্ক মামলার আরজি</h3>
    <p style="font-size:13.5px;color:#475569">আপনার ডেমো আরজি (বি এল এ ফৌজদারী মামলা — ধারা ২৮৯, ৩০৩(ঙ), ৩০৭, ৩১০) অনুযায়ী এক্সেল ফাইলের প্রতিটি প্রতিষ্ঠানের জন্য আলাদা আলাদা পূর্ণাঙ্গ আরজি তৈরি হয়ে ZIP আকারে ডাউনলোড হবে।</p>
    <div class="grid2">
      <div><label><b>আদালতের নাম:</b></label><input id="dife_court" value="মাননীয় ২য় শ্রম আদালত, ঢাকা"></div>
      <div><label><b>বাদী (শ্রম পরিদর্শক ও ঠিকানা):</b></label><input id="dife_inspector" placeholder="যেমন: শ্রম পরিদর্শক (সাধারণ), কলকারখানা ও প্রতিষ্ঠান পরিদর্শন অধিদপ্তর, নারায়ণগঞ্জ"></div>
    </div>
    <label><b>প্রতিষ্ঠানের তথ্য সংবলিত Excel (.xlsx) বা CSV ফাইল আপলোড করুন:</b></label>
    <input type="file" id="dife_file" accept=".xlsx,.csv">
    <button class="save purple" onclick="genDifeBulk()">বাল্ক মামলার আরজি (ZIP ফাইল) তৈরি ও ডাউনলোড করুন</button>
  </div>

  <!-- ৪. Registers, HR Policy & LIMA -->
  <div id="compliance_tab" class="sec">
    <h3>রেজিস্টার ফরম, কোম্পানি পলিসি ও LIMA অটো-ফিলাপ</h3>
    <div class="card">
      <h4>ক) শ্রম আইনের নির্ধারিত ফরম ও রেজিস্টার জেনারেশন (Word ডাউনলোড)</h4>
      <div class="grid3">
        <div><label><b>কোম্পানি:</b></label><select id="reg_company"></select></div>
        <div><label><b>সাপ্তাহিক বন্ধের দিন:</b></label><input id="reg_holiday" value="শুক্রবার"></div>
        <div><label><b>ডিউটি ও লাঞ্চ সময়:</b></label><input id="reg_time" value="সকাল ৮:০০ - বিকাল ৫:০০ (লাঞ্চ: ১:০০ - ২:০০)"></div>
      </div>
      <button class="save green" onclick="genRegisters()">ফরম-৬, ফরম-৭, ফরম-৩৭, ফরম-৮০/৮১ ও রেজিস্টার ডাউনলোড (.docx)</button>
    </div>

    <div class="card">
      <h4>খ) কোম্পানি সার্ভিস রুলস / HR পলিসি তৈরি (ডেমো ফরম্যাট অনুযায়ী)</h4>
      <div class="grid2">
        <div><label><b>কোম্পানির নাম ও ধরন:</b></label><input id="pol_comp" placeholder="যেমন: মেসার্স স্টিচ ভিলেজ লিঃ (গার্মেন্টস ফ্যাক্টরি)"></div>
        <div><label><b>বিশেষ কোনো শর্ত (ঐচ্ছিক):</b></label><input id="pol_extra" placeholder="যেমন: মূল বেতন ৫০%, বাড়ি ভাড়া ২৫%, চিকিৎসা ১৫%, যাতায়াত ১০%"></div>
      </div>
      <button class="save" id="polBtn" onclick="genPolicy()">পূর্ণাঙ্গ কোম্পানি পলিসি তৈরি করুন</button>
      <button class="save green" onclick="downloadWord('polOutput', 'HR_Policy')">পলিসি Word (.docx) ডাউনলোড</button>
      <textarea id="polOutput" style="min-height:150px;margin-top:10px" placeholder="তৈরিকৃত পলিসি এখানে দেখা যাবে..."></textarea>
    </div>

    <div class="card">
      <h4>গ) LIMA পোর্টাল লাইসেন্স আবেদন অটো-ফিল ডাটা প্রস্তুতি</h4>
      <p style="font-size:13px">কোম্পানি নির্বাচন করলে ট্রেড লাইসেন্স ও মালিকের NID থেকে সংগৃহীত তথ্য LIMA পোর্টালে বসানোর জন্য প্রস্তুত হবে:</p>
      <select id="lima_company" onchange="showLimaData()"></select>

      <textarea id="limaBox" style="min-height:110px" readonly></textarea>
    </div>
  </div>

  <!-- ৫. Company & OCR -->
  <div id="c" class="sec">
    <h3>কোম্পানি যোগ করুন (ট্রেড লাইসেন্স ও NID ছবি স্ক্যানসহ)</h3>
    <div class="card">
      <label><b>AI দিয়ে ট্রেড লাইসেন্স / মালিকের NID ছবি থেকে অটো-ফিলাপ (OCR):</b></label>
      <input type="file" id="ocr_file" accept="image/*">
      <button class="save purple" id="ocrBtn" onclick="scanDoc()">ছবি স্ক্যান করে তথ্য বসান</button>
    </div>
    <div class="grid2">
      <div><label>কোম্পানির নাম *</label><input id="cn" placeholder="কোম্পানির নাম"></div>
      <div><label>ট্রেড লাইসেন্স নম্বর</label><input id="ct" placeholder="ট্রেড লাইসেন্স নম্বর"></div>
      <div><label>মালিক / এমডি-র নাম</label><input id="co" placeholder="মালিকের নাম"></div>
      <div><label>মালিকের NID নম্বর</label><input id="cnid" placeholder="NID নম্বর"></div>
    </div>
    <label>প্রতিষ্ঠানের পূর্ণ ঠিকানা</label><input id="ca" placeholder="ঠিকানা">
    <button class="save" onclick="addC()">কোম্পানি সংরক্ষণ করুন</button>
    <table><thead><tr><th>ID</th><th>কোম্পানি</th><th>মালিক ও NID</th><th>ঠিকানা</th><th>লাইসেন্স</th></tr></thead><tbody id="cl"></tbody></table>
  </div>

  <!-- ৬. Employee Excel -->
  <div id="e" class="sec">
    <h3>শ্রমিকদের তালিকা (Excel / CSV ইমপোর্ট)</h3>
    <select id="ec" onchange="loadE()"></select>
    <input type="file" id="ef" accept=".xlsx,.csv">
    <button class="save" onclick="upE()">Excel ইমপোর্ট করুন</button>
    <table><thead><tr><th>নাম</th><th>পদবি</th><th>আইডি</th><th>বিভাগ</th><th>যোগদান</th><th>মজুরি</th></tr></thead><tbody id="el"></tbody></table>
  </div>

  <!-- ৭. Court Diary -->
  <div id="k" class="sec">
    <h3>শ্রম আদালত ডায়েরি ও পরবর্তী তারিখ</h3>
    <div class="grid2">
      <div><input id="kn" placeholder="মামলা নম্বর *"></div>
      <div><input id="kc" placeholder="আদালত (যেমন: ২য় শ্রম আদালত, ঢাকা)"></div>
      <div><input id="kp" placeholder="পক্ষগণ"></div>
      <div><input id="kd" type="date"></div>
    </div>
    <button class="save" onclick="addK()">মামলা সংরক্ষণ</button>
    <table><thead><tr><th>মামলা নং</th><th>আদালত</th><th>পক্ষগণ</th><th>পরবর্তী তারিখ</th></tr></thead><tbody id="kl"></tbody></table>
  </div>

  <!-- ৮. Settings & API -->
  <div id="sec_set" class="sec">
    <h3>Google Gemini API Key ও পাসওয়ার্ড সেটিংস</h3>
    <div class="card">
      <label><b>ফ্রি Google Gemini API Key যুক্ত করুন (২৪ ঘণ্টা দ্রুত এআই ও OCR-এর জন্য):</b></label>
      <input type="password" id="gemKey" placeholder="AIzaSy... এখানে আপনার Gemini API Key পেস্ট করুন">
      <button class="save green" onclick="saveKey()">API Key সংরক্ষণ করুন</button>
    </div>
    <div class="card">
      <label><b>অ্যাপ লক পাসওয়ার্ড পরিবর্তন:</b></label>
      <input type="password" id="newPass" placeholder="নতুন পাসওয়ার্ড লিখুন">
      <button class="save" onclick="changePass()">পাসওয়ার্ড আপডেট করুন</button>
    </div>
  </div>
</div>

<script>
let allCompanies = [];
async function unlock(){
  const p = document.getElementById('pinInput').value;
  const r = await (await fetch('/api/unlock', {method:'POST', body:JSON.stringify({p})})).json();
  if(r.ok){ document.getElementById('lockScreen').style.display='none'; load(); }
  else alert('ভুল পাসওয়ার্ড!');
}
async function saveKey(){
  const k = document.getElementById('gemKey').value;
  if(!k) return alert('API Key দিন');
  await fetch('/api/setkey', {method:'POST', body:JSON.stringify({k})});
  alert('Google Gemini API Key সংরক্ষিত হয়েছে!');
}
async function changePass(){
  const p = document.getElementById('newPass').value;
  if(!p) return alert('নতুন পাসওয়ার্ড দিন');
  await fetch('/api/pass', {method:'POST', body:JSON.stringify({p})});
  document.getElementById('newPass').value = '';
  alert('পাসওয়ার্ড পরিবর্তিত হয়েছে!');
}
function show(id,b){
  document.querySelectorAll('.sec').forEach(x=>x.classList.remove('active'));
  document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  b.classList.add('active');
}
async function generateAI(){
  const facts = document.getElementById('facts').value;
  if(!facts) return alert('ঘটনার বিবরণ লিখুন।');
  const btn = document.getElementById('genBtn');
  btn.innerText = 'AI কাজ করছে...'; btn.disabled = true;
  const r = await (await fetch('/api/ai', {
    method:'POST',
    body:JSON.stringify({
      type: document.getElementById('docType').value,
      court: document.getElementById('courtName').value,
      facts: facts,
      custom: document.getElementById('customFormat').value
    })
  })).json();
  document.getElementById('aiOutput').value = r.text;
  btn.innerText = 'AI দিয়ে তৈরি করুন'; btn.disabled = false;
}
async function refineAI(){
  const current = document.getElementById('aiOutput').value;
  const inst = document.getElementById('refineInst').value;
  if(!current || !inst) return alert('আগে ড্রাফট তৈরি করুন এবং নির্দেশনা লিখুন।');
  const r = await (await fetch('/api/refine', {method:'POST', body:JSON.stringify({current, inst})})).json();
  document.getElementById('aiOutput').value = r.text;
  document.getElementById('refineInst').value = '';
}
async function downloadWord(boxId, prefix){
  const text = document.getElementById(boxId).value;
  if(!text) return alert('ডাউনলোড করার জন্য আগে লেখা তৈরি করুন।');
  const r = await (await fetch('/api/docx', {method:'POST', body:JSON.stringify({prefix, text})})).json();
  window.location.href = '/download?f=' + encodeURIComponent(r.file);
}
async function scanDoc(){
  const f = document.getElementById('ocr_file');
  if(!f.files.length) return alert('ছবি নির্বাচন করুন');
  const btn = document.getElementById('ocrBtn');
  btn.innerText = 'স্ক্যান হচ্ছে...'; btn.disabled = true;
  const fd = new FormData(); fd.append('file', f.files[0]);
  const r = await (await fetch('/api/ocr', {method:'POST', body:fd})).json();
  if(r.name) document.getElementById('cn').value = r.name;
  if(r.license) document.getElementById('ct').value = r.license;
  if(r.owner) document.getElementById('co').value = r.owner;
  if(r.nid) document.getElementById('cnid').value = r.nid;
  if(r.address) document.getElementById('ca').value = r.address;
  btn.innerText = 'ছবি স্ক্যান করে তথ্য বসান'; btn.disabled = false;
  alert('ছবি থেকে তথ্য সংগ্রহ সম্পন্ন হয়েছে!');
}
async function genSafetyPack(){
  const cid = document.getElementById('sc_company').value;
  if(!cid) return alert('আগে কোম্পানি যোগ করুন এবং শ্রমিকদের এক্সেল ইমপোর্ট করুন।');
  const r = await (await fetch('/api/safety_pack', {
    method:'POST',
    body:JSON.stringify({cid, date: document.getElementById('sc_date').value, mdate: document.getElementById('sc_meeting_date').value})
  })).json();
  window.location.href = '/download?f=' + encodeURIComponent(r.file);
}
async function genDifeBulk(){
  const f = document.getElementById('dife_file');
  if(!f.files.length) return alert('Excel বা CSV ফাইল দিন');
  const fd = new FormData();
  fd.append('court', document.getElementById('dife_court').value);
  fd.append('inspector', document.getElementById('dife_inspector').value);
  fd.append('file', f.files[0]);
  const r = await (await fetch('/api/dife_bulk', {method:'POST', body:fd})).json();
  if(r.file) window.location.href = '/download?f=' + encodeURIComponent(r.file);
  else alert(r.error);
}
async function genRegisters(){
  const cid = document.getElementById('reg_company').value;
  if(!cid) return alert('কোম্পানি নির্বাচন করুন');
  const r = await (await fetch('/api/registers', {
    method:'POST',
    body:JSON.stringify({cid, holiday: document.getElementById('reg_holiday').value, time: document.getElementById('reg_time').value})
  })).json();
  window.location.href = '/download?f=' + encodeURIComponent(r.file);
}
async function genPolicy(){
  const comp = document.getElementById('pol_comp').value;
  if(!comp) return alert('কোম্পানির নাম লিখুন');
  const btn = document.getElementById('polBtn');
  btn.innerText = 'পলিসি তৈরি হচ্ছে...'; btn.disabled = true;
  const r = await (await fetch('/api/policy', {
    method:'POST',
    body:JSON.stringify({comp, extra: document.getElementById('pol_extra').value})
  })).json();
  document.getElementById('polOutput').value = r.text;
  btn.innerText = 'পূর্ণাঙ্গ কোম্পানি পলিসি তৈরি করুন'; btn.disabled = false;
}
function showLimaData(){
  const cid = document.getElementById('lima_company').value;
  const c = allCompanies.find(x => x.id == cid);
  if(!c) return;
  document.getElementById('limaBox').value = `LIMA পোর্টাল আবেদন তথ্য:\nপ্রতিষ্ঠানের নাম: ${c.name}\nঠিকানা: ${c.address}\nট্রেড লাইসেন্স নং: ${c.trade_license}\nমালিক/এমডি-র নাম: ${c.owner_name || ''}\nমালিকের NID নং: ${c.owner_nid || ''}`;
}
async function load(){
  const r = await (await fetch('/api/all')).json();
  allCompanies = r.c;
  const cl = document.getElementById('cl'), kl = document.getElementById('kl');
  const selects = ['ec','sc_company','reg_company','lima_company'].map(id => document.getElementById(id));
  cl.innerHTML = ''; selects.forEach(s => s.innerHTML = '');
  r.c.forEach(x => {
    cl.innerHTML += `<tr><td>${x.id}</td><td>${x.name}</td><td>${x.owner_name||''} (${x.owner_nid||''})</td><td>${x.address}</td><td>${x.trade_license}</td></tr>`;
    selects.forEach(s => s.innerHTML += `<option value="${x.id}">${x.name}</option>`);
  });
  kl.innerHTML = '';
  r.k.forEach(x => kl.innerHTML += `<tr><td>${x.case_no}</td><td>${x.court}</td><td>${x.parties}</td><td>${x.next_date}</td></tr>`);
  loadE(); showLimaData();
}
async function addC(){
  const cn = document.getElementById('cn').value;
  if(!cn) return alert('নাম দিন');
  await fetch('/api/c', {method:'POST', body:JSON.stringify({
    n: cn, a: document.getElementById('ca').value, t: document.getElementById('ct').value,
    o: document.getElementById('co').value, nid: document.getElementById('cnid').value
  })});
  ['cn','ca','ct','co','cnid'].forEach(id => document.getElementById(id).value = '');
  load();
}
async function addK(){

  const kn = document.getElementById('kn').value;
  if(!kn) return alert('মামলা নং দিন');
  await fetch('/api/k', {method:'POST', body:JSON.stringify({
    n: kn, c: document.getElementById('kc').value, p: document.getElementById('kp').value, d: document.getElementById('kd').value
  })});
  ['kn','kc','kp','kd'].forEach(id => document.getElementById(id).value = '');
  load();
}
async function loadE(){
  const ec = document.getElementById('ec'), el = document.getElementById('el');
  el.innerHTML = ''; if(!ec.value) return;
  const r = await (await fetch('/api/e?cid=' + ec.value)).json();
  r.forEach(x => el.innerHTML += `<tr><td>${x.name}</td><td>${x.designation}</td><td>${x.employee_id}</td><td>${x.department}</td><td>${x.joining_date}</td><td>${x.salary||''}</td></tr>`);
}
async function upE(){
  const ec = document.getElementById('ec'), ef = document.getElementById('ef');
  if(!ec.value || !ef.files.length) return alert('কোম্পানি ও ফাইল দিন');
  const fd = new FormData(); fd.append('cid', ec.value); fd.append('file', ef.files[0]);
  const r = await (await fetch('/api/up', {method:'POST', body:fd})).json();
  alert(r.m); loadE();
}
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
            self.send_response(200); self.send_header("Content-Type", "text/html; charset=utf-8"); self.end_headers()
            self.wfile.write(HTML.encode("utf-8"))
        elif u.path == "/download":
            fname = os.path.basename(parse_qs(u.query).get("f", [""])[0])
            fpath = os.path.join(OUT_DIR, fname)
            if os.path.exists(fpath):
                self.send_response(200)
                ctype = "application/zip" if fname.endswith(".zip") else "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                self.send_header("Content-Type", ctype)
                self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
                self.end_headers()
                with open(fpath, "rb") as f: self.wfile.write(f.read())
        elif u.path == "/api/all":
            con = db()
            c = [dict(r) for r in con.execute("SELECT * FROM companies").fetchall()]
            k = [dict(r) for r in con.execute("SELECT * FROM cases").fetchall()]
            con.close(); self.j({"c": c, "k": k})
        elif u.path == "/api/e":
            cid = parse_qs(u.query).get("cid", [""])[0]
            con = db(); r = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (cid,)).fetchall()]; con.close(); self.j(r)
    def do_POST(self):
        if self.path == "/api/unlock":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            self.j({"ok": get_setting("password") == d.get("p")})
        elif self.path == "/api/pass":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            con = db(); con.execute("UPDATE settings SET v=? WHERE k='password'", (d.get("p"),)); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/setkey":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            con = db(); con.execute("UPDATE settings SET v=? WHERE k='gemini_key'", (clean(d.get("k")),)); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/ai":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            cnote = f"\nঅবশ্যই নিচের নমুনা ফরম্যাটটি হুবহু অনুসরণ করবে:\n{d['custom']}\n" if d.get("custom") else ""
            prompt = f"তুমি বাংলাদেশের একজন অভিজ্ঞ শ্রম আইনজীবী। বাংলাদেশ শ্রম আইন ২০০৬, শ্রম বিধিমালা ২০১৫, CPC ও CrPC অনুযায়ী নির্ভুল বাংলায় কাজটি সম্পন্ন করো।\nধরন: {d['type']}\nআদালত/কর্তৃপক্ষ: {d['court']}\nবিবরণ: {d['facts']}\n{cnote}\nসরাসরি পূর্ণাঙ্গ আইনি ড্রাফট বা বিশ্লেষণ লিখে দাও।"
            self.j({"text": ask_ai(prompt)})
        elif self.path == "/api/refine":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            self.j({"text": ask_ai(f"নির্দেশনা অনুযায়ী ড্রাফটটি সংশোধন করে সম্পূর্ণ নতুন ড্রাফট দাও।\nনির্দেশনা: {d['inst']}\n\nড্রাফট:\n{d['current']}")})
        elif self.path == "/api/docx":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            self.j({"file": make_docx("", d["text"], d.get("prefix", "Draft"))})
        elif self.path == "/api/ocr":
            f = cgi.FieldStorage(fp=self.rfile, headers=self.headers, environ={'REQUEST_METHOD': 'POST'})
            raw = f["file"].file.read()
            b64 = base64.b64encode(raw).decode("utf-8")
            ans = ask_ai("Extract trade license or NID info from this image and return ONLY valid JSON with keys: name, license, owner, nid, address.", b64)
            try:
                ans = ans.replace("```json", "").replace("```", "").strip()
                self.j(json.loads(ans))
            except:
                self.j({"address": ans})
        elif self.path == "/api/safety_pack":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            con = db()
            c = dict(con.execute("SELECT * FROM companies WHERE id=?", (d["cid"],)).fetchone())
            emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (d["cid"],)).fetchall()]
            con.close()
            emp_lines = "\n".join([f"{i+1}. {e['name']} - আইডি: {e['employee_id']} - পদবি: {e['designation']}" for i, e in enumerate(emps)])
            text = f"বরাবর,\nউপ-মহাপরিদর্শক,\nকলকারখানা ও প্রতিষ্ঠান পরিদর্শন অধিদপ্তর।\n\nবিষয়: {c['name']} ({c['address']}) এর সেফটি কমিটি গঠন ও প্রথম সভার কার্যবিবরণী প্রেরণ প্রসঙ্গে।\n\nমহোদয়,\nবাংলাদেশ শ্রম আইন ২০০৬-এর ৯০(ক) ধারা এবং বাংলাদেশ শ্রম বিধিমালা ২০১৫-এর ৮১-৮৫ বিধি মোতাবেক অত্র প্রতিষ্ঠানে সেফটি কমিটি গঠন করা হইয়াছে। সংযুক্তিসমূহ নিচে প্রদান করা হইলো:\n১. ব্যবস্থাপনা পরিচালকের কমিটি গঠনের নির্দেশপত্র (তারিখ: {d['date']})\n২. শ্রমিকদের প্রতিনিধি মনোনয়ন চাহিদাপত্র ও ফরম\n৩. শ্রমিকদের আলোচনাসভা ও উপস্থিতি তালিকা\n৪. মনোনীত শ্রমিক প্রতিনিধিদের আবেদন\n৫. শ্রমিক প্রতিনিধি তালিকা প্রকাশের নোটিশ\n৬. মালিকপক্ষের প্রতিনিধি মনোনয়ন আদেশ\n৭. সেফটি কমিটির প্রথম সভার নোটিশ ও কার্যবিবরণী (তারিখ: {d['mdate']}) এবং তফসিল-৪ [বিধি ৮৫ দ্রষ্টব্য]\n৮. সম্মিলিত পূর্ণাঙ্গ কমিটি গঠন নোটিশ\n\n---PAGE_BREAK---\n\nউপস্থিত শ্রমিকদের তালিকা ({c['name']}):\n{emp_lines}"
            self.j({"file": make_docx("সেফটি কমিটি গঠন প্যাকেজ (৮টি সংযুক্তিসহ)", text, "Safety_Committee")})
        elif self.path == "/api/dife_bulk":
            f = cgi.FieldStorage(fp=self.rfile, headers=self.headers, environ={'REQUEST_METHOD': 'POST'})
            court = f.getvalue("court"); inspector = f.getvalue("inspector"); fi = f["file"]; raw = fi.file.read()
            try:
                if fi.filename.lower().endswith(".csv"): rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
                else:
                    import openpyxl; wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True); rows = list(wb.active.iter_rows(values_only=True))
                zname = f"DIFE_Bulk_Plaints_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
                zpath = os.path.join(OUT_DIR, zname)
                with zipfile.ZipFile(zpath, "w") as zf:
                    for idx, r in enumerate(rows[1:], 1):
                        if not r or not r[0]: continue
                        comp = clean(r[0]); addr = clean(r[1]) if len(r)>1 else ""; owner = clean(r[2]) if len(r)>2 else ""; sec = clean(r[3]) if len(r)>3 else "শ্রম আইন ২০০৬ এর ২৮৯, ৩০৩(ঙ) ও ৩০৭ ধারা"
                        plaint = f"মোকাম: {court}\nবি এল এ ফৌজদারী মামলা নং- ____/২০২৬\nধারা: {sec}\n\nবাদী: {inspector}\nবনাম\nবিবাদী: ১. {owner}, ব্যবস্থাপনা পরিচালক\n২. {comp}, ঠিকানা: {addr}\n\nমহোদয়,\nবাদীর বিনীত নিবেদন এই যে, পরিদর্শনকালে বিবাদী প্রতিষ্ঠানে বাংলাদেশ শ্রম আইন ও বিধিমালার লঙ্ঘন পরিলক্ষিত হয় এবং ৩১০ ধারা মোতাবেক নোটিশ প্রদান সত্ত্বেও তা সংশোধন না করায় অত্র মামলা দায়ের করা হইলো।"
                        df = make_docx("ফৌজদারী মামলার আরজি", plaint, f"Case_{idx}")
                        zf.write(os.path.join(OUT_DIR, df), arcname=f"{idx}_{comp[:20]}.docx")
                self.j({"file": zname})
            except Exception as e:
                self.j({"error": str(e)})
        elif self.path == "/api/registers":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            con = db()
            c = dict(con.execute("SELECT * FROM companies WHERE id=?", (d["cid"],)).fetchone())
            emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (d["cid"],)).fetchall()]
            con.close()
            rows_txt = "\n".join([f"{i+1}. নাম: {e['name']} | আইডি: {e['employee_id']} | পদবি: {e['designation']} | যোগদান: {e['joining_date']} | মজুরি: {e.get('salary','')}" for i, e in enumerate(emps)])
            txt = f"প্রতিষ্ঠান: {c['name']}\nঠিকানা: {c['address']}\nসাপ্তাহিক বন্ধ: {d['holiday']}\nকর্মঘণ্টা ও লাঞ্চ: {d['time']}\n\n১. ফরম-৬ (পরিচয়পত্র তালিকা) ও ফরম-৭ (সার্ভিস বুক তথ্য)\n২. ফরম-৩৭ (কর্মঘণ্টা ও সাপ্তাহিক ছুটির নোটিশ)\n৩. ফরম-৮০ ও ৮১ (অর্ধবার্ষিক ও বার্ষিক রিটার্ন)\n৪. শ্রমিক ও মজুরি রেজিস্টার:\n{rows_txt}"
            self.j({"file": make_docx("শ্রম আইন ফরম ও রেজিস্টার প্যাক", txt, "Registers")})
        elif self.path == "/api/policy":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))

            prompt = f"বাংলাদেশ শ্রম আইন ২০০৬ ও বিধিমালা ২০১৫ অনুযায়ী '{d['comp']}' এর জন্য মহাপরিদর্শক কর্তৃক অনুমোদনের উপযোগী একটি পূর্ণাঙ্গ মানবসম্পদ নীতি (Company Service Rules) তৈরি করো। বিশেষ শর্ত: {d['extra']}। সূচীপত্র, কাজের সময়, বেতন কাঠামো, ছুটি, শৃঙ্খলামূলক ব্যবস্থা ও পরিশিষ্ট ফর্মসমূহ যুক্ত করো।"
            self.j({"text": ask_ai(prompt)})
        elif self.path == "/api/c":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            con = db(); con.execute("INSERT INTO companies(name,address,trade_license,owner_name,owner_nid,created_at) VALUES(?,?,?,?,?,?)", (clean(d["n"]), clean(d["a"]), clean(d["t"]), clean(d["o"]), clean(d["nid"]), datetime.now().isoformat())); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/k":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            con = db(); con.execute("INSERT INTO cases(case_no,court,parties,next_date) VALUES(?,?,?,?)", (clean(d["n"]), clean(d["c"]), clean(d["p"]), clean(d["d"]))); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/up":
            f = cgi.FieldStorage(fp=self.rfile, headers=self.headers, environ={'REQUEST_METHOD': 'POST'})
            cid = f.getvalue("cid"); fi = f["file"]; raw = fi.file.read()
            try:
                if fi.filename.lower().endswith(".csv"): rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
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
                    con.execute("INSERT INTO employees(company_id,name,designation,employee_id,department,joining_date,salary) VALUES(?,?,?,?,?,?,?)", (cid, v("n"), v("d"), v("i"), v("dp"), v("j"), v("s")))
                    cnt += 1
                con.commit(); con.close(); self.j({"m": f"{cnt} জন ইমপোর্ট হয়েছে!"})
            except Exception as e:
                self.j({"m": str(e)})

port = int(os.environ.get("PORT", 8508)); srv = HTTPServer(("0.0.0.0", port), H)
print("Started at http://127.0.0.1:8508")
threading.Timer(1.0, lambda: webbrowser.open("http://127.0.0.1:8508")).start()
srv.serve_forever()
