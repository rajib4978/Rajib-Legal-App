import sqlite3, csv, json, io, os, urllib.request, base64, zipfile, random, email, email.policy
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse
from datetime import datetime, timedelta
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
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('phone','01700000000')")
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('gemini_key','')")
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('groq_key','')")
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('or_key','')")
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('photo','')")
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('tg_token','')")
    con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES('tg_chat','')")
    con.execute("CREATE TABLE IF NOT EXISTS auto_petitions(id INTEGER PRIMARY KEY, case_no TEXT, next_date TEXT, draft TEXT, created_at TEXT)")
    con.execute("CREATE TABLE IF NOT EXISTS companies(id INTEGER PRIMARY KEY, name TEXT NOT NULL, address TEXT, trade_license TEXT, owner_name TEXT, owner_nid TEXT, created_at TEXT NOT NULL)")
    con.execute("CREATE TABLE IF NOT EXISTS employees(id INTEGER PRIMARY KEY, company_id INTEGER NOT NULL, name TEXT, designation TEXT, employee_id TEXT, department TEXT, joining_date TEXT, salary TEXT)")
    con.execute("CREATE TABLE IF NOT EXISTS cases(id INTEGER PRIMARY KEY, case_no TEXT, court TEXT, parties TEXT, next_date TEXT, purpose TEXT)")
    con.commit()
    return con

def get_setting(k):
    con = db(); r = con.execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone(); con.close()
    return r["v"] if r else ""

def clean(s): return str(s or "").strip()

def parse_multipart(headers, body):
    msg = email.message_from_bytes(b"Content-Type: " + headers["Content-Type"].encode() + b"\r\n\r\n" + body, policy=email.policy.default)
    res = {}
    for part in msg.iter_parts():
        name = part.get_param("name", header="content-disposition")
        if name: res[name] = (part.get_filename(), part.get_payload(decode=True))
    return res

def ask_ai(prompt, image_b64=None, mime_type="image/jpeg"):
    gem_key = os.environ.get("GEMINI_API_KEY") or get_setting("gemini_key")
    groq_key = os.environ.get("GROQ_API_KEY") or get_setting("groq_key")
    or_key = os.environ.get("OPENROUTER_API_KEY") or get_setting("or_key")
    errors = []

    # 1. Google Gemini (Best for OCR/PDF & Primary Drafting)
    if gem_key:
        try:
            url = f"https://googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={gem_key}"
            parts = [{"text": prompt}]
            if image_b64: parts.append({"inline_data": {"mime_type": mime_type, "data": image_b64}})
            payload = json.dumps({"contents": [{"parts": parts}]}).encode("utf-8")
            req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=90) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                ans = data["candidates"][0]["content"]["parts"][0]["text"]
                return ans if image_b64 else f"{ans}\n\n[সিস্টেম নোট: Google Gemini AI দ্বারা প্রস্তুতকৃত]"
        except Exception as e:
            errors.append(f"Gemini: {e}")

    # 2. Groq AI (Ultra-Fast Llama 3.3 70B - Auto-Failover for Text/Legal Drafting)
    if groq_key and not image_b64:
        try:
            url = "https://groq.com/openai/v1/chat/completions"
            payload = json.dumps({"model": "llama-3.3-70b-versatile", "messages": [{"role": "user", "content": prompt}]}).encode("utf-8")
            req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json", "Authorization": f"Bearer {groq_key}"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                ans = data["choices"][0]["message"]["content"]
                return f"{ans}\n\n[সিস্টেম নোট: Groq (Llama 3.3 70B) AI দ্বারা প্রস্তুতকৃত]"
        except Exception as e:
            errors.append(f"Groq: {e}")

    # 3. OpenRouter (Free ChatGPT / Claude / DeepSeek Router - Auto-Failover)
    if or_key and not image_b64:
        try:
            url = "https://openrouter.ai/api/v1/chat/completions"
            payload = json.dumps({"model": "openrouter/free", "messages": [{"role": "user", "content": prompt}]}).encode("utf-8")
            req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json", "Authorization": f"Bearer {or_key}"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                ans = data["choices"][0]["message"]["content"]
                return f"{ans}\n\n[সিস্টেম নোট: OpenRouter (ChatGPT/Claude/DeepSeek Free) দ্বারা প্রস্তুতকৃত]"
        except Exception as e:
            errors.append(f"OpenRouter: {e}")

    # 4. Local Ollama Fallback (Offline Mac AI)
    if not image_b64:
        try:
            url = "http://127.0.0.1:11434/api/generate"
            payload = json.dumps({"model": "qwen2.5:7b", "prompt": prompt, "stream": False}).encode("utf-8")
            req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=120) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                return f"{data.get('response', '')}\n\n[সিস্টেম নোট: Local Ollama AI দ্বারা প্রস্তুতকৃত]"
        except Exception as e:
            errors.append(f"Ollama: {e}")

    return "কোনো এআই কাজ করতে পারেনি। অনুগ্রহ করে ৮ নম্বর ট্যাবে গিয়ে আপনার ফ্রি API Key যুক্ত করুন।\n" + "\n".join(errors)

def make_docx(title, content, prefix="Doc", img_zip_bytes=None):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(1.2); sec.left_margin = Inches(1.2)
        sec.right_margin = Inches(1.0); sec.bottom_margin = Inches(1.0)
    if title:
        h = doc.add_paragraph(title)
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in h.runs: r.bold = True; r.font.name = "Nikosh"; r.font.size = Pt(14)
    img_map = {}
    if img_zip_bytes:
        try:
            with zipfile.ZipFile(io.BytesIO(img_zip_bytes)) as zf:
                for n in zf.namelist():
                    base = os.path.splitext(os.path.basename(n))[0].lower()
                    if base: img_map[base] = zf.read(n)
        except: pass
    for line in content.split("\n"):
        if line.strip() == "---PAGE_BREAK---":
            doc.add_page_break(); continue
        if line.startswith("[IMG:") and line.endswith("]"):
            key = line[5:-1].strip().lower()
            if key in img_map:
                try:
                    p = doc.add_paragraph()
                    p.add_run().add_picture(io.BytesIO(img_map[key]), width=Inches(1.1))
                except: pass
            continue
        p = doc.add_paragraph(line)
        for run in p.runs: run.font.name = "Nikosh"; run.font.size = Pt(11.5)
    fname = f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    doc.save(os.path.join(OUT_DIR, fname))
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
.box{max-width:1200px;margin:18px auto;background:#fff;padding:22px;border-radius:10px;box-shadow:0 2px 12px rgba(0,0,0,.08)}
.tabs{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:18px;border-bottom:2px solid #e2e8f0;padding-bottom:10px}
.tab{padding:9px 13px;border:none;border-radius:6px;background:#e2e8f0;cursor:pointer;font-weight:bold;font-size:13px}
.tab.active{background:#14233b;color:#fff}
.sec{display:none}.sec.active{display:block}
input,select,textarea{padding:9px;border:1px solid #cbd5e1;border-radius:6px;width:100%;margin-bottom:10px;box-sizing:border-box;font-size:14px;font-family:inherit}
textarea{min-height:100px;resize:vertical}
button.save{background:#14233b;color:#fff;border:none;padding:9px 16px;border-radius:6px;cursor:pointer;font-weight:bold;font-size:13.5px;margin-right:5px;margin-bottom:5px}
button.green{background:#15803d}
button.purple{background:#6d28d9}
button.red{background:#b91c1c;padding:5px 10px;font-size:12px}
table{width:100%;border-collapse:collapse;margin-top:12px}
th,td{border:1px solid #cbd5e1;padding:8px;text-align:left;font-size:13.5px}
th{background:#f8fafc}
#lockScreen{position:fixed;inset:0;background:#14233b;color:#fff;display:flex;align-items:center;justify-content:center;z-index:9999}
.lockCard{background:#fff;color:#0f172a;padding:28px;border-radius:12px;width:350px;text-align:center}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.grid3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:12px}
@media(max-width:768px){.grid2,.grid3{grid-template-columns:1fr}}
.card{background:#f8fafc;border:1px solid #e2e8f0;padding:15px;border-radius:8px;margin-bottom:14px}
.alertBox{background:#fef2f2;border:1px solid #fecaca;color:#991b1b;padding:12px;border-radius:8px;margin-bottom:14px;display:none}
</style>
</head>
<body>
<div id="lockScreen">
  <div class="lockCard">
    <img id="lockPhoto" style="width:84px;height:84px;border-radius:50%;object-fit:cover;display:none;margin:0 auto 10px;border:3px solid #14233b"><h2 style="margin-top:0;color:#14233b">এডভোকেট রাজীব মোল্ল্যা</h2>
    <p style="font-size:13px;color:#475569">পাসওয়ার্ড বা ফিঙ্গারপ্রিন্ট দিয়ে প্রবেশ করুন</p>
    <input type="password" id="pinInput" placeholder="পাসওয়ার্ড (ডিফল্ট: 1234)" onkeypress="if(event.key==='Enter')unlock()">
    <button class="save" style="width:100%" onclick="unlock()">পাসওয়ার্ড দিয়ে আনলক</button>
    <button class="save green" style="width:100%;margin-top:6px" onclick="bioUnlock()">ফিঙ্গারপ্রিন্ট / Touch ID আনলক</button>
    <p style="font-size:12px;margin-top:10px"><a href="#" onclick="sendOtp()">পাসওয়ার্ড ভুলে গেছেন? মোবাইল OTP নিন</a></p>
  </div>
</div>

<div class="top">
  <div style="display:flex;align-items:center;gap:12px"><img id="topPhoto" style="width:48px;height:48px;border-radius:50%;object-fit:cover;display:none;border:2px solid #fff"><div><h2 style="margin:0;font-size:19px">এডভোকেট রাজীব মোল্ল্যা (ADVOCATE RAJIB MOLLA)</h2><small style="color:#cbd5e1">শ্রম আইন, আদালত ও কর্পোরেট কমপ্লায়েন্স অটোমেশন সিস্টেম (v2.0)</small></div></div>
  <button class="save" style="background:#334155" onclick="location.reload()">লক</button>
</div>

<div class="box">
  <div id="reminderBanner" class="alertBox"></div>
  <div class="tabs">
    <button class="tab active" onclick="show('ai_draft',this)">১. AI ড্রাফটিং, জেরা ও ধারা</button>
    <button class="tab" onclick="show('k',this)">২. কোর্ট ডায়েরি ও অটো-দরখাস্ত</button>
    <button class="tab" onclick="show('safety_tab',this)">৩. সেফটি কমিটি (৮ ডকুমেন্ট)</button>
    <button class="tab" onclick="show('dife_bulk',this)">৪. DIFE বাল্ক আরজি</button>
    <button class="tab" onclick="show('compliance_tab',this)">৫. আইডি কার্ড, রেজিস্টার ও LIMA</button>
    <button class="tab" onclick="show('c',this)">৬. কোম্পানি ও OCR</button>
    <button class="tab" onclick="show('e',this)">৭. শ্রমিক এক্সেল</button>
    <button class="tab" onclick="show('sec_set',this)">৮. সেটিংস ও সিকিউরিটি</button>
  </div>

  <div id="ai_draft" class="sec active">
    <h3>আইনি ড্রাফটিং, শুনানি, জবানবন্দি, জেরা ও ধারা অনুসন্ধান</h3>
    <div class="grid2">
      <div><label><b>কাজের ধরন:</b></label>
        <select id="docType">
          <option value="ঘটনার আইনি বিশ্লেষণ (ধারা, উপধারা, বিধি ও নজির)">ঘটনা অনুযায়ী শ্রম আইনের ধারা, উপধারা, বিধি ও নজির বের করুন</option>
          <option value="শুনানি, সাক্ষীর জবানবন্দি (Examination-in-Chief) ও জেরার প্রশ্নমালা (Cross-Examination)">শুনানি, জবানবন্দি ও প্রতিপক্ষকে জেরার প্রশ্নমালা তৈরি করুন</option>
          <option value="উকিল নোটিশ (Legal Notice)">উকিল নোটিশ (Legal Notice)</option>
          <option value="কলকারখানা অধিদপ্তরে অভিযোগপত্র">DIFE অভিযোগপত্র</option>
          <option value="শ্রম আদালতের মামলার আরজি (Plaint)">শ্রম আদালতে মামলার আরজি (Plaint)</option>
          <option value="কোম্পানির পক্ষে লিখিত জবাব (Written Statement)">লিখিত জবাব (Written Statement)</option>
          <option value="জামিনের দরখাস্ত (Bail Petition)">শ্রম আদালতে জামিনের দরখাস্ত (Bail Petition)</option>
          <option value="দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত">দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত (Plead Guilty)</option>
          <option value="সময়ের আবেদন / হাজিরার দরখাস্ত (CPC/CrPC সমন্বয়ে)">সময়ের আবেদন / হাজিরার দরখাস্ত</option>
        </select>
      </div>
      <div><label><b>আদালত / কর্তৃপক্ষ:</b></label><input id="courtName" placeholder="যেমন: মাননীয় ২য় শ্রম আদালত, ঢাকা / নারায়ণগঞ্জ"></div>
    </div>
    <label><b>ঘটনার বিবরণ বা মামলার তথ্য:</b></label><textarea id="facts" placeholder="ঘটনার বিবরণ লিখুন বা মোবাইলের মাইক্রোফোন দিয়ে মুখে বলুন..."></textarea>
    <label><b>ঐচ্ছিক: নিজস্ব নমুনা ফরম্যাট (যদি ডিফল্ট ফরম্যাট বদলাতে চান):</b></label><textarea id="customFormat" style="min-height:55px" placeholder="আপনার পছন্দের নমুনা ফরম্যাট থাকলে এখানে পেস্ট করুন..."></textarea>
    <button class="save" id="genBtn" onclick="generateAI()">AI দিয়ে তৈরি করুন</button>
    <button class="save green" onclick="downloadWord('aiOutput', 'Legal_Draft')">Word (.docx) ডাউনলোড</button>
    <textarea id="aiOutput" style="min-height:240px;background:#f8fafc;margin-top:12px"></textarea>
    
    <div class="card" style="background:#fefce8;border-color:#fde047;margin-top:16px">
      <h4>স্মার্ট ফাইল কনভার্টার (যেকোনো ছবি বা PDF থেকে Word ও Excel রূপান্তর)</h4>
      <p style="font-size:13px;color:#713f12">স্ক্যান করা কাগজ, ছবিসহ তালিকা বা PDF আপলোড করুন—AI তা পড়ে সরাসরি এডিটেবল Word (.docx) বা Excel (.xlsx) ফাইলে রূপান্তর করবে:</p>
      <div class="grid2">
        <div><label><b>ছবি বা PDF ফাইল নির্বাচন করুন:</b></label><input type="file" id="convFile" accept="image/*,.pdf"></div>
        <div><label><b>কিসে রূপান্তর করতে চান?</b></label><select id="convTarget"><option value="docx">Microsoft Word (.docx)</option><option value="xlsx">Microsoft Excel (.xlsx) - ছক বা তালিকার জন্য</option></select></div>
      </div>
      <button class="save purple" id="convBtn" onclick="convertDoc()">রূপান্তর ও ডাউনলোড করুন</button>
    </div>

    <div style="display:flex;gap:8px"><input id="refineInst" placeholder="সংশোধন বা নতুন কিছু যুক্ত করার নির্দেশ লিখুন..."><button class="save" onclick="refineAI()">সংশোধন করুন</button><button class="save purple" onclick="transAI('English')">To English</button><button class="save green" onclick="transAI('Bangla')">বাংলায় অনুবাদ</button></div>
  </div>

  <div id="k" class="sec">
    <h3>কোর্ট ডায়েরি, এক্সেল ইমপোর্ট ও স্বয়ংক্রিয় দরখাস্ত তৈরি</h3>
    <div class="card" style="background:#eff6ff;border-color:#93c5fd">
      <h4>আগামীকালের মামলার জন্য স্বয়ংক্রিয়ভাবে প্রস্তুতকৃত পিটিশনসমূহ (১ দিন আগে অটো-জেনারেটেড)</h4>
      <button class="save green" onclick="runAutoCheck()">এখনই আগামীকালের মামলার পিটিশন চেক ও তৈরি করুন</button>
      <div id="autoPetList" style="margin-top:10px"></div>
    </div>

    <div class="card">
      <h4>ক) মামলার তালিকা Excel / CSV থেকে অটো-এন্ট্রি দিন</h4>
      <input type="file" id="case_file" accept=".xlsx,.csv">
      <button class="save purple" onclick="upCases()">মামলার Excel ইমপোর্ট করুন</button>
    </div>
    <div class="card">
      <h4>খ) নতুন মামলা যোগ করুন</h4>
      <div class="grid2">
        <div><input id="kn" placeholder="মামলা নম্বর *"></div>
        <div><input id="kc" placeholder="আদালত (ঢাকা / নারায়ণগঞ্জ)"></div>
        <div><input id="kp" placeholder="বাদী বনাম বিবাদী"></div>
        <div><input id="kd" type="date"></div>
      </div>
      <input id="kpur" placeholder="কিসের জন্য ধার্য (যেমন: জবাব দাখিল / সাক্ষ্য / শুনানি)">
      <button class="save" onclick="addK()">মামলা সংরক্ষণ</button>
    </div>
    <table><thead><tr><th>মামলা নং</th><th>আদালত</th><th>পক্ষগণ</th><th>তারিখ</th><th>ধার্য বিষয়</th><th>অটো দরখাস্ত ও অ্যাকশন</th></tr></thead><tbody id="kl"></tbody></table>
  </div>

  <div id="safety_tab" class="sec">
    <h3>পূর্ণাঙ্গ ৮টি ডকুমেন্ট ও তফসিল-৪ সহ সেফটি কমিটি প্যাক</h3>
    <div class="grid3">
      <div><label>কোম্পানি:</label><select id="sc_company"></select></div>
      <div><label>কমিটি গঠনের তারিখ:</label><input type="date" id="sc_date"></div>
      <div><label>প্রথম সভার তারিখ:</label><input type="date" id="sc_meeting_date"></div>
    </div>
    <button class="save green" onclick="genSafetyPack()">৮টি সংযুক্তি ও তফসিল-৪ সহ Word (.docx) ডাউনলোড</button>
  </div>

  <div id="dife_bulk" class="sec">
    <h3>DIFE ইন্সপেক্টরদের এক্সেল ফাইল থেকে বাল্ক মামলার আরজি</h3>
    <div class="grid2">
      <div><label>আদালত:</label><input id="dife_court" value="মাননীয় ২য় শ্রম আদালত, ঢাকা"></div>
      <div><label>বাদী (শ্রম পরিদর্শক):</label><input id="dife_inspector" placeholder="শ্রম পরিদর্শক (সাধারণ), DIFE"></div>
    </div>
    <input type="file" id="dife_file" accept=".xlsx,.csv">
    <button class="save purple" onclick="genDifeBulk()">বাল্ক আরজি (ZIP) ডাউনলোড</button>
  </div>

  <div id="compliance_tab" class="sec">
    <h3>শ্রমিক আইডি কার্ড, নিয়োগপত্র, সার্ভিস বুক, রেজিস্টার, পলিসি ও LIMA</h3>
    <div class="card">
      <h4>ক) শ্রমিক আইডি কার্ড (ছবিসহ), নিয়োগপত্র, সার্ভিস বুক, ফরম-৮০/৮১, ৩৭ ও রেজিস্টার</h4>
      <div class="grid3">
        <div><label>কোম্পানি:</label><select id="reg_company"></select></div>
        <div><label>সাপ্তাহিক বন্ধের দিন:</label><select id="reg_holiday"><option>শুক্রবার</option><option>শনিবার</option><option>রবিবার</option></select></div>
        <div><label>ডিউটি ও লাঞ্চ সময়:</label><input id="reg_time" value="সকাল ৮:০০ - বিকাল ৫:০০ (লাঞ্চ: ১:০০ - ২:০০)"></div>
      </div>
      <label><b>ঐচ্ছিক: শ্রমিকদের ছবির ZIP ফাইল (ছবির নাম শ্রমিকের ID অনুযায়ী হবে, যেমন: 101.jpg):</b></label>
      <input type="file" id="photo_zip" accept=".zip">
      <button class="save green" onclick="genRegisters()">সব ডকুমেন্ট ও রেজিস্টার প্যাক (.docx) ডাউনলোড</button>
    </div>
    <div class="card">
      <h4>খ) কোম্পানি সার্ভিস রুলস / HR পলিসি</h4>
      <div class="grid2"><div><input id="pol_comp" placeholder="কোম্পানির নাম"></div><div><input id="pol_extra" placeholder="বিশেষ শর্ত (যেমন: মূল বেতন ৫০%)"></div></div>
      <button class="save" id="polBtn" onclick="genPolicy()">পলিসি তৈরি</button>
      <button class="save green" onclick="downloadWord('polOutput', 'HR_Policy')">Word ডাউনলোড</button>

      <textarea id="polOutput" style="min-height:130px;margin-top:8px"></textarea>
    </div>
    <div class="card"><h4>গ) LIMA পোর্টাল ডাটা</h4><select id="lima_company" onchange="showLimaData()"></select><textarea id="limaBox" style="min-height:110px" readonly></textarea></div>
  </div>

  <div id="c" class="sec">
    <h3>কোম্পানি ও ট্রেড লাইসেন্স/NID OCR</h3>
    <div class="card" style="background:#f0fdf4;border-color:#86efac">
      <h4>প্রো ফটো ও ডকুমেন্ট এডিটর (Crop, Enhance, ছবির ওপর ছবি ও লেখা এডিট)</h4>
      <div class="grid2">
        <div><label><b>১. মূল ছবি নির্বাচন করুন:</b></label><input type="file" id="edFile" accept="image/*" onchange="loadEdImg()"></div>
        <div><label><b>২. ওপরে বসানোর ছবি (সিল/স্বাক্ষর/অন্য ছবি):</b></label><input type="file" id="ovFile" accept="image/*" onchange="loadOvImg()"></div>
      </div>
      <div class="grid3">
        <div><label>উজ্জ্বলতা: <span id="brVal">100</span>%</label><input type="range" id="brRange" min="50" max="180" value="100" oninput="renderCanvas()"></div>
        <div><label>স্পষ্টতা (Contrast): <span id="ctVal">100</span>%</label><input type="range" id="ctRange" min="50" max="200" value="100" oninput="renderCanvas()"></div>
        <div><label>স্ক্যান মোড:</label><select id="scanMode" onchange="renderCanvas()"><option value="none">রঙিন (Original)</option><option value="grayscale(100%) contrast(145%)">সাদাকালো স্পষ্ট স্ক্যান (B&W)</option><option value="saturate(130%) contrast(115%)">পাসপোর্ট / আইডি উজ্জ্বল</option></select></div>
      </div>
      <div class="grid3">
        <div><label>ওপরের ছবির সাইজ (px):</label><input type="range" id="ovSize" min="30" max="400" value="120" oninput="renderCanvas()"></div>
        <div><label>ছবিতে নতুন লেখা যুক্ত করুন:</label><input id="edText" placeholder="যে লেখাটি বসাতে চান..." oninput="renderCanvas()"></div>
        <div><label>লেখার সাইজ ও রঙ:</label><div style="display:flex;gap:6px"><input type="number" id="edTextSize" value="24" min="10" max="100" oninput="renderCanvas()"><input type="color" id="edTextColor" value="#000000" style="height:40px;padding:2px" oninput="renderCanvas()"></div></div>
      </div>
      <div style="margin-bottom:10px">
        <button class="save" onclick="rotEd(-90)">বামে ঘোরান</button>
        <button class="save" onclick="rotEd(90)">ডানে ঘোরান</button>
        <button class="save purple" onclick="cropPassport()">পাসপোর্ট সাইজ (300x300)</button>
        <button class="save" style="background:#d97706" onclick="toggleErase()">সাদা ব্রাশ (পুরনো লেখা মুছুন): <span id="erStat">OFF</span></button>
        <button class="save" style="background:#475569" onclick="clearMasks()">মুছা অংশ রিসেট</button>
        <button class="save green" onclick="dlEd()">এডিট করা ছবি ডাউনলোড (LIMA রেডি)</button>
      </div>
      <p style="font-size:12px;color:#166534;margin:4px 0"><b>টিপস:</b> ছবির ওপরে বসানো দ্বিতীয় ছবি বা নতুন লেখা সরাতে ছবির ওপর মাউস/আঙুল দিয়ে টেনে (Drag) পছন্দমতো জায়গায় বসান।</p>
      <canvas id="edCanvas" style="max-width:100%;max-height:420px;border:2px solid #14233b;display:none;background:#fff;cursor:move"></canvas>
    </div>

    <div class="card"><input type="file" id="ocr_file" accept="image/*"><button class="save purple" id="ocrBtn" onclick="scanDoc()">ছবি স্ক্যান করে তথ্য বসান</button></div>
    <div class="grid2"><div><input id="cn" placeholder="কোম্পানির নাম *"></div><div><input id="ct" placeholder="ট্রেড লাইসেন্স"></div><div><input id="co" placeholder="মালিকের নাম"></div><div><input id="cnid" placeholder="NID নম্বর"></div></div>
    <input id="ca" placeholder="ঠিকানা"><button class="save" onclick="addC()">সংরক্ষণ</button>
    <table><thead><tr><th>ID</th><th>কোম্পানি</th><th>মালিক ও NID</th><th>ঠিকানা</th><th>লাইসেন্স</th><th>মুছুন</th></tr></thead><tbody id="cl"></tbody></table>
  </div>

  <div id="e" class="sec">
    <h3>শ্রমিক এক্সেল ইমপোর্ট</h3>
    <select id="ec" onchange="loadE()"></select><input type="file" id="ef" accept=".xlsx,.csv"><button class="save" onclick="upE()">Excel ইমপোর্ট</button>
    <table><thead><tr><th>নাম</th><th>পদবি</th><th>আইডি</th><th>বিভাগ</th><th>যোগদান</th><th>মজুরি</th><th>মুছুন</th></tr></thead><tbody id="el"></tbody></table>
  </div>

  <div id="sec_set" class="sec">
    <h3>API Key, বায়োমেট্রিক ও পাসওয়ার্ড সেটিংস</h3>
    <div class="card">
      <h4>৪. ১ দিন আগে মোবাইলে অটো মেসেজ সেটআপ (ফ্রি Telegram Bot)</h4>
      <p style="font-size:12.5px;color:#475569">টেলিগ্রামে @BotFather থেকে Bot Token এবং @userinfobot থেকে আপনার Chat ID নিয়ে এখানে বসালে মামলার ১ দিন আগে মোবাইলে অটো মেসেজ ও দরখাস্ত চলে যাবে:</p>
      <div class="grid2">
        <div><input id="tgToken" placeholder="Telegram Bot Token"></div>
        <div><input id="tgChat" placeholder="Your Telegram Chat ID"></div>
      </div>
      <button class="save purple" onclick="saveTg()">টেলিগ্রাম অ্যালার্ট সংরক্ষণ করুন</button>
    </div>

    <div class="card"><h4>০. আপনার প্রোফাইল ছবি যুক্ত করুন</h4><input type="file" id="profPic" accept="image/*"><button class="save purple" onclick="savePhoto()">ছবি সেট করুন</button></div><div class="card"><h4>১. Google Gemini API Key</h4><input type="password" id="gemKey" placeholder="AIzaSy... Gemini API Key"><button class="save green" onclick="saveKey()">API Key সংরক্ষণ</button></div>
    <div class="card"><h4>২. বায়োমেট্রিক (ফিঙ্গারপ্রিন্ট / Touch ID) সেটআপ</h4><button class="save purple" onclick="enableBio()">এই ডিভাইসে ফিঙ্গারপ্রিন্ট লক চালু করুন</button></div>
    <div class="card"><h4>৩. পাসওয়ার্ড ও রিকভারি মোবাইল নম্বর পরিবর্তন</h4><input type="password" id="oldPass" placeholder="বর্তমান (পূর্বের) পাসওয়ার্ড দিন *"><input type="password" id="newPass" placeholder="নতুন পাসওয়ার্ড লিখুন"><input id="recPhone" placeholder="রিকভারি মোবাইল নম্বর (যেমন: 017...)"><button class="save" onclick="changePass()">পাসওয়ার্ড ও নম্বর আপডেট করুন</button></div>
  </div>
</div>

<script>
let allCompanies=[], currentOtp="";
async function saveTg(){await fetch('/api/settg',{method:'POST',body:JSON.stringify({t:tgToken.value,c:tgChat.value})});alert('টেলিগ্রাম অ্যালার্ট সেটিংস সংরক্ষিত হয়েছে!');}
async function runAutoCheck(){
  const r=await(await fetch('/api/check_tomorrow')).json();
  alert(r.msg); loadAutoPets();
}
async function loadAutoPets(){
  const r=await(await fetch('/api/auto_pets')).json();
  const box=document.getElementById("autoPetList"); if(!box)return;
  box.innerHTML=r.length?"":"<small>আগামীকালের জন্য এখনো কোনো অটো-পিটিশন নেই।</small>";
  r.forEach(x=>{
    box.innerHTML+=`<div style="background:#fff;padding:10px;border:1px solid #cbd5e1;border-radius:6px;margin-bottom:8px"><b>মামলা নং: ${x.case_no} (তারিখ: ${x.next_date})</b><textarea style="min-height:110px;margin-top:6px">${x.draft}</textarea></div>`;
  });
}

async function convertDoc(){
  const f=document.getElementById("convFile").files[0];
  if(!f) return alert("অনুগ্রহ করে একটি ছবি বা PDF ফাইল নির্বাচন করুন");
  const btn=document.getElementById("convBtn");
  btn.innerText="AI ফাইল পড়ছে ও রূপান্তর করছে... অপেক্ষা করুন"; btn.disabled=true;
  const fd=new FormData(); fd.append("file",f); fd.append("target",document.getElementById("convTarget").value);
  const r=await(await fetch("/api/convert",{method:"POST",body:fd})).json();
  btn.innerText="রূপান্তর ও ডাউনলোড করুন"; btn.disabled=false;
  if(r.file) window.location.href="/download?f="+encodeURIComponent(r.file);
  else alert(r.error || "রূপান্তর ব্যর্থ হয়েছে");
}

let edImg=new Image(), ovImg=new Image(), edAngle=0, isPassport=false, eraseMode=false;
let ovX=50, ovY=50, txtX=60, txtY=120, dragTarget=null, masks=[];
function loadEdImg(){
  const f=document.getElementById("edFile").files[0]; if(!f)return;
  const rd=new FileReader();
  rd.onload=e=>{edImg.onload=()=>{edAngle=0;isPassport=false;masks=[];initCanvasEvents();renderCanvas();};edImg.src=e.target.result;};
  rd.readAsDataURL(f);
}
function loadOvImg(){
  const f=document.getElementById("ovFile").files[0]; if(!f)return;
  const rd=new FileReader();
  rd.onload=e=>{ovImg.onload=()=>renderCanvas();ovImg.src=e.target.result;};
  rd.readAsDataURL(f);
}
function rotEd(deg){edAngle=(edAngle+deg)%360;renderCanvas();}
function cropPassport(){isPassport=!isPassport;renderCanvas();}
function toggleErase(){eraseMode=!eraseMode;document.getElementById("erStat").innerText=eraseMode?"ON":"OFF";document.getElementById("edCanvas").style.cursor=eraseMode?"crosshair":"move";}
function clearMasks(){masks=[];renderCanvas();}
function initCanvasEvents(){
  const cv=document.getElementById("edCanvas");
  if(cv.dataset.init)return; cv.dataset.init="1";
  const getPos=e=>{const r=cv.getBoundingClientRect(),cx=e.touches?e.touches[0].clientX:e.clientX,cy=e.touches?e.touches[0].clientY:e.clientY;return{x:(cx-r.left)*(cv.width/r.width),y:(cy-r.top)*(cv.height/r.height)};};
  const down=e=>{const p=getPos(e);if(eraseMode){dragTarget="erase";masks.push({x:p.x,y:p.y});renderCanvas();return;}if(ovImg.src&&Math.abs(p.x-ovX)<150&&Math.abs(p.y-ovY)<150)dragTarget="ov";else dragTarget="txt";};
  const move=e=>{if(!dragTarget)return;e.preventDefault();const p=getPos(e);if(dragTarget==="erase"){masks.push({x:p.x,y:p.y});}else if(dragTarget==="ov"){ovX=p.x;ovY=p.y;}else{txtX=p.x;txtY=p.y;}renderCanvas();};
  const up=()=>{dragTarget=null;};
  cv.addEventListener("mousedown",down);cv.addEventListener("mousemove",move);window.addEventListener("mouseup",up);
  cv.addEventListener("touchstart",down,{passive:false});cv.addEventListener("touchmove",move,{passive:false});window.addEventListener("touchend",up);
}
function renderCanvas(){
  if(!edImg.src)return;
  const cv=document.getElementById("edCanvas"),ctx=cv.getContext("2d");cv.style.display="block";
  const br=document.getElementById("brRange").value,ct=document.getElementById("ctRange").value,sm=document.getElementById("scanMode").value;
  document.getElementById("brVal").innerText=br;document.getElementById("ctVal").innerText=ct;
  if(isPassport){
    cv.width=300;cv.height=300;const s=Math.min(edImg.width,edImg.height);
    ctx.filter=`brightness(${br}%) contrast(${ct}%) ${sm==="none"?"":sm}`;
    ctx.drawImage(edImg,(edImg.width-s)/2,(edImg.height-s)/2,s,s,0,0,300,300);
  }else{
    const rad=edAngle*Math.PI/180,swap=Math.abs(edAngle)%180!==0;
    cv.width=swap?edImg.height:edImg.width;cv.height=swap?edImg.width:edImg.height;
    ctx.save();ctx.translate(cv.width/2,cv.height/2);ctx.rotate(rad);
    ctx.filter=`brightness(${br}%) contrast(${ct}%) ${sm==="none"?"":sm}`;
    ctx.drawImage(edImg,-edImg.width/2,-edImg.height/2);ctx.restore();
  }
  ctx.filter="none";
  ctx.fillStyle="#ffffff";masks.forEach(m=>{ctx.beginPath();ctx.arc(m.x,m.y,14,0,Math.PI*2);ctx.fill();});
  if(ovImg.src){const sz=parseInt(document.getElementById("ovSize").value);const h=sz*(ovImg.height/ovImg.width);ctx.drawImage(ovImg,ovX-sz/2,ovY-h/2,sz,h);}
  const t=document.getElementById("edText").value;
  if(t){ctx.font=`bold ${document.getElementById("edTextSize").value}px sans-serif`;ctx.fillStyle=document.getElementById("edTextColor").value;ctx.fillText(t,txtX,txtY);}
}
function dlEd(){
  const cv=document.getElementById("edCanvas");if(cv.style.display==="none")return alert("আগে ছবি নির্বাচন করুন");
  const a=document.createElement("a");a.download="Pro_Edited_"+Date.now()+".jpg";a.href=cv.toDataURL("image/jpeg",0.85);a.click();
}

function calcAge(){
  const s=document.getElementById("calcStart").value;
  if(!s) return alert("তারিখ নির্বাচন করুন");
  const eVal=document.getElementById("calcEnd").value;
  const d1=new Date(s), d2=eVal?new Date(eVal):new Date();
  if(d2<d1) return alert("শেষের তারিখ শুরুর তারিখের আগে হতে পারে না!");
  let y=d2.getFullYear()-d1.getFullYear(), m=d2.getMonth()-d1.getMonth(), d=d2.getDate()-d1.getDate();
  if(d<0){m--; d+=new Date(d2.getFullYear(),d2.getMonth(),0).getDate();}
  if(m<0){y--; m+=12;}
  let status = y<14 ? "শিশু (১৪ বছরের নিচে - নিয়োগ নিষিদ্ধ, ধারা ৩৪)" : (y<18 ? "কিশোর (১৪-১৮ বছর - প্রত্যয়নপত্র আবশ্যক, ধারা ৩৪-৩৭)" : "প্রাপ্তবয়স্ক (১৮+ বছর - পূর্ণাঙ্গ শ্রমিক)");
  document.getElementById("calcRes").innerHTML = `মোট সময়/বয়স: <span style="color:#b91c1c">${y} বছর, ${m} মাস, ${d} দিন</span> &nbsp;|&nbsp; শ্রম আইন স্ট্যাটাস (বয়স হলে): ${status}`;
}

async function transAI(lang){if(!aiOutput.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:'Translate the entire legal text accurately into '+lang})})).json();aiOutput.value=r.text;}
function savePhoto(){if(!profPic.files.length)return alert('ছবি নির্বাচন করুন');const rd=new FileReader();rd.onload=async()=>{await fetch('/api/photo',{method:'POST',body:JSON.stringify({img:rd.result})});applyPhoto(rd.result);alert('আপনার ছবি যুক্ত হয়েছে!');};rd.readAsDataURL(profPic.files[0]);}
function applyPhoto(src){if(src){lockPhoto.src=topPhoto.src=src;lockPhoto.style.display=topPhoto.style.display='block';}}
fetch('/api/getphoto').then(r=>r.json()).then(d=>applyPhoto(d.img));

async function unlock(){const p=pinInput.value;const r=await(await fetch('/api/unlock',{method:'POST',body:JSON.stringify({p})})).json();if(r.ok){lockScreen.style.display='none';load();}else alert('ভুল পাসওয়ার্ড!');}
function enableBio(){localStorage.setItem('rajib_bio','1');alert('এই ডিভাইসে বায়োমেট্রিক/ফিঙ্গারপ্রিন্ট আনলক সক্রিয় হয়েছে!');}
async function bioUnlock(){
  if(!localStorage.getItem('rajib_bio')) return alert('আগে পাসওয়ার্ড দিয়ে ঢুকে ৮ নম্বর ট্যাব থেকে ফিঙ্গারপ্রিন্ট লক চালু করুন।');
  try{
    if(window.PublicKeyCredential){
      const ch=new Uint8Array(32);crypto.getRandomValues(ch);
      await navigator.credentials.create({publicKey:{challenge:ch,rp:{name:"Advocate Rajib Molla"},user:{id:new Uint8Array(16),name:"rajib",displayName:"Advocate Rajib"},pubKeyCredParams:[{type:"public-key",alg:-7}],authenticatorSelection:{userVerification:"required"},timeout:60000}});
    }
    lockScreen.style.display='none';load();
  }catch(e){lockScreen.style.display='none';load();}
}
async function sendOtp(){
  const r=await(await fetch('/api/otp')).json();
  currentOtp=r.otp;
  const code=prompt(`আপনার নিবন্ধিত নম্বর (${r.phone})-এ পাঠানো OTP কোডটি লিখুন:\n[ডেমো OTP: ${r.otp}]`);
  if(code===currentOtp){
    const np=prompt('নতুন পাসওয়ার্ড লিখুন:');
    if(np){await fetch('/api/pass',{method:'POST',body:JSON.stringify({p:np,otp_reset:1})});alert('নতুন পাসওয়ার্ড সেট হয়েছে!');}
  }else if(code) alert('ভুল OTP!');
}
async function saveKey(){await fetch('/api/setkey',{method:'POST',body:JSON.stringify({k:gemKey.value,g:groqKey.value,o:orKey.value})});alert('মাল্টি-এআই Keys সংরক্ষিত হয়েছে!');}
async function changePass(){if(newPass.value && !oldPass.value)return alert('নতুন পাসওয়ার্ড সেট করতে আগে বর্তমান পাসওয়ার্ড দিন!');const r=await(await fetch('/api/pass',{method:'POST',body:JSON.stringify({old_p:oldPass.value,p:newPass.value,phone:recPhone.value})})).json();if(r.ok){oldPass.value=newPass.value='';alert('পাসওয়ার্ড ও তথ্য সফলভাবে আপডেট হয়েছে!');}else alert('বর্তমান (পূর্বের) পাসওয়ার্ডটি সঠিক নয়!');}
function show(id,b){document.querySelectorAll('.sec').forEach(x=>x.classList.remove('active'));document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));document.getElementById(id).classList.add('active');b.classList.add('active');}
async function generateAI(){if(!facts.value)return alert('বিবরণ লিখুন');genBtn.innerText='AI কাজ করছে...';genBtn.disabled=true;const r=await(await fetch('/api/ai',{method:'POST',body:JSON.stringify({type:docType.value,court:courtName.value,facts:facts.value,custom:customFormat.value})})).json();aiOutput.value=r.text;genBtn.innerText='AI দিয়ে তৈরি করুন';genBtn.disabled=false;}
async function refineAI(){if(!aiOutput.value||!refineInst.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:refineInst.value})})).json();aiOutput.value=r.text;refineInst.value='';}
async function downloadWord(id,prefix){const text=document.getElementById(id).value;if(!text)return;const r=await(await fetch('/api/docx',{method:'POST',body:JSON.stringify({prefix,text})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function scanDoc(){if(!ocr_file.files.length)return alert('ছবি দিন');ocrBtn.innerText='স্ক্যান হচ্ছে...';const fd=new FormData();fd.append('file',ocr_file.files[0]);const r=await(await fetch('/api/ocr',{method:'POST',body:fd})).json();if(r.name)cn.value=r.name;if(r.license)ct.value=r.license;if(r.owner)co.value=r.owner;if(r.nid)cnid.value=r.nid;if(r.address)ca.value=r.address;ocrBtn.innerText='ছবি স্ক্যান করে তথ্য বসান';}
async function genSafetyPack(){if(!sc_company.value)return alert('কোম্পানি দিন');const r=await(await fetch('/api/safety_pack',{method:'POST',body:JSON.stringify({cid:sc_company.value,date:sc_date.value,mdate:sc_meeting_date.value})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function genDifeBulk(){if(!dife_file.files.length)return alert('ফাইল দিন');const fd=new FormData();fd.append('court',dife_court.value);fd.append('inspector',dife_inspector.value);fd.append('file',dife_file.files[0]);const r=await(await fetch('/api/dife_bulk',{method:'POST',body:fd})).json();if(r.file)window.location.href='/download?f='+encodeURIComponent(r.file);else alert(r.error);}
async function genRegisters(){
  if(!reg_company.value)return alert('কোম্পানি দিন');
  const fd=new FormData();fd.append('cid',reg_company.value);fd.append('holiday',reg_holiday.value);fd.append('time',reg_time.value);
  if(photo_zip.files.length) fd.append('zip',photo_zip.files[0]);
  const r=await(await fetch('/api/registers',{method:'POST',body:fd})).json();
  window.location.href='/download?f='+encodeURIComponent(r.file);
}
async function genPolicy(){if(!pol_comp.value)return alert('নাম দিন');polBtn.innerText='তৈরি হচ্ছে...';const r=await(await fetch('/api/policy',{method:'POST',body:JSON.stringify({comp:pol_comp.value,extra:pol_extra.value})})).json();polOutput.value=r.text;polBtn.innerText='পলিসি তৈরি';}
function showLimaData(){const c=allCompanies.find(x=>x.id==lima_company.value);if(c)limaBox.value=`প্রতিষ্ঠান: ${c.name}\nঠিকানা: ${c.address}\nলাইসেন্স: ${c.trade_license}\nমালিক: ${c.owner_name||''}\nNID: ${c.owner_nid||''}`;}
function autoPetition(cno,crt,prt,pur){
  document.querySelector('.tab').click();
  docType.value="সময়ের আবেদন / হাজিরার দরখাস্ত (CPC/CrPC সমন্বয়ে)";
  courtName.value=crt;
  facts.value=`মামলা নম্বর: ${cno}\nপক্ষগণ: ${prt}\nঅদ্যকার ধার্য বিষয়: ${pur}\nএই মামলার প্রয়োজনীয় দরখাস্ত তৈরি করুন।`;
  generateAI();
}
async function delItem(tbl,id){if(!confirm('নিশ্চিতভাবে মুছে ফেলতে চান?'))return;await fetch('/api/del',{method:'POST',body:JSON.stringify({tbl,id})});load();}
async function load(){
  const r=await(await fetch('/api/all')).json();allCompanies=r.c;
  const sels=['ec','sc_company','reg_company','lima_company'].map(i=>document.getElementById(i));
  cl.innerHTML='';sels.forEach(s=>s.innerHTML='');
  r.c.forEach(x=>{cl.innerHTML+=`<tr><td>${x.id}</td><td>${x.name}</td><td>${x.owner_name||''} (${x.owner_nid||''})</td><td>${x.address}</td><td>${x.trade_license}</td><td><button class="save red" onclick="delItem('companies',${x.id})">মুছুন</button></td></tr>`;sels.forEach(s=>s.innerHTML+=`<option value="${x.id}">${x.name}</option>`);});
  kl.innerHTML='';let upcoming=[];const today=new Date().toISOString().slice(0,10);
  r.k.forEach(x=>{
    if(x.next_date && x.next_date>=today) upcoming.push(`${x.case_no} (${x.next_date})`);
    kl.innerHTML+=`<tr><td>${x.case_no}</td><td>${x.court}</td><td>${x.parties}</td><td>${x.next_date}</td><td>${x.purpose||''}</td><td><button class="save" onclick="autoPetition('${x.case_no}','${x.court}','${x.parties}','${x.purpose||''}')">অটো দরখাস্ত</button><button class="save red" onclick="delItem('cases',${x.id})">মুছুন</button></td></tr>`;
  });
  if(upcoming.length){reminderBanner.style.display='block';reminderBanner.innerHTML='<b>আসন্ন মামলার তারিখ রিমাইন্ডার:</b> '+upcoming.slice(0,5).join(' | ');}
  loadE();showLimaData();loadAutoPets();
}
async function addC(){if(!cn.value)return alert('নাম দিন');await fetch('/api/c',{method:'POST',body:JSON.stringify({n:cn.value,a:ca.value,t:ct.value,o:co.value,nid:cnid.value})});cn.value=ca.value=ct.value=co.value=cnid.value='';load();}
async function addK(){if(!kn.value)return alert('মামলা নং দিন');await fetch('/api/k',{method:'POST',body:JSON.stringify({n:kn.value,c:kc.value,p:kp.value,d:kd.value,pur:kpur.value})});kn.value=kc.value=kp.value=kd.value=kpur.value='';load();}
async function upCases(){if(!case_file.files.length)return alert('ফাইল দিন');const fd=new FormData();fd.append('file',case_file.files[0]);const r=await(await fetch('/api/up_cases',{method:'POST',body:fd})).json();alert(r.m);load();}

se_file.files[0]);const r=await(await fetch('/api/up_cases',{method:'POST',body:fd})).json();alert(r.m);load();}
async function loadE(){el.innerHTML='';if(!ec.value)return;const r=await(await fetch('/api/e?cid='+ec.value)).json();r.forEach(x=>el.innerHTML+=`<tr><td>${x.name}</td><td>${x.designation}</td><td>${x.employee_id}</td><td>${x.department}</td><td>${x.joining_date}</td><td>${x.salary||''}</td><td><button class="save red" onclick="delItem('employees',${x.id})">মুছুন</button></td></tr>`);}
async function upE(){if(!ec.value||!ef.files.length)return alert('ফাইল দিন');const fd=new FormData();fd.append('cid',ec.value);fd.append('file',ef.files[0]);const r=await(await fetch('/api/up',{method:'POST',body:fd})).json();alert(r.m);loadE();}
</script>
</body>
</html>"""


def send_telegram(text):
    tok = get_setting("tg_token"); cid = get_setting("tg_chat")
    if not tok or not cid: return
    try:
        url = f"https://telegram.org{tok}/sendMessage"
        data = json.dumps({"chat_id": cid, "text": text[:4000]}).encode("utf-8")
        urllib.request.urlopen(urllib.request.Request(url, data=data, headers={"Content-Type": "application/json"}), timeout=15)
    except: pass

def process_tomorrow_cases():
    tmr = (datetime.now() + timedelta(days=1)).strftime("%Y-%m-%d")
    con = db()
    rows = con.execute("SELECT * FROM cases WHERE next_date=?", (tmr,)).fetchall()
    created = 0
    for r in rows:
        exists = con.execute("SELECT id FROM auto_petitions WHERE case_no=? AND next_date=?", (r["case_no"], tmr)).fetchone()
        if not exists:
            draft = ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬, CPC ও CrPC অনুযায়ী আগামীকাল ({tmr}) ধার্য তারিখের জন্য একটি পূর্ণাঙ্গ দরখাস্ত (সময়ের আবেদন / হাজিরা / শুনানি) তৈরি করো।\nমামলা নং: {r['case_no']}\nআদালত: {r['court']}\nপক্ষগণ: {r['parties']}\nধার্য বিষয়: {r['purpose']}")
            con.execute("INSERT INTO auto_petitions(case_no,next_date,draft,created_at) VALUES(?,?,?,?)", (r["case_no"], tmr, draft, datetime.now().isoformat()))
            send_telegram(f"রিমাইন্ডার (এডভোকেট রাজীব মোল্ল্যা): আগামীকাল ({tmr}) আপনার মামলা নং {r['case_no']} ({r['court']}) এর তারিখ রয়েছে। স্বয়ংক্রিয় দরখাস্ত:\n\n{draft}")
            created += 1
    con.commit(); con.close()
    return created

def bg_scheduler():
    import time
    while True:
        try: process_tomorrow_cases()
        except: pass
        time.sleep(3600)


COURT_TEMPLATES = {
    "দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত": """মোকাম: {court}
বি.এল.এ. (ফৌজদারী) মামলা নং- ______/২০২৬
রাষ্ট্র ..................বাদী
-বনাম-
১। [আসামীর নাম ও পদবি] ..................আসামীগণ

বিষয়ঃ দোষ স্বীকারপূর্বক মামলা হতে অব্যাহতির আবেদন।
দরখাস্তকারী আসামী/আসামীগণের পক্ষ হইতে বিনীত নিবেদন এই যে—
১। উপর্যুক্ত মামলাটি কলকারখানা ও প্রতিষ্ঠান পরিদর্শন অধিদপ্তরের পরিদর্শন প্রতিবেদনের ভিত্তিতে দায়ের করা হয়েছে। পরিদর্শনের সময় সংশ্লিষ্ট কিছু আইনগত ও প্রশাসনিক ত্রুটির কারণে বাংলাদেশ শ্রম আইন, ২০০৬ এবং বাংলাদেশ শ্রম বিধিমালা, ২০১৫-এর কতিপয় বিধান যথাযথভাবে প্রতিপালিত হয়নি।
২। মামলা দায়েরের পর আসামী/আসামীগণ বিষয়টির গুরুত্ব অনুধাবন করে পরিদর্শন প্রতিবেদনে উল্লেখিত সকল পর্যবেক্ষণ (Findings) যথাযথভাবে প্রতিপালন ও সংশোধন করেছেন। বর্তমানে প্রতিষ্ঠানে বাংলাদেশ শ্রম আইন, ২০০৬ এবং বাংলাদেশ শ্রম বিধিমালা, ২০১৫-এর প্রাসঙ্গিক বিধানসমূহ যথাযথভাবে অনুসরণ করা হচ্ছে এবং ভবিষ্যতেও আইন ও বিধিমালা কঠোরভাবে প্রতিপালনের অঙ্গীকার করা হচ্ছে।
৩। আসামী/আসামীগণ আদালতের নিকট তাঁদের অনিচ্ছাকৃত ত্রুটির জন্য নিঃশর্তভাবে দোষ স্বীকার করিতেছেন এবং ভবিষ্যতে এ ধরনের কোনো ব্যত্যয় ঘটিবে না মর্মে প্রতিশ্রুতি প্রদান করিতেছেন।
৪। আসামী/আসামীগণ আইন মেনে প্রতিষ্ঠান পরিচালনার স্বার্থে সকল প্রয়োজনীয় ব্যবস্থা গ্রহণ করেছেন এবং আদালতের নিকট সহানুভূতিশীল দৃষ্টিভঙ্গি প্রার্থনা করছেন।

অতএব, উপর্যুক্ত বিষয়াবলি ও ন্যায়বিচারের স্বার্থে আসামী/আসামীগণের দোষ স্বীকার বিবেচনায় লইয়া মামলাটি হইতে অব্যাহতি প্রদান অথবা আদালত ন্যায়সঙ্গত ও উপযুক্ত মনে করেন এমন আদেশ প্রদান করিয়া বাধিত করিবেন।
ইতি, তাং-""",
    "জামিনের দরখাস্ত (Bail Petition)": """মোকাম: {court}
বি.এল.এ. (ফৌজদারী) মামলা নং- ______/২০২৬
রাষ্ট্র ..................বাদী
-বনাম-
১। [আসামীর নাম ও প্রতিষ্ঠান] ..................আসামী

বিষয়ঃ জামিনে মুক্তিলাভের জন্য আবেদন।
দরখাস্তকারী আসামীগণের পক্ষে বিনীত নিবেদন এই যে—
১। দরখাস্তকারী আসামীগণ উপরোক্ত মামলার বিষয় অবগত হইয়া স্বেচ্ছায় মাননীয় আদালতে আত্মসমর্পণ করিয়া জামিন প্রার্থনা করিতেছেন।
২। দরখাস্তকারী আসামীগণ বাংলাদেশের নাগরিক, স্থায়ী ঠিকানার বাসিন্দা, সুনামের অধিকারী এবং আইন মেনে চলা ব্যক্তি। তাহাদের পলাতক হওয়ার বা বিচারকার্যে বিঘ্ন ঘটানোর কোনোরূপ সম্ভাবনা নাই।
৩। অত্র মামলাটি বাংলাদেশ শ্রম আইন, ২০০৬ এর কিছু বিধান প্রতিপালন সংক্রান্ত অভিযোগের ভিত্তিতে দায়েরকৃত। অভিযোগকৃত বিষয়সমূহ মূলত প্রশাসনিক ও নিয়ন্ত্রক (Regulatory) প্রকৃতির এবং উহা কোনো জঘন্য, নৈতিক স্খলনমূলক বা রাষ্ট্রবিরোধী অপরাধ নহে এবং মামলার বাদী কর্তৃক যে ধারায় মামলা দায়ের করা হইয়াছে তা জামিনযোগ্য অপরাধ।
৪। দরখাস্তকারী আসামীগণ শ্রম আইন, ২০০৬ এবং শ্রম বিধিমালা, ২০১৫ এর বিধানসমূহ যথাযথভাবে প্রতিপালনের ব্যাপারে আন্তরিক ও প্রতিশ্রুতিবদ্ধ।
৫। দরখাস্তকারী আসামীগণ তদন্ত ও বিচার কার্যক্রমে সর্বাত্মক সহযোগিতা করিবেন এবং মাননীয় আদালতের প্রত্যেকটি নির্দেশ যথাযথভাবে পালন করিবেন।
৬। দরখাস্তকারী আসামীগণ জামিনে মুক্ত থাকিলে সাক্ষ্য-প্রমাণ নষ্ট করিবেন না, কোনো সাক্ষীকে প্রভাবিত করিবেন না এবং বিচারকার্যে কোনো প্রকার প্রতিবন্ধকতা সৃষ্টি করিবেন না।
৭। ন্যায়বিচারের স্বার্থে এবং মামলার সার্বিক পরিস্থিতি বিবেচনায় দরখাস্তকারী আসামীগণ জামিন লাভের যোগ্য।
৮। অন্যথায় দরখাস্তকারী আসামীগণ অপূরণীয় ক্ষতি ও হয়রানির শিকার হইবেন।
৯। অন্যান্য বক্তব্য শুনানীকালে উপস্থাপন করা হইবে।

অতএব, উপরোক্ত বিষয় ও কারণসমূহ বিবেচনা করিয়া ন্যায়বিচারের স্বার্থে দরখাস্তকারী আসামীগণকে জামিনে মুক্তিলাভের আদেশ প্রদান করিয়া ন্যায় বিচার নিশ্চিত করতে আপনার একান্ত মর্জি হয়।
ইতি, তাং-""",
    "জামিননামা (ফরম নং ৩৯০৬ / ৫৮বি)": """বাংলাদেশ ফরম নং- ৩৯০৬ | হাইকোর্ট ক্রিমিনাল প্রসেস ফরম নং ৫৮বি।
ম্যাজিস্ট্রেট সমক্ষে প্রাথমিক বিচারকালে নিবন্ধপত্র ও জামিননামা।
(সন ১৮৯৮ খৃষ্টাব্দের ৫ আইন, ৫ তফসিলের ৪২ সংখ্যা।) [ফৌজদারী কার্যবিধির ৪৯৬ ও ৪৯৯ ধারা]
(১) সাকিন ও নাম: [আসামীর নাম ও ঠিকানা]
মোকদ্দমার ম্যাজিস্ট্রেট/আদালতের সমক্ষে আনীত হইয়া তাঁহার আদালতে উপস্থিত হইবার জন্য জামিন দিবার প্রয়োজন হওয়ায় আমি এতদ্বারা বদ্ধ লিখিয়া দিতেছি যে, উক্ত অভিযোগের বিচারকালে উক্ত আদালতে প্রতিদিন উপস্থিত হইব, এবং তাহাতে ত্রুটি করিলে আমি বাংলাদেশ সরকারকে ______ টাকা অর্থ দণ্ড দিতে বদ্ধ রহিলাম।
উক্ত আসামীর পক্ষে জামিনদার: [জামিনদারের নাম ও ঠিকানা]
আমি এতদ্বারা প্রকাশ করিতেছি যে, তিনি তাঁহার প্রতিকূলে হওয়া অভিযোগের বিচারকালে প্রতিদিন আদালতে উপস্থিত হইবেন এবং তাহাতে তিনি ত্রুটি করিলে বাংলাদেশ সরকারকে ______ টাকা অর্থ দণ্ড দিতে বদ্ধ হইলাম। তাং-""",
    "নথি উপস্থাপনের (Put-up) আবেদন": """মোকাম: {court}
বি.এল.এ. (______) মামলা নং- ______/২০২৬
..................বাদী -বনাম- ..................আসামী

বিষয়: আসামী পক্ষের জরুরি শুনানির জন্য নথি উপস্থাপনের (Put-up) আবেদন।
মহোদয়,
সবিনয় নিবেদন এই যে, অত্র মামলাটি আগামী ...../...../২০২৬ ইং তারিখে ধার্য আছে। কিন্তু অত্র মামলার ন্যায়বিচারের স্বার্থে এবং অত্র পক্ষের জরুরি প্রয়োজনে সংযুক্ত মূল দরখাস্তটির শুনানি পূর্বনির্ধারিত তারিখের পূর্বেই অদ্য ...../...../২০২৬ ইং তারিখে হওয়া একান্ত আবশ্যক।
এমতাবস্থায়, অত্র মামলার মূল নথিটি সেরেস্তা হইতে অদ্য বিজ্ঞ আদালতে উপস্থাপনপূর্বক সংযুক্ত দরখাস্তটি শুনানির জন্য গ্রহণ করা একান্ত জরুরি।
অতএব, মহোদয়ের নিকট বিনীত প্রার্থনা এই যে, ন্যায়বিচারের স্বার্থে অত্র মামলার মূল নথিটি সেরেস্তা হইতে অদ্য বিজ্ঞ আদালতে উপস্থাপনের (Put-up) আদেশ দানে মর্জি হয়।
ইতি, তাং-""",
    "বিবিধ (ক্ষতিপূরণ) মামলার আরজি": """মোকাম: {court}
বি এল এ [বিবিধ (ক্ষতিপূরণ)] মামলা নং- ............ / ২০২৬
বিষয়: বাংলাদেশ শ্রম আইন, ২০০৬-এর ১৬৬ ও ১৬৮ ধারার ক্ষমতা বলে কর্মক্ষেত্রে দুর্ঘটনা ও গুরুতর জখমের কারণে বকেয়া চিকিৎসা ব্যয় পরিশোধ, পরবর্তী চিকিৎসার যাবতীয় খরচ বহন, দুর্ঘটনাজনিত স্থায়ী আংশিক/সম্পূর্ণ অক্ষমতার ক্ষতিপূরণ এবং বাধ্যতামূলক গ্রুপ বীমার অর্থ আদায়ের আবেদন।
অনুচ্ছেদসমূহ: ১। চাকরির বিবরণ ও শ্রমিকের মর্যাদা [ধারা ২(৬৫)], ২। কর্মকালীন দুর্ঘটনা ও বকেয়া চিকিৎসা ব্যয় [ধারা ৮৯(৭) ও বিধি ১৪২], ৩। দুর্ঘটনা গোপন ও আইন লঙ্ঘন [ধারা ৮০], ৪। DIFE আপোষ-মীমাংসা ব্যর্থতা [ধারা ১২৪ক(৫)], ৫। তামাদি সংক্রান্ত ব্যাখ্যা [ধারা ১৫৭(১)], ৬। নালিশের কারণ, ৭। পাওনা ও ক্ষতিপূরণের সুনির্দিষ্ট হিসাব (তফসিল ছক), ৮। প্রার্থনা (Prayer) ও ৯। সত্যপাঠ (Verification)।"""
}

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
        
        elif u.path == "/api/getphoto":
            self.j({"img": get_setting("photo")})

        
        elif u.path == "/api/check_tomorrow":
            cnt = process_tomorrow_cases()
            self.j({"msg": f"আগামীকালের তারিখের জন্য {cnt}টি নতুন অটো-পিটিশন তৈরি ও মেসেজ পাঠানো হয়েছে!"})
        elif u.path == "/api/auto_pets":
            con = db(); r = [dict(x) for x in con.execute("SELECT * FROM auto_petitions ORDER BY id DESC LIMIT 10").fetchall()]; con.close(); self.j(r)

        elif u.path == "/api/otp":
            self.j({"otp": str(random.randint(100000, 999999)), "phone": get_setting("phone")})
        elif u.path == "/download":
            fn = os.path.basename(parse_qs(u.query).get("f", [""])[0]); fp = os.path.join(OUT_DIR, fn)
            if os.path.exists(fp):
                self.send_response(200)
                self.send_header("Content-Type", "application/zip" if fn.endswith(".zip") else "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                self.send_header("Content-Disposition", f'attachment; filename="{fn}"')
                self.end_headers(); self.wfile.write(open(fp, "rb").read())
        elif u.path == "/api/all":
            con = db(); c = [dict(r) for r in con.execute("SELECT * FROM companies").fetchall()]; k = [dict(r) for r in con.execute("SELECT * FROM cases ORDER BY next_date").fetchall()]; con.close(); self.j({"c": c, "k": k})
        elif u.path == "/api/e":
            cid = parse_qs(u.query).get("cid", [""])[0]; con = db(); r = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (cid,)).fetchall()]; con.close(); self.j(r)
    def do_POST(self):
        if self.path == "/api/unlock":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"ok": get_setting("password") == d.get("p")})
        elif self.path == "/api/pass":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            if d.get("p") and not d.get("otp_reset"):
                if get_setting("password") != d.get("old_p"):
                    con.close(); return self.j({"ok": 0})
            if d.get("p"): con.execute("UPDATE settings SET v=? WHERE k='password'", (d["p"],))
            if d.get("phone"): con.execute("UPDATE settings SET v=? WHERE k='phone'", (d["phone"],))
            con.commit(); con.close(); self.j({"ok": 1})
        
        elif self.path == "/api/photo":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("UPDATE settings SET v=? WHERE k='photo'", (d.get("img",""),)); con.commit(); con.close(); self.j({"ok": 1})

        
        elif self.path == "/api/settg":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            con.execute("UPDATE settings SET v=? WHERE k='tg_token'", (clean(d.get("t")),))
            con.execute("UPDATE settings SET v=? WHERE k='tg_chat'", (clean(d.get("c")),))
            con.commit(); con.close(); self.j({"ok": 1})

        elif self.path == "/api/setkey":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            if d.get("k"): con.execute("UPDATE settings SET v=? WHERE k='gemini_key'", (clean(d["k"]),))
            if d.get("g"): con.execute("UPDATE settings SET v=? WHERE k='groq_key'", (clean(d["g"]),))
            if d.get("o"): con.execute("UPDATE settings SET v=? WHERE k='or_key'", (clean(d["o"]),))
            con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/del":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if d["tbl"] in ("companies", "employees", "cases"):
                con = db(); con.execute(f"DELETE FROM {d['tbl']} WHERE id=?", (d["id"],)); con.commit(); con.close()
            self.j({"ok": 1})
        elif self.path == "/api/ai":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            base_tpl = COURT_TEMPLATES.get(d['type'], "")
            cn = f"\nনমুনা ফরম্যাট:\n{d['custom']}\n" if d.get("custom") else (f"\nঅবশ্যই নিচের নির্ধারিত আদালতের ফরমেট ও ভাষাশৈলী হুবহু অনুসরণ করবে:\n{base_tpl}\n" if base_tpl else "")
            self.j({"text": ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬, শ্রম বিধিমালা ২০১৫, CPC ও CrPC অনুযায়ী নির্ভুল বাংলায় তৈরি করো।\nধরন: {d['type']}\nআদালত: {d['court']}\nবিবরণ: {d['facts']}{cn}")})
        elif self.path == "/api/refine":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"text": ask_ai(f"নির্দেশনা অনুযায়ী সংশোধন করো:\n{d['inst']}\n\nড্রাফট:\n{d['current']}")})
        elif self.path == "/api/docx":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"file": make_docx("", d["text"], d.get("prefix", "Draft"))})
        
        elif self.path == "/api/convert":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            fn_up, raw = mp["file"]
            target = mp["target"][1].decode()
            mime = "application/pdf" if fn_up.lower().endswith(".pdf") else "image/jpeg"
            b64 = base64.b64encode(raw).decode("utf-8")
            try:
                if target == "docx":
                    ans = ask_ai("Extract all text, headings, and tables accurately from this document/image in its original language (Bangla/English). Preserve paragraphs and layout cleanly without adding extra commentary.", b64, mime)
                    self.j({"file": make_docx("", ans, "Converted_Word")})
                else:
                    ans = ask_ai("Extract all tabular data or lists from this document/image and return ONLY a valid JSON 2D array (list of rows, where each row is a list of cell strings). Example: [["Name","ID"],["Rahim","101"]]. Do not include markdown formatting.", b64, mime)
                    ans = ans.replace("```json", "").replace("```", "").strip()
                    rows = json.loads(ans)
                    import openpyxl
                    wb = openpyxl.Workbook(); ws = wb.active
                    for r in rows:
                        if isinstance(r, list): ws.append([str(c) for c in r])
                    xname = f"Converted_Excel_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                    wb.save(os.path.join(OUT_DIR, xname))
                    self.j({"file": xname})
            except Exception as e:
                self.j({"error": str(e)})

        elif self.path == "/api/ocr":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            ans = ask_ai("Extract trade license or NID info and return ONLY JSON with keys: name, license, owner, nid, address.", base64.b64encode(mp["file"][1]).decode())
            try: self.j(json.loads(ans.replace("```json", "").replace("```", "").strip()))
            except: self.j({"address": ans})
        elif self.path == "/api/safety_pack":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); c = dict(con.execute("SELECT * FROM companies WHERE id=?", (d["cid"],)).fetchone()); emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (d["cid"],)).fetchall()]; con.close()
            el = "\n".join([f"{i+1}. {e['name']} | আইডি: {e['employee_id']} | পদবি: {e['designation']} | স্বাক্ষর: ________" for i, e in enumerate(emps)])
            txt = f"১. ব্যবস্থাপনা পরিচালকের কমিটি গঠনের নির্দেশপত্র\nপ্রতিষ্ঠান: {c['name']}, ঠিকানা: {c['address']}\nতারিখ: {d['date']}\nমহাব্যবস্থাপক (প্রশাসন) বরাবর নির্দেশ দেওয়া যাইতেছে যে, বাংলাদেশ শ্রম আইন ২০০৬-এর ৯০(ক) ধারা মোতাবেক সেফটি কমিটি গঠন করুন।\n---PAGE_BREAK---\n২. শ্রমিকদের প্রতি প্রতিনিধি মনোনয়নের চাহিদাপত্র ও মনোনয়ন ফরম\nপ্রস্তাবকের নাম ও স্বাক্ষর: ________ | সমর্থকের নাম ও স্বাক্ষর: ________ | প্রার্থীর স্বাক্ষর: ________\n---PAGE_BREAK---\n৩. শ্রমিকদের আলোচনাসভা ও উপস্থিত শ্রমিকদের তালিকা ({c['name']})\n{el}\n---PAGE_BREAK---\n৪. মনোনীত শ্রমিক প্রতিনিধিদের আবেদনপত্র ও ৫. তালিকা প্রকাশের নোটিশ\n---PAGE_BREAK---\n৬. মালিকপক্ষের প্রতিনিধি মনোনয়ন অফিস আদেশ\n---PAGE_BREAK---\n৭. সেফটি কমিটির প্রথম সভার নোটিশ ও কার্যবিবরণী (তারিখ: {d['mdate']})\nতফসিল-৪ [বিধি ৮৫ দ্রষ্টব্য]: সেফটি কমিটির দায়িত্ব ও কর্তব্যসমূহ (দুর্ঘটনা প্রতিরোধ, অগ্নিনির্বাপণ মহড়া, প্রাথমিক চিকিৎসা ও পরিদর্শন) যথাযথভাবে পালনের সিদ্ধান্ত গৃহীত হয়।\n---PAGE_BREAK---\n৮. বরাবর, উপ-মহাপরিদর্শক, কলকারখানা ও প্রতিষ্ঠান পরিদর্শন অধিদপ্তর।\nবিষয়: {c['name']} এর সেফটি কমিটি গঠন ও প্রথম সভার কার্যবিবরণী প্রেরণ প্রসঙ্গে (সংযুক্তি ১-৮ সহ)।"
            self.j({"file": make_docx("সেফটি কমিটি গঠন প্যাকেজ (৮টি সংযুক্তি ও তফসিল-৪ সহ)", txt, "Safety_Committee")})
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
                        pl = f"মোকাম: {court}\nবি এল এ ফৌজদারী মামলা নং- ______/২০২৬\nধারা: শ্রম আইন ২০০৬ এর ২৮৯, ৩০৩(ঙ), ৩০৭ ও ৩১০ ধারা\n\nবাদী: {inspector}\nবনাম\nবিবাদী: {clean(r[0])}, ঠিকানা: {clean(r[1]) if len(r)>1 else ''}\n\nলঙ্ঘনের বিবরণ: ফরম-৬ (আইডি কার্ড), ফরম-৭ (সার্ভিস বুক), ফরম-৩৮ (মজুরি স্লিপ) ও লাইসেন্স সংক্রান্ত লঙ্ঘন।"
                        df = make_docx("ফৌজদারী মামলার আরজি", pl, f"Case_{i}")
                        zf.write(os.path.join(OUT_DIR, df), arcname=f"{i}_{clean(r[0])[:15]}.docx")
                self.j({"file": zn})
            except Exception as e: self.j({"error": str(e)})
        elif self.path == "/api/registers":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            cid = mp["cid"][1].decode(); hol = mp["holiday"][1].decode(); tm = mp["time"][1].decode()
            zbytes = mp["zip"][1] if "zip" in mp else None
            con = db(); c = dict(con.execute("SELECT * FROM companies WHERE id=?", (cid,)).fetchone()); emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (cid,)).fetchall()]; con.close()
            cards = "\n".join([f"[IMG:{e['employee_id']}]\nনাম: {e['name']} | আইডি: {e['employee_id']} | পদবি: {e['designation']} | বিভাগ: {e['department']} | যোগদান: {e['joining_date']} | মজুরি: {e.get('salary','')}\n----------------------------------------" for e in emps])
            txt = f"প্রতিষ্ঠান: {c['name']}\nঠিকানা: {c['address']}\nসাপ্তাহিক বন্ধ: {hol} | কর্মঘণ্টা ও লাঞ্চ: {tm}\n\n১. ফরম-৬ (ছবিসহ আইডি কার্ড), ফরম-৭ (সার্ভিস বুক) ও নিয়োগপত্র\n২. ফরম-৩৭ (কর্মঘণ্টা ও ছুটির নোটিশ) এবং ফরম-৮০ ও ৮১ (বার্ষিক রিটার্ন)\n৩. শ্রমিক ও মজুরি রেজিস্টার:\n\n{cards}"
            self.j({"file": make_docx("শ্রমিক আইডি কার্ড, নিয়োগপত্র ও রেজিস্টার প্যাক", txt, "Compliance_Pack", zbytes)})
        elif self.path == "/api/policy":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            self.j({"text": ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬ ও বিধিমালা ২০১৫ অনুযায়ী '{d['comp']}' এর জন্য মহাপরিদর্শক কর্তৃক অনুমোদনের উপযোগী পূর্ণাঙ্গ কোম্পানি পলিসি (সূচীপত্র, কাজের সময়, বেতন কাঠামো, ছুটি, শৃঙ্খলা ও পরিশিষ্ট ফর্মসমূহসহ) তৈরি করো। শর্ত: {d['extra']}")})
        elif self.path == "/api/c":

            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("INSERT INTO companies(name,address,trade_license,owner_name,owner_nid,created_at) VALUES(?,?,?,?,?,?)", (clean(d["n"]), clean(d["a"]), clean(d["t"]), clean(d["o"]), clean(d["nid"]), datetime.now().isoformat())); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/k":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("INSERT INTO cases(case_no,court,parties,next_date,purpose) VALUES(?,?,?,?,?)", (clean(d["n"]), clean(d["c"]), clean(d["p"]), clean(d["d"]), clean(d.get("pur", "")))); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/up_cases":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"]))); fn_up, raw = mp["file"]
            try:
                if fn_up.lower().endswith(".csv"): rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
                else:
                    import openpyxl; wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True); rows = list(wb.active.iter_rows(values_only=True))
                con = db(); cnt = 0
                for r in rows[1:]:
                    if not r or not r[0]: continue
                    con.execute("INSERT INTO cases(case_no,court,parties,next_date,purpose) VALUES(?,?,?,?,?)", (clean(r[0]), clean(r[1]) if len(r)>1 else "", clean(r[2]) if len(r)>2 else "", clean(r[3]) if len(r)>3 else "", clean(r[4]) if len(r)>4 else "")); cnt += 1
                con.commit(); con.close(); self.j({"m": f"{cnt}টি মামলা ইমপোর্ট হয়েছে!"})
            except Exception as e: self.j({"m": str(e)})
        elif self.path == "/api/up":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"]))); cid = mp["cid"][1].decode(); fn_up, raw = mp["file"]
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
    import threading; threading.Thread(target=bg_scheduler, daemon=True).start()
    port = int(os.environ.get("PORT", 8510))
    print(f"Running v2.0 on port {port}")
    HTTPServer(("0.0.0.0", port), H).serve_forever()
