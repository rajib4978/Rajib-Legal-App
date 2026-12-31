import sqlite3, csv, json, io, os, urllib.request, base64, zipfile, random, email, email.policy, time, threading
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
    for k, v in [("password","1234"),("phone","01700000000"),("gemini_key",""),("groq_key",""),("or_key",""),("photo",""),("tg_token",""),("tg_chat",""),("auto_msg_on","1"),("auto_msg_hour","17")]:
        con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES(?,?)", (k, v))
    con.execute("CREATE TABLE IF NOT EXISTS companies(id INTEGER PRIMARY KEY, name TEXT NOT NULL, address TEXT, trade_license TEXT, owner_name TEXT, owner_nid TEXT, created_at TEXT NOT NULL)")
    con.execute("CREATE TABLE IF NOT EXISTS employees(id INTEGER PRIMARY KEY, company_id INTEGER NOT NULL, name TEXT, designation TEXT, employee_id TEXT, department TEXT, joining_date TEXT, salary TEXT)")
    con.execute("CREATE TABLE IF NOT EXISTS cases(id INTEGER PRIMARY KEY, case_no TEXT, court TEXT, plaintiff TEXT, defendant TEXT, prev_date TEXT, next_date TEXT, phone TEXT, purpose TEXT)")
    for col in ["plaintiff", "defendant", "prev_date", "phone"]:
        try: con.execute(f"ALTER TABLE cases ADD COLUMN {col} TEXT")
        except: pass
    con.execute("CREATE TABLE IF NOT EXISTS auto_petitions(id INTEGER PRIMARY KEY, case_no TEXT, next_date TEXT, draft TEXT, created_at TEXT)")
    con.commit()
    return con

def get_setting(k):
    con = db(); r = con.execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone(); con.close()
    return r["v"] if r else ""

def clean(s): return str(s or "").strip()
def bd_now(): return datetime.utcnow() + timedelta(hours=6)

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
    errs = []
    if gem_key:
        try:
            u = "https://googleapis.com" + f"/v1beta/models/gemini-2.5-flash:generateContent?key={gem_key}"
            parts = [{"text": prompt}]
            if image_b64: parts.append({"inline_data": {"mime_type": mime_type, "data": image_b64}})
            req = urllib.request.Request(u, data=json.dumps({"contents": [{"parts": parts}]}).encode("utf-8"), headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=90) as resp:
                return json.loads(resp.read().decode("utf-8"))["candidates"][0]["content"]["parts"][0]["text"]
        except Exception as e: errs.append(str(e))
    if groq_key and not image_b64:
        try:
            u = "https://groq.com" + "/openai/v1/chat/completions"
            req = urllib.request.Request(u, data=json.dumps({"model": "llama-3.3-70b-versatile", "messages": [{"role": "user", "content": prompt}]}).encode("utf-8"), headers={"Content-Type": "application/json", "Authorization": f"Bearer {groq_key}"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                return json.loads(resp.read().decode("utf-8"))["choices"][0]["message"]["content"]
        except Exception as e: errs.append(str(e))
    if or_key and not image_b64:
        try:
            u = "https://openrouter.ai" + "/api/v1/chat/completions"
            req = urllib.request.Request(u, data=json.dumps({"model": "openrouter/free", "messages": [{"role": "user", "content": prompt}]}).encode("utf-8"), headers={"Content-Type": "application/json", "Authorization": f"Bearer {or_key}"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                return json.loads(resp.read().decode("utf-8"))["choices"][0]["message"]["content"]
        except Exception as e: errs.append(str(e))
    if not image_b64:
        try:
            u = "http://127.0.0.1:11434" + "/api/generate"
            req = urllib.request.Request(u, data=json.dumps({"model": "qwen2.5:7b", "prompt": prompt, "stream": False}).encode("utf-8"), headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=120) as resp:
                return json.loads(resp.read().decode("utf-8")).get("response", "")
        except Exception as e: errs.append(str(e))
    return "দয়া করে ৮ নম্বর ট্যাবে গিয়ে আপনার ফ্রি API Key যুক্ত করুন।"

def make_docx(title, content, prefix="Doc", img_zip_bytes=None):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(1.2); sec.left_margin = Inches(1.2); sec.right_margin = Inches(1.0); sec.bottom_margin = Inches(1.0)
    if title:
        h = doc.add_paragraph(title); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in h.runs: r.bold = True; r.font.name = "Nikosh"; r.font.size = Pt(14)
    img_map = {}
    if img_zip_bytes:
        try:
            with zipfile.ZipFile(io.BytesIO(img_zip_bytes)) as zf:
                for n in zf.namelist():
                    b = os.path.splitext(os.path.basename(n))[0].lower()
                    if b: img_map[b] = zf.read(n)
        except: pass
    for line in content.split("\n"):
        if line.strip() == "---PAGE_BREAK---": doc.add_page_break(); continue
        if line.startswith("[IMG:") and line.endswith("]"):
            k = line[5:-1].strip().lower()
            if k in img_map:
                try: doc.add_paragraph().add_run().add_picture(io.BytesIO(img_map[k]), width=Inches(1.1))
                except: pass
            continue
        p = doc.add_paragraph(line)
        for run in p.runs: run.font.name = "Nikosh"; run.font.size = Pt(11.5)
    fname = f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    doc.save(os.path.join(OUT_DIR, fname))
    return fname
COURT_TEMPLATES = {
    "দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত": "মোকাম: {court}\nবি.এল.এ. (ফৌজদারী) মামলা নং- ______/২০২৬\nরাষ্ট্র ..................বাদী\n-বনাম-\n১। [আসামীর নাম ও পদবি] ..................আসামীগণ\n\nবিষয়ঃ দোষ স্বীকারপূর্বক মামলা হতে অব্যাহতির আবেদন।\n১। মামলাটি পরিদর্শন প্রতিবেদনের ভিত্তিতে দায়ের করা হয়েছে।\n২। পরিদর্শন প্রতিবেদনের সকল পর্যবেক্ষণ (Findings) প্রতিপালন ও সংশোধন করা হয়েছে।\n৩। অনিচ্ছাকৃত ত্রুটির জন্য নিঃশর্ত দোষ স্বীকার ও ভবিষ্যতে ব্যত্যয় না ঘটার অঙ্গীকার।\n৪। মামলা হতে অব্যাহতি বা ন্যায়সঙ্গত আদেশের প্রার্থনা।\nইতি, তাং-",
    "জামিনের দরখাস্ত (Bail Petition)": "মোকাম: {court}\nবি.এল.এ. (ফৌজদারী) মামলা নং- ______/২০২৬\nরাষ্ট্র ..................বাদী\n-বনাম-\n১। [আসামীর নাম ও প্রতিষ্ঠান] ..................আসামী\n\nবিষয়ঃ জামিনে মুক্তিলাভের জন্য আবেদন।\n১-৯ অনুচ্ছেদ: স্বেচ্ছায় আত্মসমর্পণ, স্থায়ী বাসিন্দা, অপরাধটি জামিনযোগ্য ও প্রশাসনিক প্রকৃতির, সাক্ষ্য-প্রমাণ নষ্ট না করার অঙ্গীকার ও জামিনে মুক্তির প্রার্থনা।\nইতি, তাং-",
    "জামিননামা (ফরম নং ৩৯০৬ / ৫৮বি)": "বাংলাদেশ ফরম নং- ৩৯০৬ | হাইকোর্ট ক্রিমিনাল প্রসেস ফরম নং ৫৮বি [ফৌজদারী কার্যবিধির ৪৯৬ ও ৪৯৯ ধারা]\nম্যাজিস্ট্রেট সমক্ষে প্রাথমিক বিচারকালে নিবন্ধপত্র ও জামিননামা। আসামী ও জামিনদারের অঙ্গীকারনামা এবং মুচলেকার টাকার পরিমাণ ও তারিখ।",
    "নথি উপস্থাপনের (Put-up) আবেদন": "মোকাম: {court}\nবি.এল.এ. (______) মামলা নং- ______/২০২৬\n..................বাদী -বনাম- ..................আসামী\nবিষয়: আসামী পক্ষের জরুরি শুনানির জন্য নথি উপস্থাপনের (Put-up) আবেদন। মূল নথিটি সেরেস্তা হইতে অদ্য বিজ্ঞ আদালতে উপস্থাপনপূর্বক সংযুক্ত দরখাস্তটি শুনানির জন্য গ্রহণের প্রার্থনা। ইতি, তাং-",
    "বিবিধ (ক্ষতিপূরণ) মামলার আরজি": "মোকাম: {court}\nবি এল এ [বিবিধ (ক্ষতিপূরণ)] মামলা নং- ............ / ২০২৬\nধারা: বাংলাদেশ শ্রম আইন, ২০০৬-এর ১৬৬, ১৬৮, ৮৯(৭), ১৫০, ১৫১, ৯৯ ও ১৫৪ ধারা এবং বিধি ১৪২।\nঅনুচ্ছেদসমূহ: ১। চাকরির বিবরণ ও শ্রমিকের মর্যাদা, ২। কর্মকালীন দুর্ঘটনা ও চিকিৎসা ব্যয়, ৩। দুর্ঘটনা গোপন [ধারা ৮০], ৪। DIFE আপোষ ব্যর্থতা [ধারা ১২৪ক(৫)], ৫। তামাদি [ধারা ১৫৭(১)], ৬। নালিশের কারণ, ৭। পাওনা ও ক্ষতিপূরণের সুনির্দিষ্ট হিসাব (তফসিল ছক), ৮। প্রার্থনা ও ৯। সত্যপাঠ।"
}

def send_telegram(text):
    tok = get_setting("tg_token"); cid = get_setting("tg_chat")
    if not tok or not cid: return
    try:
        u = "https://telegram.org" + f"{tok}/sendMessage"
        urllib.request.urlopen(urllib.request.Request(u, data=json.dumps({"chat_id": cid, "text": text[:4000]}).encode("utf-8"), headers={"Content-Type": "application/json"}), timeout=15)
    except: pass

def process_tomorrow_cases():
    tmr = (bd_now() + timedelta(days=1)).strftime("%Y-%m-%d")
    con = db(); rows = con.execute("SELECT * FROM cases WHERE next_date=?", (tmr,)).fetchall(); created = 0
    for r in rows:
        if not con.execute("SELECT id FROM auto_petitions WHERE case_no=? AND next_date=?", (r["case_no"], tmr)).fetchone():
            draft = ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬, CPC ও CrPC অনুযায়ী আগামীকাল ({tmr}) ধার্য তারিখের জন্য পূর্ণাঙ্গ দরখাস্ত তৈরি করো। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না।\nমামলা নং: {r['case_no']}\nআদালত: {r['court']}\nপক্ষগণ: {r['parties']}\nধার্য বিষয়: {r['purpose']}")
            con.execute("INSERT INTO auto_petitions(case_no,next_date,draft,created_at) VALUES(?,?,?,?)", (r["case_no"], tmr, draft, datetime.now().isoformat()))
            send_telegram(f"রিমাইন্ডার (এডভোকেট রাজীব মোল্ল্যা): আগামীকাল ({tmr}) মামলা নং {r['case_no']} ({r['court']}) এর তারিখ। স্বয়ংক্রিয় দরখাস্ত:\n\n{draft}")
            created += 1
    con.commit(); con.close()
    return created

def bg_scheduler():
    while True:
        try:
            if get_setting("auto_msg_on") == "1" and bd_now().hour == int(get_setting("auto_msg_hour") or 17):
                process_tomorrow_cases()
        except: pass
        time.sleep(1800)

HTML = """<!DOCTYPE html>
<html lang="bn">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>এডভোকেট রাজীব মোল্ল্যা | AI Legal & Compliance System</title>
<style>
body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;background:#f1f5f9;margin:0;color:#0f172a}
.top{background:linear-gradient(135deg,#0f172a 0%,#1e3a8a 55%,#7c2d12 100%);color:#fff;padding:22px 28px;display:flex;justify-content:space-between;align-items:center;border-bottom:4px solid #f59e0b}
.box{max-width:1200px;margin:18px auto;background:#fff;padding:22px;border-radius:10px;box-shadow:0 2px 12px rgba(0,0,0,.08)}
.tabs{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:18px;border-bottom:2px solid #e2e8f0;padding-bottom:10px}
.tab{padding:9px 13px;border:none;border-radius:6px;background:#e2e8f0;cursor:pointer;font-weight:bold;font-size:13px}
.tab.active{background:#14233b;color:#fff}
.sec{display:none}.sec.active{display:block}
input,select,textarea{padding:9px;border:1px solid #cbd5e1;border-radius:6px;width:100%;margin-bottom:10px;box-sizing:border-box;font-size:14px;font-family:inherit}
textarea{min-height:100px;resize:vertical}
button.save{background:#14233b;color:#fff;border:none;padding:9px 16px;border-radius:6px;cursor:pointer;font-weight:bold;font-size:13.5px;margin-right:5px;margin-bottom:5px}
button.green{background:#15803d}button.purple{background:#6d28d9}button.red{background:#b91c1c;padding:5px 10px;font-size:12px}
table{width:100%;border-collapse:collapse;margin-top:12px}th,td{border:1px solid #cbd5e1;padding:8px;text-align:left;font-size:13.5px}th{background:#f8fafc}
#lockScreen{position:fixed;inset:0;background:#14233b;color:#fff;display:flex;align-items:center;justify-content:center;z-index:9999}
.lockCard{background:#fff;color:#0f172a;padding:28px;border-radius:12px;width:350px;text-align:center}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}.grid3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:12px}
@media(max-width:768px){.grid2,.grid3{grid-template-columns:1fr}}
.card{background:#f8fafc;border:1px solid #e2e8f0;padding:15px;border-radius:8px;margin-bottom:14px}
.alertBox{background:#fef2f2;border:1px solid #fecaca;color:#991b1b;padding:12px;border-radius:8px;margin-bottom:14px;display:none}
</style>
</head>
<body>
<div id="lockScreen"><div class="lockCard"><img id="lockPhoto" style="width:84px;height:84px;border-radius:50%;object-fit:cover;display:none;margin:0 auto 10px;border:3px solid #14233b"><h2 style="margin-top:0;color:#14233b">এডভোকেট রাজীব মোল্ল্যা</h2><p style="font-size:13px;color:#475569">পাসওয়ার্ড বা ফিঙ্গারপ্রিন্ট দিয়ে প্রবেশ করুন</p><input type="password" id="pinInput" placeholder="পাসওয়ার্ড (ডিফল্ট: 1234)" onkeypress="if(event.key==='Enter')unlock()"><button class="save" style="width:100%" onclick="unlock()">পাসওয়ার্ড দিয়ে আনলক</button><button class="save green" style="width:100%;margin-top:6px" onclick="bioUnlock()">ফিঙ্গারপ্রিন্ট / Touch ID আনলক</button><p style="font-size:12px;margin-top:10px"><a href="#" onclick="sendOtp()">পাসওয়ার্ড ভুলে গেছেন? মোবাইল OTP নিন</a></p></div></div>
<div class="top"><div style="display:flex;align-items:center;gap:12px"><img id="topPhoto" style="width:48px;height:48px;border-radius:50%;object-fit:cover;display:none;border:2px solid #fff"><div><h1 style="margin:0;font-size:26px;color:#fde047;letter-spacing:0.5px;text-shadow:1px 1px 2px rgba(0,0,0,.4)">এডভোকেট রাজীব মোল্ল্যা (ADVOCATE RAJIB MOLLA)</h1><div style="color:#e0f2fe;font-size:15.5px;font-weight:600;margin-top:4px">শ্রম আইন, আদালত ও কর্পোরেট কমপ্লায়েন্স অটোমেশন সিস্টেম</div></div></div><button class="save" style="background:#334155" onclick="location.reload()">লক</button></div>
<div class="box">
  <div id="reminderBanner" class="alertBox"></div>
  <div class="tabs">
    <button class="tab active" onclick="show('ai_draft',this)">১. AI ড্রাফটিং, ক্যালকুলেটর ও কনভার্টার</button>
    <button class="tab" onclick="show('k',this)">২. কোর্ট ডায়েরি ও অটো-দরখাস্ত</button>
    <button class="tab" onclick="show('safety_tab',this)">৩. সেফটি কমিটি (৮ ডকুমেন্ট)</button>
    <button class="tab" onclick="show('dife_bulk',this)">৪. DIFE বাল্ক আরজি</button>
    <button class="tab" onclick="show('compliance_tab',this)">৫. আইডি কার্ড, রেজিস্টার ও LIMA</button>
    <button class="tab" onclick="show('c',this)">৬. কোম্পানি, OCR ও ফটো এডিটর</button>
    <button class="tab" onclick="show('e',this)">৭. শ্রমিক এক্সেল</button>
    <button class="tab" onclick="show('sec_set',this)">৮. সেটিংস ও সিকিউরিটি</button>
  </div>
  <div id="ai_draft" class="sec active">
    <div class="card" style="background:#eff6ff;border-color:#bfdbfe">
      <h4>বয়স ও চাকরির মেয়াদ ক্যালকুলেটর (শ্রম আইন যাচাইসহ)</h4>
      <div class="grid3">
        <div><label><b>জন্মতারিখ / যোগদানের তারিখ:</b></label><input type="date" id="calcStart"></div>
        <div><label><b>হিসাবের তারিখ (ডিফল্ট: আজ):</b></label><input type="date" id="calcEnd"></div>
        <div style="display:flex;align-items:end"><button class="save" style="width:100%" onclick="calcAge()">হিসাব করুন</button></div>
      </div>
      <div id="calcRes" style="font-weight:bold;color:#1e3a8a;margin-top:6px;font-size:14px"></div>
    </div>
    <h3>আইনি ড্রাফটিং, শুনানি, জবানবন্দি, জেরা ও ধারা অনুসন্ধান</h3>
    <div class="grid2">
      <div><label><b>কাজের ধরন:</b></label>
        <select id="docType">
          <option value="ঘটনার আইনি বিশ্লেষণ (ধারা, উপধারা, বিধি ও নজির)">ঘটনা অনুযায়ী শ্রম আইনের ধারা, উপধারা, বিধি ও নজির বের করুন</option>
          <option value="শুনানি, সাক্ষীর জবানবন্দি (Examination-in-Chief) ও জেরার প্রশ্নমালা (Cross-Examination)">শুনানি, জবানবন্দি ও প্রতিপক্ষকে জেরার প্রশ্নমালা তৈরি করুন</option>
          <option value="উকিল নোটিশ (Legal Notice)">উকিল নোটিশ (Legal Notice)</option>
          <option value="কলকারখানা অধিদপ্তরে অভিযোগপত্র">DIFE অভিযোগপত্র</option>
          <option value="শ্রম আদালতের মামলার আরজি (Plaint)">শ্রম আদালতে মামলার আরজি (Plaint)</option>
          <option value="বিবিধ (ক্ষতিপূরণ) মামলার আরজি">বিবিধ (ক্ষতিপূরণ) মামলার পূর্ণাঙ্গ আরজি (তফসিল ছকসহ)</option>
          <option value="কোম্পানির পক্ষে লিখিত জবাব (Written Statement)">লিখিত জবাব (Written Statement)</option>
<option value="জামিনের দরখাস্ত (Bail Petition)">জামিনের দরখাস্ত (Bail Petition)</option>
          <option value="জামিননামা (ফরম নং ৩৯০৬ / ৫৮বি)">জামিননামা (ফরম নং- ৩৯০৬)</option>
          <option value="দোষ স্বীকারপূর্বক অব্যাহতির দরখাস্ত">দোষ স্বীকারপূর্বক অব্যাহতির আবেদন</option>
          <option value="নথি উপস্থাপনের (Put-up) আবেদন">নথি উপস্থাপনের (Put-up) আবেদন</option>
          <option value="সময়ের আবেদন / হাজিরার দরখাস্ত">সময়ের আবেদন / হাজিরার দরখাস্ত</option>
        </select>
      </div>
      <div><label><b>আদালত / কর্তৃপক্ষ:</b></label><input id="courtName" placeholder="আদালতের নাম"></div>
    </div>
    <label><b>ঘটনার বিবরণ বা মামলার তথ্য:</b></label><textarea id="facts"></textarea>
    <label><b>ঐচ্ছিক: নিজস্ব নমুনা ফরম্যাট:</b></label><textarea id="customFormat" style="min-height:55px"></textarea>
    <label><b>ঐচ্ছিক: প্রমাণপত্র বা নথি যুক্ত করুন (ছবি, PDF, Microsoft Word .docx বা Excel .xlsx):</b></label>
    <input type="file" id="aiAttach" accept="image/*,.pdf,.docx,.xlsx,.csv">
    <button class="save" id="genBtn" onclick="generateAI()">AI দিয়ে তৈরি করুন</button>
    <button class="save green" onclick="downloadWord('aiOutput', 'Legal_Draft')">Word (.docx) ডাউনলোড</button>
    <textarea id="aiOutput" style="min-height:220px;background:#f8fafc;margin-top:12px"></textarea>
    <div style="display:flex;gap:8px"><input id="refineInst" placeholder="সংশোধন নির্দেশনা..."><button class="save" onclick="refineAI()">সংশোধন</button><button class="save purple" onclick="transAI('English')">To English</button><button class="save green" onclick="transAI('Bangla')">বাংলায় অনুবাদ</button></div>
    <div class="card" style="background:#fefce8;border-color:#fde047;margin-top:14px">
      <h4>স্মার্ট ফাইল কনভার্টার (ছবি বা PDF থেকে Word ও Excel)</h4>
      <div class="grid2">
        <div><input type="file" id="convFile" accept="image/*,.pdf"></div>
        <div><select id="convTarget"><option value="docx">Microsoft Word (.docx)</option><option value="xlsx">Microsoft Excel (.xlsx)</option></select></div>
      </div>
      <button class="save purple" id="convBtn" onclick="convertDoc()">রূপান্তর ও ডাউনলোড করুন</button>
    </div>
  </div>
  <div id="k" class="sec">
    <div class="card" style="background:#eff6ff;border-color:#93c5fd">
      <h4>আগামীকালের মামলার স্বয়ংক্রিয় পিটিশনসমূহ</h4>
      <button class="save green" onclick="runAutoCheck()">এখনই চেক ও তৈরি করুন</button>
      <div id="autoPetList" style="margin-top:8px"></div>
    </div>
    <div class="card"><input type="file" id="case_file" accept=".xlsx,.csv"><button class="save purple" onclick="upCases()">মামলার Excel ইমপোর্ট</button></div>
    <div class="card"><div class="grid2"><div><input id="kn" placeholder="মামলা নম্বর *"></div><div><input id="kc" placeholder="আদালত"></div><div><input id="kp" placeholder="পক্ষগণ"></div><div><input id="kd" type="date"></div></div><input id="kpur" placeholder="ধার্য বিষয়"><button class="save" onclick="addK()">মামলা সংরক্ষণ</button></div>
    <table><thead><tr><th>মামলা নং</th><th>আদালত</th><th>পক্ষগণ</th><th>তারিখ</th><th>বিষয়</th><th>অ্যাকশন</th></tr></thead><tbody id="kl"></tbody></table>
  </div>
  <div id="safety_tab" class="sec">
    <h3>পূর্ণাঙ্গ ৮টি ডকুমেন্ট ও তফসিল-৪ সহ সেফটি কমিটি প্যাক</h3>
    <div class="grid3"><div><select id="sc_company"></select></div><div><input type="date" id="sc_date"></div><div><input type="date" id="sc_meeting_date"></div></div>
    <button class="save green" onclick="genSafetyPack()">Word (.docx) ডাউনলোড</button>
  </div>
  <div id="dife_bulk" class="sec">
    <h3>DIFE বাল্ক মামলার আরজি</h3>
    <div class="grid2"><div><input id="dife_court" value="মাননীয় ২য় শ্রম আদালত, ঢাকা"></div><div><input id="dife_inspector" placeholder="শ্রম পরিদর্শক"></div></div>
    <input type="file" id="dife_file" accept=".xlsx,.csv"><button class="save purple" onclick="genDifeBulk()">বাল্ক আরজি (ZIP) ডাউনলোড</button>
  </div>
  <div id="compliance_tab" class="sec">
    <div class="card"><h4>ক) আইডি কার্ড, নিয়োগপত্র ও রেজিস্টার প্যাক</h4><div class="grid3"><div><select id="reg_company"></select></div><div><select id="reg_holiday"><option>শুক্রবার</option><option>শনিবার</option></select></div><div><input id="reg_time" value="সকাল ৮:০০ - বিকাল ৫:০০"></div></div><input type="file" id="photo_zip" accept=".zip"><button class="save green" onclick="genRegisters()">ডাউনলোড (.docx)</button></div>
    <div class="card"><h4>খ) কোম্পানি পলিসি</h4><div class="grid2"><div><input id="pol_comp" placeholder="কোম্পানির নাম"></div><div><input id="pol_extra" placeholder="বিশেষ শর্ত"></div></div><button class="save" id="polBtn" onclick="genPolicy()">পলিসি তৈরি</button><button class="save green" onclick="downloadWord('polOutput', 'HR_Policy')">Word ডাউনলোড</button><textarea id="polOutput" style="min-height:120px;margin-top:8px"></textarea></div>
    <div class="card"><h4>গ) LIMA ডাটা</h4><select id="lima_company" onchange="showLimaData()"></select><textarea id="limaBox" style="min-height:100px" readonly></textarea></div>
  </div>
  <div id="c" class="sec">
    <div class="card" style="background:#f0fdf4;border-color:#86efac">
      <h4>প্রো ফটো ও ডকুমেন্ট এডিটর</h4>
      <div class="grid2"><div><input type="file" id="edFile" accept="image/*" onchange="loadEdImg()"></div><div><input type="file" id="ovFile" accept="image/*" onchange="loadOvImg()"></div></div>
      <div class="grid3"><div>উজ্জ্বলতা:<input type="range" id="brRange" min="50" max="180" value="100" oninput="renderCanvas()"></div><div>স্পষ্টতা:<input type="range" id="ctRange" min="50" max="200" value="100" oninput="renderCanvas()"></div><div><select id="scanMode" onchange="renderCanvas()"><option value="none">রঙিন</option><option value="grayscale(100%) contrast(145%)">সাদাকালো স্ক্যান</option></select></div></div>
      <div class="grid3"><div>সাইজ:<input type="range" id="ovSize" min="30" max="400" value="120" oninput="renderCanvas()"></div><div><input id="edText" placeholder="নতুন লেখা..." oninput="renderCanvas()"></div><div><input type="number" id="edTextSize" value="24" oninput="renderCanvas()"><input type="color" id="edTextColor" value="#000000" oninput="renderCanvas()"></div></div>
      <button class="save" onclick="rotEd(-90)">বামে</button><button class="save" onclick="rotEd(90)">ডানে</button><button class="save purple" onclick="cropPassport()">পাসপোর্ট (300x300)</button><button class="save" style="background:#d97706" onclick="toggleErase()">সাদা ব্রাশ: <span id="erStat">OFF</span></button><button class="save green" onclick="dlEd()">ডাউনলোড</button>
      <canvas id="edCanvas" style="max-width:100%;max-height:380px;border:2px solid #14233b;display:none;background:#fff;margin-top:8px"></canvas>
    </div>
    <div class="card"><input type="file" id="ocr_file" accept="image/*"><button class="save purple" id="ocrBtn" onclick="scanDoc()">ছবি স্ক্যান (OCR)</button></div>
    <div class="grid2"><div><input id="cn" placeholder="কোম্পানির নাম *"></div><div><input id="ct" placeholder="ট্রেড লাইসেন্স"></div><div><input id="co" placeholder="মালিকের নাম"></div><div><input id="cnid" placeholder="NID"></div></div>
    <input id="ca" placeholder="ঠিকানা"><button class="save" onclick="addC()">সংরক্ষণ</button>
    <table><thead><tr><th>ID</th><th>কোম্পানি</th><th>মালিক</th><th>ঠিকানা</th><th>লাইসেন্স</th><th>মুছুন</th></tr></thead><tbody id="cl"></tbody></table>
  </div>
  <div id="e" class="sec"><select id="ec" onchange="loadE()"></select><input type="file" id="ef" accept=".xlsx,.csv"><button class="save" onclick="upE()">Excel ইমপোর্ট</button><table><thead><tr><th>নাম</th><th>পদবি</th><th>আইডি</th><th>বিভাগ</th><th>যোগদান</th><th>মজুরি</th><th>মুছুন</th></tr></thead><tbody id="el"></tbody></table></div>
  <div id="sec_set" class="sec">
    <div class="card"><h4>০. প্রোফাইল ছবি</h4><input type="file" id="profPic" accept="image/*"><button class="save purple" onclick="savePhoto()">ছবি সেট করুন</button></div>
    <div class="card"><h4>১. মাল্টি-এআই Keys</h4><input type="password" id="gemKey" placeholder="Gemini API Key"><input type="password" id="groqKey" placeholder="Groq API Key"><input type="password" id="orKey" placeholder="OpenRouter API Key"><button class="save green" onclick="saveKey()">Keys সংরক্ষণ</button></div>
    <div class="card"><h4>২. বায়োমেট্রিক লক</h4><button class="save purple" onclick="enableBio()">ফিঙ্গারপ্রিন্ট চালু করুন</button></div>
    <div class="card"><h4>৩. পাসওয়ার্ড ও মোবাইল পরিবর্তন</h4><input type="password" id="oldPass" placeholder="পূর্বের পাসওয়ার্ড *"><input type="password" id="newPass" placeholder="নতুন পাসওয়ার্ড"><input id="recPhone" placeholder="মোবাইল নম্বর"><button class="save" onclick="changePass()">আপডেট করুন</button></div>
    <div class="card"><h4>৪. অটো মেসেজ (Telegram)</h4><select id="tgStatus"><option value="1">চালু (ON)</option><option value="0">বন্ধ (OFF)</option></select><select id="tgHour"><option value="17">বিকাল ৫:০০</option><option value="18">সন্ধ্যা ৬:০০</option><option value="19">সন্ধ্যা ৭:০০</option><option value="20">রাত ৮:০০</option><option value="8">সকাল ৮:০০</option></select><input id="tgToken" placeholder="Bot Token"><input id="tgChat" placeholder="Chat ID"><button class="save purple" onclick="saveTg()">সংরক্ষণ করুন</button></div>
  </div>
</div>
<script>

async function verifyNid(){
  const f=document.getElementById("nidVerifyFile").files[0];
  if(!f) return alert("NID কার্ডের ছবি নির্বাচন করুন");
  const btn=document.getElementById("nidVerBtn");
  btn.innerText="ছবিসহ যাচাই হচ্ছে..."; btn.disabled=true;
  const img=new Image();
  const rd=new FileReader();
  rd.onload=e=>{
    img.onload=()=>{
      const cv=document.getElementById("nidFaceCanvas"), ctx=cv.getContext("2d");
      ctx.clearRect(0,0,130,150);
      // Crop standard Bangladesh NID portrait region (left-center)
      ctx.drawImage(img, img.width*0.04, img.height*0.24, img.width*0.26, img.height*0.56, 0, 0, 130, 150);
    };
    img.src=e.target.result;
  };
  rd.readAsDataURL(f);
  const fd=new FormData(); fd.append("file",f);
  const r=await(await fetch("/api/verify_nid",{method:"POST",body:fd})).json();
  document.getElementById("nidCardBox").style.display="block";
  document.getElementById("nidVerText").innerText=r.report;
  btn.innerText="ছবিসহ NID যাচাই করুন"; btn.disabled=false;
}


let mediaRec=null, audioChunks=[], recordedAudioBlob=null, recog=null;
async function toggleAudioRec(){
  const btn=document.getElementById("recAudioBtn");
  if(mediaRec && mediaRec.state==="recording"){ mediaRec.stop(); return; }
  try{
    const stream=await navigator.mediaDevices.getUserMedia({audio:true});
    audioChunks=[]; recordedAudioBlob=null;
    mediaRec=new MediaRecorder(stream);
    mediaRec.ondataavailable=e=>{if(e.data.size>0)audioChunks.push(e.data);};
    mediaRec.onstop=()=>{
      recordedAudioBlob=new Blob(audioChunks,{type:"audio/webm"});
      const ap=document.getElementById("audioPreview");
      ap.src=URL.createObjectURL(recordedAudioBlob); ap.style.display="inline-block";
      btn.innerText="১. ভয়েস রেকর্ড হয়েছে (আবার রেকর্ড করতে চাপুন)"; btn.style.background="#15803d";
      stream.getTracks().forEach(t=>t.stop());
    };
    mediaRec.start();
    btn.innerText="রেকর্ডিং চলছে... থামাতে এখানে ক্লিক করুন"; btn.style.background="#991b1b";
  }catch(e){ alert("মাইক্রোফোন অনুমতি দিন: "+e.message); }
}
function startVoice(lang, btnId){
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if(!SR) return alert("অনুগ্রহ করে Google Chrome ব্যবহার করুন।");
  if(recog){ recog.stop(); recog=null; return; }
  recog = new SR(); recog.lang = lang; recog.continuous = true; recog.interimResults = false;
  const btn = document.getElementById(btnId), oldTxt = btn.innerText;
  btn.innerText = "শুনছি... কথা বলুন (বন্ধ করতে আবার ক্লিক করুন)"; btn.style.background = "#b91c1c";
  recog.onresult = e => { for(let i=e.resultIndex; i<e.results.length; i++){ if(e.results[i].isFinal) facts.value += (facts.value ? " " : "") + e.results[i][0].transcript; } };
  recog.onend = () => { btn.innerText = oldTxt; btn.style.background = ""; recog = null; };
  recog.start();
}

let allCompanies=[], edImg=new Image(), ovImg=new Image(), edAngle=0, isPassport=false, eraseMode=false, ovX=50, ovY=50, txtX=60, txtY=120, dragTarget=null, masks=[];
fetch('/api/getphoto').then(r=>r.json()).then(d=>{if(d.img){lockPhoto.src=topPhoto.src=d.img;lockPhoto.style.display=topPhoto.style.display='block';}});
function savePhoto(){if(!profPic.files.length)return;const rd=new FileReader();rd.onload=async()=>{await fetch('/api/photo',{method:'POST',body:JSON.stringify({img:rd.result})});lockPhoto.src=topPhoto.src=rd.result;lockPhoto.style.display=topPhoto.style.display='block';alert('ছবি যুক্ত হয়েছে!');};rd.readAsDataURL(profPic.files[0]);}
async function unlock(){const r=await(await fetch('/api/unlock',{method:'POST',body:JSON.stringify({p:pinInput.value})})).json();if(r.ok){lockScreen.style.display='none';load();}else alert('ভুল পাসওয়ার্ড!');}
async function enableBio(){
  if(!window.PublicKeyCredential) return alert("এই ব্রাউজারে বায়োমেট্রিক সাপোর্ট নেই।");
  try{
    const ch=new Uint8Array(32); crypto.getRandomValues(ch);
    const cred=await navigator.credentials.create({publicKey:{challenge:ch,rp:{name:"Advocate Rajib Molla"},user:{id:new Uint8Array(16),name:"rajib",displayName:"Advocate Rajib Molla"},pubKeyCredParams:[{type:"public-key",alg:-7},{type:"public-key",alg:-257}],authenticatorSelection:{authenticatorAttachment:"platform",userVerification:"required"},timeout:60000}});
    if(cred){ localStorage.setItem("rajib_bio_id", btoa(String.fromCharCode(...new Uint8Array(cred.rawId)))); alert("আসল ফিঙ্গারপ্রিন্ট / Touch ID লক সফলভাবে নিবন্ধিত হয়েছে!"); }
  }catch(e){ alert("ফিঙ্গারপ্রিন্ট সেটআপ বাতিল হয়েছে: "+e.message); }
}
async function bioUnlock(){
  const rawId=localStorage.getItem("rajib_bio_id");
  if(!rawId) return alert("আগে পাসওয়ার্ড দিয়ে ঢুকে ৮ নম্বর ট্যাব থেকে ফিঙ্গারপ্রিন্ট নিবন্ধন করুন।");
  try{
    const ch=new Uint8Array(32); crypto.getRandomValues(ch);
    const idBytes=Uint8Array.from(atob(rawId),c=>c.charCodeAt(0));
    const assertion=await navigator.credentials.get({publicKey:{challenge:ch,allowCredentials:[{type:"public-key",id:idBytes}],userVerification:"required",timeout:60000}});
    if(assertion){ lockScreen.style.display="none"; load(); }
  }catch(e){ alert("ফিঙ্গারপ্রিন্ট যাচাই ব্যর্থ হয়েছে!"); }
}
async function sendOtp(){const r=await(await fetch('/api/otp')).json();const code=prompt(`OTP লিখুন (${r.phone}) [${r.otp}]:`);if(code===r.otp){const np=prompt('নতুন পাসওয়ার্ড:');if(np){await fetch('/api/pass',{method:'POST',body:JSON.stringify({p:np,otp_reset:1})});alert('সেট হয়েছে!');}}}
async function saveKey(){await fetch('/api/setkey',{method:'POST',body:JSON.stringify({k:gemKey.value,g:groqKey.value,o:orKey.value})});alert('Keys সংরক্ষিত!');}
async function changePass(){if(newPass.value&&!oldPass.value)return alert('পূর্বের পাসওয়ার্ড দিন!');const r=await(await fetch('/api/pass',{method:'POST',body:JSON.stringify({old_p:oldPass.value,p:newPass.value,phone:recPhone.value})})).json();if(r.ok){oldPass.value=newPass.value='';alert('আপডেট হয়েছে!');}else alert('পূর্বের পাসওয়ার্ড ভুল!');}
async function saveTg(){await fetch('/api/settg',{method:'POST',body:JSON.stringify({t:tgToken.value,c:tgChat.value,on:tgStatus.value,hr:tgHour.value})});alert('সংরক্ষিত!');}
function show(id,b){document.querySelectorAll('.sec').forEach(x=>x.classList.remove('active'));document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));document.getElementById(id).classList.add('active');b.classList.add('active');}
function calcAge(){const s=calcStart.value;if(!s)return;const d1=new Date(s),d2=calcEnd.value?new Date(calcEnd.value):new Date();let y=d2.getFullYear()-d1.getFullYear(),m=d2.getMonth()-d1.getMonth(),d=d2.getDate()-d1.getDate();if(d<0){m--;d+=new Date(d2.getFullYear(),d2.getMonth(),0).getDate();}if(m<0){y--;m+=12;}calcRes.innerHTML=`মোট: ${y} বছর, ${m} মাস, ${d} দিন`;}
async function generateAI(){
  const f=document.getElementById("aiAttach")?document.getElementById("aiAttach").files[0]:null;
  if(!facts.value && !f && !recordedAudioBlob) return alert("ঘটনার বিবরণ লিখুন, ভয়েস রেকর্ড করুন অথবা ফাইল যুক্ত করুন।");
  genBtn.innerText="তৈরি হচ্ছে..."; genBtn.disabled=true;
  const fd=new FormData();
  fd.append("type", docType.value); fd.append("court", courtName.value); fd.append("facts", facts.value); fd.append("custom", customFormat.value);
  if(f) fd.append("file", f);
  if(recordedAudioBlob) fd.append("audio", recordedAudioBlob, "voice.webm");
  const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json();
  aiOutput.value=r.text;
  genBtn.innerText="AI দিয়ে তৈরি করুন"; genBtn.disabled=false;
}
async function refineAI(){if(!aiOutput.value||!refineInst.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:refineInst.value})})).json();aiOutput.value=r.text;refineInst.value='';}
async function transAI(lang){if(!aiOutput.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:'Translate accurately into '+lang})})).json();aiOutput.value=r.text;}
async function downloadWord(id,prefix){const text=document.getElementById(id).value;if(!text)return;const r=await(await fetch('/api/docx',{method:'POST',body:JSON.stringify({prefix,text})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function convertDoc(){const f=convFile.files[0];if(!f)return;const fd=new FormData();fd.append('file',f);fd.append('target',convTarget.value);const r=await(await fetch('/api/convert',{method:'POST',body:fd})).json();if(r.file)window.location.href='/download?f='+encodeURIComponent(r.file);else alert(r.error);}
function loadEdImg(){const f=edFile.files[0];if(!f)return;const rd=new FileReader();rd.onload=e=>{edImg.onload=()=>{edAngle=0;isPassport=false;masks=[];initCv();renderCanvas();};edImg.src=e.target.result;};rd.readAsDataURL(f);}
function loadOvImg(){const f=ovFile.files[0];if(!f)return;const rd=new FileReader();rd.onload=e=>{ovImg.onload=()=>renderCanvas();ovImg.src=e.target.result;};rd.readAsDataURL(f);}
function rotEd(d){edAngle=(edAngle+d)%360;renderCanvas();}function cropPassport(){isPassport=!isPassport;renderCanvas();}function toggleErase(){eraseMode=!eraseMode;erStat.innerText=eraseMode?'ON':'OFF';}
function initCv(){const cv=edCanvas;if(cv.dataset.ok)return;cv.dataset.ok="1";const pos=e=>{const r=cv.getBoundingClientRect(),cx=e.touches?e.touches[0].clientX:e.clientX,cy=e.touches?e.touches[0].clientY:e.clientY;return{x:(cx-r.left)*(cv.width/r.width),y:(cy-r.top)*(cv.height/r.height)};};cv.onmousedown=cv.ontouchstart=e=>{const p=pos(e);if(eraseMode){dragTarget="er";masks.push(p);renderCanvas();return;}dragTarget=(ovImg.src&&Math.abs(p.x-ovX)<150&&Math.abs(p.y-ovY)<150)?"ov":"txt";};cv.onmousemove=cv.ontouchmove=e=>{if(!dragTarget)return;e.preventDefault();const p=pos(e);if(dragTarget==="er")masks.push(p);else if(dragTarget==="ov"){ovX=p.x;ovY=p.y;}else{txtX=p.x;txtY=p.y;}renderCanvas();};window.onmouseup=window.ontouchend=()=>dragTarget=null;}
function renderCanvas(){if(!edImg.src)return;const cv=edCanvas,ctx=cv.getContext("2d");cv.style.display="block";const br=brRange.value,ct=ctRange.value,sm=scanMode.value;if(isPassport){cv.width=cv.height=300;const s=Math.min(edImg.width,edImg.height);ctx.filter=`brightness(${br}%) contrast(${ct}%) ${sm==="none"?"":sm}`;ctx.drawImage(edImg,(edImg.width-s)/2,(edImg.height-s)/2,s,s,0,0,300,300);}else{const rad=edAngle*Math.PI/180,sw=Math.abs(edAngle)%180!==0;cv.width=sw?edImg.height:edImg.width;cv.height=sw?edImg.width:edImg.height;ctx.save();ctx.translate(cv.width/2,cv.height/2);ctx.rotate(rad);ctx.filter=`brightness(${br}%) contrast(${ct}%) ${sm==="none"?"":sm}`;ctx.drawImage(edImg,-edImg.width/2,-edImg.height/2);ctx.restore();}ctx.filter="none";ctx.fillStyle="#fff";masks.forEach(m=>{ctx.beginPath();ctx.arc(m.x,m.y,14,0,Math.PI*2);ctx.fill();});if(ovImg.src){const sz=parseInt(ovSize.value);ctx.drawImage(ovImg,ovX-sz/2,ovY-(sz*(ovImg.height/ovImg.width))/2,sz,sz*(ovImg.height/ovImg.width));}if(edText.value){ctx.font=`bold ${edTextSize.value}px sans-serif`;ctx.fillStyle=edTextColor.value;ctx.fillText(edText.value,txtX,txtY);}}
function dlEd(){const a=document.createElement('a');a.download='Edited_'+Date.now()+'.jpg';a.href=edCanvas.toDataURL('image/jpeg',0.85);a.click();}
async function scanDoc(){if(!ocr_file.files.length)return;const fd=new FormData();fd.append('file',ocr_file.files[0]);const r=await(await fetch('/api/ocr',{method:'POST',body:fd})).json();if(r.name)cn.value=r.name;if(r.license)ct.value=r.license;if(r.owner)co.value=r.owner;if(r.nid)cnid.value=r.nid;if(r.address)ca.value=r.address;}
async function genSafetyPack(){const r=await(await fetch('/api/safety_pack',{method:'POST',body:JSON.stringify({cid:sc_company.value,date:sc_date.value,mdate:sc_meeting_date.value})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function genDifeBulk(){const fd=new FormData();fd.append('court',dife_court.value);fd.append('inspector',dife_inspector.value);fd.append('file',dife_file.files[0]);const r=await(await fetch('/api/dife_bulk',{method:'POST',body:fd})).json();if(r.file)window.location.href='/download?f='+encodeURIComponent(r.file);}
async function genRegisters(){const fd=new FormData();fd.append('cid',reg_company.value);fd.append('holiday',reg_holiday.value);fd.append('time',reg_time.value);if(photo_zip.files.length)fd.append('zip',photo_zip.files[0]);const r=await(await fetch('/api/registers',{method:'POST',body:fd})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function genPolicy(){const r=await(await fetch('/api/policy',{method:'POST',body:JSON.stringify({comp:pol_comp.value,extra:pol_extra.value})})).json();polOutput.value=r.text;}
function showLimaData(){const c=allCompanies.find(x=>x.id==lima_company.value);if(c)limaBox.value=`প্রতিষ্ঠান: ${c.name}\nঠিকানা: ${c.address}\nলাইসেন্স: ${c.trade_license}`;}
function autoPetition(cno,crt,prt,pur){document.querySelector('.tab').click();docType.value="সময়ের আবেদন / হাজিরার দরখাস্ত";courtName.value=crt;facts.value=`মামলা নং: ${cno}\nপক্ষগণ: ${prt}\nধার্য বিষয়: ${pur}`;generateAI();}
async function runAutoCheck(){const r=await(await fetch('/api/check_tomorrow')).json();alert(r.msg);loadAutoPets();}
async function loadAutoPets(){const r=await(await fetch('/api/auto_pets')).json();autoPetList.innerHTML="";r.forEach(x=>autoPetList.innerHTML+=`<div><b>${x.case_no} (${x.next_date})</b><textarea>${x.draft}</textarea></div>`);}
async function delItem(tbl,id){if(!confirm('মুছে ফেলতে চান?'))return;await fetch('/api/del',{method:'POST',body:JSON.stringify({tbl,id})});load();}

async function load(){const r=await(await fetch('/api/all')).json();allCompanies=r.c;const sels=['ec','sc_company','reg_company','lima_company'].map(i=>document.getElementById(i));cl.innerHTML='';sels.forEach(s=>s.innerHTML='');r.c.forEach(x=>{cl.innerHTML+=`<tr><td>${x.id}</td><td>${x.name}</td><td>${x.owner_name||''}</td><td>${x.address}</td><td>${x.trade_license}</td><td><button class="save red" onclick="delItem('companies',${x.id})">মুছুন</button></td></tr>`;sels.forEach(s=>s.innerHTML+=`<option value="${x.id}">${x.name}</option>`);});kl.innerHTML='';r.k.forEach(x=>{kl.innerHTML+=`<tr><td>${x.case_no}</td><td>${x.court}</td><td>${x.parties}</td><td>${x.next_date}</td><td>${x.purpose||''}</td><td><button class="save" onclick="autoPetition('${x.case_no}','${x.court}','${x.parties}','${x.purpose||''}')">অটো দরখাস্ত</button><button class="save red" onclick="delItem('cases',${x.id})">মুছুন</button></td></tr>`;});loadE();showLimaData();loadAutoPets();}
async function addC(){await fetch('/api/c',{method:'POST',body:JSON.stringify({n:cn.value,a:ca.value,t:ct.value,o:co.value,nid:cnid.value})});cn.value=ca.value=ct.value=co.value=cnid.value='';load();}
async function addK(){await fetch('/api/k',{method:'POST',body:JSON.stringify({n:kn.value,c:kc.value,p:kp.value,d:kd.value,pur:kpur.value})});kn.value=kc.value=kp.value=kd.value=kpur.value='';load();}
async function upCases(){const fd=new FormData();fd.append('file',case_file.files[0]);const r=await(await fetch('/api/up_cases',{method:'POST',body:fd})).json();alert(r.m);load();}
async function loadE(){el.innerHTML='';if(!ec.value)return;const r=await(await fetch('/api/e?cid='+ec.value)).json();r.forEach(x=>el.innerHTML+=`<tr><td>${x.name}</td><td>${x.designation}</td><td>${x.employee_id}</td><td>${x.department}</td><td>${x.joining_date}</td><td>${x.salary||''}</td><td><button class="save red" onclick="delItem('employees',${x.id})">মুছুন</button></td></tr>`);}
async function upE(){const fd=new FormData();fd.append('cid',ec.value);fd.append('file',ef.files[0]);const r=await(await fetch('/api/up',{method:'POST',body:fd})).json();alert(r.m);loadE();}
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
        elif u.path == "/api/getphoto":
            self.j({"img": get_setting("photo")})
        elif u.path == "/api/otp":
            self.j({"otp": str(random.randint(100000, 999999)), "phone": get_setting("phone")})
        elif u.path == "/api/check_tomorrow":
            if get_setting("auto_msg_on") != "1": return self.j({"msg": "অটো মেসেজ বন্ধ আছে।"})
            self.j({"msg": f"{process_tomorrow_cases()}টি অটো-পিটিশন তৈরি হয়েছে!"})
        elif u.path == "/api/auto_pets":
            con = db(); r = [dict(x) for x in con.execute("SELECT * FROM auto_petitions ORDER BY id DESC LIMIT 10").fetchall()]; con.close(); self.j(r)
        elif u.path == "/download":
            fn = os.path.basename(parse_qs(u.query).get("f", [""])[0]); fp = os.path.join(OUT_DIR, fn)
            if os.path.exists(fp):
                self.send_response(200)
                ctype = "application/zip" if fn.endswith(".zip") else ("application/vnd.openxmlformats-officedocument.wordprocessingml.document" if fn.endswith(".docx") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Type", ctype)
                self.send_header("Content-Disposition", f'attachment; filename="{fn}"')
                self.end_headers(); self.wfile.write(open(fp, "rb").read())
        elif u.path == "/api/all":
            con = db(); c = [dict(r) for r in con.execute("SELECT * FROM companies").fetchall()]; k = [dict(r) for r in con.execute("SELECT * FROM cases ORDER BY next_date").fetchall()]; con.close(); self.j({"c": c, "k": k})
        elif u.path == "/api/e":
            cid = parse_qs(u.query).get("cid", [""])[0]; con = db(); r = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (cid,)).fetchall()]; con.close(); self.j(r)
    def do_POST(self):
        if self.path == "/api/unlock":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"ok": get_setting("password") == d.get("p")})
        elif self.path == "/api/photo":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("UPDATE settings SET v=? WHERE k='photo'", (d.get("img", ""),)); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/pass":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            if d.get("p") and not d.get("otp_reset") and get_setting("password") != d.get("old_p"):
                con.close(); return self.j({"ok": 0})
            if d.get("p"): con.execute("UPDATE settings SET v=? WHERE k='password'", (d["p"],))
            if d.get("phone"): con.execute("UPDATE settings SET v=? WHERE k='phone'", (d["phone"],))
            con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/setkey":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            for k, fld in [("gemini_key", "k"), ("groq_key", "g"), ("or_key", "o")]:
                if d.get(fld): con.execute("UPDATE settings SET v=? WHERE k=?", (clean(d[fld]), k))
            con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/settg":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            if d.get("t"): con.execute("UPDATE settings SET v=? WHERE k='tg_token'", (clean(d["t"]),))
            if d.get("c"): con.execute("UPDATE settings SET v=? WHERE k='tg_chat'", (clean(d["c"]),))
            con.execute("UPDATE settings SET v=? WHERE k='auto_msg_on'", (clean(d.get("on", "1")),))
            con.execute("UPDATE settings SET v=? WHERE k='auto_msg_hour'", (clean(d.get("hr", "17")),))
            con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/del":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if d["tbl"] in ("companies", "employees", "cases"):
                con = db(); con.execute(f"DELETE FROM {d['tbl']} WHERE id=?", (d["id"],)); con.commit(); con.close()
            self.j({"ok": 1})
        elif self.path == "/api/ai":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            dtype = mp["type"][1].decode() if "type" in mp else ""
            dcourt = mp["court"][1].decode() if "court" in mp else ""
            dfacts = mp["facts"][1].decode() if "facts" in mp else ""
            dcustom = mp["custom"][1].decode() if "custom" in mp else ""
            extra_doc_text = ""
            b64, mime = None, "image/jpeg"
            if "audio" in mp and mp["audio"][1]:
                b64 = base64.b64encode(mp["audio"][1]).decode(); mime = "audio/webm"
            if "file" in mp and mp["file"][1]:
                fn_up, raw = mp["file"]; low = fn_up.lower()
                if low.endswith(".docx"):
                    d_in = Document(io.BytesIO(raw))
                    extra_doc_text = "\nসংযুক্ত Word ফাইলের তথ্য:\n" + "\n".join([p.text for p in d_in.paragraphs if p.text.strip()])
                elif low.endswith(".xlsx"):
                    import openpyxl; wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
                    extra_doc_text = "\nসংযুক্ত Excel ফাইলের তথ্য:\n" + "\n".join([" | ".join([clean(c) for c in r]) for r in list(wb.active.iter_rows(values_only=True))[:100]])
                elif low.endswith(".csv"):
                    extra_doc_text = "\nসংযুক্ত CSV ফাইলের তথ্য:\n" + raw.decode("utf-8-sig", errors="ignore")[:8000]
                else:
                    mime = "application/pdf" if low.endswith(".pdf") else "image/jpeg"
                    b64 = base64.b64encode(raw).decode()
            bt = COURT_TEMPLATES.get(dtype, "")
            cn = f"\nনমুনা ফরম্যাট:\n{dcustom}\n" if dcustom else (f"\nফরম্যাট:\n{bt}\n" if bt else "")
            self.j({"text": ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬, শ্রম বিধিমালা ২০১৫, CPC ও CrPC অনুযায়ী সংযুক্ত ভয়েস অডিও/ছবি/ডকুমেন্ট (যদি থাকে) ও বিবরণ বিশ্লেষণ করে নির্ভুল বাংলায় তৈরি করো। কোনো ভূমিকা, উপসংহার বা এআই সংক্রান্ত কোনো কথা লিখবে না।\nধরন: {dtype}\nআদালত: {dcourt}\nবিবরণ: {dfacts}{extra_doc_text}{cn}", b64, mime)})
        elif self.path == "/api/refine":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"text": ask_ai(f"নির্দেশনা অনুযায়ী সংশোধন করো। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না:\n{d['inst']}\n\nড্রাফট:\n{d['current']}")})
        elif self.path == "/api/docx":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"file": make_docx("", d["text"], d.get("prefix", "Draft"))})
        elif self.path == "/api/convert":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            fn_up, raw = mp["file"]; tgt = mp["target"][1].decode()
            mime = "application/pdf" if fn_up.lower().endswith(".pdf") else "image/jpeg"; b64 = base64.b64encode(raw).decode()
            try:
                if tgt == "docx":
                    self.j({"file": make_docx("", ask_ai("Extract all text and tables accurately without extra commentary.", b64, mime), "Converted_Word")})
                else:
                    ans = ask_ai("Extract table data and return ONLY a JSON 2D array of rows.", b64, mime).replace("```json", "").replace("```", "").strip()
                    import openpyxl; wb = openpyxl.Workbook(); ws = wb.active
                    for r in json.loads(ans):
                        if isinstance(r, list): ws.append([str(c) for c in r])
                    xn = f"Converted_Excel_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"; wb.save(os.path.join(OUT_DIR, xn)); self.j({"file": xn})
            except Exception as e: self.j({"error": str(e)})
        
        elif self.path == "/api/verify_nid":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            b64 = base64.b64encode(mp["file"][1]).decode()
            prompt = "Extract and verify all details from this Bangladesh NID card image in clean Bangla: নাম (বাংলা ও ইংরেজি), পিতা/স্বামীর নাম, মাতার নাম, জন্মতারিখ, NID নম্বর, বর্তমান বয়স (আজকের তারিখ অনুযায়ী কত বছর কত মাস), বাংলাদেশ শ্রম আইন ২০০৬ অনুযায়ী ১৮+ প্রাপ্তবয়স্ক কি না, এবং কার্ডের ফরম্যাট ও ফন্ট যাচাই রিপোর্ট। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না।"
            self.j({"report": ask_ai(prompt, b64)})

        elif self.path == "/api/ocr":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            ans = ask_ai("Extract trade license or NID info and return ONLY JSON with keys: name, license, owner, nid, address.", base64.b64encode(mp["file"][1]).decode())
            try: self.j(json.loads(ans.replace("```json", "").replace("```", "").strip()))
            except: self.j({"address": ans})
        elif self.path == "/api/safety_pack":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); c = dict(con.execute("SELECT * FROM companies WHERE id=?", (d["cid"],)).fetchone()); emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (d["cid"],)).fetchall()]; con.close()
            el = "\n".join([f"{i+1}. {e['name']} | আইডি: {e['employee_id']} | পদবি: {e['designation']} | স্বাক্ষর: ________" for i, e in enumerate(emps)])

            txt = f"১. ব্যবস্থাপনা পরিচালকের কমিটি গঠনের নির্দেশপত্র ({c['name']}, তারিখ: {d['date']})\n---PAGE_BREAK---\n২. শ্রমিকদের প্রতিনিধি মনোনয়ন চাহিদাপত্র ও ফরম\n---PAGE_BREAK---\n৩. উপস্থিত শ্রমিকদের তালিকা:\n{el}\n---PAGE_BREAK---\n৪. মনোনীত প্রতিনিধিদের আবেদন ও ৫. তালিকা প্রকাশের নোটিশ\n---PAGE_BREAK---\n৬. মালিকপক্ষের প্রতিনিধি মনোনয়ন আদেশ\n---PAGE_BREAK---\n৭. প্রথম সভার কার্যবিবরণী (তারিখ: {d['mdate']}) ও তফসিল-৪ [বিধি ৮৫ দ্রষ্টব্য]\n---PAGE_BREAK---\n৮. উপ-মহাপরিদর্শক, DIFE বরাবর ফরওয়ার্ডিং পত্র (সংযুক্তি ১-৮ সহ)।"
            self.j({"file": make_docx("সেফটি কমিটি গঠন প্যাকেজ", txt, "Safety_Committee")})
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
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            cid = mp["cid"][1].decode(); hol = mp["holiday"][1].decode(); tm = mp["time"][1].decode(); zb = mp["zip"][1] if "zip" in mp else None
            con = db(); c = dict(con.execute("SELECT * FROM companies WHERE id=?", (cid,)).fetchone()); emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (cid,)).fetchall()]; con.close()
            cards = "\n".join([f"[IMG:{e['employee_id']}]\nনাম: {e['name']} | আইডি: {e['employee_id']} | পদবি: {e['designation']} | বিভাগ: {e['department']} | যোগদান: {e['joining_date']} | মজুরি: {e.get('salary','')}\n----------------------------------------" for e in emps])
            self.j({"file": make_docx("শ্রমিক আইডি কার্ড, নিয়োগপত্র ও রেজিস্টার প্যাক", f"প্রতিষ্ঠান: {c['name']}\nসাপ্তাহিক বন্ধ: {hol} | সময়: {tm}\n\n{cards}", "Compliance_Pack", zb)})
        elif self.path == "/api/policy":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); self.j({"text": ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬ অনুযায়ী '{d['comp']}' এর পূর্ণাঙ্গ কোম্পানি পলিসি তৈরি করো। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না। শর্ত: {d['extra']}")})
        elif self.path == "/api/c":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("INSERT INTO companies(name,address,trade_license,owner_name,owner_nid,created_at) VALUES(?,?,?,?,?,?)", (clean(d["n"]), clean(d["a"]), clean(d["t"]), clean(d["o"]), clean(d["nid"]), datetime.now().isoformat())); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/k":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("INSERT INTO cases(case_no,court,parties,next_date,purpose) VALUES(?,?,?,?,?)", (clean(d["n"]), clean(d["c"]), clean(d["p"]), clean(d["d"]), clean(d.get("pur", "")))); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/up_cases":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            fn_up, raw = mp["file"]
            try:
                if fn_up.lower().endswith(".csv"):
                    rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
                else:
                    import openpyxl
                    wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
                    rows = list(wb.active.iter_rows(values_only=True))

                def fmt_cell(val):
                    if val is None: return ""
                    if hasattr(val, "strftime"): return val.strftime("%Y-%m-%d")
                    s = clean(val)
                    return s[:-2] if s.endswith(".0") else s

                ix = {"no": 3, "crt": 9, "pl": 4, "df": 5, "prev": 7, "nxt": 8, "ph": None, "pur": 6, "side": 2}
                con = db(); cnt = 0
                for r in rows:
                    if not r: continue
                    cells = [fmt_cell(c) for c in r]
                    if all(not c for c in cells): continue
                    low = [c.lower() for c in cells]

                    # Detect dynamic header rows anywhere in the sheet
                    if any("মামলা" in c or "case" in c for c in low):
                        fn = lambda ks, ex=[]: next((i for i, h in enumerate(low) if any(k in h for k in ks) and not any(e in h for e in ex)), None)
                        ix = {
                            "side": fn(["পক্ষে", "side"]),
                            "no": fn(["মামলা", "case"], ["ফোন", "মোবাইল"]),
                            "pl": fn(["বাদী", "plaintiff"]),
                            "df": fn(["বিবদী", "বিবাদী", "defendant"]),
                            "pur": fn(["অবস্থা", "বিষয়", "ধার্য", "purpose"]),
                            "prev": fn(["তারিখ", "date", "পূর্ব"], ["পরব", "next"]),
                            "nxt": fn(["পরব", "next"]),
                            "crt": fn(["আদালত", "court"]),
                            "ph": fn(["ফোন", "মোবাইল", "phone", "mobile"])
                        }
                        continue

                    cno = cells[ix["no"]] if ix["no"] is not None and ix["no"] < len(cells) else ""
                    if not cno or cno.isdigit(): continue

                    getv = lambda k: cells[ix[k]] if ix[k] is not None and ix[k] < len(cells) else ""
                    crt = getv("crt")
                    if not crt:
                        crt = next((c for c in cells if "শ্রম আদালত" in c or "court" in c.lower()), "")

                    side = getv("side")
                    pl = getv("pl")
                    if side and pl: pl = f"{pl} ({side})"
                    elif side and not pl: pl = side

                    con.execute("INSERT INTO cases(case_no,court,plaintiff,defendant,prev_date,next_date,phone,purpose) VALUES(?,?,?,?,?,?,?,?)",
                                (cno, crt, pl, getv("df"), getv("prev"), getv("nxt"), getv("ph"), getv("pur")))
                    cnt += 1
                con.commit(); con.close()
                self.j({"m": f"আপনার সব সেকশন থেকে মোট {cnt}টি মামলা নিখুঁতভাবে যুক্ত হয়েছে!"})
            except Exception as e:
                self.j({"m": str(e)})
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
    threading.Thread(target=bg_scheduler, daemon=True).start()
    port = int(os.environ.get("PORT", 8510))
    print(f"Verified Final App running on port {port}")
    HTTPServer(("0.0.0.0", port), H).serve_forever()
