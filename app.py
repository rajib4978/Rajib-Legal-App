import sqlite3, csv, json, io, os, urllib.request, base64, zipfile, random, email, email.policy, time, threading, hashlib, hmac, secrets
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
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
    for k, v in [("password","1234"),("phone","01700000000"),("gemini_key",""),("groq_key",""),("or_key",""),("photo",""),("tg_token",""),("tg_chat",""),("auto_msg_on","1"),("auto_msg_hour","17"),("wa_phone",""),("wa_key",""),("wa_phone",""),("wa_key","")]:
        con.execute("INSERT OR IGNORE INTO settings(k,v) VALUES(?,?)", (k, v))
    con.execute("CREATE TABLE IF NOT EXISTS companies(id INTEGER PRIMARY KEY, name TEXT NOT NULL, address TEXT, trade_license TEXT, owner_name TEXT, owner_nid TEXT, created_at TEXT NOT NULL)")
    con.execute("CREATE TABLE IF NOT EXISTS employees(id INTEGER PRIMARY KEY, company_id INTEGER NOT NULL, name TEXT, designation TEXT, employee_id TEXT, department TEXT, joining_date TEXT, salary TEXT)")
    con.execute("CREATE TABLE IF NOT EXISTS cases(id INTEGER PRIMARY KEY, case_no TEXT, court TEXT, plaintiff TEXT, defendant TEXT, prev_date TEXT, next_date TEXT, phone TEXT, purpose TEXT)")
    for col in ["plaintiff", "defendant", "prev_date", "phone", "remarks", "extra_cols"]:
        try: con.execute(f"ALTER TABLE cases ADD COLUMN {col} TEXT")
        except: pass
    con.execute("CREATE TABLE IF NOT EXISTS auto_petitions(id INTEGER PRIMARY KEY, case_no TEXT, next_date TEXT, draft TEXT, created_at TEXT)")
    con.commit()
    return con

def get_setting(k):
    con = db(); r = con.execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone(); con.close()
    return r["v"] if r else ""

def clean(s): return str(s or "").strip()
def hash_password(password, iterations=260000):
    salt = secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac("sha256", str(password).encode("utf-8"), salt, iterations)
    import base64 as _b64
    return "pbkdf2_sha256${}${}${}".format(iterations, _b64.b64encode(salt).decode(), _b64.b64encode(digest).decode())
def verify_password(password, stored):
    stored = str(stored or "")
    if stored.startswith("pbkdf2_sha256$"):
        try:
            _, rounds, salt64, hash64 = stored.split("$", 3)
            import base64 as _b64
            salt, expected = _b64.b64decode(salt64), _b64.b64decode(hash64)
            actual = hashlib.pbkdf2_hmac("sha256", str(password).encode("utf-8"), salt, int(rounds))
            return hmac.compare_digest(actual, expected)
        except Exception:
            return False
    # Backward compatibility for an existing database: upgrade legacy plaintext after a successful login.
    if hmac.compare_digest(str(password), stored):
        con = db()
        con.execute("UPDATE settings SET v=? WHERE k='password'", (hash_password(password),))
        con.commit(); con.close()
        return True
    return False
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
            u = "https://generativelanguage.googleapis.com" + f"/v1beta/models/gemini-2.5-flash:generateContent?key={urllib.parse.quote(gem_key)}"
            parts = [{"text": prompt}]
            if image_b64: parts.append({"inline_data": {"mime_type": mime_type, "data": image_b64}})
            req = urllib.request.Request(u, data=json.dumps({"contents": [{"parts": parts}]}).encode("utf-8"), headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=90) as resp:
                return json.loads(resp.read().decode("utf-8"))["candidates"][0]["content"]["parts"][0]["text"]
        except Exception as e: errs.append(str(e))
    if groq_key and not image_b64:
        try:
            u = "https://api.groq.com" + "/openai/v1/chat/completions"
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
            req = urllib.request.Request(u, data=json.dumps({"model": os.environ.get("OLLAMA_MODEL", "qwen2.5:3b"), "prompt": prompt, "stream": False}).encode("utf-8"), headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=120) as resp:
                return json.loads(resp.read().decode("utf-8")).get("response", "")
        except Exception as e: errs.append(str(e))
    return "AI সেবা পাওয়া যায়নি। API key/ইন্টারনেট পরীক্ষা করুন অথবা Ollama চালু করে qwen2.5:3b মডেল ইনস্টল করুন। বিস্তারিত ত্রুটি: " + ("; ".join(errs[-3:])[:900] if errs else "কোনো AI provider configured নয়।")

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

def send_whatsapp(t):
    wp,wk=get_setting("wa_phone"),get_setting("wa_key")
    if wp and wk:
        try: import urllib.parse; urllib.request.urlopen(f"https://callmebot.com{wp}&text={urllib.parse.quote(t[:1500])}&apikey={wk}",timeout=20)
        except: pass

def send_telegram(text):
    tok = get_setting("tg_token"); cid = get_setting("tg_chat")
    if not tok or not cid: return
    try:
        u = "https://api.telegram.org" + f"/bot{tok}/sendMessage"
        urllib.request.urlopen(urllib.request.Request(u, data=json.dumps({"chat_id": cid, "text": text[:4000]}).encode("utf-8"), headers={"Content-Type": "application/json"}), timeout=15)
    except: pass

def process_tomorrow_cases():
    tmr_dt = bd_now() + timedelta(days=1)
    tmr = tmr_dt.strftime("%Y-%m-%d")
    date_forms = (tmr, tmr_dt.strftime("%d/%m/%Y"), tmr_dt.strftime("%d-%m-%Y"))
    con = db(); rows = con.execute("SELECT * FROM cases WHERE TRIM(next_date) IN (?,?,?)", date_forms).fetchall(); created = 0
    for r in rows:
        if not con.execute("SELECT id FROM auto_petitions WHERE case_no=? AND next_date=?", (r["case_no"], tmr)).fetchone():
            draft = ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬, CPC ও CrPC অনুযায়ী আগামীকাল ({tmr}) ধার্য তারিখের জন্য পূর্ণাঙ্গ দরখাস্ত তৈরি করো। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না।\nমামলা নং: {r['case_no']}\nআদালত: {r['court']}\nপক্ষগণ: {r['plaintiff']} বনাম {r['defendant']}\nধার্য বিষয়: {r['purpose']}")
            con.execute("INSERT INTO auto_petitions(case_no,next_date,draft,created_at) VALUES(?,?,?,?)", (r["case_no"], tmr, draft, datetime.now().isoformat()))
            m=f"রিমাইন্ডার (এডভোকেট রাজীব মোল্ল্যা): আগামীকাল ({tmr}) মামলা নং {r['case_no']} ({r['court']}) এর তারিখ। স্বয়ংক্রিয় দরখাস্ত:\n\n{draft}"
            send_telegram(m); send_whatsapp(m); created += 1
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
@media print{.top,.tabs,button,input,select{display:none!important}}
</style>
</head>
<body>
<div id="lockScreen"><div class="lockCard"><img id="lockPhoto" style="width:84px;height:84px;border-radius:50%;object-fit:cover;display:none;margin:0 auto 10px;border:3px solid #14233b"><h2 style="margin-top:0;color:#14233b">এডভোকেট রাজীব মোল্ল্যা</h2><p style="font-size:13px;color:#475569">পাসওয়ার্ড দিয়ে প্রবেশ করুন</p><input type="password" id="pinInput" placeholder="আপনার পাসওয়ার্ড" onkeypress="if(event.key==='Enter')document.getElementById('unlBtn').click()"><button id="unlBtn" class="save" style="width:100%" onclick="var v=document.getElementById('pinInput').value.trim();fetch('/api/unlock',{method:'POST',body:JSON.stringify({p:v})}).then(r=>r.json()).then(d=>{if(d.ok){document.getElementById('lockScreen').style.display='none';if(typeof load==='function')load();}else alert('ভুল পাসওয়ার্ড। সেটিংসে সংরক্ষিত পাসওয়ার্ড দিন।');}).catch(()=>alert('সার্ভারের সঙ্গে সংযোগ করা যাচ্ছে না।'));">পাসওয়ার্ড দিয়ে আনলক</button><button class="save green" style="width:100%;margin-top:6px" onclick="if(typeof bioUnlock==='function')bioUnlock();else alert('প্রকৃত সার্ভার-যাচাইকৃত বায়োমেট্রিক এখনো কনফিগার করা নেই। পাসওয়ার্ড ব্যবহার করুন।');">ফিঙ্গারপ্রিন্ট / Touch ID আনলক</button><p style="font-size:12px;margin-top:10px"><a href="javascript:void(0)" onclick="if(typeof sendOtp==='function')sendOtp();else alert('ডিফল্ট পাসওয়ার্ড 1234 ব্যবহার করুন');">পাসওয়ার্ড রিসেটের নির্দেশনা</a></p></div></div>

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
    <button class="tab" style="background:#dbeafe;color:#1e3a8a" onclick="show('nid_tab',this)">৯. NID তথ্য OCR ও দৃশ্যমান পর্যালোচনা</button>
  </div>
  <div id="ai_draft" class="sec active">
    <div class="card" style="background:#eff6ff;border-color:#bfdbfe">
      <h4>বয়স ও চাকরির মেয়াদ ক্যালকুলেটর (শ্রম আইন যাচাইসহ)</h4>
      <div class="grid3">
        <div><label><b>জন্মতারিখ / যোগদানের তারিখ:</b></label><input type="date" id="calcStart"></div>
        <div><label><b>হিসাবের তারিখ (ডিফল্ট: আজ):</b></label><input type="date" id="calcEnd"></div>
        <div style="display:flex;align-items:end"><button class="save green" onclick="calcBenefit()">Benefit Calc</button><button class="save" style="background:#0284c7" onclick="calcAge()">হিসাব করুন</button><button class="save" style="background:#0284c7" onclick="window.print()">Print / PDF</button></div>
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
    <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-bottom:8px">
      <button type="button" class="save" style="background:#dc2626" id="recAiBtn" onclick="toggleUnivAudio('ai','recAiBtn','audAi')">ভয়েস রেকর্ড (Audio)</button>
      <button type="button" class="save purple" id="spAiBn" onclick="startUnivSpeech('facts','bn-BD','spAiBn')">মুখে বললে টাইপিং (বাংলা)</button>
      <button type="button" class="save" id="spAiEn" onclick="startUnivSpeech('facts','en-US','spAiEn')">Voice Typing (English)</button>
      <audio id="audAi" controls style="display:none;height:34px"></audio>
    </div>
    <label><b>ঘটনার বিবরণ বা মামলার তথ্য:</b></label><textarea id="facts"></textarea>
    <label><b>ঐচ্ছিক: নিজস্ব নমুনা ফরম্যাট:</b></label><textarea id="customFormat" style="min-height:55px"></textarea>
    <label><b>ঐচ্ছিক: প্রমাণপত্র বা নথি যুক্ত করুন (ছবি, PDF, Microsoft Word .docx বা Excel .xlsx):</b></label>
    <div class="card" style="background:#f0fdf4;border-color:#86efac;margin-top:8px"><label><b>৩. প্রমাণপত্র / ডকুমেন্ট আপলোড করে ইনপুট দিন (ছবি, PDF, Word .docx, Excel .xlsx, CSV — একাধিক ফাইল একসাথে সিলেক্ট করতে পারবেন):</b></label><input type="file" id="aiAttach" multiple accept="image/*,.pdf,.docx,.xlsx,.csv" style="background:#fff"></div>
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
    <div class="card" style="background:#f0fdf4;border-color:#86efac">
      <h4>এক্সেল ফাইলের সবগুলো শিট (All Sheets) থেকে একসাথে মামলা ইমপোর্ট</h4>
      <input type="file" id="case_file" accept=".xlsx,.csv" style="background:#fff">
      <button class="save purple" id="impCaseBtn" onclick="upCases()">সব শিট থেকে Excel ইমপোর্ট করুন</button>
      <button class="save red" style="padding:9px 14px;font-size:13.5px" onclick="clearAllCases()">সব মামলা মুছুন (Clear All)</button>
    </div>
    <div class="card">
      <h4>নতুন মামলা যোগ করুন</h4>
      <div class="grid3">
        <div><label>মামলা নম্বর *</label><input id="kn" placeholder="যেমন: ৮১৭/২৫"></div>
        <div><label>বাদী</label><input id="kpl" placeholder="বাদীর নাম"></div>
        <div><label>বিবাদী</label><input id="kdf" placeholder="বিবাদীর নাম"></div>
        <div><label>পূর্ববর্তী তারিখ</label><input id="kpd" placeholder="২০/১২/২০২৬"></div>
        <div><label>পরবর্তী তারিখ</label><input id="kd" placeholder="০১/০৩/২০২৭"></div>
        <div><label>যে জন্য / অবস্থা</label><input id="kpur" placeholder="লিখিত জবাব দেওয়ার জন্য"></div>
        <div><label>আদালত</label><input id="kc" placeholder="প্রথম শ্রম আদালত"></div>
        <div><label>মন্তব্য</label><input id="krem" placeholder="মন্তব্য..."></div>
      </div>
      <button class="save" onclick="addK()">মামলা সংরক্ষণ</button>
    </div>
    <div class="card" style="background:#fefce8;border-color:#fde047">
      <h4>স্মার্ট সার্চ ও ফিল্টার (বাংলা বা ইংরেজি নম্বর/নাম লিখুন)</h4>
      <div class="grid3">
        <div><input id="caseSearch" placeholder="বাংলা বা ইংরেজি নম্বর/নাম (যেমন: ৮১৭ বা 817)..." oninput="filterCases()"></div>
        <div><select id="courtFilter" onchange="filterCases()"><option value="">সকল আদালত</option></select></div>
        <div><input id="dateFilter" placeholder="তারিখ দিয়ে ফিল্টার..." oninput="filterCases()"></div>
      </div>
    </div>
    <div style="display:flex;flex-wrap:wrap;gap:8px;margin-bottom:10px;align-items:center">
      <button type="button" class="save green" onclick="addBlankRow()">+ নতুন রো (Row) বৃদ্ধি করুন</button>
      <input id="newColName" placeholder="নতুন কলামের নাম (যেমন: মোবাইল / ফি)..." style="width:240px;margin:0">
      <button type="button" class="save purple" onclick="addCustomCol()">+ নতুন কলাম (Column) বৃদ্ধি করুন</button>
    </div>
    <div style="overflow-x:auto">
      <table><thead><tr id="caseHeadRow"><th>সিরিয়াল নং</th><th>মামলা নম্বর</th><th>বাদী</th><th>বিবাদী</th><th>পূর্ববর্তী তারিখ</th><th>পরবর্তী তারিখ</th><th>যে জন্য / অবস্থা</th><th>আদালত</th><th>মন্তব্য</th><th>অ্যাকশন</th></tr></thead><tbody id="kl"></tbody></table>
    </div>
  </div>
  <div id="safety_tab" class="sec">
    <div class="card" style="background:#f0fdf4;border-color:#86efac">
      <h3>পূর্ণাঙ্গ ৮টি ডকুমেন্ট ও তফসিল-৪ [বিধি ৮৫] সহ সেফটি কমিটি গঠন প্যাক</h3>
      <div class="grid2">
        <div><label><b>১. প্রতিষ্ঠানের নাম *:</b></label><input id="sc_cname" placeholder="যেমন: মেসার্স স্টিচ ভিলেজ লিঃ"></div>
        <div><label><b>২. কারখানার ঠিকানা ও লাইসেন্স নং *:</b></label><input id="sc_caddr" placeholder="যেমন: ফতুল্লা, নারায়ণগঞ্জ (লাইসেন্স নং-...)"></div>
      </div>
      <div class="grid3">
        <div><label><b>৩. ব্যবস্থাপনা পরিচালক / মালিকের নাম:</b></label><input id="sc_md" placeholder="ব্যবস্থাপনা পরিচালকের নাম"></div>
        <div><label><b>৪. কমিটি গঠনের তারিখ *:</b></label><input type="date" id="sc_date"></div>
        <div><label><b>৫. প্রথম সভার তারিখ *:</b></label><input type="date" id="sc_meeting_date"></div>
      </div>
      <div class="grid2">
        <div><label><b>৬. মালিকপক্ষের প্রতিনিধিগণ (সভাপতি ও সদস্যদের নাম ও পদবি):</b></label><textarea id="sc_mgmt" style="min-height:80px" placeholder="১। জনাব ..., জিএম (সভাপতি)&#10;২। জনাব ..., ম্যানেজার (সদস্য)"></textarea></div>
        <div><label><b>৭. শ্রমিকপক্ষের প্রতিনিধিগণ (সহ-সভাপতি, সদস্য সচিব ও সদস্য):</b></label><textarea id="sc_wrk_reps" style="min-height:80px" placeholder="১। ..., অপারেটর (সহ-সভাপতি)&#10;২। ..., কোয়ালিটি (সদস্য সচিব)"></textarea></div>
      </div>
      <div class="grid2">
        <div><label><b>৮. উপস্থিত শ্রমিকদের তালিকার Excel / CSV ফাইল (ঐচ্ছিক):</b></label><input type="file" id="sc_excel" accept=".xlsx,.csv" style="background:#fff"></div>
        <div><label><b>অথবা সংরক্ষিত কোম্পানি থেকে নিন (ঐচ্ছিক):</b></label><select id="sc_company"></select></div>
      </div>
      <button type="button" class="save green" id="scBtn" onclick="genSafetyPack()">৮টি সংযুক্তি ও তফসিল-৪ সহ Word (.docx) ডাউনলোড করুন</button>
    </div>
  </div>
  <div id="dife_bulk" class="sec">
    <h3>DIFE বাল্ক মামলার আরজি</h3>
    <div class="grid2"><div><input id="dife_court" value="মাননীয় ২য় শ্রম আদালত, ঢাকা"></div><div><input id="dife_inspector" placeholder="শ্রম পরিদর্শক"></div></div>
    <input type="file" id="dife_file" accept=".xlsx,.csv"><button class="save purple" onclick="genDifeBulk()">বাল্ক আরজি (ZIP) ডাউনলোড</button>
  </div>
  <div id="compliance_tab" class="sec">
    <div class="card"><h4>ক) আইডি কার্ড, নিয়োগপত্র ও রেজিস্টার প্যাক</h4><div class="grid3"><div><select id="reg_company"></select></div><div><select id="reg_holiday"><option>শুক্রবার</option><option>শনিবার</option></select></div><div><input id="reg_time" value="সকাল ৮:০০ - বিকাল ৫:০০"></div></div><input type="file" id="photo_zip" accept=".zip"><button class="save green" onclick="genRegisters()">ডাউনলোড (.docx)</button></div>
    <div class="card">
      <h4>খ) কোম্পানি পলিসি (ভয়েস ও ফাইল ইনপুটসহ)</h4>
      <div class="grid2"><div><input id="pol_comp" placeholder="কোম্পানির নাম"></div><div><input id="pol_extra" placeholder="বিশেষ শর্ত লিখুন বা মুখে বলুন"></div></div>
      <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-bottom:8px">
        <button type="button" class="save" style="background:#dc2626" id="recPolBtn" onclick="toggleUnivAudio('pol','recPolBtn','audPol')">ভয়েস রেকর্ড</button>
        <button type="button" class="save purple" id="spPolBn" onclick="startUnivSpeech('pol_extra','bn-BD','spPolBn')">মুখে বললে টাইপিং</button>
        <audio id="audPol" controls style="display:none;height:34px"></audio>
        <input type="file" id="polFile" accept="image/*,.pdf,.docx,.xlsx,.csv" style="width:auto;background:#fff">
      </div>
      <button class="save" id="polBtn" onclick="genPolicy()">পলিসি তৈরি করুন</button>
      <button class="save green" onclick="downloadWord('polOutput', 'HR_Policy')">Word ডাউনলোড</button>
      <textarea id="polOutput" style="min-height:130px;margin-top:8px"></textarea>
    </div>

    <div class="card" style="background:#eff6ff;border-color:#93c5fd">
      <h4>গ) LIMA পোর্টাল ডাটা প্রস্তুতি (ছবি, PDF, Word, Excel ও ভয়েস ইনপুটসহ)</h4>
      <select id="lima_company" onchange="showLimaData()"></select><button class="save purple" onclick="copyLimaScript()">Copy LIMA Auto-Fill</button><a href="https://dife.gov.bd" target="_blank" class="save green" style="text-decoration:none;display:inline-block">Open LIMA Portal</a>
      <textarea id="limaNotes" style="min-height:70px" placeholder="LIMA পোর্টালের জন্য বাড়তি তথ্য লিখুন অথবা নিচের মাইক্রোফোন ও ফাইল বাটন ব্যবহার করুন..."></textarea>
      <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-bottom:8px">
        <button type="button" class="save" style="background:#dc2626" id="recLimaBtn" onclick="toggleUnivAudio('lima','recLimaBtn','audLima')">ভয়েস রেকর্ড</button>
        <button type="button" class="save purple" id="spLimaBn" onclick="startUnivSpeech('limaNotes','bn-BD','spLimaBn')">মুখে বললে টাইপিং</button>
        <audio id="audLima" controls style="display:none;height:34px"></audio>
        <input type="file" id="limaFile" accept="image/*,.pdf,.docx,.xlsx,.csv" style="width:auto;background:#fff">
      </div>
      <button class="save purple" id="limaBtn" onclick="genLimaAI()">LIMA পোর্টাল ডাটা তৈরি করুন</button>
      <button class="save green" onclick="downloadWord('limaBox', 'LIMA_Data')">Word ডাউনলোড</button>
      <textarea id="limaBox" style="min-height:140px;margin-top:8px;background:#fff"></textarea>
    </div>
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
  <div id="e" class="sec"><select id="ec" onchange="loadE()"></select><input id="empSearch" placeholder="স্মার্ট ID সার্চ: নাম / Employee ID / পদবি / বিভাগ / মোবাইল তথ্য লিখুন" oninput="filterEmployees()"><div id="empCount" style="font-size:12px;color:#475569;margin:4px 0 8px"></div><input type="file" id="ef" accept=".xlsx,.csv"><button class="save" onclick="upE()">Excel ইমপোর্ট</button><table><thead><tr><th>নাম</th><th>পদবি</th><th>আইডি</th><th>বিভাগ</th><th>যোগদান</th><th>মজুরি</th><th>মুছুন</th></tr></thead><tbody id="el"></tbody></table></div>
  <div id="sec_set" class="sec">
    <div class="card"><h4>০. প্রোফাইল ছবি</h4><input type="file" id="profPic" accept="image/*"><button class="save purple" onclick="savePhoto()">ছবি সেট করুন</button></div>
    <div class="card"><h4>১. মাল্টি-এআই Keys</h4><input type="password" id="gemKey" placeholder="Gemini API Key"><input type="password" id="groqKey" placeholder="Groq API Key"><input type="password" id="orKey" placeholder="OpenRouter API Key"><button class="save green" onclick="saveKey()">Keys সংরক্ষণ</button></div>
    <div class="card"><h4>২. বায়োমেট্রিক লক</h4><button class="save purple" onclick="enableBio()">ফিঙ্গারপ্রিন্ট চালু করুন</button></div>
    <div class="card"><h4>৩. পাসওয়ার্ড ও মোবাইল পরিবর্তন</h4><input type="password" id="oldPass" placeholder="পূর্বের পাসওয়ার্ড *"><input type="password" id="newPass" placeholder="নতুন পাসওয়ার্ড"><input id="recPhone" placeholder="মোবাইল নম্বর"><button class="save" onclick="changePass()">আপডেট করুন</button></div>
    <div class="card"><h4>৪. অটো মেসেজ (Telegram)</h4><select id="tgStatus"><option value="1">চালু (ON)</option><option value="0">বন্ধ (OFF)</option></select><select id="tgHour"><option value="17">বিকাল ৫:০০</option><option value="18">সন্ধ্যা ৬:০০</option><option value="19">সন্ধ্যা ৭:০০</option><option value="20">রাত ৮:০০</option><option value="8">সকাল ৮:০০</option></select><input id="tgToken" placeholder="Bot Token"><input id="waPhone" placeholder="WhatsApp (88017...)"><input id="waKey" placeholder="CallMeBot API Key"><input id="tgChat" placeholder="Chat ID"><button class="save purple" onclick="saveTg()">সংরক্ষণ করুন</button></div>
  </div>
  <div id="nid_tab" class="sec">
    <div class="card" style="background:#eff6ff;border-color:#93c5fd">
      <h3>NID তথ্য OCR ও দৃশ্যমান পর্যালোচনা (সরকারি যাচাই নয়)</h3>
      <div class="grid2">
        <div><input type="file" id="nidVerifyFile" accept="image/*" style="background:#fff"></div>
        <div><button type="button" class="save" id="nidVerBtn" onclick="verifyNid()">NID তথ্য পড়ুন</button> <a href="https://nidw.gov.bd" target="_blank" class="save purple" style="text-decoration:none;display:inline-block">EC NID পোর্টাল</a></div>
      </div>
      <div id="nidCardBox" style="display:none;background:#fff;border:2px solid #1e3a8a;border-radius:10px;padding:16px;margin-top:12px">
        <div style="display:flex;flex-wrap:wrap;gap:16px;align-items:flex-start">
          <canvas id="nidFaceCanvas" width="140" height="160" style="border:2px solid #cbd5e1"></canvas>
          <div id="nidVerText" style="flex:1;white-space:pre-line;font-size:14px"></div>
        </div>
      </div>
    </div>
  </div>
</div>
<script>
function calcBenefit(){const b=+prompt("Last Basic Salary:")||0,y=+prompt("Service Years:")||0,l=+prompt("Leave Days:")||0,o=+prompt("OT Hours:")||0,s=y>=10?b*1.5*y:(y>=5?b*y:0);alert("Service Benefit: "+Math.round(s)+"\nLeave: "+Math.round(b/30*l)+"\nOT: "+Math.round(b/208*2*o)+"\nTotal: "+Math.round(s+b/30*l+b/208*2*o)+" BDT");}
function copyLimaScript(){
  const c=allCompanies.find(x=>x.id==lima_company.value);
  if(!c)return alert("Select company");
  const sc="document.querySelectorAll('input').forEach(i=>{let n=(i.name+i.id+i.placeholder).toLowerCase();if(n.includes('name'))i.value='"+(c.name||"").replace(/'/g,"")+"';if(n.includes('owner'))i.value='"+(c.owner_name||"").replace(/'/g,"")+"';if(n.includes('nid'))i.value='"+(c.owner_nid||"").replace(/'/g,"")+"';if(n.includes('license'))i.value='"+(c.trade_license||"").replace(/'/g,"")+"';if(n.includes('address'))i.value='"+(c.address||"").replace(/'/g,"")+"';});";
  navigator.clipboard.writeText(sc);
  alert("LIMA Auto-Fill Script Copied!");
}
let allCompanies=[], allCasesData=[], allEmployees=[], customCols=JSON.parse(localStorage.getItem("rajib_case_cols")||"[]");
let edImg=new Image(), ovImg=new Image(), edAngle=0, isPassport=false, eraseMode=false, layers=[], selIdx=-1, dragTarget=null, masks=[];
let activeRec=null, activeChunks=[], activeBlobs={}, recordedAudioBlob=null, activeSpeech=null;

fetch('/api/getphoto').then(r=>r.json()).then(d=>{if(d.img){lockPhoto.src=topPhoto.src=d.img;lockPhoto.style.display=topPhoto.style.display='block';}}).catch(()=>{});

function savePhoto(){
  if(!profPic.files.length)return alert('Select a photo first');
  const rd=new FileReader();
  rd.onload=async()=>{await fetch('/api/photo',{method:'POST',body:JSON.stringify({img:rd.result})});lockPhoto.src=topPhoto.src=rd.result;lockPhoto.style.display=topPhoto.style.display='block';alert('Photo saved!');};
  rd.readAsDataURL(profPic.files[0]);
}

async function unlock(){
  const pv=document.getElementById('pinInput').value.trim();
  try{
    const r=await(await fetch('/api/unlock',{method:'POST',body:JSON.stringify({p:pv})})).json();
    if(r.ok){document.getElementById('lockScreen').style.display='none';load();}
    else alert('Wrong Password! Use 1234');
  }catch(e){alert('Server waking up, wait 30s and try again.');}
}

async function enableBio(){alert("সার্ভার-যাচাইকৃত Touch ID/WebAuthn এখনো যুক্ত হয়নি। নিরাপত্তার জন্য এই বাটনটি নিষ্ক্রিয়; পাসওয়ার্ড ব্যবহার করুন।");}
async function bioUnlock(){alert("সার্ভার-যাচাইকৃত Touch ID/WebAuthn এখনো যুক্ত হয়নি। পাসওয়ার্ড দিয়ে প্রবেশ করুন।");}

async function sendOtp(){alert('SMS OTP gateway সংযুক্ত নেই। নিরাপত্তার জন্য এই সংস্করণে OTP কোড স্ক্রিনে দেখানো বা OTP দিয়ে পাসওয়ার্ড রিসেট করা হয় না। Settings থেকে বর্তমান পাসওয়ার্ড দিয়ে পরিবর্তন করুন।');}

async function saveKey(){await fetch('/api/setkey',{method:'POST',body:JSON.stringify({k:gemKey.value,g:groqKey.value,o:orKey.value})});alert('API Keys saved!');}
async function changePass(){if(newPass.value&&!oldPass.value)return alert('Enter current password first!');const r=await(await fetch('/api/pass',{method:'POST',body:JSON.stringify({old_p:oldPass.value,p:newPass.value,phone:recPhone.value})})).json();if(r.ok){oldPass.value=newPass.value='';alert('Updated successfully!');}else alert('Current password is incorrect!');}
async function saveTg(){await fetch('/api/settg',{method:'POST',body:JSON.stringify({t:tgToken.value,c:tgChat.value,wp:waPhone.value,wk:waKey.value,on:tgStatus.value,hr:tgHour.value})});alert('Auto message settings saved!');}
function show(id,b){document.querySelectorAll('.sec').forEach(x=>x.classList.remove('active'));document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));document.getElementById(id).classList.add('active');b.classList.add('active');}

function calcAge(){const s=calcStart.value;if(!s)return alert('Select date');const d1=new Date(s),d2=calcEnd.value?new Date(calcEnd.value):new Date();if(d2<d1)return alert('Invalid date');let y=d2.getFullYear()-d1.getFullYear(),m=d2.getMonth()-d1.getMonth(),d=d2.getDate()-d1.getDate();if(d<0){m--;d+=new Date(d2.getFullYear(),d2.getMonth(),0).getDate();}if(m<0){y--;m+=12;}const st=y<14?"Child (<14 - Prohibited Sec 34)":(y<18?"Adolescent (14-18 - Fitness Cert Required)":"Adult (18+ Years)");calcRes.innerHTML='Total: '+y+' Years, '+m+' Months, '+d+' Days | Status: '+st;}

async function toggleUnivAudio(key,btnId,audioId){
  const btn=document.getElementById(btnId);
  if(activeRec&&activeRec.state==="recording"){activeRec.stop();return;}
  try{
    const stream=await navigator.mediaDevices.getUserMedia({audio:true});
    activeChunks=[];activeBlobs[key]=null;activeRec=new MediaRecorder(stream);
    activeRec.ondataavailable=e=>{if(e.data.size>0)activeChunks.push(e.data);};
    activeRec.onstop=()=>{
      activeBlobs[key]=new Blob(activeChunks,{type:"audio/webm"});
      if(key==="ai")recordedAudioBlob=activeBlobs[key];
      const ap=document.getElementById(audioId);ap.src=URL.createObjectURL(activeBlobs[key]);ap.style.display="inline-block";
      btn.innerText="Audio Recorded";btn.style.background="#15803d";stream.getTracks().forEach(t=>t.stop());
    };
    activeRec.start();btn.innerText="Recording... Click to Stop";btn.style.background="#991b1b";
  }catch(e){alert("Allow microphone: "+e.message);}
}

function startUnivSpeech(targetId,lang,btnId){
  const SR=window.SpeechRecognition||window.webkitSpeechRecognition;
  if(!SR)return alert("Please use Google Chrome for voice typing.");
  if(activeSpeech){activeSpeech.stop();activeSpeech=null;return;}
  activeSpeech=new SR();activeSpeech.lang=lang;activeSpeech.continuous=true;activeSpeech.interimResults=false;
  const btn=document.getElementById(btnId),old=btn.innerText,box=document.getElementById(targetId);
  btn.innerText="Listening... Speak now";btn.style.background="#b91c1c";
  activeSpeech.onresult=e=>{for(let i=e.resultIndex;i<e.results.length;i++){if(e.results[i].isFinal)box.value+=(box.value?" ":"")+e.results[i][0].transcript;}};
  activeSpeech.onend=()=>{btn.innerText=old;btn.style.background="";activeSpeech=null;};
  activeSpeech.start();
}

async function generateAI(){
  const fls=document.getElementById("aiAttach")?document.getElementById("aiAttach").files:[];
  if(!facts.value&&!fls.length&&!recordedAudioBlob)return alert("Enter facts, record audio, or attach a file.");
  genBtn.innerText="Generating...";genBtn.disabled=true;
  const fd=new FormData();fd.append("type",docType.value);fd.append("court",courtName.value);fd.append("facts",facts.value);fd.append("custom",customFormat.value);
  for(let i=0;i<fls.length;i++){fd.append("file_"+i,fls[i]);}if(recordedAudioBlob)fd.append("audio",recordedAudioBlob,"voice.webm");
  const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json();
  aiOutput.value=r.text;genBtn.innerText="AI \u09a6\u09bf\u09df\u09c7 \u09a4\u09c8\u09b0\u09bf \u0995\u09b0\u09c1\u09a8";genBtn.disabled=false;
}
async function refineAI(){if(!aiOutput.value||!refineInst.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:refineInst.value})})).json();aiOutput.value=r.text;refineInst.value='';}
async function transAI(lang){if(!aiOutput.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:'Translate accurately into '+lang})})).json();aiOutput.value=r.text;}
async function downloadWord(id,prefix){const text=document.getElementById(id).value;if(!text)return;const r=await(await fetch('/api/docx',{method:'POST',body:JSON.stringify({prefix,text})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function convertDoc(){const f=convFile.files[0];if(!f)return alert('Select file');convBtn.innerText='Converting...';const fd=new FormData();fd.append('file',f);fd.append('target',convTarget.value);const r=await(await fetch('/api/convert',{method:'POST',body:fd})).json();convBtn.innerText='Convert & Download';if(r.file)window.location.href='/download?f='+encodeURIComponent(r.file);else alert(r.error);}

function normBn(s){const b="\u09e6\u09e7\u09e8\u09e9\u09ea\u09eb\u09ec\u09ed\u09ee\u09ef",e="0123456789";return String(s||"").toLowerCase().split("").map(c=>{const i=b.indexOf(c);return i!==-1?e[i]:c;}).join("");}
function toBnDigit(n){const b="\u09e6\u09e7\u09e8\u09e9\u09ea\u09eb\u09ec\u09ed\u09ee\u09ef";return String(n).split("").map(c=>/\\d/.test(c)?b[parseInt(c)]:c).join("");}
function rebuildTableHead(){const hr=document.getElementById("caseHeadRow");if(!hr)return;hr.innerHTML="<th>SL</th><th>Case No</th><th>Plaintiff</th><th>Defendant</th><th>Prev Date</th><th>Next Date</th><th>Purpose</th><th>Court</th><th>Remarks</th>"+customCols.map((c,i)=>'<th style="background:#fef3c7">'+c+' <span style="cursor:pointer;color:#b91c1c" onclick="delCustomCol('+i+')">x</span></th>').join("")+"<th>Action</th>";}
function addCustomCol(){const nm=document.getElementById("newColName").value.trim();if(!nm)return alert("Enter column name");customCols.push(nm);localStorage.setItem("rajib_case_cols",JSON.stringify(customCols));document.getElementById("newColName").value="";renderCasesTable(allCasesData);}

function delCustomCol(i){if(!confirm("Delete column?"))return;customCols.splice(i,1);localStorage.setItem("rajib_case_cols",JSON.stringify(customCols));renderCasesTable(allCasesData);}
async function addBlankRow(){await fetch("/api/k",{method:"POST",body:JSON.stringify({n:"New Case",pl:"",df:"",pd:"",d:"",pur:"",c:"",rem:""})});load();}
async function saveCell(id,field,val){await fetch("/api/k_upd",{method:"POST",body:JSON.stringify({id,field,val})});}
async function saveExtraCell(id,colName,val,exJson){let o={};try{o=JSON.parse(exJson||"{}");}catch(e){}o[colName]=val;await fetch("/api/k_upd",{method:"POST",body:JSON.stringify({id,field:"extra_cols",val:JSON.stringify(o)})});}
function escHtml(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;","\"":"&quot;","'":"&#39;"}[c]));}
function renderCasesTable(list){
  rebuildTableHead();kl.innerHTML="";
  list.forEach((x,idx)=>{
    let ex={};try{ex=JSON.parse(x.extra_cols||"{}");}catch(e){}
    const fields=["case_no","plaintiff","defendant","prev_date","next_date","purpose","court","remarks"];
    const values=[x.case_no,x.plaintiff||x.parties||"",x.defendant,x.prev_date,x.next_date,x.purpose,x.court,x.remarks];
    const cells=values.map((v,i)=>`<td contenteditable="true" ${i===4?'style="color:#b91c1c;font-weight:bold"':''} onblur="saveCell(${Number(x.id)},'${fields[i]}',this.innerText)">${escHtml(v||"")}</td>`).join("");
    const exTds=customCols.map(c=>`<td contenteditable="true" style="background:#fffbeb" data-col="${escHtml(c)}" data-ex="${escHtml(x.extra_cols||"{}")}" onblur="saveExtraCell(${Number(x.id)},this.dataset.col,this.innerText,this.dataset.ex)">${escHtml(ex[c]||"")}</td>`).join("");
    kl.insertAdjacentHTML("beforeend",`<tr><td><b>${toBnDigit(idx+1)}</b></td>${cells}${exTds}<td><button class="save petitionBtn" data-row="${idx}">Petition</button><button class="save red" onclick="delItem('cases',${Number(x.id)})">Del</button></td></tr>`);
  });
  kl.querySelectorAll(".petitionBtn").forEach(btn=>btn.addEventListener("click",()=>{const x=list[Number(btn.dataset.row)];autoPetition(x.case_no||"",x.court||"",(x.plaintiff||"")+" বনাম "+(x.defendant||""),x.purpose||"");}));
}
function filterCases(){
  const q=normBn(document.getElementById("caseSearch").value.trim()),cf=document.getElementById("courtFilter").value,df=normBn(document.getElementById("dateFilter").value.trim());
  renderCasesTable(allCasesData.filter(x=>(!q||normBn((x.case_no||"")+" "+(x.plaintiff||"")+" "+(x.defendant||"")+" "+(x.purpose||"")+" "+(x.court||"")+" "+(x.remarks||"")).includes(q))&&(!cf||(x.court||"")===cf)&&(!df||normBn((x.prev_date||"")+" "+(x.next_date||"")).includes(df))));
}
async function clearAllCases(){if(!confirm("Clear all cases?"))return;await fetch("/api/del",{method:"POST",body:JSON.stringify({tbl:"cases_all",id:0})});load();}
async function addK(){if(!kn.value)return alert("Enter Case No");await fetch("/api/k",{method:"POST",body:JSON.stringify({n:kn.value,pl:kpl.value,df:kdf.value,pd:kpd.value,d:kd.value,pur:kpur.value,c:kc.value,rem:krem.value})});["kn","kpl","kdf","kpd","kd","kpur","kc","krem"].forEach(i=>document.getElementById(i).value="");load();}
async function upCases(){if(!case_file.files.length)return alert("Select file");const b=document.getElementById("impCaseBtn");b.innerText="Importing...";b.disabled=true;const fd=new FormData();fd.append("file",case_file.files[0]);const r=await(await fetch("/api/up_cases",{method:"POST",body:fd})).json();b.innerText="Import All Sheets";b.disabled=false;alert(r.m);load();}

function loadEdImg(){const f=document.getElementById("edFile").files[0];if(!f)return;const rd=new FileReader();rd.onload=e=>{edImg.onload=()=>{edAngle=0;isPassport=false;masks=[];layers=[];selIdx=-1;initCv();renderCanvas();};edImg.src=e.target.result;};rd.readAsDataURL(f);}
function addOvImg(){const f=document.getElementById("ovFile").files[0];if(!f)return;if(!edImg.src)return alert("Select main photo first");const rd=new FileReader();rd.onload=e=>{const im=new Image();im.onload=()=>{layers.push({type:"img",imgObj:im,x:100,y:100,w:140,h:140*(im.height/im.width)});selIdx=layers.length-1;renderCanvas();};im.src=e.target.result;};rd.readAsDataURL(f);}
function addTextLayer(){if(!edImg.src)return alert("Select main photo first");const v=document.getElementById("newTxtInput").value.trim();if(!v)return alert("Enter text");layers.push({type:"txt",text:v,x:80,y:100+(layers.length*30),size:parseInt(document.getElementById("edTextSize").value)||26,color:document.getElementById("edTextColor").value});selIdx=layers.length-1;document.getElementById("newTxtInput").value="";renderCanvas();}
function updateSelected(){if(selIdx>=0&&layers[selIdx]&&layers[selIdx].type==="txt"){layers[selIdx].size=parseInt(document.getElementById("edTextSize").value)||26;layers[selIdx].color=document.getElementById("edTextColor").value;renderCanvas();}}
function resizeSelected(d){if(selIdx<0||!layers[selIdx])return;const l=layers[selIdx];if(l.type==="txt")l.size=Math.max(10,l.size+d);else{const r=l.h/l.w;l.w=Math.max(20,l.w+d);l.h=l.w*r;}renderCanvas();}
function deleteSelected(){if(selIdx<0||!layers[selIdx])return;layers.splice(selIdx,1);selIdx=layers.length-1;renderCanvas();}
function undoAction(){if(eraseMode&&masks.length){masks.pop();renderCanvas();return;}if(layers.length){layers.pop();selIdx=layers.length-1;renderCanvas();}}
function rotEd(d){edAngle=(edAngle+d)%360;renderCanvas();}
function cropPassport(){isPassport=!isPassport;renderCanvas();}
function toggleErase(){eraseMode=!eraseMode;const b=document.getElementById("erBtn");b.innerText="Eraser: "+(eraseMode?"ON":"OFF");b.style.background=eraseMode?"#b91c1c":"#d97706";}
function initCv(){const cv=document.getElementById("edCanvas");if(cv.dataset.pro)return;cv.dataset.pro="1";const pos=e=>{const r=cv.getBoundingClientRect(),cx=e.touches?e.touches[0].clientX:e.clientX,cy=e.touches?e.touches[0].clientY:e.clientY;return{x:(cx-r.left)*(cv.width/r.width),y:(cy-r.top)*(cv.height/r.height)};};cv.onmousedown=cv.ontouchstart=e=>{const p=pos(e);if(eraseMode){dragTarget="er";masks.push({x:p.x,y:p.y,r:parseInt(document.getElementById("brushSize").value)||14,c:document.getElementById("erColor").value});renderCanvas();return;}selIdx=-1;for(let i=layers.length-1;i>=0;i--){const l=layers[i];if(l.type==="img"&&p.x>=l.x-20&&p.x<=l.x+l.w+20&&p.y>=l.y-20&&p.y<=l.y+l.h+20){selIdx=i;dragTarget="layer";break;}if(l.type==="txt"&&p.x>=l.x-20&&p.x<=l.x+(l.text.length*l.size*0.7)+30&&p.y>=l.y-l.size-15&&p.y<=l.y+20){selIdx=i;dragTarget="layer";break;}}renderCanvas();};cv.onmousemove=cv.ontouchmove=e=>{if(!dragTarget)return;e.preventDefault();const p=pos(e);if(dragTarget==="er")masks.push({x:p.x,y:p.y,r:parseInt(document.getElementById("brushSize").value)||14,c:document.getElementById("erColor").value});else if(dragTarget==="layer"&&selIdx>=0){layers[selIdx].x=p.x-(layers[selIdx].w?layers[selIdx].w/2:40);layers[selIdx].y=p.y-(layers[selIdx].h?layers[selIdx].h/2:0);}renderCanvas();};window.onmouseup=window.ontouchend=()=>{dragTarget=null;};}
function renderCanvas(forExport=false){if(!edImg.src)return;const cv=document.getElementById("edCanvas"),ctx=cv.getContext("2d");cv.style.display="block";const br=brRange.value,ct=ctRange.value,sm=scanMode.value;brVal.innerText=br;ctVal.innerText=ct;if(isPassport){cv.width=cv.height=300;const s=Math.min(edImg.width,edImg.height);ctx.filter='brightness('+br+'%) contrast('+ct+'%) '+(sm==="none"?"":sm);ctx.drawImage(edImg,(edImg.width-s)/2,(edImg.height-s)/2,s,s,0,0,300,300);}else{const rad=edAngle*Math.PI/180,sw=Math.abs(edAngle)%180!==0;cv.width=sw?edImg.height:edImg.width;cv.height=sw?edImg.width:edImg.height;ctx.save();ctx.translate(cv.width/2,cv.height/2);ctx.rotate(rad);ctx.filter='brightness('+br+'%) contrast('+ct+'%) '+(sm==="none"?"":sm);ctx.drawImage(edImg,-edImg.width/2,-edImg.height/2);ctx.restore();}ctx.filter="none";masks.forEach(m=>{ctx.fillStyle=m.c||"#fff";ctx.beginPath();ctx.arc(m.x,m.y,m.r||14,0,Math.PI*2);ctx.fill();});layers.forEach((l,idx)=>{if(l.type==="img"&&l.imgObj){ctx.drawImage(l.imgObj,l.x,l.y,l.w,l.h);if(!forExport&&idx===selIdx){ctx.strokeStyle="#2563eb";ctx.lineWidth=2;ctx.strokeRect(l.x-3,l.y-3,l.w+6,l.h+6);}}else if(l.type==="txt"){ctx.font='bold '+l.size+'px sans-serif';ctx.fillStyle=l.color;ctx.fillText(l.text,l.x,l.y);if(!forExport&&idx===selIdx){const w=ctx.measureText(l.text).width;ctx.strokeStyle="#2563eb";ctx.lineWidth=2;ctx.strokeRect(l.x-4,l.y-l.size,w+8,l.size+8);}}});}
function dlEd(){const cv=document.getElementById("edCanvas");if(cv.style.display==="none")return alert("Select photo");renderCanvas(true);const a=document.createElement("a");a.download="Edited_"+Date.now()+".jpg";a.href=cv.toDataURL("image/jpeg",0.9);a.click();renderCanvas(false);}

async function verifyNid(){const f=document.getElementById("nidVerifyFile").files[0];if(!f)return alert("Select NID photo");const btn=document.getElementById("nidVerBtn");btn.innerText="Verifying...";btn.disabled=true;const img=new Image(),rd=new FileReader();rd.onload=e=>{img.onload=()=>{const cv=document.getElementById("nidFaceCanvas"),ctx=cv.getContext("2d");ctx.clearRect(0,0,140,160);ctx.drawImage(img,img.width*0.04,img.height*0.24,img.width*0.26,img.height*0.56,0,0,140,160);};img.src=e.target.result;};rd.readAsDataURL(f);const fd=new FormData();fd.append("file",f);const r=await(await fetch("/api/verify_nid",{method:"POST",body:fd})).json();document.getElementById("nidCardBox").style.display="block";document.getElementById("nidVerText").innerText=r.report;btn.innerText="NID তথ্য পড়ুন (সরকারি যাচাই নয়)";btn.disabled=false;}

async function scanDoc(){if(!ocr_file.files.length)return alert('Select file');ocrBtn.innerText='Scanning...';const fd=new FormData();fd.append('file',ocr_file.files[0]);const r=await(await fetch('/api/ocr',{method:'POST',body:fd})).json();if(r.name)cn.value=r.name;if(r.license)ct.value=r.license;if(r.owner)co.value=r.owner;if(r.nid)cnid.value=r.nid;if(r.address)ca.value=r.address;ocrBtn.innerText='Scan Doc';}
async function genSafetyPack(){const cname=document.getElementById("sc_cname").value.trim();if(!cname&&!sc_company.value)return alert("Enter Company Name");const btn=document.getElementById("scBtn");btn.innerText="Generating...";const fd=new FormData();fd.append("cid",sc_company.value||"");fd.append("cname",cname);fd.append("caddr",document.getElementById("sc_caddr").value);fd.append("md",document.getElementById("sc_md").value);fd.append("date",document.getElementById("sc_date").value);fd.append("mdate",document.getElementById("sc_meeting_date").value);fd.append("mgmt",document.getElementById("sc_mgmt").value);fd.append("wreps",document.getElementById("sc_wrk_reps").value);const ex=document.getElementById("sc_excel").files[0];if(ex)fd.append("excel",ex);const r=await(await fetch("/api/safety_pack",{method:"POST",body:fd})).json();btn.innerText="Download Safety Committee Pack (.docx)";if(r.file)window.location.href="/download?f="+encodeURIComponent(r.file);}
async function genDifeBulk(){if(!dife_file.files.length)return alert('Select file');const fd=new FormData();fd.append('court',dife_court.value);fd.append('inspector',dife_inspector.value);fd.append('file',dife_file.files[0]);const r=await(await fetch('/api/dife_bulk',{method:'POST',body:fd})).json();if(r.file)window.location.href='/download?f='+encodeURIComponent(r.file);else alert(r.error);}
async function genRegisters(){const ex=document.getElementById("reg_excel").files[0];if(!ex&&!reg_company.value)return alert("Select Excel file");const btn=document.getElementById("regBtn");btn.innerText="Generating...";const fd=new FormData();fd.append("cid",reg_company.value||"");fd.append("cname",document.getElementById("reg_comp_name").value);fd.append("caddr",document.getElementById("reg_comp_addr").value);fd.append("holiday",reg_holiday.value);fd.append("time",reg_time.value);fd.append("dfood",document.getElementById("reg_food").value);fd.append("dconv",document.getElementById("reg_conv").value);fd.append("dmed",document.getElementById("reg_med").value);if(ex)fd.append("excel",ex);if(photo_zip.files.length)fd.append("zip",photo_zip.files[0]);const r=await(await fetch("/api/registers",{method:"POST",body:fd})).json();btn.innerText="Download ID Cards & Letters (.docx)";if(r.file)window.location.href="/download?f="+encodeURIComponent(r.file);else alert(r.error);}
async function genPolicy(){const btn=document.getElementById("polBtn");btn.innerText="Generating...";const fd=new FormData();fd.append("type","Company Service Rules / HR Policy");fd.append("court","DIFE");fd.append("facts","Company: "+pol_comp.value+"\nTerms: "+pol_extra.value);fd.append("custom","");const f=document.getElementById("polFile").files[0];for(let i=0;i<fls.length;i++){fd.append("file_"+i,fls[i]);}if(activeBlobs["pol"])fd.append("audio",activeBlobs["pol"],"pol.webm");const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json();polOutput.value=r.text;btn.innerText="Generate Policy";}
async function genLimaAI(){const btn=document.getElementById("limaBtn");btn.innerText="Generating...";const fd=new FormData();fd.append("type","Government LIMA (DIFE) Portal Form Data");fd.append("court","LIMA Portal");fd.append("facts","Info:\n"+limaBox.value+"\nExtra:\n"+document.getElementById("limaNotes").value);fd.append("custom","");const f=document.getElementById("limaFile").files[0];for(let i=0;i<fls.length;i++){fd.append("file_"+i,fls[i]);}if(activeBlobs["lima"])fd.append("audio",activeBlobs["lima"],"lima.webm");const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json();limaBox.value=r.text;btn.innerText="Generate LIMA Data";}
function showLimaData(){const c=allCompanies.find(x=>x.id==lima_company.value);if(c)limaBox.value="Company: "+c.name+"\nAddress: "+c.address+"\nLicense: "+c.trade_license;}
function autoPetition(cno,crt,prt,pur){document.querySelector('.tab').click();docType.value="সময়ের আবেদন / হাজিরার দরখাস্ত";courtName.value=crt;facts.value="Case No: "+cno+"\nParties: "+prt+"\nPurpose: "+pur;generateAI();}
async function runAutoCheck(){const r=await(await fetch('/api/check_tomorrow')).json();alert(r.msg);loadAutoPets();}
async function loadAutoPets(){const r=await(await fetch('/api/auto_pets')).json();autoPetList.innerHTML=r.length?"":"No auto petitions for tomorrow yet.";r.forEach(x=>autoPetList.innerHTML+='<div style="background:#fff;padding:8px;border:1px solid #cbd5e1;margin-bottom:6px"><b>'+(x.case_no||"")+' ('+(x.next_date||"")+')</b><textarea style="min-height:90px">'+(x.draft||"")+'</textarea></div>');}
async function delItem(tbl,id){if(!confirm('Delete item?'))return;await fetch('/api/del',{method:'POST',body:JSON.stringify({tbl,id})});load();}
async function load(){
  const r=await(await fetch('/api/all')).json();allCompanies=r.c||[];allCasesData=r.k||[];
  const sels=['ec','sc_company','reg_company','lima_company'].map(i=>document.getElementById(i));
  const companyRows=allCompanies.map(x=>`<tr><td>${x.id}</td><td>${escHtml(x.name)}</td><td>${escHtml(x.owner_name||'')}</td><td>${escHtml(x.address||'')}</td><td>${escHtml(x.trade_license||'')}</td><td><button class="save red" data-company-delete="${x.id}">Del</button></td></tr>`).join('');cl.innerHTML=companyRows;
  sels.forEach(sel=>{if(sel)sel.innerHTML=allCompanies.map(x=>`<option value="${x.id}">${escHtml(x.name)}</option>`).join('');});
  cl.querySelectorAll('[data-company-delete]').forEach(b=>b.addEventListener('click',()=>delItem('companies',Number(b.dataset.companyDelete))));
  const cf=document.getElementById('courtFilter');if(cf){const cs=[...new Set(allCasesData.map(x=>x.court).filter(Boolean))];cf.innerHTML='<option value="">All Courts</option>'+cs.map(c=>`<option value="${escHtml(c)}">${escHtml(c)}</option>`).join('');}
  renderCasesTable(allCasesData);await loadE();showLimaData();loadAutoPets();
}
async function addC(){if(!cn.value)return alert('Enter company name');await fetch('/api/c',{method:'POST',body:JSON.stringify({n:cn.value,a:ca.value,t:ct.value,o:co.value,nid:cnid.value})});cn.value=ca.value=ct.value=co.value=cnid.value='';load();}
async function loadE(){el.innerHTML='';if(!ec.value){allEmployees=[];return;}allEmployees=await(await fetch('/api/e?cid='+encodeURIComponent(ec.value))).json();filterEmployees();}
function filterEmployees(){const q=normBn((document.getElementById('empSearch')?.value||'').trim());const rows=(allEmployees||[]).filter(x=>!q||normBn([x.name,x.employee_id,x.designation,x.department,x.joining_date,x.salary].join(' ')).includes(q));const count=document.getElementById('empCount');if(count)count.innerText=`মোট ${allEmployees.length} জনের মধ্যে ${rows.length} জন পাওয়া গেছে`;el.innerHTML=rows.map(x=>`<tr><td>${escHtml(x.name)}</td><td>${escHtml(x.designation)}</td><td><b>${escHtml(x.employee_id)}</b></td><td>${escHtml(x.department)}</td><td>${escHtml(x.joining_date)}</td><td>${escHtml(x.salary||'')}</td><td><button class="save red" data-employee-delete="${x.id}">Del</button></td></tr>`).join('');el.querySelectorAll('[data-employee-delete]').forEach(b=>b.addEventListener('click',()=>delItem('employees',Number(b.dataset.employeeDelete))));}
async function upE(){if(!ec.value||!ef.files.length)return alert('Select file');const fd=new FormData();fd.append('cid',ec.value);fd.append('file',ef.files[0]);const r=await(await fetch('/api/up',{method:'POST',body:fd})).json();alert(r.m);loadE();}
async function dlLocalBackup(){const bk=await(await fetch("/api/export_backup")).json();const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([JSON.stringify(bk,null,2)],{type:"application/json"}));a.download="Backup_"+new Date().toISOString().slice(0,10)+".json";a.click();}
function upLocalRestore(){const f=document.getElementById("restFile").files[0];if(!f)return alert("Select file");const rd=new FileReader();rd.onload=async()=>{await fetch("/api/import_backup",{method:"POST",body:rd.result});alert("Restored!");load();};rd.readAsText(f);}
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
            self.send_error(410, "OTP service is not configured.")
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
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            pv = str(d.get("p","")).strip().translate(str.maketrans("০১২৩৪৫৬৭৮৯","0123456789"))
            saved = str(get_setting("password")).strip().translate(str.maketrans("০১২৩৪৫৬৭৮৯","0123456789"))
            self.j({"ok": bool(saved) and verify_password(pv, saved)})
        elif self.path == "/api/photo":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("UPDATE settings SET v=? WHERE k='photo'", (d.get("img", ""),)); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/pass":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            if d.get("p") and not verify_password(d.get("old_p", ""), get_setting("password")):
                con.close(); return self.j({"ok": 0})
            if d.get("p"): con.execute("UPDATE settings SET v=? WHERE k='password'", (hash_password(d["p"]),))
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
            if d.get("wp"): con.execute("UPDATE settings SET v=? WHERE k='wa_phone'",(clean(d["wp"]),))
            if d.get("wk"): con.execute("UPDATE settings SET v=? WHERE k='wa_key'",(clean(d["wk"]),))
            if d.get("c"): con.execute("UPDATE settings SET v=? WHERE k='tg_chat'", (clean(d["c"]),))
            con.execute("UPDATE settings SET v=? WHERE k='auto_msg_on'", (clean(d.get("on", "1")),))
            con.execute("UPDATE settings SET v=? WHERE k='auto_msg_hour'", (clean(d.get("hr", "17")),))
            con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/del":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if d["tbl"] in ("companies", "employees", "cases"):
                con = db(); con.execute(f"DELETE FROM {d['tbl']} WHERE id=?", (d["id"],)); con.commit(); con.close()
            elif d["tbl"] == "cases_all":
                con = db(); con.execute("DELETE FROM cases"); con.commit(); con.close()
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
            for k_mp, val_mp in mp.items():
                if k_mp.startswith("file") and val_mp[1]:
                    fn_up, raw = val_mp; low = fn_up.lower()
                    if low.endswith(".docx"):
                        d_in = Document(io.BytesIO(raw))
                        extra_doc_text += f"\n[{fn_up} - Word]:\n" + "\n".join([p.text for p in d_in.paragraphs if p.text.strip()])
                    elif low.endswith(".xlsx"):
                        import openpyxl; wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
                        extra_doc_text += f"\n[{fn_up} - Excel]:\n" + "\n".join([" | ".join([clean(c) for c in r]) for r in list(wb.active.iter_rows(values_only=True))[:100]])
                    elif low.endswith(".csv"):
                        extra_doc_text += f"\n[{fn_up} - CSV]:\n" + raw.decode("utf-8-sig", errors="ignore")[:8000]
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
            prompt = "শুধু ছবিতে দৃশ্যমান তথ্য OCR করে পড়ুন; সরকারি ডাটাবেজে যাচাই বা কার্ডের সত্যতা নিশ্চিত করবেন না in clean Bangla: নাম (বাংলা ও ইংরেজি), পিতা/স্বামীর নাম, মাতার নাম, জন্মতারিখ, NID নম্বর, বর্তমান বয়স (আজকের তারিখ অনুযায়ী কত বছর কত মাস), বাংলাদেশ শ্রম আইন ২০০৬ অনুযায়ী ১৮+ প্রাপ্তবয়স্ক কি না, এবং ছবিতে দৃশ্যমান অস্পষ্টতা/অসামঞ্জস্যের পর্যবেক্ষণ। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না।"
            self.j({"report": ask_ai(prompt, b64)})

        elif self.path == "/api/ocr":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            ans = ask_ai("Extract trade license or NID info and return ONLY JSON with keys: name, license, owner, nid, address.", base64.b64encode(mp["file"][1]).decode())
            try: self.j(json.loads(ans.replace("```json", "").replace("```", "").strip()))
            except: self.j({"address": ans})
        elif self.path == "/api/safety_pack":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            cid = mp["cid"][1].decode() if "cid" in mp else ""
            cname = clean(mp["cname"][1].decode()) if "cname" in mp else ""
            caddr = clean(mp["caddr"][1].decode()) if "caddr" in mp else ""
            md_name = clean(mp["md"][1].decode()) if "md" in mp else "ব্যবস্থাপনা পরিচালক"
            dt = clean(mp["date"][1].decode()) if "date" in mp else ""
            mdt = clean(mp["mdate"][1].decode()) if "mdate" in mp else ""
            mgmt = clean(mp["mgmt"][1].decode()) if "mgmt" in mp else ""
            wreps = clean(mp["wreps"][1].decode()) if "wreps" in mp else ""

            emps = []
            if "excel" in mp and mp["excel"][1]:
                fn_up, raw = mp["excel"]
                if fn_up.lower().endswith(".csv"): rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
                else:
                    import openpyxl; wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True); rows = list(wb.active.iter_rows(values_only=True))
                for r in rows[1:]:
                    if r and len(r) >= 2 and clean(r[1]):
                        emps.append({"employee_id": clean(r[1]), "name": clean(r[2]) if len(r)>2 else clean(r[1]), "designation": clean(r[3]) if len(r)>3 else ""})
            elif cid:
                con = db(); row_c = con.execute("SELECT * FROM companies WHERE id=?", (cid,)).fetchone()
                if row_c and not cname: cname = row_c["name"]; caddr = caddr or row_c["address"]
                emps = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (cid,)).fetchall()]; con.close()

            el = "\n".join([f"{i+1}. নাম: {e['name']} | কার্ড নং: {e['employee_id']} | পদবি: {e['designation']} | স্বাক্ষর: ____________" for i, e in enumerate(emps)]) or "১. __________________ | কার্ড নং: ______ | পদবি: ________ | স্বাক্ষর: ________"
            txt = f"""সংযুক্তি-১: ব্যবস্থাপনা পরিচালকের কমিটি গঠনের নির্দেশপত্র
প্রতিষ্ঠান: {cname}, ঠিকানা: {caddr}
তারিখ: {dt}
বরাবর, মহাব্যবস্থাপক (প্রশাসন), {cname}।
বিষয়: বাংলাদেশ শ্রম আইন, ২০০৬-এর ৯০(ক) ধারা এবং বাংলাদেশ শ্রম বিধিমালা, ২০১৫-এর ৮১-৮৫ বিধি মোতাবেক সেফটি কমিটি গঠন প্রসঙ্গে।
মহোদয়, অত্র কারখানার শ্রমিকদের পেশাগত স্বাস্থ্য ও কর্মপরিবেশের নিরাপত্তা নিশ্চিতকল্পে অবিলম্বে মালিকপক্ষ ও শ্রমিকপক্ষের সমান সংখ্যক প্রতিনিধি সমন্বয়ে একটি সেফটি কমিটি গঠনের নির্দেশ প্রদান করা হইল।
স্বাক্ষর: {md_name} (ব্যবস্থাপনা পরিচালক)
---PAGE_BREAK---
সংযুক্তি-২: শ্রমিকদের প্রতি প্রতিনিধি মনোনয়নের চাহিদাপত্র ও মনোনয়ন ফরম
প্রতিষ্ঠান: {cname} | তারিখ: {dt}
অত্র কারখানার সকল শ্রমিকের অবগতির জন্য জানানো যাইতেছে যে, সেফটি কমিটিতে শ্রমিক প্রতিনিধি মনোনয়নের লক্ষ্যে আগ্রহী প্রার্থীদের আগামী ৩ কার্যদিবসের মধ্যে নিম্নোক্ত ফরমে আবেদন দাখিল করার জন্য অনুরোধ করা হইল।
[মনোনয়ন ফরম: প্রার্থীর নাম, কার্ড নং, পদবি, বিভাগ, প্রস্তাবকের নাম ও স্বাক্ষর, সমর্থকের নাম ও স্বাক্ষর]
---PAGE_BREAK---
সংযুক্তি-৩: শ্রমিকদের আলোচনাসভা ও উপস্থিত শ্রমিকদের তালিকা (খসড়া ফরম; প্রকৃত উপস্থিতি ও স্বাক্ষর পূরণযোগ্য) ({cname})
তারিখ: {dt}
{el}
---PAGE_BREAK---
সংযুক্তি-৪ ও ৫: মনোনীত শ্রমিক প্রতিনিধিদের আবেদনপত্র ও চূড়ান্ত তালিকা প্রকাশের নোটিশ
শ্রমিকপক্ষের নির্বাচিত/মনোনীত প্রতিনিধিগণ:
{wreps}
---PAGE_BREAK---
সংযুক্তি-৬: মালিকপক্ষের প্রতিনিধি মনোনয়ন অফিস আদেশ
প্রতিষ্ঠান: {cname} | তারিখ: {dt}
মালিকপক্ষের প্রতিনিধিগণ (সভাপতি ও সদস্য):
{mgmt}
---PAGE_BREAK---
সংযুক্তি-৭: সেফটি কমিটির প্রথম সভার নোটিশ ও কার্যবিবরণী (সভা অনুষ্ঠিত হওয়ার পর প্রকৃত সিদ্ধান্ত পূরণযোগ্য) (তফসিল-৪ [বিধি ৮৫ দ্রষ্টব্য] সহ)
সভার তারিখ: {mdt} | স্থান: {cname} সম্মেলন কক্ষ।
আলোচ্যসূচি ও সিদ্ধান্তসমূহ:
১। তফসিল-৪ [বিধি ৮৫ দ্রষ্টব্য] অনুযায়ী সেফটি কমিটির দায়িত্ব ও কর্তব্যসমূহ পাঠ ও অনুমোদন (দুর্ঘটনা প্রতিরোধ, অগ্নিনির্বাপণ মহড়া, প্রাথমিক চিকিৎসা ব্যবস্থা, বৈদ্যুতিক ও যান্ত্রিক নিরাপত্তা পরিদর্শন)।
২। সভা অনুষ্ঠিত হলে প্রকৃত সিদ্ধান্ত, দায়িত্বপ্রাপ্ত ব্যক্তি ও সময়সীমা এখানে লিখতে হবে: __________________।
[এই অংশটি সভা অনুষ্ঠিত হওয়ার আগে পূরণ বা স্বাক্ষর করা যাবে না।]
---PAGE_BREAK---
সংযুক্তি-৮: কলকারখানা ও প্রতিষ্ঠান পরিদর্শন অধিদপ্তরে (DIFE) প্রেরণের ফরওয়ার্ডিং পত্র
তারিখ: {mdt}
বরাবর, উপ-মহাপরিদর্শক, কলকারখানা ও প্রতিষ্ঠান পরিদর্শন অধিদপ্তর (DIFE)।
বিষয়: {cname} ({caddr}) এর সেফটি কমিটি গঠন ও প্রথম সভার কার্যবিবরণী প্রেরণ প্রসঙ্গে।
মহোদয়, বাংলাদেশ শ্রম আইন, ২০০৬-এর ৯০(ক) ধারা ও শ্রম বিধিমালা, ২০১৫-এর ৮১-৮৫ বিধি মোতাবেক গঠিত সেফটি কমিটির কাগজপত্র (সংযুক্তি ১ হইতে ৭) প্রকৃতপক্ষে গঠিত কমিটি ও অনুষ্ঠিত সভার সত্যায়িত তথ্য যাচাই সাপেক্ষে সদয় অবগতি/প্রযোজ্য ব্যবস্থা গ্রহণের জন্য প্রেরণ করা হইল।"""
            self.j({"file": make_docx("সেফটি কমিটি গঠন প্যাকেজ (৮টি সংযুক্তি ও তফসিল-৪ সহ)", txt, "Safety_Committee_Pack")})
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
        elif self.path == "/api/k_upd":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if d.get("field") in ("case_no","plaintiff","defendant","prev_date","next_date","purpose","court","remarks","extra_cols"):
                con = db(); con.execute(f"UPDATE cases SET {d['field']}=? WHERE id=?", (clean(d.get("val","")), d["id"])); con.commit(); con.close()
            self.j({"ok": 1})
        
        elif self.path == "/api/k_upd":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if d.get("field") in ("case_no","plaintiff","defendant","prev_date","next_date","purpose","court","remarks","extra_cols"):
                con = db(); con.execute(f"UPDATE cases SET {d['field']}=? WHERE id=?", (clean(d.get("val","")), d["id"])); con.commit(); con.close()
            self.j({"ok": 1})

        elif self.path == "/api/k":

            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            con.execute("INSERT INTO cases(case_no,court,plaintiff,defendant,prev_date,next_date,purpose,remarks) VALUES(?,?,?,?,?,?,?,?)", (clean(d["n"]), clean(d["c"]), clean(d.get("pl","")), clean(d.get("df","")), clean(d.get("pd","")), clean(d["d"]), clean(d.get("pur","")), clean(d.get("rem",""))))
            con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/up_cases":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"]))); fn_up, raw = mp["file"]
            try:
                sheets_rows = []
                if fn_up.lower().endswith(".csv"): sheets_rows.append(("CSV", list(csv.reader(raw.decode("utf-8-sig").splitlines()))))
                else:
                    import openpyxl; wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
                    for sname in wb.sheetnames: sheets_rows.append((sname, list(wb[sname].iter_rows(values_only=True))))
                def fmt_c(v):
                    if v is None: return ""
                    if hasattr(v, "strftime"): return v.strftime("%d/%m/%Y")
                    s = clean(v); return s[:-2] if s.endswith(".0") else s
                con = db(); cnt = 0
                for sname, rows in sheets_rows:
                    ix = {"no": 3, "crt": 9, "pl": 4, "df": 5, "prev": 7, "nxt": 8, "rem": None, "pur": 6, "side": 2}
                    for r in rows:
                        if not r: continue
                        cells = [fmt_c(c) for c in r]
                        if all(not c for c in cells): continue
                        low = [c.lower() for c in cells]
                        if any("মামলা" in c or "case" in c for c in low):
                            fn = lambda ks, ex=[]: next((i for i, h in enumerate(low) if any(k in h for k in ks) and not any(e in h for e in ex)), None)
                            ix = {"side": fn(["পক্ষে","side"]), "no": fn(["মামলা","case"],["ফোন","মোবাইল"]), "pl": fn(["বাদী","plaintiff"]), "df": fn(["বিবদী","বিবাদী","defendant"]), "pur": fn(["অবস্থা","বিষয়","ধার্য","purpose"]), "prev": fn(["তারিখ","date","পূর্ব"],["পরব","next"]), "nxt": fn(["পরব","next"]), "crt": fn(["আদালত","court"]), "rem": fn(["মন্তব্য","remark","note"])}
                            continue
                        cno = cells[ix["no"]] if ix["no"] is not None and ix["no"] < len(cells) else ""
                        if not cno or cno.isdigit(): continue
                        gv = lambda k: cells[ix[k]] if ix[k] is not None and ix[k] < len(cells) else ""
                        crt = gv("crt") or next((c for c in cells if "শ্রম আদালত" in c or "court" in c.lower()), "") or (sname if "শ্রম আদালত" in sname else "")
                        side, pl = gv("side"), gv("pl")
                        if side and pl: pl = f"{pl} ({side})"
                        elif side: pl = side
                        rem = gv("rem") or (sname if len(sheets_rows) > 1 else "")
                        con.execute("INSERT INTO cases(case_no,court,plaintiff,defendant,prev_date,next_date,purpose,remarks) VALUES(?,?,?,?,?,?,?,?)", (cno, crt, pl, gv("df"), gv("prev"), gv("nxt"), gv("pur"), rem))
                        cnt += 1
                con.commit(); con.close()
                self.j({"m": f"মোট {len(sheets_rows)}টি শিট থেকে {cnt}টি মামলা ইমপোর্ট হয়েছে (কলাম ও ডুপ্লিকেট একবার যাচাই করুন)।"})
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
                    
                    if v("i") and con.execute("SELECT 1 FROM employees WHERE company_id=? AND employee_id=?", (cid, v("i"))).fetchone():
                        continue
                    con.execute("INSERT INTO employees(company_id,name,designation,employee_id,department,joining_date,salary) VALUES(?,?,?,?,?,?,?)", (cid, v("n"), v("d"), v("i"), v("dp"), v("j"), v("s"))); cnt += 1
                con.commit(); con.close(); self.j({"m": f"{cnt} জন ইমপোর্ট হয়েছে!"})
            except Exception as e: self.j({"m": str(e)})

if __name__ == "__main__":
    threading.Thread(target=bg_scheduler, daemon=True).start()
    port = int(os.environ.get("PORT", 8510))
    print(f"Verified Final App running on port {port}")
    ThreadingHTTPServer(("0.0.0.0", port), H).serve_forever()
