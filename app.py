import sqlite3, csv, json, io, os, urllib.request, urllib.parse, base64, zipfile, random, email, email.policy, time, threading, hashlib, hmac, secrets
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse
from datetime import datetime, timedelta, date
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("RAJIB_DATA") or os.path.join(os.path.expanduser("~"), "RajibAssistantData")
OLD_DATA = os.path.join(BASE_DIR, "data")
if not os.path.exists(os.path.join(DATA_DIR, "rajib_assistant.db")) and os.path.exists(os.path.join(OLD_DATA, "rajib_assistant.db")):
    import shutil; shutil.copytree(OLD_DATA, DATA_DIR, dirs_exist_ok=True)
OUT_DIR = os.path.join(BASE_DIR, "generated_docs")
os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(OUT_DIR, exist_ok=True)
DB = os.path.join(DATA_DIR, "rajib_assistant.db")

def db():
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    con.execute("CREATE TABLE IF NOT EXISTS settings(k TEXT PRIMARY KEY, v TEXT)")
    for k, v in [("password",""),("phone",""),("gemini_key",""),("groq_key",""),("or_key",""),("photo",""),("cover_photo",""),("tg_token",""),("tg_chat",""),("auto_msg_on","0"),("auto_msg_hour","17"),("local_only","0"),("free_first","1"),("paid_fallback","0"),("wa_phone",""),("wa_key",""),("wa_phone",""),("wa_key","")]:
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


# Provider cooldowns: rate-limit/quota failures temporarily skip that provider.
_AI_COOLDOWN = {}

def offline_legal_engine(prompt):
    return ("[অফলাইন AI অনুপলব্ধ] কোনো স্থানীয় AI মডেল চালু নেই এবং কোনো ক্লাউড AI সংযুক্ত নেই। "
            "আইনি তথ্য, ধারা, নজির বা আদালতে দাখিলযোগ্য খসড়া অনুমান করে তৈরি করা হয়নি। "
            "Ollama ইনস্টল করে একটি মডেল চালু করুন অথবা অনুমোদিত AI provider-এর API key দিন।")

LAST_ERRS = []
try:  # Mac/Android-এ সার্টিফিকেট ত্রুটি এড়াতে
    import ssl, certifi
    _ctx = ssl.create_default_context(); _ctx.load_verify_locations(certifi.where())
    urllib.request.install_opener(urllib.request.build_opener(urllib.request.HTTPSHandler(context=_ctx)))
except Exception: pass
def explain(e):
    for key, msg in (("CERTIFICATE", "সার্টিফিকেট সমস্যা"), ("401", "API key ভুল"), ("403", "অনুমতি নেই বা key ভুল"), ("API key not valid", "API key ভুল"), ("400", "অনুরোধ বা key গ্রহণ হয়নি"), ("404", "মডেল পাওয়া যায়নি"), ("429", "ফ্রি কোটা শেষ"), ("Connection refused", "সেবাটি চালু নেই"), ("urlopen error", "ইন্টারনেট সংযোগ হয়নি"), ("timed out", "সময় শেষ")):
        if key in e: return msg + " — " + e[:150]
    return e[:180]
def test_ai():
    names = ["gemini", "groq", "openrouter", "ollama", "openai", "claude"]
    keys = {"gemini": "gemini_key", "groq": "groq_key", "openrouter": "or_key", "openai": "oai_key", "claude": "cld_key"}
    out = []
    for n in names:
        if n in keys and not get_setting(keys[n]): out.append(n + ": key দেওয়া নেই"); continue
        _AI_COOLDOWN.clear(); LAST_ERRS.clear(); used = []
        ask_ai("শুধু OK লেখো", skip=tuple(x for x in names if x != n), used=used)
        out.append(n + (": ✅ চালু" if used else ": ❌ " + (" | ".join(explain(x) for x in LAST_ERRS[-1:]) or "চেষ্টা হয়নি (সেটিংসে বন্ধ, অথবা মডেল নেই)")))
    return "\n".join(out)
def ask_ai(prompt, image_b64=None, mime_type="image/jpeg", skip=(), used=None):
    gem_key = os.environ.get("GEMINI_API_KEY") or get_setting("gemini_key")
    oai_key = os.environ.get("OPENAI_API_KEY") or get_setting("oai_key")
    cld_key = os.environ.get("ANTHROPIC_API_KEY") or get_setting("cld_key")
    groq_key = os.environ.get("GROQ_API_KEY") or get_setting("groq_key")
    or_key = os.environ.get("OPENROUTER_API_KEY") or get_setting("or_key")
    errs = []

    def try_openai():
        if not oai_key or (image_b64 and not mime_type.startswith("image/")): return None
        try:
            content = [{"type": "text", "text": prompt}, {"type": "image_url", "image_url": {"url": f"data:{mime_type};base64,{image_b64}"}}] if image_b64 else prompt
            req = urllib.request.Request("https://api.openai.com/v1/chat/completions", data=json.dumps({"model": "gpt-4o", "messages": [{"role": "user", "content": content}]}).encode(), headers={"Content-Type": "application/json", "Authorization": f"Bearer {oai_key}"})
            with urllib.request.urlopen(req, timeout=90) as resp: return json.loads(resp.read())["choices"][0]["message"]["content"]
        except Exception as e: errs.append(f"ChatGPT: {e}")

    def try_claude():
        if not cld_key or (image_b64 and not mime_type.startswith("image/")): return None
        try:
            content = [{"type": "image", "source": {"type": "base64", "media_type": mime_type, "data": image_b64}}, {"type": "text", "text": prompt}] if image_b64 else prompt
            req = urllib.request.Request("https://api.anthropic.com/v1/messages", data=json.dumps({"model": "claude-sonnet-5-6", "max_tokens": 4096, "messages": [{"role": "user", "content": content}]}).encode(), headers={"Content-Type": "application/json", "x-api-key": cld_key, "anthropic-version": "2023-06-01"})
            with urllib.request.urlopen(req, timeout=90) as resp: return json.loads(resp.read())["content"][0]["text"]
        except Exception as e: errs.append(f"Claude: {e}")

    def try_gemini():
        if not gem_key: return None
        mdls = ["gemini-2.5-flash", "gemini-2.0-flash"]
        try:
            with urllib.request.urlopen("https://generativelanguage.googleapis.com/v1beta/models?key=" + urllib.parse.quote(gem_key), timeout=8) as lr:
                live = [m["name"].split("/")[-1] for m in json.loads(lr.read().decode()).get("models", []) if "generateContent" in m.get("supportedGenerationMethods", []) and "flash" in m["name"].lower() and "tts" not in m["name"].lower() and "image" not in m["name"].lower()]
                if live: mdls = sorted(live, reverse=True)[:3]
        except: pass
        for mdl in mdls:
            try:
                u = "https://generativelanguage.googleapis.com/v1beta/models/" + f"{mdl}:generateContent?key={urllib.parse.quote(gem_key)}"
                parts = [{"text": prompt}]
                if image_b64: parts.append({"inline_data": {"mime_type": mime_type, "data": image_b64}})
                req = urllib.request.Request(u, data=json.dumps({"contents": [{"parts": parts}]}).encode("utf-8"), headers={"Content-Type": "application/json"})
                with urllib.request.urlopen(req, timeout=90) as resp:
                    return json.loads(resp.read().decode("utf-8"))["candidates"][0]["content"]["parts"][0]["text"]
            except Exception as e: errs.append(f"Gemini({mdl}): {e}")

    def try_groq():
        if not groq_key or image_b64: return None
        try:
            req = urllib.request.Request("https://api.groq.com/openai/v1/chat/completions", data=json.dumps({"model": "openai/gpt-oss-120b", "messages": [{"role": "user", "content": prompt}]}).encode(), headers={"Content-Type": "application/json", "User-Agent": "RajibAssistant/1.0", "Authorization": f"Bearer {groq_key}"})
            with urllib.request.urlopen(req, timeout=60) as resp: return json.loads(resp.read())["choices"][0]["message"]["content"]
        except Exception as e: errs.append(f"Groq: {e}")

    def try_openrouter():
        if not or_key or image_b64: return None
        try:
            req = urllib.request.Request("https://openrouter.ai/api/v1/chat/completions", data=json.dumps({"model": "openrouter/free", "messages": [{"role": "user", "content": prompt}]}).encode(), headers={"Content-Type": "application/json", "Authorization": f"Bearer {or_key}"})
            with urllib.request.urlopen(req, timeout=60) as resp: return json.loads(resp.read())["choices"][0]["message"]["content"]
        except Exception as e: errs.append(f"OpenRouter: {e}")

    def try_ollama():
        if image_b64: return None
        try:
            base = "http://127.0.0.1:11434"
            with urllib.request.urlopen(base + "/api/tags", timeout=5) as resp: have = [m["name"] for m in json.loads(resp.read())["models"]]
            model = next((m for m in ["qwen3.5:4b", "qwen2.5:3b", "qwen2.5:7b"] if m in have), have[0] if have else None)
            if not model: return None
            req = urllib.request.Request(base + "/api/generate", data=json.dumps({"model": model, "prompt": prompt, "stream": False}).encode(), headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=300) as resp: return json.loads(resp.read()).get("response", "")
        except Exception as e: errs.append(f"Ollama: {e}")

    prompt = "সতর্কতা: আইন/সংশোধনী/বিধির সর্বশেষ পাঠ স্বাধীনভাবে যাচাই ছাড়া নিশ্চিত দাবি করবে না। কোনো ধারা, বিধি, তফসিল, ফরম বা নজির বানাবে না; অনিশ্চিত হলে [যাচাই করুন] লিখবে।\n" + prompt
    # Free-first cascade: free-tier cloud endpoints, then local Ollama; paid APIs
    # are considered only when the user explicitly enables paid fallback.
    if get_setting("local_only") == "1":
        order = [try_ollama]
    elif get_setting("free_first") == "1":
        order = [try_gemini, try_groq, try_openrouter, try_ollama]
        if get_setting("paid_fallback") == "1": order += [try_openai, try_claude]
    else:
        order = [try_openai, try_claude, try_gemini, try_groq, try_openrouter, try_ollama]
    now = time.time()
    for provider in order:
        pname = provider.__name__[4:]
        if pname in skip: continue
        if _AI_COOLDOWN.get(pname, 0) > now: continue
        err_count = len(errs)
        ans = provider()
        if ans and ans.strip():
            if used is not None: used.append(pname)
            return ans
        # Rate limit / exhausted quota errors are skipped for one hour, so the
        # next request starts with another provider instead of repeatedly failing.
        LAST_ERRS.extend(errs[err_count:]); del LAST_ERRS[:-8]
        own_errors = " ".join(errs[err_count:]).lower()
        if any(token in own_errors for token in ("429", "quota", "rate limit", "resource_exhausted", "too many requests", "insufficient_quota")):
            _AI_COOLDOWN[pname] = now + 3600
    return offline_legal_engine(prompt)

MARK = "=== যাচাই প্রতিবেদন (Word ফাইলে যাবে না) ==="
def verified_draft(task, b64=None, mime="image/jpeg"):
    task = "অত্যাবশ্যক তথ্য (পক্ষ, তারিখ, অভিযোগ পাঠানোর তারিখ ইত্যাদি) না থাকলে খসড়া না লিখে 'প্রশ্ন:' দিয়ে সেগুলো জিজ্ঞেস করো।\n" + task
    used1=[]; LAST_ERRS.clear(); _AI_COOLDOWN.clear()
    draft=ask_ai(task,b64,mime,used=used1)
    if not used1:
        return "[খসড়া তৈরি হয়নি]\nকারণ:\n" + ("\n".join(explain(x) for x in LAST_ERRS) or "কোনো API key দেওয়া নেই এবং Ollama চালু নেই।")
    review_prompt=("তুমি প্রথম খসড়ার কঠোর দ্বিতীয়-ধাপ পর্যালোচক। তথ্য ও নথির সঙ্গে অসামঞ্জস্য, ভুল/অনিশ্চিত ধারা-বিধি-ফরম, এখতিয়ার, তামাদি, প্রার্থনা, পক্ষের পরিচয়, অঙ্কের হিসাব, অনুপস্থিত সংযুক্তি এবং স্ববিরোধ খুঁজে বের করো। কোনো নতুন তথ্য বা নজির বানাবে না। প্রতিটি বিষয় ‘সমস্যা/কেন/কী যাচাই দরকার’ আকারে দাও।\n\nমূল নির্দেশনা:\n"+task+"\n\nপ্রথম খসড়া:\n"+draft)
    used2=[]
    review=ask_ai(review_prompt,skip=(used1[0],),used=used2)
    if not used2:
        # If only one provider is configured (e.g. local Ollama), still perform a separate review pass.
        review=ask_ai(review_prompt,used=used2)
    if not used2:
        return draft+"\n\n[Three-Step Verification অসম্পূর্ণ: দ্বিতীয় ধাপের পর্যালোচনা চালানো যায়নি।]"
    final_prompt=("তৃতীয় ধাপ: দ্বিতীয় ধাপের পর্যালোচনা বিবেচনা করে চূড়ান্ত খসড়া সংশোধন করো। মূল তথ্য/নথিতে নেই এমন কিছু যোগ করবে না। কোনো আইন, ধারা, বিধি, তফসিল, ফরম বা নজির নিশ্চিত না হলে [যাচাই করুন] লিখবে। অমীমাংসিত তথ্যের জন্য [তথ্য প্রয়োজন] রাখবে। শুধু খসড়া ও শেষে সংক্ষিপ্ত ‘যাচাই-বাকি’ তালিকা দাও।\n\nমূল নির্দেশনা:\n"+task+"\n\nপ্রথম খসড়া:\n"+draft+"\n\nদ্বিতীয় ধাপের পর্যালোচনা:\n"+review)
    used3=[]
    final=ask_ai(final_prompt,skip=tuple(set(used1+used2)),used=used3)
    if not used3:
        # Third pass can use the same configured model, but is clearly labelled as same-model review.
        final=ask_ai(final_prompt,used=used3)
    if not used3: final=draft
    providers=f"ধাপ-১: {used1[0]} | ধাপ-২: {used2[0]} | ধাপ-৩: {used3[0] if used3 else 'ব্যর্থ'}"
    independent="তিনটি ভিন্ন provider ব্যবহার হয়েছে।" if len(set(used1+used2+used3))>=3 else "একই provider-এর ধারাবাহিক তিন ধাপ; এটি স্বাধীন আইনজীবী/সরকারি উৎস যাচাই নয়।"
    note=f"{providers}\n{independent}\nAI review; সরকারি গেজেট/আইনের মূল পাঠ বা আদালতের নথির স্বাধীন যাচাই নয়।"
    if b64: note+="\nসংযুক্ত ছবির/PDF-এর প্রথম ধাপের পাঠ পরবর্তী review-তে কেবল লিখিত সারাংশ হিসেবে ব্যবহৃত হয়েছে।"
    return final+"\n\n"+MARK+"\n"+note+"\n\nদ্বিতীয় ধাপের পর্যবেক্ষণ:\n"+review

def make_docx(title, content, prefix="Doc", img_zip_bytes=None):
    content = content.split(MARK)[0].rstrip()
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
    "অভিযোগ/ত্রুটি প্রতিপালন সংক্রান্ত আবেদন": "মোকাম: {court}\nবি.এল.এ. (ফৌজদারী) মামলা নং- ______/______\nরাষ্ট্র/অভিযোগকারী .................. বাদী\n-বনাম-\n[আসামীর নাম, পদবি ও প্রতিষ্ঠানের পরিচয়] .................. আসামী\n\nবিষয়: অভিযোগের জবাব/প্রতিপালন সংক্রান্ত আবেদন (প্রযোজ্য ক্ষেত্রে)।\n১। অভিযোগপত্র/পরিদর্শন প্রতিবেদনের নির্দিষ্ট দফা ও প্রাসঙ্গিক তথ্য উল্লেখ করুন।\n২। বাস্তবে যে সংশোধন/প্রতিপালন করা হয়েছে, তার তারিখ ও সমর্থক নথি সংযুক্ত করুন।\n৩। কোনো দোষ স্বীকার, দায় স্বীকার বা আইনগত স্বীকারোক্তি কেবল মক্কেলের স্পষ্ট নির্দেশ ও আইনজীবীর পরামর্শে পৃথকভাবে বিবেচ্য; স্বয়ংক্রিয়ভাবে যুক্ত করা যাবে না।\n৪। প্রযোজ্য আইন, আদালতের এখতিয়ার ও প্রার্থনা যাচাই করে পূরণ করুন।\nইতি, তাং-",
    "জামিনের দরখাস্ত (Bail Petition)": "মোকাম: {court}\nবি.এল.এ. (ফৌজদারী) মামলা নং- ______/______\nরাষ্ট্র .................. বাদী\n-বনাম-\n[আসামীর নাম ও পদবি] .................. আসামী\n\nবিষয়: জামিনে মুক্তিলাভের জন্য আবেদন।\n১। আসামির পরিচয়, ঠিকানা ও মামলায় নির্দিষ্ট ভূমিকা নথি অনুযায়ী উল্লেখ করুন।\n২। অভিযোগের প্রকৃতি, প্রযোজ্য দণ্ডবিধান এবং অপরাধটি জামিনযোগ্য/অজামিনযোগ্য কি না বর্তমান আইনে যাচাই করুন।\n৩। পলায়নের ঝুঁকি, সাক্ষী/প্রমাণে প্রভাব, পূর্বের হাজিরা ও ব্যক্তিগত পরিস্থিতির প্রকৃত তথ্য দিন।\n৪। জামিনের আইনগত ভিত্তি ও প্রার্থনা সংশ্লিষ্ট আদালতের ক্ষমতা/শর্ত অনুযায়ী পূরণ করুন।\nইতি, তাং-",
    "জামিননামা": "মোকাম: {court}\nমামলা নং- ______/______\nআসামি ও জামিনদারের পরিচয়, ঠিকানা, মুচলেকার অঙ্ক এবং শর্ত আদালতের বর্তমান নির্ধারিত ফরম/আদেশ অনুযায়ী পূরণযোগ্য।\nদাখিলের আগে সংশ্লিষ্ট আদালতের প্রচলিত ফরম ও আদেশ যাচাই করুন।",
    "নথি উপস্থাপনের (Put-up) আবেদন": "মোকাম: {court}\nবি.এল.এ. (______) মামলা নং- ______/______\n..................বাদী -বনাম- ..................আসামী\nবিষয়: জরুরি শুনানির জন্য নথি উপস্থাপনের (Put-up) আবেদন। মূল নথি সেরেস্তা হইতে বিজ্ঞ আদালতে উপস্থাপনপূর্বক সংযুক্ত দরখাস্তটি শুনানির জন্য গ্রহণের প্রার্থনা।\nইতি, তাং-",
    "বিবিধ (ক্ষতিপূরণ) মামলার আরজি": "মোকাম: {court}\nবি এল এ [বিবিধ (ক্ষতিপূরণ)] মামলা নং- ______ / ______\nআইনি ভিত্তি: দুর্ঘটনার প্রকৃতি, শ্রমিকের শ্রেণি, নিয়োগকর্তার দায়, ক্ষতিপূরণের ধরন, প্রযোজ্য তফসিল এবং তামাদি অনুসারে বর্তমান আইন/বিধি যাচাই করে সঠিক ধারা বসাতে হবে।\nঅনুচ্ছেদসমূহ: ১। চাকরির বিবরণ ও শ্রমিকের মর্যাদা, ২। কর্মকালীন দুর্ঘটনা ও চিকিৎসা ব্যয়, ৩। দুর্ঘটনা/নোটিশ/রিপোর্টের বিবরণ (প্রযোজ্য বিধান যাচাই), ৪। DIFE প্রক্রিয়া/আপোষের ফল (প্রযোজ্য হলে), ৫। তামাদি ও এখতিয়ার, ৬। নালিশের কারণ, ৭। পাওনা ও ক্ষতিপূরণের সুনির্দিষ্ট হিসাব (তফসিল ছক), ৮। প্রার্থনা ও ৯। সত্যপাঠ।"
}

def send_whatsapp(t):
    wp,wk=get_setting("wa_phone"),get_setting("wa_key")
    if wp and wk:
        try: import urllib.parse; urllib.request.urlopen(f"https://api.callmebot.com/whatsapp.php?phone={wp}&text={urllib.parse.quote(t[:1500])}&apikey={wk}",timeout=20)
        except: pass

def send_telegram(text):
    tok = get_setting("tg_token"); cid = get_setting("tg_chat")
    if not tok or not cid: return
    try:
        u = "https://api.telegram.org" + f"/bot{tok}/sendMessage"
        urllib.request.urlopen(urllib.request.Request(u, data=json.dumps({"chat_id": cid, "text": text[:4000]}).encode("utf-8"), headers={"Content-Type": "application/json"}), timeout=15)
    except: pass

LOCK = threading.Lock()
TOKEN = secrets.token_urlsafe(32)
def process_tomorrow_cases():
    with LOCK: return _tomorrow()
def _tomorrow():
    tmr_dt = bd_now() + timedelta(days=1)
    tmr = tmr_dt.strftime("%Y-%m-%d")
    date_forms = (tmr, tmr_dt.strftime("%d/%m/%Y"), tmr_dt.strftime("%d-%m-%Y"))
    con = db(); rows = [x for x in con.execute("SELECT * FROM cases") if pdate(x["next_date"]) == tmr_dt.date()]; created = 0
    for r in rows:
        if not con.execute("SELECT id FROM auto_petitions WHERE case_no=? AND next_date=?", (r["case_no"], tmr)).fetchone():
            draft = ask_ai(f"বাংলাদেশ শ্রম আইন ২০০৬, CPC ও CrPC অনুযায়ী আগামীকাল ({tmr}) ধার্য তারিখের জন্য পূর্ণাঙ্গ দরখাস্ত তৈরি করো। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না।\nমামলা নং: {r['case_no']}\nআদালত: {r['court']}\nপক্ষগণ: {r['plaintiff']} বনাম {r['defendant']}\nধার্য বিষয়: {r['purpose']}")
            if draft.startswith("[OFFLINE"): draft = "[খসড়া তৈরি হয়নি: AI সংযোগ নেই]"
            con.execute("INSERT INTO auto_petitions(case_no,next_date,draft,created_at) VALUES(?,?,?,?)", (r["case_no"], tmr, draft, datetime.now().isoformat()))
            created += 1
    con.commit(); con.close()
    return created

BN = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")
def pdate(v):
    v = clean(v).translate(BN)
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y"):
        try: return datetime.strptime(v, f).date()
        except ValueError: pass
def wa_digest(force=False):
    with LOCK:
        now = bd_now(); late = now.hour >= int(get_setting("auto_msg_hour") or 17)
        # সন্ধ্যায় ল্যাপটপ বন্ধ থাকলে পরদিন সকালে সেদিনের তালিকা যাবে
        day = (now + timedelta(days=1 if late or force else 0)).date()
        phone = "".join(c for c in get_setting("wa_phone").translate(BN) if c.isdigit())
        if phone.startswith("01"): phone = "88" + phone
        key = get_setting("wa_key")
        if not phone or not key: return "WhatsApp নম্বর ও API key দিন।"
        con = db()
        try:
            if not force and con.execute("SELECT 1 FROM settings WHERE k=? AND v='1'", (f"sent_{day}",)).fetchone(): return "আগেই পাঠানো হয়েছে।"
            rows = [r for r in con.execute("SELECT * FROM cases") if pdate(r["next_date"]) == day]
            if not rows: return f"{day:%d/%m/%Y} তারিখে কোনো মামলা নেই।"
            lines = [f"{i}. {r['case_no']} | {r['court'] or ''} | {r['purpose'] or ''}" for i, r in enumerate(rows, 1)]
            parts = [lines[i:i+10] for i in range(0, len(lines), 10)]
            for n, part in enumerate(parts, 1):
                text = f"{day:%d/%m/%Y} তারিখের মামলা: মোট {len(rows)}টি ({n}/{len(parts)})\n" + "\n".join(part)
                u = "https://api.callmebot.com/whatsapp.php?" + urllib.parse.urlencode({"phone": phone, "text": text, "apikey": key})
                with urllib.request.urlopen(u, timeout=30) as resp: body = resp.read().decode("utf-8", "ignore").lower()
                if "error" in body or "invalid" in body: return "CallMeBot বার্তা গ্রহণ করেনি।"
            con.execute("INSERT OR REPLACE INTO settings(k,v) VALUES(?,'1')", (f"sent_{day}",)); con.commit()
            return f"{len(rows)}টি মামলার তালিকা পাঠানোর অনুরোধ গৃহীত।"
        except Exception: return "পাঠানো যায়নি। ইন্টারনেট যাচাই করুন।"
        finally: con.close()
def pdf_chunks(raw, size=4):
    from pypdf import PdfReader, PdfWriter
    rd = PdfReader(io.BytesIO(raw)); n = len(rd.pages)
    if n > 100: raise ValueError("একবারে সর্বোচ্চ ১০০ পৃষ্ঠা দিন।")
    for a in range(0, n, size):
        w = PdfWriter()
        for p in rd.pages[a:a+size]: w.add_page(p)
        out = io.BytesIO(); w.write(out)
        yield f"{a+1}-{min(a+size, n)}", out.getvalue()
def case_excel(name, raw):
    low = name.lower()
    text_chunks=[]
    if low.endswith(".pdf"):
        from pypdf import PdfReader
        reader=PdfReader(io.BytesIO(raw))
        if len(reader.pages)>100: raise ValueError("একবারে সর্বোচ্চ ১০০ পৃষ্ঠা দিন।")
        extracted=[pg.extract_text() or "" for pg in reader.pages]
        chunks=[]
        text_chunks=[(str(i+1), x) for i,x in enumerate(extracted) if x.strip()]
        if any(not x.strip() for x in extracted):
            from pypdf import PdfWriter
            for i, page in enumerate(reader.pages):
                if extracted[i].strip(): continue
                writer=PdfWriter(); writer.add_page(page); buf=io.BytesIO(); writer.write(buf)
                chunks.append((str(i+1),buf.getvalue()))
        mime="application/pdf"
    else: mime, chunks = ("image/png" if low.endswith(".png") else ("image/webp" if low.endswith(".webp") else "image/jpeg")), [("1", raw)]
    prompt = 'Extract every legal case on every page. Return ONLY a JSON array of objects with keys case_no, court, company_name, owner_name, address, phone, page. Copy only what is printed; never guess a phone number. Use "" if missing. Return [] if there are no cases.'
    found, failed, seen = [], [], set()
    for pages, txt in text_chunks:
        ans=ask_ai(prompt + f" Page {pages} extracted text follows; preserve original printed information only:\n" + txt[:16000])
        try:
            items=json.loads(ans[ans.index("["):ans.rindex("]")+1])
            for it in items:
                row={k:clean(it.get(k)) for k in ("case_no","court","company_name","owner_name","address","phone","page")}
                row["page"]=row["page"] or pages
                key=tuple(row[k] for k in ("case_no","court","company_name"))
                if any(key) and key not in seen: seen.add(key); found.append(row)
        except Exception: failed.append(pages)
    for pages, part in chunks:
        ans = ask_ai(prompt + f" These are pages {pages} of the original document. Blurry text must be marked uncertain; never guess a phone number.", base64.b64encode(part).decode(), mime)
        try:
            items = json.loads(ans[ans.index("["):ans.rindex("]")+1]) if not ans.startswith("[AI") else None
            if items is None: raise ValueError
            for it in items:
                row = {k: clean(it.get(k)) for k in ("case_no","court","company_name","owner_name","address","phone","page")}
                key = tuple(row[k] for k in ("case_no","court","company_name"))
                if any(key) and key not in seen: seen.add(key); found.append(row)
        except Exception: failed.append(pages)
    if not found: return {"error": "কোনো মামলা পড়া যায়নি। Gemini API key, ইন্টারনেট ও ফাইল যাচাই করুন।"}
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "মামলা"
    ws.append(["SL","মামলা নং","আদালত","কোম্পানি","মালিক/MD","ঠিকানা","নথিতে লেখা ফোন (অনুমান নয়)","পৃষ্ঠা","Google ফোন সার্চ","Bing ফোন সার্চ","যাচাই (হ্যাঁ/না)"])
    for i, r in enumerate(found, 1):
        ws.append([i, r["case_no"], r["court"], r["company_name"], r["owner_name"], r["address"], r["phone"], r["page"], "Google" if r["company_name"] else "", "Bing" if r["company_name"] else "", ""])
        for c in ws[ws.max_row][1:8]: c.data_type = "s"
        if r["company_name"]:
            query=urllib.parse.quote(r["company_name"] + " " + r["address"] + " Bangladesh phone")
            ws.cell(ws.max_row, 9).hyperlink = "https://www.google.com/search?q=" + query
            ws.cell(ws.max_row, 10).hyperlink = "https://www.bing.com/search?q=" + query
    for col, width in zip("ABCDEFGHIJK", (6,18,24,30,22,40,18,8,16,16,14)): ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    if failed: ws.append(["", "যেসব পৃষ্ঠা পড়া যায়নি: " + ", ".join(failed)])
    xn = f"Cases_Companies_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"; wb.save(os.path.join(OUT_DIR, xn))
    return {"file": xn, "count": len(found), "failed": ", ".join(failed)}
def _mp_text(mp, key, default=""):
    try: return clean(mp[key][1].decode("utf-8", "replace"))
    except Exception: return default

def next_working_day(start_value, weekly_holiday="শুক্রবার", days_ahead=1):
    """Return a proposed working date; it is never represented as an actual meeting date."""
    start = pdate(start_value) if start_value else bd_now().date()
    if not start: start = bd_now().date()
    target = start
    remaining = max(1, min(int(days_ahead or 1), 60))
    holiday_map = {"শুক্রবার": 4, "Friday": 4, "শনিবার": 5, "Saturday": 5, "রবিবার": 6, "Sunday": 6}
    off = holiday_map.get(weekly_holiday, 4)
    while remaining:
        target += timedelta(days=1)
        if target.weekday() != off: remaining -= 1
    return target.strftime("%d/%m/%Y")

def parse_rows_from_excel(raw, filename):
    low = filename.lower()
    if low.endswith(".csv"):
        return list(csv.reader(raw.decode("utf-8-sig", "replace").splitlines()))
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    return list(wb.active.iter_rows(values_only=True))

def _header_index(headers, candidates):
    for i, h in enumerate(headers):
        t = clean(h).lower().replace(" ", "").replace("_", "")
        if any(c.lower().replace(" ", "").replace("_", "") in t for c in candidates): return i
    return None

def extract_employee_rows(filename, raw):
    """Extract employee fields from Excel/CSV, Word, text PDF, scanned PDF or image.
    AI extraction is explicitly treated as a draft requiring human review.
    """
    low = filename.lower(); rows = []
    if low.endswith((".xlsx", ".csv")):
        rows = parse_rows_from_excel(raw, filename)
        if not rows: return []
        heads = [clean(x) for x in rows[0]]
        ix = {
            "name": _header_index(heads, ["name", "workername", "নাম", "শ্রমিকেরনাম"]),
            "designation": _header_index(heads, ["designation", "পদবি", "কাজেরধরন"]),
            "employee_id": _header_index(heads, ["employeeid", "empid", "id", "আইডি", "কর্মীনং"]),
            "department": _header_index(heads, ["department", "বিভাগ"]),
            "joining_date": _header_index(heads, ["joiningdate", "joindate", "যোগদানেরতারিখ"]),
            "salary": _header_index(heads, ["salary", "wage", "মজুরি", "বেতন"]),
            "father_name": _header_index(heads, ["father", "পিতারনাম"]),
            "dob": _header_index(heads, ["dob", "birth", "জন্মতারিখ"]),
            "address": _header_index(heads, ["address", "ঠিকানা"]),
            "phone": _header_index(heads, ["phone", "mobile", "মোবাইল", "ফোন"]),
        }
        if ix["name"] is None: raise ValueError("Excel/CSV-তে নামের কলাম শনাক্ত হয়নি। প্রথম সারিতে কলামের শিরোনাম দিন।")
        out=[]
        for r in rows[1:]:
            if not r: continue
            item={k: clean(r[i]) if i is not None and i<len(r) else "" for k,i in ix.items()}
            if item.get("name"): out.append(item)
        return out
    if low.endswith(".docx"):
        doc = Document(io.BytesIO(raw)); txt = "\n".join([x.text for x in doc.paragraphs] + [" | ".join(clean(c.text) for c in row.cells) for table in doc.tables for row in table.rows])
        if not txt.strip(): raise ValueError("Word ফাইলে পাঠযোগ্য লেখা পাওয়া যায়নি।")
        prompt = "নিচের Word নথি থেকে কর্মীদের তথ্য বের করুন। শুধুমাত্র JSON array দিন; প্রতিটি object-এর keys: name,employee_id,designation,department,joining_date,salary,father_name,dob,address,phone. কোনো তথ্য অনুমান করবেন না; অনুপস্থিত হলে খালি string.\n" + txt[:24000]
        ans=ask_ai(prompt); return _parse_employee_json(ans)
    if low.endswith(".pdf"):
        from pypdf import PdfReader
        reader=PdfReader(io.BytesIO(raw)); txt="\n".join((pg.extract_text() or "") for pg in reader.pages[:100])
        if txt.strip():
            ans=ask_ai("নিচের PDF টেক্সট থেকে কর্মীদের তথ্য বের করুন। ONLY JSON array; keys: name,employee_id,designation,department,joining_date,salary,father_name,dob,address,phone. কোনো তথ্য অনুমান নয়; অনুপস্থিত হলে খালি string.\n"+txt[:30000])
        else:
            if len(reader.pages)>100: raise ValueError("একবারে সর্বোচ্চ ১০০ পৃষ্ঠা PDF দিন।")
            chunks=list(pdf_chunks(raw, 3)); all_items=[]
            for page_range, part in chunks:
                ans=ask_ai("এই স্ক্যান করা PDF পৃষ্ঠাগুলো থেকে কর্মীদের তথ্য পড়ুন। ONLY JSON array; keys: name,employee_id,designation,department,joining_date,salary,father_name,dob,address,phone. ঝাপসা/অস্পষ্ট তথ্য অনুমান করবেন না; খালি string দিন। পৃষ্ঠা "+page_range, base64.b64encode(part).decode(), "application/pdf")
                all_items.extend(_parse_employee_json(ans))
            return all_items
        return _parse_employee_json(ans)
    if low.endswith((".png", ".jpg", ".jpeg", ".webp")):
        mime = "image/png" if low.endswith(".png") else ("image/webp" if low.endswith(".webp") else "image/jpeg")
        ans=ask_ai("ছবির তালিকা থেকে কর্মীদের তথ্য বের করুন। ONLY JSON array; keys: name,employee_id,designation,department,joining_date,salary,father_name,dob,address,phone. কোনো অস্পষ্ট তথ্য অনুমান নয়; খালি string দিন।", base64.b64encode(raw).decode(), mime)
        return _parse_employee_json(ans)
    raise ValueError("সমর্থিত ফাইল: XLSX, CSV, DOCX, PDF, PNG, JPG, WEBP")

def _parse_employee_json(ans):
    try:
        a=ans.find("["); b=ans.rfind("]")
        if a<0 or b<a: raise ValueError
        data=json.loads(ans[a:b+1])
        if not isinstance(data,list): raise ValueError
        out=[]
        for x in data:
            if not isinstance(x,dict): continue
            item={k:clean(x.get(k,"")) for k in ("name","employee_id","designation","department","joining_date","salary","father_name","dob","address","phone")}
            if item["name"]: out.append(item)
        return out
    except Exception: raise ValueError("ফাইল থেকে কর্মী-তথ্য নির্ভরযোগ্যভাবে পড়া যায়নি। ফাইল পরিষ্কার করুন বা Excel/CSV ব্যবহার করুন।")

def build_compliance_pack(company, employees, holiday, work_time, allowances, image_zip=None):
    doc=Document()
    for sec in doc.sections:
        sec.top_margin=Inches(.65); sec.bottom_margin=Inches(.65); sec.left_margin=Inches(.75); sec.right_margin=Inches(.75)
    img_map={}
    if image_zip:
        try:
            with zipfile.ZipFile(io.BytesIO(image_zip)) as zf:
                for name in zf.namelist():
                    if not name.endswith("/"): img_map[os.path.splitext(os.path.basename(name))[0].lower()]=zf.read(name)
        except Exception: pass
    cname=clean(company.get("name")); caddr=clean(company.get("address"))
    def heading(t):
        p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run(t); r.bold=True; r.font.name="Nikosh"; r.font.size=Pt(14)
    def para(t):
        p=doc.add_paragraph(str(t));
        for r in p.runs: r.font.name="Nikosh"; r.font.size=Pt(10.5)
    heading("শ্রমিক পরিচয়পত্র, নিয়োগপত্র ও সার্ভিস বই প্রস্তুত প্যাকেজ")
    para(f"প্রতিষ্ঠান: {cname}\nঠিকানা: {caddr}\nসাপ্তাহিক ছুটি: {holiday} | কর্মসময়: {work_time}\nভাতা (প্রদত্ত তথ্য): খাদ্য {allowances.get('food','')} | যাতায়াত {allowances.get('conv','')} | চিকিৎসা {allowances.get('med','')}")
    para("সতর্কতা: এটি তথ্যভিত্তিক খসড়া প্যাকেজ। বর্তমান শ্রম আইন/বিধিমালার নির্ধারিত ফরম, শ্রেণি, মজুরি ও শর্ত যাচাই করে অনুমোদিত ব্যক্তি স্বাক্ষর করবেন।")
    for i,e in enumerate(employees,1):
        doc.add_page_break(); heading(f"ফরম-৬ / পরিচয়পত্রের খসড়া — {i}")
        t=doc.add_table(rows=0, cols=2); t.style="Table Grid"
        for k,v in [("প্রতিষ্ঠান",cname),("শ্রমিকের নাম",e.get("name")),("আইডি নং",e.get("employee_id")),("পদবি",e.get("designation")),("বিভাগ",e.get("department")),("যোগদানের তারিখ",e.get("joining_date")),("রক্ত/জন্মতথ্য",e.get("dob")),("ঠিকানা",e.get("address")),("মোবাইল",e.get("phone"))]:
            c=t.add_row().cells; c[0].text=k; c[1].text=clean(v)
        img=img_map.get(clean(e.get("employee_id")).lower())
        if img:
            try: doc.add_paragraph().add_run().add_picture(io.BytesIO(img), width=Inches(1.0))
            except Exception: pass
        para("কর্তৃপক্ষের স্বাক্ষর ও সিল: ____________________    ইস্যুর তারিখ: ______________")
        doc.add_page_break(); heading("নিয়োগপত্রের খসড়া")
        para(f"তারিখ: __________\nপ্রাপক: {e.get('name','')}\nপদবি: {e.get('designation','')} | বিভাগ: {e.get('department','')}\nপ্রতিষ্ঠান: {cname}, {caddr}\nযোগদানের তারিখ: {e.get('joining_date','')}\nমাসিক মজুরি/বেতন: {e.get('salary','')}\nখাদ্য ভাতা: {allowances.get('food','')} | যাতায়াত: {allowances.get('conv','')} | চিকিৎসা: {allowances.get('med','')}\nকর্মসময়: {work_time} | সাপ্তাহিক ছুটি: {holiday}\n\nআপনাকে উপরোক্ত পদে নিয়োগের প্রস্তাব প্রদান করা হলো। চাকরির শর্ত, প্রবেশন, মজুরি, ছুটি, শৃঙ্খলা, অবসান ও অন্যান্য সুবিধা প্রযোজ্য আইন ও প্রতিষ্ঠানের বৈধ নীতিমালা অনুযায়ী পৃথকভাবে পূরণ ও যাচাই করতে হবে।\n\nশ্রমিকের সম্মতি/স্বাক্ষর: ____________    নিয়োগকর্তার স্বাক্ষর: ____________")
        doc.add_page_break(); heading("ফরম-৭ — সার্ভিস বইয়ের খসড়া")
        para(f"নাম: {e.get('name','')}\nআইডি: {e.get('employee_id','')}\nপিতা/মাতা: {e.get('father_name','')}\nজন্মতারিখ: {e.get('dob','')}\nঠিকানা: {e.get('address','')}\nপদবি/বিভাগ: {e.get('designation','')} / {e.get('department','')}\nযোগদানের তারিখ: {e.get('joining_date','')}\nমজুরি: {e.get('salary','')}\nচাকরির পরিবর্তন/পদোন্নতি/ছুটি/শাস্তি/প্রশিক্ষণ/মজুরি পরিবর্তনের রেকর্ড: (প্রকৃত নথি অনুযায়ী পূরণীয়)\nশ্রমিকের স্বাক্ষর: ____________    কর্তৃপক্ষ: ____________")
    doc.add_page_break(); heading("ফরম-৮ — শ্রমিক রেজিস্টারের সারসংক্ষেপ")
    tbl=doc.add_table(rows=1, cols=8); tbl.style="Table Grid"
    for c,v in zip(tbl.rows[0].cells,["ক্রম","নাম","আইডি","পদবি","বিভাগ","যোগদান","মজুরি","মোবাইল"]): c.text=v
    for i,e in enumerate(employees,1):
        cells=tbl.add_row().cells
        vals=[i,e.get("name",""),e.get("employee_id",""),e.get("designation",""),e.get("department",""),e.get("joining_date",""),e.get("salary",""),e.get("phone","")]
        for c,v in zip(cells,vals): c.text=clean(v)
    para("প্রস্তুতকারীর স্বাক্ষর: ____________    যাচাইকারীর স্বাক্ষর: ____________")
    fn=f"Compliance_Forms_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"; doc.save(os.path.join(OUT_DIR,fn))
    import openpyxl
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="Worker Register"
    keys=["name","employee_id","designation","department","joining_date","salary","father_name","dob","address","phone"]
    ws.append(["নাম","আইডি","পদবি","বিভাগ","যোগদান","মজুরি","পিতা/মাতা","জন্মতারিখ","ঠিকানা","মোবাইল"])
    for e in employees: ws.append([e.get(k,"") for k in keys])
    for col,w in zip("ABCDEFGHIJ",[24,16,20,18,16,14,22,16,36,16]): ws.column_dimensions[col].width=w
    ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
    xn=f"Worker_Register_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"; wb.save(os.path.join(OUT_DIR,xn))
    return fn,xn

def make_dife_plaint(row, court, inspector, default_memo, default_date, default_owner, default_manager, default_violations):
    cname=clean(row.get("company_name") or row.get("company") or row.get("name"))
    address=clean(row.get("address")); owner=clean(row.get("owner_name") or default_owner)
    manager=clean(row.get("manager_name") or default_manager)
    memo=clean(row.get("memo_no") or row.get("memorandum") or default_memo)
    inspect=clean(row.get("inspection_date") or row.get("date") or default_date)
    violation_list=[]
    for i in range(1,11):
        v=clean(row.get(f"violation_{i}") or row.get(f"finding_{i}"))
        if not v and i<=len(default_violations): v=default_violations[i-1]
        violation_list.append(v)
    legal=clean(row.get("sections") or row.get("legal_sections"))
    lines=["মোকাম: "+clean(court),"বাংলাদেশ শ্রম আইন, ২০০৬ ও প্রযোজ্য বিধিমালার অধীন ফৌজদারি অভিযোগ/আরজির খসড়া", "", "বাদী/অভিযোগকারী: "+clean(inspector),"বিবাদী/অভিযুক্ত প্রতিষ্ঠান: "+cname,"ঠিকানা: "+address,"মালিক/ব্যবস্থাপকের নাম: "+owner+" / "+manager,"স্মারক নম্বর: "+memo,"পরিদর্শনের তারিখ: "+inspect,"", "১। বাদী/পরিদর্শক কর্তৃক দায়িত্ব পালনের প্রাসঙ্গিক পরিচয় ও ক্ষমতার বিবরণ: [নথি অনুযায়ী পূরণীয়]।", "২। পরিদর্শনের স্থান, তারিখ, সময় এবং পরিদর্শনের আইনগত ভিত্তি: [পরিদর্শন নথি অনুযায়ী পূরণীয়]।", "৩। অভিযুক্ত প্রতিষ্ঠানের নিয়ন্ত্রণ/মালিকানা/ব্যবস্থাপনা সম্পর্কিত তথ্য: [নথি অনুযায়ী পূরণীয়]।", "৪। পরিদর্শনে চিহ্নিত লঙ্ঘনসমূহ নিম্নরূপ (প্রতিটি দফার প্রমাণ ও প্রযোজ্য ধারা যাচাই করে পূরণ করতে হবে):", ""]
    for i,v in enumerate(violation_list,1): lines.append(f"{i}. লঙ্ঘনের বিবরণ: {v or '[তথ্য সংযুক্ত হয়নি]'} | প্রযোজ্য ধারা/বিধি: [যাচাই করুন] | প্রমাণ/সংযুক্তি: [উল্লেখ করুন]")
    lines += ["", "৫। স্মারক/নোটিশ জারির তারিখ, জবাব/প্রতিপালন এবং পুনঃপরিদর্শনের ফল: [নথি অনুযায়ী পূরণীয়]।", "৬। অভিযোগের তামাদি, আদালতের এখতিয়ার, অভিযুক্তের সুনির্দিষ্ট ভূমিকা এবং অপরাধের উপাদান: দাখিলের পূর্বে যাচাই আবশ্যক।", "৭। সংযুক্তি: পরিদর্শন প্রতিবেদন, স্মারক/নোটিশ, জবাব, ছবি, রেজিস্টার/নথি, প্রাপ্তিস্বীকার এবং অন্যান্য প্রাসঙ্গিক কাগজপত্র।", "", "প্রার্থনা: মাননীয় আদালত নথি ও সাক্ষ্য-প্রমাণ বিবেচনায় আইনানুগ আদেশ প্রদান করবেন মর্মে প্রার্থনা করা হলো।", "", "সত্যপাঠ/যাচাই: প্রকৃত নথি ও ব্যক্তিগত জ্ঞানের ভিত্তিতে পূরণ ও স্বাক্ষরযোগ্য।", "বাদী/অভিযোগকারী: ____________________    তারিখ: __________", "আইনজীবী: ____________________"]
    if legal: lines.insert(-4,"প্রদত্ত প্রযোজ্য ধারা/বিধির উল্লেখ (স্বাধীন যাচাই সাপেক্ষে): "+legal)
    return "\n".join(lines)

def make_dife_docx(row, court, inspector, default_memo, default_date, default_owner, default_manager, default_violations, prefix):
    cname=clean(row.get("company_name") or row.get("company") or row.get("name"))
    address=clean(row.get("address")); owner=clean(row.get("owner_name") or default_owner)
    manager=clean(row.get("manager_name") or default_manager)
    memo=clean(row.get("memo_no") or row.get("memorandum") or default_memo)
    inspect=clean(row.get("inspection_date") or row.get("date") or default_date)
    legal=clean(row.get("sections") or row.get("legal_sections"))
    case_no=clean(row.get("case_no"))
    violations=[]
    for i in range(1,11):
        v=clean(row.get(f"violation_{i}") or row.get(f"finding_{i}"))
        if not v and i<=len(default_violations): v=default_violations[i-1]
        violations.append((v,clean(row.get(f"section_{i}")),clean(row.get(f"evidence_{i}"))))
    doc=Document()
    for sec in doc.sections:
        sec.top_margin=Inches(.75); sec.bottom_margin=Inches(.75); sec.left_margin=Inches(.85); sec.right_margin=Inches(.85)
    title=doc.add_paragraph(); title.alignment=WD_ALIGN_PARAGRAPH.CENTER
    rr=title.add_run("ফৌজদারি অভিযোগ/আরজির খসড়া"); rr.bold=True; rr.font.name="Nikosh"; rr.font.size=Pt(16)
    for text in [f"মোকাম: {clean(court)}",f"মামলা নং: {case_no or '[আদালত কর্তৃক নির্ধারিত/পূরণীয়]'}",f"বাদী/অভিযোগকারী: {clean(inspector)}",f"অভিযুক্ত প্রতিষ্ঠান: {cname}",f"ঠিকানা: {address}",f"মালিক/MD: {owner}",f"ব্যবস্থাপক/দায়িত্বপ্রাপ্ত ব্যক্তি: {manager}",f"স্মারক নম্বর: {memo}",f"পরিদর্শনের তারিখ: {inspect}"]:
        doc.add_paragraph(text)
    doc.add_paragraph("১। অভিযোগকারী/পরিদর্শকের দায়িত্ব, নিয়োগ/ক্ষমতা ও সংশ্লিষ্ট এলাকার এখতিয়ারের বিবরণ: [নিয়োগ/ক্ষমতাপত্র ও নথি অনুযায়ী পূরণীয়]।")
    doc.add_paragraph("২। পরিদর্শনের স্থান, তারিখ, সময়, পরিদর্শনের উদ্দেশ্য এবং সংশ্লিষ্ট রেকর্ড/প্রতিবেদনের বিবরণ: [প্রকৃত নথি অনুযায়ী পূরণীয়]।")
    doc.add_paragraph("৩। অভিযুক্ত প্রতিষ্ঠানের মালিকানা, নিয়ন্ত্রণ, ব্যবস্থাপনা এবং প্রত্যেক অভিযুক্ত ব্যক্তির নিজ নিজ ভূমিকা: [প্রমাণসহ পৃথকভাবে উল্লেখযোগ্য]।")
    doc.add_paragraph("৪। পরিদর্শনে চিহ্নিত ১০ দফা লঙ্ঘন, প্রযোজ্য আইনগত বিধান ও প্রমাণের ছক:")
    table=doc.add_table(rows=1, cols=4); table.style="Table Grid"
    for c,v in zip(table.rows[0].cells,["দফা","লঙ্ঘনের বিবরণ","প্রযোজ্য ধারা/বিধি","প্রমাণ/সংযুক্তি"]): c.text=v
    for i,(v,section,evidence) in enumerate(violations,1):
        cells=table.add_row().cells
        for c,x in zip(cells,[str(i),v or "[তথ্য সংযুক্ত হয়নি]",section or "[যাচাই করুন]",evidence or "[পরিদর্শন প্রতিবেদন/ছবি/রেজিস্টার উল্লেখ করুন]"]): c.text=x
    for text in ["৫। স্মারক/নোটিশ জারির তারিখ, জবাব, প্রতিপালনের সময়সীমা এবং পুনঃপরিদর্শনের ফল: [নথি অনুযায়ী পূরণীয়]।", "৬। অভিযোগের তামাদি, আদালতের এখতিয়ার, অপরাধের উপাদান, দায়ী ব্যক্তির পদ/কর্তৃত্ব এবং প্রমাণের সংযোগ: দাখিলের পূর্বে আইন ও নথি দিয়ে যাচাই আবশ্যক।"]:
        doc.add_paragraph(text)
    if legal: doc.add_paragraph("প্রদত্ত ধারা/বিধির উল্লেখ (স্বাধীন যাচাই সাপেক্ষে): "+legal)
    doc.add_paragraph("৭। সংযুক্তি: (ক) পরিদর্শন প্রতিবেদন, (খ) স্মারক/নোটিশ, (গ) জবাব/প্রতিপালন নথি, (ঘ) ছবি, (ঙ) রেজিস্টার/নথি, (চ) প্রাপ্তিস্বীকার এবং (ছ) অন্যান্য প্রাসঙ্গিক কাগজপত্র।")
    doc.add_paragraph("প্রার্থনা: নথি, সাক্ষ্য-প্রমাণ ও প্রযোজ্য আইনের আলোকে মাননীয় আদালত আইনানুগ আদেশ প্রদান করবেন মর্মে প্রার্থনা করা হলো।")
    doc.add_paragraph("সত্যপাঠ/যাচাই: প্রকৃত নথি ও ব্যক্তিগত জ্ঞানের ভিত্তিতে পূরণ ও স্বাক্ষরযোগ্য।")
    doc.add_paragraph("বাদী/অভিযোগকারী: ____________________    তারিখ: __________")
    fn=f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"; doc.save(os.path.join(OUT_DIR,fn)); return fn

def dife_bulk_generate(mp):
    court=_mp_text(mp,"court"); inspector=_mp_text(mp,"inspector")
    memo=_mp_text(mp,"memo_no"); ins_date=_mp_text(mp,"inspection_date")
    owner=_mp_text(mp,"owner_name"); manager=_mp_text(mp,"manager_name")
    violations=[_mp_text(mp,f"violation_{i}") for i in range(1,11)]
    if "file" not in mp: raise ValueError("Excel/CSV ফাইল নির্বাচন করুন।")
    fn,raw=mp["file"]; rows=parse_rows_from_excel(raw,fn)
    if not rows or len(rows)<2: raise ValueError("Excel/CSV-তে শিরোনাম ও কমপক্ষে একটি প্রতিষ্ঠানের সারি দিন।")
    headers=[clean(x) for x in rows[0]]
    def col(*names): return _header_index(headers,list(names))
    mapping={"case_no":col("case_no","মামলা নং"),"company_name":col("company","company_name","factory","প্রতিষ্ঠান","কারখানারনাম","নাম"),"address":col("address","ঠিকানা"),"owner_name":col("owner","owner_name","মালিক"),"manager_name":col("manager","ব্যবস্থাপক"),"memo_no":col("memo","memorandum","স্মারক"),"inspection_date":col("inspection_date","পরিদর্শনেরতারিখ"),"sections":col("sections","ধারা","আইন")}
    for i in range(1,11):
        mapping[f"violation_{i}"]=col(f"violation_{i}",f"finding_{i}",f"লঙ্ঘন{i}",f"দফা{i}")
        mapping[f"section_{i}"]=col(f"section_{i}",f"ধারা{i}",f"প্রযোজ্যধারা{i}",f"আইনগতধারা{i}")
        mapping[f"evidence_{i}"]=col(f"evidence_{i}",f"প্রমাণ{i}",f"সংযুক্তি{i}")
    def cell(r,k):
        ix=mapping.get(k); return clean(r[ix]) if ix is not None and ix<len(r) else ""
    records=[]
    for r in rows[1:]:
        if not r: continue
        item={k:cell(r,k) for k in mapping}
        if not item["company_name"]: continue
        records.append(item)
    if not records: raise ValueError("প্রতিষ্ঠানের নামের কলাম/সারি পাওয়া যায়নি।")
    zname=f"DIFE_Full_Plaints_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
    zp=os.path.join(OUT_DIR,zname)
    with zipfile.ZipFile(zp,"w",zipfile.ZIP_DEFLATED) as zf:
        for i,row in enumerate(records,1):
            fn_doc=make_dife_docx(row,court,inspector,memo,ins_date,owner,manager,violations,f"DIFE_Case_{i}")
            zf.write(os.path.join(OUT_DIR,fn_doc),arcname=fn_doc)
    return {"file":zname,"count":len(records),"note":"এগুলো তথ্যভিত্তিক খসড়া; ধারা, এখতিয়ার, তামাদি, অভিযুক্তের ভূমিকা ও প্রমাণ যাচাই করে দাখিল করতে হবে।"}

def bg_scheduler():
    while True:
        try:
            if get_setting("auto_msg_on") == "1":
                wa_digest()
                if bd_now().hour >= int(get_setting("auto_msg_hour") or 17): process_tomorrow_cases()
        except: pass
        time.sleep(900)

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
<script src="https://accounts.google.com/gsi/client" async defer></script>
</head>
<body>
<a href="/aitest" target="_blank" style="display:block;padding:10px;text-align:center;font-weight:bold">AI সংযোগ পরীক্ষা (লগইনের পর চাপুন)</a>
<a href="/docs" style="display:block;padding:10px;text-align:center;font-weight:bold">আইডি কার্ড ও নিয়োগপত্র (নমুনা ফরম্যাট)</a>
<div id="lockScreen"><div class="lockCard"><img id="lockPhoto" style="width:84px;height:84px;border-radius:50%;object-fit:cover;display:none;margin:0 auto 10px;border:3px solid #14233b"><h2 style="margin-top:0;color:#14233b">এডভোকেট রাজীব মোল্ল্যা</h2><p id="lockHint" style="font-size:13px;color:#475569">পাসওয়ার্ড দিয়ে প্রবেশ করুন</p><input type="password" id="pinInput" placeholder="আপনার পাসওয়ার্ড" onkeypress="if(event.key==='Enter')document.getElementById('unlBtn').click()"><input type="password" id="setupPass" placeholder="নতুন পাসওয়ার্ড (কমপক্ষে ৪ সংখ্যা)" style="display:none"><input type="password" id="setupPass2" placeholder="নতুন পাসওয়ার্ড পুনরায় লিখুন" style="display:none"><button id="unlBtn" class="save" style="width:100%" onclick="var v=document.getElementById('pinInput').value.trim();fetch('/api/unlock',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({p:v})}).then(r=>r.json()).then(d=>{if(d.ok){document.getElementById('lockScreen').style.display='none';if(typeof load==='function')load();}else alert('ভুল পাসওয়ার্ড।');}).catch(()=>alert('সার্ভারের সঙ্গে সংযোগ করা যাচ্ছে না।'))">পাসওয়ার্ড দিয়ে আনলক</button><button id="setupBtn" class="save green" style="width:100%;display:none" onclick="var a=document.getElementById('setupPass').value,b=document.getElementById('setupPass2').value;if(a.length<4||a!==b)return alert('কমপক্ষে ৪ সংখ্যা দিন এবং দুই ঘরে একই পাসওয়ার্ড লিখুন।');fetch('/api/setup',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({p:a})}).then(r=>r.json()).then(d=>{if(d.ok){document.getElementById('lockScreen').style.display='none';if(typeof load==='function')load();}else alert(d.error||'সেটআপ ব্যর্থ');})">নতুন পাসওয়ার্ড সেট করুন</button><button class="save green" style="width:100%;margin-top:6px" onclick="alert('এই সংস্করণে প্রকৃত WebAuthn/Touch ID কনফিগার করা নেই; পাসওয়ার্ড ব্যবহার করুন।')">Touch ID (পরীক্ষামূলক নয়)</button></div></div>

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
    <button class="tab" style="background:#dcfce7;color:#14532d" onclick="show('islamic_tab',this)">১০. কুরআন ও সহিহ হাদিস — ইসলামিক জিজ্ঞাসা</button>
  </div>
  <div id="ai_draft" class="sec active">
    <div class="card" style="background:#eff6ff;border-color:#bfdbfe">
      <h4>বয়স ও চাকরির মেয়াদ ক্যালকুলেটর (শ্রম আইন যাচাইসহ)</h4>
      <div class="grid3">
        <div><label><b>জন্মতারিখ / যোগদানের তারিখ:</b></label><input type="date" id="calcStart"></div>
        <div><label><b>হিসাবের তারিখ (ডিফল্ট: আজ):</b></label><input type="date" id="calcEnd"></div>
        <div style="display:flex;align-items:end"><button class="save green" onclick="calcBenefit()">Benefit Calc</button><button class="save purple" onclick="calcLimitation()">তামাদি (Limitation) হিসাব</button><button class="save" style="background:#0284c7" onclick="calcAge()">হিসাব করুন</button><button class="save" style="background:#0284c7" onclick="window.print()">Print / PDF</button></div>
      </div>
      <div id="calcRes" style="font-weight:bold;color:#1e3a8a;margin-top:6px;font-size:14px"></div>
    </div>
    <h3>আইনি ড্রাফটিং, শুনানি, জবানবন্দি, জেরা ও ধারা অনুসন্ধান</h3>
    <div class="grid2">
      <div><label><b>কাজের ধরন:</b></label>
        <select id="docType">
          <option value="সমন্বিত ও অবিভক্ত আইনি ব্যাখ্যা-বিশ্লেষণ (বাংলাদেশ শ্রম আইন, বিধিমালা, সংবিধান, তামাদি আইন, CPC, CrPC ও Evidence Act-এর ধারা, উপধারা, বিধি, তফসিল ও ফরমসহ পূর্ণাঙ্গ বিশ্লেষণ)">অবিভক্ত সমন্বিত আইনি ব্যাখ্যা-বিশ্লেষণ (সকল আইন, সংবিধান, তামাদি, ধারা, বিধি, তফসিল ও ফরম একত্রে)</option>
          <option value="প্রতিপক্ষের আরজি/জবাবের দুর্বলতা (Contradictions) ও জেরার কৌশল">প্রতিপক্ষের আরজি/জবাবের দুর্বলতা ও জেরার কৌশল বের করুন</option>
          <option value="ঘটনার আইনি বিশ্লেষণ (ধারা, উপধারা, বিধি ও নজির)">ঘটনা অনুযায়ী শ্রম আইনের ধারা, উপধারা, বিধি ও নজির বের করুন</option>
          <option value="শুনানি, সাক্ষীর জবানবন্দি (Examination-in-Chief) ও জেরার প্রশ্নমালা (Cross-Examination)">শুনানি, জবানবন্দি ও প্রতিপক্ষকে জেরার প্রশ্নমালা তৈরি করুন</option>
          <option value="উকিল নোটিশ (Legal Notice)">উকিল নোটিশ (Legal Notice)</option>
          <option value="কলকারখানা অধিদপ্তরে অভিযোগপত্র">DIFE অভিযোগপত্র</option>
          <option value="শ্রম আদালতের মামলার আরজি (Plaint)">শ্রম আদালতে মামলার আরজি (Plaint)</option>
          <option value="বিবিধ (ক্ষতিপূরণ) মামলার আরজি">বিবিধ (ক্ষতিপূরণ) মামলার পূর্ণাঙ্গ আরজি (তফসিল ছকসহ)</option>
          <option value="কোম্পানির পক্ষে লিখিত জবাব (Written Statement)">লিখিত জবাব (Written Statement)</option>
<option value="জামিনের দরখাস্ত (Bail Petition)">জামিনের দরখাস্ত (Bail Petition)</option>
          <option value="জামিননামা (ফরম নং ৩৯০৬ / ৫৮বি)">জামিননামা (ফরম নং- ৩৯০৬)</option>
          <option value="অভিযোগ/ত্রুটি প্রতিপালন সংক্রান্ত আবেদন">অভিযোগ/ত্রুটি প্রতিপালন সংক্রান্ত আবেদন</option>
          <option value="নথি উপস্থাপনের (Put-up) আবেদন">নথি উপস্থাপনের (Put-up) আবেদন</option>
          <option value="সময়ের আবেদন / হাজিরার দরখাস্ত">সময়ের আবেদন / হাজিরার দরখাস্ত</option>
        </select>
      </div>
      <div class="grid2"><div><label><b>আদালত / কর্তৃপক্ষ:</b></label><input id="courtName" list="courtList" placeholder="আদালত নির্বাচন করুন বা লিখুন..."><datalist id="courtList"><option value="মাননীয় ১ম শ্রম আদালত, ঢাকা"><option value="মাননীয় ২য় শ্রম আদালত, ঢাকা"><option value="মাননীয় ৩য় শ্রম আদালত, ঢাকা"><option value="মাননীয় শ্রম আপিল ট্রাইব্যুনাল, ঢাকা"><option value="মাননীয় শ্রম আদালত, নারায়ণগঞ্জ"><option value="কলকারখানা ও প্রতিষ্ঠান পরিদর্শন অধিদপ্তর (DIFE), ঢাকা / নারায়ণগঞ্জ"></datalist></div><div><label><b>কার পক্ষে ড্রাফট:</b></label><select id="partySide"><option value="বিবাদী / মালিকপক্ষের অনুকূলে">বিবাদী / মালিকপক্ষ</option><option value="বাদী / শ্রমিকপক্ষের অনুকূলে">বাদী / শ্রমিকপক্ষ</option></select></div></div>
    </div>
    <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-bottom:8px">
      <button type="button" class="save" style="background:#dc2626" id="recAiBtn" onclick="toggleUnivAudio('ai','recAiBtn','audAi')">ভয়েস রেকর্ড (Audio)</button>
      <button type="button" class="save purple" id="spAiBn" onclick="startUnivSpeech('facts','bn-BD','spAiBn')">মুখে বললে টাইপিং (বাংলা)</button>
      <button type="button" class="save" id="spAiEn" onclick="startUnivSpeech('facts','en-US','spAiEn')">Voice Typing (English)</button>
      <audio id="audAi" controls style="display:none;height:34px"></audio>
    </div>
    <label><b>ঘটনার বিবরণ বা মামলার তথ্য:</b></label><textarea id="facts"></textarea><div style="margin-bottom:8px"><button type="button" class="save" style="background:#0284c7;padding:5px 10px;font-size:12px" onclick="generateAI()">বিবরণে খুঁজুন (Search)</button></div>
    <label><b>ঐচ্ছিক: নিজস্ব নমুনা ফরম্যাট:</b></label><textarea id="customFormat" style="min-height:55px"></textarea>
    <label><b>ঐচ্ছিক: প্রমাণপত্র বা নথি যুক্ত করুন (ছবি, PDF, Microsoft Word .docx বা Excel .xlsx):</b></label>
    <div class="card" style="background:#f0fdf4;border-color:#86efac;margin-top:8px"><label><b>৩. প্রমাণপত্র / ডকুমেন্ট আপলোড করে ইনপুট দিন (ছবি, PDF, Word .docx, Excel .xlsx, CSV — একাধিক ফাইল একসাথে সিলেক্ট করতে পারবেন):</b></label><input type="file" id="aiAttach" multiple accept="image/*,.pdf,.docx,.xlsx,.csv" style="background:#fff"></div>
    <button type="button" class="save" style="background:#0284c7" id="genBtn" onclick="generateAI('quick')">⚡ কুইক ড্রাফট (দ্রুত ৫-১০ সেকেন্ড)</button>
    <button type="button" class="save purple" id="genVerBtn" onclick="generateAI('verified')">🛡️ ৩-স্তর ভেরিফাইড ড্রাফট (গভীর যাচাইসহ)</button>
    <button class="save green" onclick="downloadWord('aiOutput', 'Legal_Draft')">Word (.docx) ডাউনলোড</button>
    <p><button type="button" class="save" onclick="askOutside('https://chatgpt.com/')">কপি করে ChatGPT খুলুন</button> <button type="button" class="save" onclick="askOutside('https://claude.ai/')">কপি করে Claude খুলুন</button> <button type="button" class="save green" onclick="verifyBox()">নিচের খসড়া যাচাই করুন</button></p><textarea id="aiOutput" style="min-height:220px;background:#f8fafc;margin-top:12px"></textarea><div style="margin:4px 0 8px"><button type="button" class="save" style="background:#0284c7;padding:5px 10px;font-size:12px" onclick="searchInBox('aiOutput')">ড্রাফটে শব্দ/ধারা খুঁজুন (Search)</button></div>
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
        <div><label>মক্কেলের WhatsApp</label><input id="kph" placeholder="017XXXXXXXX"></div><div><label>মন্তব্য</label><input id="krem" placeholder="মন্তব্য..."></div>
      </div>
      <button class="save" onclick="addK()">মামলা সংরক্ষণ</button>
    </div>
    <div class="card" style="background:#fefce8;border-color:#fde047">
      <h4>স্মার্ট সার্চ ও ফিল্টার (বাংলা বা ইংরেজি নম্বর/নাম লিখুন)</h4>
      <div class="grid3">
        <div><div style="display:flex;gap:5px"><input id="caseSearch" placeholder="বাংলা বা ইংরেজি নম্বর/নাম..." oninput="filterCases()" style="margin:0"><button type="button" class="save" style="background:#0284c7;margin:0" onclick="filterCases()">সার্চ</button></div></div>
        <div><select id="courtFilter" onchange="filterCases()"><option value="">সকল আদালত</option></select></div>
        <div><input id="dateFilter" placeholder="তারিখ দিয়ে ফিল্টার..." oninput="filterCases()"></div>
      </div>
    </div>
    <div style="display:flex;flex-wrap:wrap;gap:8px;margin-bottom:10px;align-items:center">
      <button type="button" class="save green" onclick="addBlankRow()">+ নতুন রো (Row) বৃদ্ধি করুন</button>
      <input id="newColName" placeholder="নতুন কলামের নাম (যেমন: মোবাইল / ফি)..." style="width:240px;margin:0">
      <button type="button" class="save purple" onclick="addCustomCol()">+ নতুন কলাম (Column) বৃদ্ধি করুন</button><button type="button" class="save" style="background:#0284c7" onclick="exportCasesCsv()">Cause List ডাউনলোড (.csv/Excel)</button>
    </div>
    <div style="overflow-x:auto">
      <table><thead><tr id="caseHeadRow"><th>সিরিয়াল নং</th><th>মামলা নম্বর</th><th>বাদী</th><th>বিবাদী</th><th>পূর্ববর্তী তারিখ</th><th>পরবর্তী তারিখ</th><th>যে জন্য / অবস্থা</th><th>আদালত</th><th>WhatsApp</th><th>মন্তব্য</th><th>অ্যাকশন</th></tr></thead><tbody id="kl"></tbody></table>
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
        <div><label><b>৫. প্রথম সভার তারিখ *:</b></label><input type="date" id="sc_meeting_date"><select id="sc_holiday"><option value="শুক্রবার">সাপ্তাহিক ছুটি: শুক্রবার</option><option value="শনিবার">সাপ্তাহিক ছুটি: শনিবার</option><option value="রবিবার">সাপ্তাহিক ছুটি: রবিবার</option></select><button type="button" class="save purple" onclick="suggestSafetyMeetingDate()">সাপ্তাহিক ছুটি বাদ দিয়ে প্রস্তাবিত তারিখ</button></div>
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
    <div class="card" style="margin-bottom:14px"><h3>বড় PDF/ছবি থেকে মামলা ও কোম্পানির Excel</h3><p style="font-size:13px">ফাইলটি পড়ার জন্য Google Gemini-তে পাঠানো হবে। ফোন নম্বর শুধু নথিতে লেখা থাকলে বসবে; বাকিগুলো লিংক থেকে খুঁজে যাচাই করুন।</p><input type="file" id="bulkPdfFile" accept=".pdf,image/png,image/jpeg"><button type="button" class="save green" id="bulkPdfBtn" onclick="extractPdfToExcel()">Excel তৈরি করুন</button><div id="bulkPdfStatus"></div></div><h3>DIFE বাল্ক মামলার আরজি</h3>
    <div class="grid2"><div><label>আদালত</label><input id="dife_court" value="মাননীয় ২য় শ্রম আদালত, ঢাকা"></div><div><label>শ্রম পরিদর্শক/অভিযোগকারী</label><input id="dife_inspector" placeholder="নাম ও পদবি"></div></div>
    <div class="grid3"><div><label>স্মারক নম্বর (যেমন ৪৪০০ / ৭১৬৪)</label><input id="dife_memo" placeholder="৪৪০০ অথবা ৭১৬৪"></div><div><label>পরিদর্শনের তারিখ</label><input id="dife_date" placeholder="দিন/মাস/বছর"></div><div><label>মালিকের নাম</label><input id="dife_owner" placeholder="মালিক/MD"></div></div>
    <div class="grid2"><div><label>ব্যবস্থাপকের নাম</label><input id="dife_manager" placeholder="ব্যবস্থাপক/দায়িত্বপ্রাপ্ত ব্যক্তি"></div><div><label>Excel/CSV কলাম</label><div style="font-size:12px;color:#475569">Company, Address, Owner, Manager, Memo, Inspection_Date, Violation_1 … Violation_10, Sections</div></div></div>
    <label>১০ দফা লঙ্ঘন (প্রতি লাইনে একটি; Excel-এর সংশ্লিষ্ট কলাম থাকলে সেটি অগ্রাধিকার পাবে)</label><textarea id="dife_violations" placeholder="১. ...
২. ...
৩. ...
...
১০. ..." style="min-height:150px"></textarea>
    <input type="file" id="dife_file" accept=".xlsx,.csv"><button class="save purple" onclick="genDifeBulk()">পূর্ণাঙ্গ DIFE আরজি (প্রতি প্রতিষ্ঠান আলাদা Word, ZIP)</button><div id="difeStatus" style="font-size:12px;color:#475569;margin-top:6px"></div>
  </div>
  <div id="compliance_tab" class="sec">
    <div class="card" style="background:#f0fdf4;border-color:#86efac">
  <h4>ক) আইডি কার্ড, নিয়োগপত্র ও রেজিস্টার প্যাক (সরাসরি Excel ও ছবির ZIP আপলোডসহ)</h4>
  <div class="grid3">
    <div><label><b>কোম্পানির নাম লিখুন:</b></label><input id="reg_comp_name" placeholder="যেমন: মেসার্স স্টিচ ভিলেজ লিঃ"></div>
    <div><label><b>কারখানার ঠিকানা:</b></label><input id="reg_comp_addr" placeholder="ফতুল্লা, নারায়ণগঞ্জ"></div>
    <div><label><b>অথবা সেভ করা কোম্পানি:</b></label><select id="reg_company"></select></div>
  </div>
  <div class="grid3">
    <div><label><b>১. শ্রমিকদের Excel ফাইল (.xlsx/.csv) *:</b></label><input type="file" id="reg_excel" accept=".xlsx,.csv,.docx,.pdf,image/*" style="background:#fff"></div>
    <div><label><b>২. শ্রমিকদের ছবির ZIP ফাইল (ঐচ্ছিক):</b></label><input type="file" id="photo_zip" accept=".zip" style="background:#fff"></div>
    <div><label><b>সাপ্তাহিক ছুটি ও সময়:</b></label><div style="display:flex;gap:4px"><select id="reg_holiday"><option>শুক্রবার</option><option>শনিবার</option></select><input id="reg_time" value="সকাল ৮:০০ - বিকাল ৫:০০"></div></div>
  </div>
  <div class="grid3">
    <div><input id="reg_food" placeholder="খাদ্য ভাতা (যেমন: ১২৫০)"></div>
    <div><input id="reg_conv" placeholder="যাতায়াত ভাতা (যেমন: ৪৫০)"></div>
    <div><input id="reg_med" placeholder="চিকিৎসা ভাতা (যেমন: ৭৫০)"></div>
  </div>
  <button type="button" class="save green" id="regBtn" onclick="genRegisters()">Word + Excel: ফরম-৬, নিয়োগপত্র, ফরম-৭ ও ফরম-৮ তৈরি</button>
</div>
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
      <textarea id="polOutput" style="min-height:130px;margin-top:8px"></textarea><button type="button" class="save" style="background:#0284c7;padding:5px 10px;font-size:12px" onclick="searchInBox('polOutput')">পলিসিতে খুঁজুন (Search)</button>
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
      <textarea id="limaBox" style="min-height:140px;margin-top:8px;background:#fff"></textarea><button type="button" class="save" style="background:#0284c7;padding:5px 10px;font-size:12px" onclick="searchInBox('limaBox')">LIMA তথ্যে খুঁজুন (Search)</button>
    </div>
  </div>
  <div id="c" class="sec">
    <div style="background:#1e293b;color:#f8fafc;border-radius:10px;padding:14px;border:2px solid #334155">
<div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;border-bottom:1px solid #334155;padding-bottom:8px;margin-bottom:10px">
<h4 style="margin:0;color:#38bdf8">Pro Photoshop Studio (800% Zoom, Smart Text Patch, AI Edit & Print)</h4>
<div style="display:flex;gap:6px"><button type="button" class="save" style="background:#0284c7;padding:6px 10px;font-size:12px" onclick="dlEd('png')">PNG</button><button type="button" class="save green" style="padding:6px 12px;font-size:12px" onclick="dlEd('jpg')">JPG</button><button type="button" class="save purple" style="padding:6px 12px;font-size:12px" onclick="printEditedCanvas()">Direct Print</button></div></div>
<div style="background:#0f172a;border:1px solid #3b82f6;border-radius:8px;padding:8px;margin-bottom:10px;display:flex;flex-wrap:wrap;gap:5px;align-items:center">
<b style="color:#38bdf8;font-size:12px">AI Edit:</b>
<button type="button" class="save" style="background:#1d4ed8;padding:4px 8px;font-size:11px;margin:0" onclick="runAiImageEdit('Change outfit to formal black lawyer coat, white shirt and white advocate neckband, keep face 100% identical')">Advocate Coat</button>
<button type="button" class="save" style="background:#0284c7;padding:4px 8px;font-size:11px;margin:0" onclick="runAiImageEdit('Smoothly replace background with clean solid passport blue (#2563eb), keep face identical')">Blue Bg</button>
<button type="button" class="save" style="background:#0f766e;padding:4px 8px;font-size:11px;margin:0" onclick="runAiImageEdit('Smoothly replace background with pure white (#ffffff), keep face identical')">White Bg</button>
<button type="button" class="save purple" style="padding:4px 8px;font-size:11px;margin:0" onclick="runAiImageEdit('Enhance clarity, sharpen blurry text and face details to HD quality')">HD Clear</button>
<input id="aiImgPrompt" placeholder="AI prompt..." style="flex:1;min-width:140px;margin:0;padding:4px;font-size:12px;background:#1e293b;color:#fff">
<button type="button" class="save green" id="aiImgBtn" style="margin:0;padding:4px 10px;font-size:11px" onclick="runAiImageEdit()">Run AI</button>
<span id="aiImgStatus" style="font-size:11px;color:#fde047"></span></div>
<div style="display:grid;grid-template-columns:160px 1fr 240px;gap:10px">
<div style="background:#0f172a;padding:8px;border-radius:8px;display:flex;flex-direction:column;gap:5px">
<label style="font-size:11px;color:#94a3b8">1. Main Photo</label><input type="file" id="edFile" accept="image/*" onchange="loadEdImg()" style="font-size:11px;padding:4px;background:#1e293b;color:#fff">
<label style="font-size:11px;color:#94a3b8">2. Add Seals/Photos</label><input type="file" id="ovFile" multiple accept="image/*" onchange="loadOvImg()" style="font-size:11px;padding:4px;background:#1e293b;color:#fff">
<button type="button" class="save" id="toolPan" style="background:#334155;width:100%;font-size:11.5px;padding:5px" onclick="setPsTool('pan')">Hand Pan</button>
<button type="button" class="save" id="toolMove" style="background:#2563eb;width:100%;font-size:11.5px;padding:5px" onclick="setPsTool('move')">Move / Resize</button>
<button type="button" class="save" id="toolPatch" style="background:#334155;width:100%;font-size:11.5px;padding:5px" onclick="setPsTool('patch')">Edit Text / Patch</button>
<button type="button" class="save" id="toolCrop" style="background:#334155;width:100%;font-size:11.5px;padding:5px" onclick="setPsTool('crop')">Free Crop</button>
<button type="button" class="save" id="toolText" style="background:#334155;width:100%;font-size:11.5px;padding:5px" onclick="addDirectTextBox()">+ Text Box</button>
<button type="button" class="save" id="toolWand" style="background:#334155;width:100%;font-size:11.5px;padding:5px" onclick="setPsTool('wand')">Magic Wand</button>
<button type="button" class="save" id="toolBrush" style="background:#334155;width:100%;font-size:11.5px;padding:5px" onclick="setPsTool('brush')">Brush / Eraser</button>
<div style="display:flex;gap:4px"><input type="color" id="edTextColor" value="#0f172a" style="height:26px;padding:0" onchange="updateLayerStyle()"><input type="color" id="erColor" value="#ffffff" style="height:26px;padding:0"></div>
<button type="button" class="save purple" style="width:100%;font-size:11px;padding:5px" onclick="makeOvTransparent()">Transparent Seal</button>
<button type="button" class="save" style="background:#0284c7;width:100%;font-size:11px;padding:5px" onclick="aiRemoveBg('#ffffff')">White Bg</button>
<button type="button" class="save" style="background:#1d4ed8;width:100%;font-size:11px;padding:5px" onclick="aiRemoveBg('#2563eb')">Blue Bg</button>
<button type="button" class="save" style="background:#475569;width:100%;font-size:11px;padding:5px" onclick="undoAction()">Undo</button></div>
<div style="background:#020617;border-radius:8px;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:10px;overflow:auto;max-height:520px;min-height:440px">
<div id="cropActionBar" style="display:none;margin-bottom:6px;gap:6px"><button type="button" class="save green" onclick="applyFreeCrop()">Apply Crop</button><button type="button" class="save red" onclick="cancelCrop()">Cancel</button></div>
<canvas id="edCanvas" style="max-width:100%;max-height:460px;background:repeating-conic-gradient(#cbd5e1 0% 25%,#fff 0% 50%) 50%/16px 16px;cursor:move"></canvas></div>
<div style="background:#0f172a;padding:10px;border-radius:8px;display:flex;flex-direction:column;gap:5px;font-size:12px">
<b style="color:#38bdf8">Adjustments</b>
<div>Zoom: <span id="zmVal">100</span>% <button type="button" onclick="setCanvasZoom(canvasZoom-25)">-</button> <button type="button" onclick="setCanvasZoom(100)">100%</button> <button type="button" onclick="setCanvasZoom(canvasZoom+25)">+</button><input type="range" id="zoomRange" min="25" max="800" value="100" oninput="setCanvasZoom(this.value)"></div>
<div style="display:flex;gap:4px"><select id="fontWeightSel" onchange="updateLayerStyle()" style="padding:3px;font-size:11px;background:#1e293b;color:#fff;margin:0"><option value="300">Light 300</option><option value="400">Normal 400</option><option value="700" selected>Bold 700</option><option value="900">Black 900</option></select><input type="number" id="exactFontSize" min="8" max="200" value="24" onchange="setExactFontSize(this.value)" style="width:55px;padding:3px;font-size:11px;background:#1e293b;color:#fff;margin:0"></div>
<button type="button" class="save purple" style="width:100%;font-size:10.5px;padding:4px" onclick="autoMatchDocStyle()">Auto-Match Doc Blur</button>
<select id="scanMode" onchange="renderCanvas()" style="padding:4px;font-size:12px;background:#1e293b;color:#fff"><option value="none">Normal</option><option value="grayscale(100%) contrast(155%)">B&W Scan</option><option value="grayscale(100%)">Grayscale</option></select>
<div>Brightness: <span id="brVal">100</span>%<input type="range" id="brRange" min="40" max="200" value="100" oninput="renderCanvas()"></div>
<div>Contrast: <span id="ctVal">100</span>%<input type="range" id="ctRange" min="40" max="220" value="100" oninput="renderCanvas()"></div>
<div>Blur: <span id="blVal">0</span>px<input type="range" id="layerBlur" min="0" max="5" step="0.5" value="0" oninput="updateLayerStyle()"></div>
<div>Opacity: <span id="opVal">100</span>%<input type="range" id="layerOpacity" min="10" max="100" value="100" oninput="updateLayerStyle()"></div>
<div>Scale: <span id="szVal">100</span>%<input type="range" id="layerScale" min="15" max="300" value="100" oninput="scaleSelectedLayer(this.value)"></div>
<div>Rotate: <span id="rotVal">0</span><input type="range" id="layerRotate" min="-180" max="180" value="0" oninput="rotateSelectedLayer(this.value)"></div>
<div style="display:flex;gap:4px"><button type="button" class="save" style="flex:1;padding:4px;font-size:11px" onclick="rotEd(90)">Rot 90</button><button type="button" class="save purple" style="flex:1;padding:4px;font-size:11px" onclick="cropPassport()">Passport</button></div>
<b style="color:#38bdf8">Layers</b><div id="psLayerList" style="max-height:100px;overflow-y:auto"></div></div></div></div>
    <input type="file" id="ocr_file" accept="image/*"><button class="save purple" id="ocrBtn" onclick="scanDoc()">ছবি স্ক্যান (OCR)</button></div>
    <div class="grid2"><div><input id="cn" placeholder="কোম্পানির নাম *"></div><div><input id="ct" placeholder="ট্রেড লাইসেন্স"></div><div><input id="co" placeholder="মালিকের নাম"></div><div><input id="cnid" placeholder="NID"></div></div>
    <input id="ca" placeholder="ঠিকানা"><button class="save" onclick="addC()">সংরক্ষণ</button>
    <div style="display:flex;gap:6px;margin:10px 0"><input id="compSearch" placeholder="কোম্পানির নাম, মালিক বা ট্রেড লাইসেন্স দিয়ে খুঁজুন..." oninput="filterCompanies()" style="margin:0"><button type="button" class="save" style="background:#0284c7;margin:0" onclick="filterCompanies()">কোম্পানি খুঁজুন</button></div><table><thead><tr><th>ID</th><th>কোম্পানি</th><th>মালিক</th><th>ঠিকানা</th><th>লাইসেন্স</th><th>মুছুন</th></tr></thead><tbody id="cl"></tbody></table>
  </div>
  <div id="e" class="sec"><select id="ec" onchange="loadE()"></select><div style="display:flex;gap:6px;margin-top:6px"><input id="empSearch" placeholder="স্মার্ট ID সার্চ: নাম / ID / পদবি / বিভাগ..." oninput="filterEmployees()" style="margin:0"><button type="button" class="save" style="background:#0284c7;margin:0" onclick="filterEmployees()">সার্চ করুন</button></div><div id="empCount" style="font-size:12px;color:#475569;margin:4px 0 8px"></div><input type="file" id="ef" accept=".xlsx,.csv"><button class="save" onclick="upE()">Excel ইমপোর্ট</button><table><thead><tr><th>নাম</th><th>পদবি</th><th>আইডি</th><th>বিভাগ</th><th>যোগদান</th><th>মজুরি</th><th>মুছুন</th></tr></thead><tbody id="el"></tbody></table></div>
  <div id="sec_set" class="sec">
    <div class="card"><h4>০. প্রোফাইল ছবি ও কভার ফটো (Cover Photo)</h4>
      <div class="grid2">
        <div><label><b>প্রোফাইল ছবি:</b></label><input type="file" id="profPic" accept="image/*"><button type="button" class="save purple" onclick="savePhoto()">প্রোফাইল ছবি সেট করুন</button></div>
        <div><label><b>কভার ফটো (ওপরের ব্যানার):</b></label><input type="file" id="coverPic" accept="image/*"><button type="button" class="save green" onclick="saveCoverPhoto()">কভার ফটো সেট করুন</button><button type="button" class="save red" onclick="removeCoverPhoto()">কভার ফটো সরান</button></div>
      </div></div>
    <div class="card"><h4>১. মাল্টি-এআই Keys</h4><input type="password" id="oaiKey" placeholder="ChatGPT (OpenAI) API Key"><input type="password" id="cldKey" placeholder="Claude (Anthropic) API Key"><input type="password" id="gemKey" placeholder="Gemini API Key"><input type="password" id="groqKey" placeholder="Groq API Key"><input type="password" id="orKey" placeholder="OpenRouter API Key"><button class="save green" onclick="saveKey()">Keys সংরক্ষণ</button><p><input type="password" id="misKey" placeholder="Mistral API key (ঐচ্ছিক)"><label><input type="checkbox" id="localOnly" style="width:auto"> শুধু লোকাল AI (তথ্য বাইরে যাবে না)</label><label><input type="checkbox" id="freeFirst" style="width:auto" checked> আগে ফ্রি AI: Gemini → Groq → OpenRouter → Ollama</label><label><input type="checkbox" id="paidFallback" style="width:auto"> সব ফ্রি পথ ব্যর্থ হলে Paid API (OpenAI/Claude) অনুমতি দিন</label><button type="button" class="save" onclick="saveAiOpts()">AI পছন্দ সংরক্ষণ</button><p style="font-size:12px;color:#475569">ফ্রি-টিয়ার সীমা/প্রাপ্যতা provider অনুযায়ী বদলায়। 429/quota error হলে ওই provider এক ঘণ্টা এড়িয়ে পরেরটিতে চেষ্টা হবে। ChatGPT/Claude-এর সাধারণ ওয়েব ফ্রি প্ল্যান API key নয়; API ব্যবহার আলাদা বিলিং/শর্তের অধীন।</p></p></div>
    <div class="card"><h4>২. বায়োমেট্রিক লক</h4><p>প্রকৃত সার্ভার-যাচাইকৃত Touch ID/WebAuthn এখনো যুক্ত নয়। নিরাপদ পাসওয়ার্ড ব্যবহার করুন।</p></div>
    <div class="card"><h4>৩. পাসওয়ার্ড ও মোবাইল পরিবর্তন</h4><input type="password" id="oldPass" placeholder="পূর্বের পাসওয়ার্ড *"><input type="password" id="newPass" placeholder="নতুন পাসওয়ার্ড"><input id="recPhone" placeholder="মোবাইল নম্বর"><button class="save" onclick="changePass()">আপডেট করুন</button> </button></div>
    <div class="card" style="background:#eff6ff;border-color:#93c5fd"><h4>৫. Google Drive ও অফলাইন ডাটা ব্যাকআপ</h4>
      <div class="grid2">
        <div><input id="gClientId" placeholder="Google OAuth Client ID"></div>
        <div><button type="button" class="save" style="background:#2563eb" onclick="smartDriveSync()">Google Drive Backup</button><button type="button" class="save green" onclick="googleDriveRestore()">Google Drive Restore</button></div>
      </div>
      <div id="gDriveStatus" style="font-size:13px;font-weight:bold;color:#15803d;margin-bottom:6px"></div>
      <button class="save purple" onclick="dlLocalBackup()">অফলাইন ব্যাকআপ ডাউনলোড (.json)</button><p>ব্যাকআপ ফাইল থেকে তথ্য আনুন (বর্তমান তথ্য বদলে যাবে): <input type="file" id="restoreFile" accept=".json" onchange="restoreLocal(this.files[0])"></p><input type="file" id="restFile" accept=".json" style="width:auto;display:inline-block"><button class="save" onclick="upLocalRestore()">ফাইল রিস্টোর করুন</button></div>
    <div class="card"><h4>৪. অটো মেসেজ (Telegram ও WhatsApp)</h4><select id="tgStatus"><option value="1">চালু (ON)</option><option value="0">বন্ধ (OFF)</option></select><select id="tgHour"><option value="17">বিকাল ৫:০০</option><option value="18">সন্ধ্যা ৬:০০</option><option value="19">সন্ধ্যা ৭:০০</option><option value="20">রাত ৮:০০</option><option value="8">সকাল ৮:০০</option></select><input id="tgToken" placeholder="Bot Token"><input id="waPhone" placeholder="WhatsApp (88017...)"><input id="waKey" placeholder="CallMeBot API Key"><input id="tgChat" placeholder="Chat ID"><button class="save purple" onclick="saveTg()">সংরক্ষণ করুন</button></div>
  </div>
  <div id="nid_tab" class="sec">
    <div class="card" style="background:#eff6ff;border-color:#93c5fd">
      <h3>উন্নত NID কার্ড OCR, ছবি নিষ্কাশন ও শ্রম আইন বয়স অডিট</h3>
      <div class="grid2">
        <div><label><b>NID সামনের ও পেছনের ছবি (একসাথে সিলেক্ট করতে পারবেন):</b></label><input type="file" id="nidVerifyFile" multiple accept="image/*" style="background:#fff"></div>
        <div style="display:flex;align-items:end;gap:6px;flex-wrap:wrap">
          <button type="button" class="save" id="nidVerBtn" onclick="verifyNid()">ছবিসহ NID বিশ্লেষণ করুন</button>
          <button type="button" class="save green" onclick="nidToCompany()">কোম্পানি ফরমে বসান</button>
          <a href="https://nidw.gov.bd" target="_blank" class="save purple" style="text-decoration:none;display:inline-block">EC NID পোর্টাল</a>
        </div>
      </div>
      <div style="background:#fff;border:1px solid #93c5fd;border-radius:8px;padding:10px;margin-top:10px">
  <b>অথবা NID নম্বর ও জন্মতারিখ দিয়ে বয়স ও শ্রম আইন যাচাই করুন:</b>
  <div class="grid3" style="margin-top:6px">
    <input id="nidNumInp" placeholder="NID নম্বর (১০, ১৩ বা ১৭ ডিজিট)">
    <input type="date" id="nidDobInp">
    <button type="button" class="save" style="background:#0284c7" onclick="checkNidByNumber()">NID নম্বর ও বয়স যাচাই করুন</button>
  </div>
</div>
<div id="nidCardBox" style="display:none;background:#fff;border:2px solid #1e3a8a;border-radius:10px;padding:16px;margin-top:12px">
        <div style="display:flex;flex-wrap:wrap;gap:16px;align-items:flex-start">
          <div style="text-align:center"><canvas id="nidFaceCanvas" width="140" height="160" style="border:2px solid #cbd5e1;border-radius:6px"></canvas><br><button type="button" class="save" style="font-size:11px;padding:4px 8px;margin-top:4px" onclick="dlNidFace()">ছবি ডাউনলোড</button></div>
          <div id="nidVerText" style="flex:1;white-space:pre-line;font-size:14px;line-height:1.6"></div>
        </div>
      </div>
    </div>
  </div>
</div></div>
<script>
function calcLimitation(){const g=prompt("ধারা ৩৩: মালিক অভিযোগ পাওয়ার তারিখ (YYYY-MM-DD)");if(!g)return;const r=prompt("মালিকের সিদ্ধান্তের তারিখ (না পেলে ফাঁকা রাখুন)")||"";const add=(d,n)=>{const x=new Date(d);x.setDate(x.getDate()+n);return x.toISOString().slice(0,10);};try{const e=add(g,30);alert("মালিকের সিদ্ধান্তের শেষ দিন: "+e+"\\nশ্রম আদালতে মামলার শেষ দিন: "+add(r&&r<e?r:e,30)+"\\nকারণ উদ্ভবের ৩০ দিনের মধ্যে অভিযোগ গেছে কিনা, এবং আইনের মূল পাঠ যাচাই করুন।");}catch(x){alert("ভুল তারিখ");}}
function calcBenefit(){const b=+prompt("Basic + DA (মাসিক):")||0,y=Math.floor(+prompt("পূর্ণ চাকরি-বছর:")||0),l=+prompt("Leave Days:")||0,o=+prompt("OT Hours:")||0;const days=y>=10?30:(y>3?15:7),s=b/30*days*y,lv=b/30*l,ot=b/208*2*o;alert("পদত্যাগ সুবিধা (ধারা ২৭(৪), ২০২৬): "+Math.round(s)+"\\nLeave: "+Math.round(lv)+"\\nOT: "+Math.round(ot)+"\\nTotal: "+Math.round(s+lv+ot)+" BDT\\nগ্র্যাচুইটি বেশি হলে সেটি প্রযোজ্য। ৩ বছরের সীমা ও শ্রমিকের সংজ্ঞা যাচাই করুন।");}
function copyLimaScript(){const c=allCompanies.find(x=>x.id==lima_company.value);if(!c)return alert("Select company");const sc="document.querySelectorAll('input').forEach(i=>{let n=(i.name+i.id+i.placeholder).toLowerCase();if(n.includes('name'))i.value='"+(c.name||"").replace(/'/g,"")+"';if(n.includes('owner'))i.value='"+(c.owner_name||"").replace(/'/g,"")+"';if(n.includes('nid'))i.value='"+(c.owner_nid||"").replace(/'/g,"")+"';if(n.includes('license'))i.value='"+(c.trade_license||"").replace(/'/g,"")+"';if(n.includes('address'))i.value='"+(c.address||"").replace(/'/g,"")+"';});";navigator.clipboard.writeText(sc);alert("LIMA Script Copied!");}

async function smartUniversalSearch(boxId){
  const el=document.getElementById(boxId); if(!el)return;
  const bar=document.getElementById("ubar_"+boxId);
  const fileInput=bar?bar.querySelector('input[type="file"]'):null;
  const files=fileInput?Array.from(fileInput.files||[]):[];
  const audio=activeBlobs[boxId]||null;
  const q=(el.value||"").trim();
  if(!q&&!files.length&&!audio)return alert("লিখুন, কণ্ঠে বলুন/রেকর্ড করুন অথবা ফাইল দিন; তারপর সার্চ চাপুন।");
  const fd=new FormData(); fd.append("mode","quick"); fd.append("type","সমন্বিত তথ্য অনুসন্ধান ও বিশ্লেষণ"); fd.append("court","প্রাসঙ্গিক ক্ষেত্র অনুযায়ী"); fd.append("facts",q);
  files.forEach((f,i)=>fd.append("file_"+i,f)); if(audio)fd.append("audio",audio,"voice.webm");
  const btn=bar?bar.querySelector('button[data-search]'):null;
  if(btn){btn.disabled=true;btn.innerText="খোঁজা হচ্ছে...";}
  try{const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json(); if(r.text){openDraftPreview(r.text);}else alert(r.error||"কোনো ফল পাওয়া যায়নি।");}
  catch(e){alert("সার্চ ব্যর্থ হয়েছে। সংযোগ ও AI সেটিংস যাচাই করুন।");}
  finally{if(btn){btn.disabled=false;btn.innerText="⚡ সার্চ / AI";}}
}

function searchInBox(boxId){const el=document.getElementById(boxId);if(!el||!el.value)return alert("Empty box");const q=prompt("Search text:");if(!q)return;const pos=normBn(el.value).indexOf(normBn(q.trim()));if(pos===-1)return alert("Not found");el.focus();el.setSelectionRange(pos,pos+q.trim().length);}
function filterCompanies(){const q=normBn((document.getElementById("compSearch")?.value||"").trim());const rows=allCompanies.filter(x=>!q||normBn([x.name,x.owner_name,x.address,x.trade_license,x.owner_nid].join(" ")).includes(q));cl.innerHTML=rows.map(x=>`<tr><td>${x.id}</td><td>${escHtml(x.name)}</td><td>${escHtml(x.owner_name||'')}</td><td>${escHtml(x.address||'')}</td><td>${escHtml(x.trade_license||'')}</td><td><button class="save red" onclick="delItem('companies',${x.id})">Del</button></td></tr>`).join('');}
function attachUniversalInputs(){const skip=new Set(["pinInput","newColName","gClientId","gemKey","groqKey","orKey","oldPass","newPass","recPhone","tgToken","waPhone","waKey","tgChat"]);document.querySelectorAll("textarea, input[type='text'], input[type='search'], input[type='tel'], input[type='email'], input:not([type])").forEach((el,idx)=>{if(!el.id)el.id="auto_inp_"+idx;if(skip.has(el.id)||document.getElementById("ubar_"+el.id))return;const bar=document.createElement("div");bar.id="ubar_"+el.id;bar.style.cssText="display:flex;flex-wrap:wrap;gap:4px;align-items:center;margin:-4px 0 10px 0;padding:5px 7px;background:#f1f5f9;border:1px solid #cbd5e1;border-radius:6px";bar.innerHTML=`<button type="button" class="save" style="background:#dc2626;padding:4px 8px;font-size:11.5px;margin:0" id="rec_${el.id}" onclick="toggleUnivAudio('${el.id}','rec_${el.id}','aud_${el.id}')">Voice Rec</button><button type="button" class="save purple" style="padding:4px 8px;font-size:11.5px;margin:0" id="spb_${el.id}" onclick="startUnivSpeech('${el.id}','bn-BD','spb_${el.id}')">Voice Type</button><input type="file" multiple accept="image/*,.pdf,.docx,.xlsx,.csv" style="width:auto;margin:0;padding:2px;font-size:11px;background:#fff" onchange="this.title=this.files.length+'টি ফাইল নির্বাচিত'"><button type="button" class="save" style="background:#0284c7;padding:4px 8px;font-size:11.5px;margin:0" data-search="1" onclick="smartUniversalSearch('${el.id}')">⚡ সার্চ / AI</button><audio id="aud_${el.id}" controls style="display:none;height:26px"></audio>`;el.parentNode.insertBefore(bar,el.nextSibling);});}
async function extractFileToBox(inp,targetId){if(!inp.files.length)return;const box=document.getElementById(targetId),oldPh=box.placeholder;box.placeholder="Reading file...";const fd=new FormData();fd.append("type","Extract info");fd.append("court","");fd.append("facts","Extract all text accurately.");for(let i=0;i<inp.files.length;i++)fd.append("file_"+i,inp.files[i]);try{const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json();box.value+=(box.value?"\\n":"")+r.text;}catch(e){alert("Error reading file");}box.placeholder=oldPh;}
window.addEventListener("DOMContentLoaded",()=>{fetch('/api/status').then(r=>r.json()).then(d=>{if(d.needs_setup){document.getElementById('lockHint').innerText='প্রথমবার ব্যবহার: নিরাপদ পাসওয়ার্ড তৈরি করুন';document.getElementById('pinInput').style.display='none';document.getElementById('unlBtn').style.display='none';document.getElementById('setupPass').style.display='block';document.getElementById('setupPass2').style.display='block';document.getElementById('setupBtn').style.display='block';}}).catch(()=>{});});
window.addEventListener("DOMContentLoaded",attachUniversalInputs);
let allCompanies=[], allCasesData=[], allEmployees=[], customCols=JSON.parse(localStorage.getItem("rajib_case_cols")||"[]");
let edImg=new Image(), ovImg=new Image(), edAngle=0, isPassport=false, eraseMode=false, layers=[], selIdx=-1, dragTarget=null, masks=[];
let activeRec=null, activeChunks=[], activeBlobs={}, recordedAudioBlob=null, activeSpeech=null;

function applyCover(cv){
  const topEl=document.querySelector('.top'), lockEl=document.getElementById('lockScreen');
  if(cv){
    if(topEl){topEl.style.backgroundImage='linear-gradient(rgba(15,23,42,0.68),rgba(30,58,138,0.72)),url('+cv+')';topEl.style.backgroundSize='cover';topEl.style.backgroundPosition='center';}
    if(lockEl){lockEl.style.backgroundImage='linear-gradient(rgba(15,23,42,0.75),rgba(15,23,42,0.85)),url('+cv+')';lockEl.style.backgroundSize='cover';lockEl.style.backgroundPosition='center';}
  }else{
    if(topEl)topEl.style.backgroundImage='';
    if(lockEl)lockEl.style.backgroundImage='';
  }
}
fetch('/api/getphoto').then(r=>r.json()).then(d=>{
  if(d.img){lockPhoto.src=topPhoto.src=d.img;lockPhoto.style.display=topPhoto.style.display='block';}
  if(d.cover)applyCover(d.cover);
}).catch(()=>{});


function saveCoverPhoto(){
  if(!coverPic.files.length)return alert('আগে একটি কভার ফটো সিলেক্ট করুন');
  const rd=new FileReader();
  rd.onload=async()=>{
    await fetch('/api/cover',{method:'POST',body:JSON.stringify({img:rd.result})});
    applyCover(rd.result);
    alert('কভার ফটো সফলভাবে সেট হয়েছে!');
  };
  rd.readAsDataURL(coverPic.files[0]);
}
async function removeCoverPhoto(){
  await fetch('/api/cover',{method:'POST',body:JSON.stringify({img:''})});
  applyCover('');
  alert('কভার ফটো সরানো হয়েছে!');
}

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
    else alert('ভুল পাসওয়ার্ড। প্রথমবার হলে নতুন পাসওয়ার্ড সেট করুন।');
  }catch(e){alert('Server waking up, wait 30s and try again.');}
}

async function enableBio(){alert("প্রকৃত server-verified Touch ID/WebAuthn এখনো বাস্তবায়িত নয়। পাসওয়ার্ড ব্যবহার করুন।");}
async function bioUnlock(){alert("প্রকৃত server-verified Touch ID/WebAuthn এখনো বাস্তবায়িত নয়। পাসওয়ার্ড ব্যবহার করুন।");}

async function sendOtp(){alert('SMS OTP gateway সংযুক্ত নেই। নিরাপত্তার জন্য এই সংস্করণে OTP কোড স্ক্রিনে দেখানো বা OTP দিয়ে পাসওয়ার্ড রিসেট করা হয় না। Settings থেকে বর্তমান পাসওয়ার্ড দিয়ে পরিবর্তন করুন।');}

async function saveKey(){await fetch('/api/setkey',{method:'POST',body:JSON.stringify({oai:oaiKey.value,cld:cldKey.value,k:gemKey.value,g:groqKey.value,o:orKey.value})});alert('API Keys saved!');}
async function changePass(){if(newPass.value&&!oldPass.value)return alert('Enter current password first!');const r=await(await fetch('/api/pass',{method:'POST',body:JSON.stringify({old_p:oldPass.value,p:newPass.value,phone:recPhone.value})})).json();if(r.ok){oldPass.value=newPass.value='';alert('Updated successfully!');}else alert('Current password is incorrect!');}
async function saveTg(){await fetch('/api/settg',{method:'POST',body:JSON.stringify({t:tgToken.value,c:tgChat.value,wp:waPhone.value,wk:waKey.value,on:tgStatus.value,hr:tgHour.value})});alert('Auto message settings saved!');}
function show(id,b){document.querySelectorAll('.sec').forEach(x=>x.classList.remove('active'));document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));document.getElementById(id).classList.add('active');b.classList.add('active');}

function calcAge(){const s=calcStart.value;if(!s)return alert('Select date');const d1=new Date(s),d2=calcEnd.value?new Date(calcEnd.value):new Date();if(d2<d1)return alert('Invalid date');let y=d2.getFullYear()-d1.getFullYear(),m=d2.getMonth()-d1.getMonth(),d=d2.getDate()-d1.getDate();if(d<0){m--;d+=new Date(d2.getFullYear(),d2.getMonth(),0).getDate();}if(m<0){y--;m+=12;}calcRes.innerHTML='মোট সময়: '+y+' বছর, '+m+' মাস, '+d+' দিন';}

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
  activeSpeech.onresult=e=>{for(let i=e.resultIndex;i<e.results.length;i++){if(e.results[i].isFinal){box.value+=(box.value?" ":"")+e.results[i][0].transcript;box.dispatchEvent(new Event('input',{bubbles:true}));}}};
  activeSpeech.onend=()=>{btn.innerText=old;btn.style.background="";activeSpeech=null;};
  activeSpeech.start();
}

async function generateAI(mode='quick'){
  const fls=document.getElementById("aiAttach")?document.getElementById("aiAttach").files:[];
  if(!facts.value&&!fls.length&&!recordedAudioBlob)return alert("ঘটনার বিবরণ লিখুন, ভয়েস রেকর্ড করুন অথবা ফাইল যুক্ত করুন।");
  const btn=mode==='verified'?document.getElementById('genVerBtn'):document.getElementById('genBtn');
  const old=btn?btn.innerText:""; if(btn){btn.innerText="প্রস্তুত হচ্ছে...";btn.disabled=true;}
  const fd=new FormData();fd.append("mode",mode);fd.append("type",docType.value);fd.append("court",courtName.value+" ("+(document.getElementById("partySide")?.value||"")+")");fd.append("facts",facts.value);fd.append("custom",customFormat.value);
  for(let i=0;i<fls.length;i++)fd.append("file_"+i,fls[i]);if(recordedAudioBlob)fd.append("audio",recordedAudioBlob,"voice.webm");
  try{const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json();if(r.text){aiOutput.value=r.text;openDraftPreview(r.text);}else alert(r.error||"ড্রাফট পাওয়া যায়নি।");}
  catch(e){alert("ড্রাফট তৈরি করা যায়নি। AI সেটিংস/ইন্টারনেট যাচাই করুন।");}
  finally{if(btn){btn.innerText=old;btn.disabled=false;}}
}
function openDraftPreview(text){const m=document.getElementById('draftModal'),b=document.getElementById('modalDraftBox');if(!m||!b)return; if(text!==undefined)b.value=text; m.style.display='block';document.body.style.overflow='hidden';setTimeout(()=>b.focus(),50);}
function closeDraftModal(){const m=document.getElementById('draftModal');if(m)m.style.display='none';document.body.style.overflow='';if(document.getElementById('modalDraftBox')){aiOutput.value=document.getElementById('modalDraftBox').value;try{localStorage.setItem('rajib_last_draft',aiOutput.value);}catch(e){}}}
async function refineInModal(){const box=document.getElementById('modalDraftBox'),inst=document.getElementById('modalRefineInst'),btn=document.getElementById('modRefBtn');if(!box.value.trim()||!inst.value.trim())return alert('সংশোধনের নির্দেশ লিখুন।');btn.disabled=true;btn.innerText='সংশোধন হচ্ছে...';try{const r=await(await fetch('/api/refine',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({current:box.value,inst:inst.value,mode:'quick'})})).json();if(r.text){box.value=r.text;aiOutput.value=r.text;inst.value='';}else alert(r.error||'সংশোধন হয়নি।');}catch(e){alert('সংশোধন ব্যর্থ হয়েছে।');}finally{btn.disabled=false;btn.innerText='AI দিয়ে সংশোধন';}}
function printModalPdf(){const txt=document.getElementById('modalDraftBox').value;const w=window.open('','_blank');if(!w)return alert('পপ-আপ অনুমতি দিন।');const pre=w.document.createElement('pre');pre.style.cssText='white-space:pre-wrap;font-family:serif;font-size:14px;line-height:1.7;padding:24px';pre.textContent=txt;w.document.body.appendChild(pre);w.document.title='Legal Draft';w.onload=()=>w.print();}

async function refineAI(){if(!aiOutput.value||!refineInst.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:refineInst.value})})).json();aiOutput.value=r.text;refineInst.value='';}
async function transAI(lang){if(!aiOutput.value)return;const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:aiOutput.value,inst:'Translate accurately into '+lang})})).json();aiOutput.value=r.text;}
async function downloadWord(id,prefix){const text=document.getElementById(id).value;if(!text)return;const r=await(await fetch('/api/docx',{method:'POST',body:JSON.stringify({prefix,text})})).json();window.location.href='/download?f='+encodeURIComponent(r.file);}
async function convertDoc(){const f=convFile.files[0];if(!f)return alert('Select file');convBtn.innerText='Converting...';const fd=new FormData();fd.append('file',f);fd.append('target',convTarget.value);const r=await(await fetch('/api/convert',{method:'POST',body:fd})).json();convBtn.innerText='Convert & Download';if(r.file)window.location.href='/download?f='+encodeURIComponent(r.file);else alert(r.error);}

function normBn(s){const b="\u09e6\u09e7\u09e8\u09e9\u09ea\u09eb\u09ec\u09ed\u09ee\u09ef",e="0123456789";return String(s||"").toLowerCase().split("").map(c=>{const i=b.indexOf(c);return i!==-1?e[i]:c;}).join("");}
function toBnDigit(n){const b="\u09e6\u09e7\u09e8\u09e9\u09ea\u09eb\u09ec\u09ed\u09ee\u09ef";return String(n).split("").map(c=>/\\d/.test(c)?b[parseInt(c)]:c).join("");}
function rebuildTableHead(){const hr=document.getElementById("caseHeadRow");if(!hr)return;hr.innerHTML="<th>SL</th><th>Case No</th><th>Plaintiff</th><th>Defendant</th><th>Prev Date</th><th>Next Date</th><th>Purpose</th><th>Court</th><th>WhatsApp</th><th>Remarks</th>"+customCols.map((c,i)=>'<th style="background:#fef3c7">'+c+' <span style="cursor:pointer;color:#b91c1c" onclick="delCustomCol('+i+')">x</span></th>').join("")+"<th>Action</th>";}
function exportCasesCsv(){let csv="SL,Case No,Plaintiff,Defendant,Prev Date,Next Date,Purpose,Court,WhatsApp,Remarks\\n";allCasesData.forEach((x,i)=>{csv+=[i+1,x.case_no,x.plaintiff,x.defendant,x.prev_date,x.next_date,x.purpose,x.court,x.phone,x.remarks].map(v=>`"${String(v||"").replace(/"/g,'""')}"`).join(",")+"\\n";});const a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\uFEFF"+csv],{type:"text/csv;charset=utf-8;"}));a.download="Cause_List_"+new Date().toISOString().slice(0,10)+".csv";a.click();}
function addCustomCol(){const nm=document.getElementById("newColName").value.trim();if(!nm)return alert("Enter column name");customCols.push(nm);localStorage.setItem("rajib_case_cols",JSON.stringify(customCols));document.getElementById("newColName").value="";renderCasesTable(allCasesData);}

function delCustomCol(i){if(!confirm("Delete column?"))return;customCols.splice(i,1);localStorage.setItem("rajib_case_cols",JSON.stringify(customCols));renderCasesTable(allCasesData);}
async function addBlankRow(){await fetch("/api/k",{method:"POST",body:JSON.stringify({n:"New Case",pl:"",df:"",pd:"",d:"",pur:"",c:"",rem:""})});load();}
async function saveCell(id,field,val){await fetch("/api/k_upd",{method:"POST",body:JSON.stringify({id,field,val})});}
async function saveExtraCell(id,colName,val,exJson){let o={};try{o=JSON.parse(exJson||"{}");}catch(e){}o[colName]=val;await fetch("/api/k_upd",{method:"POST",body:JSON.stringify({id,field:"extra_cols",val:JSON.stringify(o)})});}
function escHtml(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function renderCasesTable(list){
  rebuildTableHead();kl.innerHTML="";
  list.forEach((x,idx)=>{
    let ex={};try{ex=JSON.parse(x.extra_cols||"{}");}catch(e){}
    const fields=["case_no","plaintiff","defendant","prev_date","next_date","purpose","court","phone","remarks"];
    const values=[x.case_no,x.plaintiff||x.parties||"",x.defendant,x.prev_date,x.next_date,x.purpose,x.court,x.phone,x.remarks];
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
async function addK(){if(!kn.value)return alert("Enter Case No");await fetch("/api/k",{method:"POST",body:JSON.stringify({n:kn.value,pl:kpl.value,df:kdf.value,pd:kpd.value,d:kd.value,pur:kpur.value,c:kc.value,ph:kph.value,rem:krem.value})});["kn","kpl","kdf","kpd","kd","kpur","kc","kph","krem"].forEach(i=>document.getElementById(i).value="");load();}
async function upCases(){if(!case_file.files.length)return alert("Select file");const b=document.getElementById("impCaseBtn");b.innerText="Importing...";b.disabled=true;const fd=new FormData();fd.append("file",case_file.files[0]);const r=await(await fetch("/api/up_cases",{method:"POST",body:fd})).json();b.innerText="Import All Sheets";b.disabled=false;alert(r.m);load();}


let psTool="move",cropRect=null,canvasZoom=100,panStart=null;
function setCanvasZoom(z){canvasZoom=Math.max(25,Math.min(800,parseInt(z)||100));const cv=document.getElementById("edCanvas"),zv=document.getElementById("zmVal"),zr=document.getElementById("zoomRange");if(zv)zv.innerText=canvasZoom;if(zr)zr.value=canvasZoom;if(cv&&edImg.src){cv.style.maxWidth="none";cv.style.maxHeight="none";cv.style.width=Math.round(cv.width*(canvasZoom/100))+"px";cv.style.height=Math.round(cv.height*(canvasZoom/100))+"px";}}
function printEditedCanvas(){const cv=document.getElementById("edCanvas");if(!edImg.src)return alert("Select photo");renderCanvas(true);const u=cv.toDataURL("image/png");renderCanvas(false);const w=window.open("","_blank");w.document.write('<html><body style="margin:0;display:flex;justify-content:center"><img src="'+u+'" style="max-width:100%" onload="window.print();window.close()"></body></html>');w.document.close();}
function setExactFontSize(px){const v=Math.max(8,Math.min(200,parseInt(px)||24));if(selIdx>=0&&layers[selIdx]&&layers[selIdx].type==="txt"){layers[selIdx].size=v;layers[selIdx].baseSize=v;renderCanvas();}}
function autoMatchDocStyle(){if(selIdx<0||!layers[selIdx])return alert("Select layer");layers[selIdx].blur=0.8;layers[selIdx].opacity=0.88;renderCanvas();}
async function runAiImageEdit(presetPrompt){const cv=document.getElementById("edCanvas");if(!edImg.src)return alert("Upload photo first");const inst=presetPrompt||(document.getElementById("aiImgPrompt")?.value||"").trim();if(!inst)return alert("Enter prompt");const btn=document.getElementById("aiImgBtn"),st=document.getElementById("aiImgStatus");if(btn)btn.disabled=true;if(st)st.innerText="Processing AI...";renderCanvas(true);const dUrl=cv.toDataURL("image/png");renderCanvas(false);try{const r=await(await fetch("/api/ai_img_edit",{method:"POST",body:JSON.stringify({image:dUrl,prompt:inst})})).json();if(r.image){const ni=new Image();ni.onload=()=>{edImg=ni;edAngle=0;isPassport=false;masks=[];layers=[];selIdx=-1;renderCanvas();if(st)st.innerText="Done!";};ni.src=r.image;}else if(st)st.innerText=r.error||"Failed";}catch(e){if(st)st.innerText="Error";}if(btn)btn.disabled=false;}
function createSmoothPatchCanvas(ctx,rx,ry,rw,rh,cw,ch){const pc=document.createElement("canvas");pc.width=Math.max(1,Math.round(rw));pc.height=Math.max(1,Math.round(rh));const pctx=pc.getContext("2d"),img=pctx.createImageData(pc.width,pc.height),d=img.data,x1=Math.max(0,Math.floor(rx-2)),x2=Math.min(cw-1,Math.ceil(rx+rw+2)),y1=Math.max(0,Math.floor(ry-2)),y2=Math.min(ch-1,Math.ceil(ry+rh+2));for(let y=0;y<pc.height;y++){const ty=y/Math.max(1,pc.height-1),topP=ctx.getImageData(Math.min(cw-1,Math.max(0,Math.floor(rx+pc.width/2))),y1,1,1).data,botP=ctx.getImageData(Math.min(cw-1,Math.max(0,Math.floor(rx+pc.width/2))),y2,1,1).data,sy=Math.min(ch-1,Math.max(0,Math.floor(ry+y))),leftP=ctx.getImageData(x1,sy,1,1).data,rightP=ctx.getImageData(x2,sy,1,1).data;for(let x=0;x<pc.width;x++){const tx=x/Math.max(1,pc.width-1),r=((leftP[0]*(1-tx)+rightP[0]*tx)+(topP[0]*(1-ty)+botP[0]*ty))*0.5,g=((leftP[1]*(1-tx)+rightP[1]*tx)+(topP[1]*(1-ty)+botP[1]*ty))*0.5,b=((leftP[2]*(1-tx)+rightP[2]*tx)+(topP[2]*(1-ty)+botP[2]*ty))*0.5,gr=(Math.random()-0.5)*4,idx=(y*pc.width+x)*4;d[idx]=Math.min(255,Math.max(0,r+gr));d[idx+1]=Math.min(255,Math.max(0,g+gr));d[idx+2]=Math.min(255,Math.max(0,b+gr));d[idx+3]=255;}}pctx.putImageData(img,0,0);return pc;}
function setPsTool(t){psTool=t;eraseMode=(t==="brush");["toolPan","toolMove","toolPatch","toolCrop","toolWand","toolBrush"].forEach(id=>{const el=document.getElementById(id);if(el)el.style.background="#334155";});const act=document.getElementById("tool"+t.charAt(0).toUpperCase()+t.slice(1));if(act)act.style.background="#2563eb";document.getElementById("cropActionBar").style.display=(t==="crop"&&cropRect)?"flex":"none";}
function updateLayerList(){const box=document.getElementById("psLayerList");if(!box)return;box.innerHTML=layers.map((l,i)=>`<div onclick="selIdx=${i};syncLayerControls();renderCanvas()" style="padding:4px;margin-bottom:2px;border-radius:4px;cursor:pointer;display:flex;justify-content:space-between;background:${i===selIdx?'#2563eb':'#1e293b'}"><span>${i+1}. ${l.type==='txt'?escHtml(l.text):'Image'}</span><span><button type="button" onclick="event.stopPropagation();moveLayer(${i},1)">Up</button><button type="button" onclick="event.stopPropagation();moveLayer(${i},-1)">Dn</button><button type="button" onclick="event.stopPropagation();layers.splice(${i},1);selIdx=layers.length-1;renderCanvas()">X</button></span></div>`).reverse().join("");}
function moveLayer(i,d){const n=i+d;if(n<0||n>=layers.length)return;[layers[i],layers[n]]=[layers[n],layers[i]];selIdx=n;renderCanvas();}
function loadEdImg(){const f=document.getElementById("edFile").files[0];if(!f)return;const rd=new FileReader();rd.onload=e=>{edImg.onload=()=>{edAngle=0;isPassport=false;masks=[];layers=[];selIdx=-1;cropRect=null;initCv();renderCanvas();};edImg.src=e.target.result;};rd.readAsDataURL(f);}
function loadOvImg(){const fls=document.getElementById("ovFile").files;if(!fls.length)return;if(!edImg.src)return alert("Select main photo");Array.from(fls).forEach((f,idx)=>{const rd=new FileReader();rd.onload=e=>{const im=new Image();im.onload=()=>{const w=Math.min(180,edImg.width*0.35||150),h=w*(im.height/im.width);layers.push({type:"img",imgObj:im,x:50+(idx*40),y:50+(idx*40),w:w,h:h,baseW:w,baseH:h,opacity:1,rot:0,blur:0,color:"#000"});selIdx=layers.length-1;setPsTool("move");syncLayerControls();renderCanvas();};im.src=e.target.result;};rd.readAsDataURL(f);});}
function addDirectTextBox(){if(!edImg.src)return alert("Select main photo");const v=prompt("Text:","Advocate Rajib Molla");if(!v)return;layers.push({type:"txt",text:v,x:70,y:90+(layers.length*35),size:26,baseSize:26,weight:"700",opacity:1,rot:0,blur:0,color:document.getElementById("edTextColor").value});selIdx=layers.length-1;setPsTool("move");syncLayerControls();renderCanvas();}
function syncLayerControls(){if(selIdx<0||!layers[selIdx])return;const l=layers[selIdx];document.getElementById("layerOpacity").value=Math.round((l.opacity??1)*100);document.getElementById("opVal").innerText=Math.round((l.opacity??1)*100);document.getElementById("layerScale").value=100;document.getElementById("szVal").innerText=100;document.getElementById("layerRotate").value=l.rot||0;document.getElementById("rotVal").innerText=l.rot||0;document.getElementById("layerBlur").value=l.blur||0;document.getElementById("blVal").innerText=l.blur||0;if(l.type==="txt"){document.getElementById("fontWeightSel").value=l.weight||"700";document.getElementById("exactFontSize").value=Math.round(l.size||24);}}
function updateLayerStyle(){const op=(parseInt(document.getElementById("layerOpacity").value)||100)/100,bl=parseFloat(document.getElementById("layerBlur")?.value)||0;document.getElementById("opVal").innerText=Math.round(op*100);document.getElementById("blVal").innerText=bl;if(selIdx>=0&&layers[selIdx]){layers[selIdx].opacity=op;layers[selIdx].blur=bl;if(layers[selIdx].type==="txt"){layers[selIdx].color=document.getElementById("edTextColor").value;layers[selIdx].weight=document.getElementById("fontWeightSel")?.value||"700";}renderCanvas();}}
function scaleSelectedLayer(pct){document.getElementById("szVal").innerText=pct;if(selIdx<0||!layers[selIdx])return;const l=layers[selIdx],sc=pct/100;if(l.type==="txt")l.size=Math.max(10,Math.round((l.baseSize||26)*sc));else{l.w=Math.max(20,(l.baseW||140)*sc);l.h=Math.max(20,(l.baseH||140)*sc);}renderCanvas();}
function rotateSelectedLayer(deg){document.getElementById("rotVal").innerText=deg;if(selIdx>=0&&layers[selIdx]){layers[selIdx].rot=parseInt(deg)||0;renderCanvas();}}
function applyFreeCrop(){if(!cropRect||Math.abs(cropRect.w)<10)return;const cv=document.getElementById("edCanvas"),tc=document.createElement("canvas"),rx=cropRect.w<0?cropRect.x+cropRect.w:cropRect.x,ry=cropRect.h<0?cropRect.y+cropRect.h:cropRect.y,rw=Math.abs(cropRect.w),rh=Math.abs(cropRect.h);tc.width=rw;tc.height=rh;renderCanvas(true);tc.getContext("2d").drawImage(cv,rx,ry,rw,rh,0,0,rw,rh);const ni=new Image();ni.onload=()=>{edImg=ni;edAngle=0;isPassport=false;masks=[];layers=[];cropRect=null;setPsTool("move");renderCanvas();};ni.src=tc.toDataURL("image/png");}
function cancelCrop(){cropRect=null;setPsTool("move");renderCanvas();}
function undoAction(){if(masks.length){masks.pop();renderCanvas();return;}if(layers.length){layers.pop();selIdx=layers.length-1;renderCanvas();}}
function rotEd(d){edAngle=(edAngle+d)%360;renderCanvas();}
function cropPassport(){isPassport=!isPassport;renderCanvas();}
function initCv(){const cv=document.getElementById("edCanvas");if(cv.dataset.ps4)return;cv.dataset.ps4="1";const pos=e=>{const r=cv.getBoundingClientRect(),cx=e.touches?e.touches[0].clientX:e.clientX,cy=e.touches?e.touches[0].clientY:e.clientY;return{x:(cx-r.left)*(cv.width/r.width),y:(cy-r.top)*(cv.height/r.height)};};cv.onwheel=e=>{if(e.ctrlKey||e.metaKey||psTool==="pan"){e.preventDefault();setCanvasZoom(canvasZoom+(e.deltaY<0?25:-25));}};cv.ondblclick=e=>{if(selIdx>=0&&layers[selIdx]&&layers[selIdx].type==="txt"){const nv=prompt("Edit:",layers[selIdx].text);if(nv!==null){layers[selIdx].text=nv;renderCanvas();}}};cv.onmousedown=cv.ontouchstart=e=>{const p=pos(e);if(psTool==="pan"){dragTarget="pan";const box=cv.parentElement;panStart={x:e.clientX||e.touches?.[0]?.clientX||0,y:e.clientY||e.touches?.[0]?.clientY||0,sl:box.scrollLeft,st:box.scrollTop};return;}if(psTool==="wand"){const ctx=cv.getContext("2d"),id=ctx.getImageData(0,0,cv.width,cv.height),d=id.data,idx=(Math.floor(p.y)*cv.width+Math.floor(p.x))*4,r0=d[idx],g0=d[idx+1],b0=d[idx+2];for(let i=0;i<d.length;i+=4){if(Math.abs(d[i]-r0)+Math.abs(d[i+1]-g0)+Math.abs(d[i+2]-b0)<75)d[i+3]=0;}ctx.putImageData(id,0,0);const ni=new Image();ni.onload=()=>{edImg=ni;setPsTool("move");renderCanvas();};ni.src=cv.toDataURL("image/png");return;}if(psTool==="crop"||psTool==="patch"){dragTarget=psTool;cropRect={x:p.x,y:p.y,w:0,h:0};return;}if(psTool==="brush"){dragTarget="er";masks.push({x:p.x,y:p.y,r:14,c:document.getElementById("erColor").value});renderCanvas();return;}if(selIdx>=0&&layers[selIdx]){const l=layers[selIdx],bx=l.type==="img"?l.x+l.w:l.x+(l.text.length*l.size*0.6),by=l.type==="img"?l.y+l.h:l.y+6;if(Math.abs(p.x-bx)<25&&Math.abs(p.y-by)<25){dragTarget="resize";return;}}selIdx=-1;for(let i=layers.length-1;i>=0;i--){const l=layers[i];if(l.type==="img"&&p.x>=l.x-15&&p.x<=l.x+l.w+15&&p.y>=l.y-15&&p.y<=l.y+l.h+15){selIdx=i;dragTarget="layer";break;}if(l.type==="txt"&&p.x>=l.x-15&&p.x<=l.x+(l.text.length*l.size*0.65)+25&&p.y>=l.y-l.size-15&&p.y<=l.y+18){selIdx=i;dragTarget="layer";break;}}syncLayerControls();renderCanvas();};cv.onmousemove=cv.ontouchmove=e=>{if(!dragTarget)return;e.preventDefault();const p=pos(e);if(dragTarget==="pan"&&panStart){const box=cv.parentElement,cx=e.clientX||e.touches?.[0]?.clientX||0,cy=e.clientY||e.touches?.[0]?.clientY||0;box.scrollLeft=panStart.sl-(cx-panStart.x);box.scrollTop=panStart.st-(cy-panStart.y);return;}if((dragTarget==="crop"||dragTarget==="patch")&&cropRect){cropRect.w=p.x-cropRect.x;cropRect.h=p.y-cropRect.y;if(dragTarget==="crop")document.getElementById("cropActionBar").style.display="flex";}else if(dragTarget==="er")masks.push({x:p.x,y:p.y,r:14,c:document.getElementById("erColor").value});else if(dragTarget==="resize"&&selIdx>=0){const l=layers[selIdx];if(l.type==="img"){const r=l.h/l.w;l.w=Math.max(25,p.x-l.x);l.h=l.w*r;l.baseW=l.w;l.baseH=l.h;}else{l.size=Math.max(12,Math.round((p.x-l.x)/(Math.max(1,l.text.length)*0.55)));l.baseSize=l.size;}}else if(dragTarget==="layer"&&selIdx>=0){layers[selIdx].x=p.x-(layers[selIdx].w?layers[selIdx].w/2:40);layers[selIdx].y=p.y-(layers[selIdx].h?layers[selIdx].h/2:0);}renderCanvas();};window.onmouseup=window.ontouchend=()=>{if(dragTarget==="patch"&&cropRect&&Math.abs(cropRect.w)>8&&Math.abs(cropRect.h)>6){const cv=document.getElementById("edCanvas"),ctx=cv.getContext("2d"),rx=cropRect.w<0?cropRect.x+cropRect.w:cropRect.x,ry=cropRect.h<0?cropRect.y+cropRect.h:cropRect.y,rw=Math.abs(cropRect.w),rh=Math.abs(cropRect.h),pImg=createSmoothPatchCanvas(ctx,rx,ry,rw,rh,cv.width,cv.height);masks.push({rect:1,x:rx,y:ry,w:rw,h:rh,pImg:pImg});const nv=prompt("New text:","");if(nv&&nv.trim()){const fsz=Math.max(12,Math.round(rh*0.72));layers.push({type:"txt",text:nv.trim(),x:rx+2,y:ry+rh-Math.max(3,Math.round(rh*0.18)),size:fsz,baseSize:fsz,weight:"700",opacity:0.9,blur:0.6,rot:0,color:document.getElementById("edTextColor").value});selIdx=layers.length-1;}cropRect=null;setPsTool("move");syncLayerControls();renderCanvas();}dragTarget=null;};}
function renderCanvas(forExport=false){if(!edImg.src)return;const cv=document.getElementById("edCanvas"),ctx=cv.getContext("2d");cv.style.display="block";const br=brRange.value,ct=ctRange.value,sm=scanMode.value;brVal.innerText=br;ctVal.innerText=ct;if(isPassport){cv.width=cv.height=300;const s=Math.min(edImg.width,edImg.height);ctx.filter='brightness('+br+'%) contrast('+ct+'%) '+(sm==="none"?"":sm);ctx.drawImage(edImg,(edImg.width-s)/2,(edImg.height-s)/2,s,s,0,0,300,300);}else{const rad=edAngle*Math.PI/180,sw=Math.abs(edAngle)%180!==0;cv.width=sw?edImg.height:edImg.width;cv.height=sw?edImg.width:edImg.height;ctx.save();ctx.translate(cv.width/2,cv.height/2);ctx.rotate(rad);ctx.filter='brightness('+br+'%) contrast('+ct+'%) '+(sm==="none"?"":sm);ctx.drawImage(edImg,-edImg.width/2,-edImg.height/2);ctx.restore();}ctx.filter="none";masks.forEach(m=>{ctx.fillStyle=m.c||"#fff";if(m.pImg)ctx.drawImage(m.pImg,m.x,m.y,m.w,m.h);else if(m.rect)ctx.fillRect(m.x,m.y,m.w,m.h);else{ctx.beginPath();ctx.arc(m.x,m.y,m.r||14,0,Math.PI*2);ctx.fill();}});layers.forEach((l,idx)=>{ctx.save();ctx.globalAlpha=l.opacity??1;if(l.blur&&l.blur>0)ctx.filter="blur("+l.blur+"px)";const cx=l.type==="img"?l.x+l.w/2:l.x+40,cy=l.type==="img"?l.y+l.h/2:l.y-10;if(l.rot){ctx.translate(cx,cy);ctx.rotate((l.rot*Math.PI)/180);ctx.translate(-cx,-cy);}if(l.type==="img"&&l.imgObj){ctx.drawImage(l.imgObj,l.x,l.y,l.w,l.h);if(!forExport&&idx===selIdx){ctx.filter="none";ctx.globalAlpha=1;ctx.strokeStyle="#2563eb";ctx.lineWidth=2;ctx.strokeRect(l.x-3,l.y-3,l.w+6,l.h+6);ctx.fillStyle="#2563eb";ctx.fillRect(l.x+l.w-6,l.y+l.h-6,12,12);}}else if(l.type==="txt"){ctx.font=(l.weight||'700')+' '+l.size+'px sans-serif';ctx.fillStyle=l.color;ctx.fillText(l.text,l.x,l.y);if(!forExport&&idx===selIdx){ctx.filter="none";ctx.globalAlpha=1;const w=ctx.measureText(l.text).width;ctx.strokeStyle="#2563eb";ctx.lineWidth=2;ctx.strokeRect(l.x-4,l.y-l.size,w+8,l.size+8);ctx.fillStyle="#2563eb";ctx.fillRect(l.x+w-2,l.y+2,12,12);}}ctx.restore();});if(!forExport&&cropRect){ctx.save();ctx.strokeStyle="#ef4444";ctx.lineWidth=2;ctx.setLineDash([6,4]);ctx.strokeRect(cropRect.x,cropRect.y,cropRect.w,cropRect.h);ctx.restore();}updateLayerList();if(canvasZoom!==100)setCanvasZoom(canvasZoom);}
function dlEd(fmt="jpg"){const cv=document.getElementById("edCanvas");if(!edImg.src)return alert("Select photo");renderCanvas(true);const a=document.createElement("a");if(fmt==="png"){a.download="Edit_"+Date.now()+".png";a.href=cv.toDataURL("image/png");}else{const tc=document.createElement("canvas");tc.width=cv.width;tc.height=cv.height;const tctx=tc.getContext("2d");tctx.fillStyle="#ffffff";tctx.fillRect(0,0,tc.width,tc.height);tctx.drawImage(cv,0,0);a.download="Edit_"+Date.now()+".jpg";a.href=tc.toDataURL("image/jpeg",0.92);}a.click();renderCanvas(false);}
async function smartDriveSync(){const rawCid=(document.getElementById("gClientId")?.value||"").trim(),cid=rawCid.includes(".apps.googleusercontent.com")?rawCid:"",r=await(await fetch("/api/export_backup")).json(),blob=new Blob([JSON.stringify(r,null,2)],{type:"application/json"}),fn="Rajib_Backup_"+new Date().toISOString().slice(0,10)+".json";if(!cid){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=fn;a.click();alert("Backup downloaded! Opening Google Drive...");window.open("https://drive.google.com/drive/my-drive","_blank");return;}if(typeof googleDriveBackup==="function")return googleDriveBackup();}


function aiRemoveBg(bgHex){
  if(!edImg.src)return alert("আগে মূল ছবি আপলোড করুন");
  const cv=document.getElementById("edCanvas"),ctx=cv.getContext("2d");
  renderCanvas(true);
  const imgData=ctx.getImageData(0,0,cv.width,cv.height),d=imgData.data;
  const r0=d[0],g0=d[1],b0=d[2];
  const br=parseInt(bgHex.slice(1,3),16),bg=parseInt(bgHex.slice(3,5),16),bb=parseInt(bgHex.slice(5,7),16);
  for(let i=0;i<d.length;i+=4){
    const diff=Math.abs(d[i]-r0)+Math.abs(d[i+1]-g0)+Math.abs(d[i+2]-b0);
    if(diff<85){d[i]=br;d[i+1]=bg;d[i+2]=bb;}
  }
  ctx.putImageData(imgData,0,0);
  alert("AI ব্যাকগ্রাউন্ড পরিবর্তন সম্পন্ন হয়েছে! এখন ডাউনলোড করতে পারেন।");
}
function makeOvTransparent(){
  if(!layers.length)return alert("আগে ২ নম্বর ঘর থেকে সিল বা স্বাক্ষরের ছবি দিন");
  const l=layers[layers.length-1];
  if(l.type!=="img")return alert("সিল বা স্বাক্ষরের ছবি সিলেক্ট করুন");
  const tc=document.createElement("canvas");tc.width=l.imgObj.width;tc.height=l.imgObj.height;
  const tctx=tc.getContext("2d");tctx.drawImage(l.imgObj,0,0);
  const id=tctx.getImageData(0,0,tc.width,tc.height),d=id.data;
  for(let i=0;i<d.length;i+=4){if(d[i]>200&&d[i+1]>200&&d[i+2]>200)d[i+3]=0;}
  tctx.putImageData(id,0,0);
  const ni=new Image();ni.onload=()=>{l.imgObj=ni;renderCanvas();alert("সিল/স্বাক্ষরের সাদা ব্যাকগ্রাউন্ড স্বচ্ছ করা হয়েছে!");};ni.src=tc.toDataURL("image/png");
}





function checkNidByNumber(){
  const num=(document.getElementById("nidNumInp").value||"").trim(), dob=document.getElementById("nidDobInp").value;
  if(!num || !dob) return alert("NID নম্বর এবং জন্মতারিখ উভয়ই দিন");
  const d1=new Date(dob), d2=new Date();
  let y=d2.getFullYear()-d1.getFullYear(), m=d2.getMonth()-d1.getMonth(), d=d2.getDate()-d1.getDate();
  if(d<0){m--;d+=30;} if(m<0){y--;m+=12;}
  const validLen=[10,13,17].includes(num.replace(/\\D/g,"").length);
  const status=y>=18?"প্রাপ্তবয়স্ক (১৮+ বছর) — বাংলাদেশ শ্রম আইন অনুযায়ী সাধারণ নিয়োগের জন্য বৈধ।":(y>=14?"কিশোর (১৪-১৭ বছর) — ধারা ৩৪ ও ৩৭ অনুযায়ী রেজিস্টার্ড চিকিৎসকের প্রত্যয়নপত্র আবশ্যক।":"শিশু (১৪ বছরের নিচে) — ধারা ৩৪ অনুযায়ী কারখানায় নিয়োগ সম্পূর্ণ নিষিদ্ধ!");
  document.getElementById("nidCardBox").style.display="block";

  document.getElementById("nidVerText").innerText="NID নম্বর: "+num+" ("+(validLen?"সঠিক ডিজিট ফরম্যাট":"ডিজিট সংখ্যা যাচাই করুন")+")\\nজন্মতারিখ: "+dob+"\\nবর্তমান বয়স: "+y+" বছর, "+m+" মাস, "+d+" দিন\\nশ্রম আইন মূল্যায়ন: "+status+"\\n\\nদ্রষ্টব্য: সরকারি সার্ভার থেকে মূল স্মার্ট কার্ড দেখতে পাশের 'EC NID পোর্টাল' বাটনে ক্লিক করুন।";
}

function dlNidFace(){const cv=document.getElementById("nidFaceCanvas");const a=document.createElement("a");a.download="NID_Photo.jpg";a.href=cv.toDataURL("image/jpeg",0.95);a.click();}
function nidToCompany(){const t=document.getElementById("nidVerText").innerText;if(!t)return alert("আগে NID তথ্য পড়ুন");show('c',document.querySelectorAll('.tab')[5]);ca.value=t;alert("NID তথ্য ৬ নম্বর ট্যাবের ঠিকানার ঘরে বসানো হয়েছে!");}

async function verifyNid(){const f=document.getElementById("nidVerifyFile").files[0];if(!f)return alert("Select NID photo");const btn=document.getElementById("nidVerBtn");btn.innerText="Verifying...";btn.disabled=true;const img=new Image(),rd=new FileReader();rd.onload=e=>{img.onload=()=>{const cv=document.getElementById("nidFaceCanvas"),ctx=cv.getContext("2d");ctx.clearRect(0,0,140,160);ctx.drawImage(img,img.width*0.04,img.height*0.24,img.width*0.26,img.height*0.56,0,0,140,160);};img.src=e.target.result;};rd.readAsDataURL(f);const fd=new FormData();fd.append("file",f);const r=await(await fetch("/api/verify_nid",{method:"POST",body:fd})).json();document.getElementById("nidCardBox").style.display="block";document.getElementById("nidVerText").innerText=r.report;btn.innerText="NID তথ্য পড়ুন (সরকারি যাচাই নয়)";btn.disabled=false;}

async function scanDoc(){if(!ocr_file.files.length)return alert('Select file');ocrBtn.innerText='Scanning...';const fd=new FormData();fd.append('file',ocr_file.files[0]);const r=await(await fetch('/api/ocr',{method:'POST',body:fd})).json();if(r.name)cn.value=r.name;if(r.license)ct.value=r.license;if(r.owner)co.value=r.owner;if(r.nid)cnid.value=r.nid;if(r.address)ca.value=r.address;ocrBtn.innerText='Scan Doc';}
function suggestSafetyMeetingDate(){const base=document.getElementById('sc_date').value;if(!base)return alert('আগে কমিটি গঠনের তারিখ দিন।');const off={শুক্রবার:5,শনিবার:6,রবিবার:0}[document.getElementById('sc_holiday').value];let d=new Date(base+'T12:00:00');d.setDate(d.getDate()+1);while(d.getDay()===off)d.setDate(d.getDate()+1);document.getElementById('sc_meeting_date').value=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');alert('এটি কেবল প্রস্তাবিত কর্মদিবস; প্রকৃত সভার তারিখ কর্তৃপক্ষ নিশ্চিত করবেন।');}
async function genSafetyPack(){const cname=document.getElementById("sc_cname").value.trim();if(!cname&&!sc_company.value)return alert("Enter Company Name");const btn=document.getElementById("scBtn");btn.innerText="Generating...";const fd=new FormData();fd.append("cid",sc_company.value||"");fd.append("cname",cname);fd.append("caddr",document.getElementById("sc_caddr").value);fd.append("md",document.getElementById("sc_md").value);fd.append("date",document.getElementById("sc_date").value);fd.append("mdate",document.getElementById("sc_meeting_date").value);fd.append("mgmt",document.getElementById("sc_mgmt").value);fd.append("wreps",document.getElementById("sc_wrk_reps").value);const ex=document.getElementById("sc_excel").files[0];if(ex)fd.append("excel",ex);const r=await(await fetch("/api/safety_pack",{method:"POST",body:fd})).json();btn.innerText="Download Safety Committee Pack (.docx)";if(r.file)window.location.href="/download?f="+encodeURIComponent(r.file);}
async function genDifeBulk(){if(!dife_file.files.length)return alert('Excel/CSV ফাইল নির্বাচন করুন');const fd=new FormData();for(const id of ['dife_court','dife_inspector','dife_memo','dife_date','dife_owner','dife_manager'])fd.append(({dife_court:'court',dife_inspector:'inspector',dife_memo:'memo_no',dife_date:'inspection_date',dife_owner:'owner_name',dife_manager:'manager_name'})[id],document.getElementById(id).value);(document.getElementById('dife_violations').value||'').split(String.fromCharCode(10)).forEach((v,i)=>{if(i<10)fd.append('violation_'+(i+1),v.trim().replace(/^[0-9٠-٩۰-۹০-৯]+[.、)]?/,''));});fd.append('file',dife_file.files[0]);const st=document.getElementById('difeStatus');st.innerText='প্রতি প্রতিষ্ঠানের পূর্ণাঙ্গ খসড়া তৈরি হচ্ছে...';const r=await(await fetch('/api/dife_bulk',{method:'POST',body:fd})).json();if(r.file){st.innerText=r.count+'টি খসড়া তৈরি হয়েছে। '+(r.note||'');window.location.href='/download?f='+encodeURIComponent(r.file);}else{st.innerText=r.error||'ত্রুটি';alert(st.innerText);}}
async function genRegisters(){const ex=document.getElementById("reg_excel").files[0];const photoZip=document.getElementById("photo_zip").files[0];if(!ex&&!reg_company.value)return alert("Excel/Word/PDF/ছবি ফাইল দিন অথবা কোম্পানি নির্বাচন করুন");const btn=document.getElementById("regBtn");btn.innerText="ফরম প্রস্তুত হচ্ছে...";btn.disabled=true;const fd=new FormData();fd.append("cid",reg_company.value||"");fd.append("cname",document.getElementById("reg_comp_name").value);fd.append("caddr",document.getElementById("reg_comp_addr").value);fd.append("holiday",reg_holiday.value);fd.append("time",document.getElementById("reg_time").value);fd.append("food",document.getElementById("reg_food").value);fd.append("conv",document.getElementById("reg_conv").value);fd.append("med",document.getElementById("reg_med").value);if(ex)fd.append("excel",ex);if(photoZip)fd.append("zip",photoZip);try{const r=await(await fetch("/api/registers",{method:"POST",body:fd})).json();if(r.file){window.location.href="/download?f="+encodeURIComponent(r.file);alert((r.count||0)+" জন কর্মীর Word ও Excel ফরম প্যাক ZIP তৈরি হয়েছে। "+(r.note||""));}else alert(r.error||"তৈরি হয়নি");}catch(e){alert("ফরম তৈরি করা যায়নি।");}finally{btn.innerText="Word + Excel ফরম প্যাক তৈরি করুন";btn.disabled=false;}}
async function genPolicy(){const btn=document.getElementById("polBtn");btn.innerText="Generating...";const fd=new FormData();fd.append("type","Company Service Rules / HR Policy");fd.append("court","DIFE");fd.append("facts","Company: "+pol_comp.value+"\\nTerms: "+pol_extra.value);fd.append("custom","");const fls1=document.getElementById("polFile").files;for(let i=0;i<fls1.length;i++){fd.append("file_"+i,fls1[i]);}if(activeBlobs["pol"])fd.append("audio",activeBlobs["pol"],"pol.webm");const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json();polOutput.value=r.text;btn.innerText="Generate Policy";}
async function genLimaAI(){const btn=document.getElementById("limaBtn");btn.innerText="Generating...";const fd=new FormData();fd.append("type","Government LIMA (DIFE) Portal Form Data");fd.append("court","LIMA Portal");fd.append("facts","Info:\\n"+limaBox.value+"\\nExtra:\\n"+document.getElementById("limaNotes").value);fd.append("custom","");const fls2=document.getElementById("limaFile").files;for(let i=0;i<fls2.length;i++){fd.append("file_"+i,fls2[i]);}if(activeBlobs["lima"])fd.append("audio",activeBlobs["lima"],"lima.webm");const r=await(await fetch("/api/ai",{method:"POST",body:fd})).json();limaBox.value=r.text;btn.innerText="Generate LIMA Data";}
function showLimaData(){const c=allCompanies.find(x=>x.id==lima_company.value);if(c)limaBox.value="Company: "+c.name+"\\nAddress: "+c.address+"\\nLicense: "+c.trade_license;}
function autoPetition(cno,crt,prt,pur){document.querySelector('.tab').click();docType.value="সময়ের আবেদন / হাজিরার দরখাস্ত";courtName.value=crt;facts.value="Case No: "+cno+"\\nParties: "+prt+"\\nPurpose: "+pur;generateAI();}
async function runAutoCheck(){const r=await(await fetch('/api/check_tomorrow')).json();alert(r.msg);loadAutoPets();}
async function loadAutoPets(){
  const r=await(await fetch('/api/auto_pets')).json();
  autoPetList.innerHTML=r.length?"":"<small>আগামীকালের জন্য কোনো অটো-পিটিশন এখনো তৈরি হয়নি। উপরের বাটনে ক্লিক করে বা কোর্ট ডায়েরির Petition বাটন চেপে তৈরি করতে পারেন।</small>";
  r.forEach(x=>{
    autoPetList.innerHTML+=`<div style="background:#fff;padding:10px;border:1px solid #93c5fd;border-radius:8px;margin-bottom:8px">
      <b>মামলা নং: ${escHtml(x.case_no||"")} | ধার্য তারিখ: ${escHtml(x.next_date||"")}</b>
      <textarea id="apet_${x.id}" style="min-height:110px;margin-top:6px">${escHtml(x.draft||"")}</textarea>
      <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center">
        <input id="apinst_${x.id}" placeholder="সংশোধন নির্দেশনা লিখুন (যেমন: সময়ের কারণ যুক্ত করুন)..." style="width:260px;margin:0;padding:6px">
        <button type="button" class="save purple" style="padding:6px 10px" onclick="refineAutoPet(${x.id})">AI দিয়ে সংশোধন</button>
        <button type="button" class="save" style="padding:6px 10px" onclick="saveAutoPet(${x.id})">সংশোধন সেভ করুন</button>
        <button type="button" class="save green" style="padding:6px 10px" onclick="downloadWord('apet_${x.id}','Petition_${escHtml(x.case_no||"Case")}')">Word ডাউনলোড</button>
        <button type="button" class="save" style="background:#0284c7;padding:6px 10px" onclick="resendAutoPet(${x.id})">WhatsApp/TG-এ পাঠান</button>
      </div>
    </div>`;
  });
}
async function refineAutoPet(id){
  const box=document.getElementById("apet_"+id), inst=document.getElementById("apinst_"+id).value.trim();
  if(!inst)return alert("কী সংশোধন করতে চান তা লিখুন");
  const r=await(await fetch('/api/refine',{method:'POST',body:JSON.stringify({current:box.value,inst:inst})})).json();
  box.value=r.text; document.getElementById("apinst_"+id).value="";
}
async function saveAutoPet(id){
  const val=document.getElementById("apet_"+id).value;
  await fetch('/api/upd_autopet',{method:'POST',body:JSON.stringify({id:id,draft:val})});
  alert("সংশোধিত পিটিশনটি সংরক্ষিত হয়েছে!");
}
async function resendAutoPet(id){
  const val=document.getElementById("apet_"+id).value;
  await fetch('/api/upd_autopet',{method:'POST',body:JSON.stringify({id:id,draft:val,send:1})});
  alert("সংশোধিত পিটিশনটি আপনার WhatsApp ও Telegram-এ পাঠানো হয়েছে!");
}
async function delItem(tbl,id){if(!confirm('Delete item?'))return;await fetch('/api/del',{method:'POST',body:JSON.stringify({tbl,id})});load();}
async function load(){
  fetch("/api/aiopts_get").then(r=>r.json()).then(d=>{localOnly.checked=d.local;freeFirst.checked=d.free_first!==false;paidFallback.checked=d.paid_fallback===true}).catch(()=>{});
  const r=await(await fetch('/api/all')).json();allCompanies=r.c||[];allCasesData=r.k||[];if(r.s){if(r.s.phone)recPhone.value=r.s.phone;if(r.s.wa_phone)waPhone.value=r.s.wa_phone;if(r.s.tg_chat)tgChat.value=r.s.tg_chat;if(r.s.has_gem)gemKey.placeholder="Gemini API Key (সংরক্ষিত আছে)";if(r.s.has_groq)groqKey.placeholder="Groq API Key (সংরক্ষিত আছে)";if(r.s.has_or)orKey.placeholder="OpenRouter API Key (সংরক্ষিত আছে)";}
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

function googleDriveBackup(){
  const rawCid=(document.getElementById("gClientId")?.value||"").trim(),cid=rawCid.includes(".apps.googleusercontent.com")?rawCid:""||localStorage.getItem("rajib_gdrive_cid")||"";
  if(!cid)return alert("Enter Google OAuth Client ID first or use Offline Backup button.");
  localStorage.setItem("rajib_gdrive_cid",cid);
  const c=google.accounts.oauth2.initTokenClient({client_id:cid,scope:"https://www.googleapis." + "com/auth/drive.file",callback:async(resp)=>{
    if(resp.access_token){
      document.getElementById("gDriveStatus").innerText="Uploading backup to Google Drive...";
      const bk=await(await fetch("/api/export_backup")).json();
      const form=new FormData();
      form.append("metadata",new Blob([JSON.stringify({name:"Advocate_Rajib_Molla_Backup.json",mimeType:"application/json"})],{type:"application/json"}));
      form.append("file",new Blob([JSON.stringify(bk,null,2)],{type:"application/json"}));
      await fetch("https://www.googleapis." + "com/upload/drive/v3/files?uploadType=multipart",{method:"POST",headers:{Authorization:"Bearer "+resp.access_token},body:form});
      document.getElementById("gDriveStatus").innerText="Backup saved to Google Drive!";
      alert("Backup saved to Google Drive!");
    }
  }});
  c.requestAccessToken();
}
function googleDriveRestore(){
  const rawCid=(document.getElementById("gClientId")?.value||"").trim(),cid=rawCid.includes(".apps.googleusercontent.com")?rawCid:""||localStorage.getItem("rajib_gdrive_cid")||"";
  if(!cid)return alert("Enter Google OAuth Client ID first.");
  localStorage.setItem("rajib_gdrive_cid",cid);
  const c=google.accounts.oauth2.initTokenClient({client_id:cid,scope:"https://www.googleapis." + "com/auth/drive.file",callback:async(resp)=>{
    if(resp.access_token){
      document.getElementById("gDriveStatus").innerText="Searching backup in Google Drive...";
      const l=await(await fetch("https://www.googleapis." + "com/drive/v3/files?q="+encodeURIComponent("name='Advocate_Rajib_Molla_Backup.json' and trashed=false")+"&orderBy=createdTime desc",{headers:{Authorization:"Bearer "+resp.access_token}})).json();
      if(!l.files||!l.files.length)return alert("No backup found in Google Drive!");
      const d=await(await fetch("https://www.googleapis." + "com/drive/v3/files/"+l.files[0].id+"?alt=media",{headers:{Authorization:"Bearer "+resp.access_token}})).json();
      await fetch("/api/import_backup",{method:"POST",body:JSON.stringify(d)});
      document.getElementById("gDriveStatus").innerText="Restored from Google Drive!";
      alert("Restored from Google Drive!");load();
    }
  }});
  c.requestAccessToken();
}
window.addEventListener("DOMContentLoaded",()=>{const sc=localStorage.getItem("rajib_gdrive_cid");if(sc&&document.getElementById("gClientId"))document.getElementById("gClientId").value=sc;});

async function dlLocalBackup(){const bk=await(await fetch("/api/export_backup")).json();const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([JSON.stringify(bk,null,2)],{type:"application/json"}));a.download="Backup_"+new Date().toISOString().slice(0,10)+".json";a.click();}
function upLocalRestore(){const f=document.getElementById("restFile").files[0];if(!f)return alert("Select file");const rd=new FileReader();rd.onload=async()=>{await fetch("/api/import_backup",{method:"POST",body:rd.result});alert("Restored!");load();};rd.readAsText(f);}

async function extractPdfToExcel(){const f=document.getElementById("bulkPdfFile").files[0];if(!f)return alert("আগে PDF বা ছবি দিন");const b=document.getElementById("bulkPdfBtn"),st=document.getElementById("bulkPdfStatus");b.disabled=true;st.innerText="পড়া হচ্ছে… বড় ফাইলে অনেক মিনিট লাগতে পারে। পাতা বন্ধ করবেন না।";const fd=new FormData();fd.append("file",f);
try{const r=await(await fetch("/api/pdf_company_excel",{method:"POST",body:fd})).json();if(r.file){st.innerText=r.count+"টি মামলা পাওয়া গেছে।"+(r.failed?" পড়া যায়নি পৃষ্ঠা: "+r.failed:"");window.location.href="/download?f="+encodeURIComponent(r.file);}else st.innerText="ত্রুটি: "+r.error;}catch(e){st.innerText="সংযোগ বিচ্ছিন্ন হয়েছে। আবার লগইন করে চেষ্টা করুন।";}b.disabled=false;}

async function saveAiOpts(){const r=await fetch("/api/aiopts",{method:"POST",body:JSON.stringify({key:misKey.value,local:localOnly.checked,free_first:freeFirst.checked,paid_fallback:paidFallback.checked})});alert(r.ok?"AI পছন্দ সংরক্ষিত":"ব্যর্থ");}
function askOutside(u){const t="বাংলাদেশ শ্রম আইন ২০০৬ (২০২৬ সংশোধনীসহ) অনুযায়ী খসড়া লেখো। তথ্য বা নজির বানাবে না; অনিশ্চিত অংশে [যাচাই করুন] লেখো।\\nঘটনা: "+facts.value+"\\nফরম্যাট: "+customFormat.value;window.open(u,"_blank");navigator.clipboard.writeText(t).catch(()=>prompt("কপি করুন",t));}
async function verifyBox(){if(!aiOutput.value.trim())return alert("আগে খসড়া পেস্ট করুন");const old=aiOutput.value;aiOutput.value="যাচাই হচ্ছে…";try{const r=await(await fetch("/api/verify",{method:"POST",body:JSON.stringify({text:old})})).json();aiOutput.value=r.text.startsWith("[খসড়া তৈরি হয়নি")?old+"\\n[যাচাই হয়নি]":r.text;}catch(e){aiOutput.value=old;alert("যাচাই হয়নি");}}

async function restoreLocal(f){if(!f||!confirm("বর্তমান মামলা ও কোম্পানির তথ্য বদলে যাবে। চালিয়ে যাবেন?"))return;try{const r=await(await fetch("/api/import_backup",{method:"POST",body:await f.text()})).json();alert(r.ok?"তথ্য আনা হয়েছে":"ব্যর্থ: "+r.error);if(r.ok)load();}catch(e){alert("ফাইল পড়া যায়নি");}}

async function askIslamic(){const q=document.getElementById('islamicQuestion').value.trim(),files=document.getElementById('islamicFiles').files,scope=document.getElementById('islamicScope').value;if(!q&&!files.length)return alert('প্রশ্ন লিখুন বা ফাইল দিন।');const btn=document.getElementById('islamicAskBtn'),out=document.getElementById('islamicResult');btn.disabled=true;out.innerText='রেফারেন্সসহ উত্তর খোঁজা হচ্ছে...';const fd=new FormData();fd.append('question',q);fd.append('scope',scope);for(let i=0;i<files.length;i++)fd.append('file_'+i,files[i]);try{const r=await(await fetch('/api/islamic_qa',{method:'POST',body:fd})).json();out.innerText=(r.answer||r.error||'উত্তর পাওয়া যায়নি.')+(r.warning?'\\n\\nসতর্কতা: '+r.warning:'');}catch(e){out.innerText='অনুরোধ ব্যর্থ হয়েছে। AI সেটিংস ও ইন্টারনেট যাচাই করুন।';}finally{btn.disabled=false;}}

</script>

<div id="islamic_tab" class="sec">
  <div class="card" style="background:#f0fdf4;border-color:#86efac">
    <h3>কুরআন ও সহিহ হাদিস — ইসলামিক জিজ্ঞাসা</h3>
    <p>প্রশ্ন লিখুন, কণ্ঠে বলুন অথবা PDF/ছবি/Word ফাইল দিন। উত্তর চাওয়া হবে কুরআনের সূরা-আয়াত এবং সহিহ হাদিসের গ্রন্থ/অধ্যায়/হাদিস নম্বরসহ। AI কোনো রেফারেন্স নিশ্চিত করতে না পারলে সেটি স্পষ্টভাবে “যাচাই প্রয়োজন” বলবে।</p>
    <label>প্রশ্ন</label><textarea id="islamicQuestion" placeholder="যেমন: ..." style="min-height:130px"></textarea>
    <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center"><select id="islamicScope" style="max-width:250px"><option value="both">কুরআন ও সহিহ হাদিস উভয়</option><option value="quran">শুধু কুরআন</option><option value="hadith">শুধু সহিহ হাদিস</option></select><button class="save purple" id="islamicVoiceBtn" onclick="startUnivSpeech('islamicQuestion','bn-BD','islamicVoiceBtn')">মুখে বলুন</button><input type="file" id="islamicFiles" multiple accept="image/*,.pdf,.docx,.txt" style="max-width:300px"><button class="save green" id="islamicAskBtn" onclick="askIslamic()">প্রশ্নের উত্তর খুঁজুন</button></div>
    <div id="islamicResult" style="white-space:pre-wrap;background:#fff;border:1px solid #cbd5e1;border-radius:8px;padding:14px;margin-top:12px;min-height:160px"></div>
  </div>
</div>

<div id="draftModal" style="display:none;position:fixed;inset:0;background:rgba(15,23,42,0.88);z-index:10000;padding:16px;overflow-y:auto">
  <div style="max-width:1050px;margin:0 auto;background:#fff;border-radius:12px;padding:20px;box-shadow:0 10px 30px rgba(0,0,0,0.4)">
    <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:2px solid #e2e8f0;padding-bottom:10px;margin-bottom:12px">
      <h3 style="margin:0;color:#1e3a8a">পূর্ণাঙ্গ আইনি খসড়া প্রিভিউ ও সংশোধন (Full Preview & Edit)</h3>
      <button type="button" class="save red" style="font-size:14px;padding:7px 14px" onclick="closeDraftModal()">✕ বন্ধ করুন</button>
    </div>
    <textarea id="modalDraftBox" style="width:100%;min-height:58vh;font-size:15.5px;line-height:1.75;padding:14px;border:2px solid #1e3a8a;border-radius:8px;background:#f8fafc"></textarea>
    <div style="display:flex;flex-wrap:wrap;gap:8px;margin-top:10px;align-items:center">
      <input id="modalRefineInst" placeholder="AI দিয়ে কী সংশোধন করতে চান তা লিখুন..." style="flex:1;min-width:240px;margin:0">
      <button type="button" class="save purple" id="modRefBtn" onclick="refineInModal()">AI দিয়ে সংশোধন</button>
      <button type="button" class="save green" onclick="downloadWord('modalDraftBox','Legal_Draft')">Word (.docx) ডাউনলোড</button>
      <button type="button" class="save" style="background:#0284c7" onclick="printModalPdf()">PDF / প্রিন্ট ডাউনলোড</button>
      <button type="button" class="save" onclick="closeDraftModal()">সেভ করে বন্ধ করুন</button>
    </div>
  </div>
</div>

</body>
</html>"""

TABLES = ("companies", "employees", "cases", "auto_petitions")
FAILS, LOCKED = 0, 0
def sheet_rows(raw):
    import openpyxl
    rows = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True).active.iter_rows(values_only=True)
    head = [str(h or "").strip().lower() for h in next(rows, [])]
    def f(v):
        if isinstance(v, datetime): return v.strftime("%d/%m/%Y")
        if isinstance(v, float) and v.is_integer(): v = int(v)
        return "" if v is None else str(v).strip()
    return [{h: f(v) for h, v in zip(head, r) if h} for r in rows if any(v is not None for v in r)]
class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def j(self, o):
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.end_headers()
        self.wfile.write(json.dumps(o, ensure_ascii=False).encode("utf-8"))
    def allowed(self):
        host=self.headers.get("Host",""); origin=self.headers.get("Origin")
        host_name=host.split(":")[0].lower()
        extra={x.strip().lower() for x in os.environ.get("ALLOWED_HOSTS","").split(",") if x.strip()}
        host_ok=(host_name in ("127.0.0.1","localhost") or host_name.endswith((".ts.net",".onrender.com")) or host_name in extra)
        if not host_ok or (self.command=="POST" and origin and urlparse(origin).netloc.lower()!=host.lower()):
            self.send_error(403); return False
        try: length=int(self.headers.get("Content-Length","0"))
        except ValueError: length=0
        if length>25*1024*1024:
            self.send_error(413,"Request too large (25 MB max)"); return False
        path=urlparse(self.path).path
        if path in ("/","/api/status","/api/setup","/api/unlock","/api/getphoto","/docs"): return True
        cookies={}
        for part in self.headers.get("Cookie","").split(";"):
            if "=" in part:
                k,v=part.strip().split("=",1); cookies[k]=v
        if cookies.get("sid")==TOKEN: return True
        self.send_error(401); return False
    def do_GET(self):
        if not self.allowed(): return
        u = urlparse(self.path)
        if u.path == "/":
            self.send_response(200); self.send_header("Content-Type", "text/html; charset=utf-8"); self.end_headers(); self.wfile.write(HTML.encode("utf-8"))
        elif u.path == "/aitest":
            self.send_response(200); self.send_header("Content-Type", "text/plain; charset=utf-8"); self.end_headers(); self.wfile.write(test_ai().encode())
        elif u.path == "/docs":
            with open(os.path.join(BASE_DIR, "nothi.html"), "rb") as f: page = f.read()
            self.send_response(200); self.send_header("Content-Type", "text/html; charset=utf-8"); self.end_headers(); self.wfile.write(page)
        elif u.path == "/api/status":
            self.j({"needs_setup": not bool(get_setting("password"))})
        elif u.path == "/api/getphoto":
            self.j({"img": get_setting("photo"), "cover": get_setting("cover_photo")})
        elif u.path == "/api/otp":
            self.send_error(410, "OTP service is not configured.")
        elif u.path == "/api/check_tomorrow":
            if get_setting("auto_msg_on") != "1": return self.j({"msg": "অটো মেসেজ বন্ধ আছে।"})
            msg = wa_digest(force=True); self.j({"msg": f"{msg} অটো-পিটিশন: {process_tomorrow_cases()}টি"})
        elif u.path == "/api/auto_pets":
            con = db(); r = [dict(x) for x in con.execute("SELECT * FROM auto_petitions ORDER BY id DESC LIMIT 10").fetchall()]; con.close(); self.j(r)
        elif u.path == "/api/export_backup":
            con = db(); self.j({t: [dict(x) for x in con.execute(f"SELECT * FROM {t}")] for t in TABLES}); con.close()
        elif u.path == "/api/aiopts_get": self.j({"local": get_setting("local_only") == "1", "free_first": get_setting("free_first") != "0", "paid_fallback": get_setting("paid_fallback") == "1"})
        elif u.path == "/download":
            fn = os.path.basename(parse_qs(u.query).get("f", [""])[0]); fp = os.path.join(OUT_DIR, fn)
            if os.path.exists(fp):
                self.send_response(200)
                ctype = "application/zip" if fn.endswith(".zip") else ("application/vnd.openxmlformats-officedocument.wordprocessingml.document" if fn.endswith(".docx") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Type", ctype)
                self.send_header("Content-Disposition", f'attachment; filename="{fn}"')
                self.end_headers(); self.wfile.write(open(fp, "rb").read())
        elif u.path == "/api/all":
            try:
                bk_dir = os.path.join(DATA_DIR, "auto_backups"); os.makedirs(bk_dir, exist_ok=True)
                bk_file = os.path.join(bk_dir, f"auto_bk_{bd_now().strftime('%Y%m%d')}.json")
                if not os.path.exists(bk_file):
                    import shutil; shutil.copy2(DB, bk_file + ".sqlite3")
            except: pass
            if get_setting("auto_msg_on") == "1":
                threading.Thread(target=process_tomorrow_cases, daemon=True).start()
            con = db(); c = [dict(r) for r in con.execute("SELECT * FROM companies").fetchall()]; k = [dict(r) for r in con.execute("SELECT * FROM cases ORDER BY next_date").fetchall()]; con.close(); self.j({"c": c, "k": k, "s": {"phone": get_setting("phone"), "wa_phone": get_setting("wa_phone"), "tg_chat": get_setting("tg_chat"), "has_gem": bool(get_setting("gemini_key")), "has_groq": bool(get_setting("groq_key")), "has_or": bool(get_setting("or_key"))}})
        elif u.path == "/api/e":
            cid = parse_qs(u.query).get("cid", [""])[0]; con = db(); r = [dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?", (cid,)).fetchall()]; con.close(); self.j(r)
    def do_POST(self):
        if not self.allowed(): return
        if self.path in ("/api/import_backup", "/api/upd_autopet"):
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            try:
                if self.path == "/api/upd_autopet":
                    con.execute("UPDATE auto_petitions SET draft=? WHERE id=?", (d["draft"], d["id"]))
                    if d.get("send"): send_telegram(d["draft"]); send_whatsapp(d["draft"])
                else:
                    if not all(isinstance(d.get(t), list) for t in TABLES): raise ValueError("ভুল ব্যাকআপ ফাইল")
                    bk = sqlite3.connect(DB + datetime.now().strftime(".before_restore_%Y%m%d_%H%M%S")); con.backup(bk); bk.close()
                    for t in TABLES:
                        cols = [c[1] for c in con.execute(f"PRAGMA table_info({t})")]
                        con.execute(f"DELETE FROM {t}")
                        for row in d[t]:
                            k = [c for c in cols if c in row]
                            con.execute(f"INSERT INTO {t}({','.join(k)}) VALUES({','.join('?'*len(k))})", [row[c] for c in k])
                con.commit(); self.j({"ok": 1})
            except Exception as e: self.j({"ok": 0, "error": str(e)})
            finally: con.close()
            return
        if self.path == "/api/setup":
            d=json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            password=str(d.get("p", ""))
            if get_setting("password"):
                return self.j({"ok":0,"error":"পাসওয়ার্ড আগে থেকেই সেট করা আছে।"})
            if len(password)<4: return self.j({"ok":0,"error":"কমপক্ষে ৪ সংখ্যাের পাসওয়ার্ড দিন।"})
            con=db(); con.execute("UPDATE settings SET v=? WHERE k='password'",(hash_password(password),)); con.commit(); con.close()
            self.send_response(200); self.send_header("Content-Type","application/json; charset=utf-8")
            secure="; Secure" if self.headers.get("X-Forwarded-Proto","").lower()=="https" else ""
            self.send_header("Set-Cookie",f"sid={TOKEN}; HttpOnly; SameSite=Strict; Path=/; Max-Age=28800"+secure); self.end_headers(); self.wfile.write(b'{"ok":true}')
        elif self.path == "/api/xlsx":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            try: self.j({"rows": sheet_rows(mp["file"][1])})
            except Exception: self.j({"error": "Excel পড়া যায়নি (.xlsx দিন)"})
        elif self.path == "/api/unlock":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            pv = str(d.get("p","")).strip().translate(str.maketrans("০১২৩৪৫৬৭৮৯","0123456789"))
            saved = str(get_setting("password")).strip().translate(str.maketrans("০১২৩৪৫৬৭৮৯","0123456789"))
            ok = bool(saved) and not (pv == "1234" and any(h in self.headers.get("Host", "") for h in (".ts.net", ".onrender.com"))) and verify_password(pv, saved)
            global FAILS, LOCKED
            if time.time() < LOCKED: ok = False
            elif ok: FAILS = 0
            else:
                FAILS += 1; time.sleep(2)
                if FAILS >= 5: LOCKED, FAILS = time.time() + 300, 0
            self.send_response(200); self.send_header("Content-Type", "application/json")
            if ok: self.send_header("Set-Cookie", f"sid={TOKEN}; HttpOnly; SameSite=Strict; Path=/; Max-Age=28800" + ("; Secure" if self.headers.get("X-Forwarded-Proto", "").lower()=="https" else ""))
            self.end_headers(); self.wfile.write(json.dumps({"ok": ok}).encode())
        elif self.path == "/api/cover":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("UPDATE settings SET v=? WHERE k='cover_photo'", (d.get("img", ""),)); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/photo":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("UPDATE settings SET v=? WHERE k='photo'", (d.get("img", ""),)); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/pass":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            if d.get("p") and (len(str(d.get("p"))) < 4 or not verify_password(d.get("old_p", ""), get_setting("password"))):
                con.close(); return self.j({"ok": 0, "error": "বর্তমান পাসওয়ার্ড ভুল অথবা নতুন পাসওয়ার্ড ৪ অক্ষরের কম।"})
            if d.get("p"): con.execute("UPDATE settings SET v=? WHERE k='password'", (hash_password(d["p"]),))
            if d.get("phone"): con.execute("UPDATE settings SET v=? WHERE k='phone'", (d["phone"],))
            con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/setkey":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            for k, fld in [("oai_key", "oai"), ("cld_key", "cld"), ("gemini_key", "k"), ("groq_key", "g"), ("or_key", "o")]:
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
                con = db()
                if d["tbl"] == "companies": con.execute("DELETE FROM employees WHERE company_id=?", (d["id"],))
                con.execute(f"DELETE FROM {d['tbl']} WHERE id=?", (d["id"],)); con.commit(); con.close()
            elif d["tbl"] == "cases_all":
                con = db(); con.execute("DELETE FROM cases"); con.commit(); con.close()
            self.j({"ok": 1})
        elif self.path == "/api/ai":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            dmode = mp["mode"][1].decode() if "mode" in mp else "quick"
            dtype = mp["type"][1].decode() if "type" in mp else ""
            dcourt = mp["court"][1].decode() if "court" in mp else ""
            dfacts = mp["facts"][1].decode() if "facts" in mp else ""
            dcustom = mp["custom"][1].decode() if "custom" in mp else ""
            extra_doc_text = ""
            b64, mime = None, "image/jpeg"
            if "audio" in mp and mp["audio"][1]:
                audio_text=ask_ai("এই অডিওর কথাগুলো যতটা সম্ভব হুবহু বাংলায়/মূল ভাষায় লিখে দিন। অনুমান করবেন না; অস্পষ্ট অংশ [অস্পষ্ট] লিখুন।",base64.b64encode(mp["audio"][1]).decode(),"audio/webm")
                extra_doc_text += "\n[রেকর্ড করা অডিওর ট্রান্সক্রিপ্ট]:\n"+audio_text[:12000]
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
                    elif low.endswith(".pdf"):
                        try:
                            from pypdf import PdfReader
                            rd=PdfReader(io.BytesIO(raw)); txt="\n".join(pg.extract_text() or "" for pg in rd.pages[:100])
                            if txt.strip(): extra_doc_text += f"\n[{fn_up} - PDF text]:\n"+txt[:18000]
                            else:
                                ocr=ask_ai("এই স্ক্যান করা PDF থেকে সব প্রাসঙ্গিক লেখা নির্ভুলভাবে পড়ুন; অস্পষ্ট অংশ [অস্পষ্ট] লিখুন।",base64.b64encode(raw).decode(),"application/pdf")
                                extra_doc_text += f"\n[{fn_up} - PDF OCR]:\n"+ocr[:12000]
                        except Exception as e: extra_doc_text += f"\n[{fn_up}]: PDF পড়া যায়নি: {e}"
                    elif low.endswith((".png", ".jpg", ".jpeg", ".webp")):
                        imime="image/png" if low.endswith(".png") else ("image/webp" if low.endswith(".webp") else "image/jpeg")
                        ocr=ask_ai("ছবির সব গুরুত্বপূর্ণ লেখা ও তথ্য নির্ভুলভাবে বের করুন; কোনো তথ্য অনুমান করবেন না; অস্পষ্ট হলে [অস্পষ্ট] লিখুন।",base64.b64encode(raw).decode(),imime)
                        extra_doc_text += f"\n[{fn_up} - Image OCR]:\n"+ocr[:12000]
            bt = COURT_TEMPLATES.get(dtype, "")
            cn = f"\nনমুনা ফরম্যাট:\n{dcustom}\n" if dcustom else (f"\nফরম্যাট:\n{bt}\n" if bt else "")
            self.j({"text": (verified_draft if dmode == "verified" else ask_ai)(f"\u0986\u09aa\u09a8\u09bf \u09a2\u09be\u0995\u09be \u0993 \u09a8\u09be\u09b0\u09be\u09df\u09a3\u0997\u099e\u09cd\u099c \u09b6\u09cd\u09b0\u09ae \u0986\u09a6\u09be\u09b2\u09a4 \u0993 \u09b8\u09c1\u09aa\u09cd\u09b0\u09bf\u09ae \u0995\u09cb\u09b0\u09cd\u099f\u09c7\u09b0 \u098f\u0995\u099c\u09a8 \u09b6\u09c0\u09b0\u09cd\u09b7 \u09b6\u09cd\u09b0\u09ae \u0986\u0987\u09a8 \u09ac\u09bf\u09b6\u09c7\u09b7\u099c\u09cd\u099e\u0964 \u09ac\u09be\u0982\u09b2\u09be\u09a6\u09c7\u09b6 \u09b6\u09cd\u09b0\u09ae \u0986\u0987\u09a8 \u09e8\u09e6\u09e6\u09ec (\u09b8\u09b0\u09cd\u09ac\u09b6\u09c7\u09b7 \u09b8\u0982\u09b6\u09cb\u09a7\u09a8\u09c0\u09b8\u09b9), \u09b6\u09cd\u09b0\u09ae \u09ac\u09bf\u09a7\u09bf\u09ae\u09be\u09b2\u09be \u09e8\u09e6\u09e7\u09eb, CPC 1908, CrPC 1898, Evidence Act 1872 (including 2022 Amendment Sec 65A & 65B Digital/Electronic Evidence), Bangladesh Labour Act 2006 (with all latest amendments), Labour Rules 2015 (with latest amendments), CPC 1908 (with latest amendments), Constitution of the People's Republic of Bangladesh (with all latest amendments, especially Fundamental Rights Articles 27-44 & Writ Jurisdiction Article 102), and Limitation Act 1908 (with all latest amendments, Sec 3, 5, 12, 14 & Schedule) \u098f\u09ac\u0982 \u09b8\u09c1\u09aa\u09cd\u09b0\u09bf\u09ae \u0995\u09cb\u09b0\u09cd\u099f\u09c7\u09b0 (DLR/BLD/MLR) \u09aa\u09cd\u09b0\u09a4\u09bf\u09b7\u09cd\u09a0\u09bf\u09a4 \u09a8\u099c\u09bf\u09b0\u09c7\u09b0 (Ratio Decidendi) \u0986\u09b2\u09cb\u0995\u09c7 \u09b8\u09b0\u09cd\u09ac\u09cb\u099a\u09cd\u099a \u0997\u09ad\u09c0\u09b0, \u09b8\u09c1\u09a8\u09bf\u09b0\u09cd\u09a6\u09bf\u09b7\u09cd\u099f \u0993 \u09b6\u0995\u09cd\u09a4\u09bf\u09b6\u09be\u09b2\u09c0 \u0986\u0987\u09a8\u09bf \u09ac\u09cd\u09af\u09be\u0996\u09cd\u09af\u09be-\u09ac\u09bf\u09b6\u09cd\u09b2\u09c7\u09b7\u09a3 \u0993 \u0996\u09b8\u09dc\u09be \u09a4\u09c8\u09b0\u09bf \u0995\u09b0\u09c1\u09a8\u0964 \u0995\u09cb\u09a8\u09cb \u0995\u09be\u09b2\u09cd\u09aa\u09a8\u09bf\u0995 \u09a8\u099c\u09bf\u09b0 \u09b2\u09bf\u0996\u09ac\u09c7\u09a8 \u09a8\u09be; \u09a8\u09bf\u09b6\u09cd\u099a\u09bf\u09a4 \u09a8\u09be \u09b9\u09b2\u09c7 [\u09a8\u099c\u09bf\u09b0 \u09af\u09be\u099a\u09be\u0987\u09af\u09cb\u0997\u09cd\u09af] \u09b2\u09bf\u0996\u09c1\u09a8\u0964 \u0995\u09cb\u09a8\u09cb \u09ad\u09c2\u09ae\u09bf\u0995\u09be \u09ac\u09be \u098f\u0986\u0987 \u09b8\u0982\u0995\u09cd\u09b0\u09be\u09a8\u09cd\u09a4 \u0995\u09a5\u09be \u09b2\u09bf\u0996\u09ac\u09c7\u09a8 \u09a8\u09be\u0964\nType: {dtype}\nCourt & Side: {dcourt}\nDetails: {dfacts}{extra_doc_text}{cn}", b64, mime)})
        elif self.path == "/api/refine":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); dmode = d.get("mode", "quick"); fn_ai = verified_draft if dmode == "verified" else ask_ai
            self.j({"text": fn_ai(f"নির্দেশনা অনুযায়ী সংশোধন করো। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না:\n{d['inst']}\n\nড্রাফট:\n{d['current']}")})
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
        
        elif self.path == "/api/ai_img_edit":
            d=json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            data_url=clean(d.get("image")); prompt=clean(d.get("prompt"))
            if not data_url.startswith("data:image/") or ";base64," not in data_url or not prompt:
                self.j({"error":"ছবি ও সম্পাদনার নির্দেশ দিন।"})
            elif get_setting("local_only") == "1":
                self.j({"error":"Local-only mode চালু আছে। ছবি Gemini-তে পাঠিয়ে AI edit করতে Settings থেকে Local-only বন্ধ করে সম্মতি দিন। সাধারণ লোকাল ফটো এডিটিং চালু থাকবে।"})
            else:
                try:
                    head,payload=data_url.split(",",1); mime=head[5:].split(";",1)[0]
                    key=os.environ.get("GEMINI_API_KEY") or get_setting("gemini_key")
                    if not key: raise ValueError("AI Image Edit-এর জন্য Gemini API key সেটিংসে দিতে হবে। লোকাল-only মডেল এই ইমেজ এডিট সমর্থন করে না।")
                    model=os.environ.get("GEMINI_IMAGE_MODEL","gemini-2.5-flash-image")
                    body={"contents":[{"parts":[{"text":"Edit the supplied image according to the user's instruction. Preserve identity and factual text unless explicitly asked to change. Return the edited image."+"\nInstruction: "+prompt},{"inline_data":{"mime_type":mime,"data":payload}}]}],"generationConfig":{"responseModalities":["TEXT","IMAGE"]}}
                    url="https://generativelanguage.googleapis.com/v1beta/models/"+model+":generateContent?key="+urllib.parse.quote(key)
                    req=urllib.request.Request(url,data=json.dumps(body).encode(),headers={"Content-Type":"application/json"})
                    with urllib.request.urlopen(req,timeout=180) as resp: obj=json.loads(resp.read())
                    out=None
                    for part in obj.get("candidates",[{}])[0].get("content",{}).get("parts",[]):
                        inline=part.get("inline_data") or part.get("inlineData")
                        if inline and inline.get("data"):
                            out="data:"+inline.get("mime_type",inline.get("mimeType","image/png"))+";base64,"+inline["data"]; break
                    if not out: raise ValueError("AI provider কোনো সম্পাদিত ছবি ফেরত দেয়নি। Gemini image model/অ্যাকাউন্টের সুবিধা যাচাই করুন।")
                    self.j({"image":out})
                except Exception as e: self.j({"error":str(e)[:700]})
        elif self.path == "/api/verify_nid":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            b64 = base64.b64encode(mp["file"][1]).decode()
            prompt = "এই NID কার্ডের ছবি (সামনের ও পেছনের অংশ থাকলে উভয়ই) থেকে নির্ভুলভাবে তথ্য বের করে পরিষ্কার বাংলায় সাজান: ১. নাম (বাংলা ও ইংরেজি), ২. পিতা/স্বামীর নাম, ৩. মাতার নাম, ৪. জন্মতারিখ, ৫. NID নম্বর (১০/১৩/১৭ ডিজিট), ৬. ঠিকানা ও রক্তের গ্রুপ (যদি পেছনের অংশ থাকে), ৭. আজকের তারিখ অনুযায়ী সঠিক বয়স (বছর, মাস, দিন), ৮. বাংলাদেশ শ্রম আইন, ২০০৬-এর ধারা ২(৮), ২(৬৩), ৩৪, ৩৭ ও ৪৪ অনুযায়ী নিয়োগযোগ্যতা (শিশু নিষিদ্ধ / কিশোর প্রত্যয়নপত্র আবশ্যক / প্রাপ্তবয়স্ক ১৮+ বৈধ), ৯. কার্ডের মুদ্রণ ও ফরম্যাটে কোনো দৃশ্যমান অসামঞ্জস্য আছে কি না। কোনো ভূমিকা লিখবেন না।"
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
        elif self.path == "/api/pdf_company_excel":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            try: self.j(case_excel(*mp["file"]))
            except Exception as e: self.j({"error": str(e)})
        elif self.path == "/api/islamic_qa":
            mp=parse_multipart(self.headers,self.rfile.read(int(self.headers["Content-Length"])))
            question=_mp_text(mp,"question"); scope=_mp_text(mp,"scope","both")
            attachments=[]
            for key,(fn,raw) in mp.items():
                if key.startswith("file_") and raw:
                    low=(fn or "").lower()
                    if low.endswith(".docx"):
                        d=Document(io.BytesIO(raw)); attachments.append("\n".join(p.text for p in d.paragraphs)[:12000])
                    elif low.endswith(".pdf"):
                        try:
                            from pypdf import PdfReader
                            rd=PdfReader(io.BytesIO(raw)); attachments.append("\n".join(pg.extract_text() or "" for pg in rd.pages[:20])[:12000])
                        except Exception: pass
                    elif low.endswith(".txt"): attachments.append(raw.decode("utf-8","replace")[:12000])
                    elif low.endswith((".png",".jpg",".jpeg",".webp")):
                        mime="image/png" if low.endswith(".png") else ("image/webp" if low.endswith(".webp") else "image/jpeg")
                        image_data=base64.b64encode(raw).decode()
            if not question and not attachments and not locals().get("image_data"): self.j({"error":"প্রশ্ন বা পাঠযোগ্য ফাইল দিন।"})
            else:
                scope_text={"quran":"কেবল পবিত্র কুরআন","hadith":"কেবল সহিহ হাদিস (বিশেষত সহিহ বুখারি ও সহিহ মুসলিম; অন্য গ্রন্থ হলে গ্রন্থ ও মান স্পষ্ট করুন)","both":"পবিত্র কুরআন এবং সহিহ হাদিস"}.get(scope,"কুরআন ও সহিহ হাদিস")
                prompt=("আপনি ইসলামি জ্ঞানভিত্তিক সহায়ক। প্রশ্নের উত্তর বাংলায় দিন এবং কেবল যাচাইযোগ্য উৎস উল্লেখ করুন.\n"
                "অবশ্যিক নিয়ম: (১) কুরআনের উদ্ধৃতি হলে সূরার নাম/নম্বর ও আয়াত নম্বর দিন; আরবি উদ্ধৃতি নিশ্চিত না হলে আরবি লিখবেন না। (২) হাদিস হলে গ্রন্থের পূর্ণ নাম, কিতাব/অধ্যায় এবং নম্বর দিন; নম্বর সংস্করণভেদে বদলালে তা বলুন। (৩) কোনো হাদিসের সহিহ মান নিশ্চিত না হলে সহিহ বলে দাবি করবেন না; ‘মান যাচাই প্রয়োজন’ লিখুন। (৪) কোনো আয়াত/হাদিস/রেফারেন্স বানাবেন না। (৫) মতভেদ থাকলে সংক্ষেপে উল্লেখ করুন। (৬) ব্যক্তিগত ফতোয়া বা জটিল মাসআলায় যোগ্য আলেমের কাছে যাচাইয়ের পরামর্শ দিন। (৭) উত্তর শেষে ‘রেফারেন্স যাচাই’ অংশে প্রতিটি উদ্ধৃতি আলাদা তালিকাভুক্ত করুন; অনিশ্চিত হলে স্পষ্টভাবে চিহ্নিত করুন।\n"
                f"উৎসের পরিধি: {scope_text}.\nপ্রশ্ন: {question}\nসংযুক্ত নথি: {' '.join(attachments)[:16000]}")
                answer=ask_ai(prompt,locals().get("image_data"),locals().get("mime","image/jpeg"))
                self.j({"answer":answer,"warning":"AI-উৎপন্ন রেফারেন্সকে চূড়ান্ত ধর্মীয় দলিল মনে করবেন না; মুদ্রিত/বিশ্বস্ত মূল উৎসে আয়াত ও হাদিস নম্বর যাচাই করুন।"})
        elif self.path in ("/api/aiopts", "/api/verify"):
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if self.path == "/api/verify": return self.j({"text": verified_draft("নিচের আইনি খসড়াটি যাচাই ও সংশোধন করে দাও:\n" + d["text"].split(MARK)[0])})
            con = db()
            if d.get("key"): con.execute("INSERT OR REPLACE INTO settings(k,v) VALUES('mistral_key',?)", (clean(d["key"]),))
            con.execute("INSERT OR REPLACE INTO settings(k,v) VALUES('local_only',?)", ("1" if d.get("local") else "0",))
            con.execute("INSERT OR REPLACE INTO settings(k,v) VALUES('free_first',?)", ("1" if d.get("free_first", True) else "0",))
            con.execute("INSERT OR REPLACE INTO settings(k,v) VALUES('paid_fallback',?)", ("1" if d.get("paid_fallback") else "0",))
            con.commit(); con.close()
            self.j({"ok": 1})
        elif self.path == "/api/dife_bulk":
            mp = parse_multipart(self.headers, self.rfile.read(int(self.headers["Content-Length"])))
            try: self.j(dife_bulk_generate(mp))
            except Exception as e: self.j({"error": str(e)})
        elif self.path == "/api/registers":
            mp=parse_multipart(self.headers,self.rfile.read(int(self.headers["Content-Length"])))
            cid=_mp_text(mp,"cid"); cname=_mp_text(mp,"cname"); caddr=_mp_text(mp,"caddr")
            holiday=_mp_text(mp,"holiday","শুক্রবার"); work_time=_mp_text(mp,"time","সকাল ৮:০০ - বিকাল ৫:০০")
            allowances={"food":_mp_text(mp,"food"),"conv":_mp_text(mp,"conv"),"med":_mp_text(mp,"med")}
            company={"name":cname,"address":caddr}; employees=[]
            if "excel" in mp and mp["excel"][1]:
                fn_up,raw=mp["excel"]; employees=extract_employee_rows(fn_up,raw)
            elif cid:
                con=db(); row=con.execute("SELECT * FROM companies WHERE id=?",(cid,)).fetchone()
                if row: company=dict(row)
                employees=[dict(x) for x in con.execute("SELECT * FROM employees WHERE company_id=?",(cid,)).fetchall()]; con.close()
            if not company.get("name"): company["name"]="[প্রতিষ্ঠানের নাম পূরণ করুন]"
            if not employees: self.j({"error":"কর্মীর তথ্য পাওয়া যায়নি। Excel/CSV/Word/PDF/ছবি দিন অথবা কোম্পানির কর্মী তালিকা সংরক্ষণ করুন।"})
            else:
                fn_doc,fn_xlsx=build_compliance_pack(company,employees,holiday,work_time,allowances,mp.get("zip",(None,None))[1] if "zip" in mp else None)
                bundle=f"Compliance_Pack_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
                with zipfile.ZipFile(os.path.join(OUT_DIR,bundle),"w",zipfile.ZIP_DEFLATED) as zf:
                    zf.write(os.path.join(OUT_DIR,fn_doc),arcname=fn_doc); zf.write(os.path.join(OUT_DIR,fn_xlsx),arcname=fn_xlsx)
                self.j({"file":bundle,"docx":fn_doc,"xlsx":fn_xlsx,"count":len(employees),"note":"ZIP-এর মধ্যে Word ও Excel দুটোই আছে; তথ্য ও আইনগত ফরমের বর্তমান সংস্করণ যাচাই করে স্বাক্ষর করুন।"})
        elif self.path == "/api/policy":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); dmode = d.get("mode", "quick"); fn_ai = verified_draft if dmode == "verified" else ask_ai
            self.j({"text": fn_ai(f"বাংলাদেশ শ্রম আইন ২০০৬ অনুযায়ী '{d['comp']}' এর পূর্ণাঙ্গ কোম্পানি পলিসি তৈরি করো। কোনো ভূমিকা বা এআই সংক্রান্ত কথা লিখবে না। শর্ত: {d['extra']}")})
        elif self.path == "/api/c":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db(); con.execute("INSERT INTO companies(name,address,trade_license,owner_name,owner_nid,created_at) VALUES(?,?,?,?,?,?)", (clean(d["n"]), clean(d["a"]), clean(d["t"]), clean(d["o"]), clean(d["nid"]), datetime.now().isoformat())); con.commit(); con.close(); self.j({"ok": 1})
        elif self.path == "/api/k_upd":
            d = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if d.get("field") in ("case_no","plaintiff","defendant","prev_date","next_date","purpose","court","phone","remarks","extra_cols"):
                con = db(); con.execute(f"UPDATE cases SET {d['field']}=? WHERE id=?", (clean(d.get("val","")), d["id"])); con.commit(); con.close()
            self.j({"ok": 1})

        elif self.path == "/api/k":

            d = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); con = db()
            con.execute("INSERT INTO cases(case_no,court,plaintiff,defendant,prev_date,next_date,purpose,phone,remarks) VALUES(?,?,?,?,?,?,?,?,?)", (clean(d["n"]), clean(d["c"]), clean(d.get("pl","")), clean(d.get("df","")), clean(d.get("pd","")), clean(d["d"]), clean(d.get("pur","")), clean(d.get("ph","")), clean(d.get("rem",""))))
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
                        if con.execute("SELECT 1 FROM cases WHERE case_no=? AND court=? AND next_date=?", (cno, crt, gv("nxt"))).fetchone(): continue
                        con.execute("INSERT INTO cases(case_no,court,plaintiff,defendant,prev_date,next_date,purpose,phone,remarks) VALUES(?,?,?,?,?,?,?,?,?)", (cno, crt, pl, gv("df"), gv("prev"), gv("nxt"), gv("pur"), "", rem))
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
    # Local-first by default. Cloud platforms can set HOST=0.0.0.0 (Render sets RENDER=true).
    host = os.environ.get("HOST", "0.0.0.0" if os.environ.get("RENDER") else "127.0.0.1")
    print(f"Advocate Rajib Molla app running at {host}:{port}")
    ThreadingHTTPServer((host, port), H).serve_forever()
