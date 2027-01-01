# Advocate Rajib Molla — Enhanced Local Legal & Compliance Assistant

## Mac-এ চালু করা

1. ZIP ফাইল Extract করুন।
2. `START_MAC.command`-এ ডাবল ক্লিক করুন। macOS অনুমতি চাইলে Right-click → Open দিন।
3. প্রথমবার Python package ইনস্টল হবে। Ollama থাকলে লোকাল AI model পরীক্ষা/ডাউনলোড হবে।
4. ব্রাউজারে `http://127.0.0.1:8510` খুলবে। প্রথমবার কমপক্ষে ১০ অক্ষরের নতুন পাসওয়ার্ড সেট করুন।
5. পরবর্তী সময়ে একই পাসওয়ার্ড দিয়ে প্রবেশ করুন।

Terminal থেকে চালাতে হলে ফোল্ডারে গিয়ে:

```bash
chmod +x START_MAC.command
./START_MAC.command
```

## যুক্ত/সংশোধিত ফিচার

- **Quick Search:** প্রতিটি টেক্সট/সার্চ ইনপুটের নিচে Voice Rec, Voice Type, ফাইল নির্বাচন ও Search/AI toolbar। সার্চে লেখা, নির্বাচিত ফাইল এবং রেকর্ড করা অডিও একসঙ্গে পাঠানো যায়।
- **Drafting:** Quick Draft এবং Three-Step Verification আলাদা বোতাম। ড্রাফট প্রথমে বড় Preview/Edit উইন্ডোতে আসে; সংশোধনের পর Word/PDF print বা স্থানীয়ভাবে draft সংরক্ষণ করা যায়।
- **Three-Step Verification:** draft → issue review → revised final. একাধিক AI provider থাকলে আলাদা provider ব্যবহার করার চেষ্টা করে; শুধু একটি provider থাকলে একই model দিয়ে তিনটি ধারাবাহিক pass হয় এবং সেটি আলাদা করে জানায়। এটি সরকারি আইন/গেজেট বা স্বাধীন আইনজীবীর যাচাই নয়।
- **১০ নম্বর ট্যাব:** কুরআন ও সহিহ হাদিসভিত্তিক ইসলামিক প্রশ্নোত্তর। সূরা/আয়াত এবং হাদিস গ্রন্থ/অধ্যায়/নম্বর চাওয়ার নির্দেশ দেওয়া হয়; অনিশ্চিত রেফারেন্স চিহ্নিত করার নির্দেশও আছে। AI-উৎপন্ন ধর্মীয় রেফারেন্স মূল উৎসে যাচাই করতে হবে।
- **DIFE Bulk:** Excel/CSV থেকে প্রতি প্রতিষ্ঠানের আলাদা Word খসড়া, স্মারক নম্বর, মালিক/ব্যবস্থাপক, পরিদর্শনের তারিখ এবং ১০ দফা লঙ্ঘনের টেবিলসহ ZIP। Excel-এ `Company`, `Address`, `Owner`, `Manager`, `Memo`, `Inspection_Date`, `Violation_1` … `Violation_10`, `Section_1` … `Section_10`, `Evidence_1` … `Evidence_10`, `Case_No`, `Sections` শিরোনাম ব্যবহার করুন। উপরের ফর্মে ডিফল্ট মানও দেওয়া যায়।
- **PDF/ছবি থেকে মামলা ও Excel:** PDF-এর selectable text `pypdf` দিয়ে পড়ে; scan PDF/ছবি multimodal AI দিয়ে পড়ার চেষ্টা করে; সর্বোচ্চ ১০০ পৃষ্ঠা, ছোট ছোট page chunk-এ প্রক্রিয়া হয়। Excel-এ Google ও Bing phone-search link থাকে। ফোন নম্বর কেবল নথিতে লেখা থাকলে কপি হয়; ওয়েব লিংক ফলাফল নিজে যাচাই করতে হবে।
- **Compliance Pack:** Excel/CSV/Word/PDF/ছবি থেকে কর্মী-তথ্য পড়ার চেষ্টা; Form-6/ID-card draft, appointment letter, Form-7 service-book draft, Form-8 worker-register summary; Word ও Excel এক ZIP-এ। ZIP photo filenames employee ID-এর সঙ্গে মিললে ID-card draft-এ ছবি বসে।
- **Safety Committee:** সাপ্তাহিক ছুটি বাদ দিয়ে প্রথম সভার একটি প্রস্তাবিত কর্মদিবস সাজেস্ট করা যায়। এটি প্রস্তাবিত তারিখ; প্রকৃত সভা অনুষ্ঠিত না হলে কার্যবিবরণী/সিদ্ধান্ত তৈরি বা স্বাক্ষর করা যাবে না।
- **Photo Studio:** বিদ্যমান browser-canvas edit, zoom controls, text/image layers, patch/redaction এবং passport crop presets বজায় আছে। Gemini image-edit endpoint যুক্ত; ব্যবহার করতে Local-only mode বন্ধ করে Gemini API key দিতে হবে।
- **Deployment:** `HOST` default `127.0.0.1`; Render-এর `render.yaml`-এ `HOST=0.0.0.0` এবং `PORT` environment variable ব্যবহৃত হয়।

## Local AI / খরচ

- Local-only mode ডিফল্টে চালু। Ollama-তে `qwen3:4b` (অথবা সমর্থিত Qwen model) ইনস্টল থাকলে সাধারণ text drafting/search স্থানীয়ভাবে চলবে। Model download বিনামূল্যে হলেও কয়েক GB internet data লাগতে পারে।
- Local-only mode-এ scan PDF/image OCR, recorded-audio transcription এবং AI image edit চলবে না যদি না উপযুক্ত cloud provider চালু করেন। Browser-এর Voice Type ফিচার Chrome-এর SpeechRecognition সুবিধার ওপর নির্ভরশীল।
- Gemini/অন্য provider API key দিলে provider-এর free quota বা billing policy প্রযোজ্য হবে; শূন্য খরচের নিশ্চয়তা নেই। API key SQLite settings database-এ plaintext হিসেবে থাকে।

## গুরুত্বপূর্ণ আইনগত ও তথ্যগত সীমাবদ্ধতা

- DIFE-এর আগের নির্দিষ্ট নমুনা আরজি/১০টি নির্দিষ্ট লঙ্ঘনের পূর্ণ টেক্সট এই সংস্করণ তৈরির সময় পাওয়া যায়নি। তাই এখানে ১০ সারির structured template এবং পূরণযোগ্য placeholders দেওয়া হয়েছে; এটি আপনার মূল নমুনার হুবহু প্রতিলিপি নয়। মূল `ফাইল-৩`/DIFE Excel পুনরায় দিলে exact format ও violation list বসানো যাবে।
- Form-6/7/8 অংশগুলো তথ্যভিত্তিক খসড়া/সারসংক্ষেপ; বর্তমান শ্রম বিধিমালার সরকারি prescribed form-এর হুবহু বিকল্প বলে দাবি করা হচ্ছে না। দাখিল/ইস্যুর আগে বর্তমান আইন, বিধি, তফসিল ও ফরম মিলিয়ে নিন।
- DIFE plaint-এ আইনগত ধারা/বিধি, আদালতের এখতিয়ার, তামাদি, অভিযুক্তের ভূমিকা এবং প্রমাণের সংযোগ খালি/যাচাইযোগ্য রাখা হয়েছে; AI নিজে থেকে ধারা বসাবে না।
- Quran/Hadith AI উত্তর কোনও আলেমের ফতোয়া বা মূল হাদিস গ্রন্থের বিকল্প নয়।
- Touch ID/WebAuthn, SMS OTP, encrypted database/backup, secure multi-user roles, official DIFE/LIMA portal integration এবং automatic official law database sync সম্পূর্ণ বাস্তবায়িত নয়।
- Render free web service-এ local SQLite data persistent নাও থাকতে পারে এবং public cloud-এ ব্যক্তিগত/মামলার সংবেদনশীল তথ্য রাখার আগে hosting security ও persistent storage ব্যবস্থা নিশ্চিত করুন।
- পূর্ণাঙ্গ end-to-end পরীক্ষা সব মডিউলে সম্পন্ন হয়নি। এই build-এ Python/JavaScript syntax, প্রথমবার password setup, authenticated API, DIFE ZIP, employee extraction ও compliance DOCX/XLSX-এর smoke test করা হয়েছে।

## Data backup

আপনার আগের `data/rajib_assistant.db` ফাইল থাকলে নতুন সংস্করণে আপডেটের আগে আলাদা কপি রাখুন। পুরোনো ডেটাবেস ব্যবহার করতে চাইলে সেটি নতুন প্রজেক্টের `data/` ফোল্ডারে কপি করুন; ডেটা ফোল্ডার মুছবেন না। পুরোনো plaintext password থাকলে সফল login-এর পর নতুন পাসওয়ার্ডে পরিবর্তন করুন।

## AI ফ্রি-ফার্স্ট ফেইলওভার (আপডেট)

Settings → Multi-AI Keys অংশে প্রথমে ফ্রি AI চালানোর অপশন ডিফল্টভাবে চালু থাকে। ক্লাউড মোডে অগ্রাধিকার: Gemini API free tier (যোগ্যতা/কোটা থাকলে) → Groq developer free tier (যোগ্যতা/কোটা থাকলে) → OpenRouter `openrouter/free` (রাউটিং/মডেল উপলভ্য থাকলে) → স্থানীয় Ollama। 429, quota বা rate-limit ত্রুটি হলে ওই provider-কে প্রায় এক ঘণ্টা এড়িয়ে পরের provider চেষ্টা করা হয়।

OpenAI API ও Anthropic Claude API কেবল “সব ফ্রি পথ ব্যর্থ হলে Paid API অনুমতি দিন” চালু করলে শেষে চেষ্টা করা হবে। ChatGPT বা Claude-এর সাধারণ ওয়েবসাইটের Free plan এই অ্যাপের API key নয়; ওয়েব ফ্রি প্ল্যানের লগইন/কুকি ব্যবহার করে অ্যাপের ভিতরে স্বয়ংক্রিয় API কল করা হয় না। API-র free-tier সুবিধা, দেশভিত্তিক প্রাপ্যতা, মডেল ও সীমা provider যেকোনো সময় বদলাতে পারে; তাই ফ্রি ব্যবহার নিশ্চিত বা সীমাহীন নয়।

“শুধু লোকাল AI” চালু থাকলে ক্লাউড provider ব্যবহার হবে না। ফ্রি-ফার্স্ট ক্লাউড চেইন চালাতে এই সেটিং বন্ধ করে AI পছন্দ সংরক্ষণ করুন এবং সংশ্লিষ্ট provider-এর নিজস্ব API key দিন। ছবি-ভিত্তিক অনুরোধে বর্তমানে সব provider সমর্থিত নয়; চেইন কেবল যে provider image input নিতে পারে সেটিই ব্যবহার করতে পারবে।
