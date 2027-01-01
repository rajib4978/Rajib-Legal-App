#!/bin/bash
set -e
cd "$(dirname "$0")"
PORT=8510
PYTHON_BIN="$(command -v python3 || true)"
if [ -z "$PYTHON_BIN" ]; then
  echo "Python 3 পাওয়া যায়নি। python.org থেকে Python 3.10 বা নতুন সংস্করণ ইনস্টল করুন।"
  read -r -p "Enter চাপুন..."
  exit 1
fi
if ! "$PYTHON_BIN" -c 'import sys; raise SystemExit(0 if sys.version_info >= (3,10) else 1)'; then
  echo "Python 3.10 বা নতুন সংস্করণ প্রয়োজন।"
  read -r -p "Enter চাপুন..."
  exit 1
fi
if [ ! -d ".venv" ]; then "$PYTHON_BIN" -m venv .venv; fi
.venv/bin/python -m pip install --upgrade pip
.venv/bin/python -m pip install -r requirements.txt
if command -v ollama >/dev/null 2>&1; then
  if ! curl -fsS http://127.0.0.1:11434/api/tags >/dev/null 2>&1; then (ollama serve >/tmp/rajib_ollama.log 2>&1 &); fi
  for i in {1..20}; do curl -fsS http://127.0.0.1:11434/api/tags >/dev/null 2>&1 && break; sleep 1; done
  if ! ollama list 2>/dev/null | grep -Eq 'qwen3\.5:4b|qwen2\.5:3b|qwen2\.5:7b|qwen3:4b'; then
    echo "Local AI model qwen3:4b ডাউনলোড হচ্ছে। কয়েক GB ডেটা লাগতে পারে; মডেলটি বিনামূল্যে।"
    ollama pull qwen3:4b || echo "মডেল ডাউনলোড হয়নি। পরে চালান: ollama pull qwen3:4b"
  fi
else
  echo "Ollama পাওয়া যায়নি। অ্যাপ চালু হবে; Local AI-এর জন্য https://ollama.com/download/mac থেকে Ollama ইনস্টল করুন।"
fi
if curl -fsS "http://127.0.0.1:$PORT/" >/dev/null 2>&1; then
  echo "অ্যাপটি ইতোমধ্যে চালু আছে: http://127.0.0.1:$PORT"
  open "http://127.0.0.1:$PORT" || true
  read -r -p "Enter চাপুন..."
  exit 0
fi
echo "অ্যাপ চালু হচ্ছে: http://127.0.0.1:$PORT"
(sleep 2; open "http://127.0.0.1:$PORT") >/dev/null 2>&1 &
PORT="$PORT" HOST=127.0.0.1 .venv/bin/python app.py
