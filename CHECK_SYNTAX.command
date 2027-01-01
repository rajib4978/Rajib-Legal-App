#!/bin/bash
set -e
cd "$(dirname "$0")"
.venv/bin/python -m py_compile app.py
python3 - <<'PY'
import re
from pathlib import Path
s=Path('app.py').read_text(encoding='utf-8')
blocks=re.findall(r'<script>(.*?)</script>',s,re.S)
Path('/tmp/rajib_app_check.js').write_text('\n'.join(blocks),encoding='utf-8')
print('Python syntax: OK')
print('Inline JavaScript extracted:',len(blocks),'block(s)')
PY
if command -v node >/dev/null 2>&1; then node --check /tmp/rajib_app_check.js; echo "JavaScript syntax: OK"; else echo "Node.js পাওয়া যায়নি; JavaScript syntax check skipped."; fi
