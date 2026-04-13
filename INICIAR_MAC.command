#!/bin/bash
chmod +x "$0"
cd "$(dirname "$0")"
python3 -m venv venv 2>/dev/null || true
source venv/bin/activate
pip install flask openpyxl pandas -q
echo ""
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo "  Cobranza CFDI · Yinshan · Puerto 5052"
echo "  http://localhost:5052"
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
python3 app.py
