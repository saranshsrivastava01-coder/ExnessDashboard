#!/bin/bash
# ── Vanvest Trading Portal Launcher (Mac / Linux) ──────────────────────────
cd "$(dirname "$0")"

echo ""
echo "============================================="
echo "  Vanvest Trading Statement Portal"
echo "============================================="

# Check Python
if ! command -v python3 &> /dev/null; then
    echo "ERROR: python3 not found. Please install Python 3.8+."
    exit 1
fi

# Create virtual env if missing
if [ ! -d "venv" ]; then
    echo "  Creating virtual environment..."
    python3 -m venv venv
fi

# Activate and install deps
source venv/bin/activate
echo "  Checking dependencies..."
pip install -q -r requirements.txt

echo ""
echo "  Starting server → http://localhost:5050"
echo "  Press Ctrl+C to stop."
echo "============================================="
echo ""

python app.py
