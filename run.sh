#!/bin/bash
echo "============================================"
echo "   LinkedIn Automation - Setup & Run"
echo "============================================"

# Check Python
if ! command -v python3 &>/dev/null; then
    echo "[ERROR] Python3 not found. Please install Python 3.9+"
    exit 1
fi

# Create virtual env if not exists
if [ ! -d "venv" ]; then
    echo "[INFO] Creating virtual environment..."
    python3 -m venv venv
fi

# Activate venv
source venv/bin/activate

# Install dependencies
echo "[INFO] Installing dependencies..."
pip install -r requirements.txt -q

# Run automation
echo "[INFO] Starting LinkedIn Automation..."
python3 linkedin_automation.py

deactivate
