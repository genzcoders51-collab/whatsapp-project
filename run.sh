#!/bin/bash
echo "=== WhatsApp Fee System ==="
echo "Installing dependencies..."
pip install flask pandas openpyxl requests reportlab xlrd
echo ""
echo "Starting server at http://localhost:5000"
python app.py
