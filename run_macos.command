#!/bin/bash
cd "$(dirname "$0")"
python3 -m pip install -r requirements.txt
exec python3 email_to_pdf.py
