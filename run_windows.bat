@echo off
cd /d "%~dp0"
py -m pip install -r requirements.txt
py email_to_pdf.py
