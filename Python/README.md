# Python Scripts

This folder contains Python automation scripts organized by Office application or service.

## Structure
- Excel/       Scripts using openpyxl, xlwings, or pandas for Excel automation
- Outlook/     Scripts using win32com or exchangelib for Outlook/email automation
- SharePoint/  Scripts using Office365-REST-Python-Client or similar
- Utils/       Shared helper modules reused across scripts

## How to Use
1. Install dependencies:
   pip install -r requirements.txt
2. Run a script:
   python Excel/your_script.py

## Prerequisites
- Python 3.8+
- See requirements.txt for required packages
