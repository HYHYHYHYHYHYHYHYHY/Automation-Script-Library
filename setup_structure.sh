#!/bin/bash

# ============================================================
# Automation-Script-Library - Project Structure Setup Script
# ============================================================
# Run this script from the root of your cloned repository:
#   chmod +x setup_structure.sh
#   ./setup_structure.sh
# ============================================================

set -e

echo "Setting up Automation-Script-Library folder structure..."

# --- VBA ---------------------------------------------------
mkdir -p VBA/Excel
mkdir -p VBA/Word
mkdir -p VBA/Outlook
mkdir -p VBA/Access

cat > VBA/README.md << 'VBAEOF'
# VBA Scripts

This folder contains VBA (Visual Basic for Applications) macros organized by Office application.

## Structure
- Excel/    Macros for Excel workbooks (.bas / .cls)
- Word/     Macros for Word documents (.bas / .cls)
- Outlook/  Macros for Outlook (.bas / .cls)
- Access/   Macros for Access databases (.bas / .cls)

## How to Use
1. Open the target Office application.
2. Press Alt + F11 to open the VBA Editor.
3. Go to File > Import File and select the .bas or .cls file.
4. Run the macro from the Editor or assign it to a button/shortcut.

## Prerequisites
- Microsoft Office (Excel, Word, Outlook, or Access)
- Macros must be enabled: File > Options > Trust Center > Trust Center Settings > Macro Settings
VBAEOF

touch VBA/Excel/.gitkeep
touch VBA/Word/.gitkeep
touch VBA/Outlook/.gitkeep
touch VBA/Access/.gitkeep

# --- Python ------------------------------------------------
mkdir -p Python/Excel
mkdir -p Python/Outlook
mkdir -p Python/SharePoint
mkdir -p Python/Utils

cat > Python/README.md << 'PYEOF'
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
PYEOF

cat > Python/requirements.txt << 'REQEOF'
# Excel automation
openpyxl>=3.1.0
xlwings>=0.30.0
pandas>=2.0.0

# Outlook / Windows COM automation
pywin32>=306

# SharePoint
Office365-REST-Python-Client>=2.5.0

# Utilities
python-dotenv>=1.0.0
REQEOF

touch Python/Excel/.gitkeep
touch Python/Outlook/.gitkeep
touch Python/SharePoint/.gitkeep
touch Python/Utils/.gitkeep

# --- OfficeScripts -----------------------------------------
mkdir -p OfficeScripts/Excel
mkdir -p OfficeScripts/Forms

cat > OfficeScripts/README.md << 'OSEOF'
# Office Scripts

This folder contains Office Scripts written in TypeScript (.ts), organized by application.

## Structure
- Excel/  Scripts for Excel on the web
- Forms/  Scripts triggered by Microsoft Forms responses

## How to Use
1. Open Excel on the web (office.com).
2. Go to the Automate tab.
3. Click New Script, paste the contents of a .ts file, and click Save.
4. Run the script directly or connect it to a Power Automate flow.

## Prerequisites
- Microsoft 365 subscription with Office Scripts enabled
- Excel on the web (Office Scripts do NOT run in the desktop app)
- Office Scripts must be enabled by your Microsoft 365 admin
OSEOF

touch OfficeScripts/Excel/.gitkeep
touch OfficeScripts/Forms/.gitkeep

# --- Root files --------------------------------------------
cat > README.md << 'ROOTEOF'
# Automation-Script-Library

A centralized library of automation scripts for Microsoft Office applications, organized by language and technology.

## Contents

| Folder          | Language                        | Runtime                                      |
|-----------------|---------------------------------|----------------------------------------------|
| VBA/            | Visual Basic for Applications   | Excel / Word / Outlook / Access (Desktop)    |
| Python/         | Python 3                        | Any OS with Python installed                 |
| OfficeScripts/  | TypeScript                      | Excel on the Web (Microsoft 365)             |

## Getting Started

- See each folder's own README.md for setup instructions specific to that language.
- Clone the repo: git clone https://github.com/your-username/Automation-Script-Library.git

## Contributing

1. Place your script in the correct language and application subfolder.
2. Add a comment header to your script (description, author, date, inputs/outputs).
3. Update the relevant README.md if needed.
4. Submit a pull request.
ROOTEOF

cat > .gitignore << 'GIEOF'
# Python
__pycache__/
*.py[cod]
*.pyo
.env
.venv/
venv/
env/
*.egg-info/
dist/
build/

# VBA / Office files
*.xlsm
*.xlam
*.xltm
*.dotm
*.accdb
*.mdb

# OS files
.DS_Store
Thumbs.db

# IDE
.vscode/
.idea/
*.suo
*.user
GIEOF

echo ""
echo "Done! Folder structure created:"
echo ""
find . -not -path './.git/*' | sort | sed 's|[^/]*/|  |g'
echo ""
echo "Next steps:"
echo "  1. git add ."
echo "  2. git commit -m 'feat: initialize project structure'"
echo "  3. git push"
