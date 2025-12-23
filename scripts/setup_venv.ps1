# Create virtual environment and install requirements (Windows PowerShell)
python -m venv .venv
# Allow script to activate venv in this PowerShell session
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
# Activate
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
Write-Output "Virtual environment created and dependencies installed."
