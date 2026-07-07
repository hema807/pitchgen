# PitchGen — One Prompt to a Polished 10-Slide Deck

AI-powered pitch deck generator. No API key. Works offline after install.

---

## Quick Start (Windows — run outside OneDrive!)

```powershell
# 1. Move the project to C:\Projects\ (avoids OneDrive locking issues)
mkdir C:\Projects\pitchgen_v2
# Copy files there, then:

cd C:\Projects\pitchgen_v2

# 2. Create virtual environment
python -m venv venv

# 3. Activate it
venv\Scripts\Activate.ps1
# If permission error: Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser

# 4. Install packages (one by one to avoid corporate firewall blocks)
pip install flask blinker werkzeug click itsdangerous jinja2 markupsafe --trusted-host pypi.org --trusted-host files.pythonhosted.org
pip install lxml Pillow typing-extensions --trusted-host pypi.org --trusted-host files.pythonhosted.org
pip install python-pptx --no-deps --trusted-host pypi.org --trusted-host files.pythonhosted.org

# 5. Run
python app.py
```

Open: **http://localhost:5000**

---

## Features

| Feature | Detail |
|---------|--------|
| ⚡ Instant generation | No API call — results in under 1 second |
| 🎯 Context-aware | Detects startup / business / academic / general |
| 🎤 Speaker notes | Every slide has presenter guidance |
| 🎨 3 tones | Visionary · Analytical · Bold |
| 📥 Export | Download as .pptx (PowerPoint) |
| 🔒 Offline | Works with no internet after install |

## Use Cases

- Startup founders → investor pitch decks
- Professionals → business reviews & strategy decks  
- Students → seminar & research presentations
- Anyone → polished decks fast

## How It Works (No API)

1. Your prompt is parsed for industry keywords, audience signals, and deck type
2. A matching template set (startup / business / academic / general) is selected
3. Placeholders are filled with your specific context
4. 10 fully structured slides with bullets, visuals, and speaker notes are returned instantly
5. Optional: export to styled .pptx with dark/light slide layouts
