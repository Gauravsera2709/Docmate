# DocXMate — Windows Setup Guide
## From zero to running in under 10 minutes

---

## Before you start — what you need

1. **Windows 10 or 11** (any edition)
2. **Python 3** — free, from python.org (see Step 1)
3. **An Anthropic API key** — free to get, from console.anthropic.com (see Step 2)

---

## STEP 1 — Install Python (skip if already installed)

**Check if you already have it:**
1. Press `Win + R`, type `cmd`, press Enter
2. In the black window, type: `python --version` and press Enter
3. If you see `Python 3.x.x` → you're good, skip to Step 2
4. If you see an error → follow the install steps below

**Install Python:**
1. Go to **https://www.python.org/downloads/**
2. Click the big yellow **"Download Python 3.x.x"** button
3. Run the downloaded installer
4. ⚠️ **CRITICAL:** On the first screen, check the box **"Add Python to PATH"**
   (this is at the bottom of the installer window — easy to miss)
5. Click **"Install Now"**
6. Wait for it to finish, click Close
7. Open a new `cmd` window and type `python --version` to confirm

---

## STEP 2 — Get your free Anthropic API key

1. Go to **https://console.anthropic.com**
2. Click **Sign up** and create a free account
3. Once logged in, click **API Keys** in the left menu
4. Click **+ Create Key**
5. Give it any name (e.g. "docxmate")
6. **Copy the key** — it looks like: `sk-ant-api03-xxxxxxxxxxxxxxxxxxxxxxxx`
7. Save it somewhere — you'll need it in the next step

> **Free credits:** Anthropic gives new accounts $5 of free credits, which is roughly
> 500–1000 AI requests. More than enough to test everything.

---

## STEP 3 — Add your API key to DocXMate

1. Open the `docxmate` folder you downloaded
2. Go into the `backend` folder
3. Find the file called `.env.example`
4. **Right-click** on it → **Copy**
5. **Right-click** in the same folder → **Paste**
6. **Right-click** the pasted copy → **Rename** → name it `.env` (just `.env`, no `.example`)
   > Windows might warn you about changing the extension — click Yes
7. **Right-click** `.env` → **Open with** → **Notepad**
8. Find this line:
   ```
   ANTHROPIC_API_KEY=sk-ant-api03-PASTE-YOUR-KEY-HERE
   ```
9. Replace `sk-ant-api03-PASTE-YOUR-KEY-HERE` with your real key:
   ```
   ANTHROPIC_API_KEY=sk-ant-api03-YOUR-ACTUAL-KEY-HERE
   ```
10. Press `Ctrl+S` to save, close Notepad

---

## STEP 4 — Run the app

1. Go back to the main `docxmate` folder (one level up from `backend`)
2. **Double-click** `start.bat`
3. A black window will appear — this is normal, it's the server running
4. The first time it runs, it installs Python packages (~1 minute)
5. Your browser will open automatically at **http://localhost:5000**
6. If the browser doesn't open, manually go to: **http://localhost:5000**

**The app is running as long as the black window is open.**
To stop it: click the black window and press `Ctrl+C`

---

## What you'll see in the browser

| Page | URL |
|---|---|
| Landing page | http://localhost:5000 |
| Sign up / Sign in | http://localhost:5000/auth |
| Your dashboard | http://localhost:5000/dashboard |
| Thesis editor | http://localhost:5000/editor?id=xxx |

Create your account by clicking **"Get started free"** or going to `/auth`.
Everything is saved locally on your computer.

---

## Common problems on Windows

### "Windows protected your PC" popup
→ Click **"More info"** → **"Run anyway"**
This appears because `.bat` files from the internet trigger SmartScreen.
The file is safe — it only runs Python.

### "'python' is not recognized..."
→ Python is not in your PATH. Reinstall Python and make sure to check
**"Add Python to PATH"** during installation.

### "Port 5000 is already in use"
→ The script automatically switches to port 5001.
→ Or: find what's using port 5000 by running `netstat -an | findstr 5000` in cmd
→ Skype and some other apps use port 5000. Close them and try again.

### "pip is not recognized..."
→ Run this in cmd: `python -m ensurepip --upgrade`
→ Then try `start.bat` again

### Black window opens and closes immediately
→ Right-click `start.bat` → **"Run as administrator"**
→ Or: open `cmd`, navigate to the backend folder, and run `python server.py` directly to see the error

### "ModuleNotFoundError: No module named 'flask'"
→ Open `cmd` in the `backend` folder and run:
```
python -m pip install flask PyJWT python-docx requests
```

### AI features show "ANTHROPIC_API_KEY not set"
→ Your `.env` file either doesn't exist or still has the placeholder key
→ Check the file at `backend/.env` and make sure the key starts with `sk-ant-`

### Browser shows "This site can't be reached"
→ The server isn't running. Open `start.bat` again.
→ Check the black window for error messages.

---

## Stopping and restarting

**To stop:** Click the black server window → press `Ctrl+C`
**To restart:** Double-click `start.bat` again
**Your data is always saved** in `data/docxmate.db` — it persists between restarts

---

## Where your data lives

```
docxmate/
└── data/
    └── docxmate.db    ← All your accounts, documents, citations
                          (SQLite database — a single file)
```

**To back up your data:** copy `docxmate.db` somewhere safe.
**To reset everything:** delete `docxmate.db` and restart the server.

---

## Running on startup (optional)

If you want DocXMate to start automatically with Windows:

1. Press `Win + R`, type `shell:startup`, press Enter
2. This opens your Startup folder
3. Right-click inside the folder → **New → Shortcut**
4. Browse to your `start.bat` file → click Next → Finish
5. DocXMate will now start automatically when you log in

---

## Firewall / Antivirus warnings

Some antivirus software may flag `start.bat` or Python running a server.
This is a false positive — the app only listens on `localhost` (your own computer),
it does not accept connections from the internet.

If Windows Defender Firewall asks "Allow access?" — click **Allow access** for
Private networks. You do not need to allow Public networks.
