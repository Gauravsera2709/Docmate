# DocXMate — Local Development Setup
## Get the full app running on your computer in 5 minutes

---

## What you need (pre-installed on most computers)
- **Python 3.8 or higher** — check: open Terminal/Command Prompt and type `python3 --version`
  - If not installed: download from **python.org**
- **A web browser** — Chrome, Firefox, Edge, Safari
- **An Anthropic API key** — get from **console.anthropic.com** (free to start)

---

## Quick start (3 steps)

### Step 1 — Get your API key
1. Go to **console.anthropic.com** → sign up (free)
2. Click **API Keys** → **Create Key**
3. Copy the key (starts with `sk-ant-...`)

### Step 2 — Add your API key
1. Open the file `backend/.env` in any text editor (Notepad, TextEdit, VS Code)
2. Find the line: `ANTHROPIC_API_KEY=sk-ant-api03-PASTE-YOUR-KEY-HERE`
3. Replace `sk-ant-api03-PASTE-YOUR-KEY-HERE` with your real key
4. Save the file

### Step 3 — Start the app

**On Mac or Linux:**
```bash
cd docxmate
chmod +x start.sh
./start.sh
```

**On Windows:**
Double-click `start.bat`

**Or directly:**
```bash
cd docxmate/backend
python3 server.py
```

Then open your browser and go to: **http://localhost:5000**

---

## What you'll see

| URL | Page |
|---|---|
| http://localhost:5000 | Landing page |
| http://localhost:5000/auth | Sign up / sign in |
| http://localhost:5000/dashboard | Your documents |
| http://localhost:5000/editor?id=xxx | Smart editor |
| http://localhost:5000/health | Server status |

---

## All features that work locally

✅ **User accounts** — sign up, login, sessions (stored in local SQLite database)

✅ **Smart Editor** — full thesis editor with chapter sidebar, word count tracking, autosave, formatting toolbar

✅ **AI Writing Coach** — grammar, clarity, academic tone, expand, shorten (uses your Claude API key)

✅ **AI Paraphrasing** — 5 modes: Academic, Concise, Creative, Formal, Simple

✅ **Citation Manager** — fetch any DOI/PMID/title and get formatted APA/MLA/Vancouver/Chicago/Harvard citation

✅ **Plagiarism Check** — AI similarity analysis with annotated highlights and source matching

✅ **Research Kickstarter** — full blueprint generation: 12 articles, methodology, results tables, conclusion

✅ **SmartDoc Pipeline** — one-click format + plagiarism + rewrite + grammar fix

✅ **DOCX Export** — real Word document with university formatting (IIT, DU, Oxford, APA7, IEEE)

✅ **PDF Export** — print-ready HTML that opens in print dialog for PDF save

✅ **Document management** — create, rename, delete, autosave documents

✅ **Writing streak tracker** — tracks your daily writing habit

---

## Where your data is stored

Everything is stored locally on your computer in:
```
docxmate/data/docxmate.db    ← SQLite database (all users, documents, citations)
```

This is a single file. Back it up by copying it. Delete it to reset everything.

---

## Checking if everything works

After starting the server, visit: **http://localhost:5000/health**

You should see:
```json
{
  "status": "ok",
  "version": "1.0.0",
  "ai_configured": true,
  "db": true
}
```

If `ai_configured` is `false` → your API key is not set correctly in `.env`
If `db` is `false` → the data folder couldn't be created (check file permissions)

---

## Common issues

**"python3: command not found"**
→ On Windows, try `python` instead of `python3`
→ Or download Python from python.org

**"Port 5000 already in use"**
→ Change `PORT=5001` in `backend/.env` and visit http://localhost:5001

**"AI features not working"**
→ Check your API key in `backend/.env` — it must start with `sk-ant-`
→ Make sure you have credits in your Anthropic account (console.anthropic.com)

**"Module not found" errors**
→ Run: `pip3 install flask PyJWT python-docx requests --break-system-packages`

**Browser shows "Cannot connect"**
→ Make sure the server is still running in your terminal
→ Check the terminal — it shows any errors

---

## Project structure

```
docxmate/
├── start.sh              ← Mac/Linux start script
├── start.bat             ← Windows start script
├── README.md             ← This file
├── backend/
│   ├── server.py         ← Main Flask server (all API routes)
│   ├── .env              ← Your API keys (never share this)
│   └── .env.example      ← Template for .env
├── frontend/
│   ├── assets/
│   │   └── api.js        ← Frontend API client
│   └── pages/
│       ├── landing.html  ← Marketing / home page
│       ├── auth.html     ← Sign up / sign in
│       ├── dashboard.html← Document home
│       └── editor.html   ← Smart thesis editor
└── data/
    └── docxmate.db       ← Local database (auto-created)
```

---

## When you're happy and want to go live

Once everything works the way you want locally, deploy to docxmate.com following the `DOMAIN_SETUP.md` guide. Your local SQLite database can be migrated to Supabase Postgres using the `schema.sql` file.
