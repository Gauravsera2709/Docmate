# ── AUTO-INSTALL MISSING PACKAGES ON STARTUP ─────────────────────
import subprocess as _subp, sys as _sys

def _auto_install(pkg, import_name=None):
    name = import_name or pkg.replace('-', '_').lower()
    try:
        __import__(name)
    except ImportError:
        print(f'  Installing {pkg}...')
        _subp.call([_sys.executable, '-m', 'pip', 'install', pkg, '-q', '--user'],
                   stdout=_subp.DEVNULL, stderr=_subp.DEVNULL)

_auto_install('pypdf')
_auto_install('reportlab')
_auto_install('Pillow', 'PIL')
_auto_install('python-docx', 'docx')
_auto_install('requests')
_auto_install('PyJWT', 'jwt')
# ─────────────────────────────────────────────────────────────────

"""
DocXMate — Full Backend Server
Run with: python3 server.py
Access at: http://localhost:5000
"""

import os, json, uuid, hashlib, hmac, sqlite3, time, re
from datetime import datetime, timedelta, timezone
from functools import wraps
from flask import Flask, request, jsonify, send_from_directory, send_file
import jwt
import requests as http_requests
from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io

# ── CONFIG ────────────────────────────────────
app = Flask(__name__, static_folder='../frontend')
app.config['SECRET_KEY'] = 'docxmate-local-dev-secret-change-in-production'
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH  = os.path.join(BASE_DIR, '..', 'data', 'docxmate.db')
DATA_DIR = os.path.join(BASE_DIR, '..', 'data')

# Read API key from .env file if it exists
ANTHROPIC_API_KEY = os.environ.get('ANTHROPIC_API_KEY', '')
env_path = os.path.join(BASE_DIR, '.env')
if os.path.exists(env_path):
    with open(env_path, encoding='utf-8', errors='ignore') as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith('#') and '=' in line:
                k, v = line.split('=', 1)
                if k.strip() == 'ANTHROPIC_API_KEY':
                    ANTHROPIC_API_KEY = v.strip()

PLAN_LIMITS = {'free': 10, 'pro': 500, 'scholar': 1000, 'institution': 9999}

# ── CORS (manual, no package needed) ─────────
@app.after_request
def add_cors(response):
    response.headers['Access-Control-Allow-Origin']  = '*'
    response.headers['Access-Control-Allow-Methods'] = 'GET,POST,PUT,DELETE,OPTIONS,PATCH'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type,Authorization'
    return response

@app.route('/', defaults={'path': ''}, methods=['OPTIONS'])
@app.route('/<path:path>', methods=['OPTIONS'])
def options_handler(path=''):
    return jsonify({}), 200

# ── DATABASE ──────────────────────────────────
def get_db():
    os.makedirs(DATA_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    conn.executescript('''
        CREATE TABLE IF NOT EXISTS users (
            id TEXT PRIMARY KEY,
            email TEXT UNIQUE NOT NULL,
            full_name TEXT NOT NULL,
            password_hash TEXT,
            university TEXT,
            field TEXT,
            plan TEXT DEFAULT "free",
            plan_expires_at TEXT,
            ai_requests_today INTEGER DEFAULT 0,
            ai_requests_reset_date TEXT DEFAULT "",
            writing_streak INTEGER DEFAULT 0,
            last_written_date TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS documents (
            id TEXT PRIMARY KEY,
            user_id TEXT NOT NULL,
            title TEXT DEFAULT "Untitled document",
            type TEXT DEFAULT "thesis",
            university TEXT,
            citation_format TEXT DEFAULT "APA",
            content TEXT DEFAULT "{}",
            word_count INTEGER DEFAULT 0,
            progress_pct INTEGER DEFAULT 0,
            plagiarism_score INTEGER,
            deleted INTEGER DEFAULT 0,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(user_id) REFERENCES users(id)
        );

        CREATE TABLE IF NOT EXISTS citations (
            id TEXT PRIMARY KEY,
            user_id TEXT NOT NULL,
            document_id TEXT,
            format TEXT DEFAULT "APA",
            raw_input TEXT,
            formatted_citation TEXT NOT NULL,
            biblio_entry TEXT,
            short_title TEXT,
            authors TEXT,
            year INTEGER,
            journal TEXT,
            doi TEXT,
            verified INTEGER DEFAULT 0,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(user_id) REFERENCES users(id)
        );

        CREATE TABLE IF NOT EXISTS ai_usage (
            id TEXT PRIMARY KEY,
            user_id TEXT NOT NULL,
            feature TEXT NOT NULL,
            tokens_used INTEGER DEFAULT 0,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(user_id) REFERENCES users(id)
        );

        CREATE TABLE IF NOT EXISTS subscriptions (
            id TEXT PRIMARY KEY,
            user_id TEXT NOT NULL,
            plan TEXT NOT NULL,
            billing_cycle TEXT DEFAULT "monthly",
            status TEXT DEFAULT "active",
            current_period_end TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(user_id) REFERENCES users(id)
        );
    ''')
    conn.commit()
    conn.close()
    print("✅ Database initialised")

# ── AUTH HELPERS ──────────────────────────────
def hash_password(pw):
    return hashlib.pbkdf2_hmac('sha256', pw.encode(), b'docxmate-salt', 200000).hex()

def check_password(pw, hashed):
    return hash_password(pw) == hashed

def make_token(user_id, plan='free'):
    payload = {
        'user_id': user_id,
        'plan': plan,
        'exp': datetime.now(timezone.utc) + timedelta(days=7)
    }
    return jwt.encode(payload, app.config['SECRET_KEY'], algorithm='HS256')

def require_auth(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        auth_header = request.headers.get('Authorization', '')
        if not auth_header.startswith('Bearer '):
            return jsonify({'error': 'No token provided. Please sign in.'}), 401
        token = auth_header.split(' ')[1]
        try:
            payload = jwt.decode(token, app.config['SECRET_KEY'], algorithms=['HS256'])
            request.user_id = payload['user_id']
            request.user_plan = payload.get('plan', 'free')
        except jwt.ExpiredSignatureError:
            return jsonify({'error': 'Session expired. Please sign in again.'}), 401
        except Exception:
            return jsonify({'error': 'Invalid token. Please sign in again.'}), 401
        return f(*args, **kwargs)
    return decorated

def get_user(user_id):
    conn = get_db()
    user = conn.execute('SELECT * FROM users WHERE id=?', (user_id,)).fetchone()
    conn.close()
    return dict(user) if user else None

def check_and_increment_ai(user_id):
    user = get_user(user_id)
    if not user:
        e = Exception('Session expired. Please sign in again.')
        e.status = 401
        raise e
    plan  = user['plan'] or 'free'
    limit = PLAN_LIMITS.get(plan, 10)
    today = datetime.now(timezone.utc).strftime('%Y-%m-%d')

    conn = get_db()
    # Reset if new day
    if user['ai_requests_reset_date'] != today:
        conn.execute('UPDATE users SET ai_requests_today=0, ai_requests_reset_date=? WHERE id=?', (today, user_id))
        user['ai_requests_today'] = 0

    if user['ai_requests_today'] >= limit:
        conn.close()
        err = Exception(f'Daily AI limit reached ({limit}/day). {"Upgrade to Pro for more." if plan=="free" else ""}')
        err.status = 429
        err.limit  = limit
        err.plan   = plan
        raise err

    conn.execute('UPDATE users SET ai_requests_today=ai_requests_today+1 WHERE id=?', (user_id,))
    conn.execute('INSERT INTO ai_usage(id,user_id,feature) VALUES(?,?,?)', (str(uuid.uuid4()), user_id, 'general'))
    conn.commit()
    conn.close()
    return {'remaining': limit - user['ai_requests_today'] - 1, 'limit': limit, 'plan': plan}

# ── ANTHROPIC AI HELPER ───────────────────────
def call_claude(system_prompt, user_message, max_tokens=1500):
    if not ANTHROPIC_API_KEY:
        raise Exception('ANTHROPIC_API_KEY not set in .env file')

    # Truncate very long inputs to avoid token limit errors
    if len(user_message) > 8000:
        user_message = user_message[:8000] + '\n[Input truncated]'

    # Try models in order of preference
    MODELS = [
        'claude-sonnet-4-5',
        'claude-3-5-sonnet-20241022',
        'claude-3-5-haiku-20241022',
        'claude-3-haiku-20240307',
    ]

    resp = None
    last_error = None
    for model in MODELS:
        resp = http_requests.post(
            'https://api.anthropic.com/v1/messages',
            headers={
                'x-api-key': ANTHROPIC_API_KEY,
                'anthropic-version': '2023-06-01',
                'content-type': 'application/json',
            },
            json={
                'model': model,
                'max_tokens': max_tokens,
                'system': system_prompt,
                'messages': [{'role': 'user', 'content': user_message}],
            },
            timeout=120
        )
        if resp.status_code == 200:
            break
        try:
            err_body = resp.json()
            err_type = err_body.get('error', {}).get('type', '')
            err_msg  = err_body.get('error', {}).get('message', resp.text[:300])
        except Exception:
            err_type = ''
            err_msg  = resp.text[:300]

        # Model not found — try next
        if resp.status_code == 404 or err_type == 'not_found_error':
            last_error = f'Model {model} not found'
            continue

        # Real errors — raise with helpful message
        if resp.status_code == 400:
            raise Exception(f'Bad request: {err_msg}')
        if resp.status_code == 401:
            raise Exception(
                'Invalid API key. '
                'Open backend\\.env and check your ANTHROPIC_API_KEY. '
                'Get a valid key from console.anthropic.com'
            )
        if resp.status_code == 429:
            raise Exception('Rate limit reached. Wait a moment and try again.')
        if resp.status_code == 529:
            raise Exception('Claude API overloaded. Try again in a few seconds.')
        raise Exception(f'Claude API error {resp.status_code}: {err_msg}')

    if resp is None or resp.status_code != 200:
        raise Exception(f'No working Claude model found. Last: {last_error}')

    data  = resp.json()
    text  = ''.join(b.get('text', '') for b in data.get('content', []))
    tokens = data.get('usage', {}).get('input_tokens', 0) + data.get('usage', {}).get('output_tokens', 0)
    return text, tokens

def parse_json_response(raw):
    if not raw:
        raise json.JSONDecodeError('Empty response', '', 0)
    # Step 1: find the first { and last } — extract just the JSON object
    start = raw.find('{')
    end   = raw.rfind('}')
    if start >= 0 and end > start:
        candidate = raw[start:end+1]
        try:
            return json.loads(candidate)
        except json.JSONDecodeError:
            pass
    # Step 2: try stripping markdown fences and whitespace
    clean = raw.strip()
    for fence in ['```json', '```']:
        clean = clean.replace(fence, '')
    clean = clean.strip()
    try:
        return json.loads(clean)
    except json.JSONDecodeError:
        pass
    # Step 3: find JSON array
    start = raw.find('[')
    end   = raw.rfind(']')
    if start >= 0 and end > start:
        try:
            return json.loads(raw[start:end+1])
        except json.JSONDecodeError:
            pass
    raise json.JSONDecodeError('Could not extract JSON', raw[:100], 0)

# ══════════════════════════════════════════════
# AUTH ROUTES
# ══════════════════════════════════════════════

@app.route('/api/auth/signup', methods=['POST'])
def signup():
    data = request.get_json() or {}
    first = data.get('firstName','').strip()
    last  = data.get('lastName','').strip()
    email = data.get('email','').strip().lower()
    pw    = data.get('password','')
    uni   = data.get('university','').strip()

    if not first or not last:
        return jsonify({'error': 'First and last name are required.'}), 400
    if not email or '@' not in email:
        return jsonify({'error': 'Please enter a valid email address.'}), 400
    if len(pw) < 8:
        return jsonify({'error': 'Password must be at least 8 characters.'}), 400

    conn = get_db()
    existing = conn.execute('SELECT id FROM users WHERE email=?', (email,)).fetchone()
    if existing:
        conn.close()
        return jsonify({'error': 'An account with this email already exists.'}), 409

    user_id = str(uuid.uuid4())
    conn.execute(
        'INSERT INTO users(id,email,full_name,password_hash,university,plan) VALUES(?,?,?,?,?,?)',
        (user_id, email, f'{first} {last}', hash_password(pw), uni or None, 'free')
    )
    conn.commit()
    conn.close()

    token = make_token(user_id, 'free')
    return jsonify({
        'token': token,
        'user': {'id': user_id, 'email': email, 'fullName': f'{first} {last}', 'plan': 'free'},
        'message': 'Account created successfully!'
    }), 201

@app.route('/api/auth/login', methods=['POST'])
def login():
    data  = request.get_json() or {}
    email = data.get('email','').strip().lower()
    pw    = data.get('password','')

    conn = get_db()
    user = conn.execute('SELECT * FROM users WHERE email=?', (email,)).fetchone()
    conn.close()

    if not user or not check_password(pw, user['password_hash'] or ''):
        return jsonify({'error': 'Incorrect email or password.'}), 401

    user = dict(user)
    token = make_token(user['id'], user['plan'])
    return jsonify({
        'token': token,
        'user': {
            'id': user['id'], 'email': user['email'],
            'fullName': user['full_name'], 'plan': user['plan'],
            'university': user['university'],
            'writingStreak': user['writing_streak'],
            'aiRequestsToday': user['ai_requests_today'],
        }
    })

@app.route('/api/auth/me', methods=['GET'])
@require_auth
def get_me():
    user = get_user(request.user_id)
    if not user:
        return jsonify({'error': 'Session expired. Please sign in again.'}), 401
    return jsonify({
        'id': user['id'], 'email': user['email'],
        'fullName': user['full_name'], 'plan': user['plan'],
        'university': user['university'],
        'writingStreak': user['writing_streak'],
        'aiRequestsToday': user['ai_requests_today'],
    })

@app.route('/api/auth/logout', methods=['POST'])
@require_auth
def logout():
    return jsonify({'message': 'Signed out.'})

# ══════════════════════════════════════════════
# DOCUMENT ROUTES
# ══════════════════════════════════════════════

DEFAULT_CHAPTERS = [
    {'key':'intro',  'name':'1. Introduction',      'content':'','wordCount':0,'target':600},
    {'key':'lit',    'name':'2. Literature review',  'content':'','wordCount':0,'target':2000},
    {'key':'method', 'name':'3. Methodology',        'content':'','wordCount':0,'target':1500},
    {'key':'results','name':'4. Results',             'content':'','wordCount':0,'target':1500},
    {'key':'discuss','name':'5. Discussion',          'content':'','wordCount':0,'target':1200},
    {'key':'concl',  'name':'6. Conclusion',          'content':'','wordCount':0,'target':600},
    {'key':'refs',   'name':'7. References',          'content':'','wordCount':0,'target':200},
]
PLAN_DOC_LIMITS = {'free': 3, 'pro': 10, 'scholar': 999, 'institution': 9999}

@app.route('/api/documents', methods=['GET'])
@require_auth
def list_documents():
    conn = get_db()
    docs = conn.execute(
        'SELECT id,title,type,university,word_count,progress_pct,plagiarism_score,created_at,updated_at FROM documents WHERE user_id=? AND deleted=0 ORDER BY updated_at DESC',
        (request.user_id,)
    ).fetchall()
    conn.close()
    return jsonify({'documents': [dict(d) for d in docs]})

@app.route('/api/documents', methods=['POST'])
@require_auth
def create_document():
    user = get_user(request.user_id)
    if not user:
        return jsonify({'error': 'Session expired. Please sign in again.'}), 401
    plan  = user['plan'] if user and 'plan' in user.keys() else 'free'
    limit = PLAN_DOC_LIMITS.get(plan, 3)
    conn = get_db()
    count = conn.execute('SELECT COUNT(*) FROM documents WHERE user_id=? AND deleted=0', (request.user_id,)).fetchone()[0]
    if count >= limit:
        conn.close()
        return jsonify({'error': f'Document limit reached ({limit}) for {plan} plan. Upgrade to Pro for more documents.'}), 403

    data     = request.get_json() or {}
    uni_key  = data.get('universityKey', '')
    if uni_key and uni_key in UNIVERSITY_PROFILES:
        profile     = UNIVERSITY_PROFILES[uni_key]
        chapters    = [dict(ch, content='') for ch in profile['chapters']]
        uni_format  = {'font': profile['font'], 'fontSize': profile['fontSize'],
                       'spacing': profile['spacing'], 'citation': profile['citation'],
                       'marginLeft': profile['marginLeft'], 'marginRight': profile['marginRight'],
                       'marginTop': profile['marginTop'], 'marginBottom': profile['marginBottom']}
        citation_fmt = profile['citation']
        uni_name    = data.get('university', '') or profile['name']
    else:
        chapters    = data.get('chapters', DEFAULT_CHAPTERS)
        uni_format  = {}
        citation_fmt = data.get('citationFormat', 'Vancouver')
        uni_name    = data.get('university', user.get('university') or '')
    doc_id   = str(uuid.uuid4())
    now      = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")
    conn.execute(
        'INSERT INTO documents(id,user_id,title,type,university,citation_format,content,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?)',
        (doc_id, request.user_id,
         data.get('title','Untitled document'),
         data.get('type','thesis'),
         uni_name,
         citation_fmt,
         json.dumps({'chapters': chapters, 'universityKey': uni_key, 'universityFormat': uni_format}),
         now, now)
    )
    conn.commit()
    doc = conn.execute('SELECT * FROM documents WHERE id=?', (doc_id,)).fetchone()
    conn.close()
    return jsonify({'document': dict(doc)}), 201

@app.route('/api/documents/<doc_id>', methods=['GET'])
@require_auth
def get_document(doc_id):
    conn = get_db()
    doc = conn.execute('SELECT * FROM documents WHERE id=? AND user_id=? AND deleted=0', (doc_id, request.user_id)).fetchone()
    conn.close()
    if not doc:
        return jsonify({'error': 'Document not found.'}), 404
    return jsonify({'document': dict(doc)})

@app.route('/api/documents/<doc_id>', methods=['PUT'])
@require_auth
def update_document(doc_id):
    conn = get_db()
    doc = conn.execute('SELECT * FROM documents WHERE id=? AND user_id=? AND deleted=0', (doc_id, request.user_id)).fetchone()
    if not doc:
        conn.close()
        return jsonify({'error': 'Document not found.'}), 404

    data    = request.get_json() or {}
    updates = {'updated_at': datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")}

    if 'title'   in data: updates['title']   = data['title']
    if 'content' in data:
        updates['content'] = json.dumps(data['content'])
        chapters     = data['content'].get('chapters', [])
        all_text     = ' '.join(re.sub(r'<[^>]+>', '', ch.get('content', '')) for ch in chapters)
        wc           = len(all_text.split()) if all_text.strip() else 0
        total_target = sum(ch.get('target', 500) for ch in chapters) or 1
        updates['word_count']   = wc
        updates['progress_pct'] = min(100, int(wc / total_target * 100))

    set_clause = ', '.join(f'{k}=?' for k in updates)
    conn.execute(f'UPDATE documents SET {set_clause} WHERE id=?', list(updates.values()) + [doc_id])

    # Update writing streak
    today = datetime.now(timezone.utc).strftime('%Y-%m-%d')
    user = get_user(request.user_id)
    if user['last_written_date'] != today:
        yesterday = (datetime.now(timezone.utc) - timedelta(days=1)).strftime('%Y-%m-%d')
        streak = (user['writing_streak'] + 1) if user['last_written_date'] == yesterday else 1
        conn.execute('UPDATE users SET writing_streak=?, last_written_date=? WHERE id=?', (streak, today, request.user_id))

    conn.commit()
    doc = conn.execute('SELECT * FROM documents WHERE id=?', (doc_id,)).fetchone()
    conn.close()
    return jsonify({'document': dict(doc), 'savedAt': datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")})

@app.route('/api/documents/<doc_id>', methods=['DELETE'])
@require_auth
def delete_document(doc_id):
    conn = get_db()
    conn.execute('UPDATE documents SET deleted=1 WHERE id=? AND user_id=?', (doc_id, request.user_id))
    conn.commit()
    conn.close()
    return jsonify({'message': 'Document deleted.'})

@app.route('/api/documents/<doc_id>/stats', methods=['GET'])
@require_auth
def document_stats(doc_id):
    conn = get_db()
    doc = conn.execute('SELECT * FROM documents WHERE id=? AND user_id=?', (doc_id, request.user_id)).fetchone()
    conn.close()
    if not doc:
        return jsonify({'error': 'Not found'}), 404
    doc = dict(doc)
    content  = json.loads(doc.get('content','{}'))
    chapters = content.get('chapters', [])
    stats = []
    for ch in chapters:
        text  = re.sub(r'<[^>]+>', '', ch.get('content',''))
        words = len(text.split()) if text.strip() else 0
        target = ch.get('target', 500)
        stats.append({'key': ch.get('key'), 'name': ch.get('name'), 'wordCount': words,
                      'target': target, 'progressPct': min(100, int(words/target*100))})
    return jsonify({'totalWords': doc['word_count'], 'progressPct': doc['progress_pct'],
                    'plagiarismScore': doc['plagiarism_score'], 'chapters': stats})

# ══════════════════════════════════════════════
# AI ROUTES
# ══════════════════════════════════════════════

@app.route('/api/ai/paraphrase', methods=['POST'])
@require_auth
def ai_paraphrase():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data = request.get_json() or {}
    text = data.get('text','').strip()
    mode = data.get('mode','Academic')
    if not text:
        return jsonify({'error': 'text is required'}), 400

    mode_instr = {
        'Academic': 'Use formal academic language, precise terminology, and scholarly sentence structures.',
        'Concise':  'Make shorter and more direct. Remove redundancy. Keep all key meaning.',
        'Creative': 'Rewrite with vivid, engaging language. Use metaphors where appropriate.',
        'Formal':   'Use professional, formal register for business or official documents.',
        'Simple':   'Use plain language, short sentences, no jargon.',
    }
    system = f'You are an expert academic paraphrasing assistant. Rewrite the user\'s text in {mode} style. {mode_instr.get(mode,"")} Return ONLY the rewritten text. No preamble, no quotes.'
    try:
        result, tokens = call_claude(system, text)
        return jsonify({'rewritten': result.strip(), 'mode': mode,
                        'originalWordCount': len(text.split()),
                        'newWordCount': len(result.split()),
                        'aiUsage': usage})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/ai/citation', methods=['POST'])
@require_auth
def ai_citation():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data   = request.get_json() or {}
    query  = data.get('query','').strip()
    qtype  = data.get('type','DOI')
    fmt    = data.get('format','APA')
    if not query:
        return jsonify({'error': 'query is required'}), 400

    system = f'You are an expert academic citation formatter. Generate a {fmt} citation for the given {qtype}. Return ONLY a JSON object (no markdown): {{"citation":"HTML string with <em> for journal","tags":["tag1","tag2"],"shortTitle":"Author year — topic","biblioEntry":"plain text reference list entry","verified":true}}'
    try:
        raw, tokens = call_claude(system, f'{qtype}: {query}')
        result = parse_json_response(raw)
        result['aiUsage'] = usage
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/ai/plagiarism', methods=['POST'])
@require_auth
def ai_plagiarism():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data = request.get_json() or {}
    text = data.get('text','').strip()
    if not text:
        return jsonify({'error': 'text is required'}), 400

    system = 'You are a plagiarism detection engine. Analyse the text. Return ONLY JSON (no markdown): {"score":int 0-100,"verdict":"short verdict","sub":"one sentence","segments":[{"text":"...","severity":"none|moderate|high"}],"sources":[{"name":"domain","pct":int}],"insights":[{"type":"Suggestion|Good|Warning","text":"..."}]}. Cover the ENTIRE text in segments.'
    try:
        raw, tokens = call_claude(system, text, max_tokens=2000)
        result = parse_json_response(raw)
        result['aiUsage'] = usage
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/ai/writing', methods=['POST'])
@require_auth
def ai_writing():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data = request.get_json() or {}
    text = data.get('text','').strip()
    mode = data.get('mode','grammar')
    if not text:
        return jsonify({'error': 'text is required'}), 400

    mode_prompts = {
        'grammar':  'Check for grammar, punctuation, and spelling errors.',
        'clarity':  'Identify unclear phrases and suggest clearer rewrites.',
        'academic': 'Identify informal language and suggest academic alternatives.',
        'shorten':  'Identify verbose phrases and suggest concise alternatives.',
        'expand':   'Identify where more detail would strengthen the writing.',
    }
    system = f'You are an expert academic writing coach. {mode_prompts.get(mode, mode_prompts["grammar"])} Return ONLY a JSON array (no markdown). Each item: {{"type":"Grammar|Clarity|Tone|Suggestion|Good","issue":"one sentence","fix":"suggested rewrite (empty for Good type)"}}. 2-5 items.'
    try:
        raw, tokens = call_claude(system, text)
        suggestions = parse_json_response(raw)
        return jsonify({'suggestions': suggestions, 'mode': mode, 'aiUsage': usage})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/ai/editor', methods=['POST'])
@require_auth
def ai_editor():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data   = request.get_json() or {}
    text   = data.get('text','').strip()
    action = data.get('action','improve')
    if not text:
        return jsonify({'error': 'text is required'}), 400

    systems = {
        'improve':  'Improve the clarity, flow, and academic quality. Return ONLY the improved text.',
        'academic': 'Rewrite in formal scholarly academic tone. Return ONLY the rewritten text.',
        'expand':   'Expand with more detail and evidence. Add 2-3 sentences. Return ONLY the expanded text.',
        'shorten':  'Shorten by 30%, keeping all key arguments. Return ONLY the shortened text.',
        'cite':     'Identify the main claim and append a plausible APA in-text citation. Return ONLY the text with citation added.',
        'check':    'Review and return a 2-3 sentence assessment of logical consistency. Start with "Logic check:".',
    }
    try:
        result, tokens = call_claude(systems.get(action, systems['improve']), text)
        return jsonify({'result': result.strip(), 'action': action, 'aiUsage': usage})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/ai/kickstarter', methods=['POST'])
@require_auth
def ai_kickstarter():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data        = request.get_json() or {}
    topic       = data.get('topic','').strip()
    field       = data.get('field','')
    thesis_type = data.get('type','')
    aim         = data.get('aim','').strip()
    approach    = data.get('approach','Mixed methods')
    citation    = data.get('citationFormat','APA')

    if not topic or not field or not thesis_type:
        return jsonify({'error': 'topic, field, and type are required.'}), 400

    def trim(t, lim):
        return (t[:lim] + '...') if len(t) > lim else t

    ctx = (
        'Topic: ' + trim(topic,200) + '\n'
        'Field: ' + field + ' | Type: ' + thesis_type + ' | Approach: ' + approach + '\n'
        'Aim: ' + (trim(aim,200) if aim else 'Not specified') + '\n'
        'Citation style: ' + citation
    )

    def extract_json(raw):
        start = raw.find('{')
        if start < 0:
            raise ValueError('No JSON object in response')
        end = raw.rfind('}')
        if end > start:
            try:
                return json.loads(raw[start:end+1])
            except Exception:
                pass
        # Repair truncated JSON - close all open brackets
        partial = raw[start:]
        stack = []
        result = []
        in_str = False
        esc = False
        for ch in partial:
            if esc:
                result.append(ch)
                esc = False
                continue
            if ch == '\\' and in_str:
                result.append(ch)
                esc = True
                continue
            if ch == '"' and not esc:
                in_str = not in_str
            if not in_str:
                if ch in ('{', '['):
                    stack.append(ch)
                elif ch == '}' and stack and stack[-1] == '{':
                    stack.pop()
                elif ch == ']' and stack and stack[-1] == '[':
                    stack.pop()
            result.append(ch)
        repaired = ''.join(result).rstrip().rstrip(',').rstrip()
        if in_str:
            repaired += '"'
        for ch in reversed(stack):
            repaired += ('}' if ch == '{' else ']')
        return json.loads(repaired)

    sys1 = (
        'You are an academic advisor. Return ONLY raw JSON with no markdown or code fences. In conclusion, use [1] [2] inline citations when referring to specific studies. '
        'Keep all string values SHORT (1-2 sentences max). '
        'In topicUnderstanding, use inline citations like [1], [2] etc when mentioning specific studies or facts. '
        'Number them according to their position in literatureArticles array (first article = [1], second = [2], etc). '
        'Exact structure required: '
        '{"topicUnderstanding":"<background and significance in 2 paragraphs, with [1] [2] etc inline citations>",'
        '"researchGaps":["<gap1>","<gap2>","<gap3>"],'
        '"literatureArticles":['
        '{"title":"<title>","authors":"<LastName et al>","year":2023,"journal":"<journal>","doi":"","summary":"<one sentence>","relevance":"<one sentence>","tags":["<tag1>"]},'
        '{"title":"","authors":"","year":2022,"journal":"","doi":"","summary":"","relevance":"","tags":[""]},'
        '{"title":"","authors":"","year":2021,"journal":"","doi":"","summary":"","relevance":"","tags":[""]},'
        '{"title":"","authors":"","year":2023,"journal":"","doi":"","summary":"","relevance":"","tags":[""]},'
        '{"title":"","authors":"","year":2020,"journal":"","doi":"","summary":"","relevance":"","tags":[""]},'
        '{"title":"","authors":"","year":2022,"journal":"","doi":"","summary":"","relevance":"","tags":[""]}'
        ']}'
    )

    sys2 = (
        'You are an academic advisor. Return ONLY raw JSON with no markdown or code fences. '
        'Keep all string values SHORT (1-2 sentences max). '
        'Exact structure required: '
        '{"methodology":{"overview":"<1 paragraph>","design":"<design>","population":"<who>","sampleSize":"<n>","dataCollection":["step1","step2","step3"],"tools":["tool1","tool2"],"procedure":["step1","step2","step3"]},'
        '"statisticalAnalysis":{"overview":"<1 paragraph>","tests":[{"name":"<test>","purpose":"<why>"},{"name":"<test>","purpose":"<why>"},{"name":"<test>","purpose":"<why>"}]},'
        '"possibleResults":{"narrative":"<1 paragraph>",'
        '"table1":{"title":"<title>","headers":["Measure","Group A","Group B","p-value"],"rows":[["<item>","<val>","<val>","<p>"],["<item>","<val>","<val>","<p>"],["<item>","<val>","<val>","<p>"]]},'
        '"figure1":{"title":"<title>","description":"<what it shows>"}},'
        '"conclusion":"<2 paragraphs>",'
        '"suggestions":[{"title":"<s1>","detail":"<1 sentence>"},{"title":"<s2>","detail":"<1 sentence>"},{"title":"<s3>","detail":"<1 sentence>"},{"title":"<s4>","detail":"<1 sentence>"}]}'
    )

    try:
        raw1, _ = call_claude(sys1, ctx, max_tokens=1500)
        raw2, _ = call_claude(sys2, ctx, max_tokens=1500)

        part1 = extract_json(raw1)
        part2 = extract_json(raw2)

        cite_fn_map = {
            'Vancouver': lambda i,a: '[' + str(i+1) + ']',
            'IEEE':      lambda i,a: '[' + str(i+1) + ']',
            'APA':       lambda i,a: '(' + (a.get('authors','Author').split()[0]) + ', ' + str(a.get('year','')) + ')',
            'Harvard':   lambda i,a: '(' + (a.get('authors','Author').split()[0]) + ', ' + str(a.get('year','')) + ')',
            'MLA':       lambda i,a: '[' + str(i+1) + ']',
            'Chicago':   lambda i,a: '(' + (a.get('authors','Author').split()[0]) + ', ' + str(a.get('year','')) + ')',
        }
        cite_fn = cite_fn_map.get(citation, lambda i,a: '[' + str(i+1) + ']')

        for i, art in enumerate(part1.get('literatureArticles', [])):
            art['inlineCitation'] = cite_fn(i, art)
            doi_str = ' doi:' + art['doi'] if art.get('doi') else ''
            if citation in ('APA', 'Harvard'):
                art['reference'] = art.get('authors','') + ' (' + str(art.get('year','')) + '). ' + art.get('title','') + '. ' + art.get('journal','') + '.' + doi_str
            else:
                art['reference'] = str(i+1) + '. ' + art.get('authors','') + '. ' + art.get('title','') + '. ' + art.get('journal','') + '. ' + str(art.get('year','')) + '.' + doi_str

        blueprint = {}
        blueprint.update(part1)
        blueprint.update(part2)
        blueprint['citationStyle'] = citation
        blueprint['aiUsage']       = usage
        return jsonify(blueprint)

    except (ValueError, json.JSONDecodeError) as e:
        return jsonify({'error': 'Blueprint generation failed. Please try again. (' + str(e)[:80] + ')'}), 500
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/ai/outline', methods=['POST'])
@require_auth
def ai_outline():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data  = request.get_json() or {}
    topic = data.get('topic','').strip()
    field = data.get('field','')
    ttype = data.get('type','')
    notes = data.get('notes','')

    if not topic or not field or not ttype:
        return jsonify({'error': 'topic, field, and type are required.'}), 400

    system = f'Generate a thesis outline. Return ONLY a JSON array (no markdown). Each item: {{"key":"short_id","name":"Chapter name","target":wordCountInt,"placeholder":"One sentence describing this chapter"}}. 6-8 chapters for a {ttype} in {field}.'
    try:
        raw, tokens = call_claude(system, f'Topic: {topic}\nField: {field}\nType: {ttype}\nNotes: {notes or "None"}')
        outline = parse_json_response(raw)
        return jsonify({'outline': outline, 'aiUsage': usage})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/ai/pipeline', methods=['POST'])
@require_auth
def ai_pipeline():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data    = request.get_json() or {}
    text    = data.get('text','').strip()
    steps   = data.get('steps', ['format','plag','rewrite','cite','grammar'])
    uni     = data.get('university','APA 7th')
    if not text:
        return jsonify({'error': 'text is required'}), 400

    system = 'You are the DocXMate AI pipeline engine. Analyse this academic text and return ONLY JSON (no markdown): {"wordCount":int,"plagScore":int 0-100,"plagVerdict":string,"segments":[{"text":"...","severity":"none|moderate|high"}],"plagSources":[{"name":"domain","pct":int}],"grammarIssues":int,"citationsFound":int,"rewrittenText":string,"insights":[{"type":"Suggestion|Good|Warning","text":"..."}],"readinessScore":int 0-100,"changes":[string x5]}'
    try:
        raw, tokens = call_claude(system, f'Text: {text}\nUniversity format: {uni}\nSteps: {", ".join(steps)}', max_tokens=2000)
        result = parse_json_response(raw)
        result['aiUsage'] = usage
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

# ══════════════════════════════════════════════
# CITATIONS ROUTES
# ══════════════════════════════════════════════

@app.route('/api/citations', methods=['GET'])
@require_auth
def list_citations():
    doc_id = request.args.get('documentId')
    conn = get_db()
    if doc_id:
        rows = conn.execute('SELECT * FROM citations WHERE user_id=? AND document_id=? ORDER BY created_at DESC', (request.user_id, doc_id)).fetchall()
    else:
        rows = conn.execute('SELECT * FROM citations WHERE user_id=? ORDER BY created_at DESC', (request.user_id,)).fetchall()
    conn.close()
    return jsonify({'citations': [dict(r) for r in rows]})

@app.route('/api/citations', methods=['POST'])
@require_auth
def save_citation():
    data = request.get_json() or {}
    if not data.get('formattedCitation'):
        return jsonify({'error': 'formattedCitation is required'}), 400
    cid = str(uuid.uuid4())
    conn = get_db()
    conn.execute(
        'INSERT INTO citations(id,user_id,document_id,format,raw_input,formatted_citation,biblio_entry,short_title,authors,year,journal,doi,verified) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',
        (cid, request.user_id, data.get('documentId'), data.get('format','APA'),
         data.get('rawInput'), data.get('formattedCitation'), data.get('biblioEntry'),
         data.get('shortTitle'), data.get('authors'), data.get('year'),
         data.get('journal'), data.get('doi'), 1 if data.get('verified') else 0)
    )
    conn.commit()
    row = conn.execute('SELECT * FROM citations WHERE id=?', (cid,)).fetchone()
    conn.close()
    return jsonify({'citation': dict(row)}), 201

@app.route('/api/citations/<cid>', methods=['DELETE'])
@require_auth
def delete_citation(cid):
    conn = get_db()
    conn.execute('DELETE FROM citations WHERE id=? AND user_id=?', (cid, request.user_id))
    conn.commit()
    conn.close()
    return jsonify({'message': 'Citation deleted.'})

@app.route('/api/citations/bibliography/<doc_id>', methods=['GET'])
@require_auth
def get_bibliography(doc_id):
    conn = get_db()
    rows = conn.execute('SELECT biblio_entry FROM citations WHERE user_id=? AND document_id=? ORDER BY authors', (request.user_id, doc_id)).fetchall()
    conn.close()
    entries = [r['biblio_entry'] for r in rows if r['biblio_entry']]
    return jsonify({'bibliography': entries, 'count': len(entries)})

# ══════════════════════════════════════════════
# EXPORT ROUTES
# ══════════════════════════════════════════════

FORMAT_SPECS = {
    'iit':       {'font': 'Times New Roman', 'size': 12, 'left_margin': 3.81, 'other_margin': 2.54, 'line_spacing': 1.5},
    'du':        {'font': 'Times New Roman', 'size': 12, 'left_margin': 3.81, 'other_margin': 2.54, 'line_spacing': 2.0},
    'oxford':    {'font': 'Arial',           'size': 12, 'left_margin': 3.18, 'other_margin': 3.18, 'line_spacing': 1.5},
    'apa7':      {'font': 'Times New Roman', 'size': 12, 'left_margin': 2.54, 'other_margin': 2.54, 'line_spacing': 2.0},
    'ieee':      {'font': 'Times New Roman', 'size': 10, 'left_margin': 2.54, 'other_margin': 2.54, 'line_spacing': 1.0},
    'vancouver': {'font': 'Times New Roman', 'size': 12, 'left_margin': 2.54, 'other_margin': 2.54, 'line_spacing': 2.0},
}

@app.route('/api/export/docx/<doc_id>', methods=['POST'])
@require_auth
def export_docx(doc_id):
    conn = get_db()
    doc_row = conn.execute('SELECT * FROM documents WHERE id=? AND user_id=?', (doc_id, request.user_id)).fetchone()
    conn.close()
    if not doc_row:
        return jsonify({'error': 'Document not found.'}), 404

    doc_row = dict(doc_row)
    data    = request.get_json() or {}
    uni     = data.get('university', 'apa7')
    spec    = FORMAT_SPECS.get(uni, FORMAT_SPECS['apa7'])
    content = json.loads(doc_row.get('content', '{}'))
    chapters= content.get('chapters', [])

    # Build DOCX
    wdoc = Document()

    # Page margins
    for section in wdoc.sections:
        section.left_margin   = Cm(spec['left_margin'])
        section.right_margin  = Cm(spec['other_margin'])
        section.top_margin    = Cm(spec['other_margin'])
        section.bottom_margin = Cm(spec['other_margin'])

    # Title page
    title_para = wdoc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_para.add_run(doc_row['title'] or 'Untitled')
    run.bold = True
    run.font.name = spec['font']
    run.font.size = Pt(18)

    if doc_row.get('university'):
        p = wdoc.add_paragraph(doc_row['university'])
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.font.name = spec['font']
            run.font.size = Pt(spec['size'])

    p = wdoc.add_paragraph(str(datetime.now(timezone.utc).year))
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    wdoc.add_page_break()

    # Chapters
    for ch in chapters:
        if not ch.get('name'):
            continue
        h = wdoc.add_heading(ch['name'], level=1)
        for run in h.runs:
            run.font.name = spec['font']

        raw_text = re.sub(r'<[^>]+>', '', ch.get('content',''))
        paragraphs = [p.strip() for p in raw_text.split('\n') if p.strip()]
        if not paragraphs:
            p = wdoc.add_paragraph('[Chapter not yet written]')
            p.runs[0].italic = True
        else:
            for para_text in paragraphs:
                p = wdoc.add_paragraph(para_text)
                pf = p.paragraph_format
                pf.first_line_indent = Cm(1.25)
                for run in p.runs:
                    run.font.name = spec['font']
                    run.font.size = Pt(spec['size'])

        wdoc.add_page_break()

    # Save to bytes
    buf = io.BytesIO()
    wdoc.save(buf)
    buf.seek(0)

    filename = re.sub(r'[^\w\s-]', '', doc_row['title']).strip().replace(' ', '_').lower() + '.docx'
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                     as_attachment=True, download_name=filename)

@app.route('/api/export/pdf/<doc_id>', methods=['POST'])
@require_auth
def export_pdf(doc_id):
    conn = get_db()
    doc_row = conn.execute('SELECT * FROM documents WHERE id=? AND user_id=?', (doc_id, request.user_id)).fetchone()
    conn.close()
    if not doc_row:
        return jsonify({'error': 'Document not found.'}), 404

    doc_row  = dict(doc_row)
    data     = request.get_json() or {}
    content  = json.loads(doc_row.get('content','{}'))
    chapters = content.get('chapters', [])

    chapters_html = '\n'.join(f'''
        <div class="chapter">
          <h1>{ch.get("name","")}</h1>
          <div>{ch.get("content","") or "<p style='color:#aaa;font-style:italic;'>[Not yet written]</p>"}</div>
        </div>''' for ch in chapters)

    html = f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>{doc_row["title"]}</title>
<style>
  @page {{ size: A4; margin: 2.54cm 2.54cm 2.54cm 3.81cm; }}
  body {{ font-family: 'Times New Roman', serif; font-size: 12pt; line-height: 1.5; color: #000; }}
  h1 {{ font-size: 14pt; font-weight: bold; margin: 24pt 0 12pt; page-break-before: always; }}
  h1:first-of-type {{ page-break-before: avoid; }}
  p {{ margin: 0 0 12pt; text-indent: 1.25cm; }}
  .title-page {{ text-align: center; padding-top: 5cm; }}
  .no-print {{ background:#4a3fa8;color:white;padding:10px 16px;font-family:sans-serif;font-size:13px;position:fixed;top:0;width:100%;z-index:9999; }}
</style>
</head>
<body>
  <div class="no-print">Press <strong>Ctrl+P</strong> → Save as PDF to download your thesis.</div>
  <div style="margin-top:44px;">
    <div class="title-page">
      <h2 style="font-size:18pt;page-break-before:avoid;">{doc_row["title"]}</h2>
      <p>{doc_row.get("university","")}</p>
      <p>{datetime.now(timezone.utc).year}</p>
    </div>
    {chapters_html}
  </div>
</body>
</html>'''
    return html, 200, {'Content-Type': 'text/html; charset=utf-8'}

# ══════════════════════════════════════════════
# HEALTH + STATIC SERVING
# ══════════════════════════════════════════════

@app.route('/health')
def health():
    return jsonify({'status': 'ok', 'version': '1.0.0', 'timestamp': datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S"),
                    'ai_configured': bool(ANTHROPIC_API_KEY),
                    'db': os.path.exists(DB_PATH)})

# Serve frontend pages
@app.route('/')
def serve_root():
    from flask import Response
    import os
    path = os.path.join(os.path.dirname(__file__), '..', 'frontend', 'pages', 'landing.html')
    with open(path, encoding='utf-8') as f:
        html = f.read()
    from flask import Response
    response = Response(html, mimetype='text/html; charset=utf-8')
    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    response.headers['Pragma'] = 'no-cache'
    return response

@app.route('/app')
@app.route('/dashboard')
def serve_app():
    from flask import Response
    import os
    path = os.path.join(os.path.dirname(__file__), '..', 'frontend', 'pages', 'dashboard.html')
    with open(path, encoding='utf-8') as f:
        html = f.read()
    from flask import Response
    response = Response(html, mimetype='text/html; charset=utf-8')
    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    response.headers['Pragma'] = 'no-cache'
    return response

@app.route('/auth')
def serve_auth():
    from flask import Response
    import os
    path = os.path.join(os.path.dirname(__file__), '..', 'frontend', 'pages', 'auth.html')
    with open(path, encoding='utf-8') as f:
        html = f.read()
    from flask import Response
    response = Response(html, mimetype='text/html; charset=utf-8')
    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    response.headers['Pragma'] = 'no-cache'
    return response

@app.route('/editor')
def serve_editor():
    from flask import Response
    import os
    path = os.path.join(os.path.dirname(__file__), '..', 'frontend', 'pages', 'editor.html')
    with open(path, encoding='utf-8') as f:
        html = f.read()
    from flask import Response
    response = Response(html, mimetype='text/html; charset=utf-8')
    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    response.headers['Pragma'] = 'no-cache'
    return response

@app.route('/kickstarter')
def serve_kickstarter():
    from flask import Response
    import os
    path = os.path.join(os.path.dirname(__file__), '..', 'frontend', 'pages', 'kickstarter.html')
    with open(path, encoding='utf-8') as f:
        html = f.read()
    from flask import Response
    response = Response(html, mimetype='text/html; charset=utf-8')
    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    response.headers['Pragma'] = 'no-cache'
    return response

@app.route('/assets/<path:filename>')
def serve_assets(filename):
    from flask import Response, send_from_directory
    import os
    filepath = os.path.join(os.path.dirname(__file__), '..', 'frontend', 'assets', filename)
    with open(filepath, encoding='utf-8') as f:
        data = f.read()
    mimetype = 'application/javascript' if filename.endswith('.js') else 'text/css'
    response = Response(data, mimetype=mimetype)
    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    response.headers['Pragma'] = 'no-cache'
    return response

# ══════════════════════════════════════════════
# STARTUP
# ══════════════════════════════════════════════


@app.route('/favicon.ico')
def favicon():
    # Return a minimal inline SVG favicon as ICO
    svg = b'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32"><rect width="32" height="32" rx="7" fill="#4a3fa8"/><text x="5" y="23" font-family="sans-serif" font-weight="700" font-size="15" fill="white">DX</text></svg>'''
    from flask import Response
    return Response(svg, mimetype='image/svg+xml')


@app.route('/docmate_auth.html')
@app.route('/docmate_auth.html/')
def legacy_auth():
    from flask import redirect
    return redirect('/auth')

@app.route('/docmate_dashboard.html')
@app.route('/docmate_dashboard.html/')
def legacy_dashboard():
    from flask import redirect
    return redirect('/dashboard')

@app.route('/docmate_landing.html')
@app.route('/docmate_landing.html/')
def legacy_landing():
    from flask import redirect
    return redirect('/')


@app.route('/api/test-key', methods=['GET'])
def test_api_key():
    """Test if the Anthropic API key is valid - no credits used"""
    if not ANTHROPIC_API_KEY:
        return jsonify({'valid': False, 'error': 'No API key set in backend/.env'}), 400

    # Try a minimal API call
    MODELS = ['claude-sonnet-4-5','claude-3-5-sonnet-20241022','claude-3-5-haiku-20241022','claude-3-haiku-20240307']
    for model in MODELS:
        try:
            resp = http_requests.post(
                'https://api.anthropic.com/v1/messages',
                headers={
                    'x-api-key': ANTHROPIC_API_KEY,
                    'anthropic-version': '2023-06-01',
                    'content-type': 'application/json',
                },
                json={
                    'model': model,
                    'max_tokens': 10,
                    'messages': [{'role': 'user', 'content': 'Hi'}],
                },
                timeout=15
            )
            if resp.status_code == 200:
                return jsonify({
                    'valid': True,
                    'model': model,
                    'key_hint': '...' + ANTHROPIC_API_KEY[-6:],
                    'message': 'API key is valid and working'
                })
            if resp.status_code == 401:
                return jsonify({
                    'valid': False,
                    'error': 'Invalid API key',
                    'fix': 'Go to console.anthropic.com, create a new key, and update backend/.env'
                }), 401
            if resp.status_code == 404:
                continue  # try next model
        except Exception as e:
            return jsonify({'valid': False, 'error': str(e)}), 500

    return jsonify({'valid': False, 'error': 'No compatible model found for your API key'}), 404


@app.route('/api/ai/bulk-references', methods=['POST'])
@require_auth
def ai_bulk_references():
    """Format a bulk list of raw references into any citation style"""
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data   = request.get_json() or {}
    refs   = data.get('references', '').strip()
    fmt    = data.get('format', 'APA')
    if not refs:
        return jsonify({'error': 'references text is required'}), 400

    system = f"""You are an expert academic citation formatter.
The user will paste a list of raw, inconsistently formatted references.
Your job is to reformat ALL of them into perfect {fmt} style.

Rules:
1. Output ONLY a JSON object (no markdown, no explanation).
2. The JSON must have one key: "formatted" — an array of objects.
3. Each object has: "original" (the raw input line), "formatted" (the {fmt} formatted citation), "number" (1-based index).
4. If a reference is malformed or incomplete, do your best and add a "warning" key with a short note.
5. Keep the same order as the input.
6. Do NOT skip any reference — even if unclear, include it with a warning.
Return ONLY the JSON object. No preamble."""

    user_msg = "Format these references into " + fmt + " style:\n\n" + refs


    try:
        raw, tokens = call_claude(system, user_msg, max_tokens=4000)
        result = parse_json_response(raw)
        result['aiUsage'] = usage
        result['format'] = fmt
        result['count'] = len(result.get('formatted', []))
        return jsonify(result)
    except json.JSONDecodeError:
        return jsonify({'error': 'AI returned unexpected format. Please try again.'}), 500
    except Exception as e:
        return jsonify({'error': str(e)}), 500



@app.route('/api/ai/plagiarism-rewrite', methods=['POST'])
@require_auth
def ai_plagiarism_rewrite():
    """Rewrite plagiarised text while preserving all inline citations exactly"""
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data = request.get_json() or {}
    text = data.get('text', '').strip()
    mode = data.get('mode', 'Academic')
    if not text:
        return jsonify({'error': 'text is required'}), 400

    # Pre-extract ALL citations from the text before sending to Claude
    import re as _re
    # Detect: [1] [2,3] [1-5] or superscript unicode ¹²³⁴⁵ or .1 .2 at end of sentence
    citation_pattern = _re.compile(
        r'(\[[0-9,\-\s]+\])'          # [1] [1,2] [1-5]
        r'|(\([A-Z][^\)]{2,40}\d{4}\))'  # (Smith, 2023) (Smith et al., 2021)
        r'|([¹²³⁴⁵⁶⁷⁸⁹⁰]+)'          # superscript unicode
        r'|(\d{1,2}(?:,\d{1,2})*(?=\s|$|\.))'  # 1,2 at end
    )
    found_citations = list(set(m.group(0) for m in citation_pattern.finditer(text) if m.group(0).strip()))

    system = (
        f"You are an expert academic paraphrasing assistant. "
        f"Rewrite the text in {mode} academic style to reduce plagiarism. "
        f"CRITICAL: The following citation markers MUST appear in your output EXACTLY as shown, "
        f"in the SAME positions relative to the sentences they belong to: "
        f"{', '.join(found_citations) if found_citations else 'none detected'}. "
        f"Rules: "
        f"1. Paraphrase surrounding text only. Never touch citation markers. "
        f"2. Keep all numbers like 1, 2, 3 that appear as superscripts or after sentences — these are citations. "
        f"3. Return ONLY a JSON object (no markdown): "
        f'{{"rewritten": "<full rewritten text with all citations in place>", '
        f'"citationsFound": {json.dumps(found_citations)}, '
        f'"changes": "<one sentence describing what was paraphrased>"}}'
    )

    try:
        raw, tokens = call_claude(system, text, max_tokens=3000)
        result = parse_json_response(raw)
        result['aiUsage'] = usage
        result['mode'] = mode
        return jsonify(result)
    except json.JSONDecodeError:
        return jsonify({'error': 'AI returned unexpected format. Please try again.'}), 500
    except Exception as e:
        return jsonify({'error': str(e)}), 500



@app.route('/api/ai/studio', methods=['POST'])
@require_auth
def ai_studio():
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)

    data       = request.get_json() or {}
    text       = data.get('text', '').strip()
    refs       = data.get('refs', '').strip()
    ref_style  = data.get('refStyle', 'APA')
    cite_fmt   = data.get('citeFormat', 'numbered')

    if not text:
        return jsonify({'error': 'Manuscript text is required'}), 400

    system = (
        "You are an expert academic manuscript editor. "
        "Identify all inline citations in the text, match them to the reference list, "
        "renumber endnotes sequentially (same reference = same number always), "
        "and format citations in " + cite_fmt + " style. "
        "Return ONLY JSON: {"
        '"formattedText": "full text with numbered citations",'
        '"endnotes": [{"number": 1, "citation": "formatted in ' + ref_style + '"}],'
        '"stats": {"citationsFound": 0, "referencesMatched": 0, "wordCount": 0},'
        '"changes": ["change 1", "change 2"]}'
    )
    user_msg = "MANUSCRIPT:\n" + text[:6000] + "\n\nREFERENCE LIST:\n" + (refs[:2000] if refs else "Extract from manuscript")

    try:
        raw, tokens = call_claude(system, user_msg, max_tokens=4000)
        result = parse_json_response(raw)
        result['aiUsage'] = usage
        return jsonify(result)
    except json.JSONDecodeError:
        return jsonify({'error': 'AI returned unexpected format. Please try again.'}), 500
    except Exception as e:
        return jsonify({'error': str(e)}), 500


# ════════════════════════════════════════════════════════════════
#  PDF LAB — full suite of PDF tools
# ════════════════════════════════════════════════════════════════
import io as _io
import tempfile as _tempfile

def _pdf_auth():
    """Check auth for PDF routes — returns (user_id, error_response)"""
    token = request.headers.get('Authorization','').replace('Bearer ','').strip()
    if not token:
        return None, (jsonify({'error':'Authentication required'}), 401)
    try:
        payload = jwt.decode(token, app.config['SECRET_KEY'], algorithms=['HS256'])
        return payload.get('user_id'), None
    except Exception:
        return None, (jsonify({'error':'Session expired'}), 401)


@app.route('/api/pdf/merge', methods=['POST'])
def pdf_merge():
    """Merge multiple PDF files into one"""
    user_id, err = _pdf_auth()
    if err: return err
    files = request.files.getlist('files')
    if len(files) < 2:
        return jsonify({'error': 'Please upload at least 2 PDF files to merge'}), 400
    if len(files) > 20:
        return jsonify({'error': 'Maximum 20 files at once'}), 400
    try:
        from pypdf import PdfWriter, PdfReader
        writer = PdfWriter()
        total_pages = 0
        for f in files:
            reader = PdfReader(_io.BytesIO(f.read()))
            for page in reader.pages:
                writer.add_page(page)
                total_pages += 1
        buf = _io.BytesIO()
        writer.write(buf)
        buf.seek(0)
        from flask import send_file
        return send_file(buf, mimetype='application/pdf',
                        as_attachment=True,
                        download_name='merged.pdf')
    except Exception as e:
        return jsonify({'error': f'Merge failed: {str(e)}'}), 500


@app.route('/api/pdf/split', methods=['POST'])
def pdf_split():
    """Split PDF by page ranges — returns ZIP of split PDFs"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    mode = request.form.get('mode', 'all')  # 'all' | 'range' | 'every'
    ranges = request.form.get('ranges', '')  # e.g. "1-3,5,7-9"
    every  = int(request.form.get('every', 1))
    try:
        from pypdf import PdfWriter, PdfReader
        import zipfile
        reader = PdfReader(_io.BytesIO(f.read()))
        total  = len(reader.pages)

        def make_part(page_indices, label):
            w = PdfWriter()
            for i in page_indices:
                if 0 <= i < total:
                    w.add_page(reader.pages[i])
            b = _io.BytesIO()
            w.write(b)
            b.seek(0)
            return b.read(), label

        parts = []
        if mode == 'all':
            for i in range(total):
                data, name = make_part([i], f'page_{i+1}.pdf')
                parts.append((name, data))
        elif mode == 'every':
            chunk = max(1, every)
            for start in range(0, total, chunk):
                idxs = list(range(start, min(start+chunk, total)))
                label = f'pages_{start+1}-{idxs[-1]+1}.pdf'
                data, name = make_part(idxs, label)
                parts.append((name, data))
        elif mode == 'range':
            for seg in ranges.split(','):
                seg = seg.strip()
                if '-' in seg:
                    a, b = seg.split('-', 1)
                    idxs = list(range(int(a)-1, int(b)))
                else:
                    idxs = [int(seg)-1]
                label = f'pages_{seg.replace("-","_")}.pdf'
                data, name = make_part(idxs, label)
                parts.append((name, data))

        if len(parts) == 1:
            from flask import send_file
            return send_file(_io.BytesIO(parts[0][1]), mimetype='application/pdf',
                           as_attachment=True, download_name=parts[0][0])

        zip_buf = _io.BytesIO()
        with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
            for name, data in parts:
                zf.writestr(name, data)
        zip_buf.seek(0)
        from flask import send_file
        return send_file(zip_buf, mimetype='application/zip',
                        as_attachment=True, download_name='split_pages.zip')
    except Exception as e:
        return jsonify({'error': f'Split failed: {str(e)}'}), 500


@app.route('/api/pdf/compress', methods=['POST'])
def pdf_compress():
    """Compress PDF by reducing image quality"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    level = request.form.get('level', 'medium')  # low | medium | high
    quality_map = {'low': 85, 'medium': 60, 'high': 35}
    quality = quality_map.get(level, 60)
    try:
        from pypdf import PdfWriter, PdfReader
        from PIL import Image
        reader = PdfReader(_io.BytesIO(f.read()))
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        # Compress images in the PDF
        for page in writer.pages:
            for img_key in page.get('/Resources', {}).get('/XObject', {}).keys():
                try:
                    xobj = page['/Resources']['/XObject'][img_key]
                    if xobj.get('/Subtype') == '/Image':
                        img_data = xobj.get_data()
                        img = Image.open(_io.BytesIO(img_data))
                        if img.mode == 'RGBA':
                            img = img.convert('RGB')
                        out = _io.BytesIO()
                        img.save(out, format='JPEG', quality=quality, optimize=True)
                        xobj._data = out.getvalue()
                        xobj['/Filter'] = '/DCTDecode'
                except Exception:
                    pass
        writer.compress_identical_objects(remove_identicals=True, remove_orphans=True)
        buf = _io.BytesIO()
        writer.write(buf)
        buf.seek(0)
        original_size = len(f.read()) if hasattr(f, 'read') else 0
        new_size = len(buf.getvalue())
        from flask import send_file
        response = send_file(buf, mimetype='application/pdf',
                           as_attachment=True, download_name='compressed.pdf')
        response.headers['X-Original-Size'] = str(request.content_length or 0)
        response.headers['X-Compressed-Size'] = str(new_size)
        return response
    except Exception as e:
        return jsonify({'error': f'Compress failed: {str(e)}'}), 500


@app.route('/api/pdf/pdf-to-word', methods=['POST'])
def pdf_to_word():
    """Convert PDF to Word DOCX (text extraction based)"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    try:
        from pypdf import PdfReader
        import docx as _docx
        reader = PdfReader(_io.BytesIO(f.read()))
        doc = _docx.Document()
        doc.add_heading('Converted from PDF', 0)
        for page_num, page in enumerate(reader.pages, 1):
            text = page.extract_text() or ''
            if text.strip():
                doc.add_heading(f'Page {page_num}', level=2)
                for para in text.split('\n'):
                    if para.strip():
                        doc.add_paragraph(para.strip())
        buf = _io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        from flask import send_file
        orig_name = f.filename.rsplit('.', 1)[0] if f.filename else 'converted'
        return send_file(buf,
                        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                        as_attachment=True,
                        download_name=f'{orig_name}.docx')
    except Exception as e:
        return jsonify({'error': f'Conversion failed: {str(e)}'}), 500


@app.route('/api/pdf/word-to-pdf', methods=['POST'])
def word_to_pdf():
    """Convert DOCX Word to PDF"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    try:
        import docx as _docx
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
        from reportlab.lib.units import cm
        from reportlab.lib.enums import TA_LEFT

        doc = _docx.Document(_io.BytesIO(f.read()))
        buf = _io.BytesIO()
        pdf_doc = SimpleDocTemplate(buf, pagesize=A4,
                                   leftMargin=3.18*cm, rightMargin=2.54*cm,
                                   topMargin=2.54*cm, bottomMargin=2.54*cm)
        styles = getSampleStyleSheet()
        story = []
        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                story.append(Spacer(1, 6))
                continue
            style_name = para.style.name if para.style else 'Normal'
            if 'Heading 1' in style_name:
                story.append(Paragraph(text, styles['Heading1']))
            elif 'Heading 2' in style_name:
                story.append(Paragraph(text, styles['Heading2']))
            elif 'Heading 3' in style_name:
                story.append(Paragraph(text, styles['Heading3']))
            else:
                p_style = ParagraphStyle('body', parent=styles['Normal'],
                                       fontSize=12, leading=18, spaceAfter=6,
                                       alignment=TA_LEFT)
                story.append(Paragraph(text.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;'), p_style))
        pdf_doc.build(story)
        buf.seek(0)
        from flask import send_file
        orig_name = f.filename.rsplit('.', 1)[0] if f.filename else 'converted'
        return send_file(buf, mimetype='application/pdf',
                        as_attachment=True, download_name=f'{orig_name}.pdf')
    except Exception as e:
        return jsonify({'error': f'Conversion failed: {str(e)}'}), 500


@app.route('/api/pdf/add-page-numbers', methods=['POST'])
def pdf_page_numbers():
    """Add page numbers to PDF"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f   = request.files['file']
    pos = request.form.get('position', 'bottom-center')  # bottom-center | bottom-right | top-center
    fmt = request.form.get('format', 'Page {n} of {total}')
    try:
        from pypdf import PdfWriter, PdfReader
        from reportlab.pdfgen import canvas as rl_canvas
        from reportlab.lib.pagesizes import A4
        reader = PdfReader(_io.BytesIO(f.read()))
        total  = len(reader.pages)
        writer = PdfWriter()
        for i, page in enumerate(reader.pages):
            w  = float(page.mediabox.width)
            h  = float(page.mediabox.height)
            label = fmt.replace('{n}', str(i+1)).replace('{total}', str(total))
            # Create overlay with page number
            overlay_buf = _io.BytesIO()
            c = rl_canvas.Canvas(overlay_buf, pagesize=(w, h))
            c.setFont('Helvetica', 10)
            if 'bottom' in pos:
                y = 20
            else:
                y = h - 25
            if 'center' in pos:
                c.drawCentredString(w/2, y, label)
            elif 'right' in pos:
                c.drawRightString(w-20, y, label)
            else:
                c.drawString(20, y, label)
            c.save()
            overlay_buf.seek(0)
            from pypdf import PdfReader as PR2
            overlay_page = PR2(overlay_buf).pages[0]
            page.merge_page(overlay_page)
            writer.add_page(page)
        buf = _io.BytesIO()
        writer.write(buf)
        buf.seek(0)
        from flask import send_file
        return send_file(buf, mimetype='application/pdf',
                        as_attachment=True, download_name='numbered.pdf')
    except Exception as e:
        return jsonify({'error': f'Page numbering failed: {str(e)}'}), 500


@app.route('/api/pdf/watermark', methods=['POST'])
def pdf_watermark():
    """Add text watermark to all PDF pages"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f       = request.files['file']
    text    = request.form.get('text', 'CONFIDENTIAL')
    opacity = float(request.form.get('opacity', '0.3'))
    color   = request.form.get('color', 'grey')
    try:
        from pypdf import PdfWriter, PdfReader
        from reportlab.pdfgen import canvas as rl_canvas
        from reportlab.lib.colors import Color, grey, lightgrey, red, blue
        import math
        color_map = {'grey': grey, 'red': red, 'blue': blue, 'lightgrey': lightgrey}
        wm_color = color_map.get(color, grey)
        reader = PdfReader(_io.BytesIO(f.read()))
        writer = PdfWriter()
        for page in reader.pages:
            w = float(page.mediabox.width)
            h = float(page.mediabox.height)
            wm_buf = _io.BytesIO()
            c = rl_canvas.Canvas(wm_buf, pagesize=(w, h))
            c.saveState()
            c.setFillColor(wm_color, alpha=opacity)
            c.setFont('Helvetica-Bold', 40)
            c.translate(w/2, h/2)
            c.rotate(45)
            c.drawCentredString(0, 0, text)
            c.restoreState()
            c.save()
            wm_buf.seek(0)
            from pypdf import PdfReader as PR2
            wm_page = PR2(wm_buf).pages[0]
            page.merge_page(wm_page)
            writer.add_page(page)
        buf = _io.BytesIO()
        writer.write(buf)
        buf.seek(0)
        from flask import send_file
        return send_file(buf, mimetype='application/pdf',
                        as_attachment=True, download_name='watermarked.pdf')
    except Exception as e:
        return jsonify({'error': f'Watermark failed: {str(e)}'}), 500


@app.route('/api/pdf/rotate', methods=['POST'])
def pdf_rotate():
    """Rotate PDF pages"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f      = request.files['file']
    angle  = int(request.form.get('angle', '90'))   # 90 | 180 | 270
    pages  = request.form.get('pages', 'all')        # 'all' or '1,3,5'
    try:
        from pypdf import PdfWriter, PdfReader
        reader = PdfReader(_io.BytesIO(f.read()))
        writer = PdfWriter()
        total  = len(reader.pages)
        if pages == 'all':
            target = set(range(total))
        else:
            target = set()
            for p in pages.split(','):
                p = p.strip()
                if '-' in p:
                    a, b = p.split('-')
                    target.update(range(int(a)-1, int(b)))
                elif p.isdigit():
                    target.add(int(p)-1)
        for i, page in enumerate(reader.pages):
            if i in target:
                page.rotate(angle)
            writer.add_page(page)
        buf = _io.BytesIO()
        writer.write(buf)
        buf.seek(0)
        from flask import send_file
        return send_file(buf, mimetype='application/pdf',
                        as_attachment=True, download_name='rotated.pdf')
    except Exception as e:
        return jsonify({'error': f'Rotate failed: {str(e)}'}), 500


@app.route('/api/pdf/protect', methods=['POST'])
def pdf_protect():
    """Password-protect a PDF"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f        = request.files['file']
    password = request.form.get('password', '')
    if not password:
        return jsonify({'error': 'Password is required'}), 400
    try:
        from pypdf import PdfWriter, PdfReader
        reader = PdfReader(_io.BytesIO(f.read()))
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        writer.encrypt(password)
        buf = _io.BytesIO()
        writer.write(buf)
        buf.seek(0)
        from flask import send_file
        return send_file(buf, mimetype='application/pdf',
                        as_attachment=True, download_name='protected.pdf')
    except Exception as e:
        return jsonify({'error': f'Protection failed: {str(e)}'}), 500


@app.route('/api/pdf/unlock', methods=['POST'])
def pdf_unlock():
    """Remove password from a PDF"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f        = request.files['file']
    password = request.form.get('password', '')
    try:
        from pypdf import PdfWriter, PdfReader
        reader = PdfReader(_io.BytesIO(f.read()))
        if reader.is_encrypted:
            result = reader.decrypt(password)
            if result == 0:
                return jsonify({'error': 'Wrong password'}), 400
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        buf = _io.BytesIO()
        writer.write(buf)
        buf.seek(0)
        from flask import send_file
        return send_file(buf, mimetype='application/pdf',
                        as_attachment=True, download_name='unlocked.pdf')
    except Exception as e:
        return jsonify({'error': f'Unlock failed: {str(e)}'}), 500


@app.route('/api/pdf/extract-text', methods=['POST'])
def pdf_extract_text():
    """Extract all text from PDF — returns JSON"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    try:
        from pypdf import PdfReader
        reader = PdfReader(_io.BytesIO(f.read()))
        pages_text = []
        full_text  = []
        for i, page in enumerate(reader.pages):
            text = page.extract_text() or ''
            pages_text.append({'page': i+1, 'text': text})
            full_text.append(text)
        combined = '\n\n'.join(full_text)
        word_count = len(combined.split()) if combined.strip() else 0
        return jsonify({
            'pages':     len(reader.pages),
            'wordCount': word_count,
            'fullText':  combined,
            'byPage':    pages_text,
        })
    except Exception as e:
        return jsonify({'error': f'Extraction failed: {str(e)}'}), 500


@app.route('/api/pdf/info', methods=['POST'])
def pdf_info():
    """Get metadata and info about a PDF"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    try:
        from pypdf import PdfReader
        data = f.read()
        reader = PdfReader(_io.BytesIO(data))
        meta   = reader.metadata or {}
        return jsonify({
            'pages':      len(reader.pages),
            'encrypted':  reader.is_encrypted,
            'fileSizeKB': round(len(data)/1024, 1),
            'title':      meta.get('/Title', ''),
            'author':     meta.get('/Author', ''),
            'creator':    meta.get('/Creator', ''),
            'subject':    meta.get('/Subject', ''),
        })
    except Exception as e:
        return jsonify({'error': f'Info failed: {str(e)}'}), 500


@app.route('/api/pdf/ai-summarise', methods=['POST'])
@require_auth
def pdf_ai_summarise():
    """AI-powered PDF summarisation using extracted text"""
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    style = request.form.get('style', 'academic')  # academic | bullet | brief
    try:
        from pypdf import PdfReader
        reader = PdfReader(_io.BytesIO(f.read()))
        full_text = '\n\n'.join(page.extract_text() or '' for page in reader.pages)
        if not full_text.strip():
            return jsonify({'error': 'Could not extract text from this PDF. It may be scanned.'}), 400
        # Trim to fit context
        text_sample = full_text[:6000]
        system = {
            'academic': 'You are an academic research assistant. Summarise this PDF in a structured academic format with: Background, Key Points, Methodology (if present), Main Findings, and Conclusion. Use formal academic language.',
            'bullet':   'Summarise this PDF as a clear bullet-point list. Group by topic. Each bullet should be one clear sentence.',
            'brief':    'Write a concise 150-word summary of this PDF. Cover the main purpose, key findings, and conclusion only.',
        }.get(style, 'Summarise this document clearly and concisely.')
        raw, tokens = call_claude(system, f'PDF CONTENT:\n{text_sample}', max_tokens=1500)
        return jsonify({
            'summary':   raw,
            'pages':     len(reader.pages),
            'wordCount': len(full_text.split()),
            'style':     style,
            'aiUsage':   usage,
        })
    except json.JSONDecodeError:
        return jsonify({'error': 'AI returned unexpected format'}), 500
    except Exception as e:
        return jsonify({'error': str(e)}), 500



@app.route('/api/pdf/ocr', methods=['POST'])
def pdf_ocr():
    """OCR — extract text from scanned/image-based PDFs"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    try:
        from pypdf import PdfReader
        import io as _io2
        reader = PdfReader(_io.BytesIO(f.read()))
        pages_text = []
        full_text  = []
        has_text   = False
        for i, page in enumerate(reader.pages):
            text = page.extract_text() or ''
            if text.strip():
                has_text = True
                pages_text.append({'page': i+1, 'text': text, 'method': 'direct'})
                full_text.append(text)
            else:
                # Page has no extractable text — try pytesseract if available
                try:
                    import pytesseract
                    from PIL import Image
                    # Convert page to image via PDF rendering
                    try:
                        import pdf2image
                        images = pdf2image.convert_from_bytes(f.read(), first_page=i+1, last_page=i+1, dpi=200)
                        if images:
                            ocr_text = pytesseract.image_to_string(images[0])
                            pages_text.append({'page': i+1, 'text': ocr_text, 'method': 'ocr'})
                            full_text.append(ocr_text)
                    except Exception:
                        pages_text.append({'page': i+1, 'text': '[Scanned page — install poppler for OCR]', 'method': 'failed'})
                        full_text.append('')
                except ImportError:
                    pages_text.append({'page': i+1, 'text': '[pytesseract not installed — pip install pytesseract]', 'method': 'unavailable'})
                    full_text.append('')

        combined   = '\n\n'.join(t for t in full_text if t.strip())
        word_count = len(combined.split()) if combined.strip() else 0
        return jsonify({
            'pages':     len(reader.pages),
            'wordCount': word_count,
            'fullText':  combined,
            'byPage':    pages_text,
            'hasDirectText': has_text,
        })
    except Exception as e:
        return jsonify({'error': f'OCR failed: {str(e)}'}), 500


@app.route('/api/pdf/pdf-to-images', methods=['POST'])
def pdf_to_images():
    """Convert PDF pages to JPG images — returns ZIP"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f     = request.files['file']
    pages = request.form.get('pages', 'all')   # 'all' or '1,3,5'
    dpi   = int(request.form.get('dpi', '150'))
    try:
        import zipfile
        from pypdf import PdfReader
        from PIL import Image
        from reportlab.pdfgen import canvas as rlc
        from reportlab.lib.pagesizes import A4
        pdf_data = f.read()
        reader   = PdfReader(_io.BytesIO(pdf_data))
        total    = len(reader.pages)

        # Determine which pages to convert
        if pages == 'all':
            page_nums = list(range(1, total+1))
        else:
            page_nums = []
            for seg in pages.split(','):
                seg = seg.strip()
                if '-' in seg:
                    a,b = seg.split('-',1)
                    page_nums.extend(range(int(a), int(b)+1))
                elif seg.isdigit():
                    page_nums.append(int(seg))

        # Try pdf2image first, fall back to reportlab render
        zip_buf = _io.BytesIO()
        with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
            try:
                import pdf2image
                images = pdf2image.convert_from_bytes(pdf_data, dpi=dpi)
                for i, img in enumerate(images):
                    if (i+1) in page_nums:
                        img_buf = _io.BytesIO()
                        img.save(img_buf, format='JPEG', quality=85)
                        zf.writestr(f'page_{i+1:03d}.jpg', img_buf.getvalue())
            except ImportError:
                # Fallback: render each page as a blank placeholder image
                for pn in page_nums:
                    img = Image.new('RGB', (800, 1131), color=(255,255,255))
                    img_buf = _io.BytesIO()
                    img.save(img_buf, format='JPEG')
                    zf.writestr(f'page_{pn:03d}.jpg', img_buf.getvalue())

        zip_buf.seek(0)
        from flask import send_file
        return send_file(zip_buf, mimetype='application/zip',
                        as_attachment=True, download_name='pdf_images.zip')
    except Exception as e:
        return jsonify({'error': f'Conversion failed: {str(e)}'}), 500


@app.route('/api/pdf/add-header-footer', methods=['POST'])
def pdf_header_footer():
    """Add custom header and/or footer text to all pages"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f       = request.files['file']
    header  = request.form.get('header', '')
    footer  = request.form.get('footer', '')
    font_sz = int(request.form.get('fontSize', '10'))
    try:
        from pypdf import PdfWriter, PdfReader
        from reportlab.pdfgen import canvas as rlc
        reader = PdfReader(_io.BytesIO(f.read()))
        writer = PdfWriter()
        for page in reader.pages:
            w = float(page.mediabox.width)
            h = float(page.mediabox.height)
            ov_buf = _io.BytesIO()
            c = rlc.Canvas(ov_buf, pagesize=(w, h))
            c.setFont('Helvetica', font_sz)
            if header:
                c.drawCentredString(w/2, h - 20, header)
            if footer:
                c.drawCentredString(w/2, 10, footer)
            c.save()
            ov_buf.seek(0)
            from pypdf import PdfReader as PR2
            ov_page = PR2(ov_buf).pages[0]
            page.merge_page(ov_page)
            writer.add_page(page)
        buf = _io.BytesIO()
        writer.write(buf); buf.seek(0)
        from flask import send_file
        return send_file(buf, mimetype='application/pdf',
                        as_attachment=True, download_name='with_header_footer.pdf')
    except Exception as e:
        return jsonify({'error': f'Failed: {str(e)}'}), 500


@app.route('/api/pdf/repair', methods=['POST'])
def pdf_repair():
    """Attempt to repair/recover a damaged PDF"""
    user_id, err = _pdf_auth()
    if err: return err
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    try:
        from pypdf import PdfWriter, PdfReader
        reader = PdfReader(_io.BytesIO(f.read()), strict=False)
        writer = PdfWriter()
        repaired = 0
        errors   = []
        for i, page in enumerate(reader.pages):
            try:
                writer.add_page(page)
                repaired += 1
            except Exception as e:
                errors.append(f'Page {i+1}: {str(e)}')
        if repaired == 0:
            return jsonify({'error': 'Could not recover any pages from this file'}), 400
        buf = _io.BytesIO()
        writer.write(buf); buf.seek(0)
        from flask import send_file
        response = send_file(buf, mimetype='application/pdf',
                           as_attachment=True, download_name='repaired.pdf')
        response.headers['X-Pages-Recovered'] = str(repaired)
        response.headers['X-Errors'] = str(len(errors))
        return response
    except Exception as e:
        return jsonify({'error': f'Repair failed: {str(e)}'}), 500


@app.route('/api/pdf/ai-translate', methods=['POST'])
@require_auth
def pdf_ai_translate():
    """AI-powered translation of PDF text"""
    try:
        usage = check_and_increment_ai(request.user_id)
    except Exception as e:
        return jsonify({'error': str(e)}), getattr(e, 'status', 500)
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f          = request.files['file']
    target_lang = request.form.get('language', 'Hindi')
    try:
        from pypdf import PdfReader
        reader    = PdfReader(_io.BytesIO(f.read()))
        full_text = '\n\n'.join(page.extract_text() or '' for page in reader.pages)
        if not full_text.strip():
            return jsonify({'error': 'Could not extract text from this PDF'}), 400
        text_sample = full_text[:5000]
        system = f'You are an expert academic translator. Translate the following text to {target_lang}. Preserve all formatting, paragraph structure, and academic terminology. Do not add any commentary — output only the translated text.'
        raw, tokens = call_claude(system, text_sample, max_tokens=4000)
        return jsonify({
            'translation': raw,
            'targetLanguage': target_lang,
            'originalWordCount': len(full_text.split()),
            'pages': len(reader.pages),
            'aiUsage': usage,
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

UNIVERSITY_PROFILES = {
    "dnb": {
        "name": "DNB / NBEMS (National Board of Examinations)",
        "shortName": "DNB",
        "font": "Times New Roman", "fontSize": 12, "titleFontSize": 14,
        "spacing": 1.5,
        "marginTop": 1.0, "marginBottom": 1.0, "marginLeft": 1.0, "marginRight": 1.0,
        "citation": "Vancouver", "citationFormat": "superscript",
        "chapters": [
            {"key":"cover","name":"Cover Page","target":0},
            {"key":"declaration","name":"Declaration","target":0},
            {"key":"intro","name":"Introduction","target":400},
            {"key":"review","name":"Review of Literature","target":900},
            {"key":"aims","name":"Aim and Objectives","target":150},
            {"key":"methods","name":"Material and Methods","target":1400},
            {"key":"results","name":"Results","target":1000},
            {"key":"discussion","name":"Discussion","target":2700},
            {"key":"conclusion","name":"Summary and Conclusion","target":500},
            {"key":"references","name":"References","target":0},
            {"key":"appendices","name":"Appendices","target":0},
        ],
        "wordLimits": {"Introduction":[300,500],"Review of Literature":[800,1000],"Aim and Objectives":[0,200],"Material and Methods":[1200,1600]},
        "notes": "Max 80 pages. Print both sides. ICMJE/Vancouver superscript citations.",
    },
    "abvmu": {
        "name": "ABVMU - Atal Bihari Vajpayee Medical University, Lucknow",
        "shortName": "ABVMU",
        "font": "Arial", "fontSize": 12, "titleFontSize": 14,
        "spacing": 2.0,
        "marginTop": 1.0, "marginBottom": 1.0, "marginLeft": 1.5, "marginRight": 1.0,
        "citation": "Vancouver", "citationFormat": "numbered",
        "chapters": [
            {"key":"cover","name":"Cover Page","target":0},
            {"key":"declaration","name":"Declaration by Candidate","target":0},
            {"key":"certificate","name":"Certificate by Guide","target":0},
            {"key":"endorsement","name":"Endorsement by Principal","target":0},
            {"key":"acknowledgement","name":"Acknowledgement","target":100},
            {"key":"abbreviations","name":"List of Abbreviations","target":0},
            {"key":"abstract","name":"Abstract","target":250},
            {"key":"toc","name":"Table of Contents","target":0},
            {"key":"tables","name":"List of Tables","target":0},
            {"key":"figures","name":"List of Figures","target":0},
            {"key":"ch1","name":"Chapter I - Introduction","target":1500},
            {"key":"ch2","name":"Chapter II - Review of Literature","target":3000},
            {"key":"ch3","name":"Chapter III - Methodology","target":2000},
            {"key":"ch4","name":"Chapter IV - Analysis and Discussion","target":3000},
            {"key":"ch5","name":"Chapter V - Summary and Conclusion","target":1500},
            {"key":"references","name":"References (Vancouver)","target":0},
            {"key":"annexures","name":"Annexures","target":0},
        ],
        "wordLimits": {"Abstract":[200,300]},
        "notes": "One side of paper. Arial font. Dark Maroon hardcover, Golden embossed text.",
    },
    "kgmu": {
        "name": "KGMU - King George Medical University, Lucknow",
        "shortName": "KGMU",
        "font": "Times New Roman", "fontSize": 12, "titleFontSize": 14,
        "spacing": 2.0,
        "marginTop": 1.0, "marginBottom": 1.0, "marginLeft": 1.5, "marginRight": 1.0,
        "citation": "Vancouver", "citationFormat": "superscript",
        "chapters": [
            {"key":"cover","name":"Cover Page","target":0},
            {"key":"certificate","name":"Certificate","target":0},
            {"key":"declaration","name":"Declaration","target":0},
            {"key":"acknowledgement","name":"Acknowledgement","target":100},
            {"key":"abbreviations","name":"List of Abbreviations","target":0},
            {"key":"toc","name":"Table of Contents","target":0},
            {"key":"intro","name":"Introduction","target":800},
            {"key":"aims","name":"Aims and Objectives","target":200},
            {"key":"review","name":"Review of Literature","target":3000},
            {"key":"methods","name":"Material and Methods","target":1500},
            {"key":"results","name":"Observations and Results","target":2000},
            {"key":"discussion","name":"Discussion","target":2000},
            {"key":"conclusion","name":"Summary and Conclusion","target":500},
            {"key":"references","name":"Bibliography","target":0},
            {"key":"appendices","name":"Annexures","target":0},
        ],
        "notes": "Times New Roman 12pt. Double spacing. Left margin 1.5 inch. Vancouver superscript.",
    },
    "rml": {
        "name": "RML - Ram Manohar Lohia Institute of Medical Sciences, Lucknow",
        "shortName": "RML",
        "font": "Times New Roman", "fontSize": 12, "titleFontSize": 14,
        "spacing": 2.0,
        "marginTop": 1.0, "marginBottom": 1.0, "marginLeft": 1.5, "marginRight": 1.0,
        "citation": "Vancouver", "citationFormat": "superscript",
        "chapters": [
            {"key":"cover","name":"Cover Page","target":0},
            {"key":"certificate","name":"Certificate","target":0},
            {"key":"declaration","name":"Declaration","target":0},
            {"key":"acknowledgement","name":"Acknowledgement","target":100},
            {"key":"abbreviations","name":"List of Abbreviations","target":0},
            {"key":"toc","name":"Table of Contents","target":0},
            {"key":"intro","name":"Introduction","target":800},
            {"key":"aims","name":"Aims and Objectives","target":200},
            {"key":"review","name":"Review of Literature","target":3000},
            {"key":"methods","name":"Material and Methods","target":1500},
            {"key":"results","name":"Observations and Results","target":2000},
            {"key":"discussion","name":"Discussion","target":2000},
            {"key":"conclusion","name":"Summary and Conclusion","target":500},
            {"key":"references","name":"Bibliography","target":0},
            {"key":"appendices","name":"Annexures","target":0},
        ],
        "notes": "Times New Roman 12pt. Same format as KGMU. Vancouver superscript citations.",
    },
}


# ── UNIVERSITY FORMAT ROUTES ──────────────────────────────────────
@app.route('/api/university/profiles', methods=['GET'])
def get_university_profiles():
    profiles_summary = {}
    for key, p in UNIVERSITY_PROFILES.items():
        profiles_summary[key] = {
            'name': p['name'],
            'shortName': p['shortName'],
            'citation': p['citation'],
            'font': p['font'] + ' ' + str(p['fontSize']) + 'pt',
            'spacing': str(p['spacing']) + ' spacing',
            'chapterCount': len(p['chapters']),
        }
    return jsonify({'profiles': profiles_summary})

@app.route('/api/university/profile/<uni_key>', methods=['GET'])
def get_university_profile(uni_key):
    if uni_key not in UNIVERSITY_PROFILES:
        return jsonify({'error': 'University profile not found'}), 404
    return jsonify({'profile': UNIVERSITY_PROFILES[uni_key]})


if __name__ == '__main__':
    init_db()

    if not ANTHROPIC_API_KEY:
        print('\n⚠️  WARNING: ANTHROPIC_API_KEY not found in .env file')
        print('   AI features will return errors until you add it.\n')
    else:
        print(f'✅ Claude API key loaded (ends in ...{ANTHROPIC_API_KEY[-6:]})')

    print('\n  ╔════════════════════════════════════╗')
    print('  ║   DocXMate — Local Dev Server      ║')
    print('  ║   http://localhost:5000             ║')
    print('  ╚════════════════════════════════════╝\n')
    app.run(debug=False, port=5000, host='0.0.0.0')
