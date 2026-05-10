/**
 * DocXMate — Frontend API Client
 * Talks to http://localhost:5000 (or your deployed URL)
 * Include in every HTML page: <script src="/assets/api.js"></script>
 */
const DocXMate = (() => {
  const API = 'http://localhost:5000';

  // ── TOKEN ──────────────────────────────────
  const token = {
    get:    ()  => localStorage.getItem('dx_token'),
    set:    (t) => localStorage.setItem('dx_token', t),
    clear:  ()  => localStorage.removeItem('dx_token'),
    exists: ()  => !!localStorage.getItem('dx_token'),
  };

  // ── HTTP ───────────────────────────────────
  async function req(method, path, body = null, auth = true) {
    const headers = {'Content-Type': 'application/json'};
    if (auth && token.exists()) headers['Authorization'] = `Bearer ${token.get()}`;
    const res = await fetch(`${API}${path}`, {
      method, headers,
      body: body ? JSON.stringify(body) : undefined,
    });
    const data = await res.json().catch(() => ({}));
    if (res.status === 401 && auth) {
      token.clear();
      alert('Your session has expired. Please sign in again.');
      window.location.href = '/auth';
      return;
    }
    if (!res.ok) {
      const err = new Error(data.error || 'Something went wrong');
      err.status = res.status; err.data = data;
      throw err;
    }
    return data;
  }

  const get  = p      => req('GET',    p);
  const post = (p, b) => req('POST',   p, b);
  const put  = (p, b) => req('PUT',    p, b);
  const del  = p      => req('DELETE', p);

  // ── AUTH ───────────────────────────────────
  const auth = {
    async signup(d) {
      const data = await req('POST', '/api/auth/signup', d, false);
      token.set(data.token);
      return data.user;
    },
    async login(email, password) {
      const data = await req('POST', '/api/auth/login', {email, password}, false);
      token.set(data.token);
      return data.user;
    },
    me:        ()  => get('/api/auth/me'),
    logout:    ()  => { token.clear(); window.location.href = '/auth'; },
    isLoggedIn: () => token.exists(),
  };

  // ── DOCUMENTS ──────────────────────────────
  const documents = {
    list:   ()         => get('/api/documents'),
    get:    id         => get(`/api/documents/${id}`),
    create: body       => post('/api/documents', body),
    update: (id, body) => put(`/api/documents/${id}`, body),
    delete: id         => del(`/api/documents/${id}`),
    stats:  id         => get(`/api/documents/${id}/stats`),
    autosave: (() => {
      let t = null;
      return (id, content) => {
        clearTimeout(t);
        t = setTimeout(() => {
          put(`/api/documents/${id}`, {content}).catch(e => console.warn('Autosave failed', e));
        }, 1500);
      };
    })(),
  };

  // ── AI ─────────────────────────────────────
  const ai = {
    paraphrase:     (text, mode)      => post('/api/ai/paraphrase', {text, mode}),
    citation:       (query, type, fmt) => post('/api/ai/citation',   {query, type, format: fmt}),
    plagiarism:     text              => post('/api/ai/plagiarism',  {text}),
    writing:        (text, mode)      => post('/api/ai/writing',     {text, mode}),
    editorAction:   (text, action)    => post('/api/ai/editor',      {text, action}),
    kickstarter:    body              => post('/api/ai/kickstarter',  body),
    outline:        (topic, field, type, notes) => post('/api/ai/outline', {topic, field, type, notes}),
    pipeline:       (text, steps, uni) => post('/api/ai/pipeline',   {text, steps, university: uni}),
    bulkReferences:  (references, format)  => post('/api/ai/bulk-references',   {references, format}),
    plagiarismRewrite: (text, mode)        => post('/api/ai/plagiarism-rewrite', {text, mode}),
    studio: (text, refs, font, size, refStyle, citeFormat) => post('/api/ai/studio', {text, refs, font, size, refStyle, citeFormat}),
  };

  // ── CITATIONS ──────────────────────────────
  const citations = {
    list:         docId => get(`/api/citations${docId ? '?documentId='+docId : ''}`),
    save:         body  => post('/api/citations', body),
    delete:       id    => del(`/api/citations/${id}`),
    bibliography: docId => get(`/api/citations/bibliography/${docId}`),
  };

  // ── EXPORT ─────────────────────────────────
  const exportDoc = {
    async docx(docId, university = 'apa7') {
      const res = await fetch(`${API}/api/export/docx/${docId}`, {
        method: 'POST',
        headers: {'Authorization': `Bearer ${token.get()}`, 'Content-Type': 'application/json'},
        body: JSON.stringify({university}),
      });
      if (!res.ok) throw new Error('Export failed');
      const blob = await res.blob();
      const url  = URL.createObjectURL(blob);
      const a    = document.createElement('a');
      a.href = url; a.download = 'thesis.docx'; a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    },
    async pdf(docId, university = 'apa7') {
      const res = await fetch(`${API}/api/export/pdf/${docId}`, {
        method: 'POST',
        headers: {'Authorization': `Bearer ${token.get()}`, 'Content-Type': 'application/json'},
        body: JSON.stringify({university}),
      });
      const html = await res.text();
      const win  = window.open('', '_blank');
      win.document.write(html);
      win.document.close();
      setTimeout(() => win.print(), 800);
    },
  };

  // ── HEALTH ─────────────────────────────────
  const health = () => fetch(`${API}/health`).then(r => r.json());

  // ── INIT ───────────────────────────────────
  function init({requireAuth = false, redirectIfAuth = false} = {}) {
    if (requireAuth && !token.exists()) { window.location.href = '/auth'; return false; }
    if (redirectIfAuth && token.exists()) { window.location.href = '/dashboard'; return false; }
    return true;
  }

  // ── UTILS ──────────────────────────────────
  const utils = {
    wordCount: str => str ? str.trim().split(/\s+/).filter(Boolean).length : 0,
    stripHtml: str => str ? str.replace(/<[^>]+>/g, '') : '',
    timeAgo: dateStr => {
      const diff = Date.now() - new Date(dateStr).getTime();
      const mins = Math.floor(diff/60000);
      if (mins < 1)   return 'just now';
      if (mins < 60)  return `${mins}m ago`;
      const hrs = Math.floor(mins/60);
      if (hrs < 24)   return `${hrs}h ago`;
      return `${Math.floor(hrs/24)}d ago`;
    },
    showToast: (msg, type = 'info') => {
      const el = document.createElement('div');
      el.style.cssText = `position:fixed;bottom:20px;right:20px;padding:10px 16px;border-radius:8px;font-size:13px;font-weight:500;z-index:9999;transition:opacity .3s;background:${type==='error'?'#b03030':type==='success'?'#1a9470':'#4a3fa8'};color:white;`;
      el.textContent = msg;
      document.body.appendChild(el);
      setTimeout(() => { el.style.opacity = '0'; setTimeout(() => el.remove(), 300); }, 3000);
    },
  };

  return {auth, documents, ai, citations, export: exportDoc, health, init, token, utils};
})();
