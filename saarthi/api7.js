/**
 * Saarthi API - Apps Script backend
 * Transport: GET ?a=<action>&p=<json>  (Apps Script /exec returns ACAO *, verified)
 */
var VERSION = '1.0.0';
var PROPS = PropertiesService.getScriptProperties();

function doGet(e) { return handle(e && e.parameter ? e.parameter : {}); }
function doPost(e) {
  var p = {};
  try { p = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { p = {}; }
  return handle(p);
}

function handle(p) {
  var cb = p.cb || '';
  var out;
  try {
    var action = String(p.a || p.action || 'health');
    var data = {};
    if (p.p) { try { data = JSON.parse(p.p); } catch (e1) { data = {}; } }
    for (var k in p) { if (k !== 'p' && k !== 'a' && k !== 'cb' && k !== 'action') data[k] = p[k]; }
    out = route(action, data);
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
    try { logRow('', 'error', String(err && err.stack ? err.stack : err).slice(0, 500)); } catch (e2) {}
  }
  var s = JSON.stringify(out);
  if (cb) return ContentService.createTextOutput(cb + '(' + s + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}

function route(action, d) {
  switch (action) {
    case 'health': return { ok: true, version: VERSION, at: nowIso() };
    case 'signup': return signup(d);
    case 'login': return login(d);
    case 'me': return me(d);
    case 'chat': return chat(d, false);
    case 'research': return chat(d, true);
    case 'read': return readUrl(d);
    case 'browse': return browse(d);
    case 'delme': return delme(d);
    case 'gauth': return gauth(d);
    case 'mem': return memAction(d);
    case 'mail': return mailAction(d);
    case 'tts': return tts(d);
    case 'admin': return admin(d);
    case 'log': return clientLog(d);
    default: return { ok: false, error: 'unknown action: ' + action };
  }
}

/* ---------------- storage ---------------- */

function ss() {
  var id = PROPS.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var sh = SpreadsheetApp.create('Saarthi DB');
  PROPS.setProperty('SHEET_ID', sh.getId());
  return sh;
}

var HEADERS = {
  users: ['id', 'email', 'name', 'salt', 'hash', 'created', 'lastSeen', 'plan', 'status'],
  sessions: ['token', 'userId', 'created', 'expires'],
  facts: ['userId', 'text', 'created'],
  msgs: ['userId', 'role', 'text', 'ts'],
  usage: ['userId', 'day', 'count'],
  logs: ['ts', 'userId', 'kind', 'detail']
};

function sheet(name) {
  var s = ss();
  var sh = s.getSheetByName(name);
  if (!sh) {
    sh = s.insertSheet(name);
    sh.appendRow(HEADERS[name]);
    if (name === 'users') { try { s.deleteSheet(s.getSheetByName('Sheet1')); } catch (e) {} }
  }
  return sh;
}

function rows(name) {
  var sh = sheet(name);
  var v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  var head = v[0], out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0] && !v[i][1]) continue;
    var o = { _row: i + 1 };
    for (var c = 0; c < head.length; c++) o[head[c]] = v[i][c];
    out.push(o);
  }
  return out;
}

function appendRow(name, obj) {
  var sh = sheet(name);
  var head = HEADERS[name];
  var arr = [];
  for (var i = 0; i < head.length; i++) arr.push(obj[head[i]] === undefined ? '' : obj[head[i]]);
  sh.appendRow(arr);
}

function logRow(userId, kind, detail) {
  try { appendRow('logs', { ts: nowIso(), userId: userId || '', kind: kind, detail: String(detail || '').slice(0, 900) }); } catch (e) {}
}

/* ---------------- helpers ---------------- */

function nowIso() { return new Date().toISOString(); }
function today() { return Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd'); }
function prop(k, dflt) { var v = PROPS.getProperty(k); return v === null || v === '' ? (dflt || '') : v; }
function hash(salt, pass) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pass, Utilities.Charset.UTF_8);
  return raw.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function normEmail(e) { return String(e || '').trim().toLowerCase(); }
function isOwner(email) { return normEmail(email) === normEmail(prop('OWNER_EMAIL', 'framenest.studio7@gmail.com')); }
function limitFor(user) {
  if (user && isOwner(user.email)) return 1000;
  return parseInt(prop('FREE_LIMIT', '40'), 10) || 40;
}

function userByToken(d) {
  var t = String(d.token || '');
  if (!t) return null;
  var s = rows('sessions').filter(function (x) { return x.token === t; });
  if (!s.length) return null;
  if (new Date(s[0].expires).getTime() < Date.now()) return null;
  var u = rows('users').filter(function (x) { return x.id === s[0].userId; })[0];
  return u || null;
}

function usageToday(userId) {
  var d = today();
  var r = rows('usage').filter(function (x) { return x.userId === userId && String(x.day) === d; })[0];
  return r ? Number(r.count) : 0;
}

function bumpUsage(userId) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(8000); } catch (e) {}
  try {
    var d = today();
    var sh = sheet('usage');
    var v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (v[i][0] === userId && String(v[i][1]) === d) {
        sh.getRange(i + 1, 3).setValue(Number(v[i][2]) + 1);
        return Number(v[i][2]) + 1;
      }
    }
    sh.appendRow([userId, d, 1]);
    return 1;
  } finally { try { lock.releaseLock(); } catch (e) {} }
}

/* ---------------- auth ---------------- */

function signup(d) {
  var email = normEmail(d.email);
  var pass = String(d.pass || '');
  var name = String(d.name || '').trim().slice(0, 60);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, error: 'Enter a valid email address.' };
  if (pass.length < 6) return { ok: false, error: 'Passcode must be at least 6 characters.' };
  if (rows('users').some(function (u) { return normEmail(u.email) === email; })) return { ok: false, error: 'This email already has an account. Sign in instead.' };
  var salt = Utilities.getUuid().replace(/-/g, '');
  var id = 'u' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  appendRow('users', { id: id, email: email, name: name || email.split('@')[0], salt: salt, hash: hash(salt, pass), created: nowIso(), lastSeen: nowIso(), plan: 'free', status: 'active' });
  logRow(id, 'signup', email);
  return sessionFor(id, email, name);
}

function login(d) {
  var email = normEmail(d.email);
  var pass = String(d.pass || '');
  var u = rows('users').filter(function (x) { return normEmail(x.email) === email; })[0];
  if (!u) return { ok: false, error: 'No account with this email. Create one first.' };
  if (u.status === 'blocked') return { ok: false, error: 'This account is paused. Contact the team.' };
  if (hash(u.salt, pass) !== String(u.hash)) return { ok: false, error: 'Wrong passcode.' };
  var sh = sheet('users');
  sh.getRange(u._row, HEADERS.users.indexOf('lastSeen') + 1).setValue(nowIso());
  return sessionFor(u.id, u.email, u.name);
}

function sessionFor(id, email, name) {
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  var exp = new Date(Date.now() + 90 * 24 * 3600 * 1000).toISOString();
  appendRow('sessions', { token: token, userId: id, created: nowIso(), expires: exp });
  var u = rows('users').filter(function (x) { return x.id === id; })[0] || {};
  return { ok: true, token: token, user: { id: id, email: email, name: name || u.name || '', owner: isOwner(email) } };
}

function me(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var used = usageToday(u.id);
  return {
    ok: true,
    user: { id: u.id, email: u.email, name: u.name, owner: isOwner(u.email), plan: u.plan || 'free' },
    usage: { used: used, limit: limitFor(u), day: today() },
    facts: rows('facts').filter(function (f) { return f.userId === u.id; }).map(function (f) { return { text: f.text, created: f.created }; }).slice(-40),
    caps: { model: prop('MODEL', 'openai/gpt-oss-120b'), search: true, mail: isOwner(u.email) }
  };
}

/* ---------------- model ---------------- */

function groq(messages, opts) {
  opts = opts || {};
  var key = prop('GROQ_KEY');
  if (!key) return { error: 'Server is missing its model key.' };
  var models = [opts.model || prop('MODEL', 'openai/gpt-oss-120b'), 'openai/gpt-oss-20b'];
  var last = 'model_error';
  for (var i = 0; i < models.length; i++) {
    var payload = { model: models[i], messages: messages, temperature: opts.temp === undefined ? 0.4 : opts.temp, max_tokens: opts.max || 900 };
    var res = UrlFetchApp.fetch('https://api.groq.com/openai/v1/chat/completions', {
      method: 'post', contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + key },
      payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    var body = res.getContentText();
    if (code === 200) {
      try {
        var j = JSON.parse(body);
        return { text: j.choices[0].message.content, model: models[i], usage: j.usage || null };
      } catch (e) { last = 'bad_model_response'; }
    } else {
      last = 'HTTP ' + code + ': ' + body.slice(0, 200);
      if (code === 401 || code === 403) break;
    }
  }
  return { error: last };
}

var SYSTEM = [
  'You are Saarthi, a personal AI assistant built for people in India.',
  'Rules:',
  '1. Always reply in the same language and script the user writes in (Hindi, Hinglish, English, or any other). If they mix languages, mix the same way.',
  '2. Be direct and useful. Short paragraphs, no filler, no long preambles.',
  '3. Never invent facts, prices, dates, availability, names or links. If you are not sure and it matters, say so plainly.',
  '4. If the answer needs current information from the web, reply with exactly one line: SEARCH: <search query> and nothing else. You will then receive web results and must answer using them, citing links as markdown [title](url).',
  '5. When web results are provided, prefer them over memory, and include the links you used.',
  '6. You cannot browse logged-in sites, send email, or make purchases by yourself inside this chat. Say so plainly if asked.',
  '7. Remember what the user tells you about themselves when it is useful for later.'
].join('\n');

function historyFor(userId, limit) {
  var m = rows('msgs').filter(function (x) { return x.userId === userId; });
  m.sort(function (a, b) { return String(a.ts) < String(b.ts) ? -1 : 1; });
  return m.slice(-(limit || 10)).map(function (x) { return { role: x.role === 'assistant' ? 'assistant' : 'user', content: String(x.text).slice(0, 4000) }; });
}

function saveMsg(userId, role, text) {
  appendRow('msgs', { userId: userId, role: role, text: String(text).slice(0, 4000), ts: nowIso() });
}

/* ---------------- search & read ---------------- */

function webSearch(q) {
  var UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0 Safari/537.36';
  var out = [];
  // 1) Bing
  try {
    var b = UrlFetchApp.fetch('https://www.bing.com/search?q=' + encodeURIComponent(q) + '&setlang=en&cc=IN', { headers: { 'User-Agent': UA, 'Accept-Language': 'en-IN,en;q=0.9' }, muteHttpExceptions: true, followRedirects: true });
    var h = b.getContentText();
    var re = /<h2[^>]*>\s*<a[^>]*href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/g, m;
    while ((m = re.exec(h)) && out.length < 6) {
      var u = fixBing(m[1]);
      if (!/^https?:/i.test(u) || /bing\.com|microsoft\.com\/en-us|go\.microsoft/i.test(u)) continue;
      var t = stripTags(m[2]).slice(0, 150);
      if (!t) continue;
      if (out.some(function (x) { return x.url === u; })) continue;
      out.push({ title: t, url: u, snippet: '' });
    }
  } catch (e) {}
  // 2) Mojeek
  if (!out.length) {
    try {
      var mo = UrlFetchApp.fetch('https://www.mojeek.com/search?q=' + encodeURIComponent(q), { headers: { 'User-Agent': UA }, muteHttpExceptions: true });
      var mh = mo.getContentText();
      var re2 = /<a class="ob"[^>]*href="([^"]+)"[^>]*>([\s\S]*?)<\/a>[\s\S]*?<p class="s">([\s\S]*?)<\/p>/g, m2;
      while ((m2 = re2.exec(mh)) && out.length < 5) {
        out.push({ title: stripTags(m2[2]).slice(0, 160), url: m2[1], snippet: stripTags(m2[3]).slice(0, 280) });
      }
    } catch (e) {}
  }
  // 3) DuckDuckGo html + lite
  if (!out.length) {
    try {
      var d = UrlFetchApp.fetch('https://html.duckduckgo.com/html/?q=' + encodeURIComponent(q), { headers: { 'User-Agent': UA }, muteHttpExceptions: true, followRedirects: true });
      var dh = d.getContentText();
      var re3 = /<a[^>]+class="result__a"[^>]+href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/g, m3;
      while ((m3 = re3.exec(dh)) && out.length < 5) {
        var l = decodeDdg(m3[1]);
        if (!l || l.indexOf('http') !== 0) continue;
        out.push({ title: stripTags(m3[2]).slice(0, 160), url: l, snippet: '' });
      }
      var re4 = /<a[^>]+class="result__snippet"[^>]*>([\s\S]*?)<\/a>/g, i4 = 0, s4;
      while ((s4 = re4.exec(dh)) && i4 < out.length) { out[i4].snippet = stripTags(s4[1]).slice(0, 280); i4++; }
    } catch (e) {}
  }
  return out;
}

function fixBing(u) {
  try {
    var clean = String(u).replace(/&amp;/g, '&');
    var m = clean.match(/[?&]u=a1([^&"]+)/);
    if (m) {
      var pad = m[1] + '==='.slice(0, (4 - m[1].length % 4) % 4);
      var b = Utilities.newBlob(Utilities.base64DecodeWebSafe(pad)).getDataAsString();
      if (/^https?:/i.test(b)) return b;
    }
  } catch (e) {}
  return u;
}

function decodeDdg(u) {
  u = String(u || '');
  var m = u.match(/[?&]uddg=([^&]+)/);
  if (m) { try { return decodeURIComponent(m[1]); } catch (e) {} }
  if (u.indexOf('//duckduckgo.com') === 0) return '';
  return u;
}

function stripTags(h) {
  return String(h || '').replace(/<script[\s\S]*?<\/script>/gi, ' ').replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/\s+/g, ' ').trim();
}

function readUrl(d) {
  var u = String(d.url || '');
  if (!/^https?:\/\//i.test(u)) return { ok: false, error: 'Give a full link starting with http.' };
  var res = UrlFetchApp.fetch(u, {
    headers: { 'User-Agent': 'Mozilla/5.0 (Linux; Android 13) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Mobile Safari/537.36' },
    muteHttpExceptions: true, followRedirects: true
  });
  var code = res.getResponseCode();
  var html = res.getContentText();
  var title = (html.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [, ''])[1];
  var text = stripTags(html);
  return { ok: true, status: code, url: u, title: stripTags(title).slice(0, 160), text: text.slice(0, 6000), length: text.length };
}

/* ---------------- chat ---------------- */

function chat(d, forceSearch) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var text = String(d.text || '').trim();
  if (!text) return { ok: false, error: 'Empty message.' };
  if (text.length > 4000) text = text.slice(0, 4000);
  var used = usageToday(u.id), lim = limitFor(u);
  if (used >= lim) return { ok: false, error: 'limit', usage: { used: used, limit: lim } };

  var facts = rows('facts').filter(function (f) { return f.userId === u.id; }).map(function (f) { return '- ' + f.text; }).slice(-30);
  var sys = SYSTEM + (facts.length ? '\n\nWhat you know about this user:\n' + facts.join('\n') : '');
  var messages = [{ role: 'system', content: sys }].concat(historyFor(u.id, 10)).concat([{ role: 'user', content: text }]);

  var sources = [];
  var first = groq(messages, { max: 900 });
  if (first.error) return { ok: false, error: first.error };

  var reply = String(first.text || '').trim();
  var searchMatch = reply.match(/^SEARCH:\s*(.+)$/im);
  if (forceSearch || searchMatch) {
    var q = forceSearch ? text : searchMatch[1].trim();
    var results = [];
    try { results = webSearch(q); } catch (e) { results = []; }
    var ctx = [];
    for (var i = 0; i < Math.min(2, results.length); i++) {
      var r = results[i];
      var page = '';
      try { page = readUrl({ url: r.url }).text.slice(0, 1200); } catch (e) {}
      ctx.push('[' + (i + 1) + '] ' + r.title + '\n' + r.url + '\n' + (r.snippet || '') + '\n' + page);
      sources.push({ title: r.title, url: r.url });
    }
    if (ctx.length) {
      messages.push({ role: 'assistant', content: 'SEARCH: ' + q });
      messages.push({
        role: 'user',
        content: 'Web results for "' + q + '":\n\n' + ctx.join('\n\n---\n\n') +
          '\n\nAnswer my previous question now, in my language. Use these results, cite the links you used as markdown links, and say clearly if the results do not answer it.'
      });
      var second = groq(messages, { max: 1100 });
      if (!second.error) reply = String(second.text || '').trim();
    } else if (forceSearch) {
      reply = 'I could not reach any search results just now. Try again in a minute, or give me the link directly.';
    }
  }

  saveMsg(u.id, 'user', text);
  saveMsg(u.id, 'assistant', reply);
  var used2 = bumpUsage(u.id);
  return { ok: true, reply: reply, sources: sources, usage: { used: used2, limit: lim }, model: first.model };
}


/* ---------------- browse (read-only multi-page) ---------------- */

function extractLinks(html, base) {
  var out = [], re = /<a[^>]+href="([^"#]+)"[^>]*>([\s\S]*?)<\/a>/g, m;
  while ((m = re.exec(html)) && out.length < 60) {
    var u = m[1];
    if (!/^https?:/i.test(u)) continue;
    if (/\.(png|jpe?g|gif|svg|css|js|ico|woff2?)(\?|$)/i.test(u)) continue;
    var t = stripTags(m[2]).slice(0, 90);
    if (t.length < 3) continue;
    if (out.some(function (x) { return x.url === u; })) continue;
    out.push({ title: t, url: u });
  }
  return out.slice(0, 8);
}

function browse(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var goal = String(d.goal || '').trim();
  if (!goal) return { ok: false, error: 'Tell me what to find.' };
  var used = usageToday(u.id), lim = limitFor(u);
  if (used >= lim) return { ok: false, error: 'limit', usage: { used: used, limit: lim } };

  var steps = [], sources = [], seen = {};
  var url = String(d.url || '').trim();
  var answer = '';

  if (!url) {
    var results = [];
    try { results = webSearch(goal); } catch (e) {}
    steps.push({ step: 0, kind: 'search', label: 'Searched: ' + goal, results: results.slice(0, 4).map(function (r) { return { title: r.title, url: r.url }; }) });
    if (results.length) url = results[0].url;
  }

  for (var i = 0; i < 3 && url; i++) {
    if (seen[url]) break;
    seen[url] = 1;
    var page;
    try { page = readUrl({ url: url }); } catch (e) { page = { ok: false }; }
    if (!page.ok) { steps.push({ step: i + 1, kind: 'error', label: 'Could not open ' + url }); break; }
    steps.push({ step: i + 1, kind: 'open', label: 'Opened ' + page.title, url: url });
    sources.push({ title: page.title || url, url: url });
    var html = '';
    try {
      html = UrlFetchApp.fetch(url, { headers: { 'User-Agent': 'Mozilla/5.0 (Linux; Android 13) Chrome/120 Mobile Safari/537.36' }, muteHttpExceptions: true, followRedirects: true }).getContentText();
    } catch (e) {}
    var links = extractLinks(html, url);

    var prompt = 'Goal: ' + goal + '\n\nPage: ' + url + '\nTitle: ' + page.title +
      '\n\nText:\n' + page.text.slice(0, 3500) +
      '\n\nLinks:\n' + links.map(function (l, n) { return '[' + (n + 1) + '] ' + l.title + ' — ' + l.url; }).join('\n') +
      '\n\nDecide the single next step. Reply with exactly one line:\n' +
      'OPEN <number>   to open one of the links above\n' +
      'ANSWER          if this page already answers the goal\n' +
      'STOP            if nothing here helps';

    var dec = groq([{ role: 'system', content: 'You are a careful read-only web browsing agent. You never guess. Reply with one line only.' }, { role: 'user', content: prompt }], { max: 40, temp: 0.1 });
    var dline = String(dec.text || '').trim().toUpperCase();
    var openM = dline.match(/OPEN\s*(\d+)/);
    if (/ANSWER/.test(dline) || i === 2 || !openM) {
      var ans = groq([
        { role: 'system', content: SYSTEM },
        { role: 'user', content: 'Goal: ' + goal + '\n\nI read these pages:\n' + sources.map(function (s, n) { return '[' + (n + 1) + '] ' + s.title + ' ' + s.url; }).join('\n') + '\n\nLast page text:\n' + page.text.slice(0, 4000) + '\n\nAnswer the goal in the user\'s language, using only what these pages say, with markdown links.' }
      ], { max: 900 });
      answer = ans.text || 'I could not find a clear answer on these pages.';
      steps.push({ step: i + 1, kind: 'answer', label: 'Answered from ' + (page.title || url) });
      break;
    }
    var n = parseInt(openM[1], 10);
    var next = links[n - 1];
    if (!next) break;
    steps.push({ step: i + 1, kind: 'follow', label: 'Followed: ' + next.title, url: next.url });
    url = next.url;
  }

  if (!answer) answer = 'I opened the pages but did not find a clear answer. Try a more specific question.';
  saveMsg(u.id, 'user', '[browse] ' + goal);
  saveMsg(u.id, 'assistant', answer);
  var used2 = bumpUsage(u.id);
  return { ok: true, answer: answer, steps: steps, sources: sources, usage: { used: used2, limit: lim } };
}

function gauth(d) {
  var t = String(d.idToken || '');
  if (!t) return { ok: false, error: 'missing_token' };
  var want = prop('GOOGLE_CLIENT_ID');
  var res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(t), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return { ok: false, error: 'google_verify_failed' };
  var j;
  try { j = JSON.parse(res.getContentText()); } catch (e) { return { ok: false, error: 'google_bad_response' }; }
  if (want && String(j.aud) !== want) return { ok: false, error: 'wrong_audience' };
  if (String(j.email_verified) !== 'true') return { ok: false, error: 'email_not_verified' };
  var email = normEmail(j.email);
  if (!email) return { ok: false, error: 'no_email' };
  var u = rows('users').filter(function (x) { return normEmail(x.email) === email; })[0];
  if (!u) {
    var salt = Utilities.getUuid().replace(/-/g, '');
    var id = 'u' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    appendRow('users', { id: id, email: email, name: String(j.name || '').slice(0, 60) || email.split('@')[0], salt: salt, hash: hash(salt, Utilities.getUuid()), created: nowIso(), lastSeen: nowIso(), plan: 'free', status: 'active' });
    logRow(id, 'signup_google', email);
    return sessionFor(id, email, String(j.name || ''));
  }
  logRow(u.id, 'login_google', email);
  return sessionFor(u.id, u.email, u.name);
}

function delme(d) {
  var email = normEmail(d.email), pass = String(d.pass || '');
  var u = rows('users').filter(function (x) { return normEmail(x.email) === email; })[0];
  if (!u) return { ok: true, deleted: false };
  if (hash(u.salt, pass) !== String(u.hash)) return { ok: false, error: 'wrong passcode' };
  var sh = sheet('users'), v = sh.getDataRange().getValues();
  for (var i = v.length - 1; i >= 1; i--) if (v[i][0] === u.id) sh.deleteRow(i + 1);
  var ss2 = sheet('sessions'), v2 = ss2.getDataRange().getValues();
  for (var j = v2.length - 1; j >= 1; j--) if (v2[j][1] === u.id) ss2.deleteRow(j + 1);
  return { ok: true, deleted: true };
}

/* ---------------- memory ---------------- */

function memAction(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var op = String(d.op || 'list');
  if (op === 'add') {
    var t = String(d.text || '').trim().slice(0, 300);
    if (!t) return { ok: false, error: 'Nothing to save.' };
    appendRow('facts', { userId: u.id, text: t, created: nowIso() });
  } else if (op === 'del') {
    var t2 = String(d.text || '');
    var sh = sheet('facts'), v = sh.getDataRange().getValues();
    for (var i = v.length - 1; i >= 1; i--) {
      if (v[i][0] === u.id && String(v[i][1]) === t2) sh.deleteRow(i + 1);
    }
  } else if (op === 'clear') {
    var sh2 = sheet('msgs'), v2 = sh2.getDataRange().getValues();
    for (var j = v2.length - 1; j >= 1; j--) if (v2[j][0] === u.id) sh2.deleteRow(j + 1);
  }
  return {
    ok: true,
    facts: rows('facts').filter(function (f) { return f.userId === u.id; }).map(function (f) { return { text: f.text, created: f.created }; })
  };
}

/* ---------------- mail (owner only) ---------------- */

function mailAction(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  if (!isOwner(u.email)) return { ok: false, error: 'not_connected', detail: 'Email connection is available on the owner account only for now.' };
  var op = String(d.op || 'list');
  if (op === 'list') {
    var threads = GmailApp.search('in:inbox newer_than:7d', 0, 12);
    var out = [];
    for (var i = 0; i < threads.length; i++) {
      var msgs = threads[i].getMessages();
      var last = msgs[msgs.length - 1];
      out.push({
        id: threads[i].getId(),
        subject: last.getSubject(),
        from: last.getFrom(),
        date: last.getDate().toISOString(),
        snippet: String(last.getPlainBody() || '').replace(/\s+/g, ' ').slice(0, 160),
        unread: threads[i].isUnread()
      });
    }
    return { ok: true, messages: out, unread: GmailApp.getInboxUnreadCount() };
  }
  if (op === 'read') {
    var th = GmailApp.getThreadById(String(d.id || ''));
    if (!th) return { ok: false, error: 'Message not found.' };
    var m = th.getMessages();
    var lastM = m[m.length - 1];
    return { ok: true, subject: lastM.getSubject(), from: lastM.getFrom(), date: lastM.getDate().toISOString(), body: String(lastM.getPlainBody() || '').slice(0, 8000) };
  }
  if (op === 'send') {
    var to = String(d.to || '').trim(), subject = String(d.subject || '').slice(0, 200), body = String(d.body || '');
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to)) return { ok: false, error: 'Enter a valid recipient email.' };
    if (!body.trim()) return { ok: false, error: 'Write the message first.' };
    GmailApp.sendEmail(to, subject || '(no subject)', body);
    logRow(u.id, 'mail_send', to + ' | ' + subject);
    return { ok: true, sent: true, to: to };
  }
  return { ok: false, error: 'unknown mail op' };
}

/* ---------------- voice ---------------- */

function tts(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var text = String(d.text || '').slice(0, 400);
  var lang = String(d.lang || 'hi');
  if (!text) return { ok: false, error: 'Empty text.' };
  var url = 'https://translate.google.com/translate_tts?ie=UTF-8&client=tw-ob&tl=' + encodeURIComponent(lang) + '&q=' + encodeURIComponent(text);
  var res = UrlFetchApp.fetch(url, {
    headers: { 'User-Agent': 'Mozilla/5.0 (Linux; Android 13) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Mobile Safari/537.36', Referer: 'https://translate.google.com/' },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) return { ok: false, error: 'tts_http_' + res.getResponseCode() };
  var bytes = res.getBlob().getBytes();
  if (!bytes || bytes.length < 500) return { ok: false, error: 'tts_empty' };
  return { ok: true, lang: lang, mime: 'audio/mpeg', audio: Utilities.base64Encode(bytes) };
}

/* ---------------- admin ---------------- */

function admin(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  if (!isOwner(u.email)) return { ok: false, error: 'not_owner' };
  var users = rows('users').map(function (x) {
    return { id: x.id, email: x.email, name: x.name, created: x.created, lastSeen: x.lastSeen, plan: x.plan, used: usageToday(x.id), limit: limitFor(x) };
  });
  var logs = rows('logs').slice(-40).map(function (l) { return { ts: l.ts, kind: l.kind, detail: l.detail, userId: l.userId }; }).reverse();
  var totalToday = 0;
  users.forEach(function (x) { totalToday += x.used; });
  return { ok: true, users: users, logs: logs, totals: { users: users.length, messagesToday: totalToday, day: today() } };
}

function clientLog(d) {
  var u = userByToken(d);
  logRow(u ? u.id : '', String(d.kind || 'client'), String(d.detail || ''));
  return { ok: true };
}

/* ---------------- setup helpers ---------------- */

function setup() {
  PROPS.setProperty('OWNER_EMAIL', prop('OWNER_EMAIL', 'framenest.studio7@gmail.com'));
  PROPS.setProperty('FREE_LIMIT', prop('FREE_LIMIT', '40'));
  PROPS.setProperty('MODEL', prop('MODEL', 'openai/gpt-oss-120b'));
  sheet('users'); sheet('sessions'); sheet('facts'); sheet('msgs'); sheet('usage'); sheet('logs');
  return 'setup done, sheet: ' + ss().getId();
}

function setKey(k) { PROPS.setProperty('GROQ_KEY', String(k || '')); return 'key len ' + String(k || '').length; }

function testAll() {
  var out = {};
  try { out.search = webSearch('india news today').slice(0, 2); } catch (e) { out.search = 'ERR ' + e.message; }
  try { out.model = groq([{ role: 'user', content: 'say hi in one word' }], { max: 20 }); } catch (e) { out.model = 'ERR ' + e.message; }
  try { var t = tts({ token: 'x', text: 'test' }); out.tts = t.ok ? 'ok ' + t.audio.length : t.error; } catch (e) { out.tts = 'ERR ' + e.message; }
  return JSON.stringify(out);
}
