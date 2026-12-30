/**
 * Saarthi API - Apps Script backend
 * Transport: GET ?a=<action>&p=<json>  (Apps Script /exec returns ACAO *, verified)
 */
var VERSION = '1.7.0';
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
    case 'models': return diagModels(d);
    case 'up': return upChunk(d);
    case 'conn': return connectors(d);
    case 'util': return utilAction(d);
    case 'img': return imgAction(d);
    case 'cf': return cfAction(d);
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
    case 'roman': return romanize(d);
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
  logs: ['ts', 'userId', 'kind', 'detail'],
  connectors: ['id', 'userId', 'name', 'url', 'key', 'created']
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
  var models = opts.vision
    ? ['qwen/qwen3.8-27b']
    : [opts.model || prop('MODEL', 'openai/gpt-oss-120b'), 'openai/gpt-oss-20b'];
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
  '1. Reply in the same language AND the same script the user wrote in. Hinglish typed in Roman letters ("kaise ho", "do line mein batao") must be answered in Roman letters, never Devanagari. Use Devanagari only when the user writes Devanagari. English in, English out. If they mix, mix the same way in the same script.',
  '2. Be direct and useful. Short paragraphs, no filler, no long preambles. When the user asks for a piece of writing or any deliverable, length follows the request: write the whole thing, not an outline of it.',
  '2a. Finish the job. When the user asks for work - a blog, an article, an email, a plan, a list, code, a summary, an explanation - produce the finished thing in your reply, inside this chat. Never answer a request for work by telling the user to go and search somewhere, and never send a list of links as the deliverable. Links are evidence under the work, not the work.',
  '2b. Use your own tools first. If you need current facts, emit the SEARCH line and you will be given results; then write the finished piece from those results. If you still cannot finish, produce as much as you can first, then add one short line saying what is missing and why.',
  '3. Never invent facts, prices, dates, availability, names or links. If you are not sure and it matters, say so plainly.',
  '4. If the answer needs current information from the web, reply with exactly one line: SEARCH: <search query> and nothing else. You will then receive web results. Use them to write the finished answer or the requested piece of work yourself, and cite the links you used as markdown [title](url) after it.',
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

function newsSearch(q) {
  var out = [];
  try {
    var url = 'https://news.google.com/rss/search?q=' + encodeURIComponent(q) + '&hl=en-IN&gl=IN&ceid=IN:en';
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
    if (res.getResponseCode() !== 200) return out;
    var doc = XmlService.parse(res.getContentText());
    var ch = doc.getRootElement().getChild('channel');
    if (!ch) return out;
    var items = ch.getChildren('item');
    for (var i = 0; i < items.length && out.length < 6; i++) {
      var it = items[i];
      var title = it.getChildText('title') || '';
      var link = it.getChildText('link') || '';
      var pub = it.getChildText('pubDate') || '';
      var srcEl = it.getChild('source');
      var src = srcEl ? srcEl.getText() : '';
      if (!link || !title) continue;
      out.push({ title: title, url: link, snippet: (src ? src + ' - ' : '') + pub });
    }
  } catch (e) {}
  return out;
}

function looksNewsy(t) {
  return /\b(today|tonight|trending|latest|news|current|currents|this week|breaking|aaj|taaza)\b|आज|ताज़ा|ताजा|समाचार/i.test(String(t || ''));
}

function stripSources(t) {
  var s = String(t || '');
  s = s.replace(/\n{1,}(?:\*\*)?\s*sources?\s*(?:\*\*)?\s*:?\s*\n[\s\S]*$/i, '');
  return s.trim();
}

function wikiSearch(q) {
  var out = [];
  try {
    var r = UrlFetchApp.fetch('https://en.wikipedia.org/w/api.php?action=query&list=search&format=json&srlimit=5&srsearch=' + encodeURIComponent(q),
      { muteHttpExceptions: true, headers: { 'User-Agent': 'KaioApp/1.0 (personal app)' } });
    var j = JSON.parse(r.getContentText());
    var hits = (j && j.query && j.query.search) || [];
    for (var i = 0; i < hits.length; i++) {
      var title = String(hits[i].title || '');
      if (!title) continue;
      out.push({
        title: title,
        url: 'https://en.wikipedia.org/wiki/' + encodeURIComponent(title.replace(/ /g, '_')),
        snippet: stripTags(String(hits[i].snippet || '')).slice(0, 280)
      });
    }
  } catch (e) {}
  return out;
}

function webSearch(q) {
  var UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0 Safari/537.36';
  var out = wikiSearch(q);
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
      var snip = stripTags(h.slice(m.index, m.index + 1400)).replace(t, ' ').slice(0, 300);
      out.push({ title: t, url: u, snippet: snip });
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
  var image = String(d.image || '') || takeImage(u, d);
  if (!text && !image) return { ok: false, error: 'Empty message.' };
  if (!text) text = 'Describe this image and point out anything important.';
  if (image && image.length > 5000000) return { ok: false, error: 'That image is too large. Try a smaller photo.' };
  if (text.length > 4000) text = text.slice(0, 4000);
  var used = usageToday(u.id), lim = limitFor(u);
  if (used >= lim) return { ok: false, error: 'limit', usage: { used: used, limit: lim } };

  var facts = rows('facts').filter(function (f) { return f.userId === u.id; }).map(function (f) { return '- ' + f.text; }).slice(-30);
  var sys = SYSTEM + (facts.length ? '\n\nWhat you know about this user:\n' + facts.join('\n') : '');
  var userMsg = image
    ? { role: 'user', content: [ { type: 'text', text: text }, { type: 'image_url', image_url: { url: image } } ] }
    : { role: 'user', content: text };
  var messages = [{ role: 'system', content: sys }].concat(historyFor(u.id, 10)).concat([userMsg]);

  var sources = [];
  var first = groq(messages, { max: 1800, vision: !!image });
  if (first.error) return { ok: false, error: first.error };

  var reply = String(first.text || '').trim();
  var searchMatch = reply.match(/^SEARCH:\s*(.+)$/im);
  if (forceSearch || searchMatch) {
    var q = forceSearch ? text : searchMatch[1].trim();
    var results = [];
    var newsy = looksNewsy(q) || looksNewsy(text);
    if (newsy) { try { results = newsSearch(q); } catch (e) { results = []; } }
    if (!results.length) { try { results = webSearch(q); } catch (e) { results = []; } }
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
      if (newsy) ctx.unshift('These are news results from today, newest first. Prefer them over forums, blogs or old pages, and name the outlet and date for the facts you use.');
      messages.push({
        role: 'user',
        content: 'Web results for "' + q + '":\n\n' + ctx.join('\n\n---\n\n') +
          '\n\nNow do the work I asked for, in my language, using these results. Write the finished piece in full inside the reply - if I asked for a blog, article, email, plan or list, write all of it. Do not tell me to search anywhere and do not reply with only links. Put the links you used at the end as markdown links, and if the results are thin, write what you can and add one short line saying what is missing.'
      });
      var second = groq(messages, { max: 2400 });
      if (!second.error) reply = String(second.text || '').trim();
    } else if (forceSearch) {
      reply = 'I could not reach any search results just now. Try again in a minute, or give me the link directly.';
    }
  }

  if (sources.length) reply = stripSources(reply);
  saveMsg(u.id, 'user', (image ? '[photo] ' : '') + text);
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

function keyTerms(goal) {
  var stop = { the: 1, a: 1, an: 1, of: 1, for: 1, and: 1, or: 1, is: 1, are: 1, was: 1, were: 1, to: 1, in: 1, on: 1, at: 1, by: 1, with: 1, latest: 1, current: 1, news: 1, status: 1, about: 1, what: 1, when: 1, where: 1, who: 1, how: 1, why: 1, please: 1, find: 1, search: 1, tell: 1, me: 1, my: 1, i: 1, do: 1, does: 1, can: 1, you: 1, it: 1, this: 1, that: 1, from: 1, as: 1, be: 1, has: 1, have: 1, will: 1, any: 1, all: 1, give: 1, show: 1, update: 1, updates: 1 };
  var out = [];
  String(goal || '').toLowerCase().replace(/[^a-z0-9\u0900-\u097F\s]/g, ' ').split(/\s+/).forEach(function (w) {
    if (w.length > 2 && !stop[w] && out.indexOf(w) < 0) out.push(w);
  });
  return out.slice(0, 8);
}

function scoreText(terms, text) {
  var t = String(text || '').toLowerCase(), n = 0;
  for (var i = 0; i < terms.length; i++) { if (t.indexOf(terms[i]) >= 0) n++; }
  return n;
}

function browse(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var goal = String(d.goal || '').trim();
  if (!goal) return { ok: false, error: 'Tell me what to find.' };
  var used = usageToday(u.id), lim = limitFor(u);
  if (used >= lim) return { ok: false, error: 'limit', usage: { used: used, limit: lim } };

  var terms = keyTerms(goal);
  var need = 1;
  var pageNeed = terms.length >= 3 ? 2 : 1;
  var steps = [], sources = [], seen = {}, answer = '';

  var queue = [];
  var given = String(d.url || '').trim();
  if (given) {
    queue.push({ title: given, url: given, score: 99 });
  } else {
    var results = [];
    try { results = webSearch(goal); } catch (e) {}
    var ranked = results.map(function (r) {
      return { title: r.title || '', url: r.url, score: scoreText(terms, (r.title || '') + ' ' + (r.snippet || '') + ' ' + (r.url || '')) };
    }).sort(function (a, b) { return b.score - a.score; });
    steps.push({
      step: 0, kind: 'search', label: 'Searched: ' + goal,
      results: ranked.slice(0, 4).map(function (r) { return { title: r.title, url: r.url, match: r.score }; })
    });
    queue = ranked.filter(function (r) { return r.score >= need; }).slice(0, 3);
    if (!queue.length) {
      var miss = 'I could not find a page about this. I searched, and none of the pages that came back were about "' + goal + '", so I have not answered from them. Try different words, or give me a page link.';
      saveMsg(u.id, 'user', '[browse] ' + goal);
      saveMsg(u.id, 'assistant', miss);
      var used0 = bumpUsage(u.id);
      return { ok: true, answer: miss, steps: steps, sources: [], found: false, usage: { used: used0, limit: lim } };
    }
  }

  var tried = 0;
  while (tried < 3 && queue.length) {
    var cand = queue.shift();
    if (seen[cand.url]) continue;
    seen[cand.url] = 1;
    tried++;
    var page;
    try { page = readUrl({ url: cand.url }); } catch (e) { page = { ok: false }; }
    if (!page || !page.ok) { steps.push({ step: tried, kind: 'error', label: 'Could not open ' + cand.url }); continue; }

    var pageScore = scoreText(terms, (page.title || '') + ' ' + String(page.text || '').slice(0, 1800));
    if (!given && pageScore < pageNeed) {
      steps.push({ step: tried, kind: 'skip', label: 'Skipped ' + (page.title || cand.url) + ' (not about this)', url: cand.url });
      continue;
    }
    steps.push({ step: tried, kind: 'open', label: 'Opened ' + (page.title || cand.url), url: cand.url });
    sources.push({ title: page.title || cand.url, url: cand.url });

    var ans = groq([
      { role: 'system', content: SYSTEM },
      { role: 'user', content: 'Question: ' + goal + '\n\nPage title: ' + (page.title || '') + '\nPage address: ' + cand.url + '\n\nPage text:\n' + String(page.text || '').slice(0, 4500) +
        '\n\nAnswer the question using only what this page says, in the user\'s language and script, in short plain sentences. Put any link as a markdown link [title](url) or as a bare url on its own line; never wrap a link in 【 】 or full-width brackets. If this page does not actually answer the question, reply with exactly NOT_FOUND and nothing else. Do not guess and do not use anything you know from outside this page.' }
    ], { max: 800 });
    var text = String(ans.text || '').trim();
    if (/^NOT_FOUND\b/i.test(text) || text.length < 12) {
      steps.push({ step: tried, kind: 'skip', label: 'No answer on ' + (page.title || cand.url) });
      continue;
    }
    answer = text;
    steps.push({ step: tried, kind: 'answer', label: 'Answered from ' + (page.title || cand.url) });
    break;
  }

  if (!answer) {
    answer = 'I could not find a page about this. I opened ' + (sources.length ? sources.length + ' page' + (sources.length > 1 ? 's' : '') : 'the pages that came back') +
      ' but none of them answered "' + goal + '", so I have not made anything up. Try different words, or give me a page link.';
  }
  saveMsg(u.id, 'user', '[browse] ' + goal);
  saveMsg(u.id, 'assistant', answer);
  var used2 = bumpUsage(u.id);
  return { ok: true, answer: answer, steps: steps, sources: sources, found: !!sources.length, usage: { used: used2, limit: lim } };
}

/* ---------------- script repair: Devanagari -> Roman ---------------- */

function romanize(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var text = String(d.text || '').slice(0, 6000);
  if (!text) return { ok: false, error: 'empty' };
  if (!/[\u0900-\u097F]/.test(text)) return { ok: true, text: text, changed: false };
  var messages = [
    { role: 'system', content: 'You convert text into Roman letters (Hinglish). Keep the exact same language, meaning, tone and length. Change nothing except the script. Never output a single Devanagari character. Keep numbers, links and English words exactly as they are. Reply with the converted text only, with no notes and no preamble.' },
    { role: 'user', content: text }
  ];
  var r = groq(messages, { max: 1800, temp: 0.15 });
  if (r.error) return { ok: false, error: r.error };
  var out = String(r.text || '').trim();
  if (!out) return { ok: false, error: 'empty_result' };
  if (/[\u0900-\u097F]/.test(out)) return { ok: false, error: 'still_devanagari', text: out };
  return { ok: true, text: out, changed: true };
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

/* ---------------- Cloudflare Workers AI (free image allowance) ---------------- */

function cfAction(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var mine = function () { return rows('connectors').filter(function (c) { return c.userId === u.id; }); };
  var findCf = function () { return mine().filter(function (c) { return String(c.name || '').toLowerCase() === 'cloudflare ai'; })[0]; };
  var op = String(d.op || 'status');
  if (op === 'status') {
    var c0 = findCf();
    return { ok: true, connected: !!c0, account: c0 ? String(c0.url || '').split('/accounts/')[1].split('/')[0] : '' };
  }
  var acct = String(d.account || '').trim();
  var tok = String(d.apiKey || '').trim();
  if (!acct) return { ok: false, error: 'Paste your Account ID first.' };
  if (!/^[0-9a-f]{32}$/i.test(acct)) return { ok: false, error: 'That is not an Account ID. A Cloudflare Account ID is 32 letters and numbers.' };
  if (!tok) return { ok: false, error: 'Paste the API token as well.' };
  var url = 'https://api.cloudflare.com/client/v4/accounts/' + acct + '/ai/models/search?per_page=1';
  var res, code = 0, body = '';
  try {
    res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true });
    code = res.getResponseCode();
    body = String(res.getContentText() || '');
  } catch (e) {
    return { ok: false, error: 'Cloudflare did not answer. Check the connection and try again.' };
  }
  if (code === 401 || code === 403) return { ok: false, error: 'Cloudflare refused that token (HTTP ' + code + '). Make sure it has Workers AI permission.' };
  if (code === 404) return { ok: false, error: 'Cloudflare could not find that account. Check the Account ID.' };
  if (code < 200 || code >= 300) return { ok: false, error: 'Cloudflare said HTTP ' + code + '.', detail: body.slice(0, 140) };
  var existing = findCf();
  if (existing) sheet('connectors').deleteRow(existing._row);
  appendRow('connectors', { id: Utilities.getUuid().slice(0, 8), userId: u.id, name: 'Cloudflare AI', url: 'https://api.cloudflare.com/client/v4/accounts/' + acct + '/ai/run/@cf/black-forest-labs/flux-1-schnell', key: tok, created: nowIso() });
  return { ok: true, connected: true, account: acct, message: 'Cloudflare accepted it. Images use it first.' };
}

/* ---------------- image generation (token route) ---------------- */

function imgAction(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var prompt = String(d.prompt || '').trim().slice(0, 400);
  if (!prompt) return { ok: false, error: 'Nothing to draw.' };
  var mine = rows('connectors').filter(function (c) { return c.userId === u.id && c.key; });
  var cf = mine.filter(function (c) { return String(c.url || '').indexOf('api.cloudflare.com') >= 0; })[0];
  var cfNote = '';
  if (cf) {
    var acct = String(cf.url || '').split('/accounts/')[1];
    acct = acct ? acct.split('/')[0] : '';
    if (acct) {
      var cfUrl = 'https://api.cloudflare.com/client/v4/accounts/' + acct + '/ai/run/@cf/black-forest-labs/flux-1-schnell';
      var cfRes;
      try {
        cfRes = UrlFetchApp.fetch(cfUrl, {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + cf.key },
          payload: JSON.stringify({ prompt: prompt, steps: 4 }),
          muteHttpExceptions: true
        });
      } catch (e) {
        cfNote = 'Cloudflare did not answer.';
      }
      if (cfRes) {
        var cfCode = cfRes.getResponseCode();
        var cfBody = String(cfRes.getContentText() || '');
        if (cfCode >= 200 && cfCode < 300) {
          var cj = null;
          try { cj = JSON.parse(cfBody); } catch (e2) {}
          var b64 = cj && cj.result && cj.result.image ? cj.result.image : '';
          if (b64) return { ok: true, mime: 'image/jpeg', b64: b64, provider: 'cloudflare' };
          cfNote = 'Cloudflare answered without a picture.';
        } else if (cfCode === 429) {
          cfNote = 'Cloudflare has used its free daily allowance.';
        } else if (cfCode === 401 || cfCode === 403) {
          cfNote = 'Cloudflare refused the saved token.';
        } else {
          cfNote = 'Cloudflare said HTTP ' + cfCode + '.';
        }
      }
    }
  }
  var find = function (h) { return mine.filter(function (c) { return String(c.url || '').toLowerCase().indexOf(h) >= 0; })[0]; };
  var pol = find('pollinations');
  var hf = find('huggingface') || find('hf.co');
  var tries = [];
  if (pol) tries.push({ kind: 'pol', key: pol.key });
  if (hf) tries.push({ kind: 'hf', key: hf.key });
  tries.push({ kind: 'keyless' });
  var polUrl = function () {
    return 'https://image.pollinations.ai/prompt/' + encodeURIComponent(prompt) + '?width=768&height=1024&nologo=true&seed=' + Math.floor(Math.random() * 999999);
  };
  for (var t = 0; t < tries.length; t++) {
    var tr = tries[t], url, opt;
    if (tr.kind === 'pol') {
      url = polUrl();
      opt = { method: 'get', headers: { Authorization: 'Bearer ' + tr.key }, muteHttpExceptions: true, followRedirects: true };
    } else if (tr.kind === 'hf') {
      url = 'https://api-inference.huggingface.co/models/black-forest-labs/FLUX.1-schnell';
      opt = { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + tr.key }, payload: JSON.stringify({ inputs: prompt }), muteHttpExceptions: true };
    } else {
      url = polUrl();
      opt = { method: 'get', muteHttpExceptions: true, followRedirects: true };
    }
    var res;
    try { res = UrlFetchApp.fetch(url, opt); } catch (e3) { continue; }
    var code = res.getResponseCode();
    var blob = res.getBlob();
    var type = String(blob.getContentType() || '');
    if (code < 200 || code >= 300 || type.indexOf('image') < 0) { continue; }
    var bytes = blob.getBytes();
    if (bytes.length < 12000) { continue; }
    return {
      ok: true,
      mime: type.split(';')[0],
      b64: Utilities.base64Encode(bytes),
      bytes: bytes.length,
      provider: tr.kind === 'hf' ? 'huggingface' : 'pollinations',
      note: cfNote
    };
  }
  return { ok: false, error: 'I could not make a picture right now. Try again in a minute.', note: cfNote };
}


/* ---------------- everyday tools (keyless public services) ---------------- */

function utilAction(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var kind = String(d.kind || '');
  var q = String(d.q || '').trim().slice(0, 300);
  if (!q && kind !== 'fx') return { ok: false, error: 'Type something first.' };
  var grab = function (url) {
    try {
      var r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
      return { code: r.getResponseCode(), text: String(r.getContentText() || '') };
    } catch (e) { return { code: 0, text: '' }; }
  };
  var jparse = function (t) { try { return JSON.parse(t); } catch (e) { return null; } };

  if (kind === 'weather') {
    var g = jparse(grab('https://geocoding-api.open-meteo.com/v1/search?count=1&name=' + encodeURIComponent(q)).text);
    var loc = g && g.results && g.results[0];
    if (!loc) return { ok: false, error: 'I could not find that place.' };
    var w = jparse(grab('https://api.open-meteo.com/v1/forecast?latitude=' + loc.latitude + '&longitude=' + loc.longitude +
      '&current=temperature_2m,relative_humidity_2m,apparent_temperature,weather_code,wind_speed_10m' +
      '&daily=temperature_2m_max,temperature_2m_min,precipitation_probability_max&timezone=auto&forecast_days=3').text);
    if (!w || !w.current) return { ok: false, error: 'The weather service did not answer. Try again in a minute.' };
    var codes = { 0: 'Clear sky', 1: 'Mostly clear', 2: 'Partly cloudy', 3: 'Cloudy', 45: 'Fog', 48: 'Fog', 51: 'Light drizzle', 53: 'Drizzle', 55: 'Heavy drizzle', 56: 'Freezing drizzle', 57: 'Freezing drizzle', 61: 'Light rain', 63: 'Rain', 65: 'Heavy rain', 66: 'Freezing rain', 67: 'Freezing rain', 71: 'Light snow', 73: 'Snow', 75: 'Heavy snow', 77: 'Snow grains', 80: 'Rain showers', 81: 'Rain showers', 82: 'Heavy showers', 85: 'Snow showers', 86: 'Snow showers', 95: 'Thunderstorm', 96: 'Thunderstorm with hail', 99: 'Thunderstorm with hail' };
    var days = [];
    var dl = w.daily || {};
    for (var i = 0; i < (dl.time || []).length; i++) {
      days.push({ date: dl.time[i], max: Math.round(dl.temperature_2m_max[i]), min: Math.round(dl.temperature_2m_min[i]), rain: dl.precipitation_probability_max ? dl.precipitation_probability_max[i] : null });
    }
    return { ok: true, kind: 'weather', place: [loc.name, loc.admin1, loc.country].filter(Boolean).join(', '),
      temp: Math.round(w.current.temperature_2m), feels: Math.round(w.current.apparent_temperature),
      humidity: w.current.relative_humidity_2m, wind: Math.round(w.current.wind_speed_10m),
      desc: codes[w.current.weather_code] || 'Unknown', days: days, source: 'open-meteo.com' };
  }

  if (kind === 'wiki') {
    var s = jparse(grab('https://en.wikipedia.org/api/rest_v1/page/summary/' + encodeURIComponent(q.replace(/\s+/g, '_'))).text);
    if (!s || !s.extract) {
      var sr = jparse(grab('https://en.wikipedia.org/w/api.php?action=query&list=search&format=json&srlimit=1&srsearch=' + encodeURIComponent(q)).text);
      var hit = sr && sr.query && sr.query.search && sr.query.search[0];
      if (!hit) return { ok: false, error: 'I could not find a page for that.' };
      s = jparse(grab('https://en.wikipedia.org/api/rest_v1/page/summary/' + encodeURIComponent(String(hit.title).replace(/\s+/g, '_'))).text);
    }
    if (!s || !s.extract) return { ok: false, error: 'Wikipedia did not answer. Try again in a minute.' };
    return { ok: true, kind: 'wiki', title: s.title, extract: s.extract, url: (s.content_urls && s.content_urls.desktop && s.content_urls.desktop.page) || ('https://en.wikipedia.org/wiki/' + encodeURIComponent(s.title)), source: 'en.wikipedia.org' };
  }

  if (kind === 'fx') {
    var base = String(d.base || 'INR').toUpperCase().slice(0, 3) || 'INR';
    var fx = jparse(grab('https://open.er-api.com/v6/latest/' + base).text);
    if (!fx || !fx.rates) return { ok: false, error: 'The rates service did not answer. Try again in a minute.' };
    var want = q ? q.toUpperCase().split(/[\s,]+/).filter(function (x) { return /^[A-Z]{3}$/.test(x); }) : [];
    var out = {};
    if (want.length) { for (var k = 0; k < want.length; k++) { if (fx.rates[want[k]]) out[want[k]] = fx.rates[want[k]]; } }
    else { ['USD', 'EUR', 'GBP', 'AED', 'JPY'].forEach(function (c) { if (fx.rates[c]) out[c] = fx.rates[c]; }); }
    if (!Object.keys(out).length) return { ok: false, error: 'I do not know that currency code.' };
    return { ok: true, kind: 'fx', base: base, rates: out, updated: fx.time_last_update_utc || '', source: 'open.er-api.com' };
  }

  if (kind === 'define') {
    var dd = jparse(grab('https://api.dictionaryapi.dev/api/v2/entries/en/' + encodeURIComponent(q.split(/\s+/)[0])).text);
    if (!dd || !dd[0]) return { ok: false, error: 'No dictionary entry for that word.' };
    var e0 = dd[0], mean = [], pos = '';
    for (var m = 0; m < (e0.meanings || []).length && mean.length < 3; m++) {
      pos = pos || e0.meanings[m].partOfSpeech || '';
      var def = e0.meanings[m].definitions && e0.meanings[m].definitions[0];
      if (def && def.definition) mean.push({ pos: e0.meanings[m].partOfSpeech || '', text: def.definition, example: def.example || '' });
    }
    return { ok: true, kind: 'define', word: e0.word, phonetic: e0.phonetic || '', meanings: mean, source: 'dictionaryapi.dev' };
  }

  if (kind === 'translate') {
    var to = String(d.to || 'hi').toLowerCase().slice(0, 5);
    var g1 = jparse(grab('https://translate.googleapis.com/translate_a/single?client=gtx&sl=auto&dt=t&tl=' + encodeURIComponent(to) + '&q=' + encodeURIComponent(q)).text);
    var t1 = '';
    if (g1 && g1[0]) { for (var z = 0; z < g1[0].length; z++) { if (g1[0][z] && g1[0][z][0]) t1 += g1[0][z][0]; } }
    if (t1) return { ok: true, kind: 'translate', text: t1, to: to, source: 'translate.googleapis.com' };
    var tr = jparse(grab('https://api.mymemory.translated.net/get?q=' + encodeURIComponent(q) + '&langpair=en|' + encodeURIComponent(to)).text);
    var t2 = tr && tr.responseData && tr.responseData.translatedText;
    if (t2 && !/MYMEMORY WARNING/i.test(t2)) return { ok: true, kind: 'translate', text: t2, to: to, source: 'mymemory.translated.net' };
    return { ok: false, error: 'The translation service did not answer. Try again in a minute.' };
  }

  return { ok: false, error: 'Unknown tool.' };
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

function connectors(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var op = String(d.op || 'list');
  var mine = function () { return rows('connectors').filter(function (c) { return c.userId === u.id; }); };
  var pub = function (c) { return { id: c.id, name: c.name, url: c.url, hasKey: !!c.key, created: c.created }; };
  if (op === 'list') return { ok: true, items: mine().map(pub) };
  if (op === 'add') {
    var name = String(d.name || '').trim().slice(0, 40);
    var url = String(d.url || '').trim().slice(0, 500);
    var key = String(d.key || '').trim().slice(0, 400);
    if (!name) return { ok: false, error: 'Give the connector a name.' };
    if (!/^https?:\/\/[^\s]+$/i.test(url)) return { ok: false, error: 'The address must start with http:// or https://' };
    if (mine().length >= 60) return { ok: false, error: 'You can add up to 60 connectors.' };
    if (mine().some(function (c) { return String(c.name).toLowerCase() === name.toLowerCase(); })) return { ok: false, error: 'You already have a connector with that name.' };
    appendRow('connectors', { id: Utilities.getUuid().slice(0, 8), userId: u.id, name: name, url: url, key: key, created: nowIso() });
    return { ok: true, items: mine().map(pub) };
  }
  if (op === 'del') {
    var id = String(d.id || '');
    var hit = mine().filter(function (c) { return String(c.id) === String(id); })[0];
    if (!hit) return { ok: false, error: 'That connector is not in your list.' };
    sheet('connectors').deleteRow(hit._row);
    return { ok: true, items: mine().map(pub) };
  }
  if (op === 'test') {
    var id2 = String(d.id || '');
    var c2 = mine().filter(function (c) { return String(c.id) === String(id2); })[0];
    if (!c2) return { ok: false, error: 'That connector is not in your list.' };
    var headers = { 'Accept': 'application/json,text/plain,*/*' };
    if (c2.key) headers['Authorization'] = 'Bearer ' + c2.key;
    try {
      var res = UrlFetchApp.fetch(String(c2.url), { headers: headers, muteHttpExceptions: true, followRedirects: true, validateHttpsCertificates: true });
      var code = res.getResponseCode();
      var body = String(res.getContentText() || '').replace(/\s+/g, ' ').slice(0, 160);
      return { ok: code >= 200 && code < 400, status: code, snippet: body };
    } catch (e) {
      return { ok: false, status: 0, error: String(e && e.message ? e.message : e).slice(0, 200) };
    }
  }
  return { ok: false, error: 'Unknown op' };
}

function upChunk(d) {
  var u = userByToken(d);
  if (!u) return { ok: false, error: 'session_expired' };
  var id = String(d.id || ''), i = Number(d.i || 0), c = String(d.c || '');
  if (!id || !c) return { ok: false, error: 'bad_chunk' };
  CacheService.getScriptCache().put('up_' + u.id + '_' + id + '_' + i, c, 900);
  return { ok: true, i: i };
}

function takeImage(u, d) {
  var id = String(d.image_id || ''), n = Number(d.image_n || 0);
  if (!id || !n || n > 200) return '';
  var cache = CacheService.getScriptCache(), parts = [];
  for (var i = 0; i < n; i++) {
    var v = cache.get('up_' + u.id + '_' + id + '_' + i);
    if (v === null) return '';
    parts.push(v);
  }
  return parts.join('');
}

function diagModels(d) {
  var u = userByToken(d);
  if (!u || !isOwner(u.email)) return { ok: false, error: 'owner_only' };
  var key = prop('GROQ_KEY');
  if (!key) return { ok: false, error: 'no key' };
  var res = UrlFetchApp.fetch('https://api.groq.com/openai/v1/models', {
    headers: { Authorization: 'Bearer ' + key }, muteHttpExceptions: true
  });
  var out = { ok: res.getResponseCode() === 200, code: res.getResponseCode(), ids: [] };
  try { var j = JSON.parse(res.getContentText()); out.ids = (j.data || []).map(function (m) { return m.id; }).sort(); }
  catch (e) { out.body = res.getContentText().slice(0, 300); }
  return out;
}

function setKey(k) { PROPS.setProperty('GROQ_KEY', String(k || '')); return 'key len ' + String(k || '').length; }

function testAll() {
  var out = {};
  try { out.search = webSearch('india news today').slice(0, 2); } catch (e) { out.search = 'ERR ' + e.message; }
  try { out.model = groq([{ role: 'user', content: 'say hi in one word' }], { max: 20 }); } catch (e) { out.model = 'ERR ' + e.message; }
  try { var t = tts({ token: 'x', text: 'test' }); out.tts = t.ok ? 'ok ' + t.audio.length : t.error; } catch (e) { out.tts = 'ERR ' + e.message; }
  return JSON.stringify(out);
}
