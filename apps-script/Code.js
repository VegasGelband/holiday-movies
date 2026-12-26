/**
 * Holiday Movie List — web app front end for the
 * "Halloween, Thanksgiving, & Christmas Movie List" spreadsheet.
 *
 * Movies come from the clean "(site)" tabs (one movie per row, with poster,
 * director, writers, and stars). The intro notes come from the original tabs.
 */

const SPREADSHEET_ID = '1BpxIHzHDl8zPFo9gooGXaCB5ogaratUmO50FNVbowfU';
const CACHE_KEY = 'movieData:v5';
const CACHE_SECONDS = 300; // 5 minutes

const HOLIDAYS = [
  { key: 'halloween', name: 'Halloween', emoji: '🎃', dataTab: '🎃 Halloween (site)', notesTab: '🎃 👻 ' },
  { key: 'thanksgiving', name: 'Thanksgiving', emoji: '🦃', dataTab: '🦃 Thanksgiving (site)', notesTab: '🍂 🦃 🍂 ' },
  { key: 'christmas', name: 'Christmas', emoji: '🎄', dataTab: '🎄 Christmas (site)', notesTab: '🎄🎅🏼 ' },
];

// Columns the site understands; any other column shows up as an extra detail.
const KNOWN = {
  poster: 'poster', title: 'title', franchise: 'franchise', year: 'year', genre: 'genre', 'recommended by': 'tag',
  "editors' notes": 'notes', director: 'director', writers: 'writers', stars: 'stars',
  wikipedia: 'wiki', 'poster url': 'posterUrl', 'hide on site': 'hidden',
};

/**
 * JSON feed for the standalone site (GitHub Pages):
 *   GET  .../exec?api=data          → movie data
 *   POST .../exec  (text/plain JSON) → save a suggestion
 * Any other GET still serves the full Apps Script version of the site.
 */
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'suggest') return json_(submitSuggestion(body.data || {}));
    if (body.action === 'pending') return json_(pendingSuggestions_(body.key));
    if (body.action === 'review') {
      checkKey_(body.key);
      return json_(Object.assign({ ok: true }, decideSuggestion_(body.row, String(body.sig || ''), body.act, body.holiday, body.details || {})));
    }
    return json_({ ok: false, error: 'Unknown action.' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err).replace(/^Exception:\s*/, '') });
  }
}

function doGet(e) {
  if (e && e.parameter && e.parameter.review === 'sendlink') return sendReviewLink_();
  if (e && e.parameter && e.parameter.review) return reviewPage_(e.parameter);
  if (e && e.parameter && e.parameter.api === 'data') {
    try { return json_({ ok: true, data: getMovieData() }); }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  const out = HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('The Rachel & Vegas Holiday Movie List')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  // Ask phones to tint their browser bars dark. Google only allows some meta
  // tags here, so skip any it rejects instead of breaking the page.
  [['theme-color', '#0c1712'], ['apple-mobile-web-app-status-bar-style', 'black-translucent'],
   ['apple-mobile-web-app-capable', 'yes'], ['mobile-web-app-capable', 'yes']].forEach(([n, v]) => {
    try { out.addMetaTag(n, v); } catch (e) { console.log('meta ' + n + ' not allowed: ' + e.message); }
  });
  return out;
}

/** Called from the page. Returns all holidays with their movies. */
function getMovieData() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEY);
  if (cached) return JSON.parse(cached);

  const q = (t) => "'" + t.replace(/'/g, "''") + "'";
  const ranges = [];
  HOLIDAYS.forEach((h) => ranges.push(q(h.dataTab) + '!A1:Z', q(h.notesTab) + '!A1:B30'));
  const res = Sheets.Spreadsheets.Values.batchGet(SPREADSHEET_ID, { ranges: ranges });

  const holidays = HOLIDAYS.map((h, i) => {
    const data = res.valueRanges[i * 2].values || [];
    const notesRows = res.valueRanges[i * 2 + 1].values || [];
    return buildHoliday_(h, data, notesRows);
  });
  const data = { holidays }; // no sheet title/URL: keep the source private

  const json = JSON.stringify(data);
  if (json.length < 100000) cache.put(CACHE_KEY, json, CACHE_SECONDS);
  return data;
}

/** Clears the cache so the next page load reads fresh data. Run from the editor if needed. */
function clearCache() {
  CacheService.getScriptCache().remove(CACHE_KEY);
}

function buildHoliday_(h, rows, notesRows) {
  const header = (rows[0] || []).map((x) => String(x).trim());
  const cols = header.map((label) => ({ label, key: KNOWN[label.toLowerCase()] || null }));
  const extraLabels = cols.filter((c) => c.label && !c.key).map((c) => c.label);

  const movies = [];
  for (let r = 1; r < rows.length; r++) {
    const m = { id: h.key + '-' + r, extra: {} };
    cols.forEach((c, j) => {
      const v = String(rows[r][j] == null ? '' : rows[r][j]).trim();
      if (!v || !c.label) return;
      if (c.key) m[c.key] = v;
      else m.extra[c.label] = v;
    });
    if (!m.title || /^(true|yes|x)$/i.test(m.hidden || '')) continue; // "Hide on Site" ticked
    delete m.hidden;
    ['director', 'writers', 'stars'].forEach((k) => (m[k] = m[k] ? m[k].split(/\s*,\s*/) : []));
    movies.push(m);
  }

  // Intro notes from the original tab: everything above its "Genre" header,
  // minus the color-legend labels ("Vegas Recommends", etc.).
  const tags = [...new Set(movies.map((m) => m.tag).filter(Boolean))];
  const isLegend = (s) => /recommends$/i.test(s) || tags.indexOf(s) !== -1;
  const notes = [];
  for (const row of notesRows) {
    const a = String(row[0] || '').trim();
    if (a.toLowerCase() === 'genre') break;
    const b = String(row[1] || '').trim();
    if (a && !isLegend(a)) notes.push(a);
    if (b) notes.push(b);
  }

  return { key: h.key, name: h.name, emoji: h.emoji, notes, tags, extraLabels, entries: groupFranchises_(h.key, movies) };
}

/**
 * Rows that share a Franchise value (within the same genre) become one entry
 * with several films; every other row is an entry with a single film.
 */
function groupFranchises_(key, movies) {
  const entries = [];
  const byFranchise = {};
  movies.forEach((m) => {
    const fk = m.franchise ? m.genre + '|' + m.franchise : null;
    if (fk && byFranchise[fk]) { byFranchise[fk].films.push(m); return; }
    const e = { id: key + '-e' + entries.length, title: m.franchise || m.title, genre: m.genre, isFranchise: !!m.franchise, films: [m] };
    entries.push(e);
    if (fk) byFranchise[fk] = e;
  });
  entries.forEach((e) => {
    const f = e.films;
    const first = (k) => (f.find((m) => m[k]) || {})[k] || '';
    e.tag = first('tag');
    e.notes = first('notes');
    e.posterUrl = first('posterUrl');
    e.extra = f[0].extra;
    const years = f.map((m) => parseInt(m.year, 10)).filter((y) => !isNaN(y));
    const lo = Math.min.apply(null, years), hi = Math.max.apply(null, years);
    e.year = !years.length ? (f[0].year || '') : lo === hi ? String(lo) : lo + '–' + hi;
  });
  return entries;
}

// ---------------------------------------------------------------------------
// Movie suggestions from the "Suggest a movie" form.
// Saved as plain text (RAW) to the "📬 Suggestions" tab, then emailed to you
// with Approve / Decline links (see "Reviewing suggestions" below).

const SUGGESTIONS_TAB = '📬 Suggestions';

function submitSuggestion(form) {
  form = form || {};
  if (String(form.website || '').trim()) return { ok: true }; // bot honeypot: pretend success

  const clean = (v, max) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max);
  const name = clean(form.name, 60);
  const title = clean(form.title, 150);
  const year = clean(form.year, 4);
  const holiday = clean(form.holiday, 20);
  const note = clean(form.note, 500);
  const thisYear = new Date().getFullYear();

  if (!name) throw new Error('Please add your name.');
  if (!title) throw new Error('Please add the movie title.');
  if (!/^\d{4}$/.test(year) || +year < 1890 || +year > thisYear + 2) {
    throw new Error('Please add a 4-digit release year (1890–' + (thisYear + 2) + ').');
  }
  const allowed = HOLIDAYS.map((h) => h.name);
  const holidayOut = allowed.indexOf(holiday) !== -1 ? holiday : '';

  // Simple flood guard: at most 30 suggestions per 10 minutes site-wide.
  const cache = CacheService.getScriptCache();
  const count = +(cache.get('suggestCount') || 0);
  if (count >= 30) throw new Error('Lots of suggestions right now — please try again in a few minutes.');
  cache.put('suggestCount', String(count + 1), 600);

  const lock = LockService.getScriptLock();
  let stamp, row;
  lock.waitLock(10000);
  try {
    stamp = Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd HH:mm');
    // Next free row = first row with an empty "Submitted" cell (the Added? checkboxes
    // pre-fill column G, so a plain append would land below all of them).
    const tab = "'" + SUGGESTIONS_TAB + "'";
    const colA = Sheets.Spreadsheets.Values.get(SPREADSHEET_ID, tab + '!A:A').values || [];
    row = colA.findIndex((r, i) => i > 0 && !String((r && r[0]) || '').trim()) + 1;
    if (row <= 1) row = colA.length + 1;
    Sheets.Spreadsheets.Values.update(
      { values: [[stamp, name, title, year, holidayOut, note, false]] },
      SPREADSHEET_ID,
      tab + '!A' + row + ':G' + row,
      { valueInputOption: 'RAW' }
    );
  } finally {
    lock.releaseLock();
  }
  // The suggestion is saved; a failed email must not show the visitor an error.
  try { notifySuggestion_(row, { stamp, name, title, year, holiday: holidayOut, note }); }
  catch (err) { console.error('Suggestion email failed: ' + (err && err.message || err)); }
  return { ok: true };
}

/**
 * Run this once from the Apps Script editor (pick "authorize" in the function
 * dropdown, then Run) to grant the site permission to save suggestions.
 */
function authorize() {
  const res = Sheets.Spreadsheets.get(SPREADSHEET_ID, { fields: 'properties.title' });
  SpreadsheetApp.openById(SPREADSHEET_ID); // touches the full spreadsheets scope so Google asks for it
  MailApp.getRemainingDailyQuota(); // and the send-email scope, for suggestion alerts
  Logger.log('Suggestion emails go to: ' + notifyTo_());
  Logger.log('Authorized for: ' + res.properties.title);
}

// ---------------------------------------------------------------------------
// Reviewing suggestions.
// Each new suggestion is emailed with a link to the review page (review.html on
// the site; see below). Older emails carry Approve / Decline buttons that open
// a confirm page here, and the tap on that page does the work:
//   Approve → adds the movie to that holiday's "(site)" tab. From the review
//             page it shows on the site at once; from an old email link it's
//             added with "Hide on Site" ticked (fill in genre, poster, etc., first),
//             ticks "Added?" and sets Status to "Approved".
//   Decline → sets Status to "Declined".
// Links are signed with a secret kept in Script Properties, so nobody else can
// make one. Emails go to the script owner; set a NOTIFY_EMAIL script property
// (comma-separated addresses) to send them elsewhere or to more people.

const STATUS_HEADER = 'Status';

function notifyTo_() {
  const custom = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  return (custom || Session.getEffectiveUser().getEmail() || '').trim();
}

function reviewSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('REVIEW_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('REVIEW_SECRET', secret);
  }
  return secret;
}

/** Signature over the suggestion's stamp + title, so a link only fits that one suggestion. */
function reviewSig_(stamp, title) {
  const bytes = Utilities.computeHmacSha256Signature(String(stamp) + '\n' + String(title), reviewSecret_());
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
}

function reviewUrl_(row, stamp, title, extra) {
  let url = ScriptApp.getService().getUrl() + '?review=1&row=' + row + '&sig=' + reviewSig_(stamp, title);
  Object.keys(extra || {}).forEach((k) => (url += '&' + k + '=' + encodeURIComponent(extra[k])));
  return url;
}

function escHtml_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

function notifySuggestion_(row, s) {
  const to = notifyTo_();
  if (!to) return;
  const holiday = HOLIDAYS.find((h) => h.name === s.holiday);
  const btn = (label, url, bg) =>
    '<a href="' + escHtml_(url) + '" style="display:inline-block;padding:14px 26px;margin:0 8px 8px 0;border-radius:10px;' +
    'background:' + bg + ';color:#fff;font:700 17px -apple-system,Helvetica,Arial,sans-serif;text-decoration:none">' + label + '</a>';
  const html =
    '<div style="font:16px/1.5 -apple-system,Helvetica,Arial,sans-serif;color:#1c2b24;max-width:520px">' +
    '<p style="margin:0 0 4px;color:#6b7c73">New movie suggestion from <b>' + escHtml_(s.name) + '</b></p>' +
    '<h2 style="margin:0 0 6px;font-size:24px">' + escHtml_(s.title) + ' (' + escHtml_(s.year) + ')</h2>' +
    '<p style="margin:0 0 14px">' + (holiday ? holiday.emoji + ' ' + holiday.name : 'No holiday picked') + '</p>' +
    (s.note ? '<blockquote style="margin:0 0 18px;padding:8px 14px;border-left:3px solid #c9a227;background:#f6f3ea">' + escHtml_(s.note) + '</blockquote>' : '') +
    '<p style="margin:0 0 10px">' + btn('🎬 Review suggestions', reviewPageUrl_() + '#row-' + row, '#1f7a4d') + '</p>' +
    '<p style="margin:0;color:#6b7c73;font-size:13px">The review page fills in each movie\'s details from Wikipedia, ' +
    'so you can pick a category and accept or decline every waiting suggestion in one place. ' +
    'Nothing shows on the site until you accept it; accepted movies are labeled Friend Submission.</p></div>';
  MailApp.sendEmail({
    to: to,
    subject: '🎬 Movie suggestion: ' + s.title + ' (' + s.year + ') from ' + s.name,
    body: 'New suggestion from ' + s.name + ': ' + s.title + ' (' + s.year + '), ' + (s.holiday || 'no holiday') +
      (s.note ? '\nNote: ' + s.note : '') + '\n\nReview: ' + reviewPageUrl_() + '#row-' + row,
    htmlBody: html,
    name: 'Holiday Movie List',
  });
}

function colLetter_(i) {
  let s = '';
  for (i++; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
  return s;
}

/** Reads the Suggestions tab and finds the signed row (it may have moved if the sheet was sorted). */
function findSuggestion_(rowParam, sig) {
  const tab = "'" + SUGGESTIONS_TAB + "'";
  const rows = Sheets.Spreadsheets.Values.get(SPREADSHEET_ID, tab + '!A1:Z').values || [];
  const header = (rows[0] || []).map((x) => String(x).trim().toLowerCase());
  const col = (name) => header.indexOf(name.toLowerCase());
  const cell = (r, name) => (col(name) < 0 ? '' : String((rows[r] || [])[col(name)] == null ? '' : rows[r][col(name)]).trim());
  const matches = (r) => r > 0 && r < rows.length && cell(r, 'Title') && reviewSig_(cell(r, 'Submitted'), cell(r, 'Title')) === sig;
  let r = parseInt(rowParam, 10) - 1;
  if (!matches(r)) r = rows.findIndex((_, i) => matches(i));
  if (r < 1) return null;
  return {
    row: r + 1, header, rows, col,
    s: { stamp: cell(r, 'Submitted'), name: cell(r, 'Name'), title: cell(r, 'Title'), year: cell(r, 'Year'),
         holiday: cell(r, 'Holiday'), note: cell(r, 'Note'), status: cell(r, STATUS_HEADER).replace(/^(true|false)$/i, '') },
  };
}

function reviewPage_(p) {
  let body;
  try {
    const found = findSuggestion_(p.row, String(p.sig || ''));
    if (!found) {
      body = '<h1>Link not found</h1><p>This suggestion may have been deleted from the sheet, or the link is incomplete.</p>';
    } else if (p.confirm === '1') {
      body = applyReview_(p, found);
    } else {
      body = confirmHtml_(p, found);
    }
  } catch (err) {
    body = '<h1>Something went wrong</h1><p>' + escHtml_(err && err.message || err) + '</p>';
  }
  return HtmlService.createHtmlOutput(
    '<!doctype html><html><head><base target="_top"><style>' +
    'body{margin:0;padding:28px 20px;background:#0c1712;color:#f1ede2;font:17px/1.5 -apple-system,Helvetica,Arial,sans-serif}' +
    'main{max-width:480px;margin:0 auto}h1{font-size:26px;margin:0 0 6px}p{margin:0 0 14px}.muted{color:#9fb1a6}' +
    'blockquote{margin:0 0 18px;padding:8px 14px;border-left:3px solid #c9a227;background:#16251d}' +
    'a.b{display:block;text-align:center;padding:15px;margin:0 0 10px;border-radius:12px;color:#fff;font-weight:700;text-decoration:none;background:#1f7a4d}' +
    'a.b.no{background:#9b2c2c}a.b.alt{background:transparent;border:1px solid #3a4d42}' +
    '</style></head><body><main>' + body + '</main></body></html>')
    .setTitle('Review suggestion')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function confirmHtml_(p, f) {
  const s = f.s;
  const h = HOLIDAYS.find((x) => x.name === s.holiday);
  let out = '<p class="muted">Suggested by ' + escHtml_(s.name) + (s.stamp ? ' · ' + escHtml_(s.stamp) : '') + '</p>' +
    '<h1>' + escHtml_(s.title) + ' (' + escHtml_(s.year) + ')</h1>' +
    '<p>' + (h ? h.emoji + ' ' + h.name : 'No holiday picked') + '</p>' +
    (s.note ? '<blockquote>' + escHtml_(s.note) + '</blockquote>' : '');
  if (s.status) out += '<p><b>Already ' + escHtml_(s.status.toLowerCase()) + '.</b> You can change it below.</p>';
  const link = (act, extra) => escHtml_(reviewUrl_(f.row, s.stamp, s.title, Object.assign({ act, confirm: '1' }, extra || {})));
  // Approve buttons: the suggested holiday first, then the others.
  const order = h ? [h].concat(HOLIDAYS.filter((x) => x !== h)) : HOLIDAYS;
  order.forEach((x, i) => {
    out += '<a class="b' + (h && i > 0 ? ' alt' : '') + '" href="' + link('approve', { holiday: x.name }) + '">✅ Approve for ' + x.emoji + ' ' + x.name + '</a>';
  });
  const decline = '<a class="b no" href="' + link('decline') + '">✖️ Decline</a>';
  return p.act === 'decline' ? out.replace(/(<a class="b)/, decline + '$1') : out + decline;
}

function applyReview_(p, f) {
  const r = decideSuggestion_(f.row, String(p.sig || ''), p.act, p.holiday, null);
  if (r.already) return '<h1>Already approved</h1><p>' + escHtml_(r.title) + ' was approved earlier, so nothing was added again.</p>';
  if (r.status === 'Declined') return '<h1>✖️ Declined</h1><p>' + escHtml_(r.title) + ' is marked Declined in the Suggestions tab.</p>';
  return '<h1>✅ Approved</h1><p>' + escHtml_(r.title) + ' (' + escHtml_(r.year) + ') was added to the <b>' +
    escHtml_(r.tab) + '</b> tab, hidden for now.</p>' +
    '<p class="muted">Fill in its genre, poster, and other details in the sheet, then untick "Hide on Site" to show it.</p>';
}

/**
 * Approves or declines one suggestion. `details` (from the review page) fills in
 * genre, director, writers, stars, Wikipedia, and poster; without it only the
 * title, year, and note are added.
 */
function decideSuggestion_(rowParam, sig, act, holidayName, details) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const f = findSuggestion_(rowParam, sig); // read under the lock
    if (!f) throw new Error('That suggestion is no longer in the sheet.');
    const tab = "'" + SUGGESTIONS_TAB + "'";
    const data = [];
    let statusCol = f.col(STATUS_HEADER);
    if (statusCol < 0) { // add the Status column after the last header
      statusCol = f.header.length;
      ensureColumns_(SUGGESTIONS_TAB, statusCol + 1);
      data.push({ range: tab + '!' + colLetter_(statusCol) + '1', values: [[STATUS_HEADER]] });
    }
    const setCell = (c, v) => data.push({ range: tab + '!' + colLetter_(c) + f.row, values: [[v]] });
    const out = { title: f.s.title, year: f.s.year };

    if (act === 'decline') {
      setCell(statusCol, 'Declined');
      Sheets.Spreadsheets.Values.batchUpdate({ valueInputOption: 'RAW', data }, SPREADSHEET_ID);
      return Object.assign(out, { status: 'Declined' });
    }
    if (act !== 'approve') throw new Error('Unknown action.');
    const h = HOLIDAYS.find((x) => x.name === holidayName);
    if (!h) throw new Error('Pick a holiday.');
    if (/^approved$/i.test(f.s.status)) return Object.assign(out, { status: 'Approved', already: true, tab: h.dataTab });

    addToSiteTab_(h, f.s, details);
    setCell(statusCol, 'Approved');
    if (f.col('Added?') >= 0) setCell(f.col('Added?'), true);
    if (f.col('Holiday') >= 0 && f.s.holiday !== h.name) setCell(f.col('Holiday'), h.name);
    Sheets.Spreadsheets.Values.batchUpdate({ valueInputOption: 'RAW', data }, SPREADSHEET_ID);
    clearCache();
    return Object.assign(out, { status: 'Approved', tab: h.dataTab });
  } finally {
    lock.releaseLock();
  }
}

/** Adds columns to a tab if it has fewer than `count`, so writing past its edge doesn't fail. */
function ensureColumns_(tabName, count) {
  const meta = Sheets.Spreadsheets.get(SPREADSHEET_ID, { fields: 'sheets.properties(sheetId,title,gridProperties.columnCount)' });
  const sheet = meta.sheets.find((x) => x.properties.title === tabName);
  if (!sheet) throw new Error('No tab named ' + tabName + '.');
  const have = sheet.properties.gridProperties.columnCount;
  if (have >= count) return;
  Sheets.Spreadsheets.batchUpdate({ requests: [{ appendDimension: {
    sheetId: sheet.properties.sheetId, dimension: 'COLUMNS', length: count - have } }] }, SPREADSHEET_ID);
}

const FRIEND_TAG = 'Friend Submission';

/**
 * Writes the movie into the holiday's "(site)" tab, inside its genre's block when
 * that genre exists, else in the first empty row. Only the cells it fills are touched.
 */
function addToSiteTab_(h, s, details) {
  const d = details || {};
  const clip = (v, max) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max || 300);
  const url = (v) => (/^https:\/\/[^\s"<>]+$/.test(clip(v, 600)) ? clip(v, 600) : '');
  const tab = "'" + h.dataTab.replace(/'/g, "''") + "'";
  const rows = Sheets.Spreadsheets.Values.get(SPREADSHEET_ID, tab + '!A1:Z').values || [];
  const header = (rows[0] || []).map((x) => KNOWN[String(x).trim().toLowerCase()] || null);
  const col = (key) => header.indexOf(key);
  if (col('title') < 0) throw new Error('No "Title" column in ' + h.dataTab + '.');
  if (col('hidden') < 0) throw new Error('No "Hide on Site" column in ' + h.dataTab + ', so the movie was not added.');
  let r = rows.findIndex((row, i) => i > 0 && !String((row && row[col('title')]) || '').trim());
  if (r < 0) r = Math.max(rows.length, 1);
  // With a genre that's already in the tab, insert a row inside that genre's
  // block (by year) so the sheet stays grouped the way the site shows it.
  const genre = details ? clip(d.genre, 80) : '';
  if (genre && col('genre') >= 0) {
    const cellAt = (i, key) => String((rows[i] && rows[i][col(key)]) || '').trim();
    const same = [];
    for (let i = 1; i < rows.length; i++) if (cellAt(i, 'title') && cellAt(i, 'genre').toLowerCase() === genre.toLowerCase()) same.push(i);
    if (same.length) {
      const year = parseInt(d.year || s.year, 10);
      const later = same.find((i) => parseInt(cellAt(i, 'year'), 10) > year);
      const at = later != null ? later : same[same.length - 1] + 1; // 0-based row index to insert at
      const sheetId = Sheets.Spreadsheets.get(SPREADSHEET_ID, { fields: 'sheets.properties(sheetId,title)' })
        .sheets.find((x) => x.properties.title === h.dataTab).properties.sheetId;
      Sheets.Spreadsheets.batchUpdate({ requests: [{ insertDimension: {
        range: { sheetId, dimension: 'ROWS', startIndex: at, endIndex: at + 1 }, inheritFromBefore: true } }] }, SPREADSHEET_ID);
      r = at;
    }
  }
  const row = r + 1;
  const note = details ? clip(d.notes, 600) : 'Suggested by ' + s.name + (s.note ? ': ' + s.note : '');
  const data = [];
  const put = (key, v) => { if (col(key) >= 0 && v !== '') data.push({ range: tab + '!' + colLetter_(col(key)) + row, values: [[v]] }); };
  put('title', details && clip(d.title, 150) || s.title);
  put('year', details && /^\d{4}$/.test(clip(d.year, 4)) ? clip(d.year, 4) : s.year);
  put('notes', note);
  // From the review page (full details) the movie goes straight onto the site;
  // from an old email link (title and year only) it's added hidden.
  put('hidden', !details);
  if (details) {
    put('genre', clip(d.genre, 80));
    put('tag', FRIEND_TAG);
    put('director', clip(d.director));
    put('writers', clip(d.writers));
    put('stars', clip(d.stars));
    put('wiki', url(d.wiki));
    put('posterUrl', url(d.posterUrl));
  }
  Sheets.Spreadsheets.Values.batchUpdate({ valueInputOption: 'RAW', data }, SPREADSHEET_ID);
}

// ---------------------------------------------------------------------------
// The review page (review.html on the site) lists every waiting suggestion.
// It looks each movie up on Wikipedia in your browser, then posts here:
//   { action: 'pending', key }                       → waiting suggestions + genres
//   { action: 'review', key, row, sig, act, holiday, details }
// `key` is a signed value only your review link carries.

const REVIEW_PAGE = 'https://vegasgelband.github.io/holiday-movies/review.html';

function reviewKey_() { return reviewSig_('review-all', 'pending suggestions'); }
function reviewPageUrl_() { return REVIEW_PAGE + '?key=' + reviewKey_(); }

/** ?review=sendlink emails the review link to you (at most once every 10 minutes). */
function sendReviewLink_() {
  const cache = CacheService.getScriptCache();
  let text = 'Your review link is on its way to your email.';
  if (cache.get('reviewLinkSent')) text = 'The review link was emailed in the last 10 minutes; check your inbox.';
  else {
    cache.put('reviewLinkSent', '1', 600);
    MailApp.sendEmail({ to: notifyTo_(), subject: '🎬 Your movie suggestion review link', name: 'Holiday Movie List',
      body: 'Review waiting suggestions here (bookmark it or add it to your Home Screen):\n\n' + reviewPageUrl_(),
      htmlBody: '<p style="font:16px -apple-system,Helvetica,Arial,sans-serif">Review waiting suggestions here. Bookmark it or add it to your Home Screen.</p>' +
        '<p><a href="' + escHtml_(reviewPageUrl_()) + '" style="display:inline-block;padding:14px 26px;border-radius:10px;background:#1f7a4d;color:#fff;' +
        'font:700 17px -apple-system,Helvetica,Arial,sans-serif;text-decoration:none">🎬 Review suggestions</a></p>' });
  }
  return HtmlService.createHtmlOutput('<body style="background:#0c1712;color:#f1ede2;font:18px -apple-system,Helvetica,Arial,sans-serif;padding:30px">' +
    escHtml_(text) + '</body>').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run from the editor to print your review link. */
function showReviewLink() { Logger.log(reviewPageUrl_()); }

function checkKey_(key) {
  if (!key || String(key) !== reviewKey_()) throw new Error('This review link is not valid.');
}

function pendingSuggestions_(key) {
  checkKey_(key);
  const tab = "'" + SUGGESTIONS_TAB + "'";
  const rows = Sheets.Spreadsheets.Values.get(SPREADSHEET_ID, tab + '!A1:Z').values || [];
  const header = (rows[0] || []).map((x) => String(x).trim().toLowerCase());
  const cell = (r, name) => { const i = header.indexOf(name.toLowerCase()); return i < 0 ? '' : String(r[i] == null ? '' : r[i]).trim(); };
  const pending = [];
  rows.forEach((r, i) => {
    if (i === 0 || !cell(r, 'Title')) return;
    if (/^(approved|declined)$/i.test(cell(r, STATUS_HEADER))) return;
    pending.push({ row: i + 1, sig: reviewSig_(cell(r, 'Submitted'), cell(r, 'Title')), stamp: cell(r, 'Submitted'),
      name: cell(r, 'Name'), title: cell(r, 'Title'), year: cell(r, 'Year'), holiday: cell(r, 'Holiday'), note: cell(r, 'Note') });
  });
  const data = getMovieData();
  const holidays = data.holidays.map((h) => {
    const titles = [];
    h.entries.forEach((e) => e.films.forEach((m) => titles.push(String(m.title).toLowerCase())));
    return { name: h.name, emoji: h.emoji, genres: [...new Set(h.entries.map((e) => e.genre).filter(Boolean))], titles };
  });
  return { ok: true, pending, holidays };
}
