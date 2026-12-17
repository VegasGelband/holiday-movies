/**
 * Holiday Movie List — web app front end for the
 * "Halloween, Thanksgiving, & Christmas Movie List" spreadsheet.
 *
 * Movies come from the clean "(site)" tabs (one movie per row, with poster,
 * director, writers and stars). The intro notes come from the original tabs.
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
    if (body.action !== 'suggest') return json_({ ok: false, error: 'Unknown action.' });
    return json_(submitSuggestion(body.data || {}));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err).replace(/^Exception:\s*/, '') });
  }
}

function doGet(e) {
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
// Saved as plain text (RAW) to the "📬 Suggestions" tab; nothing shows on the
// site until you add the movie to a "(site)" tab yourself.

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
  lock.waitLock(10000);
  try {
    const stamp = Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd HH:mm');
    // Next free row = first row with an empty "Submitted" cell (the Added? checkboxes
    // pre-fill column G, so a plain append would land below all of them).
    const tab = "'" + SUGGESTIONS_TAB + "'";
    const colA = Sheets.Spreadsheets.Values.get(SPREADSHEET_ID, tab + '!A:A').values || [];
    let row = colA.findIndex((r, i) => i > 0 && !String((r && r[0]) || '').trim()) + 1;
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
  return { ok: true };
}

/**
 * Run this once from the Apps Script editor (pick "authorize" in the function
 * dropdown, then Run) to grant the site permission to save suggestions.
 */
function authorize() {
  const res = Sheets.Spreadsheets.get(SPREADSHEET_ID, { fields: 'properties.title' });
  SpreadsheetApp.openById(SPREADSHEET_ID); // touches the full spreadsheets scope so Google asks for it
  Logger.log('Authorized for: ' + res.properties.title);
}
