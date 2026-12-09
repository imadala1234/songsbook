/**
 * My Songbook: saves your songs to this Google Sheet.
 * Paste into Extensions > Apps Script, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Copy the /exec address into the app's Settings.
 * No key goes in this code: the first key the app connects with is saved privately in
 * this script's properties, and every later request must use that same key.
 * To start over with a new key, run resetKey once from the editor.
 */

const SONG_COLS = ['id', 'Title', 'Film or album', 'Year', 'Language', 'Genre', 'Singers', 'Composers', 'Lyricists',
  'Rating', 'Favourite line', 'Notes', 'Apple Music link', 'Artwork', 'Books'];
const BOOK_COLS = ['id', 'Name', 'Colour', 'Cover art'];

function doGet(e) { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  return handle_(body);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function resetKey() { PropertiesService.getScriptProperties().deleteProperty('KEY'); }

function handle_(p) {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('KEY');
  const given = String(p.k || '').trim();
  if (!key && given.length >= 12) { props.setProperty('KEY', given); key = given; }
  if (!key || given !== key) return out_({ ok: false, error: 'Wrong key' });
  if (p.op === 'put') {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { write_(p.data || {}); } finally { lock.releaseLock(); }
    return out_({ ok: true });
  }
  return out_({ ok: true, data: read_() });
}

function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.getRange(1, 1, s.getMaxRows(), cols.length).setNumberFormat('@');
    s.hideColumns(1);
  }
  return s;
}

const list_ = v => String(v == null ? '' : v).split(',').map(x => x.trim()).filter(String);

function read_() {
  const bRows = sheet_('Books', BOOK_COLS).getDataRange().getValues().slice(1).filter(r => String(r[1]).trim());
  const books = bRows.map((r, i) => ({
    id: String(r[0] || 'b' + i + '_' + Date.now()), name: String(r[1]).trim(),
    c: String(r[2] || '#1d3a8a'), a: r[3] === '' ? i : Number(r[3]) || 0
  }));
  const byName = {};
  books.forEach(b => { byName[b.name.toLowerCase()] = b.id; });
  const sRows = sheet_('Songs', SONG_COLS).getDataRange().getValues().slice(1).filter(r => String(r[1]).trim());
  const songs = sRows.map((r, i) => ({
    id: String(r[0] || 's' + Date.now() + '_' + i), t: String(r[1]).trim(), film: String(r[2]), year: String(r[3]),
    lang: String(r[4]), genre: String(r[5]), singers: list_(r[6]), music: list_(r[7]), lyrics: list_(r[8]),
    rating: Number(r[9]) || 5, line: String(r[10]), notes: String(r[11]), link: String(r[12]), art: String(r[13]),
    books: String(r[14]).split('|').map(n => byName[n.trim().toLowerCase()]).filter(String)
  }));
  return { books, songs };
}

function fill_(s, cols, rows) {
  const need = rows.length + 1;
  if (s.getMaxRows() < need) s.insertRowsAfter(s.getMaxRows(), need - s.getMaxRows());
  if (s.getMaxRows() > 1) s.getRange(2, 1, s.getMaxRows() - 1, cols.length).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, cols.length).setNumberFormat('@').setValues(rows);
}

function write_(d) {
  const books = d.books || [], songs = d.songs || [];
  const name = {};
  books.forEach(b => { name[b.id] = b.name; });
  fill_(sheet_('Books', BOOK_COLS), BOOK_COLS, books.map(b => [b.id, b.name, b.c || '', b.a == null ? '' : String(b.a)]));
  fill_(sheet_('Songs', SONG_COLS), SONG_COLS, songs.map(s => [
    s.id, s.t || '', s.film || '', s.year || '', s.lang || '', s.genre || '',
    (s.singers || []).join(', '), (s.music || []).join(', '), (s.lyrics || []).join(', '),
    String(s.rating || ''), s.line || '', s.notes || '', s.link || '', s.art || '',
    (s.books || []).map(id => name[id]).filter(String).join(' | ')
  ]));
}
