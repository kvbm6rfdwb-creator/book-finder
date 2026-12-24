/*
  HOME BOOK FINDER - version 8 (every book needs a category)
  Paste this whole file into Extensions > Apps Script in your Google Sheet.
  You never need to edit anything below.
*/
var HEAD = ['ID', 'Side', 'Shelf', 'Row', 'Position', 'Title', 'Author', 'Category', 'Status'];
var SHELVES = { A: 3, B: 4, G: 4 }; // closet sides A and B, library in the gallery G
var MAX_ROWS = 9;
var SHELF_HEAD = ['Side', 'Shelf', 'Rows', 'Changes'];
var DEFAULT_CATEGORIES = ['Hrvatska knji\u017eevnost', 'Poezija i \u010dakavska knji\u017eevnost', 'Knji\u017eevnost iz regije', 'Svjetski klasici',
  'Strani romani 20. stolje\u0107a', 'Ljubavni romani', 'Krimi\u0107i i trileri', 'Fantastika i SF',
  'Vesterni i pustolovni romani', 'Dje\u010dje knjige i stripovi', 'Biografije i memoari', 'Krk i Ba\u0161ka: knjige',
  'Krk i Ba\u0161ka: glasila i bilteni', 'Hrvatska povijest', 'Svjetska povijest i kulture', 'Vjera i duhovnost',
  'Slikari: monografije', 'Umjetnost', 'Glazba i ples', 'Atlasi i karte', 'Zemlje i putovanja',
  'Enciklopedije', 'Jezik, rje\u010dnici i leksikoni', '\u0160kola i ud\u017ebenici', 'Priroda, znanost i tehnika',
  'Zdravlje i obitelj', 'Sport i igre', 'Ru\u010dni rad i dom', 'Obiteljski albumi i zapisi'];
var NO_CATEGORY = 'Needs a category'; // shown for lines typed into the sheet without a category

/* ---------- Menu inside the Google Sheet ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Book finder')
    .addItem('Set up / change PIN', 'setUp')
    .addToUi();
}

function setUp() {
  var ui = SpreadsheetApp.getUi(); // only works inside the Sheet, never from the web page
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  prepare_(ss);
  var r = ui.prompt('Family PIN', 'Choose a PIN of 6 to 12 digits. It is needed to add, move or remove books.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var pin = r.getResponseText().trim();
  if (!/^\d{6,12}$/.test(pin)) { ui.alert('The PIN must be 6 to 12 digits. Please run this again.'); return; }
  var p = PropertiesService.getScriptProperties();
  p.setProperty('SALT', Utilities.getUuid());
  p.setProperty('PIN', hash_(pin));
  CacheService.getScriptCache().remove('fails');
  ui.alert('Done. The sheet is ready and your PIN is saved.');
}

function prepare_(ss) {
  var s = ss.getSheetByName('Books') || ss.insertSheet('Books');
  if (s.getLastRow() === 0) {
    s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  s.getRange(1, 1, s.getMaxRows(), HEAD.length).setNumberFormat('@');
  var c = ss.getSheetByName('Categories') || ss.insertSheet('Categories');
  if (c.getLastRow() === 0) {
    c.getRange(1, 1, DEFAULT_CATEGORIES.length, 1).setValues(DEFAULT_CATEGORIES.map(function (x) { return [x]; }));
  }
}

/* ---------- Web ---------- */
var SITE = 'https://kvbm6rfdwb-creator.github.io/book-finder/';
/* The app sends its requests here */
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    var allowed = { getBooks: getBooks, checkPin: checkPin, addBook: addBook, editBook: editBook, moveBook: moveBook, removeBook: removeBook,
      importBooks: importBooks, changeRows: changeRows, renameCategory: renameCategory };
    out = Object.prototype.hasOwnProperty.call(allowed, q.fn) ? allowed[q.fn].apply(null, q.args || []) : { ok: false, error: 'Please close the app and open it again.' };
  } catch (x) { out = { ok: false, error: 'Something went wrong. Please try again.' }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
/* Anyone who opens the old link is shown the way to the new one */
function doGet() {
  return HtmlService.createHtmlOutput('<div style="font:20px system-ui,sans-serif;text-align:center;padding:80px 20px"><p>Book finder has moved.</p><p><a target="_top" href="' + SITE + '">Open Book finder</a></p></div>')
    .setTitle('Book finder').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- Called by the page. All answers are {ok, ...} ---------- */
function getBooks() {
  return safe_(function () {
    return locked_(function () { var ss = ss_(), books = read_(ss); return pack_(ss, books, shelves_(ss, books)); });
  });
}
function checkPin(pin) {
  return change_(pin, function () { return false; });
}
function addBook(pin, b) {
  return change_(pin, function (books, ss, shelves) {
    if (find_(books, b.id)) return false; // the same request arrived twice
    var n = clean_(b);
    place_(n, shelves, b.seen);
    insert_(books, n, b.position);
  });
}
function editBook(pin, id, f) {
  return change_(pin, function (books) {
    var b = need_(books, id), n = clean_({ id: id, title: f.title, author: f.author, category: f.category, status: f.status });
    b.title = n.title; b.author = n.author; b.category = n.category; b.status = n.status;
  });
}
function moveBook(pin, id, to) {
  return change_(pin, function (books, ss, shelves) {
    var b = need_(books, id);
    var t = { side: to.side, shelf: to.shelf, row: to.row };
    place_(t, shelves, to.seen);
    books.splice(books.indexOf(b), 1);
    renumber_(books);
    b.side = t.side; b.shelf = t.shelf; b.row = t.row;
    insert_(books, b, to.position);
  });
}
function removeBook(pin, id) {
  return change_(pin, function (books) {
    var b = find_(books, id);
    if (!b) return false;
    books.splice(books.indexOf(b), 1);
  });
}
function importBooks(pin, list, replace, seen) {
  return change_(pin, function (books, ss, shelves) {
    var add = list.map(function (x) { var n = clean_(x); place_(n, shelves, (seen || {})[n.side + n.shelf]); n.position = Number(x.position) || 9999; return n; });
    if (!add.length) return false;
    if (add.some(function (x) { return find_(books, x.id); })) return false; // already imported
    if (replace) {
      var keys = {};
      add.forEach(function (x) { keys[key_(x)] = 1; });
      for (var i = books.length - 1; i >= 0; i--) if (keys[key_(books[i])]) books.splice(i, 1);
    }
    renumber_(books);
    var size = {};
    books.forEach(function (x) { size[key_(x)] = (size[key_(x)] || 0) + 1; });
    add.forEach(function (x) { x.position += size[key_(x)] || 0; books.push(x); });
  });
}
/* Add an empty row at the front (add = true) or remove the empty back row (add = false) */
function changeRows(pin, side, shelf, add, seen) {
  return change_(pin, function (books, ss, shelves) {
    var k = String(side) + Number(shelf), s = shelves[k];
    if (!s) throw new Error('That shelf does not exist.');
    if (seen !== stamp_(s)) throw new Error(CHANGED);
    var here = books.filter(function (b) { return b.side + b.shelf === k; });
    if (add === true) {
      if (s.rows >= MAX_ROWS) throw new Error('Shelf ' + k + ' already has ' + MAX_ROWS + ' rows, the most the app allows.');
      here.forEach(function (b) { if (b.row >= 1) b.row++; });
      s.rows++;
    } else {
      if (s.rows <= 1) throw new Error('Shelf ' + k + ' must keep at least 1 row.');
      var left = here.filter(function (b) { return b.row === s.rows; }).length;
      if (left) throw new Error(k + '-R' + s.rows + ' still has ' + left + (left === 1 ? ' book' : ' books') + '. Move ' + (left === 1 ? 'it' : 'them') + ' first.');
      s.rows--;
    }
    s.changes++;
    return 'rows';
  });
}
function renameCategory(pin, from, to) {
  return change_(pin, function (books, ss) {
    to = text_(to, 60);
    if (noCategory_(to)) throw new Error('Please type another name.');
    var s = ss.getSheetByName('Categories'), names = categories_(ss), i = names.indexOf(from);
    if (i < 0) throw new Error('That category no longer exists.');
    names[i] = to;
    names = names.filter(function (x, k) { return names.indexOf(x) === k; });
    var old = s.getLastRow();
    s.getRange(1, 1, names.length, 1).setValues(names.map(function (x) { return [x]; }));
    if (old > names.length) s.getRange(names.length + 1, 1, old - names.length, 1).clearContent();
    books.forEach(function (b) { if (b.category === from) b.category = to; });
  });
}

/* ---------- Internals (names ending in _ cannot be called from the web) ---------- */
function safe_(fn) {
  try { var r = fn(); r.ok = true; return r; }
  catch (e) { return { ok: false, error: String(e && e.message || e) }; }
}
var CHANGED = 'The rows on this shelf were just changed on another phone. The list has been refreshed. Please check and try again.';
/* Only one person at a time can read or save, so nobody sees or saves a half-finished change */
function locked_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Someone else is saving. Please try again.');
  try { return fn(); } finally { lock.releaseLock(); }
}
function change_(pin, fn) {
  return safe_(function () {
    return locked_(function () {
      auth_(pin);
      var ss = ss_(), books = read_(ss), shelves = shelves_(ss, books);
      var before = JSON.stringify([books, shelves]);
      var result = fn(books, ss, shelves);
      if (result === false) return pack_(ss, books, shelves);
      if (result === 'rows') sort_(books); else renumber_(books); // a row change keeps position numbers
      try {
        write_(ss, books);
        addCategories_(ss, books);
        if (result === 'rows') writeShelves_(ss, shelves);
        SpreadsheetApp.flush();
      } catch (e) { // put everything back, so a change is saved completely or not at all
        var old = JSON.parse(before);
        write_(ss, old[0]);
        writeShelves_(ss, old[1]);
        SpreadsheetApp.flush();
        throw new Error('Google could not save this change, so nothing was changed. Please try again.');
      }
      return pack_(ss, books, shelves);
    });
  });
}
/* Row counts live in the "Shelves" tab. A shelf without a count gets its highest row number in use. */
function shelves_(ss, books) {
  var out = {}, saved = {}, t = ss.getSheetByName('Shelves'), n = t ? t.getLastRow() - 1 : 0, dirty = !t;
  if (n > 0) t.getRange(2, 1, n, 4).getDisplayValues().forEach(function (v) {
    saved[v[0].trim().toUpperCase() + digits_(v[1])] = { rows: digits_(v[2]), changes: digits_(v[3]) };
  });
  Object.keys(SHELVES).forEach(function (side) {
    for (var i = 1; i <= SHELVES[side]; i++) {
      var k = side + i, s = saved[k] || { rows: 0, changes: 0 }, high = 1;
      books.forEach(function (b) { if (b.side + b.shelf === k && b.row <= MAX_ROWS && b.row > high) high = b.row; });
      var rows = Math.max(high, Math.min(s.rows, MAX_ROWS));
      if (!saved[k] || rows !== s.rows) dirty = true;
      out[k] = { rows: rows, changes: s.changes };
    }
  });
  if (dirty) { writeShelves_(ss, out); SpreadsheetApp.flush(); }
  return out;
}
function writeShelves_(ss, shelves) {
  var t = ss.getSheetByName('Shelves') || ss.insertSheet('Shelves');
  var lines = [SHELF_HEAD].concat(Object.keys(shelves).map(function (k) {
    return [k.charAt(0), k.slice(1), String(shelves[k].rows), String(shelves[k].changes)];
  }));
  t.getRange(1, 1, lines.length, 4).setNumberFormat('@').setValues(lines);
}
/* Changes whenever the rows of a shelf change. The page sends back the one it saw. */
function stamp_(s) { return s.rows + '.' + s.changes; }
function hash_(pin) {
  var salt = PropertiesService.getScriptProperties().getProperty('SALT') || '';
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + String(pin)));
}
function auth_(pin) {
  var saved = PropertiesService.getScriptProperties().getProperty('PIN');
  if (!saved) throw new Error('No PIN yet. In the Google Sheet, use Book finder > Set up / change PIN.');
  var cache = CacheService.getScriptCache(), n = Number(cache.get('fails') || 0);
  if (n >= 10) throw new Error('Too many wrong PINs. Editing is paused for 15 minutes.');
  if (hash_(pin) !== saved) { cache.put('fails', String(n + 1), 900); throw new Error('Wrong PIN.'); }
}
function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Setup is not finished. In the Google Sheet, use Book finder > Set up / change PIN.');
  return SpreadsheetApp.openById(id);
}
function sheet_(ss) {
  var s = ss.getSheetByName('Books');
  if (!s) throw new Error('The "Books" tab is missing from the Google Sheet.');
  if (s.getRange(1, 1, 1, HEAD.length).getDisplayValues()[0].join() !== HEAD.join())
    throw new Error('The first line of the "Books" tab was changed. It must read: ' + HEAD.join(', '));
  return s;
}
function read_(ss) {
  var s = sheet_(ss), n = s.getLastRow() - 1;
  if (n < 1) return [];
  var out = [];
  s.getRange(2, 1, n, HEAD.length).getDisplayValues().forEach(function (v, i) {
    if (!v.slice(1).join('').trim()) return;
    out.push({ id: v[0] || 'line' + (i + 2) + '-' + v.join('').length, side: v[1].trim().toUpperCase(), shelf: digits_(v[2]), row: digits_(v[3]),
      position: digits_(v[4]), title: v[5], author: v[6], category: v[7].trim() || NO_CATEGORY, status: v[8] || 'Check' });
  });
  return out;
}
function write_(ss, books) {
  var s = sheet_(ss), old = s.getLastRow() - 1, n = books.length;
  if (n) {
    if (s.getMaxRows() < n + 1) s.insertRowsAfter(s.getMaxRows(), n + 1 - s.getMaxRows());
    s.getRange(2, 1, n, HEAD.length).setNumberFormat('@').setValues(books.map(function (b) {
      return [b.id, b.side, b.shelf, b.row, b.position, b.title, b.author, b.category, b.status].map(function (x) { return String(x); });
    }));
  }
  if (old > n) s.getRange(n + 2, 1, old - n, HEAD.length).clearContent();
}
function categories_(ss) {
  var s = ss.getSheetByName('Categories'), n = s ? s.getLastRow() : 0;
  if (!n) return DEFAULT_CATEGORIES.slice();
  return s.getRange(1, 1, n, 1).getDisplayValues().map(function (v) { return v[0].trim(); }).filter(String);
}
function pack_(ss, books, shelves) {
  var out = {};
  Object.keys(shelves).forEach(function (k) { out[k] = { rows: shelves[k].rows, seen: stamp_(shelves[k]) }; });
  return { books: books, categories: categories_(ss), shelves: out };
}
function digits_(v) { return Number(String(v).replace(/\D/g, '')) || 0; }
function text_(v, max) {
  // A leading "=" or "'" has a special meaning in Google Sheets
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^[=\s]+/, '').replace(/^'/, '\u2019').slice(0, max);
}
function clean_(b) {
  var status = ['Sure', 'Check', 'Unreadable'].indexOf(b.status) < 0 ? 'Check' : b.status;
  var n = { id: String(b.id || '').replace(/[^\w-]/g, '').slice(0, 40) || Utilities.getUuid(), side: b.side, shelf: b.shelf, row: b.row,
    title: text_(b.title, 300), author: text_(b.author, 200), category: text_(b.category, 60), status: status };
  if (noCategory_(n.category)) throw new Error('Please choose a category for "' + (n.title || 'this book') + '", or create a new one.');
  if (!n.title) { if (status === 'Sure') throw new Error('A book needs a title.'); n.title = '(unreadable)'; }
  return n;
}
function noCategory_(c) { return !c || c === NO_CATEGORY || /^ostalo$/i.test(c); }
/* A category used by a book is always in the list too */
function addCategories_(ss, books) {
  var names = categories_(ss), n = names.length;
  books.forEach(function (b) { if (!noCategory_(b.category) && names.indexOf(b.category) < 0) names.push(b.category); });
  if (names.length > n) {
    var s = ss.getSheetByName('Categories') || ss.insertSheet('Categories');
    s.getRange(1, 1, names.length, 1).setValues(names.map(function (x) { return [x]; }));
  }
}
function place_(b, shelves, seen) {
  b.side = String(b.side || '').toUpperCase(); b.shelf = Number(b.shelf); b.row = Number(b.row);
  var s = shelves[b.side + b.shelf];
  if (!s) throw new Error('That place does not exist in the closet.');
  if (!seen) throw new Error('The app was updated. Please close this page and open it again.');
  if (seen !== stamp_(s)) throw new Error(CHANGED);
  if (!(b.row >= 1 && b.row <= s.rows) || b.row % 1)
    throw new Error('Shelf ' + b.side + b.shelf + ' has only ' + s.rows + (s.rows === 1 ? ' row.' : ' rows.'));
}
function key_(b) { return b.side + b.shelf + '-R' + b.row; }
function find_(books, id) { return books.filter(function (b) { return b.id === id; })[0]; }
function need_(books, id) {
  var b = find_(books, id);
  if (!b) throw new Error('This book was removed or changed on another phone. The list has been refreshed.');
  return b;
}
function insert_(books, b, pos) {
  renumber_(books);
  var n = books.filter(function (x) { return key_(x) === key_(b); }).length;
  pos = Math.floor(Number(pos)) || n + 1;
  b.position = Math.max(1, Math.min(pos, n + 1));
  books.forEach(function (x) { if (key_(x) === key_(b) && x.position >= b.position) x.position++; });
  books.push(b);
}
function sort_(books) {
  return books.sort(function (a, b) {
    return (a.side < b.side ? -1 : a.side > b.side ? 1 : 0) || a.shelf - b.shelf || a.row - b.row || a.position - b.position;
  });
}
function renumber_(books) {
  sort_(books);
  var last = '', n = 0;
  books.forEach(function (b) { var k = key_(b); if (k !== last) { last = k; n = 0; } b.position = ++n; });
}
