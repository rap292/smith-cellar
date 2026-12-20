/**
 * The Smith Cellar: Google Apps Script back end.
 * Lives inside a Google Sheet (Extensions > Apps Script). It serves the app
 * and saves everything into three tabs of that Sheet: Wines, Tastings, Bottles.
 * Full-size photos go to a Drive folder called "The Smith Cellar photos".
 */

// Column order of each tab. New columns may be added to the right; don't reorder these.
var FIELDS = {
  wines: [['id','ID'],['name','Wine'],['producer','Producer'],['vintage','Vintage'],['type','Style'],['varietal','Grape'],['region','Region'],['country','Country'],['wishlist','Wishlist'],['photoUrl','Photo'],['created','Created'],['hash','Photo fingerprint'],['thumb','Thumbnail'],['facts','Interesting facts'],['kind','Kind'],['age','Age'],['abv','ABV / proof']],
  tastings: [['id','ID'],['wineId','Wine ID'],['wine','Wine'],['date','Date'],['place','Where'],['score','Score /10'],['nose','Aromas'],['noseNote','Nose notes'],['palate','Palate'],['palateNote','Palate notes'],['notes','Thoughts'],['photoUrl','Photo'],['created','Created'],['hash','Photo fingerprint'],['thumb','Thumbnail'],['look','Appearance']],
  bottles: [['id','ID'],['wineId','Wine ID'],['wine','Wine'],['bought','Bought'],['price','Price'],['from','From'],['spot','Cellar spot'],['status','Status'],['opened','Opened'],['tastingId','Tasting ID'],['created','Created']]
};
var TABS = { wines: 'Wines', tastings: 'Tastings', bottles: 'Bottles' };

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('The Smith Cellar')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * The installable app (on GitHub Pages) talks to the Sheet through here.
 * Deploy as a web app with "Execute as: Me" and "Who has access: Anyone".
 * Only requests carrying the passcode in Script property APP_PASSCODE get in.
 */
var API_ = { load: load, batch: batch, readLabel: readLabel, readSheet: readSheet, wineFacts: wineFacts, aiSearch: aiSearch, photo: photo };

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var code = PropertiesService.getScriptProperties().getProperty('APP_PASSCODE') || '';
    if (code.length < 8) {
      out = { error: 'The cellar passcode hasn’t been set up yet.', code: 'setup' };
    } else if (!same_(String(req.key || ''), code)) {
      Utilities.sleep(1500); // slows down guessing
      out = { error: 'That passcode doesn’t match.', code: 'passcode' };
    } else if (!Object.prototype.hasOwnProperty.call(API_, req.fn)) {
      out = { error: 'Unknown request.' };
    } else {
      out = { result: API_[req.fn].apply(null, Array.isArray(req.args) ? req.args : []) };
    }
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function same_(a, b) {
  if (a.length !== b.length) return false;
  var d = 0;
  for (var i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}

/** Run once from the editor: creates the tabs and photo folder and asks for permission. */
function setup() {
  Object.keys(FIELDS).forEach(sheet_);
  folder_();
  var first = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && SpreadsheetApp.getActiveSpreadsheet().getSheets().length > 1) {
    SpreadsheetApp.getActiveSpreadsheet().deleteSheet(first);
  }
}

function sheet_(kind) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(TABS[kind]);
  if (!sh) {
    sh = ss.insertSheet(TABS[kind]);
    var head = FIELDS[kind].map(function (f) { return f[1]; });
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.hideColumns(1);
  } else {
    // add any header that a newer version of the app introduced
    var want = FIELDS[kind].map(function (f) { return f[1]; });
    var have = sh.getLastColumn();
    if (have < want.length) {
      sh.getRange(1, have + 1, 1, want.length - have).setValues([want.slice(have)]).setFontWeight('bold');
    }
  }
  return sh;
}

function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('photoFolder');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('The Smith Cellar photos');
  props.setProperty('photoFolder', f.getId());
  return f;
}

/** The full-size photo for the wine page, as a data URL. Only photos in the app's own folder. */
function photo(url) {
  var m = String(url).match(/[-\w]{25,}/);
  if (!m) return '';
  var file = DriveApp.getFileById(m[0]);
  var folderId = folder_().getId(), parents = file.getParents(), ok = false;
  while (parents.hasNext()) if (parents.next().getId() === folderId) ok = true;
  if (!ok) return '';
  var blob = file.getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

function savePhoto_(dataUrl, name) {
  var m = String(dataUrl).match(/^data:(image\/[a-z]+);base64,(.+)$/);
  if (!m) return '';
  var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + '.jpg');
  return folder_().createFile(blob).getUrl();
}

function cell_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v; // keep text as text
  return v;
}

/** Everything the app needs, as plain objects. */
function load() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var out = { sheetUrl: ss.getUrl() };
  Object.keys(FIELDS).forEach(function (kind) {
    var keys = FIELDS[kind].map(function (f) { return f[0]; });
    var sh = sheet_(kind);
    var n = sh.getLastRow() - 1;
    var rows = n > 0 ? sh.getRange(2, 1, n, keys.length).getValues() : [];
    out[kind] = rows.filter(function (r) { return r[0] !== ''; }).map(function (r) {
      var o = {};
      keys.forEach(function (k, i) {
        var v = r[i];
        o[k] = v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v;
      });
      o.id = String(o.id);
      if (o.vintage !== '') o.vintage = String(o.vintage);
      if (o.age !== undefined && o.age !== '') o.age = String(o.age);
      if (o.abv !== undefined && o.abv !== '') o.abv = String(o.abv);
      return o;
    });
  });
  return out;
}

/** Save a group of changes: [{kind, rec, photo}] adds or updates, [{kind, id, del}] removes. */
function batch(ops) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var result = [];
    ops.forEach(function (op) {
      var sh = sheet_(op.kind);
      var keys = FIELDS[op.kind].map(function (f) { return f[0]; });
      var id = String(op.del ? op.id : op.rec.id);
      var n = sh.getLastRow() - 1;
      var ids = n > 0 ? sh.getRange(2, 1, n, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
      var i = ids.indexOf(id);
      if (op.del) {
        if (i >= 0) sh.deleteRow(i + 2);
        result.push(null);
        return;
      }
      var rec = op.rec;
      if (op.photo) rec.photoUrl = savePhoto_(op.photo, op.kind + '-' + id);
      var row = keys.map(function (k) {
        // age and strength stay as written ("16 yr", "43%"), not turned into numbers
        if ((k === 'age' || k === 'abv') && rec[k] !== undefined && rec[k] !== '' && String(rec[k]).charAt(0) !== "'") return "'" + rec[k];
        return cell_(rec[k]);
      });
      if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
      else sh.appendRow(row);
      result.push({ kind: op.kind, id: id, photoUrl: rec.photoUrl || '' });
    });
    return result;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- AI label reading (optional) ----------
 * Uses Claude to read a label photo. It needs an Anthropic API key saved in
 * Project Settings > Script properties as ANTHROPIC_API_KEY. Without one, the
 * app simply skips this step and you type the details yourself.
 */
var LABEL_MODEL = 'claude-opus-5-5';
var LABEL_PROMPT = 'This is a photo of a wine bottle or wine label. Read it and return the wine details as JSON. ' +
  'name: the wine as a buyer would ask for it (cuvée, appellation or wine name), without the producer if the producer is listed separately. ' +
  'producer: the winery, château, domaine, bodega or estate. vintage: the 4-digit year, or "NV" if it is non-vintage, or "" if you cannot see it. ' +
  'type: one of red, white, rose, sparkling, orange, dessert; your best guess from the label, appellation and bottle. ' +
  'varietal: the main grape or grapes; if the label does not say but the appellation implies it (Barolo is Nebbiolo, Chablis is Chardonnay, Sancerre is Sauvignon Blanc), give that. ' +
  'region: the wine region or appellation area. country. Use "" for anything you cannot read or reasonably infer; do not invent a producer. ' +
  'confidence: high, medium or low; low if no wine label is visible. ' +
  'aromas: 10 to 12 short aroma and flavour descriptors (one to three words each, like Blackcurrant, Cedar, Graphite) that are classic for this specific wine, given its grape, region, style and age; an empty list if no wine label is visible.';
var LABEL_SCHEMA = {
  type: 'object',
  properties: {
    name: { type: 'string' }, producer: { type: 'string' }, vintage: { type: 'string' },
    type: { type: 'string', enum: ['red', 'white', 'rose', 'sparkling', 'orange', 'dessert'] },
    varietal: { type: 'string' }, region: { type: 'string' }, country: { type: 'string' },
    confidence: { type: 'string', enum: ['high', 'medium', 'low'] },
    aromas: { type: 'array', items: { type: 'string' } }
  },
  required: ['name', 'producer', 'vintage', 'type', 'varietal', 'region', 'country', 'confidence', 'aromas'],
  additionalProperties: false
};

var SPIRIT_TYPES = ['whisky', 'bourbon', 'rum', 'gin', 'tequila', 'brandy', 'vodka', 'liqueur', 'other'];
var SPIRIT_LABEL_PROMPT = 'This is a photo of a spirits bottle or label (whisky, bourbon, rum, gin, tequila, mezcal, brandy, cognac, vodka, liqueur or similar). Read it and return the details as JSON. ' +
  'name: the spirit as a buyer would ask for it, including its expression (e.g. Lagavulin 16), without the distillery if it is listed separately. producer: the distillery or brand. ' +
  'age: the age statement as written (e.g. "16 yr"), or "" if none. abv: the strength as written (e.g. "43%" or "86 proof"), or "". ' +
  'type: one of whisky, bourbon, rum, gin, tequila, brandy, vodka, liqueur, other (use whisky for Scotch, Irish, Japanese and rye; tequila also covers mezcal; brandy covers cognac and armagnac). ' +
  'varietal: the cask finish or style (e.g. "Sherry cask", "Single malt", "Añejo", "London dry"), or "". region and country: where it is made; fill them from well-known facts about the brand if the label implies them. ' +
  'Do not invent a distillery. confidence: high, medium or low; low if no spirits label is visible. aromas: 8 to 10 short aroma and flavour descriptors classic for this spirit; an empty list if no label is visible.';
var SPIRIT_LABEL_SCHEMA = {
  type: 'object',
  properties: {
    name: { type: 'string' }, producer: { type: 'string' }, age: { type: 'string' }, abv: { type: 'string' },
    type: { type: 'string', enum: SPIRIT_TYPES },
    varietal: { type: 'string' }, region: { type: 'string' }, country: { type: 'string' },
    confidence: { type: 'string', enum: ['high', 'medium', 'low'] },
    aromas: { type: 'array', items: { type: 'string' } }
  },
  required: ['name', 'producer', 'age', 'abv', 'type', 'varietal', 'region', 'country', 'confidence', 'aromas'],
  additionalProperties: false
};

function readLabel(dataUrl, kind) {
  var m = String(dataUrl).match(/^data:(image\/[a-z]+);base64,(.+)$/);
  if (!m) return { error: 'bad_image' };
  return callClaude_([
    { type: 'image', source: { type: 'base64', media_type: m[1], data: m[2] } },
    { type: 'text', text: kind === 'spirit' ? SPIRIT_LABEL_PROMPT : LABEL_PROMPT }
  ], kind === 'spirit' ? SPIRIT_LABEL_SCHEMA : LABEL_SCHEMA, 'low');
}

var SHEET_PROMPT = 'This is a photo of a wine tasting score sheet from a sit-down tasting. The wines are printed on it, and the taster has written ' +
  'notes and scores on it by hand. Return one entry per wine on the sheet, in the order printed, as JSON. ' +
  'event: the name of the tasting, winery or venue if printed, else "". date: the tasting date as YYYY-MM-DD if printed or written, else "". ' +
  'For each wine: name, producer, vintage (4-digit year, "NV", or ""), type (red, white, rose, sparkling, orange or dessert; your best guess), ' +
  'varietal, region, country, taken from the printed text; fill varietal, region and country from well-known facts about the wine when the sheet implies them. ' +
  'score: the handwritten score converted to a scale of 0 to 10 with at most one decimal, as text (a score out of 20 is halved, out of 100 is divided by 10, ' +
  'out of 5 is doubled); "" if there is none. scoreNote: the score exactly as written with its scale, if it was not out of 10, else "". ' +
  'look: what he wrote about colour or appearance. aromas: the smells he wrote, as short words or phrases. palate: what he wrote about taste, body, ' +
  'tannin, acidity or finish, as short phrases. notes: any other handwritten comments, word for word, with spelling fixed only where it is obvious. ' +
  'age and abv: "" for wines. ' +
  'Use only what is written for that wine; leave a field "" or [] when nothing is there. Never invent notes or scores. ' +
  'If a word is unreadable, give your best reading followed by (?).';

var SHEET_SCHEMA = {
  type: 'object',
  properties: {
    event: { type: 'string' }, date: { type: 'string' },
    wines: { type: 'array', items: {
      type: 'object',
      properties: {
        name: { type: 'string' }, producer: { type: 'string' }, vintage: { type: 'string' },
        age: { type: 'string' }, abv: { type: 'string' },
        type: { type: 'string', enum: ['red', 'white', 'rose', 'sparkling', 'orange', 'dessert'].concat(SPIRIT_TYPES) },
        varietal: { type: 'string' }, region: { type: 'string' }, country: { type: 'string' },
        score: { type: 'string' }, scoreNote: { type: 'string' }, look: { type: 'string' },
        aromas: { type: 'array', items: { type: 'string' } }, palate: { type: 'array', items: { type: 'string' } },
        notes: { type: 'string' }
      },
      required: ['name', 'producer', 'vintage', 'age', 'abv', 'type', 'varietal', 'region', 'country', 'score', 'scoreNote', 'look', 'aromas', 'palate', 'notes'],
      additionalProperties: false } }
  },
  required: ['event', 'date', 'wines'],
  additionalProperties: false
};

var SPIRIT_SHEET_NOTE = ' This sheet is from a spirits tasting (whisky, rum, gin and so on): treat each "wine" above as a spirit. ' +
  'producer is the distillery or brand; age is the age statement (e.g. "12 yr") or ""; abv is the strength as written or ""; vintage is the distillation year if printed, else ""; ' +
  'type is one of whisky, bourbon, rum, gin, tequila, brandy, vodka, liqueur, other; varietal is the cask or style (e.g. "Sherry cask", "Añejo"). ' +
  'look covers colour and legs; palate covers body, heat, sweetness and finish.';

/** Reads a photographed tasting sheet: the printed wines (or spirits) plus the handwritten notes and scores. */
function readSheet(dataUrl, kind) {
  var m = String(dataUrl).match(/^data:(image\/[a-z]+);base64,(.+)$/);
  if (!m) return { error: 'bad_image' };
  return callClaude_([
    { type: 'image', source: { type: 'base64', media_type: m[1], data: m[2] } },
    { type: 'text', text: kind === 'spirit' ? SHEET_PROMPT + SPIRIT_SHEET_NOTE : SHEET_PROMPT }
  ], SHEET_SCHEMA, 'low');
}

var FACTS_SCHEMA = {
  type: 'object',
  properties: { facts: { type: 'array', items: {
    type: 'object', properties: { title: { type: 'string' }, text: { type: 'string' } },
    required: ['title', 'text'], additionalProperties: false } } },
  required: ['facts'], additionalProperties: false
};

/** Interesting facts about a wine, for the app's "Interesting facts" button. */
function wineFacts(prompt) {
  return callClaude_([{ type: 'text', text: String(prompt).slice(0, 4000) }], FACTS_SCHEMA, 'medium');
}

var SEARCH_SCHEMA = {
  type: 'object',
  properties: { matches: { type: 'array', items: {
    type: 'object', properties: { id: { type: 'string' }, reason: { type: 'string' } },
    required: ['id', 'reason'], additionalProperties: false } } },
  required: ['matches'], additionalProperties: false
};

/** Natural-language search over Brett's own wines ("goes with pizza"). */
function aiSearch(prompt) {
  return callClaude_([{ type: 'text', text: String(prompt).slice(0, 60000) }], SEARCH_SCHEMA, 'low');
}

function callClaude_(content, schema, effort) {
  var key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) return { error: 'no_key' };
  var body = {
    model: LABEL_MODEL,
    max_tokens: 8000,
    output_config: { effort: effort || 'low', format: { type: 'json_schema', schema: schema } },
    messages: [{ role: 'user', content: content }]
  };
  // First try with automatic fallback to another model if a request is declined; then plain.
  var tries = [
    { extra: { fallbacks: 'default' }, beta: 'server-side-fallback-2026-07-01' },
    { extra: {}, beta: null }
  ];
  var lastError = '';
  for (var t = 0; t < tries.length; t++) {
    var payload = JSON.parse(JSON.stringify(body));
    Object.keys(tries[t].extra).forEach(function (k) { payload[k] = tries[t].extra[k]; });
    var headers = { 'x-api-key': key, 'anthropic-version': '2026-10-21' };
    if (tries[t].beta) headers['anthropic-beta'] = tries[t].beta;
    var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json', headers: headers,
      payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    var json = {};
    try { json = JSON.parse(res.getContentText()); } catch (e) {}
    if (code === 200) {
      if (json.stop_reason === 'refusal') return { error: 'declined' };
      var text = (json.content || []).filter(function (b) { return b.type === 'text'; })
        .map(function (b) { return b.text; }).join('');
      try { return JSON.parse(text); } catch (e) { return { error: 'unreadable_answer' }; }
    }
    lastError = (json.error && json.error.message) || ('HTTP ' + code);
    if (code !== 400) break; // only a rejected request shape is worth retrying in the plain form
  }
  return { error: lastError };
}

/** Run from the editor to check that the API key works (sends a one-word test message). */
function testApiKey() {
  var key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('No ANTHROPIC_API_KEY in Script properties yet.');
  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2026-10-21' },
    payload: JSON.stringify({ model: LABEL_MODEL, max_tokens: 200, output_config: { effort: 'low' },
      messages: [{ role: 'user', content: 'Reply with the word ready.' }] })
  });
  Logger.log(res.getResponseCode() === 200 ? 'The key works.' : 'Problem: ' + res.getContentText());
}
