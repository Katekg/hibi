// ===== 日々記録帳：サーバー側（Apps Script）=====
// データはスプレッドシート「日々記録帳 - データベース」の「記録」タブ。写真はドライブの「日々記録帳 - 写真」フォルダ。
// 合言葉（API_KEY）・シートID・フォルダIDはスクリプト プロパティに入れる。このファイルには書かない。
var COLS = ['id', 'date', 'kind', 'title', 'rating', 'tags', 'memo', 'body', 'photos', 'place', 'lat', 'lng', 'imported', 'created', 'updated', 'deleted'];
var P = PropertiesService.getScriptProperties();

// 最初に1回だけ実行する：シート・写真フォルダ・合言葉を作る
function setup() {
  var ssId = P.getProperty('SS_ID');
  var ss;
  if (!ssId) {
    ss = SpreadsheetApp.create('日々記録帳 - データベース');
    P.setProperty('SS_ID', ss.getId());
    var sh = ss.getSheets()[0]; sh.setName('記録');
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]); sh.setFrozenRows(1);
    sh.getRange('A:P').setNumberFormat('@');
  } else ss = SpreadsheetApp.openById(ssId);
  if (!P.getProperty('FOLDER_ID')) P.setProperty('FOLDER_ID', DriveApp.createFolder('日々記録帳 - 写真').getId());
  if (!P.getProperty('API_KEY')) {
    var k = Utilities.getUuid().replace(/-/g, '').slice(0, 16).replace(/(.{4})(?=.)/g, '$1-');
    P.setProperty('API_KEY', k);
  }
  var st = ss.getSheetByName('設定') || ss.insertSheet('設定');
  st.getRange(1, 1, 2, 2).setValues([['合言葉（アプリを最初に開いたときに入れる）', P.getProperty('API_KEY')], ['写真フォルダ', 'https://drive.google.com/drive/folders/' + P.getProperty('FOLDER_ID')]]);
  st.setColumnWidth(1, 320); st.setColumnWidth(2, 320);
  return ss.getUrl();
}

function doGet() { return out_({ ok: true, app: 'hibi' }); }
function doPost(e) {
  var res;
  try {
    var q = JSON.parse(e.postData.contents);
    if (!q.key || q.key !== P.getProperty('API_KEY')) return out_({ ok: false, error: 'key' });
    var fns = { load: load_, save: save_, saveMany: saveMany_, del: del_, addPhoto: addPhoto_, photo: photo_ };
    if (!fns[q.fn]) throw new Error('unknown fn');
    res = { ok: true, data: fns[q.fn].apply(null, q.args || []) };
  } catch (err) { res = { ok: false, error: String(err && err.message || err) }; }
  return out_(res);
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_() { return SpreadsheetApp.openById(P.getProperty('SS_ID')).getSheetByName('記録'); }
function now_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ss"); }

function load_() {
  var sh = sheet_(), n = sh.getLastRow();
  if (n < 2) return [];
  var v = sh.getRange(2, 1, n - 1, COLS.length).getDisplayValues(), list = [];
  for (var i = 0; i < v.length; i++) {
    if (!v[i][0] || v[i][15]) continue;
    var o = {}; for (var c = 0; c < COLS.length - 1; c++) if (v[i][c] !== '') o[COLS[c]] = v[i][c];
    list.push(o);
  }
  return list;
}
function row_(r, old) {
  var t = now_();
  r.created = (old && old[13]) || r.created || t; r.updated = t;
  return COLS.map(function (c) { var x = r[c]; return x == null ? '' : String(x); });
}
function save_(r) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(), n = sh.getLastRow();
    if (!r.id) r.id = Utilities.getUuid().slice(0, 8) + Date.now().toString(36);
    var ids = n > 1 ? sh.getRange(2, 1, n - 1, 1).getDisplayValues() : [];
    for (var i = 0; i < ids.length; i++) if (ids[i][0] === r.id) {
      var rg = sh.getRange(i + 2, 1, 1, COLS.length); rg.setValues([row_(r, rg.getDisplayValues()[0])]);
      return r;
    }
    sh.getRange(n + 1, 1, 1, COLS.length).setNumberFormat('@').setValues([row_(r)]);
    return r;
  } finally { lock.releaseLock(); }
}
// まとめて追加（Notionからの引っ越し用。idが同じものは飛ばす）
function saveMany_(list) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(), n = sh.getLastRow(), have = {};
    if (n > 1) sh.getRange(2, 1, n - 1, 1).getDisplayValues().forEach(function (x) { have[x[0]] = 1; });
    var rows = list.filter(function (r) { return r.id && !have[r.id]; }).map(function (r) { return row_(r); });
    if (rows.length) sh.getRange(n + 1, 1, rows.length, COLS.length).setNumberFormat('@').setValues(rows);
    return rows.length;
  } finally { lock.releaseLock(); }
}
function del_(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(), n = sh.getLastRow();
    var ids = n > 1 ? sh.getRange(2, 1, n - 1, 1).getDisplayValues() : [];
    for (var i = 0; i < ids.length; i++) if (ids[i][0] === id) { sh.getRange(i + 2, 16).setValue(now_()); return true; }
    return false;
  } finally { lock.releaseLock(); }
}
// 写真：アプリ側で小さくした画像（大・小）を受け取り、ドライブに保存する。共有はしない（合言葉つきのこの窓口からだけ読める）
function addPhoto_(full, thumb) {
  var f = DriveApp.getFolderById(P.getProperty('FOLDER_ID')), name = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd-HHmmss');
  var a = f.createFile(Utilities.newBlob(Utilities.base64Decode(full), 'image/jpeg', name + '.jpg'));
  var b = f.createFile(Utilities.newBlob(Utilities.base64Decode(thumb), 'image/jpeg', name + '-s.jpg'));
  return { f: a.getId(), t: b.getId() };
}
function photo_(id) {
  var file = DriveApp.getFileById(id), ps = file.getParents(), ok = false;
  while (ps.hasNext()) if (ps.next().getId() === P.getProperty('FOLDER_ID')) ok = true;
  if (!ok) throw new Error('not allowed');
  return Utilities.base64Encode(file.getBlob().getBytes());
}

// ===== 1回だけ使う：作品鑑賞帳の「見た・読んだ」を写す（エディタから実行。同じものは二重に入らない）=====
function importSakuhin() {
  var v = SpreadsheetApp.openById('1MxRUMDtss3SNwp8PMHTNAEO4P6eYD0aosgnEGVjTaz4').getSheetByName('works').getDataRange().getDisplayValues();
  var h = v[0], ix = {}; h.forEach(function (n, i) { ix[n] = i; });
  var MAP = { anime: ['映像', 'アニメ'], movie: ['映像', '映画'], drama: ['映像', 'ドラマ'], manga: ['本', '漫画'], novel: ['本', ''], book: ['本', ''] };
  var list = [], cnt = {};
  for (var i = 1; i < v.length; i++) {
    var w = v[i]; if (!w[ix.id] || w[ix.status] !== 'watched') continue;
    var m = MAP[w[ix.kind]] || ['映像', ''], rt = parseFloat(w[ix.rating]), fin = (w[ix.finishedAt] || '').slice(0, 10);
    cnt[w[ix.kind]] = (cnt[w[ix.kind]] || 0) + 1;
    var body = [];
    if (!isNaN(rt) && rt !== Math.round(rt)) body.push('元の点数：' + rt);
    if (w[ix.period]) body.push('見た・読んだ時期：' + w[ix.period]);
    if (w[ix.service]) body.push('見た場所：' + w[ix.service]);
    if (w[ix.creator]) body.push('作者：' + w[ix.creator]);
    if (w[ix.memo]) body.push(w[ix.memo]);
    var tags = [m[1]].concat((w[ix.tags] || '').split(/[、,]/)).map(function (x) { return x.trim(); }).filter(Boolean);
    list.push({ id: 'sk-' + w[ix.id], date: fin || '2026-12-02', kind: m[0], title: w[ix.title], rating: isNaN(rt) ? '' : Math.min(5, Math.max(1, Math.round(rt))), tags: tags.join('、'), memo: w[ix.note], body: body.join('\n'), imported: fin ? '' : '1' });
  }
  var n = saveMany_(list);
  Logger.log('入れた件数 ' + n + ' / 対象 ' + list.length + ' ' + JSON.stringify(cnt));
}
