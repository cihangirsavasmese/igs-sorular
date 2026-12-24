/**
 * Soru formu yanıtlarını bu E-Tablo'ya yazar.
 * Tabloya bağlı (Uzantılar > Apps Script) bir betiktir; yalnız bu tabloya erişir.
 * Yayın: Dağıt > Yeni dağıtım > Web uygulaması · Çalıştıran: Ben · Erişim: Herkes
 *
 * @OnlyCurrentDoc
 */

var SHEET_ANSWERS = 'Yanıtlar';   // her gönderim yeni bir sütun
var SHEET_LOG = 'Kayıt';          // her gönderimin ham hali, alt alta
var MAX_SUBMISSIONS = 100;        // bu kadar gönderimden sonra yenisi alınmaz
var MAX_ROWS = 60;                // bir gönderimdeki en çok satır
var MAX_CELL = 5000;              // tek yanıt için karakter sınırı
var MAX_BODY = 200000;            // gönderimin toplam karakter sınırı

function doGet() {
  return out({ ok: true, app: 'soru-formu' });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);

    var raw = (e && e.postData && e.postData.contents) || '';
    if (!raw || raw.length > MAX_BODY) return out({ ok: false, error: 'boyut' });
    var data = JSON.parse(raw);
    var rows = data && data.rows;
    if (!Array.isArray(rows) || !rows.length || rows.length > MAX_ROWS) return out({ ok: false, error: 'bicim' });

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SHEET_ANSWERS) || ss.insertSheet(SHEET_ANSWERS, 0);
    if (sh.getLastRow() === 0) setupAnswers(sh);

    var lastCol = Math.max(sh.getLastColumn(), 3);
    if (lastCol - 3 >= MAX_SUBMISSIONS) return out({ ok: false, error: 'dolu' });

    // Soru satırları: A sütunundaki numara anahtar. Yeni soru gelirse alta eklenir.
    var lastRow = sh.getLastRow();
    var keys = lastRow > 1
      ? sh.getRange(2, 1, lastRow - 1, 1).getDisplayValues().map(function (r) { return r[0]; })
      : [];
    var fresh = [];
    var answers = {};
    rows.forEach(function (r) {
      if (!Array.isArray(r)) return;
      var key = clean(r[0], 8);
      if (!key) return;
      if (keys.indexOf(key) === -1) {
        keys.push(key);
        fresh.push([key, clean(r[1], 80), clean(r[2], 300)]);
      }
      answers[key] = clean(r[3], MAX_CELL);
    });
    if (fresh.length) {
      sh.getRange(lastRow + 1, 1, fresh.length, 3).setNumberFormat('@').setValues(fresh);
    }

    // Bu gönderim: yeni sütun
    var col = lastCol + 1;
    var stamp = Utilities.formatDate(new Date(), 'Europe/Istanbul', 'dd.MM.yyyy HH:mm');
    var id = clean(data.id, 12);
    var column = [[stamp + (id ? ' · ' + id : '')]].concat(keys.map(function (k) { return [answers[k] || '']; }));
    sh.getRange(1, col, column.length, 1).setNumberFormat('@').setValues(column)
      .setWrap(true).setVerticalAlignment('top');
    sh.getRange(1, col).setFontWeight('bold');
    sh.setColumnWidth(col, 420);

    // Ham kayıt: bir şey ters giderse buradan toparlanır
    var log = ss.getSheetByName(SHEET_LOG) || ss.insertSheet(SHEET_LOG);
    if (log.getLastRow() === 0) {
      log.getRange(1, 1, 1, 3).setValues([['Zaman', 'Cihaz', 'Ham gönderim']]).setFontWeight('bold');
      log.setFrozenRows(1);
    }
    log.getRange(log.getLastRow() + 1, 1, 1, 3).setNumberFormat('@')
      .setValues([[stamp, id, raw.slice(0, 45000)]]);

    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err).slice(0, 120) });
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* kilit alınamamışsa bırakılacak bir şey yok */ }
  }
}

function setupAnswers(sh) {
  sh.getRange(1, 1, 1, 3).setValues([['No', 'Bölüm', 'Soru']]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  sh.setColumnWidth(1, 50);
  sh.setColumnWidth(2, 170);
  sh.setColumnWidth(3, 360);
  sh.getRange('A:C').setWrap(true).setVerticalAlignment('top');
}

/** Metni kırpar; formül gibi başlayan değerleri düz metne çevirir. */
function clean(v, max) {
  var s = String(v == null ? '' : v).replace(/\r\n?/g, '\n').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
