/**
 * SitaRam Weddings — form receiver
 * Saves submissions into the Drive folder "SitaRam Weddings" + a Google Sheet.
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: Me
 *   Who has access: Anyone
 */

var ROOT_FOLDER_ID = '1QBRkKzcjmYieMKs6zDc0KI7scuVnceP6';
var SHEET_NAME = 'SitaRam Weddings — Form Responses';
var NOTIFY_EMAIL = 'abhishekhosamani522@gmail.com';
var FORM_TOKEN = 'sr-7f3c9d21a6b84e05';

function doGet() {
  return out({ ok: true, service: 'sitaram-weddings-form', alive: true });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return out({ ok: false, error: 'no-payload' });
    }

    var data = JSON.parse(e.postData.contents);
    if (String(data.token || '') !== FORM_TOKEN) {
      return out({ ok: false, error: 'unauthorized' });
    }

    var action = data.action || 'init';

    // ---------- 1. Create the submission folder + sheet row ----------
    if (action === 'init') {
      var root = DriveApp.getFolderById(ROOT_FOLDER_ID);
      var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH.mm');
      var folderName =
        (data.groomName || 'Groom') + ' & ' + (data.brideName || 'Bride') +
        ' — ' + (data.weddingDate || '') + ' (' + stamp + ')';
      var folder = root.createFolder(folderName);
      // we contact the couple and send their website on WhatsApp
      var whatsapp = String(data.whatsapp || '').replace(/[^\d+]/g, '').slice(0, 16);
      var waDigits = whatsapp.replace(/\D/g, '');
      var waLink = waDigits ? 'https://wa.me/' + (waDigits.length === 10 ? '91' + waDigits : waDigits) : '';

      var sheet = getSheet(root);
      sheet.appendRow([
        new Date(),
        data.groomName || '',
        data.brideName || '',
        data.weddingDate || '',
        data.venueLink || '',
        0,
        folder.getUrl(),
        folder.getId(),
        // WhatsApp is the last column so the older columns (and the 'done' photo
        // count lookup by Folder ID) keep their positions
        "'" + whatsapp
      ]);

      if (NOTIFY_EMAIL) {
        try {
          MailApp.sendEmail(
            NOTIFY_EMAIL,
            'New wedding form: ' + (data.groomName || '') + ' & ' + (data.brideName || ''),
            'A new form was submitted.\n\n' +
            'Groom: ' + (data.groomName || '') + '\n' +
            'Bride: ' + (data.brideName || '') + '\n' +
            'WhatsApp: ' + (whatsapp || '—') + (waLink ? '  (' + waLink + ')' : '') + '\n' +
            'Wedding date: ' + (data.weddingDate || '') + '\n' +
            'Venue link: ' + (data.venueLink || '') + '\n\n' +
            'Photos folder: ' + folder.getUrl() + '\n' +
            'Responses sheet: ' + sheet.getParent().getUrl()
          );
        } catch (mailErr) {}
      }

      return out({ ok: true, folderId: folder.getId(), folderUrl: folder.getUrl() });
    }

    // ---------- 2. Upload a batch of photos ----------
    if (action === 'photos') {
      var folder2 = DriveApp.getFolderById(data.folderId);
      var photos = data.photos || [];
      var saved = 0;

      for (var i = 0; i < photos.length; i++) {
        var p = photos[i] || {};
        var b64 = String(p.data || '');
        var comma = b64.indexOf(',');
        if (comma >= 0) b64 = b64.substring(comma + 1);
        if (!b64) continue;

        var name = p.name || ('photo-' + (saved + 1) + '.jpg');
        var blob = Utilities.newBlob(
          Utilities.base64Decode(b64),
          p.mimeType || 'image/jpeg',
          name
        );
        folder2.createFile(blob);
        saved++;
      }

      return out({ ok: true, saved: saved });
    }

    // ---------- 3. Final count update ----------
    if (action === 'done') {
      var sheet2 = getSheet(DriveApp.getFolderById(ROOT_FOLDER_ID));
      var values = sheet2.getDataRange().getValues();
      for (var r = values.length - 1; r >= 1; r--) {
        if (String(values[r][7] || '') === String(data.folderId || '')) {
          sheet2.getRange(r + 1, 6).setValue(Number(data.photoCount) || 0);
          break;
        }
      }
      return out({ ok: true });
    }

    return out({ ok: false, error: 'unknown-action' });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

function getSheet(rootFolder) {
  var files = rootFolder.getFilesByName(SHEET_NAME);
  var file = null;
  if (files.hasNext()) file = files.next();

  if (!file) {
    var ss = SpreadsheetApp.create(SHEET_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(rootFolder);
    var sheet = ss.getSheets()[0];
    sheet.appendRow(['Timestamp', 'Groom', 'Bride', 'Wedding date', 'Venue link', 'Photos', 'Folder', 'Folder ID', 'WhatsApp']);
    sheet.getRange(1, 1, 1, 9).setFontWeight('bold');
    sheet.setFrozenRows(1);
    return sheet;
  }

  var existing = SpreadsheetApp.open(file).getSheets()[0];
  // sheets created before the WhatsApp column existed: add its header once
  if (!existing.getRange(1, 9).getValue()) {
    existing.getRange(1, 9).setValue('WhatsApp').setFontWeight('bold');
  }
  return existing;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
