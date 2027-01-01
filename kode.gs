const DATABASES = {
  brand1: {
    name: 'Bolphis',
    spreadsheetId: 'YOUR_BRAND1_SPREADSHEET_ID'
  },
  brand2: {
    name: 'Risolna',
    spreadsheetId: 'YOUR_BRAND2_SPREADSHEET_ID'
  },
  brand3: {
    name: "Nano's Bakery",
    spreadsheetId: 'YOUR_BRAND3_SPREADSHEET_ID'
  }
};

// ── Entry point ───────────────────────────────────────────────
function doGet(e) {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Central CRM Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ── Internal: buka spreadsheet brand ─────────────────────────
function _ss(brandKey) {
  var db = DATABASES[brandKey];
  if (!db) throw new Error('Brand tidak valid: ' + brandKey);
  return SpreadsheetApp.openById(db.spreadsheetId);
}

// — Lock wrapper: cegah race condition saat 2 user edit bersamaan —
function _withLock_(fn) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000); // tunggu maks 15 detik
  } catch (e) {
    return { success: false, error: 'Sistem sedang sibuk, coba lagi sebentar.' };
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function _logHistory_(ss, customerId, tipe, catatan) {
  var sheet = ss.getSheetByName('Riwayat');
  if (!sheet) return; // aman kalau initSheets versi baru belum dijalankan
  sheet.appendRow([Utilities.getUuid(), String(customerId), new Date(), tipe, catatan || '']);
}

function _renderTemplate_(template, customer) {
  var text = String(template || '');
  text = text.replace(/\[nama\]|\{nama\}/gi, customer.nama || '');
  text = text.replace(/\[Sapaan\]\s?|\{Sapaan\}\s?/gi, '');
  return text.trim();
}

// — Cari baris customer by ID tanpa load seluruh sheet ke memori —
function _findRowIndexById_(sheet, id) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  var finder = sheet.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(String(id))
    .matchEntireCell(true);
  var cell = finder.findNext();
  return cell ? cell.getRow() : -1;
}

// ─────────────────────────────────────────────────────────────
//  getData
//  Ambil semua Customers + Templates dalam satu panggilan
// ─────────────────────────────────────────────────────────────
function getData(brandKey) {
  try {
    var ss = _ss(brandKey);

    // ── Customers ─────────────────────────
    var custSheet = ss.getSheetByName('Customers');
    var customers = [];
    if (custSheet && custSheet.getLastRow() > 1) {
      var rows = custSheet
        .getRange(2, 1, custSheet.getLastRow() - 1, 10)
        .getValues();
      rows.forEach(function(row) {
        if (!row[0]) return; // lewati baris kosong
        customers.push({
          id            : String(row[0]),
          waktuInput    : row[1] ? new Date(row[1]).toISOString() : '',
          nama          : String(row[2] || ''),
          wa            : String(row[3] || ''),
          alamat        : String(row[4] || ''),
          status        : String(row[5] || 'Follow Up'),
          jumlahFU      : parseInt(row[6]) || 0,
          terakhirKontak: row[7] ? new Date(row[7]).toISOString() : '',
          repeatCount   : parseInt(row[8]) || 0,
          historyNotes  : String(row[9] || '')
        });
      });
    }

    // ── Templates ─────────────────────────
    var tmplSheet = ss.getSheetByName('Templates');
    var templates = {};
    if (tmplSheet && tmplSheet.getLastRow() > 1) {
      var trows = tmplSheet
        .getRange(2, 1, tmplSheet.getLastRow() - 1, 2)
        .getValues();
      trows.forEach(function(row) {
        if (row[0]) templates[String(row[0])] = String(row[1] || '');
      });
    }

    return {
      success  : true,
      customers: customers,
      templates: templates,
      brandName: DATABASES[brandKey].name
    };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

// ─────────────────────────────────────────────────────────────
//  addCustomer
// ─────────────────────────────────────────────────────────────
function addCustomer(brandKey, nama, wa, alamat, status) {
  return _withLock_(function () {
    try {
      var ss = _ss(brandKey);
      var sheet = ss.getSheetByName('Customers');
      if (!sheet) throw new Error('Sheet Customers tidak ditemukan. Jalankan initSheets() terlebih dahulu.');

      var now = new Date();
      var id = Utilities.getUuid();

      sheet.appendRow([id, now, nama, wa, alamat, status, 0, now]);

      return {
        success: true,
        customer: {
          id: id,
          waktuInput: now.toISOString(),
          nama: nama,
          wa: wa,
          alamat: alamat,
          status: status,
          jumlahFU: 0,
          terakhirKontak: now.toISOString()
        }
      };
    } catch (e) {
      return { success: false, error: e.toString() };
    }
  });
}

function bulkAddCustomers(brandKey, dataArray) {
  return _withLock_(function () {
    try {
      var ss = _ss(brandKey);
      var sheet = ss.getSheetByName('Customers');
      var lastRow = sheet.getLastRow();

      var rowsToAdd = dataArray.map(function (item) {
        var now = new Date();
        var id = Utilities.getUuid();
        return [id, now, item.nama, item.wa, item.alamat, item.status, 0, now];
      });

      sheet.getRange(lastRow + 1, 1, rowsToAdd.length, 8).setValues(rowsToAdd);

      return { success: true, count: rowsToAdd.length };
    } catch (e) {
      return { success: false, error: e.toString() };
    }
  });
}

function updateCustomer(brandKey, id, newData) {
  return _withLock_(function () {
    try {
      var ss = _ss(brandKey);
      var sheet = ss.getSheetByName('Customers');
      var row = _findRowIndexById_(sheet, id);
      if (row === -1) return { success: false, error: 'ID tidak ditemukan' };

      sheet.getRange(row, 3).setValue(newData.nama);
      sheet.getRange(row, 4).setValue(newData.wa);
      sheet.getRange(row, 5).setValue(newData.alamat);
      sheet.getRange(row, 6).setValue(newData.status);
      sheet.getRange(row, 10).setValue(newData.catatan);

      return { success: true };
    } catch (e) {
      return { success: false, error: e.toString() };
    }
  });
}

function deleteCustomer(brandKey, id) {
  return _withLock_(function () {
    try {
      var ss = _ss(brandKey);
      var sheet = ss.getSheetByName('Customers');
      var row = _findRowIndexById_(sheet, id);
      if (row === -1) return { success: false, error: 'ID tidak ditemukan' };

      sheet.deleteRow(row);
      return { success: true };
    } catch (e) {
      return { success: false, error: e.toString() };
    }
  });
}

function updateFU(brandKey, customerId) {
  return _withLock_(function () {
    try {
      var ss = _ss(brandKey);
      var sheet = ss.getSheetByName('Customers');
      var row = _findRowIndexById_(sheet, customerId);
      if (row === -1) return { success: false, error: 'Customer tidak ditemukan (ID: ' + customerId + ')' };

      var newFU = (parseInt(sheet.getRange(row, 7).getValue()) || 0) + 1;
      sheet.getRange(row, 7).setValue(newFU);
      sheet.getRange(row, 8).setValue(new Date());

      return { success: true, newFU: newFU };
    } catch (e) {
      return { success: false, error: e.toString() };
    }
  });
}

function updateStatus(brandKey, customerId, newStatus) {
  return _withLock_(function () {
    try {
      var ss = _ss(brandKey);
      var sheet = ss.getSheetByName('Customers');
      var row = _findRowIndexById_(sheet, customerId);
      if (row === -1) return { success: false, error: 'Customer tidak ditemukan' };

      sheet.getRange(row, 6).setValue(newStatus);
      sheet.getRange(row, 8).setValue(new Date());

      if (newStatus === 'Closing') {
        _logHistory_(ss, customerId, 'closing', 'Status diubah menjadi Closing');
      }

      return { success: true };
    } catch (e) {
      return { success: false, error: e.toString() };
    }
  });
}

function addRepeatClosing(brandKey, customerId, catatan) {
  return _withLock_(function () {
    try {
      var ss = _ss(brandKey);
      var sheet = ss.getSheetByName('Customers');
      var row = _findRowIndexById_(sheet, customerId);
      if (row === -1) return { success: false, error: 'Customer tidak ditemukan' };

      var now = new Date();
      var currentRepeat = parseInt(sheet.getRange(row, 9).getValue()) || 0;
      var newRepeatCount = currentRepeat + 1;

      sheet.getRange(row, 9).setValue(newRepeatCount);
      sheet.getRange(row, 8).setValue(now);

      var oldNotes = sheet.getRange(row, 10).getValue() || '';
      var newNotes = (oldNotes ? oldNotes + '\n' : '') + '[' + now.toLocaleDateString('id-ID') + '] ' + catatan;
      sheet.getRange(row, 10).setValue(newNotes);

      _logHistory_(ss, customerId, 'repeat', catatan);

      return { success: true, newRepeatCount: newRepeatCount };
    } catch (e) {
      return { success: false, error: e.toString() };
    }
  });
}

function getHistory(brandKey, customerId) {
  try {
    var ss = _ss(brandKey);
    var sheet = ss.getSheetByName('Riwayat');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, history: [] };

    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
    var history = rows
      .filter(function (r) { return String(r[1]) === String(customerId); })
      .map(function (r) {
        return {
          id: r[0],
          tanggal: r[2] ? new Date(r[2]).toISOString() : '',
          tipe: r[3],
          catatan: r[4]
        };
      })
      .sort(function (a, b) { return new Date(b.tanggal) - new Date(a.tanggal); });

    return { success: true, history: history };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function buildWaMessage(brandKey, customerId, templateType) {
  try {
    var ss = _ss(brandKey);
    var custSheet = ss.getSheetByName('Customers');
    var row = _findRowIndexById_(custSheet, customerId);
    if (row === -1) return { success: false, error: 'Customer tidak ditemukan' };

    var rowData = custSheet.getRange(row, 1, 1, 10).getValues()[0];
    var customer = { id: rowData[0], nama: rowData[2], wa: rowData[3] };

    var tmplSheet = ss.getSheetByName('Templates');
    var tmplData = tmplSheet.getRange(2, 1, tmplSheet.getLastRow() - 1, 2).getValues();
    var templateText = '';
    tmplData.forEach(function (r) {
      if (String(r[0]) === String(templateType)) templateText = String(r[1] || '');
    });
    if (!templateText) return { success: false, error: 'Template tidak ditemukan: ' + templateType };

    var message = _renderTemplate_(templateText, customer);
    var waNumber = String(customer.wa).replace(/[^0-9]/g, '');
    var link = 'https://wa.me/' + waNumber + '?text=' + encodeURIComponent(message);

    return { success: true, wa: waNumber, nama: customer.nama, message: message, link: link };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getBroadcastList(brandKey, segment, templateType) {
  try {
    var ss = _ss(brandKey);
    var sheet = ss.getSheetByName('Customers');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, list: [] };

    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 10).getValues();

    var tmplSheet = ss.getSheetByName('Templates');
    var tmplData = tmplSheet.getRange(2, 1, tmplSheet.getLastRow() - 1, 2).getValues();
    var templateText = '';
    tmplData.forEach(function (r) {
      if (String(r[0]) === String(templateType)) templateText = String(r[1] || '');
    });
    if (!templateText) return { success: false, error: 'Template tidak ditemukan: ' + templateType };

    var list = rows
      .filter(function (r) {
        if (!r[0]) return false;
        if (segment === 'semua') return true;
        if (segment === 'followup') return String(r[5]).toLowerCase().indexOf('follow up') > -1;
        if (segment === 'closing') return String(r[5]) === 'Closing';
        if (segment === 'repeat') return (parseInt(r[8]) || 0) > 0;
        return true;
      })
      .map(function (r) {
        var customer = { id: r[0], nama: r[2], wa: r[3] };
        var message = _renderTemplate_(templateText, customer);
        var waNumber = String(r[3]).replace(/[^0-9]/g, '');
        return {
          id: customer.id,
          nama: customer.nama,
          wa: waNumber,
          message: message,
          link: 'https://wa.me/' + waNumber + '?text=' + encodeURIComponent(message)
        };
      });

    return { success: true, count: list.length, list: list };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function saveTemplates(brandKey, templates) {
  return _withLock_(function () {
    try {
      var ss = _ss(brandKey);
      var sheet = ss.getSheetByName('Templates');
      if (!sheet) throw new Error('Sheet Templates tidak ditemukan. Jalankan initSheets() terlebih dahulu.');

      if (sheet.getLastRow() > 1) {
        sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).clearContent();
      }

      var types = ['fu1', 'fu2', 'fu3', 'testi', 'retensi', 'repeat'];
      types.forEach(function (type, idx) {
        sheet.getRange(idx + 2, 1).setValue(type);
        sheet.getRange(idx + 2, 2).setValue(templates[type] || '');
      });

      return { success: true };
    } catch (e) {
      return { success: false, error: e.toString() };
    }
  });
}

// Jalankan sekali secara manual dari Apps Script Editor untuk setup awal
function initSheets() {
  var results = [];

  Object.keys(DATABASES).forEach(function(brandKey) {
    var info = DATABASES[brandKey];
    try {
      var ss = SpreadsheetApp.openById(info.spreadsheetId);

      var cust = ss.getSheetByName('Customers');
      if (!cust) {
        cust = ss.insertSheet('Customers');
        cust.getRange(1, 1, 1, 10).setValues([[
          'ID', 'Waktu Input', 'Nama', 'No WA',
          'Alamat Lengkap', 'Status', 'Jumlah FU', 'Terakhir Kontak',
          'Total Repeat', 'Riwayat Transaksi'
        ]]);
        cust.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#f3f4f6');
        results.push('✅ ' + info.name + ': Sheet Customers dibuat');
      } else {
        results.push('ℹ️  ' + info.name + ': Sheet Customers sudah ada, dilewati');
      }

      var tmpl = ss.getSheetByName('Templates');
      if (!tmpl) {
        tmpl = ss.insertSheet('Templates');
        tmpl.getRange(1, 1, 1, 2).setValues([['Tipe', 'Pesan']]);
        tmpl.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#f3f4f6');

        var defaults = [
          ['fu1',     'Halo [Sapaan] [Nama], saya dari tim ' + info.name + ' ingin follow up mengenai penawaran kami sebelumnya. Ada yang bisa kami bantu?'],
          ['fu2',     'Halo [Sapaan] [Nama], saya coba reach out lagi. Kalau ada pertanyaan soal produk kami jangan sungkan ya.'],
          ['fu3',     'Halo [Sapaan] [Nama], ini follow up terakhir dari kami. Silakan hubungi kapan saja bila membutuhkan.'],
          ['testi',   'Halo [Sapaan] [Nama], terima kasih sudah percaya pada kami! Boleh minta testimoninya?'],
          ['retensi', 'Halo [Sapaan] [Nama], kami punya promo spesial yang sayang dilewatkan. Mau tahu detailnya?'],
          ['repeat',  'Halo [Sapaan] [Nama], terima kasih sudah menjadi pelanggan loyal kami!']
        ];
        tmpl.getRange(2, 1, defaults.length, 2).setValues(defaults);
        results.push('✅ ' + info.name + ': Sheet Templates dibuat');
      } else {
        results.push('ℹ️  ' + info.name + ': Sheet Templates sudah ada, dilewati');
      }

      var riwayat = ss.getSheetByName('Riwayat');
      if (!riwayat) {
        riwayat = ss.insertSheet('Riwayat');
        riwayat.getRange(1, 1, 1, 5).setValues([['ID', 'CustomerID', 'Tanggal', 'Tipe', 'Catatan']]);
        riwayat.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#f3f4f6');
        results.push('✅ ' + info.name + ': Sheet Riwayat dibuat');
      } else {
        results.push('ℹ️  ' + info.name + ': Sheet Riwayat sudah ada, dilewati');
      }
    } catch (err) {
      results.push('❌ ' + info.name + ': ERROR — ' + err.toString());
    }
  });

  Logger.log('=== initSheets Results ===\n' + results.join('\n'));
}

function ensureTemplateType(brandKey, type, defaultText) {
  try {
    var ss = _ss(brandKey);
    var sheet = ss.getSheetByName('Templates');
    if (!sheet) return { success: false, error: 'Sheet Templates tidak ditemukan' };

    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(type)) return { success: true, info: 'Sudah ada, dilewati' };
    }

    sheet.appendRow([type, defaultText || '']);
    return { success: true, info: 'Ditambahkan' };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function dumpAllTemplates() {
  var results = [];
  Object.keys(DATABASES).forEach(function (brandKey) {
    var info = DATABASES[brandKey];
    results.push('══ ' + info.name + ' (' + brandKey + ') ══');
    try {
      var ss = SpreadsheetApp.openById(info.spreadsheetId);
      var sheet = ss.getSheetByName('Templates');
      if (!sheet || sheet.getLastRow() < 2) {
        results.push('(Sheet Templates kosong atau tidak ada)');
      } else {
        var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
        rows.forEach(function (r) {
          var preview = String(r[1] || '').substring(0, 60);
          results.push('  [' + r[0] + '] ' + preview + (String(r[1] || '').length > 60 ? '...' : ''));
        });
      }
    } catch (err) {
      results.push('ERROR: ' + err.toString());
    }
    results.push('');
  });
  Logger.log(results.join('\n'));
}
