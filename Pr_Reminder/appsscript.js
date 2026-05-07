const SHEET_NAME = 'PR';

function doGet(e)  { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  const action   = e.parameter.action;
  const callback = e.parameter.callback; // JSONP support
  let result;

  try {
    if (action === 'getAll') {
      result = getAllPR();
    } else if (action === 'tambah') {
      const data = JSON.parse(e.parameter.data);
      result = tambahPR(data);
    } else if (action === 'hapus') {
      result = hapusPR(e.parameter.id);
    } else if (action === 'toggleDone') {
      result = toggleDone(e.parameter.id);
    } else {
      result = { error: 'Action tidak dikenal' };
    }
  } catch(err) {
    result = { error: err.message };
  }

  const json = JSON.stringify(result);

  // Kalau ada callback → kembalikan JSONP agar tidak kena CORS
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['id','judul','mapel','kelas','deadline','deskripsi','done','createdAt']);
  }
  return sheet;
}

function getAllPR() {
  const sheet = getSheet();
  const rows  = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  return rows.slice(1).map(function(r) {
    return {
      id:        String(r[0]),
      judul:     r[1],
      mapel:     r[2],
      kelas:     r[3],
      deadline:  r[4],
      deskripsi: r[5],
      done:      r[6] === true,
      createdAt: r[7]
    };
  });
}

function tambahPR(data) {
  const sheet = getSheet();
  sheet.appendRow([
    data.id, data.judul, data.mapel, data.kelas,
    data.deadline, data.deskripsi, false, data.createdAt
  ]);
  return { success: true };
}

function hapusPR(id) {
  const sheet = getSheet();
  const rows  = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  return { success: true };
}

function toggleDone(id) {
  const sheet = getSheet();
  const rows  = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      const curr = sheet.getRange(i + 1, 7).getValue();
      sheet.getRange(i + 1, 7).setValue(!curr);
      break;
    }
  }
  return { success: true };
}
