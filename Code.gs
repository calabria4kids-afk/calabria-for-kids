const SHEET_NAME = 'Codici';
const PDFS = {
  0: '1LpYqb1H9bxb6_HpXg3BipofXgREl2_Pa',
  1: '1GvDJ98WkXmrAhw6VNQ1IkX8qIuUIpQ0b',
  2: '1mzROhdZMtSAZi7_hqsO9-sqa3qdHESFA',
  3: '1098Lluz9f_suaQ3vxp2oMeq6wA46OjzA'
};
const NAMES = {
  0: 'Calabria-da-colorare.pdf',
  1: 'Calabria-da-colorare-Ep2-Sila.pdf',
  2: 'Calabria-da-colorare-Ep3-Tropea.pdf',
  3: 'Calabria-da-colorare-Ep4-Vibo.pdf'
};

function doGet(e) {
  const p = e.parameter || {};
  const out = ContentService.createTextOutput().setMimeType(ContentService.MimeType.JSON);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) {
      sh = ss.insertSheet(SHEET_NAME);
      sh.appendRow(['codice', 'album', 'stato', 'token', 'usato_il']);
    }
    const rows = sh.getDataRange().getValues();
    const idx = {};
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0]) idx[String(rows[i][0]).trim().toUpperCase()] = i + 1;
    }
    if (p.action === 'redeem') {
      const code = String(p.code || '').trim().toUpperCase();
      const r = idx[code];
      if (!r || rows[r - 1][2] === 'USATO') {
        return out.setContent(JSON.stringify({ ok: false, error: 'Codice non valido o già utilizzato' }));
      }
      const album = Number(rows[r - 1][1]);
      if (!(album in PDFS)) {
        return out.setContent(JSON.stringify({ ok: false, error: 'Album non configurato' }));
      }
      const token = Utilities.getUuid();
      sh.getRange(r, 3).setValue('USATO');
      sh.getRange(r, 4).setValue(token);
      sh.getRange(r, 5).setValue(new Date());
      return out.setContent(JSON.stringify({ ok: true, album: album, token: token, name: NAMES[album] }));
    }
    if (p.action === 'download') {
      const token = String(p.token || '').trim();
      let row = -1;
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][3] && String(rows[i][3]) === token) { row = i; break; }
      }
      if (row < 0) {
        return out.setContent(JSON.stringify({ ok: false, error: 'Download già effettuato o link scaduto' }));
      }
      const album = Number(rows[row][1]);
      sh.getRange(row + 1, 4).clearContent();
      const bytes = DriveApp.getFileById(PDFS[album]).getBlob().getBytes();
      return out.setContent(JSON.stringify({ ok: true, name: NAMES[album], data: Utilities.base64Encode(bytes) }));
    }
    return out.setContent(JSON.stringify({ ok: false, error: 'Azione non riconosciuta' }));
  } finally {
    lock.releaseLock();
  }
}

function generaCodici(quantita, album) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['codice', 'album', 'stato', 'token', 'usato_il']);
  }
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  for (let i = 0; i < (quantita || 10); i++) {
    let c = 'CFK-';
    for (let j = 0; j < 6; j++) c += chars.charAt(Math.floor(Math.random() * chars.length));
    sh.appendRow([c, album || 0, 'DISPONIBILE', '', '']);
  }
}
