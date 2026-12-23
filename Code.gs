const NAMA_SHEET = "Testimoni";
const KOLOM = ["nama","email","instansi","layanan","kepuasan","komunikasi","testimoni","saran","rekomendasi","izin"];

// Jalankan sekali untuk membuat tab dan judul kolom
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(NAMA_SHEET) || ss.insertSheet(NAMA_SHEET);
  if (sh.getLastRow() === 0) sh.appendRow(["waktu", ...KOLOM]);
  sh.setFrozenRows(1);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const p = e.parameter;
    if (p.situs) return balas(true); // jebakan bot
    const wajib = ["nama","email","layanan","kepuasan","komunikasi","testimoni","rekomendasi"];
    if (wajib.some(k => !p[k])) return balas(false);
    const baris = KOLOM.map(k => {
      const v = String(p[k] || "").slice(0, 2000);
      return /^[=+\-@]/.test(v) ? "'" + v : v; // cegah formula berbahaya
    });
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_SHEET)
      .appendRow([new Date(), ...baris]);
    return balas(true);
  } catch (err) {
    console.error(err);
    return balas(false);
  } finally {
    lock.releaseLock();
  }
}

function balas(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok }))
    .setMimeType(ContentService.MimeType.JSON);
}
