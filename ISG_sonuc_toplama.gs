/**
 * KKD Sınavı – Sonuç Toplama (Google Apps Script)
 * Bu kod, sınav sonuçlarını bağlı olduğu Google E-Tablo'daki "Sonuçlar" sayfasına yazar.
 * Aynı sicil numarasıyla ikinci kez gönderilen sonuç kaydedilmez; ilk sonuç geçerlidir.
 */
const SAYFA = 'Sonuçlar';
const BASLIKLAR = ['Kayıt Zamanı', 'Adı Soyadı', 'Sicil No', 'Bölüm / Hat', 'Puan',
                   'Doğru', 'Yanlış', 'Boş', 'Cevaplar', 'Sınav Bitiş (telefon)', 'Cihaz'];

function sayfa_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SAYFA);
  if (!sh) {
    sh = ss.insertSheet(SAYFA);
    sh.appendRow(BASLIKLAR);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, BASLIKLAR.length).setFontWeight('bold').setBackground('#f4c430');
  }
  return sh;
}

function bul_(sh, no, ad) {
  const son = sh.getLastRow();
  if (son < 2) return null;
  const satirlar = sh.getRange(2, 1, son - 1, 10).getValues();
  for (const r of satirlar) {
    const eslesti = no ? String(r[2]).trim() === String(no).trim()
                       : String(r[1]).trim().toLocaleLowerCase('tr') === String(ad).trim().toLocaleLowerCase('tr');
    if (eslesti) return { puan: r[4], zaman: String(r[9] || r[0]) };
  }
  return null;
}

function cevap_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* Sınav açılırken: bu çalışan daha önce sınava girmiş mi? */
function doGet(e) {
  const p = e.parameter || {};
  const no = (p.no || '').trim(), ad = (p.ad || '').trim();
  if (!no && !ad) return cevap_({ ok: true, done: false });
  const k = bul_(sayfa_(), no, ad);
  return cevap_(k ? { ok: true, done: true, puan: k.puan, zaman: k.zaman } : { ok: true, done: false });
}

/* Sınav bitince: sonucu kaydet */
function doPost(e) {
  const kilit = LockService.getScriptLock();
  kilit.waitLock(15000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d.ad) return cevap_({ ok: false, error: 'Ad eksik' });
    const sh = sayfa_();
    const k = bul_(sh, d.no, d.ad);
    if (k) return cevap_({ ok: true, duplicate: true, puan: k.puan, zaman: k.zaman });
    sh.appendRow([new Date(), d.ad, d.no ? "'" + d.no : '', d.bolum || '', Number(d.puan),
                  d.dogru, d.yanlis, d.bos, d.cevaplar || '', d.zaman || '', d.cihaz || '']);
    return cevap_({ ok: true, saved: true });
  } catch (err) {
    return cevap_({ ok: false, error: String(err) });
  } finally {
    kilit.releaseLock();
  }
}
