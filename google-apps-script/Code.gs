/**
 * Wes – Influencer Takip
 * Google E-Tablo arka ucu. Bu kodu tablonun Uzantılar > Apps Script bölümüne yapıştırın.
 *
 * - Kayıtlar "Influencerlar" sayfasında, her influencer bir satır.
 * - Sayfa ekler, günceller, "Arşivde" işaretler veya siler.
 * - Silinen kaydın son hâli de "Gecmis" sayfasına yazılır.
 * - Her değişiklikten önceki hâl "Gecmis" sayfasına yazılır.
 * - Ekip şifresi "Ayarlar" sayfasının B1 hücresindedir; oradan değiştirilebilir.
 */

const SHEET_NAME = 'Influencerlar';
const HIST_NAME = 'Gecmis';
const SET_NAME = 'Ayarlar';
const DEFAULT_PASSWORD = 'atewes4465';

const FIELDS = ['id', 'ad', 'soyad', 'telefon', 'instagram', 'adres', 'boy', 'kilo', 'beden', 'urunler',
  'kargo', 'firma', 'takip', 'video', 'duzenli', 'notlar', 'arsiv', 'createdAt', 'updatedAt', 'eposta', 'barkod', 'foto', 'fotoKucuk'];
const HEADERS = ['ID', 'Ad', 'Soyad', 'Telefon', 'Instagram', 'Adres', 'Boy (cm)', 'Kilo (kg)', 'Beden', 'Gönderilen ürünler',
  'Kargo durumu', 'Kargo firması', 'Takip no', 'Video durumu', 'Düzenli çalışma', 'Notlar', 'Arşivde', 'Eklenme', 'Son güncelleme', 'E-posta', 'Barkod no', 'Fotoğraf parçası', 'Fotoğraf (küçük)'];
const EDITABLE = FIELDS.filter(f => !['id', 'createdAt', 'updatedAt', 'foto'].includes(f));
// Alıcı kartı fotoğrafı: büyük hâli gizli "Fotograflar" sayfasında parçalar hâlinde durur
// (hücre sınırı 50.000 karakter). Küçük önizleme ana sayfadaki "fotoKucuk" sütunundadır.
const PHOTO_NAME = 'Fotograflar';
const CHUNK = 45000;

function photoSheet_(ss) {
  let p = ss.getSheetByName(PHOTO_NAME);
  if (!p) {
    p = ss.insertSheet(PHOTO_NAME);
    p.getRange(1, 1, 1, 3).setValues([['Kayıt ID', 'Parça', 'Veri']]).setFontWeight('bold');
    p.setFrozenRows(1);
    p.hideSheet();
  }
  return p;
}
function photoRows_(p, id) {
  if (p.getLastRow() < 2) return [];
  return p.getRange(2, 1, p.getLastRow() - 1, 1).createTextFinder(String(id)).matchEntireCell(true)
    .findAll().map(c => c.getRow());
}
function photoDelete_(p, id) {
  photoRows_(p, id).sort((a, b) => b - a).forEach(r => p.deleteRow(r));
}
function photoWrite_(p, id, data) {
  photoDelete_(p, id);
  const parts = [];
  for (let i = 0; i < data.length; i += CHUNK) parts.push([String(id), String(parts.length), data.slice(i, i + CHUNK)]);
  if (!parts.length) return 0;
  const r = p.getLastRow() + 1;
  if (r + parts.length - 1 > p.getMaxRows()) p.insertRowsAfter(p.getMaxRows(), parts.length + 20);
  p.getRange(r, 1, parts.length, 3).setNumberFormat('@').setValues(parts);
  return parts.length;
}
function photoRead_(p, id) {
  return photoRows_(p, id).map(r => p.getRange(r, 2, 1, 2).getValues()[0])
    .sort((a, b) => Number(a[0]) - Number(b[0])).map(x => x[1]).join('');
}
// Not: yeni alanlar her zaman sona eklenir, böylece mevcut sütunlar kaymaz.

/** Eksik başlıkları (ör. sonradan eklenen E-posta sütunu) tabloya yazar. */
function ensureHeaders_(sh) {
  if (sh.getMaxColumns() < HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), HEADERS.length - sh.getMaxColumns());
  const cur = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  HEADERS.forEach((h, i) => {
    if (cur[i]) return;
    sh.getRange(1, i + 1).setValue(h).setFontWeight('bold').setBackground('#dfeae5');
    // Uzun barkod numaraları sayıya çevrilip bozulmasın diye yeni sütun metin biçiminde
    if (sh.getMaxRows() > 1) sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
  });
}

/** E-posta ve barkod hücrelerini metin biçiminde tutar (baştaki 0 ve uzun numaralar korunur). */
function textTail_(sh, rowNum) {
  const c = FIELDS.indexOf('eposta') + 1;
  sh.getRange(rowNum, c, 1, FIELDS.length - c + 1).setNumberFormat('@');
}

/**
 * TÜM KAYITLARI SİLER: Influencerlar ve Gecmis sayfalarındaki bütün satırlar.
 * Başlıklar ve Ayarlar (ekip şifresi) kalır. Geri alınamaz.
 * Apps Script'te üstteki listeden bu fonksiyonu seçip bir kez "Çalıştır"a basın.
 */
function tumVerileriSil() {
  const ss = SpreadsheetApp.getActive();
  [SHEET_NAME, HIST_NAME, PHOTO_NAME].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    const last = sh.getLastRow();
    if (last > 1) sh.deleteRows(2, last - 1);
  });
  const sh = ss.getSheetByName(SHEET_NAME);
  if (sh) ensureHeaders_(sh);
}

/** Tabloyu ilk kez hazırlar. Apps Script'te bir kez "Çalıştır" ile çalıştırın. */
function kurulum() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME, 0);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#dfeae5');
  sh.setFrozenRows(1);
  // Telefonun başındaki 0 kaybolmasın diye metin olarak sakla; tarihler tarih biçiminde.
  sh.getRange(2, 1, sh.getMaxRows() - 1, 17).setNumberFormat('@');
  sh.getRange(2, 18, sh.getMaxRows() - 1, 2).setNumberFormat('dd.mm.yyyy hh:mm');
  sh.setColumnWidth(1, 90);
  [6, 10, 16].forEach(c => sh.setColumnWidth(c, 260));

  let hist = ss.getSheetByName(HIST_NAME);
  if (!hist) hist = ss.insertSheet(HIST_NAME);
  hist.getRange(1, 1, 1, 4).setValues([['Zaman', 'Kayıt ID', 'İşlem', 'Değişiklikten önceki hâli']]).setFontWeight('bold');
  hist.setFrozenRows(1);

  let set = ss.getSheetByName(SET_NAME);
  if (!set) set = ss.insertSheet(SET_NAME);
  if (!set.getRange('B1').getValue()) {
    set.getRange('A1:B1').setValues([['Ekip şifresi', DEFAULT_PASSWORD]]);
    set.getRange('A3').setValue('Şifreyi değiştirmek için B1 hücresini düzenleyin. Ekip yeni şifreyle tekrar giriş yapar.');
  }
  const def = ss.getSheetByName('Sayfa1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 3) ss.deleteSheet(def);
}

function password_() {
  const set = SpreadsheetApp.getActive().getSheetByName(SET_NAME);
  return String((set && set.getRange('B1').getValue()) || DEFAULT_PASSWORD).trim();
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function rowToObj_(row) {
  const o = {};
  FIELDS.forEach((f, i) => {
    let v = row[i];
    if (v instanceof Date) v = v.getTime();
    if (f === 'arsiv') v = v === true || v === 'TRUE' || v === 'Evet';
    o[f] = v === undefined || v === null ? '' : v;
  });
  return o;
}

function readAll_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, FIELDS.length).getValues().map(rowToObj_).filter(o => o.id);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (String(p.key || '').trim() !== password_()) return json_({ ok: false, error: 'sifre' });
  if (p.foto) return json_({ ok: true, data: photoRead_(photoSheet_(SpreadsheetApp.getActive()), p.foto) });
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sh) return json_({ ok: false, error: 'kurulum' });
  ensureHeaders_(sh);
  return json_({ ok: true, items: readAll_(sh) });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'istek' }); }
  if (String(body.key || '').trim() !== password_()) return json_({ ok: false, error: 'sifre' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(SHEET_NAME);
    const hist = ss.getSheetByName(HIST_NAME);
    if (!sh) return json_({ ok: false, error: 'kurulum' });
    ensureHeaders_(sh);
    const item = body.item || {};
    const now = new Date();

    if (body.action === 'delete') {
      const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
      const idx = ids.indexOf(String(item.id || ''));
      if (!item.id || idx === -1) return json_({ ok: false, error: 'bulunamadi' });
      const rowNum = idx + 2;
      const old = sh.getRange(rowNum, 1, 1, FIELDS.length).getValues()[0];
      hist.appendRow([now, item.id, 'silindi', JSON.stringify(rowToObj_(old))]);
      sh.deleteRow(rowNum);
      photoDelete_(photoSheet_(ss), item.id);
      return json_({ ok: true, id: String(item.id) });
    }
    if (body.action !== 'save') return json_({ ok: false, error: 'istek' });

    if (item.id) {
      const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
      const idx = ids.indexOf(String(item.id));
      if (idx === -1) return json_({ ok: false, error: 'bulunamadi' });
      const rowNum = idx + 2;
      const range = sh.getRange(rowNum, 1, 1, FIELDS.length);
      const old = range.getValues()[0];
      const oldObj = rowToObj_(old);
      hist.appendRow([now, item.id, body.islem || 'duzenlendi', JSON.stringify(oldObj)]);
      const next = old.slice();
      EDITABLE.forEach(f => {
        if (Object.prototype.hasOwnProperty.call(item, f)) {
          const i = FIELDS.indexOf(f);
          next[i] = f === 'arsiv' ? (item[f] ? 'Evet' : '') : String(item[f] == null ? '' : item[f]);
        }
      });
      if (item.fotoData) next[FIELDS.indexOf('foto')] = String(photoWrite_(photoSheet_(ss), item.id, String(item.fotoData)));
      else if (item.fotoSil) {
        photoDelete_(photoSheet_(ss), item.id);
        next[FIELDS.indexOf('foto')] = '';
        next[FIELDS.indexOf('fotoKucuk')] = '';
      }
      next[FIELDS.indexOf('updatedAt')] = now;
      textTail_(sh, rowNum);
      range.setValues([next]);
      return json_({ ok: true, item: rowToObj_(next) });
    }

    const row = FIELDS.map(f => {
      if (f === 'id') return Utilities.getUuid().slice(0, 8);
      if (f === 'createdAt' || f === 'updatedAt') return now;
      if (f === 'arsiv' || f === 'foto') return '';
      return String(item[f] == null ? '' : item[f]);
    });
    if (item.fotoData) row[FIELDS.indexOf('foto')] = String(photoWrite_(photoSheet_(ss), row[0], String(item.fotoData)));
    const r = sh.getLastRow() + 1;
    if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
    sh.getRange(r, 1, 1, 17).setNumberFormat('@');
    sh.getRange(r, 18, 1, 2).setNumberFormat('dd.mm.yyyy hh:mm');
    textTail_(sh, r);
    sh.getRange(r, 1, 1, FIELDS.length).setValues([row]);
    hist.appendRow([now, row[0], 'eklendi', '']);
    return json_({ ok: true, item: rowToObj_(row) });
  } finally {
    lock.releaseLock();
  }
}
