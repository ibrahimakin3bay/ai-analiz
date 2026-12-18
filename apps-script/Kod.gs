/**
 * AI ANALİZ – Arvento Teknik Performans Raporu anomali motoru (Apps Script v0.2)
 *
 * Akış: Gmail'e gelen Arvento raporu (xlsx) -> Google Sheet'e çevir -> marka/model grubu
 *       -> anomali bul -> kısa HTML mail + detay Excel eki
 *
 * Dosyalar: Kod.gs (bu dosya) + Panel.html (yönetim paneli)
 *
 * KURULUM (bir kez):
 *  1. (İsteğe bağlı) Sol menü "Hizmetler" (+) -> "Drive API": sadece yedek okuma yolu için.
 *  2. "+" -> HTML dosyası -> adı: Panel  -> Panel.html içeriğini yapıştır.
 *  3. Dağıt -> Yeni dağıtım -> Tür: Web uygulaması
 *        Şu kullanıcı olarak yürüt: Ben   |   Erişimi olanlar: Yalnızca ben
 *     Çıkan web uygulaması linki = yönetim paneli. Tüm ayarlar oradan yapılır.
 */

// ------------------------------------------------------------------ AYARLAR
// Buradakiler sadece varsayılan değerlerdir; panelden kaydedilen ayarlar bunların üzerine yazılır.
const VARSAYILAN = {
  GMAIL_SORGU: 'has:attachment filename:xlsx "Teknik Performans"',
  ISLENDI_ETIKETI: 'AI-Analiz-Islendi',
  ALICILAR: [],                          // [{ad, mail, aktif}]
  GONDEREN: '',                          // boşsa script sahibinin adresi
  GONDEREN_AD: 'AI ANALİZ',
  ANOMALI_YOKSA_MAIL_AT: false,
  TEST_DOSYA_ID: '',
  KLASOR_ID: '',                         // Drive'daki rapor klasörü (boşsa kullanılmaz)

  min_mesafe_km: 300,
  min_grup_arac: 5,
  robust_z_esik: 3.0,
  min_sapma_yuzde: 30,
  rolanti_oran_min_puan: 8,
  kritik_sapma_yuzde: 60,
  mail_max_satir: 5,
};

var AYAR = JSON.parse(JSON.stringify(VARSAYILAN));

function ayarYukle() {
  const kayitli = PropertiesService.getScriptProperties().getProperty('AYAR');
  AYAR = Object.assign(JSON.parse(JSON.stringify(VARSAYILAN)), kayitli ? JSON.parse(kayitli) : {});
  return AYAR;
}

function ayarYaz(yeni) {
  PropertiesService.getScriptProperties().setProperty('AYAR', JSON.stringify(yeni));
  AYAR = yeni;
}

const IS_MAKINESI_MARKA = ['JCB', 'HİDROMEK', 'HIDROMEK', 'CASE', 'CAT', 'CATERPILLAR',
  'HITACHI', 'BOBCAT', 'KOMATSU', 'VOLVO CE'];

const OPSIYONEL_KOLON = ['marka', 'model'];   // Arvento bazı raporlarda bu sütunları vermiyor

const KOLON = {
  'Plaka': 'plaka',
  'Mesafe (km)': 'km',
  'Toplam Yakıt Tüketimi (lt)': 'yakit',
  'Rölanti Tüketimi': 'rolanti_yakit',
  'Ortalama Yakıt Tüketimi (lt/100km)': 'lt100',
  'Araç Markası': 'marka',
  'Araç Modeli': 'model',
};

// ------------------------------------------------------------------ ÇALIŞMA GÜNLÜĞÜ (panelde görünür)
function gunlukEkle(tur, mesaj) {
  const pr = PropertiesService.getScriptProperties();
  const g = JSON.parse(pr.getProperty('GUNLUK') || '[]');
  g.unshift({ zaman: Utilities.formatDate(new Date(), 'Europe/Istanbul', 'dd.MM.yyyy HH:mm'), tur: tur, mesaj: String(mesaj).slice(0, 400) });
  pr.setProperty('GUNLUK', JSON.stringify(g.slice(0, 30)));
  (tur === 'HATA' ? console.error : console.log)(mesaj);
}

// ------------------------------------------------------------------ GİRİŞ NOKTALARI
/** Zamanlayıcı bunu çalıştırır: Gmail'deki ve Drive klasöründeki yeni raporları işler. */
function anaIslem() {
  ayarYukle();
  const raporlar = [];        // {okunan, bitince}
  if (AYAR.GMAIL_SORGU) gmaildenTopla(raporlar);
  if (AYAR.KLASOR_ID) klasordenTopla(raporlar);
  if (!raporlar.length) { gunlukEkle('BİLGİ', 'Yeni rapor yok.'); return 0; }

  // Önce eski dönemler: marka/model hafızası eski raporlardan öğrenilip yenilerde kullanılır
  raporlar.sort(function (a, b) { return a.okunan.sira < b.okunan.sira ? -1 : 1; });
  raporlar.forEach(function (r) { kartlariGuncelle(r.okunan); });

  let islenen = 0;
  raporlar.forEach(function (r) {
    try {
      analizEtVeGonder(r.okunan);
      islenen++;
      r.bitince(true);
    } catch (e) {
      gunlukEkle('HATA', r.okunan.ad + ': ' + e.message);
      r.bitince(false);
    }
  });
  return islenen;
}

function gmaildenTopla(raporlar) {
  const etiket = etiketAl(AYAR.ISLENDI_ETIKETI);
  const hataEtiketi = etiketAl(AYAR.ISLENDI_ETIKETI + '-Hata');
  const sorgu = AYAR.GMAIL_SORGU + ' -label:' + AYAR.ISLENDI_ETIKETI + ' -label:' + AYAR.ISLENDI_ETIKETI + '-Hata';
  GmailApp.search(sorgu, 0, 10).forEach(function (t) {
    let bekleyen = 0, hata = false;
    const bitti = function (ok) { if (!ok) hata = true; if (--bekleyen === 0) t.addLabel(hata ? hataEtiketi : etiket); };
    t.getMessages().forEach(function (m) {
      m.getAttachments().forEach(function (ek) {
        if (!/\.xlsx?$/i.test(ek.getName())) return;
        try {
          raporlar.push({ okunan: raporuOku(ek.copyBlob(), ek.getName()), bitince: bitti });
          bekleyen++;
        } catch (e) {
          hata = true;
          gunlukEkle('HATA', '"' + m.getSubject() + '" / ' + ek.getName() + ' okunamadı: ' + e.message);
        }
      });
    });
    if (!bekleyen) t.addLabel(hata ? hataEtiketi : etiket);
  });
}

const MAX_DOSYA_PER_CALISMA = 6;   // Apps Script 6 dk sınırı için

function klasordenTopla(raporlar) {
  const pr = PropertiesService.getScriptProperties();
  const islenen = JSON.parse(pr.getProperty('ISLENEN_DOSYALAR') || '[]');
  let klasor;
  try { klasor = DriveApp.getFolderById(AYAR.KLASOR_ID); }
  catch (e) { gunlukEkle('HATA', 'Rapor klasörü açılamadı – linki kontrol edin.'); return; }

  const it = klasor.getFiles();
  let sayac = 0;
  while (it.hasNext() && sayac < MAX_DOSYA_PER_CALISMA) {
    const f = it.next();
    if (!raporDosyasiMi(f) || islenen.indexOf(f.getId()) >= 0) continue;
    sayac++;
    const id = f.getId();
    const isaretle = function () {
      const l = JSON.parse(pr.getProperty('ISLENEN_DOSYALAR') || '[]');
      l.push(id);
      pr.setProperty('ISLENEN_DOSYALAR', JSON.stringify(l.slice(-300)));
    };
    try {
      raporlar.push({ okunan: driveDosyasiOku(f), bitince: isaretle });
    } catch (e) {
      gunlukEkle('HATA', f.getName() + ' okunamadı: ' + e.message);
      isaretle();
    }
  }
  if (it.hasNext()) gunlukEkle('BİLGİ', 'Klasörde işlenmemiş başka raporlar da var; bir sonraki çalışmada işlenecek.');
}

function etiketAl(ad) {
  return GmailApp.getUserLabelByName(ad) || GmailApp.createLabel(ad);
}

/** Test: Drive'daki bir Arvento xlsx dosyasıyla çalıştırır (dosya ID'si panelden girilir). */
function testDrivedanCalistir() {
  ayarYukle();
  if (!AYAR.TEST_DOSYA_ID) throw new Error('Test dosyası ID’si boş. Panelden gir.');
  let f;
  try { f = DriveApp.getFileById(AYAR.TEST_DOSYA_ID); } catch (e) { f = null; }
  if (!f || f.getMimeType() === MIME_KLASOR) {
    // Klasör linki verilmiş: klasördeki tüm raporları (işlenmiş olsalar da) sırayla test et
    let klasor;
    try { klasor = DriveApp.getFolderById(AYAR.TEST_DOSYA_ID); }
    catch (e) { throw new Error('Test linkindeki dosya/klasör açılamadı.'); }
    const okunanlar = [];
    const it = klasor.getFiles();
    while (it.hasNext() && okunanlar.length < MAX_DOSYA_PER_CALISMA) {
      const d = it.next();
      if (!raporDosyasiMi(d)) continue;
      try { okunanlar.push(driveDosyasiOku(d)); }
      catch (e) { gunlukEkle('HATA', d.getName() + ' okunamadı: ' + e.message); }
    }
    if (!okunanlar.length) throw new Error('Klasörde okunabilen rapor bulunamadı.');
    okunanlar.sort(function (a, b) { return a.sira < b.sira ? -1 : 1; });
    okunanlar.forEach(kartlariGuncelle);
    okunanlar.forEach(analizEtVeGonder);
    return;
  }
  const okunan = driveDosyasiOku(f);
  kartlariGuncelle(okunan);
  analizEtVeGonder(okunan);
}

// ------------------------------------------------------------------ ANA AKIŞ
function aktifAlicilar() {
  return (AYAR.ALICILAR || []).filter(function (a) { return a.aktif !== false && a.mail; })
    .map(function (a) { return a.mail; });
}

function analizEtVeGonder(okunan) {
  const tamamlanan = kartlariUygula(okunan);
  const araclar = anomaliBul(temizle(okunan.satirlar));
  if (tamamlanan) gunlukEkle('BİLGİ', okunan.ad + ': marka/model sütunu yok, ' + tamamlanan +
    ' aracın marka/modeli önceki raporlardan tamamlandı.');
  const ozet = { donem: okunan.donem, araclar: araclar };
  const anomaliler = araclar.filter(function (a) { return a.anomali; });

  if (!anomaliler.length && !AYAR.ANOMALI_YOKSA_MAIL_AT) {
    gunlukEkle('BİLGİ', okunan.donem + ': anomali yok, mail atılmadı.');
    return;
  }
  const alicilar = aktifAlicilar();
  if (!alicilar.length) throw new Error('Panelde aktif alıcı yok – mail gönderilemedi.');
  const mail = mailOlustur(ozet);
  const ekXlsx = detayExcel(ozet);
  const secenek = { htmlBody: mail.html, name: AYAR.GONDEREN_AD, attachments: [ekXlsx] };
  if (AYAR.GONDEREN) secenek.from = AYAR.GONDEREN;
  GmailApp.sendEmail(alicilar.join(','), mail.konu, 'HTML destekleyen bir istemciyle açın.', secenek);
  gunlukEkle('GÖNDERİLDİ', mail.konu + ' → ' + alicilar.join(', '));
}

// ------------------------------------------------------------------ ARAÇ KARTLARI (plaka -> marka/model hafızası)
// Marka/model sütunu olan her rapordan öğrenilir; sütunu olmayan raporlarda boşluklar buradan doldurulur.
const KART_PARCA = 8000;

function kartlariOku() {
  const pr = PropertiesService.getScriptProperties();
  const n = Number(pr.getProperty('KART_N') || 0);
  let json = '';
  for (let i = 0; i < n; i++) json += pr.getProperty('KART_' + i) || '';
  try { return json ? JSON.parse(json) : {}; } catch (e) { return {}; }
}

function kartlariYaz(kart) {
  const pr = PropertiesService.getScriptProperties();
  const json = JSON.stringify(kart);
  const eski = Number(pr.getProperty('KART_N') || 0);
  const yeni = {};
  let n = 0;
  for (let i = 0; i < json.length; i += KART_PARCA) yeni['KART_' + (n++)] = json.slice(i, i + KART_PARCA);
  yeni.KART_N = String(n);
  pr.setProperties(yeni);
  for (let i = n; i < eski; i++) pr.deleteProperty('KART_' + i);
}

function plakaAnahtar(p) { return String(p).replace(/\s+/g, '').toLocaleUpperCase('tr-TR'); }

function kartlariGuncelle(okunan) {
  if (!okunan.markaKolonuVar) return 0;
  const kart = kartlariOku();
  let degisen = 0;
  okunan.satirlar.forEach(function (a) {
    if (!a.marka || !a.model) return;
    const deger = a.marka + '|' + a.model, k = plakaAnahtar(a.plaka);
    if (kart[k] !== deger) { kart[k] = deger; degisen++; }
  });
  if (degisen) kartlariYaz(kart);
  return degisen;
}

function kartlariUygula(okunan) {
  const eksik = okunan.satirlar.filter(function (a) { return !a.marka || !a.model; });
  if (!eksik.length) return 0;
  const kart = kartlariOku();
  let n = 0;
  eksik.forEach(function (a) {
    const v = kart[plakaAnahtar(a.plaka)];
    if (v) { const p = v.split('|'); a.marka = p[0]; a.model = p[1]; n++; }
  });
  return n;
}

// ------------------------------------------------------------------ YÖNETİM PANELİ (web uygulaması)
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Panel')
    .setTitle('AI ANALİZ – Yönetim Paneli')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function panelVerisi() {
  ayarYukle();
  let takmaAdlar = [];
  try { takmaAdlar = GmailApp.getAliases(); } catch (e) {}
  const tetik = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'anaIslem'; });
  const pr = PropertiesService.getScriptProperties();
  return {
    ayar: AYAR,
    sahip: Session.getEffectiveUser().getEmail(),
    takmaAdlar: takmaAdlar,
    zamanlayici: tetik.length ? { aktif: true, saat: Number(pr.getProperty('ZAMAN_SAAT') || 8) } : { aktif: false },
    gunluk: JSON.parse(pr.getProperty('GUNLUK') || '[]'),
    kartSayisi: Object.keys(kartlariOku()).length,
    islenenDosya: JSON.parse(pr.getProperty('ISLENEN_DOSYALAR') || '[]').length,
    klasorAdi: klasorAdi(),
  };
}

function klasorAdi() {
  if (!AYAR.KLASOR_ID) return '';
  try { return DriveApp.getFolderById(AYAR.KLASOR_ID).getName(); } catch (e) { return '(erişilemiyor)'; }
}

function panelIslenenleriSifirla() {
  PropertiesService.getScriptProperties().deleteProperty('ISLENEN_DOSYALAR');
  gunlukEkle('BİLGİ', 'İşlenen dosya listesi sıfırlandı; klasördeki raporlar yeniden işlenecek.');
  return panelVerisi();
}

function panelAyarKaydet(gelen) {
  ayarYukle();
  const yeni = Object.assign({}, AYAR);
  ['GMAIL_SORGU', 'GONDEREN', 'GONDEREN_AD', 'TEST_DOSYA_ID', 'KLASOR_ID'].forEach(function (k) {
    if (k in gelen) yeni[k] = String(gelen[k] || '').trim();
  });
  if ('ANOMALI_YOKSA_MAIL_AT' in gelen) yeni.ANOMALI_YOKSA_MAIL_AT = !!gelen.ANOMALI_YOKSA_MAIL_AT;
  ['min_mesafe_km', 'min_grup_arac', 'robust_z_esik', 'min_sapma_yuzde', 'rolanti_oran_min_puan',
    'kritik_sapma_yuzde', 'mail_max_satir'].forEach(function (k) {
    if (k in gelen) {
      const n = Number(gelen[k]);
      if (isNaN(n) || n < 0) throw new Error('Geçersiz değer: ' + k);
      yeni[k] = n;
    }
  });
  if (!yeni.GMAIL_SORGU && !yeni.KLASOR_ID) throw new Error('Gmail sorgusu ve rapor klasörünün ikisi birden boş olamaz.');
  if (yeni.KLASOR_ID) {
    try { DriveApp.getFolderById(yeni.KLASOR_ID).getName(); }
    catch (e) { throw new Error('Rapor klasörü bulunamadı – linki kontrol edin.'); }
  }
  ayarYaz(yeni);
  return panelVerisi();
}

const MAIL_RE = /^[^\s@,;'"<>]+@[^\s@,;'"<>]+\.[^\s@,;'"<>]+$/;

function panelAliciEkle(ad, mail) {
  ayarYukle();
  mail = String(mail || '').trim().toLowerCase();
  if (!MAIL_RE.test(mail)) throw new Error('Geçersiz mail adresi: ' + mail);
  const liste = AYAR.ALICILAR || [];
  if (liste.some(function (a) { return a.mail === mail; })) throw new Error('Bu adres zaten listede.');
  liste.push({ ad: String(ad || '').trim(), mail: mail, aktif: true });
  AYAR.ALICILAR = liste;
  ayarYaz(AYAR);
  return panelVerisi();
}

function panelAliciSil(mail) {
  ayarYukle();
  AYAR.ALICILAR = (AYAR.ALICILAR || []).filter(function (a) { return a.mail !== mail; });
  ayarYaz(AYAR);
  return panelVerisi();
}

function panelAliciAktiflik(mail, aktif) {
  ayarYukle();
  (AYAR.ALICILAR || []).forEach(function (a) { if (a.mail === mail) a.aktif = !!aktif; });
  ayarYaz(AYAR);
  return panelVerisi();
}

function panelZamanlayici(aktif, saat) {
  ScriptApp.getProjectTriggers().forEach(function (tr) {
    if (tr.getHandlerFunction() === 'anaIslem') ScriptApp.deleteTrigger(tr);
  });
  if (aktif) {
    saat = Math.max(0, Math.min(23, Number(saat) || 8));
    ScriptApp.newTrigger('anaIslem').timeBased().everyDays(1).atHour(saat).inTimezone('Europe/Istanbul').create();
    PropertiesService.getScriptProperties().setProperty('ZAMAN_SAAT', String(saat));
    gunlukEkle('BİLGİ', 'Otomatik kontrol açıldı: her gün ' + saat + ':00 civarı.');
  } else {
    gunlukEkle('BİLGİ', 'Otomatik kontrol kapatıldı.');
  }
  return panelVerisi();
}

function panelSimdiCalistir() {
  const n = anaIslem();
  return { islenen: n, veri: panelVerisi() };
}

function panelTestDosyasi() {
  try {
    testDrivedanCalistir();
  } catch (e) {
    gunlukEkle('HATA', 'Test: ' + e.message);
    throw e;
  }
  return panelVerisi();
}

function panelTestMaili() {
  ayarYukle();
  const alicilar = aktifAlicilar();
  if (!alicilar.length) throw new Error('Aktif alıcı yok.');
  const secenek = { name: AYAR.GONDEREN_AD, htmlBody:
    '<div style="font-family:Segoe UI,Arial;color:#1b2a41"><b>AI ANALİZ</b> test maili.<br>' +
    'Bu adres uyarı listesine eklendi; anomali bulunduğunda buraya kısa özet gelecek.</div>' };
  if (AYAR.GONDEREN) secenek.from = AYAR.GONDEREN;
  GmailApp.sendEmail(alicilar.join(','), 'AI ANALİZ – test maili', 'AI ANALİZ test maili', secenek);
  gunlukEkle('GÖNDERİLDİ', 'Test maili → ' + alicilar.join(', '));
  return panelVerisi();
}

// ------------------------------------------------------------------ 1. OKUMA
const MIME_KLASOR = 'application/vnd.google-apps.folder';
const MIME_ESHEET = 'application/vnd.google-apps.spreadsheet';

function raporDosyasiMi(f) {
  return /\.xlsx?$/i.test(f.getName()) || f.getMimeType() === MIME_ESHEET;
}

/** Drive dosyası: xlsx ise kendimiz okuruz, Google E-Tablo ise doğrudan açarız. */
function driveDosyasiOku(f) {
  const tur = f.getMimeType();
  if (tur === MIME_ESHEET) {
    const sayfalar = SpreadsheetApp.openById(f.getId()).getSheets().map(function (sh) {
      return { ad: sh.getName(), veri: sh.getDataRange().getValues() };
    });
    return raporuOku(null, f.getName(), sayfalar);
  }
  if (tur === MIME_KLASOR) throw new Error('Bu bir klasör; klasör linkini "Rapor Kaynağı" bölümüne yapıştırın.');
  try {
    return raporuOku(f.getBlob(), f.getName());
  } catch (e) {
    throw new Error(e.message + ' [dosya türü: ' + tur + ', boyut: ' + f.getSize() + ' bayt]');
  }
}

function raporuOku(blob, ad, hazirSayfalar) {
  // 1) Kendi xlsx okuyucumuz (Arvento dosyaları Google dönüştürücüsünde hata verebiliyor)
  // 2) Olmazsa yedek: Drive API ile Google Sheet'e çevirip oku
  let sayfalar = hazirSayfalar;
  if (!sayfalar) try {
    sayfalar = xlsxOku(blob);
  } catch (e1) {
    if (typeof Drive === 'undefined') throw new Error('Dosya okunamadı: ' + e1.message);
    try { sayfalar = sheetCevirOku(blob, ad); }
    catch (e2) { throw new Error('Dosya okunamadı: ' + e1.message + ' / ' + e2.message); }
  }

  // Tüm sayfalarda "Plaka" başlığını ara (boşluk / büyük-küçük harf farkına duyarsız)
  let veri = null, h = -1;
  for (let i = 0; i < sayfalar.length && h < 0; i++) {
    const idxBas = sayfalar[i].veri.findIndex(function (r) {
      return r.some(function (c) { return norm(c) === 'plaka'; });
    });
    if (idxBas >= 0) { veri = sayfalar[i].veri; h = idxBas; }
  }
  if (h < 0) {
    // Teşhis için ne geldiğini günlüğe yaz
    sayfalar.forEach(function (sp) {
      console.log('Sayfa "' + sp.ad + '" ilk satırlar: ' +
        JSON.stringify(sp.veri.slice(0, 5).map(function (r) { return r.slice(0, 8); })));
    });
    throw new Error('"Plaka" sütunu bulunamadı – bu ek bir Arvento Teknik Performans Raporu değil gibi görünüyor.');
  }

  const donem = donemBul(veri, h);
  const basliklar = veri[h].map(norm);
  const idx = {};
  Object.keys(KOLON).forEach(function (k) {
    const i = basliklar.indexOf(norm(k));
    if (i < 0 && OPSIYONEL_KOLON.indexOf(KOLON[k]) < 0)
      throw new Error('Sütun yok: ' + k + ' | Bulunan başlıklar: ' + basliklar.join(' / '));
    idx[KOLON[k]] = i;
  });
  const hucre = function (s, alan) { return idx[alan] >= 0 ? String(s[idx[alan]]).trim().toLocaleUpperCase('tr-TR') : ''; };

  const satirlar = [];
  for (let r = h + 1; r < veri.length; r++) {
    const s = veri[r];
    const plaka = String(s[idx.plaka]).trim();
    if (!plaka) continue; // alttaki toplam satırı
    satirlar.push({
      plaka: plaka,
      km: sayi(s[idx.km]),
      yakit: sayi(s[idx.yakit]),
      rolanti_yakit: sayi(s[idx.rolanti_yakit]),
      lt100: sayi(s[idx.lt100]),
      marka: hucre(s, 'marka'),
      model: hucre(s, 'model'),
    });
  }
  const m = donem.match(/(\d{2})\.(\d{2})\.(\d{4})/);
  return { donem: donem, sira: m ? m[3] + m[2] + m[1] : '99999999', satirlar: satirlar,
           markaKolonuVar: idx.marka >= 0 && idx.model >= 0, ad: ad };
}

// ------------------------------------------------------------------ XLSX OKUYUCU (Drive API gerektirmez)
function xlsxOku(blob) {
  const zipBlob = blob.copyBlob ? blob.copyBlob() : blob;
  zipBlob.setContentType('application/zip');
  const dosyalar = {};
  let parcalar;
  try { parcalar = Utilities.unzip(zipBlob); }
  catch (e) { throw new Error('Dosya zip/xlsx değil (' + (blob.getContentType ? blob.getContentType() : '?') + ')'); }
  parcalar.forEach(function (f) { dosyalar[f.getName().replace(/\\/g, '/').replace(/^\//, '').toLowerCase()] = f; });
  const metin = function (yol) {
    const f = dosyalar[String(yol).toLowerCase()];
    return f ? f.getDataAsString('UTF-8').replace(/^\uFEFF/, '') : '';
  };
  if (!dosyalar['xl/workbook.xml'])
    throw new Error('Geçerli bir xlsx değil (içerik: ' + Object.keys(dosyalar).slice(0, 6).join(', ') + ')');

  // ortak metinler
  const ortak = [];
  const sst = metin('xl/sharedStrings.xml');
  sst.replace(/<si\b[^>]*>([\s\S]*?)<\/si>/g, function (_, ic) {
    let t = '';
    ic.replace(/<t\b[^>]*>([\s\S]*?)<\/t>/g, function (__, x) { t += x; return ''; });
    ortak.push(xmlCoz(t));
    return '';
  });

  // sayfa listesi ve dosya yolları
  const iliski = {};
  metin('xl/_rels/workbook.xml.rels').replace(/<Relationship\b([^>]*)\/?>/g, function (_, at) {
    const id = (at.match(/\bId="([^"]*)"/) || [])[1], hedef = (at.match(/\bTarget="([^"]*)"/) || [])[1];
    if (id && hedef) iliski[id] = hedef.charAt(0) === '/' ? hedef.slice(1) : 'xl/' + hedef.replace(/^\.\//, '');
    return '';
  });
  const sayfalar = [];
  metin('xl/workbook.xml').replace(/<sheet\b([^>]*)\/?>/g, function (_, at) {
    const ad = xmlCoz((at.match(/\bname="([^"]*)"/) || [])[1] || '');
    const rid = (at.match(/\br:id="([^"]*)"/) || [])[1];
    const yol = iliski[rid] || 'xl/worksheets/sheet' + (sayfalar.length + 1) + '.xml';
    sayfalar.push({ ad: ad, veri: sayfaOku(metin(yol), ortak) });
    return '';
  });
  if (!sayfalar.length) throw new Error('xlsx içinde sayfa bulunamadı');
  return sayfalar;
}

function sayfaOku(xml, ortak) {
  const veri = [];
  let sonrakiSatir = 0;
  xml.replace(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g, function (_, rat, ic) {
    const rm = rat.match(/\br="(\d+)"/);
    const ri = rm ? Number(rm[1]) - 1 : sonrakiSatir;
    sonrakiSatir = ri + 1;
    const satir = [];
    let sonrakiSutun = 0;
    (ic || '').replace(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, function (__, cat, cic) {
      const ref = (cat.match(/\br="([A-Z]+)\d*"/) || [])[1];
      const ci = ref ? sutunNo(ref) : sonrakiSutun;
      sonrakiSutun = ci + 1;
      const tur = (cat.match(/\bt="([^"]*)"/) || [])[1] || 'n';
      const v = ((cic || '').match(/<v\b[^>]*>([\s\S]*?)<\/v>/) || [])[1];
      let deger = '';
      if (tur === 's') deger = v !== undefined ? (ortak[Number(v)] || '') : '';
      else if (tur === 'inlineStr') {
        let t = '';
        (cic || '').replace(/<t\b[^>]*>([\s\S]*?)<\/t>/g, function (___, x) { t += x; return ''; });
        deger = xmlCoz(t);
      }
      else if (tur === 'str' || tur === 'e') deger = v !== undefined ? xmlCoz(v) : '';
      else if (tur === 'b') deger = v === '1';
      else if (v !== undefined && v !== '') { const n = Number(v); deger = isNaN(n) ? xmlCoz(v) : n; }
      satir[ci] = deger;
      return '';
    });
    for (let i = 0; i < satir.length; i++) if (satir[i] === undefined) satir[i] = '';
    veri[ri] = satir;
    return '';
  });
  for (let i = 0; i < veri.length; i++) if (!veri[i]) veri[i] = [];
  return veri;
}

function sutunNo(harf) {
  let n = 0;
  for (let i = 0; i < harf.length; i++) n = n * 26 + (harf.charCodeAt(i) - 64);
  return n - 1;
}

function xmlCoz(s) {
  return String(s).replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, function (m, k) {
    const kl = k.toLowerCase();
    if (kl === 'amp') return '&'; if (kl === 'lt') return '<'; if (kl === 'gt') return '>';
    if (kl === 'quot') return '"'; if (kl === 'apos') return "'";
    return String.fromCodePoint(kl.charAt(1) === 'x' ? parseInt(kl.slice(2), 16) : parseInt(kl.slice(1), 10));
  });
}

/** Yedek yol: Drive API ile Google Sheet'e çevirip okur. */
function sheetCevirOku(blob, ad) {
  const sheetTuru = 'application/vnd.google-apps.spreadsheet';
  const b = blob.copyBlob ? blob.copyBlob() : blob;
  b.setContentType(/\.xls$/i.test(ad) ? 'application/vnd.ms-excel'
    : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  const gecici = Drive.Files.create
    ? Drive.Files.create({ name: 'tmp_' + ad, mimeType: sheetTuru }, b)
    : Drive.Files.insert({ title: 'tmp_' + ad, mimeType: sheetTuru }, b, { convert: true });
  try {
    return SpreadsheetApp.openById(gecici.id).getSheets().map(function (sh) {
      return { ad: sh.getName(), veri: sh.getDataRange().getValues() };
    });
  } finally {
    DriveApp.getFileById(gecici.id).setTrashed(true);
  }
}

function norm(v) {
  return String(v === null || v === undefined ? '' : v)
    .replace(/[\s\u00a0]+/g, ' ').trim()
    .replace(/[İIı]/g, 'i').toLowerCase()            // Türkçe I/İ karışıklığına dayanıklı
    .replace(/ş/g, 's').replace(/ğ/g, 'g').replace(/ü/g, 'u')
    .replace(/ö/g, 'o').replace(/ç/g, 'c').replace(/\u0307/g, '');
}

function donemBul(veri, h) {
  for (let r = 0; r < h; r++) {
    for (let c = 0; c < veri[r].length; c++) {
      const m = String(veri[r][c]).match(/(\d{2}\.\d{2}\.\d{4}).*?-\s*(\d{2}\.\d{2}\.\d{4})/);
      if (m) return m[1] + ' – ' + m[2];
    }
  }
  return 'Bilinmiyor';
}

function sayi(v) {
  if (v === '' || v === null || v === undefined) return null;
  const n = typeof v === 'number' ? v : parseFloat(String(v).replace(',', '.'));
  return isNaN(n) ? null : n;
}

// ------------------------------------------------------------------ 2. TEMİZLEME
function temizle(araclar) {
  araclar.forEach(function (a) {
    a.durum = 'Analiz edildi';
    a.is_makinesi = IS_MAKINESI_MARKA.indexOf(a.marka) >= 0;
    a.grup = a.marka + ' ' + a.model;
    a.rolanti_pay = (a.yakit && a.rolanti_yakit !== null) ? yuvarla(a.rolanti_yakit / a.yakit * 100, 1) : null;
    if (!a.marka || !a.model) a.durum = 'Marka/model yok – atlandı';
    else if (a.yakit === null || a.lt100 === null) a.durum = 'Yakıt verisi yok (CAN) – atlandı';
    else if (!a.is_makinesi && a.km < AYAR.min_mesafe_km) a.durum = AYAR.min_mesafe_km + ' km altı – atlandı';
  });
  return araclar;
}

// ------------------------------------------------------------------ 3. ANOMALİ
function medyan(dizi) {
  const s = dizi.slice().sort(function (a, b) { return a - b; });
  const n = s.length;
  if (!n) return NaN;
  return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2;
}

function robustZ(dizi) {
  const med = medyan(dizi);
  const mad = medyan(dizi.map(function (x) { return Math.abs(x - med); }));
  return dizi.map(function (x) { return mad ? 0.6745 * (x - med) / mad : 0; });
}

function gruplaGecerli(araclar) {
  const g = {};
  araclar.forEach(function (a) {
    if (a.durum !== 'Analiz edildi') return;
    (g[a.grup] = g[a.grup] || []).push(a);
  });
  return g;
}

function anomaliBul(araclar) {
  // a) küçük grupları at
  let g = gruplaGecerli(araclar);
  Object.keys(g).forEach(function (k) {
    if (g[k].length < AYAR.min_grup_arac)
      g[k].forEach(function (a) { a.durum = 'Grupta ' + AYAR.min_grup_arac + "'ten az araç – atlandı"; });
  });

  // b) veri sağlığı: sensör/CAN hatası gibi duran değerler anomali sayılmaz
  g = gruplaGecerli(araclar);
  Object.keys(g).forEach(function (k) {
    const med = medyan(g[k].map(function (a) { return a.lt100; }));
    g[k].forEach(function (a) {
      const supheli = a.rolanti_pay > 100 || a.rolanti_yakit > a.yakit ||
        (!a.is_makinesi && (a.lt100 < 0.5 * med || a.lt100 > 4 * med));
      if (supheli) a.durum = 'Veri şüpheli (sensör/CAN) – kontrol';
    });
  });

  // c) grup içi robust z-skoru
  g = gruplaGecerli(araclar);
  Object.keys(g).forEach(function (k) {
    const grp = g[k];
    if (!grp[0].is_makinesi) {
      const lt = grp.map(function (a) { return a.lt100; });
      const med = medyan(lt), z = robustZ(lt);
      grp.forEach(function (a, i) {
        a.grup_med_lt100 = med; a.z_lt100 = z[i];
        a.sapma_lt100 = Math.round((a.lt100 / med - 1) * 100);
      });
    }
    const rp = grp.map(function (a) { return a.rolanti_pay; });
    const medr = medyan(rp), zr = robustZ(rp);
    grp.forEach(function (a, i) {
      a.grup_med_rolanti = medr; a.z_rolanti = zr[i];
      a.fark_rolanti = yuvarla(a.rolanti_pay - medr, 1);
    });
  });

  araclar.forEach(function (a) {
    a.anomali_tuketim = a.z_lt100 >= AYAR.robust_z_esik && a.sapma_lt100 >= AYAR.min_sapma_yuzde;
    a.anomali_rolanti = a.z_rolanti >= AYAR.robust_z_esik && a.fark_rolanti >= AYAR.rolanti_oran_min_puan;
    a.anomali = a.anomali_tuketim || a.anomali_rolanti;
    a.seviye = '';
    if (a.anomali) {
      const kritik = (a.anomali_tuketim && a.sapma_lt100 >= AYAR.kritik_sapma_yuzde) ||
        (a.anomali_rolanti && a.fark_rolanti >= 2 * AYAR.rolanti_oran_min_puan);
      a.seviye = kritik ? 'KRİTİK' : 'DİKKAT';
    }
    a.skor = a.anomali ? Math.max(a.z_lt100 || 0, a.z_rolanti || 0) : 0;
  });
  return araclar;
}

function siraliAnomaliler(araclar) {
  return araclar.filter(function (a) { return a.anomali; }).sort(function (x, y) {
    if (x.seviye !== y.seviye) return x.seviye === 'KRİTİK' ? -1 : 1;
    return y.skor - x.skor;
  });
}

// ------------------------------------------------------------------ 4. MAİL
function yuzdeEk(n) {
  n = Math.round(n);
  const birler = { 1: 'i', 2: 'si', 3: 'ü', 4: 'ü', 5: 'i', 6: 'sı', 7: 'si', 8: 'i', 9: 'u' };
  const onlar = { 1: 'u', 2: 'si', 3: 'u', 4: 'ı', 5: 'si', 6: 'ı', 7: 'i', 8: 'i', 9: 'ı' };
  let ek;
  if (n % 10) ek = birler[n % 10];
  else if (n % 100) ek = onlar[Math.floor(n / 10) % 10];
  else ek = n ? 'ü' : 'ı';
  return '%' + n + "'" + ek;
}

function basHarf(s) {
  // Marka adları Latin: FIAT -> Fiat (Fıat değil), HİDROMEK -> Hidromek
  return s.split(' ').map(function (w) {
    if (/\d/.test(w)) return w;                                   // 102B, 4CX, ZX33 olduğu gibi kalsın
    return w.replace(/İ/g, 'i').toLowerCase().replace(/(^|-)\S/g, function (c) { return c.toUpperCase(); });
  }).join(' ');
}

// Gmail, Apps Script'ten giden maillerde renkli emojileri bozuyor; renkli nokta HTML ile çizilir.
const KIRMIZI = '#d93025', TURUNCU = '#f29900';
function nokta(renk) {
  return '<span style="display:inline-block;width:11px;height:11px;border-radius:50%;background:' + renk +
    ';vertical-align:middle;margin:0 6px 2px 0"></span>';
}

function mailOlustur(ozet) {
  const an = siraliAnomaliler(ozet.araclar);
  const nOk = ozet.araclar.filter(function (a) { return a.durum === 'Analiz edildi'; }).length;
  const konu = an.length
    ? 'UYARI | Tüm Filo – ' + ozet.donem + ': ' + an.length + ' araçta tüketim anomalisi'
    : 'Tüm Filo – ' + ozet.donem + ': anomali yok';

  const satirlar = an.slice(0, AYAR.mail_max_satir).map(function (a) {
    const p = [];
    if (a.anomali_tuketim)
      p.push(a.lt100.toFixed(1) + ' Lt/100 km – aynı modelin ortalaması ' + a.grup_med_lt100.toFixed(1) +
        ', yani <b>%' + a.sapma_lt100 + ' fazla</b>');
    if (a.anomali_rolanti)
      p.push('rölanti yakıtı toplamın <b>' + yuzdeEk(a.rolanti_pay) + '</b> (model ortalaması %' +
        Math.round(a.grup_med_rolanti) + ')');
    const ikon = nokta(a.seviye === 'KRİTİK' ? KIRMIZI : TURUNCU);
    return "<p style='margin:6px 0'>" + ikon + ' <b>' + a.plaka + "</b> <span style='color:#666'>(" +
      basHarf(a.marka + ' ' + a.model) + ')</span>: ' + p.join('; ') + '</p>';
  });
  const kalan = an.length - AYAR.mail_max_satir;
  if (kalan > 0) satirlar.push("<p style='margin:6px 0;color:#666'>+ " + kalan + ' araç daha (ekteki listede)</p>');

  const html =
    '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#1b2a41;max-width:620px">' +
    '<div style="background:#1b2a41;color:#fff;padding:12px 16px;border-bottom:3px solid #c9a227">' +
    '<b>AI ANALİZ</b> · Yakıt & Rölanti Kontrolü · ' + ozet.donem + '</div>' +
    '<div style="padding:14px 16px;border:1px solid #e3e6ea;border-top:none">' +
    '<p style="margin:0 0 10px">' + nOk + ' araç kendi marka/modeliyle kıyaslandı, <b>' + an.length +
    ' araçta</b> anormal değer bulundu.</p>' + satirlar.join('') +
    '<p style="margin:14px 0 0;padding:10px;background:#eef6f6;border-left:3px solid #1a8c8c">' +
    '<b>Öneri:</b> ' + nokta(KIRMIZI) + 'kritik araçların yakıt alım kayıtları ve sürücü rölanti alışkanlığı bu hafta kontrol edilsin.</p>' +
    '<p style="margin:8px 0 0;font-size:12px;color:#666">' + nokta(KIRMIZI) + 'Kritik &nbsp;&nbsp;' + nokta(TURUNCU) + 'Dikkat</p>' +
    '<p style="margin:10px 0 0;font-size:12px;color:#888">Detaylı tablo ektedir. Bu mail otomatik oluşturulmuştur.</p>' +
    '</div></div>';
  return { konu: konu, html: html };
}

// ------------------------------------------------------------------ 5. DETAY EXCEL
function detayExcel(ozet) {
  const ss = SpreadsheetApp.create('AI_Analiz_Detay_' + ozet.donem.split('–')[0].trim());
  const bas = ['Plaka', 'Marka', 'Model', 'Mesafe (km)', 'Toplam Yakıt (lt)', 'Lt/100 km', 'Model Medyanı Lt/100',
    'Sapma %', 'Rölanti Yakıtı (lt)', 'Rölanti Payı %', 'Model Medyanı Rölanti %', 'Seviye', 'Durum'];
  const satir = function (a) {
    return [a.plaka, a.marka, a.model, a.km, a.yakit, a.lt100, num(a.grup_med_lt100), num(a.sapma_lt100),
      a.rolanti_yakit, a.rolanti_pay, num(a.grup_med_rolanti), a.seviye, a.durum];
  };

  const an = siraliAnomaliler(ozet.araclar);
  sayfaYaz(ss.getSheets()[0].setName('Anomaliler'), ozet.donem, bas, an.map(satir));
  sayfaYaz(ss.insertSheet('Tüm Araçlar'), ozet.donem, bas, ozet.araclar.map(satir));

  const sayac = {};
  ozet.araclar.forEach(function (a) { sayac[a.durum] = (sayac[a.durum] || 0) + 1; });
  sayfaYaz(ss.insertSheet('Veri Kalitesi'), ozet.donem, ['Durum', 'Araç Sayısı'],
    Object.keys(sayac).map(function (k) { return [k, sayac[k]]; }));
  SpreadsheetApp.flush();

  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName(ss.getName() + '.xlsx');
  DriveApp.getFileById(ss.getId()).setTrashed(true);
  return blob;
}

function sayfaYaz(sh, donem, bas, veri) {
  sh.getRange(1, 1).setValue('AI ANALİZ – ' + sh.getName() + ' · ' + donem)
    .setFontWeight('bold').setFontSize(13).setFontColor('#1B2A41');
  sh.getRange(3, 1, 1, bas.length).setValues([bas]).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#1B2A41').setWrap(true);
  if (veri.length) sh.getRange(4, 1, veri.length, bas.length).setValues(veri);
  sh.setFrozenRows(3);
  const si = bas.indexOf('Seviye');
  if (si >= 0) veri.forEach(function (r, i) {
    const renk = r[si] === 'KRİTİK' ? '#F8D7DA' : r[si] === 'DİKKAT' ? '#FFE8CC' : null;
    if (renk) sh.getRange(4 + i, 1, 1, bas.length).setBackground(renk);
  });
  sh.autoResizeColumns(1, bas.length);
}

function num(v) { return (v === undefined || v === null || isNaN(v)) ? '' : yuvarla(v, 2); }
function yuvarla(v, d) { const p = Math.pow(10, d); return Math.round(v * p) / p; }
