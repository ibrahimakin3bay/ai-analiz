# AI ANALİZ

Arvento **Teknik Performans Raporu**nu okuyup araçların yakıt tüketimini ve rölanti yakıtını aynı marka/modeldeki araçlarla kıyaslayan, anormal değerleri kısa bir mail ile bildiren otomatik analiz aracı.

Google Apps Script üzerinde çalışır: raporun geldiği Gmail kutusunu okur, analiz eder, uyarı mailini gönderir. Ayrı sunucu gerekmez. Ayarlar ve alıcı listesi bir web yönetim panelinden yönetilir.

## Nasıl çalışır

1. **Rapor toplama** – İki kaynak (birlikte veya ayrı kullanılabilir):
   - **Drive klasörü:** klasöre atılan her yeni xlsx rapor bir kez işlenir.
   - **Gmail:** arama sorgusuna uyan, xlsx ekli rapor mailleri. İşlenen mailler etiketlenir.
   Birden fazla rapor varsa eski dönemden yeniye doğru işlenir.
2. **Okuma** – xlsx dosyası script içinde doğrudan okunur (Google dönüştürücüsü gerekmez; Arvento dosyaları dönüştürücüde hata verebiliyor). Başlık satırı "Plaka" sütunundan bulunur (boşluk, büyük/küçük harf ve Türkçe İ/I farklarına dayanıklı).
3. **Araç kartı hafızası** – Marka/model sütunu olan her rapordan plaka → marka/model eşleşmesi öğrenilir. Arvento'nun bu sütunları vermediği raporlarda (ör. sürücü sütunlu yeni format) eksikler bu hafızadan tamamlanır.
4. **Temizleme** – Şu araçlar kıyas dışında kalır ve detay raporda gerekçesiyle listelenir:
   - marka/model bilgisi olmayanlar
   - yakıt verisi olmayanlar (CAN bağlı değil)
   - minimum km'nin altında kalanlar
   - aynı modelden yeterli araç olmayan gruplar
   - fiziksel olarak imkânsız değer gösterenler (ör. rölanti yakıtı > toplam yakıt) → "Veri şüpheli"
5. **Anomali tespiti** – Her marka/model grubu kendi içinde, medyan/MAD tabanlı (robust) Z-skoru ile değerlendirilir:
   - **Tüketim:** Lt/100 km, Z ≥ eşik **ve** grup medyanından en az %30 fazla
   - **Rölanti:** rölanti yakıtının toplam yakıttaki payı, Z ≥ eşik **ve** grup medyanından en az 8 puan fazla
   - İş makinelerinde (JCB, Hidromek, Case…) km bazlı tüketim anlamsız olduğundan sadece rölanti payına bakılır.
6. **Raporlama** – Anomali varsa panelde tanımlı aktif alıcılara kısa bir HTML mail (en fazla 5 araç, 🔴/🟠 seviye) ve detay Excel eki gönderilir.

## Dosyalar

| Dosya | Açıklama |
|---|---|
| `apps-script/Kod.gs` | Analiz motoru, Gmail okuma/gönderme, zamanlayıcı ve panelin sunucu fonksiyonları |
| `apps-script/Panel.html` | Web yönetim paneli (alıcılar, gönderen adres, Gmail sorgusu, otomatik çalışma saati, eşikler, test, son çalışmalar) |
| `python/analiz_motoru.py` | Aynı analizin Python sürümü – masaüstünde bir raporu tek seferlik analiz etmek için |

## Kurulum (Google Apps Script)

1. [script.google.com](https://script.google.com) → **Yeni proje**.
2. `Kod.gs` içeriğini editördeki `Kod.gs` dosyasına yapıştır.
3. **+ → HTML** ile `Panel` adında dosya oluştur, `Panel.html` içeriğini yapıştır.
4. *(İsteğe bağlı)* Sol menü **Hizmetler (+) → Drive API** (v3) → Ekle. Sadece yedek okuma yolu için; zorunlu değil.
5. **Dağıt → Yeni dağıtım → Web uygulaması**
   - Şu kullanıcı olarak yürüt: **Ben**
   - Erişimi olanlar: **Yalnızca ben**
6. Verilen web uygulaması linki yönetim panelidir. Panelden:
   - en az bir **alıcı** ekle ve test maili gönder,
   - **Drive rapor klasörünün** linkini yapıştır ve/veya **Gmail arama sorgusunu** rapor maillerine göre ayarla (ör. `from:rapor@... has:attachment filename:xlsx`),
   - **otomatik kontrolü** aç ve saatini seç.

> Koda değişiklik yaptıktan sonra panelin güncellenmesi için: **Dağıt → Dağıtımları yönet → ✏️ → Sürüm: Yeni sürüm**.

## Python sürümü

```bash
pip install pandas numpy openpyxl
python python/analiz_motoru.py "EYLUL_2026.xlsx" cikti
```

Çıktı: `cikti/AI_Analiz_Detay_<tarih>.xlsx` (Anomaliler, Model Özeti, Tüm Araçlar, Veri Kalitesi) ve `cikti/mail_onizleme.html`.

## Yol haritası

- [ ] Plaka → birim eşleştirmesi; her alıcıya sadece kendi biriminin uyarısı
- [ ] Aracın kendi geçmiş aylarına göre sapma kontrolü
- [ ] "Veri şüpheli" araçlar için yöneticiye ayrı bildirim
- [ ] Sunucu (SFTP / klasör) kaynağından rapor okuma

## Not

Bu depoya gerçek rapor dosyaları (`*.xlsx`) konmamalıdır; plaka ve araç verisi içerir. `.gitignore` bunları dışarıda tutar.
