# OrderConfirmation.rpt oluşturucu

`.rpt` dosyası Crystal'ın kapalı ikili formatı olduğu için Crystal'ın kendi kütüphaneleriyle, **Windows'ta** üretilir.

## Gerekenler

- Windows (.NET Framework 4.x, her Windows'ta hazır gelir)
- **SAP Crystal Reports runtime for .NET** (Crystal Reports for Visual Studio, SP 13.0.x) kurulu olmalı. LIOX raporları bu makinede açılabiliyorsa büyük olasılıkla kuruludur.

## Kullanım

1. `crystal-siparis-onay` klasörünün tamamını Windows'a kopyalayın (`img` klasörü gerekli).
2. `rpt-olustur\OLUSTUR.bat` dosyasına çift tıklayın.
   - Program derlenir ve `ornek-veri.xml` ile çalışır.
   - Önce 64 bit denenir. Olmazsa 32 bit denenir (kurulu Crystal sürümüne bağlı).
3. Çıktı: `rpt-olustur\OrderConfirmation.rpt`

Başka bir XML kullanmak için: `OLUSTUR.bat "C:\yol\veri.xml"`

## "bos.rpt" isterse

Bazı Crystal sürümleri sıfırdan rapor oluşturmaya izin vermez. Bu durumda program bunu söyler. Yapmanız gereken:

1. Crystal Reports'ta **File → New → Blank Report** seçin ve hiçbir şey eklemeden kapatın.
2. Raporu `rpt-olustur\bos.rpt` adıyla kaydedin.
3. `OLUSTUR.bat` dosyasını tekrar çalıştırın.

## "ELLE YAPIN" listesi

Kurulu sürümde otomatik yapılamayan küçük ayarlar (kenarlık, bölüm yüksekliği, New Page After vb.) atlanır. Bunlar ekrana ve `elle-yapilacaklar.txt` dosyasına yazılır. Rapor yine kaydedilir; listedekileri Designer'da birkaç tıkla tamamlarsınız.

Program hata verirse ekrandaki mesajı gönderin, düzelteyim.

## Raporun içeriği

Ayrıntılar `../TASARIM.md` dosyasında. Özet:

- Veri kaynağı: `REPORT_TABLE_NEW`, `ORDER_M_ID`'ye göre gruplu, `D_SIRA_NO`'ya göre sıralı.
- Page Header: logo, başlık, sağ panel (Date / Ref. No / Page) ve dikey çizgi.
- Group Header: Company / Fax No / Contact / From / Subject bilgileri, "Dear …" hitabı, tablo başlıkları.
- Details: stok kodu, açıklama, miktar, birim fiyat, tutar (döviz).
- Group Footer: genel toplam, teslim / sevk / ödeme metinleri, imza, kaşe.
- Page Footer: form numarası ve firma bilgileri (veriden).
