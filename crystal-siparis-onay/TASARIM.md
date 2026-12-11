# Order Confirmation – Crystal Reports Tasarım Kılavuzu

Hedef tasarım: `ASAH260013_BELLIN.DOCX`
Veri kaynağı: LIOX ithalat sipariş XML'i (ADO.NET DataSet, şema dosyanın içinde)
Ön izleme: `onizleme.pdf`. Bu dosya, aşağıdaki eşleştirmelerle örnek XML'den üretildi.

---

## 1. Veri kaynağı

1. **Database Expert → Create New Connection → ADO.NET (XML)** seçin. Örnek XML dosyasını gösterin; şema dosyanın içinde olduğu için ayrı bir XSD gerekmez.
2. Rapora **`REPORT_TABLE_NEW`** tablosunu ekleyin. Sipariş başlığı (`M_…`, `CARI_…`, `FIRMA_…`) ve satırlar (`D_…`) bu tek tabloda; her satırda başlık bilgisi tekrar ediyor.
3. `REPORT_ITEM` tablosu yalnızca eski stok kodu (`ESKI_STOK_KOD`) gerekirse eklenir. Bağlantı: `REPORT_TABLE_NEW.D_STOK_HIZMET_KOD → REPORT_ITEM.STOK_KOD`, **Left Outer**. Ayrıntısı 6. bölümde.
4. **File → Report Options → "Convert Database NULL Values to Default"** seçeneğini **işaretleyin**. XML'de boş alanlar hiç yazılmıyor (`CARI_FAX`, `CARI_YETKILI` vb.). Bu seçenek kapalıysa formüller NULL yüzünden boş döner.

## 2. Sayfa ve gruplama

- Sayfa: A4 dikey. Kenar boşlukları: sol 18 mm, sağ 15 mm, üst 10 mm, alt 8 mm.
- **Insert → Group: `REPORT_TABLE_NEW.ORDER_M_ID`**. Her sipariş ayrı bir belge olur.
  - Group Footer → Section Expert: **New Page After** ✔ ve **Reset Page Number After** ✔. Böylece "Page 1/2" her siparişte yeniden başlar.
- **Record Sort Expert:** `ORDER_M_ID`, ardından `D_SIRA_NO` (artan).

## 3. Bölümler ve alan yerleşimi

| Bölüm | Nesne | Kaynak |
|---|---|---|
| **Page Header** | Logo (ortalı, yükseklik ≈17 mm) | `img/logo.jpg` → Insert → Picture |
| | "ORDER CONFIRMATION" (Arial 17 pt kalın, ortalı) | Text Object |
| | Sağ panel: **Date:** / **Ref. No:** / **Page:** | `@Tarih`, `@RefNo`, özel alan `Page N of M` → biçimi `@Sayfa` |
| | Sağ panelin sol kenarındaki dikey çizgi | Insert → Line. Page Header'dan Report Footer'a kadar uzatın ("Extend to Bottom of Section" kullanmayın; çizgi bölüm sınırlarını geçebilir) |
| **Group Header 1a** | Company / Fax No / Contact / From / Subject etiketleri (kalın) ve ": " + değer | `CARI_AD`, `@FaxNo`, `CARI_YETKILI`, `KAYDEDEN_KULLANICI`, sabit "ORDER" |
| **Group Header 1b** | "Dear " + `@Hitap` (kalın), "Below pumps are our order." | |
| **Group Header 1c** | Tablo başlığı: STOCK CODE, DESCRIPTIONS, QTY, U. PRICE, T. PRICE (kenarlıklı kutular) | Text Object. Section Expert → **Repeat Group Header On Each Page** ✔ (Group Expert → Options) |
| **Details** | Stok kodu · Açıklama · Miktar · Birim fiyat · Tutar | `D_STOK_HIZMET_KOD` · `D_STOK_HIZMET_AD` · `D_MIKTAR` · `D_BIRIM_FIYAT_HP` · `D_TUTAR_ISKONTOLU_HP` |
| **Group Footer 1a** | Genel toplam (yalnızca son sütunda kenarlıklı kutu) | `@GenelToplam` |
| **Group Footer 1b** | DELIVERY DATE, SHIPING COMPLETE, Please confirm…, Payment, Best Regards, ad-soyad, unvan, kaşe | `@Teslim`, `@Sevk`, `@Odeme`, `KAYDEDEN_KULLANICI`, `KAYDEDEN_KUL_NOTE1`, `img/kase.jpg` |
| **Page Footer** | "F7.04-02 Rev.0" (sol, Times 9 pt) | Text Object |
| | Firma adı (kalın), adres, Tel/Faks/e-posta/web (ortalı, 7 pt) | `FIRMA_AD`, `@FirmaAdres`, `@FirmaIletisim` |

Details biçimi:

- Tüm hücrelerde kenarlık: Format Field → Border → dört taraf Single. Yazı tipi Arial 7,5 pt.
- `D_STOK_HIZMET_AD` → **Can Grow** ✔. Uzun açıklama alt satıra geçer. Bu durumda diğer alanlarda da "Can Grow" açılmalı ki kenarlıklar eşit yükseklikte kalsın.
- Sayılar: Customize → Decimals `1,00`, **Decimal Separator `,`**, **Thousands Separator `.`**, sağa hizalı.

## 4. Formüller (Crystal Syntax)

```crystal
// @Tarih
ToText({REPORT_TABLE_NEW.BELGE_TARIH}, "dd/MM/yyyy")
```

```crystal
// @RefNo  – şablondaki ASAH… numarası M_NOT1'de geliyor; boşsa belge no
If Trim({REPORT_TABLE_NEW.M_NOT1}) <> "" Then {REPORT_TABLE_NEW.M_NOT1}
Else {REPORT_TABLE_NEW.BELGE_NO}
```

```crystal
// @Sayfa  – Page N of M özel alanının yerine, "1/2" biçimi
ToText(PageNumber, 0) + "/" + ToText(TotalPageCount, 0)
```

```crystal
// @FaxNo  – faks yoksa telefon
If Trim({REPORT_TABLE_NEW.CARI_FAX}) <> "" Then {REPORT_TABLE_NEW.CARI_FAX}
Else {REPORT_TABLE_NEW.CARI_TEL}
```

```crystal
// @Hitap  – "Mirco Caliaro, Vanni Schenato" -> "Mirco"
Local StringVar y := Trim({REPORT_TABLE_NEW.CARI_YETKILI});
If y = "" Then "Sir/Madam"
Else Split(Trim(Split(y, ",")[1]), " ")[1]
```

```crystal
// @GenelToplam  – şablonda toplam KDV hariç, satır tutarlarının toplamı
// (= M_TUTAR_HP - M_TUTAR_ISK_TOPLAM_HP)
ToText(Sum({REPORT_TABLE_NEW.D_TUTAR_ISKONTOLU_HP}, {REPORT_TABLE_NEW.ORDER_M_ID}), 2, ".", ",")
  + " " + {REPORT_TABLE_NEW.PARA_BIRIM_HP}
```

```crystal
// @Teslim  – alan seçimi aşağıdaki 6. maddeye bağlı
If Trim({REPORT_TABLE_NEW.M_GNL_NOT1}) <> "" Then {REPORT_TABLE_NEW.M_GNL_NOT1}
Else If Year({REPORT_TABLE_NEW.TESLIM_TARIH}) > 1900 Then ToText({REPORT_TABLE_NEW.TESLIM_TARIH}, "dd/MM/yyyy")
Else "Within 6 Weeks"
// Metin nesnesi: "DELIVERY DATE: " + {@Teslim}
```

```crystal
// @Sevk
If Trim({REPORT_TABLE_NEW.M_GNL_NOT2}) <> "" Then {REPORT_TABLE_NEW.M_GNL_NOT2}
Else "SHIPING COMPLETE"
```

```crystal
// @Odeme
If Trim({REPORT_TABLE_NEW.ODEME_PLAN_AD}) <> "" Then {REPORT_TABLE_NEW.ODEME_PLAN_AD}
Else If {REPORT_TABLE_NEW.VADE_GUN} > 0 Then ToText({REPORT_TABLE_NEW.VADE_GUN}, 0) + " DAYS AFTER INVOICE"
Else "90 DAYS AFTER INVOICE"
// Metin nesnesi: "Payment: " + {@Odeme}
```

```crystal
// @FirmaAdres
{REPORT_TABLE_NEW.FIRMA_ADRES_1} + " " + {REPORT_TABLE_NEW.FIRMA_ILCE} + " / " + {REPORT_TABLE_NEW.FIRMA_SEHIR}
```

```crystal
// @FirmaIletisim
"Tel: " + {REPORT_TABLE_NEW.FIRMA_TEL} + "  Faks: " + {REPORT_TABLE_NEW.FIRMA_FAX} + "  "
  + {REPORT_TABLE_NEW.FIRMA_EMAIL} + "  " + {REPORT_TABLE_NEW.FIRMA_WEB_SITE}
```

> `0001-01-01` tarihleri LIOX'ta "boş tarih" anlamına geliyor. Bir tarihi doğrudan basacaksanız, alanı şu suppress formülüyle gizleyin: `Year({alan}) < 1900`.

## 5. Alan eşleştirme özeti

| Şablon | XML alanı | Örnek veri |
|---|---|---|
| Company | `CARI_AD` | ARTECH POMPA TEKNOLOJİLERİ … |
| Fax No | `CARI_FAX` (yoksa `CARI_TEL`) | (boş) |
| Contact | `CARI_YETKILI` | (boş) |
| From | `KAYDEDEN_KULLANICI` | Alikemal HAMAMCI |
| Date | `BELGE_TARIH` | 03/12/2026 |
| Ref. No | `M_NOT1` / `MASTER_ACIKLAMA1` | ASAH260041 |
| Stock code | `D_STOK_HIZMET_KOD` | 101012010004 |
| Descriptions | `D_STOK_HIZMET_AD` | PROAIR A2MSX-116 … |
| Qty | `D_MIKTAR` | 12,00 |
| U. Price | `D_BIRIM_FIYAT_HP` (döviz) | 110,00 |
| T. Price | `D_TUTAR_ISKONTOLU_HP` (döviz, iskontolu) | 1.320,00 |
| Toplam | Sum(`D_TUTAR_ISKONTOLU_HP`) | 94.924,00 EUR |
| İmza altı unvan | `KAYDEDEN_KUL_NOTE1` | Purchase And Logistic Manager |
| Alt bilgi | `FIRMA_*` | SİSDOZ … Dilovası / Kocaeli |

## 6. Netleşmesi gerekenler

1. **Stok kodu:** Şablondaki kod (`10404611366`, 11 hane) eski kod biçiminde. Bu `REPORT_ITEM.ESKI_STOK_KOD` alanına denk geliyor. Yeni kod (`D_STOK_HIZMET_KOD`, 12 hane) mı kullanılacak, eski kod mu?
2. **Teslim süresi / sevkiyat / ödeme:** Örnek siparişte `TESLIM_SEKIL_AD`, `NAKLIYE_SEKIL_AD`, `ODEME_PLAN_AD` ve `M_GNL_NOT1..10` alanlarının hepsi boş. LIOX'ta bu bilgiler hangi alana giriliyor? Şimdilik şablondaki sabit metinler varsayılan olarak kullanılıyor.
3. **Contact ve "Dear …":** `CARI_YETKILI` örnekte boş. Doluysa ilk ad otomatik alınıyor, boşsa "Sir/Madam" yazılıyor.
4. **Para birimi:** Şablonda toplamın yanında döviz cinsi yok. Ön izlemede "EUR" ekledim; istenmezse formülden çıkarılabilir.
5. **Alt bilgi adresi:** Şablonda Ataşehir adresi var, XML'de güncel adres (Kobi OSB, Dilovası) geliyor. Alt bilgi veriden besleniyor.
