# Revizyon rehberi — nerede ne değiştirilir?

Satır numaraları bu sürüme göredir. Kod ekledikçe numaralar kayar; bu yüzden her yerde **aranacak metin**
de yazılıdır (VS Code'da `Ctrl+F`).

Dosyalar: `app.py` (arayüz) ve `zimmet_core.py` (asıl iş mantığı). Değişiklikten sonra:
```powershell
python -m pytest tests          # testler (bir kez: python -m pip install pytest)
python -m streamlit run app.py  # uygulamayı aç; kod değişince tarayıcıda "Rerun" deyin
```

## İçindekiler
1. Sayfa başına 16 ürün
2. Yetkili Kimlik ve Kaptan
3. Durum filtresi (yorumda) — nasıl açılır
4. Ürün Liste No = Talep ID
5. Sıra numarası
6. PDF görünümü
7. Çıktı seçenekleri
8. Sık yapılan hatalar

---------------------------------------------------------------------------------------------------

## 1. Sayfa başına 16 ürün

Hem Excel hem PDF'te her sayfada **16 ürün** vardır; 17. ürün arka (sonraki) sayfaya geçer.
Sıra numarası devam eder (2. sayfa 17'den başlar). Sayfa sayısı: 20 ürün → 2 sayfa, 33 ürün → 3 sayfa.

- **Sayıyı nereden değiştiririm?** Uygulamada **"Şablon yerleşimi (gelişmiş) → Sayfadaki ürün satırı"** kutusu (`app.py` ~satır 98,
  arama: `Sayfadaki ürün satırı`). Bu sayı Excel ve PDF için ortaktır.
- **Kalıcı varsayılan:** `zimmet_core.py` ~satır 133, `DEFAULT_LAYOUT` içindeki `"capacity": 16` (arama: `"capacity": 16`).
- **Excel'de uyarı:** Şablonunuzda gerçekten kaç ürün satırı varsa (örn. 9-24 = 16 satır) kutudaki sayı **o kadar olmalı**.
  Sayı şablondaki satır sayısından büyükse form taşar.
- **PDF'te** eksik satırlar boş satırla tamamlanır; yani 3 ürünlü takımın sayfasında da 16 satırlık tablo görünür
  (elle ek yazılabilsin diye). Bu davranışın kodu: `make_pdf` içinde `while len(data) - 1 < per_page:` (~satır 547).
  Boş satırlar istenmiyorsa bu `while` döngüsünü (2 satır) silin veya başına `#` koyun.
- **Çok uzun ürün adları:** 16 satır tek sayfaya sığmazsa PDF tablosu yazı boyutunu 9 → 8 → 7.5 ... 6'ya kadar kendisi küçültür
  (`for font_size in (9, 8, 7.5, 7, 6.5, 6):`, ~satır 558). Daha da küçük yazı istemezseniz listeden `6.5, 6` değerlerini silin.

---------------------------------------------------------------------------------------------------

## 2. Yetkili Kimlik ve Kaptan

### Veri nereden gelir?
1. **Malzeme Excel'inde sütun varsa** otomatik seçilir (arayüzde "Yetkili Kimlik" ve "Kaptan" kutuları, 2. adım).
   Takımın ilk dolu satırındaki değer alınır.
2. **Yoksa veya eksikse** ekranda **"Yetkili Kimlik ve Kaptan bilgileri"** bölümündeki tabloya yazarsınız
   (`app.py` ~satır 150-175, arama: `Yetkili Kimlik ve Kaptan bilgileri`):
   - Üstteki iki kutuya yazarsanız, **boş olan tüm takımlar** için o metin gelir (herkesin yetkilisi aynıysa pratiktir).
   - Tabloda her takımın hücresine çift tıklayıp tek tek yazabilir/değiştirebilirsiniz. **Tabloda yazdığınız her zaman Excel'deki değerin yerine geçer.**
   - Üstteki kutulara sonradan bir şey yazarsanız tablo yeniden kurulur ve tablodaki elle değişiklikleriniz silinir; önce kutuları, sonra tabloyu doldurun.

### Forma nasıl işlenir?
- **PDF:** "Takım ID" altında **Yetkili Kimlik** ve **Kaptan** satırları her zaman görünür (boşsa elle doldurulabilir). Kodu: `make_pdf` içinde
  `fields = [("Yarışma Adı", ...` (~satır 523). Satırı kaldırmak için ilgili `("Yetkili Kimlik", ...)` veya `("Kaptan", ...)` parçasını silin.
- **Excel:** İki yoldan biri gerekir (şablonunuzu ben görmediğim için şablonda yerini siz belirtmelisiniz):
  1. **Hücre adresi:** "Şablon yerleşimi (gelişmiş)" bölümündeki **"Yetkili Kimlik hücresi"** ve **"Kaptan hücresi"** kutularına
     adres yazın (örn. `G4`, `G5`). Şablonda "Yetkili Kimlik" / "Kaptan" etiketi varsa sağındaki hücre otomatik bulunur.
     Birleşik hücrelerde ilk (sol-üst) hücrenin adresini yazın.
  2. **Yer tutucu:** Şablondaki bir hücreye `{{authority_id}}` (veya `{{yetkili_kimlik}}`) ve `{{captain}}` (veya `{{kaptan}}`) yazın.
     Metnin içinde de olabilir: `Kaptan: {{captain}}`.
  Hiçbiri yoksa ekranda "şablonda yeri belirtilmedi" bilgi mesajı çıkar.
- **Kalıcı hücre varsayılanı** isterseniz: `zimmet_core.py` ~satır 132, `"authority_cell": "", "captain_cell": ""` → `"authority_cell": "G4", "captain_cell": "G5"`.

### Sütun adı farklıysa
`zimmet_core.py` ~satır 44-45 (arama: `"Yetkili Kimlik": [`): listeye **küçük harf ve Türkçe karaktersiz** (ş→s, ı→i, ğ→g, ü→u, ö→o, ç→c) yeni ad ekleyin,
örn. `"yetkili tc kimlik no"`. Arayüzden elle seçmek de mümkündür; kod değişikliği şart değildir.

### "Yetkili Kimlik" benim için ne demek? (önemli)
Bunu "yetkilinin kimlik bilgisi (kimlik no / ad)" olarak serbest metin aldım; içine ne yazarsanız aynen basılır. Başka bir şey kastettiyseniz
(örn. ayrı "Yetkili Adı" + "Yetkili Kimlik No") söyleyin, ayrı alan olarak ekleyeyim.

---------------------------------------------------------------------------------------------------

## 3. Durum filtresi (şimdilik yorumda) — NASIL AÇILIR

Kural: **Durum boş veya "Stokta" → forma eklenir. "Satın almada" → eklenmez.**
Üç parça var; üçü de açılmadan çalışmaz. Başlıkları `DURUM-FİLTRESİ [ADIM x/3]` (`Ctrl+F` → `DURUM-FİLTRESİ`).

**Yorum nasıl kaldırılır?** `>>>` satırından `<<<` satırına kadar tüm bloğu fareyle seçin ve **`Ctrl+/`** basın.
Her satırdan bir `#` silinir: `# kod` → kod olur; `## açıklama` → `# açıklama` (yorum kalır, sorun çıkarmaz).
(Bu yöntemle açılmış sürümü test ettim, hatasız çalışıyor.)

| Adım | Dosya / satır | Ne yapar |
|---|---|---|
| ADIM 1/3 | `zimmet_core.py` ~47-51 | "Durum" sütununu eşleştirme listesine ekler; arayüzde "Durum (isteğe bağlı)" kutusu çıkar |
| ADIM 2/3 | `zimmet_core.py` ~598-626 (dosyanın sonu) | `filter_by_status` fonksiyonu ve `DIGER_DURUMLAR_EKLENSIN` sabiti |
| ADIM 3/3 | `app.py` ~119-129 | `df = zc.prepare_frame(...)` satırının altında süzmeyi çalıştırır, kaç satırın dışarıda kaldığını gösterir |

**Mantık (ADIM 2):**
| Hücre değeri | Sonuç |
|---|---|
| boş | eklenir |
| içinde "stokta" geçen (Stokta, STOKTA VAR) | eklenir |
| içinde "satın alma" geçen (Satın almada, SATIN ALMADA) | eklenmez |
| başka değer (İptal, Teslim edildi...) | `DIGER_DURUMLAR_EKLENSIN = False` → eklenmez; `True` → eklenir |

**Ne zaman değiştirirsiniz?**
- Başka kelimeler de "eklensin" ise: `if v == "" or "stokta" in v:` → `if v == "" or "stokta" in v or "depoda" in v:`
- Başka durum "eklenmesin" ise: `elif "satinalma" in v:` → `elif "satinalma" in v or "iptal" in v:`
  (Yazarken küçük harf ve Türkçe karaktersiz yazın.)
- Sütun adı farklıysa ADIM 1'deki `FIELD_ALIASES["Durum"] = [...]` listesine ekleyin ya da arayüzden elle seçin.

ADIM 3'ü ADIM 1-2'den önce açmayın (`filter_by_status` bulunamadı hatası verir). Süzme sonunda bir takımın tüm satırları dışarıda kalırsa
o takım için form üretilmez.

---------------------------------------------------------------------------------------------------

## 4. Ürün Liste No = Talep ID

Yapıldı: `zimmet_core.py` ~satır 40, `FIELD_ALIASES["Ürün Liste No"]` listesinin başında `"talep id"` var. Sütun adı farklıysa
(örn. "Talep Kodu") küçük harf ve Türkçe karaktersiz ekleyin: `"talep kodu"`. Arayüzden elle seçmek de yeterlidir.

---------------------------------------------------------------------------------------------------

## 5. Sıra numarası (1, 2, 3 ...)

- Her takımda 1'den başlar, devam sayfalarında kesintisiz sürer. **Excel'de** "Sıra No" sütununa yazılır (şablon başlığından
  — "Sıra No", "S.No", "No" — otomatik bulunur, bulunamazsa `A`). Arayüz: **"Sıra No sütunu"** kutusu; **boş bırakırsanız numara yazılmaz.**
- Kalıcı varsayılan: `zimmet_core.py` ~satır 134, `"col_no": "A"`.
- Mantık: `zimmet_core.py` ~satır 298, `enumerate(items, 1)`. Başka sayıdan başlamak için `enumerate(items, 101)`.
- Her sayfada 1'den başlasın isterseniz: `make_workbook` içinde `set_merged_value(ws, r, c_no, item["no"])` satırını
  `set_merged_value(ws, r, c_no, offset + 1)` yapın (PDF için `P(it["no"], cell_c)` yerine sayfa içi sayaç gerekir; isterseniz ben yaparım).

---------------------------------------------------------------------------------------------------

## 6. PDF görünümü

PDF, şablon Excel'inden **bağımsız**, kodla çizilen sabit bir formdur. Excel çıktısı ise şablonunuzun birebir kopyasıdır.
`zimmet_core.py` içinde `make_pdf` (~satır 453-580):

| Ne değişecek | Arama metni | Nasıl |
|---|---|---|
| Form başlığı | `title="ZİMMET FORMU"` (`make_pdf` ve `make_pdf_zip`'te) | Tırnak içini değiştirin |
| Başlık yazı boyutu | `st_title = ParagraphStyle(` | `fontSize=15` |
| Üst bilgi satırları | `fields = [("Yarışma Adı"` | Satır ekleyin/silin: `("Etiket", değer)` |
| Tablo başlıkları | `("Sıra No", "Ürün Liste No", "Ürün Adı", "Adet")` | Metinleri değiştirin |
| Sütun genişlikleri | `widths = [1.5 * cm, 3.4 * cm,` | Sırayla: Sıra No, Ürün Liste No, Ürün Adı (kalan), Adet |
| İmza kutuları | `sign = Table([[P("TESLİM EDEN"` | Metinler; `rowHeights=[...]` yükseklikler |
| Kenar boşlukları | `leftMargin=1.8 * cm` | Aynı satırda 4 kenar |
| Alt bilgi (Takım / Sayfa n/N) | `def footer(canvas, doc):` | Yazıyı değiştirin |
| Logo | `story += [P(title, st_title)` | Önüne `Image("fonts/logo.png", width=3*cm, height=1.5*cm)` ekleyin; dosya başına `from reportlab.platypus import Image` yazın |

**Font:** Türkçe karakterler için `fonts/DejaVuSans.ttf` ve `DejaVuSans-Bold.ttf` kullanılır. **`fonts` klasörünü GitHub'a mutlaka yükleyin.**

---------------------------------------------------------------------------------------------------

## 7. Çıktı seçenekleri

`app.py` ~satır 22-23: **Çıktı türü** (Excel / PDF) ve **Dosya düzeni** (tek dosya / her takım ayrı dosya, ZIP).
Seçenek metnini değiştirirseniz şu iki karşılaştırmayı da aynı metinle güncelleyin: `as_zip = output_mode.startswith("Her takım")` ve
`as_pdf = output_type == "PDF"`. İndirilen dosya adı: `takim_bazli_zimmet_formlari.{ext}` (arama: `takim_bazli`).

---------------------------------------------------------------------------------------------------

## 8. Sık yapılan hatalar
- Yorumu kaldırırken bloğun yalnızca bir kısmını seçmek → `IndentationError`. `>>>`'dan `<<<`'a tamamını seçin.
- `FIELD_ALIASES`'a **büyük harf / Türkçe karakterle** ad yazmak → eşleşmez. Küçük harf, ş→s ı→i ğ→g ü→u ö→o ç→c yazın.
- Excel'de "Sayfadaki ürün satırı" şablondaki gerçek satır sayısından fazla → form taşar.
- Python dosyasını terminale **yapıştırmayın**; yalnızca `python -m streamlit run app.py` ile çalıştırın.
