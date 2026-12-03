# Proje ve arayüz rehberi — ne, nerede, nasıl çalışıyor?

Bu rehber v3 sürümünü anlatır. Anlamadığınız kısım olursa bölüm numarasını yazıp sorabilirsiniz
(örn. "7.3'teki signature ne işe yarıyor?").

## İçindekiler
1. Proje ne yapıyor? (kısa özet)
2. Dosyalar ve görevleri
3. Streamlit nedir, kod neden "baştan sona tekrar çalışır"?
4. Arayüz — ekranı adım adım tanıyalım
5. Bir örnekle baştan sona veri akışı
6. `zimmet_core.py` — fonksiyon fonksiyon
7. `app.py` — bölüm bölüm
8. Terimler sözlüğü
9. Sık sorular

---------------------------------------------------------------------------------------------------

## 1. Proje ne yapıyor?

Elinizde iki Excel dosyası var:
- **Malzeme listesi:** Her satırda bir ürün; hangi takıma ait olduğu, adı, miktarı vb.
- **Zimmet şablonu:** Boş zimmet formu (başlık, tablo, imza alanları).

Uygulama, malzeme listesini **takım takım gruplar**, her takım için şablonun bir kopyasını alıp ürünleri tabloya yazar
ve sonucu **Excel** veya **PDF** olarak indirmenizi sağlar. Bir takımda 16'dan fazla ürün varsa form otomatik ikinci sayfaya geçer.

```
Malzeme listesi ─┐
                 ├─► sütunları eşleştir ─► takımlara ayır ─► her takım için şablonu doldur ─► Excel / PDF
Zimmet şablonu  ─┘
```

Hiçbir veritabanı yoktur; dosyalar yalnızca işlem sırasında bellekte tutulur.

---------------------------------------------------------------------------------------------------

## 2. Dosyalar ve görevleri

| Dosya / klasör | Görev | Düzenler miyim? |
|---|---|---|
| `app.py` | **Arayüz.** Ekranda gördüğünüz her şey (kutular, düğmeler, tablolar) | Evet; yazıları, sıralamayı, seçenekleri |
| `zimmet_core.py` | **Asıl iş.** Başlık eşleştirme, şablon doldurma, PDF üretme | Evet; kuralları, sütun adlarını, PDF'i |
| `requirements.txt` | Kurulması gereken Python kütüphaneleri listesi | Nadiren |
| `fonts/` | PDF'teki Türkçe karakterler için yazı tipi dosyaları (şu anki reportlab PDF'i için) | Hayır |
| `tests/test_core.py` | Otomatik testler: kodu bozmadığınızı kontrol eder | İsteğe bağlı |
| `.streamlit/config.toml` | Streamlit ayarı (şu an yalnızca "sunucu tarayıcıyı kendiliğinden açmasın" ayarı) | Nadiren |
| `README.md`, `TASARIM_NOTLARI.md` | Kısa notlar | Hayır |
| `REVIZYON_REHBERI.md` | "Nerede ne değiştirilir" listesi | Okuyun |
| `PDF_DONUSUM_REHBERI.md` | PDF'i Excel'den çevirme adımları | Okuyun |

**Mantıksal ayrım:** `app.py` "ekran", `zimmet_core.py` "beyin". Ekranı değiştirmek istiyorsanız `app.py`'ye,
veriyi/formu nasıl işlediğini değiştirmek istiyorsanız `zimmet_core.py`'ye bakın.

---------------------------------------------------------------------------------------------------

## 3. Streamlit nedir, kod neden "baştan sona tekrar çalışır"?

**Streamlit**, Python koduyla web sayfası yapmayı sağlayan kütüphanedir. HTML/JavaScript yazmazsınız; `st.button(...)`,
`st.selectbox(...)` gibi satırlar ekranda kutu/düğme olur.

**En önemli kural:** Siz ekranda bir şeye dokunduğunuzda (bir kutuyu değiştirmek, düğmeye basmak) Streamlit
**`app.py` dosyasını en baştan sona yeniden çalıştırır.** Bu yüzden:

- Kod yukarıdan aşağıya akar; bir adım eksikse `st.stop()` ile orada durur. (Örn. dosya yüklenmediyse "Başlamak için..." yazar ve aşağıya geçmez.)
- Değişkenler her çalıştırmada sıfırlanır. **Kalıcı olması gereken** şey (üretilen dosya) `st.session_state` içinde saklanır
  (bkz. 7.8).
- Her kutunun bir `key=` değeri vardır; Streamlit kutuyu "hatırlamak" için bunu kullanır. Anahtar değişirse kutu sıfırlanır.
  Bu projede şablon veya sayfa değişince varsayılanların yenilenmesi için anahtarlara dosya/sayfa adı eklenmiştir.

Uygulamayı çalıştırma: `python -m streamlit run app.py` → tarayıcıda `http://localhost:8501`.
Kodu kaydedince sağ üstte **Rerun** çıkar; basın.

---------------------------------------------------------------------------------------------------

## 4. Arayüz — ekranı adım adım tanıyalım

### 4.1 Sol çubuk (kenar çubuğu)

| Öğe | Ne yapar? |
|---|---|
| **1. Dosyaları yükleyin** | |
| Malzeme listesi (.xlsx) | Takımların ürünlerinin olduğu Excel |
| Zimmet şablonu (.xlsx) | Boş zimmet formu Excel'i |
| **Seçenekler** | |
| *Boş Takım ID hücrelerini üstteki değerle doldur* | Malzeme listesinde Takım ID yalnızca grubun ilk satırına yazılıp altı boş bırakılmışsa işaretleyin. İşaretlemezseniz boş ID'li satırlar atlanır |
| **Çıktı türü** (Excel / PDF) | İndireceğiniz dosyanın türü |
| **Dosya düzeni** | *Tek dosya:* tüm takımlar tek dosyada, her takım ayrı sayfa/sekme. *ZIP:* her takım için ayrı dosya, hepsi bir ZIP'te |

### 4.2 Ana ekran — yukarıdan aşağıya

**a) Sayfa seçimleri**
- *Malzeme listesi sayfası:* Excel'inizde birden fazla sekme varsa hangisinin okunacağı.
- *Başlık satırı:* Sütun adlarının (Takım ID, Ürün adı...) kaçıncı satırda olduğu. Tablonuz 3. satırdan başlıyorsa 3 yazın.
- *Zimmet şablonu sayfası:* Şablon Excel'inde hangi sekmenin form olduğu.

**b) 2. Sütun eşleşmelerini kontrol edin**
Program, sütun başlıklarını okuyup hangisinin ne olduğunu **tahmin eder**; siz kontrol edip gerekirse açılır listeden değiştirirsiniz.

| Alan | Zorunlu mu? | Anlamı |
|---|---|---|
| Takım ID * | Evet | Satırın hangi takıma ait olduğu; takımlar bununla gruplanır |
| Takım Adı * | Evet | Forma yazılacak takım adı |
| Ürün Adı * | Evet | Tabloya yazılacak ürün adı |
| Miktar * | Evet | Tablodaki "Adet" |
| Ürün Liste No | Hayır | Genelde **Talep ID** sütunu |
| Kategori Adı, Yarışma Adı | Hayır | PDF'te veya şablondaki yer tutucularda kullanılır |
| Yetkili Kimlik, Kaptan | Hayır | Forma yazılır; yoksa aşağıdaki tabloya elle yazarsınız |

Her kutunun yanındaki (?) simgesine fareyle gelince "Otomatik eşleşme güveni: %xx" görünür (100 = başlık birebir aynı, düşükse benzerlik).
Zorunlu alanlardan biri eşleşmemişse kırmızı hata çıkar ve alt kısımlar görünmez.

**c) Şablon yerleşimi (gelişmiş)** — açılır bölüm. Programın şablonda **nereye yazacağını** belirler:

| Kutu | Ne demek? | Örnek |
|---|---|---|
| Takım adı hücresi | Takım adı hangi hücreye yazılacak | `G2` |
| Takım ID hücresi | Takım ID hangi hücreye | `G3` |
| İlk ürün satırı | Tablodaki ilk ürünün satır numarası | `9` |
| Sayfadaki ürün satırı | Bir sayfada kaç ürün satırı var (taşınca yeni sayfa) | `16` |
| Sıra No sütunu | 1,2,3... numaranın yazılacağı sütun harfi; **boşsa yazılmaz** | `A` |
| Ürün Liste No sütunu | Talep ID'nin yazılacağı sütun | `B` |
| Ürün Adı sütunu | Ürün adı sütunu | `D` |
| Adet sütunu | Miktar sütunu | `G` |
| Yetkili Kimlik hücresi / Kaptan hücresi | Bu bilgilerin yazılacağı hücre; boşsa yazılmaz | `G4`, `G5` |

Program önce şablondaki "Ürün Adı", "Adet" başlıklarını ve "Takım Adı", "Takım ID" etiketlerini arayıp bu kutuları **kendisi doldurmaya
çalışır**. Tahmini tutmazsa elle düzeltin. Bölümdeki küçük not size tahminin bulunup bulunmadığını söyler.

Şablona ayrıca `{{team_id}}`, `{{team_name}}`, `{{category}}`, `{{competition}}`, `{{authority_id}}`, `{{captain}}`, `{{page}}`, `{{pages}}`
yazarsanız, bunlar otomatik değişir (örn. bir hücreye `Sayfa {{page}}/{{pages}}`).

**d) 3. Eşleşen veriyi önizleyin**
- 3 sayı: **Takım sayısı**, **Toplam ürün satırı**, **Üretilecek sayfa**.
- Özet tablo: her takım için ürün sayısı ve kaç sayfa olacağı. *Sayfa = 2* ise o takımın ürünü sayfa kapasitesini aştı.
- Altındaki tablo: okunan verinin ilk 12 satırı; doğru okunduğunu gözle kontrol edin.

**e) Yetkili Kimlik ve Kaptan bilgileri**
- İki kutu: boş olan **tüm takımlar** için varsayılan metin.
- Düzenlenebilir tablo: her takım için Yetkili Kimlik ve Kaptan. Excel'den gelenler hazır görünür; hücreye çift tıklayıp değiştirebilirsiniz.
  Tabloda yazdığınız **her zaman** Excel'deki değerin yerine geçer.
- Kutulara sonradan yazarsanız tablo yeniden kurulur ve tablodaki elle değişiklikleriniz silinir (önce kutular, sonra tablo).
- Excel çıktısında yeri belirtilmemişse mavi bilgi kutusu uyarır.

**f) Uyarılar (sarı/mavi kutular)**
- "Bazı takımlarda ürün sayısı 16'yı aşıyor..." : Devam sayfaları oluşacak demek.
- "Ürün liste numarası sütunu eşleştirilmedi..." : Ürün Liste No boş kalacak.

**g) 4. Zimmet formlarını oluşturun**
- **Formları hazırla** düğmesi: üretimi başlatır (bir an "hazırlanıyor" döner).
- Başarılı olursa yeşil kutu ve **İndir** düğmesi çıkar; hata olursa kırmızı "Form oluşturulamadı: ..." yazar.
- Sarı kutular: üretim sırasındaki uyarılar (örn. "T-002: 20 ürün var, 2 sayfaya bölündü").
- Eğer düğmeye bastıktan sonra ayarlardan birini değiştirirseniz "Ayarlar değişti; tekrar basın" çıkar. Eski dosyanın yanlışlıkla
  indirilmemesi için böyle yapılmıştır.

**h) Gizlilik ve çalışma şekli** — açılır not.

---------------------------------------------------------------------------------------------------

## 5. Bir örnekle baştan sona veri akışı

Malzeme listesi (kısaltılmış):

| Takım ID | Takım adı | Ürün adı | Miktar | Talep ID |
|---|---|---|---|---|
| T-001 | Alfa | Arduino | 2 | TLP-100 |
| T-001 | Alfa | Servo | 4 | TLP-101 |
| T-002 | Beta | Sensör | 1 | TLP-200 |

1. **Okuma:** Excel `pandas` ile okunur (tablo hâline gelir).
2. **Eşleştirme (`mapping`):** `{"Takım ID": "Takım ID", "Ürün Adı": "Ürün adı", "Ürün Liste No": "Talep ID", ...}` — "alan adı → Excel sütun adı".
3. **Temizlik (`prepare_frame`):** Boş satırlar atılır, `5.0` gibi sayılar `5` olur, Takım ID metne çevrilir.
4. **Gruplama (`groups`):** `T-001` → 2 satır, `T-002` → 1 satır.
5. **Ürün listesi (`extract_items`):** Her takımın satırları `{"no": 1, "pid": "TLP-100", "name": "Arduino", "qty": 2}` gibi kayıtlara dönüşür; sıra numarası burada verilir.
6. **Sayfalama:** Ürünler 16'şarlık parçalara bölünür (17. ürün yeni sayfaya).
7. **Doldurma (`make_workbook`):** Her sayfa için **boş** şablonun kopyası alınır; ürünler tabloya, takım bilgileri hücrelere yazılır.
8. **Çıktı:** Tek Excel, ZIP veya PDF; indirme düğmesi.

---------------------------------------------------------------------------------------------------

## 6. `zimmet_core.py` — fonksiyon fonksiyon

| Fonksiyon | Ne yapar? | Neden önemli? |
|---|---|---|
| `norm(value)` | Metni sadeleştirir: "Takım Adı" → `takimadi` (küçük harf, Türkçe karaktersiz, boşluksuz) | Başlıkları büyük/küçük harf ve Türkçe karakter farkı olmadan karşılaştırmak için |
| `REQUIRED_FIELDS`, `OPTIONAL_FIELDS`, `FIELD_ALIASES` | Hangi alanlar var; her alanın hangi başlıklarla anılabileceği ("Ürün Liste No" için `talep id`, `urun no`...) | **Sütun adı eşleşmiyorsa burayı düzenleyin** |
| `best_match`, `suggest_mapping` | Excel başlıklarını alanlara eşleştirir. Önce birebir eşleşme, olmazsa benzerlik; aynı sütun iki alana verilmez | Arayüzdeki otomatik öneriler |
| `clean(value)` | Boş → `""`, `12.0` → `12`, metin kenar boşluklarını siler | Excel'den gelen "tuhaf" değerleri düzeltir |
| `prepare_frame` | Takım ID'si boş olan satırları atar (veya üstten doldurur) | Gruplamanın doğru çalışması için |
| `DEFAULT_LAYOUT` | Şablon bilgisi bulunamazsa kullanılacak varsayılan hücre/sütunlar | Şablonunuz farklıysa buradaki değerleri değiştirebilirsiniz |
| `detect_layout` | Şablonda "Ürün Adı + Adet" başlık satırını ve "Takım Adı/Takım ID/Yetkili Kimlik/Kaptan" etiketlerini arayıp yerleşimi tahmin eder | "Şablon yerleşimi" kutularının otomatik dolması |
| `validate_layout` | Hücre adresi ve sütun harfi kutularında hata var mı bakar | Geçersiz adres yazılırsa çökmeden uyarı |
| `set_merged_value` | Birleştirilmiş hücreye yazarken değeri doğru (sol-üst) hücreye yazar | Birleşik hücrelere doğrudan yazılamaz |
| `safe_sheet_title` | Sekme adını Excel kurallarına uydurur (31 karakter, yasak işaret yok, aynı ad olursa `(2)`) | Takım ID'de `/` gibi işaretler olabilir |
| `_snapshot_images`, `_copy_extras` | Logo/resimleri, yazdırma alanını, yön ve sığdır ayarını her yeni sayfaya taşır | Kopyalanan sayfada logo kaybolmasın diye |
| `extract_items` | Takımın satırlarını ürün kayıtlarına çevirir ve **1,2,3 sıra numarasını** verir | Sıra numarası mantığı burada |
| `team_info` | Takım adı, kategori, yarışma, yetkili, kaptan bilgisini toplar; arayüzde yazdığınız metin varsa onu tercih eder | Yetkili/Kaptan kaynağı |
| `template_placeholders` | Şablonda `{{...}}` yer tutucusu var mı bakar | Arayüzdeki "yeri belirtilmedi" uyarısı için |
| `make_workbook` | **Ana fonksiyon.** Her takım/sayfa için boş şablonu kopyalar, doldurur, kullanılmayan sayfaları siler, bayt olarak döndürür | Excel çıktısının kendisi |
| `make_zip` | Her takım için ayrı Excel üretip ZIP yapar | "ZIP" seçeneği |
| `make_pdf`, `make_pdf_zip` | reportlab ile **sıfırdan** PDF çizer (şu anki v3 PDF'i). `PDF_DONUSUM_REHBERI.md` ile Excel'den çeviren yönteme geçilebilir | PDF çıktısı |
| `filter_by_status` (yorumda) | Durum filtresi | `REVIZYON_REHBERI.md` bölüm 3 |

`make_workbook` içinde önemli bir tasarım kararı: **her sayfa, hiç doldurulmamış şablondan kopyalanır.** (İlk sürümde bu yapılmıyordu;
2. takımın sayfasında 1. takımın ürünleri kalabiliyordu.) Önce tüm sayfalar boş şablondan kopyalanıp doldurulur, sonra
şablonun kendi sekmesi silinir.

---------------------------------------------------------------------------------------------------

## 7. `app.py` — bölüm bölüm

Her bölümün başında `# ---- ...` yorumu vardır; `Ctrl+F` ile arayabilirsiniz.

**7.1 Başlangıç:** `st.set_page_config` sayfa başlığını ve geniş düzeni ayarlar; `st.title` ekran başlığıdır.

**7.2 Kenar çubuğu (`with st.sidebar:`):** Dosya yükleme kutuları ve seçenekler. Değerler `source_file`, `template_file`, `fill_down`,
`output_type`, `output_mode` değişkenlerine atanır.

**7.3 Dosya kontrolü:** İki dosya yüklenmediyse `st.stop()` ile durur. Yüklenmişse baytlar okunur (`getvalue()`); böylece aynı dosya
birden çok kez güvenle okunabilir.

**7.4 Sayfa/başlık seçimi → `df`:** Seçilen sekme `pandas.read_excel` ile okunur. `dtype=object`, pandas'ın sütun türlerini kendi kendine
değiştirmesini engeller; değerler Excel'de göründüğü gibi kalır.

**7.5 Sütun eşleştirme:** `zc.suggest_mapping` önerileri üretir; her alan için bir `selectbox` çizilir. Sonuç `mapping` sözlüğünde toplanır.
Eksik zorunlu alan varsa `st.stop()`.

**7.6 Şablon yerleşimi:** `zc.detect_layout` tahmin yapar; kutular bu tahminle açılır ve `layout` sözlüğünü günceller. Hata varsa durur.

**7.7 Önizleme, Yetkili/Kaptan tablosu:** `zc.prepare_frame` ile veri temizlenir, `groupby` ile `groups` (takım listesi) oluşur. Özet tablo,
metrikler ve `st.data_editor` (düzenlenebilir tablo) burada. Tablodan çıkan `overrides` sözlüğü: `{takım_id: {"authority_id":..., "captain":...}}`.
(Durum filtresi açılırsa süzme tam `prepare_frame` satırının altına gelir.)

**7.8 Üretim:**
- `signature`: Dosyaların ve **tüm ayarların** parmak izi (SHA-256 özeti). Ayarlar değişirse parmak izi değişir.
- Düğmeye basılınca ilgili `make_...` fonksiyonu çağrılır; sonuç `st.session_state["result"]` içine yazılır (ekran yenilense bile kaybolmasın).
- İndirme düğmesi, yalnızca kayıtlı sonucun parmak izi **şu anki** ayarlarla aynıysa gösterilir. Böylece eski ayarlarla üretilmiş dosyayı
  yanlışlıkla indirmezsiniz.

---------------------------------------------------------------------------------------------------

## 8. Terimler sözlüğü

| Terim | Anlamı |
|---|---|
| `mapping` | "Alan adı → Excel sütun adı" sözlüğü (`"Miktar": "Adet"` gibi) |
| `layout` | Şablonda nereye yazılacağını söyleyen ayarlar (hücre adresleri, sütun harfleri, kapasite) |
| `groups` | Takımların listesi: her eleman (takım ID, o takımın satırları) |
| `items` | Bir takımın ürün kayıtları (sıra no, ürün no, ad, miktar) |
| `overrides` | Arayüzdeki tabloya elle yazdığınız Yetkili/Kaptan değerleri |
| Yer tutucu (placeholder) | Şablona yazdığınız `{{team_id}}` gibi, sonradan gerçek değerle değişen işaret |
| Birleşik hücre (merged cell) | Birden fazla hücrenin birleştirilmiş hali; yazı yalnızca sol-üst hücreye yazılabilir |
| `session_state` | Streamlit'in sayfa yenilense de unutmadığı hafıza |
| Rerun | Streamlit'in her etkileşimde `app.py`'yi baştan çalıştırması |
| Kapasite | Bir sayfadaki ürün satırı sayısı (varsayılan 16) |
| ZIP | Birden fazla dosyayı tek dosyada toplayan arşiv |

---------------------------------------------------------------------------------------------------

## 9. Sık sorular

**Başlıklarım farklı yazılmış, eşleşmiyor.** Arayüzde açılır listeden elle seçin. Kalıcı olsun isterseniz `FIELD_ALIASES` listesine
küçük harf ve Türkçe karaktersiz ekleyin (örn. `"urun ismi"`).

**Excel çıktısında Yetkili/Kaptan görünmüyor.** Şablonda yeri belirtilmemiştir. "Şablon yerleşimi"ne hücre adresini yazın veya
şablona `{{authority_id}}` / `{{captain}}` ekleyin.

**Takım ID'ler `1.0` gibi çıkıyor.** v3'te düzeltildi (`5.0` → `5`). Hâlâ oluyorsa Excel'de o sütunun biçimini kontrol edin.

**Bir takım hiç görünmüyor.** Takım ID hücresi boştur (satır atlanır) → sol çubuktan "Boş Takım ID hücrelerini üstteki değerle doldur"u deneyin;
ya da Durum filtresi açıksa tüm satırları "Satın almada" olabilir.

**Sıra numarası şablondaki yanlış sütuna yazılıyor.** "Sıra No sütunu" kutusuna doğru harfi yazın; yazmak istemiyorsanız kutuyu boşaltın.

**Kodu bozdum, geri dönmek istiyorum.** Değişiklik yapmadan önce klasörün kopyasını alın. `python -m pytest tests` komutu hangi parçanın bozulduğunu gösterir.
