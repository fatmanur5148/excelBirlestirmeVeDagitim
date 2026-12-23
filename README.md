# Zimmet Formu Hazırlama

Excel malzeme listesini, Excel zimmet şablonuna takım bazında aktarır.

## Dosyalar
| Dosya | Görev |
|---|---|
| `app.py` | Streamlit arayüzü |
| `zimmet_core.py` | Eşleştirme, şablon doldurma ve Excel/ZIP üretimi |
| `tests/test_core.py` | Otomatik testler (`pytest`) |
| `fonts/` | PDF için Türkçe karakterli font (GitHub'a yüklenmelidir) |
| `REVIZYON_REHBERI.md` | Nerede ne değiştirilir, Durum filtresi nasıl açılır |

## GitHub ve web üzerinde yayınlama
1. Bu klasörün içeriğini GitHub deposunun kök dizinine yükleyin.
2. https://share.streamlit.io/ adresinden GitHub hesabınızı bağlayın.
3. Depoyu, branch'i ve ana dosya olarak `app.py` dosyasını seçip Deploy edin.

## Yerel çalıştırma
```bash
pip install -r requirements.txt
streamlit run app.py
pytest tests        # isteğe bağlı: testler
```

## Özellikler
- Hiçbir sütun eşleşmesi zorunlu değildir; eşleşmeyen alan boş kalır. Takım ID'si olmayan satırlar Form No veya Takım Adı ile gruplanır.
- **Form No**, kaynaktaki başlık adına göre sütun harfinden bağımsız eşleşir; `formid` başlığı da desteklenir. Şablonda yeri yoksa Takım ID'nin altına eklenir.
- Çıktı türü: **Excel** veya **PDF**; ayrıca tek dosya ya da her takım için ayrı dosya (ZIP).
- Her sayfada **16 ürün** (ayarlanabilir); fazlası sonraki sayfaya geçer. Excel ve PDF aynı kuralı kullanır.
- **Yetkili Kimlik** ve **Kaptan** malzeme listesinden alınır; yoksa arayüzdeki tabloya yazılır ve forma işlenir.
- **Sıra No** 1, 2, 3... olarak yazılır; **Ürün Liste No** malzeme listesindeki **Talep ID** sütunundan alınır.
- Durum filtresi açıktır; varsayılan olarak boş veya Stokta olanlar eklenir, diğer durumlar hariç tutulur.
- Başlıklar benzerliğe göre önerilir; her eşleşme açılır listeden değiştirilebilir.
- Takım ID'leri kaynak dosyadan aynen alınır (`5.0` gibi Excel sayıları `5` olarak yazılır).
- Ürün Liste No eşleştirilmezse boş kalır; otomatik ID üretilmez.
- Şablonun düzeni, birleşik hücreleri, imza alanları, logosu ve yazdırma alanı her takım sayfasında korunur.
- Şablondaki başlık satırı ve "Takım Adı / Takım ID" etiketleri otomatik tahmin edilir; "Şablon yerleşimi" bölümünden değiştirilebilir.
- Şablonda `{{team_id}}`, `{{team_name}}`, `{{category}}`, `{{competition}}`, `{{page}}`, `{{pages}}` yer tutucuları kullanılabilir.
- Bir takımın ürün sayısı sayfa kapasitesini aşarsa devam sayfaları (`T-002 (2)`) otomatik oluşturulur.
- Takım ID yalnızca grubun ilk satırındaysa "boş hücreleri doldur" seçeneği kullanılabilir.

## Notlar
- Girdi ve çıktı Excel'dir; Word/PDF veya veritabanı kullanılmaz.
- Şablondaki koşullu biçimlendirme ve grafikler sayfa kopyalamada taşınmaz (openpyxl sınırı).
- Dosyalar kalıcı olarak saklanmaz. Herkese açık uygulama bağlantısında hassas belge yüklemeyin.
