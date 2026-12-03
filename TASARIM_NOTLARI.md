# Tasarım ve bakım notları

- `zimmet_core.FIELD_ALIASES`: Farklı Excel başlıklarını eşleştirmek için Türkçe başlık sözlüğü.
- `best_match` / `suggest_mapping`: Başlık önerisi üretir; aynı sütun iki alana önerilmez. "Ürün Liste No" için eşik yüksektir (yanlışlıkla "Ürün linki" seçilmesin diye).
- `detect_layout`: Şablonda "Ürün Adı + Adet/Miktar" başlık satırını ve "Takım Adı / Takım ID" etiketlerini arar; bulamazsa varsayılanı kullanır (ürün satırları 9-24, B/D/G sütunları, G2/G3 bilgi hücreleri).
- `make_workbook`: Her sayfa, doldurulmamış şablondan kopyalanır (önceki takımın verisi sızmaz). Örnek içerik temizlenir, görseller ve yazdırma alanı taşınır, şablon sayfaları çıktıdan çıkarılır.
- `make_zip`: Her takım için ayrı .xlsx üretir.
- Ürün liste numarası kaynakta yoksa boş bırakılır; numara üretilmez.

- `make_pdf`: reportlab ile sabit form düzeni çizer (şablondan bağımsız). Font: `fonts/DejaVuSans*.ttf`.
- Sıra No: `extract_items` içinde 1..n atanır; `layout["col_no"]` boşsa Excel'e yazılmaz.
- Durum filtresi: `DURUM-FİLTRESİ [ADIM 1-3]` yorum blokları (zimmet_core.py x2, app.py x1).
- `team_info`: takım üst bilgilerini (Excel + kullanıcı metni `overrides`) birleştirir. Excel'e `authority_cell`/`captain_cell` veya `{{authority_id}}`/`{{captain}}` yer tutucularıyla yazılır; PDF'te sabit satırlardır.
- PDF: her sayfa `per_page` (varsayılan 16) satırdır; uzun adlarda yazı boyutu kademeli küçülür.
