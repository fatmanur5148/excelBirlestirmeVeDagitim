# Excel şablonu hazırlama ve eşleştirme rehberi

## Kaynak Excel
Proje açıklamasında kaynak sütunları şu şekilde verilmiştir:

A Takım ID  
B Takım adı  
C Kategori adı  
D Yarışma adı  
E Ürün adı  
F Ürün linki  
G Alternatif ürün linki  
H Miktar  
I Birim  
J Birim fiyatı  
K Toplam fiyat  
L Kategori  
M Açıklama  
N Talep sebebi  
O Durum  

Not: Bu listede Ürün ID sütunu ayrıca tanımlanmamıştır. Gerçek dosyada varsa uygulama arayüzünde seçin. Yoksa uygulama ID üretmez.

## Zimmet Excel şablonu
- Şablonun bir kopyası üzerinde çalışılır.
- Takım bilgileri için `{{team_id}}`, `{{team_name}}`, `{{category}}`, `{{competition}}` yer tutucuları kullanılabilir.
- Ürün tablosunun başlık satırı arayüzden seçilir.
- Başlık satırının hemen altında biçimlendirilmiş bir örnek ürün satırı bulundurulmalıdır.
- Ürün tablosu başlıklarını anlaşılır ve mümkünse `Ürün ID`, `Ürün adı`, `Miktar`, `Birim`, `Birim fiyatı`, `Toplam fiyat` şeklinde tutun.

## Eşleştirme
Bu ilk sürüm kaynak kayıtları Takım ID üzerinden gruplar. Ürün ID değerini yeni üretmez veya değiştirmez. İleride zimmet envanteriyle ürün ID üzerinden çapraz kontrol eklenecekse gerçek şablon ve envanter dosyası incelenerek ayrı bir eşleştirme kuralı eklenmelidir.
