# PDF çıktısını Excel'in birebir aynısı yapmak (Excel → PDF dönüşümü)

> Not: Projede çıktı Word değil **Excel**. Mesajınızdaki "word" ifadesini "Excel çıktısı" olarak anladım.
> İstediğiniz: PDF ayrıca sıfırdan çizilmesin; **Excel çıktısı üretilsin ve o Excel PDF'e çevrilsin.**
> Böylece iki çıktı birebir aynı görünür, yalnızca uzantı (.xlsx / .pdf) farklı olur.

Bu rehber, projenin **v3** sürümü üzerinden yazıldı. Anlatılan adımları bir kopya üzerinde uygulayıp
uygulamayı arayüzden (hem "Tek dosya" hem "ZIP" seçeneğiyle) çalıştırarak denedim; çıktı PDF'i Excel'in aynısı çıktı
(logo, hücre düzeni, Yetkili/Kaptan dahil).

---------------------------------------------------------------------------------------------------

## 1. Şimdi ne oluyor, ne olacak?

| | Şimdi (v3) | Yeni yöntem |
|---|---|---|
| Excel çıktısı | `make_workbook` şablonu doldurur | Aynı |
| PDF çıktısı | `make_pdf` reportlab ile **sıfırdan çizer** (şablona benzemez) | Önce `make_workbook` ile Excel üretilir, **sonra o Excel PDF'e çevrilir** |
| Görünüm | İkisi farklı | **Birebir aynı** |

Akış şeması:

```
Malzeme Excel'i + Şablon  ──►  make_workbook()  ──►  doldurulmuş .xlsx  ──►  [Excel çıktısı seçildiyse: indir]
                                                              │
                                                              └──►  LibreOffice (arka planda)  ──►  .pdf  ──►  [PDF seçildiyse: indir]
```

## 2. Neden LibreOffice?

Excel dosyasını PDF'e çevirmek için bir "Excel motoruna" ihtiyaç vardır. Python tek başına bunu yapamaz.
Seçenekler:

| Yöntem | Artı | Eksi |
|---|---|---|
| **LibreOffice** (önerilen) | Ücretsiz; Windows, Mac, Linux ve sunucuda çalışır; arka planda sessiz çalışır | Kurulması gerekir; yazı tipleri Excel'dekinden küçük farklar gösterebilir |
| Microsoft Excel'in kendisi (`pywin32`) | Excel ile birebir aynı sonuç | **Yalnızca Windows + Excel kurulu** bilgisayarda çalışır; web sunucusunda (Streamlit Cloud) çalışmaz |

Bu rehber LibreOffice'i anlatıyor; çünkü hem sizin bilgisayarınızda hem web yayınında çalışabilen tek seçenek bu.

## 3. Önce LibreOffice'i kurun (bir kez)

**Kendi bilgisayarınızda (Windows):**
1. https://www.libreoffice.org/download adresinden indirip kurun (varsayılan ayarlarla).
2. Kontrol için PowerShell'de:
   ```powershell
   & "C:\Program Files\LibreOffice\program\soffice.exe" --version
   ```
   Bir sürüm numarası yazarsa tamam. PATH ayarı yapmanız **gerekmez**; kod bu klasörü kendisi arar.
3. Kurulumdan sonra çalışan uygulamayı kapatıp yeniden başlatın.

**Web'de yayınlarsanız (Streamlit Community Cloud):** deponun kök dizinine `packages.txt` adlı bir dosya açıp içine şunu yazın:
```
libreoffice-calc
```
(Bunu burada deneyemedim; Streamlit'in `packages.txt` yöntemi standarttır ama ilk açılış yavaşlayabilir.)
Sunucuda Excel'deki yazı tipleri (Calibri, Arial) olmayabilir; LibreOffice benzer bir yazı tipi kullanır, bu yüzden satır
sonları çok az kayabilir. Önce yerelde, sonra yayında kontrol edin.

## 4. Değişiklikler (3 adım)

### ADIM 1 — Yeni dosya oluşturun: `pdf_donusum.py`

`app.py` ile **aynı klasöre** `pdf_donusum.py` adında yeni bir dosya açın ve şunu yapıştırın
(ya da bu rehberle birlikte verdiğim `pdf_donusum.py` dosyasını klasöre kopyalayın):

```python
import os
import shutil
import subprocess
import tempfile
from pathlib import Path


def find_soffice():
    """LibreOffice'in 'soffice' programını bulur; bulamazsa None döner."""
    for name in ("soffice", "libreoffice", "soffice.exe"):
        path = shutil.which(name)
        if path:
            return path
    for path in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(path):
            return path
    return None


def excel_files_to_pdf(files, timeout_per_file=60):
    """files = {"T-001": xlsx_bayt, ...}  ->  {"T-001": pdf_bayt, ...}
    Tüm dosyaları LibreOffice'i TEK SEFER çalıştırarak çevirir (dosya başına ayrı çalıştırmaktan çok hızlıdır)."""
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("PDF çıktısı için LibreOffice gerekli ama bulunamadı. "
                           "https://www.libreoffice.org adresinden kurup uygulamayı yeniden başlatın.")
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        paths = {}
        for i, (name, data) in enumerate(files.items()):
            p = tmp / f"f{i:04d}.xlsx"          # dosya adı güvenli olsun diye sıra numarası kullanılır
            p.write_bytes(data)
            paths[name] = p
        cmd = [soffice, f"-env:UserInstallation={(tmp / 'profile').as_uri()}",
               "--headless", "--convert-to", "pdf", "--outdir", str(tmp)] + [str(p) for p in paths.values()]
        proc = subprocess.run(cmd, capture_output=True, text=True,
                              timeout=max(120, timeout_per_file * len(paths)))
        result = {}
        for name, p in paths.items():
            out = p.with_suffix(".pdf")
            if not out.exists():
                raise RuntimeError(f"'{name}' PDF'e çevrilemedi. {proc.stderr or proc.stdout}")
            result[name] = out.read_bytes()
        return result
```

**Bu kod ne yapıyor?**
- `find_soffice()`: Bilgisayarda LibreOffice'in çalıştırıcı dosyasını (`soffice`) arar. Önce PATH'e, sonra `C:\Program Files\LibreOffice\...`
  gibi bilinen yerlere bakar. Bulamazsa `None` döner.
- `excel_files_to_pdf(files)`: `{ "ad": xlsx_baytları }` sözlüğü alır, `{ "ad": pdf_baytları }` döndürür.
  - Geçici bir klasör açar ve Excel dosyalarını oraya yazar (`f0000.xlsx`, `f0001.xlsx`...). Gerçek ad yerine sıra numarası
    kullanılır; böylece takım adındaki Türkçe karakter ve özel işaretler sorun çıkarmaz.
  - `soffice --headless --convert-to pdf ...` komutunu **tek sefer** çalıştırır: `--headless` ekrana pencere açmaz,
    `--convert-to pdf` çeviriyi yapar, `--outdir` çıktı klasörüdür.
  - `-env:UserInstallation=...` satırı LibreOffice'e **geçici bir profil** verir. Bu sayede sizin açık LibreOffice pencereniz
    varsa çakışma olmaz ve aynı anda birden fazla kullanıcı da çalışabilir.
  - Çeviri bitince PDF dosyaları okunur, geçici klasör otomatik silinir.
  - PDF üretilemezse (`out.exists()` yok) anlamlı bir hata verir; bu hata arayüzde "Form oluşturulamadı: ..." olarak görünür.

### ADIM 2 — `zimmet_core.py` içine iki fonksiyon ekleyin

**Nereye:** `zimmet_core.py` dosyasında şu başlığı bulun (`Ctrl+F`):
```
# PDF çıktısı (reportlab ile
```
Bu başlığın **hemen üstündeki** `# ------` çizgisinin de üstüne (yani `make_zip` fonksiyonundan sonra, iki boş satır bırakarak)
aşağıdaki bloğu yapıştırın:

```python
# --------------------------------------------------------------------------
# PDF = Excel çıktısının PDF'e çevrilmiş hali (LibreOffice ile; görünüm Excel ile birebir aynıdır)
# --------------------------------------------------------------------------
def make_pdf_from_excel(template_bytes, template_sheet, teams, mapping, layout, overrides=None):
    """Önce Excel çıktısını üretir, sonra PDF'e çevirir. (pdf_bayt, uyarılar) döndürür."""
    from pdf_donusum import excel_files_to_pdf
    xlsx, warnings = make_workbook(template_bytes, template_sheet, teams, mapping, layout, overrides)
    return excel_files_to_pdf({"tum": xlsx})["tum"], warnings


def make_pdf_zip_from_excel(template_bytes, template_sheet, teams, mapping, layout, overrides=None):
    """Her takım için ayrı Excel üretip hepsini PDF'e çevirir; PDF'leri ZIP olarak döndürür."""
    from pdf_donusum import excel_files_to_pdf
    files, warnings = {}, []
    for team_id, rows in teams:
        data, w = make_workbook(template_bytes, template_sheet, [(team_id, rows)], mapping, layout, overrides)
        files[team_id] = data
        warnings += w
    pdfs = excel_files_to_pdf(files)
    buf, used = io.BytesIO(), set()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for team_id, pdf in pdfs.items():
            name = re.sub(r'[\\/:*?"<>|]+', "-", str(team_id)).strip() or "takim"
            candidate, n = name, 2
            while candidate in used:
                candidate, n = f"{name}-{n}", n + 1
            used.add(candidate)
            zf.writestr(f"{candidate}.pdf", pdf)
    return buf.getvalue(), warnings
```

**Bu kod ne yapıyor?**
- `make_pdf_from_excel`: Mevcut `make_workbook` ile Excel'i üretir (aynı ayarlar, aynı şablon, aynı Yetkili/Kaptan), sonra
  `excel_files_to_pdf` ile PDF'e çevirir. Tek PDF'te her takım ayrı sayfa(lar) olur, tıpkı Excel'de ayrı sekmeler gibi.
- `make_pdf_zip_from_excel`: Her takım için **ayrı** Excel üretir, hepsini tek seferde PDF'e çevirir ve PDF'leri ZIP'e koyar.
- `from pdf_donusum import ...` fonksiyonların **içinde** yazıldı; bu sayede PDF seçmeyen kullanıcıda dosya hiç aranmaz.

### ADIM 3 — `app.py` içinde PDF dalını değiştirin

`app.py` içinde şu satırı arayın (`Ctrl+F`): `build = zc.make_pdf_zip if as_zip else zc.make_pdf`

**Eski hali:**
```python
            if as_pdf:
                build = zc.make_pdf_zip if as_zip else zc.make_pdf
                data, warnings = build(groups, mapping, per_page=int(layout["capacity"]), overrides=overrides)
            else:
                build = zc.make_zip if as_zip else zc.make_workbook
                data, warnings = build(template_bytes, template_sheet, groups, mapping, layout, overrides)
```

**Yeni hali:**
```python
            if as_pdf:
                build = zc.make_pdf_zip_from_excel if as_zip else zc.make_pdf_from_excel
                data, warnings = build(template_bytes, template_sheet, groups, mapping, layout, overrides)
            else:
                build = zc.make_zip if as_zip else zc.make_workbook
                data, warnings = build(template_bytes, template_sheet, groups, mapping, layout, overrides)
```

Fark: PDF dalında artık reportlab fonksiyonları değil, Excel'den çeviren yeni fonksiyonlar çağrılıyor ve **iki dal aynı
parametreleri** alıyor. İsterseniz ikisini tek satıra birleştirebilirsiniz:
```python
            if as_pdf:
                build = zc.make_pdf_zip_from_excel if as_zip else zc.make_pdf_from_excel
            else:
                build = zc.make_zip if as_zip else zc.make_workbook
            data, warnings = build(template_bytes, template_sheet, groups, mapping, layout, overrides)
```

Hepsi bu. Uygulamayı yeniden başlatıp (`python -m streamlit run app.py`) **Çıktı türü → PDF** seçin.

## 5. PDF'in Excel'deki gibi çıkması için şablonda yapılacaklar

PDF, Excel'in **yazdırma çıktısıdır**. Excel'de "Yazdır" dediğinizde ne çıkıyorsa PDF'te o çıkar. Bu yüzden asıl ayarlar
**şablon Excel dosyasında** yapılır (kodda değil). Şablonu Excel'de açıp:

1. **Sayfa Düzeni → Yazdırma Alanı → Yazdırma Alanını Ayarla:** Formun tamamını (logo ve imza alanı dahil) seçin.
2. **Sayfa Düzeni → Boyut / Yön:** A4 ve Dikey veya Yatay (ihtiyaca göre).
3. **Sayfa Düzeni → Sığdır:** Genişlik = 1 sayfa, Yükseklik = 1 sayfa. (Bu olmazsa form 2 PDF sayfasına bölünebilir.)
4. **Kenar Boşlukları:** Dar / Normal; form kenara taşmasın.
5. **Dosya → Yazdır** ekranında önizlemeye bakın: orada tek sayfa düzgün görünüyorsa PDF de düzgün olur.
6. Kaydedip şablonu uygulamaya yeniden yükleyin.

Proje bu ayarları her takım sayfasına **otomatik taşır** (yazdırma alanı, yön, sığdır ayarı; denedim). Yani her takımın
sayfası şablondaki gibi basılır.

**Kontrol:** PDF'in sayfa sayısı, Excel'deki sekme sayısına eşit olmalı (4 sekme → 4 sayfa). Fazlaysa bir sekme iki sayfaya
taşıyor demektir; yukarıdaki 1. ve 3. maddeyi tekrar kontrol edin.

## 6. Eski PDF kodunu ne yapmalı?

`make_pdf`, `make_pdf_zip`, `fonts/` klasörü ve `reportlab` artık **kullanılmıyor** ama zararsız duruyor.
- **Hiçbir şey yapmanız gerekmez.** Silmezseniz proje yine çalışır.
- Silmek isterseniz: `make_pdf` ve `make_pdf_zip` fonksiyonlarını, `fonts/` klasörünü ve `requirements.txt` içindeki
  `reportlab` satırını silin; **ayrıca** `tests/test_core.py` içindeki `test_pdf` ve `test_pdf_16_per_page` testlerini de silin
  (yoksa bu testler "make_pdf bulunamadı" diye hata verir).

## 7. Sorun giderme

| Gördüğünüz | Neden | Çözüm |
|---|---|---|
| "PDF çıktısı için LibreOffice gerekli ama bulunamadı" | LibreOffice kurulu değil veya farklı bir klasörde | Bölüm 3'ü uygulayın. Farklı klasördeyse `find_soffice` içindeki yol listesine kendi yolunuzu ekleyin |
| PDF'te form 2 sayfaya bölünüyor | Şablonda yazdırma alanı/sığdır ayarı yok | Bölüm 5, madde 1-3 |
| PDF'te yazılar Excel'dekinden farklı / satır kayıyor | LibreOffice'te o yazı tipi yok, benzeri kullanıldı | Şablonda yaygın bir yazı tipi (Arial) kullanın; sunucuda yazı tipi paketi kurun |
| Logo PDF'te yok | Logo şablona "resim" olarak eklenmemiş (örn. şekil/WordArt) | Logoyu Ekle → Resim ile ekleyin; `png`/`jpg` olsun |
| Çok yavaş | Çok takım var | Tek PDF seçeneği en hızlısıdır; ZIP'te de dosyalar tek seferde çevrilir (saniyeler sürer) |
| `TimeoutExpired` | Dönüşüm 2 dakikayı aştı | `excel_files_to_pdf` içindeki `timeout_per_file=60` değerini artırın |
| Sayfa numarası ("Sayfa 1/2") yok | Eski PDF'te alt bilgi reportlab ile çiziliyordu | Şablonda Ekle → Üst Bilgi/Alt Bilgi ile ekleyin ya da `{{page}}/{{pages}}` yer tutucusunu bir hücreye yazın |

**Önemli fark:** Eski PDF'teki otomatik "Takım: ..., Sayfa 1/2" alt bilgisi ve boş "TESLİM EDEN/ALAN" kutuları artık yok;
çünkü PDF artık **şablonunuzun kendisi**. Şablonda ne varsa o basılır. İmza alanları zaten şablonunuzda var.

## 8. Alternatif: Excel kurulu Windows bilgisayarda Excel'in kendisiyle çevirmek

Yalnızca kendi bilgisayarınızda kullanacaksanız ve Microsoft Excel kuruluysa, LibreOffice yerine Excel kullanılabilir
(`python -m pip install pywin32`). Yaklaşık mantığı:
```python
import win32com.client
excel = win32com.client.Dispatch("Excel.Application")
excel.Visible = False
wb = excel.Workbooks.Open(r"C:\yol\zimmet.xlsx")
wb.ExportAsFixedFormat(0, r"C:\yol\zimmet.pdf")   # 0 = PDF
wb.Close(False)
excel.Quit()
```
**Bu yöntemi burada test edemedim** (sunucumda Windows/Excel yok). Web yayınında çalışmaz. Önerim LibreOffice'tir.
