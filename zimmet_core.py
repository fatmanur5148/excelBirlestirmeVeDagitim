"""Zimmet formu hazırlama - iş mantığı (arayüzden bağımsız, test edilebilir)."""
import io
import re
from pathlib import Path
from xml.sax.saxutils import escape
import unicodedata
import zipfile
from copy import copy
from difflib import SequenceMatcher

import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple

# --------------------------------------------------------------------------
# Başlık normalizasyonu ve eşleştirme
# --------------------------------------------------------------------------
_TR = str.maketrans({"ı": "i", "İ": "i", "ş": "s", "Ş": "s", "ğ": "g", "Ğ": "g",
                     "ü": "u", "Ü": "u", "ö": "o", "Ö": "o", "ç": "c", "Ç": "c"})


def norm(value):
    """Türkçe karakterleri, büyük/küçük harfi ve noktalamayı sadeleştirir."""
    value = str(value if value is not None else "").translate(_TR).strip().lower()
    value = unicodedata.normalize("NFKD", value)
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "", value)


REQUIRED_FIELDS = ["Takım ID", "Takım Adı", "Ürün Adı", "Miktar"]
OPTIONAL_FIELDS = ["Ürün Liste No", "Kategori Adı", "Yarışma Adı", "Yetkili Kimlik", "Kaptan"]

FIELD_ALIASES = {
    "Takım ID": ["takim id", "takim kodu", "team id", "takim no"],
    "Takım Adı": ["takim adi", "takim", "ekip adi", "team name"],
    "Ürün Adı": ["urun adi", "malzeme adi", "urun", "malzeme", "product name"],
    "Miktar": ["miktar", "adet", "quantity"],
    "Ürün Liste No": ["talep id", "talep no", "talep numarasi", "urun liste no", "urun no", "urun kodu",
                      "stok kodu", "product id", "urun id"],
    "Kategori Adı": ["kategori adi", "yarisma kategorisi"],
    "Yarışma Adı": ["yarisma adi", "yarisma", "competition"],
    "Yetkili Kimlik": ["yetkili kimlik", "yetkili kimlik no", "yetkili kimligi", "yetkili tc", "yetkili"],
    "Kaptan": ["kaptan", "takim kaptani", "kaptan adi", "kaptan ad soyad"],
}
## >>> DURUM-FİLTRESİ [ADIM 1/3] — zimmet_core.py (yorumu kaldırmak için satırları seçip Ctrl+/ )
## Durum sütunu eşleştirme listesine eklenir; arayüzde "Durum (isteğe bağlı)" kutusu görünür.
# OPTIONAL_FIELDS.append("Durum")
# FIELD_ALIASES["Durum"] = ["durum", "talep durumu", "status"]
## <<< DURUM-FİLTRESİ [ADIM 1/3] SONU

# Bu alanlarda yanlış öneri riski yüksek olduğundan eşik daha sıkıdır.
FUZZY_THRESHOLD = {"Ürün Liste No": 0.85}
DEFAULT_THRESHOLD = 0.75


def best_match(target, columns, taken=()):
    """(skor, sütun) döndürür. Önce birebir eşleşme, sonra benzerlik aranır."""
    aliases = [norm(target)] + [norm(a) for a in FIELD_ALIASES.get(target, [])]
    scored = []
    for col in columns:
        if col in taken:
            continue
        c = norm(col)
        score = 1.0 if c in aliases else max(SequenceMatcher(None, a, c).ratio() for a in aliases)
        scored.append((score, col))
    scored.sort(key=lambda x: x[0], reverse=True)
    threshold = FUZZY_THRESHOLD.get(target, DEFAULT_THRESHOLD)
    if scored and scored[0][0] >= threshold:
        return scored[0]
    return (0.0, None)


def suggest_mapping(columns):
    """Tüm alanlar için, aynı sütunu iki kez kullanmadan öneri üretir."""
    columns = list(columns)
    taken, result = set(), {}
    # Birebir eşleşmeler önce dağıtılır.
    for field in REQUIRED_FIELDS + OPTIONAL_FIELDS:
        score, col = best_match(field, columns, taken)
        result[field] = (score, col)
        if col is not None and score == 1.0:
            taken.add(col)
    for field in REQUIRED_FIELDS + OPTIONAL_FIELDS:
        score, col = result[field]
        if col is None or score == 1.0:
            continue
        score, col = best_match(field, columns, taken)
        result[field] = (score, col)
        if col is not None:
            taken.add(col)
    return result


# --------------------------------------------------------------------------
# Değer temizleme
# --------------------------------------------------------------------------
def clean(value):
    """NaN -> '', 12.0 -> 12, diğerlerini olduğu gibi bırakır."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, str):
        return value.strip()
    return value


def prepare_frame(df, team_id_col, fill_down=False):
    """Boş satırları atar, Takım ID'yi metne çevirir ve '_team_id' sütunu ekler."""
    df = df.dropna(how="all").copy()
    ids = df[team_id_col].map(lambda v: clean(v))
    ids = ids.replace("", pd.NA)
    if fill_down:
        ids = ids.ffill()
    ids = ids.map(lambda v: "" if pd.isna(v) else str(v).strip())
    df["_team_id"] = ids
    return df[df["_team_id"] != ""].copy()


# --------------------------------------------------------------------------
# Şablon yerleşimi
# --------------------------------------------------------------------------
DEFAULT_LAYOUT = {
    "team_name_cell": "G2", "team_id_cell": "G3",
    "authority_cell": "", "captain_cell": "",   # boşsa hücreye yazılmaz (yer tutucu kullanılabilir)
    "start_row": 9, "capacity": 16,
    "col_no": "A", "col_id": "B", "col_name": "D", "col_qty": "G",
}


def _right_of(ws, cell):
    """Etiket hücresinin (birleşikse bitişinin) sağındaki hücrenin adresi."""
    col = cell.column
    for rng in ws.merged_cells.ranges:
        if cell.coordinate in rng:
            col = rng.max_col
            break
    return f"{get_column_letter(col + 1)}{cell.row}"


def detect_layout(ws):
    """Şablondaki başlık satırını ve takım bilgi hücrelerini tahmin eder.
    Bulunamayan değerler için DEFAULT_LAYOUT kullanılır."""
    layout = dict(DEFAULT_LAYOUT)
    layout["detected_table"] = False
    layout["detected_info"] = False
    nos = {"sirano", "sirasno", "sno", "sira", "no"}
    ids = {"urunlistesino", "urunlisteno", "urunno", "urunid", "urunkodu"}
    names = {"urunadi", "malzemeadi", "urun", "malzeme"}
    qtys = {"adet", "miktar"}
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 60)):
        found = {}
        for c in row:
            n = norm(c.value) if isinstance(c.value, str) else ""
            if n in nos and "no" not in found:
                found["no"] = c.column_letter
            elif n in ids and "id" not in found:
                found["id"] = c.column_letter
            elif n in names and "name" not in found:
                found["name"] = c.column_letter
            elif n in qtys and "qty" not in found:
                found["qty"] = c.column_letter
        if "name" in found and "qty" in found:
            header_row = row[0].row
            layout["col_name"], layout["col_qty"] = found["name"], found["qty"]
            if "id" in found:
                layout["col_id"] = found["id"]
            if "no" in found:
                layout["col_no"] = found["no"]
            layout["start_row"] = header_row + 1
            layout["detected_table"] = True
            break
    limit = header_row if header_row else 12
    labels = {"takimadi": "team_name_cell", "takimid": "team_id_cell", "takimkodu": "team_id_cell",
              "yetkilikimlik": "authority_cell", "yetkilikimlikno": "authority_cell",
              "yetkilikimligi": "authority_cell", "kaptan": "captain_cell",
              "takimkaptani": "captain_cell", "kaptanadi": "captain_cell"}
    for row in ws.iter_rows(min_row=1, max_row=limit):
        for c in row:
            if isinstance(c.value, str) and norm(c.value) in labels:
                layout[labels[norm(c.value)]] = _right_of(ws, c)
                layout["detected_info"] = True
    return layout


def validate_layout(layout):
    """Hatalı alan adlarını liste olarak döndürür."""
    errors = []
    for key in ("team_name_cell", "team_id_cell"):
        try:
            coordinate_to_tuple(str(layout[key]).upper())
        except Exception:
            errors.append(f"Geçersiz hücre adresi: {layout[key]}")
    for key in ("authority_cell", "captain_cell"):
        if str(layout.get(key, "")).strip():
            try:
                coordinate_to_tuple(str(layout[key]).upper())
            except Exception:
                errors.append(f"Geçersiz hücre adresi: {layout[key]}")
    for key in ("col_no", "col_id", "col_name", "col_qty"):
        if key == "col_no" and not str(layout.get(key, "")).strip():
            continue  # Sıra No sütunu boşsa numara yazılmaz
        try:
            column_index_from_string(str(layout[key]).upper())
        except Exception:
            errors.append(f"Geçersiz sütun harfi: {layout[key]}")
    if int(layout["start_row"]) < 1 or int(layout["capacity"]) < 1:
        errors.append("Başlangıç satırı ve satır sayısı en az 1 olmalıdır.")
    return errors


# --------------------------------------------------------------------------
# Excel yazma yardımcıları
# --------------------------------------------------------------------------
def set_merged_value(ws, row, col, value):
    """Birleştirilmiş hücrelerde yalnızca sol-üst hücreye yazar."""
    cell = ws.cell(row, col)
    for merged in ws.merged_cells.ranges:
        if cell.coordinate in merged:
            cell = ws.cell(merged.min_row, merged.min_col)
            break
    cell.value = value


def _write(ws, coord, value):
    row, col = coordinate_to_tuple(str(coord).upper())
    set_merged_value(ws, row, col, value)


def safe_sheet_title(value, used):
    title = re.sub(r"[\[\]:*?/\\]", "-", str(value or "Takım")).strip()[:31] or "Takım"
    candidate, n = title, 2
    while candidate.lower() in {u.lower() for u in used}:
        suffix = f" ({n})"
        candidate = title[:31 - len(suffix)] + suffix
        n += 1
    used.add(candidate)
    return candidate


def _snapshot_images(src):
    """Kaynak sayfadaki görselleri bir kez bayt olarak okur (akış tekrar okunamaz)."""
    snap = []
    for img in getattr(src, "_images", []):
        try:
            snap.append((img._data(), copy(img.anchor), img.width, img.height))
        except Exception:
            pass
    return snap


def _copy_extras(src, dst, images):
    """copy_worksheet'in kopyalamadığı görselleri ve yazdırma ayarlarını taşır."""
    for data, anchor, width, height in images:
        new = XLImage(io.BytesIO(data))
        new.anchor = copy(anchor)
        new.width, new.height = width, height
        dst.add_image(new)
    try:
        dst.sheet_view.showGridLines = src.sheet_view.showGridLines
        dst.sheet_properties.pageSetUpPr = copy(src.sheet_properties.pageSetUpPr)
        dst.print_title_rows = src.print_title_rows
    except Exception:
        pass
    try:
        if src.print_area:
            dst.print_area = src.print_area.split("!")[-1].replace("$", "")
    except Exception:
        pass


def _replace_placeholders(ws, values):
    pattern = re.compile(r"\{\{\s*(\w+)\s*\}\}")
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and "{{" in c.value:
                c.value = pattern.sub(lambda m: str(values.get(m.group(1), m.group(0))), c.value)


def extract_items(rows, mapping):
    """Takım satırlarından ürün listesini çıkarır; tamamen boş satırları atlar."""
    items = []
    for _, r in rows.iterrows():
        name = clean(r.get(mapping["Ürün Adı"], ""))
        qty = clean(r.get(mapping["Miktar"], ""))
        pid = clean(r.get(mapping["Ürün Liste No"], "")) if mapping.get("Ürün Liste No") else ""
        if name == "" and qty == "":
            continue
        items.append({"name": name, "qty": qty, "pid": pid})
    for no, item in enumerate(items, 1):  # 1, 2, 3 ... takım içinde kesintisiz sıra numarası
        item["no"] = no
    return items


def _first_value(rows, col):
    if not col:
        return ""
    for v in rows[col]:
        v = clean(v)
        if v != "":
            return v
    return ""


def team_info(team_id, rows, mapping, overrides=None):
    """Takımın form üst bilgilerini döndürür. 'overrides' (kullanıcının arayüzde yazdığı
    metinler) varsa Excel'deki değerin yerine geçer: {takım_id: {"authority_id":..., "captain":...}}"""
    info = {
        "team_id": team_id,
        "team_name": _first_value(rows, mapping.get("Takım Adı")),
        "category": _first_value(rows, mapping.get("Kategori Adı")),
        "competition": _first_value(rows, mapping.get("Yarışma Adı")),
        "authority_id": _first_value(rows, mapping.get("Yetkili Kimlik")),
        "captain": _first_value(rows, mapping.get("Kaptan")),
    }
    for key, value in (overrides or {}).get(team_id, {}).items():
        if key in ("authority_id", "captain"):
            info[key] = clean(value)
    return info


def template_placeholders(ws):
    """Şablon sayfasında bulunan {{yer_tutucu}} adlarını döndürür."""
    found = set()
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                found.update(re.findall(r"\{\{\s*(\w+)\s*\}\}", c.value))
    return found


# --------------------------------------------------------------------------
# Ana üretim fonksiyonları
# --------------------------------------------------------------------------
def make_workbook(template_bytes, template_sheet, teams, mapping, layout, overrides=None):
    """Her takım için şablonun temiz bir kopyasını doldurur.
    Takımda satır sayısı şablon kapasitesini aşarsa devam sayfaları üretir.
    (bytes, uyarılar) döndürür."""
    errors = validate_layout(layout)
    if errors:
        raise ValueError("; ".join(errors))
    if not teams:
        raise ValueError("İşlenecek takım bulunamadı.")

    wb = load_workbook(io.BytesIO(template_bytes))
    base = wb[template_sheet]
    base.title = "__sablon__"
    images = _snapshot_images(base)
    start, cap = int(layout["start_row"]), int(layout["capacity"])
    no_letter = str(layout.get("col_no", "") or "").strip()
    c_no = column_index_from_string(no_letter.upper()) if no_letter else None
    c_id = column_index_from_string(str(layout["col_id"]).upper())
    c_name = column_index_from_string(str(layout["col_name"]).upper())
    c_qty = column_index_from_string(str(layout["col_qty"]).upper())

    used, created, warnings = set(), [], []
    for team_id, rows in teams:
        items = extract_items(rows, mapping)
        pages = [items[i:i + cap] for i in range(0, len(items), cap)] or [[]]
        if len(pages) > 1:
            warnings.append(f"{team_id}: {len(items)} ürün var, {len(pages)} sayfaya bölündü (sayfa başına {cap}).")
        info = team_info(team_id, rows, mapping, overrides)
        info["pages"] = len(pages)
        # Türkçe yer tutucu adları da çalışsın: {{yetkili_kimlik}}, {{kaptan}}
        info["yetkili_kimlik"], info["kaptan"] = info["authority_id"], info["captain"]
        for page_no, chunk in enumerate(pages, 1):
            ws = wb.copy_worksheet(base)  # her zaman boş şablondan kopyalanır
            _copy_extras(base, ws, images)
            ws.title = safe_sheet_title(team_id if page_no == 1 else f"{team_id} ({page_no})", used)
            created.append(ws)
            # Önceki örnek içerik kalmasın diye ürün alanını temizle.
            for r in range(start, start + cap):
                for col in (c_no, c_id, c_name, c_qty):
                    if col:
                        set_merged_value(ws, r, col, None)
            for offset, item in enumerate(chunk):
                r = start + offset
                if c_no:
                    set_merged_value(ws, r, c_no, item["no"])
                set_merged_value(ws, r, c_id, item["pid"] if item["pid"] != "" else None)
                set_merged_value(ws, r, c_name, item["name"])
                set_merged_value(ws, r, c_qty, item["qty"])
            _write(ws, layout["team_name_cell"], info["team_name"])
            _write(ws, layout["team_id_cell"], team_id)
            if str(layout.get("authority_cell", "")).strip():
                _write(ws, layout["authority_cell"], info["authority_id"])
            if str(layout.get("captain_cell", "")).strip():
                _write(ws, layout["captain_cell"], info["captain"])
            _replace_placeholders(ws, {**info, "page": page_no})

    keep = {id(ws) for ws in created}
    for ws in list(wb.worksheets):
        if id(ws) not in keep:
            wb.remove(ws)
    wb.active = 0
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), warnings


def make_zip(template_bytes, template_sheet, teams, mapping, layout, overrides=None):
    """Her takım için ayrı bir .xlsx üretip ZIP olarak döndürür."""
    buf, warnings, used = io.BytesIO(), [], set()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for team_id, rows in teams:
            data, w = make_workbook(template_bytes, template_sheet, [(team_id, rows)], mapping, layout, overrides)
            warnings += w
            name = re.sub(r'[\\/:*?"<>|]+', "-", str(team_id)).strip() or "takim"
            candidate, n = name, 2
            while candidate in used:
                candidate, n = f"{name}-{n}", n + 1
            used.add(candidate)
            zf.writestr(f"{candidate}.xlsx", data)
    return buf.getvalue(), warnings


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


# --------------------------------------------------------------------------
# PDF çıktısı (reportlab ile; şablon Excel'inden bağımsız, sabit bir form düzeni çizer)
# --------------------------------------------------------------------------
_FONT_DIR = Path(__file__).resolve().parent / "fonts"
_FONT_CANDIDATES = [
    (_FONT_DIR / "DejaVuSans.ttf", _FONT_DIR / "DejaVuSans-Bold.ttf"),          # projeyle gelen font
    (Path("C:/Windows/Fonts/arial.ttf"), Path("C:/Windows/Fonts/arialbd.ttf")),   # Windows yedeği
    (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
     Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),               # Linux yedeği
]
PDF_FONT, PDF_FONT_BOLD = "ZimmetSans", "ZimmetSans-Bold"


def _register_fonts():
    """Türkçe karakterleri (ş, ğ, ı, İ ...) gösterebilen bir TTF font kaydeder."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    if PDF_FONT in pdfmetrics.getRegisteredFontNames():
        return
    for regular, bold in _FONT_CANDIDATES:
        if regular.exists() and bold.exists():
            pdfmetrics.registerFont(TTFont(PDF_FONT, str(regular)))
            pdfmetrics.registerFont(TTFont(PDF_FONT_BOLD, str(bold)))
            return
    raise RuntimeError("PDF için Türkçe karakterli font bulunamadı. 'fonts' klasörüne "
                       "DejaVuSans.ttf ve DejaVuSans-Bold.ttf dosyalarını koyun.")


def make_pdf(teams, mapping, title="ZİMMET FORMU", per_page=16, overrides=None):
    """Her takım için zimmet formu içeren tek PDF üretir. Her sayfada tam olarak 'per_page'
    ürün satırı bulunur (eksikse boş satırla tamamlanır); fazla ürünler sonraki sayfaya geçer.
    (bytes, uyarılar) döndürür."""
    if not teams:
        raise ValueError("İşlenecek takım bulunamadı.")
    per_page = max(1, int(per_page))
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import (BaseDocTemplate, Flowable, Frame, KeepTogether, PageBreak,
                                    PageTemplate, Paragraph, Spacer, Table, TableStyle)
    _register_fonts()

    st_title = ParagraphStyle("t", fontName=PDF_FONT_BOLD, fontSize=15, alignment=TA_CENTER, leading=20)
    st_cell = ParagraphStyle("c", fontName=PDF_FONT, fontSize=9, leading=11)
    st_cell_c = ParagraphStyle("cc", parent=st_cell, alignment=TA_CENTER)
    st_head = ParagraphStyle("h", fontName=PDF_FONT_BOLD, fontSize=9, leading=11, alignment=TA_CENTER)
    st_label = ParagraphStyle("l", fontName=PDF_FONT_BOLD, fontSize=9.5, leading=12)
    st_val = ParagraphStyle("v", fontName=PDF_FONT, fontSize=9.5, leading=12)
    P = lambda text, style: Paragraph(escape(str(text)) if str(text) != "" else "&nbsp;", style)

    state = {"team": "", "page0": 1, "total": 1}

    class TeamMarker(Flowable):
        """Takımın ilk sayfasını işaretler; alt bilgideki 'Sayfa n/N' için kullanılır."""
        def __init__(self, team_id, total):
            super().__init__()
            self.team_id, self.total = team_id, total
        def wrap(self, aw, ah):
            return 0, 0
        def draw(self):
            state.update(team=self.team_id, page0=self.canv.getPageNumber(), total=self.total)

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont(PDF_FONT, 8)
        canvas.setFillColor(colors.grey)
        canvas.drawString(1.8 * cm, 1.0 * cm, f"Takım: {state['team']}")
        n = canvas.getPageNumber() - state["page0"] + 1
        canvas.drawRightString(A4[0] - 1.8 * cm, 1.0 * cm, f"Sayfa {n}/{max(state['total'], n)}")
        canvas.restoreState()

    buf = io.BytesIO()
    doc = BaseDocTemplate(buf, pagesize=A4, leftMargin=1.8 * cm, rightMargin=1.8 * cm,
                          topMargin=1.5 * cm, bottomMargin=1.6 * cm, title=title)
    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id="f")
    doc.addPageTemplates([PageTemplate(id="p", frames=[frame], onPageEnd=footer)])

    story, warnings = [], []
    first_page = True
    for team_id, rows in teams:
        items = extract_items(rows, mapping)
        pages = [items[i:i + per_page] for i in range(0, len(items), per_page)] or [[]]
        if not items:
            warnings.append(f"{team_id}: ürün satırı yok; boş tablo yazıldı.")
        if len(pages) > 1:
            warnings.append(f"{team_id}: {len(items)} ürün var, {len(pages)} sayfaya bölündü (sayfa başına {per_page}).")
        info = team_info(team_id, rows, mapping, overrides)

        for p_index, chunk in enumerate(pages):
            if not first_page:
                story.append(PageBreak())
            first_page = False
            if p_index == 0:
                story.append(TeamMarker(team_id, len(pages)))
            story += [P(title, st_title), Spacer(1, 0.4 * cm)]

            fields = [("Yarışma Adı", info["competition"]), ("Kategori Adı", info["category"]),
                      ("Takım Adı", info["team_name"]), ("Takım ID", team_id),
                      ("Yetkili Kimlik", info["authority_id"]), ("Kaptan", info["captain"])]
            # Yarışma/Kategori boşsa gösterme; Yetkili ve Kaptan boşsa elle doldurulsun diye boş bırak.
            fields = [(k, v) for k, v in fields if v != "" or k not in ("Yarışma Adı", "Kategori Adı")]
            info_tbl = Table([[P(k, st_label), P(v, st_val)] for k, v in fields],
                             colWidths=[3.5 * cm, doc.width - 3.5 * cm])
            info_tbl.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.6, colors.black),
                                          ("INNERGRID", (0, 0), (-1, -1), 0.3, colors.grey),
                                          ("BACKGROUND", (0, 0), (0, -1), colors.whitesmoke),
                                          ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                                          ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]))
            story += [info_tbl, Spacer(1, 0.4 * cm)]

            widths = [1.5 * cm, 3.4 * cm, doc.width - 1.5 * cm - 3.4 * cm - 2.0 * cm, 2.0 * cm]

            def build_table(font_size):
                """Ürün tablosunu verilen yazı boyutuyla kurar; her sayfa tam 'per_page' satırdır."""
                cell = ParagraphStyle("c2", fontName=PDF_FONT, fontSize=font_size, leading=font_size + 2)
                cell_c = ParagraphStyle("cc2", parent=cell, alignment=TA_CENTER)
                pad = 4 if font_size >= 9 else 3 if font_size >= 8 else 2
                data = [[P(h, st_head) for h in ("Sıra No", "Ürün Liste No", "Ürün Adı", "Adet")]]
                for it in chunk:
                    data.append([P(it["no"], cell_c), P(it["pid"], cell), P(it["name"], cell), P(it["qty"], cell_c)])
                while len(data) - 1 < per_page:      # eksik satırları boş satırla tamamla
                    data.append([P("", cell) for _ in range(4)])
                t = Table(data, colWidths=widths, repeatRows=1)
                t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.4, colors.black),
                                       ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                                       ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                                       ("TOPPADDING", (0, 0), (-1, -1), pad), ("BOTTOMPADDING", (0, 0), (-1, -1), pad)]))
                return t

            # Uzun ürün adları 16 satırı sayfadan taşırıyorsa yazı boyutunu kademeli küçült.
            used_height = 20 + 0.4 * cm + info_tbl.wrap(doc.width, 10000)[1] + 0.4 * cm + 0.6 * cm + 3.7 * cm + 12
            for font_size in (9, 8, 7.5, 7, 6.5, 6):
                tbl = build_table(font_size)
                if tbl.wrap(doc.width, 10000)[1] + used_height <= doc.height:
                    break
            else:
                warnings.append(f"{team_id}: ürün adları çok uzun; sayfa 'sayfa başına {per_page}' satıra sığmayabilir.")
            story.append(tbl)

            sign = Table([[P("TESLİM EDEN", st_head), P("TESLİM ALAN", st_head)],
                          [P("Ad Soyad:", st_cell), P("Ad Soyad:", st_cell)],
                          [P("Tarih:", st_cell), P("Tarih:", st_cell)],
                          [P("İmza:", st_cell), P("İmza:", st_cell)]],
                         colWidths=[doc.width / 2] * 2, rowHeights=[0.6 * cm, 0.8 * cm, 0.8 * cm, 1.5 * cm])
            sign.setStyle(TableStyle([("BOX", (0, 0), (0, -1), 0.6, colors.black),
                                      ("BOX", (1, 0), (1, -1), 0.6, colors.black),
                                      ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
                                      ("VALIGN", (0, 1), (-1, -1), "TOP")]))
            story += [Spacer(1, 0.6 * cm), KeepTogether([sign])]

    doc.build(story)
    return buf.getvalue(), warnings


def make_pdf_zip(teams, mapping, title="ZİMMET FORMU", per_page=16, overrides=None):
    """Her takım için ayrı bir PDF üretip ZIP olarak döndürür."""
    buf, warnings, used = io.BytesIO(), [], set()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for team_id, rows in teams:
            data, w = make_pdf([(team_id, rows)], mapping, title, per_page, overrides)
            warnings += w
            name = re.sub(r'[\\/:*?"<>|]+', "-", str(team_id)).strip() or "takim"
            candidate, n = name, 2
            while candidate in used:
                candidate, n = f"{name}-{n}", n + 1
            used.add(candidate)
            zf.writestr(f"{candidate}.pdf", data)
    return buf.getvalue(), warnings


# --------------------------------------------------------------------------
## >>> DURUM-FİLTRESİ [ADIM 2/3] — zimmet_core.py  (SONRAKİ GELİŞTİRME; şimdilik yorumda)
## Kural:  Durum boş veya "Stokta"  -> forma EKLENİR
##         Durum "Satın almada"     -> forma EKLENMEZ
##         Başka bir değer          -> DIGER_DURUMLAR_EKLENSIN sabitine göre (varsayılan: eklenmez)
## Yorumu kaldırmak için: aşağıdaki satırları seçip Ctrl+/ (VS Code) tuşuna basın.
#
DIGER_DURUMLAR_EKLENSIN = True
#
#
def filter_by_status(df, status_col):
#     """(süzülmüş df, bilgi sözlüğü) döndürür. status_col None ise hiçbir şeyi süzmez."""
     info = {"excluded": 0, "unknown": []}
     if not status_col or status_col not in df.columns:
         return df, info
     keep, unknown = [], set()
     for raw in df[status_col]:
         v = norm(clean(raw))                      # "Satın almada" -> "satinalmada"
         if v == "" or "stokta" in v:              # boş ya da Stokta  -> ekle
             keep.append(True)
         elif "satinalma" in v:                    # Satın alma / Satın almada -> ekleme
             keep.append(False)
         else:                                     # tanımadığımız bir durum
             unknown.add(str(clean(raw)))
             keep.append(DIGER_DURUMLAR_EKLENSIN)
     mask = pd.Series(keep, index=df.index)
     info["excluded"] = int((~mask).sum())
     info["unknown"] = sorted(unknown)
     return df[mask].copy(), info
