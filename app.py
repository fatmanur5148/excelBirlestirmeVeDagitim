import hashlib
import importlib
import io

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

import zimmet_core as zc

if (not hasattr(zc, "FIELDS") or "Form No" not in zc.FIELDS
        or not hasattr(zc, "load_builtin_template")):
    zc = importlib.reload(zc)

st.set_page_config(page_title="Zimmet Hazırlama", page_icon="📋", layout="wide")
st.title("📋 Zimmet Formu Hazırlama")
st.caption("Malzeme listesini yükleyin; sütunlar başlıklarına göre eşleşir, takım bazında formları indirin.")

# ------------------------------------------------------------------ 1. Dosyalar
with st.sidebar:
    st.header("1. Malzeme listesini yükleyin")
    source_file = st.file_uploader("Malzeme listesi (.xlsx)", type=["xlsx"], key="source")
    st.header("Seçenekler")
    fill_down = st.checkbox("Boş Takım ID hücrelerini üstteki değerle doldur", value=False,
                            help="Takım ID'si yalnızca grubun ilk satırına yazılmışsa işaretleyin.")
    output_type = st.radio("Çıktı türü", ["Excel", "PDF"], horizontal=True)
    output_mode = st.radio("Dosya düzeni", ["Tek dosya (her takım ayrı sayfa)", "Her takım ayrı dosya (ZIP)"])
    with st.expander("Gelişmiş: farklı şablon kullan"):
        custom_template = st.file_uploader("Zimmet şablonu (.xlsx)", type=["xlsx"], key="template")
        st.caption("Boş bırakırsanız projeye gömülü zimmet şablonu kullanılır.")

as_pdf_selected = output_type == "PDF"

if not source_file:
    st.info("Başlamak için sol taraftan malzeme listesini yükleyin. Zimmet şablonu hazır; sayfa, başlık satırı ve "
            "sütunlar başlıklarına göre otomatik bulunur.")
    st.stop()

source_bytes = source_file.getvalue()
if custom_template:
    template_bytes, template_name = custom_template.getvalue(), custom_template.name
else:
    template_bytes, _ = zc.load_builtin_template()
    template_name = "gömülü şablon"
try:
    template_book = load_workbook(io.BytesIO(template_bytes))
    source_book = pd.ExcelFile(io.BytesIO(source_bytes))
except Exception as exc:
    st.error(f"Excel dosyası okunamadı: {exc}")
    st.stop()
template_sheet = zc.TEMPLATE_SHEET if zc.TEMPLATE_SHEET in template_book.sheetnames and not custom_template \
    else template_book.sheetnames[0]
if custom_template and len(template_book.sheetnames) > 1:
    template_sheet = st.sidebar.selectbox("Şablon sayfası", template_book.sheetnames)

try:
    df, src = zc.load_source(source_bytes)
except Exception as exc:
    st.error(f"Malzeme listesi okunamadı: {exc}")
    st.stop()
with st.expander(f"Bulunan sayfa: {src['sheet']} · başlık satırı: {src['header_row']}  (değiştirmek için tıklayın)"):
    manual = st.checkbox("Sayfa ve başlık satırını elle seç")
    if manual:
        m1, m2 = st.columns(2)
        sheet_choice = m1.selectbox("Malzeme listesi sayfası", source_book.sheet_names,
                                    index=source_book.sheet_names.index(src["sheet"]))
        row_choice = m2.number_input("Başlık satırı", min_value=1, value=int(src["header_row"]), step=1)
        df, src = zc.load_source(source_bytes, sheet_choice, row_choice)
source_sheet, header_row = src["sheet"], src["header_row"]
if df.empty:
    st.warning("Seçilen sayfada veri bulunamadı.")
    st.stop()

# ------------------------------------------------------------ 2. Sütun eşleştirme
st.subheader("2. Sütun eşleşmeleri (başlıklara göre otomatik)")
suggestions = zc.suggest_mapping(df.columns)
options = ["— Eşleştirme yok —"] + list(df.columns)
mapping = {}
with st.expander("Eşleşmeleri gör / değiştir", expanded=False):
    cols = st.columns(2)
    for i, field in enumerate(zc.FIELDS):
        score, suggestion = suggestions[field]
        default = options.index(suggestion) if suggestion in options else 0
        with cols[i % 2]:
            chosen = st.selectbox(field, options, index=default, key=f"map_{source_sheet}_{header_row}_{field}",
                                  help=f"Otomatik eşleşme güveni: %{round(score * 100)}")
        mapping[field] = None if chosen == options[0] else chosen
st.dataframe(pd.DataFrame([{"Alan": f, "Excel sütun adı": mapping[f] or "—",
                            "Excel sütunu": src["letters"].get(mapping[f], "") if mapping[f] else ""}
                           for f in zc.FIELDS]), hide_index=True, width="stretch")
if len({v for v in mapping.values() if v}) < len([v for v in mapping.values() if v]):
    st.warning("Aynı Excel sütunu birden fazla alana eşleştirilmiş; lütfen kontrol edin.")

# ------------------------------------------------------------ Şablon yerleşimi
layout = zc.detect_layout(template_book[template_sheet])
with st.expander("Şablon yerleşimi (gelişmiş)"):
    if layout["detected_table"] or layout["detected_info"]:
        st.caption("Şablondaki başlıklardan otomatik tahmin edildi; gerekirse değiştirin.")
    else:
        st.caption("Şablonda başlık bulunamadı; varsayılan yerleşim kullanılıyor (ürün satırları 9-24).")
    key = f"{template_name}_{template_sheet}"
    l1, l2, l3 = st.columns(3)
    layout["team_name_cell"] = l1.text_input("Takım adı hücresi", layout["team_name_cell"], key=f"a_{key}")
    layout["team_id_cell"] = l2.text_input("Takım ID hücresi", layout["team_id_cell"], key=f"b_{key}")
    layout["start_row"] = l3.number_input("İlk ürün satırı", 1, 500, int(layout["start_row"]), key=f"c_{key}")
    f1, f2 = st.columns(2)
    layout["file_id_cell"] = f1.text_input("Form No hücresi", layout["file_id_cell"], key=f"k_{key}",
                                           help="Boşsa ve şablonda yeri yoksa Takım ID'nin altına eklenir.")
    layout["col_file"] = f2.text_input("Form No sütunu (ürün tablosunda varsa)", layout["col_file"], key=f"m_{key}")
    l4, l5, l6, l7, l8 = st.columns(5)
    layout["capacity"] = l4.number_input("Sayfadaki ürün satırı", 1, 200, int(layout["capacity"]), key=f"d_{key}")
    layout["col_no"] = l5.text_input("Sıra No sütunu", layout["col_no"], key=f"h_{key}",
                                     help="Boş bırakırsanız sıra numarası yazılmaz.")
    layout["col_id"] = l6.text_input("Ürün Liste No sütunu", layout["col_id"], key=f"e_{key}")
    layout["col_name"] = l7.text_input("Ürün Adı sütunu", layout["col_name"], key=f"f_{key}")
    layout["col_qty"] = l8.text_input("Adet sütunu", layout["col_qty"], key=f"g_{key}")
    l9, l10 = st.columns(2)
    layout["authority_cell"] = l9.text_input("Yetkili Kimlik hücresi", layout["authority_cell"], key=f"i_{key}",
                                             help="Boş bırakırsanız hücreye yazılmaz (yer tutucu kullanabilirsiniz).")
    layout["captain_cell"] = l10.text_input("Kaptan hücresi", layout["captain_cell"], key=f"j_{key}",
                                            help="Boş bırakırsanız hücreye yazılmaz (yer tutucu kullanabilirsiniz).")
    st.caption("Şablonda `{{team_id}}`, `{{form_no}}`, `{{team_name}}`, `{{category}}`, `{{competition}}`, `{{authority_id}}`, "
               "`{{captain}}`, `{{page}}`, `{{pages}}` yer tutucuları da kullanılabilir.")
layout_errors = zc.validate_layout(layout)
if layout_errors:
    st.error(" | ".join(layout_errors))
    st.stop()

# ------------------------------------------------------------ 3. Önizleme
df = zc.prepare_frame(df, mapping["Takım ID"], fill_down, mapping["Form No"], mapping["Takım Adı"])

total_rows = len(df)
if mapping.get("Durum"):
    counts = zc.status_counts(df, mapping["Durum"])
    with st.expander("Durum filtresi (varsayılan: Boş ve Stokta olanlar forma eklenir)"):
        allowed = st.multiselect("Forma eklenecek durumlar", list(counts),
                                 default=zc.default_statuses(counts), key=f"status_{source_sheet}_{header_row}",
                                 format_func=lambda k: f"{k} ({counts[k]} satır)")
    df = zc.filter_by_status(df, mapping["Durum"], allowed)
    st.info(f"Durum filtresi: {total_rows - len(df)} satır forma eklenmedi, {len(df)} satır kaldı. "
            "Durum dağılımı: " + ", ".join(f"{k}: {v}" for k, v in counts.items()))
    if df.empty:
        st.warning("Seçili durumlarda satır yok. Yukarıdaki 'Durum filtresi' bölümünden eklenecek durumları seçin.")
        st.stop()
groups = list(df.groupby("_team_id", sort=False))
if not groups:
    st.warning("Seçilen sayfada veri bulunamadı.")
    st.stop()

st.subheader("3. Eşleşen veriyi önizleyin")
cap = int(layout["capacity"])
summary = []
for team_id, rows in groups:
    n_items = len(zc.extract_items(rows, mapping))
    summary.append({"Takım": team_id,
                    "Takım Adı": zc._first_value(rows, mapping.get("Takım Adı")),
                    "Form No": zc._all_values(rows, mapping.get("Form No")),
                    "Ürün satırı": n_items,
                    "Sayfa": max(1, -(-n_items // cap))})
summary_df = pd.DataFrame(summary)
a, b, c = st.columns(3)
a.metric("Takım sayısı", len(groups))
b.metric("Toplam ürün satırı", int(summary_df["Ürün satırı"].sum()))
c.metric("Üretilecek sayfa", int(summary_df["Sayfa"].sum()))
st.dataframe(summary_df, width="stretch", hide_index=True)
st.dataframe(df.drop(columns=["_team_id", "_real_id"]).head(12), width="stretch", hide_index=True)

# ------------------------------------------------------------ Yetkili Kimlik ve Kaptan
st.subheader("Yetkili Kimlik ve Kaptan bilgileri")
st.write("Malzeme listesinde bu sütunlar varsa değerler otomatik gelir. Yoksa veya eksikse aşağıdaki tabloya "
         "yazabilirsiniz; yazdığınız metin forma işlenir.")
d1, d2 = st.columns(2)
default_auth = d1.text_input("Boş olan tüm takımlar için Yetkili Kimlik", "", key="def_auth",
                             help="Tabloda boş kalan takımlara bu metin yazılır. Sonra tabloda tek tek değiştirebilirsiniz.")
default_cap = d2.text_input("Boş olan tüm takımlar için Kaptan", "", key="def_cap")
editor_rows = []
for team_id, rows in groups:
    info = zc.team_info(team_id, rows, mapping)
    editor_rows.append({"Takım ID": team_id, "Takım Adı": str(info["team_name"]),
                        "Yetkili Kimlik": str(info["authority_id"]) or default_auth,
                        "Kaptan": str(info["captain"]) or default_cap})
editor_df = pd.DataFrame(editor_rows).astype(str)
editor_key = "editor_" + hashlib.md5(repr((editor_rows, source_sheet)).encode()).hexdigest()[:10]
edited = st.data_editor(editor_df, hide_index=True, width="stretch", key=editor_key,
                        disabled=["Takım ID", "Takım Adı"])
overrides = {str(r["Takım ID"]): {"authority_id": str(r["Yetkili Kimlik"]).strip(),
                                  "captain": str(r["Kaptan"]).strip()}
             for _, r in edited.iterrows()}
if not as_pdf_selected and any(v["authority_id"] or v["captain"] for v in overrides.values()):
    ph = zc.template_placeholders(template_book[template_sheet])
    if not layout["authority_cell"].strip() and not ({"authority_id", "yetkili_kimlik"} & ph):
        st.info("Yetkili Kimlik bilgisi var ama şablonda yeri belirtilmedi. 'Şablon yerleşimi' bölümüne hücre adresi "
                "(örn. G4) yazın veya şablona {{authority_id}} yer tutucusunu ekleyin. (PDF'te otomatik yazılır.)")
    if not layout["captain_cell"].strip() and not ({"captain", "kaptan"} & ph):
        st.info("Kaptan bilgisi var ama şablonda yeri belirtilmedi. 'Şablon yerleşimi' bölümüne hücre adresi "
                "(örn. G5) yazın veya şablona {{captain}} yer tutucusunu ekleyin. (PDF'te otomatik yazılır.)")

if (summary_df["Sayfa"] > 1).any():
    st.info(f"Bazı takımlarda ürün sayısı {cap}'i aşıyor; bu takımlar için devam sayfaları oluşturulacak.")
if mapping.get("Ürün Liste No") is None:
    st.warning("Ürün liste numarası sütunu eşleştirilmedi. Formdaki 'Ürün Liste No' alanı boş bırakılacak; "
               "otomatik numara üretilmeyecek.")

# ------------------------------------------------------------ 4. Üretim
st.subheader("4. Zimmet formlarını oluşturun")
as_zip = output_mode.startswith("Her takım")
as_pdf = output_type == "PDF"
signature = hashlib.sha256(repr((source_bytes, template_bytes, source_sheet, header_row, template_sheet,
                                 sorted(mapping.items(), key=lambda x: x[0]), sorted(allowed) if mapping.get("Durum") else None,
                                 sorted((k, str(v)) for k, v in layout.items()),
                                 fill_down, as_zip, as_pdf, sorted(overrides.items()))).encode()).hexdigest()

if st.button("Formları hazırla", type="primary", width="stretch"):
    try:
        with st.spinner("Formlar hazırlanıyor..."):
            if as_pdf:
                build = zc.make_pdf_zip_from_excel if as_zip else zc.make_pdf_from_excel
                data, warnings = build(template_bytes, template_sheet, groups, mapping, layout, overrides)
            else:
                build = zc.make_zip if as_zip else zc.make_workbook
                data, warnings = build(template_bytes, template_sheet, groups, mapping, layout, overrides)
        ext = "zip" if as_zip else ("pdf" if as_pdf else "xlsx")
        mimes = {"zip": "application/zip", "pdf": "application/pdf",
                 "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}
        st.session_state["result"] = {
            "sig": signature, "data": data, "warnings": warnings,
            "name": f"takim_bazli_zimmet_formlari.{ext}", "mime": mimes[ext], "teams": len(groups)}
    except Exception as exc:
        st.session_state.pop("result", None)
        st.error(f"Form oluşturulamadı: {exc}")

result = st.session_state.get("result")
if result and result["sig"] == signature:
    st.success(f"{result['teams']} takım için formlar hazırlandı.")
    for w in result["warnings"]:
        st.warning(w)
    st.download_button("⬇️ Zimmet dosyasını indir", data=result["data"], file_name=result["name"],
                       mime=result["mime"], type="primary", width="stretch")
elif result:
    st.info("Ayarlar veya dosyalar değişti; güncel çıktı için 'Formları hazırla' düğmesine tekrar basın.")

with st.expander("Gizlilik ve çalışma şekli"):
    st.write("Dosyalar yalnızca form oluşturma sırasında işlenir; bu uygulama dosyaları kalıcı olarak saklamaz. "
             "Streamlit Community Cloud ortamı geçicidir. Hassas belgeleri herkese açık bir bağlantıda kullanmayın.")
