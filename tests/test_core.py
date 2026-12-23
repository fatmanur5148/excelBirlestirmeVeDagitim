import io, sys, zipfile
sys.path.insert(0, ".")
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Border, Side
from PIL import Image
import zimmet_core as zc

def build_template():
    wb = Workbook(); ws = wb.active; ws.title = "Zimmet"
    ws.merge_cells("A1:H1"); ws["A1"] = "ZİMMET FORMU - {{competition}} ({{page}}/{{pages}})"
    ws["F2"] = "Takım Adı"; ws.merge_cells("G2:H2")
    ws["F3"] = "Takım ID";  ws.merge_cells("G3:H3")
    ws["F4"] = "Yetkili Kimlik"; ws.merge_cells("G4:H4")
    ws["F5"] = "Kaptan"; ws.merge_cells("G5:H5")
    ws["A6"] = "Not: {{captain}} / {{authority_id}}"
    for col, t in zip("ABDG", ["Sıra No", "Ürün Liste No", "Ürün Adı", "Adet"]): ws[f"{col}8"] = t
    ws.merge_cells("D8:F8")
    thin = Side(style="thin")
    for r in range(9, 25):
        ws.merge_cells(f"D{r}:F{r}")
        for col in "BDG": ws[f"{col}{r}"].border = Border(top=thin, bottom=thin, left=thin, right=thin)
    ws["B9"] = "ÖRNEK"; ws["D9"] = "ÖRNEK ÜRÜN"; ws["G9"] = 99
    ws["B27"] = "Teslim Eden İmza"; ws["F27"] = "Teslim Alan İmza"
    buf = io.BytesIO(); Image.new("RGB", (40, 20), "red").save(buf, "PNG"); buf.seek(0)
    ws.add_image(XLImage(buf), "A28")
    ws.print_area = "A1:H30"
    out = io.BytesIO(); wb.save(out); return out.getvalue()

def build_source():
    rows = []
    for i in range(3):   rows.append(["T-001", "Alfa", "Robotik", "Yarışma X", f"Ürün {i}", "http://l", 2 + i, f"TLP-{100+i}", "Stokta"])
    for i in range(20):  rows.append(["T-002", "Beta", "Robotik", "Yarışma X", f"Malzeme {i}", "http://l", 1, f"TLP-{200+i}", None])
    rows.append([None, None, None, None, "Boş ID satırı", "", 1, "TLP-999", None])
    rows.append([5.0, "Gama", "Drone", "Yarışma X", "Tek ürün", "", 4.0, "TLP-300", "Satın almada"])
    rows.append([5.0, "Gama", "Drone", "Yarışma X", "İkinci ürün", "", 1, "TLP-301", "Satın almada"])
    df = pd.DataFrame(rows, columns=["Takım ID", "Takım adı", "Kategori adı", "Yarışma adı", "Ürün adı", "Ürün linki", "Miktar", "Talep ID", "Durum"])
    df["Yetkili Kimlik"] = [("12345678901" if r == "T-001" else None) for r in df["Takım ID"]]
    df["Kaptan"] = [("Ali Kaptan" if r == "T-001" else None) for r in df["Takım ID"]]
    return df

def test_mapping_no_false_id():
    m = zc.suggest_mapping(build_source().columns)
    assert m["Takım ID"][1] == "Takım ID" and m["Takım Adı"][1] == "Takım adı"
    assert m["Ürün Adı"][1] == "Ürün adı" and m["Miktar"][1] == "Miktar"
    assert m["Ürün Liste No"][1] == "Talep ID"   # Ürün Liste No <- Talep ID; "Ürün linki" seçilmemeli
    assert m["Takım ID"][1] == "Takım ID"

def test_layout_detect():
    ws = load_workbook(io.BytesIO(build_template()))["Zimmet"]
    l = zc.detect_layout(ws)
    assert (l["col_no"], l["col_id"], l["col_name"], l["col_qty"], l["start_row"]) == ("A", "B", "D", "G", 9)
    assert l["team_name_cell"] == "I2" or l["team_name_cell"] == "G2"

def run(fill=False):
    src = build_source(); m = {k: v[1] for k, v in zc.suggest_mapping(src.columns).items()}
    df = zc.prepare_frame(src, m["Takım ID"], fill, m["Form No"], m["Takım Adı"]); groups = list(df.groupby("_team_id", sort=False))
    layout = dict(zc.DEFAULT_LAYOUT)
    data, w = zc.make_workbook(build_template(), "Zimmet", groups, m, layout)
    return groups, m, layout, data, w

def test_workbook():
    groups, m, layout, data, w = run()
    wb = load_workbook(io.BytesIO(data))
    assert wb.sheetnames == ["T-001", "T-002", "T-002 (2)", "Takımsız", "5"], wb.sheetnames
    a, b, b2, g = (wb[n] for n in ["T-001", "T-002", "T-002 (2)", "5"])
    assert a["G2"].value == "Alfa" and a["G3"].value == "T-001"
    assert [a[f"D{r}"].value for r in (9, 10, 11, 12)] == ["Ürün 0", "Ürün 1", "Ürün 2", None]
    assert a["G9"].value == 2 and a["B9"].value == "TLP-100"     # örnek içerik temizlendi, ürün liste no = Talep ID
    assert [a[f"A{r}"].value for r in (9, 10, 11, 12)] == [1, 2, 3, None]   # sıra no 1,2,3...
    assert b2["A9"].value == 17 and b2["A12"].value == 20        # devam sayfasında numara kesintisiz sürer
    assert a["A1"].value == "ZİMMET FORMU - Yarışma X (1/1)"
    assert b["D24"].value == "Malzeme 15" and b2["D9"].value == "Malzeme 16" and b2["D12"].value == "Malzeme 19" and b2["D13"].value is None
    assert b2["A1"].value.endswith("(2/2)")
    assert g["G9"].value == 4 and g["G3"].value == "5"            # 5.0 -> "5", 4.0 -> 4
    assert a["B27"].value == "Teslim Eden İmza"                  # imza alanı korundu
    assert len(a._images) == 1 and len(b2._images) == 1          # logo her sayfada
    assert "D9:F9" in {str(r) for r in a.merged_cells.ranges}
    assert any("T-002" in x for x in w)
    # 2. takım sayfasında 1. takımın verisi sızmamalı
    assert all("Ürün" not in str(b[f"D{r}"].value) for r in range(9, 25))

def test_filldown():
    groups, *_ = run(fill=True)
    assert dict((g, len(r)) for g, r in groups)["T-002"] == 21

def test_zip():
    groups, m, layout, *_ = run()
    data, _ = zc.make_zip(build_template(), "Zimmet", groups, m, layout)
    names = zipfile.ZipFile(io.BytesIO(data)).namelist()
    assert sorted(names) == ["5.xlsx", "T-001.xlsx", "T-002.xlsx", "Takımsız.xlsx"]


def test_pdf():
    import subprocess, tempfile, os
    src = build_source(); m = {k: v[1] for k, v in zc.suggest_mapping(src.columns).items()}
    df = zc.prepare_frame(src, m["Takım ID"]); groups = list(df.groupby("_team_id", sort=False))
    data, w = zc.make_pdf(groups, m)
    assert data[:4] == b"%PDF"
    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f: f.write(data)
    txt = subprocess.run(["pdftotext", "-layout", f.name, "-"], capture_output=True, text=True).stdout
    os.unlink(f.name)
    assert "ZİMMET FORMU" in txt and "Yarışma X" in txt and "TLP-100" in txt and "Malzeme 19" in txt
    assert "Sayfa 1" in txt and "Takım: T-002" in txt
    z, _ = zc.make_pdf_zip(groups, m)
    assert sorted(zipfile.ZipFile(io.BytesIO(z)).namelist()) == ["5.pdf", "T-001.pdf", "T-002.pdf", "Takımsız.pdf"]


def test_authority_captain_excel():
    groups, m, layout, data, w = run()
    assert m["Yetkili Kimlik"] == "Yetkili Kimlik" and m["Kaptan"] == "Kaptan"
    l = zc.detect_layout(load_workbook(io.BytesIO(build_template()))["Zimmet"])
    assert l["authority_cell"] == "I4" or l["authority_cell"] == "G4"
    layout = dict(zc.DEFAULT_LAYOUT, authority_cell="G4", captain_cell="G5")
    ov = {"T-002": {"authority_id": "99999999999", "captain": "Veli Kaptan"}}
    data, _ = zc.make_workbook(build_template(), "Zimmet", groups, m, layout, ov)
    wb = load_workbook(io.BytesIO(data))
    assert wb["T-001"]["G4"].value == 12345678901 or wb["T-001"]["G4"].value == "12345678901"   # Excel'den
    assert wb["T-001"]["G5"].value == "Ali Kaptan"
    assert wb["T-002"]["G4"].value == "99999999999" and wb["T-002"]["G5"].value == "Veli Kaptan"   # elle yazılan
    assert wb["T-002 (2)"]["G5"].value == "Veli Kaptan"          # devam sayfasında da var
    assert wb["T-001"]["A6"].value == "Not: Ali Kaptan / 12345678901"   # yer tutucular
    assert zc.template_placeholders(load_workbook(io.BytesIO(build_template()))["Zimmet"]) >= {"captain", "authority_id"}

def test_pdf_16_per_page():
    import subprocess, tempfile, os
    src = build_source(); m = {k: v[1] for k, v in zc.suggest_mapping(src.columns).items()}
    df = zc.prepare_frame(src, m["Takım ID"]); groups = list(df.groupby("_team_id", sort=False))
    def pdf_text(data):
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f: f.write(data)
        info = subprocess.run(["pdfinfo", f.name], capture_output=True, text=True).stdout
        pages = int([x for x in info.splitlines() if x.startswith("Pages")][0].split()[1])
        texts = [subprocess.run(["pdftotext", "-layout", "-f", str(i), "-l", str(i), f.name, "-"], capture_output=True, text=True).stdout for i in range(1, pages + 1)]
        os.unlink(f.name); return pages, texts
    ov = {"T-002": {"authority_id": "99999999999", "captain": "Veli Kaptan"}}
    pages, texts = pdf_text(zc.make_pdf(groups, m, per_page=16, overrides=ov)[0])
    assert pages == 5, pages                       # T-001:1, T-002:2 (20 ürün), Takımsız:1, 5:1
    assert "Ali Kaptan" in texts[0] and "12345678901" in texts[0]
    assert "Veli Kaptan" in texts[1] and "Veli Kaptan" in texts[2]
    assert "Sayfa 1/2" in texts[1] and "Sayfa 2/2" in texts[2] and "Sayfa 1/1" in texts[0]
    assert "Malzeme 15" in texts[1] and "Malzeme 16" not in texts[1] and "Malzeme 16" in texts[2]
    assert "17" in texts[2]                         # sıra no devam ediyor
    # uzun ürün adı olsa da 16 satır tek sayfaya sığmalı
    long = pd.DataFrame({"Takım ID": ["L"] * 16, "Takım adı": ["Uzun"] * 16, "Ürün adı": ["Çok uzun ürün adı " * 8 + str(i) for i in range(16)], "Miktar": [1] * 16})
    mm = {"Takım ID": "Takım ID", "Takım Adı": "Takım adı", "Ürün Adı": "Ürün adı", "Miktar": "Miktar"}
    lg = list(zc.prepare_frame(long, "Takım ID").groupby("_team_id"))
    pages, _ = pdf_text(zc.make_pdf(lg, mm, per_page=16)[0])
    assert pages == 1, pages


def test_file_id_from_formid():
    src = build_source(); src["formid"] = ["F-" + str(t) for t in src["Takım ID"]]
    m = {k: v[1] for k, v in zc.suggest_mapping(src.columns).items()}
    assert m["Form No"] == "formid"
    groups = list(zc.prepare_frame(src, m["Takım ID"], False, m["Form No"]).groupby("_team_id", sort=False))
    tpl = build_template()
    layout = zc.detect_layout(load_workbook(io.BytesIO(tpl))["Zimmet"])
    layout.update(authority_cell="G4", captain_cell="G5")
    ws = load_workbook(io.BytesIO(zc.make_workbook(tpl, "Zimmet", groups, m, layout)[0]))["T-001"]
    assert ws["F6"].value == "Form No" and ws["G6"].value == "F-T-001"   # boş satıra eklendi
    assert ws["G3"].value == "T-001" and ws["G5"].value == "Ali Kaptan"

def test_nothing_required():
    src = build_source()
    m = {k: None for k in zc.FIELDS}
    groups = list(zc.prepare_frame(src).groupby("_team_id", sort=False))
    data, _ = zc.make_workbook(build_template(), "Zimmet", groups, m, dict(zc.DEFAULT_LAYOUT))
    assert load_workbook(io.BytesIO(data))["Takımsız"]["G3"].value in (None, "")


HEADERS = ["Talep ID", "Form No", "Takım ID", "Takım Adı", "Kategori Adı", "Yarışma Adı", "Ürün Adı", "Ürün Linki",
           "Alternatif Ürün Linki", "Miktar", "Birim", "Birim Fiyatı", "Toplam Fiyat", "Kategori", "Açıklama",
           "Talep Sebebi", "Durum"]


def build_real_source():
    """Gerçek başlıklarla; başlık 3. satırda, A sütunu boş, ikinci sayfada."""
    from openpyxl import Workbook
    wb = Workbook(); wb.active.title = "Bilgi"; wb.active["A1"] = "açıklama"
    ws = wb.create_sheet("Talepler"); ws["B1"] = "Rapor"
    for j, h in enumerate(HEADERS, 2): ws.cell(3, j, h)
    rows = [[1, "F-1", "T-1", "Alfa", "Rob", "Y", "Motor", "l", "", 2, "adet", 1, 2, "k", "", "", "Stokta"],
            [2, "F-1", "T-1", "Alfa", "Rob", "Y", "Servo", "l", "", 1, "adet", 1, 1, "k", "", "", None],
            [3, "F-1", "T-1", "Alfa", "Rob", "Y", "Pil", "l", "", 1, "adet", 1, 1, "k", "", "", "Reddedildi"],
            [4, "F-2", "T-2", "Beta", "Rob", "Y", "Kart", "l", "", 3, "adet", 1, 3, "k", "", "", "Kutu teslim"]]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 2): ws.cell(i, j, v)
    out = io.BytesIO(); wb.save(out); return out.getvalue()


def test_real_headers_embedded_template():
    df, info = zc.load_source(build_real_source())
    assert info["sheet"] == "Talepler" and info["header_row"] == 3
    m = {k: v[1] for k, v in zc.suggest_mapping(df.columns).items()}
    assert m["Form No"] == "Form No" and m["Ürün Liste No"] == "Talep ID" and m["Durum"] == "Durum"
    assert info["letters"]["Talep ID"] == "B" and info["letters"]["Durum"] == "R"
    counts = zc.status_counts(df, m["Durum"])
    assert zc.default_statuses(counts) == ["Stokta", "(boş)"]
    df = zc.filter_by_status(df, m["Durum"], zc.default_statuses(counts))
    groups = list(zc.prepare_frame(df, m["Takım ID"], False, m["Form No"], m["Takım Adı"]).groupby("_team_id", sort=False))
    tpl, sheet = zc.load_builtin_template()
    layout = zc.detect_layout(load_workbook(io.BytesIO(tpl))[sheet])
    data, w = zc.make_workbook(tpl, sheet, groups, m, layout)
    ws = load_workbook(io.BytesIO(data))["T-1"]
    assert (ws["G2"].value, ws["G3"].value, ws["G4"].value) == ("Alfa", "T-1", "F-1")
    assert [ws[f"D{r}"].value for r in (9, 10, 11)] == ["Motor", "Servo", None]
    assert ws["B9"].value == 1 and ws["A10"].value == 2 and ws["G9"].value == 2
    assert ws["A31"].value == "Takım Kaptanı" and len(ws._images) == 1


def test_app_reloads_core_when_builtin_template_loader_is_missing(monkeypatch):
    from pathlib import Path
    from streamlit.testing.v1 import AppTest

    monkeypatch.delattr(zc, "load_builtin_template")
    app_path = Path(__file__).resolve().parents[1] / "app.py"
    app = AppTest.from_file(str(app_path)).run(timeout=30)
    app.file_uploader[0].set_value((
        "sample.xlsx",
        build_real_source(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ))
    app.run(timeout=30)

    assert not app.exception, app.exception
    assert callable(zc.load_builtin_template)
    assert len(app.metric) == 3


def test_form_no_in_column_g_is_mapped_by_header():
    from openpyxl import Workbook

    source = Workbook()
    ws = source.active
    ws.append(["Takım ID", "Ürün Adı", "Miktar", "Takım Adı", "Kategori Adı", "Yarışma Adı", "Form No"])
    ws.append(["T-1", "Motor", 2, "Alfa", "Robotik", "Yarışma X", "F-7"])
    source_bytes = io.BytesIO()
    source.save(source_bytes)

    df, info = zc.load_source(source_bytes.getvalue())
    mapping = {field: match[1] for field, match in zc.suggest_mapping(df.columns).items()}
    assert info["letters"]["Form No"] == "G"
    assert mapping["Form No"] == "Form No"

    groups = list(zc.prepare_frame(
        df, mapping["Takım ID"], file_id_col=mapping["Form No"], team_name_col=mapping["Takım Adı"]
    ).groupby("_team_id", sort=False))
    template = build_template()
    layout = zc.detect_layout(load_workbook(io.BytesIO(template))["Zimmet"])
    layout["file_id_cell"] = "G6"
    output, _ = zc.make_workbook(template, "Zimmet", groups, mapping, layout)
    result = load_workbook(io.BytesIO(output))["T-1"]
    assert result["G6"].value == "F-7"
