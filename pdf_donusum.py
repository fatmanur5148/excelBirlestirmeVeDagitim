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
