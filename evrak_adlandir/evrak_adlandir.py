#!/usr/bin/env python3
"""Taranmış stok nakil evrakını (PDF) içeriğine göre adlandırır.

Ad: <İrsaliye No>-<Talep No>-<SAP çıkış belgesi>-<SAP giriş belgesi>-<Açıklama>.pdf

Kullanım: python3 evrak_adlandir.py DOSYA_VEYA_KLASOR... [--cikti KLASOR]

Asıl dosyaya dokunmaz, yeni adla kopyasını çıkarır. Her sayfa iki ayrı
çözünürlükte okunur; bir numara eksikse veya okumalar çelişiyorsa ad
üretilmez, evrak KONTROL olarak bildirilir (çıkış kodu 1).
"""
import argparse
import filecmp
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

COZUNURLUKLER = (200, 300)
NUMARALAR = {
    "İrsaliye No": r"\b[A-Z]{3}20\d{11}\b",
    "Talep No": r"\b493\d{7}\b",
    "SAP çıkış belgesi": r"\b490\d{7}\b",
    "SAP giriş belgesi": r"\b50\d{8}\b",
}
# Numara yalnızca bu etiketlerin bulunduğu satırdan alınır; böylece malzeme
# kodu, VKN gibi benzer görünen sayılar karışmaz. Tarayıcı sol kenarı kestiği
# için etiketin ilk harfi aranmaz ("3elge no" gibi okunabiliyor).
ETIKET = re.compile(r"(alep|elge|rsaliye)\s*no", re.I)
ACIKLAMA = re.compile(r"^\W*A[çc][ıi]klama\W+(.+)$", re.I)


def sayfa_oku(gorsel):
    ortam = {**os.environ, "OMP_THREAD_LIMIT": "1"}
    return subprocess.run(
        ["tesseract", str(gorsel), "-", "-l", "tur", "--psm", "4"],
        capture_output=True, text=True, encoding="utf-8", check=True, env=ortam,
    ).stdout


def pdf_oku(pdf):
    """PDF'in her sayfasının her çözünürlükteki OCR metinlerini döndürür."""
    with tempfile.TemporaryDirectory() as gecici:
        def cevir(dpi):
            subprocess.run(
                ["pdftoppm", "-r", str(dpi), "-gray", "-png", str(pdf), f"{gecici}/{dpi}"],
                check=True, capture_output=True,
            )
        with ThreadPoolExecutor(os.cpu_count()) as havuz:
            list(havuz.map(cevir, COZUNURLUKLER))
            return list(havuz.map(sayfa_oku, sorted(Path(gecici).glob("*.png"))))


def aciklama_duzenle(metin):
    """'26.GR.02 ENGİNDERE' -> '26.GR.02.ENGİNDERE', 'PB MERKEZ KA' -> 'PB_MERKEZ_KA'"""
    metin = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', " ", metin)
    metin = re.sub(r"^(\d{2}(?:\.\w+)+)\s+", r"\1.", metin.strip())
    return re.sub(r"\s+", "_", metin).strip("._")


def ad_uret(metinler):
    """(ad, sorunlar) döndürür; sorun varsa ad None olur."""
    okunan = {alan: Counter() for alan in NUMARALAR}
    aciklamalar = Counter()
    for satir in (s for m in metinler for s in m.splitlines()):
        if ETIKET.search(satir):
            for alan, desen in NUMARALAR.items():
                okunan[alan].update(re.findall(desen, satir))
        if eslesme := ACIKLAMA.match(satir):
            aciklamalar[aciklama_duzenle(eslesme[1])] += 1
    del aciklamalar[""]

    parcalar, sorunlar = [], []
    for alan, sayac in [*okunan.items(), ("Açıklama", aciklamalar)]:
        if not sayac:
            sorunlar.append(f"{alan} okunamadı")
        elif len(sayac) > 1:
            sorunlar.append(f"{alan} çelişkili: " + ", ".join(f"{d} ({n} kez)" for d, n in sayac.most_common()))
        elif sayac.total() < 2:
            sorunlar.append(f"{alan} yalnızca bir kez okundu, doğrulanamadı: {next(iter(sayac))}")
        else:
            parcalar.append(next(iter(sayac)))
    return (None if sorunlar else "-".join(parcalar)), sorunlar


def kopyala(pdf, klasor, ad):
    """Var olan farklı bir dosyanın üzerine yazmaz, sonuna (2), (3)... ekler."""
    klasor.mkdir(parents=True, exist_ok=True)
    hedef, n = klasor / f"{ad}.pdf", 1
    while hedef.exists() and not filecmp.cmp(pdf, hedef, shallow=False):
        n += 1
        hedef = klasor / f"{ad} ({n}).pdf"
    if not hedef.exists():
        shutil.copy2(pdf, hedef)
    return hedef


def main():
    ap = argparse.ArgumentParser(description="Taranmış stok nakil evrakını adlandırır.")
    ap.add_argument("girdi", nargs="+", type=Path)
    ap.add_argument("--cikti", type=Path, help="varsayılan: evrakın yanındaki 'adlandirilmis' klasörü")
    secenek = ap.parse_args()

    eksik = [p for p in ("pdftoppm", "tesseract") if not shutil.which(p)]
    if eksik:
        sys.exit("Eksik program: " + ", ".join(eksik)
                 + "\nKurulum: apt-get install -y poppler-utils tesseract-ocr tesseract-ocr-tur")

    pdfler = []
    for g in secenek.girdi:
        pdfler += sorted(p for p in g.iterdir() if p.suffix.lower() == ".pdf") if g.is_dir() else [g]
    if not pdfler:
        sys.exit("PDF bulunamadı.")

    hata = False
    for pdf in pdfler:
        try:
            ad, sorunlar = ad_uret(pdf_oku(pdf))
        except subprocess.CalledProcessError as e:
            cikti = e.stderr if isinstance(e.stderr, str) else (e.stderr or b"").decode(errors="replace")
            ad, sorunlar = None, ["okuma hatası: " + (cikti.strip().splitlines() or [str(e)])[-1]]
        if ad:
            print(f"TAMAM    {pdf.name}\n      -> {kopyala(pdf, secenek.cikti or pdf.parent / 'adlandirilmis', ad)}")
        else:
            hata = True
            print(f"KONTROL  {pdf.name}")
            for s in sorunlar:
                print(f"      !  {s}")
    return 1 if hata else 0


if __name__ == "__main__":
    sys.exit(main())
