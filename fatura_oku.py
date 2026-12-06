"""
PDF Fatura Okuyucu
------------------
Bir klasördeki tüm PDF faturaları okur; fatura no, tarih, firma, kalemler ve
toplamları çıkarır, tutarların birbirini tutup tutmadığını kontrol eder ve
sonucu tek bir Excel dosyasına yazar.

Kullanım:
    python fatura_oku.py                              # faturalar/ -> fatura_ozeti.xlsx
    python fatura_oku.py --girdi pdfler --cikti ozet.xlsx
"""

import argparse
import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd
import pdfplumber
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# 1) ALAN TANIMLARI
# Her alan için birden fazla etiket olabilir, çünkü her firma faturasını farklı
# yazar ("Fatura No" / "Belge No"). Yeni bir şablon gelirse buraya eklemen yeterli.
# ---------------------------------------------------------------------------
ALANLAR = {
    "Fatura No":    [r"Fatura No\s*:\s*(\S+)", r"Belge No\s*:\s*(\S+)"],
    "Tarih":        [r"Fatura Tarihi\s*:\s*([\d./]+)", r"Tarih\s*:\s*([\d./]+)"],
    "Ara Toplam":   [r"Ara Toplam:?\s*([\d.,]+)", r"Mal Hizmet Toplamı\s*([\d.,]+)"],
    "KDV":          [r"KDV \(%\d+\):?\s*([\d.,]+)", r"Hesaplanan KDV\s*([\d.,]+)"],
    "Genel Toplam": [r"Genel Toplam:?\s*([\d.,]+)", r"Ödenecek Tutar\s*([\d.,]+)"],
}
TUTAR_ALANLARI = ["Ara Toplam", "KDV", "Genel Toplam"]
TOLERANS = 0.05  # kuruş yuvarlama farklarını hata sayma


def tl_sayiya(metin) -> float | None:
    """'1.250,50 TL' -> 1250.5"""
    if metin is None:
        return None
    metin = str(metin).replace("TL", "").replace("₺", "").strip()
    metin = metin.replace(".", "").replace(",", ".")
    try:
        return float(metin)
    except ValueError:
        return None


def firma_anahtari(ad: str) -> str:
    """'YILDIZ KIRTASIYE LTD. ŞTI.' ve 'Yıldız Kırtasiye Ltd. Şti.' aynı anahtarı verir.
    Büyük/küçük harf ve Türkçe karakter farklarını yok sayar."""
    ad = ad.replace("İ", "i").replace("I", "i").replace("ı", "i").lower()
    ad = unicodedata.normalize("NFKD", ad)
    return "".join(h for h in ad if not unicodedata.combining(h)).strip()


def alan_bul(metin: str, desenler: list[str]) -> str | None:
    """Desenleri sırayla dener, ilk eşleşeni döndürür."""
    for desen in desenler:
        eslesme = re.search(desen, metin)
        if eslesme:
            return eslesme.group(1)
    return None


# ---------------------------------------------------------------------------
# 2) TEK BİR PDF'İ OKUMA
# ---------------------------------------------------------------------------
def fatura_oku(dosya: Path) -> tuple[dict, list[dict]]:
    with pdfplumber.open(dosya) as pdf:
        metin = "\n".join(sayfa.extract_text() or "" for sayfa in pdf.pages)
        tablolar = [t for sayfa in pdf.pages for t in sayfa.extract_tables()]

    if not metin.strip():
        # Metin yoksa PDF büyük ihtimalle taranmış bir resimdir (OCR gerekir)
        raise ValueError("PDF'te metin yok (taranmış belge olabilir)")

    bilgi = {"Dosya": dosya.name}
    # Firma adı: belgenin ilk satırı
    bilgi["Firma"] = metin.strip().splitlines()[0].strip()
    for alan, desenler in ALANLAR.items():
        bilgi[alan] = alan_bul(metin, desenler)

    # Tarihi tek formata çevir (13.11.2026 ve 13/11/2026 ikisi de olur)
    if bilgi["Tarih"]:
        bilgi["Tarih"] = pd.to_datetime(bilgi["Tarih"].replace("/", "."),
                                        format="%d.%m.%Y", errors="coerce")
    for alan in TUTAR_ALANLARI:
        bilgi[alan] = tl_sayiya(bilgi[alan])

    # Kalem tablosu: başlığında "Miktar" geçen tabloyu bul
    kalemler = []
    for tablo in tablolar:
        if tablo and tablo[0] and any("Miktar" in (h or "") for h in tablo[0]):
            for satir in tablo[1:]:
                if not satir or not satir[0]:
                    continue
                kalemler.append({
                    "Fatura No": bilgi["Fatura No"],
                    "Ürün / Hizmet": satir[0].strip(),
                    "Miktar": tl_sayiya(satir[1]),
                    "Birim Fiyat": tl_sayiya(satir[2]),
                    "Tutar": tl_sayiya(satir[3]),
                })
    return bilgi, kalemler


# ---------------------------------------------------------------------------
# 3) KONTROLLER
# Müşteri için en değerli kısım burası: araç sadece veriyi kopyalamıyor,
# tutmayan faturaları da yakalıyor.
# ---------------------------------------------------------------------------
def kontrol_et(bilgi: dict, kalemler: list[dict]) -> list[str]:
    sorunlar = []
    for alan in ["Fatura No", "Tarih", *TUTAR_ALANLARI]:
        if bilgi.get(alan) is None or pd.isna(bilgi.get(alan)):
            sorunlar.append(f"'{alan}' okunamadı")
    if sorunlar:
        return sorunlar

    kalem_toplami = round(sum(k["Tutar"] or 0 for k in kalemler), 2)
    if abs(kalem_toplami - bilgi["Ara Toplam"]) > TOLERANS:
        sorunlar.append(f"Kalemlerin toplamı ({kalem_toplami:,.2f}) ara toplamla "
                        f"({bilgi['Ara Toplam']:,.2f}) tutmuyor")
    if abs(bilgi["Ara Toplam"] + bilgi["KDV"] - bilgi["Genel Toplam"]) > TOLERANS:
        sorunlar.append("Ara toplam + KDV, genel toplama eşit değil")
    for k in kalemler:
        if k["Miktar"] and k["Birim Fiyat"] and k["Tutar"] is not None:
            if abs(k["Miktar"] * k["Birim Fiyat"] - k["Tutar"]) > TOLERANS:
                sorunlar.append(f"'{k['Ürün / Hizmet']}' satırında miktar x fiyat ≠ tutar")
    return sorunlar


# ---------------------------------------------------------------------------
# 4) EXCEL'E YAZMA
# ---------------------------------------------------------------------------
def excel_yaz(faturalar, kalemler, cikti: Path):
    # Aynı firmanın farklı yazımlarını tek satırda topla.
    # Görünen ad olarak tamamı BÜYÜK HARF olmayan yazımı tercih et (daha okunaklı).
    ozet = pd.DataFrame()
    df = pd.DataFrame([f for f in faturalar if f.get("Firma")])
    if not df.empty:
        df["anahtar"] = df["Firma"].apply(firma_anahtari)
        gorunen = (df.assign(buyuk=df["Firma"].str.isupper())
                     .sort_values("buyuk").groupby("anahtar")["Firma"].first())
        ozet = (df.groupby("anahtar")
                  .agg(**{"Fatura Sayısı": ("Dosya", "count"),
                          "Genel Toplam": ("Genel Toplam", "sum")})
                  .join(gorunen).reset_index(drop=True)
                  [["Firma", "Fatura Sayısı", "Genel Toplam"]]
                  .sort_values("Genel Toplam", ascending=False))

    with pd.ExcelWriter(cikti, engine="openpyxl") as yazici:
        pd.DataFrame(faturalar).to_excel(yazici, sheet_name="Faturalar", index=False)
        pd.DataFrame(kalemler).to_excel(yazici, sheet_name="Kalemler", index=False)
        ozet.to_excel(yazici, sheet_name="Firma Özeti", index=False)

    wb = load_workbook(cikti)
    kirmizi = PatternFill("solid", fgColor="F8CBAD")
    for ws in wb.worksheets:
        basliklar = [h.value for h in ws[1]]
        for h in ws[1]:
            h.fill = PatternFill("solid", fgColor="1F4E78")
            h.font = Font(bold=True, color="FFFFFF")
        ws.freeze_panes = "A2"
        for i, baslik in enumerate(basliklar, start=1):
            harf = get_column_letter(i)
            en_uzun = len(str(baslik))
            for hucre in ws[harf][1:]:
                if baslik in ("Ara Toplam", "KDV", "Genel Toplam", "Birim Fiyat", "Tutar"):
                    hucre.number_format = '#,##0.00 "₺"'
                    en_uzun = max(en_uzun, 14)
                elif baslik == "Tarih":
                    hucre.number_format = "DD.MM.YYYY"
                    en_uzun = max(en_uzun, 11)
                else:
                    en_uzun = max(en_uzun, len(str(hucre.value or "")))
            ws.column_dimensions[harf].width = min(en_uzun + 3, 60)

        # Sorunlu faturaları kırmızıya boya
        if "Durum" in basliklar:
            durum_sutunu = basliklar.index("Durum") + 1
            for satir in ws.iter_rows(min_row=2):
                if satir[durum_sutunu - 1].value != "Tamam":
                    for h in satir:
                        h.fill = kirmizi
    wb.save(cikti)


# ---------------------------------------------------------------------------
# ANA AKIŞ
# ---------------------------------------------------------------------------
def main():
    ayrac = argparse.ArgumentParser(description="PDF faturalardan veri çıkarır.")
    ayrac.add_argument("--girdi", default="faturalar", help="PDF klasörü")
    ayrac.add_argument("--cikti", default="fatura_ozeti.xlsx", help="Excel çıktı dosyası")
    arg = ayrac.parse_args()

    dosyalar = sorted(Path(arg.girdi).glob("*.pdf"))
    if not dosyalar:
        sys.exit(f"HATA: '{arg.girdi}' klasöründe PDF bulunamadı.")

    faturalar, tum_kalemler = [], []
    for dosya in dosyalar:
        try:
            bilgi, kalemler = fatura_oku(dosya)
            sorunlar = kontrol_et(bilgi, kalemler)
        except Exception as hata:
            bilgi, kalemler, sorunlar = {"Dosya": dosya.name}, [], [f"Okunamadı: {hata}"]

        bilgi["Kalem Sayısı"] = len(kalemler)
        bilgi["Durum"] = "Tamam" if not sorunlar else "KONTROL ET"
        bilgi["Açıklama"] = "; ".join(sorunlar)
        faturalar.append(bilgi)
        tum_kalemler += kalemler
        isaret = "✓" if not sorunlar else "!"
        print(f"  {isaret} {dosya.name}: {bilgi['Açıklama'] or 'sorun yok'}")

    excel_yaz(faturalar, tum_kalemler, Path(arg.cikti))
    sorunlu = sum(f["Durum"] != "Tamam" for f in faturalar)
    print(f"\n{len(faturalar)} fatura okundu, {sorunlu} tanesi kontrol gerektiriyor.")
    print(f"Sonuç: {arg.cikti}")


if __name__ == "__main__":
    main()
