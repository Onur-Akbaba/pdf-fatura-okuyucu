"""
Örnek fatura oluşturucu
-----------------------
Aracı denemek için hayali firmalardan 8 adet PDF fatura üretir.
Gerçek hayattaki gibi iki farklı fatura şablonu kullanılır ve bir faturaya
bilerek hata konur (kalemlerin toplamı ile ara toplam tutmuyor).
Bu, aracın hata kontrolünü göstermek için.

Not: Firma adları tamamen hayalidir.

Kullanım:
    python ornek_fatura_olustur.py
"""

import random
from datetime import date, timedelta
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet

random.seed(7)

# Türkçe karakterler (ş, ğ, ı, İ) için Unicode destekli bir yazı tipi gerekiyor.
# DejaVuSans Linux'ta hazır gelir; Windows'ta Arial kullanmayı deniyoruz.
for yol in ["/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "C:/Windows/Fonts/arial.ttf",
            "/Library/Fonts/Arial.ttf"]:
    if Path(yol).exists():
        pdfmetrics.registerFont(TTFont("TR", yol))
        YAZI_TIPI = "TR"
        break
else:
    YAZI_TIPI = "Helvetica"  # Türkçe karakterler bozuk çıkabilir
    print("UYARI: Türkçe destekli yazı tipi bulunamadı.")

CIKTI = Path("faturalar")
CIKTI.mkdir(exist_ok=True)

FIRMALAR = ["Yıldız Kırtasiye Ltd. Şti.", "Mavi Deniz Gıda A.Ş.",
            "Çınar Ofis Malzemeleri", "Güneş Temizlik Ürünleri Ltd. Şti."]

URUNLER = {
    "A4 Fotokopi Kağıdı (koli)": 450.00, "Toner Kartuş": 1250.00,
    "Klasör (10'lu)": 180.50, "Temizlik Seti": 320.00,
    "Kahve (1 kg)": 640.00, "Çay (5 kg)": 890.00,
    "Kalem Seti": 95.75, "Bulaşık Deterjanı (5 L)": 210.00,
}


def tl(sayi: float) -> str:
    """1250.5 -> '1.250,50 TL' (Türkçe para formatı)"""
    return f"{sayi:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") + " TL"


def fatura_uret(sira: int, sablon: int, hatali: bool = False):
    stil = getSampleStyleSheet()["Normal"]
    stil.fontName = YAZI_TIPI

    firma = random.choice(FIRMALAR)
    tarih = date(2026, 11, 1) + timedelta(days=random.randint(0, 29))
    fatura_no = f"FTR2026{sira:06d}"

    kalemler = []
    for urun in random.sample(list(URUNLER), random.randint(2, 5)):
        adet = random.randint(1, 10)
        kalemler.append([urun, adet, URUNLER[urun], adet * URUNLER[urun]])

    ara_toplam = sum(k[3] for k in kalemler)
    if hatali:
        ara_toplam += 100  # bilerek yanlış toplam
    kdv = round(ara_toplam * 0.20, 2)
    genel = ara_toplam + kdv

    # İki şablon: etiket adları ve tarih formatı farklı (gerçek hayattaki gibi)
    if sablon == 1:
        ust = [f"<b>{firma}</b>", f"Fatura No: {fatura_no}",
               f"Fatura Tarihi: {tarih:%d.%m.%Y}"]
        alt = [["Ara Toplam:", tl(ara_toplam)], ["KDV (%20):", tl(kdv)],
               ["Genel Toplam:", tl(genel)]]
    else:
        ust = [f"<b>{firma.upper()}</b>", f"Belge No : {fatura_no}",
               f"Tarih : {tarih:%d/%m/%Y}"]
        alt = [["Mal Hizmet Toplamı", tl(ara_toplam)], ["Hesaplanan KDV", tl(kdv)],
               ["Ödenecek Tutar", tl(genel)]]

    tablo = [["Ürün / Hizmet", "Miktar", "Birim Fiyat", "Tutar"]]
    tablo += [[k[0], str(k[1]), tl(k[2]), tl(k[3])] for k in kalemler]

    t = Table(tablo, colWidths=[8 * cm, 2 * cm, 3.5 * cm, 3.5 * cm])
    t.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), YAZI_TIPI),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
    ]))
    t_alt = Table(alt, colWidths=[13.5 * cm, 3.5 * cm])
    t_alt.setStyle(TableStyle([("FONTNAME", (0, 0), (-1, -1), YAZI_TIPI),
                               ("ALIGN", (0, 0), (-1, -1), "RIGHT")]))

    icerik = [Paragraph(s, stil) for s in ust] + [Spacer(1, 0.8 * cm), t,
                                                  Spacer(1, 0.4 * cm), t_alt]
    dosya = CIKTI / f"fatura_{sira:02d}.pdf"
    SimpleDocTemplate(str(dosya), pagesize=A4).build(icerik)
    print(f"Oluşturuldu: {dosya} (şablon {sablon}{', HATALI' if hatali else ''})")


for i in range(1, 9):
    fatura_uret(i, sablon=1 if i % 2 else 2, hatali=(i == 5))

print("\nÖrnek faturalar hazır. Şimdi şunu çalıştır: python fatura_oku.py")
