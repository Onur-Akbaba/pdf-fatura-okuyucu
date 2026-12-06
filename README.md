# PDF Fatura Okuyucu

Klasördeki tüm PDF faturaları okuyup **fatura no, tarih, firma, kalemler ve tutarları** otomatik olarak Excel'e aktaran, ayrıca **tutmayan faturaları yakalayan** bir Python aracı.

> Muhasebeye gelen onlarca faturayı tek tek açıp elle Excel'e yazma işini saniyelere indirir ve insan gözünün kaçırabileceği hesap hatalarını işaretler.

## Ne yapar?

| Sorun | Aracın çözümü |
|---|---|
| Her firmanın fatura şablonu farklı ("Fatura No" / "Belge No", "Genel Toplam" / "Ödenecek Tutar") | Birden fazla etiketi tanır, yeni şablon eklemek tek satır |
| Tarihler farklı formatta (`14.11.2026`, `14/11/2026`) | Tek formata çevirir |
| Tutarlar `12.012,00 TL` gibi metin | Sayıya çevirir |
| Hatalı faturalar gözden kaçıyor | Kalem toplamı, KDV ve satır hesaplarını kontrol eder, sorunlu faturayı kırmızıyla işaretler |
| Aynı firma farklı yazılmış (`YILDIZ KIRTASIYE` / `Yıldız Kırtasiye`) | Firma özetinde tek firma olarak toplar |
| Bozuk, boş veya taranmış PDF | Program çökmez; dosyayı "KONTROL ET" olarak açıklamasıyla raporlar |

## Örnek fatura (girdi)

![Örnek fatura](ornek-fatura.png)

## Excel çıktısı

![Excel çıktısı](ekran-cikti.png)

Çıktıdaki sayfalar:

- **Faturalar:** Her faturanın başlık bilgileri, durum ve varsa sorun açıklaması
- **Kalemler:** Tüm faturaların ürün satırları tek tabloda
- **Firma Özeti:** Firma başına fatura sayısı ve toplam tutar

Örnek çıktı dosyası: [`ornek_fatura_ozeti.xlsx`](ornek_fatura_ozeti.xlsx)

## Kurulum

```bash
pip install -r requirements.txt
```

## Kullanım

```bash
# 1) Deneme faturaları oluştur (faturalar/ klasörüne 8 PDF, biri bilerek hatalı)
python ornek_fatura_olustur.py

# 2) Faturaları oku
python fatura_oku.py

# Farklı klasör / dosya adı
python fatura_oku.py --girdi pdfler --cikti ozet.xlsx
```

## Yeni bir fatura şablonuna uyarlamak

`fatura_oku.py` içindeki `ALANLAR` sözlüğüne yeni etiketi eklemen yeterli:

```python
"Fatura No": [r"Fatura No\s*:\s*(\S+)", r"Belge No\s*:\s*(\S+)", r"Seri-Sıra\s*:\s*(\S+)"],
```

## Sınırlamalar

- Taranmış (resim) PDF'lerde metin olmadığı için okuma yapılamaz; bu dosyalar raporda işaretlenir. Bunun için OCR eklenmesi gerekir.
- Örnek faturalardaki firma adları hayalidir.

## Kullanılan teknolojiler

Python, pdfplumber, pandas, openpyxl, reportlab
