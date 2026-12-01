# Cam Stok OCR → Excel Dönüştürücü (`glass-stock-extractor`)

Stok ekran görüntülerindeki **4 - ÜRÜN / STOK / MAL** tablosundan çift cam ürünlerini ücretsiz olarak (API key gerekmeden) Tesseract OCR ile okuyan, uygulama içinde düzenleme imkânı sunan ve iki sayfalı Excel (`.xlsx`) çıktısı üreten Tkinter masaüstü uygulaması.

## Özellikler

- **Çoklu Fotoğraf ve Klasör Desteği:** Bir veya birden fazla PNG / JPG ekran görüntüsünü toplu olarak seçebilir ya da **Klasör Seç** ile alt klasörlerdeki tüm fotoğrafları tek seferde tarayabilirsiniz.
- **Görüntü Ön İşleme:** Küçük tablo yazılarını daha doğru okumak için gri tonlama, 2× büyütme (OpenCV) ve kontrast artırma (Pillow) uygular.
- **Akıllı Ayıklama ve Normalizasyon:**
  - `X mm ... + Y mm ...` kalıbındaki stok satırlarını regex ile ayıklar.
  - Baş/son boşlukları temizler, Türkçe uyumlu büyük harfe çevirir (`i → İ`, `ı → I`).
  - `DC` kısaltmasını otomatik olarak `DÜZCAM` olarak dönüştürür.
- **Düzenlenebilir Tablo:** OCR hatalarını düzeltmek için satırlara çift tıklayarak düzenleme, yeni satır ekleme ve silme yapılabilir.
- **Etiket (Ön Ek) Desteği:** Uygulamadaki **Etiket (Ön Ek)** kutusuna bir isim (örn. `POLEVA`) yazarsanız, oluşturulan tüm **Tek Camlar**, **Bitmiş Ürünler** ve **Cam Kombinasyonları** adlarının başına otomatik olarak o etiket eklenir (boş bırakılırsa ön ek eklenmez).
- **Üç Sayfalı Excel Çıktısı (GlassTR Uyumlu):**
  - **`Bitmiş Ürünler`:** `Cam 1` ve `Cam 2` sütunları halinde birleşik ürünler.
  - **`Tek Camlar`:** GlassTR **Camlar** (`/glasses`) bölümüne sırasıyla eklenecek tekrarsız tek cam listesi (`Tek Cam`, `Kalınlık (mm)`, `GlassTR Cam Tipi`).
  - **`Cam Kombinasyonları`:** GlassTR **Ürün katalog** (`/igu-catalog`) bölümüne eklenecek tekrarsız kombinasyon listesi (`Ürün Yapısı`, `Cam 1`, `Cam 1 Temper`, `Cam 2`, `Cam 2 Temper`, `Ürün Adı`).
- **Doğrudan GlassTR'ye Aktar (`GlassTR'ye Aktar`):**
  - **Camlar (Tek Camlar)** veya **Ürün Katalogları (Cam Kombinasyonları)** hedefini seçip Chrome üzerinden doğrudan GlassTR hesabınıza kayıt ekler (oturum kalıcı olarak kaydedilir; ayrıca `9222` CDP portu açıksa mevcut Chrome oturumunu kullanır).
  - **Hızlı Cam Boyutlandırma:** Tek camlar için GlassTR'deki hazır ebat seçeneklerini (`Makine Ebadı (3210 × 2250 mm)`, `Makine Ebadı (3210 × 2500 mm)`, `Jumbo (3210 × 6000 mm)`) veya `Özel ebat` (En × Boy mm) değerlerini tek tıkla tüm camlara ya da seçili camlara ayrı ayrı atayabilirsiniz.

---

## 1. Windows'ta Tesseract OCR Kurulumu

Uygulama yerel Tesseract OCR motorunu kullanır (internet veya API anahtarı gerekmez).

### A) UB Mannheim Yükleyicisi ile Kurulum

1. [UB Mannheim Tesseract Windows Installer](https://github.com/UB-Mannheim/tesseract/wiki) sayfasından en güncel **64-bit** (`tesseract-ocr-w64-setup-*.exe`) dosyasını indirin ve çalıştırın.
2. Kurulum sihirbazında **"Choose Components"** ekranına geldiğinizde:
   - **Additional language data (download)** seçeneğini genişletin.
   - **Turkish** kutucuğunu işaretleyin (`tur.traineddata` otomatik indirilir).
3. Varsayılan kurulum klasörünü (`C:\Program Files\Tesseract-OCR`) değiştirmeden kurulumu tamamlayın.
   - Uygulama bu standart kurulum yolunu otomatik algılar; isterseniz `C:\Program Files\Tesseract-OCR` klasörünü Windows **PATH** ortam değişkenine de ekleyebilirsiniz.

### B) Türkçe Dil Paketini (`tur.traineddata`) Manuel Ekleme (Gerekirse)

Kurulum sırasında Türkçe paketini seçmeyi unuttuysanız:

1. [tessdata_fast / tur.traineddata](https://github.com/tesseract-ocr/tessdata_fast/raw/main/tur.traineddata) dosyasını indirin.
2. İndirdiğiniz `tur.traineddata` dosyasını şu klasöre kopyalayın:
   ```text
   C:\Program Files\Tesseract-OCR\tessdata\tur.traineddata
   ```
3. Komut İstemi'nde (CMD / PowerShell) Türkçe dil paketinin tanındığını doğrulayın:
   ```powershell
   "C:\Program Files\Tesseract-OCR\tesseract.exe" --list-langs
   ```
   Çıktıda `tur` görünmelidir.

---

## 2. Python Bağımlılıklarının Kurulumu

Python 3.10 veya üzeri gereklidir (Windows Python kurulumunda `tkinter` varsayılan olarak gelir).

```bash
cd glass-stock-extractor
pip install -r requirements.txt
```

---

## 3. Uygulamayı Çalıştırma

```bash
python app.py
```

### Adım Adım Kullanım

1. **Fotoğraf Seç** butonuna tıklayıp stok ekranının bir veya birden fazla ekran görüntüsünü (`.png`, `.jpg`) seçin.
2. OCR tamamlandığında ayıklanan satırlar tabloda **Ürün Adı**, **Cam 1 (Önizleme)** ve **Cam 2 (Önizleme)** sütunlarıyla listelenir.
3. Herhangi bir OCR hatası varsa (örneğin `SIYAH` → `SİYAH`):
   - Satıra **çift tıklayın** (veya seçip **Düzenle** / `F2` tuşuna basın), düzeltip `Enter` ile kaydedin.
   - Eksik ürün varsa **Satır Ekle**, istenmeyen satır varsa **Seçileni Sil** (`Delete`) kullanın.
4. **Excel'e Aktar** butonuna tıklayıp `.xlsx` dosyasının kaydedileceği yeri seçin.

---

## Örnek Çıktı

**Okunan Ürünler:**
- `4 mm FÜME + 4 mm SİYAH BOYALI CAM`
- `4 mm DC + 4 mm SİYAH BOYALI CAM`
- `4 mm SİYAH BOYALI CAM + 4 mm SİYAH BOYALI CAM`

**Sheet: `Bitmiş Ürünler`**

| Cam 1 | Cam 2 |
| --- | --- |
| 4 MM FÜME | 4 MM SİYAH BOYALI CAM |
| 4 MM DÜZCAM | 4 MM SİYAH BOYALI CAM |
| 4 MM SİYAH BOYALI CAM | 4 MM SİYAH BOYALI CAM |

**Sheet: `Tek Camlar`**

| Tek Cam |
| --- |
| 4 MM FÜME |
| 4 MM SİYAH BOYALI CAM |
| 4 MM DÜZCAM |

---

## Birim Testleri Çalıştırma

OCR'dan bağımsız ayrıştırma, normalizasyon ve Excel aktarım testleri:

```bash
python -m unittest test_parser.py
```
veya `pytest` ile:
```bash
pytest test_parser.py
```
