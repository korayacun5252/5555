# Glass Stock Extractor

Stok ekranı fotoğraflarındaki **"4 - ÜRÜN / STOK / MAL"** tablosunun `Adı / Açıklama` sütununu vision LLM (OpenAI `gpt-4o` veya Anthropic Claude) ile okur, çift cam ürünlerini `+` işaretinden bölüp normalize eder ve iki sheet'li bir `.xlsx` Excel dosyası üretir.

## Kurulum

```bash
cd glass-stock-extractor
pip install -r requirements.txt
```

## API Key Ayarlama

OpenAI veya Anthropic API anahtarınızdan birini ortam değişkeni olarak tanımlayın (`--provider auto` varsayılan olarak mevcut anahtarı otomatik seçer):

### Linux / macOS
```bash
export OPENAI_API_KEY="sk-..."
# veya Anthropic için:
export ANTHROPIC_API_KEY="sk-ant-..."
```

### Windows (PowerShell)
```powershell
$env:OPENAI_API_KEY="sk-..."
# veya Anthropic için:
$env:ANTHROPIC_API_KEY="sk-ant-..."
```

### Windows (CMD)
```cmd
set OPENAI_API_KEY=sk-...
```

## Kullanım

Tek veya birden fazla ekran görüntüsü vererek çalıştırın:

```bash
python extract.py foto1.png -o cikti.xlsx
python extract.py foto1.png foto2.png foto3.png -o stok_listesi.xlsx
```

### Opsiyonel Parametreler

| Parametre | Açıklama | Varsayılan |
| --- | --- | --- |
| `-o`, `--output` | Çıktı Excel dosya yolu | `cikti.xlsx` |
| `--provider` | Sağlayıcı seçimi (`auto`, `openai`, `anthropic`) | `auto` |
| `--model` | Özel model adı (örn. `gpt-4o`, `claude-sonnet-4-20250514`) | Sağlayıcı varsayılanı |
| `--no-full-name` | `Bitmiş Ürünler` sheet'inden `Tam Ad` sütununu kaldırır | Kapalı |

Anthropic Claude ile zorla çalıştırma örneği:

```bash
python extract.py foto1.png --provider anthropic -o cikti.xlsx
```

## Excel Çıktısı

1. **Bitmiş Ürünler:** Her satırda bir çift cam ürünü (`Cam 1`, `Cam 2`, `Tam Ad`). Üçlü cam gibi ikiden fazla bileşen varsa ek `Cam 3`, ... sütunları otomatik eklenir.
2. **Tek Camlar:** Tüm ürünlerdeki cam bileşenlerinin tekilleştirilmiş (tekrarsız) listesi, alt alta tek sütun (`Cam Adı`).

Normalizasyon sırasında baş/son boşluklar temizlenir, Türkçe kurallara uygun büyük harfe çevrilir (`i` → `İ`) ve yaygın kısaltmalar genişletilir (`DC` → `DÜZCAM`, `TMP` → `TEMPERLİ`, `LAM` → `LAMİNE`, `REF` → `REFLEKTE`, `KPL` → `KAPLAMALI`).

## Testler

```bash
python -m unittest discover -v
```
