"""Cam stok ürün ayrıştırma, normalizasyon ve iki sayfalı Excel aktarım modülü."""

from __future__ import annotations

import os
import re
import tempfile
from pathlib import Path
from typing import Callable, Iterable, List, Optional, Sequence, Tuple

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

_TR_UPPER_MAP = str.maketrans({"i": "İ", "ı": "I"})

SUPPORTED_IMAGE_EXTENSIONS = frozenset({".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"})


def collect_images_from_folder(
    folder_path: str | Path,
    on_error: Optional[Callable[[OSError], None]] = None,
) -> List[Path]:
    """Seçilen klasör ve tüm alt klasörlerindeki desteklenen fotoğraf dosyalarını döndürür."""
    root = Path(folder_path)
    if not root.is_dir():
        return []
    images: List[Path] = []
    for dirpath, _dirnames, filenames in os.walk(root, onerror=on_error):
        dir_path = Path(dirpath)
        for name in filenames:
            path = dir_path / name
            if path.suffix.lower() in SUPPORTED_IMAGE_EXTENSIONS:
                images.append(path)
    images.sort(key=lambda p: str(p.relative_to(root)).lower())
    return images

# Stok satırlarını yakalayan regex:
# Örn: "4 mm FÜME + 4 mm SİYAH BOYALI CAM" (OCR '+' yerine '*' okuyabilir)
_PRODUCT_LINE_RE = re.compile(
    r"(?P<product>"
    r"\d+(?:[.,]\d+)?\s*mm\b[^+\*\r\n]+"
    r"(?:\s*[+\*]\s*\d+(?:[.,]\d+)?\s*mm\b[^+\*\r\n]+)+"
    r")",
    re.IGNORECASE,
)

# Satır sonunda kalabilecek stok kodu (örn. LAMAKS.901232, STK-12345) veya tablo dikey çizgisi
_TRAILING_STOCK_CODE_RE = re.compile(
    r"\s+(?:[A-ZÇĞİÖŞÜ]{2,}[._-]\d[\w.-]*|\|.*)$",
    re.IGNORECASE,
)

# OCR gürültüsü olabilecek baştaki/sondaki noktalama karakterleri (parantezli cam adlarını korur)
_EDGE_NOISE_RE = re.compile(r"^[\s\|\[\(\.,:;•»>?-]+|[\s\|\.,:;•»>?-]+$")

# Kalınlık ve mm birimi arasındaki boşluğu standartlaştırır (örn. 4mm -> 4 MM)
_THICKNESS_MM_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*MM\b")

# Tek başına duran DC kısaltması (kelime içi geçmelere dokunmaz)
_DC_TOKEN_RE = re.compile(r"\bDC\b")

# Temperli cam tespiti (GlassTR Ürün Katalog 'Temper' kutucuğu için)
_TEMPER_TOKEN_RE = re.compile(r"\bTEMPER(?:Lİ|LI)?\b")


# Ürün katmanlarını ayıran '+' (4+4 gibi lamine kalınlık gösterimini bölmez)
_PRODUCT_SPLIT_RE = re.compile(r"\s+\+\s+|(?<!\d)\+|\+(?!\d)")

# Lamine kalınlık (4+4, 4+4+4 vb.) tespiti
_LAMINATED_THICKNESS_RE = re.compile(r"\b(\d{1,2}(?:[.,]\d+)?(?:\+\d{1,2}(?:[.,]\d+)?)+)\b")


def extract_thickness_mm(component: str) -> str:
    """Cam bileşeninden kalınlık değerini (mm) ayıklar (örn. '4 MM FÜME' -> '4', '4+4 LAMİNE' -> '4+4')."""
    lam_match = _LAMINATED_THICKNESS_RE.search(component)
    if lam_match:
        return lam_match.group(1).replace(",", ".")
    match = _THICKNESS_MM_RE.search(component)
    return match.group(1).replace(",", ".") if match else ""


def split_temper_flag(component: str) -> Tuple[str, bool]:
    """Bileşendeki TEMPER / TEMPERLİ ibaresini ayırır -> (temel_cam, temperli_mi)."""
    if not _TEMPER_TOKEN_RE.search(component):
        return component, False
    base = _TEMPER_TOKEN_RE.sub("", component)
    base = re.sub(r"\(\s*\)", "", base)
    return " ".join(base.split()), True


def infer_glasstr_glass_type(component: str) -> str:
    """GlassTR 'Camlar -> Yeni cam ürünü' formundaki 6 cam tipinden en uygununu belirler."""
    upper = tr_upper(component)
    if any(k in upper for k in ("LAMİNE", "LAMINE")):
        return "Lamine Cam"
    if any(k in upper for k in ("REFLEKTE", "TENTESOL")):
        return "Reflekte Cam"
    if any(k in upper for k in ("LOW-E", "LOWE", "SOLAR", "KAPLAMALI", "KONFOR", "SİNERJİ", "SINERJI")):
        return "Kaplamalı Cam"
    if any(k in upper for k in ("BOYALI", "BUZLU", "DESENLİ", "DESENLI", "AYNA", "SATİNA", "SATINA", "MAT", "DEKORATİF", "DEKORATIF", "JALUZİ", "JALUZI")):
        return "Diğer"
    if any(k in upper for k in ("FÜME", "FUME", "BRONZ", "YEŞİL", "YESIL", "MAVİ", "MAVI", "RENKLİ", "RENKLI")):
        return "Renkli Düzcam"
    if any(k in upper for k in ("DÜZCAM", "DUZCAM", "DÜZ CAM", "DUZ CAM")):
        return "Düzcam"
    return "Diğer"


def tr_upper(text: str) -> str:
    """Türkçe kurallarına uygun büyük harfe çevirme (i -> İ, ı -> I)."""
    return text.translate(_TR_UPPER_MAP).upper()


_NUMERIC_PREFIX_RE = re.compile(r"^\d+(?:[.,]\d+)?(?:\+\d+(?:[.,]\d+)?)*$")
_MM_UNIT_PREFIX_RE = re.compile(r"^MM\b")


def apply_label_prefix(name: str, label: str = "") -> str:
    """Etiket (ön ek) girildiyse adın başına ekler; zaten varsa tekrarlamaz."""
    prefix = " ".join(label.strip().split())
    if not prefix or not name:
        return name
    upper_name = tr_upper(name)
    upper_prefix = tr_upper(prefix)
    if upper_name == upper_prefix:
        return name
    if upper_name.startswith(f"{upper_prefix} "):
        remainder = upper_name[len(upper_prefix) + 1 :]
        # Sayısal etiket (örn. '4') cam kalınlığı ('4 MM ...') ile çakışıyorsa ön eki atlama
        if not (_NUMERIC_PREFIX_RE.match(upper_prefix) and _MM_UNIT_PREFIX_RE.match(remainder)):
            return name
    return f"{prefix} {name}"


def normalize_component(component: str) -> str:
    """Tek bir cam bileşenini normalize eder.

    - Baş/son boşlukları temizler ve fazla boşlukları tek boşluğa indirger.
    - Türkçe uyumlu büyük harfe çevirir.
    - Kalınlık birimini ``X MM`` biçiminde standartlaştırır.
    - Tek başına geçen ``DC`` kısaltmasını ``DÜZCAM`` olarak dönüştürür.
    """
    cleaned = " ".join(component.strip().split())
    if not cleaned:
        return ""
    upper = tr_upper(cleaned)
    upper = _THICKNESS_MM_RE.sub(r"\1 MM", upper)
    upper = _DC_TOKEN_RE.sub("DÜZCAM", upper)
    return " ".join(upper.split())


def parse_product(product_name: str) -> List[str]:
    """Birleşik ürün adını '+' işaretinden bölerek normalize edilmiş bileşenleri döndürür."""
    if not product_name or not product_name.strip():
        return []
    parts = [normalize_component(part) for part in _PRODUCT_SPLIT_RE.split(product_name)]
    return [part for part in parts if part]


def _clean_extracted_match(raw_match: str) -> str:
    """Regex eşleşmesindeki stok kodlarını ve OCR ayırıcı hatalarını temizler."""
    text = _TRAILING_STOCK_CODE_RE.sub("", raw_match).strip()
    text = _EDGE_NOISE_RE.sub("", text).strip()
    # OCR'ın '+' yerine '*' okuduğu ayırıcıları '+' olarak düzelt
    text = re.sub(r"\s*[+\*]\s*(?=\d+(?:[.,]\d+)?\s*mm\b)", " + ", text, flags=re.IGNORECASE)
    return " ".join(text.split())


def extract_products_from_text(ocr_text: str) -> List[str]:
    """OCR çıktısından 'X mm ... + Y mm ...' kalıbındaki ürün adlarını ayıklar."""
    extracted: List[str] = []
    if not ocr_text:
        return extracted

    for line in ocr_text.splitlines():
        line = line.strip()
        if not line:
            continue
        match = _PRODUCT_LINE_RE.search(line)
        if not match:
            continue
        cleaned = _clean_extracted_match(match.group("product"))
        if "+" in cleaned:
            extracted.append(cleaned)
    return extracted


def build_sheets_data(
    products: Sequence[str],
    label: str = "",
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Ürün listesinden 'Bitmiş Ürünler' ve 'Tek Camlar' DataFrame'lerini üretir.

    Returns:
        (finished_df, single_df):
            - finished_df: ``Cam 1``, ``Cam 2`` (gerekirse ``Cam 3``, ...) sütunları.
            - single_df: ``Tek Cam``, ``Kalınlık (mm)``, ``GlassTR Cam Tipi`` sütunlarıyla
              tüm bileşenlerin tekilleştirilmiş listesi.
    """
    parsed_rows: List[List[str]] = []
    unique_singles: List[Tuple[str, str]] = []
    seen_singles: set[str] = set()

    for product in products:
        components = parse_product(product)
        if not components:
            continue
        if len(components) >= 2:
            parsed_rows.append([apply_label_prefix(comp, label) for comp in components])
        for comp in components:
            base_comp, _ = split_temper_flag(comp)
            if not base_comp:
                continue
            labeled_comp = apply_label_prefix(base_comp, label)
            dedup_key = tr_upper(labeled_comp)
            if dedup_key not in seen_singles:
                seen_singles.add(dedup_key)
                unique_singles.append((labeled_comp, base_comp))

    max_cols = max((len(row) for row in parsed_rows), default=2)
    num_cols = max(2, max_cols)
    col_names = [f"Cam {i}" for i in range(1, num_cols + 1)]

    padded_rows = [row + [""] * (num_cols - len(row)) for row in parsed_rows]
    finished_df = pd.DataFrame(padded_rows, columns=col_names)
    single_rows = [
        {
            "Tek Cam": labeled_comp,
            "Kalınlık (mm)": extract_thickness_mm(raw_comp),
            "GlassTR Cam Tipi": infer_glasstr_glass_type(raw_comp),
        }
        for labeled_comp, raw_comp in unique_singles
    ]
    single_df = pd.DataFrame(
        single_rows,
        columns=["Tek Cam", "Kalınlık (mm)", "GlassTR Cam Tipi"],
    )
    return finished_df, single_df


def build_combinations_df(
    products: Sequence[str],
    label: str = "",
) -> pd.DataFrame:
    """GlassTR 'Ürün katalog -> Yeni ürün ekle' yapısına uyumlu 'Cam Kombinasyonları' tablosu üretir.

    - Yalnızca 2 veya daha fazla cam içeren birleşik ürünleri alır ve birebir tekrarları tekilleştirir.
    - Her katman için temel cam adını ve Temper ('Evet' / 'Hayır') bilgisini ayırır.
    - ``label`` verildiyse tüm cam adlarının ve ürün adının başına ön ek olarak ekler.
    """
    parsed_combos: List[Tuple[List[Tuple[str, bool]], str]] = []
    seen_keys: set[Tuple[Tuple[str, bool], ...]] = set()

    for product in products:
        components = parse_product(product)
        if len(components) < 2:
            continue
        layers = [
            (apply_label_prefix(base, label), is_temp)
            for base, is_temp in (split_temper_flag(comp) for comp in components)
        ]
        key = tuple((tr_upper(base), is_temp) for base, is_temp in layers)
        if key in seen_keys:
            continue
        seen_keys.add(key)
        product_title = apply_label_prefix(" + ".join(components), label)
        parsed_combos.append((layers, product_title))

    max_layers = max((len(layers) for layers, _ in parsed_combos), default=2)
    num_layers = max(2, max_layers)

    columns = ["Ürün Yapısı"]
    for i in range(1, num_layers + 1):
        columns.extend([f"Cam {i}", f"Cam {i} Temper"])
    columns.append("Ürün Adı")

    rows = []
    for layers, product_title in parsed_combos:
        structure = "Isıcam İkili" if len(layers) == 2 else "Isıcam Üçlü" if len(layers) == 3 else f"Isıcam ({len(layers)}'lü)"
        row = [structure]
        for idx in range(num_layers):
            if idx < len(layers):
                labeled_name, is_tempered = layers[idx]
                row.extend([labeled_name, "Evet" if is_tempered else "Hayır"])
            else:
                row.extend(["", ""])
        row.append(product_title)
        rows.append(row)

    return pd.DataFrame(rows, columns=columns)


def _style_worksheet(ws) -> None:
    """Excel çalışma sayfasına başlık stili, dondurma ve sütun genişliği uygular."""
    header_font = Font(bold=True, color="1F2937")
    header_fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill

    ws.freeze_panes = "A2"

    # Metin hücrelerinin (örn. '=' ile başlayan etiketler) Excel formülü olarak yazılmasını engelle
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, str) and cell.data_type == "f":
                cell.data_type = "s"

    for col_idx, column_cells in enumerate(ws.columns, start=1):
        max_len = max((len(str(cell.value or "")) for cell in column_cells), default=10)
        ws.column_dimensions[get_column_letter(col_idx)].width = max(max_len + 4, 16)


def export_to_excel(
    products: Iterable[str],
    output_path: str | Path,
    label: str = "",
) -> Path:
    """Ürün listesini üç sayfalı (.xlsx) Excel dosyasına atomik olarak aktarır.

    Sayfalar:
        - ``Bitmiş Ürünler``: Cam 1, Cam 2 (, ...) sütunları halinde birleşik ürünler.
        - ``Tek Camlar``: GlassTR Camlar bölümü için tekilleştirilmiş tek cam listesi.
        - ``Cam Kombinasyonları``: GlassTR Ürün Katalog için tekilleştirilmiş kombinasyon listesi.
    """
    product_list = list(products)
    finished_df, single_df = build_sheets_data(product_list, label=label)
    combinations_df = build_combinations_df(product_list, label=label)
    dest = Path(output_path)
    dest.parent.mkdir(parents=True, exist_ok=True)

    fd, tmp_name = tempfile.mkstemp(
        dir=dest.parent,
        prefix=f".{dest.stem}_",
        suffix=dest.suffix or ".xlsx",
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
            finished_df.to_excel(writer, sheet_name="Bitmiş Ürünler", index=False)
            single_df.to_excel(writer, sheet_name="Tek Camlar", index=False)
            combinations_df.to_excel(writer, sheet_name="Cam Kombinasyonları", index=False)
            _style_worksheet(writer.sheets["Bitmiş Ürünler"])
            _style_worksheet(writer.sheets["Tek Camlar"])
            _style_worksheet(writer.sheets["Cam Kombinasyonları"])
        os.replace(tmp_path, dest)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise

    return dest
