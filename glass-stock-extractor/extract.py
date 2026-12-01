#!/usr/bin/env python3
"""Extract glass stock product names from screenshots and export to Excel."""

from __future__ import annotations

import argparse
import base64
import io
import json
import os
import re
import sys
from pathlib import Path
from typing import Sequence

import pandas as pd
from openpyxl.styles import Font
from PIL import Image, ImageOps

VISION_PROMPT = (
    'Bu ekran görüntüsündeki "4 - ÜRÜN / STOK / MAL" tablosunda yer alan '
    '"Adı / Açıklama" sütunundaki TÜM satırları oku.\n'
    "Kurallar:\n"
    "- Yalnızca geçerli bir JSON dizisi (array of strings) döndür, başka hiçbir "
    "açıklama veya markdown kod bloğu ekleme.\n"
    '- Örnek çıktı: ["4 mm FÜME + 4 mm SİYAH BOYALI CAM", "4 mm DC + 4 mm SİYAH BOYALI CAM"]\n'
    "- Türkçe karakterleri (Ç, Ğ, İ, Ö, Ş, Ü, ç, ğ, ı, ö, ş, ü) aynen koru.\n"
    "- Tablo boşsa [] döndür."
)

DEFAULT_OPENAI_MODEL = "gpt-4o"
DEFAULT_ANTHROPIC_MODEL = "claude-sonnet-4-20250514"

ABBREVIATIONS: dict[str, str] = {
    "DC": "DÜZCAM",
    "TMP": "TEMPERLİ",
    "LAM": "LAMİNE",
    "REF": "REFLEKTE",
    "KPL": "KAPLAMALI",
}

_TURKISH_UPPER_MAP = str.maketrans({"i": "İ", "ı": "I"})


def turkish_upper(text: str) -> str:
    """Convert text to uppercase using Turkish casing rules (i -> İ, ı -> I)."""
    return text.translate(_TURKISH_UPPER_MAP).upper()


def normalize_glass_component(component: str) -> str:
    """Normalize a single glass component name.

    - Strips leading/trailing whitespace and collapses internal whitespace.
    - Converts to Turkish uppercase.
    - Standardizes millimeter spacing (e.g. '4MM' -> '4 MM').
    - Expands common glass abbreviations (e.g. 'DC' -> 'DÜZCAM').
    """
    cleaned = re.sub(r"\s+", " ", component.strip())
    if not cleaned:
        return ""

    upper = turkish_upper(cleaned)
    upper = re.sub(r"(\d+(?:[.,]\d+)?)\s*MM\b", r"\1 MM", upper)
    upper = re.sub(r"(?<!\w)D\.C\.?(?!\w)", "DÜZCAM", upper)

    for abbr, full in ABBREVIATIONS.items():
        upper = re.sub(rf"\b{re.escape(abbr)}\b", full, upper)

    return re.sub(r"\s+", " ", upper).strip()


def split_product_name(product_name: str) -> list[str]:
    """Split a finished glass product name on '+' and normalize each component."""
    parts = product_name.split("+")
    return [norm for part in parts if (norm := normalize_glass_component(part))]


def process_products(
    product_names: Sequence[str],
    *,
    include_full_name: bool = True,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Build the finished products and deduplicated single-glass DataFrames."""
    split_rows: list[list[str]] = []
    unique_glasses: list[str] = []
    seen: set[str] = set()

    for raw_name in product_names:
        components = split_product_name(raw_name)
        if not components:
            continue
        split_rows.append(components)
        for comp in components:
            if comp not in seen:
                seen.add(comp)
                unique_glasses.append(comp)

    max_panes = max((len(row) for row in split_rows), default=2)
    pane_count = max(2, max_panes)

    finished_records: list[dict[str, str]] = []
    for components in split_rows:
        record = {
            f"Cam {idx + 1}": (components[idx] if idx < len(components) else "")
            for idx in range(pane_count)
        }
        if include_full_name:
            record["Tam Ad"] = " + ".join(components)
        finished_records.append(record)

    finished_columns = [f"Cam {idx + 1}" for idx in range(pane_count)]
    if include_full_name:
        finished_columns.append("Tam Ad")

    finished_df = pd.DataFrame(finished_records, columns=finished_columns)
    unique_df = pd.DataFrame({"Cam Adı": unique_glasses})
    return finished_df, unique_df


_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def sanitize_excel_value(value: object) -> object:
    """Neutralize leading formula characters so Excel treats values as plain text."""
    if isinstance(value, str) and value.startswith(_FORMULA_PREFIXES):
        return f"'{value}"
    return value


def export_to_excel(
    finished_df: pd.DataFrame,
    unique_df: pd.DataFrame,
    output_path: str | Path,
) -> Path:
    """Write finished products and unique single glasses to a two-sheet Excel file."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    safe_finished = finished_df.apply(lambda col: col.map(sanitize_excel_value))
    safe_unique = unique_df.apply(lambda col: col.map(sanitize_excel_value))

    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        safe_finished.to_excel(writer, sheet_name="Bitmiş Ürünler", index=False)
        safe_unique.to_excel(writer, sheet_name="Tek Camlar", index=False)

        for sheet_name in ("Bitmiş Ürünler", "Tek Camlar"):
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.font = Font(bold=True)
            for column_cells in ws.columns:
                max_len = max(
                    (len(str(cell.value)) for cell in column_cells if cell.value is not None),
                    default=0,
                )
                col_letter = column_cells[0].column_letter
                ws.column_dimensions[col_letter].width = max(14, max_len + 4)

    return out


def encode_image(image_path: str | Path) -> tuple[str, str]:
    """Load an image with Pillow and return (base64_data, media_type)."""
    path = Path(image_path)
    if not path.is_file():
        raise FileNotFoundError(f"Görüntü dosyası bulunamadı: {path}")

    with Image.open(path) as img:
        fmt = (img.format or "PNG").upper()
        transposed = ImageOps.exif_transpose(img)
        if fmt == "JPEG":
            media_type = "image/jpeg"
            save_fmt = "JPEG"
            if transposed.mode not in ("RGB", "L"):
                transposed = transposed.convert("RGB")
        elif fmt == "WEBP":
            media_type = "image/webp"
            save_fmt = "WEBP"
        else:
            media_type = "image/png"
            save_fmt = "PNG"

        buf = io.BytesIO()
        transposed.save(buf, format=save_fmt)
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")

    return b64, media_type


def parse_llm_json_response(raw_text: str) -> list[str]:
    """Parse a JSON list of strings from a vision LLM response."""
    text = raw_text.strip()
    fence_match = re.search(r"```(?:json)?\s*(.*?)\s*```", text, flags=re.DOTALL)
    if fence_match:
        text = fence_match.group(1).strip()

    try:
        data = json.loads(text)
    except json.JSONDecodeError:
        bracket_match = re.search(r"\[.*\]", text, flags=re.DOTALL)
        if not bracket_match:
            raise ValueError(f"Model yanıtı JSON listesi olarak ayrıştırılamadı: {raw_text!r}")
        data = json.loads(bracket_match.group(0))

    if isinstance(data, dict):
        for value in data.values():
            if isinstance(value, list):
                data = value
                break

    if not isinstance(data, list):
        raise ValueError(f"Beklenen JSON listesi alınamadı: {type(data).__name__}")

    results: list[str] = []
    for item in data:
        if not isinstance(item, str):
            raise ValueError(
                f"Model yanıtında geçersiz ürün değeri (metin bekleniyordu): {item!r}"
            )
        stripped = item.strip()
        if stripped:
            results.append(stripped)
    return results


def extract_with_openai(image_path: str | Path, model: str = DEFAULT_OPENAI_MODEL) -> list[str]:
    """Send a screenshot to OpenAI Vision API and return extracted product names."""
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY ortam değişkeni tanımlı değil.")

    from openai import OpenAI

    b64, media_type = encode_image(image_path)
    client = OpenAI(api_key=api_key)
    response = client.chat.completions.create(
        model=model,
        temperature=0,
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": VISION_PROMPT},
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:{media_type};base64,{b64}"},
                    },
                ],
            }
        ],
    )
    if not response.choices or not response.choices[0].message.content or not response.choices[0].message.content.strip():
        raise RuntimeError(f"OpenAI modeli görüntü için boş yanıt döndürdü: {image_path}")
    return parse_llm_json_response(response.choices[0].message.content)


def extract_with_anthropic(
    image_path: str | Path,
    model: str = DEFAULT_ANTHROPIC_MODEL,
) -> list[str]:
    """Send a screenshot to Anthropic Claude Vision API and return extracted product names."""
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise RuntimeError("ANTHROPIC_API_KEY ortam değişkeni tanımlı değil.")

    import anthropic

    b64, media_type = encode_image(image_path)
    client = anthropic.Anthropic(api_key=api_key)
    response = client.messages.create(
        model=model,
        max_tokens=4096,
        messages=[
            {
                "role": "user",
                "content": [
                    {
                        "type": "image",
                        "source": {
                            "type": "base64",
                            "media_type": media_type,
                            "data": b64,
                        },
                    },
                    {"type": "text", "text": VISION_PROMPT},
                ],
            }
        ],
    )
    text_parts = [block.text for block in response.content if getattr(block, "type", None) == "text"]
    combined = "\n".join(text_parts).strip()
    if not combined:
        raise RuntimeError(f"Anthropic modeli görüntü için boş yanıt döndürdü: {image_path}")
    return parse_llm_json_response(combined)


def resolve_provider(provider: str) -> str:
    """Resolve 'auto' provider based on available API key environment variables."""
    if provider != "auto":
        return provider
    if os.environ.get("OPENAI_API_KEY"):
        return "openai"
    if os.environ.get("ANTHROPIC_API_KEY"):
        return "anthropic"
    raise RuntimeError(
        "API anahtarı bulunamadı. OPENAI_API_KEY veya ANTHROPIC_API_KEY ortam değişkenini ayarlayın."
    )


def extract_from_images(
    image_paths: Sequence[str | Path],
    *,
    provider: str = "auto",
    model: str | None = None,
) -> list[str]:
    """Extract product names from one or more screenshots."""
    resolved = resolve_provider(provider)
    all_products: list[str] = []

    for image_path in image_paths:
        if resolved == "openai":
            items = extract_with_openai(image_path, model=model or DEFAULT_OPENAI_MODEL)
        elif resolved == "anthropic":
            items = extract_with_anthropic(image_path, model=model or DEFAULT_ANTHROPIC_MODEL)
        else:
            raise ValueError(f"Desteklenmeyen sağlayıcı: {resolved}")
        all_products.extend(items)

    return all_products


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            'Stok ekranı fotoğraflarındaki "4 - ÜRÜN / STOK / MAL" tablosundan '
            "cam ürünlerini çıkarır ve iki sheet'li Excel dosyası üretir."
        )
    )
    parser.add_argument(
        "images",
        nargs="+",
        help="İşlenecek ekran görüntüsü dosyaları (PNG, JPG, WEBP vb.)",
    )
    parser.add_argument(
        "-o",
        "--output",
        default="cikti.xlsx",
        help="Oluşturulacak Excel dosya yolu (varsayılan: cikti.xlsx)",
    )
    parser.add_argument(
        "--provider",
        choices=("auto", "openai", "anthropic"),
        default="auto",
        help="Vision LLM sağlayıcısı (varsayılan: auto)",
    )
    parser.add_argument(
        "--model",
        default=None,
        help="İsteğe bağlı model adı (örn. gpt-4o veya claude-sonnet-4-20250514)",
    )
    parser.add_argument(
        "--no-full-name",
        action="store_true",
        help='"Bitmiş Ürünler" sheet\'inde "Tam Ad" sütununu gizle',
    )
    return parser


def validate_output_path(image_paths: Sequence[str | Path], output_path: str | Path) -> None:
    """Ensure the Excel output path does not overwrite any input image."""
    resolved_output = Path(output_path).resolve()
    for image_path in image_paths:
        if Path(image_path).resolve() == resolved_output:
            raise ValueError(
                f"Çıktı dosyası bir giriş görüntüsünün üzerine yazılamaz: {output_path}"
            )


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    validate_output_path(args.images, args.output)

    product_names = extract_from_images(
        args.images,
        provider=args.provider,
        model=args.model,
    )
    finished_df, unique_df = process_products(
        product_names,
        include_full_name=not args.no_full_name,
    )
    out_path = export_to_excel(finished_df, unique_df, args.output)
    print(
        f"Tamamlandı: {len(finished_df)} bitmiş ürün, {len(unique_df)} benzersiz tek cam -> {out_path}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
