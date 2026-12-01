"""OCR bağımsız ayrıştırma, normalizasyon ve Excel aktarım birim testleri."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import openpyxl

from excel_export import (
    build_combinations_df,
    build_sheets_data,
    collect_images_from_folder,
    export_to_excel,
    extract_products_from_text,
    infer_glasstr_glass_type,
    normalize_component,
    parse_product,
    tr_upper,
)
from glasstr_sync import (
    EBAT_PRESETS,
    build_combination_transfer_items,
    build_single_glass_transfer_items,
    generate_short_code,
)


class TestGlassParserAndExport(unittest.TestCase):
    def test_dc_to_duzcam_parsing(self) -> None:
        parts = parse_product("4 mm DC + 4 mm SİYAH BOYALI CAM")
        self.assertEqual(parts, ["4 MM DÜZCAM", "4 MM SİYAH BOYALI CAM"])

    def test_turkish_uppercase_and_whitespace_normalization(self) -> None:
        self.assertEqual(tr_upper("siyah boyalı cam"), "SİYAH BOYALI CAM")
        self.assertEqual(normalize_component("  4mm   dc  "), "4 MM DÜZCAM")
        self.assertEqual(
            normalize_component("  4 mm   siyah   boyalı  cam "),
            "4 MM SİYAH BOYALI CAM",
        )

    def test_dc_word_boundary_safety(self) -> None:
        self.assertEqual(normalize_component("4 mm ADCA CAM"), "4 MM ADCA CAM")
        self.assertEqual(normalize_component("6 mm dc"), "6 MM DÜZCAM")

    def test_deduplication_in_tek_camlar(self) -> None:
        products = [
            "4 mm FÜME + 4 mm SİYAH BOYALI CAM",
            "4 mm DC + 4 mm SİYAH BOYALI CAM",
            "4 mm SİYAH BOYALI CAM + 4 mm SİYAH BOYALI CAM",
        ]
        finished_df, single_df = build_sheets_data(products)

        self.assertEqual(list(finished_df.columns), ["Cam 1", "Cam 2"])
        self.assertEqual(len(finished_df), 3)
        self.assertEqual(finished_df.iloc[0].tolist(), ["4 MM FÜME", "4 MM SİYAH BOYALI CAM"])
        self.assertEqual(finished_df.iloc[1].tolist(), ["4 MM DÜZCAM", "4 MM SİYAH BOYALI CAM"])
        self.assertEqual(
            finished_df.iloc[2].tolist(),
            ["4 MM SİYAH BOYALI CAM", "4 MM SİYAH BOYALI CAM"],
        )

        # Tek Camlar yalnızca 3 tekil bileşen içermeli (tekrarlar tekilleştirilmeli)
        self.assertEqual(
            single_df["Tek Cam"].tolist(),
            [
                "4 MM FÜME",
                "4 MM SİYAH BOYALI CAM",
                "4 MM DÜZCAM",
            ],
        )

    def test_extract_products_from_ocr_text(self) -> None:
        sample_ocr = """
        1 - ANA ÜRÜN GRUBU
        01 TEK CAM
        02 ISI CAM İKİLİ
        4 - ÜRÜN / STOK / MAL
        072 4 mm FÜME * 4 mm SİYAH BOYALI CAM LAMAKS.901232
        073 4 mm DC + 4 mm SİYAH BOYALI CAM LAMAKS.901240
        074 4 mm SİYAH BOYALI CAM * 4 mm SİYAH BOYALI CAM LAMAKS.901241
        15 YERLİ BOYALI CAMLAR
        """
        extracted = extract_products_from_text(sample_ocr)
        self.assertEqual(
            extracted,
            [
                "4 mm FÜME + 4 mm SİYAH BOYALI CAM",
                "4 mm DC + 4 mm SİYAH BOYALI CAM",
                "4 mm SİYAH BOYALI CAM + 4 mm SİYAH BOYALI CAM",
            ],
        )

    def test_extract_preserves_parentheses_in_glass_names(self) -> None:
        sample_ocr = """
        075 4 mm FÜME (TEMPERLİ) + 4 mm SİYAH BOYALI CAM LAMAKS.901250
        076 4 mm DC + 4 mm SİYAH BOYALI CAM (MAT) LAMAKS.901251
        """
        extracted = extract_products_from_text(sample_ocr)
        self.assertEqual(
            extracted,
            [
                "4 mm FÜME (TEMPERLİ) + 4 mm SİYAH BOYALI CAM",
                "4 mm DC + 4 mm SİYAH BOYALI CAM (MAT)",
            ],
        )

    def test_single_glass_row_excluded_from_finished_products(self) -> None:
        products = [
            "4 mm DC",
            "4 mm FÜME + 4 mm SİYAH BOYALI CAM",
        ]
        finished_df, single_df = build_sheets_data(products)
        self.assertEqual(len(finished_df), 1)
        self.assertEqual(finished_df.iloc[0].tolist(), ["4 MM FÜME", "4 MM SİYAH BOYALI CAM"])
        self.assertEqual(
            single_df["Tek Cam"].tolist(),
            ["4 MM DÜZCAM", "4 MM FÜME", "4 MM SİYAH BOYALI CAM"],
        )

    def test_collect_images_from_folder_recursive(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            (root / "root.png").write_bytes(b"fake")
            (root / "ignore.txt").write_text("not an image", encoding="utf-8")
            sub1 = root / "alt1"
            sub2 = sub1 / "derin"
            sub2.mkdir(parents=True)
            (sub1 / "foto1.JPG").write_bytes(b"fake")
            (sub2 / "foto2.jpeg").write_bytes(b"fake")
            (sub2 / "rapor.xlsx").write_bytes(b"fake")

            found = collect_images_from_folder(root)
            rel_names = [str(p.relative_to(root)).replace("\\", "/") for p in found]
            self.assertEqual(
                rel_names,
                ["alt1/derin/foto2.jpeg", "alt1/foto1.JPG", "root.png"],
            )

    def test_collect_images_reports_scan_errors_via_callback(self) -> None:
        from unittest.mock import patch

        errors: list[OSError] = []

        def fake_walk(_root, onerror=None):
            if onerror is not None:
                onerror(PermissionError(13, "Permission denied", "/restricted"))
            return []

        with tempfile.TemporaryDirectory() as tmpdir:
            with patch("excel_export.os.walk", side_effect=fake_walk):
                found = collect_images_from_folder(tmpdir, on_error=errors.append)
            self.assertEqual(found, [])
            self.assertEqual(len(errors), 1)
            self.assertEqual(errors[0].filename, "/restricted")

    def test_combinations_sheet_and_glasstr_mapping(self) -> None:
        products = [
            "4 mm FÜME + 4 mm SİYAH BOYALI CAM",
            "4 mm DC + 4 mm SİYAH BOYALI CAM",
            "4 mm DC + 4 mm SİYAH BOYALI CAM",  # tekrar kombinasyon tekilleştirilmeli
            "4 mm FÜME TEMPERLİ + 4 mm DC",
        ]
        _, single_df = build_sheets_data(products)
        combos_df = build_combinations_df(products)

        self.assertEqual(
            single_df["Tek Cam"].tolist(),
            ["4 MM FÜME", "4 MM SİYAH BOYALI CAM", "4 MM DÜZCAM"],
        )
        self.assertEqual(
            single_df["GlassTR Cam Tipi"].tolist(),
            ["Renkli Düzcam", "Diğer", "Düzcam"],
        )
        self.assertEqual(infer_glasstr_glass_type("6 MM LOW-E CAM"), "Kaplamalı Cam")
        self.assertEqual(infer_glasstr_glass_type("8 MM MAVİ TENTESOL REFLEKTE"), "Reflekte Cam")
        self.assertEqual(infer_glasstr_glass_type("4+4 LAMİNE CAM"), "Lamine Cam")
        self.assertEqual(infer_glasstr_glass_type("4 MM DÜZ CAM"), "Düzcam")

        self.assertEqual(len(combos_df), 3)
        self.assertEqual(
            list(combos_df.columns),
            ["Ürün Yapısı", "Cam 1", "Cam 1 Temper", "Cam 2", "Cam 2 Temper", "Ürün Adı"],
        )
        self.assertEqual(
            combos_df.iloc[2].tolist(),
            [
                "Isıcam İkili",
                "4 MM FÜME",
                "Evet",
                "4 MM DÜZCAM",
                "Hayır",
                "4 MM FÜME TEMPERLİ + 4 MM DÜZCAM",
            ],
        )

    def test_laminated_glass_thickness_not_split_as_layer(self) -> None:
        parts = parse_product("4+4 LAMİNE CAM + 4 mm DC")
        self.assertEqual(parts, ["4+4 LAMİNE CAM", "4 MM DÜZCAM"])
        combos_df = build_combinations_df(["4+4 LAMİNE CAM + 4 mm DC"])
        self.assertEqual(len(combos_df), 1)
        self.assertEqual(combos_df.iloc[0]["Ürün Yapısı"], "Isıcam İkili")
        self.assertEqual(combos_df.iloc[0]["Cam 1"], "4+4 LAMİNE CAM")
        self.assertEqual(combos_df.iloc[0]["Cam 2"], "4 MM DÜZCAM")

        _, single_df = build_sheets_data(["4+4+4 LAMİNE CAM + 4 mm DC"])
        self.assertEqual(single_df.iloc[0]["Kalınlık (mm)"], "4+4+4")

    def test_label_prefix_applied_across_all_sheets(self) -> None:
        products = [
            "4 mm FÜME + 4 mm SİYAH BOYALI CAM",
            "4 mm DC + 4 mm SİYAH BOYALI CAM",
        ]
        finished_df, single_df = build_sheets_data(products, label="POLEVA")
        combos_df = build_combinations_df(products, label="POLEVA")

        self.assertEqual(
            finished_df.iloc[0].tolist(),
            ["POLEVA 4 MM FÜME", "POLEVA 4 MM SİYAH BOYALI CAM"],
        )
        self.assertEqual(
            single_df["Tek Cam"].tolist(),
            [
                "POLEVA 4 MM FÜME",
                "POLEVA 4 MM SİYAH BOYALI CAM",
                "POLEVA 4 MM DÜZCAM",
            ],
        )
        self.assertEqual(single_df["Kalınlık (mm)"].tolist(), ["4", "4", "4"])
        self.assertEqual(
            single_df["GlassTR Cam Tipi"].tolist(),
            ["Renkli Düzcam", "Diğer", "Düzcam"],
        )
        self.assertEqual(
            combos_df.iloc[0].tolist(),
            [
                "Isıcam İkili",
                "POLEVA 4 MM FÜME",
                "Hayır",
                "POLEVA 4 MM SİYAH BOYALI CAM",
                "Hayır",
                "POLEVA 4 MM FÜME + 4 MM SİYAH BOYALI CAM",
            ],
        )

        # Boş etiket ön ek eklememeli
        _, single_empty = build_sheets_data(products, label="   ")
        self.assertEqual(single_empty["Tek Cam"].iloc[0], "4 MM FÜME")

    def test_export_to_excel_creates_three_sheets(self) -> None:
        products = [
            "4 mm FÜME + 4 mm SİYAH BOYALI CAM",
            "4 mm DC + 4 mm SİYAH BOYALI CAM",
            "4 mm SİYAH BOYALI CAM + 4 mm SİYAH BOYALI CAM",
        ]
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "stok_cikti.xlsx"
            result_path = export_to_excel(products, out_path)
            self.assertTrue(result_path.is_file())

            wb = openpyxl.load_workbook(result_path)
            self.assertEqual(
                wb.sheetnames,
                ["Bitmiş Ürünler", "Tek Camlar", "Cam Kombinasyonları"],
            )

            ws_finished = wb["Bitmiş Ürünler"]
            finished_rows = list(ws_finished.iter_rows(values_only=True))
            self.assertEqual(
                finished_rows,
                [
                    ("Cam 1", "Cam 2"),
                    ("4 MM FÜME", "4 MM SİYAH BOYALI CAM"),
                    ("4 MM DÜZCAM", "4 MM SİYAH BOYALI CAM"),
                    ("4 MM SİYAH BOYALI CAM", "4 MM SİYAH BOYALI CAM"),
                ],
            )

            ws_single = wb["Tek Camlar"]
            single_rows = list(ws_single.iter_rows(values_only=True))
            self.assertEqual(
                single_rows,
                [
                    ("Tek Cam", "Kalınlık (mm)", "GlassTR Cam Tipi"),
                    ("4 MM FÜME", "4", "Renkli Düzcam"),
                    ("4 MM SİYAH BOYALI CAM", "4", "Diğer"),
                    ("4 MM DÜZCAM", "4", "Düzcam"),
                ],
            )

            ws_combos = wb["Cam Kombinasyonları"]
            combo_rows = list(ws_combos.iter_rows(values_only=True))
            self.assertEqual(
                combo_rows,
                [
                    ("Ürün Yapısı", "Cam 1", "Cam 1 Temper", "Cam 2", "Cam 2 Temper", "Ürün Adı"),
                    (
                        "Isıcam İkili",
                        "4 MM FÜME",
                        "Hayır",
                        "4 MM SİYAH BOYALI CAM",
                        "Hayır",
                        "4 MM FÜME + 4 MM SİYAH BOYALI CAM",
                    ),
                    (
                        "Isıcam İkili",
                        "4 MM DÜZCAM",
                        "Hayır",
                        "4 MM SİYAH BOYALI CAM",
                        "Hayır",
                        "4 MM DÜZCAM + 4 MM SİYAH BOYALI CAM",
                    ),
                    (
                        "Isıcam İkili",
                        "4 MM SİYAH BOYALI CAM",
                        "Hayır",
                        "4 MM SİYAH BOYALI CAM",
                        "Hayır",
                        "4 MM SİYAH BOYALI CAM + 4 MM SİYAH BOYALI CAM",
                    ),
                ],
            )

    def test_formula_like_label_exported_as_plain_text(self) -> None:
        products = ["4 mm FÜME + 4 mm DC"]
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "formula_safe.xlsx"
            export_to_excel(products, out_path, label="=SUM(1,1)")
            wb = openpyxl.load_workbook(out_path, data_only=False)
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                for row in ws.iter_rows(min_row=2):
                    for cell in row:
                        self.assertNotEqual(cell.data_type, "f", f"Formula cell in {sheet_name}: {cell.value}")

    def test_mixed_labeled_and_unlabeled_inputs_deduplicated(self) -> None:
        products = [
            "POLEVA 4 mm FÜME + 4 mm DC",
            "4 mm FÜME + POLEVA 4 mm DC",
        ]
        _, single_df = build_sheets_data(products, label="POLEVA")
        combos_df = build_combinations_df(products, label="POLEVA")

        self.assertEqual(
            single_df["Tek Cam"].tolist(),
            ["POLEVA 4 MM FÜME", "POLEVA 4 MM DÜZCAM"],
        )
        self.assertEqual(len(combos_df), 1)
        self.assertEqual(combos_df.iloc[0]["Cam 1"], "POLEVA 4 MM FÜME")
        self.assertEqual(combos_df.iloc[0]["Cam 2"], "POLEVA 4 MM DÜZCAM")

    def test_numeric_label_matching_thickness_not_skipped(self) -> None:
        products = ["4 mm FÜME + 6 mm DC"]
        _, single_df = build_sheets_data(products, label="4")
        combos_df = build_combinations_df(products, label="4")

        self.assertEqual(
            single_df["Tek Cam"].tolist(),
            ["4 4 MM FÜME", "4 6 MM DÜZCAM"],
        )
        self.assertEqual(combos_df.iloc[0]["Cam 1"], "4 4 MM FÜME")
        self.assertEqual(combos_df.iloc[0]["Ürün Adı"], "4 4 MM FÜME + 6 MM DÜZCAM")
        # Zaten '4 ' ön ekli girdi tekrarlanmamalı
        _, single_idempotent = build_sheets_data(["4 4 mm FÜME + 6 mm DC"], label="4")
        self.assertEqual(single_idempotent["Tek Cam"].iloc[0], "4 4 MM FÜME")

    def test_glasstr_transfer_items_and_short_code_uniqueness(self) -> None:
        products = [
            "4 mm FÜME TEMPERLİ + 4 mm DC",
            "4 mm FÜME + 6 mm LOW-E",
        ]
        singles = build_single_glass_transfer_items(
            products,
            label="POLEVA",
            default_ebat="Jumbo (3210 × 6000 mm)",
        )
        self.assertEqual(len(singles), 3)
        self.assertEqual(singles[0].name, "POLEVA 4 MM FÜME")
        self.assertEqual(singles[0].glass_type, "Renkli Düzcam")
        self.assertEqual((singles[0].width_mm, singles[0].height_mm), EBAT_PRESETS["Jumbo (3210 × 6000 mm)"])
        self.assertEqual(len({item.short_code for item in singles}), 3)

        combos = build_combination_transfer_items(products, label="POLEVA")
        self.assertEqual(len(combos), 2)
        self.assertEqual(combos[0].structure, "Isıcam İkili")
        self.assertEqual(combos[0].layers, [("POLEVA 4 MM FÜME", True), ("POLEVA 4 MM DÜZCAM", False)])
        self.assertEqual(combos[0].product_title, "POLEVA 4 MM FÜME TEMPERLİ + 4 MM DÜZCAM")

        # Kısa kod çakışma koruması
        used: set[str] = set()
        c1 = generate_short_code("4 MM DÜZCAM", used)
        c2 = generate_short_code("4 MM DÜZCAM", used)
        self.assertNotEqual(c1, c2)


if __name__ == "__main__":
    unittest.main()
