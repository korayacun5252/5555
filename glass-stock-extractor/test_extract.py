import base64
import io
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

import pandas as pd
from openpyxl import load_workbook
from PIL import Image

import extract

SAMPLE_ROWS = [
    "4 mm FÜME + 4 mm SİYAH BOYALI CAM",
    "4 mm DC + 4 mm SİYAH BOYALI CAM",
    "4 mm SİYAH BOYALI CAM + 4 mm SİYAH BOYALI CAM",
]


class TestGlassStockExtractor(unittest.TestCase):
    def test_normalize_glass_component(self) -> None:
        self.assertEqual(
            extract.normalize_glass_component("  4 mm   dc  "),
            "4 MM DÜZCAM",
        )
        self.assertEqual(
            extract.normalize_glass_component("4mm siyah boyalı cam"),
            "4 MM SİYAH BOYALI CAM",
        )
        self.assertEqual(
            extract.normalize_glass_component("4 mm FÜME"),
            "4 MM FÜME",
        )
        self.assertEqual(
            extract.normalize_glass_component("6 mm d.c. tmp"),
            "6 MM DÜZCAM TEMPERLİ",
        )

    def test_split_and_deduplicate_sample_rows(self) -> None:
        finished_df, unique_df = extract.process_products(SAMPLE_ROWS)

        self.assertEqual(list(finished_df.columns), ["Cam 1", "Cam 2", "Tam Ad"])
        self.assertEqual(len(finished_df), 3)

        self.assertEqual(
            finished_df[["Cam 1", "Cam 2"]].to_dict(orient="records"),
            [
                {"Cam 1": "4 MM FÜME", "Cam 2": "4 MM SİYAH BOYALI CAM"},
                {"Cam 1": "4 MM DÜZCAM", "Cam 2": "4 MM SİYAH BOYALI CAM"},
                {"Cam 1": "4 MM SİYAH BOYALI CAM", "Cam 2": "4 MM SİYAH BOYALI CAM"},
            ],
        )

        self.assertEqual(
            unique_df["Cam Adı"].tolist(),
            [
                "4 MM FÜME",
                "4 MM SİYAH BOYALI CAM",
                "4 MM DÜZCAM",
            ],
        )

    def test_parse_llm_json_response(self) -> None:
        raw_plain = '["4 mm FÜME + 4 mm SİYAH BOYALI CAM", "4 mm DC + 4 mm SİYAH BOYALI CAM"]'
        self.assertEqual(len(extract.parse_llm_json_response(raw_plain)), 2)

        raw_fenced = '```json\n["4 mm DC + 4 mm FÜME"]\n```'
        self.assertEqual(
            extract.parse_llm_json_response(raw_fenced),
            ["4 mm DC + 4 mm FÜME"],
        )

        raw_wrapped = '{"rows": ["4 mm FÜME + 4 mm DC"]}'
        self.assertEqual(
            extract.parse_llm_json_response(raw_wrapped),
            ["4 mm FÜME + 4 mm DC"],
        )

        with self.assertRaises(ValueError):
            extract.parse_llm_json_response('[null, "4 mm FÜME"]')

        with self.assertRaises(ValueError):
            extract.parse_llm_json_response('[{"name": "4 mm FÜME"}]')

    def test_export_to_excel_and_cli_with_mocked_api(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "cikti.xlsx"
            img1 = Path(tmpdir) / "foto1.png"
            img2 = Path(tmpdir) / "foto2.png"
            img1.write_bytes(b"fake-image-1")
            img2.write_bytes(b"fake-image-2")

            side_effects = [
                SAMPLE_ROWS[:2],
                SAMPLE_ROWS[2:],
            ]
            with (
                patch.dict(os.environ, {"OPENAI_API_KEY": "test-key"}, clear=False),
                patch.object(extract, "extract_with_openai", side_effect=side_effects) as mock_api,
            ):
                exit_code = extract.main([str(img1), str(img2), "-o", str(out_path)])

            self.assertEqual(exit_code, 0)
            self.assertEqual(mock_api.call_count, 2)
            self.assertTrue(out_path.is_file())

            wb = load_workbook(out_path)
            self.assertEqual(wb.sheetnames, ["Bitmiş Ürünler", "Tek Camlar"])

            finished_sheet = pd.read_excel(out_path, sheet_name="Bitmiş Ürünler")
            unique_sheet = pd.read_excel(out_path, sheet_name="Tek Camlar")

            self.assertEqual(list(finished_sheet.columns), ["Cam 1", "Cam 2", "Tam Ad"])
            self.assertEqual(len(finished_sheet), 3)
            self.assertEqual(finished_sheet.loc[1, "Cam 1"], "4 MM DÜZCAM")
            self.assertEqual(
                unique_sheet["Cam Adı"].tolist(),
                [
                    "4 MM FÜME",
                    "4 MM SİYAH BOYALI CAM",
                    "4 MM DÜZCAM",
                ],
            )

    def test_no_full_name_option(self) -> None:
        finished_df, _ = extract.process_products(SAMPLE_ROWS, include_full_name=False)
        self.assertEqual(list(finished_df.columns), ["Cam 1", "Cam 2"])

    def test_encode_image_applies_exif_orientation(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            img_path = Path(tmpdir) / "rotated.jpg"
            img = Image.new("RGB", (40, 20), color="white")
            exif = img.getexif()
            exif[274] = 6  # Rotate 90 degrees CW -> dimensions become 20x40
            img.save(img_path, format="JPEG", exif=exif)

            b64, media_type = extract.encode_image(img_path)
            self.assertEqual(media_type, "image/jpeg")
            with Image.open(io.BytesIO(base64.b64decode(b64))) as decoded:
                self.assertEqual(decoded.size, (20, 40))

    def test_empty_model_response_raises_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            img_path = Path(tmpdir) / "screen.png"
            Image.new("RGB", (10, 10), color="white").save(img_path, format="PNG")

            fake_response = MagicMock()
            fake_response.choices = [MagicMock(message=MagicMock(content=None))]
            fake_client = MagicMock()
            fake_client.chat.completions.create.return_value = fake_response

            with (
                patch.dict(os.environ, {"OPENAI_API_KEY": "test-key"}, clear=False),
                patch("openai.OpenAI", return_value=fake_client),
            ):
                with self.assertRaises(RuntimeError):
                    extract.extract_with_openai(img_path)

            fake_anthropic_resp = MagicMock(content=[])
            fake_anthropic_client = MagicMock()
            fake_anthropic_client.messages.create.return_value = fake_anthropic_resp

            with (
                patch.dict(os.environ, {"ANTHROPIC_API_KEY": "test-key"}, clear=False),
                patch("anthropic.Anthropic", return_value=fake_anthropic_client),
            ):
                with self.assertRaises(RuntimeError):
                    extract.extract_with_anthropic(img_path)

    def test_output_cannot_overwrite_input_image(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            img_path = Path(tmpdir) / "foto1.png"
            original_bytes = b"original-screenshot-bytes"
            img_path.write_bytes(original_bytes)

            with self.assertRaises(ValueError):
                extract.main([str(img_path), "-o", str(img_path)])

            self.assertEqual(img_path.read_bytes(), original_bytes)

    def test_export_preserves_text_without_formula_execution(self) -> None:
        finished_df, unique_df = extract.process_products(
            ["=1+1 + -4 mm FÜME", "@4 mm DC + 4 mm FÜME"]
        )
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "safe.xlsx"
            extract.export_to_excel(finished_df, unique_df, out_path)

            wb = load_workbook(out_path, data_only=False)
            for sheet_name in ("Bitmiş Ürünler", "Tek Camlar"):
                ws = wb[sheet_name]
                for row in ws.iter_rows(min_row=2):
                    for cell in row:
                        if cell.value is not None:
                            self.assertIn(cell.data_type, ("s", "inlineStr"))
                            self.assertTrue(cell.quotePrefix)
            self.assertEqual(wb["Bitmiş Ürünler"]["A2"].value, "=1")
            self.assertEqual(wb["Bitmiş Ürünler"]["C2"].value, "-4 MM FÜME")
            self.assertEqual(wb["Bitmiş Ürünler"]["A3"].value, "@4 MM DÜZCAM")
            self.assertEqual(wb["Tek Camlar"]["A2"].value, "=1")

    def test_failed_export_does_not_write_partial_file(self) -> None:
        finished_df, unique_df = extract.process_products(["=1+1 + \x00BAD"])
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "partial.xlsx"
            with self.assertRaises(Exception):
                extract.export_to_excel(finished_df, unique_df, out_path)
            self.assertFalse(out_path.exists())


if __name__ == "__main__":
    unittest.main()
