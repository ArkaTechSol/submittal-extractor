import io
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pymupdf as fitz
from fastapi.testclient import TestClient

from app import app
from extractor import SubmittalExtractor


class StructuredExtractionTests(unittest.TestCase):
    def test_extract_returns_sections_requirements_and_page_text(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "sample.pdf"
            document = fitz.open()
            first_page = document.new_page()
            first_page.insert_text(
                (72, 72),
                "SECTION 01 33 00\nSUBMITTAL PROCEDURES\nPART 1 - GENERAL\n"
                "1.01 SUBMITTALS\nA. Product Data\n1. Submit product information.",
            )
            second_page = document.new_page()
            second_page.insert_text(
                (72, 72),
                "SECTION 03 30 00\nCAST-IN-PLACE CONCRETE\nPART 1 - GENERAL\n"
                "1.04 SUBMITTALS\nA. Mix Designs\n1. Submit concrete mix designs.",
            )
            document.save(pdf_path)
            document.close()

            result = SubmittalExtractor(str(pdf_path)).extract(include_workbooks=False)

        sections = {section["section_code"]: section for section in result["structured_sections"]}
        self.assertEqual(2, result["page_count"])
        self.assertEqual({"013300", "033000"}, set(sections))
        self.assertEqual(1, sections["013300"]["start_page"])
        self.assertEqual(2, sections["033000"]["start_page"])
        self.assertTrue(sections["013300"]["requirements"])
        self.assertIn("Product Data", " ".join(item["text"] for item in sections["013300"]["requirements"]))
        self.assertEqual("013300", result["pages"][0]["section_code"])
        self.assertEqual("033000", result["pages"][1]["section_code"])
        self.assertIn("CAST-IN-PLACE CONCRETE", result["pages"][1]["text"])

    def test_extract_preserves_extended_csi_section_codes(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "extended-sections.pdf"
            document = fitz.open()
            first_page = document.new_page()
            first_page.insert_text(
                (72, 72),
                "SECTION 07 42 13.13\nFORMED METAL WALL PANELS\n"
                "PART 1 - GENERAL\n1.01 SUBMITTALS\nA. Product Data",
            )
            second_page = document.new_page()
            second_page.insert_text(
                (72, 72),
                "SECTION 07 42 13.23\nCOMPOSITE MATERIAL WALL PANELS\n"
                "PART 1 - GENERAL\n1.01 SUBMITTALS\nA. Samples",
            )
            document.save(pdf_path)
            document.close()

            result = SubmittalExtractor(str(pdf_path)).extract(include_workbooks=False)

        sections = {section["section_code"]: section for section in result["structured_sections"]}
        self.assertEqual({"074213.13", "074213.23"}, set(sections))
        self.assertEqual("074213.13", result["pages"][0]["section_code"])
        self.assertEqual("074213.23", result["pages"][1]["section_code"])


class JsonEndpointTests(unittest.TestCase):
    @staticmethod
    def _pdf_bytes() -> bytes:
        document = fitz.open()
        page = document.new_page()
        page.insert_text(
            (72, 72),
            "SECTION 01 33 00\nSUBMITTAL PROCEDURES\nPART 1 - GENERAL\n"
            "1.01 SUBMITTALS\nA. Product Data",
        )
        contents = document.tobytes()
        document.close()
        return contents

    def test_json_endpoint_requires_configured_api_key(self):
        with patch.dict(os.environ, {"EXTRACTOR_API_KEY": "test-secret"}):
            response = TestClient(app).post(
                "/v1/extract-submittals-json",
                files={"file": ("sample.pdf", io.BytesIO(self._pdf_bytes()), "application/pdf")},
            )

        self.assertEqual(401, response.status_code)

    def test_json_endpoint_returns_database_ready_contract(self):
        with patch.dict(os.environ, {"EXTRACTOR_API_KEY": "test-secret"}):
            response = TestClient(app).post(
                "/v1/extract-submittals-json",
                files={"file": ("sample.pdf", io.BytesIO(self._pdf_bytes()), "application/pdf")},
                headers={"X-API-Key": "test-secret"},
            )

        self.assertEqual(200, response.status_code)
        payload = response.json()
        self.assertEqual(1, payload["page_count"])
        self.assertEqual(1, payload["section_count"])
        self.assertEqual("013300", payload["sections"][0]["section_code"])
        self.assertEqual("013300", payload["pages"][0]["section_code"])

    def test_json_endpoint_rejects_non_pdf_content(self):
        with patch.dict(os.environ, {"EXTRACTOR_API_KEY": "test-secret"}):
            response = TestClient(app).post(
                "/v1/extract-submittals-json",
                files={"file": ("sample.pdf", io.BytesIO(b"not a pdf"), "application/pdf")},
                headers={"X-API-Key": "test-secret"},
            )

        self.assertEqual(400, response.status_code)


if __name__ == "__main__":
    unittest.main()
