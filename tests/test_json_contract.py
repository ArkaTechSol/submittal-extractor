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

    def test_repeated_section_headers_keep_later_submittals_and_stop_at_next_section(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "repeated-headers.pdf"
            with fitz.open() as document:
                for text in (
                    "SECTION 03300\nCAST-IN-PLACE CONCRETE\nPART 1 - GENERAL\n1.01 SUMMARY\nA. Concrete work.",
                    "SECTION 03300\n1.04 SUBMITTALS\nA. Submit proposed mix designs.",
                    "SECTION 03300\nB. Submit mill test certificates.\nEND OF SECTION 03300",
                    "SECTION 05500\nMISCELLANEOUS METALS\n1.01 SUBMITTALS\nA. Submit metal shop drawings.",
                ):
                    document.new_page().insert_text((72, 72), text)
                document.save(pdf_path)
            result = SubmittalExtractor(str(pdf_path)).extract(include_workbooks=True)

        sections = {section["section_code"]: section for section in result["structured_sections"]}
        concrete = " ".join(item["text"] for item in sections["03300"]["requirements"])
        self.assertIn("proposed mix designs", concrete)
        self.assertIn("mill test certificates", concrete)
        self.assertNotIn("metal shop drawings", concrete)
        self.assertIn("03300", result["sections"].sheetnames)
        self.assertIn("05500", result["sections"].sheetnames)

    def test_submission_directives_outside_named_submittal_heading_keep_context_and_details(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "fire-protection.pdf"
            with fitz.open() as document:
                document.new_page().insert_text(
                    (72, 72),
                    "SECTION 211314 - FIRE PROTECTION\nPART 1 - GENERAL\n"
                    "1.2 DESCRIPTION\nA. Install piping properly.\n"
                    "B. Submit catalog data on the following:\n1. Valves.\n2. Backflow preventers.\n"
                    "C. Clean work area.\n1.3 QUALITY ASSURANCE\n"
                    "A. Contractor qualification statement shall be submitted with shop drawings.",
                )
                document.save(pdf_path)
            result = SubmittalExtractor(str(pdf_path)).extract(include_workbooks=True)

        section = result["structured_sections"][0]
        text = " ".join(item["text"] for item in section["requirements"])
        self.assertEqual("211314", section["section_code"])
        self.assertIn("1.2 DESCRIPTION", text)
        self.assertIn("Submit catalog data", text)
        self.assertIn("Backflow preventers", text)
        self.assertIn("qualification statement", text)
        self.assertNotIn("Clean work area", text)
        self.assertNotIn("Install piping properly", text)
        self.assertIn("21 13 14", result["sections"].sheetnames)

    def test_toc_base_code_and_split_legacy_header_match_actual_spec_sections(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "toc-aliases.pdf"
            with fitz.open() as document:
                for text in (
                    "TABLE OF CONTENTS\n02574 Sanitary Sewer Structure Liner\n102113 Toilet Compartments\n"
                    "This specification manual lists the sections and their descriptions above.",
                    "SECTION 0257 4\nSANITARY SEWER STRUCTURE LINER\nPART 1 - GENERAL\n"
                    "1.04 SUBMITTALS\nA. Submit liner data.\nEND OF SECTION 02574",
                    "SECTION 102113.16 - PLASTIC-LAMINATE-CLAD TOILET COMPARTMENTS\n"
                    "PART 1 - GENERAL\n1.04 SUBMITTALS\nA. Submit product data.\nEND OF SECTION 102113",
                ):
                    document.new_page().insert_text((72, 72), text)
                document.save(pdf_path)
            result = SubmittalExtractor(str(pdf_path)).extract(include_workbooks=False)

        sections = {section["section_code"]: section for section in result["structured_sections"]}
        self.assertEqual({"02574", "102113.16"}, set(sections))
        self.assertEqual("02574", result["pages"][1]["section_code"])
        self.assertEqual("102113.16", result["pages"][2]["section_code"])
        self.assertIn("liner data", " ".join(r["text"] for r in sections["02574"]["requirements"]))
        self.assertIn("product data", " ".join(r["text"] for r in sections["102113.16"]["requirements"]))

    def test_wrapped_part_reference_does_not_end_existing_submittal_block(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "wrapped-reference.pdf"
            with fitz.open() as document:
                document.new_page().insert_text(
                    (72, 72),
                    "SECTION 087100\nDOOR HARDWARE\nPART 1 - GENERAL\n1.5 SUBMITTALS\n"
                    "A. Submit hardware data for maintenance specified in\nPart 3.\n"
                    "B. Submittal Sequence and Coordination: See the General Conditions.\n"
                    "PART 2 - PRODUCTS\n2.1 MATERIALS\nA. Install approved hardware.",
                )
                document.save(pdf_path)
            result = SubmittalExtractor(str(pdf_path)).extract(include_workbooks=False)
        requirements = " ".join(item["text"] for item in result["structured_sections"][0]["requirements"])
        self.assertIn("Submittal Sequence and Coordination", requirements)
        self.assertNotIn("Install approved hardware", requirements)

    def test_split_section_header_and_attached_forms_remain_readable(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "attached-form.pdf"
            with fitz.open() as document:
                document.new_page().insert_text(
                    (72, 72),
                    "SECTION\n01 33 00\nSUBMITTAL PROCEDURES\nPART 1 - GENERAL\n"
                    "1.1 SUBMITTALS\nA. Submit product data.\nEND OF SECTION\n"
                    "Attachment: Substitution Request Form\nFORM 013301\nA. Attach comparison chart.",
                )
                document.new_page().insert_text((72, 72), "SECTION 03 30 00\nCONCRETE\n1.1 SUBMITTALS\nA. Submit mix designs.")
                document.save(pdf_path)
            result = SubmittalExtractor(str(pdf_path)).extract(include_workbooks=False)
        sections = {section["section_code"]: section for section in result["structured_sections"]}
        requirements = " ".join(item["text"] for item in sections["013300"]["requirements"])
        self.assertIn("Submit product data", requirements)
        self.assertIn("Attach comparison chart", requirements)
        self.assertNotIn("Submit mix designs", requirements)
        self.assertEqual("013300", result["pages"][0]["section_code"])

    def test_provide_ordinary_work_per_contract_documents_is_not_a_submission(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "non-submittal.pdf"
            with fitz.open() as document:
                document.new_page().insert_text(
                    (72, 72),
                    "SECTION 012000\nMEASUREMENT AND PAYMENT\nPART 1 - GENERAL\n"
                    "1.3 ADMINISTRATIVE REQUIREMENTS\nA. Provide a completely functional system in accordance with the Contract Documents.",
                )
                document.new_page().insert_text(
                    (72, 72),
                    "SECTION 16010\nELECTRICAL REQUIREMENTS\nPART 1 - GENERAL\n"
                    "1.3 QUALITY ASSURANCE\nA. Furnish written certification from the manufacturer.",
                )
                document.save(pdf_path)
            result = SubmittalExtractor(str(pdf_path)).extract(include_workbooks=False)
        self.assertEqual(["16010"], [section["section_code"] for section in result["structured_sections"]])
        self.assertIn("written certification", " ".join(r["text"] for r in result["structured_sections"][0]["requirements"]))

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

    def test_workspace_workbooks_endpoint_returns_both_workbooks(self):
        import zipfile
        import openpyxl
        with patch.dict(os.environ, {"EXTRACTOR_API_KEY": "test-secret"}):
            response = TestClient(app).post(
                "/v1/extract-submittal-workbooks",
                files={"file": ("sample.pdf", self._pdf_bytes(), "application/pdf")},
                headers={"X-API-Key": "test-secret"},
            )
        self.assertEqual(200, response.status_code)
        with zipfile.ZipFile(io.BytesIO(response.content)) as archive:
            self.assertEqual({"sections.xlsx", "log.xlsx"}, set(archive.namelist()))
            sections = openpyxl.load_workbook(io.BytesIO(archive.read("sections.xlsx")))
            log = openpyxl.load_workbook(io.BytesIO(archive.read("log.xlsx")))
            self.assertIn("01 33 00", sections.sheetnames)
            self.assertIn("Submittal Resp", log.sheetnames)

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
