import base64
import importlib
import io
import os
import tempfile
import unittest

import pymupdf
from docx import Document
from fastapi.testclient import TestClient


class TestVercelCompatibility(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls._prev_vercel = os.environ.get("VERCEL")
        cls._prev_data_dir = os.environ.get("MAHATITLE_DATA_DIR")
        cls._tmpdir = tempfile.TemporaryDirectory()
        os.environ["VERCEL"] = "1"
        os.environ["MAHATITLE_DATA_DIR"] = cls._tmpdir.name

        import core.app_paths as app_paths
        import core.browser_verifier as browser_verifier
        import core.autopilot as autopilot
        import app as app_mod

        importlib.reload(app_paths)
        importlib.reload(browser_verifier)
        importlib.reload(autopilot)
        importlib.reload(app_mod)
        cls.app_paths = app_paths
        cls.browser_verifier = browser_verifier
        cls.app_mod = app_mod
        cls.client = TestClient(app_mod.app)

    @classmethod
    def tearDownClass(cls):
        if cls._prev_vercel is None:
            os.environ.pop("VERCEL", None)
        else:
            os.environ["VERCEL"] = cls._prev_vercel
        if cls._prev_data_dir is None:
            os.environ.pop("MAHATITLE_DATA_DIR", None)
        else:
            os.environ["MAHATITLE_DATA_DIR"] = cls._prev_data_dir
        cls._tmpdir.cleanup()

    def test_01_serverless_paths_and_desktop_detection(self):
        self.assertTrue(self.app_paths.is_vercel_or_serverless())
        desk = self.browser_verifier.get_runtime_desktop_info()
        self.assertTrue(desk.get("isolated"))
        self.assertTrue(desk.get("serverless"))

        os.environ.pop("MAHATITLE_DATA_DIR", None)
        try:
            auto_dir = self.app_paths.get_data_dir()
            self.assertTrue(auto_dir.startswith(os.path.realpath(tempfile.gettempdir())) or "mahatitle_data" in auto_dir)
            self.assertTrue(os.path.isdir(os.path.join(auto_dir, "output")))
        finally:
            os.environ["MAHATITLE_DATA_DIR"] = self._tmpdir.name

    def test_02_health_home_assets_and_static_routes(self):
        r_health = self.client.get("/api/health")
        self.assertEqual(r_health.status_code, 200)
        h_json = r_health.json()
        self.assertTrue(h_json.get("ok"))
        self.assertTrue(h_json.get("desktop_isolated"))
        self.assertTrue(h_json.get("serverless"))

        r_home = self.client.get("/")
        self.assertEqual(r_home.status_code, 200)
        self.assertIn("MahaTitle AI", r_home.text)
        self.assertIn('"serverless": true', r_home.text.lower())

        r_ico = self.client.get("/assets/mahatitle.ico")
        self.assertEqual(r_ico.status_code, 200)
        self.assertGreater(len(r_ico.content), 100)

        r_igr = self.client.get("/api/igr-demo")
        self.assertEqual(r_igr.status_code, 200)
        self.assertGreater(r_igr.json().get("total_raw_entries", 0), 100)

        r_files = self.client.get("/api/project-files")
        self.assertEqual(r_files.status_code, 200)
        self.assertIn("customers", r_files.json())

    def test_03_demo_report_ondemand_download_and_load_case(self):
        r_dl = self.client.get("/download-report?filename=Title_Investigation_Report_Demo_Case.docx")
        self.assertEqual(r_dl.status_code, 200)
        doc = Document(io.BytesIO(r_dl.content))
        self.assertGreater(len(doc.tables) + len(doc.paragraphs), 3)

        r_missing = self.client.get("/download-report?filename=nonexistent_report_12345.docx")
        self.assertEqual(r_missing.status_code, 404)

        r_case = self.client.post(
            "/api/load-case",
            json={"case_key": "demo_secondary", "report_format": "sbi", "live_api": False},
        )
        self.assertEqual(r_case.status_code, 200)
        c_json = r_case.json()
        self.assertTrue(c_json.get("success"))
        self.assertTrue(c_json.get("serverless"))
        self.assertTrue(c_json.get("report_docx_b64"))
        b64_doc = Document(io.BytesIO(base64.b64decode(c_json["report_docx_b64"])))
        self.assertGreater(len(b64_doc.paragraphs), 0)

    def test_04_upload_digital_pdf_and_autopilot_serverless(self):
        pdf_doc = pymupdf.open()
        pg = pdf_doc.new_page()
        pg.insert_text(
            (50, 60),
            (
                "AGREEMENT FOR SALE\n"
                "Executed on 15/03/2025\n"
                "Document No. PNL3-1234-2025 at Sub-Registrar Panvel-3\n"
                "BETWEEN M/s. SKYLINE BUILDERS LLP (PAN AABFS1234E) hereinafter called THE PROMOTER\n"
                "AND Mr. Rohan Deshmukh (PAN ABCPD1234E) hereinafter called THE PURCHASER\n"
                "Flat No. 402, 4th Floor, B-Wing, Skyline Residency,\n"
                "Plot No. 18, Sector 12, New Panvel, Taluka Panvel, District Raigad.\n"
                "Carpet Area: 65.50 Sq. Mtrs.\n"
                "Total Consideration Rs. 75,00,000/- Stamp Duty Paid Rs. 3,75,000/- Reg Fee Rs. 30,000/-\n"
                "GRN: MH001234567202425E STATE BANK OF INDIA\n"
            ),
        )
        pdf_bytes = pdf_doc.tobytes()
        pdf_doc.close()

        r_bad = self.client.post(
            "/api/upload-start",
            files={"file": ("notes.txt", b"not a pdf", "text/plain")},
            data={"report_format": "sbi"},
        )
        self.assertEqual(r_bad.status_code, 400)

        r_up = self.client.post(
            "/api/upload-start",
            files={"file": ("test_deed.pdf", pdf_bytes, "application/pdf")},
            data={"report_format": "sbi"},
        )
        self.assertEqual(r_up.status_code, 200)
        up_json = r_up.json()
        self.assertTrue(up_json.get("success"))
        self.assertTrue(up_json.get("done"))
        res = up_json.get("result") or {}
        self.assertTrue(res.get("report_docx_b64"))
        self.assertIn("PNL3-1234-2025", res.get("parsed", {}).get("doc_no", ""))

        r_ap = self.client.post(
            "/api/autopilot-start",
            json={"case_key": "demo_primary", "report_format": "sbi", "portal_mode": "essential"},
        )
        self.assertEqual(r_ap.status_code, 200)
        ap_json = r_ap.json()
        self.assertTrue(ap_json.get("success"))
        self.assertTrue(ap_json.get("done"))
        self.assertEqual((ap_json.get("snapshot") or {}).get("stage"), "preview_guided")
        self.assertTrue((ap_json.get("case_payload") or {}).get("report_docx_b64"))

    def test_05_scanned_pdf_reports_ocr_limitation_and_security_guards(self):
        # Blank image-only page PDF (no text layer)
        img_pdf = pymupdf.open()
        pg = img_pdf.new_page()
        pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 200, 200), False)
        pix.set_rect(pix.irect, (255, 255, 255))
        pg.insert_image(pymupdf.Rect(10, 10, 210, 210), pixmap=pix)
        scan_bytes = img_pdf.tobytes()
        img_pdf.close()

        r_scan = self.client.post(
            "/api/upload-start",
            files={"file": ("scanned_only.pdf", scan_bytes, "application/pdf")},
            data={"report_format": "sbi"},
        )
        self.assertEqual(r_scan.status_code, 200)
        findings = ((r_scan.json().get("result") or {}).get("audit_findings") or [])
        if not self.app_mod.os.path.exists("/opt/homebrew/bin/tesseract") and not self.app_mod.os.path.exists("/usr/bin/tesseract"):
            self.assertTrue(any("Local OCR Unavailable" in f.get("title", "") for f in findings))

        # Security: traversal and secret masking
        r_trav1 = self.client.get("/api/download-project-file?rel=../../etc/passwd")
        self.assertEqual(r_trav1.status_code, 404)
        r_trav2 = self.client.get("/api/download-case-file?rel=../../app.py")
        self.assertEqual(r_trav2.status_code, 404)
        r_set = self.client.get("/api/settings")
        self.assertEqual(r_set.status_code, 200)
        self.assertNotIn("sk-", r_set.text)


if __name__ == "__main__":
    unittest.main()
