import asyncio
import json
import os
import tempfile
import unittest
from unittest.mock import MagicMock, patch

import pymupdf
from starlette.requests import Request


def _make_mock_request(body_dict=None):
    raw = json.dumps(body_dict or {}).encode("utf-8")
    sent = False

    async def receive():
        nonlocal sent
        if not sent:
            sent = True
            return {"type": "http.request", "body": raw, "more_body": False}
        return {"type": "http.request", "body": b"", "more_body": False}

    scope = {
        "type": "http",
        "method": "POST",
        "path": "/",
        "headers": [(b"content-type", b"application/json")],
    }
    return Request(scope, receive)


class TestIGRVisibleOCRIntegration(unittest.TestCase):
    def test_01_reuse_igr_visible_module_and_parameter_mapping(self):
        from core.igr_visible_bridge import load_igr_visible_module, map_search_params_to_igr_fields

        igr_vis = load_igr_visible_module()
        self.assertIn("Raigad", igr_vis._DISTRICT_HINTS)
        self.assertEqual(igr_vis._DISTRICT_HINTS["Raigad"], "रायगड")
        self.assertTrue(callable(igr_vis._find_form_frame))
        self.assertTrue(callable(igr_vis._pick_option_and_select))
        self.assertTrue(callable(igr_vis._extract_grid))
        self.assertTrue(callable(igr_vis._write_logs))

        base_params = {
            "doc_key": "PVL5-422-2015",
            "district": "Raigad",
            "taluka": "Panvel",
            "node": "Kharghar",
            "doc_no": "PVL5-422-2015",
            "reg_date": "19/01/2015",
            "plot_no": "Plot No. 21",
            "flat_no": "1004",
            "sector_no": "07",
            "party_name": "Mr. Jitendra Shukla",
            "society_name": "SIMRAN CO.OPERATIVE HOUSING SOCIETY LTD",
        }
        mapped = map_search_params_to_igr_fields(base_params)
        self.assertEqual(mapped["district"], "Raigad")
        self.assertEqual(mapped["district_mr"], "रायगड")
        self.assertEqual(mapped["year"], "2015")
        self.assertEqual(mapped["doc_serial"], "422")
        self.assertEqual(mapped["plot_no"], "21")
        self.assertIn("Joint S.R.Panvel 5", mapped["sro_candidates"])

        # Explicit Year Selection UI override
        overridden = map_search_params_to_igr_fields({**base_params, "search_year": "2024"})
        self.assertEqual(overridden["year"], "2024")

    def test_02_pdf_extraction_mapping_and_report_pipeline(self):
        import app as app_mod

        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = os.path.join(tmpdir, "sample_agreement.pdf")
            doc = pymupdf.open()
            pg = doc.new_page()
            pg.insert_text(
                (50, 60),
                (
                    "SALE DEED\n"
                    "Executed on 19/01/2015\n"
                    "Document No. PVL5-422-2015 at Joint Sub-Registrar Panvel-5\n"
                    "BETWEEN Mrs. Kalyani J. Shukla (PAN BHMPS0381Q) hereinafter called THE VENDOR\n"
                    "AND Mr. Jitendra Shukla (PAN BXSPS2434Q) hereinafter called THE PURCHASER\n"
                    "Flat No. 1004, 10th Floor, A-Wing, Simran Co-Operative Housing Society Ltd.,\n"
                    "Plot No. 21, Sector 07, Kharghar, Taluka Panvel, District Raigad.\n"
                    "Total Consideration Rs. 53,20,000/- Stamp Duty Paid Rs. 2,66,000/- Reg Fee Rs. 30,000/-\n"
                    "GRN: MH005255947201415R IDBI BANK\n"
                ),
            )
            doc.save(pdf_path)
            doc.close()

            data, meta, out_filename, doc_key, rera_no, rera_id = app_mod._build_case_payload(
                case_key="upload",
                pdf_path=pdf_path,
                report_format="sbi",
                live_api=False,
                allow_external_pdf=True,
                run_ai_qa=False,
            )
            payload = app_mod._case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id)
            sp = payload["search_params"]
            self.assertEqual(sp["doc_no"], "PVL5-422-2015")
            self.assertEqual(sp["district"], "Raigad")
            self.assertEqual(sp["plot_no"], "21")
            self.assertEqual(sp["flat_no"], "1004")
            self.assertTrue(os.path.isfile(os.path.join(app_mod.OUTPUT_DIR, out_filename)))

    def test_03_visible_portal_content_ocr_and_captcha_guard(self):
        from core.igr_visible_bridge import read_visible_portal_content_with_ocr

        with tempfile.TemporaryDirectory() as tmpdir:
            # Render a synthetic non-CAPTCHA Index-II screenshot
            shot_path = os.path.join(tmpdir, "IGR_Index2_422.png")
            d = pymupdf.open()
            pg = d.new_page(width=720, height=320)
            pg.insert_text(
                (30, 50),
                (
                    "Index II Report\n"
                    "Nature of Document: Sale Deed\n"
                    "Document No: PVL5-422-2015\n"
                    "Date of Registration: 19/01/2015\n"
                    "Consideration: Rs. 5320000\n"
                    "Stamp Duty: Rs. 266000\n"
                ),
                fontsize=18,
            )
            pg.get_pixmap(dpi=150).save(shot_path)
            d.close()

            res = read_visible_portal_content_with_ocr(raw_text="", screenshot_path=shot_path)
            self.assertIn(res["ocr_engine"], ("local_ocr", "easyocr"))
            self.assertGreater(res["ocr_chars"], 20)
            self.assertEqual(res["parsed_index2"].get("doc_no"), "PVL5-422-2015")

            # Strict CAPTCHA guard: refuse OCR if path references captcha
            cap_path = os.path.join(tmpdir, "captcha_attempt1.png")
            with open(shot_path, "rb") as sf, open(cap_path, "wb") as cf:
                cf.write(sf.read())
            blocked = read_visible_portal_content_with_ocr(raw_text="", screenshot_path=cap_path, force_ocr=True)
            self.assertEqual(blocked["ocr_chars"], 0)
            self.assertEqual(blocked["ocr_engine"], "dom_text")

    def test_04_smart_filter_deduplication_and_crosscheck(self):
        from core.igr_portal_workflow import cross_check_igr_results
        from core.igr_visible_bridge import filter_and_deduplicate_igr_results

        params = {
            "doc_no": "PVL5-422-2015",
            "flat_no": "1004",
            "plot_no": "21",
            "sector_no": "07",
            "society_name": "Simran Co-Operative Housing Society Ltd",
            "party_name": "Mr. Jitendra Shukla",
            "vendors": "Mrs. Kalyani J. Shukla",
            "consideration_amount": 5320000.0,
        }
        raw_rows = [
            {
                "year": 2015,
                "doc_no": "PVL5-422-2015",
                "doc_type": "Sale Deed",
                "reg_date": "19/01/2015",
                "sro": "Joint S.R.Panvel 5",
                "parties": ["Kalyani J Shukla", "Jitendra Shukla"],
                "property_description": "Flat No. 1004, Simran CHS, Plot 21, Sector 07, Kharghar",
            },
            # Exact duplicate row from pagination/re-scrape
            {
                "year": 2015,
                "doc_no": "PVL5-422-2015",
                "doc_type": "Sale Deed",
                "reg_date": "19/01/2015",
                "sro": "Joint S.R.Panvel 5",
                "parties": ["Kalyani J Shukla", "Jitendra Shukla"],
                "property_description": "Flat No. 1004, Simran CHS, Plot 21, Sector 07, Kharghar",
            },
            # Unrelated flat noise
            {
                "year": 2021,
                "doc_no": "PVL5-900-2021",
                "doc_type": "Agreement for Sale",
                "reg_date": "10/03/2021",
                "sro": "Joint S.R.Panvel 5",
                "parties": ["Other Seller", "Other Buyer"],
                "property_description": "Flat No. 302, Simran CHS, Plot 21, Sector 07, Kharghar",
            },
            # NOI alert on same flat
            {
                "year": 2016,
                "doc_no": "PVL5-777-2016",
                "doc_type": "Notice of Intimation (NOI)",
                "reg_date": "05/05/2016",
                "sro": "Joint S.R.Panvel 5",
                "parties": ["Jitendra Shukla", "State Bank of India"],
                "property_description": "Flat No. 1004, Simran CHS, Plot 21, Sector 07, Kharghar",
            },
        ]

        dedup = filter_and_deduplicate_igr_results(params, raw_rows)
        self.assertEqual(dedup["raw_row_count"], 4)
        self.assertEqual(dedup["unique_count"], 3)
        self.assertEqual(dedup["duplicates_removed"], 1)
        self.assertEqual(dedup["relevant_count"], 2)
        self.assertEqual(dedup["noise_filtered_out_count"], 1)

        extracted = {
            "status": "rows_found",
            "rows": raw_rows,
            "index2_records": [
                {"doc_no": "PVL5-422-2015", "doc_type": "Sale Deed", "consideration": 5320000.0, "stamp_duty": 266000.0, "buyer": "Jitendra Shukla"}
            ],
        }
        comp = cross_check_igr_results(params, extracted)
        self.assertEqual(comp["verdict"], "DISCREPANCY")  # NOI flagged
        self.assertTrue(comp["doc_matched"])
        self.assertTrue(comp["party_matched"])
        self.assertEqual(comp["smart_filter"]["duplicates_removed"], 1)

    def test_05_playwright_visible_bridge_prefill_and_grid_extraction_no_captcha(self):
        from playwright.sync_api import sync_playwright
        from core.igr_visible_bridge import load_igr_visible_module, prefill_doc_mode_with_visible_ocr

        igr_vis = load_igr_visible_module()
        mock_html = """<!doctype html><html><body>
        <form id="form1">
          <div id="UpMain">
            <a id="tabDoc" href="#">Document Number / दस्त निहाय</a>
            <label><input type="radio" name="rType" value="Regular" /> Regular</label>
            <div class="row"><label for="ddldistrictfordoc">District / जिल्हा</label>
            <select id="ddldistrictfordoc" name="ddldistrictfordoc">
              <option value="">---Select---</option>
              <option value="2">रायगड</option>
              <option value="1">ठाणे</option>
            </select></div>
            <div class="row"><label for="ddlSROName">SRO / दुय्यम निबंधक</label>
            <select id="ddlSROName" name="ddlSROName">
              <option value="">---Select---</option>
              <option value="4">Joint S.R.Panvel 4</option>
              <option value="5">Joint S.R.Panvel 5</option>
            </select></div>
            <div class="row"><label for="ddlYearForDoc">Year / वर्ष</label>
            <select id="ddlYearForDoc" name="ddlYearForDoc">
              <option value="">---Select---</option>
              <option value="2015">2015</option>
              <option value="2024">2024</option>
            </select></div>
            <div class="row"><label for="txtDocumentNo">Doc.No / दस्त क्रमांक</label>
            <input id="txtDocumentNo" name="txtDocumentNo" type="text" value="" /></div>
            <input id="txtImg1" name="txtImg1" type="text" value="" />
          </div>
          <div id="upRegistrationGrid">
            <table id="RegistrationGrid">
              <tr><th>DocNo</th><th>DName</th><th>RDate</th><th>SRO</th><th>Seller</th><th>Purchaser</th><th>Property</th><th>Status</th><th>IndexII</th></tr>
              <tr><td>422</td><td>Sale Deed</td><td>19/01/2015</td><td>Joint S.R.Panvel 5</td><td>Kalyani Shukla</td><td>Jitendra Shukla</td><td>Flat 1004 Plot 21</td><td>4</td><td><a onclick="__doPostBack('RegistrationGrid','indexII$0')">IndexII</a></td></tr>
            </table>
          </div>
        </form></body></html>"""

        with tempfile.TemporaryDirectory() as tmpdir:
            html_file = os.path.join(tmpdir, "mock_igr.html")
            shot_file = os.path.join(tmpdir, "mock_prefill.png")
            with open(html_file, "w", encoding="utf-8") as f:
                f.write(mock_html)

            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                page = browser.new_page(viewport={"width": 1280, "height": 800})
                page.goto(f"file://{html_file}", wait_until="domcontentloaded")

                ok, notes, warn = prefill_doc_mode_with_visible_ocr(
                    page,
                    {
                        "district": "Raigad",
                        "doc_no": "PVL5-422-2015",
                        "search_year": "2024",
                    },
                )
                self.assertTrue(ok, f"notes={notes} warn={warn}")
                self.assertEqual(page.locator("#ddldistrictfordoc").input_value(), "2")
                self.assertEqual(page.locator("#ddlSROName").input_value(), "5")
                self.assertEqual(page.locator("#ddlYearForDoc").input_value(), "2024")
                self.assertEqual(page.locator("#txtDocumentNo").input_value(), "422")
                # CAPTCHA box must remain completely untouched
                self.assertEqual(page.locator("#txtImg1").input_value(), "")

                page.screenshot(path=shot_file)
                self.assertTrue(os.path.isfile(shot_file))

                frame = igr_vis._find_form_frame(page, timeout_s=3.0)
                self.assertIsNotNone(frame)
                self.assertTrue(igr_vis._grid_has_results(frame))
                rows = igr_vis._extract_grid(frame)
                self.assertEqual(len(rows), 1)
                self.assertEqual(rows[0]["cells"][0], "422")
                self.assertEqual(rows[0]["index2_arg"], "indexII$0")
                browser.close()

    def test_06_dashboard_routes_case_logs_and_error_handling(self):
        import app as app_mod

        # 1. Dashboard home renders Year Selection, Start button & Integrated panel
        html = asyncio.run(app_mod.home())
        self.assertIn("igr-year-select", html)
        self.assertIn("btn-integrated-igr", html)
        self.assertIn("igr-integrated-panel", html)

        # 2. /api/igr-integrated-start cleanly forwards search_year & case_folder
        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmp_case:
            mock_launch = {
                "launched": True,
                "token": "igr_test_token_123",
                "watching": True,
                "portal_kind": "igr",
                "url": "https://freesearchigrservice.maharashtra.gov.in/",
                "message": "Pre-filled Chrome window opened.",
            }
            with patch.object(app_mod, "launch_prefilled_portal_window", return_value=mock_launch) as spy:
                req = _make_mock_request({
                    "mode": "igr",
                    "search_year": "2015",
                    "search_params": {
                        "doc_key": "PVL5-422-2015",
                        "district": "Raigad",
                        "doc_no": "PVL5-422-2015",
                        "case_folder": tmp_case,
                        "party_name": "Mr. Jitendra Shukla",
                        "flat_no": "1004",
                    },
                })
                res = asyncio.run(app_mod.igr_integrated_start(req))
                body = json.loads(res.body.decode("utf-8"))
                self.assertTrue(body["launched"])
                self.assertEqual(body["case_folder"], tmp_case)
                self.assertEqual(body["mapped_params"]["year"], "2015")
                called_params = spy.call_args[0][1]
                self.assertEqual(called_params["search_year"], "2015")
                self.assertTrue(called_params["use_visible_ocr_bridge"])

            # 3. Error handling: exception in launcher never crashes endpoint
            with patch.object(app_mod, "launch_prefilled_portal_window", side_effect=RuntimeError("Browser unavailable")):
                req_err = _make_mock_request({"mode": "igr", "search_year": "2015", "search_params": {"case_folder": tmp_case}})
                res_err = asyncio.run(app_mod.igr_integrated_start(req_err))
                body_err = json.loads(res_err.body.decode("utf-8"))
                self.assertFalse(body_err["launched"])
                self.assertIn("Browser unavailable", body_err["error"])

            # 4. /api/igr-session-status enriches proof screenshot URLs & /api/apply-igr-session saves report
            fake_shot = os.path.join(tmp_case, "02_IGR_Search_Results.png")
            with open(fake_shot, "wb") as f:
                f.write(b"\x89PNG\r\n\x1a\n")
            fake_state = {
                "launched": True,
                "stage": "extracted",
                "progress_pct": 100,
                "url": "https://freesearchigrservice.maharashtra.gov.in/",
                "case_folder": tmp_case,
                "proof_screenshots": [{"label": "IGR Search Results Grid", "status": "CAPTURED", "path": fake_shot, "filename": os.path.basename(fake_shot)}],
                "comparison": {
                    "verdict": "VERIFIED",
                    "total_rows": 1,
                    "actionable_count": 1,
                    "summary": "Live IGR FreeSearch extracted 1 row(s) for PVL5-422-2015.",
                    "smart_filter": {"raw_row_count": 1, "unique_count": 1, "duplicates_removed": 0, "relevant_count": 1, "noise_filtered_out_count": 0, "high_alert_count": 0},
                },
                "extracted": {
                    "rows": [{"year": 2015, "doc_no": "PVL5-422-2015", "doc_type": "Sale Deed", "reg_date": "19/01/2015", "sro": "Panvel 5", "parties": ["Jitendra Shukla"], "property_description": "Flat 1004 Plot 21"}],
                    "index2_records": [],
                    "index2_screenshots": [],
                },
                "log_files": {},
            }
            with patch.object(app_mod, "get_portal_session_status", return_value=fake_state):
                st_res = asyncio.run(app_mod.igr_session_status("igr_test_token_123"))
                st_body = json.loads(st_res.body.decode("utf-8"))
                self.assertIn("/api/proof-image?path=", st_body["proof_screenshots"][0]["url"])

                # Apply session and verify report + override persistence (isolated override file)
                orig_ov = None
                from core import verifier as ver_mod
                ov_path = ver_mod.VERIFIED_PORTALS_PATH
                if os.path.exists(ov_path):
                    with open(ov_path, "r", encoding="utf-8") as of:
                        orig_ov = of.read()
                try:
                    apply_req = _make_mock_request({
                        "token": "igr_test_token_123",
                        "doc_key": "P52000000001",
                        "case_key": "demo_primary",
                        "report_format": "sbi",
                    })
                    ap_res = asyncio.run(app_mod.apply_igr_session(apply_req))
                    ap_body = json.loads(ap_res.body.decode("utf-8"))
                    self.assertTrue(ap_body["success"])
                    self.assertEqual(ap_body["smart_filter"]["relevant_count"], 1)
                    self.assertTrue(os.path.isfile(os.path.join(tmp_case, ap_body["report_filename"])))
                finally:
                    if orig_ov is None:
                        if os.path.exists(ov_path):
                            os.remove(ov_path)
                    else:
                        with open(ov_path, "w", encoding="utf-8") as of:
                            of.write(orig_ov)


if __name__ == "__main__":
    unittest.main()
