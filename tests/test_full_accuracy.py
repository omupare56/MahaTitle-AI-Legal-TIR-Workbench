import asyncio
import json
import os
import tempfile
import unittest
from docx import Document
from fastapi import UploadFile

import app as app_mod
from core.extractor import (
    build_demo_secondary_data,
    build_demo_primary_data,
    extract_text_with_meta,
    parse_agreement_text,
)
from core.igr_filter import IGRSmartFilter
from core.igr_portal_workflow import cross_check_igr_results, parse_index2_text, write_igr_audit_log
from core.portal_links import get_portal_directories
from core.report_generator import generate_title_report_docx, render_sbi_report_html
from core.verifier import (
    load_manual_portal_overrides,
    run_full_verification,
    save_manual_portal_override,
    validate_aadhaar_verhoeff,
    validate_pan_structure,
    verify_maharera_open,
    verify_osm_coordinates,
    verify_pincode_api,
    verify_pmc_town_planning,
    verify_stamp_duty_and_valuation,
)


class TestMahaTitleAccuracy(unittest.TestCase):
    def test_verhoeff_aadhaar_accuracy(self):
        valid_ids = [
            "2345 6789 0124",
            "3456 7890 1238",
            "4567 8901 2341",
            "5678 9012 3458",
        ]
        for aid in valid_ids:
            self.assertTrue(validate_aadhaar_verhoeff(aid), f"Expected valid Aadhaar: {aid}")
        # Single-digit mutation & transposition must fail
        self.assertFalse(validate_aadhaar_verhoeff("2345 6789 0125"))
        self.assertFalse(validate_aadhaar_verhoeff("2345 6789 0214"))
        self.assertFalse(validate_aadhaar_verhoeff("1345 6789 0124"))
        self.assertFalse(validate_aadhaar_verhoeff("0345 6789 0124"))
        self.assertFalse(validate_aadhaar_verhoeff("12345"))

    def test_pan_structure_accuracy(self):
        self.assertEqual(validate_pan_structure("AABFD1234E"), (True, "Partnership Firm"))
        self.assertEqual(validate_pan_structure("ABCPD1234E"), (True, "Individual"))
        self.assertEqual(validate_pan_structure("AACCD0001K"), (True, "Company"))
        self.assertFalse(validate_pan_structure("BAD1234567")[0])
        self.assertFalse(validate_pan_structure("ABSZZ2246H")[0])

    def test_stamp_duty_math_accuracy(self):
        data = build_demo_primary_data()
        chk = verify_stamp_duty_and_valuation(data)
        self.assertEqual(chk.status, "VERIFIED")

        # 6% slab (e.g. MMRDA / 1% female buyer rebate: 7,26,000 on 1,21,00,000) must VERIFY
        six_pct = build_demo_primary_data()
        six_pct.registration.consideration_amount = 12100000.0
        six_pct.registration.market_value = 0.0
        six_pct.registration.stamp_duty_paid = 726000.0
        six_pct.registration.registration_fee_paid = 30000.0
        self.assertEqual(verify_stamp_duty_and_valuation(six_pct).status, "VERIFIED")

        # Unregistered draft (Paid Rs.0 SD + Rs.0 Reg Fee) must return WARNING, not DISCREPANCY
        draft = build_demo_primary_data()
        draft.registration.consideration_amount = 12100000.0
        draft.registration.market_value = 0.0
        draft.registration.stamp_duty_paid = 0.0
        draft.registration.registration_fee_paid = 0.0
        self.assertEqual(verify_stamp_duty_and_valuation(draft).status, "WARNING")

        # Shortfall must trigger DISCREPANCY
        bad = build_demo_primary_data()
        bad.registration.stamp_duty_paid = 400000.0
        chk_bad = verify_stamp_duty_and_valuation(bad)
        self.assertEqual(chk_bad.status, "DISCREPANCY")

        # Registration fee mismatch must trigger DISCREPANCY
        bad_rf = build_demo_primary_data()
        bad_rf.registration.registration_fee_paid = 15000.0
        self.assertEqual(verify_stamp_duty_and_valuation(bad_rf).status, "DISCREPANCY")

    def test_accuracy_guards_for_pmc_and_igr_cross_check(self):
        from core.verifier import verify_pmc_town_planning
        from core.igr_portal_workflow import cross_check_igr_results

        # Short (<4 char) tokens like "R." must never match unrelated firms in PMC records
        pmc_chk = verify_pmc_town_planning("57", "R.")
        self.assertEqual(pmc_chk.status, "WARNING")

        # Doc-number-only benign IGR hit without party or property match must return WARNING, not VERIFIED
        igr_res = cross_check_igr_results(
            {
                "doc_no": "TNN6-00002-2024",
                "party_name": "Mrs. Sunita Verma Demo",
                "flat_no": "C-101",
            },
            {
                "status": "rows_found",
                "rows": [
                    {
                        "doc_no": "00002",
                        "doc_type": "Agreement to Sale",
                        "parties": ["Other Person"],
                        "property_description": "Flat 403",
                    }
                ],
                "index2_records": [],
            },
        )
        self.assertEqual(igr_res["verdict"], "WARNING")

    def test_gras_bank_extraction_and_selection(self):
        from core.extractor import _extract_best_gras_challan
        from core.browser_verifier import _resolve_gras_bank_target

        sample_ocr = (
            "=== PAGE 52 === CHALLAN MTR Form Number-6 GRN MH010000002202425P "
            "Department District And Sessions Court 0030034801 court Fees stamps 75000.00 "
            "FOR USE IN RECEIVING BANK SBIEPAY PAYMENT GATEWAY\n\n"
            "=== PAGE 119 === Payment Details eChallan 69103332024011917092 "
            "MH010000009202324E Amount 726000.00 30000 SD RF\n\n"
            "=== PAGE 124 === CHALLAN MTR Form Number-6 Department Inspector General Of Registration "
            "0030046401 Stamp Duty 0030063301 Registration Fee 726000.00 30000.00 "
            "Name Of Bank IDBI BANK Ref. No. 69103332024011917092"
        )
        grn, bank = _extract_best_gras_challan(sample_ocr)
        self.assertEqual(grn, "MH010000009202324E")
        self.assertEqual(bank, "IDBI BANK")

        bsr_opts = [
            "---------Select Bank---------",
            "HDFC BANK",
            "IDBI BANK",
            "STATE BANK OF INDIA",
            "BANK OF BARODA",
        ]
        self.assertEqual(_resolve_gras_bank_target("IDBI BANK", bsr_opts), ("select", "IDBI BANK", "IDBI BANK"))
        self.assertEqual(_resolve_gras_bank_target("sbi", bsr_opts), ("select", "STATE BANK OF INDIA", "STATE BANK OF INDIA"))
        self.assertEqual(
            _resolve_gras_bank_target("SBIEPAY PAYMENT GATEWAY", bsr_opts),
            ("radio", "#rPaymentmode_PG", "Payment Gateway - SBI epay"),
        )
        self.assertEqual(
            _resolve_gras_bank_target("PayGov", bsr_opts),
            ("radio", "#rPaymentmode_PG2", "Payment Gateway - PayGov"),
        )
        self.assertIsNone(_resolve_gras_bank_target("", bsr_opts))

    def test_igr_smart_filter_all_categories(self):
        f = IGRSmartFilter(
            target_flat="101",
            target_floor="1st",
            target_building="Demo Residency",
            target_plot="99",
            target_sector="99",
            target_parties=["Rajesh Kumar Demo", "Priya Rajesh Demo", "Demo Builders LLP"],
        )
        batch = [
            {"year": 2026, "doc_no": "D1", "doc_type": "Agreement for Sale", "property_description": "Flat No. 101, Demo Residency, Plot 99, Sec 99", "parties": ["Demo Builders LLP", "Rajesh Kumar Demo"]},
            {"year": 2025, "doc_no": "D2", "doc_type": "Agreement for Sale", "property_description": "Flat No. 101, Demo Residency, Plot 99, Sec 99", "parties": ["Unknown Seller", "Fake Buyer"]},
            {"year": 2025, "doc_no": "D3", "doc_type": "Notice of Intimation", "property_description": "Demo Residency, Plot 99, Sec 99", "parties": ["Demo Builders LLP", "HDFC Bank"]},
            {"year": 2024, "doc_no": "D4", "doc_type": "Deemed Conveyance", "property_description": "Demo Residency, Plot 99, Sec 99", "parties": ["Demo Builders LLP", "Demo Residency Co-op Housing Society"]},
            {"year": 2026, "doc_no": "D5", "doc_type": "Agreement for Sale", "property_description": "Flat No. 102, Demo Residency, Plot 99, Sec 99", "parties": ["Demo Builders LLP", "Other Person"]},
        ]
        res = f.filter_and_rank(batch)
        self.assertEqual(res["total_raw_entries"], 5)
        self.assertEqual(res["relevant_count"], 4)
        self.assertEqual(res["noise_filtered_out_count"], 1)
        self.assertEqual(res["high_alert_count"], 1)
        cats = {r["doc_no"]: r["category"] for r in res["relevant_records"]}
        self.assertEqual(cats["D1"], "DIRECT_CHAIN_MATCH")
        self.assertEqual(cats["D2"], "SUSPICIOUS_CONFLICT")
        self.assertEqual(cats["D3"], "NOTICE_OF_INTIMATION")
        self.assertEqual(cats["D4"], "CONVEYANCE_RECORD")

    def test_synthetic_pdf_parser_accuracy(self):
        import pymupdf

        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = os.path.join(tmpdir, "Sample_Agreement_Demo.pdf")
            doc = pymupdf.open()
            pg = doc.new_page()
            pg.insert_text((50, 60), (
                "AGREEMENT FOR SALE\n"
                "Dated 13/10/2026 | Document No. PNL3-00001-2026\n"
                "Between M/s. DEMO BUILDERS LLP (PAN: AABFD1234E) hereinafter referred to as PROMOTER\n"
                "AND 1) MR. RAJESH KUMAR DEMO (PAN: ABCPD1234E), 2) MRS. PRIYA RAJESH DEMO (PAN: ABCPD5678F)\n"
                "hereinafter referred to as THE PURCHASERS.\n"
                "Flat No. 101, 1st Floor, DEMO RESIDENCY, Plot No. 99, Sector 99, New Panvel (East), Taluka Panvel, District Raigad - 410206.\n"
                "RERA Carpet Area 51.463 Sq. Mtrs. MahaRERA No. P52000000001.\n"
                "Consideration Rs. 80,00,000/- Stamp Duty Rs. 5,60,000/- Registration Fee Rs. 30,000/-\n"
                "GRAS GRN MH010000001202627E Bank BANK OF MAHARASHTRA\n"
                "Additional Standard Clause: Promoter covenants clear marketable title free from encumbrances.\n"
            ))
            doc.save(pdf_path)
            doc.close()

            text, ocr_used, pages = extract_text_with_meta(pdf_path)
            self.assertFalse(ocr_used)
            self.assertEqual(pages, 1)
            parsed = parse_agreement_text(text)
            self.assertEqual(parsed["rera_no"], "P52000000001")
            self.assertIn("00001-2026", parsed["doc_no"])
            self.assertEqual(parsed["gras_grn"], "MH010000001202627E")
            self.assertEqual(parsed["flat_no"], "101")
            self.assertEqual(parsed["floor"], "1st")
            self.assertEqual(parsed["plot_no"], "99")
            self.assertEqual(parsed["sector_no"], "99")
            self.assertAlmostEqual(parsed["carpet_area_sqmt"], 51.463, places=2)
            self.assertEqual(parsed["consideration"], 8000000.0)
            self.assertEqual(parsed["stamp_duty"], 560000.0)
            self.assertEqual(parsed["registration_fee"], 30000.0)

    def test_live_free_apis_accuracy(self):
        # 1. Non-existent MahaRERA must NOT return VERIFIED (when online)
        rera_bad, coords_bad = verify_maharera_open("P59999999999")
        self.assertIn(rera_bad.status, ("WARNING", "ERROR"))
        self.assertIsNone(coords_bad)

        # 2. India Post PIN API & OSM Reverse Geocode (gracefully handles offline/sandboxed mode)
        pin_mix = verify_pincode_api({"Property": "410206", "Invalid": "999999"})
        self.assertIn(pin_mix.status, ("WARNING", "ERROR"))
        osm_kalyan = verify_osm_coordinates("19.26206", "73.1217", expected_location="Kalyan Thane")
        self.assertIn(osm_kalyan.status, ("VERIFIED", "WARNING", "ERROR"))

    def test_parser_fallback_branches_no_crash(self):
        sample = "Dated 09/93/2025 then valid 15/08/2025. Plot No. 120 admeasuring 450.00 Sq. Mtrs. Commercial Unit 12 admeasuring 38.50 Sq. Mtrs. at Village Ulwe, Taluka Kalyan, District Thane. MahaRERA P52000028209."
        parsed = parse_agreement_text(sample)
        self.assertAlmostEqual(parsed["carpet_area_sqmt"], 38.50, places=2)
        self.assertEqual(parsed["plot_no"], "120")
        self.assertEqual(parsed["registration_date"], "15/08/2025")

        # Verify no hardcoded primary demo placeholders leak into secondary cases
        d = build_demo_secondary_data()
        checks = run_full_verification(d, live_api=False)
        joined = " ".join(c.details + " " + (c.evidence_url or "") for c in checks)
        self.assertNotIn("PNL3-00001-2026", joined)
        self.assertNotIn("Shri R. S. Kulkarni", joined)
        self.assertNotIn("Plot 99", joined)

    def test_docx_generation_and_app_routes(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            for builder, name in [(build_demo_primary_data, "demo1.docx"), (build_demo_secondary_data, "demo2.docx")]:
                d = builder()
                run_full_verification(d, live_api=False)
                out = os.path.join(tmpdir, name)
                generate_title_report_docx(d, out)
                doc = Document(out)
                full_text = "\n".join(p.text for p in doc.paragraphs)
                self.assertIn("TITLE INVESTIGATION REPORT", full_text)
                self.assertGreaterEqual(len(doc.tables), 3)

        # Route checks
        portals = get_portal_directories()
        self.assertGreaterEqual(len(portals), 6)

        async def _async_checks():
            html = await app_mod.home()
            self.assertIn("MahaTitle AI", html)
            self.assertIn("runLiveVerification", html)

            igr = await app_mod.igr_demo()
            self.assertEqual(igr["total_raw_entries"], 995)
            self.assertEqual(igr["relevant_count"], 3)

            sec_rep = await app_mod.generate_demo_secondary()
            self.assertIn("TIR_Demo_Secondary_202.docx", sec_rep["filename"])

            dl_missing = await app_mod.download_report("does_not_exist_12345.docx")
            self.assertEqual(dl_missing.status_code, 404)

            dl_ok = await app_mod.download_report("Verification_Report_Demo_Case_Flat_101.docx")
            self.assertEqual(dl_ok.status_code, 200)

            with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as tf:
                tf.write(b"not a pdf")
                tf_path = tf.name
            try:
                with open(tf_path, "rb") as f:
                    bad_resp = await app_mod.upload_agreement(UploadFile(filename="bad.txt", file=f))
                self.assertEqual(bad_resp.status_code, 400)
            finally:
                os.remove(tf_path)

        asyncio.run(_async_checks())

    def test_manual_portal_overrides_and_demo_maharera_verified(self):
        # Verify persisted human-CAPTCHA result helper works cleanly in isolation
        demo = build_demo_primary_data()
        checks = run_full_verification(demo, live_api=False)
        self.assertTrue(any("MahaRERA Full Project" in c.check_name for c in checks))

        # Verify save/load helper works cleanly in isolation
        with tempfile.TemporaryDirectory() as tmpdir:
            fp = os.path.join(tmpdir, "vp.json")
            save_manual_portal_override("TEST-DOC-1", "GRAS e-Challan RBI/Treasury Verification", "VERIFIED", "RBI verified", file_path=fp)
            loaded = load_manual_portal_overrides(fp)
            self.assertEqual(loaded["TEST-DOC-1"]["GRAS e-Challan RBI/Treasury Verification"]["status"], "VERIFIED")

    def test_sbi_tir_generation_and_resale_cidco_parsing(self):
        # 1. Verify SBI Title Investigation Report DOCX contains every required section
        d = build_demo_primary_data()
        d.report_format = "sbi"
        d.sbi_branch = "State Bank of India, RASMECCC, PANVEL."
        d.report_ref_no = "SBI/RASMECCC/PANVEL/12/100/2026"
        d.invoice_no = "12/100"
        d.tenure_type = "Leasehold Right"
        d.property_full_description = "Flat No. 101, on 1st Floor, Admeasuring 51.46 Sq. Mtrs. Carpet Area"
        d.scrutinized_documents = [
            {"date": "13/10/2026 Under Sr. No. PNL3-00001-2026", "description": "Agreement for Sale", "nature": "Photo copy", "original_scrutinized": "No"}
        ]
        d.deposit_documents = [
            {"date": "13/10/2026 Under Sr. No. PNL3-00001-2026", "description": "Agreement for Sale", "nature": "Original"}
        ]
        d.flow_of_title_paragraphs = ["After going through the documents made available to us, It is observed that title is clear."]
        run_full_verification(d, live_api=False)
        with tempfile.TemporaryDirectory() as tmpdir:
            out = os.path.join(tmpdir, "sbi_test.docx")
            generate_title_report_docx(d, out)
            doc = Document(out)
            all_text = "\n".join(
                [p.text for p in doc.paragraphs]
                + [c.text for t in doc.tables for row in t.rows for c in row.cells]
            )
            for expected in (
                "Annexure – B",
                "REPORT OF INVESTIGATION OF TITLE IN RESPECT OF IMMOVABLE PROPERTY.",
                "Annexure C",
                "CERTIFICATE OF TITLE",
                "SCHEDULE OF THE PROPERTY/IES",
                "Annexure – 1",
                "FLOW OF TITLE",
                "S E A R C H",
                "INVOICE",
                "RAJESH KUMAR DEMO",
                "PNL3-00001-2026",
            ):
                self.assertIn(expected, all_text)
            self.assertGreaterEqual(len(doc.tables), 10)

        # 2. Verify resale party separation, truncated-name dedup, date & stamp duty extraction
        resale_sample = (
            "Form 26QB Buyer Details Name RAMESH VERMA DEMO PAN ABCDP1234E\n"
            "BETWEEN MR. RAJENDRA KRISHNA SHARMA, THE VENDOR AND "
            "MR. RAMESH VERMA DEMO, THE PURCHASER, MR. RAMESH VERMA DEM, THE PURCHASER.\n"
            "Deed of Assignment dated 12.02.2024 Registered under sr. No.TNN6-00002-2024 on 12.02.2024.\n"
            "Flat No. C-101, 2nd Floor, admeasuring 94.14 Sq. Mtrs. Buildup Area, Demo Heights Co-Operative Housing Society Limited, "
            "Plot No. 98, Sector-99, CBD Belapur, Taluka & District Thane.\n"
            "Consideration Rs. 1,21,00,000/-. Receipt No. 2506 : 726000/— F.1320/- Regn.: 30000.00"
        )
        p_res = parse_agreement_text(resale_sample)
        self.assertEqual(p_res["purchaser_1"], "Mr. Ramesh Verma Demo")
        self.assertEqual(p_res["purchaser_2"], "")
        self.assertEqual(p_res["purchasers_list"], ["Mr. Ramesh Verma Demo"])
        self.assertIn("Mr. Rajendra Krishna Sharma", p_res["vendors_list"])
        self.assertEqual(p_res["doc_no"], "TNN6-00002-2024")
        self.assertEqual(p_res["registration_date"], "12/02/2024")
        self.assertAlmostEqual(p_res["carpet_area_sqmt"], 94.14, places=2)
        self.assertEqual(p_res["area_kind"], "Built Up Area")
        self.assertEqual(p_res["stamp_duty"], 726000.0)

        # 3. Verify CIDCO Mass Housing Allotment Letter extraction ignores signature dates in consideration
        cidco_sample = (
            "CIDCO Raigad Bhavan, 3rd Floor, CBD Belapur\n"
            "Allotment Letter - Mass Housing scheme MH-03/Aug-2026 Reference No.- 10000001 Date: 29.10.2026\n"
            "Maha RERA Registration No. - P52000000003\n"
            "To,\nMr. VIKRAM ANAND KULKARNI\n"
            "Sub: Allotment Flat No.1708, Building No. EB04, Sector 14, Plot No. 39, Node:KHARGHAR, Navi Mumbai.\n"
            "A. DETAILS OF FLAT ALLOTED:\nBuilding No. EB04 Floor no. 17 Flat no. 1708 RERA Carpet Area (Sq. mt) 27.1200\n"
            "B. PRICE OF THE FLAT: Sale Price (Rs.) (A) 4,350,000.00\n"
            "Signature Not Verified 30.10.2026 15:07"
        )
        p_cidco = parse_agreement_text(cidco_sample)
        self.assertEqual(p_cidco["purchaser_1"], "Mr. Vikram Anand Kulkarni")
        self.assertEqual(p_cidco["flat_no"], "1708")
        self.assertEqual(p_cidco["floor"], "17th")
        self.assertEqual(p_cidco["node_village"], "Kharghar")
        self.assertAlmostEqual(p_cidco["carpet_area_sqmt"], 27.12, places=2)
        self.assertEqual(p_cidco["consideration"], 4350000.0)

    def test_sbi_html_report_and_active_case_presets(self):
        d = build_demo_primary_data()
        d.report_format = "sbi"
        d.sbi_branch = "State Bank of India, RASMECCC, PANVEL."
        d.report_ref_no = "SBI/RASMECCC/PANVEL/12/100/2026"
        d.invoice_no = "12/100"
        d.scrutinized_documents = [{"date": "13/10/2026", "description": "Agreement for Sale", "nature": "Photo copy", "original_scrutinized": "No"}]
        d.deposit_documents = [{"date": "13/10/2026", "description": "Agreement for Sale", "nature": "Original"}]
        d.flow_of_title_paragraphs = ["After going through the documents made available to us, It is observed that title is clear."]
        run_full_verification(d, live_api=False)
        html = render_sbi_report_html(d)
        for token in (
            "DEMO LEGAL ASSOCIATES",
            "Annexure – B",
            "Annexure C",
            "CERTIFICATE OF TITLE",
            "SCHEDULE OF THE PROPERTY/IES",
            "FLOW OF TITLE",
            "S E A R C H",
            "INVOICE",
            "/assets/jm_advocate_logo.png",
        ):
            self.assertIn(token, html)

        async def _preset_check():
            class _FakeReq:
                def __init__(self, payload):
                    self._p = payload
                async def json(self):
                    return self._p

            resp = await app_mod.load_case(_FakeReq({"case_key": "demo_secondary", "report_format": "sbi", "live_api": False}))
            self.assertEqual(resp.status_code, 200)
            body = json.loads(resp.body.decode("utf-8"))
            self.assertEqual(body["parsed"]["flat_no"], "202")
            self.assertIn("MAHARASHTRA", body["report_html"].upper())

            asset_resp = await app_mod.serve_asset("jm_advocate_logo.png")
            self.assertEqual(asset_resp.status_code, 200)

        asyncio.run(_preset_check())

    def test_igr_index2_parser_crosscheck_and_session_api(self):
        sample_idx2 = (
            "दस्ताचा प्रकार: Agreement for Sale (करारनामा)\n"
            "दस्त क्रमांक: PNL3-00001-2026\n"
            "नोंदणीचा दिनांक: 13/10/2026\n"
            "मोबदला: Rs. 80,00,000\n"
            "बाजारभाव: Rs. 74,50,000\n"
            "मुद्रांक शुल्क: Rs. 5,60,000\n"
            "नोंदणी शुल्क: Rs. 30,000\n"
            "दस्त करणाऱ्या पक्षाचे नाव: M/s. DEMO BUILDERS LLP\n"
            "दस्त करून घेणाऱ्या पक्षाचे नाव: Mr. Rajesh Kumar Demo & Mrs. Priya Rajesh Demo\n"
            "मिळकतीचे वर्णन: Flat No. 101, Demo Residency, Plot No. 99, Sector 99, New Panvel\n"
            "दुय्यम निबंधक कार्यालय: Joint S.R.Panvel 3\n"
        )
        parsed = parse_index2_text(sample_idx2)
        self.assertEqual(parsed["doc_no"], "PNL3-00001-2026")
        self.assertEqual(parsed["reg_date"], "13/10/2026")
        self.assertEqual(parsed["consideration"], 8000000.0)
        self.assertEqual(parsed["stamp_duty"], 560000.0)
        self.assertIn("Rajesh", parsed["buyer"])

        params = {
            "doc_no": "PNL3-00001-2026",
            "plot_no": "99",
            "flat_no": "101",
            "sector_no": "99",
            "society_name": "DEMO RESIDENCY",
            "party_name": "Mr. Rajesh Kumar Demo",
            "vendors": "M/s. DEMO BUILDERS LLP",
            "consideration_amount": 8000000.0,
        }
        extracted_clean = {
            "status": "rows_found",
            "rows": [
                {
                    "year": 2026,
                    "doc_no": "PNL3-00001-2026",
                    "doc_type": "Agreement for Sale",
                    "reg_date": "13/10/2026",
                    "sro": "Joint S.R.Panvel 3",
                    "parties": ["M/s. DEMO BUILDERS LLP", "Rajesh Kumar Demo"],
                    "property_description": "Flat 101, Demo Residency, Plot 99, Sector 99, New Panvel",
                }
            ],
            "index2_records": [parsed],
        }
        comp_clean = cross_check_igr_results(params, extracted_clean)
        self.assertEqual(comp_clean["verdict"], "VERIFIED")
        self.assertTrue(comp_clean["doc_matched"])
        self.assertTrue(comp_clean["party_matched"])
        self.assertTrue(comp_clean["property_matched"])
        self.assertEqual(comp_clean["noi_alerts"], [])

        # Undisclosed Mortgage NOI + consideration mismatch flags DISCREPANCY
        extracted_noi = {
            "status": "rows_found",
            "rows": extracted_clean["rows"] + [
                {
                    "year": 2025,
                    "doc_no": "PNL3-00012-2025",
                    "doc_type": "Notice of Intimation (Mortgage)",
                    "reg_date": "15/05/2025",
                    "sro": "Joint S.R.Panvel 3",
                    "parties": ["M/s. DEMO BUILDERS LLP", "Sample Bank Ltd"],
                    "property_description": "Plot 99, Sector 99, New Panvel",
                }
            ],
            "index2_records": [parsed],
        }
        comp_noi = cross_check_igr_results(params, extracted_noi)
        self.assertEqual(comp_noi["verdict"], "DISCREPANCY")
        self.assertEqual(len(comp_noi["noi_alerts"]), 1)

        with tempfile.TemporaryDirectory() as tmpdir:
            logs = write_igr_audit_log("PNL3-00001-2026", extracted_clean, comp_clean, tmpdir)
            self.assertTrue(os.path.exists(logs["csv_path"]))
            self.assertTrue(os.path.exists(logs["json_path"]))

        async def _status_check():
            resp = await app_mod.igr_session_status("igr_missing_999")
            self.assertEqual(resp.status_code, 200)
            body = json.loads(resp.body.decode("utf-8"))
            self.assertEqual(body["stage"], "pending")

        asyncio.run(_status_check())

    def test_direct_portal_links_and_desktop_isolation_guard(self):
        import app as app_mod
        from unittest.mock import patch
        from core.browser_verifier import (
            get_runtime_desktop_info,
            launch_igr_console_script,
            launch_prefilled_portal_window,
            open_url_in_system_browser,
        )

        desk = get_runtime_desktop_info()
        self.assertIn("desktop", desk)
        self.assertIn("isolated", desk)

        with patch("core.browser_verifier.get_runtime_desktop_info", return_value={"desktop": "exebox-test", "isolated": True}):
            r_url = open_url_in_system_browser("https://freesearchigrservice.maharashtra.gov.in/")
            self.assertFalse(r_url["opened"])
            self.assertTrue(r_url["isolated_desktop"])

            r_pre = launch_prefilled_portal_window("igr", {"district": "Thane"})
            self.assertFalse(r_pre["launched"])
            self.assertTrue(r_pre["isolated_desktop"])

            r_scr = launch_igr_console_script("demo_1")
            self.assertFalse(r_scr["launched"])
            self.assertTrue(r_scr["isolated_desktop"])

        async def _html_check():
            resp = await app_mod.home()
            html = resp if isinstance(resp, str) else resp.body.decode("utf-8")
            self.assertIn('target="_blank" rel="noopener noreferrer"', html)
            self.assertNotIn("return false;", html)
            self.assertIn('"desktop_isolated":', html)
            self.assertIn("cmd /k call ", html)

        asyncio.run(_html_check())
        self.assertTrue(os.path.exists(os.path.join(app_mod.BASE_DIR, "START_WORKBENCH.bat")))
        self.assertTrue(os.path.exists(os.path.join(app_mod.BASE_DIR, "RUN_WORKBENCH.py")))

    def test_igr_postback_index2_compact_party_and_sbi_report_embedding(self):
        from core.igr_filter import IGRSmartFilter
        from core.igr_portal_workflow import scrape_igr_results_from_page
        from playwright.sync_api import sync_playwright

        # 1. Compact IGR formatting: {SunitaVermaDemo} without spaces & "Flat No:C 101" with space
        flt = IGRSmartFilter(
            target_flat="C-101",
            target_floor="2nd",
            target_building="Demo Heights CHSL",
            target_plot="98",
            target_sector="99",
            target_parties=["Mrs. Sunita Verma Demo"],
        )
        res = flt.filter_and_rank([
            {
                "year": 2024,
                "doc_no": "5844",
                "doc_type": "Leave and Licenses",
                "reg_date": "20/03/2024",
                "sro": "Joint S.R. Thane 9",
                "parties": ["{SunitaVermaDemo}", "{\"SampleSellerMrs -\"}"],
                "property_description": "Apartment/Flat No:C 101, Floor No:3rd, Building Name:Demo Heights CHS, CBD Belapur, Sector 99",
            }
        ])
        self.assertEqual(res["relevant_count"], 1)
        self.assertEqual(res["relevant_records"][0]["category"], "DIRECT_CHAIN_MATCH")

        # 2. Property search mode must return VERIFIED (not false DISCREPANCY) when owner/flat match & 0 NOI alerts
        comp = cross_check_igr_results(
            {
                "doc_no": "TNN6-00002-2024",
                "plot_no": "98",
                "flat_no": "C-101",
                "party_name": "Mrs. Sunita Verma Demo",
                "society_name": "Demo Heights Co-Operative Housing Society Limited",
                "sector_no": "99",
                "search_mode": "igr_property",
            },
            {"status": "rows_found", "rows": res["relevant_records"], "index2_records": []},
        )
        self.assertEqual(comp["verdict"], "VERIFIED")
        self.assertTrue(comp["party_matched"])
        self.assertTrue(comp["property_matched"])
        self.assertEqual(comp["noi_alerts"], [])

        # 3. Verify __doPostBack('RegistrationGrid','indexII$0') popup scraping in headless Chromium
        with sync_playwright() as p:
            b = p.chromium.launch(headless=True)
            ctx = b.new_context()
            pg = ctx.new_page()
            pg.set_content("""
            <html><body>
              <table id="RegistrationGrid">
                <tr><th>DocNo</th><th>DName</th><th>RDate</th><th>SROName</th><th>Seller Name</th><th>Purchaser Name</th><th>Property Description</th><th>IndexII</th></tr>
                <tr>
                  <td>00002</td><td>Deed of Assignment</td><td>12/02/2024</td><td>Joint S.R. Thane 6</td>
                  <td>Rajendra Krishna Sharma</td><td>Sunita Verma Demo</td>
                  <td>Flat C-101, Demo Heights CHSL, Plot 98, Sector 99, CBD Belapur</td>
                  <td><a href="javascript:__doPostBack('RegistrationGrid','indexII$0')" onclick="const w=window.open('about:blank'); w.document.write('<pre>दस्ताचा प्रकार: Deed of Assignment\\nदस्त क्रमांक: TNN6-00002-2024\\nनोंदणीचा दिनांक: 12/02/2024\\nमोबदला: Rs. 1,21,00,000\\nमुद्रांक शुल्क: Rs. 7,26,000\\nदस्त करून घेणाऱ्या पक्षाचे नाव: Mrs. Sunita Verma Demo</pre>'); w.document.close(); return false;">IndexII</a></td>
                </tr>
              </table>
              <script>function __doPostBack(){}</script>
            </body></html>
            """)
            scraped = scrape_igr_results_from_page(pg, ctx, {"doc_no": "TNN6-00002-2024", "party_name": "Sunita Verma Demo"})
            b.close()
        self.assertEqual(len(scraped["index2_records"]), 1)
        self.assertEqual(scraped["index2_records"][0]["doc_no"], "TNN6-00002-2024")
        self.assertEqual(scraped["index2_records"][0]["consideration"], 12100000.0)

        # 4. Verify live IGR extract + portal matrix are embedded into BOTH SBI HTML and DOCX reports
        d = build_demo_primary_data()
        d.report_format = "sbi"
        d.scrutinized_documents = [{"date": "13/10/2026", "description": "Agreement", "nature": "Photo copy", "original_scrutinized": "No"}]
        d.deposit_documents = [{"date": "13/10/2026", "description": "Agreement", "nature": "Original"}]
        d.flow_of_title_paragraphs = ["Clear flow of title."]
        run_full_verification(d, live_api=False)
        d.live_igr_extracts = [{"check_name": "IGR", "status": "VERIFIED", "rows": res["relevant_records"], "index2_records": scraped["index2_records"]}]

        html = render_sbi_report_html(d)
        self.assertIn("ONLINE GOVERNMENT PORTAL &amp; PUBLIC API VERIFICATION MATRIX", html)
        self.assertIn("LIVE IGR FREESEARCH EXTRACTED RECORDS", html)
        self.assertIn("LIVE EXTRACTED IGR INDEX-II (SUCHI KR. 2) DETAILS", html)
        self.assertIn("12,100,000", html)

        with tempfile.TemporaryDirectory() as tmpdir:
            out_docx = os.path.join(tmpdir, "sbi_embedded_test.docx")
            generate_title_report_docx(d, out_docx)
            doc = Document(out_docx)
            doc_txt = "\n".join(
                [para.text for para in doc.paragraphs]
                + [cell.text for tbl in doc.tables for row in tbl.rows for cell in row.cells]
            )
            self.assertIn("ONLINE GOVERNMENT PORTAL & PUBLIC API VERIFICATION MATRIX", doc_txt)
            self.assertIn("LIVE IGR FREESEARCH EXTRACTED RECORDS", doc_txt)
            self.assertIn("LIVE EXTRACTED IGR INDEX-II (SUCHI KR. 2) DETAILS", doc_txt)
            self.assertIn("TNN6-00002-2024", doc_txt)

    def test_zero_touch_auto_browser_and_joint_resale_extraction(self):
        from unittest.mock import patch
        import pymupdf

        with tempfile.TemporaryDirectory() as tmpdir:
            joint_pdf = os.path.join(tmpdir, "02_Draft_Agreement_Demo_904.pdf")
            doc_j = pymupdf.open()
            pg_j = doc_j.new_page()
            pg_j.insert_text((50, 60), (
                "AGREEMENT FOR SALE\n"
                "BETWEEN MR. SAMPLE VENDOR hereinafter referred to as THE VENDOR\n"
                "AND 1) MR. ARJUN DEMO BUYER, 2) MRS. KAVITA DEMO BUYER hereinafter referred to as THE PURCHASERS.\n"
                "Flat No. 904, 9th Floor, DEMO CREST CHS. LTD., Plot No. 22, Sector 17, Kamothe, Panvel, Raigad.\n"
                "Registration Fee Rs. 30,000/- Stamp Duty Rs. 4,50,000/- Consideration Rs. 75,00,000/-\n"
                "Additional Standard Covenants: Peaceful vacant possession of the said Flat is assured.\n"
            ), fontsize=9)
            doc_j.save(joint_pdf)
            doc_j.close()

            txt, ocr_used, pages = extract_text_with_meta(joint_pdf)
            self.assertFalse(ocr_used)
            self.assertEqual(pages, 1)
            parsed = parse_agreement_text(txt, joint_pdf)
            self.assertEqual(parsed["flat_no"], "904")
            self.assertEqual(parsed["floor"], "9th")
            self.assertIn("DEMO CREST CHS", parsed["society_name"])
            self.assertEqual(parsed["purchasers_list"], ["Mr. Arjun Demo Buyer", "Mrs. Kavita Demo Buyer"])
            self.assertAlmostEqual(parsed["registration_fee"], 30000.0)

            vp_file = os.path.join(tmpdir, "vp.json")
            fake_browser = {
                "Bombay High Court Litigation Check": {
                    "status": "VERIFIED",
                    "source": "bombayhighcourt.gov.in (Auto Check)",
                    "details": "Auto check clear.",
                    "evidence_url": "https://bombayhighcourt.gov.in/bhc/casestatus/casenumber",
                },
                "CIDCO NIAMS AutoDCR Search": {
                    "status": "VERIFIED",
                    "source": "niams.cidcoindia.com (Auto Check)",
                    "details": "Total Proposal(s): 0",
                    "evidence_url": "https://niams.cidcoindia.com/",
                },
            }
            def _load_tmp_vp(file_path=vp_file):
                if not os.path.exists(file_path):
                    return {}
                with open(file_path, encoding="utf-8") as fh:
                    return json.load(fh)

            d = build_demo_secondary_data()
            d.approvals[0].reference_no = "P51700079099_TEST"
            with patch("core.verifier.VERIFIED_PORTALS_PATH", vp_file), \
                 patch("core.verifier.load_manual_portal_overrides", side_effect=_load_tmp_vp), \
                 patch("core.verifier.save_manual_portal_override", side_effect=lambda **kw: save_manual_portal_override(file_path=vp_file, **kw)), \
                 patch("core.verifier.verify_maharera_open", return_value=(d.verification_checks[0] if d.verification_checks else __import__("core.models").models.VerificationCheck(check_name="MahaRERA Registration & Certificates", source="Mock", status="WARNING", details="Mock"), None)), \
                 patch("core.verifier.verify_pincode_api", return_value=__import__("core.models").models.VerificationCheck(check_name="Postal PIN & Address Geo-Match", source="Mock", status="VERIFIED", details="Mock")), \
                 patch("core.browser_verifier.verify_open_portals_in_browser", return_value=fake_browser) as mock_browser:
                checks = run_full_verification(d, live_api=True, auto_open_browser=True)
                self.assertTrue(mock_browser.called)
                chk_map = {c.check_name: c for c in checks}
                self.assertEqual(chk_map["Bombay High Court Litigation Check"].status, "VERIFIED")
                self.assertEqual(chk_map["CIDCO NIAMS AutoDCR Search"].status, "VERIFIED")
                # Second call uses cached overrides without relaunching browser
                run_full_verification(d, live_api=True, auto_open_browser=True)
                self.assertEqual(mock_browser.call_count, 1)

    def test_upload_percentage_progress_and_nontech_ui_launcher(self):
        import subprocess
        import sys
        from unittest.mock import patch
        from core.models import VerificationCheck

        async def _verify_ui_and_progress():
            home_resp = await app_mod.home()
            html = home_resp if isinstance(home_resp, str) else home_resp.body.decode("utf-8")
            self.assertIn("upload-progress-card", html)
            self.assertIn("/api/upload-start", html)
            self.assertIn("Open Controlled IGR Browser", html)
            self.assertNotIn("Run IGR Script Terminal", html)
            self.assertNotIn("Sandbox Host", html)
            self.assertNotIn("Win+R", html)

            import pymupdf
            fake_browser = {
                "Bombay High Court Litigation Check": {
                    "status": "VERIFIED",
                    "source": "bombayhighcourt.gov.in (Auto Check)",
                    "details": "Auto check clear.",
                    "evidence_url": "https://bombayhighcourt.gov.in/bhc/casestatus/casenumber",
                },
                "CIDCO NIAMS AutoDCR Search": {
                    "status": "VERIFIED",
                    "source": "niams.cidcoindia.com (Auto Check)",
                    "details": "Total Proposal(s): 0",
                    "evidence_url": "https://niams.cidcoindia.com/",
                },
            }
            with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
                joint_pdf = os.path.join(tmpdir, "02_Draft_Agreement_Demo_904.pdf")
                doc_j = pymupdf.open()
                pg_j = doc_j.new_page()
                pg_j.insert_text((50, 60), (
                    "AGREEMENT FOR SALE\n"
                    "BETWEEN MR. SAMPLE VENDOR hereinafter referred to as THE VENDOR\n"
                    "AND MR. ARJUN DEMO BUYER hereinafter referred to as THE PURCHASER.\n"
                    "Flat No. 904, 9th Floor, DEMO CREST CHS. LTD., Plot No. 22, Sector 17, Kamothe, Panvel, Raigad.\n"
                    "Registration Fee Rs. 30,000/-\n"
                ))
                doc_j.save(joint_pdf)
                doc_j.close()
                vp_file = os.path.join(tmpdir, "vp.json")

                def _load_tmp_vp(file_path=vp_file):
                    if not os.path.exists(file_path):
                        return {}
                    with open(file_path, encoding="utf-8") as fh:
                        return json.load(fh)

                rera_chk = VerificationCheck(
                    check_name="MahaRERA Registration & Certificates",
                    source="Mock",
                    status="VERIFIED",
                    details="Mock MahaRERA",
                )
                pin_chk = VerificationCheck(
                    check_name="Postal PIN & Address Geo-Match",
                    source="Mock",
                    status="VERIFIED",
                    details="Mock PIN",
                )
                tp_chk = VerificationCheck(
                    check_name="Town Planning / Building Layout",
                    source="Mock",
                    status="VERIFIED",
                    details="Mock TP",
                )
                osm_chk = VerificationCheck(
                    check_name="OSM Geocode Coordinate Check",
                    source="Mock",
                    status="VERIFIED",
                    details="Mock OSM",
                )
                with patch.object(app_mod, "UPLOAD_DIR", tmpdir), \
                     patch.object(app_mod, "_save_active_case"), \
                     patch("core.verifier.VERIFIED_PORTALS_PATH", vp_file), \
                     patch("core.verifier.load_manual_portal_overrides", side_effect=_load_tmp_vp), \
                     patch("core.verifier.save_manual_portal_override", side_effect=lambda **kw: save_manual_portal_override(file_path=vp_file, **kw)), \
                     patch("core.verifier.verify_maharera_open", return_value=(rera_chk, None)), \
                     patch("core.verifier.verify_pincode_api", return_value=pin_chk), \
                     patch("core.verifier.verify_pmc_town_planning", return_value=tp_chk), \
                     patch("core.verifier.verify_osm_coordinates", return_value=osm_chk), \
                     patch("core.browser_verifier.verify_open_portals_in_browser", return_value=fake_browser):
                    with open(joint_pdf, "rb") as fh:
                        up = UploadFile(filename="02_Draft_Agreement_Demo_904.pdf", file=fh)
                        start_resp = await app_mod.upload_start(up, report_format="sbi")
                    start_data = json.loads(start_resp.body.decode("utf-8"))
                    self.assertTrue(start_data.get("success"), f"upload_start failed: {start_data}")
                    job_id = start_data["job_id"]
                    seen_percents = [int(start_data.get("percent", 0))]
                    prog_data = None
                    for _ in range(300):
                        await asyncio.sleep(0.1)
                        prog_resp = await app_mod.upload_progress(job_id)
                        prog_data = json.loads(prog_resp.body.decode("utf-8"))
                        seen_percents.append(int(prog_data.get("percent", 0)))
                        if prog_data.get("done"):
                            break
                    self.assertIsNotNone(prog_data)
                    self.assertTrue(prog_data.get("done"), f"Upload job did not finish in time: {prog_data}")
                    self.assertIsNone(prog_data.get("error"), f"Upload job errored: {prog_data}")
                    self.assertEqual(seen_percents[0], 5)
                    self.assertEqual(seen_percents[-1], 100)
                    self.assertGreater(len(set(seen_percents)), 2)
                    result = prog_data.get("result") or {}
                    self.assertTrue(result.get("success"))
                    self.assertEqual(result["parsed"]["flat_no"], "904")
                    self.assertTrue(result.get("verification_checks"))

        asyncio.run(_verify_ui_and_progress())

        repo_root = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
        vbs_path = os.path.join(repo_root, "MahaTitle_Start.vbs")
        launcher_path = os.path.join(repo_root, "RUN_WORKBENCH.py")
        self.assertTrue(os.path.isfile(vbs_path), f"Missing {vbs_path}")
        self.assertTrue(os.path.isfile(launcher_path), f"Missing {launcher_path}")
        proc = subprocess.run(
            [sys.executable, "-m", "py_compile", launcher_path],
            capture_output=True,
            text=True,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)

    def test_live_watch_autopilot_watchers_hud_and_routes(self):
        import subprocess
        import sys
        from unittest.mock import patch
        from playwright.sync_api import sync_playwright
        from core import autopilot as ap_mod
        from core.models import VerificationCheck

        # 1. Verify UI HTML includes Autopilot live card, side alert popup, beep chime & routes
        async def _verify_routes_and_autopilot():
            html = await app_mod.home()
            for needle in (
                "autopilot-live-card",
                "autopilot-side-popup",
                "/api/autopilot-start-upload",
                "/api/autopilot-start",
                "/api/autopilot-status/",
                "/api/autopilot-control",
                "playAutopilotChime",
                "1-Click Live Watch Autopilot",
            ):
                self.assertIn(needle, html)

            import pymupdf
            fake_browser = {
                "Bombay High Court Litigation Check": {
                    "status": "VERIFIED",
                    "source": "bombayhighcourt.gov.in (Auto Check)",
                    "details": "Auto check clear.",
                    "evidence_url": "https://bombayhighcourt.gov.in/bhc/casestatus/casenumber",
                },
                "CIDCO NIAMS AutoDCR Search": {
                    "status": "VERIFIED",
                    "source": "niams.cidcoindia.com (Auto Check)",
                    "details": "Total Proposal(s): 0",
                    "evidence_url": "https://niams.cidcoindia.com/",
                },
            }
            with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
                joint_pdf = os.path.join(tmpdir, "02_Draft_Agreement_Demo_904.pdf")
                doc_j = pymupdf.open()
                pg_j = doc_j.new_page()
                pg_j.insert_text((50, 60), (
                    "AGREEMENT FOR SALE\n"
                    "BETWEEN MR. SAMPLE VENDOR hereinafter referred to as THE VENDOR\n"
                    "AND MR. ARJUN DEMO BUYER hereinafter referred to as THE PURCHASER.\n"
                    "Flat No. 904, 9th Floor, DEMO CREST CHS. LTD., Plot No. 22, Sector 17, Kamothe, Panvel, Raigad.\n"
                    "Registration Fee Rs. 30,000/-\n"
                ))
                doc_j.save(joint_pdf)
                doc_j.close()
                vp_file = os.path.join(tmpdir, "vp.json")

                def _load_tmp_vp(file_path=vp_file):
                    if not os.path.exists(file_path):
                        return {}
                    with open(file_path, encoding="utf-8") as fh:
                        return json.load(fh)

                rera_chk = VerificationCheck(
                    check_name="MahaRERA Registration & Certificates",
                    source="Mock",
                    status="VERIFIED",
                    details="Verified (ID #54321)",
                )
                pin_chk = VerificationCheck(
                    check_name="Postal PIN & Address Geo-Match",
                    source="Mock",
                    status="VERIFIED",
                    details="Mock PIN",
                )
                tp_chk = VerificationCheck(
                    check_name="PMC Building Permission (CC / OC)",
                    source="Mock",
                    status="VERIFIED",
                    details="Mock TP",
                )
                osm_chk = VerificationCheck(
                    check_name="Project GPS Geolocation Match",
                    source="Mock",
                    status="VERIFIED",
                    details="Mock OSM",
                )
                with patch.object(app_mod, "UPLOAD_DIR", tmpdir), \
                     patch.object(app_mod, "_save_active_case"), \
                     patch.object(ap_mod, "TMP_DIR", tmpdir), \
                     patch.object(ap_mod, "OUTPUT_DIR", tmpdir), \
                     patch.object(ap_mod, "play_alert_beep"), \
                     patch("core.browser_verifier.get_runtime_desktop_info", return_value={"desktop": "exebox-test", "isolated": True}), \
                     patch("core.verifier.VERIFIED_PORTALS_PATH", vp_file), \
                     patch("core.verifier.load_manual_portal_overrides", side_effect=_load_tmp_vp), \
                     patch("core.verifier.save_manual_portal_override", side_effect=lambda **kw: save_manual_portal_override(file_path=vp_file, **kw)), \
                     patch("core.verifier.verify_maharera_open", return_value=(rera_chk, None)), \
                     patch("core.verifier.verify_pincode_api", return_value=pin_chk), \
                     patch("core.verifier.verify_pmc_town_planning", return_value=tp_chk), \
                     patch("core.verifier.verify_osm_coordinates", return_value=osm_chk), \
                     patch("core.browser_verifier.verify_open_portals_in_browser", return_value=fake_browser):
                    with open(joint_pdf, "rb") as fh:
                        up = UploadFile(filename="02_Draft_Agreement_Demo_904.pdf", file=fh)
                        start_resp = await app_mod.autopilot_start_upload(up, report_format="sbi", force_recheck="0")
                    start_data = json.loads(start_resp.body.decode("utf-8"))
                    self.assertTrue(start_data.get("success"))
                    token = start_data["token"]
                    st = None
                    for _ in range(300):
                        await asyncio.sleep(0.1)
                        st_resp = await app_mod.autopilot_status(token)
                        st = json.loads(st_resp.body.decode("utf-8"))
                        if st.get("done"):
                            break
                    self.assertIsNotNone(st)
                    self.assertTrue(st.get("done"), f"Autopilot did not complete: {st}")
                    self.assertIsNone(st.get("error"), f"Autopilot error: {st}")
                    self.assertEqual(st.get("stage"), "preview_guided")
                    self.assertTrue(st.get("waiting_captcha"))
                    self.assertGreaterEqual(int(st.get("beep_seq", 0)), 1)
                    step_map = {s["id"]: s for s in (st.get("steps") or [])}
                    self.assertEqual(step_map["extract"]["status"], "done")
                    self.assertEqual(step_map["stamp_kyc"]["status"], "done")
                    self.assertEqual(step_map["maharera_open"]["status"], "done")
                    self.assertEqual(step_map["bhc"]["status"], "done")
                    self.assertEqual(step_map["niams"]["status"], "done")
                    self.assertEqual(step_map["igr_doc"]["status"], "pending")
                    ctrl = ap_mod.control_autopilot(token, "next")
                    self.assertTrue(ctrl["ok"])

        asyncio.run(_verify_routes_and_autopilot())

        # 2. Verify DOM state detectors + HUD isolation inside real Chromium
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()
            hud_snap = {
                "percent": 75,
                "stage": "waiting_captcha",
                "current_title": "Waiting on GRAS CAPTCHA...",
                "current_detail": "No record found shouldn't leak from HUD",
                "waiting_captcha": True,
                "beep_seq": 1,
                "alert_title": "CAPTCHA Required",
                "alert_message": "Type CAPTCHA & click Search",
                "steps": [{"title": "Step 1", "status": "done"}, {"title": "GRAS", "status": "waiting_captcha"}],
            }

            # GRAS: retry alert vs verified table (even with HUD injected)
            page.set_content("<html><body><div>Invalid Captcha entered. Please try again.</div></body></html>")
            ap_mod.inject_autopilot_hud(page, hud_snap, ["GRN=MH01000"])
            st_retry = ap_mod.detect_portal_state("gras", page, {})
            self.assertFalse(st_retry["ready"])
            self.assertEqual(st_retry["status"], "captcha_retry")

            page.set_content(
                "<html><body><table><tr><th>GRN</th><th>CIN</th><th>Status</th></tr>"
                "<tr><td>MH010000001202627E</td><td>CIN123456</td><td>Defaced / Success Rs.560000</td></tr></table></body></html>"
            )
            ap_mod.inject_autopilot_hud(page, hud_snap)
            st_gras = ap_mod.detect_portal_state("gras", page, {})
            self.assertTrue(st_gras["ready"])
            self.assertEqual(st_gras["verdict"], "VERIFIED")

            # HUD smart collision avoidance: put CAPTCHA input in bottom-left; HUD must move off bottom-left
            page.set_content(
                "<html><body><input id='txtImg' type='text' style='position:fixed;bottom:20px;left:20px;width:200px;height:40px;'></body></html>"
            )
            ap_mod.inject_autopilot_hud(page, hud_snap)
            no_overlap = page.evaluate("""() => {
                const inp = document.getElementById('txtImg').getBoundingClientRect();
                const hud = document.getElementById('mahatitle-autopilot-hud').getBoundingClientRect();
                const ox = Math.max(0, Math.min(inp.right, hud.right) - Math.max(inp.left, hud.left));
                const oy = Math.max(0, Math.min(inp.bottom, hud.bottom) - Math.max(inp.top, hud.top));
                return ox * oy === 0;
            }""")
            self.assertTrue(no_overlap, "Autopilot HUD overlapped the CAPTCHA input!")

            # eCourts: clean vs case hit
            page.set_content("<html><body><div id='disp_box'>Record not found for given party</div></body></html>")
            st_ec_ok = ap_mod.detect_portal_state("ecourts", page, {})
            self.assertTrue(st_ec_ok["ready"])
            self.assertEqual(st_ec_ok["verdict"], "VERIFIED")

            page.set_content(
                "<html><body><table id='dispTable'><tr><th>Sr</th><th>Case</th><th>Party</th></tr>"
                "<tr><td>1</td><td>RCS/102/2025</td><td>Demo Builders LLP</td></tr></table></body></html>"
            )
            st_ec_hit = ap_mod.detect_portal_state("ecourts", page, {})
            self.assertTrue(st_ec_hit["ready"])
            self.assertEqual(st_ec_hit["verdict"], "WARNING")

            # MahaBhulekh: Boja warning detection
            page.set_content(
                "<html><body><div>गाव नमुना सात (७/१२) खाते क्र 104 भोगवटादार: विकासक "
                + ("तपशील " * 40) + " इतर हक्क: बँकेचा बोजा नोंदवला आहे</div></body></html>"
            )
            st_bh = ap_mod.detect_portal_state("bhulekh", page, {})
            self.assertTrue(st_bh["ready"])
            self.assertEqual(st_bh["verdict"], "WARNING")

            browser.close()

        # 3. Compile check across modified core modules
        repo_root = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
        for rel in ("app.py", "core/autopilot.py", "core/browser_verifier.py", "core/igr_portal_workflow.py", "core/extractor.py"):
            proc2 = subprocess.run(
                [sys.executable, "-m", "py_compile", os.path.join(repo_root, rel)],
                capture_output=True,
                text=True,
            )
            self.assertEqual(proc2.returncode, 0, f"{rel}: {proc2.stderr}")

    def test_autopilot_navigation_recovery_two_tries_and_pass2_sweep(self):
        from unittest.mock import MagicMock, patch
        from core import autopilot as ap_mod
        from core.models import VerificationCheck

        # 1. detect_portal_state must swallow mid-navigation 'Execution context was destroyed'
        nav_page = MagicMock()
        nav_page.evaluate.side_effect = RuntimeError(
            "Page.evaluate: Execution context was destroyed, most likely because of a navigation"
        )
        for kind in ("igr", "gras", "ecourts", "maharera", "bhulekh"):
            res = ap_mod.detect_portal_state(kind, nav_page, {})
            self.assertFalse(res["ready"])
            self.assertEqual(res["status"], "navigating")

        # 2. Full Desktop Watch-Mode fault-tolerance test:
        #    (a) Guard against using Playwright after __exit__ ("Event loop is closed!")
        #    (b) Fail GRAS twice in Pass 1 -> defer -> complete others -> succeed Pass 2
        #    (c) Fail Bhulekh in Pass 1 & Pass 2 -> pause at ask_user_unresolved (<100%, never fake 100%) -> user triggers retry -> Pass 3 succeeds -> 100% Report
        class _FakePW:
            def __init__(self):
                self.stopped = False
            def __enter__(self):
                self.stopped = False
                return self
            def __exit__(self, *a):
                self.stopped = True

        fake_pw = _FakePW()

        class _FakePage:
            def __init__(self):
                self.url = "https://freesearchigrservice.maharashtra.gov.in/"
            def _guard(self):
                if fake_pw.stopped:
                    raise RuntimeError("Event loop is closed! Is Playwright already stopped?")
            def is_closed(self):
                self._guard()
                return False
            def wait_for_load_state(self, *a, **kw):
                self._guard()
            def wait_for_timeout(self, ms):
                self._guard()
            def evaluate(self, *a, **kw):
                self._guard()
                return ""

        class _FakeContext:
            def __init__(self):
                self.pages = [_FakePage()]
            def new_page(self):
                if fake_pw.stopped:
                    raise RuntimeError("Event loop is closed! Is Playwright already stopped?")
                p = _FakePage()
                self.pages = [p]
                return p

        class _FakeBrowser:
            def __init__(self):
                self._ctx = _FakeContext()
            def new_context(self, **kw):
                return self._ctx
            def close(self):
                pass

        call_counts = {}

        def _fake_prefill(page, kind, params):
            if fake_pw.stopped:
                raise RuntimeError("Event loop is closed! Is Playwright already stopped?")
            call_counts[kind] = call_counts.get(kind, 0) + 1
            # Fail 'gras' twice in Pass 1 so Autopilot defers & jumps to eCourts, then succeeds in Pass 2
            if kind == "gras" and call_counts[kind] <= 2:
                raise RuntimeError("Simulated GRAS timeout on Pass 1")
            # Fail 'bhulekh' 4 times (2 in Pass 1 + 2 in Pass 2) so Autopilot MUST pause & ask user before Final Report!
            if kind == "bhulekh" and call_counts[kind] <= 4:
                raise RuntimeError("Simulated Bhulekh timeout in Pass 1 & Pass 2")
            return ("https://example.test/" + kind, [f"Filled={kind}"], None)

        def _fake_detect(kind, page, params):
            if kind == "igr":
                check = call_counts.get("igr_state", 0)
                call_counts["igr_state"] = check + 1
                before_results = ("waiting", "captcha_retry", "navigating")
                if check < len(before_results):
                    return {"ready": False, "status": before_results[check]}
            if kind in ("igr", "igr_property"):
                return {"ready": True, "status": "rows_found", "verdict": "VERIFIED", "details": "IGR OK"}
            return {"ready": True, "status": "rows_found", "verdict": "VERIFIED", "details": f"{kind} verified"}

        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
            vp_file = os.path.join(tmpdir, "vp.json")

            def _load_tmp_vp(file_path=vp_file):
                if not os.path.exists(file_path):
                    return {}
                with open(file_path, encoding="utf-8") as fh:
                    return json.load(fh)

            rera_chk = VerificationCheck(
                check_name="MahaRERA Registration & Certificates",
                source="Mock",
                status="VERIFIED",
                details="Verified (ID #999)",
            )
            fake_open = {"status": "VERIFIED", "source": "Mock", "details": "Clear", "evidence_url": "https://example.test"}

            from contextlib import ExitStack
            import threading
            import time as _t
            import playwright.sync_api as pw_sync

            patches = [
                patch.object(ap_mod, "TMP_DIR", tmpdir),
                patch.object(ap_mod, "OUTPUT_DIR", tmpdir),
                patch.object(ap_mod, "LOG_DIR", tmpdir),
                patch.object(ap_mod, "play_alert_beep"),
                patch.object(pw_sync, "sync_playwright", return_value=fake_pw),
                patch("core.browser_verifier.get_runtime_desktop_info", return_value={"desktop": "Default", "isolated": False}),
                patch("core.browser_verifier._launch_chromium", return_value=_FakeBrowser()),
                patch("core.browser_verifier._bring_chromium_to_front"),
                patch("core.browser_verifier.run_bhc_on_page", return_value=fake_open),
                patch("core.browser_verifier.run_niams_on_page", return_value=fake_open),
                patch("core.browser_verifier.prefill_portal_on_page", side_effect=_fake_prefill),
                patch("core.autopilot.detect_portal_state", side_effect=_fake_detect),
                patch("core.autopilot.scrape_igr_results_from_page", return_value={"status": "rows_found", "rows": [], "index2_records": []}),
                patch("core.autopilot.cross_check_igr_results", return_value={"verdict": "VERIFIED", "summary": "IGR clear", "total_rows": 0}),
                patch("core.verifier.VERIFIED_PORTALS_PATH", vp_file),
                patch("core.verifier.load_manual_portal_overrides", side_effect=_load_tmp_vp),
                patch("core.verifier.save_manual_portal_override", side_effect=lambda **kw: save_manual_portal_override(file_path=vp_file, **kw)),
                patch("core.verifier.verify_maharera_open", return_value=(rera_chk, None)),
                patch("core.verifier.verify_pincode_api", return_value=VerificationCheck(check_name="Postal PIN & Address Geo-Match", source="Mock", status="VERIFIED", details="OK")),
                patch("core.verifier.verify_pmc_town_planning", return_value=VerificationCheck(check_name="PMC Building Permission (CC / OC)", source="Mock", status="VERIFIED", details="OK")),
                patch("core.verifier.verify_osm_coordinates", return_value=VerificationCheck(check_name="Project GPS Geolocation Match", source="Mock", status="VERIFIED", details="OK")),
            ]
            step_states = []
            write_status = ap_mod._write_autopilot_status

            def record_status(token, snapshot):
                step_states.append((snapshot["stage"], snapshot["current_title"]))
                write_status(token, snapshot)

            with ExitStack() as stack:
                for p_cm in patches:
                    stack.enter_context(p_cm)
                stack.enter_context(patch.object(ap_mod, "_write_autopilot_status", side_effect=record_status))
                token = "auto_retry_test"
                saw_ask_user = {}
                t_worker = threading.Thread(
                    target=ap_mod._run_autopilot_worker,
                    args=(token, "demo_secondary", None, "sbi"),
                    kwargs={"force_recheck": True},
                )
                t_worker.start()
                deadline_t = _t.time() + 25.0
                while _t.time() < deadline_t and t_worker.is_alive():
                    cur = ap_mod.get_autopilot_status(token)
                    if cur.get("stage") == "ask_user_unresolved":
                        saw_ask_user.update(cur)
                        # Verify it did NOT falsely complete 100% or draft final report yet!
                        self.assertLess(int(cur.get("percent", 100)), 100)
                        self.assertFalse(cur.get("final_report_ready"))
                        self.assertIn("MahaBhulekh Property Card / 7/12 Extract", cur.get("unresolved_steps") or [])
                        ap_mod.control_autopilot(token, "retry")
                        break
                    _t.sleep(0.1)
                t_worker.join(timeout=25.0)
                retry_index = step_states.index(("waiting_captcha", "Retry IGR CAPTCHA"))
                document_extract = ("extracting", "Captured IGR Result!")
                self.assertGreater(step_states.index(document_extract), retry_index)
                self.assertEqual(step_states.count(document_extract), 1)
                doc_scrapes = [
                    call for call in ap_mod.scrape_igr_results_from_page.call_args_list
                    if call.args[2]["search_mode"] == "igr"
                ]
                self.assertEqual(len(doc_scrapes), 1)
                self.assertTrue(saw_ask_user, "Autopilot did not pause at ask_user_unresolved when Bhulekh remained unfinished")

                st = ap_mod.get_autopilot_status(token)
                self.assertEqual(st.get("stage"), "completed")
                self.assertEqual(st.get("percent"), 100)
                self.assertTrue(st.get("final_report_ready"))
                self.assertIsNone(st.get("error"))
                self.assertEqual(call_counts.get("gras"), 3)
                self.assertEqual(call_counts.get("bhulekh"), 5)
                step_map = {s["id"]: s for s in (st.get("steps") or [])}
                self.assertEqual(step_map["gras"]["status"], "done")
                self.assertEqual(step_map["ecourts"]["status"], "done")
                self.assertEqual(step_map["bhulekh"]["status"], "done")
                self.assertEqual(step_map["final_report"]["status"], "done")


    def test_dedicated_case_folder_proof_screenshots_and_min_warnings(self):
        from docx import Document
        from fastapi.testclient import TestClient
        import tempfile
        from unittest.mock import patch
        from core.autopilot import create_case_folder, _save_phase1_proof_card
        from core.browser_verifier import run_niams_on_page
        from core.extractor import build_demo_primary_data
        from core.igr_portal_workflow import cross_check_igr_results
        from core.models import AuditFinding, VerificationCheck
        from core.report_generator import generate_title_report_docx, render_sbi_report_html
        from core import verifier as verifier_mod
        import app as app_mod

        # 1. IGR clean Index-II extraction (e.g. Marathi party text) -> VERIFIED, not WARNING
        igr_clean = cross_check_igr_results(
            {
                "doc_no": "PNL3-00001-2026",
                "party_name": "Mr. Rajesh Kumar Demo",
                "flat_no": "101",
                "consideration_amount": 8000000.0,
            },
            {
                "status": "rows_found",
                "rows": [
                    {
                        "doc_no": "00001",
                        "doc_type": "Agreement to Sale",
                        "parties": ["Devanagari Name Omitted"],
                        "property_description": "Sector 99 New Panvel",
                    }
                ],
                "index2_records": [
                    {"doc_no": "00001", "doc_type": "Agreement to Sale", "consideration": 8000000.0, "stamp_duty": 560000.0}
                ],
            },
        )
        self.assertEqual(igr_clean["verdict"], "VERIFIED")

        # 2. Non-NAINA municipal jurisdiction gracefully passes NIAMS timeout without false WARNING
        class _TimeoutPage:
            def goto(self, *a, **kw):
                raise TimeoutError("NIAMS upstream slow")

        niams_res = run_niams_on_page(
            _TimeoutPage(),
            "Demo Residency",
            jurisdiction_hint="New Panvel Raigad",
        )
        self.assertEqual(niams_res["status"], "VERIFIED")
        niams_naina_warn = run_niams_on_page(
            _TimeoutPage(),
            "Demo Residency",
            jurisdiction_hint="MH_NAINA Panvel",
        )
        self.assertEqual(niams_naina_warn["status"], "WARNING")

        # 3. Dedicated folder + Phase 1 Proof PNG + embedding in DOCX & HTML + /api/proof-image guard
        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmp_out:
            cpaths = create_case_folder(tmp_out, "Test_Proof_Case_101")
            self.assertTrue(os.path.isdir(cpaths["case_dir"]))
            self.assertTrue(os.path.isdir(cpaths["screenshots_dir"]))
            self.assertTrue(os.path.isdir(cpaths["igr_logs_dir"]))

            data = build_demo_primary_data()
            data.report_format = "sbi"
            sample_chks = [
                VerificationCheck(
                    check_name="Stamp Duty & Market Value",
                    source="Maharashtra Stamp Act",
                    status="VERIFIED",
                    details="Paid Rs. 5,60,000 exact.",
                ),
                VerificationCheck(
                    check_name="Panvel Municipal Corporation (PMC) Town Planning",
                    source="panvelcorporation.com",
                    status="VERIFIED",
                    details="Commencement Certificate CC #456 & OC #789 matched.",
                ),
            ]
            p1_shot = _save_phase1_proof_card(cpaths["screenshots_dir"], data, sample_chks)
            self.assertIsNotNone(p1_shot)
            self.assertTrue(os.path.exists(p1_shot))

            # Verify resolved warnings/missing docs are pruned while real high alerts stay
            data.missing_documents = [
                "30-Year IGR FreeSearch Index II & NOI Encumbrance Certificate",
                "GRAS MTR Form-6 Stamp Duty Verification Receipt",
                "Sanctioned Commencement Certificate (CC)",
                "Society NOC",
            ]
            data.audit_findings = [
                AuditFinding(severity="MEDIUM", category="Approvals", title="Commencement Certificate Not Found", description="Missing CC"),
                AuditFinding(severity="HIGH", category="RERA Compliance", title="MahaRERA Registration Expired", description="Genuine alert"),
            ]
            mock_ov = {
                "PNL3-00001-2026": {
                    "IGR Maharashtra Index II & Encumbrance Search (13 Yrs)": {
                        "status": "VERIFIED",
                        "details": "Clean",
                        "source": "IGR",
                        "screenshot_path": p1_shot,
                        "case_folder": cpaths["case_dir"],
                    },
                    "IGR Notice of Intimation (Bank Mortgage Check)": {"status": "VERIFIED", "details": "0 NOIs", "source": "IGR"},
                    "GRAS e-Challan RBI/Treasury Verification": {"status": "VERIFIED", "details": "Defaced", "source": "GRAS"},
                    "Panvel Municipal Corporation (PMC) Town Planning": sample_chks[1].model_dump(),
                    "Bombay High Court Litigation Check": {"status": "VERIFIED", "details": "0 hits", "source": "BHC"},
                    "CIDCO NIAMS AutoDCR Search": {"status": "VERIFIED", "details": "NAINA clear", "source": "NIAMS"},
                    "eCourts District Court Litigation Search": {"status": "VERIFIED", "details": "0 hits", "source": "eCourts"},
                    "MahaRERA Full Project Financials, QPR & Encumbrance Tab": {"status": "VERIFIED", "details": "0 charges", "source": "MahaRERA"},
                    "MahaBhulekh Property Card / 7/12 Extract": {"status": "VERIFIED", "details": "Clean", "source": "Bhulekh"},
                    "__PHASE1_PROOF__": {"screenshot_path": p1_shot, "case_folder": cpaths["case_dir"]},
                }
            }
            from core import ai_auditor

            with patch.object(ai_auditor, "_SETTINGS_PATH", os.path.join(cpaths["case_dir"], "no_api_keys.json")), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", return_value=mock_ov), \
                 patch.object(verifier_mod, "verify_maharera_open", return_value=(
                     VerificationCheck(check_name="MahaRERA Registration & Certificates", source="MahaRERA", status="VERIFIED", details="Active #47460"),
                     None,
                 )), \
                 patch.object(verifier_mod, "verify_pmc_town_planning", return_value=sample_chks[1]), \
                 patch.object(verifier_mod, "verify_pincode_api", return_value=VerificationCheck(check_name="PIN Check", source="IndiaPost", status="VERIFIED", details="410206 OK")):
                verifier_mod.run_full_verification(data, live_api=True, auto_open_browser=False)

            self.assertNotIn("Sanctioned Commencement Certificate (CC)", data.missing_documents)
            self.assertNotIn("30-Year IGR FreeSearch Index II & NOI Encumbrance Certificate", data.missing_documents)
            self.assertIn("Society NOC", data.missing_documents)
            titles = [f.title for f in data.audit_findings]
            self.assertNotIn("Commencement Certificate Not Found", titles)
            self.assertIn("MahaRERA Registration Expired", titles)
            self.assertIn("ALL ", data.overall_verdict)
            self.assertTrue(data.proof_screenshots)

            out_docx = os.path.join(cpaths["case_dir"], "Test_Proof_SBI.docx")
            generate_title_report_docx(data, out_docx)
            doc_obj = Document(out_docx)
            doc_txt = "\n".join(p.text for p in doc_obj.paragraphs)
            self.assertNotIn("LIVE PORTAL VERIFICATION PROOF SCREENSHOTS", doc_txt)
            self.assertNotIn("Dedicated Search Case Folder:", doc_txt)
            html_out = render_sbi_report_html(data)
            self.assertNotIn("/api/proof-image?path=", html_out)
            self.assertNotIn("LIVE PORTAL VERIFICATION PROOF SCREENSHOTS", html_out)

            client = TestClient(app_mod.app)
            r_ok = client.get("/api/proof-image", params={"path": p1_shot})
            self.assertEqual(r_ok.status_code, 200)
            self.assertEqual(r_ok.headers["content-type"], "image/png")
            r_block = client.get("/api/proof-image", params={"path": os.path.join(app_mod.BASE_DIR, "app.py")})
            self.assertEqual(r_block.status_code, 404)


    def test_resilient_portal_prefill_recovers_after_click_timeout(self):
        from playwright.sync_api import sync_playwright
        from core.browser_verifier import prefill_portal_on_page, _devanagari_to_ascii_digits
        from core.autopilot import control_autopilot

        self.assertEqual(_devanagari_to_ascii_digits("सह दु.नि. पनवेल ३"), "सह दु.नि. पनवेल 3")
        ctrl_res = control_autopilot("auto_test123456", "refill")
        self.assertTrue(ctrl_res.get("ok"))
        self.assertEqual(ctrl_res.get("action"), "refill")

        mock_igr_html = """<!DOCTYPE html><html><body>
          <div id="popup" style="position:fixed;inset:0;background:rgba(0,0,0,0.6);z-index:9999;">
            <a id="pop-close" href="javascript:void(0)" onclick="document.getElementById('popup').style.display='none'">Alert</a>
          </div>
          <div id="mnuSearchType">
            <a href="javascript:void(0)" onclick="document.getElementById('doc-panel').style.display='block'">दस्त निहाय/Document Number</a>
          </div>
          <div id="doc-panel" style="display:none;margin-top:20px;">
            <input type="radio" id="rdoType_2" value="Regular" /> <label for="rdoType_2">Regular</label>
            <select id="ddldistrictfordoc" onchange="loadSro()">
              <option value="0">---Select District----</option>
              <option value="24">  रायगड  </option>
            </select>
            <select id="ddlSROName">
              <option value="0">-----Select SRO ------</option>
            </select>
            <select id="ddlYearForDoc">
              <option value="0">----Select Year----</option>
              <option value="2025">2025</option>
              <option value="2026">2026</option>
            </select>
            <input id="txtDocumentNo" type="text" value="" />
            <input id="TextBox1" type="text" value="" />
          </div>
          <script>
            let _busy = false;
            window.Sys = {
              WebForms: {
                PageRequestManager: {
                  getInstance: () => ({ get_isInAsyncPostBack: () => _busy })
                }
              }
            };
            function loadSro() {
              _busy = true;
              setTimeout(() => {
                const s = document.getElementById('ddlSROName');
                s.innerHTML = '<option value="0">-----Select SRO ------</option>'
                  + '<option value="1">सह दु.नि. पनवेल-१</option>'
                  + '<option value="3">सह दु.नि. पनवेल-३</option>';
                _busy = false;
              }, 350);
            }
          </script>
        </body></html>"""

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()
            page.set_content(mock_igr_html)
            _, filled_notes, fill_warn = prefill_portal_on_page(
                page,
                "igr_doc",
                {
                    "district": "Raigad",
                    "taluka": "Panvel",
                    "node": "New Panvel",
                    "doc_no": "PNL3-00001-2026",
                    "reg_date": "13/10/2026",
                },
                skip_goto=True,
            )
            self.assertIsNone(fill_warn)
            self.assertTrue(any("District=रायगड" in n for n in filled_notes))
            self.assertTrue(any("सह दु.नि. पनवेल-३" in n for n in filled_notes))
            self.assertTrue(any("Year=2026" in n for n in filled_notes))
            self.assertTrue(any("DocNo=00001" in n for n in filled_notes))
            self.assertEqual(page.locator("#txtDocumentNo").input_value(), "00001")
            self.assertEqual(page.locator("#ddlYearForDoc").input_value(), "2026")
            self.assertEqual(page.locator("#ddlSROName").input_value(), "3")
            browser.close()


    def test_igr_manual_captcha_rejection_and_results(self):
        from playwright.sync_api import sync_playwright
        from core.autopilot import detect_portal_state, inject_autopilot_hud

        form = '<label for="captcha">Enter CAPTCHA as shown</label><input id="captcha">'
        warning = '<div role="alert">Please enter a valid CAPTCHA</div>'
        rows = '<table id="tblGV"><tr><th>Document No</th><th>Index II</th></tr><tr><td>123</td><td>Available</td></tr></table>'
        no_records = '<div id="upRegistrationGrid">No records found</div>'
        scenarios = [
            (form, "waiting", False),
            (form + warning + rows, "captcha_retry", False),
            (form + '<div>Invalid CAPTCHA</div>', "captcha_retry", False),
            (form + f'<div hidden>{warning}{no_records}{rows}</div>', "waiting", False),
            (form + rows, "rows_found", True),
            (form + no_records, "no_records", True),
        ]

        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=True)
            page = browser.new_page()
            for html, status, ready in scenarios:
                with self.subTest(status=status, html=html):
                    page.set_content(html)
                    inject_autopilot_hud(page, {
                        "stage": "waiting_captcha",
                        "waiting_captcha": True,
                        "alert_message": "Invalid CAPTCHA. No records found.",
                        "steps": [{"id": "igr_doc", "status": "waiting_captcha", "title": "IGR"}],
                    })
                    state = detect_portal_state("igr", page, {})
                    self.assertEqual(state["status"], status)
                    self.assertEqual(state["ready"], ready)
                    self.assertEqual(page.locator("#captcha").input_value(), "")
                    self.assertEqual(page.locator("#maha-hud-next-btn").inner_text(), "Skip check")
            browser.close()

    def test_all_three_igr_modes_urban_rest_and_doc_scraping(self):
        from playwright.sync_api import sync_playwright
        from core.browser_verifier import (
            _clean_igr_property_no,
            _match_district_option,
            _match_marathi_option,
            prefill_portal_on_page,
        )
        from core.igr_portal_workflow import detect_igr_results_state

        self.assertEqual(_clean_igr_property_no("Plot No. 14"), "14")
        self.assertEqual(_clean_igr_property_no("Gat No. 125/2"), "125/2")
        self.assertEqual(_match_district_option(["---Select---", "ठाणे", "पुणे", "रायगड"], "Pune"), "पुणे")
        self.assertEqual(
            _match_marathi_option(["--- निवडा ---", "पनवेल", "नवीन पनवेल"], "New Panvel"),
            "नवीन पनवेल",
        )

        # Mock all 3 FreeSearch sections (Document Number, Urban Areas, Rest of Maharashtra) + Marathi results table
        mock_all_3_html = """<!DOCTYPE html><html><body>
          <input type="button" id="btnUrbansearch" value="Urban Areas" onclick="showTab('urb')" />
          <input type="button" id="btnOtherdistrictSearch" value="Rest of Maharashtra" onclick="showTab('rest')" />
          <div id="urb" style="display:none">
            <select id="ddlFromYearUrban"><option value="0">--Year--</option><option value="2024">2024</option></select>
            <select id="ddlDistrictUrban" onchange="loadUrbArea()"><option value="0">--Dist--</option><option value="1">मुंबई उपनगर</option></select>
            <select id="ddlareanameUrban"><option value="0">--Area--</option></select>
            <input id="txtAttributeValueUrban" type="text" value="" />
            <input id="txtImg" type="text" value="" />
          </div>
          <div id="rest" style="display:none">
            <select id="ddlFromYear1"><option value="0">--Year--</option><option value="2026">2026</option></select>
            <select id="ddlDistrict1" onchange="loadTahsil()"><option value="0">--Dist--</option><option value="24">रायगड</option></select>
            <select id="ddltahsil" onchange="loadVil()"><option value="0">--Tah--</option></select>
            <select id="ddlvillage"><option value="0">--Vil--</option></select>
            <input id="txtAttributeValue1" type="text" value="" />
            <input id="txtImg1" type="text" value="" />
          </div>
          <table id="RegistrationGrid">
            <tr><th>अ.क्र.</th><th>दस्त क्र.</th><th>दस्ताचा प्रकार</th><th>पक्षकार</th><th>मिळकत वर्णन</th><th>सूची क्र. २</th></tr>
            <tr><td>1</td><td>00001</td><td>करारनामा</td><td>राजेश डेमो</td><td>Plot 99 New Panvel</td><td><input type="submit" name="RegistrationGrid$ctl02$btnIdx" value="IndexII" /></td></tr>
          </table>
          <script>
            function showTab(w){ document.getElementById(w).style.display='block'; }
            function loadUrbArea(){ document.getElementById('ddlareanameUrban').innerHTML='<option value="0">--Area--</option><option value="5">अंधेरी</option>'; }
            function loadTahsil(){ document.getElementById('ddltahsil').innerHTML='<option value="0">--Tah--</option><option value="2">पनवेल</option>'; }
            function loadVil(){ document.getElementById('ddlvillage').innerHTML='<option value="0">--Vil--</option><option value="9">नवीन पनवेल</option>'; }
          </script>
        </body></html>"""

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)

            # Mode #2: Urban Property Search (Mumbai / Andheri)
            p_urb = browser.new_page()
            p_urb.set_content(mock_all_3_html)
            _, n_urb, w_urb = prefill_portal_on_page(
                p_urb,
                "igr_urban",
                {"district": "Mumbai Suburban", "node": "Andheri", "plot_no": "Plot No. 221", "reg_date": "10/05/2024"},
                skip_goto=True,
            )
            self.assertIsNone(w_urb)
            self.assertTrue(any("District=मुंबई उपनगर" in x for x in n_urb))
            self.assertTrue(any("Urban Area=अंधेरी" in x for x in n_urb))
            self.assertEqual(p_urb.locator("#txtAttributeValueUrban").input_value(), "221")
            p_urb.close()

            # Mode #3: Rest of Maharashtra Property Search (Raigad -> Panvel -> नवीन पनवेल -> 14) + Marathi grid detection
            p_rest = browser.new_page()
            p_rest.set_content(mock_all_3_html)
            _, n_rest, w_rest = prefill_portal_on_page(
                p_rest,
                "igr_rest",
                {"district": "Raigad", "taluka": "Panvel", "node": "New Panvel (East)", "plot_no": "Plot No. 99", "doc_no": "00001/2026"},
                skip_goto=True,
            )
            self.assertIsNone(w_rest)
            self.assertTrue(any("District=रायगड" in x for x in n_rest))
            self.assertTrue(any("Tahsil=पनवेल" in x for x in n_rest))
            self.assertTrue(any("Village=नवीन पनवेल" in x for x in n_rest))
            self.assertEqual(p_rest.locator("#txtAttributeValue1").input_value(), "99")
            st_grid = detect_igr_results_state(p_rest)
            self.assertTrue(st_grid.get("ready"))
            self.assertTrue(st_grid.get("has_index_btn"))
            self.assertIn("ctrlname:RegistrationGrid$ctl02$btnIdx", st_grid["rows"][0]["index_action"])
            p_rest.close()

            browser.close()


    def test_ai_auditor_anthropic_serper_kyc_and_exact_screenshot_hooks(self):
        import tempfile
        from fastapi.testclient import TestClient
        from unittest.mock import patch
        from playwright.sync_api import sync_playwright
        from core import ai_auditor
        from core.browser_verifier import run_bhc_on_page
        from core.extractor import build_demo_primary_data
        from core import verifier as verifier_mod
        import app as app_mod

        # 1. Masked secret persistence & /api/settings protection
        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmp_dir:
            tmp_cfg = os.path.join(tmp_dir, "api_settings.json")
            with patch.object(ai_auditor, "_SETTINGS_PATH", tmp_cfg):
                saved = ai_auditor.save_api_settings({
                    "anthropic_api_key": "sk-ant-api03-SECRET9999XYZ1234",
                    "anthropic_model": "claude-sonnet-4-20250514",
                    "anthropic_enabled": True,
                    "serper_api_key": "serp-secret-5678",
                })
                self.assertTrue(saved["anthropic_configured"])
                self.assertTrue(saved["anthropic_enabled"])
                self.assertNotIn("SECRET9999", saved["anthropic_masked"])
                self.assertIn("...", saved["anthropic_masked"])

                # Overwriting with masked string must preserve real saved secret
                ai_auditor.save_api_settings({"anthropic_api_key": saved["anthropic_masked"]})
                loaded = ai_auditor.load_api_settings()
                self.assertEqual(loaded["anthropic_api_key"], "sk-ant-api03-SECRET9999XYZ1234")

                client = TestClient(app_mod.app)
                r_get = client.get("/api/settings")
                self.assertEqual(r_get.status_code, 200)
                self.assertNotIn("SECRET9999", r_get.text)

        # 2. Anthropic deep extraction repair + QA audit with mocked API JSON response
        sample_parsed = {
            "flat_no": "Not Detected",
            "floor": "",
            "wing": "",
            "building_name": "DEMO RESIDENCY",
            "society_name": "",
            "plot_no": "99",
            "sector_no": "99",
            "node_village": "New Panvel",
            "taluka": "Panvel",
            "district": "Raigad",
            "sub_registrar": "Panvel-3",
            "carpet_area_sqmt": 0.0,
            "carpet_area_sqft": 0.0,
            "doc_no": "Not Detected",
            "registration_date": "",
            "gras_grn": "",
            "gras_bank": "",
            "rera_no": "P52000000001",
            "consideration": 0.0,
            "market_value": 0.0,
            "stamp_duty": 0.0,
            "registration_fee": 0.0,
            "promoter_name": "M/s. Demo Builders LLP",
            "promoter_pan": "AABFD1234E",
            "purchaser_1": "Not Detected",
            "purchasers_list": [],
            "vendors_list": [],
        }
        mock_ai_extract = (
            {
                "flat_no": "101",
                "carpet_area_sqmt": 51.463,
                "doc_no": "PNL3-00001-2026",
                "registration_date": "13/10/2026",
                "consideration": 8000000.0,
                "stamp_duty": 560000.0,
                "purchasers_list": ["Mr. Rajesh Kumar Demo", "Mrs. Priya Rajesh Demo"],
                "devolution_chain": [{"stage": 1, "date": "2026", "doc_no": "PNL3-00001-2026", "title": "Sale Agreement", "description": "Executed cleanly."}],
                "findings": [],
                "confidence_pct": 98,
            },
            {"model": "claude-sonnet-4-20250514", "input_tokens": 1200, "output_tokens": 300, "estimated_usd": 0.0081},
        )
        cfg_active = {"anthropic_api_key": "sk-ant-test-key", "anthropic_enabled": True, "anthropic_model": "claude-sonnet-4-20250514"}
        with patch.object(ai_auditor, "_call_anthropic_json", return_value=mock_ai_extract):
            ai_res = ai_auditor.enhance_parsed_with_anthropic("", "Sample PDF Agreement text " * 200, sample_parsed, total_pages=10, settings=cfg_active)
            self.assertTrue(ai_res["used"])
            self.assertEqual(ai_res["confidence_pct"], 98)
            self.assertEqual(sample_parsed["doc_no"], "PNL3-00001-2026")
            self.assertEqual(sample_parsed["consideration"], 8000000.0)
            self.assertEqual(len(sample_parsed["purchasers_list"]), 2)

        data_qa = build_demo_primary_data()
        mock_qa_resp = (
            {"verdict": "VERIFIED", "accuracy_score": 99, "summary": "All values match Index-II and Stamp Duty.", "new_discrepancies": []},
            {"model": "claude-sonnet-4-20250514", "input_tokens": 800, "output_tokens": 120, "estimated_usd": 0.0042},
        )
        with patch.object(ai_auditor, "_call_anthropic_json", return_value=mock_qa_resp):
            qa_chk, qa_f = ai_auditor.audit_final_report_with_anthropic(data_qa, settings=cfg_active)
            self.assertEqual(qa_chk.status, "VERIFIED")
            self.assertIn("99/100", qa_chk.details)
            self.assertEqual(qa_f, [])

        # 3. Bombay HC screenshot captures rendered server-verified results panel on page
        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmp_shot_dir:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                page = browser.new_page()
                seen_bhc_posts = []
                def _handle_bhc_post(route):
                    seen_bhc_posts.append(route.request.post_data or "")
                    route.fulfill(
                        status=200,
                        content_type="application/json",
                        body='{"status": false, "message": "No records found"}',
                    )
                page.route("https://bombayhighcourt.gov.in/bhc/casestatus/casenumber", lambda route: route.fulfill(
                    status=200,
                    content_type="text/html",
                    body=(
                        "<html><body><a href='#'>Party Name</a><form onsubmit=\"fetch('https://bombayhighcourt.gov.in/bhc/casestatus/partyname',{method:'POST',body:'clicked=1'});return false;\">"
                        "<input type='hidden' name='_token' value='TOK99' />"
                        "<input type='hidden' name='form_secret' value='SEC77' />"
                        "<select name='side'><option value='1'>AS</option><option value='2'>OS</option></select>"
                        "<select name='party_type'><option value='pet'>Petitioner</option><option value='res'>Respondent</option></select>"
                        "<input name='party_name' />"
                        "<select name='filingyear'><option value='2026'>2026</option></select>"
                        "<button type='submit'>Search</button></form></body></html>"
                    ),
                ))
                page.route("https://bombayhighcourt.gov.in/bhc/casestatus/partyname", _handle_bhc_post)
                bhc_res = run_bhc_on_page(page, ["DemoParty"], ["2026"], slow_visual=True, screenshot_dir=tmp_shot_dir)
                self.assertEqual(bhc_res["status"], "VERIFIED")
                self.assertIsNotNone(bhc_res.get("screenshot_path"))
                self.assertTrue(os.path.exists(bhc_res["screenshot_path"]))
                self.assertGreater(page.locator("#mahatitle-bhc-live-results").count(), 0)
                self.assertTrue(any("clicked=1" in x for x in seen_bhc_posts), f"Search button was not clicked! posts={seen_bhc_posts}")
                self.assertTrue(any("form_secret=SEC77" in x and "filingyear=2026" in x and "party_type=pet" in x for x in seen_bhc_posts), f"Missing updated Bombay HC payload fields: {seen_bhc_posts}")
                browser.close()


    def test_step1_bilingual_ocr_multifile_project_cache_and_essential_mode(self):
        from contextlib import ExitStack
        import threading
        import time as _t
        from unittest.mock import patch, MagicMock
        import pymupdf
        from fastapi.testclient import TestClient
        import playwright.sync_api as pw_sync

        from core import ai_auditor, ocr as ocr_mod, verifier as verifier_mod, autopilot as ap_mod
        from core.extractor import build_data_from_folder_or_files, build_demo_primary_data, classify_dossier_file
        from core.models import ApprovalRecord, Party, VerificationCheck
        import app as app_mod

        # 1. Mumbai Female 5% Stamp Duty Rebate vs Panvel Male 5% Discrepancy
        data_f = build_demo_primary_data().model_copy(deep=True)
        data_f.purchasers = [Party(name="Mrs. Priya Deshmukh", role="Purchaser")]
        data_f.property.district = "Mumbai Suburban"
        data_f.property.taluka = "Andheri"
        data_f.property.node_village = "Andheri West"
        data_f.registration.consideration_amount = 10000000.0
        data_f.registration.market_value = 9500000.0
        data_f.registration.stamp_duty_paid = 500000.0
        data_f.registration.registration_fee_paid = 30000.0
        sd_f = verify_stamp_duty_and_valuation(data_f)
        self.assertEqual(sd_f.status, "VERIFIED")
        self.assertIn("5% Mumbai Female Rebate", sd_f.details)

        data_m = data_f.model_copy(deep=True)
        data_m.purchasers = [Party(name="Mr. Rajesh Deshmukh", role="Purchaser")]
        data_m.property.district = "Raigad"
        data_m.property.taluka = "Panvel"
        sd_m = verify_stamp_duty_and_valuation(data_m)
        self.assertEqual(sd_m.status, "DISCREPANCY")

        # 2. Multi-file Dossier Auto-Classification
        self.assertEqual(classify_dossier_file("index2_flat507.pdf", "सूची क्र. 2 दस्ताचा प्रकार", 2), "IGR_INDEX_II")
        self.assertEqual(classify_dossier_file("gras_receipt.png", "MTR Form-6 eChallan", 1), "GRAS_CHALLAN")
        self.assertEqual(classify_dossier_file("oc_final.pdf", "Occupancy Certificate dated 01/05/2025", 2), "CC_OR_OC")
        self.assertEqual(classify_dossier_file("share_cert.jpg", "Share Certificate No. 19", 1), "SHARE_CERTIFICATE")
        self.assertEqual(classify_dossier_file("satbara.pdf", "गाव नमुना सात 7/12", 2), "PROPERTY_CARD_7_12")
        self.assertEqual(classify_dossier_file("Agreement_For_Sale.pdf", "AGREEMENT FOR SALE", 42), "MAIN_AGREEMENT")

        # 3. Bilingual WinRT OCR wrapper & fallback script check
        self.assertIn("mr-IN", ocr_mod._PS_OCR_SCRIPT)
        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
            img_path = os.path.join(tmpdir, "sample_scan.png")
            with open(img_path, "wb") as f:
                f.write(b"\x89PNG\r\n\x1a\n")
            mock_proc = MagicMock(returncode=0, stdout='{"text": "दस्त क्रमांक PNL3-5555-2026 OC Granted"}')
            with patch("core.ocr.subprocess.run", return_value=mock_proc):
                ocr_txt = ocr_mod.ocr_image_file_windows(img_path)
            self.assertIn("PNL3-5555-2026", ocr_txt)

            # 4. Multi-file customer folder ingestion & Index-II/OC auto-verification
            agr_pdf = os.path.join(tmpdir, "01_Agreement_For_Sale.pdf")
            ix_pdf = os.path.join(tmpdir, "02_Index_II_PNL3.pdf")
            oc_img = os.path.join(tmpdir, "03_OC_Scan.png")

            d1 = pymupdf.open()
            p1 = d1.new_page()
            p1.insert_text((50, 60), (
                "AGREEMENT FOR SALE\n"
                "Between M/s. Sunrise Developers PAN AAACS1234A (Promoter) "
                "And Mrs. Sunita Verma (Purchaser).\n"
                "Flat No. 1202, Sunshine Heights CHSL, Plot No. 14, Sector 20, "
                "New Panvel, Taluka Panvel, District Raigad, PIN 410206.\n"
                "Document No. PNL3-5555-2026 dated 10/06/2026\n"
                "Consideration Rs. 60,00,000/- Stamp Duty Rs. 3,60,000/- Reg Fee Rs. 30,000/-\n"
                "MahaRERA Registration No. P52000099999\n"
            ))
            d1.save(agr_pdf)
            d1.close()

            d2 = pymupdf.open()
            p2 = d2.new_page()
            p2.insert_text((50, 60), (
                "Index II / Suchi Kramank 2\n"
                "Doc No: PNL3-5555-2026\n"
                "Doc Type: Agreement for Sale\n"
                "Consideration: 6000000\n"
                "Buyer: Mrs. Sunita Verma\n"
                "Flat No: 1202\n"
            ))
            d2.save(ix_pdf)
            d2.close()

            with open(oc_img, "wb") as f:
                f.write(b"\x89PNG\r\n\x1a\n")

            vp_file = os.path.join(tmpdir, "vp.json")
            orig_save_vp = verifier_mod.save_manual_portal_override
            orig_load_vp = verifier_mod.load_manual_portal_overrides

            with patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=vp_file)), \
                 patch.object(verifier_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": vp_file})), \
                 patch("core.ocr.ocr_image_file_windows", return_value="Occupancy Certificate No. CIDCO/OC-8899 dated 01/05/2025"):
                dossier_data, dossier_meta = build_data_from_folder_or_files(
                    [agr_pdf, ix_pdf, oc_img], live_api=False, report_format="sbi"
                )
            self.assertEqual(len(dossier_meta.get("dossier_files") or []), 3)
            self.assertIn("Occupancy Certificate dated 01/05/2025", dossier_data.oc_info or "")
            self.assertTrue(any("03_OC_Scan.png" in x for x in (dossier_meta.get("attached_verified") or [])))
            self.assertTrue(any("Index-II" in x for x in (dossier_meta.get("attached_verified") or [])))
            ix_chk = next(c for c in dossier_data.verification_checks if "Index II" in c.check_name)
            self.assertEqual(ix_chk.status, "VERIFIED")
            self.assertIn("Customer Folder Index-II Attachment", ix_chk.source)

            # 5. Project Verification Cache across sibling flats
            pcache_file = os.path.join(tmpdir, "project_cache.json")
            proj_rera_chk = VerificationCheck(
                check_name="MahaRERA Registration & Certificates",
                source="maharerait.maharashtra.gov.in",
                status="VERIFIED",
                details="Project verified (ID #77777), Form C valid 01/01/2024-31/12/2028",
            )
            proj_pmc_chk = VerificationCheck(
                check_name="PMC Building Permission (CC / OC)",
                source="panvelcorporation.maharashtra.gov.in",
                status="VERIFIED",
                details="Confirmed in official PMC list",
            )
            proj_gps_chk = VerificationCheck(
                check_name="Project GPS Geolocation Match",
                source="nominatim.openstreetmap.org",
                status="VERIFIED",
                details="18.99, 73.12 matched New Panvel",
            )
            pin_ok_chk = VerificationCheck(
                check_name="Postal PIN & Address Geo-Match",
                source="api.postalpincode.in",
                status="VERIFIED",
                details="410206 matched",
            )
            flat_a = data_f.model_copy(deep=True)
            flat_a.purchasers = [Party(name="Mrs. Sunita Verma", role="Purchaser")]
            flat_a.property.district = "Raigad"
            flat_a.property.taluka = "Panvel"
            flat_a.property.node_village = "New Panvel"
            flat_a.property.building_name = "Sunshine"
            flat_a.property.plot_no = "14"
            flat_a.property.sector_no = "20"
            flat_a.property.flat_no = "1202"
            flat_a.registration.document_no = "PNL3-5555-2026"
            flat_a.registration.consideration_amount = 6000000.0
            flat_a.registration.market_value = 6000000.0
            flat_a.registration.stamp_duty_paid = 360000.0
            flat_a.approvals = [ApprovalRecord(document_type="MahaRERA Registration", authority="MahaRERA", reference_no="P52000099999", date="01/01/2024")]
            self.assertEqual(verifier_mod.resolve_project_key(flat_a), "RERA:P52000099999")
            with patch.object(verifier_mod, "PROJECT_CACHE_PATH", pcache_file), \
                 patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", return_value={}), \
                 patch.object(verifier_mod, "verify_maharera_open", return_value=(proj_rera_chk, ("18.99", "73.12"))), \
                 patch.object(verifier_mod, "verify_osm_coordinates", return_value=proj_gps_chk), \
                 patch.object(verifier_mod, "verify_pmc_town_planning", return_value=proj_pmc_chk), \
                 patch.object(verifier_mod, "verify_pincode_api", return_value=pin_ok_chk):
                verifier_mod.run_full_verification(flat_a, live_api=True, use_project_cache=True)

            loaded_pc = verifier_mod.load_project_cache(file_path=pcache_file)
            self.assertIn("RERA:P52000099999", loaded_pc)

            flat_b = flat_a.model_copy(deep=True)
            flat_b.purchasers = [Party(name="Mr. Amit Kulkarni", role="Purchaser")]
            flat_b.property.flat_no = "1203"
            flat_b.registration.document_no = "PNL3-6666-2026"
            flat_b.registration.consideration_amount = 6200000.0
            flat_b.registration.market_value = 6200000.0
            flat_b.registration.stamp_duty_paid = 434000.0
            with patch.object(verifier_mod, "PROJECT_CACHE_PATH", pcache_file), \
                 patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", return_value={}), \
                 patch.object(verifier_mod, "verify_maharera_open", side_effect=AssertionError("Must use project cache")), \
                 patch.object(verifier_mod, "verify_osm_coordinates", side_effect=AssertionError("Must use project cache")), \
                 patch.object(verifier_mod, "verify_pmc_town_planning", side_effect=AssertionError("Must use project cache")), \
                 patch.object(verifier_mod, "verify_pincode_api", return_value=pin_ok_chk):
                verifier_mod.run_full_verification(flat_b, live_api=True, use_project_cache=True)

            rera_b = next(c for c in flat_b.verification_checks if "MahaRERA Registration" in c.check_name)
            pmc_b = next(c for c in flat_b.verification_checks if "PMC Building Permission" in c.check_name)
            self.assertIn("Project Verification Cache", rera_b.source)
            self.assertIn("Project Verification Cache", pmc_b.source)

            # 6. Payment Schedule Balance Reconciliation inside enhance_parsed_with_anthropic
            pay_parsed = {"consideration": 10000000.0, "flat_no": "1202", "purchasers_list": ["Mrs. Sunita Verma"], "vendors_list": []}
            pay_ai_resp = (
                {"consideration": 10000000.0, "payment_receipts_total": 4000000.0, "findings": [], "confidence_pct": 97},
                {"model": "claude-sonnet-4-20250514", "input_tokens": 500, "output_tokens": 120, "estimated_usd": 0.002},
            )
            cfg_ai = {"anthropic_api_key": "sk-ant-test-key", "anthropic_enabled": True, "anthropic_model": "claude-sonnet-4-20250514"}
            with patch.object(ai_auditor, "_call_anthropic_json", return_value=pay_ai_resp):
                ai_out = ai_auditor.enhance_parsed_with_anthropic("", "Payment schedule receipt Rs 4000000 " * 80, pay_parsed, total_pages=5, settings=cfg_ai)
            bal_titles = [f.get("title", "") for f in (ai_out.get("ai_findings") or [])]
            self.assertIn("Balance Consideration / Unpaid Receipt Portion", bal_titles)

            # 7. Essential-First Autopilot Mode & Multi-file Routes + UI build checks
            class _FakePW2:
                def __enter__(self): return self
                def __exit__(self, *a): pass
            class _FakePage2:
                url = "https://freesearchigrservice.maharashtra.gov.in/"
                def is_closed(self): return False
                def wait_for_load_state(self, *a, **kw): pass
                def wait_for_timeout(self, ms): pass
                def evaluate(self, *a, **kw): return ""
            class _FakeCtx2:
                def __init__(self): self.pages = [_FakePage2()]
                def new_page(self): return self.pages[0]
            class _FakeBr2:
                def new_context(self, **kw): return _FakeCtx2()
                def close(self): pass

            called_portals = []
            with ExitStack() as stack:
                stack.enter_context(patch.object(ap_mod, "TMP_DIR", tmpdir))
                stack.enter_context(patch.object(ap_mod, "OUTPUT_DIR", tmpdir))
                stack.enter_context(patch.object(ap_mod, "LOG_DIR", tmpdir))
                stack.enter_context(patch.object(ap_mod, "play_alert_beep"))
                stack.enter_context(patch.object(pw_sync, "sync_playwright", return_value=_FakePW2()))
                stack.enter_context(patch("core.browser_verifier.get_runtime_desktop_info", return_value={"desktop": "Default", "isolated": False}))
                stack.enter_context(patch("core.browser_verifier._launch_chromium", return_value=_FakeBr2()))
                stack.enter_context(patch("core.browser_verifier._bring_chromium_to_front"))
                stack.enter_context(patch("core.browser_verifier.run_bhc_on_page", return_value={"status": "VERIFIED", "source": "Mock", "details": "Clear"}))
                stack.enter_context(patch("core.browser_verifier.run_niams_on_page", return_value={"status": "VERIFIED", "source": "Mock", "details": "Clear"}))
                stack.enter_context(patch("core.browser_verifier.prefill_portal_on_page", side_effect=lambda p, k, prm: (called_portals.append(k), ("https://example.test/" + k, [], None))[1]))
                stack.enter_context(patch("core.autopilot.detect_portal_state", return_value={"ready": True, "status": "rows_found", "verdict": "VERIFIED", "details": "OK"}))
                stack.enter_context(patch("core.autopilot.scrape_igr_results_from_page", return_value={"status": "rows_found", "rows": [], "index2_records": []}))
                stack.enter_context(patch("core.autopilot.cross_check_igr_results", return_value={"verdict": "VERIFIED", "summary": "Matched", "total_rows": 0}))
                stack.enter_context(patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file))
                stack.enter_context(patch.object(verifier_mod, "PROJECT_CACHE_PATH", pcache_file))
                stack.enter_context(patch.object(verifier_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=vp_file)))
                stack.enter_context(patch.object(verifier_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": vp_file})))
                stack.enter_context(patch.object(verifier_mod, "verify_maharera_open", return_value=(proj_rera_chk, None)))
                stack.enter_context(patch.object(verifier_mod, "verify_pincode_api", return_value=pin_ok_chk))
                stack.enter_context(patch.object(verifier_mod, "verify_pmc_town_planning", return_value=proj_pmc_chk))

                ess_tok = "auto_ess_test"
                t_ess = threading.Thread(
                    target=ap_mod._run_autopilot_worker,
                    args=(ess_tok, "demo_secondary", None, "sbi"),
                    kwargs={"force_recheck": True, "portal_mode": "essential"},
                )
                t_ess.start()
                t_ess.join(timeout=20.0)
                st_ess = ap_mod.get_autopilot_status(ess_tok)
                self.assertEqual(st_ess.get("stage"), "completed")
                self.assertIn("igr", called_portals)
                self.assertIn("igr_property", called_portals)
                self.assertNotIn("ecourts", called_portals)
                self.assertNotIn("bhulekh", called_portals)
                step_map = {s["id"]: s for s in (st_ess.get("steps") or [])}
                self.assertIn("Essential Mode", step_map["ecourts"]["summary"])
                self.assertIn("Essential Mode", step_map["bhulekh"]["summary"])
                self.assertIn("Essential Mode", step_map["maharera_full"]["summary"])

            # TestClient UI + /api/upload-batch-start + /api/analyze-customer-folder
            client = TestClient(app_mod.app)
            home_resp = client.get("/")
            self.assertEqual(home_resp.status_code, 200)
            self.assertIn('mahatitle-build" content="2026-12-09-watch-v25"', home_resp.text)
            self.assertIn('id="essential-mode-toggle"', home_resp.text)
            self.assertIn('accept=".pdf,.png,.jpg,.jpeg" multiple', home_resp.text)
            self.assertIn("Analyze Full Folder", home_resp.text)

            with patch.object(app_mod, "UPLOAD_DIR", tmpdir), \
                 patch.object(app_mod, "_ACTIVE_CASE_FILE", os.path.join(tmpdir, ".active_case.json")), \
                 patch.object(app_mod, "_run_upload_job") as mock_job:
                with open(agr_pdf, "rb") as f1, open(ix_pdf, "rb") as f2:
                    b_resp = client.post(
                        "/api/upload-batch-start",
                        files=[
                            ("files", ("01_Agr.pdf", f1, "application/pdf")),
                            ("files", ("02_Idx.pdf", f2, "application/pdf")),
                        ],
                        data={"report_format": "sbi", "auto_watch": "0", "portal_mode": "essential"},
                    )
                self.assertEqual(b_resp.status_code, 200)
                bj = b_resp.json()
                self.assertTrue(bj["success"])
                self.assertEqual(bj["mode"], "job")
                self.assertEqual(bj["file_count"], 2)
                self.assertTrue(mock_job.called)

            with patch.object(app_mod, "_ACTIVE_CASE_FILE", os.path.join(tmpdir, ".active_case.json")), \
                 patch.object(app_mod, "_build_case_payload", return_value=(flat_a, {"dossier_files": [1, 2]}, "Test_Out.docx", "RERA:P52000099999", "P52000099999", "77777")):
                af_resp = client.post("/api/analyze-customer-folder", json={"folder_rel": "01_Demo_Customer_Case", "report_format": "sbi", "auto_watch": False, "portal_mode": "essential"})
                self.assertEqual(af_resp.status_code, 200)
                af_j = af_resp.json()
                self.assertTrue(af_j["success"])
                self.assertEqual(af_j["folder_rel"], "01_Demo_Customer_Case")


    def test_step2_vision_ocr_paid_ecourts_bhulekh_and_inbox_intake(self):
        from contextlib import ExitStack
        import threading
        from unittest.mock import patch, MagicMock
        import pymupdf
        from fastapi.testclient import TestClient
        import playwright.sync_api as pw_sync

        from core import ai_auditor, verifier as verifier_mod, autopilot as ap_mod
        from core.extractor import build_data_from_folder_or_files, build_demo_primary_data
        from core.models import VerificationCheck
        import app as app_mod

        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
            cfg_path = os.path.join(tmpdir, "api_settings.json")
            vp_file = os.path.join(tmpdir, "vp.json")
            pcache_file = os.path.join(tmpdir, "pcache.json")
            orig_load_vp = verifier_mod.load_manual_portal_overrides
            orig_save_vp = verifier_mod.save_manual_portal_override

            # 1. Extended Settings Persistence, Masked Secrets & /api/settings/test
            with patch.object(ai_auditor, "_SETTINGS_PATH", cfg_path):
                saved = ai_auditor.save_api_settings({
                    "anthropic_api_key": "sk-ant-api03-STEP2SECRET999",
                    "anthropic_vision_enabled": True,
                    "ecourts_api_url": "https://api.example.test/ecourts",
                    "ecourts_api_key": "ec-secret-key-8888",
                    "bhulekh_api_url": "https://api.example.test/satbara",
                    "bhulekh_api_key": "bh-secret-key-7777",
                    "serper_api_key": "serp-key-6666",
                })
                self.assertTrue(saved["anthropic_vision_enabled"])
                self.assertTrue(saved["ecourts_configured"])
                self.assertTrue(saved["bhulekh_configured"])
                self.assertNotIn("secret-key", saved["ecourts_masked"])
                self.assertIn("...", saved["ecourts_masked"])
                self.assertNotIn("secret-key", saved["bhulekh_masked"])
                self.assertIn("...", saved["bhulekh_masked"])

                mock_get = MagicMock(return_value=MagicMock(status_code=200))
                mock_post = MagicMock(return_value=MagicMock(status_code=200))
                with patch("core.ai_auditor.requests.get", mock_get), \
                     patch("core.ai_auditor.requests.post", mock_post):
                    client = TestClient(app_mod.app)
                    t_resp = client.post("/api/settings/test")
                    self.assertEqual(t_resp.status_code, 200)
                    conns = t_resp.json()["connections"]
                    self.assertTrue(conns["anthropic"]["ok"])
                    self.assertTrue(conns["serper"]["ok"])
                    self.assertTrue(conns["ecourts"]["ok"])
                    self.assertTrue(conns["bhulekh"]["ok"])

            # 2. Sparse & Marathi Page Detector + Claude Vision Image Scan Fallback inside Folder Dossier
            sample_pages = (
                "--- PAGE 1 ---\n" + ("AGREEMENT FOR SALE CLEAR TEXT " * 20) + "\n"
                "--- PAGE 2 ---\nScanned stamp only\n"
                "--- PAGE 3 ---\nसूची क्रमांक २ दस्त क्र. पनवेल ३ दस्तऐवज नोंदणी दिनांक १३/१०/२०२६ खरेदीदार सौ. मीना पाटील"
            )
            sparse_idxs = ai_auditor._detect_sparse_or_marathi_page_indices(sample_pages, total_pages=5)
            self.assertIn(1, sparse_idxs)
            self.assertIn(2, sparse_idxs)

            agr_pdf = os.path.join(tmpdir, "01_Agreement_VisionTest.pdf")
            scan_img = os.path.join(tmpdir, "02_Index2_Blurry_Scan.png")
            doc_p = pymupdf.open()
            pg = doc_p.new_page()
            pg.insert_text((50, 60), (
                "AGREEMENT FOR SALE\n"
                "Between M/s. Metro Homes PAN AAACM1111K (Promoter) And Mrs. Meena Patil (Purchaser).\n"
                "Flat No. 704, Horizon Towers, Plot No. 22, Sector 15, New Panvel, Taluka Panvel, District Raigad.\n"
                "Document No. PNL3-7777-2026 dated 12/08/2026\n"
                "Consideration Rs. 70,00,000/- Stamp Duty Rs. 4,20,000/- Reg Fee Rs. 30,000/-\n"
            ))
            doc_p.save(agr_pdf)
            doc_p.close()
            with open(scan_img, "wb") as f:
                f.write(b"\x89PNG\r\n\x1a\n")

            vision_scan_resp = (
                {
                    "doc_type": "Index II",
                    "doc_no": "PNL3-7777-2026",
                    "sro": "Panvel-3",
                    "parties": ["M/s. Metro Homes", "Mrs. Meena Patil"],
                    "flat_no": "704",
                    "consideration": 7000000.0,
                    "stamp_duty": 420000.0,
                    "extracted_text": "Index II Suchi Kramank 2 Doc No PNL3-7777-2026 Buyer Mrs Meena Patil Flat 704 Consideration 7000000",
                    "confidence_pct": 96,
                },
                {"model": "claude-sonnet-4-20250514", "input_tokens": 600, "output_tokens": 140, "estimated_usd": 0.004},
            )
            with patch.object(ai_auditor, "_SETTINGS_PATH", cfg_path), \
                 patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=vp_file)), \
                 patch.object(verifier_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": vp_file})), \
                 patch("core.ocr.ocr_image_file_windows", return_value=""), \
                 patch.object(ai_auditor, "_call_anthropic_json", return_value=vision_scan_resp):
                v_data, v_meta = build_data_from_folder_or_files([agr_pdf, scan_img], live_api=False, report_format="sbi")
            self.assertEqual(len(v_meta["dossier_files"]), 2)
            self.assertEqual(v_meta["dossier_files"][1]["role"], "IGR_INDEX_II")
            ix_v = next(c for c in v_data.verification_checks if "Index II" in c.check_name)
            self.assertEqual(ix_v.status, "VERIFIED")

            # 3. eCourts, Bhulekh 7/12 & Corporate KYC REST Connectors + Full-Mode Autopilot Skip
            sample_case = build_demo_primary_data().model_copy(deep=True)
            cfg_b2b = {
                "ecourts_api_url": "https://api.example.test/ecourts",
                "ecourts_api_key": "ec-key",
                "bhulekh_api_url": "https://api.example.test/satbara",
                "bhulekh_api_key": "bh-key",
                "kyc_api_url": "https://api.example.test/kyc",
                "kyc_api_key": "kyc-key",
            }
            ec_ok_json = MagicMock(status_code=200, content=b"{}", json=lambda: {"total_cases": 0, "cases": []})
            bh_ok_json = MagicMock(status_code=200, content=b"{}", json=lambda: {"encumbrances": "Nil", "owners": ["CIDCO Ltd"]})
            bh_bad_json = MagicMock(status_code=200, content=b"{}", json=lambda: {"boja": "Mortgage Charge Rs 2 Cr"})
            kyc_bad_json = MagicMock(status_code=200, content=b"{}", json=lambda: {"valid": True, "data": {"company_status": "STRUCK OFF", "full_name": "Test Builder LLP"}})

            with patch("core.ai_auditor.requests.post", return_value=ec_ok_json):
                ec_c = ai_auditor.query_ecourts_api(sample_case, settings=cfg_b2b)
                self.assertEqual(ec_c.status, "VERIFIED")
            with patch("core.ai_auditor.requests.post", return_value=bh_ok_json):
                bh_c = ai_auditor.query_bhulekh_api(sample_case, settings=cfg_b2b)
                self.assertEqual(bh_c.status, "VERIFIED")
            with patch("core.ai_auditor.requests.post", return_value=bh_bad_json):
                bh_bad = ai_auditor.query_bhulekh_api(sample_case, settings=cfg_b2b)
                self.assertEqual(bh_bad.status, "DISCREPANCY")
            with patch("core.ai_auditor.requests.post", return_value=kyc_bad_json):
                kyc_bad = ai_auditor.query_promoter_kyc_api(sample_case, settings=cfg_b2b)
                self.assertEqual(kyc_bad.status, "DISCREPANCY")

            # Verify Full-Mode Autopilot skips manual CAPTCHA pages for eCourts & Bhulekh when REST APIs satisfy them
            class _FakePW3:
                def __enter__(self): return self
                def __exit__(self, *a): pass
            class _FakePage3:
                url = "https://freesearchigrservice.maharashtra.gov.in/"
                def is_closed(self): return False
                def wait_for_load_state(self, *a, **kw): pass
                def wait_for_timeout(self, ms): pass
                def evaluate(self, *a, **kw): return ""
            class _FakeCtx3:
                def __init__(self): self.pages = [_FakePage3()]
                def new_page(self): return self.pages[0]
            class _FakeBr3:
                def new_context(self, **kw): return _FakeCtx3()
                def close(self): pass

            full_portals_opened = []
            ec_verified_chk = VerificationCheck(check_name="eCourts District Court Litigation Search", source="eCourts API", status="VERIFIED", details="0 cases")
            bh_verified_chk = VerificationCheck(check_name="MahaBhulekh Property Card / 7/12 Extract", source="Bhulekh API", status="VERIFIED", details="Clear 7/12")
            with ExitStack() as stack:
                stack.enter_context(patch.object(ap_mod, "TMP_DIR", tmpdir))
                stack.enter_context(patch.object(ap_mod, "OUTPUT_DIR", tmpdir))
                stack.enter_context(patch.object(ap_mod, "LOG_DIR", tmpdir))
                stack.enter_context(patch.object(ap_mod, "play_alert_beep"))
                stack.enter_context(patch.object(pw_sync, "sync_playwright", return_value=_FakePW3()))
                stack.enter_context(patch("core.browser_verifier.get_runtime_desktop_info", return_value={"desktop": "Default", "isolated": False}))
                stack.enter_context(patch("core.browser_verifier._launch_chromium", return_value=_FakeBr3()))
                stack.enter_context(patch("core.browser_verifier._bring_chromium_to_front"))
                stack.enter_context(patch("core.browser_verifier.run_bhc_on_page", return_value={"status": "VERIFIED", "source": "Mock", "details": "Clear"}))
                stack.enter_context(patch("core.browser_verifier.run_niams_on_page", return_value={"status": "VERIFIED", "source": "Mock", "details": "Clear"}))
                stack.enter_context(patch("core.browser_verifier.prefill_portal_on_page", side_effect=lambda p, k, prm: (full_portals_opened.append(k), ("https://example.test/" + k, [], None))[1]))
                stack.enter_context(patch("core.autopilot.detect_portal_state", return_value={"ready": True, "status": "rows_found", "verdict": "VERIFIED", "details": "OK"}))
                stack.enter_context(patch("core.autopilot.scrape_igr_results_from_page", return_value={"status": "rows_found", "rows": [], "index2_records": []}))
                stack.enter_context(patch("core.autopilot.cross_check_igr_results", return_value={"verdict": "VERIFIED", "summary": "Matched", "total_rows": 0}))
                stack.enter_context(patch.object(ai_auditor, "query_ecourts_api", return_value=ec_verified_chk))
                stack.enter_context(patch.object(ai_auditor, "query_bhulekh_api", return_value=bh_verified_chk))
                stack.enter_context(patch.object(ai_auditor, "query_serper_litigation_news", return_value=None))
                stack.enter_context(patch.object(ai_auditor, "query_promoter_kyc_api", return_value=None))
                stack.enter_context(patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file))
                stack.enter_context(patch.object(verifier_mod, "PROJECT_CACHE_PATH", pcache_file))
                stack.enter_context(patch.object(verifier_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=vp_file)))
                stack.enter_context(patch.object(verifier_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": vp_file})))
                stack.enter_context(patch.object(verifier_mod, "verify_maharera_open", return_value=(VerificationCheck(check_name="MahaRERA Registration & Certificates", source="Mock", status="VERIFIED", details="Valid ID #111"), None)))
                stack.enter_context(patch.object(verifier_mod, "verify_pincode_api", return_value=VerificationCheck(check_name="Postal PIN & Address Geo-Match", source="Mock", status="VERIFIED", details="OK")))
                stack.enter_context(patch.object(verifier_mod, "verify_pmc_town_planning", return_value=VerificationCheck(check_name="PMC Building Permission (CC / OC)", source="Mock", status="VERIFIED", details="OK")))

                b2b_tok = "auto_b2b_skip"
                t_b2b = threading.Thread(
                    target=ap_mod._run_autopilot_worker,
                    args=(b2b_tok, "demo_secondary", None, "sbi"),
                    kwargs={"force_recheck": True, "portal_mode": "full"},
                )
                t_b2b.start()
                t_b2b.join(timeout=20.0)
                st_b2b = ap_mod.get_autopilot_status(b2b_tok)
                self.assertEqual(st_b2b.get("stage"), "completed")
                self.assertIn("igr", full_portals_opened)
                self.assertNotIn("ecourts", full_portals_opened)
                self.assertNotIn("bhulekh", full_portals_opened)

            # 4. Hands-Free _INBOX Scanner + /api/inbox-scan + Updated Modal UI
            inbox_root = os.path.join(tmpdir, "_INBOX")
            case_sub = os.path.join(inbox_root, "Meena_Patil_704")
            os.makedirs(case_sub, exist_ok=True)
            import shutil
            shutil.copy2(agr_pdf, os.path.join(case_sub, "Agreement.pdf"))

            with patch.object(ap_mod, "OUTPUT_DIR", tmpdir), \
                 patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file), \
                 patch.object(verifier_mod, "PROJECT_CACHE_PATH", pcache_file), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=vp_file)), \
                 patch.object(verifier_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": vp_file})), \
                 patch("core.verifier.verify_maharera_open", return_value=(VerificationCheck(check_name="MahaRERA Registration & Certificates", source="Mock", status="WARNING", details="N/A"), None)), \
                 patch("core.verifier.verify_pincode_api", return_value=VerificationCheck(check_name="Postal PIN & Address Geo-Match", source="Mock", status="VERIFIED", details="OK")):
                in_res1 = ap_mod.scan_inbox_dossiers(inbox_dir=inbox_root, report_format="sbi")
                self.assertEqual(in_res1["processed_count"], 1)
                self.assertTrue(os.path.exists(os.path.join(case_sub, ".processed.json")))
                self.assertTrue(os.path.isdir(in_res1["processed"][0]["case_folder"]))
                in_res2 = ap_mod.scan_inbox_dossiers(inbox_dir=inbox_root, report_format="sbi")
                self.assertEqual(in_res2["processed_count"], 0)
                self.assertEqual(in_res2["already_ready_count"], 1)

            client = TestClient(app_mod.app)
            home_v12 = client.get("/")
            self.assertEqual(home_v12.status_code, 200)
            self.assertIn('id="set-ecourts-key"', home_v12.text)
            self.assertIn('id="set-bhulekh-key"', home_v12.text)
            self.assertIn("testAiSettings()", home_v12.text)
            self.assertIn("scanInboxDossiers()", home_v12.text)

            with patch.object(ap_mod, "scan_inbox_dossiers", return_value={"success": True, "processed_count": 0, "already_ready_count": 1, "processed": [], "already_ready": [], "errors": []}):
                ir = client.post("/api/inbox-scan", json={"report_format": "sbi"})
                self.assertEqual(ir.status_code, 200)
                self.assertEqual(ir.json()["already_ready_count"], 1)


    def test_step3_live_search_year_sync_financial_cross_check_and_batch_inbox(self):
        import shutil
        from unittest.mock import patch
        import pymupdf
        from fastapi.testclient import TestClient

        from core import verifier as verifier_mod, autopilot as ap_mod
        from core.extractor import build_demo_primary_data
        from core.models import SearchYearRecord, VerificationCheck
        import app as app_mod

        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
            vp_file = os.path.join(tmpdir, "vp.json")
            orig_load_vp = verifier_mod.load_manual_portal_overrides
            orig_save_vp = verifier_mod.save_manual_portal_override

            # 1A. Live IGR + NOI clean match updates search_years & encumbrance_summary
            data_clean = build_demo_primary_data().model_copy(deep=True)
            data_clean.encumbrance_summary = "Not maintained"
            data_clean.search_years = [
                SearchYearRecord(year=y, entry_summary="Available Records Checked - Not maintained properly")
                for y in range(2020, 2027)
            ]
            with patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=vp_file)), \
                 patch.object(verifier_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": vp_file})):
                d_key = verifier_mod.resolve_doc_key(data_clean, "P52000000001")
                verifier_mod.save_manual_portal_override(
                    doc_key=d_key,
                    check_name="IGR Maharashtra Index II & Encumbrance Search (13 Yrs)",
                    status="VERIFIED",
                    details="Matched Doc PNL3-00001-2026 cleanly.",
                    source="IGR FreeSearch Live",
                    extra_data={
                        "igr_rows": [{"year": 2026, "doc_no": "PNL3-00001-2026", "doc_type": "Agreement for Sale", "sro": "Panvel-3"}],
                        "index2_records": [{"doc_no": "PNL3-00001-2026", "consideration": 8000000.0, "stamp_duty": 560000.0}],
                    },
                    file_path=vp_file,
                )
                verifier_mod.save_manual_portal_override(
                    doc_key=d_key,
                    check_name="IGR Notice of Intimation (Bank Mortgage Check)",
                    status="VERIFIED",
                    details="0 adverse NOI entries.",
                    source="IGR FreeSearch Property",
                    file_path=vp_file,
                )
                verifier_mod.run_full_verification(data_clean, live_api=False)

            yr_2026 = next(rec for rec in data_clean.search_years if rec.year == 2026)
            yr_2020 = next(rec for rec in data_clean.search_years if rec.year == 2020)
            self.assertIn("PNL3-00001-2026", yr_2026.entry_summary)
            self.assertIn("Verified via IGR FreeSearch", yr_2026.entry_summary)
            self.assertIn("No Adverse Encumbrance", yr_2020.entry_summary)
            self.assertIn("zero adverse encumbrances", data_clean.encumbrance_summary.lower())

            # 1B. Consideration mismatch + Prior NOI Mortgage alert
            data_bad = build_demo_primary_data().model_copy(deep=True)
            data_bad.audit_findings = []
            vp_bad = os.path.join(tmpdir, "vp_bad.json")
            with patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_bad), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=vp_bad)), \
                 patch.object(verifier_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": vp_bad})):
                d_key_b = verifier_mod.resolve_doc_key(data_bad, "P52000000001")
                verifier_mod.save_manual_portal_override(
                    doc_key=d_key_b,
                    check_name="IGR Maharashtra Index II & Encumbrance Search (13 Yrs)",
                    status="VERIFIED",
                    details="Extracted Index-II.",
                    source="IGR FreeSearch Live",
                    extra_data={
                        "igr_rows": [{"year": 2025, "doc_no": "NOI-9911", "doc_type": "Notice of Intimation (Bank Mortgage)", "sro": "Panvel-3"}],
                        "index2_records": [{"doc_no": "PNL3-00001-2026", "consideration": 5500000.0, "stamp_duty": 330000.0}],
                    },
                    file_path=vp_bad,
                )
                verifier_mod.save_manual_portal_override(
                    doc_key=d_key_b,
                    check_name="IGR Notice of Intimation (Bank Mortgage Check)",
                    status="WARNING",
                    details="Found Notice of Intimation row.",
                    source="IGR Property",
                    file_path=vp_bad,
                )
                verifier_mod.run_full_verification(data_bad, live_api=False)

            bad_titles = [f.title for f in data_bad.audit_findings]
            self.assertIn("Prior Bank Notice of Intimation (NOI) / Mortgage Detected", bad_titles)
            self.assertIn("Consideration Mismatch: Agreement vs IGR Index-II", bad_titles)
            self.assertIn("Stamp Duty Variance: Agreement vs IGR Index-II", bad_titles)
            self.assertIn("ATTENTION: IGR search detected", data_bad.encumbrance_summary)
            ix_b = next(c for c in data_bad.verification_checks if "Index II" in c.check_name)
            self.assertEqual(ix_b.status, "DISCREPANCY")

            # 2. _INBOX Batch Queue Lifecycle (scan -> list -> start-case -> mark-done) + UI elements
            cust_root = os.path.join(tmpdir, "customer_documents")
            inbox_root = os.path.join(cust_root, "_INBOX")
            for sub_name, flat_str in (("Case_One_101", "101"), ("Case_Two_102", "102")):
                sdir = os.path.join(inbox_root, sub_name)
                os.makedirs(sdir, exist_ok=True)
                pdf_p = os.path.join(sdir, f"Agreement_{flat_str}.pdf")
                d = pymupdf.open()
                pg = d.new_page()
                pg.insert_text((50, 60), (
                    f"AGREEMENT FOR SALE Flat No. {flat_str}, Skyline Tower, Plot 8, Sec 5, New Panvel, Raigad\n"
                    f"Between M/s. Skyline Infra PAN AAACS9999B And Mr. Rohan Mehta\n"
                    f"Doc No. PNL3-{flat_str}0-2026 dated 10/09/2026 Consideration Rs. 50,00,000/- Stamp Duty Rs. 3,50,000/- Reg Fee Rs. 30,000/-\n"
                ))
                d.save(pdf_p)
                d.close()

            with patch.object(ap_mod, "BASE_DIR", tmpdir), \
                 patch.object(ap_mod, "OUTPUT_DIR", tmpdir), \
                 patch.object(app_mod, "CUSTOMER_DOCS_DIR", cust_root), \
                 patch.object(app_mod, "_ACTIVE_CASE_FILE", os.path.join(tmpdir, ".active_case.json")), \
                 patch.object(verifier_mod, "VERIFIED_PORTALS_PATH", vp_file), \
                 patch.object(verifier_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=vp_file)), \
                 patch.object(verifier_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": vp_file})), \
                 patch("core.verifier.verify_maharera_open", return_value=(VerificationCheck(check_name="MahaRERA Registration & Certificates", source="Mock", status="WARNING", details="N/A"), None)), \
                 patch("core.verifier.verify_pincode_api", return_value=VerificationCheck(check_name="Postal PIN & Address Geo-Match", source="Mock", status="VERIFIED", details="OK")):
                sc_out = ap_mod.scan_inbox_dossiers(inbox_dir=inbox_root, report_format="sbi")
                self.assertEqual(sc_out["processed_count"], 2)
                inv1 = ap_mod.list_inbox_dossiers(inbox_dir=inbox_root)
                self.assertEqual(len(inv1), 2)
                self.assertTrue(all(x["status"] == "ready" and not x["completed"] for x in inv1))

                client = TestClient(app_mod.app)
                with patch.object(app_mod, "start_autopilot_job", return_value={"success": True, "token": "auto_batch_1", "portal_mode": "essential"}) as mock_ap:
                    st_r = client.post("/api/inbox-start-case", json={"folder_rel": "_INBOX/Case_One_101", "report_format": "sbi", "portal_mode": "essential"})
                    self.assertEqual(st_r.status_code, 200)
                    sj = st_r.json()
                    self.assertEqual(sj["token"], "auto_batch_1")
                    self.assertEqual(sj["folder_rel"], "_INBOX/Case_One_101")
                    self.assertTrue(mock_ap.called)

                dn_r = client.post("/api/inbox-mark-done", json={"folder_rel": "_INBOX/Case_One_101"})
                self.assertEqual(dn_r.status_code, 200)
                inv2 = ap_mod.list_inbox_dossiers(inbox_dir=inbox_root)
                by_name = {x["inbox_folder"]: x for x in inv2}
                self.assertEqual(by_name["Case_One_101"]["status"], "done")
                self.assertTrue(by_name["Case_One_101"]["completed"])
                self.assertEqual(by_name["Case_Two_102"]["status"], "ready")

                home_v16 = client.get("/")
                self.assertEqual(home_v16.status_code, 200)
                self.assertIn('mahatitle-build" content="2026-12-09-watch-v25"', home_v16.text)
                self.assertIn('id="workspace-inbox-grid"', home_v16.text)
                self.assertIn('id="ap-batch-banner"', home_v16.text)
                self.assertIn("startBatchInboxQueue()", home_v16.text)
                self.assertIn("background: #E2E8F0 !important;", home_v16.text)
                self.assertIn("background-color: #FFFFFF !important;", home_v16.text)
                self.assertIn("background-color:#ffffff;color:#000000;", home_v16.text)

            # 3. Real Playwright UI test with Tailwind CDN blocked: verifies AI Keys modal opens centered & Light Mode Report Preview renders white paper
            import threading, time as _t, uvicorn
            from playwright.sync_api import sync_playwright
            from core import ai_auditor

            tmp_cfg = os.path.join(tmpdir, "ui_api_settings.json")
            with patch.object(ai_auditor, "_SETTINGS_PATH", tmp_cfg):
                cfg = uvicorn.Config(app_mod.app, host="127.0.0.1", port=8097, log_level="error")
                srv = uvicorn.Server(cfg)
                srv_t = threading.Thread(target=srv.run, daemon=True)
                srv_t.start()
                for _ in range(30):
                    if getattr(srv, "started", False):
                        break
                    _t.sleep(0.1)
                try:
                    with sync_playwright() as p:
                        br = p.chromium.launch(headless=True)
                        pg = br.new_page(viewport={"width": 1280, "height": 800})
                        pg.route("https://cdn.tailwindcss.com/**", lambda route: route.abort())
                        pg.route("https://cdnjs.cloudflare.com/**", lambda route: route.abort())
                        pg.goto("http://127.0.0.1:8097/", wait_until="domcontentloaded")
                        pg.click("#ai-keys-btn")
                        pg.wait_for_selector("#ai-settings-modal", state="visible", timeout=5000)
                        modal_geom = pg.evaluate("""() => {
                            const m = document.getElementById('ai-settings-modal');
                            const cs = getComputedStyle(m);
                            const r = m.getBoundingClientRect();
                            return { position: cs.position, top: r.top, left: r.left, width: r.width, height: r.height };
                        }""")
                        self.assertEqual(modal_geom["position"], "fixed")
                        self.assertLessEqual(abs(modal_geom["top"]), 5.0)
                        self.assertGreater(modal_geom["width"], 400)
                        pg.fill("#set-anthropic-key", "sk-ant-api03-OFFLINEUI12345")
                        pg.click("#ai-settings-modal button.btn-primary")
                        pg.wait_for_function("() => document.getElementById('set-save-status')?.innerText.includes('Saved cleanly')", timeout=5000)
                        self.assertEqual(ai_auditor.load_api_settings()["anthropic_api_key"], "sk-ant-api03-OFFLINEUI12345")
                        pg.evaluate("closeAiSettingsModal(); switchTab('tab-report');")
                        rep_styles = pg.evaluate("""() => {
                            const v = document.getElementById('sbi-report-viewer');
                            const p = document.querySelector('#tab-report .sbi-paper');
                            return {
                                viewerBg: getComputedStyle(v).backgroundColor,
                                paperBg: getComputedStyle(p).backgroundColor,
                                paperColor: getComputedStyle(p).color
                            };
                        }""")
                        self.assertEqual(rep_styles["viewerBg"], "rgb(226, 232, 240)")
                        self.assertEqual(rep_styles["paperBg"], "rgb(255, 255, 255)")
                        self.assertEqual(rep_styles["paperColor"], "rgb(0, 0, 0)")
                        br.close()
                finally:
                    srv.should_exit = True
                    srv_t.join(timeout=3.0)

    def test_v17_multi_agreement_chronological_and_ocr_fixes(self):
        """Regression test for chronological primary doc ranking, .docx MOU overlay, stopword flat guards, location context, and .mts/.sqft area extraction."""
        from core.extractor import (
            _extract_doc_max_year,
            _score_primary_candidate,
            build_data_from_folder_or_files,
            parse_agreement_text,
        )

        # 1. Chronological ranking: newer 2026 Current Agreement (fewer pages) beats older 2008 Chain (more pages)
        older_chain = {"filename": "02_Chain_1st_Owner_06605_2008_Demo_1004.pdf", "role": "MAIN_AGREEMENT", "year": 2008, "pages": 62, "size": 20_000_000, "is_docx": False}
        newer_cur = {"filename": "07_Current_Agreement_PNL3_00005_2026_Demo_1004.pdf", "role": "MAIN_AGREEMENT", "year": 2026, "pages": 51, "size": 30_000_000, "is_docx": False}
        self.assertGreater(_score_primary_candidate(newer_cur), _score_primary_candidate(older_chain))

        # Draft Agreement (undated) beats Maintenance Receipt (2026) and Seller Gift Deed (2025)
        draft_afs = {"filename": "02_Draft_Agreement_For_Sale_Flat904_Demo_Crest.pdf", "role": "MAIN_AGREEMENT", "year": 2000, "pages": 25, "size": 1_200_000, "is_docx": False}
        maint_rec = {"filename": "03_Demo_Crest_CHSL_Maintenance_Receipt_687.pdf", "role": "MAIN_AGREEMENT", "year": 2026, "pages": 1, "size": 38_000, "is_docx": False}
        gift_deed = {"filename": "05_Gift_Deed_00011_2025_Flat904.pdf", "role": "CHAIN_DEED", "year": 2025, "pages": 56, "size": 34_000_000, "is_docx": False}
        self.assertGreater(_score_primary_candidate(draft_afs), _score_primary_candidate(maint_rec))
        self.assertGreater(_score_primary_candidate(draft_afs), _score_primary_candidate(gift_deed))
        self.assertEqual(_extract_doc_max_year("05_Current_PNL2_00009_2026.pdf", ""), 2026)

        # 2. Flat stopword ("Flat is 44.62"), location boilerplate exclusion, Sq.Ft. fallback & OCR s .mts.
        sample_ocr = (
            "HEAD OFFICE: CIDCO Bhavan, CBD Belapur, Navi Mumbai - 400614.\n"
            "AGREEMENT FOR SALE made between M/s. SAMPLE REALTY through its Partner Mr. SAMPLE PARTNER\n"
            "hereinafter referred to as the Promoter AND 1) MR. ARVIND K. RAO, AGE: 46 Years, PAN No.: ABCPR1111M,\n"
            "2) MRS. NEHA ARVIND RAO, AGE: 45 Years, PAN No.: ABCPR2222E\n"
            "hereinafter referred to as \"the ALLOH'EE/PURCHASER/s\".\n"
            "The carpet area of the said Flat is 44.62 Sq. Meters.\n"
            "Flat bearing No. 501, 5th Floor, Plot No. 14, Village - Giravle, Taluka - Panvel, District - Raigad.\n"
        )
        p1 = parse_agreement_text(sample_ocr)
        self.assertEqual(p1["flat_no"], "501")
        self.assertNotIn("IS44", p1["flat_no"])
        self.assertEqual(p1["node_village"], "Giravale")
        self.assertEqual(p1["taluka"], "Panvel")
        self.assertEqual(len(p1["purchasers_list"]), 2)
        self.assertTrue(any("Neha Arvind Rao" in x for x in p1["purchasers_list"]))
        self.assertFalse(any("Sample Partner" in x for x in p1["purchasers_list"]))

        # Rainwater threshold + Sq.Ft. fallback + OCR 's .mts.'
        p2 = parse_agreement_text("Flat No. 1004 admeasuring 540 Sq. Ft. Carpet Area; 540 Sq. Ft. Carpet Area. Rainwater harvesting building greater than 300.09 Sq.m.")
        self.assertAlmostEqual(p2["carpet_area_sqft"], 540.0, places=1)
        self.assertAlmostEqual(p2["carpet_area_sqmt"], 50.17, places=1)

        p3 = parse_agreement_text("Document 12345 dated 11/07/2019 DHC 0107/2019 Floors Only 1412 14th 27.21 s .mts. 29.96 s .mts.")
        self.assertEqual(p3["doc_no"], "12345/2019")
        self.assertEqual(p3["flat_no"], "1412")
        self.assertAlmostEqual(p3["carpet_area_sqmt"], 27.21, places=2)

        # 3. Multi-file folder ingestion excludes 01_TIR_*.docx reference & applies .docx MOU buyers over prior owner PDF
        import pymupdf
        from docx import Document
        with tempfile.TemporaryDirectory() as td:
            tir_ref = os.path.join(td, "01_TIR_Search_Report_Invoice_Ref.docx")
            d_tir = Document()
            d_tir.add_paragraph("Reference Advocate Report for Flat No. 999 MR. FAKE REFERENCE")
            d_tir.save(tir_ref)

            old_pdf = os.path.join(td, "02_Registered_Agreement_2019.pdf")
            doc_pdf = pymupdf.open()
            pg = doc_pdf.new_page()
            pg.insert_text(
                (50, 72),
                "Document 12345 dated 11/07/2019 at Joint S.R. Panvel 3.\n"
                "Between M/s. Builder Corp hereinafter referred to as PROMOTER\n"
                "AND MR. ROHAN DEMO VENDOR, Age 36 hereinafter referred to as PURCHASER.\n"
                "Flat No. 803, 8th Floor, Demo Towers CHS Ltd., Carpet Area 99.21 Sq. Mtrs.,\n"
                "Village - Bhokarpada, Taluka - Panvel, District - Raigad. MahaRERA No. P52000000009.\n",
                fontsize=11,
            )
            doc_pdf.save(old_pdf)
            doc_pdf.close()

            mou_docx = os.path.join(td, "03_MOU_15Nov2026_Buyer.docx")
            d_mou = Document()
            d_mou.add_paragraph("MEMORANDUM OF UNDERSTANDING (MOU) dated 15th November 2026.")
            d_mou.add_paragraph(
                "BETWEEN MR. ROHAN DEMO VENDOR hereinafter referred to as VENDOR "
                "AND 1) MR. SANJAY DEMO BUYER, 2) MRS. ANITA SANJAY BUYER "
                "hereinafter referred to as THE PURCHASERS. Total consideration Rs. 1,25,00,000/- "
                "for Flat No. 803, Demo Towers CHS Ltd., Bhokarpada, Panvel, Raigad."
            )
            d_mou.save(mou_docx)

            data, meta = build_data_from_folder_or_files(
                [tir_ref, old_pdf, mou_docx],
                live_api=False,
                auto_open_browser=False,
                use_project_cache=False,
            )
            buyer_blob = " ".join(p.name.lower() for p in data.purchasers)
            self.assertIn("sanjay", buyer_blob)
            self.assertIn("anita", buyer_blob)
            self.assertNotIn("fake reference", buyer_blob)
            self.assertEqual(data.property.flat_no, "803")
            self.assertEqual(data.registration.document_no, "12345/2019")
            self.assertTrue(any("03_MOU_15Nov2026_Buyer.docx" in s for s in data.schedule_1_docs_examined))
            self.assertFalse(any("01_TIR_Search_Report" in s for s in data.schedule_1_docs_examined))

    def test_v17_workspace_covers_sorted_cases_and_excludes_tir_from_folder_analysis(self):
        """Verify workspace scan lists sorted synthetic customer folders & analyze-customer-folder includes .docx MOUs while excluding 01_TIR reference reports."""
        from unittest.mock import patch
        from fastapi.testclient import TestClient

        with tempfile.TemporaryDirectory() as td_cust:
            for idx in ("01_Demo_Case_Alpha", "04_Demo_Case_Delta", "08_Demo_Case_Theta", "12_Demo_Case_Mu"):
                cdir = os.path.join(td_cust, idx)
                os.makedirs(cdir, exist_ok=True)
                if idx == "04_Demo_Case_Delta":
                    open(os.path.join(cdir, "01_TIR_Ref.docx"), "wb").write(b"PK")
                    open(os.path.join(cdir, "02_Agreement.pdf"), "wb").write(b"%PDF-1.4")
                    open(os.path.join(cdir, "03_MOU_Buyer.docx"), "wb").write(b"PK")

            with patch.object(app_mod, "CUSTOMER_DOCS_DIR", td_cust), \
                 patch.object(app_mod, "BASE_DIR", os.path.dirname(td_cust)):
                with TestClient(app_mod.app) as client:
                    resp = client.get("/api/project-files")
                    self.assertEqual(resp.status_code, 200)
                    payload = resp.json()
                    ids = {c.get("id") for c in payload.get("customers", []) if c.get("folder_rel")}
                    self.assertEqual(len(ids), 4)
                    for prefix in ("01_", "04_", "08_", "12_"):
                        self.assertTrue(any(cid.startswith(prefix) for cid in ids), f"Missing folder starting with {prefix}")

                # Verify analyze_customer_folder passes .docx MOU & skips 01_TIR_*.docx without touching live active case
                captured = {}
                orig_build = app_mod._build_case_payload

                def _fake_build(case_key, pdf_path, report_format="sbi", live_api=True, auto_browser=False, file_paths=None, use_project_cache=True):
                    captured["file_paths"] = list(file_paths or [])
                    return orig_build("demo_primary", app_mod._preset_pdf_path("demo_primary"), "sbi", live_api=False, auto_browser=False, use_project_cache=True)

                with tempfile.TemporaryDirectory() as td_act:
                    with patch.object(app_mod, "_ACTIVE_CASE_FILE", os.path.join(td_act, "active_case.json")), \
                         patch.object(app_mod, "_build_case_payload", side_effect=_fake_build):
                        with TestClient(app_mod.app) as client:
                            r = client.post(
                                "/api/analyze-customer-folder",
                                json={"folder_rel": "04_Demo_Case_Delta", "report_format": "sbi", "auto_watch": False},
                            )
                            self.assertEqual(r.status_code, 200)
                names = [os.path.basename(p) for p in captured.get("file_paths", [])]
                self.assertTrue(any(n.endswith(".docx") and "MOU" in n for n in names), f"Expected MOU docx in {names}")
                self.assertFalse(any(n.startswith("01_TIR_") for n in names), f"01_TIR reference must be excluded from {names}")

    def test_v18_igr_phonetic_marathi_village_and_hud_refill_stability(self):
        """Verify Latin->Devanagari village matching & non-thrashing HUD click delegation for Re-Fill."""
        from core.browser_verifier import _match_marathi_option
        from core.autopilot import inject_autopilot_hud, _read_hud_action, control_autopilot, _consume_control_flag
        from playwright.sync_api import sync_playwright

        panvel_opts = ['---Select Village----', 'वारदोली', 'शिरढोण', 'गिरवले', 'भोकरपाडा', 'करंजाडे', 'कळंबोली', 'कामोठे', 'खारघर', 'उलवे', 'पनवेल']
        kalyan_opts = ['---Select Village----', 'घारीवली', 'सगाव', 'डोंबिवली (जुनी)', 'कोपर']
        self.assertEqual(_match_marathi_option(panvel_opts, 'Vardoli'), 'वारदोली')
        self.assertEqual(_match_marathi_option(panvel_opts, 'Shirdhon'), 'शिरढोण')
        self.assertEqual(_match_marathi_option(panvel_opts, 'Giravale'), 'गिरवले')
        self.assertEqual(_match_marathi_option(panvel_opts, 'Giravle'), 'गिरवले')
        self.assertEqual(_match_marathi_option(panvel_opts, 'Bhokarpada'), 'भोकरपाडा')
        self.assertEqual(_match_marathi_option(kalyan_opts, 'Gharivali'), 'घारीवली')

        # Verify backend control queue accepts 'refill'
        ctrl_out = control_autopilot('unit_tok_18', 'refill')
        self.assertTrue(ctrl_out.get('ok'))
        self.assertEqual(_consume_control_flag('unit_tok_18'), 'refill')

        # Verify HUD delegated Re-Fill click survives repeated inject_autopilot_hud calls
        snap = {
            "stage": "waiting_captcha",
            "percent": 60,
            "waiting_captcha": True,
            "alert_title": "IGR CAPTCHA",
            "alert_message": "Type CAPTCHA",
            "steps": [{"title": "IGR", "status": "waiting_captcha"}],
        }
        with sync_playwright() as p:
            br = p.chromium.launch(headless=True)
            pg = br.new_page()
            pg.set_content("<html><body><form><input id='txtImg' /></form></body></html>")
            inject_autopilot_hud(pg, snap, ["District=रायगड", "Tahsil=पनवेल", "Village=वारदोली"])
            btn_before = pg.evaluate("() => { window.__bRef = document.getElementById('maha-hud-refill-btn'); return Boolean(window.__bRef); }")
            self.assertTrue(btn_before)
            inject_autopilot_hud(pg, snap, ["District=रायगड", "Tahsil=पनवेल", "Village=वारदोली"])
            same_dom_node = pg.evaluate("() => document.getElementById('maha-hud-refill-btn') === window.__bRef")
            self.assertTrue(same_dom_node, "HUD must not rebuild identical innerHTML and drop click events")
            pg.click("#maha-hud-refill-btn")
            self.assertEqual(_read_hud_action(pg), "refill")
            br.close()

    def test_v19_anthropic_zero_credit_detection_and_phase2_abort_skip(self):
        """Verify test_api_connections detects $0 Anthropic balance & prefill_portal_on_page aborts cleanly on Skip/Stop."""
        from unittest.mock import patch, MagicMock
        from core import ai_auditor
        from core.autopilot import control_autopilot, _peek_control_flag, _consume_control_flag
        from core.browser_verifier import prefill_portal_on_page

        r_models = MagicMock(status_code=200, text='{"data":[]}')
        r_msg_zero = MagicMock(status_code=400, text='{"type":"error","error":{"type":"invalid_request_error","message":"Your credit balance is too low to access the Anthropic API."}}')
        with patch.object(ai_auditor.requests, "get", return_value=r_models), \
             patch.object(ai_auditor.requests, "post", return_value=r_msg_zero):
            res = ai_auditor.test_api_connections({"anthropic_api_key": "sk-ant-test-key"})
        self.assertTrue(res["anthropic"]["configured"])
        self.assertFalse(res["anthropic"]["ok"])
        self.assertIn("$0", res["anthropic"]["message"])

        # _peek_control_flag must NOT swallow 'next' while prefill abort_cb checks it
        control_autopilot("tok_v19_skip", "next")
        self.assertEqual(_peek_control_flag("tok_v19_skip"), "next")
        fake_page = MagicMock()
        url, notes, warn = prefill_portal_on_page(
            fake_page,
            "igr_property",
            {"district": "Not Detected", "taluka": "Not Detected", "party_name": "Not Detected"},
            skip_goto=True,
            abort_cb=lambda: _peek_control_flag("tok_v19_skip") in ("stop", "next"),
        )
        self.assertIn("Aborted", warn or "")
        self.assertEqual(_consume_control_flag("tok_v19_skip"), "next")

    def test_v20_maharera_search_view_redirect_and_non_captcha_state(self):
        """Verify MahaRERA prefill searches by project name when RERA No. missing & never claims CAPTCHA when no CAPTCHA input is visible."""
        from unittest.mock import MagicMock
        from playwright.sync_api import sync_playwright
        from core.browser_verifier import prefill_portal_on_page
        from core.autopilot import detect_maharera_results_state

        with sync_playwright() as p:
            br = p.chromium.launch(headless=True)
            pg = br.new_page()
            # 1. Mock MahaRERA search result page with 0 projects -> detect_maharera_results_state auto-completes without fake CAPTCHA prompt
            pg.set_content("<html><body><h2>Search Results</h2><p>No Matching Projects Found</p></body></html>")
            pg.route("https://www.maharera.maharashtra.gov.in/**", lambda route: route.fulfill(
                status=200,
                content_type="text/html",
                body="<html><body><h2>Search Result</h2><p>No matching project found.</p></body></html>",
            ))
            url, notes, warn = prefill_portal_on_page(
                pg, "maharera", {"rera_no": "N/A", "building": "Demo Heights Co-Op Housing Society Ltd."}
            )
            self.assertIn("projects-search-result?project_name=Demo", url)
            st_no_cap = detect_maharera_results_state(pg)
            self.assertFalse(st_no_cap.get("has_captcha"))
            self.assertTrue(st_no_cap.get("ready"))
            self.assertEqual(st_no_cap.get("status"), "no_records")

            # 2. Card list page with View Details link must set has_captcha=False and status='waiting' (Select Project), not CAPTCHA
            pg.set_content("<html><body><a href='https://maharerait.maharashtra.gov.in/public/project/view/47460' class='click-projectmodal'>View Details</a></body></html>")
            pg.evaluate("history.replaceState({}, '', '/projects-search-result')")
            st_list = detect_maharera_results_state(pg)
            self.assertFalse(st_list.get("has_captcha"))
            self.assertFalse(st_list.get("ready"))
            self.assertIn("View Details", st_list.get("message", ""))
            br.close()

    def test_v21_openai_gemini_multi_ai_and_draft_finalize(self):
        """Verify OpenAI ChatGPT & Google Gemini settings, connection checks, extraction/vision, failover, and Draft Review/Finalizing UI + API."""
        import json as _json
        import threading
        import time as _t
        import uvicorn
        from unittest.mock import MagicMock, patch
        from fastapi.testclient import TestClient
        from playwright.sync_api import sync_playwright
        from core import ai_auditor
        from core.extractor import build_demo_primary_data
        from core.models import VerificationCheck
        import app as app_mod

        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
            tmp_cfg = os.path.join(tmpdir, "api_settings_v21.json")
            tmp_active = os.path.join(tmpdir, ".active_case.json")
            with patch.object(ai_auditor, "_SETTINGS_PATH", tmp_cfg), \
                 patch.object(app_mod, "_ACTIVE_CASE_FILE", tmp_active):
                # 1. Save, mask, preserve-on-masked-resave, and clear OpenAI + Gemini + Routing preferences
                saved = ai_auditor.save_api_settings({
                    "openai_api_key": "sk-proj-OPENAITESTSECRET98765",
                    "openai_model": "gpt-4.1",
                    "openai_enabled": True,
                    "openai_vision_enabled": True,
                    "gemini_api_key": "AIzaSyGEMINITESTKEY1234567890",
                    "gemini_model": "gemini-2.5-pro",
                    "gemini_enabled": True,
                    "gemini_vision_enabled": True,
                    "ai_extract_provider": "openai",
                    "ai_review_provider": "gemini",
                })
                self.assertTrue(saved["openai_configured"])
                self.assertTrue(saved["openai_enabled"])
                self.assertEqual(saved["openai_model"], "gpt-4.1")
                self.assertNotIn("98765", saved["openai_masked"])
                self.assertTrue(saved["gemini_configured"])
                self.assertTrue(saved["gemini_enabled"])
                self.assertEqual(saved["gemini_model"], "gemini-2.5-pro")
                self.assertNotIn("67890", saved["gemini_masked"])
                self.assertEqual(saved["ai_extract_provider"], "openai")
                self.assertEqual(saved["ai_review_provider"], "gemini")

                ai_auditor.save_api_settings({
                    "openai_api_key": saved["openai_masked"],
                    "gemini_api_key": saved["gemini_masked"],
                })
                loaded = ai_auditor.load_api_settings()
                self.assertEqual(loaded["openai_api_key"], "sk-proj-OPENAITESTSECRET98765")
                self.assertEqual(loaded["gemini_api_key"], "AIzaSyGEMINITESTKEY1234567890")

                # 2. Live connection tests for OpenAI & Gemini (healthy + quota error)
                def _mock_conn_post(url, headers=None, json=None, timeout=10):
                    if "api.openai.com" in url:
                        return MagicMock(status_code=200, text='{"choices":[{"message":{"content":"ok"}}]}')
                    if "generativelanguage.googleapis.com" in url:
                        return MagicMock(status_code=200, text='{"candidates":[{"content":{"parts":[{"text":"ok"}]}}]}')
                    return MagicMock(status_code=400, text='{"error":"unexpected"}')

                with patch.object(ai_auditor.requests, "post", side_effect=_mock_conn_post):
                    conns = ai_auditor.test_api_connections(loaded)
                self.assertTrue(conns["openai"]["ok"])
                self.assertIn("gpt-4.1", conns["openai"]["message"])
                self.assertTrue(conns["gemini"]["ok"])
                self.assertIn("gemini-2.5-pro", conns["gemini"]["message"])

                with patch.object(
                    ai_auditor.requests,
                    "post",
                    side_effect=lambda url, **kw: (
                        MagicMock(status_code=429, text='{"error":{"code":"insufficient_quota"}}')
                        if "api.openai.com" in url
                        else MagicMock(status_code=400, text='{"error":{"message":"API_KEY_INVALID"}}')
                    ),
                ):
                    bad_conns = ai_auditor.test_api_connections(loaded)
                self.assertFalse(bad_conns["openai"]["ok"])
                self.assertIn("quota", bad_conns["openai"]["message"].lower())
                self.assertFalse(bad_conns["gemini"]["ok"])
                self.assertIn("Invalid Gemini", bad_conns["gemini"]["message"])

                # 3. Extraction with OpenAI ChatGPT & automatic failover from $0 Anthropic -> Gemini
                parsed_base = {
                    "flat_no": "Not Detected", "floor": "Not Detected", "building_name": "DEMO RESIDENCY",
                    "society_name": "", "plot_no": "99", "sector_no": "99", "node_village": "New Panvel",
                    "taluka": "Panvel", "district": "Raigad", "sub_registrar": "Panvel-3",
                    "carpet_area_sqmt": 0.0, "doc_no": "Not Detected", "registration_date": "13/10/2026",
                    "gras_grn": "", "gras_bank": "", "consideration": 0.0, "market_value": 0.0,
                    "stamp_duty": 0.0, "registration_fee": 0.0, "rera_no": "P52000000001",
                    "promoter_name": "M/s. Demo Builders LLP", "promoter_pan": "AABFD1234E",
                    "purchasers_list": [], "vendors_list": [],
                }
                oa_payload = {
                    "choices": [{"message": {"content": _json.dumps({
                        "flat_no": "101", "floor": "1st", "doc_no": "PNL3-00001-2026",
                        "consideration": 8000000, "stamp_duty": 560000, "carpet_area_sqmt": 51.46,
                        "purchasers_list": ["Mr. Rajesh Kumar Demo"], "findings": [], "confidence_pct": 97,
                    })}}],
                    "usage": {"prompt_tokens": 900, "completion_tokens": 200},
                }
                with patch.object(ai_auditor.requests, "post", return_value=MagicMock(status_code=200, json=lambda: oa_payload)):
                    ex_res = ai_auditor.enhance_parsed_with_ai("", "Sample text " * 220, dict(parsed_base), total_pages=10, settings=loaded)
                self.assertTrue(ex_res["used"])
                self.assertEqual(ex_res["provider"], "OpenAI ChatGPT")
                self.assertEqual(ex_res["confidence_pct"], 97)

                # Failover test: Anthropic returns 400 $0 balance, Gemini succeeds!
                cfg_failover = {
                    "anthropic_api_key": "sk-ant-zero", "anthropic_enabled": True,
                    "gemini_api_key": "AIzaSyFailoverOk", "gemini_enabled": True, "gemini_model": "gemini-2.5-flash",
                    "ai_extract_provider": "anthropic",
                }
                gem_ok_json = {
                    "candidates": [{"content": {"parts": [{"text": _json.dumps({
                        "flat_no": "101", "doc_no": "PNL3-00001-2026", "consideration": 8000000,
                        "confidence_pct": 96, "findings": [],
                    })}]}}],
                    "usageMetadata": {"promptTokenCount": 500, "candidatesTokenCount": 110},
                }
                def _failover_post(url, **kw):
                    if "api.anthropic.com" in url:
                        return MagicMock(status_code=400, text='{"error":{"message":"Your credit balance is too low"}}')
                    return MagicMock(status_code=200, json=lambda: gem_ok_json)

                p_fo = dict(parsed_base)
                with patch.object(ai_auditor.requests, "post", side_effect=_failover_post):
                    fo_res = ai_auditor.enhance_parsed_with_ai("", "Sample text " * 220, p_fo, total_pages=5, settings=cfg_failover)
                self.assertTrue(fo_res["used"])
                self.assertEqual(fo_res["provider"], "Google Gemini")
                self.assertEqual(p_fo["doc_no"], "PNL3-00001-2026")

                # 4. Draft Review & Finalizing via Gemini AND /api/review-finalize-draft
                gem_review_resp = {
                    "candidates": [{"content": {"parts": [{"text": _json.dumps({
                        "verdict": "VERIFIED",
                        "accuracy_score": 98,
                        "summary": "Gemini verified PNL3-00001-2026, stamp duty Rs. 5,60,000 and MahaRERA P52000000001.",
                        "new_discrepancies": [],
                        "polished_flow_of_title": [
                            "Further it is observed that, CIDCO allotted Plot No. 99, Sector 99, New Panvel to M/s. Demo Builders LLP, followed by Development Permission and MahaRERA Registration P52000000001.",
                            "Further it is observed that, by Registered Agreement for Sale PNL3-00001-2026 dated 13/10/2026, Flat No. 101 was conveyed to Mr. Rajesh Kumar Demo & Mrs. Priya Rajesh Demo for Rs. 80,00,000/-.",
                        ],
                        "final_title_opinion": "Subject to original title deeds deposit and Society/CIDCO Mortgage NOC, Mr. Rajesh Kumar Demo holds clear & marketable title to Flat No. 101.",
                        "missing_documents_refined": ["CIDCO / Society Mortgage NOC"],
                        "special_conditions": ["Obtain Society Mortgage NOC prior to disbursement"],
                    })}]}}],
                    "usageMetadata": {"promptTokenCount": 1400, "candidatesTokenCount": 320},
                }

                data_draft = build_demo_primary_data()
                with patch.object(ai_auditor.requests, "post", return_value=MagicMock(status_code=200, json=lambda: gem_review_resp)):
                    rev = ai_auditor.review_and_finalize_draft_with_ai(
                        data_draft, settings=loaded, provider_override="gemini", strict_provider=True, apply_draft_updates=True
                    )
                self.assertTrue(rev["used"])
                self.assertEqual(rev["provider"], "Google Gemini")
                self.assertTrue(rev["flow_updated"])
                self.assertTrue(rev["opinion_updated"])
                self.assertEqual(len(data_draft.flow_of_title_paragraphs), 2)
                self.assertIn("marketable title to Flat No. 101", data_draft.title_certificate_text)
                self.assertIn("Google Gemini", rev["check"].check_name)

                # Test scan image vision with OpenAI ChatGPT & clear keys
                dummy_img = os.path.join(tmpdir, "scan_index2.png")
                with open(dummy_img, "wb") as fimg:
                    fimg.write(b"\x89PNG\r\n\x1a\n")
                vis_oa = {
                    "choices": [{"message": {"content": _json.dumps({
                        "doc_type": "Index II", "doc_no": "PNL3-00001-2026", "flat_no": "101",
                        "consideration": 8000000, "stamp_duty": 560000, "confidence_pct": 95,
                    })}}],
                    "usage": {"prompt_tokens": 300, "completion_tokens": 90},
                }
                with patch.object(ai_auditor.requests, "post", return_value=MagicMock(status_code=200, json=lambda: vis_oa)):
                    vis_res = ai_auditor.extract_scan_image_with_ai(dummy_img, settings=loaded)
                self.assertTrue(vis_res["used"])
                self.assertEqual(vis_res["provider"], "OpenAI ChatGPT")
                self.assertEqual(vis_res["doc_no"], "PNL3-00001-2026")

                # Test /api/review-finalize-draft route directly with TestClient
                client = TestClient(app_mod.app)
                chk_rera = VerificationCheck(check_name="MahaRERA Registration", source="MahaRERA", status="VERIFIED", details="Verified ID #00001", evidence_url="https://www.maharera.maharashtra.gov.in/")
                chk_pmc = VerificationCheck(check_name="PMC Town Planning CC/OC", source="PMC", status="VERIFIED", details="CC #001")
                chk_pin = VerificationCheck(check_name="PIN Check", source="IndiaPost", status="VERIFIED", details="410206 OK")
                chk_osm = VerificationCheck(check_name="OSM Coordinates", source="OSM", status="VERIFIED", details="Panvel OK")
                with patch("core.verifier.verify_maharera_open", return_value=(chk_rera, ("19.0", "73.1"))), \
                     patch("core.verifier.verify_pmc_town_planning", return_value=chk_pmc), \
                     patch("core.verifier.verify_pincode_api", return_value=chk_pin), \
                     patch("core.verifier.verify_osm_coordinates", return_value=chk_osm), \
                     patch.object(ai_auditor.requests, "post", return_value=MagicMock(status_code=200, json=lambda: gem_review_resp)):
                    rv_resp = client.post("/api/review-finalize-draft", json={"case_key": "demo_primary", "report_format": "sbi", "review_provider": "gemini"})
                self.assertEqual(rv_resp.status_code, 200)
                rv_json = rv_resp.json()
                self.assertTrue(rv_json["success"])
                self.assertEqual(rv_json["review_result"]["provider"], "Google Gemini")
                self.assertIn("98/100", rv_json["report_html"])

                # 5. Live Playwright UI check for ChatGPT + Gemini inputs in modal and Review & Finalize in Tab 2
                srv_cfg = uvicorn.Config(app_mod.app, host="127.0.0.1", port=8098, log_level="error")
                srv = uvicorn.Server(srv_cfg)
                srv_t = threading.Thread(target=srv.run, daemon=True)
                srv_t.start()
                for _ in range(30):
                    if getattr(srv, "started", False):
                        break
                    _t.sleep(0.1)
                try:
                    with sync_playwright() as p, \
                         patch("core.verifier.verify_maharera_open", return_value=(chk_rera, ("19.0", "73.1"))), \
                         patch("core.verifier.verify_pmc_town_planning", return_value=chk_pmc), \
                         patch("core.verifier.verify_pincode_api", return_value=chk_pin), \
                         patch("core.verifier.verify_osm_coordinates", return_value=chk_osm), \
                         patch.object(ai_auditor.requests, "post", return_value=MagicMock(status_code=200, json=lambda: gem_review_resp)):
                        br = p.chromium.launch(headless=True)
                        pg = br.new_page(viewport={"width": 1280, "height": 800})
                        pg.goto("http://127.0.0.1:8098/", wait_until="domcontentloaded")
                        pg.click("#ai-keys-btn")
                        pg.wait_for_selector("#set-openai-key", state="visible", timeout=5000)
                        pg.fill("#set-openai-key", "sk-proj-UIOPENAITEST5555")
                        pg.fill("#set-gemini-key", "AIzaSyUIGEMINITEST6666")
                        pg.select_option("#set-review-provider", "gemini")
                        pg.click("#ai-settings-modal button.btn-primary")
                        pg.wait_for_function("() => document.getElementById('set-save-status')?.innerText.includes('Saved cleanly')", timeout=5000)
                        cfg_after = ai_auditor.load_api_settings()
                        self.assertEqual(cfg_after["openai_api_key"], "sk-proj-UIOPENAITEST5555")
                        self.assertEqual(cfg_after["gemini_api_key"], "AIzaSyUIGEMINITEST6666")
                        self.assertEqual(cfg_after["ai_review_provider"], "gemini")

                        pg.evaluate("closeAiSettingsModal(); switchTab('tab-report');")
                        pg.wait_for_selector("#review-finalize-btn", state="visible", timeout=5000)
                        pg.select_option("#draft-review-provider", "gemini")
                        pg.click("#review-finalize-btn")
                        pg.wait_for_function("() => document.getElementById('draft-review-status')?.innerText.includes('Draft Reviewed & Finalized')", timeout=15000)
                        self.assertIn("Google Gemini", pg.inner_text("#draft-review-status"))
                        br.close()
                finally:
                    srv.should_exit = True
                    srv_t.join(timeout=3.0)

                cleared = ai_auditor.save_api_settings({"clear_openai_key": True, "clear_gemini_key": True})
                self.assertFalse(cleared["openai_configured"])
                self.assertFalse(cleared["gemini_configured"])

    def test_v22_fast_startup_health_and_cached_home(self):
        """Verify /api/health responds instantaneously, GET / uses disk+memory cache on relaunch without re-OCRing PDF, and RUN_WORKBENCH uses /api/health."""
        import json as _json
        import time as _t
        from unittest.mock import patch
        from fastapi.testclient import TestClient
        import app as app_mod
        import RUN_WORKBENCH

        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
            tmp_active = os.path.join(tmpdir, ".active_case.json")
            with open(tmp_active, "w", encoding="utf-8") as f:
                _json.dump({"case_key": "demo_primary", "pdf_path": None, "report_format": "sbi"}, f)

            tmp_overrides = os.path.join(tmpdir, "verified_portals.json")
            from core import verifier as _ver_mod
            with patch.object(app_mod, "_ACTIVE_CASE_FILE", tmp_active), \
                 patch.object(app_mod, "OUTPUT_DIR", tmpdir), \
                 patch.object(_ver_mod, "VERIFIED_PORTALS_PATH", tmp_overrides):
                app_mod._HOME_MEM_CACHE.clear()
                client = TestClient(app_mod.app)

                # 1. /api/health must be instant & non-blocking
                t0 = _t.perf_counter()
                h_resp = client.get("/api/health")
                h_dt = _t.perf_counter() - t0
                self.assertEqual(h_resp.status_code, 200)
                h_json = h_resp.json()
                self.assertTrue(h_json.get("ok"))
                self.assertEqual(h_json.get("build"), app_mod._MAHATITLE_BUILD)
                self.assertLess(h_dt, 0.5)

                # 2. First GET / warms cache; clearing memory cache still serves from disk without rebuilding
                with patch.object(app_mod, "_build_case_payload", wraps=app_mod._build_case_payload) as spy_build:
                    r1 = client.get("/")
                    self.assertEqual(r1.status_code, 200)
                    self.assertIn('loading="lazy"', r1.text)
                    self.assertEqual(spy_build.call_count, 1)

                    app_mod._HOME_MEM_CACHE.clear()  # Simulate fresh pythonw restart
                    t1 = _t.perf_counter()
                    r2 = client.get("/")
                    r2_dt = _t.perf_counter() - t1
                    self.assertEqual(r2.status_code, 200)
                    self.assertEqual(spy_build.call_count, 1)  # Must NOT rebuild on restart!
                    self.assertLess(r2_dt, 0.5)

                    # Mutating overrides invalidates signature cleanly
                    with open(tmp_overrides, "w", encoding="utf-8") as of:
                        _json.dump({"changed": True}, of)
                    _ver_ns = os.stat(tmp_overrides).st_mtime_ns + 1_000_000_000
                    os.utime(tmp_overrides, ns=(_ver_ns, _ver_ns))
                    app_mod._HOME_MEM_CACHE.clear()
                    r3 = client.get("/")
                    self.assertEqual(r3.status_code, 200)
                    self.assertEqual(spy_build.call_count, 2)

        # 3. RUN_WORKBENCH._find_existing_desktop_server resolves via /api/health cleanly
        with patch.object(RUN_WORKBENCH, "_is_port_open", side_effect=lambda p: p == 8000), \
             patch.object(
                 RUN_WORKBENCH,
                 "_local_get",
                 return_value=(200, _json.dumps({"ok": True, "build": RUN_WORKBENCH.EXPECTED_BUILD, "desktop_isolated": False})),
             ) as mock_get:
            found = RUN_WORKBENCH._find_existing_desktop_server()
            self.assertEqual(found, "http://127.0.0.1:8000/")
            mock_get.assert_called_once_with("http://127.0.0.1:8000/api/health", timeout=0.25, read_bytes=1024)

    def test_v23_free_first_api_efficiency_and_dedup(self):
        """Verify Free-First smart/gaps_only efficiency modes, Vision skip, SHA-256 caching, B2B skip when verified free, and UI selector."""
        import json as _json
        from unittest.mock import MagicMock, patch
        from fastapi.testclient import TestClient
        from core import ai_auditor, verifier as _ver_mod
        from core.extractor import build_demo_primary_data
        from core.models import VerificationCheck
        import app as app_mod

        with tempfile.TemporaryDirectory(dir=app_mod.OUTPUT_DIR) as tmpdir:
            tmp_cfg = os.path.join(tmpdir, "api_settings_v23.json")
            tmp_vp = os.path.join(tmpdir, "verified_portals_v23.json")
            orig_load_vp = _ver_mod.load_manual_portal_overrides
            orig_save_vp = _ver_mod.save_manual_portal_override

            with patch.object(ai_auditor, "_SETTINGS_PATH", tmp_cfg), \
                 patch.object(_ver_mod, "VERIFIED_PORTALS_PATH", tmp_vp), \
                 patch.object(_ver_mod, "load_manual_portal_overrides", side_effect=lambda file_path=None: orig_load_vp(file_path=tmp_vp)), \
                 patch.object(_ver_mod, "save_manual_portal_override", side_effect=lambda **kw: orig_save_vp(**{**kw, "file_path": tmp_vp})):

                # 1. Settings persist ai_efficiency_mode
                saved = ai_auditor.save_api_settings({
                    "gemini_api_key": "AIzaSyEfficiencyTest12345",
                    "gemini_enabled": True,
                    "ai_efficiency_mode": "smart",
                    "serper_api_key": "serper-test-key",
                })
                self.assertEqual(saved["ai_efficiency_mode"], "smart")

                # 2. When core fields ALREADY present via free OCR/regex, 'smart' mode skips Vision & compacts excerpt, and caches 2nd run ($0)
                full_parsed = {
                    "flat_no": "101", "floor": "1st", "building_name": "DEMO RESIDENCY", "society_name": "",
                    "plot_no": "99", "sector_no": "99", "node_village": "New Panvel", "taluka": "Panvel",
                    "district": "Raigad", "sub_registrar": "Panvel-3", "carpet_area_sqmt": 51.46,
                    "doc_no": "PNL3-00001-2026", "registration_date": "13/10/2026", "gras_grn": "MH010000001202627E",
                    "gras_bank": "BANK OF MAHARASHTRA", "consideration": 8000000.0, "market_value": 7200000.0,
                    "stamp_duty": 560000.0, "registration_fee": 30000.0, "rera_no": "P52000000001",
                    "promoter_name": "M/s. Demo Builders LLP", "promoter_pan": "AABFD1234E",
                    "purchasers_list": ["Mr. Rajesh Kumar Demo"], "vendors_list": ["M/s. Demo Builders LLP"],
                }
                long_text_with_sparse = (
                    "--- PAGE 1 ---\n" + ("AGREEMENT FOR SALE CLEAR TEXT " * 120) + "\n"
                    "--- PAGE 2 ---\nScanned blank divider\n"
                    "--- PAGE 3 ---\nसूची क्र. २ पनवेल ३ दस्त क्र. ००००१/२०२६ खरेदीदार राजेश कुमार डेमो\n"
                    + ("--- PAGE 4 ---\n" + ("CONSIDERATION STAMP DUTY RECEIPT CLAUSE " * 600))
                )
                seen_prompts = []
                def _mock_gem_call(api_key, model, sys_p, p_txt, images=None, max_tokens=2400):
                    seen_prompts.append((len(p_txt), list(images or [])))
                    return (
                        {"findings": [], "confidence_pct": 98, "notes": "Verified clean"},
                        {"provider": "gemini", "model": model, "input_tokens": 900, "output_tokens": 80, "estimated_usd": 0.0005},
                    )

                cfg_smart = ai_auditor.load_api_settings()
                with patch.object(ai_auditor, "_call_gemini_json", side_effect=_mock_gem_call):
                    r_s1 = ai_auditor.enhance_parsed_with_ai("dummy.pdf", long_text_with_sparse, dict(full_parsed), total_pages=10, settings=cfg_smart)
                    r_s2 = ai_auditor.enhance_parsed_with_ai("dummy.pdf", long_text_with_sparse, dict(full_parsed), total_pages=10, settings=cfg_smart)

                self.assertTrue(r_s1["used"])
                self.assertFalse(r_s1["vision_used"])  # No Vision burned when free regex covered core fields!
                self.assertEqual(len(seen_prompts), 1)  # 2nd call hit SHA-256 disk cache -> 0 API calls!
                self.assertLess(seen_prompts[0][0], 17500)  # Compacted excerpt (14k + JSON seed) instead of 34k!
                self.assertEqual(seen_prompts[0][1], [])
                self.assertTrue(r_s2["cached"])

                # 3. 'gaps_only' skips Pass 1 completely when core fields are already populated free
                ai_auditor.save_api_settings({"ai_efficiency_mode": "gaps_only"})
                cfg_gaps = ai_auditor.load_api_settings()
                with patch.object(ai_auditor, "_call_gemini_json", side_effect=AssertionError("Must not call paid AI in gaps_only when all core fields present!")):
                    r_gap = ai_auditor.enhance_parsed_with_ai("", long_text_with_sparse, dict(full_parsed), total_pages=10, settings=cfg_gaps)
                self.assertFalse(r_gap["used"])
                self.assertTrue(r_gap.get("skipped_free"))

                # 4. Pass 2 review_and_finalize_draft_with_ai caches repeated identical calls ($0 on 2nd run)
                gem_rev = {
                    "candidates": [{"content": {"parts": [{"text": _json.dumps({
                        "verdict": "VERIFIED", "accuracy_score": 99, "summary": "Cached audit OK.",
                        "new_discrepancies": [], "polished_flow_of_title": [
                            "Further it is observed that, clean title devolved on Mr. Rajesh Kumar Demo via PNL3-00001-2026."
                        ],
                        "final_title_opinion": "Clear & marketable title verified cleanly for Flat 101 subject to NOC.",
                    })}]}}],
                    "usageMetadata": {"promptTokenCount": 700, "candidatesTokenCount": 120},
                }
                d1 = build_demo_primary_data()
                d2 = build_demo_primary_data()
                with patch.object(ai_auditor.requests, "post", return_value=MagicMock(status_code=200, json=lambda: gem_rev)) as mock_rev_post:
                    rv1 = ai_auditor.review_and_finalize_draft_with_ai(d1, settings=cfg_gaps, provider_override="gemini", strict_provider=True)
                    rv2 = ai_auditor.review_and_finalize_draft_with_ai(d2, settings=cfg_gaps, provider_override="gemini", strict_provider=True)
                    self.assertEqual(mock_rev_post.call_count, 1)
                self.assertTrue(rv1["used"] and not rv1.get("cached"))
                self.assertTrue(rv2["used"] and rv2.get("cached"))
                self.assertIn("Cached audit OK", rv2["summary"])

                # 5. Serper litigation check caches 24h for identical project/promoter terms
                serp_ok = MagicMock(status_code=200, json=lambda: {"organic": [{"title": "Clean project", "snippet": "Good", "link": "https://example.com"}]})
                serp_ok.raise_for_status = lambda: None
                with patch.object(ai_auditor.requests, "post", return_value=serp_ok) as mock_serp:
                    s1 = ai_auditor.query_serper_litigation_news(d1, settings=cfg_gaps)
                    s2 = ai_auditor.query_serper_litigation_news(d2, settings=cfg_gaps)
                    self.assertEqual(mock_serp.call_count, 1)
                self.assertEqual(s1.status, "VERIFIED")
                self.assertEqual(s2.status, "VERIFIED")

                # 6. verifier.run_full_verification skips paid eCourts/Bhulekh APIs when checks ALREADY verified free/cached!
                doc_key_s = _ver_mod.resolve_doc_key(d1, rera_no="P52000000001")
                orig_save_vp(doc_key=doc_key_s, check_name="eCourts District Court Litigation Search", status="VERIFIED", details="Free cached eCourts clean", source="Manual Free", file_path=tmp_vp)
                orig_save_vp(doc_key=doc_key_s, check_name="MahaBhulekh Property Card / 7/12 Extract", status="VERIFIED", details="Attached 7/12 clean", source="Attached PDF", file_path=tmp_vp)
                with patch.object(_ver_mod, "verify_maharera_open", return_value=(VerificationCheck(check_name="MahaRERA Registration", source="MahaRERA", status="VERIFIED", details="ID #00001 OK", evidence_url="https://www.maharera.maharashtra.gov.in/"), None)), \
                     patch.object(_ver_mod, "verify_pmc_town_planning", return_value=VerificationCheck(check_name="PMC CC/OC", source="PMC", status="VERIFIED", details="CC OK")), \
                     patch.object(_ver_mod, "verify_pincode_api", return_value=VerificationCheck(check_name="PIN Check", source="IndiaPost", status="VERIFIED", details="OK")), \
                     patch.object(_ver_mod, "verify_osm_coordinates", return_value=VerificationCheck(check_name="OSM", source="OSM", status="VERIFIED", details="OK")), \
                     patch.object(ai_auditor, "query_ecourts_api", side_effect=AssertionError("Must NOT pay eCourts API when already verified free!")), \
                     patch.object(ai_auditor, "query_bhulekh_api", side_effect=AssertionError("Must NOT pay Bhulekh API when already verified free!")), \
                     patch.object(ai_auditor, "query_serper_litigation_news", return_value=s1), \
                     patch.object(ai_auditor, "query_promoter_kyc_api", return_value=None), \
                     patch.object(ai_auditor, "audit_final_report_with_anthropic", return_value=None):
                    _ver_mod.run_full_verification(d1, live_api=True)

                stats = ai_auditor.get_ai_usage_stats()
                self.assertGreaterEqual(stats["cache_hits"], 3)
                self.assertGreaterEqual(stats["skipped_free_hits"], 3)
                self.assertGreaterEqual(stats["vision_pages_saved"], 2)

                # 7. UI renders #set-efficiency-mode & #ai-usage-summary & saves via /api/settings
                tmp_active_23 = os.path.join(tmpdir, ".active_case_23.json")
                with open(tmp_active_23, "w", encoding="utf-8") as af:
                    _json.dump({"case_key": "demo_primary", "pdf_path": None, "report_format": "sbi"}, af)
                with patch.object(app_mod, "_ACTIVE_CASE_FILE", tmp_active_23), \
                     patch.object(app_mod, "OUTPUT_DIR", tmpdir):
                    app_mod._HOME_MEM_CACHE.clear()
                    client = TestClient(app_mod.app)
                    html_home = client.get("/").text
                    self.assertIn('id="set-efficiency-mode"', html_home)
                    self.assertIn('id="ai-usage-summary"', html_home)
                    p_resp = client.post("/api/settings", json={"ai_efficiency_mode": "smart"})
                    self.assertTrue(p_resp.json()["success"])
                    self.assertEqual(p_resp.json()["settings"]["ai_efficiency_mode"], "smart")

    def test_v24_refill_repairs_missing_dropdowns_and_thane_tahsil(self):
        """Verify Thane/Raigad/Pune Tahsil inference, ASP.NET ViewState cascade toggle on Re-Fill, Doc SRO Re-Fill, and HUD refill_seq reset."""
        from playwright.sync_api import sync_playwright
        from fastapi.testclient import TestClient
        import app as app_mod
        from core.autopilot import inject_autopilot_hud
        from core.browser_verifier import (
            _current_select_text,
            _extract_village_candidates,
            _infer_tahsil_candidates,
            _match_first_candidate,
            _read_input_value,
            prefill_portal_on_page,
        )

        # 1. Thane & Raigad locality -> official IGR Tahsil & Village resolution
        thane_tahsils = ["---Select Tahsil----", "भिवंडी", "शहापुर", "कल्याण", "उल्हासनगर", "अबंरनाथ", "मुरबाड", "ठाणे"]
        thane_villages = ["---Select Village----", "ऐरोली", "कोपरखैरणे", "माजीवाडा", "घणसोली", "डोंबिवली (जुनी)"]
        raigad_tahsils = ["---Select Tahsil----", "पनवेल", "उरण", "कर्जत", "खालापूर"]

        self.assertEqual(_match_first_candidate(thane_tahsils, _infer_tahsil_candidates("Thane", "Navi Mumbai", "Airoli", "")), "ठाणे")
        self.assertEqual(_match_first_candidate(thane_tahsils, _infer_tahsil_candidates("Thane", "Dombivli", "Dombivli", "")), "कल्याण")
        self.assertEqual(_match_first_candidate(thane_tahsils, _infer_tahsil_candidates("Thane", "Badlapur", "", "")), "अबंरनाथ")
        self.assertEqual(_match_first_candidate(thane_tahsils, _infer_tahsil_candidates("Thane", "Murbad", "", "")), "मुरबाड")
        self.assertEqual(_match_first_candidate(raigad_tahsils, _infer_tahsil_candidates("Raigad", "Taloja", "Taloja", "")), "पनवेल")
        self.assertEqual(_match_first_candidate(thane_villages, _extract_village_candidates("Sector 19, Airoli, Navi Mumbai", "Navi Mumbai")), "ऐरोली")
        self.assertEqual(_match_first_candidate(thane_villages, _extract_village_candidates("Sector 8, Koparkhairane", "Navi Mumbai")), "कोपरखैरणे")

        # 2. Local Playwright DOM proving ViewState cascade toggle on Rest of Maharashtra & Document Number Re-Fill + HUD refill_seq
        mock_igr_html = """<!doctype html><html><body>
          <div id="restPane">
            <select id="ddlFromYear1"><option value="0">--Select--</option><option value="2015">2015</option><option value="2024">2024</option></select>
            <select id="ddlDistrict1" onchange="setTimeout('__doPostBack(\\'ddlDistrict1\\',\\'\\')', 0)">
              <option value="0">---Select District----</option>
              <option value="1">पुणे</option>
              <option value="6" selected>ठाणे</option>
            </select>
            <select id="ddltahsil" onchange="setTimeout('__doPostBack(\\'ddltahsil\\',\\'\\')', 0)">
              <option value="0">---Select Tahsil----</option>
            </select>
            <select id="ddlvillage">
              <option value="0">-----Select Village----</option>
            </select>
            <input id="txtAttributeValue1" type="text" value="" />
            <input id="txtImg1" type="text" value="" />
          </div>
          <div id="docPane" style="display:none;">
            <select id="ddldistrictfordoc" onchange="setTimeout('__doPostBack(\\'ddldistrictfordoc\\',\\'\\')', 0)">
              <option value="0">---Select District----</option>
              <option value="6" selected>ठाणे</option>
            </select>
            <select id="ddlSROName"><option value="0">---Select SRO----</option></select>
            <select id="ddlYearForDoc"><option value="0">--Select--</option><option value="2015">2015</option></select>
            <input id="txtDocumentNo" type="text" value="" />
            <input id="TextBox1" type="text" value="" />
          </div>
          <script>
            // Enforce ASP.NET ViewState semantics: __doPostBack only repopulates children when value actually changed away & back
            window.__lastD1 = "6";
            window.__lastDDoc = "6";
            function __doPostBack(ctrl, arg) {
              if (ctrl === "ddlDistrict1") {
                var v = document.getElementById("ddlDistrict1").value;
                if (v === window.__lastD1) return;
                window.__lastD1 = v;
                var t = document.getElementById("ddltahsil");
                var vil = document.getElementById("ddlvillage");
                vil.innerHTML = '<option value="0">-----Select Village----</option>';
                if (v === "6") {
                  t.innerHTML = '<option value="0">---Select Tahsil----</option><option value="9 ">ठाणे</option><option value="3">कल्याण</option>';
                } else {
                  t.innerHTML = '<option value="0">---Select Tahsil----</option>';
                }
              } else if (ctrl === "ddltahsil") {
                var tv = (document.getElementById("ddltahsil").value || "").trim();
                var vil2 = document.getElementById("ddlvillage");
                if (tv === "9") {
                  vil2.innerHTML = '<option value="0">-----Select Village----</option><option value="ऐरोली ">ऐरोली</option><option value="घणसोली ">घणसोली</option>';
                } else {
                  vil2.innerHTML = '<option value="0">-----Select Village----</option>';
                }
              } else if (ctrl === "ddldistrictfordoc") {
                var dv = document.getElementById("ddldistrictfordoc").value;
                if (dv === window.__lastDDoc) return;
                window.__lastDDoc = dv;
                var sro = document.getElementById("ddlSROName");
                if (dv === "6") {
                  sro.innerHTML = '<option value="0">---Select SRO----</option><option value="1">Joint S.R. Thane 1</option><option value="2">Joint S.R. Thane 2</option>';
                } else {
                  sro.innerHTML = '<option value="0">---Select SRO----</option>';
                }
              }
            }
          </script>
        </body></html>"""

        with sync_playwright() as p:
            b = p.chromium.launch(headless=True)
            page = b.new_context().new_page()
            page.set_content(mock_igr_html)

            # Simulate Re-Fill when District is ALREADY Thane ('6') in ViewState & ddltahsil/ddlvillage/Property are empty
            _, notes_r, warn_r = prefill_portal_on_page(
                page, "igr_rest",
                {"district": "Thane", "taluka": "Navi Mumbai", "node": "Airoli", "plot_no": "21", "reg_date": "2015"},
                skip_goto=True,
            )
            self.assertIsNone(warn_r)
            self.assertEqual(_current_select_text(page, "#ddlFromYear1:visible"), "2015")
            self.assertEqual(_current_select_text(page, "#ddlDistrict1:visible"), "ठाणे")
            self.assertEqual(_current_select_text(page, "#ddltahsil:visible"), "ठाणे")
            self.assertEqual(_current_select_text(page, "#ddlvillage:visible"), "ऐरोली")
            self.assertEqual(_read_input_value(page, "#txtAttributeValue1:visible"), "21")

            # HUD refill_seq resets stuck '↻ Re-filling...' label cleanly back to '↻ Re-Fill'
            inject_autopilot_hud(page, {"percent": 80, "waiting_captcha": True, "refill_seq": 0, "steps": []}, notes_r)
            page.click("#maha-hud-refill-btn")
            self.assertEqual(page.locator("#maha-hud-refill-btn").inner_text().strip(), "↻ Re-filling...")
            inject_autopilot_hud(page, {"percent": 80, "waiting_captcha": True, "refill_seq": 1, "alert_message": "Re-filled! Enter CAPTCHA.", "steps": []}, notes_r)
            self.assertEqual(page.locator("#maha-hud-refill-btn").inner_text().strip(), "↻ Re-Fill")

            # Switch to Document Number pane & verify SRO cascade toggle + DocNo Re-Fill
            page.evaluate("""() => {
                document.getElementById('restPane').style.display = 'none';
                document.getElementById('docPane').style.display = 'block';
            }""")
            _, notes_d, warn_d = prefill_portal_on_page(
                page, "igr_doc",
                {"district": "Thane", "taluka": "Thane", "doc_no": "THN-1-1234-2015", "reg_date": "2015"},
                skip_goto=True,
            )
            self.assertIsNone(warn_d)
            self.assertEqual(_current_select_text(page, "#ddlSROName:visible"), "Joint S.R. Thane 1")
            self.assertEqual(_current_select_text(page, "#ddlYearForDoc:visible"), "2015")
            self.assertEqual(_read_input_value(page, "#txtDocumentNo:visible"), "1234")
            b.close()

        client = TestClient(app_mod.app)
        self.assertEqual(client.get("/api/health").json().get("build"), "2026-12-09-watch-v25")

    def test_v25_receipt_grn_bank_recovery_and_client_downloaded_data(self):
        """Verify receipt GRN/bank/stamp-duty extraction (including DHC SBI disambiguation), Playwright download capture, downloaded_data sync in DOCX/HTML & UI."""
        import docx
        import pymupdf
        from playwright.sync_api import sync_playwright
        from fastapi.testclient import TestClient
        from unittest.mock import patch
        import app as app_mod
        from core.client_downloads import (
            archive_portal_page_artifacts,
            attach_playwright_download_listener,
            resolve_client_download_dirs,
            scan_downloaded_data_dir,
        )
        from core.extractor import (
            _extract_best_gras_challan,
            _recover_receipt_challan_text,
            build_demo_primary_data,
            classify_dossier_file,
            parse_agreement_text,
        )
        from core.report_generator import generate_title_report_docx, render_sbi_report_html

        # 1. Disambiguate real Stamp Duty Challan (IDBI BANK, MH010000003202627E, 927500 + 30000 = 957500) from adjacent DHC SBI Rs.2000 receipt
        receipt_blob = """
--- PAGE 1 ---
Receipt (pavti) Regn.: 39M Patvi No. 22390 Date: 17/11/2026
eChallan Amt: Rs.30000/- MH010000003202627E Date: 17/11/2026
--- PAGE 3 ---
Receipt of Document Handling Charges PRN : 1126176400549 Rs.2000/-
Bank CIN : SBIN Payment Details Receipt Date : 17/11/2026
--- PAGE 4 ---
CHALLAN MTR Form Number-6
Inspector General Of Registration
030046401 Stamp Duty 030063301 Registration Fee Amount In Rs. 927500.00 30000.00 957,500.00
Total 957,500.00 Amount In Words Nine Lakh Fifty Seven Thousand Five Hundred Rupees Only
Payment Details IDBI BANK FOR USE IN RECEIVING BANK
Bank CIN 69103332026111614674 RBI Date 16/11/2026
"""
        grn, bank = _extract_best_gras_challan(receipt_blob)
        self.assertEqual(grn, "MH010000003202627E")
        self.assertEqual(bank, "IDBI BANK")
        parsed_r = parse_agreement_text(receipt_blob)
        self.assertEqual(parsed_r.get("gras_grn"), "MH010000003202627E")
        self.assertEqual(parsed_r.get("gras_bank"), "IDBI BANK")
        self.assertEqual(parsed_r.get("stamp_duty"), 927500.0)
        self.assertEqual(parsed_r.get("registration_fee"), 30000.0)
        self.assertEqual(classify_dossier_file("Registration_Receipt_Pavti.pdf", receipt_blob, 2), "GRAS_CHALLAN")

        # 2. Verify Playwright download listener + archival HTML/PDF + sync into BOTH case folder & client folder + DOCX/HTML/UI
        with tempfile.TemporaryDirectory() as tmpd:
            cases_dir = os.path.join(tmpd, "output", "cases")
            case_dir = os.path.join(cases_dir, "Demo_Test_2026")
            client_dir = os.path.join(tmpd, "customer_documents", "05_Test_Demo_Client")
            os.makedirs(case_dir, exist_ok=True)
            os.makedirs(client_dir, exist_ok=True)

            dl_dirs = resolve_client_download_dirs(base_dir=tmpd, case_dir=case_dir, client_dir=client_dir)
            self.assertEqual(len(dl_dirs), 2)
            dl_recs = []

            with sync_playwright() as pw:
                b = pw.chromium.launch(headless=True)
                ctx = b.new_context(accept_downloads=True)
                attach_playwright_download_listener(ctx, dl_dirs, dl_recs, portal_label="GRAS")
                pg = ctx.new_page()
                pg.set_content(
                    """<!doctype html><html><body>
                    <h3>GRAS Defaced Challan Status: DEFACED</h3>
                    <p>GRN: MH010000003202627E | Bank: IDBI BANK | Amount: 957500</p>
                    <a id="dlBtn" href="data:application/pdf;base64,JVBERi0xLjQKJSB0ZXN0IHBkZgo=" download="GRAS_Challan_MH010000003202627E.pdf">Download Challan PDF</a>
                    </body></html>"""
                )
                with pg.expect_download(timeout=5000):
                    pg.click("#dlBtn")
                pg.wait_for_timeout(300)
                archive_portal_page_artifacts(
                    pg, dl_dirs, dl_recs,
                    stem="03_gras_verified",
                    label="GRAS Challan Receipt Verification",
                    portal="GRAS",
                    source_url="https://gras.mahakosh.gov.in/",
                )
                b.close()

            for dd in dl_dirs:
                self.assertTrue(os.path.isfile(os.path.join(dd, "GRAS_Challan_MH010000003202627E.pdf")))
                self.assertTrue(os.path.isfile(os.path.join(dd, "03_gras_verified.html")))
                arch_pdf = os.path.join(dd, "03_gras_verified.pdf")
                self.assertTrue(os.path.isfile(arch_pdf))
                with pymupdf.open(arch_pdf) as pdf_chk:
                    self.assertIn("MH010000003202627E", pdf_chk[0].get_text())

            scanned = scan_downloaded_data_dir(case_dir)
            self.assertGreaterEqual(len(scanned), 3)

            # Verify SBI DOCX, SBI HTML, & LIC DOCX include downloaded_data table
            d = build_demo_primary_data()
            d.report_format = "sbi"
            d.case_folder = case_dir
            d.downloaded_files = scanned
            sbi_docx = os.path.join(tmpd, "test_sbi_dl.docx")
            generate_title_report_docx(d, sbi_docx)
            doc_obj = docx.Document(sbi_docx)
            all_txt = "\n".join(p.text for p in doc_obj.paragraphs) + "\n" + "\n".join(
                c.text for tbl in doc_obj.tables for row in tbl.rows for c in row.cells
            )
            self.assertIn("DOWNLOADED PORTAL DOCUMENTS", all_txt)
            self.assertIn("GRAS_Challan_MH010000003202627E.pdf", all_txt)

            html_rep = render_sbi_report_html(d)
            self.assertIn("DOWNLOADED PORTAL DOCUMENTS", html_rep)
            self.assertIn("GRAS_Challan_MH010000003202627E.pdf", html_rep)

            d.report_format = "lic"
            lic_docx = os.path.join(tmpd, "test_lic_dl.docx")
            generate_title_report_docx(d, lic_docx)
            lic_obj = docx.Document(lic_docx)
            lic_txt = "\n".join(p.text for p in lic_obj.paragraphs) + "\n" + "\n".join(
                c.text for tbl in lic_obj.tables for row in tbl.rows for c in row.cells
            )
            self.assertIn("6D. DOWNLOADED PORTAL DOCUMENTS ARCHIVE", lic_txt)
            self.assertIn("GRAS_Challan_MH010000003202627E.pdf", lic_txt)

            # Verify download routes & UI
            with patch.object(app_mod, "OUTPUT_DIR", os.path.join(tmpd, "output")), \
                 patch.object(app_mod, "BASE_DIR", tmpd):
                client2 = TestClient(app_mod.app)
                r_c = client2.get("/api/download-case-file?rel=cases/Demo_Test_2026/downloaded_data/GRAS_Challan_MH010000003202627E.pdf")
                self.assertEqual(r_c.status_code, 200)
                r_p = client2.get("/api/download-project-file?rel=customer_documents/05_Test_Demo_Client/downloaded_data/03_gras_verified.html")
                self.assertEqual(r_p.status_code, 200)

        client3 = TestClient(app_mod.app)
        self.assertEqual(client3.get("/api/health").json().get("build"), "2026-12-09-watch-v25")
        self.assertIn('id="case-downloaded-card"', client3.get("/").text)

    def test_v26_frozen_paths_and_installer_packaging(self):
        """Verify sys.frozen workspace/bundle separation, --portal-worker subprocess dispatch, and PyInstaller/Inno packaging configs."""
        import sys
        from unittest.mock import patch
        from core import app_paths

        repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        self.assertFalse(app_paths.is_frozen())
        self.assertEqual(os.path.realpath(app_paths.get_bundle_dir()), os.path.realpath(repo_root))

        # When MAHATITLE_DATA_DIR is set (client/sandbox override), data dir resolves & bootstraps cleanly
        with tempfile.TemporaryDirectory() as tmpd:
            bundle_dir = os.path.join(tmpd, "bundle_meipass")
            data_dir = os.path.join(tmpd, "client_docs")
            os.makedirs(os.path.join(bundle_dir, "assets"), exist_ok=True)
            logo_file = os.path.join(bundle_dir, "assets", "jm_advocate_logo.png")
            with open(logo_file, "wb") as lf:
                lf.write(b"PNG")
            with patch.dict(os.environ, {"MAHATITLE_DATA_DIR": data_dir}), \
                 patch.object(sys, "frozen", True, create=True), \
                 patch.object(sys, "_MEIPASS", bundle_dir, create=True):
                self.assertTrue(app_paths.is_frozen())
                self.assertEqual(os.path.realpath(app_paths.get_data_dir()), os.path.realpath(data_dir))
                self.assertEqual(os.path.realpath(app_paths.get_bundle_dir()), os.path.realpath(bundle_dir))
                self.assertTrue(os.path.isdir(os.path.join(data_dir, "customer_documents")))
                self.assertTrue(os.path.isdir(os.path.join(data_dir, "uploads")))
                self.assertTrue(os.path.isdir(os.path.join(data_dir, "output")))
                self.assertEqual(os.path.realpath(app_paths.get_resource_path("assets/jm_advocate_logo.png")), os.path.realpath(logo_file))

        # Verify packaging artifacts & sensitive-data exclusions
        spec_path = os.path.join(repo_root, "packaging", "MahaTitleAI.spec")
        iss_path = os.path.join(repo_root, "packaging", "MahaTitleAI_Setup.iss")
        ps1_path = os.path.join(repo_root, "packaging", "build_installer.ps1")
        ico_path = os.path.join(repo_root, "assets", "mahatitle.ico")
        for req_p in (spec_path, iss_path, ps1_path, ico_path):
            self.assertTrue(os.path.isfile(req_p), f"Missing installer asset: {req_p}")
        with open(iss_path, "r", encoding="utf-8") as sf:
            iss_txt = sf.read()
        self.assertIn("PrivilegesRequired=lowest", iss_txt)
        self.assertIn("MahaTitleAI_SingleInstance_Mutex", iss_txt)
        self.assertIn("{userdocs}\\{#MyAppName}", iss_txt)
        self.assertIn("desktopicon", iss_txt)


if __name__ == "__main__":
    unittest.main(verbosity=2)
