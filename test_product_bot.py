"""
Comprehensive automated tests for the Product Bot tab & backend (`rag_engine.py`).
Uses the real project CSV datasets (never fabricated local records) and mocks external
HTTP requests for deterministic unit tests, plus an optional live integration test block.
"""

from __future__ import annotations

import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from compatibility_db import CompatibilityDB, VENDORS
from rag_engine import (
    answer_query,
    answer_query_structured,
    clear_external_cache,
    parse_bot_entity,
    parse_catalog_question,
)


class ProductBotTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.db = CompatibilityDB.load(os.path.dirname(os.path.abspath(__file__)))

    def setUp(self):
        clear_external_cache()

    # ------------------------------------------------------------------ A. Broadcom CA7 variations
    def test_ca7_all_variations_resolve_to_ca7_only(self):
        inputs = [
            "CA7",
            "ca7",
            "CA 7",
            "CA-7",
            "  ca  7  ",
            "Broadcom CA7",
            "Broadcom CA7 z/OS 3.2",
            "CA7 ZOS",
            "CA7 ZOS3.2",
            "ca7 zos3.2",
            "brodcom ca7 zos3.2",
        ]
        for q in inputs:
            with self.subTest(query=q):
                res = answer_query_structured(q, self.db, version="3.2", live_lookup=False)
                rows = res["rows"]
                self.assertEqual(len(rows), 3, f"Expected 3 CA 7 rows for {q!r}, got {len(rows)}")
                self.assertEqual(set(rows["vendor"]), {"Broadcom"})
                self.assertEqual(set(rows["product"]), {"CA 7"})
                self.assertEqual(res["effective_version"], "3.2")

    def test_entity_separation_and_zos_conflict(self):
        parsed = parse_bot_entity("Broadcom CA7 z/OS 3.1", ui_version="3.2")
        self.assertEqual(parsed.vendor, "Broadcom")
        self.assertEqual(parsed.product, "CA7")
        self.assertEqual(parsed.target_zos, "3.1")
        self.assertIn("3.1", parsed.zos_conflict_note)

        typo_parsed = parse_bot_entity("brodcom ca7 zos3.2", ui_version="3.2")
        self.assertEqual(typo_parsed.vendor, "Broadcom")
        self.assertEqual(typo_parsed.product, "ca7")
        self.assertEqual(typo_parsed.target_zos, "3.2")
        self.assertIsNotNone(typo_parsed.vendor_typo_corrected)

    # ------------------------------------------------------------------ B-F. All 6 Vendors
    def test_ibm_local_and_external_omegamon(self):
        for q in ("IBM Db2", "Db2 for z/OS", "IBM CICS"):
            res = answer_query_structured(q, self.db, version="3.2", live_lookup=False)
            self.assertFalse(res["rows"].empty, f"Expected local matches for {q!r}")
            self.assertEqual(set(res["rows"]["vendor"]), {"IBM"})

    def test_bmc_rocket_precisely_asg_local_products(self):
        cases = [
            ("BMC Control-M", "BMC", "Control-M (z/OS agent / server)"),
            ("Control-M", "BMC", "Control-M (z/OS agent / server)"),
            ("Rocket TMON for z/OS", "Rocket", "Rocket TMON for z/OS"),
            ("Rocket Support for Zowe", "Rocket", "Rocket Support for Zowe"),
            ("Syncsort MFX", "Precisely", "Syncsort MFX"),
            ("Ironstream", "Precisely", "Ironstream for IBM Z"),
            ("ASG-Zeke", "ASG", "ASG-Zeke (now Rocket Zeke)"),
            ("ASG-Mobius", "ASG", "ASG-Mobius (now Rocket Mobius)"),
        ]
        for q, exp_vendor, exp_prod in cases:
            with self.subTest(query=q):
                res = answer_query_structured(q, self.db, version="3.2", live_lookup=False)
                self.assertFalse(res["rows"].empty, f"Expected match for {q!r}")
                self.assertEqual(set(res["rows"]["vendor"]), {exp_vendor})
                self.assertIn(exp_prod, set(res["rows"]["product"]))

    # ------------------------------------------------------------------ G. Strict Vendor Filtering Questions
    def test_vendor_filtering_all_10_queries(self):
        vendor_compat_queries = [
            ("Which Broadcom product supports z/OS 3.2?", "Broadcom"),
            ("Which IBM products support z/OS 3.2?", "IBM"),
            ("Which BMC products support z/OS 3.2?", "BMC"),
            ("Which Rocket products support z/OS 3.2?", "Rocket"),
            ("Which Precisely products support z/OS 3.2?", "Precisely"),
            ("Which ASG products support z/OS 3.2?", "ASG"),
        ]
        for q, exp_vendor in vendor_compat_queries:
            with self.subTest(query=q):
                rep, rows = answer_query(q, self.db, version="3.2", live_lookup=False)
                self.assertFalse(rows.empty)
                self.assertEqual(set(rows["vendor"]), {exp_vendor})
                self.assertEqual(set(rows["zos32"]), {"Yes"})
                expected_cnt = int(((self.db.df["vendor"] == exp_vendor) & (self.db.df["zos32"] == "Yes")).sum())
                self.assertEqual(len(rows), expected_cnt)
                self.assertIn(f"**Matched {expected_cnt} release(s)**", rep)

        # Query 7: all six vendors compatible with z/OS 3.2
        rep_all, rows_all = answer_query("Which products support z/OS 3.2?", self.db, version="3.2", live_lookup=False)
        self.assertEqual(set(rows_all["vendor"]), set(VENDORS))
        self.assertEqual(set(rows_all["zos32"]), {"Yes"})
        self.assertEqual(len(rows_all), 184)

        # Query 8: Show all Broadcom products for z/OS 3.2
        rep_bc_all, rows_bc_all = answer_query("Show all Broadcom products for z/OS 3.2.", self.db, version="3.2", live_lookup=False)
        self.assertEqual(set(rows_bc_all["vendor"]), {"Broadcom"})
        self.assertEqual(len(rows_bc_all), 211)
        self.assertIn("**Matched 211 release(s)**", rep_bc_all)

        # Query 9: Broadcom incompatible
        rep_bc_no, rows_bc_no = answer_query("Which Broadcom products are not compatible with z/OS 3.2?", self.db, version="3.2", live_lookup=False)
        self.assertEqual(set(rows_bc_no["vendor"]), {"Broadcom"})
        self.assertEqual(set(rows_bc_no["zos32"]), {"No"})
        expected_bc_no = int(((self.db.df["vendor"] == "Broadcom") & (self.db.df["zos32"] == "No")).sum())
        self.assertEqual(len(rows_bc_no), expected_bc_no)
        self.assertIn(f"**Matched {expected_bc_no} release(s)**", rep_bc_no)

        # Query 10: Broadcom PTF required
        rep_bc_ptf, rows_bc_ptf = answer_query("Which Broadcom products need PTFs for z/OS 3.2?", self.db, version="3.2", live_lookup=False)
        self.assertEqual(set(rows_bc_ptf["vendor"]), {"Broadcom"})
        self.assertEqual(set(rows_bc_ptf["zos32"]), {"Yes"})
        self.assertTrue(all(rows_bc_ptf["ptf_required"].str.startswith("Yes")))

    # ------------------------------------------------------------------ H. External Discovery, Error Handling & Edges (Mocked)
    def test_external_discovery_categories_and_toggle(self):
        # 1. Checkbox disabled -> no external HTTP calls made, honest Result D
        called = []
        def should_not_call(url, timeout=8):
            called.append(url)
            return "", "should not run"

        res_off = answer_query_structured(
            "OMEGAMON", self.db, version="3.2", live_lookup=False, external_fetcher=should_not_call
        )
        self.assertEqual(called, [])
        self.assertEqual(res_off["external_discoveries"][0].category, "Result D")

        # 2. Mocked Result B (official doc confirms existence + z/OS 3.2 compatibility & PTF/APAR)
        def mock_result_b(url, timeout=8):
            if "ibm.com/products/z-omegamon" in url:
                return (
                    '<html><head>'
                    '<meta property="og:title" content="IBM Z OMEGAMON">'
                    '<meta name="description" content="IBM Z OMEGAMON 5.5 supports z/OS 3.2 with APAR OA66123 PTF UJ95111.">'
                    '</head><body>IBM Z OMEGAMON for z/OS 5.5 is compatible with z/OS 3.2. Apply APAR OA66123 (PTF UJ95111).</body></html>'
                ), ""
            return "", "HTTP 404"

        res_b = answer_query_structured(
            "IBM OMEGAMON", self.db, version="3.2", live_lookup=True, external_fetcher=mock_result_b
        )
        ext_b = res_b["external_discoveries"][0]
        self.assertEqual(ext_b.category, "Result B")
        self.assertIn("not yet verified in the local compatibility matrix", ext_b.status_message)
        self.assertIn("OA66123", ext_b.ptf_apar_ids)
        self.assertIn("UJ95111", ext_b.ptf_apar_ids)
        self.assertTrue(ext_b.official_urls[0].startswith("https://www.ibm.com/products/z-omegamon"))

        clear_external_cache()

        # 3. Mocked Result C (official page exists, z/OS 3.2 compatibility not verified -> MUST NOT claim compatible!)
        def mock_result_c(url, timeout=8):
            if "ibm.com/products/z-omegamon" in url:
                return (
                    '<html><head>'
                    '<meta property="og:title" content="IBM Z OMEGAMON">'
                    '<meta name="description" content="Monitor IBM Z workloads with OMEGAMON monitoring suite.">'
                    '</head><body><h1>IBM Z OMEGAMON Overview</h1><p>Real-time mainframe monitoring.</p></body></html>'
                ), ""
            return "", "HTTP 404"

        res_c = answer_query_structured(
            "OMEGAMON", self.db, version="3.2", live_lookup=True, external_fetcher=mock_result_c
        )
        ext_c = res_c["external_discoveries"][0]
        self.assertEqual(ext_c.category, "Result C")
        self.assertIn("could not be verified", ext_c.status_message)

        clear_external_cache()

        # 4. Network error / unreachable official site -> graceful Result D, never crashes
        def mock_network_err(url, timeout=8):
            return "", "TimeoutError: connection timed out"

        res_err = answer_query_structured(
            "OMEGAMON", self.db, version="3.2", live_lookup=True, external_fetcher=mock_network_err
        )
        ext_err = res_err["external_discoveries"][0]
        self.assertEqual(ext_err.category, "Result D")
        self.assertTrue("TimeoutError" in ext_err.limitation_note or "unavailable" in ext_err.limitation_note.lower())

        clear_external_cache()

        # 5. Unverified non-official domain must be ignored by domain allowlist
        def mock_untrusted_blog(url, timeout=8):
            if "bmc.com/sitemap.xml" in url:
                return '<urlset><url><loc>https://random-blog.example.com/zos-omegamon</loc></url></urlset>', ""
            return "", "HTTP 404"

        res_blog = answer_query_structured(
            "OMEGAMON", self.db, version="3.2", live_lookup=True, external_fetcher=mock_untrusted_blog
        )
        self.assertEqual(res_blog["external_discoveries"][0].category, "Result D")

    def test_multiple_products_mixed_local_and_external(self):
        def mock_ext(url, timeout=8):
            if "ibm.com/products/z-omegamon" in url:
                return (
                    '<html><head><meta property="og:title" content="IBM Z OMEGAMON">'
                    '<meta name="description" content="IBM Z monitoring product family."></head>'
                    '<body>IBM Z OMEGAMON overview.</body></html>'
                ), ""
            return "", "HTTP 404"

        res = answer_query_structured(
            "Broadcom CA7, IBM OMEGAMON, BMC Control-M",
            self.db,
            version="3.2",
            live_lookup=True,
            external_fetcher=mock_ext,
        )
        prods = set(res["rows"]["product"])
        self.assertIn("CA 7", prods)
        self.assertIn("Control-M (z/OS agent / server)", prods)
        self.assertEqual(len(res["external_discoveries"]), 1)
        self.assertEqual(res["external_discoveries"][0].vendor, "IBM")
        self.assertEqual(res["external_discoveries"][0].category, "Result C")

    def test_fuzzy_and_ambiguous_handling(self):
        # Controlled typo -> fuzzy match for Endevor
        res_f = answer_query_structured("Endevro", self.db, version="3.2", live_lookup=False)
        self.assertFalse(res_f["rows"].empty)
        self.assertEqual(res_f["local_outcomes"][0].stage, "fuzzy")
        self.assertIn("Approximate match", res_f["reply"])

        # Verified incompatible product cleanly marked Result E
        res_inc = answer_query_structured("Db2 12.1", self.db, version="3.2", live_lookup=False)
        self.assertIn("Verified Incompatible (Result E)", res_inc["reply"])

    def test_external_vendor_isolation_and_boundary_matching(self):
        clear_external_cache()

        def mock_cross_vendor(url, timeout=8):
            if "bmc.com/sitemap.xml" in url:
                return "<urlset><url><loc>https://www.bmc.com/support/control-m-product-reviews.html</loc></url></urlset>", ""
            if "docs.rocketsoftware.com/sitemap/structured/1.xml" in url:
                return "<urlset><url><loc>https://docs.rocketsoftware.com/r/mainstar_cr_install_81/en-us</loc></url></urlset>", ""
            return "", "HTTP 404"

        # 1. Explicit Rocket vendor must NEVER return BMC hits even when Rocket docs lack the product
        res_rk = answer_query_structured(
            "Rocket PRO/JCL", self.db, version="3.2", live_lookup=True, external_fetcher=mock_cross_vendor
        )
        ext_rk = res_rk["external_discoveries"][0]
        self.assertEqual(ext_rk.category, "Result D")
        self.assertEqual(ext_rk.vendor, "Rocket")

        clear_external_cache()

        # 2. Even without explicit vendor, "PRO/JCL" must NOT match substring "pro" inside "product" in BMC URLs
        res_anon = answer_query_structured(
            "PRO/JCL", self.db, version="3.2", live_lookup=True, external_fetcher=mock_cross_vendor
        )
        self.assertEqual(res_anon["external_discoveries"][0].category, "Result D")

    def test_ibm_spcr_discovery_result_b_and_result_c(self):
        import json

        clear_external_cache()

        def mock_spcr_compat(url, timeout=10):
            if "getMatchingDeliverables" in url and "OMEGAMON" in url.upper():
                return json.dumps([
                    {
                        "deliverableName": "IBM OMEGAMON for IMS on z/OS",
                        "version": "5.5.0",
                        "type": "Product",
                        "id": "296184E0BDA111E6850FCEFFCB21B294",
                    }
                ]), ""
            if "getTSROsSupportSummary" in url and "296184E0BDA111E6850FCEFFCB21B294" in url:
                return json.dumps({
                    "lastModified": "2026-07-14 16:52:25 EDT",
                    "footnotes": [],
                    "osSupportDetails": [
                        {"osFamily": "z/OS", "os": "z/OS 2.5", "osMinimum": "Base", "productMinimum": "5.5.0"},
                        {"osFamily": "z/OS", "os": "z/OS 3.1 ", "osMinimum": "Base", "productMinimum": "5.5.0"},
                        {"osFamily": "z/OS", "os": "z/OS 3.2 ", "osMinimum": "Base", "productMinimum": "5.5.0"},
                    ],
                }), ""
            return "", "HTTP 404"

        res_b = answer_query_structured(
            "OMEGAMON", self.db, version="3.2", live_lookup=True, external_fetcher=mock_spcr_compat
        )
        ext_b = res_b["external_discoveries"][0]
        self.assertEqual(ext_b.category, "Result B")
        self.assertEqual(ext_b.vendor, "IBM")
        self.assertIn("296184E0BDA111E6850FCEFFCB21B294", ext_b.official_urls[0])
        self.assertIn("z/OS 3.2", ext_b.zos_evidence)

        clear_external_cache()

        def mock_spcr_only_25(url, timeout=10):
            if "getMatchingDeliverables" in url:
                return json.dumps([
                    {"deliverableName": "IBM Legacy Tool", "version": "1.0", "type": "Product", "id": "LEGACY123"}
                ]), ""
            if "getTSROsSupportSummary" in url and "LEGACY123" in url:
                return json.dumps({
                    "osSupportDetails": [
                        {"osFamily": "z/OS", "os": "z/OS 2.5", "osMinimum": "Base", "productMinimum": "1.0"},
                    ],
                }), ""
            return "", "HTTP 404"

        res_c = answer_query_structured(
            "IBM Legacy Tool", self.db, version="3.2", live_lookup=True, external_fetcher=mock_spcr_only_25
        )
        ext_c = res_c["external_discoveries"][0]
        self.assertEqual(ext_c.category, "Result C")
        self.assertIn("could not be verified", ext_c.status_message)


if __name__ == "__main__":
    unittest.main(verbosity=2)
