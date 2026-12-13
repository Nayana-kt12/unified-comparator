import unittest
from datetime import date
from unittest.mock import patch

import web_app
from bedrock_analyzer import BedrockConfigurationError
from comparison_service import ComparisonService


class WebAppTests(unittest.TestCase):
    def setUp(self):
        web_app.app.config["TESTING"] = True
        self.client = web_app.app.test_client()

    def test_page_only_offers_date_range_total_without_mismatch_table_or_filters(self):
        response = self.client.get("/")
        self.assertEqual(response.status_code, 200)
        page = response.get_data(as_text=True)
        self.assertIn('name="from_date" type="date" required', page)
        self.assertIn('name="to_date" type="date" required', page)
        self.assertIn("Total mismatch records:", page)
        self.assertNotIn("90 days", page)
        self.assertNotIn("Filter employee", page)
        self.assertNotIn("Filter mismatch type", page)
        self.assertNotIn("Filter attendance date", page)
        self.assertNotIn("<table>", page)

    def test_analysis_returns_total_for_selected_range_without_mismatch_rows(self):
        mappings = [{"lumax_plant_id": 42, "mantra_company_code": 900}]
        mismatches = [
            {"mismatch_types": ["in_punch_time_difference"], "mismatch_fields": ["IN"]},
            {"mismatch_types": ["out_missing_from_lumax"], "mismatch_fields": ["OUT"]}
        ]
        analysis_result = {
            "text": "The selected range has two mismatches.",
            "overall_summary": "Two mismatches were found.",
            "common_reasons": ["Possible sync delay"],
            "recommended_actions": ["Review sync logs"],
            "mismatch_count": 2,
            "truncated": False
        }
        with (
            patch.object(
                web_app.PlantMappingDataAccessObject,
                "get_mappings_for_plant",
                return_value=mappings
            ),
            patch.object(
                ComparisonService,
                "get_mantra_records",
                return_value=[["EMP-1"], ["EMP-2"]]
            ) as get_mantra,
            patch.object(
                ComparisonService,
                "get_lumax_records",
                return_value=[["EMP-1"]]
            ) as get_lumax,
            patch.object(
                web_app,
                "build_mismatch_table",
                return_value=mismatches
            ),
            patch.object(
                web_app.BedrockAnalyzer,
                "analyze_range",
                return_value=analysis_result
            ) as analyze_range
        ):
            response = self.client.post("/api/analyze-attendance", json={
                "plant_code": "PLANT-A",
                "company_code": "900",
                "plant_id": "42",
                "from_date": "2026-12-01",
                "to_date": "2026-12-03"
            })

        self.assertEqual(response.status_code, 200)
        data = response.get_json()
        self.assertEqual(data["from_date"], "2026-12-01")
        self.assertEqual(data["to_date"], "2026-12-03")
        self.assertEqual(data["source_counts"], {"mantra": 2, "lumax": 1})
        self.assertEqual(data["mismatch_count"], 2)
        self.assertNotIn("mismatches", data)
        get_mantra.assert_called_once_with(
            date(2026, 12, 1), date(2026, 12, 3), 900
        )
        get_lumax.assert_called_once_with(
            date(2026, 12, 1), date(2026, 12, 3), 42
        )
        analyze_range.assert_called_once_with(
            mismatches, "2026-12-01", "2026-12-03"
        )

    def test_analysis_requires_both_dates(self):
        with patch.object(
            web_app.PlantMappingDataAccessObject,
            "get_mappings_for_plant",
            return_value=[{"lumax_plant_id": 42, "mantra_company_code": 900}]
        ), patch.object(ComparisonService, "get_mantra_records") as get_mantra:
            response = self.client.post("/api/analyze-attendance", json={
                "plant_code": "PLANT-A",
                "company_code": "900",
                "plant_id": "42"
            })

        self.assertEqual(response.status_code, 400)
        self.assertIn("both From Date and To Date", response.get_json()["error"])
        get_mantra.assert_not_called()

    def test_bedrock_configuration_error_keeps_date_range_total_visible(self):
        mismatches = [{"mismatch_types": ["in_missing_from_lumax"]}]
        with (
            patch.object(
                web_app.PlantMappingDataAccessObject,
                "get_mappings_for_plant",
                return_value=[{"lumax_plant_id": 42, "mantra_company_code": 900}]
            ),
            patch.object(ComparisonService, "get_mantra_records", return_value=[]),
            patch.object(ComparisonService, "get_lumax_records", return_value=[]),
            patch.object(web_app, "build_mismatch_table", return_value=mismatches),
            patch.object(
                web_app.BedrockAnalyzer,
                "analyze_range",
                side_effect=BedrockConfigurationError("Set BEDROCK_MODEL_ID.")
            )
        ):
            response = self.client.post("/api/analyze-attendance", json={
                "plant_code": "PLANT-A",
                "company_code": "900",
                "plant_id": "42",
                "from_date": "2026-12-03",
                "to_date": "2026-12-03"
            })

        self.assertEqual(response.status_code, 503)
        data = response.get_json()
        self.assertEqual(data["mismatch_count"], 1)
        self.assertNotIn("mismatches", data)
        self.assertEqual(data["error"], "Set BEDROCK_MODEL_ID.")

    def test_invalid_selection_is_rejected(self):
        response = self.client.post("/api/analyze-attendance", json={})
        self.assertEqual(response.status_code, 400)


if __name__ == "__main__":
    unittest.main()
