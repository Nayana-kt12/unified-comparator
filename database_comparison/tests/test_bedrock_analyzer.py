import json
import unittest
from io import BytesIO
from unittest.mock import Mock, patch

from bedrock_analyzer import BedrockAnalyzer, BedrockConfigurationError


class BedrockAnalyzerTests(unittest.TestCase):
    def test_analyzes_each_mismatch_and_pseudonymizes_employee_ids(self):
        client = Mock()
        client.invoke_model.return_value = {
            "body": BytesIO(json.dumps({
                "content": [{
                    "type": "text",
                    "text": json.dumps([{
                        "record_ref": "Mismatch-00001",
                        "possible_reason": "Possible punch-time update.",
                        "supporting_evidence": "The punch values differ.",
                        "recommended_action": "Check sync logs.",
                        "confidence": "Low",
                        "verification_needed": True
                    }])
                }]
            }).encode())
        }
        analyzer = BedrockAnalyzer(client=client, model_id="test-model")
        mismatch = {
            "employee_id": "SENSITIVE-EMPLOYEE-ID",
            "attendance_date": "2026-12-03",
            "mismatch_fields": ["IN"],
            "mismatch_types": ["in_punch_time_difference"],
            "lumax_in": "08:00:00",
            "lumax_out": "17:00:00",
            "mantra_in": "08:05:00",
            "mantra_out": "17:00:00",
            "has_def_records": False
        }

        result = analyzer.analyze([mismatch], "2026-09-05", "2026-12-03", {})

        self.assertEqual(result["analyzed_mismatch_count"], 1)
        self.assertEqual(result["total_mismatch_count"], 1)
        self.assertFalse(result["truncated"])
        self.assertEqual(
            mismatch["ai_explanation"]["possible_reason"],
            "Possible punch-time update."
        )
        request = client.invoke_model.call_args.kwargs
        self.assertEqual(request["modelId"], "test-model")
        prompt = json.loads(request["body"])["messages"][0]["content"][0]["text"]
        self.assertIn("Employee-001", prompt)
        self.assertNotIn("SENSITIVE-EMPLOYEE-ID", prompt)
        self.assertIn("cannot see database audit", json.loads(request["body"])["system"])

    def test_batches_all_mismatches_without_sampling(self):
        client = Mock()
        responses = []
        for batch_index in range(2):
            batch_start = batch_index * 20 + 1
            batch_end = min(batch_start + 19, 25)
            items = [{
                "record_ref": f"Mismatch-{i:05d}",
                "possible_reason": "Review required.",
                "supporting_evidence": "Evidence.",
                "recommended_action": "Check source and destination.",
                "confidence": "Low",
                "verification_needed": True
            } for i in range(batch_start, batch_end + 1)]
            responses.append({
                "body": BytesIO(json.dumps({
                    "content": [{"type": "text", "text": json.dumps(items)}]
                }).encode())
            })
        client.invoke_model.side_effect = responses
        analyzer = BedrockAnalyzer(client=client, model_id="test-model")
        mismatches = [{
            "employee_id": f"EMP-{i}",
            "attendance_date": "2026-12-03",
            "mismatch_fields": ["IN"],
            "mismatch_types": ["in_punch_time_difference"],
            "lumax_in": "08:00:00",
            "lumax_out": "",
            "mantra_in": "08:05:00",
            "mantra_out": "",
            "has_def_records": False
        } for i in range(25)]

        result = analyzer.analyze(mismatches, "2026-09-05", "2026-12-03", {})

        self.assertEqual(result["analyzed_mismatch_count"], 25)
        self.assertEqual(result["total_mismatch_count"], 25)
        self.assertFalse(result["truncated"])
        self.assertEqual(client.invoke_model.call_count, 2)
        self.assertTrue(all("ai_explanation" in row for row in mismatches))

    def test_recovers_exact_reason_from_truncated_json_response(self):
        explanation = {
            "record_ref": "Mismatch-00001",
            "possible_reason": "The OUT punches differ between systems.",
            "supporting_evidence": "Lumax shows 01:00:00; Pravesh shows 05:59:11.",
            "recommended_action": "Verify the source punches and sync logs.",
            "confidence": "Medium",
            "verification_needed": True
        }
        client = Mock()
        client.invoke_model.return_value = {
            "body": BytesIO(json.dumps({
                "content": [{
                    "type": "text",
                    "text": "```json\n[" + json.dumps(explanation)
                }]
            }).encode())
        }
        mismatch = {
            "employee_id": "EMP-1",
            "attendance_date": "2026-09-11",
            "mismatch_fields": ["OUT"],
            "mismatch_types": ["out_punch_time_difference"],
            "lumax_in": "",
            "lumax_out": "01:00:00",
            "mantra_in": "",
            "mantra_out": "05:59:11",
            "has_def_records": False
        }

        BedrockAnalyzer(client=client, model_id="test-model").analyze(
            [mismatch], "2026-09-11", "2026-09-11"
        )

        self.assertEqual(
            mismatch["ai_explanation"]["possible_reason"],
            explanation["possible_reason"]
        )
        self.assertEqual(
            mismatch["ai_explanation"]["supporting_evidence"],
            explanation["supporting_evidence"]
        )

    def test_unmatched_response_is_not_shown_as_evidence(self):
        client = Mock()
        client.invoke_model.return_value = {
            "body": BytesIO(json.dumps({
                "content": [{
                    "type": "text",
                    "text": json.dumps([{
                        "record_ref": "Mismatch-99999",
                        "possible_reason": "An unrelated explanation.",
                        "supporting_evidence": "Unrelated evidence.",
                        "recommended_action": "Unrelated action.",
                        "confidence": "Low",
                        "verification_needed": True
                    }])
                }]
            }).encode())
        }
        mismatch = {
            "employee_id": "EMP-1",
            "attendance_date": "2026-09-11",
            "mismatch_fields": ["OUT"],
            "mismatch_types": ["out_punch_time_difference"],
            "lumax_in": "",
            "lumax_out": "01:00:00",
            "mantra_in": "",
            "mantra_out": "05:59:11",
            "has_def_records": False
        }

        BedrockAnalyzer(client=client, model_id="test-model").analyze(
            [mismatch], "2026-09-11", "2026-09-11"
        )

        self.assertEqual(
            mismatch["ai_explanation"]["supporting_evidence"],
            "No structured explanation was matched to this mismatch."
        )
        self.assertNotIn("{", mismatch["ai_explanation"]["supporting_evidence"])

    def test_empty_mismatch_list_does_not_call_bedrock(self):
        client = Mock()
        result = BedrockAnalyzer(client=client).analyze(
            [], "2026-09-05", "2026-12-03"
        )
        self.assertEqual(result["analyzed_mismatch_count"], 0)
        client.invoke_model.assert_not_called()

    def test_range_analysis_returns_overall_summary_and_actions(self):
        client = Mock()
        client.invoke_model.return_value = {
            "body": BytesIO(json.dumps({
                "content": [{"type": "text", "text": json.dumps({
                    "overall_summary": "Time differences were the main range-wide pattern.",
                    "common_reasons": ["Possible delayed synchronization"],
                    "recommended_actions": ["Compare sync logs across the range"]
                })}]
            }).encode())
        }
        mismatches = [{
            "employee_id": "EMP-1",
            "attendance_date": "2026-12-03",
            "mismatch_fields": ["IN"],
            "mismatch_types": ["in_punch_time_difference"],
            "lumax_in": "08:00:00",
            "lumax_out": "",
            "mantra_in": "08:05:00",
            "mantra_out": "",
            "has_def_records": False
        }]

        result = BedrockAnalyzer(client=client, model_id="test-model").analyze_range(
            mismatches, "2026-12-01", "2026-12-03"
        )

        self.assertEqual(result["mismatch_count"], 1)
        self.assertIn("range-wide", result["overall_summary"])
        self.assertEqual(
            result["recommended_actions"],
            ["Compare sync logs across the range"]
        )

    def test_requires_configured_model_for_nonempty_mismatches(self):
        mismatch = [{
            "employee_id": "EMP-1",
            "attendance_date": "2026-12-03",
            "mismatch_fields": ["IN"],
            "mismatch_types": ["in_missing_from_lumax"],
            "lumax_in": "",
            "lumax_out": "",
            "mantra_in": "08:00:00",
            "mantra_out": "",
            "has_def_records": False
        }]
        with patch.dict("os.environ", {"BEDROCK_MODEL_ID": ""}):
            with self.assertRaises(BedrockConfigurationError):
                BedrockAnalyzer(model_id="").analyze(
                    mismatch, "2026-09-05", "2026-12-03"
                )


if __name__ == "__main__":
    unittest.main()
