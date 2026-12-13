import json
import os
import re


BEDROCK_BATCH_SIZE = 20


class BedrockConfigurationError(RuntimeError):
    pass


class BedrockAnalyzer:
    def __init__(self, client=None, model_id=None, region_name=None):
        self.client = client
        self.model_id = model_id or os.getenv("BEDROCK_MODEL_ID")
        self.region_name = (
            region_name
            or os.getenv("AWS_REGION")
            or os.getenv("AWS_DEFAULT_REGION")
        )

    def analyze(
        self,
        mismatches: list[dict],
        from_date: str,
        to_date: str,
        historical_context: dict | None = None
    ) -> dict:
        if not mismatches:
            return {
                "text": "No newly detected mismatches were found in this monitoring cycle.",
                "records": [],
                "analyzed_mismatch_count": 0,
                "total_mismatch_count": 0,
                "truncated": False
            }

        if not self.model_id:
            raise BedrockConfigurationError(
                "Set BEDROCK_MODEL_ID to an enabled AWS Bedrock Claude model."
            )

        employee_refs = {}
        prepared = []
        for index, mismatch in enumerate(mismatches, start=1):
            employee_id = str(mismatch.get("employee_id", ""))
            employee_ref = employee_refs.setdefault(
                employee_id, f"Employee-{len(employee_refs) + 1:03d}"
            )
            prepared.append({
                "record_ref": f"Mismatch-{index:05d}",
                "employee_ref": employee_ref,
                "attendance_date": mismatch.get("attendance_date", ""),
                "mismatch_fields": mismatch.get("mismatch_fields", []),
                "mismatch_types": mismatch.get("mismatch_types", []),
                "lumax_in": mismatch.get("lumax_in", ""),
                "lumax_out": mismatch.get("lumax_out", ""),
                "mantra_in": mismatch.get("mantra_in", ""),
                "mantra_out": mismatch.get("mantra_out", ""),
                "has_def_records": bool(mismatch.get("has_def_records", False)),
            })

        historical_context = historical_context or {}
        ai_records = []
        summaries = []
        for start in range(0, len(prepared), BEDROCK_BATCH_SIZE):
            batch = prepared[start:start + BEDROCK_BATCH_SIZE]
            response_text = self._invoke_batch(
                batch, from_date, to_date, historical_context
            )
            parsed = self._parse_response(response_text)
            by_ref = {
                str(item.get("record_ref", "")).strip(): item
                for item in parsed if isinstance(item, dict)
            }
            for record in batch:
                result = by_ref.get(record["record_ref"])
                if result is None:
                    result = {
                        "record_ref": record["record_ref"],
                        "possible_reason": (
                            "Bedrock did not return a structured explanation for "
                            "this mismatch. Review the comparison evidence."
                        ),
                        "supporting_evidence": (
                            "No structured explanation was matched to this mismatch."
                        ),
                        "recommended_action": (
                            "Review the source and destination attendance values "
                            "and verify the relevant synchronization logs."
                        ),
                        "confidence": "Low",
                        "verification_needed": True,
                    }
                ai_records.append(result)
            summaries.append(response_text)

        # Attach results to the exact source mismatch, without sending employee IDs to Bedrock.
        for mismatch, result in zip(mismatches, ai_records):
            mismatch["ai_explanation"] = {
                key: result.get(key, "")
                for key in (
                    "possible_reason", "supporting_evidence",
                    "recommended_action", "confidence", "verification_needed"
                )
            }

        return {
            "text": (
                f"Claude analyzed all {len(mismatches)} newly detected mismatches "
                f"in {len(summaries)} batch(es). Each record includes a possible "
                "reason, supporting evidence, recommended action, confidence, "
                "and verification requirement."
            ),
            "records": ai_records,
            "analyzed_mismatch_count": len(ai_records),
            "total_mismatch_count": len(mismatches),
            "truncated": False,
        }

    def analyze_range(
        self,
        mismatches: list[dict],
        from_date: str,
        to_date: str
    ) -> dict:
        if not mismatches:
            return {
                "text": (
                    f"No attendance mismatches were found from {from_date} "
                    f"through {to_date}. "
                    "No corrective action is currently indicated."
                ),
                "overall_summary": (
                    f"No mismatches were detected for the selected date range "
                    f"{from_date} through {to_date}."
                ),
                "common_reasons": [],
                "recommended_actions": [],
                "mismatch_count": 0,
                "truncated": False
            }

        if not self.model_id:
            raise BedrockConfigurationError(
                "Set BEDROCK_MODEL_ID to an enabled AWS Bedrock Claude model."
            )

        mismatch_type_counts = {}
        mismatch_field_counts = {}
        def_record_count = 0
        for mismatch in mismatches:
            for mismatch_type in mismatch.get("mismatch_types", []):
                mismatch_type_counts[mismatch_type] = (
                    mismatch_type_counts.get(mismatch_type, 0) + 1
                )
            for mismatch_field in mismatch.get("mismatch_fields", []):
                mismatch_field_counts[mismatch_field] = (
                    mismatch_field_counts.get(mismatch_field, 0) + 1
                )
            if mismatch.get("has_def_records"):
                def_record_count += 1

        aggregate = {
            "mismatch_count": len(mismatches),
            "mismatch_type_counts": mismatch_type_counts,
            "mismatch_field_counts": mismatch_field_counts,
            "records_with_def_pattern": def_record_count,
        }
        response_text = self._invoke_overall_summary(
            aggregate,
            from_date,
            to_date
        )
        parsed = self._parse_overall_summary(response_text)
        return {
            "text": parsed.get("overall_summary", response_text),
            "overall_summary": parsed.get("overall_summary", ""),
            "common_reasons": parsed.get("common_reasons", []),
            "recommended_actions": parsed.get("recommended_actions", []),
            "mismatch_count": len(mismatches),
            "truncated": False
        }

    def _invoke_batch(self, records, from_date, to_date, historical_context):
        request_body = {
            "anthropic_version": "bedrock-2023-05-31",
            "max_tokens": 6000,
            "system": (
                "You are an attendance synchronization investigation analyst. "
                "Analyze only supplied evidence. You cannot see database audit "
                "logs, row modification timestamps, transaction history, or actual "
                "sync execution logs unless explicitly included. Never claim a "
                "record was updated during synchronization as a confirmed fact "
                "without timestamp/log evidence. Treat it only as a hypothesis "
                "when plausible. Distinguish observed facts from hypotheses. "
                "Return only valid JSON: an array of objects, one per record, "
                "in the same order as the input. Copy each record_ref exactly. "
                "Use only these keys: record_ref, possible_reason, "
                "supporting_evidence, recommended_action, confidence "
                "(High/Medium/Low), and verification_needed (true/false). "
                "Keep each text value concise. Do not include employee_ref or "
                "any other keys. No employee judgments."
            ),
            "messages": [{
                "role": "user",
                "content": [{
                    "type": "text",
                    "text": (
                        f"Attendance comparison window: {from_date} through {to_date}.\n"
                        "Historical 90-day mismatch pattern summary (aggregate only; "
                        "not a source of proof for an individual record):\n"
                        + json.dumps(historical_context, ensure_ascii=True)
                        + "\nAnalyze every supplied mismatch separately. Possible "
                        "categories include missing punch, punch-time difference, "
                        "duplicate/DEF pattern, timezone offset, delayed or incomplete "
                        "sync, or source record changed around a sync cycle. Only "
                        "suggest sync-time update if evidence supports it; otherwise "
                        "state that sync logs or snapshots are needed. Do not invent "
                        "timestamps or logs.\n\nRecords:\n"
                        + json.dumps(records, ensure_ascii=True)
                    )
                }]
            }]
        }
        response = self._get_client().invoke_model(
            modelId=self.model_id,
            contentType="application/json",
            accept="application/json",
            body=json.dumps(request_body)
        )
        response_body = json.loads(response["body"].read())
        text = "\n".join(
            item["text"] for item in response_body.get("content", [])
            if item.get("type") == "text" and item.get("text")
        ).strip()
        if not text:
            raise RuntimeError("AWS Bedrock returned no analysis text.")
        return text

    @staticmethod
    def _parse_response(text):
        candidate = text.strip()
        if candidate.startswith("```"):
            candidate = re.sub(r"^```(?:json)?\s*", "", candidate)
            candidate = re.sub(r"\s*```$", "", candidate)
        try:
            parsed = json.loads(candidate)
            if isinstance(parsed, dict):
                parsed = parsed.get("records", [parsed])
            return parsed if isinstance(parsed, list) else []
        except json.JSONDecodeError:
            match = re.search(r"\[[\s\S]*\]", candidate)
            if match:
                try:
                    parsed = json.loads(match.group(0))
                    return parsed if isinstance(parsed, list) else []
                except json.JSONDecodeError:
                    pass
        return BedrockAnalyzer._parse_complete_records(candidate)

    @staticmethod
    def _parse_complete_records(text):
        decoder = json.JSONDecoder()
        records = []
        position = 0
        while True:
            object_start = text.find("{", position)
            if object_start < 0:
                break
            try:
                item, end = decoder.raw_decode(text, object_start)
            except json.JSONDecodeError:
                position = object_start + 1
                continue
            if isinstance(item, dict) and "record_ref" in item:
                records.append(item)
            position = end
        return records

    def _invoke_overall_summary(
        self,
        aggregate,
        from_date,
        to_date
    ):
        request_body = {
            "anthropic_version": "bedrock-2023-05-31",
            "max_tokens": 3000,
            "system": (
                "You are an attendance synchronization investigation analyst. "
                "Use only the supplied aggregate evidence. Do not identify or "
                "list individual employees or attendance dates. Do not invent "
                "database logs or confirmed sync actions. Return only valid JSON "
                "with these keys: overall_summary, common_reasons, "
                "recommended_actions. overall_summary must be a concise paragraph "
                "covering the whole selected date range. common_reasons and "
                "recommended_actions must be arrays of short strings. Distinguish "
                "possible causes from confirmed facts."
            ),
            "messages": [{
                "role": "user",
                "content": [{
                    "type": "text",
                    "text": (
                        f"Selected date range: {from_date} through {to_date}.\n"
                        "Aggregate mismatch evidence:\n"
                        + json.dumps(aggregate, ensure_ascii=True)
                        + "\nProvide an overall summary for the complete date range, "
                        "the common possible reasons, and practical recommended actions."
                    )
                }]
            }]
        }
        response = self._get_client().invoke_model(
            modelId=self.model_id,
            contentType="application/json",
            accept="application/json",
            body=json.dumps(request_body)
        )
        response_body = json.loads(response["body"].read())
        text = "\n".join(
            item["text"] for item in response_body.get("content", [])
            if item.get("type") == "text" and item.get("text")
        ).strip()
        if not text:
            raise RuntimeError("AWS Bedrock returned no overall summary text.")
        return text

    @staticmethod
    def _parse_overall_summary(text):
        candidate = text.strip()
        if candidate.startswith("```"):
            candidate = re.sub(r"^```(?:json)?\s*", "", candidate)
            candidate = re.sub(r"\s*```$", "", candidate)
        try:
            parsed = json.loads(candidate)
            if isinstance(parsed, dict):
                return parsed
        except json.JSONDecodeError:
            match = re.search(r"\{[\s\S]*\}", candidate)
            if match:
                try:
                    parsed = json.loads(match.group(0))
                    if isinstance(parsed, dict):
                        return parsed
                except json.JSONDecodeError:
                    pass
        return {"overall_summary": candidate}

    def _get_client(self):
        if self.client is not None:
            return self.client
        try:
            import boto3
        except ImportError as exc:
            raise BedrockConfigurationError(
                "Install the project requirements to enable AWS Bedrock analysis."
            ) from exc
        options = {}
        if self.region_name:
            options["region_name"] = self.region_name
        self.client = boto3.client("bedrock-runtime", **options)
        return self.client
