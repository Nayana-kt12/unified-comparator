# Attendance Comparison and AI Sync Mismatch Analyzer

This project compares attendance records from Pravesh (SQL Server) and Lumax
(PostgreSQL) for a user-selected date range. It displays the total mismatch
record count and sends aggregate mismatch evidence to AWS Bedrock Claude for a
range-wide summary and recommendations.

## Important behavior

- Both dates are required. The dashboard reads and compares records only
  inside the selected date range; it does not fetch a 90-day historical window.
- The dashboard displays the total number of mismatch records for that range,
  not individual mismatch rows or employee/date/type filters.
- Bedrock receives aggregate counts and returns a range-wide summary,
  possible reasons, and recommended actions. Individual employee records are
  not sent for analysis.
- The application does not execute INSERT, UPDATE, DELETE, or DDL statements
  against Pravesh or Lumax. Use database accounts with SELECT-only privileges
  for additional enforcement.
- The existing comparison, employee matching, Lumax 5h30 adjustment, and DEF
  punch handling have been retained.

## Synchronization-update limitation

The supplied attendance tables do not expose a record modification timestamp,
and this project does not currently read sync-job logs or audit history.
Therefore, Claude cannot prove that a record was changed while synchronization
was running. It may identify that as a hypothesis only when the observed
aggregate mismatch patterns make it plausible, and it will recommend checking
sync logs or adding a separate read-only source of sync timestamps.

## 1. Requirements and installation

- Python 3.10+
- Network access from the application host to both databases
- ODBC Driver 18 for SQL Server (or the configured driver)
- AWS credentials with permission to invoke the selected Bedrock model

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## 2. Configure credentials

Copy `.env.example` to `.env`, then set the database and AWS values. Do not
commit `.env` or share it in project archives.

```text
MANTRA_DB_HOST=...
MANTRA_DB_PORT=...
MANTRA_DB_NAME=...
MANTRA_DB_USER=...
MANTRA_DB_PASSWORD=...
MANTRA_ODBC_DRIVER=ODBC Driver 18 for SQL Server

LUMAX_DB_HOST=...
LUMAX_DB_PORT=5432
LUMAX_DB_NAME=...
LUMAX_DB_USER=...
LUMAX_DB_PASSWORD=...

AWS_REGION=...
BEDROCK_MODEL_ID=...
```

The AWS SDK uses its default credential chain (environment, shared profile, or
instance role). Ensure the chosen region/model ID are enabled for the AWS
account and that the identity has `bedrock:InvokeModel` permission. The sample
uses the India geo inference profile for Claude Haiku 4.5 in `ap-south-1`;
inference profiles may route requests to other Regions within the selected
geography. Choose a profile supported in your Region and consistent with your
data residency requirements.

## 3. Run the dashboard

```powershell
python main.py
```

Open `http://127.0.0.1:5000`. Select the plant and its mapped Mantra and Lumax
codes, select the From Date and To Date, then click
**AI Analysis for mismatch**.

## 4. How date-range comparison works

1. Python reads attendance rows from both databases for the selected date
   range using the existing parameterized SELECT queries.
2. The comparison logic identifies mismatches for the selected range.
3. The dashboard displays source record totals and the total mismatch count;
   individual mismatch rows are not returned to the browser.
4. Claude receives aggregate mismatch counts and produces an overall summary
   and suggested actions for the selected range.

## 5. What the AI can and cannot conclude

Claude can summarize aggregate patterns such as missing IN/OUT punches or
punch-time differences. It can suggest possible synchronization delay or a
source-record update around a sync cycle when the aggregate evidence supports
that hypothesis.

Because the source does not currently provide modification timestamps or sync
logs, the AI must not label an update-during-sync as confirmed. To prove that
cause, provide read-only access to reliable audit timestamps, sync start/end
times, or before/after snapshots from the synchronization process.

## 6. Project files

- `mantra_data_access_object.py` – Pravesh SQL Server SELECT query
- `lumax_data_access_object.py` – Lumax PostgreSQL SELECT query and existing
  5 hours 30 minutes conversion
- `comparison_service.py` – date-range data retrieval
- `attendance_mismatch.py` – existing per-employee/date mismatch logic
- `bedrock_analyzer.py` – aggregate date-range Claude analysis
- `web_app.py` and `templates/index.html` – date-range comparison dashboard
- `tests/` – unit tests for comparison, snapshot tracking, Bedrock, and web routes

## 7. Run tests

```powershell
python -m unittest discover -s tests -v
```

Tests use mocks and do not connect to the real databases or AWS Bedrock. Before
production use, validate a few employee/date comparisons against the original
Java output and confirm the configured DB accounts are SELECT-only.
