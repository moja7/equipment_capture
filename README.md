# SOW Mapper

Turn a tagged equipment scope of work into a populated import workbook, plus a missing-specs RFI and a conversion ledger. Nothing is guessed. Grok is the default model only for items that rules cannot classify.

---

## Problem

- Estimators still re-key SOW tables into an equipment workbook by hand.
- Units, metallurgy dropdowns, and character limits do not match the source document.
- Gaps get filled by guesswork, or they stay invisible until import fails.
- Reviewers need a clean RFI and an auditable conversion list, not a log dump.

## What this tool does

- Reads a `.docx` SOW and maps it onto the bundled filtered v3 equipment template.
- Maps tagged equipment onto the matching template rows.
- Converts units with recorded provenance (for example m → ft, m³/h → gpm).
- Leaves unsupported or missing values blank.
- Writes a populated workbook plus a two-column RFI email and a conversion/assumption review.
- Runs locally on localhost, or on GCP Cloud Run at a public HTTPS URL.

## Workflow

1. **SOW** — upload the scope `.docx`. The filtered v3 template is used automatically.
2. **Mapped Excel** — the tool classifies each tag, converts units, expands rows if needed, and writes a new workbook. The source file is never overwritten.
3. **RFI email / ledger** — download:
   - missing-specs email (one table: Equipment | missing spec)
   - conversion and assumption review (`.docx`)

Optional: equipment-list `.rtf` and reviewed classification overrides `.json`.

---

## Run locally

```bash
cd sow_mapper_sandbox
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
cp .env.example .env          # add the xAI key here; never commit .env
uvicorn app.main:app --reload --host 127.0.0.1 --port 8000
```

- App: http://127.0.0.1:8000
- Health: http://127.0.0.1:8000/health
- Upload SOW → Run mapping → download xlsx, email, review

Same image Cloud Run uses:

```bash
docker build -t sow-mapper .
docker run --rm -p 8080:8080 --env-file .env sow-mapper
```

Do not copy `.env` into the image.

## Run on GCP (public URL)

Needs `gcloud` auth and a project. Store the xAI key in Secret Manager as `XAI_API_KEY` (the script never prints secret values).

```bash
export GOOGLE_CLOUD_PROJECT=your-project-id
export GOOGLE_CLOUD_REGION=us-central1
./deploy/deploy.sh
```

The script prints the Cloud Run HTTPS URL. Also see `deploy/cloudbuild.yaml` and `deploy/service.yaml`.

Default model: Grok `grok-4`. Override with `GROK_MODEL`. Anthropic and Gemini stay optional via `.env.example`.

---

## Outputs

| File | What it is |
| --- | --- |
| `populated.xlsx` | Mapped workbook with Project 1, Scenario 1, and 50×50 ft areas; source template unchanged |
| `missing_specs_email.txt` | Paste-ready RFI: one row per equipment, combined gaps |
| `conversion_assumption_review.docx` | Unit conversions and assumptions for review |
| `sow_dry_run_plan.json` | Full mapping plan (audit) |

Handoff is also written by the CLI (`analyze_sow.py`, `populate_workbook.py`, `write_handoff.py`).

`.env`, `samples/`, `outputs/`, `jobs/`, and caches are gitignored.

## Limits

- Does not invent specs, metallurgy, or dropdown values.
- Unmatched or ambiguous tags stay unmatched unless a reviewed override is supplied.
- Grok is called only for unresolved classifications; fully matched SOWs run with no model.
- Uploads capped at 80 MB. Large templates need Cloud Run memory ≥ 2 GiB and timeout ≥ 9 minutes.
- Template must use the expected equipment-sheet layout (record rows 11–14, red-border required fields).
- Item descriptions are shortened to 25 characters; full text stays in provenance.
- This app does not replace estimator sign-off.

## Tests

```bash
python -m pip install -r requirements-dev.txt
python -m pytest -q
```

## CLI (optional)

Dry-run plan only:

```bash
python analyze_sow.py --workbook template.xlsx --selections-rtf types.rtf --sow sow.docx --outputs-dir outputs
```

Write a new workbook after review:

```bash
python populate_workbook.py --source template.xlsx --output populated.xlsx --plan outputs/sow_dry_run_plan.json --schema outputs/template_schema.json --report outputs/write_report.json
```
