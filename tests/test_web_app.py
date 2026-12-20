import json
from pathlib import Path

import pytest
from docx import Document
from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

from app.main import app
from core.job_runner import default_overrides_path, default_template_path, run_mapping_job


def _write_sow(path: Path) -> None:
    document = Document()
    table = document.add_table(rows=2, cols=7)
    headers = [
        "Tag No.",
        "Service Description",
        "Pump Type",
        "Flow Rate / (m3/h)",
        "Inlet / Outlet / Press (barg)",
        "Diff. / Head (m)",
        "Motor / Power (kW)",
    ]
    for index, header in enumerate(headers):
        table.rows[0].cells[index].text = header
    values = [
        "P-101A",
        "Main Crude Export Pump A",
        "Centrifugal API 610 BB3 Multistage",
        "100",
        "2.0 / 10.0",
        "50",
        "15",
    ]
    for index, value in enumerate(values):
        table.rows[1].cells[index].text = value
    document.save(path)


def _write_template(path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "DCP API 610"
    worksheet["A2"] = "Project: Test Project"
    worksheet["A3"] = "Scenario: Test Scenario"
    worksheet["B5"] = "Action"
    worksheet["B6"] = "Action"
    worksheet["C5"] = "CpItemDescription"
    worksheet["C6"] = "Item Description"
    worksheet["D5"] = "CpUserTag"
    worksheet["D6"] = "User Tag number"
    worksheet["E5"] = "ParentArea"
    worksheet["E6"] = "Parent Area"
    worksheet["T5"] = "CpLiquidFlowrate"
    worksheet["T6"] = "Liquid flow rate"
    worksheet["T10"] = "GPM"
    red = Side(style="thin", color="FFFF0000")
    for row in range(11, 15):
        for column in (2, 3, 4, 5, 20):
            worksheet.cell(row, column).border = Border(
                left=red, right=red, top=red, bottom=red
            )
        worksheet.cell(row, 2).value = "IGNORE"
    validation = DataValidation(type="list", formula1='"NEW,IGNORE"')
    validation.add("B11:B14")
    worksheet.add_data_validation(validation)
    workbook.save(path)


@pytest.fixture()
def mapping_files(tmp_path: Path) -> tuple[Path, Path]:
    sow = tmp_path / "sow.docx"
    template = tmp_path / "template.xlsx"
    _write_sow(sow)
    _write_template(template)
    return sow, template


def test_health_reports_grok_without_secrets(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("AI_PROVIDER", "grok")
    monkeypatch.delenv("GROK_MODEL", raising=False)
    client = TestClient(app)
    response = client.get("/health")
    assert response.status_code == 200
    body = response.json()
    assert body["ok"] is True
    assert body["provider"] == "grok"
    assert body.get("default_template")
    assert "sk-ant-" not in response.text
    assert "xai-" not in response.text


def test_default_template_is_bundled_filtered_v3() -> None:
    path = default_template_path()
    assert path.is_file()
    assert path.name == "filtered-imp-exp-sheet-v3.xlsx"


def test_default_overrides_are_v2_reviewed_pack() -> None:
    path = default_overrides_path()
    assert path is not None and path.is_file()
    assert path.name == "classification_overrides_v2.json"


def test_index_serves_upload_form() -> None:
    client = TestClient(app)
    response = client.get("/")
    assert response.status_code == 200
    assert "SOW Mapper" in response.text
    assert 'name="sow"' in response.text
    assert "filtered v3" in response.text
    assert 'name="template"' not in response.text


def test_job_runner_and_api_emit_handoff(
    mapping_files: tuple[Path, Path], monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("JOBS_DIR", str(tmp_path / "jobs"))
    sow, template = mapping_files
    result = run_mapping_job(
        sow_bytes=sow.read_bytes(),
        sow_name=sow.name,
        workbook_bytes=template.read_bytes(),
        workbook_name=template.name,
        provider="grok",
    )
    assert result["counts"]["equipment_instances"] == 1
    assert result["counts"]["classified"] == 1
    assert result["workbook_written"] is True
    assert result["cosmetics"] == {
        "project_name": "Project 1",
        "scenario_name": "Scenario 1",
        "area_size_ft": 50,
        "applied": True,
    }
    job_dir = Path(tmp_path / "jobs" / result["id"])
    populated = load_workbook(job_dir / "populated.xlsx")
    assert populated["DCP API 610"]["A2"].value == "Project: Project 1"
    assert populated["DCP API 610"]["A3"].value == "Scenario: Scenario 1"
    populated.close()
    assert (job_dir / "populated-raw.xlsx").is_file()
    cosmetics_report = json.loads(
        (job_dir / "cosmetics_report.json").read_text(encoding="utf-8")
    )
    assert cosmetics_report["project_name"] == "Project 1"
    assert cosmetics_report["scenario_name"] == "Scenario 1"
    assert cosmetics_report["area_size_ft"] == {"length": 50, "width": 50}
    assert cosmetics_report["integrity_checks"]["all_checks_passed"]
    email = (job_dir / "handoff" / "missing_specs_email.txt").read_text(encoding="utf-8")
    assert "Missing specs" in email
    assert "sk-ant-" not in email
    assert "XAI_API_KEY" not in email
    assert (job_dir / "handoff" / "conversion_assumption_review.docx").is_file()
    assert (job_dir / "sow_dry_run_plan.json").is_file()

    monkeypatch.setenv("DEFAULT_TEMPLATE_PATH", str(template))
    client = TestClient(app)
    with sow.open("rb") as sow_file:
        response = client.post(
            "/api/jobs",
            files={
                "sow": ("sow.docx", sow_file, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            },
        )
    assert response.status_code == 200
    payload = response.json()
    assert "filtered-imp-exp-sheet-v3.xlsx" in payload.get("template_source", "") or payload.get("template_source") == str(template.resolve())
    email_name = payload["files"]["email"]
    download = client.get(f"/api/jobs/{payload['id']}/files/{email_name}")
    assert download.status_code == 200
    assert "Missing specs" in download.text
    review = client.get(
        f"/api/jobs/{payload['id']}/files/{payload['files']['review']}"
    )
    assert review.status_code == 200
    assert review.headers["content-type"].startswith(
        "application/vnd.openxmlformats-officedocument"
    ) or review.content[:2] == b"PK"
    assert client.get(f"/api/jobs/{payload['id']}/files/not-a-file").status_code == 404
    assert client.get("/api/jobs/../etc/passwd").status_code in {400, 404}


def test_rejects_non_docx_sow(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.setenv("JOBS_DIR", str(tmp_path / "jobs"))
    client = TestClient(app)
    response = client.post(
        "/api/jobs",
        files={
            "sow": ("sow.txt", b"not a sow", "text/plain"),
        },
    )
    assert response.status_code == 400
