import hashlib
import io
import json
import re
import zipfile

import pytest
from fastapi.testclient import TestClient

from src import web_app
from tests.workbook_fixtures import create_workbooks


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@pytest.fixture
def client(monkeypatch, tmp_path):
    monkeypatch.setattr(web_app, "RUNS_DIR", tmp_path / "runs")
    monkeypatch.setattr(web_app, "OUTPUT_ROOT", tmp_path / "legacy-output")
    return TestClient(web_app.app)


@pytest.fixture
def workbooks(tmp_path):
    return create_workbooks(tmp_path / "workbooks", namespace_markers=True)


def files(workbooks, product=None, farmer=None):
    product = workbooks[0] if product is None else product
    farmer = workbooks[1] if farmer is None else farmer
    return {
        "product_file": ("Product.xlsx", product.read_bytes() if hasattr(product, "read_bytes") else product, XLSX_MIME),
        "farmer_file": ("Farmer_Extract.xlsx", farmer.read_bytes() if hasattr(farmer, "read_bytes") else farmer, XLSX_MIME),
    }


def legacy_namespace_corruption(workbook_bytes):
    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(workbook_bytes)) as source, zipfile.ZipFile(output, "w") as target:
        for info in source.infolist():
            content = source.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                content = content.replace(b"xmlns:x14ac=", b"xmlns:ns14ac=").replace(b"x14ac:", b"ns14ac:")
                content = content.replace(b"xmlns:xr=", b"xmlns:nsxr=").replace(b"xr:", b"nsxr:")
                content = re.sub(rb'\sxmlns:xr[23]="[^"]*"', b"", content)
            target.writestr(info, content)
    return output.getvalue()


def test_successful_processing_summary_and_downloads(client, workbooks):
    response = client.post("/api/run", files=files(workbooks))
    assert response.status_code == 200
    data = response.json()
    assert data["summary"] == {
        "total": 3, "matched": 3, "manual_review": 0, "unmatched": 0,
        "price_mrp_updated": 3, "stock_updated": 3, "stock_blocked": 0,
    }
    pepper = next(row for row in data["records"] if row["farmer_product"] == "Demo Pepper")
    assert pepper["match_status"] == "AUTO_MATCHED"
    assert pepper["count_of_pack"] == 7
    assert pepper["stock_status"] == "UPDATED"
    assert pepper["proposed_stock"] == 10
    assert "assumption" in pepper["stock_reason"]
    assert "Delivered Qnty" in pepper["stock_reason"]
    for url in data["downloads"].values():
        download = client.get(url)
        assert download.status_code == 200
        assert download.content[:2] == b"PK"


def test_duplicate_pair_and_generated_catalogue_are_rejected(client, workbooks):
    first = client.post("/api/run", files=files(workbooks))
    assert first.status_code == 200
    data = first.json()
    duplicate = client.post("/api/run", files=files(workbooks))
    assert duplicate.status_code == 200
    restored = duplicate.json()
    assert restored["restored"] is True
    assert restored["run_id"] == data["run_id"]
    assert restored["summary"] == data["summary"]
    assert restored["records"] == data["records"]
    assert restored["downloads"] == data["downloads"]
    assert {path.name for path in next(web_app.RUNS_DIR.iterdir()).iterdir()} == {
        "Updated_Product.xlsx", "Matching_Report.xlsx", "Update_Audit_Report.xlsx", "manifest.json", "result.json"
    }

    updated = client.get(data["downloads"]["Updated_Product.xlsx"]).content
    reused = client.post("/api/run", files=files(workbooks, product=updated))
    assert reused.status_code == 409
    assert "original Product.xlsx" in reused.json()["detail"]["message"]
    assert len(list(web_app.RUNS_DIR.iterdir())) == 1


def test_configuration_change_runs_fresh_and_preserves_duplicate_stock_protection(client, workbooks, monkeypatch, tmp_path):
    first = client.post("/api/run", files=files(workbooks))
    assert first.status_code == 200
    first_data = first.json()
    config = json.loads(web_app.CONFIG_PATH.read_text(encoding="utf-8"))
    changed_config = tmp_path / "equivalent-config.json"
    changed_config.write_text(json.dumps(config, indent=2), encoding="utf-8")
    monkeypatch.setattr(web_app, "CONFIG_PATH", changed_config)

    fresh = client.post("/api/run", files=files(workbooks))
    assert fresh.status_code == 200
    fresh_data = fresh.json()
    assert fresh_data["restored"] is False
    assert fresh_data["run_id"] != first_data["run_id"]
    assert len(list(web_app.RUNS_DIR.iterdir())) == 2
    generated = client.get(fresh_data["downloads"]["Updated_Product.xlsx"]).content
    assert client.post("/api/run", files=files(workbooks, product=generated)).status_code == 409


@pytest.mark.parametrize("corruption", ["missing", "invalid"])
def test_duplicate_with_unavailable_cached_report_fails_without_rerunning(client, workbooks, corruption):
    first = client.post("/api/run", files=files(workbooks))
    assert first.status_code == 200
    run_dir = next(web_app.RUNS_DIR.iterdir())
    report = run_dir / "Matching_Report.xlsx"
    if corruption == "missing":
        report.unlink()
    else:
        report.write_bytes(b"not a workbook")

    duplicate = client.post("/api/run", files=files(workbooks))
    assert duplicate.status_code == 409
    assert "missing or invalid" in duplicate.json()["detail"]
    assert "Automation was not rerun" in duplicate.json()["detail"]
    assert len(list(web_app.RUNS_DIR.iterdir())) == 1


def test_invalid_legacy_cache_is_retained_blocked_and_original_can_run(client, workbooks):
    first = client.post("/api/run", files=files(workbooks))
    assert first.status_code == 200
    old_run = next(web_app.RUNS_DIR.iterdir())
    legacy_product = legacy_namespace_corruption((old_run / "Updated_Product.xlsx").read_bytes())
    (old_run / "Updated_Product.xlsx").write_bytes(legacy_product)
    manifest_path = old_run / "manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    manifest.pop("cache_version")
    manifest["updated_product_sha256"] = hashlib.sha256(legacy_product).hexdigest()
    manifest["reports_sha256"]["Updated_Product.xlsx"] = manifest["updated_product_sha256"]
    manifest_path.write_text(json.dumps(manifest), encoding="utf-8")

    old_download = first.json()["downloads"]["Updated_Product.xlsx"]
    assert client.get(old_download).status_code == 410
    fresh = client.post("/api/run", files=files(workbooks))
    assert fresh.status_code == 200
    assert fresh.json()["restored"] is False
    assert fresh.json()["run_id"] != old_run.name
    assert (old_run / "Updated_Product.xlsx").read_bytes() == legacy_product
    assert len(list(web_app.RUNS_DIR.iterdir())) == 2

    reupload = client.post("/api/run", files=files(workbooks, product=legacy_product))
    assert reupload.status_code == 409
    assert "original Product.xlsx" in reupload.json()["detail"]["message"]


def test_current_cache_with_invalid_namespace_cannot_be_restored_or_downloaded(client, workbooks):
    first = client.post("/api/run", files=files(workbooks))
    assert first.status_code == 200
    run_dir = next(web_app.RUNS_DIR.iterdir())
    product_path = run_dir / "Updated_Product.xlsx"
    corrupted = legacy_namespace_corruption(product_path.read_bytes())
    product_path.write_bytes(corrupted)
    manifest_path = run_dir / "manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    digest = hashlib.sha256(corrupted).hexdigest()
    manifest["updated_product_sha256"] = digest
    manifest["reports_sha256"]["Updated_Product.xlsx"] = digest
    manifest_path.write_text(json.dumps(manifest), encoding="utf-8")

    duplicate = client.post("/api/run", files=files(workbooks))
    assert duplicate.status_code == 409
    assert "Automation was not rerun" in duplicate.json()["detail"]
    assert client.get(first.json()["downloads"]["Updated_Product.xlsx"]).status_code == 410


def test_missing_files_return_validation_error(client, workbooks):
    response = client.post("/api/run", files={"product_file": files(workbooks)["product_file"]})
    assert response.status_code == 422


def test_bad_extension_and_corrupt_workbook_are_rejected(client, workbooks):
    wrong_extension = {
        "product_file": ("Product.csv", b"not xlsx", "text/csv"),
        "farmer_file": files(workbooks)["farmer_file"],
    }
    assert client.post("/api/run", files=wrong_extension).status_code == 400

    corrupt = {
        "product_file": ("Product.xlsx", b"not an xlsx archive", XLSX_MIME),
        "farmer_file": files(workbooks)["farmer_file"],
    }
    assert client.post("/api/run", files=corrupt).status_code == 400


def test_oversized_upload_is_rejected(client, workbooks, monkeypatch):
    monkeypatch.setattr(web_app, "MAX_UPLOAD_BYTES", 10)
    response = client.post("/api/run", files=files(workbooks))
    assert response.status_code == 413


def test_zip_expansion_limit_is_enforced(client, workbooks, monkeypatch):
    monkeypatch.setattr(web_app, "MAX_UNCOMPRESSED_BYTES", 1)
    response = client.post("/api/run", files=files(workbooks))
    assert response.status_code == 413
    assert "safety limit" in response.json()["detail"]


def test_temporary_upload_directory_is_cleaned(client, workbooks, monkeypatch, tmp_path):
    temp_root = tmp_path / "upload-temp"
    temp_root.mkdir()
    monkeypatch.setattr(web_app.tempfile, "tempdir", str(temp_root))
    response = client.post("/api/run", files=files(workbooks))
    assert response.status_code == 200
    assert list(temp_root.iterdir()) == []


def test_missing_required_worksheet_is_rejected(client, workbooks, tmp_path):
    wrong_sheet, _ = create_workbooks(tmp_path / "wrong-sheet", product_sheet="Wrong Sheet")
    response = client.post("/api/run", files=files(workbooks, product=wrong_sheet))
    assert response.status_code == 422
    assert "Products" in response.json()["detail"]


def test_missing_required_column_header_is_rejected(client, workbooks, tmp_path):
    bad_product, _ = create_workbooks(
        tmp_path / "missing-header", product_headers=["product_id", "parent_product_name"]
    )
    bad_header_response = client.post("/api/run", files=files(workbooks, product=bad_product))
    assert bad_header_response.status_code == 422
    assert "missing required columns" in bad_header_response.json()["detail"]


def test_download_endpoint_does_not_accept_arbitrary_paths(client):
    assert client.get("/api/runs/../../input/Product.xlsx").status_code == 404
    assert client.get("/api/runs/" + "a" * 32 + "/files/secret.txt").status_code == 404


def test_invalid_threshold_configuration_fails_closed(client, workbooks, monkeypatch, tmp_path):
    invalid = tmp_path / "invalid-config.json"
    invalid.write_text(
        '{"confidence_thresholds":{"auto_update":85,"minimum_margin":-1,'
        '"high_confidence":95,"minimum_name_score":65},'
        '"stock_units_by_item_code":{},"unit_conversions":{}}',
        encoding="utf-8",
    )
    monkeypatch.setattr(web_app, "CONFIG_PATH", invalid)
    response = client.post("/api/run", files=files(workbooks))
    assert response.status_code == 500
    assert "safe ranges" in response.json()["detail"]
    assert not web_app.RUNS_DIR.exists()
