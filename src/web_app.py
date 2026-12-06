"""Local upload and review UI for Product Update Automation."""

from __future__ import annotations

import hashlib
import io
import json
import logging
import math
import re
import shutil
import tempfile
import threading
import warnings
import zipfile
from pathlib import Path
from uuid import uuid4

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from openpyxl import load_workbook
from starlette.concurrency import run_in_threadpool

from src.product_update import (
    CATALOGUE_HEADERS, CATALOGUE_SHEET, FARMER_HEADERS, FARMER_SHEET,
    run, validate_workbook_namespace_compatibility,
)


ROOT = Path(__file__).resolve().parents[1]
OUTPUT_ROOT = ROOT / "output"
RUNS_DIR = OUTPUT_ROOT / "web_runs"
CONFIG_PATH = ROOT / "config.json"
INDEX_PATH = ROOT / "src" / "static" / "index.html"
MAX_UPLOAD_BYTES = 10 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 50 * 1024 * 1024
MAX_ZIP_MEMBERS = 2500
DOWNLOADS = {
    "Updated_Product.xlsx",
    "Matching_Report.xlsx",
    "Update_Audit_Report.xlsx",
}
RUN_ID_PATTERN = re.compile(r"^[0-9a-f]{32}$")
CACHE_FORMAT_VERSION = 2
PROCESSING_LOCK = threading.Lock()
logger = logging.getLogger("pua.web")

app = FastAPI(title="Product Update Automation", docs_url=None, redoc_url=None)


def _safe_filename(filename: str | None) -> str:
    return (filename or "").replace("\\", "/").rsplit("/", 1)[-1]


def _validate_xlsx(filename: str | None, content: bytes, sheet_name: str,
                   required_headers: set[str]) -> None:
    name = _safe_filename(filename)
    if Path(name).suffix.casefold() != ".xlsx":
        raise HTTPException(status_code=400, detail=f"{name or 'Upload'} must be an .xlsx file.")
    if not content:
        raise HTTPException(status_code=400, detail=f"{name} is empty.")
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(status_code=413, detail=f"{name} exceeds the 10 MB upload limit.")
    stream = io.BytesIO(content)
    if not zipfile.is_zipfile(stream):
        raise HTTPException(status_code=400, detail=f"{name} is not a valid Excel .xlsx workbook.")
    stream.seek(0)
    try:
        with zipfile.ZipFile(stream) as archive:
            members = archive.infolist()
            if len(members) > MAX_ZIP_MEMBERS or sum(item.file_size for item in members) > MAX_UNCOMPRESSED_BYTES:
                raise HTTPException(status_code=413, detail=f"{name} expands beyond the workbook safety limit.")
            if archive.testzip() is not None or "xl/workbook.xml" not in archive.namelist():
                raise HTTPException(status_code=400, detail=f"{name} is not a valid Excel .xlsx workbook.")
        stream.seek(0)
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore", message="Unknown extension is not supported and will be removed", category=UserWarning)
            workbook = load_workbook(stream, read_only=True, data_only=False)
            if sheet_name not in workbook.sheetnames:
                workbook.close()
                raise HTTPException(status_code=422, detail=f"{name} must contain a '{sheet_name}' worksheet.")
            worksheet = workbook[sheet_name]
            first = next(worksheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
            headers = {str(value).strip() for value in first if value is not None}
            missing = sorted(required_headers - headers)
            if missing:
                workbook.close()
                raise HTTPException(status_code=422, detail=f"{name} is missing required columns: {', '.join(missing)}.")
            has_data = any(any(value is not None and str(value).strip() for value in row)
                           for row in worksheet.iter_rows(min_row=2, values_only=True))
            workbook.close()
        if not has_data:
            raise HTTPException(status_code=422, detail=f"{name} has no data rows.")
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Could not read {name} as an Excel workbook.") from exc


def _validate_config() -> tuple[str, bytes]:
    try:
        raw = CONFIG_PATH.read_bytes()
        config = json.loads(raw)
    except Exception as exc:
        raise HTTPException(status_code=500, detail="config.json is missing or invalid JSON.") from exc
    if not isinstance(config, dict):
        raise HTTPException(status_code=500, detail="config.json must contain a JSON object.")
    thresholds = config.get("confidence_thresholds")
    expected = {"auto_update", "minimum_margin", "high_confidence", "minimum_name_score"}
    if not isinstance(thresholds, dict) or not expected.issubset(thresholds):
        raise HTTPException(status_code=500, detail="config.json has incomplete confidence_thresholds.")
    values = {}
    for key in expected:
        value = thresholds[key]
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            raise HTTPException(status_code=500, detail=f"config.json threshold '{key}' must be a finite number.")
        values[key] = value
    if not (0 < values["minimum_name_score"] <= 100
            and 0 <= values["auto_update"] <= 100
            and 0 < values["minimum_margin"] <= 100
            and 0 <= values["high_confidence"] <= 100
            and values["high_confidence"] >= values["auto_update"]):
        raise HTTPException(status_code=500, detail="config.json confidence thresholds are outside safe ranges.")
    stock_units = config.get("stock_units_by_item_code", {})
    conversions = config.get("unit_conversions", {})
    if not isinstance(stock_units, dict) or any(not str(key).strip() or not isinstance(unit, str) or not unit.strip()
                                                for key, unit in stock_units.items()):
        raise HTTPException(status_code=500, detail="config.json stock_units_by_item_code must map item codes to units.")
    if not isinstance(conversions, dict):
        raise HTTPException(status_code=500, detail="config.json unit_conversions must be an object.")
    for key, factor in conversions.items():
        if (not isinstance(key, str) or "->" not in key or not all(part.strip() for part in key.split("->", 1))
                or isinstance(factor, bool) or not isinstance(factor, (int, float))
                or not math.isfinite(factor) or factor <= 0):
            raise HTTPException(status_code=500, detail="config.json contains an invalid unit conversion.")
    return hashlib.sha256(raw).hexdigest(), raw


def _file_hash(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _run_history() -> tuple[dict[str, str], set[str]]:
    pairs: dict[str, str] = {}
    generated_product_hashes: set[str] = set()
    if RUNS_DIR.is_dir():
        for folder in RUNS_DIR.iterdir():
            if not folder.is_dir() or not RUN_ID_PATTERN.fullmatch(folder.name):
                continue
            product_output = folder / "Updated_Product.xlsx"
            if product_output.is_file():
                generated_product_hashes.add(_file_hash(product_output))
            manifest = folder / "manifest.json"
            try:
                data = json.loads(manifest.read_text(encoding="utf-8"))
                fingerprint = data.get("fingerprint")
                if data.get("cache_version") == CACHE_FORMAT_VERSION and isinstance(fingerprint, str):
                    pairs[fingerprint] = folder.name
                output_hash = data.get("updated_product_sha256")
                if isinstance(output_hash, str):
                    generated_product_hashes.add(output_hash)
            except (OSError, ValueError, KeyError, TypeError):
                continue
    legacy_output = OUTPUT_ROOT / "Updated_Product.xlsx"
    if legacy_output.is_file():
        generated_product_hashes.add(_file_hash(legacy_output))
    return pairs, generated_product_hashes


def _validate_cached_reports(run_dir: Path, manifest: dict[str, object]) -> dict[str, str]:
    saved_hashes = manifest.get("reports_sha256")
    if saved_hashes is not None and not isinstance(saved_hashes, dict):
        raise ValueError("cached report checksums are invalid")
    actual_hashes = {}
    for name in DOWNLOADS:
        path = run_dir / name
        if not path.is_file():
            raise ValueError(f"cached report {name} is missing")
        actual_hash = _file_hash(path)
        if isinstance(saved_hashes, dict) and actual_hash != saved_hashes.get(name):
            raise ValueError(f"cached report {name} has changed")
        if name == "Updated_Product.xlsx" and manifest.get("updated_product_sha256") != actual_hash:
            raise ValueError("cached Updated_Product.xlsx has changed")
        try:
            with zipfile.ZipFile(path) as archive:
                if "xl/workbook.xml" not in archive.namelist() or archive.testzip() is not None:
                    raise ValueError(f"cached report {name} is not a valid workbook")
            validate_workbook_namespace_compatibility(path)
            workbook = load_workbook(path, read_only=True, data_only=False)
            if not workbook.sheetnames:
                raise ValueError(f"cached report {name} has no worksheets")
            workbook.close()
        except Exception as exc:
            raise ValueError(f"cached report {name} is not a valid workbook") from exc
        actual_hashes[name] = actual_hash
    return actual_hashes


def _legacy_result(run_dir: Path, run_id: str) -> dict[str, object]:
    workbook = load_workbook(run_dir / "Matching_Report.xlsx", read_only=True, data_only=True)
    try:
        if "Matches" not in workbook.sheetnames:
            raise ValueError("cached Matching_Report.xlsx is missing the Matches worksheet")
        matches = workbook["Matches"]
        rows = matches.iter_rows(values_only=True)
        headers = next(rows, ())
        indexes = {str(value): index for index, value in enumerate(headers) if value is not None}
        required = {
            "Farmer Product", "Catalogue Product", "Product ID", "Item Code", "Catalogue Row",
            "Match Classification", "Confidence", "Match Status", "Delivered Qnty", "Delivered Unit",
            "Pack Size", "Count of Pack", "Count of Pack Validation", "Price Status", "Reason",
            "Old Sale Price", "Proposed Sale Price", "Old MRP", "Proposed MRP", "Old Stock",
            "Proposed Stock", "Stock Status", "Stock Reason",
        }
        if not required.issubset(indexes):
            raise ValueError("cached Matching_Report.xlsx is missing required columns")

        candidates: dict[object, list[dict[str, object]]] = {}
        if "Manual Review" in workbook.sheetnames:
            review = workbook["Manual Review"].iter_rows(values_only=True)
            review_headers = {str(value): index for index, value in enumerate(next(review, ())) if value is not None}
            for row in review:
                def value(name: str) -> object:
                    return row[review_headers[name]] if name in review_headers and review_headers[name] < len(row) else None
                name = value("Farmer Product")
                if name is not None:
                    candidates.setdefault(name, []).append({
                        "catalogue_row": value("Catalogue Row"), "product_id": value("Product ID"),
                        "item_code": value("Item Code"), "parent_product_name": value("Parent Name"),
                        "child_product_name": value("Child Name"), "confidence": value("Confidence"),
                        "unit_compatible": value("Unit Compatible"), "size_match": value("Pack Size Match"),
                    })

        records = []
        for row in rows:
            if not any(value is not None for value in row):
                continue
            def cell(name: str) -> object:
                index = indexes[name]
                return row[index] if index < len(row) else None
            records.append({
                "farmer_product": cell("Farmer Product"), "catalogue_product": cell("Catalogue Product"),
                "product_id": cell("Product ID"), "item_code": cell("Item Code"), "catalogue_row": cell("Catalogue Row"),
                "classification": cell("Match Classification"), "confidence": cell("Confidence"),
                "match_status": cell("Match Status"), "reason": cell("Reason"),
                "price_status": cell("Price Status"), "old_sale_price": cell("Old Sale Price"),
                "proposed_sale_price": cell("Proposed Sale Price"), "old_mrp": cell("Old MRP"),
                "proposed_mrp": cell("Proposed MRP"), "old_stock": cell("Old Stock"),
                "proposed_stock": cell("Proposed Stock"), "stock_status": cell("Stock Status"),
                "stock_reason": cell("Stock Reason"), "delivered_quantity": cell("Delivered Qnty"),
                "delivered_unit": cell("Delivered Unit"), "pack_size": cell("Pack Size"),
                "count_of_pack": cell("Count of Pack"), "count_validation": cell("Count of Pack Validation"),
                "candidates": candidates.get(cell("Farmer Product"), []),
            })
        if not records:
            raise ValueError("cached Matching_Report.xlsx contains no product decisions")
    finally:
        workbook.close()

    matched = sum(row["match_status"] == "AUTO_MATCHED" for row in records)
    manual = sum(row["match_status"] in {"MANUAL_REVIEW", "BLOCKED_INVALID_INPUT"} for row in records)
    unmatched = sum(row["match_status"] == "UNMATCHED" for row in records)
    return {
        "run_id": run_id, "status": "complete", "restored": True,
        "summary": {
            "total": len(records), "matched": matched, "manual_review": manual,
            "unmatched": unmatched,
            "price_mrp_updated": sum(row["price_status"] == "UPDATED" for row in records),
            "stock_updated": sum(row["stock_status"] == "UPDATED" for row in records),
            "stock_blocked": sum(row["stock_status"] == "BLOCKED" for row in records),
        },
        "records": records,
        "manual_review": [row for row in records if row["match_status"] in {"MANUAL_REVIEW", "BLOCKED_INVALID_INPUT"}],
        "unmatched": [row for row in records if row["match_status"] == "UNMATCHED"],
        "downloads": {name: f"/api/runs/{run_id}/files/{name}" for name in sorted(DOWNLOADS)},
    }


def _restore_result(run_id: str, fingerprint: str) -> dict[str, object]:
    run_dir = RUNS_DIR / run_id
    try:
        manifest_path = run_dir / "manifest.json"
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        if manifest.get("cache_version") != CACHE_FORMAT_VERSION:
            raise ValueError("cached run uses an invalidated format")
        if manifest.get("fingerprint") != fingerprint:
            raise ValueError("run fingerprint does not match")
        report_hashes = _validate_cached_reports(run_dir, manifest)
        result_path = run_dir / "result.json"
        if result_path.exists():
            result_bytes = result_path.read_bytes()
            if hashlib.sha256(result_bytes).hexdigest() != manifest.get("result_sha256"):
                raise ValueError("cached result checksum does not match")
            result = json.loads(result_bytes)
        else:
            result = _legacy_result(run_dir, run_id)
            result_bytes = json.dumps(result, ensure_ascii=False, allow_nan=False).encode("utf-8")
            result_path.write_bytes(result_bytes)
            manifest["result_sha256"] = hashlib.sha256(result_bytes).hexdigest()
            manifest["reports_sha256"] = report_hashes
            manifest_path.write_text(json.dumps(manifest, indent=2), encoding="utf-8")

        summary = result.get("summary")
        if (result.get("run_id") != run_id or result.get("status") != "complete"
                or not isinstance(summary, dict)
                or any(isinstance(summary.get(key), bool) or not isinstance(summary.get(key), int)
                       or summary[key] < 0 for key in (
                           "total", "matched", "manual_review", "unmatched", "price_mrp_updated",
                           "stock_updated", "stock_blocked"))
                or not isinstance(result.get("records"), list)
                or not isinstance(result.get("manual_review"), list)
                or not isinstance(result.get("unmatched"), list)):
            raise ValueError("cached result structure is invalid")
        expected_downloads = {name: f"/api/runs/{run_id}/files/{name}" for name in sorted(DOWNLOADS)}
        if result.get("downloads") != expected_downloads:
            raise ValueError("cached download links are invalid")
        for item in result["records"]:
            if not isinstance(item, dict) or not isinstance(item.get("candidates"), list):
                raise ValueError("cached product decisions are invalid")

        result["restored"] = True
        return result
    except Exception as exc:
        logger.warning("Cached results for run %s could not be restored: %s", run_id, exc)
        raise HTTPException(
            status_code=409,
            detail="Previously processed results are missing or invalid. Automation was not rerun; restore or regenerate the cached run files before retrying.",
        ) from exc


def _public_result(records: list[dict[str, object]], run_id: str) -> dict[str, object]:
    items = []
    for item in records:
        candidates = [{
            "catalogue_row": candidate.get("_row"),
            "product_id": candidate.get("product_id"),
            "item_code": candidate.get("item_code"),
            "parent_product_name": candidate.get("parent_product_name"),
            "child_product_name": candidate.get("child_product_name"),
            "confidence": candidate.get("confidence"),
            "unit_compatible": candidate.get("unit_compatible"),
            "size_match": candidate.get("size_match"),
        } for candidate in item["_candidates"][:5]]
        items.append({
            "farmer_product": item["Farmer Product"],
            "catalogue_product": item["Catalogue Product"],
            "product_id": item["Product ID"],
            "item_code": item["Item Code"],
            "catalogue_row": item["Catalogue Row"],
            "classification": item["Match Classification"],
            "confidence": item["Confidence"],
            "match_status": item["Match Status"],
            "reason": item["Reason"],
            "price_status": item["Price Status"],
            "old_sale_price": item["Old Sale Price"],
            "proposed_sale_price": item["Proposed Sale Price"],
            "old_mrp": item["Old MRP"],
            "proposed_mrp": item["Proposed MRP"],
            "old_stock": item["Old Stock"],
            "proposed_stock": item["Proposed Stock"],
            "stock_status": item["Stock Status"],
            "stock_reason": item["Stock Reason"],
            "delivered_quantity": item["Delivered Qnty"],
            "delivered_unit": item["Delivered Unit"],
            "pack_size": item["Pack Size"],
            "count_of_pack": item["Count of Pack"],
            "count_validation": item["Count of Pack Validation"],
            "candidates": candidates,
        })
    matched = sum(item["match_status"] == "AUTO_MATCHED" for item in items)
    manual = sum(item["match_status"] in {"MANUAL_REVIEW", "BLOCKED_INVALID_INPUT"} for item in items)
    unmatched = sum(item["match_status"] == "UNMATCHED" for item in items)
    price_updated = sum(item["price_status"] == "UPDATED" for item in items)
    stock_updated = sum(item["stock_status"] == "UPDATED" for item in items)
    stock_blocked = sum(item["stock_status"] == "BLOCKED" for item in items)
    downloads = {name: f"/api/runs/{run_id}/files/{name}" for name in sorted(DOWNLOADS)}
    return {
        "run_id": run_id,
        "status": "complete",
        "restored": False,
        "summary": {
            "total": len(items), "matched": matched, "manual_review": manual,
            "unmatched": unmatched, "price_mrp_updated": price_updated,
            "stock_updated": stock_updated, "stock_blocked": stock_blocked,
        },
        "records": items,
        "manual_review": [item for item in items if item["match_status"] in {"MANUAL_REVIEW", "BLOCKED_INVALID_INPUT"}],
        "unmatched": [item for item in items if item["match_status"] == "UNMATCHED"],
        "downloads": downloads,
    }


def _process_uploads(product_name: str, product_bytes: bytes,
                     farmer_name: str, farmer_bytes: bytes) -> dict[str, object]:
    product_hash = hashlib.sha256(product_bytes).hexdigest()
    farmer_hash = hashlib.sha256(farmer_bytes).hexdigest()
    config_hash, config_bytes = _validate_config()
    fingerprint = hashlib.sha256(f"{product_hash}:{farmer_hash}:{config_hash}".encode()).hexdigest()
    with PROCESSING_LOCK:
        known_pairs, generated_products = _run_history()
        if fingerprint in known_pairs:
            return _restore_result(known_pairs[fingerprint], fingerprint)
        if product_hash in generated_products:
            raise HTTPException(status_code=409, detail={
                "message": "This catalogue matches an automation output. Upload the original Product.xlsx to avoid cumulative stock changes.",
            })

        run_id = uuid4().hex
        run_dir = RUNS_DIR / run_id
        try:
            RUNS_DIR.mkdir(parents=True, exist_ok=True)
            with tempfile.TemporaryDirectory(prefix="pua-upload-") as temp_dir:
                temp = Path(temp_dir)
                product_path = temp / "Product.xlsx"
                farmer_path = temp / "Farmer_Extract.xlsx"
                config_path = temp / "config.json"
                product_path.write_bytes(product_bytes)
                farmer_path.write_bytes(farmer_bytes)
                config_path.write_bytes(config_bytes)
                output = run(product_path, farmer_path, run_dir, config_path)
            response = _public_result(output["records"], run_id)
            result_bytes = json.dumps(response, ensure_ascii=False, allow_nan=False).encode("utf-8")
            (run_dir / "result.json").write_bytes(result_bytes)
            manifest = {
                "cache_version": CACHE_FORMAT_VERSION,
                "fingerprint": fingerprint,
                "product_input_sha256": product_hash,
                "farmer_input_sha256": farmer_hash,
                "config_sha256": config_hash,
                "updated_product_sha256": _file_hash(run_dir / "Updated_Product.xlsx"),
                "result_sha256": hashlib.sha256(result_bytes).hexdigest(),
                "reports_sha256": {name: _file_hash(run_dir / name) for name in sorted(DOWNLOADS)},
            }
            (run_dir / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
            return response
        except HTTPException:
            shutil.rmtree(run_dir, ignore_errors=True)
            raise
        except Exception as exc:
            logger.exception("Local automation run failed")
            shutil.rmtree(run_dir, ignore_errors=True)
            raise HTTPException(status_code=500, detail="Automation failed. Check the local server window for details.") from exc


@app.get("/", response_class=HTMLResponse)
def home() -> HTMLResponse:
    try:
        return HTMLResponse(INDEX_PATH.read_text(encoding="utf-8"))
    except OSError as exc:
        logger.exception("Dashboard page could not be read")
        raise HTTPException(status_code=500, detail="Dashboard files are missing. Reinstall or restore the project files.") from exc


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/api/run")
async def run_automation(
    product_file: UploadFile = File(...),
    farmer_file: UploadFile = File(...),
) -> dict[str, object]:
    product_bytes = await product_file.read(MAX_UPLOAD_BYTES + 1)
    farmer_bytes = await farmer_file.read(MAX_UPLOAD_BYTES + 1)
    try:
        _validate_xlsx(product_file.filename, product_bytes, CATALOGUE_SHEET, CATALOGUE_HEADERS)
        _validate_xlsx(farmer_file.filename, farmer_bytes, FARMER_SHEET, FARMER_HEADERS)
        return await run_in_threadpool(
            _process_uploads,
            _safe_filename(product_file.filename), product_bytes,
            _safe_filename(farmer_file.filename), farmer_bytes,
        )
    finally:
        await product_file.close()
        await farmer_file.close()


@app.get("/api/runs/{run_id}/files/{filename}")
def download(run_id: str, filename: str) -> FileResponse:
    if not RUN_ID_PATTERN.fullmatch(run_id) or filename not in DOWNLOADS:
        raise HTTPException(status_code=404, detail="Download not found.")
    run_dir = RUNS_DIR / run_id
    try:
        manifest = json.loads((run_dir / "manifest.json").read_text(encoding="utf-8"))
        if manifest.get("cache_version") != CACHE_FORMAT_VERSION:
            raise ValueError("This cached run was invalidated by the workbook compatibility update.")
        _validate_cached_reports(run_dir, manifest)
    except Exception as exc:
        logger.warning("Workbook download from run %s was blocked: %s", run_id, exc)
        raise HTTPException(
            status_code=410,
            detail="This cached workbook is invalid or uses an invalidated format. Upload the original input workbooks to create a fresh run; cached files were retained.",
        ) from exc
    path = run_dir / filename
    if not path.is_file():
        raise HTTPException(status_code=404, detail="Download not found.")
    return FileResponse(path, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
