import json
import io
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import pytest
from openpyxl import load_workbook

from src.product_update import (
    _load_workbook_data, calculate_pack_count, match_record, run, stock_increment,
    validate_worksheet_namespace_compatibility, validate_workbook_namespace_compatibility,
)
from tests.workbook_fixtures import create_workbooks


RULES = {"kg->gm": 1000, "gm->kg": 0.001}
THRESHOLDS = {"auto_update": 85, "minimum_margin": 8, "high_confidence": 95, "minimum_name_score": 65}
STOCK_UNITS = {"DEMO-001": "Bundle", "DEMO-002": "kg", "DEMO-003": "Piece"}


def product(row, parent, child, item_code, category, subcategory, quantity, unit, stock=10, product_id="id"):
    return {"_row": row, "product_id": product_id, "parent_product_name": parent,
            "child_product_name": child, "item_code": item_code, "Category": category,
            "Sub-category": subcategory, "Brand": "Brand", "quantity": quantity,
            "unit": unit, "stock": stock, "price": 10, "mrp_price": 12}


def farmer(name="Demo Pepper", category="Vegetables", unit="kg", size=0.25):
    return {"_row": 2, "Product name": name, "Product Category": category,
            "Unit": unit, "Pack Size": size, "Delivered Qnty": 7,
            "Sale Price": 31, "MRP": 37}


def config():
    return {"confidence_thresholds": dict(THRESHOLDS), "unit_conversions": RULES,
            "stock_units_by_item_code": {}}


def test_word_order_and_spelling_fuzzy_match():
    catalog = [product(9, "Demo Pepper - Natural", "250 gm", "DEMO-002", "Vegetables", "Fresh", 250, "gm")]
    cfg = config()
    cfg["confidence_thresholds"]["auto_update"] = 80
    result = match_record(farmer("Peper Demo"), catalog, cfg)
    assert result["match_status"] == "AUTO_MATCHED"
    assert result["selected"]["_row"] == 9
    assert result["classification"] in {"Exact / high-confidence", "Fuzzy but defensible"}


def test_multiple_variants_resolve_by_converted_pack_size():
    catalog = [
        product(9, "Demo Pepper", "250 gm", "DEMO-V1", "Vegetables", "Fresh", 250, "gm"),
        product(10, "Demo Pepper", "500 gm", "DEMO-V2", "Vegetables", "Fresh", 500, "gm"),
    ]
    result = match_record(farmer(), catalog, config())
    assert result["match_status"] == "AUTO_MATCHED"
    assert result["selected"]["_row"] == 9


def test_ambiguous_variant_requires_review():
    catalog = [
        product(9, "Demo Fruit Sample", "500 gm", "DEMO-F1", "Fruits", "Demo", 500, "gm"),
        product(10, "Demo Fruit Sample", "1 kg", "DEMO-F2", "Fruits", "Demo", 1, "kg"),
    ]
    result = match_record(farmer("Demo Fruit", "Fruits", "kg", 0.25), catalog, config())
    assert result["match_status"] == "MANUAL_REVIEW"
    assert result["classification"] == "Ambiguous"


def test_single_shared_word_does_not_match_beetroot_drink():
    catalog = [product(9, "Sample Beverage With Root", "250 ml", "DEMO-DRINK", "Ready to Eat", "Drinks", 250, "ml")]
    result = match_record(farmer("Demo Root Item", "Vegetables", "kg", 0.5), catalog, config())
    assert result["match_status"] == "UNMATCHED"


def test_unknown_stock_unit_blocks_and_does_not_use_count_of_pack():
    amount, reason = stock_increment(2, "kg", None, RULES)
    assert amount is None
    assert "not configured" in reason


def test_configured_stock_unit_uses_delivered_quantity_conversion():
    amount, _ = stock_increment(2, "kg", "gm", RULES)
    assert amount == 2000


def test_incompatible_non_numeric_and_negative_stock_inputs_block():
    assert stock_increment(2, "Piece", "kg", RULES)[0] is None
    assert stock_increment("bad", "kg", "kg", RULES)[0] is None
    assert stock_increment(-1, "kg", "kg", RULES)[0] is None


@pytest.mark.parametrize("delivered,pack_size,expected", [(2, 0.25, 8), (4, 1, 4), (1.5, 0.5, 3)])
def test_count_of_pack_calculation(delivered, pack_size, expected):
    assert calculate_pack_count(delivered, pack_size) == (expected, "")


@pytest.mark.parametrize("bad_pack_size", [None, 0, "invalid", -0.5])
def test_invalid_pack_size_is_blank_and_reported(tmp_path, bad_pack_size):
    product_path, farmer_path = create_workbooks(tmp_path)
    farmer_wb = _load_workbook_data(farmer_path)
    farmer_wb["Product Orders"]["E3"] = bad_pack_size
    farmer_wb.save(farmer_path)
    farmer_wb.close()
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(json.dumps(config()), encoding="utf-8")
    result = run(product_path, farmer_path, tmp_path / "out", cfg_path)
    report = _load_workbook_data(result["matching_report"], data_only=False, read_only=True)
    ws = report["Matches"]
    headers = [cell.value for cell in ws[1]]
    row = next(row for row in ws.iter_rows(min_row=2, values_only=True) if row[0] == "Demo Pepper")
    assert row[headers.index("Count of Pack")] is None
    assert "Pack Size" in row[headers.index("Count of Pack Validation")]
    report.close()


def test_formula_bearing_catalogue_and_package_are_preserved(tmp_path):
    product_path, farmer_path = create_workbooks(tmp_path, formula=True, namespace_markers=True)
    cfg = config()
    cfg["stock_units_by_item_code"] = STOCK_UNITS
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(json.dumps(cfg), encoding="utf-8")
    result = run(product_path, farmer_path, tmp_path / "out", cfg_path)

    source = load_workbook(product_path, data_only=False)
    updated = load_workbook(result["product"], data_only=False)
    assert source.sheetnames == updated.sheetnames == ["Products"]
    assert source["Products"]["O2"].value == updated["Products"]["O2"].value == "=1+1"
    assert [updated["Products"][cell].value for cell in ("G2", "G3", "G4")] == [17, 10, 14]
    assert [source["Products"][cell].value for cell in ("G2", "G3", "G4")] == [11, 3, 6]
    source.close()
    updated.close()

    with zipfile.ZipFile(product_path) as original, zipfile.ZipFile(result["product"]) as output:
        assert original.testzip() is None and output.testzip() is None
        assert set(original.namelist()) == set(output.namelist())
        sheet_part = "xl/worksheets/sheet1.xml"
        assert all(original.read(part) == output.read(part)
                   for part in original.namelist() if part != sheet_part)
        before, after = original.read(sheet_part), output.read(sheet_part)
        namespaces = lambda xml: {prefix: uri for _, (prefix, uri) in
                                  ET.iterparse(io.BytesIO(xml), events=("start-ns",))}
        assert namespaces(before) == namespaces(after)
        assert {"xr2", "xr3"}.issubset(namespaces(after))
        for xml in (before, after):
            validate_worksheet_namespace_compatibility(xml)
            ET.fromstring(xml)
    validate_workbook_namespace_compatibility(result["product"])


def test_synthetic_inputs_update_expected_values_without_using_count_of_pack(tmp_path):
    product_path, farmer_path = create_workbooks(tmp_path)
    cfg = config()
    cfg["stock_units_by_item_code"] = STOCK_UNITS
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(json.dumps(cfg), encoding="utf-8")
    result = run(product_path, farmer_path, tmp_path / "out", cfg_path)

    by_name = {row["Farmer Product"]: row for row in result["records"]}
    assert len(by_name) == 3
    assert [by_name[name]["Proposed Stock"] for name in ("Demo Greens", "Demo Pepper", "Demo Fruit")] == [17, 10, 14]
    assert by_name["Demo Pepper"]["Count of Pack"] == 7
    assert "Count of Pack" in by_name["Demo Pepper"]["Stock Reason"]
    report = load_workbook(result["matching_report"], data_only=False, read_only=True)
    ws = report["Matches"]
    headers = [cell.value for cell in ws[1]]
    values = [row[headers.index("Count of Pack")] for row in ws.iter_rows(min_row=2, values_only=True)]
    assert values == [6, 7, 8]
    assert all(isinstance(value, (int, float)) and not isinstance(value, bool) for value in values)
    report.close()


def test_duplicate_identifiers_are_detected():
    from src.product_update import _validate_records
    rows = [product(2, "A", "1 kg", "same", "Fruit", "Fruit", 1, "kg", product_id="dup"),
            product(3, "B", "1 kg", "same", "Fruit", "Fruit", 1, "kg", product_id="dup")]
    farmer_rows = [farmer("A", "Fruit", "kg", 1)]
    _validate_records(farmer_rows, rows)
    assert rows[0]["_duplicate_id"] and rows[1]["_duplicate_id"]
    assert rows[0]["_duplicate_code"] and rows[1]["_duplicate_code"]


def test_missing_and_invalid_source_values_block():
    from src.product_update import _validate_records
    f = farmer()
    f["Product name"] = None
    assert "missing" in _validate_records([f], [])[2]


def test_bad_price_blocks_price_only_and_does_not_block_stock(tmp_path):
    product_path, farmer_path = create_workbooks(tmp_path)
    farmer_wb = _load_workbook_data(farmer_path)
    farmer_wb["Product Orders"]["G2"] = "invalid"
    farmer_wb.save(farmer_path)
    farmer_wb.close()
    cfg = config()
    cfg["stock_units_by_item_code"] = {"DEMO-001": "Bundle"}
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(json.dumps(cfg), encoding="utf-8")
    result = run(product_path, farmer_path, tmp_path / "out", cfg_path)
    greens = next(row for row in result["records"] if row["Farmer Product"] == "Demo Greens")
    assert greens["Price Status"] == "BLOCKED_INVALID_NUMBER"
    assert greens["Stock Status"] == "UPDATED"
    assert greens["Proposed Stock"] == 17
