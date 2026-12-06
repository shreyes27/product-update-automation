"""Update catalogue prices safely from a farmer extract."""

from __future__ import annotations

import argparse
import io
import json
import math
import re
import unicodedata
import warnings
import zipfile
from xml.dom import minidom
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from rapidfuzz import fuzz


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_CONFIG = ROOT / "config.json"
CATALOGUE_SHEET = "Products"
FARMER_SHEET = "Product Orders"
CATALOGUE_HEADERS = {
    "product_id", "parent_product_name", "child_product_name", "item_code",
    "price", "mrp_price", "stock", "quantity", "unit", "Category",
    "Sub-category", "Brand", "Status",
}
FARMER_HEADERS = {
    "Product name", "Product Category", "Delivered Qnty", "Unit",
    "Pack Size", "Sale Price", "MRP",
}
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def validate_worksheet_namespace_compatibility(xml: bytes) -> None:
    """Reject markup-compatibility values that reference undeclared prefixes."""
    prefix_attributes = {f"{{{MC_NS}}}Ignorable", f"{{{MC_NS}}}MustUnderstand"}
    qname_attributes = {
        f"{{{MC_NS}}}ProcessContent", f"{{{MC_NS}}}PreserveElements",
        f"{{{MC_NS}}}PreserveAttributes",
    }
    scopes: list[dict[str, str]] = []
    pending: dict[str, str] = {}

    for event, item in ET.iterparse(io.BytesIO(xml), events=("start-ns", "start", "end")):
        if event == "start-ns":
            prefix, uri = item
            pending[prefix or ""] = uri
            continue
        if event == "end":
            scopes.pop()
            continue

        scope = scopes[-1].copy() if scopes else {}
        scope.update(pending)
        pending.clear()
        for attribute, value in item.attrib.items():
            if attribute in prefix_attributes:
                tokens = ((token, False) for token in value.split())
            elif attribute in qname_attributes:
                tokens = ((token, True) for token in value.split())
            elif item.tag == f"{{{MC_NS}}}Choice" and attribute == "Requires":
                tokens = ((token, False) for token in value.split())
            else:
                continue
            for token, is_qname in tokens:
                prefix = token.split(":", 1)[0] if is_qname and ":" in token else token if not is_qname else ""
                if prefix == "#default":
                    prefix = ""
                if prefix and prefix not in scope or token == "#default" and "" not in scope:
                    raise ValueError(f"Markup-compatibility value references undeclared namespace prefix {prefix or '#default'}.")
        scopes.append(scope)


def validate_workbook_namespace_compatibility(path: Path) -> None:
    """Validate namespace bindings in each worksheet part of an XLSX package."""
    with zipfile.ZipFile(path) as archive:
        worksheets = [name for name in archive.namelist()
                      if re.fullmatch(r"xl/worksheets/[^/]+\.xml", name)]
        if not worksheets:
            raise ValueError("Workbook contains no worksheet XML parts.")
        for name in worksheets:
            validate_worksheet_namespace_compatibility(archive.read(name))


def normalize(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value or "")).casefold()
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", text).strip()


def numeric(value: object) -> float | None:
    if isinstance(value, bool) or value is None or str(value).strip() == "":
        return None
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def calculate_pack_count(delivered: object, pack_size: object) -> tuple[float | int | None, str]:
    delivered_value, pack_value = numeric(delivered), numeric(pack_size)
    if pack_value is None or pack_value <= 0:
        return None, "Pack Size must be a positive number."
    if delivered_value is None or delivered_value < 0:
        return None, "Delivered Qnty must be a non-negative number."
    count = delivered_value / pack_value
    if math.isclose(count, round(count), rel_tol=0, abs_tol=1e-10):
        return int(round(count)), ""
    return count, ""


def _load_workbook_data(path: Path, **options):
    # The final package retains source metadata that openpyxl cannot model.
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Unknown extension is not supported and will be removed", category=UserWarning)
        return load_workbook(path, **options)


def convert(value: float, source: str, target: str, rules: dict[str, float]) -> float | None:
    source, target = normalize(source), normalize(target)
    if source == target:
        return value
    factor = numeric(rules.get(f"{source}->{target}"))
    return value * factor if factor is not None and factor > 0 else None


def read_records(path: Path, sheet: str, required: set[str]) -> list[dict[str, object]]:
    wb = _load_workbook_data(path, data_only=False, read_only=True)
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Unknown extension is not supported and will be removed", category=UserWarning)
        if sheet not in wb.sheetnames:
            raise ValueError(f"Missing worksheet {sheet!r} in {path.name}")
        ws = wb[sheet]
        header_cells = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        header_names = [str(value).strip() if value is not None else None for value in header_cells]
        headers = {name for name in header_names if name is not None}
        missing = required - headers
        if missing:
            raise ValueError(f"Missing required columns in {sheet}: {', '.join(sorted(missing))}")
        records = []
        for row_number, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            data = {name: values[index] for index, name in enumerate(header_names) if name is not None}
            if any(value is not None and str(value).strip() for value in data.values()):
                data["_row"] = row_number
                records.append(data)
    wb.close()
    return records


def _category_score(source: object, product: dict[str, object]) -> float:
    key = normalize(source)
    if not key:
        return 0
    values = (normalize(product.get("Category")), normalize(product.get("Sub-category")))
    return 100.0 if key in values else 0.0


def _name_evidence(source: object, product: dict[str, object]) -> tuple[float, float]:
    query = normalize(source)
    query_words = set(query.split())
    title = normalize(product.get("parent_product_name"))
    combined = normalize(f"{title} {product.get('child_product_name') or ''}")
    if not query_words or not title:
        return 0.0, 0.0
    title_words = set(title.split()) | set(combined.split())
    matched = sum(max((fuzz.ratio(word, candidate) for candidate in title_words), default=0) >= 80
                  for word in query_words)
    coverage = matched / len(query_words)
    score = max(fuzz.token_set_ratio(query, title), fuzz.token_set_ratio(query, combined),
                fuzz.WRatio(query, title), fuzz.WRatio(query, combined))
    # Fuzzy token coverage handles spelling while stopping one shared word from forcing a match.
    return float(score * coverage), coverage


def _variant_evidence(farmer: dict[str, object], product: dict[str, object], rules: dict[str, float]) -> tuple[float, bool, bool]:
    farmer_unit = str(farmer.get("Unit") or "").strip()
    product_unit = str(product.get("unit") or "").strip()
    farmer_size, product_size = numeric(farmer.get("Pack Size")), numeric(product.get("quantity"))
    if not farmer_unit or not product_unit:
        return 0.0, False, False
    converted = convert(1.0, farmer_unit, product_unit, rules)
    if converted is None:
        return 0.0, False, False
    if farmer_size is None or product_size is None or farmer_size <= 0 or product_size <= 0:
        return 0.0, True, False
    expected = farmer_size * converted
    difference = abs(expected - product_size)
    exact = math.isclose(expected, product_size, rel_tol=1e-6, abs_tol=1e-8)
    ratio = max(expected, product_size) / min(expected, product_size)
    similarity = max(0.0, 100.0 * (1.0 - 0.75 * abs(math.log2(ratio))))
    return similarity, True, exact


def score_candidate(farmer: dict[str, object], product: dict[str, object], rules: dict[str, float]) -> dict[str, object]:
    name_score, coverage = _name_evidence(farmer.get("Product name"), product)
    category = _category_score(farmer.get("Product Category"), product)
    variant, compatible, size_exact = _variant_evidence(farmer, product, rules)
    unit_score = 100.0 if compatible else 0.0
    confidence = round(0.55 * name_score + 0.10 * category + 0.10 * unit_score + 0.25 * variant, 1)
    return {
        "confidence": confidence,
        "name_score": round(name_score, 1),
        "name_coverage": round(coverage, 3),
        "category_match": bool(category),
        "unit_compatible": compatible,
        "size_match": size_exact,
    }


def match_record(farmer: dict[str, object], catalogue: list[dict[str, object]], config: dict[str, object]) -> dict[str, object]:
    rules = config.get("unit_conversions", {})
    thresholds = config["confidence_thresholds"]
    candidates = []
    for product in catalogue:
        evidence = score_candidate(farmer, product, rules)
        if evidence["name_score"] >= thresholds["minimum_name_score"]:
            candidates.append({**product, **evidence})
    candidates.sort(key=lambda x: (-x["confidence"], int(x["_row"])))
    result = {"farmer": farmer, "candidates": candidates, "selected": None,
              "classification": "Unmatched", "match_status": "UNMATCHED", "reason": "No catalogue product passed the name evidence threshold."}
    if not candidates:
        return result

    best = candidates[0]
    second_score = candidates[1]["confidence"] if len(candidates) > 1 else 0.0
    margin = best["confidence"] - second_score
    # Name evidence alone is insufficient; size and unit must resolve a variant.
    if best["name_coverage"] < 0.67:
        return result
    if not best["unit_compatible"] or not best["size_match"]:
        result.update(selected=best, classification="Ambiguous", match_status="MANUAL_REVIEW",
                      reason="Name candidate found, but unit or pack-size evidence does not establish this catalogue variant.")
        return result
    if margin < thresholds["minimum_margin"] and len(candidates) > 1:
        result.update(selected=best, classification="Ambiguous", match_status="MANUAL_REVIEW",
                      reason=f"Top candidates are too close (score margin {margin:.1f}).")
        return result
    if best["confidence"] < thresholds["auto_update"]:
        result.update(selected=best, classification="Ambiguous", match_status="MANUAL_REVIEW",
                      reason=f"Confidence {best['confidence']:.1f} is below the automatic threshold.")
        return result
    classification = "Exact / high-confidence" if best["confidence"] >= thresholds["high_confidence"] else "Fuzzy but defensible"
    result.update(selected=best, classification=classification, match_status="AUTO_MATCHED",
                  reason=f"Unique variant evidence; score {best['confidence']:.1f}, margin {margin:.1f}.")
    return result


def stock_increment(delivered: object, delivered_unit: object, stock_unit: object,
                    rules: dict[str, float]) -> tuple[float | None, str]:
    amount = numeric(delivered)
    if amount is None or amount < 0:
        return None, "Delivered quantity is missing, non-numeric, or negative."
    if not stock_unit:
        return None, "Stock unit is not configured for this catalogue item."
    converted = convert(amount, str(delivered_unit or ""), str(stock_unit), rules)
    if converted is None:
        return None, f"No explicit conversion from {delivered_unit!r} to configured stock unit {stock_unit!r}."
    return converted, ("Assignment assumption: existing stock and Delivered Qnty use compatible units; "
                       "workbook metadata does not verify this. Increment uses Delivered Qnty, not Count of Pack.")


def _counts(records: list[dict[str, object]], field: str) -> Counter:
    counts = Counter(normalize(row.get(field)) for row in records if row.get(field) not in (None, ""))
    return counts


def _validate_records(farmers: list[dict[str, object]], catalogue: list[dict[str, object]]) -> dict[int, str]:
    errors = {}
    id_counts = _counts(catalogue, "product_id")
    code_counts = _counts(catalogue, "item_code")
    farmer_names = _counts(farmers, "Product name")
    for farmer in farmers:
        row = farmer["_row"]
        name = normalize(farmer.get("Product name"))
        if not name:
            errors[row] = "Product name is missing."
        elif farmer_names[name] > 1:
            errors[row] = "Duplicate farmer product name; consolidate or confirm separate deliveries."
    for product in catalogue:
        product_id = normalize(product.get("product_id"))
        code = normalize(product.get("item_code"))
        product["_duplicate_id"] = bool(product_id and id_counts[product_id] > 1)
        product["_duplicate_code"] = bool(code and code_counts[code] > 1)
    return errors


def _header_map(ws) -> dict[str, int]:
    return {str(cell.value).strip(): cell.column for cell in ws[1] if cell.value is not None}


def _style_report(ws) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="244062")
    for column in ws.columns:
        letter = column[0].column_letter
        width = min(48, max(12, max(len(str(c.value or "")) for c in column) + 2))
        ws.column_dimensions[letter].width = width


def _write_report(path: Path, rows: list[dict[str, object]]) -> None:
    fields = [
        "Farmer Product", "Catalogue Product", "Product ID", "Item Code", "Catalogue Row",
        "Match Classification", "Confidence", "Match Status", "Delivered Qnty", "Delivered Unit",
        "Pack Size", "Count of Pack", "Count of Pack Validation", "Price Status", "Reason", "Price Reason",
        "Old Sale Price", "Proposed Sale Price", "Old MRP", "Proposed MRP",
        "Old Stock", "Proposed Stock", "Stock Status", "Stock Reason",
    ]
    wb = Workbook()
    matches = wb.active
    matches.title = "Matches"
    matches.append(fields)
    for item in rows:
        matches.append([item.get(key) for key in fields])
    unmatched = wb.create_sheet("Unmatched")
    unmatched.append(["Farmer Row", "Farmer Product", "Category", "Delivered Qnty", "Unit", "Reason"])
    review = wb.create_sheet("Manual Review")
    review.append(["Farmer Row", "Farmer Product", "Catalogue Row", "Product ID", "Item Code", "Parent Name", "Child Name", "Confidence", "Unit Compatible", "Pack Size Match", "Reason"])
    for item in rows:
        if item["Match Status"] == "UNMATCHED":
            farmer = item["_farmer"]
            unmatched.append([farmer["_row"], farmer.get("Product name"), farmer.get("Product Category"), farmer.get("Delivered Qnty"), farmer.get("Unit"), item["Reason"]])
        if item["Match Status"] == "MANUAL_REVIEW":
            for candidate in item["_candidates"][:5]:
                review.append([item["_farmer"]["_row"], item["_farmer"].get("Product name"), candidate["_row"], candidate.get("product_id"), candidate.get("item_code"), candidate.get("parent_product_name"), candidate.get("child_product_name"), candidate["confidence"], candidate["unit_compatible"], candidate["size_match"], item["Reason"]])
    for ws in wb.worksheets:
        _style_report(ws)
    wb.save(path)


def _write_audit(path: Path, rows: list[dict[str, object]]) -> None:
    fields = ["Farmer Row", "Farmer Product", "Product ID", "Item Code", "Catalogue Row",
              "Match Status", "Price Status", "Price Reason", "Old Sale Price", "Proposed Sale Price",
              "Old MRP", "Proposed MRP", "Stock Status", "Old Stock", "Proposed Stock",
              "Delivered Qnty", "Delivered Unit", "Pack Size", "Count of Pack", "Count of Pack Validation",
              "Stock Reason", "Decision Reason"]
    wb = Workbook()
    ws = wb.active
    ws.title = "Audit"
    ws.append(fields)
    for item in rows:
        farmer = item["_farmer"]
        ws.append([farmer["_row"], item["Farmer Product"], item["Product ID"], item["Item Code"],
                   item["Catalogue Row"], item["Match Status"], item.get("Price Status", "NOT_UPDATED"), item.get("Price Reason", ""),
                   item["Old Sale Price"], item["Proposed Sale Price"], item["Old MRP"], item["Proposed MRP"],
                   item["Stock Status"], item["Old Stock"], item["Proposed Stock"],
                   farmer.get("Delivered Qnty"), farmer.get("Unit"), farmer.get("Pack Size"),
                   item["Count of Pack"], item["Count of Pack Validation"],
                   item["Stock Reason"], item["Reason"]])
    _style_report(ws)
    wb.save(path)


def _sheet_part(archive: zipfile.ZipFile, sheet_name: str) -> str:
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
    for sheet in workbook.findall(f"{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet"):
        if sheet.attrib["name"] == sheet_name:
            target = targets[sheet.attrib[f"{{{REL_NS}}}id"]]
            return target.lstrip("/") if target.startswith("/") else "xl/" + target
    raise ValueError(f"Worksheet {sheet_name!r} is missing from the workbook package.")


def _preserve_package_with_cell_values(source: Path, output: Path, sheet_name: str,
                                       updates: dict[str, object]) -> None:
    """Retain source package metadata while replacing approved numeric cell values."""
    temp = output.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(source, "r") as original:
        sheet_path = _sheet_part(original, sheet_name)
        source_xml = original.read(sheet_path)
        document = minidom.parseString(source_xml)
        cells = {cell.getAttribute("r"): cell for cell in document.getElementsByTagNameNS(MAIN_NS, "c")}
        root_prefix = document.documentElement.prefix
        value_tag = f"{root_prefix}:v" if root_prefix else "v"
        for coordinate, value in updates.items():
            cell = cells.get(coordinate)
            if cell is None or cell.getElementsByTagNameNS(MAIN_NS, "f"):
                raise ValueError(f"Cannot safely update {sheet_name}!{coordinate} (missing cell or formula).")
            if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
                raise ValueError(f"Invalid numeric update for {sheet_name}!{coordinate}.")
            if cell.hasAttribute("t"):
                cell.removeAttribute("t")
            value_cells = cell.getElementsByTagNameNS(MAIN_NS, "v")
            value_cell = value_cells[0] if value_cells else None
            if value_cell is None:
                value_cell = document.createElementNS(MAIN_NS, value_tag)
                cell.appendChild(value_cell)
            while value_cell.firstChild:
                value_cell.removeChild(value_cell.firstChild)
            value_cell.appendChild(document.createTextNode(format(value, ".15g")))
        modified_sheet = document.toxml(encoding="utf-8")
        source_header = re.match(rb"(<\?xml[^?]*\?>)(\r\n|\n|\r)?", source_xml)
        output_header = re.match(rb"<\?xml[^?]*\?>", modified_sheet)
        if source_header and output_header:
            modified_sheet = source_header.group(0) + modified_sheet[output_header.end():]
        validate_worksheet_namespace_compatibility(modified_sheet)
        with zipfile.ZipFile(temp, "w", compression=zipfile.ZIP_DEFLATED) as result:
            for info in original.infolist():
                content = modified_sheet if info.filename == sheet_path else original.read(info.filename)
                result.writestr(info, content)
    temp.replace(output)


def _verify_preservation(source: Path, output: Path, expected_updates: dict[str, object]) -> None:
    allowed = {(CATALOGUE_SHEET, coordinate) for coordinate in expected_updates}
    original = _load_workbook_data(source, data_only=False)
    updated = _load_workbook_data(output, data_only=False)
    if original.sheetnames != updated.sheetnames:
        raise ValueError("Output workbook sheet names changed.")
    for name in original.sheetnames:
        old, new = original[name], updated[name]
        if (old.max_row, old.max_column) != (new.max_row, new.max_column):
            raise ValueError(f"Worksheet dimensions changed: {name}")
        for row in old.iter_rows():
            for cell in row:
                other = new[cell.coordinate]
                if (name, cell.coordinate) not in allowed and cell.value != other.value:
                    raise ValueError(f"Unrelated cell changed: {name}!{cell.coordinate}")
                if (name, cell.coordinate) in allowed and other.value != expected_updates[cell.coordinate]:
                    raise ValueError(f"Proposed value did not persist: {name}!{cell.coordinate}")
                if cell.style_id != other.style_id:
                    raise ValueError(f"Cell style changed: {name}!{cell.coordinate}")
        if list(old.merged_cells.ranges) != list(new.merged_cells.ranges):
            raise ValueError(f"Merged ranges changed: {name}")
    updated.close()
    original.close()
    # A second open confirms the saved workbook is readable.
    check = _load_workbook_data(output, read_only=True, data_only=False)
    check.close()
    with zipfile.ZipFile(source) as old_zip, zipfile.ZipFile(output) as new_zip:
        if set(old_zip.namelist()) != set(new_zip.namelist()):
            raise ValueError("Workbook package parts changed.")
        sheet_part = _sheet_part(old_zip, CATALOGUE_SHEET)
        for part in old_zip.namelist():
            if part != sheet_part and old_zip.read(part) != new_zip.read(part):
                raise ValueError(f"Unrelated workbook package part changed: {part}")


def run(catalogue_path: Path, farmer_path: Path, output_dir: Path,
        config_path: Path = DEFAULT_CONFIG) -> dict[str, object]:
    config = json.loads(config_path.read_text(encoding="utf-8"))
    catalogue = read_records(catalogue_path, CATALOGUE_SHEET, CATALOGUE_HEADERS)
    farmers = read_records(farmer_path, FARMER_SHEET, FARMER_HEADERS)
    input_errors = _validate_records(farmers, catalogue)
    results = []
    for farmer in farmers:
        matched = match_record(farmer, catalogue, config)
        selected = matched["selected"]
        pack_count, pack_count_issue = calculate_pack_count(farmer.get("Delivered Qnty"), farmer.get("Pack Size"))
        item = {
            "_farmer": farmer, "_candidates": matched["candidates"],
            "Farmer Product": farmer.get("Product name"),
            "Catalogue Product": (selected or {}).get("parent_product_name"),
            "Product ID": (selected or {}).get("product_id"),
            "Item Code": (selected or {}).get("item_code"),
            "Catalogue Row": (selected or {}).get("_row"),
            "Match Classification": matched["classification"],
            "Confidence": (selected or {}).get("confidence", 0),
            "Match Status": matched["match_status"],
            "Delivered Qnty": farmer.get("Delivered Qnty"),
            "Delivered Unit": farmer.get("Unit"),
            "Pack Size": farmer.get("Pack Size"),
            "Count of Pack": pack_count,
            "Count of Pack Validation": pack_count_issue,
            "Price Status": "NOT_UPDATED",
            "Price Reason": "No unique automatic product match.",
            "Reason": matched["reason"],
            "Old Sale Price": (selected or {}).get("price"),
            "Proposed Sale Price": None,
            "Old MRP": (selected or {}).get("mrp_price"),
            "Proposed MRP": None,
            "Old Stock": (selected or {}).get("stock"),
            "Proposed Stock": None,
            "Stock Status": "NOT_APPLICABLE",
            "Stock Reason": "No unique automatic product match.",
        }
        if farmer["_row"] in input_errors:
            item["Match Status"] = "BLOCKED_INVALID_INPUT"
            item["Reason"] = input_errors[farmer["_row"]]
            item["Price Status"] = "BLOCKED_INVALID_INPUT"
            item["Stock Status"] = "BLOCKED"
            item["Stock Reason"] = item["Reason"]
            item["Price Reason"] = item["Reason"]
        elif matched["match_status"] == "AUTO_MATCHED" and selected:
            if (selected.get("_duplicate_id") or selected.get("_duplicate_code")
                    or not str(selected.get("product_id") or "").strip()
                    or not str(selected.get("item_code") or "").strip()):
                item["Match Status"] = "MANUAL_REVIEW"
                item["Reason"] = "Catalogue identifiers are missing or duplicated; unique row identity needs review."
                item["Match Classification"] = "Ambiguous"
                item["Price Status"] = "BLOCKED_DUPLICATE_IDENTIFIER"
                item["Price Reason"] = item["Reason"]
                item["Stock Status"] = "BLOCKED"
                item["Stock Reason"] = item["Reason"]
            else:
                sale, mrp = numeric(farmer.get("Sale Price")), numeric(farmer.get("MRP"))
                old_price, old_mrp, old_stock = numeric(selected.get("price")), numeric(selected.get("mrp_price")), numeric(selected.get("stock"))
                if (sale is not None and mrp is not None and sale >= 0 and mrp >= sale
                        and old_price is not None and old_price >= 0 and old_mrp is not None and old_mrp >= 0):
                    item["Proposed Sale Price"] = sale
                    item["Proposed MRP"] = mrp
                    item["Price Status"] = "UPDATED"
                    item["Price Reason"] = "Farmer Sale Price and MRP applied to the uniquely matched catalogue variant."
                else:
                    item["Price Status"] = "BLOCKED_INVALID_NUMBER"
                    item["Price Reason"] = "Sale Price/MRP or existing catalogue values are invalid; MRP must be at least Sale Price."
                stock_units = config.get("stock_units_by_item_code", {})
                stock_unit = stock_units.get(str(selected.get("item_code")))
                increment, stock_reason = stock_increment(farmer.get("Delivered Qnty"), farmer.get("Unit"), stock_unit, config.get("unit_conversions", {}))
                if increment is None or old_stock is None or old_stock < 0:
                    item["Stock Status"] = "BLOCKED"
                    item["Stock Reason"] = stock_reason if increment is None else "Catalogue stock is missing, non-numeric, or negative."
                else:
                    item["Proposed Stock"] = old_stock + increment
                    item["Stock Status"] = "UPDATED"
                    item["Stock Reason"] = stock_reason
        elif matched["match_status"] == "MANUAL_REVIEW":
            item["Price Status"] = "MANUAL_REVIEW"
            item["Price Reason"] = "Product/variant requires manual selection."
            item["Stock Status"] = "MANUAL_REVIEW"
            item["Stock Reason"] = "Product/variant requires manual selection."
        else:
            item["Price Status"] = "NOT_APPLICABLE"
        results.append(item)

    output_dir.mkdir(parents=True, exist_ok=True)
    product_out = output_dir / "Updated_Product.xlsx"
    matching_out = output_dir / "Matching_Report.xlsx"
    audit_out = output_dir / "Update_Audit_Report.xlsx"
    wb = _load_workbook_data(catalogue_path)
    ws = wb[CATALOGUE_SHEET]
    columns = _header_map(ws)
    updates = {}
    for item in results:
        row = item["Catalogue Row"]
        if item.get("Price Status") == "UPDATED" and row:
            ws.cell(row, columns["price"], item["Proposed Sale Price"])
            ws.cell(row, columns["mrp_price"], item["Proposed MRP"])
            for field, value in (("price", item["Proposed Sale Price"]), ("mrp_price", item["Proposed MRP"])):
                coordinate = ws.cell(row, columns[field]).coordinate
                updates[coordinate] = value
        if item["Stock Status"] == "UPDATED" and row:
            ws.cell(row, columns["stock"], item["Proposed Stock"])
            coordinate = ws.cell(row, columns["stock"]).coordinate
            updates[coordinate] = item["Proposed Stock"]
    # openpyxl edits the cells; overlay their values onto the source package to retain unsupported metadata.
    for coordinate in updates:
        if ws[coordinate].value != updates[coordinate]:
            raise ValueError(f"openpyxl did not retain the proposed value for {coordinate}.")
    wb.close()
    _preserve_package_with_cell_values(catalogue_path, product_out, CATALOGUE_SHEET, updates)
    _verify_preservation(catalogue_path, product_out, updates)
    _write_report(matching_out, results)
    _write_audit(audit_out, results)
    return {"product": product_out, "matching_report": matching_out, "audit_report": audit_out,
            "records": results, "verified": True}


def main() -> None:
    parser = argparse.ArgumentParser(description="Update catalogue prices from a farmer extract.")
    parser.add_argument("--catalogue", type=Path, default=ROOT / "input" / "Product.xlsx")
    parser.add_argument("--farmer", type=Path, default=ROOT / "input" / "Farmer_Extract.xlsx")
    parser.add_argument("--output-dir", type=Path, default=ROOT / "output")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    args = parser.parse_args()
    result = run(args.catalogue, args.farmer, args.output_dir, args.config)
    print(f"Verified workbook: {result['product']}")
    print(f"Matching report: {result['matching_report']}")
    print(f"Audit report: {result['audit_report']}")
    for item in result["records"]:
        print(f"{item['Farmer Product']}: {item['Match Status']}; price={item.get('Price Status', 'NOT_UPDATED')}; stock={item['Stock Status']}")


if __name__ == "__main__":
    main()
