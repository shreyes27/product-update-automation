from pathlib import Path
from zipfile import ZipFile
from io import BytesIO

from openpyxl import Workbook


PRODUCT_HEADERS = [
    "product_id", "parent_product_name", "child_product_name", "item_code", "price",
    "mrp_price", "stock", "quantity", "unit", "type", "Category", "Sub-category",
    "Brand", "Status", "formula_check",
]
FARMER_HEADERS = [
    "Product name", "Product Category", "Delivered Qnty", "Unit", "Pack Size",
    "Count of Pack", "Sale Price", "MRP",
]

PRODUCTS = [
    {"product_id": "demo-p1", "parent_product_name": "Demo Greens", "child_product_name": "1 Bundle",
     "item_code": "DEMO-001", "price": 8, "mrp_price": 10, "stock": 11, "quantity": 1,
     "unit": "Bundle", "type": "product", "Category": "Vegetables", "Sub-category": "Greens",
     "Brand": "Example", "Status": "Active"},
    {"product_id": "demo-p2", "parent_product_name": "Demo Pepper", "child_product_name": "1 kg",
     "item_code": "DEMO-002", "price": 20, "mrp_price": 25, "stock": 3, "quantity": 1,
     "unit": "kg", "type": "product", "Category": "Vegetables", "Sub-category": "Fresh",
     "Brand": "Example", "Status": "Active"},
    {"product_id": "demo-p3", "parent_product_name": "Demo Fruit", "child_product_name": "1 Piece",
     "item_code": "DEMO-003", "price": 12, "mrp_price": 15, "stock": 6, "quantity": 1,
     "unit": "Piece", "type": "product", "Category": "Vegetables", "Sub-category": "Fresh",
     "Brand": "Example", "Status": "Active"},
]
FARMER_ROWS = [
    {"Product name": "Demo Greens", "Product Category": "Vegetables", "Delivered Qnty": 6,
     "Unit": "Bundle", "Pack Size": 1, "Sale Price": 9, "MRP": 12},
    {"Product name": "Demo Pepper", "Product Category": "Vegetables", "Delivered Qnty": 7,
     "Unit": "kg", "Pack Size": 1, "Sale Price": 18, "MRP": 22},
    {"Product name": "Demo Fruit", "Product Category": "Vegetables", "Delivered Qnty": 8,
     "Unit": "Piece", "Pack Size": 1, "Sale Price": 10, "MRP": 12},
]


def _add_namespace_markers(path: Path) -> None:
    output = BytesIO()
    with ZipFile(path) as source, ZipFile(output, "w") as target:
        for info in source.infolist():
            content = source.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                declarations = (b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
                                b'xmlns:xr2="urn:fixture:xr2" xmlns:xr3="urn:fixture:xr3" '
                                b'mc:Ignorable="xr2 xr3" ')
                content = content.replace(b"<worksheet ", b"<worksheet " + declarations, 1)
            target.writestr(info, content)
    path.write_bytes(output.getvalue())


def create_workbooks(directory: Path, *, product_sheet: str = "Products",
                     product_headers: list[str] | None = None,
                     farmer_sheet: str = "Product Orders",
                     farmer_headers: list[str] | None = None,
                     formula: bool = False, namespace_markers: bool = False) -> tuple[Path, Path]:
    directory.mkdir(parents=True, exist_ok=True)
    product_path, farmer_path = directory / "Product.xlsx", directory / "Farmer_Extract.xlsx"
    columns = product_headers or PRODUCT_HEADERS
    wb = Workbook()
    ws = wb.active
    ws.title = product_sheet
    ws.append(columns)
    for record in PRODUCTS:
        ws.append([record.get(column) for column in columns])
    if formula and "formula_check" in columns:
        ws.cell(2, columns.index("formula_check") + 1, "=1+1")
    wb.save(product_path)
    wb.close()
    if namespace_markers:
        _add_namespace_markers(product_path)

    columns = farmer_headers or FARMER_HEADERS
    wb = Workbook()
    ws = wb.active
    ws.title = farmer_sheet
    ws.append(columns)
    for record in FARMER_ROWS:
        ws.append([record.get(column) for column in columns])
    if "Count of Pack" in columns:
        count_column = columns.index("Count of Pack") + 1
        delivered_column = columns.index("Delivered Qnty") + 1 if "Delivered Qnty" in columns else None
        size_column = columns.index("Pack Size") + 1 if "Pack Size" in columns else None
        if delivered_column and size_column:
            ws.cell(3, count_column, f"={ws.cell(3, delivered_column).coordinate}/{ws.cell(3, size_column).coordinate}")
    wb.save(farmer_path)
    wb.close()
    return product_path, farmer_path
