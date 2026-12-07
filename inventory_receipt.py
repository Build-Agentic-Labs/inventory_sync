"""Submit one export and its receipt in a single database transaction."""
import hashlib
from io import BytesIO

import pandas as pd
from pathlib import Path


def record_import(client, source, contents, rows_read, markers, records, rejection=None):
    payload = {
        "file_digest": hashlib.sha256(contents).hexdigest(),
        "source_name": Path(source).name,
        "rows_read": rows_read,
        "marker_rows": markers,
        "records": records,
        "rejection": rejection,
    }
    receipt = client.rpc("apply_toppenish_export", payload).execute().data
    if not isinstance(receipt, dict) or receipt.get("file_digest") != payload["file_digest"]:
        raise RuntimeError("Inventory import receipt was not confirmed")
    return receipt


def clean_data(df: pd.DataFrame) -> list[dict]:
    """Clean and prepare data for Supabase insert."""
    records = []
    for _, row in df.iterrows():
        gross_margin = row.get("Gross Margin", "0%")
        if isinstance(gross_margin, str):
            gross_margin = float(gross_margin.replace("%", "")) / 100
        else:
            gross_margin = float(gross_margin) if pd.notna(gross_margin) else 0

        record = {
            "product_name": str(row.get("Product Name", "")) if pd.notna(row.get("Product Name")) else None,
            "sku": str(row.get("SKU")).strip() if pd.notna(row.get("SKU")) else None,
            "vendor": str(row.get("Vendor", "")) if pd.notna(row.get("Vendor")) else None,
            "brand": str(row.get("Brand", "")) if pd.notna(row.get("Brand")) else None,
            "price": float(row.get("Price", 0)) if pd.notna(row.get("Price")) else 0,
            "cost": float(row.get("Cost", 0)) if pd.notna(row.get("Cost")) else 0,
            "total_stock": int(row.get("Total Stock", 0)) if pd.notna(row.get("Total Stock")) else 0,
            "committed": int(row.get("Committed", 0)) if pd.notna(row.get("Committed")) else 0,
            "open_stock": int(row.get("Open Stock", 0)) if pd.notna(row.get("Open Stock")) else 0,
            "qty_on_order": int(row.get("Qty On Order", 0)) if pd.notna(row.get("Qty On Order")) else 0,
            "gross_margin": gross_margin,
            "total_retail": float(row.get("Total Retail", 0)) if pd.notna(row.get("Total Retail")) else 0,
            "total_cost": float(row.get("Total Cost", 0)) if pd.notna(row.get("Total Cost")) else 0,
        }
        if record["sku"]:
            records.append(record)
    return records


def validate_inventory_file(df):
    """
    Validate inventory file by checking for marker products.

    Both markers should always be present:
    - toppenish (SKU 99999) - should have qty = 1 for correct file
    - yakima (SKU 9999) - should have qty = 0 for correct file

    Returns:
        (is_valid, error_type, message)
        - is_valid: True if file should be synced
        - error_type: None, "wrong_file", or "no_marker"
        - message: Description of validation result
    """
    toppenish_qty = None
    yakima_qty = None

    # Look for both validation markers in the dataframe
    for _, row in df.iterrows():
        product_name = str(row.get("Product Name", "")).strip().lower()
        sku = str(row.get("SKU", "")).strip()
        qty = int(row.get("Total Stock", 0)) if pd.notna(row.get("Total Stock")) else 0

        # Check for toppenish marker (SKU 99999 - 5 nines)
        if "toppenish" in product_name and sku == "99999":
            toppenish_qty = qty

        # Check for yakima marker (SKU 9999 - 4 nines)
        if "yakima" in product_name and sku == "9999":
            yakima_qty = qty

    # Check if both markers were found
    if toppenish_qty is None or yakima_qty is None:
        return False, "no_marker", "No inventory ID markers found"

    # Valid: toppenish = 1, yakima = 0
    if toppenish_qty == 1 and yakima_qty == 0:
        return True, None, "Correct inventory file (Toppenish=1, Yakima=0)"

    # Invalid: yakima has qty of 1 (wrong file)
    if yakima_qty == 1:
        return False, "wrong_file", f"Wrong inventory file detected (Yakima={yakima_qty}, Toppenish={toppenish_qty})"

    # Any other combination is invalid
    return False, "wrong_file", f"Invalid marker quantities (Toppenish={toppenish_qty}, Yakima={yakima_qty})"


def import_workbook(client, source, contents):
    df = pd.read_excel(BytesIO(contents), dtype={"SKU": str})
    markers = 0
    try:
        required = {"Product Name", "SKU", "Total Stock", "Open Stock"}
        missing = required.difference(df.columns)
        if missing:
            raise ValueError("Missing columns: " + ", ".join(sorted(missing)))
        valid, _, message = validate_inventory_file(df)
        if not valid:
            raise ValueError(message)
        names = df["Product Name"].str.lower()
        skus = df["SKU"].str.strip()
        marker = ((names.str.contains("toppenish", na=False) & skus.eq("99999")) |
                  (names.str.contains("yakima", na=False) & skus.eq("9999")))
        markers = int(marker.sum())
        records = clean_data(df[~marker])
        normalized = [row["sku"].casefold() for row in records]
        if len(set(normalized)) != len(normalized):
            raise ValueError("Multiple products have the same SKU")
        if not records:
            raise ValueError("No valid product rows")
    except (ValueError, TypeError, OverflowError) as error:
        return record_import(client, source, contents, len(df), markers, [], str(error))
    return record_import(client, source, contents, len(df), markers, records)
