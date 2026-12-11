import json
import pandas as pd

def export_catalog(excel_path="recall.xlsx", output_json="data.json"):
    xls = pd.ExcelFile(excel_path)
    records = []
    for sheet in xls.sheet_names:
        df = pd.read_excel(excel_path, sheet_name=sheet).fillna("")
        for _, row in df.iterrows():
            item_code = str(row.get("Item Code", "")).strip()
            if not item_code:
                continue
            records.append({
                "sheet": sheet.strip().lower(),
                "location": str(row.get("Location Code", "")).strip(),
                "itemCode": item_code,
                "lot": str(row.get("LOT Number", "")).strip(),
                "grossWt": float(row.get("Gross Weight", 0) or 0),
                "unitWt": float(row.get("Unit Weight", 0) or 0),
                "qty": int(row.get("Quantity", 1) or 1),
                "category": str(row.get("Product Category", "")).strip(),
                "pricing": str(row.get("Product Pricing Type", "")).strip(),
            })
    with open(output_json, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2)
    print(f"Exported {len(records)} items to {output_json}")

if __name__ == "__main__":
    export_catalog()
