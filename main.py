from io import BytesIO
import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage

IMAGE_BASE = "https://jewbridge.titanjew.in/CatalogImages/api/ImageFetch/?Type=ProductImages&ImageName="

def get_image_url(item_code: str) -> str:
    code = str(item_code).strip()
    mid7 = code[2:9] if len(code) >= 9 else code
    return f"{IMAGE_BASE}{mid7}.jpg"

def export_selected_with_images(
    excel_path: str = "recall.xlsx",
    output_excel: str = "Selected_Products_With_Images.xlsx",
    sheet_filter: str = "recall",          # "recall", "stock", or "all"
    selected_item_codes: list = None,      # e.g. ["512757SIOAEB08", "50O6PTVICR1A02"] or None for all filtered
    category: str = None,                  # e.g. "S" or None
    min_wt: float = None,
    max_wt: float = None,
):
    xls = pd.ExcelFile(excel_path)
    frames = []

    for sheet in xls.sheet_names:
        norm = sheet.strip().lower()
        if sheet_filter != "all" and norm != sheet_filter.lower():
            continue
        df = pd.read_excel(excel_path, sheet_name=sheet).fillna("")
        df["Source"] = norm.upper()
        frames.append(df)

    if not frames:
        print("No matching sheets found.")
        return

    data = pd.concat(frames, ignore_index=True)

    # Apply filters
    if selected_item_codes:
        codes = {c.strip() for c in selected_item_codes}
        data = data[data["Item Code"].astype(str).str.strip().isin(codes)]
    if category:
        data = data[data["Product Category"].astype(str).str.strip() == category]
    if min_wt is not None:
        data = data[pd.to_numeric(data["Unit Weight"], errors="coerce") >= min_wt]
    if max_wt is not None:
        data = data[pd.to_numeric(data["Unit Weight"], errors="coerce") <= max_wt]

    wb = Workbook()
    ws = wb.active
    ws.title = "Selected Products"

    headers = [
        "S.No", "Source", "Location Code", "Item Code", "LOT Number",
        "Category", "Pricing Type", "Gross Weight", "Unit Weight", "Quantity", "Design Image"
    ]
    ws.append(headers)

    col_widths = [7, 10, 14, 18, 14, 11, 15, 14, 14, 10, 18]
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[ws.cell(1, idx).column_letter].width = width

    for row_idx, (_, row) in enumerate(data.iterrows(), start=2):
        item_code = str(row["Item Code"]).strip()
        ws.append([
            row_idx - 1,
            row["Source"],
            str(row["Location Code"]).strip(),
            item_code,
            str(row["LOT Number"]).strip(),
            str(row["Product Category"]).strip(),
            str(row["Product Pricing Type"]).strip(),
            float(row["Gross Weight"] or 0),
            float(row["Unit Weight"] or 0),
            int(row["Quantity"] or 1),
            ""
        ])
        ws.row_dimensions[row_idx].height = 75

        img_url = get_image_url(item_code)
        try:
            resp = requests.get(img_url, timeout=8)
            if resp.status_code == 200 and resp.content:
                img = XLImage(BytesIO(resp.content))
                img.width = 90
                img.height = 90
                ws.add_image(img, f"K{row_idx}")
            else:
                ws.cell(row_idx, 11).value = img_url
        except Exception:
            ws.cell(row_idx, 11).value = img_url

    wb.save(output_excel)
    print(f"Saved {len(data)} selected items with images to {output_excel}")

if __name__ == "__main__":
    # Example: export all recall items (or pass selected_item_codes=[...])
    export_selected_with_images(
        excel_path="recall.xlsx",
        output_excel="Selected_Recall_With_Images.xlsx",
        sheet_filter="recall",
        selected_item_codes=None
    )
