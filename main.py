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

def build_recall_transfer_report(
    excel_path: str = "recall.xlsx",
    output_excel: str = "Recall_Transfer_List_With_Images.xlsx",
    only_recall_matches: bool = True,
    selected_pairs: list = None,  # optional list of (item_code, lot_number) tuples
    category: str = None,
    min_wt: float = None,
    max_wt: float = None,
):
    stock_df = pd.read_excel(excel_path, sheet_name="stock").fillna("")
    recall_df = pd.read_excel(excel_path, sheet_name="recall").fillna("")

    recall_pairs = {
        (
            str(r["Item Code"]).strip().upper(),
            str(r["LOT Number"]).strip().upper(),
        )
        for _, r in recall_df.iterrows()
        if str(r["Item Code"]).strip()
    }

    stock_df["Recall Status"] = [
        "RECALL"
        if (
            str(r["Item Code"]).strip().upper(),
            str(r["LOT Number"]).strip().upper(),
        ) in recall_pairs
        else "IN STOCK"
        for _, r in stock_df.iterrows()
    ]

    data = stock_df.copy()
    if only_recall_matches:
        data = data[data["Recall Status"] == "RECALL"]
    if selected_pairs:
        allowed = {(str(ic).strip().upper(), str(lt).strip().upper()) for ic, lt in selected_pairs}
        data = data[
            [
                (str(r["Item Code"]).strip().upper(), str(r["LOT Number"]).strip().upper()) in allowed
                for _, r in data.iterrows()
            ]
        ]
    if category:
        data = data[data["Product Category"].astype(str).str.strip() == category]
    if min_wt is not None:
        data = data[pd.to_numeric(data["Unit Weight"], errors="coerce") >= min_wt]
    if max_wt is not None:
        data = data[pd.to_numeric(data["Unit Weight"], errors="coerce") <= max_wt]

    wb = Workbook()
    ws = wb.active
    ws.title = "Recall Transfer"

    headers = [
        "S.No", "Recall Status", "Location Code", "Item Code", "LOT Number",
        "Category", "Pricing Type", "Gross Weight", "Unit Weight", "Quantity", "Design Image"
    ]
    ws.append(headers)

    col_widths = [7, 14, 14, 18, 14, 11, 15, 14, 14, 10, 18]
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[ws.cell(1, idx).column_letter].width = width

    for row_idx, (_, row) in enumerate(data.iterrows(), start=2):
        item_code = str(row["Item Code"]).strip()
        ws.append([
            row_idx - 1,
            row["Recall Status"],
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
    print(f"Exported {len(data)} rows to {output_excel}")

if __name__ == "__main__":
    build_recall_transfer_report(
        excel_path="recall.xlsx",
        output_excel="Recall_Transfer_List_With_Images.xlsx",
        only_recall_matches=True
    )
