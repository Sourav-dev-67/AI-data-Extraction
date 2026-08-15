"""MONT-BELL — Stage 1: deterministic EXCEL extraction"""



from __future__ import annotations

import re
from typing import Any
from datetime import datetime,timedelta
from openpyxl import load_workbook

BUYER_NAME = "MONT-BELL"
DEFAULT_SHIPPED_MODE = "SEA"
DEFAULT_PORT_OF_LOADING = "CHITTAGONG"
_HEADERS:frozenset = frozenset({"style", "name", "color", "size"})

def _clean_cell(val: Any) -> str:
    """Strip DRAFT watermark single-letter prefix and normalise whitespace."""
    if val is None:
        return ""
    s = str(val).strip()
    # DRAFT watermarks create artefacts like "A\nM" or "R\n1,585" — strip leading letter+newline
    s = re.sub(r"^[A-Z]\n", "", s)
    return s.strip()


def _parse_date_dmy(str_date:Any):
    if str_date is None:
        return ""
    s = str(str_date).strip()
    try:
        formatted_date = datetime.strptime(s,"%Y-%m-%d %H:%M:%S").strftime("%m/%d/%Y")
    except Exception:
        formatted_date = ""
    return formatted_date


def _add_day(str_date:str,day = 7):
    if str_date is None:
        return ""
    s = str(str_date).strip()
    try:
        new_date = (
        datetime.strptime(s, "%Y-%m-%d %H:%M:%S").date()
        + timedelta(days=day))
        new_date = new_date.strftime("%m/%d/%Y")
    except Exception:
        new_date = ""
    return new_date

"""
def _get_montbell_worksheet(excel_file):
    wb = load_workbook(excel_file)
    sheet_name = next(
    sheet for sheet in wb.sheetnames
    if sheet.strip().lower() == "sku breakdown"
)
    return sheet_name
"""

def _extract_date_field(excel_file: str) -> tuple:
    wb = load_workbook(excel_file, data_only=True)

    sheet_name = next(
        sheet
        for sheet in wb.sheetnames
        #if sheet.strip().lower() == "total"
        if "total" in sheet.strip().lower() 
    )
    ws = wb[sheet_name]

    ex_fac_date = ""
    mat_eta_date = ""

    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue

            # Normalize spaces and line breaks
            value = " ".join(str(cell.value).split()).strip().lower()

            if "target garment ex-fty" in value:
                ex_fac_date = ws.cell(
                    row=cell.row,
                    column=cell.column + 1
                ).value

            elif "target material eta" in value:
                mat_eta_date = ws.cell(
                    row=cell.row,
                    column=cell.column + 1
                ).value
            else:
                pass

    return ex_fac_date, mat_eta_date

def _extract_montbell_data(excel_file: str) -> list[dict]:
    wb = load_workbook(excel_file, data_only=True)

    sheet_name = next(
        sheet
        for sheet in wb.sheetnames
        #if sheet.strip().lower() == "sku breakdown"
        if "breakdown" in sheet.strip().lower()
    )
    ws = wb[sheet_name]

    headers = None
    header_row = None

    # Find the header row
    for row in ws.iter_rows():
        values = [cell.value for cell in row]

        normalized_headers = {
            str(value).strip().lower()
            for value in values
            if value is not None
        }

        if len(_HEADERS.difference(normalized_headers)) == 0:
            headers = values
            header_row = row[0].row
            break
    #headers = ["qty" if "qty" in str(h).lower() else str(h).lower()  for h in headers]
    headers = ["qty" if "qty" in str(h).lower() else str(h).lower()  for h in headers]
    first_qty_indx = headers.index("qty")
    #headers = headers[0:first_qty_indx + 1]
    headers_new = headers.copy()[0:first_qty_indx + 1]
    """
    for head in headers:
        if "qty" in head:
            headers_new.append("qty")
            break
        else:
            headers_new.append(head)
    """
    if headers_new is None:
        raise ValueError(
            "Could not find a header row containing "
            "Style, Name, Color and Size"
        )

    # Map normalized header names to column indexes
    header_map = {
        str(hd).strip().lower(): index
        for index, hd in enumerate(headers_new)
        if hd is not None
    }

    # Find Qty column
    qty_column_index = header_map.get("qty")

    
    if qty_column_index is None:
        raise ValueError(
            "Could not find a Qty column"
        )
    
    result = []

    # Read rows after the header
    for row in ws.iter_rows(
        min_row=header_row + 1,
        values_only=True
    ):
        # Skip completely empty rows
        if not any(value is not None for value in row):
            continue
        style_name: str = row[header_map["style"]] or ""
        size_name:str = row[header_map["size"]] or ""
        color:str = row[header_map["color"]] or ""
        description:str = row[header_map["name"]] or ""

        if not style_name:
            continue
        #if row[header_map["style"]] is None or str(row[header_map["style"]]) == "":
        #    continue     

        result.append({
            "Style": style_name,
            "Name": description,
            "Color": color,
            "Size": size_name,
            "Qty": row[qty_column_index],
            #"header_map" : str(header_map)
        })

    return result


def _clean_qty(val: Any) -> int | float:
    """'2,025' or 'R\n1,585' → 2025. Returns 0 for unparseable values."""
    if val is None:
        return 0
    s = _clean_cell(val).replace(",", "").strip()
    # Strip remaining non-numeric prefix (e.g. 'D' from 'D915')
    s = re.sub(r"^[^0-9-]+", "", s)
    if not s:
        return 0
    try:
        s2 = float(s)
        #return int(float(s))
        return int(s2) if float(s2).is_integer() else float(s2)
    except ValueError:
        return 0


# ---------------------------------------------------------------------------
# Main extraction entry point
# ---------------------------------------------------------------------------

def extract_montbell_rules(excel_path: str) -> dict[str, Any]:
    """
    Deterministic extraction. Returns payload dict.
    Raises ValueError if no purchase order rows can be built.
    """
    style:str = ""
    color:str = ""
    size:str = ""
    item_description:str = ""
    purchase_orders: list[dict[str, Any]] = []
    sl_no:int = 0
    excel_data = _extract_montbell_data(excel_path)
    destination:str = ""
    order_qty = 0
    ex_fac_date = ""
    mat_eta_date = ""
    ship_date = ""
    buy_date = datetime.now().strftime("%m/%d/%Y")
    for data in excel_data:
        style = str(data["Style"]).strip()
        color = str(data["Color"]).strip()
        size = str(data["Size"]).strip()
        item_description = str(data["Name"]).strip()
        order_qty = _clean_qty(data["Qty"])
        ex_fac_date,mat_eta_date = _extract_date_field(excel_path)
        ship_date =  _add_day(ex_fac_date)
        if order_qty <= 0:
            continue
        sl_no += 1
        purchase_orders.append({
            "SlNo" : sl_no,
            "splitOrderNo": "",
            "orderNo": "0",
            "styleNo": style,
            "hsCode": "",
            "model": "",
            "color": color,
            "colorCode": color,
            "itemDescription": item_description,
            "size": size,
            "upc": "",
            "orderQty": order_qty,
            "unitPrice": 0,
            "fob": 0,
            "orderReceivedBuyDate":buy_date,
            "exFactoryDate": _parse_date_dmy(ex_fac_date),
            "tentativeMatarialsInhouseDate": _parse_date_dmy(mat_eta_date),
            "orderTypeName": "",
            "shipmentDate": ship_date,
            "ueValue": 0,
            "shippedQty": 0,
            "shippedMode": DEFAULT_SHIPPED_MODE,
            "handOverDate": "",
            "portOfDestinationName": destination,
            "contractualDeliveryDate": "",
            "shippedTypeName": "",
            "portOfLoadingName": DEFAULT_PORT_OF_LOADING,
        })

    if not purchase_orders:
        raise ValueError("Mont-bell rules: all quantities are zero — no rows produced.")

    return {
        "buyerName": BUYER_NAME,
        "seasonName": "",
        "yearName": "",
        "purchaseOrders": purchase_orders,
    }


__all__ = [
    "extract_montbell_rules",
    "BUYER_NAME",
    "DEFAULT_SHIPPED_MODE",
    "DEFAULT_PORT_OF_LOADING"
]
