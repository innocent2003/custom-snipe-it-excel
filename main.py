from fastapi import FastAPI , UploadFile, File
import pandas as pd
from fastapi.responses import StreamingResponse
from typing import List, Dict, Any
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
import io
import numpy as np
import msoffcrypto
from io import BytesIO

EXCEL_PASSWORD = "IT@2025"
app = FastAPI()

def is_id_field(key: str) -> bool:
    k = key.lower()
    return (
        k == "id"
        or k.endswith("_id")
        or k.startswith("id_")
        or k == "_id"
    )
def clean(v):
    if pd.isna(v):
        return None
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.floating,)):
        return float(v)
    if isinstance(v, (np.bool_,)):
        return bool(v)
    return str(v)    

def excel_value(v):
    if v is None:
        return None
    if isinstance(v, dict):
        return "; ".join([f"{k}: {val}" for k, val in v.items()])
    if isinstance(v, list):
        return ", ".join(map(str, v))
    return v


# @app.post("/import/devices")
# async def import_devices(file: UploadFile = File(...)):
#     contents = await file.read()
#     df = pd.read_excel(io.BytesIO(contents))

#     devices = []

#     for _, row in df.iterrows():

#         device = {
#             "name": clean(row.get("name")),
#             "device_type": clean(row.get("device_type")),
#             "parent_id": clean(row.get("parent_id")),
#             "ip": clean(row.get("ip")),
#             "status": clean(row.get("status")) or 1,
#             "data": {}
#         }

#         ignore = ["name", "device_type", "parent_id", "ip", "status"]

#         for col in df.columns:
#             if col not in ignore:
#                 device["data"][col] = clean(row.get(col))

#         devices.append(device)

#     return {
#         "total": len(devices),
#         "devices": devices
#     }



@app.post("/export/devices-full-by-type")
def export_devices(devices: List[Dict[str, Any]]):
    if not devices:
        return {"error": "No data"}

    wb = Workbook()
    wb.remove(wb.active)

    # ===== Style =====
    header_fill = PatternFill("solid", fgColor="F4B084")
    header_font = Font(bold=True)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_align = Alignment(vertical="center", wrap_text=True)

    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ===== Group theo device_type =====
    grouped: Dict[str, List[Dict[str, Any]]] = {}
    for d in devices:
        device_type = d.get("device_type", "Unknown")
        if not device_type or device_type == "Unknown":
            continue
        grouped.setdefault(device_type, []).append(d)

    for device_type, items in grouped.items():
        ws = wb.create_sheet(title=str(device_type)[:31])

        # ===== UNION KEY + FILTER =====
        all_keys = dict.fromkeys(
            key for item in items for key in item.keys()
        )

        normal_fields = []
        tail_fields = []

        for key in all_keys:
            if is_id_field(key):
                continue
            if key in ("device_type", "parent_name"):
                continue
            if key in ("created_at", "updated_at"):
                tail_fields.append(key)
            else:
                normal_fields.append(key)

        # 👉 Final headers
        headers = ["STT", "Parent Device"] + normal_fields + tail_fields

        # ===== Header =====
        ws.append(headers)
        for col, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col, value=header.upper())
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = border

        ws.freeze_panes = "C2"
        ws.column_dimensions["F"].hidden = True
        # ===== Group by Parent Device =====
        parent_groups: Dict[str, List[Dict[str, Any]]] = {}
        for item in items:
            parent = item.get("parent_name", "N/A")
            parent_groups.setdefault(parent, []).append(item)

        current_row = 2
        stt = 1

        for parent_name, children in parent_groups.items():
            start_row = current_row

            for child in children:
                row = [stt, parent_name]
                for f in normal_fields:
                    row.append(excel_value(child.get(f)))
                    # row.append(child.get(f))
                for f in tail_fields:
                    row.append(excel_value(child.get(f)))
                    # row.append(child.get(f))

                ws.append(row)
                stt += 1
                current_row += 1

            end_row = current_row - 1

            # 🔗 MERGE Parent Device
            if start_row < end_row:
                ws.merge_cells(
                    start_row=start_row,
                    start_column=2,
                    end_row=end_row,
                    end_column=2
                )

        # ===== Style cells =====
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = cell_align
                cell.border = border

        # ===== Auto width =====
        for col in ws.columns:
            max_len = max(
                len(str(cell.value)) if cell.value else 0
                for cell in col
            )
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 3, 45)

    # ===== Export =====
    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)

    return StreamingResponse(
        stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": "attachment; filename=devices_full_by_type.xlsx"
        }
    )



# @app.post("/import/devices")
# async def import_devices(file: UploadFile = File(...)):
#     try:
#         contents = await file.read()

#         # ===== GIẢI MÃ FILE =====
#         decrypted = BytesIO()
#         office_file = msoffcrypto.OfficeFile(BytesIO(contents))

#         if office_file.is_encrypted():
#             office_file.load_key(password=EXCEL_PASSWORD)
#             office_file.decrypt(decrypted)
#             decrypted.seek(0)
#         else:
#             decrypted = BytesIO(contents)

#         xls = pd.ExcelFile(decrypted)

#         devices = []
#         device_types = []

#         for sheet_name in xls.sheet_names:
#             df = pd.read_excel(xls, sheet_name=sheet_name, header=None)

#             # ===== FIELD TỪ HÀNG 1 CỘT E+ =====
#             headers = df.iloc[0]
#             fields = []

#             for i in range(4, len(headers)):
#                 if headers[i]:
#                     fields.append(str(headers[i]))

#             device_types.append({
#                 "name": sheet_name,
#                 "fields": fields
#             })

#             # ===== DATA TỪ DÒNG 2 =====
#             for i in range(1, len(df)):
#                 row = df.iloc[i]

#                 parent_ip = clean(row[0])    # A
#                 parent_name = clean(row[1])  # B
#                 child_name = clean(row[2])   # C
#                 child_ip = clean(row[3])     # D

#                 if not child_name or not child_ip:
#                     continue

#                 data = {}
#                 for idx, key in enumerate(fields):
#                     data[key] = clean(row[idx + 4])

#                 # ===== DEVICE CHA =====
#                 devices.append({
#                     "name": parent_name,
#                     "ip": parent_ip,
#                     "device_type": sheet_name,
#                     "is_parent": True
#                 })

#                 # ===== DEVICE CON =====
#                 devices.append({
#                     "name": child_name,
#                     "ip": child_ip,
#                     "parent_ip": parent_ip,
#                     "parent_name": parent_name,
#                     "device_type": sheet_name,
#                     "is_parent": False,
#                     "status": 1,
#                     "data": data
#                 })

#         return {
#             "devices": devices,
#             "device_types": device_types
#         }

#     except Exception as e:
#         return {
#             "error": "Không thể mở file Excel",
#             "detail": str(e)
#         }


# @app.post("/import/devices")
# async def import_devices(file: UploadFile = File(...)):
#     try:
#         contents = await file.read()

#         # ===== GIẢI MÃ FILE =====
#         decrypted = BytesIO()
#         office_file = msoffcrypto.OfficeFile(BytesIO(contents))

#         if office_file.is_encrypted():
#             office_file.load_key(password=EXCEL_PASSWORD)
#             office_file.decrypt(decrypted)
#             decrypted.seek(0)
#         else:
#             decrypted = BytesIO(contents)

#         xls = pd.ExcelFile(decrypted)

#         devices = []
#         device_types = []

#         for sheet_name in xls.sheet_names:
#             df = pd.read_excel(xls, sheet_name=sheet_name, header=None)

#             # ===== LẤY FIELD TỪ HÀNG 1 (CỘT E+) =====
#             header_row = df.iloc[0]
#             fields = []

#             for col in range(4, len(header_row)):
#                 if header_row[col]:
#                     fields.append(str(header_row[col]))

#             device_types.append({
#                 "name": sheet_name,
#                 "fields": fields
#             })

#             last_parent_ip = None
#             last_parent_name = None

#             # ===== DUYỆT DATA TỪ DÒNG 2 =====
#             for i in range(1, len(df)):
#                 row = df.iloc[i]

#                 parent_ip = clean(row[0])    # A
#                 parent_name = clean(row[1])  # B
#                 child_name = clean(row[2])   # C
#                 child_ip = clean(row[3])     # D

#                 # ===== XỬ LÝ MERGE CELL =====
#                 if parent_ip:
#                     last_parent_ip = parent_ip
#                 else:
#                     parent_ip = last_parent_ip

#                 if parent_name:
#                     last_parent_name = parent_name
#                 else:
#                     parent_name = last_parent_name

#                 if not child_name or not child_ip:
#                     continue

#                 # ===== DATA ĐỘNG =====
#                 data = {}
#                 for idx, key in enumerate(fields):
#                     data[key] = clean(row[idx + 4])

#                 # ===== CHA =====
#                 devices.append({
#                     "name": parent_name,
#                     "ip": parent_ip,
#                     "device_type": sheet_name,
#                     "is_parent": True
#                 })

#                 # ===== CON =====
#                 devices.append({
#                     "name": child_name,
#                     "ip": child_ip,
#                     "parent_ip": parent_ip,
#                     "parent_name": parent_name,
#                     "device_type": sheet_name,
#                     "is_parent": False,
#                     "status": 1,
#                     "data": data
#                 })

#         return {
#             "device_types": device_types,
#             "devices": devices
#         }

#     except Exception as e:
#         return {
#             "error": "Không thể mở file Excel",
#             "detail": str(e)
#         }
@app.post("/import/devices")
async def import_devices(file: UploadFile = File(...)):
    try:
        contents = await file.read()

        # ===== GIẢI MÃ FILE =====
        decrypted = BytesIO()
        office = msoffcrypto.OfficeFile(BytesIO(contents))

        if office.is_encrypted():
            office.load_key(password=EXCEL_PASSWORD)
            office.decrypt(decrypted)
            decrypted.seek(0)
        else:
            decrypted = BytesIO(contents)

        xls = pd.ExcelFile(decrypted)

        devices = []
        device_types = []

        for sheet_name in xls.sheet_names:

            # Nếu sheet chưa có device type -> tạo mới
            device_types.append({
                "name": sheet_name,
                "fields": []
            })

            df = pd.read_excel(xls, sheet_name=sheet_name)

            last_parent_ip = None
            last_parent_name = None

            for _, row in df.iterrows():

                parent_ip   = clean(row.iloc[0])  # A
                parent_name = clean(row.iloc[1])  # B
                name        = clean(row.iloc[2])  # C
                ip          = clean(row.iloc[3])  # D

                # ===== MERGE CELL FIX =====
                if parent_ip:
                    last_parent_ip = parent_ip
                else:
                    parent_ip = last_parent_ip

                if parent_name:
                    last_parent_name = parent_name
                else:
                    parent_name = last_parent_name

                # ❗ BỎ DÒNG KHÔNG CÓ NAME
                if not name:
                    continue

                devices.append({
                    "name": name,
                    "ip": ip,
                    "parent_name": parent_name,
                    "parent_ip": parent_ip,
                    "device_type": sheet_name,
                    "status": 1,
                    "data": {}
                })

        return {
            "total": len(devices),
            "device_types": device_types,
            "devices": devices
        }

    except Exception as e:
        return {
            "error": "Không thể import Excel",
            "detail": str(e)
        }