#!/usr/bin/env python3
"""
Batch OCR for DCS/QCS screenshots -> append to Excel template.
Requirements: pip install pillow opencv-python pytesseract pandas openpyxl
Install Tesseract engine and set TESSERACT_CMD env if needed.
"""
import os
import re
import sys
import pandas as pd
from datetime import datetime
from PIL import Image
import pytesseract

NUM_PATTERN = re.compile(r"[-+]?\d*[.,]?\d+(?:[eE][-+]?\d+)?")

def ocr_number_from_image(path: str):
    try:
        img = Image.open(path)
        text = pytesseract.image_to_string(img, lang="eng")
        # find the first numeric token that looks like a measurement
        matches = NUM_PATTERN.findall(text.replace(",", ""))
        if not matches:
            return None, text
        # pick the last number (often the current value on DCS)
        val = float(matches[-1])
        return val, text
    except Exception as e:
        return None, str(e)

def main(img_dir: str, excel_path: str, output_excel: str = None):
    if not output_excel:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_excel = f"ket_qua_OCR_{ts}.xlsx"

    # load template (DuLieuDoc sheet)
    try:
        dld = pd.read_excel(excel_path, sheet_name="DuLieuDoc")
    except Exception:
        dld = pd.DataFrame(columns=["ThoiGian","Ngay","MaCongTo","GiaTriDoc","DonVi","NguonAnh","GhiChu"])

    rows = []
    for fname in os.listdir(img_dir):
        if not fname.lower().endswith((".png",".jpg",".jpeg",".bmp",".tif",".tiff")):
            continue
        fpath = os.path.join(img_dir, fname)
        val, raw = ocr_number_from_image(fpath)
        row = {
            "ThoiGian": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Ngay": datetime.now().strftime("%Y-%m-%d"),
            "MaCongTo": "",  # map later if file naming convention includes meter code
            "GiaTriDoc": val,
            "DonVi": "",
            "NguonAnh": fpath,
            "GhiChu": "" if val is not None else f"OCR_failed: {raw[:80]}"
        }
        rows.append(row)

    new_df = pd.DataFrame(rows)
    dld = pd.concat([dld, new_df], ignore_index=True)

    # Optional: compute sample DinhMucHoi if user supplies daily totals in TinhToan
    try:
        tt = pd.read_excel(excel_path, sheet_name="TinhToan")
    except Exception:
        tt = pd.DataFrame(columns=["Ngay","TongNuoc","TongHoi","DinhMucHoi_ExcelMau"])

    # Calculate DinhMucHoi in pandas (numeric)
    if {"TongNuoc","TongHoi"}.issubset(tt.columns) and len(tt)>=2:
        tt["TongNuoc"] = pd.to_numeric(tt["TongNuoc"], errors="coerce")
        tt["TongHoi"] = pd.to_numeric(tt["TongHoi"], errors="coerce")
        tt = tt.sort_values("Ngay")
        tt["TongNuoc_prev"] = tt["TongNuoc"].shift(1)
        tt["DinhMucHoi_tan_h"] = (tt["TongNuoc"] - tt["TongNuoc_prev"]) / tt["TongHoi"]
    else:
        pass

    # Write out
    with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        try:
            pd.read_excel(excel_path, sheet_name="DanhMucCongTo").to_excel(writer, sheet_name="DanhMucCongTo", index=False)
        except Exception:
            pass
        dld.to_excel(writer, sheet_name="DuLieuDoc", index=False)
        try:
            pd.read_excel(excel_path, sheet_name="CongThuc").to_excel(writer, sheet_name="CongThuc", index=False)
        except Exception:
            pass
        try:
            tt.to_excel(writer, sheet_name="TinhToan", index=False)
        except Exception:
            pass

    print(f"Saved: {output_excel}")

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python ocr_batch.py <folder_anh> <excel_template_path> [output_excel]")
        sys.exit(1)
    main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv)>3 else None)
