#!/usr/bin/env python3
"""
Streamlit app: Upload images + Excel, run OCR, configure formula, preview & export.
Run: streamlit run app_streamlit.py
"""
import os
import re
from io import BytesIO
from datetime import datetime
import pandas as pd
from PIL import Image
import pytesseract
import streamlit as st

NUM_PATTERN = re.compile(r"[-+]?\d*[.,]?\d+(?:[eE][-+]?\d+)?")

st.set_page_config(page_title="Công cụ đọc công tơ (DCS/QCS)", layout="wide")

st.title("📟 Công cụ đọc dữ liệu công tơ từ ảnh (DCS/QCS)")
st.caption("OCR ảnh -> ánh xạ mã công tơ -> tính định mức (bao gồm Định mức hơi)")

col1, col2 = st.columns(2)
with col1:
    excel_file = st.file_uploader("Tải Excel Template (.xlsx)", type=["xlsx"])
with col2:
    images = st.file_uploader("Tải ảnh công tơ (nhiều file)", type=["png","jpg","jpeg","tif","tiff","bmp"], accept_multiple_files=True)

def ocr_number(img):
    text = pytesseract.image_to_string(img, lang="eng")
    matches = NUM_PATTERN.findall(text.replace(",", ""))
    val = float(matches[-1]) if matches else None
    return val, text

if st.button("🚀 Thực hiện OCR") and excel_file and images:
    # Load DuLieuDoc
    try:
        dld = pd.read_excel(excel_file, sheet_name="DuLieuDoc")
    except Exception:
        dld = pd.DataFrame(columns=["ThoiGian","Ngay","MaCongTo","GiaTriDoc","DonVi","NguonAnh","GhiChu"])
    rows = []
    for up in images:
        img = Image.open(up)
        val, raw = ocr_number(img)
        rows.append({
            "ThoiGian": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Ngay": datetime.now().strftime("%Y-%m-%d"),
            "MaCongTo": "",
            "GiaTriDoc": val,
            "DonVi": "",
            "NguonAnh": up.name,
            "GhiChu": "" if val is not None else f"OCR_failed: {raw[:80]}"
        })
    new_df = pd.DataFrame(rows)
    dld = pd.concat([dld, new_df], ignore_index=True)

    st.subheader("📄 Kết quả OCR (DuLieuDoc)")
    st.dataframe(dld, use_container_width=True)

    st.subheader("🧮 Nhập công thức (Excel-style) cho từng thông số (tuỳ chọn)")
    st.markdown("- Ví dụ cho **Định mức hơi** trong Excel: `=(B3-B2)/C3` với B=TongNuoc, C=TongHoi")

    st.subheader("🧾 Tính Định mức hơi (trong app)")
    tong_nuoc = st.text_input("Tổng nước mỗi ngày (phân tách bằng dấu phẩy)", "10000,10500,11000")
    tong_hoi = st.text_input("Tổng hơi mỗi ngày (phân tách bằng dấu phẩy)", "240,240,240")
    if st.button("Tính định mức hơi"):
        try:
            tn = [float(x.strip()) for x in tong_nuoc.split(",")]
            th = [float(x.strip()) for x in tong_hoi.split(",")]
            df = pd.DataFrame({"TongNuoc": tn, "TongHoi": th})
            df["TongNuoc_prev"] = df["TongNuoc"].shift(1)
            df["DinhMucHoi_tan_h"] = (df["TongNuoc"] - df["TongNuoc_prev"]) / df["TongHoi"]
            st.dataframe(df, use_container_width=True)
        except Exception as e:
            st.error(f"Lỗi nhập liệu: {e}")

    if st.button("💾 Xuất Excel kết quả"):
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            try:
                pd.read_excel(excel_file, sheet_name="DanhMucCongTo").to_excel(writer, sheet_name="DanhMucCongTo", index=False)
            except Exception:
                pass
            dld.to_excel(writer, sheet_name="DuLieuDoc", index=False)
        output.seek(0)
        st.download_button("Tải file kết quả", data=output, file_name="ket_qua_OCR.xlsx")
