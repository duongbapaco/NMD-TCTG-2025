README - Công cụ đọc dữ liệu công tơ từ ảnh DCS/QCS
===========================================================

1. Thành phần trong gói ZIP
---------------------------
- Cong_cu_doc_cong_to_NMD_20250822_040025.xlsx
  >> File Excel template, chứa sẵn các sheet:
     * DanhMucCongTo: danh mục các công tơ
     * DuLieuDoc: nơi lưu dữ liệu đọc từ ảnh (hoặc nhập tay)
     * CongThuc: nơi nhập công thức Excel-style
     * TinhToan: sheet để tính Định mức hơi và các công thức khác
     * BaoCao: sheet báo cáo/pivot

- VBA_Module_CongTo_20250822_040025.bas
  >> Module VBA, import vào Excel (.xlsm) để chạy các macro:
     * ChonThuMucAnh: nạp danh sách file ảnh vào sheet DuLieuDoc
     * TinhDinhMucHoi: chèn công thức mẫu tính định mức hơi

- ocr_batch_20250822_040025.py
  >> Script Python CLI để chạy OCR trên folder ảnh, kết quả ghi vào Excel.
     Cách chạy (terminal):
       python ocr_batch_20250822_040025.py <folder_anh> <excel_template.xlsx> [output.xlsx]

- app_streamlit_20250822_040025.py
  >> Ứng dụng web nhỏ bằng Streamlit: upload ảnh + Excel → OCR → xuất kết quả.

-----------------------------------------------------------
2. Hướng dẫn tạo và chạy Streamlit app
-----------------------------------------------------------

Yêu cầu:
- Python 3.9+ (cài trên Windows hoặc Linux)
- Các thư viện cần cài bằng pip:

    pip install streamlit pillow pytesseract pandas openpyxl

- Cài thêm phần mềm Tesseract OCR:
  * Windows: tải tại https://github.com/UB-Mannheim/tesseract/wiki
  * Sau khi cài, thêm đường dẫn (ví dụ: C:\Program Files\Tesseract-OCR) vào biến môi trường PATH.

Cách chạy ứng dụng:
1. Mở terminal (Command Prompt hoặc PowerShell).
2. Di chuyển vào thư mục chứa file `app_streamlit_20250822_040025.py`.
3. Gõ lệnh:
       streamlit run app_streamlit_20250822_040025.py
4. Trình duyệt sẽ tự mở (http://localhost:8501).
5. Giao diện gồm:
   - Upload Excel template (file .xlsx)
   - Upload nhiều ảnh công tơ (file .png/.jpg/...)
   - Nhấn "Thực hiện OCR" → kết quả hiển thị trong bảng
   - Có phần nhập công thức định mức và tính toán Định mức hơi nhanh
   - Nút "Xuất Excel" để tải file kết quả.

-----------------------------------------------------------
3. Ghi chú thêm
-----------------------------------------------------------
- Nên đặt tên file ảnh có chứa mã công tơ (vd: CT_001_2025-08-21.png) để dễ mapping.
- OCR có thể sai số nếu ảnh mờ; có thể cải thiện bằng cách crop, tăng tương phản, hoặc huấn luyện thêm.
- Công thức định mức khác ngoài "Định mức hơi" có thể nhập trực tiếp vào sheet CongThuc của Excel.
- Với VBA: sau khi import module .bas, lưu file thành .xlsm, bật Macro Security cho phép chạy macro.
