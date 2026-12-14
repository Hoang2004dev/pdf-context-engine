# V3.3 Page Lock
Mỗi trang vật lý có một dòng, STT=p tại dòng Excel p+4. Luồng mặc định xử lý trực tiếp trong chat bằng `scripts/chat_pipeline.py` (`prepare` -> Vision `read_file` trên ảnh ghép 4 trang/ảnh -> `commit`), checkpoint từng ID theo SHA-256 PDF nguồn. Python ghi trực tiếp workbook đúng mẫu `MAU.xlsx` qua `excel_output.write_excel`, đọc lại XLSX xác minh và ghi marker `page-lock-v2` SHA-256, cập nhật `Thong_ke.txt` và `Tong.xlsx`. Kết quả mặc định trong `output`. Launcher CLI (`RUN_CLI.*` / `START_CODEX.*`) được giữ lại cho chạy batch ngoài chat khi cần. Bộ test V3.2 nằm trong archive.

PDF có dấu hiệu dễ sai được ghi theo trang trong `BAO-CAO-RA-SOAT.md`, cạnh `Thong_ke.txt` của thư mục kết quả.
