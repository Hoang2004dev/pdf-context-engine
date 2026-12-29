---
name: chat-pdf-extraction
description: >-
  Workflow chuẩn xử lý PDF trực tiếp trong IDE chat bằng Python + Vision (`read_file`),
  không chạy qua `RUN_CLI` / `agy` CLI. Dùng khi người dùng yêu cầu đọc, trích xuất
  hoặc xuất Excel/JSON cho một tệp PDF trong `input/`.
---

# Chat-Direct Page Lock PDF Extraction

Quy trình chuẩn tối ưu token xử lý PDF trực tiếp trong khung chat Antigravity (không gọi `RUN_CLI` hay CLI AI ngoài):

## 1. Luồng chuẩn 1 lượt (`run_workflow` + `scripts/workflow_extract.py`)
Khi người dùng gửi tệp PDF trong `input/`, xác định loại hồ sơ (`van-ban-di` hoặc `tu-phap`) rồi gọi **1 lần duy nhất** `run_workflow`:
- `ScriptPath`: `c:\Main\Projects\pdf_context_engine\scripts\workflow_extract.py`
- `Args`: `{"pdf": "<đường dẫn PDF>", "route": "<van-ban-di|tu-phap>"}`

Kịch bản `workflow_extract.py` tự động thực hiện toàn bộ pipeline trong nền mà **không đánh thức agent chính giữa chừng** và **không bắt agent chính gõ lại JSON**:
1. Chạy `.venv\Scripts\python.exe scripts/chat_pipeline.py prepare "<pdf>" --route <route>` (nếu `ALREADY_DONE`, dừng ngay với 0 Vision token).
2. Ảnh ghép mặc định dùng `--mode full` ghép lưới **2x2** (`1 2` / `3 4`, 4 trang/ảnh, JPEG `q60–65`; `van-ban-di`: ~95 DPI, `tu-phap`: ~120 DPI) và ưu tiên gom vào **tối đa 1 subagent** (chỉ tách thêm nếu vượt giới hạn 24 MB inline media).
3. Dùng `parallel(...)` (hoặc 1 lần gọi) cho agent built-in `research` (`model="flash"`, schema tool `research` gọn hơn 41% so với subagent đủ công cụ) với `finish` schema vừa khít tuyến (`van-ban-di` lược bỏ trường `codes`):
   - Đọc ảnh được giao bằng `read_file` (`MediaResolution="medium"`, hoặc `"low"` nếu chữ to rõ), áp dụng trực tiếp `RUN_RULES.md` + `prompts/<route>.txt`, trích xuất cả tiêu đề, thân bài (bổ sung 1–4 tên cá nhân/tổ chức liên quan trực tiếp), số tờ (`folio` góc trên phải), và mã kèm (`codes` góc trên trái cho `tu-phap`).
   - Nếu còn trang bị sót, Python tự động `prepare --pages ...` và đọc phục hồi đúng trang thiếu.
4. Python chuẩn hóa và lưu JSON vào `state/page_locked_v33/.../workflow_rows.json`, chạy `commit` để kiểm tra Page Lock, xuất `<stem>.xlsx`, marker `.page-lock.json`, `Thong_ke.txt`, và `Tong.xlsx`.

## 2. Chế độ thủ công (chỉ dùng khi gỡ lỗi hoặc sửa lẻ từng trang)
Nếu cần can thiệp thủ công thay vì `workflow_extract.py`:
- Chạy `.venv\Scripts\python.exe scripts/chat_pipeline.py prepare "<pdf>" --route <route> --compact` (dùng `--mode corners` / `--mode body` / `--pages ...` nếu chỉ kiểm tra lại một số trang).
- Giao từng nhóm `subagent_groups` cho `invoke_subagent` (`TypeName="research"` hoặc `"pdf-vision-reader"`, **`Model="flash"`**), tuyệt đối không gọi `read_file` lên file `.jpg` ở agent chính.
- Gộp kết quả JSON hợp lệ (`page`, `status`, `number`, `date`, `summary`, `author`, `folio`, và `codes` nếu `tu-phap`) rồi chạy `scripts/chat_pipeline.py commit`.

## 3. Quy tắc nghiệp vụ bắt buộc (tóm tắt)
- **Số tờ (`folio`, cột F)**: viết tay ở **sát góc trên bên phải** văn bản (cả `tu-phap` và `van-ban-di`), giữ số 0 đầu và dải `1-2`.
- **Mã kèm (`codes`, cột H)**: **chỉ lấy cho `tu-phap`** ở **góc trên bên trái** (`1,3,4`, `1,2,Tờ khai đăng ký lại`, ...); `van-ban-di` để `""`.
- **`van-ban-di` cột D**: bắt đầu bằng tên loại đầy đủ một lần (`Quyết định về việc ...`, `Tờ trình ...`, `Kế hoạch ...`); thiếu tên loại mà chỉ có `Về việc ...`/`V/v ...` -> `Công văn về việc ...`. Nếu tiêu đề chưa nêu tên người mà vụ việc liên quan cá nhân/tổ chức (1–4 đối tượng), lấy thêm từ thân bài (`cho ...`, `đối với ...`, `giữa ... và ...`).
- **`tu-phap` cột D**: luôn bắt đầu bằng `Về việc ...` theo `prompts/tu_phap.txt` (kèm `đăng ký lại` / `quá hạn` nếu văn bản có ghi).
- **Xác minh xuất bản**: không báo `DONE` khi thiếu trang; Excel đúng bố cục `MAU.xlsx`, tô đỏ ô trống/nhảy cóc/khoảng ngược đúng quy chuẩn `page_locked.verify_excel`, ghi marker `page-lock-v2`, cập nhật `Thong_ke.txt` và `Tong.xlsx`.
