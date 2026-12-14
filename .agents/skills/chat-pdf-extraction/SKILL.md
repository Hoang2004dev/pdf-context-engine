---
name: chat-pdf-extraction
description: >-
  Workflow chuẩn xử lý PDF trực tiếp trong IDE chat bằng Python + Vision (`read_file`),
  không chạy qua `RUN_CLI` / `agy` CLI. Dùng khi người dùng yêu cầu đọc, trích xuất
  hoặc xuất Excel/JSON cho một tệp PDF trong `input/`.
---

# Chat-Direct Page Lock PDF Extraction

Quy trình chuẩn xử lý PDF trực tiếp trong khung chat Antigravity (không gọi `RUN_CLI` hay CLI AI ngoài):

## 1. Đọc quy tắc nghiệp vụ
- Đọc `RUN_RULES.md` một lần.
- Tùy loại hồ sơ (`van-ban-di` hoặc `tu-phap`), đọc `prompts/van_ban_di.txt` hoặc `prompts/tu_phap.txt` để lấy quy tắc từng cột `B..H`.

## 2. Chuẩn bị ảnh ghép theo từng lô (`prepare`)
Chạy:
```powershell
.venv\Scripts\python.exe scripts/chat_pipeline.py prepare "<đường dẫn PDF trong input>" --route <van-ban-di|tu-phap>
```
- Script tự tính SHA-256 của PDF nguồn, kiểm tra checkpoint trong `state/page_locked_v33/<sha256>/`, và render các trang chưa có checkpoint thành ảnh ghép 4 trang/ảnh (`PDF PAGE 000001` ...):
  - Với `van-ban-di`: cắt 55% đầu trang + 15% cuối trang.
  - Với `van-ban-di`: cắt 55% đầu trang + 15% cuối trang. Nếu trang xoay hoặc vẫn thiếu trường chính, dùng `--mode full --pages <danh sách trang>`.
  - Với `tu-phap`: luôn quét toàn bộ trang không cần cắt (render toàn trang 150 DPI, 4 trang/ảnh, nhãn `PDF PAGE ... (FULL)`) để lấy đủ ngày đăng ký/cấp, dấu và chữ ký ở phần dưới văn bản cũng như tên đối tượng, số hiệu, tờ số và mã kèm theo trong một lượt.
- **Bắt buộc đối chiếu đúng quy tắc `prompts/van_ban_di.txt` cho `van-ban-di`**: cột `D` phải bắt đầu bằng tên loại đầy đủ một lần (`Quyết định về việc ...`, `Kế hoạch ...`, `Tờ trình ...`, `Báo cáo ...`):
  - Nếu tiêu đề không có tên loại mà chỉ có `Về việc ...`, `V/v ...` hoặc không ghi tên loại gì -> thuộc tên loại `Công văn`, luôn ghi theo mẫu `Công văn về việc ...` (không để `summary` bắt đầu bằng `Về việc ...` hay `V/v ...`).
- **Bắt buộc đối chiếu đúng quy tắc `prompts/tu_phap.txt` cho `tu-phap`**: cột `D` luôn bắt đầu bằng `Về việc ...` theo mẫu nghiệp vụ chính, bỏ tên loại giấy thô (`Giấy khai sinh...`):
  - Nếu trong tài liệu có chữ `đăng ký lại` (hoặc `làm lại`) -> `Về việc đăng ký lại ...`.
  - Nếu trong tài liệu có chữ `quá hạn` hoặc `trễ hạn` -> `Về việc đăng ký ... quá hạn ...`.
- Nếu đã hoàn tất và xác minh khớp SHA-256 (`ALREADY_DONE`), dừng và báo kết quả ngay.

## 3. Đọc trực tiếp bằng Vision (`read_file`) — Quy trình 2 lượt cho `van-ban-di`
- **Lượt 1:** Dùng `read_file` đọc song song 4 ảnh ghép mỗi lượt (= 16 trang/lượt). Trích xuất đúng từng `page` (`1..N`), `status`, `number`, `date`, `summary`, `author`, `folio`, `codes` (nếu `tu-phap`).
- **Lượt 2 (chỉ dành cho `van-ban-di`):** Nếu tiêu đề trang **chưa nêu tên người** nhưng vụ việc liên quan trực tiếp đến 1–4 cá nhân (ví dụ: *cắt/hưởng chế độ từ trần, trợ cấp thôi việc, nâng lương, chuyển mức trợ cấp, xử phạt VPHC, cử tập huấn, trả lời đơn...*), ghi lại số trang vào danh sách cần kiểm tra thân bài và chạy:
```powershell
.venv\Scripts\python.exe scripts/chat_pipeline.py prepare "<đường dẫn PDF trong input>" --route van-ban-di --mode body --pages <danh sách trang>
```
- `--mode body` cắt vùng thân bài `48%–88%` và ghép **6 trang/ảnh** (`PDF PAGE 000001 (BODY)`). Đọc song song tối đa 24 trang/lượt rồi bổ sung tên vào `summary` theo quy tắc `prompts/van_ban_di.txt` (chỉ thêm khi có 1–4 người liên quan trực tiếp, bỏ qua nếu là việc chung hoặc >4 người).
- Tuyệt đối không gộp, bỏ, đổi ID hoặc suy đoán từ trang khác. Phần chưa rõ ghi `[không rõ]`.

## 4. Lưu checkpoint và xuất bản chuẩn `MAU.xlsx` (`commit`)
Ghi JSON các trang vừa đọc (dạng `{"rows": [...]}` hoặc `[...]`) vào tệp tạm (ví dụ trong thư mục scratch của phiên). **Bắt buộc dùng đúng 100% tên trường chuẩn**:
- Chung: `page`, `status` (`read` | `blank` | `unreadable`), `number` (cột B), `date` (cột C), `summary` (cột D), `author` (cột E), `folio` (cột F).
- Với `tu-phap`: thêm `codes` (cột H).
- Không dùng key tự đặt như `doc_number`, `title`, `companion_code`; không để `summary` rỗng khi `status == "read"`. Script sẽ từ chối ngay nếu có key lạ hoặc thiếu trường bắt buộc.

Sau đó chạy:
```powershell
.venv\Scripts\python.exe scripts/chat_pipeline.py commit "<đường dẫn PDF trong input>" --route <van-ban-di|tu-phap> --rows-file "<đường dẫn JSON>"
```
- Script tự kiểm tra hợp lệ từng trang qua `page_locked.extract_valid`, lưu checkpoint từng trang `000001.json`..`00000N.json`.
- Nếu còn thiếu trang, báo `PARTIAL` (tuyệt đối không xuất `DONE`).
- Khi đủ `N` trang:
  - Xuất `output/.../excel/<stem>.xlsx` qua `excel_output.write_excel` đúng mẫu `MAU.xlsx` (`Số hồ sơ: <tên file>` tại dòng 2, `Năm: <năm đầu tiên cột C>` tại dòng 3, dữ liệu từ dòng 5, dải số tờ `1-2`, cột `H` `Mã kèm theo`).
  - Tô đỏ các ô trống ở cột `B, C, D, F` (thêm cột `H` với `tu-phap`; bỏ qua dòng trang trắng `blank`), tô đỏ các ô ở cột `F` không đi liên tiếp / khoảng ngược (`end < start`), và với `tu-phap` khi số đầu ở cột `B` nhảy cóc hoặc bị ngược thì tô đỏ cả 2 ô trước/sau ở cột `B` kèm ghi chú nền trắng ở cột `G` (`Số ký hiệu nhảy cóc từ <trước> -> <sau>` hoặc `Số ký hiệu trước lớn hơn sau: <trước> -> <sau>`).
  - Xác minh lại Excel qua `page_locked.verify_excel`.
  - Ghi marker `output/.../json/<stem>.page-lock.json` (`page-lock-v2`).
  - Cập nhật `Thong_ke.txt` và gộp `Tong.xlsx`.
