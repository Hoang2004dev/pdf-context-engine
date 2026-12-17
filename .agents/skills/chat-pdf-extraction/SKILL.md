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
- Script tự tính SHA-256 của PDF nguồn, kiểm tra checkpoint trong `state/page_locked_v33/<sha256>/`, và render các trang chưa có checkpoint thành ảnh ghép 4 trang/ảnh (`PDF PAGE 000001` ...), đồng thời tự nén dưới ngưỡng `4 MB/ảnh` và chia sẵn `subagent_groups` (mỗi lô tối đa 4 ảnh ghép và ≤ `12 MB`):
  - Với `van-ban-di`: cắt 55% đầu trang + 15% cuối trang. Nếu trang xoay hoặc vẫn thiếu trường chính, dùng `--mode full --pages <danh sách trang>`.
  - Với `tu-phap`: luôn quét toàn bộ trang không cần cắt (render toàn trang 150 DPI, 4 trang/ảnh, nhãn `PDF PAGE ... (FULL)`) để lấy đủ ngày đăng ký/cấp, dấu và chữ ký ở phần dưới văn bản cũng như tên đối tượng, số hiệu, số tờ (sát góc trên bên phải) và mã kèm theo (góc trên bên trái) trong một lượt.
- **Quy tắc số tờ (cột F) & mã kèm theo (cột H)**:
  - **Số tờ (`folio`, cột F)**: nằm ở **sát góc trên bên phải** văn bản (áp dụng cả `tu-phap` và `van-ban-di`). Không tự lấy số `PDF PAGE` hay suy từ trang khác.
  - **Mã kèm (`codes`, cột H)**: **chỉ lấy cho `tu-phap`** (`van-ban-di` không cần lấy mã kèm, luôn để `""`). Nằm ở **góc trên bên trái** văn bản; thường là 1 dãy số tự nhiên cách nhau bằng dấu phẩy, đôi lúc có dòng chữ ghi loại văn bản xen giữa hoặc chỉ có 1 số (vd. `1,3,4`, `1,2,3`, `1,2,Tờ khai đăng ký lại`, `1,Đơn xin ly hôn,3`, `1`, `2`). Tuyệt đối không chỉ thị subagent để trống `codes` khi chạy `tu-phap`.
- **Bắt buộc đối chiếu đúng quy tắc `prompts/van_ban_di.txt` cho `van-ban-di`**: cột `D` phải bắt đầu bằng tên loại đầy đủ một lần (`Quyết định về việc ...`, `Kế hoạch ...`, `Tờ trình ...`, `Báo cáo ...`):
  - Nếu tiêu đề không có tên loại mà chỉ có `Về việc ...`, `V/v ...` hoặc không ghi tên loại gì -> thuộc tên loại `Công văn`, luôn ghi theo mẫu `Công văn về việc ...` (không để `summary` bắt đầu bằng `Về việc ...` hay `V/v ...`).
- **Bắt buộc đối chiếu đúng quy tắc `prompts/tu_phap.txt` cho `tu-phap`**: cột `D` luôn bắt đầu bằng `Về việc ...` theo mẫu nghiệp vụ chính, bỏ tên loại giấy thô (`Giấy khai sinh...`):
  - Nếu trong tài liệu có chữ `đăng ký lại` (hoặc `làm lại`) -> `Về việc đăng ký lại ...`.
  - Nếu trong tài liệu có chữ `quá hạn` hoặc `trễ hạn` -> `Về việc đăng ký ... quá hạn ...`.
- Nếu đã hoàn tất và xác minh khớp SHA-256 (`ALREADY_DONE`), dừng và báo kết quả ngay.

## 3. Đọc ảnh theo lô bằng Subagent (`invoke_subagent`) — Ngăn tràn bộ nhớ ảnh 24 MB
Để cuộc hội thoại chính không tích lũy media và không bao giờ vượt giới hạn 24 MB dù PDF dài hàng trăm trang:
- **Tuyệt đối không gọi `read_file` lên các file ảnh `.jpg` ở agent điều phối chính.**
- Định nghĩa subagent đọc ảnh (hoặc dùng `define_subagent` một lần với tên `pdf-vision-reader`, `EnableWriteTools: false`, `EnableMCPTools: false`, `EnableSubagentTools: false`), kèm `RUN_RULES.md` và quy tắc cột `B..H` của `prompts/<route>.txt`.
- **Lượt 1:** Chia theo từng phần tử trong `subagent_groups` (mỗi lô tối đa 4 ảnh ghép ≈ 16 trang, tổng ≤ 12 MB). Gọi song song `invoke_subagent` cho các lô (hoặc từng đợt song song). Mỗi subagent dùng `read_file` đọc đúng danh sách ảnh được giao trong lô của nó và chỉ trả về JSON `{"rows": [...]}` đúng từng `page`, `status`, `number`, `date`, `summary`, `author`, `folio` (số tờ viết tay sát góc trên bên phải), `codes` (chỉ cho `tu-phap`: mã kèm góc trên bên trái; `van-ban-di` để `""`).
- **Lượt 2 (chỉ dành cho `van-ban-di`):** Từ kết quả JSON Lượt 1, kiểm tra những trang có tiêu đề **chưa nêu tên người** nhưng vụ việc liên quan trực tiếp đến 1–4 cá nhân (ví dụ: *cắt/hưởng chế độ từ trần, trợ cấp thôi việc, nâng lương, chuyển mức trợ cấp, xử phạt VPHC, cử tập huấn, trả lời đơn, cách ly/hủy cách ly...*), lọc ra danh sách trang cần kiểm tra thân bài và chạy:
```powershell
.venv\Scripts\python.exe scripts/chat_pipeline.py prepare "<đường dẫn PDF trong input>" --route van-ban-di --mode body --pages <danh sách trang>
```
- `--mode body` cắt vùng thân bài `48%–88%`, ghép **6 trang/ảnh** (`PDF PAGE 000001 (BODY)`) và chia sẵn `subagent_groups` (tối đa 4 ảnh = 24 trang/subagent). Giao các lô ảnh body cho `invoke_subagent` đọc rồi trả JSON cập nhật tên vào `summary` (chỉ thêm khi có 1–4 người liên quan trực tiếp, bỏ qua nếu là việc chung hoặc >4 người).
- Nếu có trang bị xoay/thiếu dữ liệu, chạy `--mode full --pages <danh sách trang>` và giao subagent đọc lại lô ảnh full đó.
- Tuyệt đối không gộp, bỏ, đổi ID hoặc suy đoán từ trang khác. Phần chưa rõ ghi `[không rõ]`.

## 4. Gộp JSON, lưu checkpoint và xuất bản chuẩn `MAU.xlsx` (`commit`)
Agent điều phối gộp JSON text trả về từ các subagent (áp dụng cập nhật Lượt 2 nếu có) vào tệp tạm trong thư mục scratch của phiên (dạng `{"rows": [...]}` hoặc `[...]`). **Bắt buộc dùng đúng 100% tên trường chuẩn**:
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
