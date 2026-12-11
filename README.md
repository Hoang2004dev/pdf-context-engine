# Codex PDF Context Engine V3.3 — Page-Locked

## Chạy trên Linux

Cần Bash và Python 3.10 trở lên. Hai launcher tạo `.venv-linux` ở lần đầu và cài thư viện từ `requirements.txt`. Giao diện cần Tkinter và phiên desktop. Trên Ubuntu, Debian hoặc Mint, có thể chuẩn bị Python hệ thống bằng các lệnh sau.

```bash
sudo apt install python3 python3-venv
sudo apt install python3-tk xdg-utils  # nếu dùng giao diện
```

Đặt PDF trong `input/` và chạy từ thư mục dự án.

```bash
./START_CODEX.sh                         # mở giao diện
./RUN_CLI.sh                             # xử lý input nếu có tối đa 20 PDF
./RUN_CLI.sh "input/hồ sơ"               # xử lý một thư mục hoặc PDF
./RUN_CLI.sh doctor                      # kiểm tra thư viện, CLI và kết nối provider
./RUN_CLI.sh models                      # xem model theo tài khoản Antigravity
./RUN_CLI.sh excel                       # gộp các workbook đã xác minh
```

Nếu bản giải nén mất quyền thực thi, chạy `bash ./START_CODEX.sh` hoặc `bash ./RUN_CLI.sh`. Đường dẫn tương đối trong các lệnh được tính từ thư mục dự án.

Nếu chuyển dữ liệu từ Windows, chọn lại thư mục input, output và đường dẫn CLI trong **Cấu hình / Model**. Thêm lại hàng đợi nếu nó chứa đường dẫn Windows. Khi gộp kết quả đã sao chép, giữ cây thư mục `input` và `output` tương ứng để đối chiếu PDF bằng SHA-256.

## Chạy trên Windows 10/11

Giải nén `Codex_PDF_Context_Engine_V3.3_Windows.zip` vào thư mục mới. Cài Python 3.10 trở lên và đặt PDF trong `input/`. Lần đầu chạy cần Internet để cài thư viện.

- Mở giao diện bằng `START_CODEX.bat`. Nút **Gộp Excel** gộp những workbook đã xác minh Page Lock.
- Chạy dòng lệnh bằng `RUN_CLI.bat` cho toàn bộ `input/` hoặc `RUN_CLI.bat "input\thu_muc"` cho một thư mục.
- Nếu dùng Git Bash trên Windows, `bash CAI_DAT_WIN.sh` gọi `START_CODEX.bat` để thiết lập môi trường và mở giao diện.

Từ thư mục mã nguồn trên Linux, chạy `bash CAI_DAT_WIN.sh --package` để tạo `release/Codex_PDF_Context_Engine_V3.3_Windows.zip`. Gói phát hành có thư mục `input/`, `output/` và `state/` rỗng.

## Chạy bằng tài khoản Antigravity

- Cài Antigravity CLI có hỗ trợ ACP (từ 1.5), mở `agy` và đăng nhập Google một lần. `RUN_CLI.sh` và `RUN_CLI.bat` dùng phiên đã đăng nhập của `agy` theo mặc định. [Hướng dẫn Antigravity CLI](https://antigravity.google/docs/cli/acp/)
- Để trống Model ID để dùng model mặc định của Antigravity. Dùng `models` để xem danh sách rồi truyền `--model "<ID hoặc tên model>"` nếu muốn chọn cho một lần chạy. Trong `state/config.json`, `agy_cli` là lệnh hoặc đường dẫn tệp thực thi và `agy_model` là model đã chọn.
- Có thể dùng CLI Codex đã đăng nhập bằng `--provider codex` hoặc chọn `codex` trong giao diện. Trong cấu hình, `cli`, `model`, `effort` và `ephemeral` áp dụng cho Codex.
- Mỗi lượt Antigravity nhận ảnh các trang cần đọc và quy tắc trích xuất trong một phiên riêng. Nếu log hiện `N/A` ở cột token, ACP chưa báo số token cho lượt đó.

Antigravity cần mở cổng TCP trên localhost. Codex cần quyền ghi vào thư mục trạng thái của CLI. Nếu môi trường chặn một trong các thao tác này, hàng đợi tạm dừng (`PAUSED`, mã thoát 2) và giữ checkpoint. Chạy `doctor` với provider đã chọn để kiểm tra môi trường trước khi chạy tiếp. Ví dụ với Codex, dùng `./RUN_CLI.sh doctor --provider codex`.

Launcher dùng `.codex_runtime/` trong dự án cho dữ liệu Codex CLI. Đăng nhập một lần bằng `./RUN_CLI.sh login --provider codex` trên Linux hoặc `RUN_CLI.bat login --provider codex` trên Windows. Có thể thêm `--device-auth` nếu tài khoản đã bật đăng nhập bằng mã thiết bị. Thư mục này nằm trong danh sách Git bỏ qua vì có thể chứa dữ liệu xác thực.

### Chạy Gemini và GPT riêng

Mỗi lần chạy dùng provider đã chọn cho cả phân loại, đọc trang và phục hồi ID. Chọn model Gemini trong danh sách `models --provider antigravity` và model GPT trong danh sách của Codex. Khi chạy cùng một PDF bằng cả hai, đặt hai thư mục kết quả riêng.

```bash
./RUN_CLI.sh run --provider antigravity --model "<Gemini ID>" --output-root "output/gemini" "input/hồ sơ.pdf"
./RUN_CLI.sh run --provider codex --model "<GPT ID>" --output-root "output/codex" "input/hồ sơ.pdf"
```

Trong giao diện, chọn **Trình chạy model**, nhập Model ID tương ứng và chọn **Thư mục output**. Khi ACP không báo token, giới hạn lượt phục hồi vẫn áp dụng. Mỗi lượt ghi provider và model trong `state/usage.jsonl`.

Mỗi lần chạy nhận tối đa 20 PDF. Với Codex, mỗi lượt đọc nhận ảnh JPEG toàn trang cùng nhãn trang, quy tắc đọc và schema JSON. Launcher tắt shell, web và subagent cho lượt đó. Python quản lý hàng đợi, xác minh ID, lưu checkpoint và xuất kết quả. Python chia nhóm ảnh theo mục tiêu 6 MB mỗi lượt gọi. Ảnh lớn hơn mục tiêu được gửi trong lượt riêng. Khi bật nhiều worker, Codex xử lý tối đa 20 trang cùng lúc trên các lượt gọi đó. Worker rảnh nhận nhóm tiếp theo khi đủ chỗ trong giới hạn 20 trang.

Ví dụ chạy Codex với tối đa 6 lượt gọi cùng lúc trong thư mục output chung:

```sh
./RUN_CLI.sh run --provider codex --workers 6 --batch-pages 20 "input/hồ sơ.pdf"
```

Trong giao diện, đặt **Lượt gọi model đồng thời** thành 6 và **Số trang tối đa mỗi lượt gọi** thành 20 để dùng cấu hình trên. Chọn ít worker hơn nếu tài khoản thường gặp giới hạn lượt gọi.

## Hợp đồng dữ liệu
Mỗi PDF N trang tạo đúng N dòng dữ liệu A:H, STT p tại dòng p+4. Cột F là số tờ trên ảnh, không phải số trang PDF. Không gộp trang tiếp nối hoặc hồ sơ nhiều trang. Trang trắng vẫn có STT, phần không đọc được có [không rõ]. Cột G nêu trường đọc không rõ, trường có nguy cơ đọc sai cao hoặc tình trạng nhiều chữ viết tay. Tư pháp H là mã kèm trên chính ảnh.

Ảnh có nhãn PDF PAGE ngoài lề nguồn. AI trả page/status, 6 trường nghiệp vụ và ghi chú. Python loại ID thiếu, trùng, ngoài phạm vi hoặc sai kiểu; ghép theo ID, không theo thứ tự trả về. Mặc định mỗi lượt gọi tối đa 20 trang, workers 1, DPI 180, effort low. Với Antigravity, Python chia lượt theo ngân sách 28 MB tính trên ảnh đã mã hóa base64. Python ghi checkpoint ngay khi một worker trả kết quả hợp lệ. Không overlap. Chọn batch_pages=1 nếu cần ưu tiên giảm nguy cơ AI gán nhầm nội dung giữa ảnh, đổi lại nhiều lượt gọi hơn.

PDF nguồn chỉ được đọc. Checkpoint từng trang nằm trong state/page_locked_v33, phân biệt SHA-256 PDF, prompt, route và author. Antigravity dùng checkpoint riêng theo lựa chọn model. Chạy lại chỉ đọc trang chưa commit trong checkpoint tương ứng. Bộ đã hoàn tất được xác minh lại từ checkpoint đã tạo bộ đó. Không dùng lại checkpoint gộp hồ sơ V3.2. Giới hạn phục hồi mặc định 4 lượt, 150000 token báo cáo, tối đa 12 trang mỗi lượt.

Output mặc định output, giữ cấu trúc thư mục input. Mỗi PDF có TSV, XLSX, .page-lock.json (SHA-256 và danh sách review_pages). Chỉ DONE sau khi đọc lại Excel, kiểm đủ N dòng, STT đúng và giá trị A:H khớp dữ liệu theo ID. `review_pages` ghi số trang PDF cần xem lại. Nếu thiếu ID sau phục hồi, trạng thái là ERROR và có bản PARTIAL đủ N vị trí tại state/partial_v33 nếu bật. Bản PARTIAL được loại khỏi Tong.xlsx.

### Báo cáo rà soát hồ sơ

`BAO-CAO-RA-SOAT.md` nằm cạnh `Thong_ke.txt` trong thư mục kết quả tương ứng của phường/xã. Mỗi PDF cần rà soát có một dòng ghi loại hồ sơ, dấu hiệu, số trang PDF hoặc khoảng trang và mức **Cao**, **Trung bình** hoặc **Thấp**. Chạy lại cập nhật đúng dòng đã có. Các file vừa thêm hoặc cập nhật được liệt kê trong log cuối phiên.

Model ghi dấu hiệu quan sát trên ảnh ở cột G, gồm chữ viết tay khó đọc, nét sửa đè, ảnh mờ, nhòe, xén mép, xoay ngược hoặc các trường đọc không chắc. Python bổ sung ảnh trang trùng khớp, tờ số có dấu hiệu nhảy, lùi hoặc trùng, số văn bản giảm trong cùng dãy và trang còn thiếu dữ liệu sau phục hồi. Hộ tịch viết tay có rủi ro đọc sai hoặc PDF có nhiều ô chính đọc không rõ được xếp mức Cao. Mục lục đủ trang vẫn xuất Excel dù có cảnh báo rà soát.

Cột **Dấu hiệu** gộp các trang có cùng tình trạng, ví dụ `Trang 1, 2, 8: quá mờ`. Cột G ghi cụm ngắn như `scan khuyết` hoặc `ngày không rõ`. Báo cáo dùng lại cột G và các dấu hiệu Python đối chiếu.

Không ghi đè đầu ra cũ. Nếu Excel/TSV đã chỉnh tay hoặc PDF nguồn đổi, gộp/skip tự động bị chặn; giữ file gốc, chọn output mới khi cần chạy lại. Tong.xlsx chỉ gộp những file có marker hợp lệ và nguồn không đổi. Không dùng scripts/pdf_engine.py hoặc tsv_to_excel.py trực tiếp cho luồng Page Lock (công cụ cũ không có ràng buộc này).

## Kiểm thử
Chạy `.venv-linux/bin/python -m unittest discover -s tests -v` trên Linux hoặc `python -m unittest discover -s tests -v` trong môi trường đã cài thư viện. Các kiểm thử dùng PDF tổng hợp và phản hồi model giả lập, có kiểm tra SHA-256 của PDF trước và sau khi xuất Excel. Bộ test workflow V3.2 cũ được giữ trong `archive/legacy_v32/`.
