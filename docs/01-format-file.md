# PDF → Markdown V2

Pipeline xử lý PDF cục bộ bằng PyMuPDF và PyMuPDF4LLM. PDF gốc được mở để đọc. Mỗi tài liệu có một thư mục riêng chứa Markdown, ảnh PNG và thông tin truy xuất về PDF nguồn.

## Thay đổi từ V1

| Thành phần V1 | V2 |
| --- | --- |
| Duyệt PDF hàng loạt, lọc theo tên, logging, chạy lại khi đầu ra lỗi | Giữ lại. Khi một PDF lỗi, lệnh tiếp tục với tài liệu kế tiếp và trả mã thoát 1 sau khi xử lý hết. |
| Gọi OpenRouter, API key, prompt, Base64 và cache mô tả | Bỏ toàn bộ. Pipeline dùng bộ trích xuất theo quy tắc của PyMuPDF4LLM; cấu hình chạy không cần biến môi trường hay dịch vụ ngoài. |
| Chèn mô tả hoặc bảng từ ảnh | Lưu ảnh raster, biểu đồ và sơ đồ vector được nhận diện dưới dạng PNG. Markdown tham chiếu ảnh bằng đường dẫn tương đối. |
| Cắt phần đầu và tài liệu tham khảo, chèn metadata từ Excel | Giữ phần văn bản gốc mà bộ trích xuất đọc được. Tiêu đề và DOI trong metadata lấy từ PDF. |
| Cache ảnh và JSON riêng cho lần chạy | Dùng metadata đầu ra, SHA-256 của PDF, DPI và phiên bản thư viện để xác định tài liệu có thể bỏ qua. Kiểm tra ảnh và liên kết trước khi công bố kết quả hoặc bỏ qua lần chạy. |

## Cài đặt và chạy

Từ thư mục gốc của repo, dùng Python 3.10 trở lên.

```powershell
python -m pip install -r requirements.txt
python format-data.py --input-dir raw_data --out-dir output
```

Thử một tài liệu trước hoặc chuyển lại một nhóm tài liệu.

```powershell
python format-data.py --only 10.1371 --limit 1
python format-data.py --only 10.1371 --force
```

Mặc định đọc PDF trực tiếp trong `raw_data/` và ghi vào `output/`. Dùng `--dpi 200` để thay độ phân giải ảnh render hoặc `--log-level DEBUG` để xem log chi tiết hơn. Chạy `python format-data.py --help` để xem các tùy chọn.

## Đầu ra

```text
output/
├── format_data.log
└── document_<ten_pdf>_<hash_ten_file>/
    ├── document_<ten_pdf>_<hash_ten_file>.md
    ├── metadata.json
    ├── validation_report.json
    └── images/
        ├── figure_001.png
        └── figure_002.png
```

ID tài liệu dựa trên tên PDF để ổn định khi chạy lại và phân biệt các tên có cùng dạng chuẩn hóa. ID hình ghép từ ID tài liệu và tên ảnh. Markdown có mốc trang dạng `<!-- page: 1 -->`. Mỗi mục hình trong metadata có ID, trang tính từ 1, bounding box `[x0, y0, x1, y1]` theo point tính từ góc trên trái sau khi chuẩn hóa góc xoay, đường dẫn ảnh và caption tìm được từ văn bản nhúng. Giá trị chưa xác định được là `null`.

Pipeline ưu tiên cấp heading trong bookmark PDF khi khớp văn bản và dùng phân cấp theo phông chữ cho các heading còn lại. Thứ tự đọc dùng bố cục của bộ trích xuất kết hợp tọa độ vùng ảnh và bảng; thứ tự trên trang nhiều cột, bảng không viền, caption không có nhãn và công thức dàn theo không gian vẫn phụ thuộc cấu trúc PDF. Các ký tự công thức trích xuất được giữ trong Markdown. Trang scan được lưu dưới dạng ảnh nếu đọc được ảnh nhúng; văn bản trong ảnh cần được đối chiếu trên PDF.

Pipeline phục hồi các bảng có caption và cột căn đều từ tọa độ chữ, kể cả chữ quay 90 hoặc 270 độ. Ô nhiều dòng, ký hiệu thống kê và chỉ số trên/dưới được giữ khi đọc được từ glyph nhúng. Bảng ghép ô phức tạp và công thức dàn theo không gian vẫn có thể cần đối chiếu thủ công. Pipeline đối chiếu ảnh với caption và dùng bounding box của cả khối văn bản để đặt ảnh. Dòng chạy lặp, số trang và ảnh nhỏ ở lề được lọc theo vị trí.

Dữ liệu workbook được đối chiếu với văn bản trang đầu hoặc metadata nhúng. Khi workbook thay đổi, pipeline chạy lại để kiểm chứng. Giá trị thiếu bằng chứng bị ghi cảnh báo, với tiêu đề, DOI và từ khóa lấy trực tiếp từ PDF khi xác định được.

`validation_report.json` ghi số trang, số bảng phát hiện và phục hồi, số vùng ảnh và liên kết, các dòng lề đã loại, token và số liệu thiếu/thừa, sai lệch ký hiệu và phép so sánh thống kê theo trang. Kiểm tra token có thể cảnh báo do ngắt dòng, liên kết bị tách hoặc ký tự mã hóa khác nhau.

Validation chuẩn hóa cú pháp Markdown và chỉ so phần hiển thị của liên kết. Báo cáo kiểm tra một H1 duy nhất, cấp heading, từng hàng và cột của bảng, nội dung ô và phạm vi ô gộp. Bảng thông thường dùng cú pháp Markdown. Bảng có ô gộp dùng HTML trong Markdown để giữ `rowspan` và `colspan`. Khi không xác định được đường biên từ PDF, pipeline ghi cảnh báo.

Nối từ qua ngắt dòng dựa trên ký tự ngắt mềm hoặc cách viết có bằng chứng trong chính tài liệu. Các trường hợp dấu nối còn mơ hồ được giữ dấu nối. Ảnh nhỏ ở lề và ảnh lề lặp được lọc theo tọa độ, nhưng ảnh khớp caption được giữ lại.

Khi từ hoàn chỉnh không xuất hiện ở chỗ khác trong PDF, pipeline có thể đối chiếu từ điển tiếng Anh cục bộ từ `pyspellchecker`. Từ điển chỉ được dùng với ứng viên đã khớp hai dòng nguồn, và không dùng chức năng gợi ý sửa chính tả. Cài dependency bằng `python -m pip install -r requirements.txt`.

Heading in đậm cùng dòng được tách khi có bằng chứng từ số mục, nhãn mục hoặc độ tương phản phông chữ. Các dòng văn bản được nối dựa trên block PDF, khoảng cách dòng và thụt lề. Khi một từ chạm ranh giới bảng, pipeline gán cả từ vào ô có độ giao lớn nhất. Báo cáo ghi số heading đã tách và số dòng paragraph đã nối theo trang trong `reconstruction`.

Mỗi mục validation có mức `INFO`, `WARNING` hoặc `ERROR`. `INFO` ghi thay đổi định dạng hoặc thành phần lề đã loại. `WARNING` ghi trường hợp cần đối chiếu và `ERROR` ghi sai lệch nội dung, cấu trúc hoặc tài sản. Tài liệu chỉ có `INFO` vẫn có thể đạt `completed`. Đầu ra có `WARNING` hay `ERROR` mang trạng thái `needs_review` và được xử lý lại ở lần chạy sau.

## Kiểm thử

```powershell
python -m unittest discover -s tests -v
```

Bộ kiểm thử tạo PDF cục bộ có heading, bảng, caption, hình raster, biểu đồ vector, hai cột và trang scan. Các bài kiểm thử kiểm tra thứ tự Markdown, nguồn của ảnh, trạng thái bỏ qua, khôi phục ảnh đầu ra bị thiếu, bảo toàn PDF nguồn và việc tiếp tục xử lý sau khi một PDF lỗi.
