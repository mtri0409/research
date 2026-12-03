# AtlasKV PDF ingestion

`format-docling.py` chuyển PDF nghiên cứu thành JSON để nạp vào AtlasKV. Bảng được lưu dưới dạng Markdown, công thức nhận dạng được lưu dưới dạng LaTeX, còn hình có chú thích được giữ dưới dạng văn bản.

## Chạy trên Windows

Chạy từ thư mục gốc của repo. Nếu `.venv` đã có, dùng trực tiếp Python trong môi trường đó. Trong CMD, có thể kích hoạt bằng `.venv\Scripts\activate.bat`.

Nếu chưa có `.venv`, tạo môi trường và cài dependency:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Đặt PDF trực tiếp trong `raw_data/`. Có thể đặt thêm `raw_data/papers.xlsx` với sheet `Papers`. Khi workbook vắng mặt, pipeline dùng metadata từ PDF.

Thử một PDF trên GPU NVIDIA:

```powershell
.\.venv\Scripts\python.exe format-docling.py --input raw_data --device cuda --limit 1
```

Chạy toàn bộ thư mục:

```powershell
.\.venv\Scripts\python.exe format-docling.py --input raw_data --output output/docling --device cuda
```

`--device cuda` yêu cầu PyTorch có CUDA. Kiểm tra PyTorch trong môi trường hiện tại trước khi chạy:

```powershell
.\.venv\Scripts\python.exe -c "import torch; print(torch.__version__, torch.cuda.is_available())"
```

Môi trường GPU đã kiểm thử trong repo dùng `torch 2.14.1+cu126` và `torchvision 0.29.1+cu126` từ `.docling-cuda/`. Với môi trường mới, cần cài bản PyTorch CUDA tương thích nếu lệnh trên trả về `False`. Có thể dùng `--device cpu` hoặc `--device auto` nếu muốn cho phép chạy CPU.

Pipeline dùng các checkpoint trong `.docling-artifacts/` khi thư mục này có sẵn. Dùng `--artifacts <thư_mục_models>` nếu lưu checkpoint ở nơi khác. Khi chưa có thư mục model cục bộ, lần chuyển đổi đầu cần mạng để Docling tải checkpoint. Quá trình suy luận diễn ra cục bộ.

## Tham số thường dùng

| Tham số | Công dụng |
| --- | --- |
| `--papers <file.xlsx>` | Chọn workbook metadata ở vị trí khác. |
| `--limit N` | Chạy thử `N` PDF đầu tiên theo tên file. |
| `--force` | Chuyển đổi lại cả những PDF đã có kết quả. |
| `--help` | Xem toàn bộ tham số. |

Các lần chạy tiếp theo tự bỏ qua bài có PDF, workbook và JSON đầu ra khớp SHA-256 đã ghi.

## Đầu ra

```text
output/docling/
└── document_<id>/
    ├── metadata.json
    └── structural_chunks.json
```

`metadata.json` lưu thông tin bài báo và mã kiểm tra để chạy tiếp. `structural_chunks.json` là mảng chunk có nội dung, đường dẫn mục, số trang nguồn và số token. Đây là file dùng để nạp dữ liệu cho bước tiếp theo của AtlasKV.
