# Chạy pipeline AtlasKV trên Windows CMD

Mở **Command Prompt (CMD)**. Vào repo và kích hoạt môi trường một lần:

```bat
cd /d D:\VNF\research
.venv\Scripts\activate.bat
```

Nếu đầu dòng đã có `(.venv)`, bỏ qua lệnh kích hoạt. Nếu chưa có thư mục `.venv`, tạo bằng `py -m venv .venv`, kích hoạt rồi cài một lần bằng `py -m pip install -r requirements.txt`.

## Phase 1 — PDF sang structural chunks

Đặt PDF trong `raw_data`. Chạy tất cả PDF trong thư mục mặc định:

```bat
py format-docling.py
```

Thử PDF đầu tiên:

```bat
py format-docling.py --limit 1
```

Để chạy đúng một PDF, đặt PDF đó trong thư mục riêng, chẳng hạn `raw_data\mot_bai`. Script nhận đường dẫn thư mục:

```bat
py format-docling.py --input "raw_data\mot_bai"
```

Script ghi `structural_chunks.json` và `metadata.json` theo từng bài trong `output\docling`.

## Phase 2 — Structural chunks sang semantic chunks

Bật Ollama local với `nomic-embed-text` và `qwen3:4b`. Chạy mọi bài đã có structural chunks trong `output\docling`:

```bat
py semantic_chunking.py
```

Thử bài đầu tiên:

```bat
py semantic_chunking.py --limit 1
```

Chạy đúng một bài:

```bat
py semantic_chunking.py --input "output\docling\document_10_1007_s10499_023_01136_1_360251debb64"
```

Script ghi `semantic_chunks.json` vào thư mục bài.

## Phase 3 — Trích xuất Knowledge Graph

Cần chạy Ollama local và có model `qwen3:4b`. Chọn **một** trong các lệnh sau theo phạm vi cần chạy.

### Chạy cả thư mục mặc định

```bat
py D:\VNF\research\knowledge_extraction.py
```

Lệnh này duyệt tất cả thư mục `document_...` trong `D:\VNF\research\output\docling`. Nếu có `raw_data\papers_final.xlsx`, nó chỉ chạy các bài có DOI trong sheet `Papers`. **Không cần truyền `--input` hoặc `--papers` cho đường dẫn mặc định.** Workbook ở bước này chỉ lọc danh sách bài. Metadata để trích xuất đã nằm trong `metadata.json`.

### Chạy thử bài đầu tiên trong danh sách

```bat
py knowledge_extraction.py --limit 1
```

### Chạy đúng một bài theo tên thư mục hoặc ID tài liệu

```bat
py knowledge_extraction.py --input "output\docling\document_10_1007_s10499_023_01136_1_360251debb64"
```

Thay tên thư mục trong lệnh bằng tên bài cần chạy. `--input` nhận **thư mục của bài** chứa `structural_chunks.json`, `semantic_chunks.json` và `metadata.json`. Nếu đang mở một trong các file đó, dùng đường dẫn thư mục cha. Script hiện không nhận tên PDF, tên file JSON, DOI hay ID tài liệu đứng riêng làm đầu vào. Chạy theo thư mục một bài không cần workbook.

### Chạy một chunk trong bài

```bat
py knowledge_extraction.py --input "output\docling\document_10_1007_s10499_023_01136_1_360251debb64" --chunk SEM_0012
```

Dùng ID chunk trong `semantic_chunks.json`. Khi chạy lại với cùng dữ liệu và cấu hình, Phase 3 đọc `knowledge_progress.json` để bỏ qua `ok` và `empty`, rồi thử tiếp phần còn lỗi.

Nếu cần thay kết quả cũ của một chunk đã chọn, thêm `--refresh` cùng `--chunk`. Các chunk khác vẫn dùng checkpoint hiện có.

### Chỉ định workbook lọc khác

Chỉ dùng khi muốn thay danh sách DOI mặc định cho lượt chạy nhiều bài:

```bat
py knowledge_extraction.py --papers "raw_data\papers.xlsx"
```

## Xuất JSON AtlasKV

Sau Phase 3, chạy lệnh sau để xuất tất cả bài đã có `knowledge_graph.json` trong `output\docling`:

```bat
py export_atlaskv.py
```

Để xuất riêng một bài, truyền đường dẫn tới file graph của bài đó:

```bat
py export_atlaskv.py "output\docling\document_10_1007_s10499_023_01136_1_360251debb64\knowledge_graph.json"
```

Exporter ghi `atlaskv_qkv.json` và file tra nguồn `atlaskv_qkv.mapping.json` vào cùng thư mục. Dùng `atlaskv_qkv.json` ở bước embedding. Nếu chỉ muốn xuất lại từ graph hiện có, chạy riêng lệnh export.
