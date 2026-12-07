## Cập nhật tri thức mới vào AtlasKV

Khi có tài liệu mới, không cần huấn luyện lại toàn bộ LLM.

Tài liệu mới vẫn phải đi qua pipeline xử lý ban đầu:

PDF → Structural Chunking → Semantic Chunking
→ Knowledge Extraction → Knowledge Graph → KG2KV → Embedding.

Sau đó cần cập nhật bộ nhớ KV và cấu trúc phân cụm Key để AtlasKV có thể truy xuất được tri thức mới.

## 1. Có hai phương án cập nhật

| Phương án | Cách thực hiện |
|---|---|
| Full Rebuild | Gộp KG cũ và KG mới, tái tạo bộ nhớ KV và phân cụm |
| Incremental Update | Chỉ mã hóa tri thức mới, bổ sung KV và cập nhật các cụm liên quan |

- Full Rebuild: Đơn giản, dễ kiểm soát nhưng tốn tài nguyên.
- Incremental Update: Tiết kiệm tài nguyên nhưng phức tạp hơn trong việc quản lý và cập nhật phân cụm.

## 2. Ví dụ trực quan

Giả sử:
- 59 PDF cũ tạo ra 10.000 cặp KV.
- 1 PDF mới tạo ra 200 cặp KV.

### Full Rebuild

- Gộp tri thức cũ và mới.
- Tái tạo bộ nhớ chứa 10.200 cặp KV.
- Xây dựng lại cấu trúc phân cụm.

Có thể tái sử dụng các vector cũ nếu encoder không thay đổi,
không nhất thiết phải mã hóa lại toàn bộ.

### Incremental Update

- Chỉ mã hóa 200 cặp KV mới.
- Xác định các cụm phù hợp.
- Bổ sung KV và cập nhật cấu trúc phân cụm.

## 3. Sơ đồ cập nhật

```mermaid
flowchart TD
    A["PDF mới"] --> B["Trích xuất tri thức"]
    B --> C["KG mới"]
    C --> D["Kiểm tra trùng lặp và mâu thuẫn"]
    D --> E["KG tổng hợp"]
    F["KG cũ"] --> E
    E --> G["Cập nhật bộ nhớ KV"]
    G --> H["Cập nhật phân cụm"]
    H --> I["AtlasKV sử dụng tri thức mới"]
```

## 4. Định hướng cho dự án hiện tại

Nên sử dụng Full Rebuild trước vì:

- Lượng dữ liệu hiện tại chưa quá lớn.
- Dễ triển khai và bảo trì.
- Đảm bảo tính đồng bộ giữa KV và cấu trúc phân cụm.

Khi lượng tri thức lớn hoặc cần cập nhật thường xuyên,
mới nghiên cứu Incremental Update.

**Ghi nhớ:**

Cập nhật tri thức không đồng nghĩa với huấn luyện lại LLM.
Chủ yếu là cập nhật bộ nhớ KV và cấu trúc phân cụm.
