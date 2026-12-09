# Tiêu chí chấm: đối chiếu liên kết ngoài với file nguồn

Viết trước khi chạy bộ test (2026-12-08). Code đã khoá trước khi tạo bộ test: `ingest/external_check.py` và phần nối vào `ingest/formula_layers.py`, `ingest/relations.py`.

## Dữ liệu

- **Dev (đã soi khi viết code):** hoá đơn tiền điện C2 + bảng giá C2s (1 đơn giá đổi), điều khoản A2 (không có file nguồn).
- **Test:** `data/excel_fake/external_pairs/`, tạo bằng `bench/make_external_pairs.py` sau khi code khoá. Tên file, ngành, số liệu khác bộ dev.
  - 9 file có liên kết ngoài, 10 liên kết.
  - Các trường hợp: nguồn có và giá đổi; nguồn có và không đổi; không gửi file nguồn; hai file nguồn trong một file; đường dẫn Windows trong liên kết; tên file nguồn có chữ số toàn góc; sheet nguồn bị đổi tên; giá trị chữ; công thức đọc cả vùng; file nguồn bị đổi tên khi gửi.
- Đáp án ghi cùng lúc với file, trong `_expected.json` của bộ test.

## Chấm

Ba mức, chấm tự động, so khớp tuyệt đối:

1. **Tìm file nguồn:** mỗi liên kết, trạng thái `found` hoặc `source_missing` đúng với đáp án.
2. **Từng ô trong bản sao:** trạng thái `same` / `changed` / `sheet_missing` / `source_missing` đúng; với `changed`, giá trị nguồn hiện tại đúng.
3. **Ô công thức bị gắn cờ `external_changed`:** tập ô gắn cờ trùng đúng tập ô trong đáp án (không thiếu, không thừa).

Báo: số đúng / tổng cho từng mức, và từng trường hợp sai kèm lý do. Không sửa code sau khi chạy bộ test; nếu sai, ghi lại và báo.

## Giới hạn đã biết trước

- Ghép file nguồn chỉ theo tên file (sau NFKC, không phân biệt hoa thường). File nguồn bị đổi tên khi gửi sẽ được báo `source_missing` (đúng theo thiết kế, có trong bộ test).
- Chỉ so các ô có trong bản sao Excel lưu kèm. Ô nguồn mà công thức đọc nhưng bản sao không có thì không so.
