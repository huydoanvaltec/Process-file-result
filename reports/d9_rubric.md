# D9 – Tiêu chí chấm phân loại trang PDF

Viết 2026-12-02, trước khi dựng và chạy bộ đo mới. Không đổi sau khi chạy.

## Bộ đo

- 48 trang ghép thành 10 PDF (`bench/make_d9_holdout.py`, hạt giống 20261209), lấy từ bộ 20 workbook chưa mở
  (`data/holdout_excel/pdf`, `scan`), chỉ những trang D7 và D8 chưa đọc. Chọn theo tên file và số trang.
- Loại trang theo cách dựng: native 14, native xoay 90° 3, native có ảnh lớn đè nửa dưới 3, scan 12,
  scan xoay 90° 2, scan có lớp chữ nằm dưới ảnh (sandwich) 5, ảnh scan có lớp chữ ẩn kiểu phần mềm OCR 5,
  trang trống 2, ảnh scan tờ giấy trắng 2.

## Đáp án loại trang (đặt trước)

| Cách dựng | Đáp án |
|---|---|
| native, native xoay, native có ảnh lớn | native |
| scan, scan xoay, ảnh scan giấy trắng | scan |
| sandwich, lớp chữ ẩn kiểu OCR | mixed |
| trang trống | blank |

## Chỉ số

1. **Loại trang đúng / 48.** Yêu cầu của người dùng: 100%. Mọi trang sai được liệt kê kèm lý do bộ phân loại ghi.
2. **Loại file đúng / 10.** File đúng khi mọi trang của nó đúng.
3. **Table-heavy (thông tin phụ), trên các trang native.** Đáp án do một agent khác gán từ ảnh trang, trước khi
   chạy, không xem code hay kết quả. Định nghĩa: ≥ 2/3 chữ nhìn thấy trên trang nằm trong bảng (lưới dòng × cột,
   có hay không có đường kẻ). Báo số đúng, sót, nhận nhầm.
4. **Thời gian** trung bình mỗi trang (CPU, không GPU).

## Cách chạy

- Code khoá bằng hash: `ingest/pdf_classify.py`, `ingest/pdf_pages.py`, `bench/eval_d9.py` (ghi ở `out/d9h/lock.txt`).
- Chạy 1 lần: `.venv/bin/python -m bench.eval_d9 out/d9h/set --table out/d9h/table_labels.json --out out/d9h/result.json`.
- Một agent khác đọc `result.json`, nhãn cách dựng và nhãn bảng, chấm lại độc lập rồi ghi `out/d9h/score.md`.
- Không sửa luật hay ngưỡng sau khi chạy. Trang sai thì ghi vào báo cáo như một điểm yếu.
