# Bộ câu sản phẩm (p01–p23): đáp án theo từng kho

Soạn 2026-12-08 bởi agent review "người dùng hỏi về sản phẩm". **Bộ này đã dùng để chẩn đoán** (câu hỏi được nghĩ ra sau khi đọc DB và thấy lỗi), nên số đo chỉ để định hướng, không phải số đo trên dữ liệu chưa soi.

- Câu hỏi: `out/d10_k/product/questions.jsonl` (chỉ `id`, `q`).
- Đáp án: `gold_xlsx.jsonl`, `gold_pdf.jsonl`, `gold_scan.jsonl`. Đáp án lấy từ DB của đúng kho (`out/d10_k/<fmt>/d10.sqlite`); mỗi ô đáp án đã kiểm bằng `retrieval_eval.matches` + `same_place` để không khớp nhầm ô khác cùng sheet/trang.
- Biến thể đã chọn: p10 = dạng katakana nửa độ rộng; p12 = viết liền không dấu cách; p16 = câu đơn giá (không lấy biến thể mã EM-4007); p20 = mã toàn độ rộng.
- Loại câu (`type`): exact, variant (cách viết khác), paraphrase, rank (rẻ nhất), list, status (ngừng bán/huỷ), link (cần thông tin ở chỗ khác: comment, dòng khác, sheet khác), note (ghi chú/điều kiện).

## Thông tin chỉ có ở một số kho
| id | xlsx | pdf, scan |
|---|---|---|
| p02 | giá hiện tại + comment giá cũ | chỉ giá hiện tại (comment không được in) |
| p11 | giá cũ ở sheet ẩn 旧価格 | sheet ẩn không được in; đáp án là giá định hiện tại của sản phẩm |
| p12, p13 | dòng bị ẩn trong Excel | dòng ẩn không được in → **câu bị bỏ khỏi gold pdf/scan** (n = 21) |
| p15 | đơn giá + comment phí hộp | chỉ đơn giá |
| p17 | đơn giá + 原価 (khối cột riêng) | chỉ đơn giá (cột 原価 không in) |
| p18 | 6 báo giá có dòng này | pdf 6 trang; scan chỉ đọc ra 3 trang (p3, p5, p9) nên chỉ ghi 3 nơi |

Ở pdf/scan, bảng bị cắt ngang qua trang nên giá nằm ở trang khác với tên hàng (p08, p10, p21: giá ở p3/p4). Đáp án ghi ở trang chứa giá.

## Giới hạn của bộ chấm với bộ này (không sửa bộ chấm)
- Một thẻ bảng "phủ" ô giá thì tính là trúng, kể cả khi thẻ đó không có tên sản phẩm (trang pdf/scan chỉ có cột giá). Vì vậy p08, p10, p21 ở pdf/scan có thể được tính trúng dù người đọc không biết giá đó của sản phẩm nào.
- p05 dùng tên sản phẩm làm một đáp án (dòng chứa nó có ô 備考 trả lời câu hỏi), nên dễ trúng.
- "đúng bảng@10" = 1.00 ở mọi cấu hình: bộ này không phân biệt được ở mức bảng.
