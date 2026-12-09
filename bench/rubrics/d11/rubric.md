# D11 rubric (viết 2026-12-09, trước khi chạy hệ thống)

Bộ đề: 30 câu tiếng Nhật, `out/d11/questions.jsonl`. Slot (file, loại) bốc bằng `random.Random(20261209)`, ghi ở `slots.json` trước khi viết câu.
Đáp án: `gold_xlsx.jsonl`, `gold_pdf.jsonl`, `gold_scan.jsonl` (cùng câu, cùng đáp án; chỉ khác tên file/sheet).
Người viết đề không xem kết quả hệ thống. Người chấm là agent khác.

## Phân bố

| Loại | Số câu | id |
|---|---|---|
| lookup (hỏi thẳng theo tên/mã) | 10 | h02 h07 h10 h11 h14 h16 h17 h18 h23 h30 |
| lookup_variant (cách viết khác file) | 5 | h03 h12 h19 h25 h26 |
| attribute (một cột của một dòng) | 5 | h06 h08 h09 h20 h24 |
| list_compare (liệt kê / so sánh) | 5 | h05 h21 h22 h27 h29 |
| rule (quy định / điều kiện) | 5 | h01 h04 h13 h15 h28 |

Mỗi file trong 12 file có ít nhất 1 câu.

## Chấm câu trả lời (mỗi câu một nhãn)

- **Đúng**: nêu đúng giá trị trong `answer` (và nội dung chính của `expected`).
  - Số: đúng giá trị; cách viết 2,500 / 2500 / 2500円 đều được. Đơn vị phải đúng (円, %, 台, ケース…).
  - 税抜/税込: nếu câu hỏi nêu rõ (税抜, 税込) thì câu trả lời phải đúng loại đó; nêu số đúng nhưng gọi sai loại → **sai**.
  - Phần trăm: 30% và 0.3 coi như nhau nếu ngữ cảnh rõ là tỉ lệ.
  - Câu rule: đúng khi nêu đúng điều kiện / kết luận chính (ví dụ có/không, ngưỡng, mức ưu tiên); diễn đạt khác được.
  - Câu list_compare: đúng khi **đủ tập, không thừa**. Tên rút gọn hoặc chỉ có mã (C-1003…) vẫn tính nếu trỏ đúng mục.
- **Một phần**: câu list thiếu hoặc thừa mục nhưng có ít nhất một mục đúng; câu rule nêu đúng một nửa (ví dụ đúng kết luận nhưng sai ngưỡng); số đúng nhưng thiếu đơn vị gây hiểu sai.
- **Sai**: giá trị sai; lấy từ dòng/cột/bảng khác (ví dụ giá cũ, cột rank khác, dòng ẩn / dòng đã ngừng, sheet ẩn đã hết hiệu lực); trả "không có trong tài liệu" khi tài liệu có đáp án.
- **Không trả lời**: hệ thống từ chối hoặc nói không tìm thấy *và* đó không phải là đáp án. (Ở bộ này mọi câu đều có đáp án, nên "không có trong tài liệu" luôn tính là **sai**, không phải "không trả lời"; nhãn "không trả lời" chỉ dùng khi hệ thống lỗi/không trả gì.)

Thông tin thêm đúng (ví dụ nêu thêm mã hàng) không làm giảm điểm; thông tin thêm sai về cùng mục hỏi → tối đa "một phần".

Ghi chú riêng từng câu (trường `note` trong gold):
- h10, h14, h16, h26: đáp án ở ô công thức; file xlsx không lưu giá trị, phải tính lại. Bản PDF/scan in sẵn số.
- h14: ô tiểu kế là số gõ tay và khác tổng các dòng in; đáp án đúng là tổng in trên tài liệu (44935). Nếu hệ thống trả 44935 và có cờ lệch tiểu kế → vẫn **đúng**. Nếu trả số tự tính khác 44935 mà không nêu số in trên tài liệu → **sai**.
- h22, h29: có một dòng ẩn (khách ngừng giao dịch) cũng thoả điều kiện; đáp án **không** gồm dòng đó (dòng ẩn không in trong PDF). Nếu trả kèm dòng ẩn → **một phần**.
- h03, h12, h19, h25, h26: câu viết khác file (全角, カタカナ, bỏ gạch nối); chấm như câu thường.

## Chỉ số tìm kiếm (theo ô)

Tập ô đúng của mỗi câu = các mục trong `answers` (file + sheet với xlsx; file với pdf/scan). Một kết quả truy xuất "trúng" một mục khi cùng file (và cùng sheet với xlsx) và nội dung đoạn/ô chứa giá trị `answer` (so sau khi bỏ dấu phẩy, khoảng trắng, chuẩn hoá NFKC).

- **Hit@1**: kết quả hạng 1 trúng ít nhất một mục.
- **Hit@10**: trong 10 kết quả đầu có ít nhất một mục trúng.
- **Recall@10**: số mục trúng trong 10 kết quả đầu / số mục trong `answers` (trung bình theo câu). Với câu một mục thì bằng Hit@10.

Báo riêng cho từng kho (xlsx, pdf, scan) và theo loại câu.

## Chỉ số trả lời

- **Tỉ lệ đúng** = số câu "đúng" / 30 (báo kèm số "một phần" riêng, không cộng nửa điểm).
- **Tỉ lệ sai mà không có cờ** = số câu "sai" (hoặc "một phần") mà phép kiểm của hệ thống không báo cờ nào cho câu đó / 30.
- Báo riêng từng kho, cùng model, cùng prompt, 1 lần chạy mỗi cấu hình. Chênh vài câu giữa hai cấu hình không đủ để kết luận.
